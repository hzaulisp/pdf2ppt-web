# -*- coding: utf-8 -*-
"""原生可编辑模式（native）：完全不铺整页底图，全部用 PowerPoint 原生对象重建。

这是借鉴 yunchangxiaoguan/PDF2PPT 源码后重写的核心模式，专门解决
「可编辑 + 保有原有样式 + 不是图片」的需求：

- 文本：每个 PDF 文本行 → 一个原生文本框；行内每个 span → 一个 run，
  逐 span 还原字体/字号/颜色/粗体/斜体（这些属性直接来自 PyMuPDF 的 span，
  而不是靠面积猜测）。坐标用 pt×12700×scale 直接换算，不裁不拉。
- 表格：page.find_tables() → 原生 PPT 表格，含单元格边框/底色/字号/颜色/对齐。
- 图片：PDF 内嵌位图 → 原生图片对象，按原始 bbox 摆放。
- 形状：矢量绘图（矩形/多边形/线条/箭头）→ 原生形状；跳过表格网格线与整页底色块。
- 水印：水印文本行根本不生成文本框；因无底图，水印彻底消失且不误伤正文。

字号保真关键：对 960x540pt(16:9) 页面，960×12700 EMU = 13.333in，
scale=1，故 span 的 pt 字号 1:1 映射到 PPT 字号，样式完全保留。
"""

from __future__ import annotations

import io
import logging
import re
from difflib import SequenceMatcher
from typing import Dict, List, Optional, Sequence, Tuple

import fitz  # PyMuPDF
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from .analyzer import ImageBlock, PageAnalysis, TextLine, VectorFigure, analyze_document, fix_inverted_image
from .utils import (
    EMU_PER_PT,
    clean_text,
    effective_bold,
    fit_scale_and_offset,
    font_name_is_italic,
    int_to_rgb,
    is_symbol_font,
    map_font,
    rect_area,
)
from .watermark import WatermarkReport

logger = logging.getLogger("pdf2ppt.native_builder")


def _span_font_name(span, text: str) -> str:
    """给 span 选系统字体。

    Type3 字体导出的文档（如某些 WPS 导出文档）里，同一行会被 WPS 切成
    Arial 数字 span + Type3 中文 span。PowerPoint 在 a:latin/a:ea 混用
    Arial/微软雅黑时会计错字符推进，导致一行内文字横向重叠。实测把
    Type3 行的所有 run 统一为微软雅黑即可完全消除重叠，且字形与源 PDF
    一致（Type3 本身就是等宽字面）。其他文档继续走原有 map_font 规则。
    """
    if (getattr(span, "font", "") or "").lower().startswith("type3"):
        return "Microsoft YaHei"
    return map_font(span.font, text)


def _span_text(span) -> str:
    """清理单个 span 文本，并还原 Type3 字体里被写成 ASCII 的中文标点。

    WPS 导出的 Type3 字体 ToUnicode 常把标点写成 U+0000，PyMuPDF 只能读出
    原始字符码；而且这些标点常常是【独立 span】（如 'Y'、'X'、']'），
    clean_text 的跨字符上下文规则无法命中，必须结合 span 字体单独映射。
    """
    text = clean_text(span.text)
    font = (getattr(span, "font", "") or "").lower()
    if font.startswith("type3") and text in ("X", "Y", "]"):
        return {"X": "：", "Y": "，", "]": "；"}[text]
    return text


# ---------------------------------------------------------------------------
# 坐标换算：pt → EMU（等比 letterbox）
# ---------------------------------------------------------------------------

class Transform:
    """PDF 页面 pt 坐标 → 幻灯片 EMU 坐标的等比变换。"""

    __slots__ = ("scale", "ox", "oy", "page_w", "page_h", "slide_w", "slide_h")

    def __init__(self, page_w: float, page_h: float, slide_w: int, slide_h: int):
        self.page_w = float(page_w)
        self.page_h = float(page_h)
        self.slide_w = int(slide_w)
        self.slide_h = int(slide_h)
        self.scale, self.ox, self.oy = fit_scale_and_offset(
            page_w, page_h, slide_w, slide_h
        )

    def rect(self, bbox) -> Tuple[int, int, int, int]:
        x0, y0, x1, y1 = bbox
        left = int(round(self.ox + x0 * EMU_PER_PT * self.scale))
        top = int(round(self.oy + y0 * EMU_PER_PT * self.scale))
        width = max(0, int(round((x1 - x0) * EMU_PER_PT * self.scale)))
        height = max(0, int(round((y1 - y0) * EMU_PER_PT * self.scale)))
        return left, top, width, height

    def pt(self, x: float) -> float:
        """PDF 页面 pt 字号 → PPT pt 字号（等比缩放）。"""
        return float(x) * self.scale


# ---------------------------------------------------------------------------
# 元素命名与分层
# ---------------------------------------------------------------------------

def _name_shapes_by_layer(slide) -> None:
    """按视觉层级给每页形状起有意义的名字。

    原状态是一堆 `Rectangle 8` / `TextBox 46` / `Picture 12`，
    在 PowerPoint「开始 → 选择窗格」里完全看不出谁压着谁、哪些是背景。
    改为按层级前缀命名，一眼可分：

        ①背景-*     整页背景图（永远最底）
        ②装饰-*     线条 / 色块 / 图标（主体图形）
        ③表格-*     原生表格
        ④文字-*     文本（永远最上）

    编号在同一层内递增，便于定位。只改 name，不动几何与样式。
    """
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    sw = float(slide.part.package.presentation_part.presentation.slide_width or 1)
    sh_h = float(slide.part.package.presentation_part.presentation.slide_height or 1)
    page_area = max(1.0, sw * sh_h)

    counters = {}

    def nxt(prefix: str) -> str:
        counters[prefix] = counters.get(prefix, 0) + 1
        return f"{prefix}-{counters[prefix]:02d}"

    for sh in slide.shapes:
        try:
            st = sh.shape_type
            area = float(sh.width or 0) * float(sh.height or 0)
            cover = area / page_area if page_area else 0.0
        except Exception:
            continue

        old = sh.name
        # 1) 整页背景
        if st == MSO_SHAPE_TYPE.PICTURE and cover > 0.85:
            sh.name = nxt("①背景图")
            continue
        # 2) 原生表格
        if getattr(sh, "has_table", False) and sh.has_table:
            sh.name = nxt("③表格")
            continue
        # 3) 文字
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame and sh.text_frame.text.strip():
            kind = "标题" if (sh.top is not None and sh.top < sh_h * 0.18) else "正文"
            sh.name = nxt(f"④文字{kind}")
            continue
        # 4) 装饰：线条 / 图标 / 图片 / 色块
        if "CONNECTOR" in str(st) or "LINE" in str(st):
            sh.name = nxt("②装饰-线条")
        elif old.startswith("DashedLine"):
            sh.name = nxt("②装饰-虚线")
        elif old.startswith("VectorPath") or old.startswith("GlyphPath"):
            sh.name = nxt("②装饰-图标")
        elif st == MSO_SHAPE_TYPE.PICTURE:
            sh.name = nxt("②装饰-图片")
        elif "FREEFORM" in str(st):
            sh.name = nxt("②装饰-图形")
        elif st == MSO_SHAPE_TYPE.AUTO_SHAPE:
            # 大面积实色块 → 底板；小面积 → 色块
            sh.name = nxt("②装饰-底板" if cover > 0.10 else "②装饰-色块")
        else:
            sh.name = nxt("②装饰-其他")


def _strip_theme_style(shape) -> None:
    """删除形状自带的 <p:style>（主题样式引用）。

    严重问题：python-pptx 的 add_shape() 会自动写一段
        <p:style><a:fillRef idx="3"><a:schemeClr val="accent1"/>...
    其中 fillRef idx=3 表示"使用主题强调色填充"。即使我们在 spPr 里写了
    <a:noFill/>，PowerPoint 仍可能按 style 的 fillRef 补一个红/蓝主题色，
    导致本该"只有灰框、无填充"的表格边框渲染成实心红色块
    （全量运营 p64 右侧就因此出现一大块红底压住文字）。
    删掉整个 p:style 后，渲染只依据 spPr 的显式设置，结果可预期。
    """
    try:
        el = shape._element
        for tag in ("p:style",):
            for st in el.findall(qn(tag)):
                el.remove(st)
    except Exception:
        pass


def _refine_layer_order(slide) -> None:
    """层内细化排序：背景 → 底板 → 装饰 → 图标/线条 → 表格 → 文字。

    PDF 内容流顺序还原后，个别大色块可能被排到图标之上（内容流里它确实后画）。
    但视觉上"底板压住图标"会让人以为图标丢了。这里做一次**只调相对层级、
    不改几何**的稳定排序：同 rank 保持原有先后，不打乱已还原的内容流顺序。
    """
    spTree = slide.shapes._spTree
    shape_els = [el for el in list(spTree)[2:]]

    def _name_of(el) -> str:
        for child in el.iter():
            if child.tag.endswith("}cNvPr"):
                return child.get("name") or ""
        return ""

    def rank(el):
        n = _name_of(el)
        if n.startswith("①"):
            return 0
        if n.startswith("②装饰-底板"):
            return 1
        if n.startswith("②装饰-图片") or n.startswith("②装饰-图形"):
            return 2
        if n.startswith("②装饰-图标") or n.startswith("②装饰-虚线"):
            return 3
        if n.startswith("②装饰-线条") or n.startswith("②装饰-色块"):
            return 4
        if n.startswith("③"):
            return 5
        if n.startswith("④"):
            return 7
        return 6

    indexed = list(enumerate(shape_els))
    indexed.sort(key=lambda t: rank(t[1]))
    new_order = [t[1] for t in indexed]
    if new_order == shape_els:
        return
    for _, el in indexed:
        spTree.remove(el)
    for _, el in indexed:
        spTree.append(el)


def _bbox_close(a, b, tol: float = 2.0) -> bool:
    """两个 bbox 是否近似相同（PDF 渲染/解析存在亚 pt 误差）。"""
    try:
        return all(abs(float(x) - float(y)) <= tol for x, y in zip(a, b))
    except Exception:
        return False


def _content_orders(
    page: fitz.Page,
    images: Sequence[ImageBlock],
    drawings: Sequence[dict],
    grids: Sequence[Dict],
) -> Tuple[List[int], List[int], List[int]]:
    """按 PDF 内容流顺序，给图片/矢量绘图/表格分配 z-order 序号。

    WPS 导出的 PDF 里，整页背景与边框图片先画，表格线/文字后画。
    旧版先建表格再贴所有图片，导致表格被背景图盖住——用户看到
    「大面积内容缺失」。这里用 PyMuPDF 的 get_bboxlog() 取回真实绘制顺序。
    """
    try:
        log = list(page.get_bboxlog() or [])
    except Exception:
        log = []
    n = max(1, len(log))

    def match_sequential(items, kinds, cursor=0):
        orders = []
        for item in items:
            r = getattr(item, "bbox", None)
            if r is None:
                r = item.get("rect") if isinstance(item, dict) else None
            found = None
            for j in range(cursor, len(log)):
                typ, lb = log[j]
                if typ in kinds and _bbox_close(r, lb, 2.5):
                    found = j
                    break
            if found is None:
                found = min(cursor, n - 1)
            orders.append(found)
            cursor = min(len(log), found + 1)
        return orders

    img_orders = match_sequential(images, {"fill-image"})
    dr_orders = match_sequential(drawings, {"fill-path", "stroke-path"})

    # 表格的 z-order = 组成它的细线绘图的最小序号
    grid_orders = []
    for g in grids:
        gb = fitz.Rect(g["bbox"])
        cand = []
        for k, d in enumerate(drawings):
            r = fitz.Rect(d.get("rect") or (0, 0, 0, 0))
            thin = r.width <= 2.5 or r.height <= 2.5
            if thin and r.intersects(gb) and rect_area((r & gb)) > 0:
                cand.append(dr_orders[k] if k < len(dr_orders) else 0)
        grid_orders.append(min(cand) if cand else n - 1)
    return img_orders, dr_orders, grid_orders


def _is_spurious_complex_fill(drawing: dict) -> bool:
    """识别 WPS 导出的「裁剪组里不该可见」的复杂填充路径。

    典型症状：图表下方出现灰色三角楔块、括号图标里出现实心紫块。
    这些路径在 PDF 里被 clipping group 隐藏（PyMuPDF get_drawings()
    不返回 clip 信息），直接画成自由多边形就会变成异常色块。
    """
    if drawing.get("type") != "f" or drawing.get("color") is not None:
        return False
    items = drawing.get("items") or []
    if len(items) < 20:
        return False
    fill = drawing.get("fill") or ()
    if len(fill) < 3:
        return False
    try:
        r, g, b = (float(fill[0]), float(fill[1]), float(fill[2]))
        op = float(drawing.get("fill_opacity", 1.0))
    except (TypeError, ValueError):
        return False
    # 括号图标实心紫块：浅紫/蓝紫，高项数
    if b > 0.90 and g < 0.80 and r > 0.70:
        return True
    # 折线图面积楔块：中紫色 + 高项数
    if 0.40 < r < 0.60 and 0.30 < g < 0.50 and 0.55 < b < 0.75:
        return True
    # 半透明灰色面积蒙版
    if op < 0.5 and abs(r - g) < 0.05 and abs(g - b) < 0.05:
        return True
    # 虚线边框被聚合成实心多边形：由大量极短线段组成、且宽高都较大的 fill。
    # WPS/PDF 的虚线框在 get_drawings() 里被表示成上百条短 'l' 线段，若当成
    # 自由多边形填充就变成灰色/红色实心大块（源 PDF 里其实是白底+淡虚线框）。
    # 细长条（宽或高<=3pt）是真实分隔线，不在此列，需保留。
    if len(items) >= 200 and all(
        isinstance(it, (list, tuple)) and it and it[0] == "l" for it in items
    ):
        rect = drawing.get("rect")
        if rect is not None and rect.width > 10 and rect.height > 10:
            segs = []
            for it in items:
                a, b2 = it[1], it[2]
                segs.append(max(abs(a.x - b2.x), abs(a.y - b2.y)))
            if max(segs) < 8:
                return True
            # 圆角虚线框：绝大多数是极短虚线点(<2pt)，仅少数边线较长。
            # 例：p15 场景要点每行白底卡片外圈红虚线框 n=276、中位 0.25pt，
            # 若当实心多边形填充就变成红块盖住白字。这类 closePath=False。
            if len(segs) >= 100:
                srt = sorted(segs)
                short_ratio = sum(1 for s in srt if s < 2.0) / len(srt)
                if short_ratio > 0.85 and drawing.get("closePath") is False:
                    return True
    return False


def _dashed_frame_rect(drawing: dict):
    """识别「由大量极短线段围成的虚线矩形框」，返回 (rect, color)。

    WPS 导出的虚线边框在 get_drawings() 里是 type='f' 的填充路径，含上千条
    1~3pt 的极短 'l' 线段。按自由多边形填充会变成实心色块盖住文字，因此
    _is_spurious_complex_fill 跳过它——但直接跳过会丢失真实装饰边框（如
    某文档 p13 包区人员职责的红虚线框）。这里识别出来，改用原生【无填充 +
    虚线边框矩形】还原，既保留边框又不盖字。
    """
    if drawing.get("type") != "f" or drawing.get("color") is not None:
        return None
    items = drawing.get("items") or []
    if len(items) < 200 or not all(
        isinstance(it, (list, tuple)) and it and it[0] == "l" for it in items
    ):
        return None
    rect = drawing.get("rect")
    if rect is None:
        return None
    rect = fitz.Rect(rect)
    # 真虚线框尺寸远大于 60pt；小尺寸多为文字笔画轮廓（如「开」字由大量
    # 极短线组成），误判会画出红色虚线小方块。用较大阈值排除这类字形。
    if rect.width <= 60 or rect.height <= 60:
        return None
    segs = []
    for it in items:
        a, b = it[1], it[2]
        segs.append(max(abs(a.x - b.x), abs(a.y - b.y)))
    if max(segs) >= 8:  # 含较长边线，不是纯虚线框（保持原有跳过行为）
        return None
    fill = drawing.get("fill")
    if not fill or len(fill) < 3:
        return None
    rgb255 = tuple(max(0, min(255, int(round(float(c) * 255)))) for c in fill[:3])
    return rect, rgb255


def _reorder_shapes_by_content_stream(
    slide,
    page: fitz.Page,
    tf_transform: "Transform",
    images: Sequence[ImageBlock],
    grids: Sequence[Dict],
    img_orders: Sequence[int],
    dr_orders: Sequence[int],
    grid_orders: Sequence[int],
) -> None:
    """把已生成的 PPT 对象按 PDF 内容流顺序重新排 z-order。"""
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    spTree = slide.shapes._spTree
    children = list(spTree)
    if len(children) < 3:
        return
    fixed, shape_els = children[:2], children[2:]

    # 预计算待匹配候选
    img_cands = [
        (tuple(tf_transform.rect(b.bbox)), img_orders[i] if i < len(img_orders) else 0)
        for i, b in enumerate(images)
    ]
    try:
        drawings = list(page.get_drawings() or [])
    except Exception:
        drawings = []
    dr_cands = [
        (tuple(tf_transform.rect(drawing.get("rect") or (0, 0, 0, 0))),
         dr_orders[i] if i < len(dr_orders) else 0)
        for i, drawing in enumerate(drawings)
    ]
    grid_cands = [
        (tuple(tf_transform.rect(g["bbox"])),
         grid_orders[i] if i < len(grid_orders) else 0)
        for i, g in enumerate(grids)
    ]

    def pick(cands, used, shape, tol=4000):
        left, top, width, height = shape.left, shape.top, shape.width, shape.height
        target = (left, top, left + width, top + height)
        best, best_d = None, None
        for i, (rc, order) in enumerate(cands):
            if i in used:
                continue
            d = max(abs(float(x) - float(y)) for x, y in zip(rc, target))
            if d <= tol:
                return i, order, 0.0
            if best is None or d < best_d:
                best, best_d = i, d
        return best, (cands[best][1] if best is not None else 0), best_d

    used_img, used_dr, used_grid = set(), set(), set()
    orders = []
    huge = len(dr_cands) + len(img_cands) + len(grid_cands) + 10000
    # 复合路径拆分后 shape 数可能多于 drawing 数；pick 回退时若把某个色块
    # 误配到 order=0 的整页白底矩形，就会被背景/其它形状盖住。为未匹配项
    # 分配一个单调递增的 fallback order（位于真实绘图之后、文字层之前）。
    fallback = [len(dr_cands) + len(img_cands) + len(grid_cands) + 1]

    def order_of(idx, o, d):
        # d 为 pick 返回的最佳距离；过大说明没真正匹配上
        if idx is None or (d is not None and d > 254000):
            v = fallback[0]
            fallback[0] += 1
            return v
        return o

    for sh in slide.shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.TABLE:
            idx, order, d = pick(grid_cands, used_grid, sh)
            order = order_of(idx, order, d)
            if idx is not None:
                used_grid.add(idx)
        elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.name.startswith("RenderedInline "):
            order = huge - 2  # 原字形标题图，压在背景图之上、文字之下
        elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.name.startswith("VectorPath "):
            idx, order, d = pick(dr_cands, used_dr, sh)  # 复合路径图标按 drawing 顺序排
            order = order_of(idx, order, d)
            if idx is not None:
                used_dr.add(idx)
        elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            # 整页背景图（覆盖 >85% 页面）必须压到最底层。PDF 内容流里它
            # 本就最先绘制；但 pick() 在「shape 数 > drawing 数」时会把部分
            # 色块/横条误配到 order=0，导致背景图(order=1)反而盖住它们，
            # 表现为白字/数据「消失」。强制背景图最底可根除这类掩盖。
            _sa = float(tf_transform.slide_w) * float(tf_transform.slide_h)
            _cov = (float(sh.width) * float(sh.height) / _sa) if _sa else 0.0
            if _cov > 0.85:
                order = -10**6
            else:
                idx, order, d = pick(img_cands, used_img, sh)
                order = order_of(idx, order, d)
                if idx is not None:
                    used_img.add(idx)
        elif sh.shape_type in (
            MSO_SHAPE_TYPE.AUTO_SHAPE,
            MSO_SHAPE_TYPE.FREEFORM,
            MSO_SHAPE_TYPE.LINE,
        ):
            idx, order, d = pick(dr_cands, used_dr, sh)
            order = order_of(idx, order, d)
            if idx is not None:
                used_dr.add(idx)
        elif sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and sh.name.startswith("OCR "):
            order = huge - 1  # OCR 在下，原生文字层在上，避免覆盖彩色数字
        else:
            order = huge
        orders.append(order)

    paired = sorted(zip(orders, shape_els), key=lambda t: t[0])
    for el in shape_els:
        spTree.remove(el)
    for _, el in paired:
        spTree.append(el)


# ---------------------------------------------------------------------------
# 幻灯片尺寸
# ---------------------------------------------------------------------------

def _configure_slide_size(prs: Presentation, layout: str, doc: fitz.Document):
    from .utils import LAYOUTS
    from pptx.util import Inches

    if layout == "auto" and len(doc) > 0:
        rect = doc[0].rect
        prs.slide_width = Inches(rect.width / 72.0)
        prs.slide_height = Inches(rect.height / 72.0)
    elif layout in LAYOUTS and LAYOUTS[layout]:
        w_in, h_in = LAYOUTS[layout]
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
    else:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    # 减少查看器比例 surprises
    try:
        ratio = prs.slide_width / prs.slide_height
        candidates = {
            "screen4x3": 4.0 / 3.0,
            "screen16x10": 1.6,
            "screen16x9": 16.0 / 9.0,
        }
        best = min(candidates, key=lambda k: abs(ratio - candidates[k]))
        if abs(ratio - candidates[best]) <= 0.08:
            prs.part.presentation._element.sldSz.set("type", best)
        else:
            prs.part.presentation._element.sldSz.set("type", "custom")
    except Exception:
        pass
    return prs.slide_width, prs.slide_height


# ---------------------------------------------------------------------------
# 文本：逐行文本框 + 逐 span run（保留原样式）
# ---------------------------------------------------------------------------

def _set_run_font(run, font_name: str, size_pt: float, bold: bool, italic: bool, color) -> None:
    """统一设置 run 的字体/字号/粗斜体/颜色，并写入 East Asian 字体槽。

    中文字符在 PowerPoint 中由 <a:ea> 字体槽控制；只设 a:latin 会导致中文字体
    回退到主题字体、粗体不生效。必须同时设置 ea.typeface 才能让中文字体+粗体正确渲染。
    """
    font = run.font
    font.size = Pt(max(4.0, min(96.0, size_pt)))
    font.name = font_name
    font.bold = bool(bold)
    font.italic = bool(italic)
    font.color.rgb = color
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(qn("a:ea"))
    if ea is None:
        ea = rpr.makeelement(qn("a:ea"), {})
        rpr.append(ea)
    ea.set("typeface", font_name)
    # 同时设置 cs（复杂脚本）槽，某些 PowerPoint 版本据此渲染
    cs = rpr.find(qn("a:cs"))
    if cs is None:
        cs = rpr.makeelement(qn("a:cs"), {})
        rpr.append(cs)
    cs.set("typeface", font_name)


def _add_text_line(
    slide,
    line: TextLine,
    tf_transform: Transform,
    page_w_pt: float,
    page_h_pt: float,
) -> bool:
    """一个文本行 → 一个原生文本框；行内每个 span → 一个带独立样式的 run。"""
    spans = [s for s in line.spans if clean_text(s.text).strip()]
    if not spans:
        return False

    left, top, width, height = tf_transform.rect(line.bbox)
    if width <= 0 or height <= 0:
        return False

    box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
    tf = box.text_frame
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP

    # 行方向（斜体水印已跳过；正文一般为水平）
    para = tf.paragraphs[0]
    para.line_spacing = 1.0
    para.space_before = Pt(0)
    para.space_after = Pt(0)
    # 文本行 dir 决定旋转（y 分量不为 0 时按比例旋转）
    dir_y = line.dir[1] if len(line.dir) > 1 else 0.0
    dir_x = line.dir[0] if len(line.dir) > 0 else 1.0
    if abs(dir_y) > 0.01 and abs(dir_x) > 0.01:
        import math
        box.rotation = math.degrees(math.atan2(-dir_y, dir_x))

    for span in spans:
        text = _span_text(span)
        if not text:
            continue
        run = para.add_run()
        run.text = text
        # 字号：直接取 span 的真实字号（保真核心）
        size_pt = tf_transform.pt(span.size)
        # 字体：WPS/汉仪等映射到系统可用字体；符号字体已转 Unicode 标准符号
        font_name = _span_font_name(span, text)
        # 颜色：直接来自 span color (0xRRGGBB)
        r, g, b = int_to_rgb(span.color, (0, 0, 0))
        # 粗斜体：flags + 字体名(HES/Bold)双重判断；同时写 ea/cs 字体槽保证中文生效
        _set_run_font(run, font_name, size_pt, span.bold, span.italic, RGBColor(r, g, b))
    return True


# ---------------------------------------------------------------------------
# OCR 文字补全：逐字切片图片 / 烘焙图片 → 可编辑文本框
# ---------------------------------------------------------------------------

def _add_ocr_lines(slide, ocr_lines, tf_transform: "Transform") -> int:
    """把 OCR 识别出的文本行生成为原生可编辑文本框。

    ocr_lines: Sequence[ocr_overlay.OcrLine]，每条含 bbox/size/color/bold。
    返回生成的文本框数量。OCR 是可选增强，单行失败不影响其它行。
    """
    added = 0
    for ln in ocr_lines:
        try:
            x0, y0, x1, y1 = ln.bbox
            left, top, width, height = tf_transform.rect((x0, y0, x1, y1))
            if width <= 0 or height <= 0:
                continue
            # 高度按字号给足避免裁剪；宽度取 max(OCR框宽, 文字估算宽)，但绝不超过页面右边界
            text_h = max(height, int(ln.size_pt * EMU_PER_PT * tf_transform.scale * 1.25))
            est_w_pt = len(ln.text) * ln.size_pt * (0.95 if any('\u4e00' <= c <= '\u9fff' for c in ln.text) else 0.55)
            est_w = int(est_w_pt * EMU_PER_PT * tf_transform.scale)
            want_w = max(width, est_w)
            page_right = int(round(tf_transform.ox + tf_transform.page_w * EMU_PER_PT * tf_transform.scale))
            max_w = max(1, page_right - left)
            box_w = min(want_w, max_w)
            box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(box_w), Emu(text_h))
            box.name = "OCR " + box.name
            tf = box.text_frame
            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.margin_left = 0
            tf.margin_right = 0
            tf.margin_top = 0
            tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.TOP
            para = tf.paragraphs[0]
            para.line_spacing = 1.0
            para.space_before = Pt(0)
            para.space_after = Pt(0)
            masks = tuple(getattr(ln, "masked_spans", ()) or ())
            if masks:
                # 把已由原生文字层承担的彩色数字等子串拆成透明 run，
                # 避免白色 OCR 与其错位重叠形成白框/糊字。
                rest, pos = ln.text, 0
                pieces = []
                while rest:
                    found = [(rest.find(m), m) for m in masks if rest.find(m) >= 0]
                    if not found:
                        pieces.append((rest, False))
                        break
                    p, m = min(found, key=lambda t: t[0])
                    if p > 0:
                        pieces.append((rest[:p], False))
                    pieces.append((m, True))
                    rest = rest[p + len(m):]
            else:
                pieces = [(ln.text, False)]
            for text_part, transparent in pieces:
                if not text_part:
                    continue
                run = para.add_run()
                run.text = text_part
                font_name = map_font("", text_part)
                _set_run_font(
                    run, font_name, tf_transform.pt(ln.size_pt),
                    ln.bold, False, RGBColor(*ln.color),
                )
                if transparent:
                    try:
                        rPr = run._r.get_or_add_rPr()
                        solid = rPr.find(qn("a:solidFill"))
                        clr = solid.find(qn("a:srgbClr")) if solid is not None else None
                        if clr is not None:
                            alpha = OxmlElement("a:alpha")
                            alpha.set("val", "0")
                            clr.append(alpha)
                    except Exception:
                        pass
            added += 1
        except Exception as exc:
            logger.debug("OCR 文本框生成失败: %s", exc)
    return added


def _add_rendered_inline_rows(slide, rows, tf_transform: "Transform") -> int:
    """添加 inline 艺术字标题的高清渲染图（原字形，避免 OCR 错字）。"""
    import io
    added = 0
    for row in rows:
        try:
            l, t, w, h = tf_transform.rect(row.bbox)
            pic = slide.shapes.add_picture(io.BytesIO(row.data), Emu(l), Emu(t), Emu(w), Emu(h))
            pic.name = "RenderedInline " + pic.name
            added += 1
        except Exception as exc:
            logger.debug("inline 文字行渲染失败: %s", exc)
    return added


# ---------------------------------------------------------------------------
# 段落聚合：把 PDF 逐行文本还原成"整段"文本框 + 原生悬挂缩进项目符号
# ---------------------------------------------------------------------------

_BULLET_GLYPH_TEXTS = {"•", "○", "●", "□", "■", "✓", "√", "✗", "×", "◆", "►", "➢"}


def _is_symbol_span(s) -> bool:
    """识别项目符号 span。

    除 Wingdings/KingsoftConfetti 等符号字体外，Type3 字体导出的 PDF 会把
    '•'/'✓' 等符号也做成 Type3 字形（is_symbol_font 返回 False）。过去靠
    矢量字形轮廓显示这些符号，跳过字形轮廓后符号就消失了，必须按文本内容
    补判为项目符号，转成 PowerPoint 原生 a:buChar。
    """
    text = clean_text(s.text).strip()
    if not text:
        return False
    if is_symbol_font(s.font):
        return True
    # 独立项目符号行常用普通 Arial 的 '•'，或 Wingdings PUA（如 F070/F0D8）。
    # 旧逻辑只认符号字体/Type3，导致这类符号行无法与正文行融合，
    # 同一段的每一行最终都被拆成独立文本框。
    if text in _BULLET_GLYPH_TEXTS:
        return True
    if 0xF000 <= ord(text[0]) <= 0xF0FF:
        return True
    return (s.font or "").lower().startswith("type3") and text in _BULLET_GLYPH_TEXTS


def _line_symbol_span(line: TextLine):
    """返回该行首个符号 span（项目符号），没有则返回 None。"""
    for s in line.spans:
        if _is_symbol_span(s):
            return s
    return None


def _line_body_x(line: TextLine, symbol_span=None) -> float:
    """正文起始 x（跳过符号 span）。"""
    for s in line.spans:
        if s is symbol_span:
            continue
        if clean_text(s.text).strip():
            return s.bbox[0]
    return line.bbox[0]


def _set_hanging_indent(para, mar_left_pt: float, hang_pt: float) -> None:
    """设置段落悬挂缩进：marL = 文本起点，indent = -符号到文本的距离。"""
    p_pr = para._p.get_or_add_pPr()
    p_pr.set("marL", str(int(round(mar_left_pt * EMU_PER_PT))))
    p_pr.set("indent", str(int(round(-hang_pt * EMU_PER_PT))))


# PUA 符号 → PowerPoint 原生项目符号字符。
# 原生项目符号通过 a:pPr/a:buChar 定义，是 PowerPoint 的"项目符号"功能，
# 而不是把 ●/□ 当成普通文字塞进 run —— 后者无法在 PPT 里改项目符号样式。
_NATIVE_BULLET_MAP = {
    "●": "●", "○": "○", "□": "□", "■": "■",
    "•": "•", "✓": "✓", "√": "✓", "✗": "✗", "×": "✗",
    "►": "►", "◄": "◄", "→": "→", "♦": "♦", "♣": "♣",
    "♥": "♥", "♠": "♠", "☺": "☺", "☹": "☹", "✦": "✦",
    "▲": "▲", "☑": "☑",
}


# Wingdings 字体的 ASCII 字符 → 标准 Unicode 项目符号。
# WPS/PDF 常用 Wingdings 直接用可见 ASCII 码作为项目符号（不是 PUA 区），
# 例如 'p'=➢ 箭头、'Ø'=□ 方框、'ü'/'u'=✓ 勾选、'l'=◆ 菱形。
# 若不按字体映射，PowerPoint 会把它们显示成字母 p/u/l，项目符号彻底丢失。
_WINGDINGS_BULLET_MAP = {
    # 实测本 PDF：页眉/段落首 'p'(y≈95) 渲染为 □ 方框；正文框内 'Ø' 渲染为 ➢ 箭头
    "p": "□", "P": "□",
    "Ø": "➢", "ø": "➢", "§": "➢",
    "ü": "✓", "u": "✓", "v": "✓",
    "l": "◆",
    "n": "■", "s": "◆",
    "w": "✗", "x": "✗",
}


def _native_bullet_char(sym_text: str, font: str = "") -> str:
    """把符号 span 的文本转成 PowerPoint 原生项目符号字符。

    同时支持两类 PDF 符号编码：
    1) PUA 私用区（\\uf0xx）—— 由 clean_text 转成标准符号；
    2) Wingdings 字体的可见 ASCII（'p'/'Ø'/'ü'...）—— 按字体映射表转换。
    """
    t = clean_text(sym_text).strip()
    if not t:
        return "•"
    ch = t[0]
    if 0xF000 <= ord(ch) <= 0xF0FF:
        # PDF 常把 Wingdings 映射到 PUA：低字节就是原始 ASCII 键
        # （F070='p'→□，F0D8='Ø'→➢）
        mapped = _WINGDINGS_BULLET_MAP.get(chr(ord(ch) - 0xF000))
        if mapped:
            return mapped
    if font and is_symbol_font(font):
        # Wingdings/Webdings 用 ASCII 码编码符号，需按字体映射
        m = _WINGDINGS_BULLET_MAP.get(ch)
        if m:
            return m
    return _NATIVE_BULLET_MAP.get(ch, ch)


def _set_native_bullet(para, char: str, color_hex: Optional[str], size_pct: int = 100) -> None:
    """给段落设置 PowerPoint 原生项目符号（a:buFont/a:buChar/a:buClr/a:buSzPct）。

    这样符号是 PPT 的"项目符号"属性，可在 PowerPoint 里通过"开始→项目符号"
    直接修改样式，而不是不可编辑的普通文字字符。
    """
    p_pr = para._p.get_or_add_pPr()
    # 先移除已有项目符号定义，避免重复
    for tag in ("a:buNone", "a:buAutoNum", "a:buChar", "a:buFont", "a:buClr", "a:buSzPct"):
        for el in p_pr.findall(qn(tag)):
            p_pr.remove(el)

    elems = []
    if color_hex:
        bu_clr = OxmlElement("a:buClr")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", color_hex)
        bu_clr.append(srgb)
        elems.append(bu_clr)
    bu_sz = OxmlElement("a:buSzPct")
    bu_sz.set("val", str(int(max(25, min(400, size_pct)) * 1000)))
    elems.append(bu_sz)
    # 用 Arial 作为项目符号字体：● □ ✓ 等字形在 Arial/Segoe UI Symbol 中都有
    bu_font = OxmlElement("a:buFont")
    bu_font.set("typeface", "Arial")
    elems.append(bu_font)
    bu_char = OxmlElement("a:buChar")
    bu_char.set("char", char)
    elems.append(bu_char)

    # 按 OOXML schema 顺序插入：bu* 位于 lnSpc/spcBef/spcAft 之后、defRPr 之前
    insert_pos = len(p_pr)
    for idx, child in enumerate(p_pr):
        if child.tag.split("}")[-1] in ("tabLst", "defRPr", "extLst"):
            insert_pos = idx
            break
    for el in elems:
        p_pr.insert(insert_pos, el)
        insert_pos += 1


def _fuse_symbol_lines(lines: List[TextLine]) -> List[TextLine]:
    """融合"符号独占行"与紧邻的正文行。

    WPS 常把项目符号(\uf070/\uf0fc)输出成独立 line（只有符号、无正文），
    正文在紧邻的另一 line。若不融合，符号会单独成段、与文字分离。
    这里把符号 span 并入其右侧/同一 y 高度的最近正文行。
    """
    if len(lines) < 2:
        return lines

    def is_symbol_only(ln: TextLine) -> bool:
        meaningful = [s for s in ln.spans if clean_text(s.text).strip()]
        return bool(meaningful) and all(_is_symbol_span(s) for s in meaningful)

    # 1) 为每个符号独占行找最近的正文行（y 最接近、正文起点在符号右侧）
    sym_lines = [i for i, ln in enumerate(lines) if is_symbol_only(ln)]
    merge_map: Dict[int, int] = {}   # 符号行idx -> 目标正文行idx
    for i in sym_lines:
        sym = _line_symbol_span(lines[i])
        sym_cy = (lines[i].bbox[1] + lines[i].bbox[3]) / 2.0
        sym_cx = (lines[i].bbox[0] + lines[i].bbox[2]) / 2.0
        best, best_d = -1, 1e9
        for j, cand in enumerate(lines):
            if j == i or is_symbol_only(cand):
                continue
            cy = (cand.bbox[1] + cand.bbox[3]) / 2.0
            dy = abs(cy - sym_cy)
            if dy > cand.max_size * 1.5:
                continue
            if cand.bbox[0] < sym_cx - cand.max_size * 0.3:
                continue  # 正文应在符号右侧
            if cand.bbox[0] > sym_cx + cand.max_size * 3.0:
                continue  # 正文不能离符号太远，否则会误配到同一 y 上的图表标签
            if dy < best_d:
                best_d, best = dy, j
        if best >= 0:
            merge_map[i] = best

    # 2) 重建：正文行吸收属于它的符号 span
    absorbed: Dict[int, List] = {}
    for si, ti in merge_map.items():
        absorbed.setdefault(ti, []).extend(
            [s for s in lines[si].spans if clean_text(s.text).strip()]
        )
    symbol_idxs = set(merge_map.keys())
    result: List[TextLine] = []
    for j, ln in enumerate(lines):
        if j in symbol_idxs:
            continue  # 符号行已并入正文行
        extra = absorbed.get(j, [])
        if extra:
            merged = TextLine(
                bbox=(min([ln.bbox[0]] + [s.bbox[0] for s in extra]),
                      min([ln.bbox[1]] + [s.bbox[1] for s in extra]),
                      max([ln.bbox[2]] + [s.bbox[2] for s in extra]),
                      max([ln.bbox[3]] + [s.bbox[3] for s in extra])),
                spans=extra + list(ln.spans),
                dir=ln.dir,
            )
            result.append(merged)
        else:
            result.append(ln)

    result.sort(key=lambda l: (l.bbox[1], l.bbox[0]))
    return result


def _dedupe_char_lines(lines: List[TextLine]) -> List[TextLine]:
    """删除“整行合并文本”同时存在的逐字独立行。

    WPS 把 Type3 字体导出的某些页面（如某些结语页文档）会生成两组重复文字层：
    1) 每条横幅文字的完整行（正确文本）；
    2) 每个字符一个独立行（含散落的 '2' '0' '2' '3'、'湖' '北' 等）。
    两组都渲染会在 PowerPoint 里形成黑底重影、数字乱序。这里按“字符行完全落在
    完整行 bbox 内且按 x 拼接后与完整行高度相似”识别并删除逐字行。
    """
    if len(lines) < 8:
        return lines

    wide_lines = []
    for idx, ln in enumerate(lines):
        text = "".join(_span_text(s) for s in ln.spans).strip()
        if len(text) >= 4 and (ln.bbox[2] - ln.bbox[0]) >= 90:
            wide_lines.append((idx, ln, text))
    if not wide_lines:
        return lines

    drop: set[int] = set()
    for widx, wln, wtext in wide_lines:
        wx0, wy0, wx1, wy1 = wln.bbox
        chars = []
        for j, ln in enumerate(lines):
            if j == widx or j in drop:
                continue
            text = "".join(_span_text(s) for s in ln.spans).strip()
            # 逐字行偶尔会被聚成 3~5 字的小组（如「新\n展\n局」），
            # 只要它们落在整行 bbox 内且拼接后与整行相似，就一并删除。
            if len(text) > 6:
                continue
            cx = (ln.bbox[0] + ln.bbox[2]) / 2.0
            cy = (ln.bbox[1] + ln.bbox[3]) / 2.0
            if wx0 - 3 <= cx <= wx1 + 3 and wy0 - 3 <= cy <= wy1 + 3:
                chars.append((j, ln.bbox[0], text))
        if len(chars) < 5:
            continue
        chars.sort(key=lambda item: item[1])
        joined = "".join(item[2] for item in chars)
        a = re.sub(r"\s+", "", wtext)
        b = re.sub(r"\s+", "", joined)
        if not a or not b:
            continue
        if SequenceMatcher(None, a, b).ratio() >= 0.55:
            drop.update(item[0] for item in chars)

    if not drop:
        return lines
    return [ln for i, ln in enumerate(lines) if i not in drop]


def _is_ordinal_prefix(head: str) -> bool:
    """判断文本开头是否是序号/编号前缀（①②、⒈、1.、(1)、一、等）。

    这类前缀与后面的正文属于同一语义单元，之间的空隙是排版留白而非
    "多个独立标签的分隔"，绝不能在空隙处切开。
    """
    t = (head or "").strip()
    if not t:
        return False
    # 带圈数字 ①-⑳、带括号数字 ⑴-⒇、带点数字 ⒈-⒛
    c0 = t[0]
    if 0x2460 <= ord(c0) <= 0x2473:      # ①-⑳
        return True
    if 0x2474 <= ord(c0) <= 0x2487:      # ⑴-⒇
        return True
    if 0x2488 <= ord(c0) <= 0x249B:      # ⒈-⒛
        return True
    # 纯阿拉伯数字 + 分隔符：1. / 1、 / 1) / (1)
    i = 0
    if c0 in "(（":
        i = 1
    j = i
    while j < len(t) and t[j].isdigit():
        j += 1
    if j > i and j < len(t) and t[j] in ".)）。、:：":
        return True
    # 中文数字 + 、：一、 / 二、
    if len(t) >= 2 and t[0] in "一二三四五六七八九十" and t[1] in "、.．":
        return True
    return False


def _split_wide_gap_spans(lines: List[TextLine]) -> List[TextLine]:
    """按字符间隙把一个 span 拆成多个独立文本行。

    PDF 常把同一行上相隔较远的多个独立标签合并成一个 span（表头尤其常见，
    如某文档 p27 的 "存量用户数量片区负责人对应工程师"，三段间各有 7pt 空隙）。
    若不拆开，整段会挤在一个窄文本框里互相重叠。

    判据：相邻字符 x 间隙 > 0.55×字号（正常字间距约 0.1pt），且在整行中
    间隙足够大（≥ 4pt）。只对带 char_bboxes 的 span 生效。
    """
    from .analyzer import Span

    result: List[TextLine] = []
    for ln in lines:
        new_spans: List = []
        changed = False
        for sp in ln.spans:
            cb = getattr(sp, "char_bboxes", None)
            txt = sp.text or ""
            if not cb or len(cb) != len(txt) or len(txt) < 4:
                new_spans.append(sp)
                continue
            # 找切点：相邻字符间隙 > 0.55 字号
            thr = max(4.0, float(sp.size) * 0.55)
            cuts: List[int] = []
            for i in range(1, len(cb)):
                gap = cb[i][0] - cb[i - 1][2]
                if gap > thr:
                    # 序号/编号前缀（①②、1.、(1)、一、等）与其后正文是同一语义
                    # 单元，中间的空隙只是排版留白，不能拆开。
                    # 否则 "②模板材料标准化输出" 会被切成 "②" + "模板材料标准化输出"
                    # 两行 → 输出成"符号独占一段 + 正文另起一段"，视觉上编号独自
                    # 掉到上一行（某类文档 p25 这类卡片的 ②③④ 就是这样错位的）。
                    if _is_ordinal_prefix(txt[:i]):
                        continue
                    cuts.append(i)
            if not cuts:
                new_spans.append(sp)
                continue
            changed = True
            # 按切点分段，每段生成一个独立 Span / TextLine
            bounds = [0] + cuts + [len(txt)]
            for a, b in zip(bounds[:-1], bounds[1:]):
                seg_text = txt[a:b]
                if not seg_text.strip():
                    continue
                seg_bbox = (
                    cb[a][0], min(cb[k][1] for k in range(a, b)),
                    cb[b - 1][2], max(cb[k][3] for k in range(a, b)),
                )
                new_spans.append(Span(
                    text=seg_text, bbox=seg_bbox, size=sp.size, font=sp.font,
                    color=sp.color, flags=sp.flags, line_dir=sp.line_dir,
                    char_bboxes=cb[a:b],
                ))
        if not changed:
            result.append(ln)
            continue
        # 每个拆分出的 span 作为独立 TextLine，保证各自按真实 x 落位
        for sp in new_spans:
            result.append(TextLine(bbox=sp.bbox, spans=[sp], dir=ln.dir))
    result.sort(key=lambda l: (l.bbox[1], l.bbox[0]))
    return result


def _render_page_bg(page: fitz.Page):
    """低分辨率渲染整页，用于判断文字背后的实际底色（红条/深色块可能是图片）。"""
    try:
        return page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
    except Exception:
        return None


def _bg_is_dark(pix, x: float, y: float) -> bool:
    if pix is None:
        return False
    xi, yi = int(x), int(y)
    if xi < 0 or yi < 0 or xi >= pix.width or yi >= pix.height:
        return False
    try:
        off = yi * pix.stride + xi * pix.n
        r, g, b = pix.samples[off], pix.samples[off + 1], pix.samples[off + 2]
    except Exception:
        return False
    return (0.299 * r + 0.587 * g + 0.114 * b) < 105


def _add_paragraphs(
    slide,
    lines: List[TextLine],
    tf_transform: Transform,
) -> int:
    """把一段连续文本行聚合渲染为一个原生文本框（多行=多段），处理项目符号悬挂缩进。

    lines 必须已按 y 排序且过滤掉表格/水印行。返回添加的文本框数。
    """
    if not lines:
        return 0

    # ---- 0. 先融合"符号独占行"与正文行，并删除重复的逐字行 ----
    lines = _dedupe_char_lines(lines)
    # PDF 常把同一行上相隔较远的多个独立表头合并成一个 span
    # （如 p27 "存量用户数量片区负责人对应工程师"，三段间各有 7pt 空隙），
    # 若不拆开，整段会挤在一个窄文本框里互相重叠。按字符间隙拆成多个行。
    lines = _split_wide_gap_spans(lines)
    lines = _fuse_symbol_lines(lines)

    # ---- 1. 分组：按"同一栏 + 垂直连续"聚成段落 ----
    # 旧实现只比较排序后相邻的两行，遇到多栏并排的版面就会崩：
    # 某文档 p9 是四栏布局，按 (y, x) 排序后 各栏的行交错排列，
    # "上一行"几乎总是另一栏的行 → 左边缘差得远 → 每行各自成组，
    # 结果一页 64 个单行文本框（本应是十几段）。
    #
    # 正确做法：不依赖相邻关系，而是给每一行找"它正上方、且属于同一栏"的
    # 那一行并连边，最后用并查集取连通分量。判断"同一栏"用横向关系：
    #   - 左右区间有实质重叠，或
    #   - 右边缘对齐（同栏自动换行的强信号，某文档 p9 各行右缘都=239.3），或
    #   - 左边缘对齐 / 缩进续行（首行顶格、续行缩进）
    # 多栏之间是空白分隔，横向不重叠，因此不会被误连。
    def _group_x(ln: TextLine) -> float:
        sym = _line_symbol_span(ln)
        return _line_body_x(ln, sym) if sym is not None else float(ln.bbox[0])

    def _same_column(a: TextLine, b: TextLine, size: float) -> bool:
        """两行是否属于同一栏（可视为同段续行）。"""
        ax0, _, ax1, _ = a.bbox
        bx0, _, bx1, _ = b.bbox
        aw, bw = max(1.0, ax1 - ax0), max(1.0, bx1 - bx0)
        overlap = min(ax1, bx1) - max(ax0, bx0)
        # 重叠占较窄一行的比例
        ov_ratio = (overlap / min(aw, bw)) if overlap > 0 else 0.0
        if ov_ratio >= 0.25:
            # 但"小标签完全落在长行内部"不能算同栏：
            # 某文档 p29 正文行 x=52..352，下方"痛点"只有 24pt 宽且整体在
            # 正文行的中段（x=80..104）→ 重叠比例 100%，曾被误并入正文段落，
            # 变成正文文本框里多出来的两个段落，视觉上"痛点/举措"竖着堆在
            # 正文左下角。这类短行是独立标签，必须单独成框。
            if min(aw, bw) / max(aw, bw) >= 0.35:
                return True
            # 短行若与长行左缘或右缘对齐，仍属同栏（项目符号续行等）
            if (abs(_group_x(a) - _group_x(b)) <= max(size * 1.2, 8.0)
                    or abs(ax1 - bx1) <= 3.0):
                return True
            return False
        if abs(ax1 - bx1) <= 3.0:           # 右边缘对齐 → 同栏换行
            return True
        if abs(_group_x(a) - _group_x(b)) <= max(size * 1.2, 8.0):
            return True                     # 左边缘/正文起点对齐
        # 缩进续行：首行顶格、当前行缩进不超过 2.5 字号
        left_a, left_b = _group_x(a), _group_x(b)
        if 0 < left_b - left_a <= size * 2.5 and abs(ax1 - bx1) <= max(size * 3, 20):
            return True
        return False

    def _linked(prev: TextLine, cur: TextLine) -> bool:
        """cur 是否紧接在 prev 下方、可并入同一段。"""
        size = max(prev.max_size, cur.max_size)
        if abs(prev.max_size - cur.max_size) >= 1.2:
            return False
        # 本行自带项目符号 → 是新条目，另起一段
        if _line_symbol_span(cur) is not None:
            return False
        gap_y = cur.bbox[1] - prev.bbox[3]
        if gap_y > size * 0.9:
            return False
        if (cur.bbox[1] - prev.bbox[1]) > size * 2.2:
            return False
        return _same_column(prev, cur, size)

    # 并查集：为每行找正上方最近的、同栏且连续的一行
    n = len(lines)
    parent = list(range(n))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    order = sorted(range(n), key=lambda i: lines[i].bbox[1])
    for pos in range(1, len(order)):
        i = order[pos]
        cur = lines[i]
        # 从近到远向上找第一个可连接的行
        for back in range(pos - 1, -1, -1):
            j = order[back]
            prev = lines[j]
            if prev.bbox[1] < cur.bbox[1] - max(cur.max_size, prev.max_size) * 2.6:
                break               # 再往上太远，停止
            if _linked(prev, cur):
                union(j, i)
                break

    buckets: Dict[int, List[TextLine]] = {}
    for i in range(n):
        buckets.setdefault(find(i), []).append(lines[i])
    groups: List[List[TextLine]] = []
    for _, g in buckets.items():
        g.sort(key=lambda ln: (ln.bbox[1], ln.bbox[0]))
        groups.append(g)
    # 按组的纵向位置排序，保证输出顺序与阅读顺序一致
    groups.sort(key=lambda g: (g[0].bbox[1], g[0].bbox[0]))

    added = 0
    for grp in groups:
        first = grp[0]
        sym = _line_symbol_span(first)
        body_x = _line_body_x(first, sym)

        x0 = min(ln.bbox[0] for ln in grp)
        y0 = min(ln.bbox[1] for ln in grp)
        x1 = max(ln.bbox[2] for ln in grp)
        y1 = max(ln.bbox[3] for ln in grp)

        left, top, width, height = tf_transform.rect((x0, y0, x1, y1))
        if width <= 0 or height <= 0:
            continue

        # 高度补偿：多行文本需要足够高度，避免被截断
        box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(int(height * 1.05) + Emu(20000)))
        tf = box.text_frame
        tf.word_wrap = False
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP

        # 悬挂缩进参数（相对文本框左缘，pt）
        if sym is not None:
            hang_pt = max(6.0, (body_x - sym.bbox[2]))
            mar_left_pt = max(0.0, body_x - x0)
        else:
            hang_pt = 0.0
            mar_left_pt = 0.0

        # 每行一个 paragraph
        for li, line in enumerate(grp):
            para = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
            para.alignment = PP_ALIGN.LEFT
            # 行距必须还原 PDF 的原始基线间距。旧版一律 line_spacing=1.0
            # （=字号的100%），当源文档行距明显大于字号（如某类文档 p3 的
            # 25pt 行距/14pt 字）时会把多行挤在一起，看起来像文字重叠。
            if li + 1 < len(grp):
                pitch = grp[li + 1].bbox[1] - line.bbox[1]
            else:
                pitch = line.bbox[3] - line.bbox[1]
            if pitch > 1:
                para.line_spacing = Pt(max(float(pitch), line.max_size * 1.05))
            else:
                para.line_spacing = 1.0
            para.space_before = Pt(0)
            para.space_after = Pt(0)

            # 每行独立判断项目符号：带符号的行用 PowerPoint 原生 a:buChar
            line_sym = _line_symbol_span(line)
            if line_sym is not None:
                line_body_x = _line_body_x(line, line_sym)
                line_hang = max(6.0, line_body_x - line_sym.bbox[2])
                line_mar = max(0.0, line_body_x - x0)
                _set_hanging_indent(para, line_mar, line_hang)
                sym_char = _native_bullet_char(line_sym.text, line_sym.font)
                sym_r, sym_g, sym_b = int_to_rgb(line_sym.color, (192, 0, 0))
                _set_native_bullet(para, sym_char, "%02X%02X%02X" % (sym_r, sym_g, sym_b))

            for s in line.spans:
                # 符号 span 已转为原生项目符号，不再作为普通文字输出
                if s is line_sym:
                    continue
                text = _span_text(s)
                if not text:
                    continue
                run = para.add_run()
                run.text = text
                size_pt = tf_transform.pt(s.size)
                font_name = _span_font_name(s, text)
                r, g, b = int_to_rgb(s.color, (0, 0, 0))
                _set_run_font(run, font_name, size_pt, s.bold, s.italic, RGBColor(r, g, b))
        added += 1

    return added


# ---------------------------------------------------------------------------
# 表格：原生 PPT 表格
# ---------------------------------------------------------------------------

def _hex(color_int: Optional[int]) -> str:
    r, g, b = int_to_rgb(color_int, (0, 0, 0))
    return "%02X%02X%02X" % (r, g, b)


def _set_cell_borders(cell_shape, color_hex: str, width_pt: float) -> None:
    """给单元格四边设置实线边框（OOXML 级别，按规范顺序 lnL/lnR/lnT/lnB）。"""
    tc_pr = cell_shape._tc.get_or_add_tcPr()
    width_emu = max(1, int(round(max(0.1, float(width_pt)) * EMU_PER_PT)))
    canon = ("a:lnL", "a:lnR", "a:lnT", "a:lnB")
    for tag in canon:
        existing = tc_pr.find(qn(tag))
        if existing is not None:
            tc_pr.remove(existing)
    for idx, tag in enumerate(canon):
        line = OxmlElement(tag)
        line.set("w", str(width_emu))
        solid = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", color_hex)
        solid.append(srgb)
        line.append(solid)
        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
        line.append(dash)
        tc_pr.insert(idx, line)


def OxmlElement(tag: str):
    from pptx.oxml.xmlchemy import OxmlElement as _OE
    return _OE(tag)


def _cluster_values(values: Sequence[float], tol: float = 3.0) -> List[float]:
    """把相近的浮点坐标聚类为单一代表值（已排序）——用于表格行/列边界。"""
    if not values:
        return []
    vals = sorted(float(v) for v in values)
    clusters = [[vals[0]]]
    for v in vals[1:]:
        if v - clusters[-1][-1] <= tol:
            clusters[-1].append(v)
        else:
            clusters.append([v])
    return [sum(c) / len(c) for c in clusters]


def _set_cell_border_edges(cell_shape, edges: Dict[str, bool], color_hex: str, width_pt: float) -> None:
    """逐边设置单元格边框；edges 中 False 的边设为 noFill（实现合并单元格视觉）。

    ⚠ OOXML 规定 a:tcPr 子元素必须严格按 lnL, lnR, lnT, lnB, ... 的先后排列。
    旧实现统一 insert(0) 插入，最终顺序变成 lnB, lnT, lnR, lnL —— 不合规。
    PowerPoint 容错能显示，但严格的预览器/渲染器会整段丢弃 tcPr，
    导致 solidFill（表头红底）一起消失，白字落在白底上 → 「表头整行不见了」。
    因此这里按规范顺序构造，并把已有 fill 保留在最后。
    """
    tc_pr = cell_shape._tc.get_or_add_tcPr()
    width_emu = max(1, int(round(max(0.1, float(width_pt)) * EMU_PER_PT)))
    canon = ("a:lnL", "a:lnR", "a:lnT", "a:lnB")
    for tag in canon:
        existing = tc_pr.find(qn(tag))
        if existing is not None:
            tc_pr.remove(existing)

    # 逐个按规范顺序插入到最前面（lnL 最前，lnB 最后）
    for idx, tag in enumerate(canon):
        line = OxmlElement(tag)
        line.set("w", str(width_emu))
        if edges.get(tag, False):
            solid = OxmlElement("a:solidFill")
            srgb = OxmlElement("a:srgbClr")
            srgb.set("val", color_hex)
            solid.append(srgb)
            line.append(solid)
            dash = OxmlElement("a:prstDash")
            dash.set("val", "solid")
            line.append(dash)
        else:
            line.append(OxmlElement("a:noFill"))
        tc_pr.insert(idx, line)


def _detect_table_grids(page: fitz.Page) -> List[Dict]:
    """从矢量线检测表格网格（不依赖 find_tables——水印会骗过它）。

    返回每个表格的描述：x_lines(列边界), y_lines(行边界), h_edges, v_edges。
    算法：从 get_drawings 提取细横矩形(横线)与细竖矩形(竖线)，按 x 覆盖范围
    聚成若干表格组，再对每组把横线 y 聚类成行边界、竖线 x 聚类成列边界。
    """
    page_area = max(1.0, page.rect.width * page.rect.height)
    hlines: List[Tuple[float, float, float]] = []  # (y_center, x0, x1)
    vlines: List[Tuple[float, float, float]] = []  # (x_center, y0, y1)
    for d in page.get_drawings():
        r = fitz.Rect(d.get("rect"))
        if r.is_empty or rect_area(r) / page_area > 0.85:
            continue
        w, h = r.width, r.height
        # 只接受接近水平/垂直的细长矩形（表格线）；斜线/水印不算
        if h <= 2.5 and w >= 12 and h < w:
            hlines.append(((r.y0 + r.y1) / 2.0, r.x0, r.x1))
        elif w <= 2.5 and h >= 12 and w < h:
            vlines.append(((r.x0 + r.x1) / 2.0, r.y0, r.y1))
    if len(hlines) < 2 or len(vlines) < 2:
        return []

    # 把横线按 x 覆盖区间分组：区间大量重叠者归为同一张表
    groups: List[Dict] = []
    for hl in sorted(hlines, key=lambda t: (t[1], t[0])):
        placed = False
        hx0, hx1 = hl[1], hl[2]
        for g in groups:
            overlap = min(hx1, g["x1"]) - max(hx0, g["x0"])
            span = min(hx1 - hx0, g["x1"] - g["x0"])
            if span > 0 and overlap > 0.5 * span:
                g["x0"] = min(g["x0"], hx0)
                g["x1"] = max(g["x1"], hx1)
                g["h"].append(hl)
                placed = True
                break
        if not placed:
            groups.append({"x0": hx0, "x1": hx1, "h": [hl]})

    grids: List[Dict] = []
    for g in groups:
        gh = g["h"]
        # 属于该表 x 范围的竖线
        gv = [v for v in vlines if g["x0"] - 3 <= v[0] <= g["x1"] + 3]
        if len(gh) < 2 or len(gv) < 2:
            continue
        # 关键：一张表里若存在"大 y 间隙"（远大于普通行距），通常是上下两张
        # 列结构不同的表被横线 x 覆盖重叠误聚成一组（某类文档 p40 的
        # "商户市场目标" + "营销评价体系"）。若整段用统一 xs 建表，上半表
        # 的列边界套不上 → 过度合并成巨型空单元格、框线全丢。
        # 判据：间隙 > max(40pt, 3×中位行距) 且间隙处无竖线跨越（上下表断开）。
        # 满足则按间隙拆成两段，各自只用覆盖本段的竖线重算列边界。
        ys_all = _cluster_values([h[0] for h in gh], tol=3.0)
        if len(ys_all) >= 3:
            gaps = [ys_all[k + 1] - ys_all[k] for k in range(len(ys_all) - 1)]
            med_gap = sorted(gaps)[len(gaps) // 2]
            split_at = None
            for k, gp in enumerate(gaps):
                if gp <= max(40.0, 3.0 * med_gap):
                    continue
                y_top, y_bot = ys_all[k], ys_all[k + 1]
                # 间隙处若有竖线跨越，说明是同表内的跨行单元格，不拆
                crossing = [v for v in gv if v[1] <= y_top + 3 and v[2] >= y_bot - 3]
                if not crossing:
                    split_at = (y_top + y_bot) / 2.0
                    break
        else:
            split_at = None

        segs = []
        if split_at is not None:
            segs = [(ys_all[0], split_at), (split_at, ys_all[-1])]
        else:
            segs = [(None, None)]

        for (y0, y1) in segs:
            if y0 is None:
                seg_gh, seg_gv = gh, gv
            else:
                seg_gh = [h for h in gh if y0 - 2 <= h[0] <= y1 + 2]
                seg_gv = [v for v in gv if v[1] >= y0 - 2 and v[2] <= y1 + 2]
            if len(seg_gh) < 2 or len(seg_gv) < 2:
                continue
            xs = _cluster_values([v[0] for v in seg_gv], tol=3.0)
            ys = _cluster_values([h[0] for h in seg_gh], tol=3.0)
            if len(xs) < 2 or len(ys) < 2:
                continue
            tw, th = xs[-1] - xs[0], ys[-1] - ys[0]
            if tw < 30 or th < 20:
                continue
            if tw * th > 0.9 * page_area:
                continue
            grids.append({
                "x_lines": xs, "y_lines": ys,
                "h": seg_gh, "v": seg_gv,
                "bbox": fitz.Rect(xs[0], ys[0], xs[-1], ys[-1]),
            })
    return grids


def _detect_filled_header_tables(page: fitz.Page) -> List[Dict]:
    """识别"只有实色表头、正文无网格线"的视觉表格（某文档 p10 这类）。

    WPS 常把表头做成一组相连的红色矩形，正文只用对齐的文字排版，
    get_drawings() 里找不到细线，_detect_table_grids() 因此返回空。
    这里用相连表头色块确定列边界，用正文文字行聚类确定行边界，
    重建为原生 PPT 表格；正文的隐含网格只用于分格，不画可见边框。
    """
    page_area = max(1.0, page.rect.width * page.rect.height)
    rects: List[fitz.Rect] = []
    for dr in page.get_drawings():
        items = dr.get("items") or []
        if len(items) != 1 or items[0][0] != "re":
            continue
        fo = dr.get("fill_opacity")
        if fo is not None and float(fo or 1) < 0.9:
            continue
        fill = dr.get("fill")
        if not fill or len(fill) < 3:
            continue
        r = fitz.Rect(dr.get("rect") or (0, 0, 0, 0))
        if r.width < 20 or r.height < 12 or rect_area(r) > 0.5 * page_area:
            continue
        fr, fg, fb = (float(fill[0]), float(fill[1]), float(fill[2]))
        is_header = (fr > 0.5 and fg < 0.25 and fb < 0.25) or (
            fb > 0.35 and fr < 0.2 and fg < 0.25
        )
        if is_header:
            rects.append(r)
    if len(rects) < 3:
        return []

    # 相连色块并查集：x 相邻/重叠且 y 相接/重叠视为同一张表的表头
    parent = list(range(len(rects)))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    for a in range(len(rects)):
        for b in range(a + 1, len(rects)):
            r1, r2 = rects[a], rects[b]
            x_touch = r1.x0 - 3 <= r2.x1 and r2.x0 - 3 <= r1.x1
            y_touch = r1.y0 - 3 <= r2.y1 and r2.y0 - 3 <= r1.y1
            if x_touch and y_touch:
                union(a, b)

    comps: Dict[int, List[fitz.Rect]] = {}
    for i, r in enumerate(rects):
        comps.setdefault(find(i), []).append(r)

    grids: List[Dict] = []
    for members in comps.values():
        if len(members) < 3:
            continue
        union_rect = fitz.Rect(members[0])
        for r in members[1:]:
            union_rect |= r
        if union_rect.width < 200 or not (18 <= union_rect.height <= 140):
            continue
        xs = _cluster_values(
            [v for r in members for v in (r.x0, r.x1)], tol=3.0
        )
        ys = _cluster_values(
            [v for r in members for v in (r.y0, r.y1)], tol=3.0
        )
        if len(xs) < 4 or len(ys) < 2:
            continue

        # 表头下方的对齐文字行 → 正文行中心
        body_rects: List[fitz.Rect] = []
        for block in page.get_text("dict").get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                txt = "".join(sp.get("text", "") for sp in line.get("spans", []))
                if not txt.strip() or "lisp" in txt.lower() or "2026-" in txt:
                    continue
                size = max((float(sp.get("size", 10) or 10) for sp in line.get("spans", [])), default=10)
                if size > 20:
                    continue
                r = fitz.Rect(line["bbox"])
                cx, cy = (r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0
                if cy <= union_rect.y1 + 2:
                    continue
                if not (union_rect.x0 - 4 <= cx <= union_rect.x1 + 4):
                    continue
                if r.width > union_rect.width * 0.85:
                    continue
                body_rects.append(r)
        if len(body_rects) < 4:
            continue
        body_rects.sort(key=lambda r: (r.y0 + r.y1) / 2.0)
        centers = [(r.y0 + r.y1) / 2.0 for r in body_rects]
        heights = sorted(r.height for r in body_rects)
        med_h = heights[len(heights) // 2]
        tol = max(6.0, 0.7 * med_h)
        row_centers: List[float] = []
        for cy in centers:
            if not row_centers or cy - row_centers[-1] > tol:
                row_centers.append(cy)
        if len(row_centers) < 3:
            continue
        pitches = sorted(row_centers[k + 1] - row_centers[k] for k in range(len(row_centers) - 1))
        pitch = pitches[len(pitches) // 2]
        bottom = min(page.rect.height - 2.0, row_centers[-1] + pitch * 0.55)
        y_lines = list(ys) + [
            (row_centers[k] + row_centers[k + 1]) / 2.0
            for k in range(len(row_centers) - 1)
        ] + [bottom]
        y_lines = sorted(_cluster_values(y_lines, tol=3.0))

        real_y = {round(v, 1) for v in ys}
        h_segs = [(y, union_rect.x0, union_rect.x1) for y in y_lines]
        implied_y = {
            round(y, 1) for y in y_lines
            if y > union_rect.y1 - 2 and round(y, 1) not in real_y
        }
        v_segs: List[Tuple[float, float, float]] = []
        implied_v: List[Tuple[float, float, float]] = []
        for x in xs:
            segs = [
                (r.y0, r.y1) for r in members
                if abs(r.x0 - x) <= 3 or abs(r.x1 - x) <= 3
            ]
            if not segs:
                continue
            y0, y1 = min(s[0] for s in segs), max(s[1] for s in segs)
            v_segs.append((x, y0, y1))
            if y1 < bottom - 2:
                v_segs.append((x, y1, bottom))
                implied_v.append((x, y1, bottom))

        grids.append({
            "x_lines": xs,
            "y_lines": y_lines,
            "h": h_segs,
            "v": v_segs,
            "bbox": fitz.Rect(union_rect.x0, ys[0], union_rect.x1, y_lines[-1]),
            "implied_y": implied_y,
            "implied_v": implied_v,
            "synthetic": True,
        })
    return grids


def _grid_filled_header_rects(page: fitz.Page, grid: Dict) -> List[fitz.Rect]:
    """找出紧贴某个矢量网格顶部、且 x 边界与网格列对齐的实色表头色块。

    场景（某文档 p27）：正文用矢量网格线，但表头只画成一排红色矩形，且这排
    矩形在网格 y0 之上。_detect_table_grids 只捕获正文（y0 从表头下沿开始），
    _detect_filled_header_tables 生成的含表头表格又因与正文网格重叠>50% 被
    去重丢弃 → 表头行游离在表格外，红底丢失、文字退化成浮动文本框。
    这里把这些色块挖出来，供网格扩展用。
    """
    xs = grid.get("x_lines") or []
    ys = grid.get("y_lines") or []
    if len(xs) < 3 or not ys:
        return []
    top = min(ys)
    out: List[fitz.Rect] = []
    for dr in page.get_drawings():
        items = dr.get("items") or []
        if len(items) != 1 or items[0][0] != "re":
            continue
        fo = dr.get("fill_opacity")
        if fo is not None and float(fo or 1) < 0.9:
            continue
        fc = dr.get("fill")
        if not fc or len(fc) < 3:
            continue
        r = fitz.Rect(dr.get("rect") or (0, 0, 0, 0))
        if r.width < 8 or r.height < 8:
            continue
        fr, fg, fb = float(fc[0]), float(fc[1]), float(fc[2])
        is_header = (fr > 0.5 and fg < 0.25 and fb < 0.25) or (
            fb > 0.35 and fr < 0.2 and fg < 0.25
        )
        if not is_header:
            continue
        # 色块底边必须紧贴网格顶边
        if abs(r.y1 - top) > 3.5:
            continue
        # 色块左右边界要对齐网格竖线（允许 0.5pt 浮点误差）
        if min(abs(r.x0 - x) for x in xs) > 3.5:
            continue
        if min(abs(r.x1 - x) for x in xs) > 3.5:
            continue
        out.append(r)
    return out


def _all_table_grids(page: fitz.Page) -> List[Dict]:
    """合并两种检测：矢量网格线 + 实色表头的无网格表格（去重）。"""
    grids = _detect_table_grids(page)
    # 正文有网格线、表头只有色块的情况：把正上方的表头色块行并入网格顶部，
    # 否则表头会退化成浮动文本框并丢掉底色（某文档 p27）。
    for grid in grids:
        hdr = _grid_filled_header_rects(page, grid)
        if len(hdr) < 2:
            continue
        hy0 = min(r.y0 for r in hdr)
        hy1 = max(r.y1 for r in hdr)
        y0 = min(grid["y_lines"])
        if not (6 <= hy1 - hy0 <= 60) or hy0 >= y0 - 3.5:
            continue
        grid["y_lines"] = [hy0] + list(grid["y_lines"])
        gb = grid["bbox"]
        grid["bbox"] = fitz.Rect(gb.x0, hy0, gb.x1, gb.y1)
        # 表头行的横线：顶边 + 与正文相接的底边
        extra_h = [(hy0, gb.x0, gb.x1)]
        if all(abs(h[0] - hy1) > 3.5 for h in grid.get("h", [])):
            extra_h.append((hy1, gb.x0, gb.x1))
        grid["h"] = extra_h + list(grid.get("h", []))
        # 表头行的竖线：按色块边界（并查聚类，避免浮点重复）
        hxs = _cluster_values(
            [v for r in hdr for v in (r.x0, r.x1)], tol=3.0
        )
        grid["v"] = [(x, hy0, hy1) for x in hxs] + list(grid.get("v", []))
    for g in _detect_filled_header_tables(page):
        gb = g["bbox"]
        ga = max(1.0, rect_area(gb))
        if any(
            rect_area((gb & old["bbox"])) > 0.5 * min(ga, max(1.0, rect_area(old["bbox"])))
            for old in grids
        ):
            continue
        grids.append(g)
    return grids


def _merge_cells_from_lines(table, xs, ys, gh, gv) -> Dict[Tuple[int, int], Tuple[int, int]]:
    """依据 PDF 矢量线结构真正合并单元格。

    原理：若两相邻单元格之间没有分隔线，它们在原文档中就是一个合并单元格。
    用并查集把"无分隔线相邻"的单元格连通，再对每组调用 PPT 的 cell.merge()。
    返回 {物理单元格(j,i): 合并组左上角(r0,c0)} 映射。
    """
    rows, cols = len(ys) - 1, len(xs) - 1
    if rows <= 0 or cols <= 0:
        return {}
    parent = list(range(rows * cols))

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[rb] = ra

    def h_cover(y, x0, x1):
        for hl in gh:
            if abs(hl[0] - y) <= 3.5 and min(hl[2], x1) - max(hl[1], x0) >= 0.6 * (x1 - x0):
                return True
        return False

    def v_cover(x, y0, y1):
        for vl in gv:
            if abs(vl[0] - x) <= 3.5 and min(vl[2], y1) - max(vl[1], y0) >= 0.6 * (y1 - y0):
                return True
        return False

    # 上下相邻无横线 → 纵向合并
    for j in range(1, rows):
        for i in range(cols):
            if not h_cover(ys[j], xs[i], xs[i + 1]):
                union((j - 1) * cols + i, j * cols + i)
    # 左右相邻无竖线 → 横向合并
    for i in range(1, cols):
        for j in range(rows):
            if not v_cover(xs[i], ys[j], ys[j + 1]):
                union(j * cols + i - 1, j * cols + i)

    groups: Dict[int, List[Tuple[int, int]]] = {}
    for j in range(rows):
        for i in range(cols):
            groups.setdefault(find(j * cols + i), []).append((j, i))

    origin_map: Dict[Tuple[int, int], Tuple[int, int]] = {}
    for members in groups.values():
        r0 = min(m[0] for m in members)
        r1 = max(m[0] for m in members)
        c0 = min(m[1] for m in members)
        c1 = max(m[1] for m in members)
        if len(members) > 1:
            try:
                table.cell(r0, c0).merge(table.cell(r1, c1))
            except Exception:
                continue
        for (j, i) in members:
            origin_map[(j, i)] = (r0, c0)
    return origin_map


def _add_tables(
    slide,
    page: fitz.Page,
    tf_transform: Transform,
    grids: Optional[List[Dict]] = None,
) -> Tuple[int, List[fitz.Rect]]:
    """从矢量线网格重建原生 PPT 表格，返回 (表格数, 表格矩形列表)。"""
    if grids is None:
        grids = _all_table_grids(page)
    if not grids:
        return 0, []

    # 收集非水印 span，用于把文字填入单元格并推断样式。
    # 用 rawdict 保留逐字 bbox：PDF 常把跨多列的数字串写成一个 span
    # （如 "11223 13158"、"19866 21285 23220 162282"），按 span 中心归格
    # 会把整串塞进一个单元格、其余单元格留空。逐字归格才能还原表格内容。
    def _table_text_ok(txt: str, size: float) -> bool:
        t = (txt or "").strip()
        if not t:
            return False
        low = t.lower()
        if "gongzh" in low or "lisp" in low or "2026-" in t:
            return False
        if re.search(r"\d{4}-\d{2}-\d{2}|\d{2}-\d{2}\s+\d{1,2}:\d{2}", t):
            return False
        # 表格正文/表头字号通常 <=18pt；25pt 斜向日期水印靠字号即可彻底排除
        if size > 20.0:
            return False
        return True

    spans: List[dict] = []
    try:
        raw = page.get_text("rawdict")
    except Exception:
        raw = {"blocks": []}
    for block in raw.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for sp in line.get("spans", []):
                chars = sp.get("chars") or []
                txt = "".join(ch.get("c", "") for ch in chars)
                if not _table_text_ok(txt, float(sp.get("size", 10) or 10)):
                    continue
                spans.append({**sp, "text": txt, "rect": fitz.Rect(sp["bbox"])})

    # 收集页面上的实色填充矩形：表格表头/表体的底色在 PDF 里是独立矢量矩形，
    # 若不加回单元格填充，红底白字表头就会变成白底白字（看起来像空表头）。
    # 注意：只取"单条 re 路径的实色 fill"，避免把虚线框/图标误涂进来。
    fills: List[Tuple[fitz.Rect, Tuple[int, int, int]]] = []
    try:
        for dr in (page.get_drawings() or []):
            items = dr.get("items") or []
            if len(items) != 1 or items[0][0] != "re":
                continue
            fc = dr.get("fill")
            fo = dr.get("fill_opacity")
            if not fc or len(fc) < 3:
                continue
            try:
                # 只取不透明实色作为单元格底色；半透明底纹（如 alpha=0.13 的
                # 卡片罩层）不能当成底色填进单元格，否则会把深色卡片涂成白色。
                if fo is not None and float(fo) < 0.98:
                    continue
            except (TypeError, ValueError):
                pass
            r = fitz.Rect(dr.get("rect") or (0, 0, 0, 0))
            if r.width < 4 or r.height < 3:
                continue
            # 排除整页背景/大面积矩形（白底、卡片底），它们不该成为单元格底色
            if rect_area(r) > 0.5 * page.rect.width * page.rect.height:
                continue
            fills.append((r, (int(round(fc[0]*255)), int(round(fc[1]*255)), int(round(fc[2]*255)))))
    except Exception:
        pass

    added = 0
    all_rects: List[fitz.Rect] = []
    for grid in grids:
        xs, ys = grid["x_lines"], grid["y_lines"]
        gh, gv = grid["h"], grid["v"]
        bbox = grid["bbox"]
        all_rects.append(bbox)

        rows, cols = len(ys) - 1, len(xs) - 1
        left, top, width, height = tf_transform.rect((bbox.x0, bbox.y0, bbox.x1, bbox.y1))
        if width <= 0 or height <= 0 or rows < 1 or cols < 1:
            continue

        shape = slide.shapes.add_table(rows, cols, Emu(left), Emu(top), Emu(width), Emu(height))
        table = shape.table

        # 原表格本身没有样式：python-pptx 的 add_table 会自动套用默认表格样式
        # （tableStyleId={5C22544A-...} = 蓝色表头 + 镶边行），必须彻底去掉，
        # 否则导出表格会"自带样式"，与原文白底黑线的无样式表格不符。
        tblPr = table._tbl.find(qn("a:tblPr"))
        if tblPr is not None:
            for sid in tblPr.findall(qn("a:tableStyleId")):
                tblPr.remove(sid)
            for flag in ("firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol"):
                tblPr.set(flag, "0")

        # 列宽 / 行高 按 PDF 线间距
        for i in range(cols):
            w = (xs[i + 1] - xs[i]) * EMU_PER_PT * tf_transform.scale
            table.columns[i].width = Emu(max(0, int(round(w))))
        for j in range(rows):
            h = (ys[j + 1] - ys[j]) * EMU_PER_PT * tf_transform.scale
            table.rows[j].height = Emu(max(0, int(round(h))))

        # 1) 依据线结构真正合并单元格（无分隔线的相邻格 → 合并）
        origin_map = _merge_cells_from_lines(table, xs, ys, gh, gv)

        def has_h(y, x0, x1):
            for hl in gh:
                if abs(hl[0] - y) <= 3.5 and min(hl[2], x1) - max(hl[1], x0) >= 0.6 * (x1 - x0):
                    return True
            return False

        def has_v(x, y0, y1):
            for vl in gv:
                if abs(vl[0] - x) <= 3.5 and min(vl[2], y1) - max(vl[1], y0) >= 0.6 * (y1 - y0):
                    return True
            return False

        # 2) 按合并组聚合 span：每个合并单元格只填一次文字。
        # 关键：必须按【合并组的整体 bbox】匹配，不能按单个物理格。
        # 跨列表头（如经营目标表 "规模发展（日均）" 横跨两列）的文字中心
        # 落在两格边界，按单格 0.55 面积阈值会两边都不满足 → 表头整块丢失。
        # 用 span 中心点落在合并组 bbox 内判定，跨格表头必然归到其合并组。
        group_spans: Dict[Tuple[int, int], List[dict]] = {}
        # 先算每个 origin 合并组的覆盖 bbox
        group_members_cache: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}
        for (j, i), origin in origin_map.items():
            group_members_cache.setdefault(origin, []).append((j, i))
        group_boxes: Dict[Tuple[int, int], fitz.Rect] = {}
        for origin, members in group_members_cache.items():
            gx0 = min(xs[m[1]] for m in members)
            gx1 = max(xs[m[1] + 1] for m in members)
            gy0 = min(ys[m[0]] for m in members)
            gy1 = max(ys[m[0] + 1] for m in members)
            group_boxes[origin] = fitz.Rect(gx0, gy0, gx1, gy1)
        # 每个 span 归到唯一一个合并组：
        # 中心落在组内、尺寸不超组范围的整段直接归组；跨多列的 span
        # （如 "11223 13158"、"发展（月）标准（元）"）则按逐字 bbox 拆分。
        def _pick_group(r: fitz.Rect):
            cx = (r.x0 + r.x1) / 2.0
            cy = (r.y0 + r.y1) / 2.0
            best, best_area = None, float("inf")
            for origin, gbox in group_boxes.items():
                if not (gbox.x0 - 1 <= cx <= gbox.x1 + 1 and gbox.y0 - 1 <= cy <= gbox.y1 + 1):
                    continue
                # 正文行（宽度远超格宽）与竖跨多行的长段落不算表格内容
                if r.height > gbox.height * 1.5 or r.width > gbox.width * 2.0:
                    continue
                a = rect_area(gbox)
                if a < best_area:
                    best_area, best = a, origin
            return best

        for sp in spans:
            sr = sp["rect"]
            best = _pick_group(sr)
            # 如果 span 同时明显压到两个以上组，说明它横跨单元格，必须拆字
            crossing = [
                o for o, gb in group_boxes.items()
                if rect_area((sr & gb)) > 0.12 * max(1.0, rect_area(sr))
            ]
            if best is not None and len(crossing) <= 1:
                group_spans.setdefault(best, []).append(sp)
                continue
            # 逐字归格：保留原空格字符，单元格内仍按 y/x 排序拼接
            for ch in sp.get("chars", []):
                cr = fitz.Rect(ch.get("bbox"))
                if cr.is_empty:
                    continue
                cbest = _pick_group(cr)
                if cbest is None:
                    continue
                frag = dict(sp)
                frag["text"] = ch.get("c", "")
                frag["rect"] = cr
                frag["bbox"] = tuple(ch.get("bbox"))
                group_spans.setdefault(cbest, []).append(frag)

        # 3) 每个合并单元格：填文字 + 推断对齐/样式 + 只在实际有线的边画边框
        filled: set = set()
        for j in range(rows):
            for i in range(cols):
                cell = table.cell(j, i)
                origin = origin_map.get((j, i), (j, i))
                if origin in filled:
                    continue
                filled.add(origin)

                cell.margin_left = Emu(int(0.04 * EMU_PER_PT * 72))
                cell.margin_right = cell.margin_left
                cell.margin_top = Emu(int(0.01 * EMU_PER_PT * 72))
                cell.margin_bottom = cell.margin_top
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE

                inside = group_spans.get(origin, [])
                # 按行(y)再按列(x)排序，拼成单元格文本。
                # 关键：不能用 round(y/5) 硬分桶——PDF 中同一行里数字与汉字的
                # 基线常差 0.1pt（如 y=327.6 与 327.5），恰好横跨 5pt 网格边界
                # 时会被拆成两桶，导致 "8月10日" 变成 "月日810"（p18 进度表）。
                # 改为按 y 容差聚类成同一行，行内再按 x 排序。
                _lines: List[Tuple[float, List[dict]]] = []
                for _sp in sorted(inside, key=lambda s: s["bbox"][1]):
                    _y = _sp["bbox"][1]
                    for _ly, _bucket in _lines:
                        if abs(_y - _ly) <= 3.0:
                            _bucket.append(_sp)
                            break
                    else:
                        _lines.append((_y, [_sp]))
                inside = []
                for _ly, _bucket in _lines:
                    _bucket.sort(key=lambda s: s["bbox"][0])
                    inside.extend(_bucket)
                # 剔除误落入表头格的"上一行正文尾巴"（p27 首格 "片。"）：
                # 这类 span 是紧邻表格上方的段落换行残字，特征为「极短(<=3字)且
                # 以句号/分号结尾」，或「字号明显大于本格最小字号(>1.3x)且极短」。
                # 表格单元格内容几乎不会以句号结尾，据此可安全剔除而不误伤数据。
                if len(inside) >= 2:
                    _sizes = [float(s.get("size", 10) or 10) for s in inside]
                    _base = min(_sizes)

                    def _is_tail(sp, z):
                        t = clean_text(sp["text"]).strip()
                        if len(t) <= 3 and t.endswith(("。", "；", "，", "、")):
                            return True
                        return len(t) <= 3 and _base > 0 and z > _base * 1.3

                    _kept = [s for s, z in zip(inside, _sizes) if not _is_tail(s, z)]
                    if _kept:
                        inside = _kept
                cell.text = "".join(clean_text(s["text"]) for s in inside)

                # 推断对齐：用文字中心相对合并区域中心的偏移
                # 合并区域边界：从 origin_map 反推该组覆盖的物理格
                members = [k for k, v in origin_map.items() if v == origin] or [origin]
                gx0 = min(xs[k[1]] for k in members)
                gx1 = max(xs[k[1] + 1] for k in members)
                gy0 = min(ys[k[0]] for k in members)
                gy1 = max(ys[k[0] + 1] for k in members)
                group_box = fitz.Rect(gx0, gy0, gx1, gy1)
                # 单元格底色：若源 PDF 有实色矩形覆盖该格 >50%，填回该色（如表头红底）；
                # 否则显式 noFill，避免 PPT 主题样式残留（兼容"原表格无底色"的文档）。
                garea = max(1.0, rect_area(group_box))
                # 按面积升序：优先取最贴合该格的小矩形（表头红条），
                # 避免整页白底矩形抢先匹配导致表头被填成白色。
                cover = None
                for fr, rgb in sorted(fills, key=lambda t: rect_area(t[0])):
                    if rect_area((fr & group_box)) > 0.5 * garea:
                        cover = rgb
                        break
                if cover is not None:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(*cover)
                else:
                    cell.fill.background()
                if inside:
                    tx = (min(s["bbox"][0] for s in inside) + max(s["bbox"][2] for s in inside)) / 2.0
                    off = (tx - (group_box.x0 + group_box.x1) / 2.0) / max(1.0, group_box.width)
                    align = PP_ALIGN.LEFT if off < -0.12 else (PP_ALIGN.RIGHT if off > 0.12 else PP_ALIGN.CENTER)
                else:
                    align = PP_ALIGN.CENTER

                for para in cell.text_frame.paragraphs:
                    para.alignment = align
                    para.line_spacing = 1.0
                    for run in para.runs:
                        if inside:
                            rep = max(inside, key=lambda s: len(s["text"].strip()))
                            rep_size = tf_transform.pt(float(rep.get("size", 10)))
                            rep_font = rep.get("font", "")
                            flags = int(rep.get("flags", 0))
                            rr, gg, bb = int_to_rgb(rep.get("color"), (0, 0, 0))
                            _set_run_font(
                                run, map_font(rep_font, run.text), rep_size,
                                effective_bold(rep_font, flags),
                                bool(flags & 2) or font_name_is_italic(rep_font),
                                RGBColor(rr, gg, bb),
                            )

                # 边框：只在该合并组外缘的实际有线处绘制，内部线不画。
                # synthetic 表格的正文网格是为分格而推导的，不画可见边框。
                implied_y = grid.get("implied_y") or set()
                implied_v = grid.get("implied_v") or []

                def _y_implied(v):
                    return any(abs(float(v) - float(iv)) <= 2.5 for iv in implied_y)

                def _v_implied(x, y0, y1):
                    return any(
                        abs(float(x) - float(iv)) <= 2.5
                        and float(iy0) <= y1 + 2.5 and float(iy1) >= y0 - 2.5
                        for iv, iy0, iy1 in implied_v
                    )

                edges = {
                    "a:lnT": has_h(gy0, gx0, gx1) and not _y_implied(gy0),
                    "a:lnB": has_h(gy1, gx0, gx1) and not _y_implied(gy1),
                    "a:lnL": has_v(gx0, gy0, gy1) and not _v_implied(gx0, gy0, gy1),
                    "a:lnR": has_v(gx1, gy0, gy1) and not _v_implied(gx1, gy0, gy1),
                }
                _set_cell_border_edges(cell, edges, "000000", 0.6)

        # 网格线不完整时会把多段正文挤进一个格子（如 p16 的 10010 文案），
        # 宁可放弃这张假表格，让文字以独立文本框正确落位。
        # 注意：阈值不能太低！考核/营销方案类表格的"说明/规则"列本就是长文本
        # （某类文档里合法单元格达 40~89 字，如 p23 动作要求、p28 资费说明、
        # p33 考核标准），阈值 40 会把这些真表格整张误删，导致"表格大量缺失"。
        # 实测运营模式创新所有表格 max_cell<=37，取 120 既能保留长文本真表格，
        # 仍能拦住真正把整段正文塞进单格的假表格。
        max_cell_chars = max(
            (len(cell.text.strip()) for row in table.rows for cell in row.cells),
            default=0,
        )
        n_rows, n_cols = len(table.rows), len(table.columns)
        # 伪表格判据：<=2列且<=3行的小表里出现长句单元格（含中文标点，
        # >18字）——这是正文被虚线框误聚成表格（如 p18 的"合作对象：..."
        # 2x1 假表），保留它会用白色单元格底盖住下方正文造成重叠错位。
        pseudo = False
        if n_cols <= 2 and n_rows <= 3:
            for row in table.rows:
                for cell in row.cells:
                    tx = cell.text.strip()
                    if len(tx) > 18 and any(p in tx for p in "：，。；"):
                        pseudo = True
                        break
                if pseudo:
                    break
        if max_cell_chars > 120 or pseudo:
            try:
                shape._element.getparent().remove(shape._element)
            except Exception:
                pass
            if bbox in all_rects:
                all_rects.remove(bbox)
            continue
        added += 1

    return added, all_rects


# ---------------------------------------------------------------------------
# 图片：原生图片对象
# ---------------------------------------------------------------------------

def _add_images(slide, images: Sequence[ImageBlock], tf_transform: Transform, dpi: int = 200) -> int:
    added = 0
    for img in images:
        try:
            data = img.data
            ext = img.ext
            left, top, width, height = tf_transform.rect(img.bbox)
            if width <= 0 or height <= 0:
                continue
            slide.shapes.add_picture(
                io.BytesIO(data), Emu(left), Emu(top), width=Emu(width), height=Emu(height)
            )
            added += 1
        except Exception as exc:
            logger.debug("图片插入失败: %s", exc)
    return added


# ---------------------------------------------------------------------------
# 形状：矢量绘图 → 原生形状
# 重要：PDF 里的表格线是 0.6pt 的细实心矩形(re)，必须原样画出，否则表格"消失"。
#       仅跳过整页底色块；细线作为实心矩形保留。find_tables() 对斜向水印文档
#       会返回覆盖整页的伪表格，不可依赖，因此表格框线走矢量线还原路径。
# ---------------------------------------------------------------------------

def _in_any_rect(rect: fitz.Rect, rects: Sequence[fitz.Rect], ratio: float = 0.8) -> bool:
    for r in rects:
        inter = rect_area((rect & r))
        if inter > ratio * max(rect_area(rect), 1):
            return True
    return False


def _line_touches_table(rect: fitz.Rect, table_rects: Sequence[fitz.Rect], tol: float = 2.0) -> bool:
    """细线是否属于某个表格的边框/内部线（中心落在表格 bbox 内或贴在其边上）。

    表格外框线的中心常在 bbox 边界上，面积重叠判定会漏掉，故用中心点 + 容差判断。
    """
    cx = (rect.x0 + rect.x1) / 2.0
    cy = (rect.y0 + rect.y1) / 2.0
    for r in table_rects:
        if (r.x0 - tol <= cx <= r.x1 + tol) and (r.y0 - tol <= cy <= r.y1 + tol):
            return True
    return False


def _bezier_sample(p0, p1, p2, p3, n: int = 10):
    """三次贝塞尔曲线采样为 n 个折线点（不含起点 p0）。"""
    out = []
    for k in range(1, n + 1):
        t = k / float(n)
        mt = 1.0 - t
        x = mt**3 * p0.x + 3 * mt * mt * t * p1.x + 3 * mt * t * t * p2.x + t**3 * p3.x
        y = mt**3 * p0.y + 3 * mt * mt * t * p1.y + 3 * mt * t * t * p2.y + t**3 * p3.y
        out.append((float(x), float(y)))
    return out


def _render_drawing_png(page: fitz.Page, drawing: dict, zoom: float = 4.0):
    """把一个 PDF drawing 单独渲染成透明背景 PNG（复合路径/带洞图标保真用）。

    在临时页上用 Shape 重放该 drawing 的所有 items，只渲染这一个图形，
    透明背景。这样带 even-odd 洞的复合路径（如对勾方块里的白勾）能 100%
    保真，不受 PPT 原生自由形状不支持填充规则的限制。
    返回 (png_bytes, (x0,y0,x1,y1))，失败返回 (None, None)。
    """
    try:
        rect = fitz.Rect(drawing.get("rect"))
        if rect.is_empty or rect.width <= 0 or rect.height <= 0:
            return None, None
        pad = 1.0
        clip = fitz.Rect(rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad)
        # 临时页与原页同尺寸，坐标一致
        tmp = fitz.open()
        npage = tmp.new_page(width=page.rect.width, height=page.rect.height)
        shape = npage.new_shape()
        fill = drawing.get("fill")
        color = drawing.get("color")
        shape.draw = getattr(shape, "draw", None)
        fo = drawing.get("fill_opacity")
        fo = float(fo) if fo is not None else 1.0
        so = float(drawing.get("stroke_opacity") or 1.0)
        wdt = drawing.get("width") or 1.0

        # 逐个子路径重放并 finish。
        # 一个 drawing 常由多个互不相连的子路径组成（圆环+内部圆+箭头等）。
        # 若把 100 多个 item 一次性 finish，PyMuPDF 会把它们当成一条闭合轮廓
        # 整体填充，内部细节被糊成一块（全量运营 p100 的"手机优惠购"圆形就是这样
        # 变成一个白方块盖住底图）。按"起点与上一点不连续"切分后逐个 finish，
        # 才能保持每个子路径各自的填充/描边。
        cur_pt = None
        started = False
        pending = []      # 当前子路径的绘制操作，攒够再统一 flush

        def _flush():
            """把当前累积的绘制操作作为一条子路径 finish。"""
            nonlocal started
            if not started:
                return
            shape.finish(color=color, fill=fill, width=wdt,
                         fill_opacity=fo, stroke_opacity=so)
            started = False

        for it in drawing.get("items") or []:
            tag = it[0]
            try:
                if tag == "l" and len(it) >= 3:
                    p1, p2 = it[1], it[2]
                    if cur_pt is not None and (abs(cur_pt[0] - p1.x) > 0.6
                                               or abs(cur_pt[1] - p1.y) > 0.6):
                        _flush()
                    shape.draw_line(p1, p2)
                    started = True
                    cur_pt = (float(p2.x), float(p2.y))
                elif tag == "c" and len(it) >= 5:
                    p0, c1, c2, p3 = it[1], it[2], it[3], it[4]
                    if cur_pt is not None and (abs(cur_pt[0] - p0.x) > 0.6
                                               or abs(cur_pt[1] - p0.y) > 0.6):
                        _flush()
                    shape.draw_bezier(p0, c1, c2, p3)
                    started = True
                    cur_pt = (float(p3.x), float(p3.y))
                elif tag == "re":
                    _flush()
                    # PyMuPDF 的 're' 是 ('re', Rect, orientation)，长度 3
                    try:
                        _re = fitz.Rect(it[1])
                    except Exception:
                        _re = None
                    if _re is not None:
                        shape.draw_rect(_re)
                        shape.finish(color=color, fill=fill, width=wdt,
                                     fill_opacity=fo, stroke_opacity=so)
                    cur_pt = None
                elif tag == "qu":
                    _flush()
                    shape.draw_quad(it[1])
                    shape.finish(color=color, fill=fill, width=wdt,
                                 fill_opacity=fo, stroke_opacity=so)
                    cur_pt = None
            except Exception:
                continue
        _flush()
        shape.commit()
        mat = fitz.Matrix(zoom, zoom)
        pix = npage.get_pixmap(matrix=mat, clip=clip, alpha=True)
        png = pix.tobytes("png")

        # 兜底：上面按"起点不连续"切分子路径，遇到"整条路径由连续贝塞尔
        # 组成但首点与后续不衔接"的图形（如某文档 p37 的红色箭头）会切出
        # 空子路径，渲染结果全透明 → 上层判定 _ok_i=False → 退回 freeform
        # 被拆成碎块，图标视觉上消失。这里检测到空白就改用**整条路径一次性
        # 重放 + even-odd finish**，这是 PDF 原生的填充语义，最贴近原图。
        try:
            import numpy as _np
            from PIL import Image as _Img
            _a = _np.array(_Img.open(io.BytesIO(png)).convert("RGBA"))[:, :, 3]
            if (_a > 20).sum() == 0:
                tmp2 = fitz.open()
                npage2 = tmp2.new_page(width=page.rect.width, height=page.rect.height)
                sh2 = npage2.new_shape()
                for it in drawing.get("items") or []:
                    tag = it[0]
                    try:
                        if tag == "l" and len(it) >= 3:
                            sh2.draw_line(it[1], it[2])
                        elif tag == "c" and len(it) >= 5:
                            sh2.draw_bezier(it[1], it[2], it[3], it[4])
                        elif tag == "re":
                            sh2.draw_rect(fitz.Rect(it[1]))
                        elif tag == "qu":
                            sh2.draw_quad(it[1])
                    except Exception:
                        continue
                sh2.finish(color=color, fill=fill, width=wdt,
                           fill_opacity=fo, stroke_opacity=so, even_odd=True)
                sh2.commit()
                pix2 = npage2.get_pixmap(matrix=mat, clip=clip, alpha=True)
                png2 = pix2.tobytes("png")
                _a2 = _np.array(_Img.open(io.BytesIO(png2)).convert("RGBA"))[:, :, 3]
                if (_a2 > 20).sum() > 0:
                    png = png2
                tmp2.close()
        except Exception:
            pass

        tmp.close()
        return png, (clip.x0, clip.y0, clip.x1, clip.y1)
    except Exception as exc:
        logger.debug("drawing 透明渲染失败: %s", exc)
        return None, None


def _curve_items_to_polyline(items, close: bool = False):
    """把 PyMuPDF drawing 的 items(l/c/re/qu) 转成连续折线点列 [(x,y),...]。

    PDF 里含贝塞尔的路径此前被 _add_shapes 的 else 分支直接丢弃，导致
    红色箭头/圆点/灯泡图标/飘带等矢量图形整体缺失。这里统一转成折线，
    再用原生自由形状重建：小图标 10 段采样肉眼无损，且完全可编辑。
    """
    pts = []
    cur = None
    for it in items:
        tag = it[0]
        try:
            if tag == "l" and len(it) >= 3:
                p1, p2 = it[1], it[2]
                if cur is None or abs(cur[0] - p1.x) > 0.5 or abs(cur[1] - p1.y) > 0.5:
                    pts.append((float(p1.x), float(p1.y)))
                pts.append((float(p2.x), float(p2.y)))
                cur = (float(p2.x), float(p2.y))
            elif tag == "c" and len(it) >= 5:
                p0, c1, c2, p3 = it[1], it[2], it[3], it[4]
                if cur is None or abs(cur[0] - p0.x) > 0.5 or abs(cur[1] - p0.y) > 0.5:
                    pts.append((float(p0.x), float(p0.y)))
                pts.extend(_bezier_sample(p0, c1, c2, p3, n=10))
                cur = (float(p3.x), float(p3.y))
            elif tag == "re" and len(it) >= 5:
                x0, y0, x1, y1 = float(it[1]), float(it[2]), float(it[3]), float(it[4])
                pts.extend([(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)])
                cur = (x0, y0)
            elif tag == "qu" and len(it) >= 2:
                q = it[1]
                qq = [(q.ul.x, q.ul.y), (q.ur.x, q.ur.y), (q.lr.x, q.lr.y), (q.ll.x, q.ll.y)]
                pts.extend([(float(x), float(y)) for x, y in qq] + [(float(qq[0][0]), float(qq[0][1]))])
                cur = (float(qq[0][0]), float(qq[0][1]))
        except Exception:
            continue
    # 去除相邻重复点
    dedup = []
    for p in pts:
        if not dedup or abs(p[0] - dedup[-1][0]) > 0.01 or abs(p[1] - dedup[-1][1]) > 0.01:
            dedup.append(p)
    if close and len(dedup) > 1:
        if abs(dedup[-1][0] - dedup[0][0]) < 0.6 and abs(dedup[-1][1] - dedup[0][1]) < 0.6:
            dedup.pop()
    return dedup


def _add_shapes(
    slide,
    page: fitz.Page,
    tf_transform: Transform,
    table_rects: Sequence[fitz.Rect],
    text_lines: Sequence[TextLine] = (),
    watermark_line_bboxes: Sequence[fitz.Rect] = (),
) -> int:
    try:
        drawings = list(page.get_drawings() or [])
    except Exception:
        return 0

    page_area = max(1.0, page.rect.width * page.rect.height)
    added = 0

    # ---- 细线碎块归并（页面级）----
    # WPS/Office 导出的 PDF 常把**一条边框线**拆成几十个独立 drawing：
    # 例如全量运营 p64，一条表格竖线变成 0.6x124.8，横线变成几十个 5.8x0.7
    # 的小矩形，各自带 fill、无 stroke。逐个建 freeform 会得到上百个碎片，
    # 在 PPT 里既难选中、又容易错位（"形状识别不准确"）。
    # 这里在页面级把它们按"共线 + 同色 + 首尾相接/等距"合并成整条线。
    merged_lines: List[Tuple[fitz.Rect, tuple, float]] = []
    skip_idx: set = set()
    try:
        thin = []   # (idx, rect, fill, horizontal?)
        for idx, dr in enumerate(drawings):
            r = fitz.Rect(dr.get("rect") or (0, 0, 0, 0))
            items = dr.get("items") or []
            if dr.get("type") != "f" or not dr.get("fill") or dr.get("color"):
                continue
            if len(items) > 6:
                continue
            w, h = r.width, r.height
            if not ((h <= 1.6 and w >= 1.0) or (w <= 1.6 and h >= 1.0)):
                continue          # 只处理细长条
            thin.append((idx, r, tuple(dr["fill"][:3]), h <= 1.6))

        used = set()
        for a in range(len(thin)):
            if a in used:
                continue
            ia, ra, fa, horiz = thin[a]
            group = [(ia, ra)]
            used.add(a)
            changed = True
            while changed:
                changed = False
                for b in range(len(thin)):
                    if b in used:
                        continue
                    ib, rb, fb, hb = thin[b]
                    if hb != horiz:
                        continue
                    if max(abs(fa[0]-fb[0]), abs(fa[1]-fb[1]), abs(fa[2]-fb[2])) > 0.06:
                        continue
                    # 与组内任一条共线且相邻
                    for _, rg in group:
                        if horiz:
                            if abs((rg.y0+rg.y1)/2 - (rb.y0+rb.y1)/2) > 1.2:
                                continue
                            gap = max(rg.x0, rb.x0) - min(rg.x1, rb.x1)
                        else:
                            if abs((rg.x0+rg.x1)/2 - (rb.x0+rb.x1)/2) > 1.2:
                                continue
                            gap = max(rg.y0, rb.y0) - min(rg.y1, rb.y1)
                        if gap <= 3.0:      # 相接或几乎相接
                            group.append((ib, rb))
                            used.add(b)
                            changed = True
                            break
            if len(group) >= 3:          # 至少 3 段才值得合并
                gx0 = min(g[1].x0 for g in group)
                gy0 = min(g[1].y0 for g in group)
                gx1 = max(g[1].x1 for g in group)
                gy1 = max(g[1].y1 for g in group)
                thick = (gy1 - gy0) if horiz else (gx1 - gx0)
                merged_lines.append((fitz.Rect(gx0, gy0, gx1, gy1), fa, thick))
                for i, _ in group:
                    skip_idx.add(i)
    except Exception as exc:
        logger.debug("细线归并失败: %s", exc)

    for _r, _f, _th in merged_lines:
        try:
            _col = tuple(max(0, min(255, int(round(c * 255)))) for c in _f)
            _l, _t, _w, _h2 = tf_transform.rect(_r)
            if _w <= 0 or _h2 <= 0:
                continue
            _sh = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE, Emu(_l), Emu(_t), Emu(_w), Emu(_h2))
            _sh.name = "MergedLine " + _sh.name
            _sh.fill.solid()
            _sh.fill.fore_color.rgb = RGBColor(*_col)
            _sh.line.fill.background()
            added += 1
        except Exception:
            pass

    # Type3 字体的字形本身也是矢量 fill 路径。若同时渲染这些路径和可编辑
    # 文字层，就会出现"双重绘制"——标题/正文看起来像字符横向重叠。
    # 完全落在文字行 bbox 内的填充路径就是字形轮廓，直接跳过即可。
    # 字形判定用所有文字行 bbox（含斜向水印）：矢量字形常落在水印的巨大
    # bbox 内，需借此识别并跳过，避免字形碎片盖住底图造成"缺字"。
    # 真正的图标（如某文档 p13 红色人物图标 65x46pt）用下方绝对尺寸上限排除。
    text_bboxes = [fitz.Rect(ln.bbox) for ln in text_lines] if text_lines else []

    # 预识别「矢量字形行」：某些 PDF（如某些红头文件）标题是纯矢量字形，
    # 既无文本层、也不落在水印 bbox 内。这类字形是一排尺寸相近、横向排列的
    # fill 路径（每个字 5~45pt 宽、25~55pt 高）。统一走透明 PNG 渲染，避免
    # 被 spurious 当虚线框跳过或被 freeform 拆成碎片导致标题缺字。
    glyph_drawings = set()
    try:
        _cands = []
        for _idx, _dr in enumerate(drawings):
            if _dr.get("type") != "f" or not _dr.get("fill"):
                continue
            _r = fitz.Rect(_dr.get("rect") or (0, 0, 0, 0))
            if 5 <= _r.width <= 45 and 25 <= _r.height <= 55:
                _cands.append((_idx, _r))
        # 按 y 中心聚类：同一行 ≥5 个字 → 判定为矢量字形行
        from collections import defaultdict
        _rows = defaultdict(list)
        for _idx, _r in _cands:
            _rows[round((_r.y0 + _r.y1) / 2.0 / 6) * 6].append((_idx, _r))
        for _yc, _grp in _rows.items():
            if len(_grp) < 5:
                continue
            for _idx, _r in _grp:
                glyph_drawings.add(_idx)
    except Exception:
        pass

    for _didx, drawing in enumerate(drawings):
        try:
            # 已在"细线碎块归并"里合并掉的碎片，跳过以免重复
            if _didx in skip_idx:
                continue
            items = drawing.get("items") or []
            if not items:
                continue
            # 虚线矩形框：先于 spurious 判定拦截，改用原生无填充虚线边框还原
            # （否则会被 spurious 跳过导致边框丢失，或按多边形填充变成实心块）。
            dash_frame = _dashed_frame_rect(drawing)
            if dash_frame is not None:
                drect, drgb = dash_frame
                fl, ft, fw, fh = tf_transform.rect(
                    (drect.x0, drect.y0, drect.x1, drect.y1)
                )
                if fw > 0 and fh > 0:
                    frame = slide.shapes.add_shape(
                        MSO_AUTO_SHAPE_TYPE.RECTANGLE, Emu(fl), Emu(ft), Emu(fw), Emu(fh)
                    )
                    frame.fill.background()
                    frame.line.color.rgb = RGBColor(*drgb)
                    frame.line.width = Pt(tf_transform.pt(0.75))
                    try:
                        frame.line.dash_style = MSO_LINE_DASH_STYLE.DASH
                    except Exception:
                        pass
                    added += 1
                continue
            # 矢量字形保真（须早于 spurious 判定）：
            # ① 预识别的矢量字形行成员；② 落在【水印行】内的字形尺寸路径。
            # 这两类的文本层都会被删除，字形是唯一内容（如某些纯矢量标题文档）。
            # 若被 spurious 跳过会丢字；若按 freeform 拆分会变碎片。统一 PNG 渲染。
            _need_glyph_png = _didx in glyph_drawings
            if not _need_glyph_png and text_bboxes and drawing.get("type") == "f" and items:
                _gr = fitz.Rect(drawing.get("rect") or (0, 0, 0, 0))
                if 0 < _gr.width <= 45 and 0 < _gr.height <= 52:
                    for _tb in text_bboxes:
                        if not (_tb.x0 - 4 <= _gr.x0 and _gr.x1 <= _tb.x1 + 4
                                and _tb.y0 - 4 <= _gr.y0 and _gr.y1 <= _tb.y1 + 4):
                            continue
                        if any(
                            wb.x0 - 4 <= _tb.x0 and _tb.x1 <= wb.x1 + 4
                            and wb.y0 - 4 <= _tb.y0 and _tb.y1 <= wb.y1 + 4
                            for wb in watermark_line_bboxes
                        ):
                            _need_glyph_png = True
                            break
            if _need_glyph_png:
                png_g, pr_g = _render_drawing_png(page, drawing, zoom=6.0)
                if png_g and pr_g:
                    gl, gt, gw, gh = tf_transform.rect(pr_g)
                    pic = slide.shapes.add_picture(
                        io.BytesIO(png_g), Emu(gl), Emu(gt), Emu(gw), Emu(gh)
                    )
                    pic.name = "GlyphPath " + pic.name
                    added += 1
                continue
            if _is_spurious_complex_fill(drawing):
                continue
            rect = drawing.get("rect")
            if not rect:
                continue
            rect = fitz.Rect(rect)
            area = rect_area(rect)
            w, h = rect.width, rect.height

            # 跳过 Type3 字形轮廓：
            # - 多线段 fill 路径：落在文字行内即可判定；
            # - 单 re 黑色小方块：WPS 也会用它表示字形"墨迹"，面积约 1k pt²，
            #   落在文字行内且不透明时同样是重复绘制，必须跳过，否则出现黑底重影。
            if text_bboxes and drawing.get("type") == "f" and items:
                glyph_like = len(items) >= 4
                if len(items) == 1 and items[0][0] == "re":
                    fill = drawing.get("fill")
                    if fill and len(fill) >= 3:
                        lum = 0.299 * float(fill[0]) + 0.587 * float(fill[1]) + 0.114 * float(fill[2])
                        glyph_like = lum < 0.2 and area < 2600
                # 单个字形尺寸上限：中文字形一般 ≤45pt 宽 / ≤52pt 高。
                # 超过此尺寸的是图标（如某文档 p13 红色人物图标 65x46pt），
                # 即使落在斜向水印的巨大 bbox 内也不能当字形跳过，否则图标整组消失。
                if w > 45 or h > 52:
                    glyph_like = False
                covered_normal = False
                covered_watermark = False
                if glyph_like:
                    for tb in text_bboxes:
                        if not (tb.x0 - 4 <= rect.x0 and rect.x1 <= tb.x1 + 4
                                and tb.y0 - 4 <= rect.y0 and rect.y1 <= tb.y1 + 4):
                            continue
                        # 落在该文字行内：区分这行文字是否会保留
                        if any(
                            wb.x0 - 4 <= tb.x0 and tb.x1 <= wb.x1 + 4
                            and wb.y0 - 4 <= tb.y0 and tb.y1 <= wb.y1 + 4
                            for wb in watermark_line_bboxes
                        ):
                            covered_watermark = True
                        else:
                            covered_normal = True
                if covered_normal:
                    # 可编辑文本会保留，字形路径是重复轮廓 → 跳过避免重影
                    continue
                if covered_watermark:
                    # 该行文字是水印、会被删除，字形路径是唯一内容（如某些纯矢量标题文档：纯矢量字形，无文本层）。跳过会丢标题，改用透明
                    # PNG 高保真渲染单个字形，保证不丢内容。
                    png_g, pr_g = _render_drawing_png(page, drawing, zoom=6.0)
                    if png_g and pr_g:
                        gl, gt, gw, gh = tf_transform.rect(pr_g)
                        pic = slide.shapes.add_picture(
                            io.BytesIO(png_g), Emu(gl), Emu(gt), Emu(gw), Emu(gh)
                        )
                        pic.name = "GlyphPath " + pic.name
                        added += 1
                    continue

            # 跳过整页底色块 / 超大背景
            if area / page_area > 0.85:
                continue
            # 跳过属于原生表格的【细线】；表格背后的半透明色块必须保留，
            # 否则卡片底色/表头底色丢失，看起来像"内容缺失"。
            is_table_line = w <= 2.5 or h <= 2.5
            if table_rects and is_table_line and (
                _in_any_rect(rect, table_rects, ratio=0.6)
                or _line_touches_table(rect, table_rects)
            ):
                continue
            # 表格内的实色底纹矩形（表头红条 + 表体浅蓝底纹等）已由 _add_tables
            # 按面积匹配写进单元格底色，再画一遍会盖住单元格里的文字
            # （如经营目标表公众合计行的 111/39/44/62/60 明明在 XML 里却渲染空白）。
            # 因此：完全落在某表格 bbox 内、不透明、单 re 的实色矩形一律跳过。
            # 半透明（fo<0.98）底纹保留——它们是卡片装饰，不是单元格底色，
            # 且 _add_tables 明确不把半透明矩形当底色（避免运营模式创新 p11 涂白）。
            if table_rects and not is_table_line and items and items[0][0] == "re" and len(items) == 1:
                _fo_rect = drawing.get("fill_opacity")
                _opaque = _fo_rect is None or float(_fo_rect or 1) > 0.98
                if _opaque and drawing.get("fill") and any(
                    tr.x0 - 2 <= rect.x0 and rect.x1 <= tr.x1 + 2
                    and tr.y0 - 2 <= rect.y0 and rect.y1 <= tr.y1 + 2
                    for tr in table_rects
                ):
                    continue
            # 填充透明度：0（完全透明）跳过；0<op<1 用 PPT alpha 画出。
            # 注意：不能用 `opacity or 1`——0.0 是 falsy 会被当成 1，
            # 导致 fill_opacity=0 的黑 rect 被画成纯黑块。
            _fo = drawing.get("fill_opacity")
            fill_alpha = 1.0
            if _fo is not None:
                try:
                    fill_alpha = float(_fo)
                except (TypeError, ValueError):
                    fill_alpha = 1.0
            if fill_alpha <= 0.01:
                continue  # 完全透明，不画

            fill = drawing.get("fill")
            stroke = drawing.get("color")
            stroke_w = max(0.1, float(drawing.get("width") or 1.0))

            def rgb(v):
                if not v or not isinstance(v, (list, tuple)) or len(v) < 3:
                    return None
                return tuple(max(0, min(255, int(round(float(c) * 255)))) for c in v[:3])

            def apply_alpha(sh, alpha: float):
                """给形状的 solid 填充加透明度（a:srgbClr/a:alpha）。"""
                if alpha >= 0.999 or sh is None:
                    return
                try:
                    spPr = sh._element.find(qn("p:spPr"))
                    solid = spPr.find(qn("a:solidFill")) if spPr is not None else None
                    clr = solid.find(qn("a:srgbClr")) if solid is not None else None
                    if clr is not None:
                        alpha_el = clr.find(qn("a:alpha"))
                        if alpha_el is None:
                            alpha_el = OxmlElement("a:alpha")
                            clr.append(alpha_el)
                        alpha_el.set("val", str(int(round(alpha * 100000))))
                except Exception:
                    pass

            item0 = items[0]
            shape = None
            # 细矩形（表格线/分隔线）：作为实心矩形原样画出，宽度/填充忠实保留
            if item0[0] == "re" and len(items) == 1 and (w < 6 or h < 6):
                l, t, sw, sh = tf_transform.rect((rect.x0, rect.y0, rect.x1, rect.y1))
                line_fill = rgb(fill) or rgb(stroke)
                shape = slide.shapes.add_shape(
                    MSO_AUTO_SHAPE_TYPE.RECTANGLE, Emu(l), Emu(t), Emu(max(1, sw)), Emu(max(1, sh))
                )
                if line_fill:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGBColor(*line_fill)
                else:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGBColor(0, 0, 0)
                apply_alpha(shape, fill_alpha)
                shape.line.fill.background()
            elif item0[0] == "re" and len(items) == 1 and w >= 6 and h >= 6:
                l, t, sw, sh = tf_transform.rect((rect.x0, rect.y0, rect.x1, rect.y1))
                shape = slide.shapes.add_shape(
                    MSO_AUTO_SHAPE_TYPE.RECTANGLE, Emu(l), Emu(t), Emu(sw), Emu(sh)
                )
                f = rgb(fill)
                if f:
                    shape.fill.solid()
                    shape.fill.fore_color.rgb = RGBColor(*f)
                    apply_alpha(shape, fill_alpha)
                else:
                    shape.fill.background()
            elif (all(it[0] == "re" for it in items) and 2 <= len(items) <= 24
                  and fill and not stroke):
                # 多个矩形组成的填充块：柱状图柱子、进度条、色块拼条等。
                # 例如全量运营 p5 的柱体是一个 drawing 里 3 个 're'（柱身+高光+描边），
                # 旧逻辑只认 len(items)==1，导致这些形状整块丢失（图表"只剩文字标签"）。
                # 这里逐个矩形先建形状，再合并成一个形状组，保证可整体移动/缩放。
                sub = []
                for it in items:
                    # PyMuPDF 的 're' 项是 ('re', Rect, orientation)，长度 3，不是 5。
                    try:
                        rr = fitz.Rect(it[1])
                    except Exception:
                        continue
                    rx0, ry0, rx1, ry1 = rr.x0, rr.y0, rr.x1, rr.y1
                    if rx1 - rx0 <= 0.3 or ry1 - ry0 <= 0.3:
                        continue
                    l, t, sw, sh = tf_transform.rect((rx0, ry0, rx1, ry1))
                    if sw <= 0 or sh <= 0:
                        continue
                    sp = slide.shapes.add_shape(
                        MSO_AUTO_SHAPE_TYPE.RECTANGLE, Emu(l), Emu(t), Emu(sw), Emu(sh))
                    f = rgb(fill)
                    if f:
                        sp.fill.solid()
                        sp.fill.fore_color.rgb = RGBColor(*f)
                        apply_alpha(sp, fill_alpha)
                    else:
                        sp.fill.background()
                    sp.line.fill.background()
                    sub.append(sp)
                if sub:
                    added += len(sub)
                shape = None  # 已在上面逐个设置完毕
                continue
            elif item0[0] == "l" and len(items) == 1 and len(item0) >= 3:
                p1, p2 = item0[1], item0[2]
                x1 = int(round(tf_transform.ox + p1.x * EMU_PER_PT * tf_transform.scale))
                y1 = int(round(tf_transform.oy + p1.y * EMU_PER_PT * tf_transform.scale))
                x2 = int(round(tf_transform.ox + p2.x * EMU_PER_PT * tf_transform.scale))
                y2 = int(round(tf_transform.oy + p2.y * EMU_PER_PT * tf_transform.scale))
                if (x2 - x1) ** 2 + (y2 - y1) ** 2 < (6 * EMU_PER_PT) ** 2:
                    continue
                shape = slide.shapes.add_connector(
                    MSO_CONNECTOR.STRAIGHT, Emu(x1), Emu(y1), Emu(x2), Emu(y2)
                )
            else:
                # 贝塞尔曲线 / 混合路径 / 多边形 → 采样为折线，原生自由形状重建。
                # 此前含 'c' 的路径全被丢弃（红色箭头、圆点、灯泡图标、飘带、波浪等）。
                # 关键：一个 drawing 常含【多个独立子路径】（如灯泡=灯体+多根光芒，
                # 对勾方块=红块+白勾），必须逐个闭合，否则跨子路径连线 → 乱三角。
                item_tags = {it[0] for it in items if isinstance(it, (list, tuple)) and it}
                if not item_tags.issubset({"l", "c", "re", "qu"}):
                    continue
                complex_path = "c" in item_tags and len(items) > 24
                nseg = 16 if complex_path else 10

                # 按"起点与上一条终点不连续"切分独立子路径
                subpaths: List[List[Tuple[float, float]]] = []
                cur_path: List[Tuple[float, float]] = []
                cur_pt = None
                for it in items:
                    tag = it[0]
                    try:
                        if tag == "l" and len(it) >= 3:
                            p1, p2 = it[1], it[2]
                            if cur_pt is None or abs(cur_pt[0] - p1.x) > 0.6 or abs(cur_pt[1] - p1.y) > 0.6:
                                if len(cur_path) >= 2:
                                    subpaths.append(cur_path)
                                cur_path = []
                                cur_path.append((float(p1.x), float(p1.y)))
                            cur_path.append((float(p2.x), float(p2.y)))
                            cur_pt = (float(p2.x), float(p2.y))
                        elif tag == "c" and len(it) >= 5:
                            p0, c1, c2, p3 = it[1], it[2], it[3], it[4]
                            if cur_pt is None or abs(cur_pt[0] - p0.x) > 0.6 or abs(cur_pt[1] - p0.y) > 0.6:
                                if len(cur_path) >= 2:
                                    subpaths.append(cur_path)
                                cur_path = []
                                cur_path.append((float(p0.x), float(p0.y)))
                            cur_path.extend(_bezier_sample(p0, c1, c2, p3, n=nseg))
                            cur_pt = (float(p3.x), float(p3.y))
                        elif tag == "re" and len(it) >= 5:
                            x0, y0, x1, y1 = float(it[1]), float(it[2]), float(it[3]), float(it[4])
                            if len(cur_path) >= 2:
                                subpaths.append(cur_path)
                            cur_path = []
                            cur_path.extend([(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)])
                            cur_pt = (x0, y0)
                    except Exception:
                        continue
                if len(cur_path) >= 2:
                    subpaths.append(cur_path)

                # ---- 虚线碎段合并 ----
                # PDF 的虚线（dash pattern）在内容流里是一串互不相连的短线段，
                # 例如某文档 p13 的一条点划线：一个 drawing 含 68 个 "l"，被上面
                # "起点不连续就切分" 的规则拆成几十个独立子路径 →
                # 生成几十个 2x2 / 6x2 的 freeform 小方块（视觉上像被拆碎的垃圾）。
                # 这些碎段其实共线、等距、方向一致，应先合并成"一条线"，
                # 再用 PowerPoint 原生虚线（prstDash="dash" / "sysDot"）重建。
                def _sp_bbox__early(sp):
                    return (min(p[0] for p in sp), min(p[1] for p in sp),
                            max(p[0] for p in sp), max(p[1] for p in sp))

                def _is_dash_fragments(sps: List[List[Tuple[float, float]]]) -> bool:
                    """判断这些子路径是否是"虚线被拆成的碎块"。

                    两种形态都要认：
                      A. 描边虚线：每个子路径是两点短线段，dashes 非空。
                      B. 填充虚线（WPS 常见）：虚线其实是**一串实心小矩形**，
                         每个子路径是 4~5 点闭合多边形，整体沿一条直线等距排列。
                         某文档 p13 的那条红色点划线就是 B：一个 drawing 里
                         68 个 "l" 组成 17 个 6x1.6 的小矩形。
                    """
                    if len(sps) < 3:
                        return False
                    bxs = [_sp_bbox__early(sp) for sp in sps]
                    w = max(b[2] for b in bxs) - min(b[0] for b in bxs)
                    h = max(b[3] for b in bxs) - min(b[1] for b in bxs)
                    thin_h = h <= 4.0 and w > 20
                    thin_v = w <= 4.0 and h > 20
                    if not (thin_h or thin_v):
                        return False
                    # 每个碎块自身必须是细长小条（放宽到 4 点闭合多边形）
                    for sp, b in zip(sps, bxs):
                        sw, sh = b[2] - b[0], b[3] - b[1]
                        if len(sp) > 6:
                            return False
                        if thin_h and sh > 4.0:
                            return False
                        if thin_v and sw > 4.0:
                            return False
                    mids = [((b[0] + b[2]) / 2, (b[1] + b[3]) / 2) for b in bxs]
                    if thin_h:
                        base = sum(m[1] for m in mids) / len(mids)
                        if any(abs(m[1] - base) > 1.5 for m in mids):
                            return False
                    else:
                        base = sum(m[0] for m in mids) / len(mids)
                        if any(abs(m[0] - base) > 1.5 for m in mids):
                            return False
                    return True

                _dash_like = _is_dash_fragments(subpaths)
                # 小尺寸复杂图标（含贝塞尔、多子路径，且小于约 60x60pt）：
                # 例如某文档 p37"核心赛道"的红色箭头（34x16，30 个 item、3 条子路径）。
                # 这类图形用 freeform 逐段重建会退化成互不相连的碎块
                # （实测同一个箭头有时被当字形转 PNG 保住，有时被拆成
                #  15x15 + 15x4 + 15x15 三块碎片，视觉上图标就"消失"了）。
                # 图标本来就不需要逐点可编辑，统一转透明 PNG 最稳。
                if (not _dash_like and "c" in item_tags and len(subpaths) >= 2
                        and 0 < w <= 60 and 0 < h <= 60):
                    png_i, pr_i = _render_drawing_png(page, drawing, zoom=6.0)
                    if png_i and pr_i:
                        _ok_i = True
                        try:
                            import numpy as _np
                            from PIL import Image as _Img
                            _im = _Img.open(io.BytesIO(png_i)).convert("RGBA")
                            _a = _np.array(_im)[:, :, 3]
                            _ok_i = (_a > 20).sum() > 0.02 * _a.size
                        except Exception:
                            _ok_i = True
                        if _ok_i:
                            li, ti, wi, hi = tf_transform.rect(pr_i)
                            pic_i = slide.shapes.add_picture(
                                io.BytesIO(png_i), Emu(li), Emu(ti), Emu(wi), Emu(hi))
                            pic_i.name = "VectorPath " + pic_i.name
                            added += 1
                            continue
                if not _dash_like and len(subpaths) >= 12 and "c" in item_tags:
                    # 大量贝塞尔子路径：可能是圆环/齿轮/地图等复杂轮廓，
                    # 逐个建 freeform 会碎成几十个 3x3 小点。
                    # 用 PNG 保真渲染，但**必须先确认渲染结果确有内容**：
                    # 某些 drawing 的 rect 很大而实际只画了角落一个小图形，
                    # 直接贴图会得到一大片透明空白，看起来像内容消失。
                    png_c, pr_c = _render_drawing_png(page, drawing, zoom=5.0)
                    ok_c = False
                    if png_c and pr_c:
                        try:
                            import numpy as _np
                            from PIL import Image as _Img
                            _im = _Img.open(io.BytesIO(png_c)).convert("RGBA")
                            _a = _np.array(_im)[:, :, 3]
                            ok_c = (_a > 20).sum() > 0.02 * _a.size
                        except Exception:
                            ok_c = True
                    if ok_c:
                        lc, tc_, wc, hc = tf_transform.rect(pr_c)
                        pic = slide.shapes.add_picture(
                            io.BytesIO(png_c), Emu(lc), Emu(tc_), Emu(wc), Emu(hc))
                        pic.name = "VectorPath " + pic.name
                        added += 1
                        continue
                if _dash_like:
                    bxs = [_sp_bbox__early(sp) for sp in subpaths]
                    x0 = min(b[0] for b in bxs)
                    y0 = min(b[1] for b in bxs)
                    x1 = max(b[2] for b in bxs)
                    y1 = max(b[3] for b in bxs)
                    horiz = (x1 - x0) >= (y1 - y0)
                    # 统计段长与空隙，推断虚线样式
                    segs = sorted(bxs, key=lambda b: b[0] if horiz else b[1])
                    seg_lens = [(b[2] - b[0]) if horiz else (b[3] - b[1]) for b in segs]
                    gaps = []
                    for a, b in zip(segs, segs[1:]):
                        if horiz:
                            gaps.append(max(0.0, b[0] - a[2]))
                        else:
                            gaps.append(max(0.0, b[1] - a[3]))
                    avg_seg = sum(seg_lens) / max(1, len(seg_lens))
                    avg_gap = sum(gaps) / max(1, len(gaps)) if gaps else 0.0
                    # 段很短且间隙大 → 点线；否则虚线
                    if avg_seg <= 3.5 and avg_gap > avg_seg:
                        dash_val = "sysDot"
                    elif avg_seg <= 6.0:
                        dash_val = "sysDash"
                    else:
                        dash_val = "dash"

                    cy = (y0 + y1) / 2 if horiz else None
                    cx = (x0 + x1) / 2 if not horiz else None
                    if horiz:
                        sx, sy = x0, (y0 + y1) / 2
                        ex, ey = x1, (y0 + y1) / 2
                    else:
                        sx, sy = (x0 + x1) / 2, y0
                        ex, ey = (x0 + x1) / 2, y1
                    _l, _t, _w, _h = tf_transform.rect(
                        (min(sx, ex), min(sy, ey), max(sx, ex), max(sy, ey)))
                    _ln = slide.shapes.add_connector(
                        MSO_CONNECTOR.STRAIGHT,
                        Emu(int(round(sx * EMU_PER_PT * tf_transform.scale + tf_transform.ox))),
                        Emu(int(round(sy * EMU_PER_PT * tf_transform.scale + tf_transform.oy))),
                        Emu(int(round(ex * EMU_PER_PT * tf_transform.scale + tf_transform.ox))),
                        Emu(int(round(ey * EMU_PER_PT * tf_transform.scale + tf_transform.oy))),
                    )
                    # 颜色：描边虚线取 stroke，填充虚线（实心小色条）取 fill
                    _sc = rgb(stroke) or rgb(fill)
                    if _sc:
                        _ln.line.color.rgb = RGBColor(*_sc)
                    # 线宽尽量贴合原图碎块厚度（水平虚线的块高）
                    _thick = (y1 - y0) if horiz else (x1 - x0)
                    _ln.line.width = Pt(tf_transform.pt(max(stroke_w, _thick * 0.9)))
                    # 写入原生虚线样式
                    try:
                        ln_el = _ln.line._get_or_add_ln()
                        for _tag in ("a:prstDash",):
                            _old = ln_el.find(qn(_tag))
                            if _old is not None:
                                ln_el.remove(_old)
                        _pd = OxmlElement("a:prstDash")
                        _pd.set("val", dash_val)
                        ln_el.append(_pd)
                    except Exception:
                        pass
                    _ln.name = "DashedLine " + _ln.name
                    added += 1
                    continue

                def _sp_bbox(sp):
                    return (min(p[0] for p in sp), min(p[1] for p in sp),
                            max(p[0] for p in sp), max(p[1] for p in sp))

                # ---- 同心细边框 → 原生描边矩形 ----
                # PDF 里大量"线框"其实是**两条反向绕行的同心矩形 + even-odd 填充**：
                # 外框 31.0~181.9、内框 31.0~181.3，只差 0.6pt。按 even-odd 规则
                # 中间是"洞"，视觉上就是一圈 0.6pt 细线（某文档 p12 左侧"业务痛点"框、
                # p16~p27 的卡片框、p29~p31 的表格外框全是这种）。
                # 逐条子路径实心填充 → 两条路径各自填满，叠成大色块，
                # 就是用户看到的"线框被当成色块"（红线变红底、灰框变灰块）。
                # 正确做法：识别出这类图形，直接建成 PPT 原生矩形描边——
                # 既忠实还原 0.3~2pt 的线宽，又完全可编辑（不会像 PNG 那样像素化）。
                def _rect_like(sp, tol: float = 1.5) -> bool:
                    """顶点是否全部落在自身 bbox 的四条边上（矩形/圆角矩形）。"""
                    if len(sp) < 4 or len(sp) > 64:
                        return False
                    x0, y0, x1, y1 = _sp_bbox(sp)
                    if x1 - x0 < 1.0 or y1 - y0 < 1.0:
                        return False
                    for _x, _y in sp:
                        _de = min(abs(_x - x0), abs(_x - x1),
                                  abs(_y - y0), abs(_y - y1))
                        if _de > tol:
                            return False
                    return True

                if fill and 2 <= len(subpaths) <= 24 and "c" not in item_tags and "qu" not in item_tags:
                    _boxes = [_sp_bbox(sp) for sp in subpaths]
                    _rects_ok = all(_rect_like(sp) for sp in subpaths)
                    if _rects_ok:
                        # 取最外圈的 bbox 作为线框位置
                        _ox0 = min(b[0] for b in _boxes)
                        _oy0 = min(b[1] for b in _boxes)
                        _ox1 = max(b[2] for b in _boxes)
                        _oy1 = max(b[3] for b in _boxes)
                        _ow, _oh = _ox1 - _ox0, _oy1 - _oy0
                        # 各圈之间的最大边距：细线框各圈几乎重合（差 0.3~2pt）
                        _gap = 0.0
                        for _b in _boxes:
                            _gap = max(_gap,
                                       abs(_b[0] - _ox0), abs(_b[1] - _oy0),
                                       abs(_b[2] - _ox1), abs(_b[3] - _oy1))
                        # 间距 ≤2.4pt 且占外框比例很小 = 细线框（真色块的内外差会是几十 pt）
                        if (0.15 <= _gap <= 2.4 and _ow > 8 and _oh > 8
                                and _ow * _oh > 400 and _gap <= max(_ow, _oh) * 0.06):
                            _bl, _bt, _bw, _bh = tf_transform.rect((_ox0, _oy0, _ox1, _oy1))
                            _bw = max(_bw, 1)
                            _bh = max(_bh, 1)
                            try:
                                _fr = slide.shapes.add_shape(
                                    MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                                    Emu(_bl), Emu(_bt), Emu(_bw), Emu(_bh))
                                _fc = rgb(fill)
                                # 细边框：内部必须透空，只留一圈线
                                _fr.fill.background()
                                if _fc:
                                    _fr.line.color.rgb = RGBColor(*_fc)
                                _fr.line.width = Pt(
                                    tf_transform.pt(max(_gap, 0.35) * 0.9))
                                _strip_theme_style(_fr)
                                _fr.name = "②装饰-线框"
                                added += 1
                            except Exception as exc:
                                logger.debug("同心细边框重建失败: %s", exc)
                            continue

                # 复合路径检测：多个闭合子路径且存在【嵌套包含】关系（带洞图标，
                # 如"红色方块 + 内部白色对勾"）。
                # PPT 原生自由形状不支持 even-odd 填充规则，强行拆开会互相覆盖，
                # 把整块内部填成色块 → 改用透明 PNG 保真渲染。
                _nested = False
                if fill and len(subpaths) >= 2:
                    boxes = [_sp_bbox(sp) for sp in subpaths]
                    for a in range(len(boxes)):
                        for b in range(len(boxes)):
                            if a == b:
                                continue
                            ax0, ay0, ax1, ay1 = boxes[a]
                            bx0, by0, bx1, by1 = boxes[b]
                            if ax0 < bx0 and ay0 < by0 and ax1 > bx1 and ay1 > by1:
                                # b 被 a 包含。旧阈值 0.92 只识别"中间有大洞"的图标，
                                # 会漏掉 WPS 的细边框环形路径（内外宽高差 <2%），
                                # 导致灰框/橙框/红框被填成实心大色块。
                                if (bx1 - bx0) < 0.9999 * (ax1 - ax0):
                                    _nested = True
                                    break
                        if _nested:
                            break
                if _nested:
                    png, pr = _render_drawing_png(page, drawing, zoom=5.0)
                    if png and pr:
                        l2, t2, w2, h2 = tf_transform.rect(pr)
                        pic = slide.shapes.add_picture(
                            io.BytesIO(png), Emu(l2), Emu(t2), Emu(w2), Emu(h2)
                        )
                        pic.name = "VectorPath " + pic.name
                        added += 1
                    shape = None
                    continue

                scale = EMU_PER_PT * tf_transform.scale
                sub_shapes = []
                for raw in subpaths:
                    # 相邻去重
                    pts = []
                    for p in raw:
                        if not pts or abs(p[0] - pts[-1][0]) > 0.02 or abs(p[1] - pts[-1][1]) > 0.02:
                            pts.append(p)
                    if len(pts) < 2:
                        continue
                    _closed = bool(fill) and len(pts) > 2 and (
                        abs(pts[-1][0] - pts[0][0]) < 0.8 and abs(pts[-1][1] - pts[0][1]) < 0.8
                    )
                    if _closed and len(pts) > 3:
                        pts.pop()
                    if len(pts) < 2:
                        continue
                    # 退化形状：所有点几乎重合（宽高都 <0.5pt）→ 不可见。
                    # 建成 0x0 的空 freeform 只会在"选择窗格"里堆垃圾。
                    # 注意：宽=0 但有高的**纯竖线**是合法内容（表格竖线），不能删。
                    _pw = max(p[0] for p in pts) - min(p[0] for p in pts)
                    _ph = max(p[1] for p in pts) - min(p[1] for p in pts)
                    if _pw < 0.5 and _ph < 0.5:
                        continue
                    # build_freeform 的局部坐标是"相对首点"的：
                    # convert_to_shape(left, top) 里的 left/top 对应【首点】位置，
                    # 而 custGeom 里的顶点都相对首点。若用 bbox 左上角当原点，
                    # 首点不在左上角时整个形状会偏移（圆形会跑位/为0）。
                    # 因此这里直接以首点作为原点，局部点 = 各点 - 首点。
                    first_x, first_y = pts[0]
                    local = [(px - first_x, py - first_y) for px, py in pts]
                    builder = slide.shapes.build_freeform(scale=(scale, scale)).add_line_segments(
                        local, close=_closed
                    )
                    ox = Emu(int(round(tf_transform.ox + first_x * scale)))
                    oy = Emu(int(round(tf_transform.oy + first_y * scale)))
                    sub_shapes.append(builder.convert_to_shape(ox, oy))
                if not sub_shapes:
                    continue
                f = rgb(fill)
                for shape in sub_shapes:
                    if f:
                        shape.fill.solid()
                        shape.fill.fore_color.rgb = RGBColor(*f)
                        apply_alpha(shape, fill_alpha)
                    else:
                        shape.fill.background()
                shape = sub_shapes[-1]  # 后续 stroke 统一设置到所有子形状
                for _ss in sub_shapes:
                    _sc = rgb(stroke)
                    if _sc:
                        _ss.line.color.rgb = RGBColor(*_sc)
                    else:
                        _ss.line.fill.background()
                    _ss.line.width = Pt(tf_transform.pt(stroke_w))
                added += len(sub_shapes)
                shape = None  # stroke 已在此分支设置完毕

            if shape is not None:
                sc = rgb(stroke)
                if sc:
                    shape.line.color.rgb = RGBColor(*sc)
                else:
                    shape.line.fill.background()
                shape.line.width = Pt(tf_transform.pt(stroke_w))
                added += 1
        except Exception as exc:
            logger.debug("形状插入失败: %s", exc)
    return added


# ---------------------------------------------------------------------------
# 主构建函数
# ---------------------------------------------------------------------------

def build_native(
    doc: fitz.Document,
    analyses: List[PageAnalysis],
    wm_report: WatermarkReport,
    output_path: str,
    layout: str = "auto",
    progress=None,
    add_tables: bool = True,
    add_images: bool = True,
    add_shapes: bool = True,
    skip_watermarks: bool = True,
    use_ocr: bool = True,
) -> dict:
    """原生可编辑模式：全程不铺整页底图，只生成原生 PPT 对象。"""
    from .ocr_overlay import (
        has_ocr, build_ocr_textlines, detect_inline_text_rows,
        build_flat_background, _is_flat_bitmap_page,
    )

    ocr_on = bool(use_ocr and has_ocr())
    prs = Presentation()
    slide_w, slide_h = _configure_slide_size(prs, layout, doc)
    total = len(doc)

    wm_by_page: Dict[int, list] = {}
    if wm_report:
        for h in wm_report.hits:
            wm_by_page.setdefault(h.page_index, []).append(h)

    report = {
        "mode": "native",
        "pages": total,
        "textboxes": 0,
        "tables": 0,
        "images": 0,
        "shapes": 0,
        "watermark_lines_skipped": 0,
        "ocr_textboxes": 0,
        "ocr_enabled": ocr_on,
    }

    from .builder import _is_watermark_line

    for i, page in enumerate(doc):
        if progress:
            progress(i, total, f"原生重建第 {i + 1}/{total} 页")

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        analysis = analyses[i] if i < len(analyses) else analyze_document([page])[0]
        tf_transform = Transform(page.rect.width, page.rect.height, slide_w, slide_h)
        page_wm_hits = wm_by_page.get(i, [])

        # 背景色：用页面采样色设置为幻灯片原生背景（不是图片）
        try:
            from .utils import detect_page_background
            bg = detect_page_background(page)
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor(*bg)
        except Exception:
            pass

        # 表格（先建，便于形状/文字排除）——从矢量线聚类网格，不依赖 find_tables
        table_rects: List[fitz.Rect] = []
        grids: List[Dict] = []
        if add_tables:
            grids = _all_table_grids(page)
            n_tab, table_rects = _add_tables(slide, page, tf_transform, grids=grids)
            report["tables"] += n_tab

        # PDF 内容流顺序：稍后用于修正 z-order，避免背景图盖住表格
        try:
            drawings = list(page.get_drawings() or [])
        except Exception:
            drawings = []
        img_orders, dr_orders, grid_orders = _content_orders(
            page, analysis.images, drawings, grids
        )

        # 纯位图页（拍照/截图课件）：整页一张不透明图、无文字层、无矢量。
        # 这类页若只贴图就是图片式 PPT；必须先 OCR 出文字，把图中原文字擦除
        # 生成净底图，再叠加可编辑文字，才能实现真正可编辑。
        # 关键：必须同时满足「无文字层」，否则 WPS 文档（有文字层但带整页背景图）
        # 会被误判为纯位图页，导致背景图被擦字替换、正常文字渲染被跳过。
        _page_text_len = len(page.get_text().strip())
        flat_page = bool(ocr_on and _page_text_len < 30 and _is_flat_bitmap_page(page))
        flat_ocr_lines = []
        flat_clean_png = b""
        if flat_page:
            try:
                flat_ocr_lines, _ = build_ocr_textlines(page, analysis)
                flat_clean_png = build_flat_background(page, flat_ocr_lines)
            except Exception as exc:
                logger.warning("第 %d 页纯位图 OCR 失败: %s", i + 1, exc)
                flat_page = False

        # 图片
        if add_images:
            if flat_page and flat_clean_png:
                # 用净底图替换整页原图（擦掉了烘焙文字，避免与可编辑文字重影）
                left, top, width, height = tf_transform.rect(page.rect)
                try:
                    slide.shapes.add_picture(
                        io.BytesIO(flat_clean_png), Emu(left), Emu(top),
                        width=Emu(width), height=Emu(height),
                    )
                    report["images"] += 1
                except Exception as exc:
                    logger.warning("第 %d 页净底图插入失败，回退原图: %s", i + 1, exc)
                    report["images"] += _add_images(slide, analysis.images, tf_transform)
            else:
                report["images"] += _add_images(slide, analysis.images, tf_transform)

        # 形状
        if add_shapes:
            # 预先算出水印行的 bbox：字形路径若只落在水印行内，说明其文本层
            # 会被删除，字形是唯一内容，必须 PNG 保留（某些纯矢量标题文档即此类）。
            watermark_line_bboxes = []
            for _ln in analysis.lines:
                if _is_watermark_line(_ln, page_wm_hits, page):
                    watermark_line_bboxes.append(fitz.Rect(_ln.bbox))
            report["shapes"] += _add_shapes(
                slide, page, tf_transform, table_rects, analysis.lines,
                watermark_line_bboxes=watermark_line_bboxes,
            )

        # 文本：逐行、逐 span 样式
        table_rect_tuples = [tuple(r) for r in table_rects]
        # 预处理：标记水印行，并处理被换行拆散的短语（如「内部资料 注意保」+「密」）
        wm_flags = []
        for line in analysis.lines:
            wm_flags.append(
                bool(skip_watermarks and _is_watermark_line(line, page_wm_hits, page))
            )
        # 若上一行是水印且其文本被截断（无句号结尾），紧邻下方的极短行也一并跳过
        for idx in range(len(analysis.lines) - 1):
            if not wm_flags[idx]:
                continue
            cur = analysis.lines[idx]
            nxt = analysis.lines[idx + 1]
            if wm_flags[idx + 1]:
                continue
            nxt_text = nxt.text.strip()
            if 0 < len(nxt_text) <= 3 and nxt.bbox[1] - cur.bbox[3] < cur.max_size * 1.6:
                wm_flags[idx + 1] = True

        # Type3 字体导出的文字层颜色常是黑色，但原稿里红底/深色底上的字是白色。
        # 从矢量填充块推断：文字中心落在深色实心底上且字色为黑 → 改为白字。
        dark_rects = []
        _text_line_rects = [fitz.Rect(ln.bbox) for ln in analysis.lines]
        for dr in drawings:
            fill = dr.get("fill")
            if not fill or len(fill) < 3:
                continue
            fo = dr.get("fill_opacity")
            if fo is not None and float(fo) < 0.9:
                continue
            lum = 0.299 * float(fill[0]) + 0.587 * float(fill[1]) + 0.114 * float(fill[2])
            if lum < 0.35:
                rr = fitz.Rect(dr.get("rect") or (0, 0, 0, 0))
                # 必须是大面积实心底（红条/深色块），不能是 Type3 字形轮廓，
                # 否则正文自己的字形会把自身文字误判成白字而消失。
                if rect_area(rr) < 2000:
                    continue
                if any(
                    tb.x0 - 2 <= rr.x0 and rr.x1 <= tb.x1 + 2
                    and tb.y0 - 2 <= rr.y0 and rr.y1 <= tb.y1 + 2
                    for tb in _text_line_rects
                ):
                    continue
                dark_rects.append(rr)

        # 收集需要渲染为文本框的行（排除表格内文字与水印行）
        render_lines: List[TextLine] = []
        page_w, page_h = page.rect.width, page.rect.height
        bg_pix = _render_page_bg(page)
        for line, is_wm in zip(analysis.lines, wm_flags):
            # 跳过页面外溢出的文字行：这类多为斜向平铺水印被切到页边的碎片
            # （如某文档 "xxxx 2025-01-09 09:31:45" 的 "1:45" 碎片，
            #  bbox x0/y0 为负）。正文不会落在页外，阈值放宽到 10pt 避免误裁。
            lx0, ly0, lx1, ly1 = line.bbox
            if lx0 < -10 or ly0 < -10 or lx1 > page_w + 10 or ly1 > page_h + 10:
                continue
            # 跳过表格内文字（表格已原生重建，避免重复）
            if any(
                _in_any_rect(fitz.Rect(line.bbox), [fitz.Rect(r)], ratio=0.5)
                for r in table_rect_tuples
            ):
                continue
            # 跳过水印文字（无底图 → 水印彻底消失）
            if is_wm:
                report["watermark_lines_skipped"] += 1
                continue
            # 保留 PDF span 的原始颜色，不再做"深底黑字改白"。
            # 原因：PDF 中真正深底上的白字，其 span.color 本身就是 0xFFFFFF
            # （已验证某些深色底页面「业务痛点」「经营决策从经验驱动」= 0xffffff）；
            # 而白/浅底上的正文是 0x000000。任何基于背景采样的"反白"都会误伤：
            # 采样点落到相邻红框线/红表头时，整行黑字被反白 → 白底白字消失。
            # 某类文档 p15/p33 及全篇 290 处均因此丢失。直接信任原始颜色即可。
            render_lines.append(line)

        # 段落聚合渲染：连续同段行合成一个文本框，项目符号用悬挂缩进
        render_lines.sort(key=lambda ln: (ln.bbox[1], ln.bbox[0]))
        report["textboxes"] += _add_paragraphs(slide, render_lines, tf_transform)

        # OCR 文字补全：逐字切片横幅 / 无文字层页面的文字 → 可编辑文本框
        if ocr_on:
            try:
                # inline 艺术字标题：OCR 错字率高，直接高清渲染保留原字形
                rendered_rows = detect_inline_text_rows(page)
                if rendered_rows:
                    _add_rendered_inline_rows(slide, rendered_rows, tf_transform)
                # 纯位图页复用前面已校正颜色的 OCR 结果；其余页走常规 OCR
                if flat_page and flat_ocr_lines:
                    ocr_lines = flat_ocr_lines
                else:
                    ocr_lines, _ = build_ocr_textlines(page, analysis)
                if ocr_lines:
                    report["ocr_textboxes"] += _add_ocr_lines(slide, ocr_lines, tf_transform)
            except Exception as exc:
                logger.warning("第 %d 页 OCR 失败，跳过: %s", i + 1, exc)

        # 关键修复：按 PDF 内容流重新排列 z-order。
        # 之前"表格先建、图片后贴"让整页背景/边框图片盖住表格与图表，
        # 用户看到的就是"大面积内容缺失"。
        try:
            _reorder_shapes_by_content_stream(
                slide, page, tf_transform, analysis.images, grids,
                img_orders, dr_orders, grid_orders,
            )
        except Exception as exc:
            logger.warning("第 %d 页 z-order 还原失败: %s", i + 1, exc)

        # 语义化命名：让"选择窗格"能一眼看清层级，而不是一堆 Rectangle 8 / TextBox 46
        try:
            _name_shapes_by_layer(slide)
        except Exception as exc:
            logger.debug("第 %d 页形状命名失败: %s", i + 1, exc)

        # 去掉所有形状的 <p:style> 主题引用。
        # 否则"无填充描边框"会被主题 accent1 补成实心红色块（p64 大块红底）。
        try:
            for _sh in slide.shapes:
                _strip_theme_style(_sh)
        except Exception as exc:
            logger.debug("第 %d 页去除主题样式失败: %s", i + 1, exc)

        # 层内细化：大底板必须压在同层装饰之下，文字必须最上。
        # 否则会出现"半透明底板盖住图标/线条"的观感问题（某文档 p13）。
        try:
            _refine_layer_order(slide)
        except Exception as exc:
            logger.debug("第 %d 页层内排序失败: %s", i + 1, exc)

    if progress:
        progress(total, total, "保存文件")
    prs.save(output_path)
    report["output"] = output_path
    return report


__all__ = ["build_native", "Transform"]
