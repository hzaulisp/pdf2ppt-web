# -*- coding: utf-8 -*-
"""OCR 文字补全层：把 PDF 里以「逐字切片图片 / 烘焙图片」形式存在的文字，
用 OCR 识别成可编辑的 PowerPoint 文本框。

背景：WPS 导出的 PPT 常把特殊字体的文字逐字切成透明小图（每字一张 84x84px
图片 + smask），或把封面大标题烘焙进背景图。这些文字既不在 PDF 文字层，
analyzer 也只提取大图（忽略逐字小图），导致 native 模式重建后文字缺失。

本模块提供：
- has_ocr(): 检测 OCR 引擎是否可用（rapidocr_onnxruntime）
- detect_char_image_rows(): 从 page.get_images() 找逐字切片图片簇并按行聚类
- ocr_region(): 用 PyMuPDF 高清渲染指定区域后 OCR，返回 [(bbox, text, score)]
- build_ocr_textlines(): 综合逐字行 + 无文字层整页，生成可编辑文本行

所有 OCR 结果以 (bbox_pt, text, font_size_pt, color_rgb, bold) 形式返回，
交由 native_builder 生成原生文本框。OCR 是「可选增强」，失败时静默降级，
不影响原有构建流程。
"""

from __future__ import annotations

import logging
from dataclasses import dataclass
from typing import List, Optional, Sequence, Tuple

import fitz

from .utils import rect_area

logger = logging.getLogger("pdf2ppt.ocr_overlay")

# OCR 引擎单例（延迟加载，避免无 OCR 时 import 报错）
_ocr_engine = None
_ocr_available: Optional[bool] = None


def has_ocr() -> bool:
    """检测 OCR 引擎是否可用。"""
    global _ocr_available, _ocr_engine
    if _ocr_available is not None:
        return _ocr_available
    try:
        from rapidocr_onnxruntime import RapidOCR
        _ocr_engine = RapidOCR()
        _ocr_available = True
        logger.info("OCR 引擎就绪：rapidocr_onnxruntime")
    except Exception as exc:
        _ocr_available = False
        logger.warning("OCR 引擎不可用，跳过 OCR 文字补全：%s", exc)
    return _ocr_available


@dataclass
class RenderedTextRow:
    """以高清渲染保留原字形的 inline 文字行（OCR 对小艺术字不可靠时使用）。"""
    bbox: Tuple[float, float, float, float]
    data: bytes


@dataclass
class OcrLine:
    """一条 OCR 识别出的文本行（PDF pt 坐标）。"""
    bbox: Tuple[float, float, float, float]
    text: str
    size_pt: float
    color: Tuple[int, int, int]
    bold: bool
    score: float
    source: str  # "char_images" | "page" | "text_image"
    masked_spans: Tuple[str, ...] = ()  # 这些子串已有原生文字层，OCR 中需透明
    skew: float = 0.0  # 文本行倾斜角(度)，斜排艺术字很大，跳过重建以保留原样


# ---------------------------------------------------------------------------
# 逐字切片图片行检测
# ---------------------------------------------------------------------------

def _char_images(page: fitz.Page) -> List[Tuple[float, float, float, float, int]]:
    """找出页面中疑似「逐字切片」的小图片（含 inline image, xref=0）。

    WPS 的标题副标题常用 inline image 逐字切图，page.get_images() 不返回它们；
    必须用 get_image_info(xrefs=True) 才能拿到。返回 [(x0,y0,x1,y1,xref)]。
    """
    out = []
    seen_bbox = set()
    try:
        infos = page.get_image_info(xrefs=True)
    except Exception:
        infos = []
    for im in infos:
        r = fitz.Rect(im.get("bbox") or (0, 0, 0, 0))
        w, h = r.width, r.height
        # 单字大小：8~30pt 宽高；标点过窄由行聚类容错
        if not (8 <= w <= 30 and 8 <= h <= 32):
            continue
        key = (round(r.x0, 1), round(r.y0, 1), round(r.x1, 1), round(r.y1, 1))
        if key in seen_bbox:
            continue
        seen_bbox.add(key)
        out.append((r.x0, r.y0, r.x1, r.y1, int(im.get("xref") or 0)))
    return out


def detect_char_image_rows(
    page: fitz.Page,
    y_tol: float = 6.0,
    gap_tol: float = 12.0,
    exclude_inline: bool = False,
) -> List[fitz.Rect]:
    """把逐字小图按同一行聚类，返回每行的整体 bbox（PDF pt）。"""
    chars = _char_images(page)
    if len(chars) < 4:  # 至少 4 个字才认为是逐字文本行
        return []
    # 按 y 中心聚类
    chars.sort(key=lambda c: (c[1], c[0]))
    rows: List[List[Tuple]] = []
    for c in chars:
        cy = (c[1] + c[3]) / 2
        placed = False
        for row in rows:
            row_cy = sum((r[1] + r[3]) / 2 for r in row) / len(row)
            if abs(cy - row_cy) <= y_tol:
                row.append(c)
                placed = True
                break
        if not placed:
            rows.append([c])
    result = []
    for row in rows:
        if len(row) < 4:
            continue
        row.sort(key=lambda c: c[0])
        # 只有 inline 逐字图（xref=0）才按大间隔拆成多个栏目标题；
        # XObject 横幅的彩色数字与正文间隔较大，拆开会把一句话割裂。
        if all(c[4] == 0 for c in row):
            groups = [[row[0]]]
            for c in row[1:]:
                gap = c[0] - groups[-1][-1][2]
                if gap > gap_tol * 2:
                    groups.append([c])
                else:
                    groups[-1].append(c)
        else:
            groups = [row]
        for group in groups:
            if len(group) < 4:
                continue
            # inline 艺术字标题已由 detect_inline_text_rows 高清渲染，
            # 再叠 OCR 会出现错字/重影
            if (
                exclude_inline
                and all(c[4] == 0 for c in group)
                and 120 <= min(c[1] for c in group) <= 300
            ):
                continue
            x0 = min(c[0] for c in group)
            y0 = min(c[1] for c in group)
            x1 = max(c[2] for c in group)
            y1 = max(c[3] for c in group)
            gaps = [group[i + 1][0] - group[i][2] for i in range(len(group) - 1)]
            if gaps and sum(1 for g in gaps if g <= gap_tol) < len(gaps) * 0.6:
                continue
            if x1 - x0 < 30:
                continue
            result.append(fitz.Rect(x0, y0, x1, y1))
    return result


def _text_spans_in_rect(page: fitz.Page, rect: fitz.Rect) -> List[Tuple[str, fitz.Rect, float, Tuple[int, int, int], int]]:
    """返回落在 rect 内的 PDF 文字层 span，用于避免 OCR 与原生文字重复。"""
    out = []
    try:
        blocks = page.get_text("dict").get("blocks", [])
    except Exception:
        return out
    for b in blocks:
        if b.get("type") != 0:
            continue
        for line in b.get("lines", []):
            for sp in line.get("spans", []):
                txt = (sp.get("text") or "").strip()
                if not txt:
                    continue
                sr = fitz.Rect(sp.get("bbox") or (0, 0, 0, 0))
                center = fitz.Point((sr.x0 + sr.x1) / 2, (sr.y0 + sr.y1) / 2)
                expanded = fitz.Rect(rect.x0 - 3, rect.y0 - 5, rect.x1 + 3, rect.y1 + 5)
                if expanded.contains(center):
                    color = int(sp.get("color", 0))
                    rgb = ((color >> 16) & 255, (color >> 8) & 255, color & 255)
                    out.append((txt, sr, float(sp.get("size", 12)), rgb, int(sp.get("flags", 0))))
    return out


def split_ocr_by_text_spans(
    page: fitz.Page, rect: fitz.Rect, text: str
) -> List[Tuple[str, fitz.Rect]]:
    """按【原生 span 的真实 bbox】切开 OCR 文本，给彩色数字留出准确空位。

    旧做法按字符比例切，导致白字压到数字上；span bbox 来自 PDF，
    前后两段各自按剩余宽度重算字号，就能干净对齐。
    """
    spans = [s for s in _text_spans_in_rect(page, rect) if s[0] and s[0] in text]
    if not spans:
        return [(text, rect)]
    spans.sort(key=lambda s: s[1].x0)
    pieces = [(text, rect)]
    for span_text, span_rect, _, _, _ in spans:
        next_pieces = []
        for seg_text, seg_rect in pieces:
            pos = seg_text.find(span_text)
            if pos < 0:
                next_pieces.append((seg_text, seg_rect))
                continue
            before = seg_text[:pos]
            after = seg_text[pos + len(span_text):]
            if before.strip():
                next_pieces.append((
                    before,
                    fitz.Rect(seg_rect.x0, seg_rect.y0, min(span_rect.x0, seg_rect.x1), seg_rect.y1),
                ))
            if after.strip():
                next_pieces.append((
                    after,
                    fitz.Rect(max(span_rect.x1, seg_rect.x0), seg_rect.y0, seg_rect.x1, seg_rect.y1),
                ))
        pieces = next_pieces
    return [(t, r) for t, r in pieces if r.width > 1 and t.strip()]


def detect_text_image_regions(page: fitz.Page, char_rows: Sequence[fitz.Rect]) -> List[fitz.Rect]:
    """检测「整块烘焙文字图」：标题/栏目标题等单张透明文字图。

    排除已由逐字行覆盖的区域、横幅(height>45)与表格小图。
    """
    out = []
    try:
        infos = page.get_image_info(xrefs=True)
    except Exception:
        return out
    for im in infos:
        r = fitz.Rect(im.get("bbox") or (0, 0, 0, 0))
        w, h = r.width, r.height
        # 只取页眉单行文字图；栏目标题图本身已正确显示，再叠 OCR 反而重影/错字
        top_title = r.y1 <= 85 and 150 <= w <= 700 and 15 <= h <= 45
        if not top_title:
            continue
        if any(rect_area(r & cr) > 0.35 * min(rect_area(r), rect_area(cr)) for cr in char_rows):
            continue
        # 已有文字层覆盖的图不重复 OCR
        spans = _text_spans_in_rect(page, r)
        if len("".join(s[0] for s in spans)) >= 2:
            continue
        out.append(r)
    return out


# ---------------------------------------------------------------------------
# OCR 区域
# ---------------------------------------------------------------------------

def _background_luminance(page: fitz.Page, clip: fitz.Rect) -> float:
    """采样区域四角背景亮度（0=黑 255=白）。"""
    try:
        c = fitz.Rect(clip)
        # 取区域上方一点的空白处作为背景参考
        probe = fitz.Rect(c.x0, max(0, c.y0 - c.height * 0.6), c.x1, max(0.1, c.y0 - c.height * 0.1))
        probe &= page.rect
        if probe.is_empty:
            probe = c
        pix = page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5), clip=probe)
        samples = []
        for px, py in [(1, 1), (pix.width - 2, 1), (1, pix.height - 2), (pix.width - 2, pix.height - 2)]:
            if 0 <= px < pix.width and 0 <= py < pix.height:
                samples.append(sum(pix.pixel(px, py)) / 3)
        return sum(samples) / len(samples) if samples else 128
    except Exception:
        return 128


def _dominant_text_color(page: fitz.Page, clip: fitz.Rect, source: str = "page") -> Tuple[int, int, int]:
    """推断 OCR 文字颜色。

    关键：OCR 区域常与其他装饰文字重叠，直接用 get_text 取色会取错
    （如 p4 取到紫色 "2.4GB" 而非横幅白字）。因此：
    - 逐字图片行：逐字图是白字（透明 smask + 白色像素），背景通常深色 → 白字。
    - 纯图片页：按背景明暗自动取白字(深底)/黑字(浅底)。
    - 只有在没有任何背景线索时才回退到文字层取色。
    """
    lum = _background_luminance(page, clip)
    if source == "char_images":
        # 逐字切片图几乎都是浅色字叠在彩色横幅上
        return (255, 255, 255) if lum < 190 else (0, 0, 0)
    # 纯图片页：深底白字，浅底黑字
    return (255, 255, 255) if lum < 128 else (0, 0, 0)


def ocr_region(page: fitz.Page, rect: fitz.Rect, zoom: float = 3.0) -> List[Tuple[fitz.Rect, str, float]]:
    """渲染指定区域并 OCR。返回 [(PDF pt bbox, text, score)]。"""
    if not has_ocr():
        return []
    try:
        # 稍微外扩，避免切掉边缘字符
        pad = rect.height * 0.15
        clip = fitz.Rect(rect.x0 - pad, rect.y0 - pad, rect.x1 + pad, rect.y1 + pad)
        clip &= page.rect
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip)
        import numpy as np
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        if pix.n == 4:
            img = img[:, :, :3]
        result, _ = _ocr_engine(img)
        out = []
        sx = clip.width / pix.width
        sy = clip.height / pix.height
        for item in (result or []):
            box, text, score = item[0], item[1], float(item[2])
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            bx0 = clip.x0 + min(xs) * sx
            bx1 = clip.x0 + max(xs) * sx
            by0 = clip.y0 + min(ys) * sy
            by1 = clip.y0 + max(ys) * sy
            out.append((fitz.Rect(bx0, by0, bx1, by1), text.strip(), score))
        return out
    except Exception as exc:
        logger.warning("OCR 区域失败: %s", exc)
        return []


def ocr_region_full(page: fitz.Page, rect: fitz.Rect, zoom: float = 2.5):
    """整页 OCR，返回 [(bbox, text, score, skew_deg)]。

    skew 为检测框首边与水平线夹角(度)。斜排艺术字（如页内装饰大字）
    skew 可达 15~45°，这类行不适合转成轴对齐可编辑文字，应保留原图。
    """
    if not has_ocr():
        return []
    try:
        import math
        import numpy as np
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=rect)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        if pix.n == 4:
            img = img[:, :, :3]
        result, _ = _ocr_engine(img)
        sx = rect.width / pix.width
        sy = rect.height / pix.height
        out = []
        for item in (result or []):
            box, text, score = item[0], item[1], float(item[2])
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            bx0 = rect.x0 + min(xs) * sx
            bx1 = rect.x0 + max(xs) * sx
            by0 = rect.y0 + min(ys) * sy
            by1 = rect.y0 + max(ys) * sy
            try:
                dx = box[1][0] - box[0][0]
                dy = box[1][1] - box[0][1]
                skew = abs(math.degrees(math.atan2(dy, dx)))
                if skew > 90:
                    skew = 180 - skew
            except Exception:
                skew = 0.0
            out.append((fitz.Rect(bx0, by0, bx1, by1), text.strip(), score, skew))
        return out
    except Exception as exc:
        logger.warning("整页 OCR 失败: %s", exc)
        return []


def _has_alpha_title_image(page: fitz.Page) -> bool:
    """页面是否已有「现成的大字标题」（带 smask 的艺术字图 / 整页设计图）。

    这类页的标题已烘焙在图里并完美显示，无需 OCR 叠加（否则重影）。
    判据：
      1) 带 smask 且渲染宽度 > 200pt 的图（艺术字标题）；
      2) 覆盖 >=70% 页面积的图（整页设计图，标题烘焙其中，如封面/城市过渡页）。
    """
    try:
        page_area = page.rect.width * page.rect.height
        seen = set()
        for im in page.get_images(full=True):
            xref, smask = im[0], im[1]
            if xref in seen:
                continue
            seen.add(xref)
            for r in page.get_image_rects(xref):
                if smask and r.width > 200 and r.height > 25:
                    return True
                if r.width * r.height >= page_area * 0.70:
                    return True
    except Exception:
        pass
    return False


def _is_flat_bitmap_page(page: fitz.Page) -> bool:
    """页面是否为「整页单张不透明位图」（拍照/截图型课件页）。

    这类 PDF（如华为课件的拍照版）整页内容都烘焙在一张不透明位图里，
    没有任何文字层与矢量对象。它不同于 WPS 那种「带透明艺术字的设计图」：
    后者标题已随透明蒙版完美显示，再叠 OCR 会重影；而前者如果不做 OCR，
    输出就只是把截图贴进 PPT，完全没有可编辑文字。

    判据：存在一张覆盖 >=85% 页面积、且不带 smask 透明通道的位图。
    """
    area = max(1.0, page.rect.width * page.rect.height)
    try:
        infos = page.get_image_info(xrefs=True)
    except Exception:
        return False
    for im in infos:
        r = fitz.Rect(im.get("bbox") or (0, 0, 0, 0))
        if r.width * r.height >= area * 0.85 and not im.get("smask"):
            return True
    return False


def detect_inline_text_rows(page: fitz.Page) -> List[RenderedTextRow]:
    """把「inline image 逐字切片」的栏目标题按原样高清渲染成图片。

    WPS 把箭头标题/栏目标题切成 xref=0 的 inline 小图；这些图不在 PDF 图片
    XObject 里，analyzer 提取不到，只剩模糊的光晕底图。OCR 对 20pt 艺术字
    识别率很低（"集团顶层规划"→"页层规划"），因此直接把该行渲染成高清图，
    既保留原字形又不引入错字。
    """
    chars = _char_images(page)
    inline = [c for c in chars if c[4] == 0 and 120 <= c[1] <= 300]
    if len(inline) < 4:
        return []
    inline.sort(key=lambda c: (c[1], c[0]))
    rows = []
    for c in inline:
        cy = (c[1] + c[3]) / 2
        placed = False
        for row in rows:
            rcy = sum((q[1] + q[3]) / 2 for q in row) / len(row)
            if abs(cy - rcy) <= 6:
                row.append(c)
                placed = True
                break
        if not placed:
            rows.append([c])
    out = []
    for row in rows:
        if len(row) < 4:
            continue
        row.sort(key=lambda c: c[0])
        groups = [[row[0]]]
        for c in row[1:]:
            if c[0] - groups[-1][-1][2] > 24:
                groups.append([c])
            else:
                groups[-1].append(c)
        for g in groups:
            if len(g) < 4:
                continue
            r = fitz.Rect(
                min(c[0] for c in g) - 2, min(c[1] for c in g) - 2,
                max(c[2] for c in g) + 2, max(c[3] for c in g) + 2,
            )
            r &= page.rect
            try:
                pix = page.get_pixmap(matrix=fitz.Matrix(4, 4), clip=r, alpha=False)
                out.append(RenderedTextRow(tuple(r), pix.tobytes("png")))
            except Exception:
                continue
    return out


# ---------------------------------------------------------------------------
# 综合：生成可编辑文本行
# ---------------------------------------------------------------------------

def build_ocr_textlines(page: fitz.Page, analyze=None) -> Tuple[List[OcrLine], List[fitz.Rect]]:
    """为一页生成 OCR 文本行。

    返回 (ocr_lines, covered_rects)：
    - ocr_lines: 可编辑文本行列表
    - covered_rects: 这些文字覆盖的区域（native_builder 用来排除底层图片/避免重复）
    """
    lines: List[OcrLine] = []
    covered: List[fitz.Rect] = []

    if not has_ocr():
        return lines, covered

    text_len = len(page.get_text().strip())

    # 情况 1：逐字切片图片行（页面有文字层，但横幅/副标题是逐字图）
    char_rows = detect_char_image_rows(page, exclude_inline=True)
    for rect in char_rows:
        for br, text, score in ocr_region(page, rect, zoom=3.5):
            if len(text) < 2 or score < 0.5:
                continue
            color = _dominant_text_color(page, br, "char_images")
            for sub_text, sub_rect in split_ocr_by_text_spans(page, br, text):
                cjk = any('\u4e00' <= ch <= '\u9fff' for ch in sub_text)
                width_size = sub_rect.width * 0.95 / max(len(sub_text), 1) / (0.95 if cjk else 0.55)
                size = max(8.0, min(sub_rect.height * 0.90, width_size, 30.0))
                lines.append(OcrLine(tuple(sub_rect), sub_text, size, color, False, score, "char_images"))
                covered.append(sub_rect)

    # 情况 1b：整块烘焙的文字图（栏目标题/页眉副标题），单独 OCR
    for rect in detect_text_image_regions(page, char_rows):
        for br, text, score in ocr_region(page, rect, zoom=3.5):
            if len(text) < 2 or score < 0.5:
                continue
            size = max(10.0, min(br.height * 0.78, 28.0))
            color = _dominant_text_color(page, br, "char_images")
            lines.append(OcrLine(tuple(br), text, size, color, False, score, "text_image"))
            covered.append(br)

    # 情况 2：整页无文字层（封面 / 过渡页 / 尾页 / 纯图片课件页）—— 整页 OCR
    # 两种页面需要区分：
    #   (a) 带透明蒙版的「设计图」：标题已随图完美显示，再叠 OCR 会重影 → 跳过；
    #   (b) 整页单张不透明位图（拍照/截图课件）：文字全部烘焙在图里，若跳过 OCR
    #       则输出只是图片式 PPT，无可编辑文字 → 必须整页 OCR。
    _flat = _is_flat_bitmap_page(page)
    if text_len < 30 and (_flat or not _has_alpha_title_image(page)):
        if _flat:
            # 纯位图页：用带倾斜角的 OCR，斜排艺术字整行保留在原图、不做重建
            detections = [
                (br, t, s, sk) for br, t, s, sk in ocr_region_full(page, page.rect, zoom=2.5)
            ]
        else:
            detections = [(br, t, s, 0.0) for br, t, s in ocr_region(page, page.rect, zoom=2.5)]
        for br, text, score, skew in detections:
            if len(text) < 2 or score < 0.5:
                continue
            # 斜排文字（倾斜>12°）做成轴对齐文本框必然错位，且擦除会留残字。
            # 直接跳过：它仍原样保留在净底图里，只是不可编辑（装饰艺术字可接受）。
            if _flat and skew > 12.0:
                continue
            # 设计图页 OCR box 常含阴影/透视边距，字号取高度 0.62 防虚高；
            # 纯位图（拍照/截图）页的框紧贴真实字面高度，系数应接近 1.0，
            # 否则文字会比原稿明显偏小。
            if _flat:
                size = max(10.0, min(br.height * 0.98, 56.0))
                # 纯位图课件页：文字是普通正文黑字 / 红色标题，按原图像素取真实
                # 文字颜色，而不是简单按背景明暗判黑白（红标题会被误判成黑字）。
                color = _dominant_text_color(page, br, "page")
                # 红色/彩色标题多为粗体
                bold = size >= 20 and color != (0, 0, 0)
            else:
                size = max(10.0, min(br.height * 0.62, 56.0))
                # 设计图大字多为白色设计字，强制白色更准
                color = (255, 255, 255) if size >= 24 else _dominant_text_color(page, br, "page")
                bold = size >= 24
            lines.append(OcrLine(tuple(br), text, size, color, bold, score, "page", skew=skew))
            covered.append(br)

    return lines, covered


def build_flat_background(
    page: fitz.Page, ocr_lines: Sequence[OcrLine], zoom: float = 2.5
) -> bytes:
    """为「纯位图页」生成擦除文字后的净底图 PNG，并就地校正每条 OCR 文字颜色。

    纯位图 PDF（拍照/截图课件）文字全烘焙在图里。若直接叠加可编辑文字，
    原图文字会形成重影；本函数把 OCR 识别到的文字区域按其局部背景色擦除，
    输出一张「只有背景与图标、没有文字」的净底图，供 PPT 作为图片铺底。
    同时用字形像素采样把每条文字的真实颜色（红标题/黑正文/白字）写回
    ocr_line.color，避免统一的黑白误判。

    返回净底图 PNG 字节；失败时返回 b""。
    """
    if not ocr_lines:
        return b""
    try:
        import io
        from PIL import Image
        import numpy as np

        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
            pix.height, pix.width, pix.n
        )[:, :, :3].copy()
        H, W = img.shape[:2]

        def _mode_color(blocks):
            if not blocks:
                return None
            s = np.vstack(blocks).astype(np.float32)
            q = (s // 12 * 12)
            vals, counts = np.unique(q, axis=0, return_counts=True)
            return vals[counts.argmax()]

        for ln in ocr_lines:
            x0, y0, x1, y1 = ln.bbox
            px0, py0 = int(x0 * zoom), int(y0 * zoom)
            px1, py1 = int(x1 * zoom), int(y1 * zoom)
            pad = 2
            ax0, ay0 = max(0, px0 - pad), max(0, py0 - pad)
            ax1, ay1 = min(W, px1 + pad), min(H, py1 + pad)
            if ax1 <= ax0 or ay1 <= ay0:
                continue

            # 局部背景色：bbox 外侧环形带的众数（白底→白，红横幅→红）
            bands = []
            for (sy, ey, sx, ex) in [
                (max(0, ay0 - 8), ay0, ax0, ax1),
                (ay1, min(H, ay1 + 8), ax0, ax1),
                (ay0, ay1, max(0, ax0 - 8), ax0),
                (ay0, ay1, ax1, min(W, ax1 + 8)),
            ]:
                if sy < ey and sx < ex:
                    b = img[sy:ey, sx:ex].reshape(-1, 3)
                    if b.size:
                        bands.append(b)
            bg = _mode_color(bands)
            if bg is None:
                bg = np.array([255.0, 255.0, 255.0])

            # 文字真实颜色：bbox 内离背景最远的像素里，取与背景亮度相反方向的中位数。
            # 这样红底白字→白、白底红标题→红、白底黑正文→黑。
            reg = img[ay0:ay1, ax0:ax1].reshape(-1, 3).astype(np.float32)
            if reg.size:
                dist = np.linalg.norm(reg - bg, axis=1)
                k = max(1, int(len(dist) * 0.30))
                idx = np.argsort(dist)[-k:]
                fg = reg[idx]
                bg_lum = float(np.dot(bg, [0.299, 0.587, 0.114]))
                fg_lum = float(np.median(np.dot(fg, [0.299, 0.587, 0.114])))
                c = np.median(fg, axis=0) if fg_lum < bg_lum else np.percentile(fg, 90, axis=0)
                ln.color = tuple(int(max(0, min(255, v))) for v in c)

            # 擦除：接近纯白用纯白，其余用局部背景色，避免抗锯齿灰边残留
            if bg.min() >= 235:
                img[ay0:ay1, ax0:ax1] = (255, 255, 255)
            else:
                img[ay0:ay1, ax0:ax1] = bg.astype(np.uint8)

        out = io.BytesIO()
        Image.fromarray(img).save(out, format="PNG")
        return out.getvalue()
    except Exception as exc:
        logger.warning("纯位图净底图生成失败: %s", exc)
        return b""


__all__ = [
    "has_ocr", "OcrLine", "RenderedTextRow", "build_ocr_textlines",
    "build_flat_background", "_is_flat_bitmap_page",
    "detect_char_image_rows", "detect_inline_text_rows", "ocr_region",
]
