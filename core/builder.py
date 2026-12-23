# -*- coding: utf-8 -*-
"""PPTX 生成：两种模式。

1. faithful（保真模式）：每页渲染为高清图片铺满，100% 保留样式/字体/格式/图表。
   - 借鉴 cj0103/pdf2pptx 的 DPI 档位与版面比例、等比 letterbox 防拉伸
     （yuanmou-ppt 的 L1 防拉伸理念）。
   - 去水印在渲染前于 PDF 层完成。

2. editable（可编辑模式）：分层重建。
   - 干净底图：擦除文字与水印后渲染（保留图表/矢量图/背景）。
   - 文本层：按行重建可编辑文本框，逐 span 还原字号/字体/颜色/粗斜体。
   - 图片/矢量图：原样提取或按区域渲染为 PNG 覆盖。
   - 表格：原生 PPT 表格（借鉴 blacksamuraiiii/pdf2ppt 的动态字号 + 表头加粗）。
   - 借鉴 yunchangxiaoguan/PDF2PPT 的三层分离与可编辑性审计。
"""

from __future__ import annotations

import io
import logging
from typing import Dict, List, Optional, Sequence, Tuple

import fitz  # PyMuPDF
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .analyzer import (
    ImageBlock,
    PageAnalysis,
    TableBlock,
    TextLine,
    VectorFigure,
    analyze_document,
    find_caption,
)
from .utils import (
    DPI_LEVELS,
    LAYOUTS,
    bbox_to_emu,
    clean_text,
    fit_scale_and_offset,
    font_size_pt,
    map_font,
    rect_area,
    rgb_color,
)

logger = logging.getLogger("pdf2ppt.builder")


# ---------------------------------------------------------------------------
# 幻灯片尺寸
# ---------------------------------------------------------------------------

def _slide_size(prs: Presentation, layout: str, doc: Optional[fitz.Document] = None):
    """设置幻灯片尺寸。auto 时用 PDF 首页尺寸。"""
    if layout == "auto" and doc is not None and len(doc) > 0:
        rect = doc[0].rect
        # 限制在合理范围，避免超大页面
        w_in = rect.width / 72.0
        h_in = rect.height / 72.0
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
    elif layout in LAYOUTS and LAYOUTS[layout]:
        w_in, h_in = LAYOUTS[layout]
        prs.slide_width = Inches(w_in)
        prs.slide_height = Inches(h_in)
    else:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    return prs.slide_width, prs.slide_height


# ---------------------------------------------------------------------------
# 保真模式
# ---------------------------------------------------------------------------

def build_faithful(
    doc: fitz.Document,
    output_path: str,
    layout: str = "16:9",
    dpi: int = 150,
    progress=None,
) -> dict:
    """保真模式：每页渲染为高清图片铺满幻灯片。"""
    prs = Presentation()
    slide_w, slide_h = _slide_size(prs, layout, doc)
    total = len(doc)

    report = {"mode": "faithful", "pages": total, "dpi": dpi, "textboxes": 0, "images": 0}

    for i, page in enumerate(doc):
        if progress:
            progress(i, total, f"渲染第 {i + 1}/{total} 页")
        scale = dpi / 72.0
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        img_bytes = pix.tobytes("png")

        slide = prs.slides.add_slide(prs.slide_layouts[6])
        # 等比 letterbox，避免拉伸变形
        s, ox, oy = fit_scale_and_offset(page.rect.width, page.rect.height, slide_w, slide_h)
        draw_w = int(page.rect.width * 12700 * s)
        draw_h = int(page.rect.height * 12700 * s)
        slide.shapes.add_picture(io.BytesIO(img_bytes), Emu(ox), Emu(oy), width=Emu(draw_w), height=Emu(draw_h))
        report["images"] += 1
        del pix

    if progress:
        progress(total, total, "保存文件")
    prs.save(output_path)
    report["output"] = output_path
    return report


# ---------------------------------------------------------------------------
# 可编辑模式 - 辅助函数
# ---------------------------------------------------------------------------

def _render_page_background(
    doc: fitz.Document,
    page_index: int,
    erase_text_rects: Sequence[Tuple[float, float, float, float]],
    background: Tuple[int, int, int],
    dpi: int,
    fill_erased: bool = False,
) -> bytes:
    """擦除文字区域后渲染页面底图（保留图片/矢量图/背景）。

    fill_erased=False：不填充擦除区域，避免白色块覆盖图表/彩色背景。
    """
    page = doc[page_index]
    from .watermark import erase_watermarks_in_page

    rects = [fitz.Rect(r) for r in erase_text_rects if r]
    erase_watermarks_in_page(page, rects, background, fill=fill_erased)
    scale = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    data = pix.tobytes("png")
    del pix
    return data


def _render_vector_clip(doc: fitz.Document, page_index: int, rect, dpi: int) -> bytes:
    page = doc[page_index]
    scale = dpi / 72.0
    pix = page.get_pixmap(
        matrix=fitz.Matrix(scale, scale),
        clip=fitz.Rect(rect),
        alpha=False,
    )
    data = pix.tobytes("png")
    del pix
    return data


def merge_fragmented_lines(lines: List[TextLine]) -> List[TextLine]:
    """合并被 PDF 换行拆散的短文本行（表格单元格常见）。

    例：「张金支」+「局」→「张金支局」，「自有租」+「赁」→「自有租赁」。
    判定条件严格，避免误合并正文：
    - 两行都较短（<= 12 字符）
    - 水平方向高度重叠（x 区间重叠 > 60% 较窄者）
    - 垂直紧邻（下一行 y0 与上一行 y1 间距 < 4pt，或重叠）
    - 字号相近（差值 < 2pt）
    合并后文本用空格连接，bbox 取并集，span 顺序拼接。
    """
    if len(lines) < 2:
        return lines

    # 按 y 排序后用 union-find 聚类
    ordered = sorted(lines, key=lambda ln: (ln.bbox[1], ln.bbox[0]))
    n = len(ordered)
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

    def should_merge(a: TextLine, b: TextLine) -> bool:
        ta, tb = a.text.strip(), b.text.strip()
        if not ta or not tb or len(ta) > 12 or len(tb) > 12:
            return False
        if abs(a.max_size - b.max_size) >= 2:
            return False
        ax0, ay0, ax1, ay1 = a.bbox
        bx0, by0, bx1, by1 = b.bbox
        # 垂直：b 在 a 下方且紧邻
        if by0 < ay0:
            return False
        vgap = by0 - ay1
        if vgap > 4 or vgap < -2:
            return False
        # 水平：区间重叠
        overlap = min(ax1, bx1) - max(ax0, bx0)
        if overlap <= 0:
            return False
        narrow = min(ax1 - ax0, bx1 - bx0)
        return narrow > 0 and overlap / narrow > 0.6

    for i in range(n):
        for j in range(i + 1, n):
            # y 差距过大则提前停止（ordered 按 y 排）
            if ordered[j].bbox[1] - ordered[i].bbox[3] > 6:
                continue
            if should_merge(ordered[i], ordered[j]):
                union(i, j)

    # 按簇聚合
    groups: Dict[int, List[int]] = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)

    result: List[TextLine] = []
    for idxs in groups.values():
        if len(idxs) == 1:
            result.append(ordered[idxs[0]])
            continue
        members = [ordered[k] for k in sorted(idxs, key=lambda k: (ordered[k].bbox[1], ordered[k].bbox[0]))]
        spans = []
        for m in members:
            spans.extend(m.spans)
        x0 = min(m.bbox[0] for m in members)
        y0 = min(m.bbox[1] for m in members)
        x1 = max(m.bbox[2] for m in members)
        y1 = max(m.bbox[3] for m in members)
        result.append(TextLine((x0, y0, x1, y1), spans, members[0].dir))
    return result


def _add_text_line(
    slide,
    line: TextLine,
    page: PageAnalysis,
    slide_w: int,
    slide_h: int,
    scale: float,
    ox: int,
    oy: int,
) -> bool:
    """把一行文本重建为可编辑文本框（逐 span 保留样式）。"""
    spans = [s for s in line.spans if s.cleaned or s.text.strip()]
    if not spans:
        return False

    x, y, w, h = bbox_to_emu(line.bbox, page.width, page.height, slide_w, slide_h, scale, ox, oy)
    # 高度补偿：防止字号还原后文字被裁切
    h = max(h, int(font_size_pt(line.max_size, scale) * 12700 * 1.35))

    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = box.text_frame
    # 短文本禁用自动换行，避免单元格内文字被挤成多截
    total_chars = sum(len(s.cleaned or s.text) for s in spans)
    tf.word_wrap = total_chars > 12
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.TOP

    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.LEFT
    para.space_before = Pt(0)
    para.space_after = Pt(0)

    # 行方向（竖排/旋转）：近似处理
    if abs(line.dir[1]) > 0.9:
        box.rotation = 270

    for span in spans:
        text = span.cleaned
        if not text:
            text = span.text.replace("\x00", "")
        run = para.add_run()
        run.text = text
        font = run.font
        font.size = Pt(font_size_pt(span.size, scale))
        font.name = map_font(span.font, text)
        font.bold = span.bold
        font.italic = span.italic
        font.color.rgb = rgb_color(span.color, (0, 0, 0))
        # 中日韩字体槽：保证 PowerPoint 用中文字体渲染中文
        rpr = run._r.get_or_add_rPr()
        ea = rpr.find(qn("a:ea"))
        if ea is None:
            ea = rpr.makeelement(qn("a:ea"), {})
            rpr.append(ea)
        ea.set("typeface", map_font(span.font, text))
    return True


def _add_table(
    slide,
    table: TableBlock,
    page: PageAnalysis,
    slide_w: int,
    slide_h: int,
    scale: float,
    ox: int,
    oy: int,
) -> bool:
    """创建原生 PPT 表格，字号按单元格高度自适应（借鉴 blacksamuraiiii/pdf2ppt）。"""
    cells = table.cells
    if not cells:
        return False
    rows = len(cells)
    cols = max(len(r) for r in cells)
    if rows == 0 or cols == 0:
        return False

    x, y, w, h = bbox_to_emu(table.bbox, page.width, page.height, slide_w, slide_h, scale, ox, oy)
    if w <= 0 or h <= 0:
        return False

    try:
        shape = slide.shapes.add_table(rows, cols, Emu(x), Emu(y), Emu(w), Emu(h))
    except Exception as exc:
        logger.debug("创建表格失败: %s", exc)
        return False

    tbl = shape.table
    cell_h_pt = (h / rows) / 12700
    font_pt = max(9, min(16, int(cell_h_pt * 0.6)))

    for i in range(rows):
        for j in range(cols):
            cell = tbl.cell(i, j)
            value = cells[i][j] if j < len(cells[i]) else ""
            cell.text = clean_text(value)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Emu(20000)
            cell.margin_right = Emu(20000)
            tf = cell.text_frame
            tf.word_wrap = True
            for para in tf.paragraphs:
                para.alignment = PP_ALIGN.CENTER
                for run in para.runs:
                    run.font.size = Pt(font_pt)
                    run.font.name = "Microsoft YaHei"
                    run.font.bold = (i == 0)
        # 设置行高
        try:
            tbl.rows[i].height = Emu(int(h / rows))
        except Exception:
            pass
    return True


# ---------------------------------------------------------------------------
# 可编辑模式 - 主流程
# ---------------------------------------------------------------------------

def build_editable(
    doc: fitz.Document,
    analyses,
    wm_report,
    output_path: str,
    layout: str = "16:9",
    dpi: int = 200,
    add_clean_background: bool = True,
    keep_vector_figures: bool = True,
    add_captions: bool = True,
    progress=None,
) -> dict:
    """可编辑模式：分层重建为可编辑文本框 + 干净底图 + 图表。

    analyses：擦除前预先解析好的页面结构（含全部文字/图片/表格）。
    wm_report：水印报告，用于从底图与可编辑文本中排除水印。
    """
    prs = Presentation()
    slide_w, slide_h = _slide_size(prs, layout, doc)

    wm_by_page = wm_report.by_page() if wm_report else {}
    # 按页组织完整 WaterMarkHit（含 redact 标记），用于严格文本匹配
    wm_hits_by_page: Dict[int, list] = {}
    if wm_report:
        for h in wm_report.hits:
            wm_hits_by_page.setdefault(h.page_index, []).append(h)
    total = len(doc)

    report = {
        "mode": "editable",
        "pages": total,
        "dpi": dpi,
        "textboxes": 0,
        "images": 0,
        "tables": 0,
        "vectors": 0,
    }

    for i, page_analysis in enumerate(analyses):
        if progress:
            progress(i, total, f"重建第 {i + 1}/{total} 页")

        page = doc[i]
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        s, ox, oy = fit_scale_and_offset(page_analysis.width, page_analysis.height, slide_w, slide_h)

        # 本页水印矩形集合与完整命中
        page_wm_rects = wm_by_page.get(i, [])
        page_wm_hits = wm_hits_by_page.get(i, [])

        # 识别"真正的图表区域"：矢量区内文本行 <= 2 才视为图表（图表标签随图保留）。
        # 含 >=3 行文本的矢量区更可能是表格边框，其文字应作为可编辑文本重建。
        chart_regions = []
        for vf in page_analysis.vectors:
            text_in = sum(1 for ln in page_analysis.lines if _in_rect(ln.bbox, vf.bbox, threshold=0.7))
            if text_in <= 2:
                chart_regions.append(vf)

        # 1) 干净底图（擦除文字与水印，保留图表/图片/背景）
        if add_clean_background:
            # 可编辑模式：擦除页面上所有文字（正文 + 水印）。
            # 正文随后会以可编辑文本框重新叠加，水印则不再叠加，
            # 因此即使巨型水印 bbox 覆盖正文也无妨——正文会被完整重建。
            text_rects = [ln.bbox for ln in page_analysis.lines]
            text_rects += [tuple(h.rect) for h in page_wm_hits]
            try:
                bg_img = _render_page_background(
                    doc, i, text_rects, page_analysis.background, dpi, fill_erased=False
                )
                draw_w = int(page_analysis.width * 12700 * s)
                draw_h = int(page_analysis.height * 12700 * s)
                slide.shapes.add_picture(
                    io.BytesIO(bg_img), Emu(ox), Emu(oy), width=Emu(draw_w), height=Emu(draw_h)
                )
                report["images"] += 1
            except Exception as exc:
                logger.warning("底图渲染失败 p%d: %s", i + 1, exc)

        # 2) 矢量图区域（图表）——渲染为 PNG 覆盖在底图上，保证图表清晰
        if keep_vector_figures:
            for vf in page_analysis.vectors:
                try:
                    img = _render_vector_clip(doc, i, vf.bbox, max(dpi, 200))
                    x, y, w, h = bbox_to_emu(
                        vf.bbox, page_analysis.width, page_analysis.height, slide_w, slide_h, s, ox, oy
                    )
                    slide.shapes.add_picture(io.BytesIO(img), Emu(x), Emu(y), width=Emu(w), height=Emu(h))
                    report["vectors"] += 1
                    # 图注
                    if add_captions:
                        caption = find_caption(page, fitz.Rect(vf.bbox))
                        if caption:
                            _add_caption(slide, caption, x, y + h, w, slide_h)
                except Exception as exc:
                    logger.debug("矢量图渲染失败 p%d: %s", i + 1, exc)

        # 3) 位图图片
        for img_block in page_analysis.images:
            try:
                x, y, w, h = bbox_to_emu(
                    img_block.bbox, page_analysis.width, page_analysis.height, slide_w, slide_h, s, ox, oy
                )
                ext = img_block.ext.lower()
                slide.shapes.add_picture(
                    io.BytesIO(img_block.data), Emu(x), Emu(y), width=Emu(w), height=Emu(h)
                )
                report["images"] += 1
            except Exception as exc:
                logger.debug("图片添加失败 p%d: %s", i + 1, exc)

        # 4) 表格
        for table in page_analysis.tables:
            if _add_table(slide, table, page_analysis, slide_w, slide_h, s, ox, oy):
                report["tables"] += 1

        # 5) 可编辑文本（先合并被拆散的短行，减少碎片文本框）
        merged_lines = merge_fragmented_lines(page_analysis.lines)
        for line in merged_lines:
            # 跳过落在表格内的行（表格已单独处理）
            if any(_in_rect(line.bbox, t.bbox) for t in page_analysis.tables):
                continue
            # 跳过水印文字（严格匹配，避免误伤落在巨型水印框内的正文）
            if _is_watermark_line(line, page_wm_hits, page):
                continue
            # 跳过落在图表区域内的文字（图表标签已随图保留，避免重复）
            if any(_in_rect(line.bbox, vf.bbox, threshold=0.7) for vf in chart_regions):
                continue
            if _add_text_line(slide, line, page_analysis, slide_w, slide_h, s, ox, oy):
                report["textboxes"] += 1

    if progress:
        progress(total, total, "保存文件")
    prs.save(output_path)
    report["output"] = output_path
    return report


def _add_caption(slide, text: str, x: int, y: int, w: int, slide_h: int) -> None:
    h = int(0.28 * 914400)
    if y + h > slide_h:
        return
    box = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = clean_text(text)
    p.font.size = Pt(9)
    p.font.name = "Microsoft YaHei"
    p.font.italic = True
    p.font.color.rgb = RGBColor(110, 110, 110)


def _in_rect(inner, outer, threshold: float = 0.6) -> bool:
    a = fitz.Rect(inner)
    b = fitz.Rect(outer)
    inter = a & b
    return rect_area(inter) > threshold * max(rect_area(a), 1)


def _is_watermark_line(line, wm_hits, page) -> bool:
    """严格判断某文本行是否为水印文字。

    不能只用 bbox 重叠——巨型斜向水印的 bbox 覆盖大半页，会误伤正文。
    判定依据（满足其一）：
    1. 文本内容与某水印文本高度一致（规范化后包含/相等）；
    2. bbox 近乎完全相同（IoU > 0.85）且该水印是可 redact 的小水印。
    """
    import re
    if not wm_hits:
        return False
    # 去掉符号字符(项目符号 ●□✓ 的 PUA 码位)，避免以符号开头的正文被误判
    def _strip_symbols(s: str) -> str:
        return "".join(ch for ch in s if not (0xF000 <= ord(ch) <= 0xF0FF))

    line_text = _strip_symbols(re.sub(r"\s+", "", line.text)).lower()
    if not line_text:
        return False
    for hit in wm_hits:
        wm_text = _strip_symbols(re.sub(r"\s+", "", hit.text)).lower()
        # 文本一致（水印文本是行文本的子串，或反之）
        # 关键：水印文本必须有足够长度且非纯符号，否则跨页重复的项目符号
        # (如 \uf070) 会被当成水印，误杀所有以该符号开头的正文行。
        if len(wm_text) >= 6 and len(line_text) >= 6 and (wm_text in line_text or line_text in wm_text):
            return True
        # 小水印：bbox 高度重合
        if hit.redact:
            a, b = fitz.Rect(line.bbox), fitz.Rect(hit.rect)
            inter = rect_area((a & b))
            union = max(rect_area(a) + rect_area(b) - inter, 1)
            if inter / union > 0.85:
                return True
    return False


# ---------------------------------------------------------------------------
# 质检（借鉴 paper-report-ppt / yunchangxiaoguan/PDF2PPT 的审计）
# ---------------------------------------------------------------------------

def audit_pptx(path: str) -> dict:
    prs = Presentation(path)
    text_shapes = 0
    pictures = 0
    tables = 0
    full_page_pics = 0
    sw, sh = prs.slide_width, prs.slide_height

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                text_shapes += 1
            if shape.shape_type == 13:  # PICTURE
                pictures += 1
                if shape.width >= sw * 0.9 and shape.height >= sh * 0.9:
                    full_page_pics += 1
            if getattr(shape, "has_table", False):
                tables += 1

    return {
        "slides": len(prs.slides),
        "editable_text_shapes": text_shapes,
        "pictures": pictures,
        "tables": tables,
        "full_page_pictures": full_page_pics,
        "editable": text_shapes > 0 or tables > 0,
    }
