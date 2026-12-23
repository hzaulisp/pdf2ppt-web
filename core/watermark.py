# -*- coding: utf-8 -*-
"""水印检测与去除。

综合借鉴：
- blacksamuraiiii/pdf2ppt：关键词匹配、位置判断（右下角）、重复文本检测。
- paper-report-ppt：跨页重复页眉页脚统计（Counter 阈值法）。
- slidedeconstruct-ai：去字后背景修复的思想。

三层检测策略：
1. 关键词：命中已知的“水印语义”关键词（可自定义）。
2. 跨页重复：同一短文本在 >=60% 页面出现（页眉/页脚/水印），或与页面多数页重合。
3. 几何特征：斜向大字（dir 非水平）、超大字号且颜色很浅、贴近页面边缘的短文本。

去除方式：PyMuPDF redaction（add_redact_annot + apply_redactions），
在渲染前于 PDF 层面真正擦除水印文字/图形，因此导出的图片与可编辑文本都不会再有水印。
"""

from __future__ import annotations

import logging
import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

import fitz  # PyMuPDF

from .utils import luminance, rect_area

logger = logging.getLogger("pdf2ppt.watermark")

# 常见水印关键词（大小写不敏感，子串匹配）
DEFAULT_WATERMARK_KEYWORDS = [
    "notebooklm", "notebook lm", "draft", "confidential", "internal use only",
    "内部资料", "内部使用", "机密", "保密", "草稿", "样稿", "试用版", "演示版",
    "trial version", "evaluation copy", "unregistered", "watermark",
    "www.", "http://", "https://", "扫描件", "试读", "版权所有",
]


@dataclass
class WaterMarkHit:
    page_index: int
    rect: fitz.Rect
    reason: str
    text: str = ""
    redact: bool = True   # 是否可安全 redaction（巨型斜向水印覆盖面积过大，redact 会误删正文）


@dataclass
class WatermarkReport:
    hits: List[WaterMarkHit] = field(default_factory=list)

    def by_page(self) -> Dict[int, List[fitz.Rect]]:
        """所有水印矩形（用于跳过可编辑文本）。"""
        result: Dict[int, List[fitz.Rect]] = {}
        for h in self.hits:
            result.setdefault(h.page_index, []).append(h.rect)
        return result

    def redactable_by_page(self) -> Dict[int, List[fitz.Rect]]:
        """可安全擦除的矩形（排除巨型斜向水印，避免误删正文）。"""
        result: Dict[int, List[fitz.Rect]] = {}
        for h in self.hits:
            if h.redact:
                result.setdefault(h.page_index, []).append(h.rect)
        return result

    @property
    def count(self) -> int:
        return len(self.hits)


# ---------------------------------------------------------------------------
# 文本规范化
# ---------------------------------------------------------------------------

# 整段仅仅是页码（「第 3 页」「3」「Page 3」「- 3 -」）时才归一为占位符。
# 必须是"整段匹配"，不能用正则从长文本里抠掉「第 N 页」——那会把
# 「第 1 页 季度销售分析」和「第 2 页 季度销售分析」并成同一个字符串，
# 导致 3 页标题被算作跨页重复、触发 large-repeated 规则整段删除（已修复）。
_PURE_PAGE_NUMBER_RE = re.compile(
    r"^(?:[-–—·\s]*(?:第\s*\d+\s*页|page\s*\d+|\d+|[-–—]\s*\d+\s*[-–—])\s*[-–—·]*)$",
    re.IGNORECASE,
)


def _normalize_text(text: str) -> str:
    """归一化文本用于"跨页重复"比对。

    纯页码（如「第 1 页」「Page 2」「3」）返回空串，不参与重复统计——
    每页页码本来就各不相同，若参与统计会把页码当成水印删掉。
    含实质内容的文本则**原样保留数字**，避免把「第 1 页 季度销售分析」
    和「第 2 页 季度销售分析」并成同一个字符串而误判为跨页重复。
    """
    raw = (text or "").strip()
    if _PURE_PAGE_NUMBER_RE.match(raw):
        return ""
    return re.sub(r"\s+", "", raw)


def _is_short(text: str) -> bool:
    return 0 < len((text or "").strip()) <= 40


def _in_margin(rect: fitz.Rect, page) -> bool:
    """文本是否位于页面边缘 20% 区域（页眉/页脚/水印常见位置）。"""
    pw, ph = page.rect.width, page.rect.height
    cx, cy = (rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2
    return cy < ph * 0.14 or cy > ph * 0.86 or cx < pw * 0.10 or cx > pw * 0.90


# ---------------------------------------------------------------------------
# 检测
# ---------------------------------------------------------------------------

def _iter_spans(page: fitz.Page):
    """遍历页内所有 span，产出 (rect, text, size, color, line_dir)。"""
    try:
        data = page.get_text("dict")
    except Exception:
        return
    for block in data.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            line_dir = line.get("dir", (1, 0))
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text.strip():
                    continue
                yield (
                    fitz.Rect(span["bbox"]),
                    text,
                    float(span.get("size", 10)),
                    span.get("color", 0),
                    line_dir,
                )


def detect_watermarks(
    doc: fitz.Document,
    keywords: Optional[Sequence[str]] = None,
    aggressive: bool = False,
) -> WatermarkReport:
    """检测整份 PDF 中的水印，返回报告（含每页待擦除矩形）。

    参数：
        keywords: 自定义水印关键词；为 None 时使用默认列表。
        aggressive: 开启更激进的几何规则（可能误伤，默认关闭）。
    """
    kws = list(keywords) if keywords is not None else DEFAULT_WATERMARK_KEYWORDS
    kws_lower = [k.lower() for k in kws if k]
    total_pages = len(doc)

    # 收集所有页的 span 信息
    page_spans: List[List[Tuple[fitz.Rect, str, float, int, tuple]]] = []
    for page in doc:
        page_spans.append(list(_iter_spans(page)))

    # 跨页重复文本统计：记录每页出现过的短文本
    per_page_norms: List[set] = []
    global_counter: Counter = Counter()
    for spans in page_spans:
        seen_in_page = set()
        for _rect, text, _size, _color, _dir in spans:
            norm = _normalize_text(text)
            if _is_short(norm):
                seen_in_page.add(norm)
        per_page_norms.append(seen_in_page)
        for norm in seen_in_page:
            global_counter[norm] += 1

    report = WatermarkReport()

    for page_index, (page, spans) in enumerate(zip(doc, page_spans)):
        page_rect = page.rect
        pw, ph = page_rect.width, page_rect.height

        for rect, text, size, color, line_dir in spans:
            stripped = text.strip()
            norm = _normalize_text(text)
            reason = None

            # 规则 1：关键词命中（强信号，不要求短文本）
            if kws_lower and any(k in stripped.lower() for k in kws_lower):
                reason = "keyword"

            # 规则 2：跨页重复 + 位于页面边缘 + 颜色偏浅（页眉/页脚/水印）
            # 关键：必须同时满足"重复 + 边缘 + 浅色"，避免把重复正文误判为水印
            if reason is None and total_pages >= 3 and 4 <= len(norm) <= 40:
                repeated_ratio = global_counter.get(norm, 0) / total_pages
                if repeated_ratio >= 0.6 and _in_margin(rect, page) and luminance(color) > 0.6:
                    reason = "repeated"

            # 规则 2b：大字水印（字号 >= 20pt）且文本跨页高频重复。
            # 典型场景：WPS/PPT 导出的斜向平铺时间戳水印（如 gongzh16 2026-...），
            # 这些水印字号远大于正文、内容跨页一致，无论颜色深浅都可判定。
            if reason is None and total_pages >= 2 and size >= 20 and len(norm) >= 4:
                # 单字（如标题里的"高"、"一"、"年"）即使字号大且跨页重复，
                # 也几乎不可能是水印。旧规则会误杀这些独立成行的标题字。
                repeated_ratio = global_counter.get(norm, 0) / total_pages
                if repeated_ratio >= 0.6:
                    reason = "large-repeated"

            # 规则 3a：斜向文字（水印常为 30~60 度斜排）
            if reason is None and aggressive:
                dy = abs(line_dir[1]) if len(line_dir) > 1 else 0.0
                if dy > 0.25 and _is_short(stripped):
                    reason = "diagonal"

            # 规则 3b：超大字号 + 浅色（典型背景水印数字/文字）
            if reason is None and aggressive:
                box_area = rect.width * rect.height
                if size >= 48 and luminance(color) > 0.72 and box_area > 0:
                    reason = "large-light"

            # 规则 3c：贴近四角/边缘的短文本（水印或页码）
            if reason is None and aggressive:
                cx = (rect.x0 + rect.x1) / 2
                cy = (rect.y0 + rect.y1) / 2
                near_edge = (
                    (cx > pw * 0.88 and cy > ph * 0.85)   # 右下
                    or (cx < pw * 0.12 and cy < ph * 0.15)  # 左上
                    or (cx > pw * 0.88 and cy < ph * 0.15)  # 右上
                )
                if near_edge and _is_short(stripped) and luminance(color) > 0.6:
                    reason = "edge"

            if reason:
                # 稍微外扩，确保覆盖抗锯齿边缘
                padded = fitz.Rect(
                    max(0, rect.x0 - 1), max(0, rect.y0 - 1),
                    min(pw, rect.x1 + 1), min(ph, rect.y1 + 1),
                )
                # 巨型水印（覆盖页面 >8%）不可整块 redact，否则会连同正文一起删除。
                # 这类仅跳过其可编辑文本，保留在底图中。
                page_area = pw * ph
                area_ratio = (padded.width * padded.height) / page_area if page_area else 0
                safe_redact = area_ratio < 0.08
                report.hits.append(
                    WaterMarkHit(page_index, padded, reason, stripped, redact=safe_redact)
                )

    # 合并同一页重叠的矩形，减少 redaction 次数
    report.hits = _merge_hits(report.hits)
    logger.info(
        "水印检测完成：%d 处（页面：%s）",
        report.count,
        sorted(set(h.page_index + 1 for h in report.hits)),
    )
    return report


def _merge_hits(hits: List[WaterMarkHit], tolerance: float = 2.0) -> List[WaterMarkHit]:
    """合并同页内相近/重叠的矩形。"""
    merged: List[WaterMarkHit] = []
    by_page: Dict[int, List[WaterMarkHit]] = {}
    for h in hits:
        by_page.setdefault(h.page_index, []).append(h)

    for page_index, group in by_page.items():
        group.sort(key=lambda h: (h.rect.y0, h.rect.x0))
        for h in group:
            placed = False
            for m in merged:
                if m.page_index != page_index:
                    continue
                a, b = m.rect, h.rect
                if rect_area((a & b)) > 0 or (
                    abs(a.x0 - b.x0) <= tolerance and abs(a.y0 - b.y0) <= tolerance
                ):
                    m.rect = a | b
                    m.text = (m.text + " " + h.text).strip()
                    # 合并后只要有一个成员不可 redact，整体就不可 redact（安全优先）
                    m.redact = m.redact and h.redact
                    if reason_priority(h.reason) > reason_priority(m.reason):
                        m.reason = h.reason
                    placed = True
                    break
            if not placed:
                merged.append(h)
    return merged


def reason_priority(reason: str) -> int:
    return {"keyword": 5, "repeated": 4, "diagonal": 3, "large-light": 2, "edge": 1}.get(reason, 0)


# ---------------------------------------------------------------------------
# 擦除
# ---------------------------------------------------------------------------

def _redact_flags():
    """兼容不同 PyMuPDF 版本的 redaction 常量。

    关键点：images/graphics 均设为 NONE(0)，只移除文字，
    绝不触碰图片和矢量图表（否则会把图表一起擦掉）。
    """
    images = getattr(fitz, "PDF_REDACT_IMAGE_NONE", 0)
    graphics = getattr(fitz, "PDF_REDACT_LINE_ART_NONE", 0)
    return images, graphics


def erase_watermarks_in_page(
    page: fitz.Page,
    rects: Iterable[fitz.Rect],
    fill_rgb: Tuple[int, int, int] = (255, 255, 255),
    fill: bool = True,
) -> int:
    """在单个页面上擦除给定矩形（PDF 层面），返回擦除数量。

    fill=True 时用 fill_rgb 填充矩形；fill=False 时不填充（避免覆盖彩色图表背景）。
    """
    rects = list(rects)
    if not rects:
        return 0
    r, g, b = [v / 255.0 for v in fill_rgb]
    count = 0
    images, graphics = _redact_flags()
    for rect in rects:
        try:
            if fill:
                page.add_redact_annot(rect, fill=(r, g, b), cross_out=False)
            else:
                page.add_redact_annot(rect, fill=None, cross_out=False)
            count += 1
        except Exception as exc:  # pragma: no cover
            logger.debug("添加 redact 标注失败: %s", exc)
    if count:
        try:
            page.apply_redactions(images=images, graphics=graphics)
        except TypeError:
            # 旧版 PyMuPDF 无 graphics 参数
            page.apply_redactions(images=images)
        except Exception as exc:  # pragma: no cover
            logger.warning("apply_redactions 失败: %s", exc)
    return count


def find_watermark_glyph_rects(page: fitz.Page, wm_texts: list) -> List[fitz.Rect]:
    """定位水印文字的逐字符紧凑矩形（用 rawdict 的字符级 bbox）。

    巨型斜向水印的整行 bbox 覆盖大半页，直接 redact 会误删正文；
    逐个字形 redact 则只移除水印本身，正文/图表不受影响。
    返回匹配到水印文本的所有字符矩形。
    """
    import re

    def norm(s: str) -> str:
        return re.sub(r"\s+", "", s or "").lower()

    targets = [norm(t) for t in wm_texts if norm(t)]
    if not targets:
        return []

    rects: List[fitz.Rect] = []
    try:
        raw = page.get_text("rawdict")
    except Exception:
        return []
    for block in raw.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            line_chars = []
            for span in line.get("spans", []):
                for ch in span.get("chars", []):
                    line_chars.append((ch.get("c", ""), fitz.Rect(ch["bbox"])))
            line_text = norm("".join(c for c, _ in line_chars))
            if not line_text:
                continue
            # 该行是否整体或局部匹配某水印文本
            matched = any(t in line_text or line_text in t for t in targets)
            if matched:
                rects.extend(r for _, r in line_chars if not r.is_empty)
    return rects


def erase_watermarks_in_doc(
    doc: fitz.Document,
    report: WatermarkReport,
    glyph_level: bool = False,
) -> int:
    """按报告整份擦除水印，返回总擦除数。

    策略：
    - 小水印：直接整块 redact。
    - 巨型斜向水印（bbox 覆盖 >8%）：
      * glyph_level=False（默认，保真模式）：跳过不擦，避免破坏重叠的正文。
      * glyph_level=True（可编辑模式由 builder 全页重建处理）：逐字形 redact。
    """
    from .utils import detect_page_background

    total = 0
    # 小水印：整块擦除
    for page_index, rects in report.redactable_by_page().items():
        if page_index >= len(doc):
            continue
        page = doc[page_index]
        bg = detect_page_background(page)
        total += erase_watermarks_in_page(page, rects, bg)

    # 巨型水印：逐字形擦除（仅 glyph_level=True 时）
    if not glyph_level:
        return total

    by_page_texts: Dict[int, List[str]] = {}
    for h in report.hits:
        if not h.redact and h.text:
            by_page_texts.setdefault(h.page_index, []).append(h.text)
    for page_index, texts in by_page_texts.items():
        if page_index >= len(doc):
            continue
        page = doc[page_index]
        glyph_rects = find_watermark_glyph_rects(page, texts)
        if glyph_rects:
            bg = detect_page_background(page)
            # 逐字形 redact 用 fill=False（不画白块，避免破坏背景纹理）
            total += erase_watermarks_in_page(page, glyph_rects, bg, fill=False)
            logger.debug("页 %d 逐字形擦除水印 %d 个", page_index + 1, len(glyph_rects))
    return total
