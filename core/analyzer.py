# -*- coding: utf-8 -*-
"""PDF 页面解析：提取文本 span、图片、矢量图区域、表格，并分析字号层级。

借鉴：
- paper-report-ppt/parse_pdf.py：get_text("dict") 的 block/line/span 三级结构、
  flags 判断粗斜体、字号分布推断标题层级、find_tables 表格检测、
  get_drawings 矢量图检测 + get_pixmap(clip=...) 渲染、图片反色修复、图注检测。
- blacksamuraiiii/pdf2ppt：Area-based 字号估算、坐标系转换。
"""

from __future__ import annotations

import hashlib
import io
import logging
import math
from collections import Counter
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

import fitz  # PyMuPDF

from .utils import clean_text, int_to_rgb, effective_bold, font_name_is_italic, rect_area

logger = logging.getLogger("pdf2ppt.analyzer")

# 标题级别检测阈值
MIN_HEADING_CHARS = 1
MAX_HEADING_CHARS = 80
BOLD_FLAG = 16
ITALIC_FLAG = 2

# 图片过滤阈值（借鉴 paper-report-ppt）
MIN_IMAGE_PIXELS = 60
MIN_IMAGE_BYTES = 1500
MIN_VISIBLE_SIZE = 20
MIN_PAGE_RATIO = 0.03

# 矢量图检测阈值
VECTOR_MIN_W = 80
VECTOR_MIN_H = 60
VECTOR_MIN_AREA = 3000
VECTOR_MAX_ASPECT = 10
VECTOR_PADDING = 3


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------

@dataclass
class Span:
    text: str
    bbox: Tuple[float, float, float, float]
    size: float
    font: str
    color: int
    flags: int
    line_dir: Tuple[float, float] = (1.0, 0.0)
    # PDF 常把同一行上相隔较远的多个独立标签合并成一个 span（表头尤其常见）。
    # 保存逐字 bbox，后续可按字符间隙拆成多个独立文本框，避免挤在一起重叠。
    char_bboxes: Optional[List[Tuple[float, float, float, float]]] = None

    @property
    def bold(self) -> bool:
        # flags 位 + 字体名(HES/Bold/Heavy 等)双重判断。
        # WPS/汉仪导出的 PDF 里 flags 常为 0，粗体只体现在字体名中。
        return effective_bold(self.font, self.flags)

    @property
    def italic(self) -> bool:
        return bool(self.flags & ITALIC_FLAG) or font_name_is_italic(self.font)

    @property
    def cleaned(self) -> str:
        return clean_text(self.text)


@dataclass
class TextLine:
    bbox: Tuple[float, float, float, float]
    spans: List[Span] = field(default_factory=list)
    dir: Tuple[float, float] = (1.0, 0.0)

    @property
    def text(self) -> str:
        return "".join(s.text for s in self.spans)

    @property
    def max_size(self) -> float:
        return max((s.size for s in self.spans), default=10.0)


@dataclass
class ImageBlock:
    bbox: Tuple[float, float, float, float]
    data: bytes
    ext: str
    width: int
    height: int
    # PDF 放置图片用的仿射变换 (a,b,c,d,e,f)。当它含旋转/镜像（b/c 非零或
    # a/d 为负）时，源图方向与页面显示不一致，必须按它重采样后才能还原朝向
    # （如某类方案 p8 的红色渐变箭头：源图朝右，PDF 里旋转 90° 后成喇叭形）。
    transform: Optional[Tuple[float, float, float, float, float, float]] = None

    @property
    def sha256(self) -> str:
        return hashlib.sha256(self.data).hexdigest()

    @property
    def needs_affine(self) -> bool:
        """变换是否非平凡（旋转/镜像/斜切），需要重采样还原。"""
        if not self.transform or len(self.transform) < 6:
            return False
        a, b, c, d = self.transform[:4]
        # 纯平移缩放（a>0,b=0,c=0,d>0）无需处理；含旋转/翻转则必须处理
        return abs(b) > 1e-6 or abs(c) > 1e-6 or a < 0 or d < 0


@dataclass
class VectorFigure:
    bbox: Tuple[float, float, float, float]


@dataclass
class TableBlock:
    bbox: Tuple[float, float, float, float]
    cells: List[List[str]]


@dataclass
class PageAnalysis:
    index: int
    width: float
    height: float
    lines: List[TextLine] = field(default_factory=list)
    images: List[ImageBlock] = field(default_factory=list)
    vectors: List[VectorFigure] = field(default_factory=list)
    tables: List[TableBlock] = field(default_factory=list)
    background: Tuple[int, int, int] = (255, 255, 255)


# ---------------------------------------------------------------------------
# 字号分布分析
# ---------------------------------------------------------------------------

def analyze_font_sizes(doc: fitz.Document) -> Dict[str, float]:
    """统计全文各字号出现字符数，推断正文/标题字号。"""
    counter: Counter = Counter()
    for page in doc:
        for block in page.get_text("dict").get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    text = span.get("text", "").strip()
                    if text:
                        counter[round(float(span.get("size", 10)), 1)] += len(text)

    if not counter:
        return {"body": 12.0, "h1": 20.0, "h2": 16.0, "h3": 14.0}

    body = counter.most_common(1)[0][0]
    larger = sorted([s for s in counter if s > body + 1], reverse=True)
    result = {"body": body}
    if larger:
        result["h1"] = larger[0]
    if len(larger) >= 2:
        result["h2"] = larger[1]
    if len(larger) >= 3:
        result["h3"] = larger[2]
    return result


def heading_level(span: Span, size_map: Dict[str, float]) -> int:
    """多启发式判断标题级别（字号 + 字数 + 加粗）。"""
    size = span.size
    level = 0
    if "h1" in size_map and size >= size_map["h1"] - 0.7:
        level = 1
    elif "h2" in size_map and size >= size_map["h2"] - 0.7:
        level = 2
    elif "h3" in size_map and size >= size_map["h3"] - 0.7:
        level = 3
    if level == 0:
        return 0

    text = span.text.strip()
    if not (MIN_HEADING_CHARS <= len(text) <= MAX_HEADING_CHARS):
        return 0
    if text[-1:] in ".。!！?？;；:：" and not text[:4].strip().startswith(("第", "1", "2", "3")):
        return 0
    if not span.bold and level >= 2 and size < size_map.get("body", 12) + 2:
        return 0
    return level


# ---------------------------------------------------------------------------
# 图片反色修复（借鉴 paper-report-ppt）
# ---------------------------------------------------------------------------

def fix_inverted_image(data: bytes, ext: str, colorspace: int = 0, bpc: int = 0) -> Tuple[bytes, bool]:
    """修复 PDF ImageMask 被导出为黑底白线的问题。"""
    try:
        from PIL import Image, ImageOps

        img = Image.open(io.BytesIO(data))
        is_mask = (colorspace == 0 and bpc == 1)

        if is_mask or img.mode == "1":
            gray = img.convert("L")
            if is_mask:
                small = gray.resize((60, 60))
                dark = sum(1 for p in small.getdata() if p < 128) / 3600.0
                if dark > 0.5:  # 墨迹应为少数，若暗像素占多数说明反色了
                    out = ImageOps.invert(gray).convert("RGB")
                    buf = io.BytesIO()
                    out.save(buf, format="PNG")
                    return buf.getvalue(), True
        return data, False
    except Exception:
        return data, False


def _compose_alpha(data: bytes, ext: str, mask: bytes) -> Optional[bytes]:
    """把 PyMuPDF 提供的 smask（mask，PNG 灰度图）合成到图片的 alpha 通道。

    WPS/PPT 导出的 PDF 里，标题文字、逐字切片、图标常是「带透明蒙版的位图」：
    前景 RGB（如白字）+ smask（字形处不透明、其余透明）。若只取 RGB 丢掉 smask，
    透明区会变成黑色，PPT 里就出现「黑底白字巨块」——这是转换结果不可用的主因。

    返回合成后的 PNG bytes（RGBA）；失败返回 None（保留原图）。
    """
    try:
        from PIL import Image

        img = Image.open(io.BytesIO(data))
        if img.mode == "RGBA":
            return None  # 已有 alpha
        mask_img = Image.open(io.BytesIO(mask))
        # smask 尺寸通常与前景一致；不一致时缩放对齐
        if mask_img.size != img.size:
            mask_img = mask_img.resize(img.size)
        alpha = mask_img.convert("L")
        rgba = img.convert("RGB")
        rgba.putalpha(alpha)
        buf = io.BytesIO()
        rgba.save(buf, format="PNG")
        return buf.getvalue()
    except Exception as exc:
        logger.debug("smask 合成失败，保留原图: %s", exc)
        return None


def _is_nearly_transparent(png_data: bytes) -> bool:
    """判断一张 RGBA PNG 是否几乎全透明（>90% 像素 alpha<20）。"""
    try:
        from PIL import Image

        im = Image.open(io.BytesIO(png_data)).convert("RGBA")
        alpha = im.getchannel("A")
        hist = alpha.histogram()
        total = im.width * im.height
        return sum(hist[:20]) / total > 0.90
    except Exception:
        return False


def _render_region(page: fitz.Page, rect, dpi_scale: float = 2.5) -> Optional[bytes]:
    """把 PDF 页面指定区域渲染成 PNG（含正确的混合模式/透明度）。

    用于 smask 合成后几乎全透明、但原 PDF 中可见的图（半透明卡片、艺术字等）。
    返回 PNG bytes；失败返回 None。
    """
    try:
        clip = fitz.Rect(rect)
        clip &= page.rect
        if clip.is_empty or clip.width <= 0 or clip.height <= 0:
            return None
        pix = page.get_pixmap(matrix=fitz.Matrix(dpi_scale, dpi_scale), clip=clip, alpha=False)
        return pix.tobytes("png")
    except Exception as exc:
        logger.debug("区域渲染失败: %s", exc)
        return None


# ---------------------------------------------------------------------------
# 图片提取（xref/Pixmap 方式）
# ---------------------------------------------------------------------------

def _pixmap_to_png(pix: fitz.Pixmap, smask_pix: Optional[fitz.Pixmap] = None) -> Optional[bytes]:
    """把 fitz.Pixmap 转成 PNG bytes，并按需合成 smask 透明通道。

    关键1：get_text("dict") 的 block['image'] 是【未解码的原始字节】(DCTDecode JPEG
    直接给压缩数据或反相数据)，颜色错误（全黑）。必须用 fitz.Pixmap(doc, xref) 解码。
    关键2：fitz.Pixmap(doc,xref) 的 alpha 恒为255，【不会】自动应用 smask。
    带 smask 的图（艺术字/图标/装饰）必须手动把 smask 灰度作为 alpha 合成，
    否则艺术字变实心块、白字变黑块（用户反馈"根本不能用"的根因）。
    """
    try:
        from PIL import Image

        if pix.colorspace is None:
            g = Image.frombytes("L", (pix.width, pix.height), pix.samples)
            buf = io.BytesIO()
            g.save(buf, format="PNG")
            return buf.getvalue()
        n = pix.n
        if n == 4:
            pim = Image.frombytes("RGBA", (pix.width, pix.height), pix.samples)
        elif n == 2:
            pim = Image.frombytes("LA", (pix.width, pix.height), pix.samples).convert("RGBA")
        else:
            pim = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

        # 合成 smask：用 smask 灰度作为 alpha（覆盖 Pixmap 无效的 alpha）
        if smask_pix is not None and smask_pix.colorspace is not None:
            try:
                if smask_pix.width != pix.width or smask_pix.height != pix.height:
                    mimg = Image.frombytes("L", (smask_pix.width, smask_pix.height), smask_pix.samples)
                    mimg = mimg.resize((pix.width, pix.height))
                else:
                    mimg = Image.frombytes("L", (smask_pix.width, smask_pix.height), smask_pix.samples)
                lo, hi = mimg.getextrema()
                if hi > 0:  # 只要有非零透明度信息就合成（含低值域 0-31 的半透明图）
                    # 值域压缩的蒙版（如 max=31）直接作 alpha 会让图极淡，
                    # 这正是 WPS 低透明度装饰的原意；不过若为提升可见性可按需拉伸。
                    rgba = pim.convert("RGBA")
                    rgba.putalpha(mimg)
                    pim = rgba
            except Exception as exc:
                logger.debug("smask 合成失败，保留原图: %s", exc)
        else:
            # 无 smask 且 alpha 恒定时去掉 alpha
            if n == 4:
                lo, hi = pim.getchannel("A").getextrema()
                if hi - lo < 8:
                    pim = pim.convert("RGB")

        buf = io.BytesIO()
        pim.save(buf, format="PNG")
        return buf.getvalue()
    except Exception as exc:
        logger.debug("Pixmap 转 PNG 失败: %s", exc)
        return None


def _resample_image_affine(
    png: bytes,
    transform: Tuple[float, float, float, float, float, float],
    bbox: Tuple[float, float, float, float],
) -> Optional[bytes]:
    """按 PDF 图片放置矩阵把 RGBA 源图重采样为正向图，纠正旋转/镜像朝向。

    PDF 里图片以单位方块 [0,1]² 经 ctm=(a,b,c,d,e,f) 映射到页面：
        x' = a*x + c*y + e ;  y' = b*x + d*y + f
    源图像素 (i,j) 对应单位坐标 (i/w, j/h)。目标是生成覆盖 bbox 的正向位图，
    用 PIL 的 AFFINE（目标像素→源像素的逆映射）采样即可。
    """
    try:
        from PIL import Image
        a, b, c, d, e, f = [float(v) for v in transform]
        det = a * d - b * c
        if abs(det) < 1e-9:
            return None
        src = Image.open(io.BytesIO(png)).convert("RGBA")
        sw, sh = src.size
        x0, y0, x1, y1 = [float(v) for v in bbox]
        bw, bh = max(1.0, x1 - x0), max(1.0, y1 - y0)
        # 目标分辨率：不再超过源图太多，按 bbox 约 3px/pt，最低 32px
        tw = max(32, min(sw * 3, int(round(bw * 3))))
        th = max(32, min(sh * 3, int(round(bh * 3))))
        # 逆映射系数（目标像素 X,Y -> 源像素 sx,sy）
        data = (
            d * bw * sw / (tw * det),
            -c * bh * sw / (th * det),
            (d * (x0 - e) - c * (y0 - f)) * sw / det,
            -b * bw * sh / (tw * det),
            a * bh * sh / (th * det),
            (-b * (x0 - e) + a * (y0 - f)) * sh / det,
        )
        out = src.transform(
            (tw, th), Image.Transform.AFFINE, data,
            resample=Image.BICUBIC, fillcolor=(255, 255, 255, 0),
        )
        buf = io.BytesIO()
        out.save(buf, format="PNG")
        return buf.getvalue()
    except Exception as exc:
        logger.debug("仿射重采样失败: %s", exc)
        return None


def extract_images_by_xref(
    page: fitz.Page,
    doc: fitz.Document,
    skip_tiled_watermarks: bool = True,
) -> List[ImageBlock]:
    """用 xref/Pixmap 提取图片（颜色正确）。

    与旧的 get_text("dict") 方式相比：
    - 颜色正确：走 PDF 色彩空间解码，不再全黑
    - 保留装饰图：卡片/图标/横幅/图表等小尺寸装饰图不再被误过滤
    - 排除逐字图：bbox≤18pt 的小方块是逐字切片文字，交给 OCR 转可编辑文字
    - 面积降序：大背景先贴、小装饰后贴，避免背景盖住装饰

    逐字图与装饰图层叠时，OCR 文字覆盖原逐字图位置，故逐字图不重复贴入。
    """
    out: List[ImageBlock] = []
    # xref -> smask xref 映射
    import re
    xref_to_smask: Dict[int, int] = {}
    try:
        for info in page.get_images(full=True):
            xref, smask = int(info[0]), int(info[1]) if len(info) > 1 else 0
            xref_to_smask[xref] = smask
            if not smask:
                m = re.search(r"/SMask\s+(\d+)\s+0\s+R", doc.xref_object(xref))
                if m:
                    xref_to_smask[xref] = int(m.group(1))
    except Exception:
        pass

    # 关键：用 get_image_info(xrefs=True) 按【内容流绘制顺序】遍历。
    # PDF 后画的在顶层；按此顺序贴图才能正确还原遮挡关系（如 p2 星空覆盖走廊）。
    # 之前按面积降序导致同尺寸的两张整页图顺序错乱，选错了可见背景。
    try:
        infos = page.get_image_info(xrefs=True)
    except Exception:
        infos = []

    # 平铺图片水印：同一 xref 在一页重复多次，且多数实例越出页面边界。
    # 例：某类发言材料每页把一张 479x67 的文字水印图
    # 斜向平铺 12 次（11 次越界），这类图绝不能当装饰图贴进 PPT。
    # 正常图标（如勾选图标重复 4 次且都在页面内）不会被误伤。
    tiled_watermark_xrefs = set()
    if skip_tiled_watermarks and infos:
        _counts: Dict[int, int] = {}
        _outside: Dict[int, int] = {}
        pw, ph = page.rect.width, page.rect.height
        for info in infos:
            x = int(info.get("xref") or 0)
            if not x:
                continue
            _counts[x] = _counts.get(x, 0) + 1
            b = info.get("bbox")
            if b and len(b) >= 4 and (
                b[0] < -1 or b[1] < -1 or b[2] > pw + 1 or b[3] > ph + 1
            ):
                _outside[x] = _outside.get(x, 0) + 1
        for x, n in _counts.items():
            if n >= 6 and _outside.get(x, 0) >= max(4, int(n * 0.6)):
                tiled_watermark_xrefs.add(x)
        if tiled_watermark_xrefs:
            logger.debug("跳过平铺图片水印 xref: %s", sorted(tiled_watermark_xrefs))

    for info in infos:
        xref = int(info.get("xref") or 0)
        if not xref or xref in tiled_watermark_xrefs:
            continue
        bbox = info.get("bbox")
        if not bbox or len(bbox) < 4:
            continue
        r = fitz.Rect(bbox)
        rw, rh = r.width, r.height
        if rw <= 0 or rh <= 0:
            continue
        # 逐字/标点切片图（≤18pt 方块）→ 跳过，交给 OCR
        if rw <= 18 and rh <= 18:
            continue
        if rw * rh < 2:
            continue
        try:
            pix = fitz.Pixmap(doc, xref)
        except Exception:
            continue
        if pix.width < 8 or pix.height < 8:
            continue

        # smask：值域非全0/非恒定即有效（含低值域 0-31 的半透明装饰）
        smask_xref = xref_to_smask.get(xref, 0)
        smask_pix = None
        if smask_xref:
            try:
                mp = fitz.Pixmap(doc, smask_xref)
                if mp.colorspace is not None and mp.samples:
                    sample = mp.samples[:: max(1, len(mp.samples) // 2000)]
                    if max(sample) > 0 and (max(sample) - min(sample)) > 2:
                        smask_pix = mp
            except Exception:
                pass

        # 跳过 RGB 全黑图（原 PDF 中不可见，贴上去会盖住内容）
        try:
            from PIL import Image as _PILImage
            if pix.colorspace is not None and pix.n >= 3:
                _im = _PILImage.frombytes(
                    "RGBA" if pix.n == 4 else "RGB",
                    (pix.width, pix.height), pix.samples,
                ).convert("RGB")
                _px = list(_im.resize((12, 12)).getdata())
                if sum(sum(q) for q in _px) / len(_px) / 3 < 8:
                    continue
        except Exception:
            pass

        png = _pixmap_to_png(pix, smask_pix)
        if not png:
            continue

        # 仿射还原：PDF 可用带旋转/镜像的 ctm 放置图片（如某文档 p8 的红色渐变
        # 箭头，源图朝右、ctm 旋转 90° 后页面显示为喇叭形）。若直接把源图按
        # bbox 拉伸，朝向就错了。这里按 info["transform"] 把 RGBA 重采样成
        # 正向图，使贴进 PPT 的朝向与 PDF 页面一致。
        transform = tuple(float(v) for v in (info.get("transform") or ())[:6]) or None
        try:
            if transform and len(transform) == 6:
                _a, _b, _c, _d = transform[:4]
                rotated = (abs(_b) > 1e-6 or abs(_c) > 1e-6 or _a < 0 or _d < 0)
                if rotated:
                    png2 = _resample_image_affine(png, transform, tuple(r))
                    if png2:
                        png = png2
        except Exception as exc:
            logger.debug("图片仿射还原失败 xref=%s: %s", xref, exc)

        out.append(ImageBlock(tuple(r), png, "png", pix.width, pix.height, transform=transform))

    # 去重：相同图片数据 + 相同 bbox 只保留最后出现的（绘制顺序中靠后的=顶层可见）
    dedup: List[ImageBlock] = []
    seen = {}
    for idx, b in enumerate(out):
        key = (
            b.sha256[:16],
            round(b.bbox[0]), round(b.bbox[1]),
            round(b.bbox[2]), round(b.bbox[3]),
        )
        if key in seen:
            dedup[seen[key]] = b  # 用后画的替换
        else:
            seen[key] = len(dedup)
            dedup.append(b)
    # 保持内容流顺序（不按面积排序）：PDF 绘制顺序天然正确
    return dedup


# ---------------------------------------------------------------------------
# 矢量图区域检测
# ---------------------------------------------------------------------------

def detect_vector_figures(page: fitz.Page, table_rects: Sequence[fitz.Rect]) -> List[VectorFigure]:
    """检测页面中的矢量绘图区域（图表/流程图/示意图），返回其 bbox。"""
    try:
        drawings = page.get_drawings()
    except Exception:
        return []
    if not drawings:
        return []

    page_rect = page.rect
    page_area = page_rect.width * page_rect.height
    if page_area <= 0:
        return []

    candidates: List[fitz.Rect] = []
    for d in drawings:
        rect = d.get("rect")
        if not rect:
            continue
        w, h = rect.width, rect.height
        area = w * h
        if w < VECTOR_MIN_W or h < VECTOR_MIN_H or area < VECTOR_MIN_AREA:
            continue
        aspect = max(w, h) / max(min(w, h), 1)
        if aspect > VECTOR_MAX_ASPECT:
            continue
        if area / page_area > 0.85:  # 近乎整页的背景色块，跳过
            continue
        padded = fitz.Rect(
            max(0, rect.x0 - VECTOR_PADDING),
            max(0, rect.y0 - VECTOR_PADDING),
            min(page_rect.x1, rect.x1 + VECTOR_PADDING),
            min(page_rect.y1, rect.y1 + VECTOR_PADDING),
        )
        # 排除与表格重叠的绘图
        overlap = False
        for tr in table_rects:
            if padded.intersects(tr) and rect_area((padded & tr)) > 0.5 * rect_area(padded):
                overlap = True
                break
        if not overlap:
            candidates.append(padded)

    # 合并相交区域
    merged: List[fitz.Rect] = []
    for rect in candidates:
        for i, existing in enumerate(merged):
            if rect.intersects(existing):
                union = rect | existing
                if rect_area(union) / page_area < 0.85:
                    merged[i] = union
                break
        else:
            merged.append(rect)
    return [VectorFigure(tuple(r)) for r in merged]


# ---------------------------------------------------------------------------
# 表格检测
# ---------------------------------------------------------------------------

def detect_tables(page: fitz.Page) -> Tuple[List[TableBlock], List[fitz.Rect]]:
    blocks: List[TableBlock] = []
    rects: List[fitz.Rect] = []
    try:
        tabs = list(page.find_tables())
    except Exception:
        return blocks, rects
    for tab in tabs:
        try:
            rows = tab.extract()
        except Exception:
            continue
        if not rows or len(rows) < 2:
            continue
        cells = [[str(c).strip() if c else "" for c in row] for row in rows]
        bbox = tuple(tab.bbox) if hasattr(tab, "bbox") else (0, 0, 0, 0)
        blocks.append(TableBlock(bbox, cells))
        rects.append(fitz.Rect(bbox))
    return blocks, rects


# ---------------------------------------------------------------------------
# 图注检测
# ---------------------------------------------------------------------------

def find_caption(page: fitz.Page, rect: fitz.Rect) -> str:
    """在图形下方附近查找图注文本。"""
    try:
        blocks = page.get_text("blocks")
    except Exception:
        return ""
    y0, y1 = rect.y1 - 2, rect.y1 + 55
    x0, x1 = rect.x0 - 25, rect.x1 + 40
    for b in blocks:
        br = fitz.Rect(b[:4])
        text = (b[4] or "").strip().replace("\n", " ")
        if not text:
            continue
        if y0 <= br.y0 <= y1 and br.x0 >= x0 and br.x1 <= x1:
            low = text.lower()
            if low.startswith(("figure", "fig.", "fig ", "图", "table", "tab.", "表")):
                return text
    return ""


# ---------------------------------------------------------------------------
# 单页解析
# ---------------------------------------------------------------------------

def analyze_page(
    page: fitz.Page,
    index: int,
    extract_images: bool = True,
    extract_vectors: bool = True,
    extract_tables: bool = True,
    skip_image_watermarks: bool = True,
) -> PageAnalysis:
    analysis = PageAnalysis(index=index, width=page.rect.width, height=page.rect.height)

    # 表格（先检测，便于文本/图形排除）
    table_rects: List[fitz.Rect] = []
    if extract_tables:
        analysis.tables, table_rects = detect_tables(page)

    # 图片：xref/Pixmap 方式（颜色正确、保留装饰图、排除逐字图）
    # 关键修复：旧的 get_text("dict")['image'] 返回未解码原始字节(全黑)，
    # 导致卡片/图标/图表全部丢失——这是"差太远"的根本原因。
    if extract_images:
        analysis.images = extract_images_by_xref(
            page, page.parent, skip_tiled_watermarks=skip_image_watermarks
        )

    # 文本行与 span
    # rawdict 带逐字 bbox，用于把"多个独立标签被合并成一个 span"的情况
    # 按字符间隙拆开（表头尤其常见），避免挤在一个文本框里重叠。
    try:
        _raw = page.get_text("rawdict")
        _char_map: Dict[Tuple[float, float, str], List[Tuple[float, float, float, float]]] = {}
        for _b in _raw.get("blocks", []):
            if _b.get("type") != 0:
                continue
            for _ln in _b.get("lines", []):
                for _sp in _ln.get("spans", []):
                    _t = "".join(_c.get("c", "") for _c in _sp.get("chars", []))
                    if len(_t) > 1:
                        _key = (round(_sp["bbox"][0], 1), round(_sp["bbox"][1], 1), _t)
                        _char_map[_key] = [tuple(_c["bbox"]) for _c in _sp.get("chars", [])]
    except Exception:
        _char_map = {}

    for block in page.get_text("dict").get("blocks", []):
        bbox = fitz.Rect(block.get("bbox", (0, 0, 0, 0)))
        # 跳过大部分落在表格内的文本块（避免与表格重复）
        if table_rects and any(
            rect_area((bbox & tr)) > 0.6 * max(rect_area(bbox), 1) for tr in table_rects
        ):
            continue

        if block.get("type") == 0:
            for line in block.get("lines", []):
                spans: List[Span] = []
                for sp in line.get("spans", []):
                    text = sp.get("text", "")
                    # 注意：\x1c/\r\x0e 等控制字符在 Python 里 strip() 会被当成
                    # 空白而误删；它们在 WPS Type3 字体里其实是标点，clean_text
                    # 会后续还原成 。、“ ” 等。只跳过真正的纯空格 span。
                    if not text or (not text.strip() and all(ord(c) >= 32 for c in text)):
                        continue
                    spans.append(
                        Span(
                            text=text,
                            bbox=tuple(sp["bbox"]),
                            size=float(sp.get("size", 10)),
                            font=sp.get("font", ""),
                            color=int(sp.get("color", 0)),
                            flags=int(sp.get("flags", 0)),
                            line_dir=tuple(line.get("dir", (1, 0))),
                            char_bboxes=_char_map.get(
                                (round(sp["bbox"][0], 1), round(sp["bbox"][1], 1), text)
                            ) if len(text) > 1 else None,
                        )
                    )
                if spans:
                    # 合并行 bbox
                    x0 = min(s.bbox[0] for s in spans)
                    y0 = min(s.bbox[1] for s in spans)
                    x1 = max(s.bbox[2] for s in spans)
                    y1 = max(s.bbox[3] for s in spans)
                    analysis.lines.append(
                        TextLine((x0, y0, x1, y1), spans, tuple(line.get("dir", (1, 0))))
                    )

        # type==1 (位图) 已在 extract_images_by_xref 中统一处理，此处跳过

    # 矢量图
    if extract_vectors:
        analysis.vectors = detect_vector_figures(page, table_rects)

    return analysis


def analyze_document(
    doc: fitz.Document,
    extract_images: bool = True,
    extract_vectors: bool = True,
    extract_tables: bool = True,
    skip_image_watermarks: bool = True,
) -> List[PageAnalysis]:
    return [
        analyze_page(
            page, i, extract_images, extract_vectors, extract_tables,
            skip_image_watermarks=skip_image_watermarks,
        )
        for i, page in enumerate(doc)
    ]
