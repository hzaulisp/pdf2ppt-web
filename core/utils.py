# -*- coding: utf-8 -*-
"""通用工具：字体映射、颜色、LaTeX 清理、坐标换算、背景色探测。

设计说明（借鉴各开源项目优点）：
- 字体映射：PDF 内嵌字体常带子集前缀（如 ABCDEF+SimSun），需还原为系统字体名，
  这一点参考了 doc-to-ppt 的字体处理与 yuanmou-ppt 的中英文字体槽思路。
- 颜色：PyMuPDF 的 span["color"] 是 0xRRGGBB 整数，需拆成 RGB。
- 坐标：PDF 以 pt 为单位、左上原点、y 向下，与 PPT 一致，换算只需比例尺。
"""

from __future__ import annotations

import re
from typing import Optional, Tuple

from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt

EMU_PER_PT = 12700  # 1 pt = 12700 EMU


# ---------------------------------------------------------------------------
# 字体映射
# ---------------------------------------------------------------------------

# 顺序敏感：先匹配更具体的名字
_FONT_RULES = [
    ("microsoftyahei", "Microsoft YaHei"),
    ("msyh", "Microsoft YaHei"),
    ("微软雅黑", "Microsoft YaHei"),
    ("hyqihei", "Microsoft YaHei"),       # 汉仪旗黑（WPS 常用）→ 微软雅黑
    ("hyqihai", "Microsoft YaHei"),
    ("hanyi", "Microsoft YaHei"),         # 汉仪系列
    ("sourcehan", "Microsoft YaHei"),
    ("founder", "Microsoft YaHei"),       # 方正系列
    ("fangzheng", "Microsoft YaHei"),
    # 衬线/宋体类：思源宋体、Noto Serif → 宋体（系统有 simsun）
    ("notoserif", "SimSun"),
    ("sourcehanserif", "SimSun"),
    ("sersif", "SimSun"),
    ("songti", "SimSun"),
    # 汉仪中等线 → 等线（DengXian，Office 默认，笔画均匀接近中等线）
    ("hyzhongdeng", "DengXian"),
    ("zhongdengxian", "DengXian"),
    ("dengxian", "DengXian"),
    ("simsun", "SimSun"),
    ("宋体", "SimSun"),
    ("stzhongsong", "STZhongsong"),
    ("华文中宋", "STZhongsong"),
    ("simhei", "SimHei"),
    ("黑体", "SimHei"),
    ("kaiti", "KaiTi"),
    ("楷体", "KaiTi"),
    ("stkaiti", "STKaiti"),
    ("fangsong", "FangSong"),
    ("仿宋", "FangSong"),
    ("sourcehansans", "Source Han Sans SC"),
    ("notosanscjk", "Noto Sans CJK SC"),
    ("notosans", "Noto Sans CJK SC"),
    ("droidsansfallback", "Microsoft YaHei"),
    ("timesnewroman", "Times New Roman"),
    ("times", "Times New Roman"),
    ("arial", "Arial"),
    ("helvetica", "Arial"),
    ("calibri", "Calibri"),
    ("cambria", "Cambria"),
    ("georgia", "Georgia"),
    ("verdana", "Verdana"),
    ("tahoma", "Tahoma"),
    ("courier", "Courier New"),
    ("consolas", "Consolas"),
    ("symbol", "Symbol"),
    ("wingdings", "Wingdings"),
]

# 符号字体（Wingdings / Webdings / WPS KingsoftConfetti 等）：这类字体的字符
# 落在 Unicode 私用区(PUA)，必须转换成标准 Unicode 符号，否则在 PowerPoint 中
# 会因字体不同而显示成乱码方块/空白。
_SYMBOL_FONT_KEYS = ("wingdings", "webdings", "symbol", "confetti", "dingbats", "marlett")

# PUA → 标准符号映射（涵盖 Wingdings / WPS KingsoftConfetti 常见项目符号）
_PUA_SYMBOL_MAP = {
    "\uf070": "●",  # 实心圆项目符号
    "\uf06e": "○",  # 空心圆
    "\uf0a7": "□",  # 空心方块
    "\uf0a8": "■",  # 实心方块
    "\uf0b7": "•",  # 圆点
    "\uf0d8": "✓",  # 对勾
    "\uf0d7": "✗",  # 叉
    "\uf0fc": "□",  # WPS 方框项目符号
    "\uf0fb": "■",
    "\uf0fe": "☑",
    "\uf0a4": "→",
    "\uf0ab": "◄",
    "\uf0ac": "►",
    "\uf0d9": "✓",
    "\uf0da": "✗",
    "\uf0e0": "☺",
    "\uf0e1": "☹",
    "\uf0c5": "✦",
    "\uf0b0": "○",
    "\uf0b1": "□",
    "\uf0b2": "■",
    "\uf0b3": "♦",
    "\uf0b4": "♣",
    "\uf0b5": "♥",
    "\uf0b6": "♠",
    "\uf0d5": "√",
    "\uf06f": "□",
    "\uf071": "●",
    "\uf072": "■",
    "\uf073": "▲",
}


def is_symbol_font(pdf_font: Optional[str]) -> bool:
    """判断是否为符号字体（字符需做 PUA→Unicode 转换）。"""
    if not pdf_font:
        return False
    key = pdf_font.lower().replace(" ", "").replace("-", "").replace("_", "")
    return any(k in key for k in _SYMBOL_FONT_KEYS)


def translate_pua(text: str) -> str:
    """把 Unicode 私用区(PUA)符号字符转为标准 Unicode 符号。"""
    if not text:
        return text
    return "".join(_PUA_SYMBOL_MAP.get(ch, ch) for ch in text)

_CJK_FONT = "Microsoft YaHei"
_LATIN_FONT = "Arial"


# 字体名中的字重关键字（顺序敏感：更具体的排前面）。
# 很多 PDF（尤其 WPS/汉仪导出）把粗体信息编码在字体名里，而 flags 位始终为 0，
# 例如 HYQiHeiKW-HES(粗黑) / HYQiHeiKW-EES(常规)。必须靠字体名补回粗体。
_BOLD_FONT_KEYS = (
    "hes",        # 汉仪旗黑 HES = Heavy/粗黑
    "bold", "bd", "heavy", "black", "semibold", "demibold", "extrabold",
    "medium",     # 中等线/中黑，比常规重
    "dengb",      # 等线粗体
    "msyhbd",     # 微软雅黑粗体
    "simsunb",    # 宋体加粗
    "ar bold",
)
_ITALIC_FONT_KEYS = ("italic", "oblique", "kaiti", "楷体", "stkaiti", "hykaiti")
_LIGHT_FONT_KEYS = ("light", "thin", "ees", "dengl", "msyhl")


def font_name_is_bold(pdf_font: Optional[str]) -> bool:
    """从 PDF 字体名判断是否为粗体（flags 位不可靠时的补充）。"""
    if not pdf_font:
        return False
    key = pdf_font.lower().replace(" ", "").replace("-", "").replace("_", "").replace("+", "")
    return any(k in key for k in _BOLD_FONT_KEYS)


def font_name_is_italic(pdf_font: Optional[str]) -> bool:
    """从 PDF 字体名判断是否为斜体/楷体。

    注意：楷体属于"字形风格"而非真正的斜体。是否把楷体当作 italic 由调用方
    决定——通常楷体应映射为楷体字体本身（KaiTi），而不是给它加斜体效果，
    因此这里仅识别明确的 italic/oblique 关键字。
    """
    if not pdf_font:
        return False
    key = pdf_font.lower().replace(" ", "").replace("-", "").replace("_", "").replace("+", "")
    return ("italic" in key) or ("oblique" in key)


def effective_bold(pdf_font: Optional[str], flags: int) -> bool:
    """综合 flags 位与字体名判断粗体，任一命中即为粗。"""
    return bool(flags & 16) or font_name_is_bold(pdf_font)


def map_font(pdf_font: Optional[str], text: str = "") -> str:
    """把 PDF 字体名映射为系统可用的字体名。

    - 去掉子集前缀（ABCDEF+FontName）
    - 关键字匹配常见中英文字体
    - 无匹配时根据文本是否含中文，回退到中文/西文字体
    """
    if not pdf_font:
        return _CJK_FONT if _contains_cjk(text) else _LATIN_FONT

    name = pdf_font.strip()
    # 去掉子集前缀，如 "ABCDEF+SimSun"
    if "+" in name:
        name = name.split("+", 1)[1]

    key = name.lower().replace(" ", "").replace("-", "").replace("_", "")

    # 符号字体：其 PUA 字符已在 clean_text 中转为标准符号，
    # 用通用字体显示这些符号即可，不能保留 Symbol/Wingdings（会造成乱码）。
    if is_symbol_font(name):
        return _CJK_FONT

    for needle, target in _FONT_RULES:
        if needle in key:
            return target

    return _CJK_FONT if _contains_cjk(text) else _LATIN_FONT


def _contains_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in (text or ""))


# ---------------------------------------------------------------------------
# 颜色
# ---------------------------------------------------------------------------

def int_to_rgb(color_int: Optional[int], default: Tuple[int, int, int] = (0, 0, 0)) -> Tuple[int, int, int]:
    """把 0xRRGGBB 整数转成 (r, g, b) 元组。"""
    if color_int is None:
        return default
    try:
        c = int(color_int) & 0xFFFFFF
        return ((c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF)
    except (TypeError, ValueError):
        return default


def rgb_color(color_int: Optional[int], default: Tuple[int, int, int] = (0, 0, 0)) -> RGBColor:
    r, g, b = int_to_rgb(color_int, default)
    return RGBColor(r, g, b)


def luminance(color_int: Optional[int]) -> float:
    r, g, b = int_to_rgb(color_int, (255, 255, 255))
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0


# ---------------------------------------------------------------------------
# 文本清理
# ---------------------------------------------------------------------------

_CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")

# WPS/PPT 导出的 Type3 字体常把中文标点的 ToUnicode 写成 U+0000，PyMuPDF
# 只能读出原始字符码。按实际 PDF 渲染结果还原（某类文档实测）。
_TYPE3_PUNCT_MAP = {
    "\x18": "、",
    "\r": "“",
    "\x0e": "”",
    "\x1c": "。",
    "\x1a": "、",
}

_LATEX_REPLACEMENTS = {
    r"\circ": "°",
    r"\degree": "°",
    r"\times": "×",
    r"\div": "÷",
    r"\pm": "±",
    r"\leq": "≤",
    r"\geq": "≥",
    r"\neq": "≠",
    r"\approx": "≈",
    r"\sim": "~",
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\pi": "π",
    r"\infty": "∞",
}


def clean_text(text: str) -> str:
    """清理控制字符与常见 LaTeX 符号（借鉴 blacksamuraiiii/pdf2ppt 的清理逻辑）。"""
    if not text:
        return ""
    text = text.replace("\\%", "%").replace("\\$", "$").replace("\\#", "#")
    for cmd, rep in _LATEX_REPLACEMENTS.items():
        text = text.replace(cmd, rep)
    text = re.sub(r"\^\{([^}]+)\}", r"\1", text)
    text = re.sub(r"_\{([^}]+)\}", r"\1", text)
    text = re.sub(r"\$\{([^}]+)\}\$", r"\1", text)
    text = re.sub(r"\$([^$]+)\$", r"\1", text)
    text = text.replace("$", "")
    # Type3 字体的 ToUnicode 把中文标点映射到 U+0000，PyMuPDF 只能读出原始
    # 控制字符/ASCII 码。必须在 _CONTROL_CHARS_RE 删除它们之前还原成标点。
    # 例：某类文档里 \x18=、 \r=“ \x0e=” \x1c=。 X=： Y=， ]=；
    text = "".join(_TYPE3_PUNCT_MAP.get(ch, ch) for ch in text)
    text = re.sub(r"(?<=[\u4e00-\u9fff0-9%])X(?=[\u4e00-\u9fff0-9])", "：", text)
    text = re.sub(r"(?<=[\u4e00-\u9fff0-9%])Y(?=[\u4e00-\u9fff0-9])", "，", text)
    text = re.sub(r"(?<=[\u4e00-\u9fff0-9%])](?=[\u4e00-\u9fff0-9])", "；", text)
    # 同一 Type3 字体里 '[' 出现在句末表示感叹号（如「展新局面[」）。
    # 独立 span 也可能只有 '[' 一个字符（逐字导出的结语页）。
    if text.strip() == "[":
        text = text.replace("[", "！")
    text = re.sub(r"(?<=[\u4e00-\u9fff0-9%])\[(?=\s*$)", "！", text)
    text = _CONTROL_CHARS_RE.sub("", text)
    # PUA 私用区符号 → 标准 Unicode（Wingdings/WPS 项目符号关键修复）
    text = translate_pua(text)
    return text


# ---------------------------------------------------------------------------
# 坐标换算
# ---------------------------------------------------------------------------

def rect_area(rect) -> float:
    """矩形面积（pt²），兼容所有 PyMuPDF 版本。

    PyMuPDF 2.x 的 Rect 有 get_area()，但 1.2x 系列部分版本没有；
    直接用 width*height 最稳，且语义一致。
    """
    try:
        return float(rect.width) * float(rect.height)
    except Exception:
        return 0.0


def bbox_to_emu(
    bbox,
    page_width_pt: float,
    page_height_pt: float,
    slide_width_emu: int,
    slide_height_emu: int,
    scale: float = 1.0,
    offset_x_emu: int = 0,
    offset_y_emu: int = 0,
):
    """把 PDF bbox（pt）换算为 PPT EMU 矩形。

    采用等比缩放 + 居中偏移（letterbox），保证内容不变形。
    返回 (x, y, w, h) 的 EMU 整数。
    """
    if page_width_pt <= 0 or page_height_pt <= 0:
        return (0, 0, 0, 0)
    sx = (slide_width_emu / (page_width_pt * EMU_PER_PT)) * scale
    sy = (slide_height_emu / (page_height_pt * EMU_PER_PT)) * scale
    x1, y1, x2, y2 = bbox
    x = int(x1 * EMU_PER_PT * sx) + offset_x_emu
    y = int(y1 * EMU_PER_PT * sy) + offset_y_emu
    w = max(int((x2 - x1) * EMU_PER_PT * sx), 1)
    h = max(int((y2 - y1) * EMU_PER_PT * sy), 1)
    return (x, y, w, h)


def fit_scale_and_offset(
    page_width_pt: float,
    page_height_pt: float,
    slide_width_emu: int,
    slide_height_emu: int,
):
    """计算等比缩放系数与居中偏移，使 PDF 页面完整放入幻灯片（letterbox）。"""
    if page_width_pt <= 0 or page_height_pt <= 0:
        return 1.0, 0, 0
    page_w_emu = page_width_pt * EMU_PER_PT
    page_h_emu = page_height_pt * EMU_PER_PT
    scale = min(slide_width_emu / page_w_emu, slide_height_emu / page_h_emu)
    scaled_w = page_w_emu * scale
    scaled_h = page_h_emu * scale
    offset_x = int((slide_width_emu - scaled_w) / 2)
    offset_y = int((slide_height_emu - scaled_h) / 2)
    return scale, offset_x, offset_y


def font_size_pt(span_size: float, scale: float) -> float:
    """按缩放比例换算字号（pt），并限制在合理范围。"""
    size = float(span_size) * scale
    return max(4.0, min(96.0, size))


# ---------------------------------------------------------------------------
# 背景色探测
# ---------------------------------------------------------------------------

def detect_page_background(page) -> Tuple[int, int, int]:
    """采样页面四角，推断背景色（用于 redaction 填充，避免出现黑块）。"""
    try:
        rect = page.rect
        samples = [
            (2, 2),
            (rect.width - 3, 2),
            (2, rect.height - 3),
            (rect.width - 3, rect.height - 3),
        ]
        colors = []
        for x, y in samples:
            p = page.get_pixmap(clip=__import__("fitz").Rect(max(0, x - 1), max(0, y - 1), x + 1, y + 1), alpha=False)
            if p.samples and len(p.samples) >= 3:
                colors.append((p.samples[0], p.samples[1], p.samples[2]))
        if not colors:
            return (255, 255, 255)
        # 取多数颜色
        from collections import Counter
        return Counter(colors).most_common(1)[0][0]
    except Exception:
        return (255, 255, 255)


# ---------------------------------------------------------------------------
# 版面比例
# ---------------------------------------------------------------------------

LAYOUTS = {
    "16:9": (13.333, 7.5),
    "16:10": (10.0, 6.25),
    "4:3": (10.0, 7.5),
    "auto": None,  # 使用 PDF 页面尺寸
}

DPI_LEVELS = {"low": 72, "medium": 150, "high": 300}
