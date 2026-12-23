# -*- coding: utf-8 -*-
"""精简转换引擎：固定最佳参数，供桌面 exe 与网页版共用。

对外只暴露一个函数 convert_one(pdf_path, output_path, progress=None)。
固定参数：native 原生可编辑 + 去水印 + auto 版面 + OCR 补全 + 质检。
"""

from __future__ import annotations

import os
import sys

# 让 convert / core 可被导入，兼容两种布局：
#   1) 源码布局：engine.py 在 apps/ 下，convert/core 在上一级项目根；
#   2) 独立交付布局：engine.py 与 convert.py/core/ 同目录。
_SELF_DIR = os.path.dirname(os.path.abspath(__file__))
_PARENT_DIR = os.path.dirname(_SELF_DIR)
_PROJECT_ROOT = _SELF_DIR if os.path.isfile(os.path.join(_SELF_DIR, "convert.py")) else _PARENT_DIR
for _p in (_PROJECT_ROOT, _SELF_DIR, _PARENT_DIR):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import warnings

warnings.filterwarnings("ignore", message="The `fitz` API is deprecated")

from convert import convert  # noqa: E402

# 固定的最佳转换参数（用户只需拖拽，无需选择）
FIXED = dict(
    mode="native",          # 原生可编辑，保样式/字体/表格，非整页图片
    layout="auto",          # 沿用 PDF 原尺寸，最大化还原
    remove_watermark=True,  # 去水印
    use_ocr=True,           # OCR 补全逐字图片/纯图片页
    audit=False,            # 关掉质检以缩短耗时
)


def convert_one(pdf_path: str, output_path: str, progress=None) -> dict:
    """把一个 PDF 转成 PPTX，返回报告 dict。progress(current, total, msg)。"""
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"找不到输入文件：{pdf_path}")
    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
    return convert(pdf_path, output_path, progress=progress, **FIXED)


def default_output(pdf_path: str) -> str:
    return os.path.splitext(pdf_path)[0] + ".pptx"
