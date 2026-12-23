# -*- coding: utf-8 -*-
"""冒烟测试：转换内置样例 PDF，校验输出是真实可编辑的 PPTX。

不依赖 pytest，直接 `python tests/smoke_test.py` 即可运行；
CI 里也走同一条路径。无需联网。
"""

from __future__ import annotations

import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)

FITZ_WARN = "The `fitz` API is deprecated"


def _check(cond, msg):
    if not cond:
        raise AssertionError(msg)


def main() -> int:
    import warnings
    warnings.filterwarnings("ignore", message=FITZ_WARN)

    from pptx import Presentation
    from pptx.util import Emu

    import engine

    sample = os.path.join(ROOT, "examples", "sample.pdf")
    _check(os.path.isfile(sample), f"缺少样例 PDF：{sample}")

    out_dir = tempfile.mkdtemp(prefix="pdf2ppt_smoke_")
    out_pptx = os.path.join(out_dir, "sample.pptx")

    report = engine.convert_one(sample, out_pptx)
    _check(os.path.isfile(out_pptx), "转换未产生输出文件")

    prs = Presentation(out_pptx)
    slides = list(prs.slides)
    _check(len(slides) == 3, f"页数应为 3，实际 {len(slides)}")

    # 必须是原生可编辑对象，而不是整页图片铺底
    shapes = [s for slide in slides for s in slide.shapes]
    _check(len(shapes) > 10, f"形状数过少（{len(shapes)}），疑似退化为整页图片")

    text_shapes = [s for s in shapes if s.has_text_frame and s.text_frame.text.strip()]
    _check(len(text_shapes) >= 6, f"可编辑文本框过少（{len(text_shapes)}）")

    # 样例里的标题应当能作为文本取回
    all_text = "\n".join(s.text_frame.text for s in text_shapes)
    _check("季度销售分析" in all_text, "未找到样例标题文字")

    # 水印文字不应出现在正文文本框里
    _check("confidential" not in all_text.lower(), "水印文字残留在正文中")

    # 页面尺寸应沿用 PDF 原尺寸（960x540pt）
    _check(abs(prs.slide_width - Emu(960 * 12700)) < 20000, "幻灯片宽度与源 PDF 不一致")
    _check(abs(prs.slide_height - Emu(540 * 12700)) < 20000, "幻灯片高度与源 PDF 不一致")

    print(f"SMOKE OK  pages={len(slides)} shapes={len(shapes)} text={len(text_shapes)}")
    print(f"report keys: {sorted(report)[:8]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
