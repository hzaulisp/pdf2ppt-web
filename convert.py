# -*- coding: utf-8 -*-
"""本地 PDF 转 PPT 工具 —— 统一转换入口。

特性：
1. 双模式：faithful（保真，图片铺底，100% 保留样式/字体/图表）/ editable（可编辑分层重建）。
2. 水印去除：三层检测 + PDF 层 redaction 真正擦除。
3. 完全本地：不依赖任何云端 API / Token，无需联网。
4. 版面比例与 DPI 可选，等比 letterbox 防拉伸。

用法（命令行）：
    python pdf2ppt.py input.pdf -o output.pptx --mode editable --remove-watermark

用法（Python）：
    from convert import convert
    convert("input.pdf", "output.pptx", mode="editable", remove_watermark=True)
"""

from __future__ import annotations

import logging
import os
from typing import Callable, Optional, Sequence

import fitz  # PyMuPDF

from core import builder as B
from core import native_builder as NB
from core.analyzer import analyze_document
from core.watermark import WatermarkReport, detect_watermarks, erase_watermarks_in_doc

logger = logging.getLogger("pdf2ppt")

ProgressCB = Optional[Callable[[int, int, str], None]]


def convert(
    pdf_path: str,
    output_path: str,
    mode: str = "faithful",
    layout: str = "16:9",
    dpi: int = None,
    remove_watermark: bool = True,
    watermark_keywords: Optional[Sequence[str]] = None,
    watermark_aggressive: bool = False,
    add_clean_background: bool = True,
    keep_vector_figures: bool = True,
    add_captions: bool = True,
    progress: ProgressCB = None,
    audit: bool = True,
    use_ocr: bool = True,
) -> dict:
    """把 PDF 转换为 PPTX。

    参数：
        pdf_path: 输入 PDF 路径
        output_path: 输出 PPTX 路径
        mode: "faithful"（保真图片）或 "editable"（可编辑分层）
        layout: "16:9" / "16:10" / "4:3" / "auto"
        dpi: 渲染清晰度；None 时按模式取默认值
        remove_watermark: 是否检测并擦除水印
        watermark_keywords: 自定义水印关键词
        watermark_aggressive: 是否启用激进几何检测
        add_clean_background: 可编辑模式是否叠加擦除文字后的底图
        keep_vector_figures: 可编辑模式是否保留矢量图/图表
        add_captions: 可编辑模式是否添加图注
        progress: 进度回调 (current, total, message)
        audit: 是否生成质检报告
        use_ocr: native 模式是否用 OCR 补全逐字图片/纯图片页文字（默认开启）

    返回：dict 报告
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF 文件不存在: {pdf_path}")
    if mode not in ("faithful", "editable", "native"):
        raise ValueError(f"未知模式: {mode}（可选 faithful / native / editable）")

    os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)

    # 默认 DPI
    if dpi is None:
        dpi = 150 if mode == "faithful" else 200
    # native 模式为纯原生对象重建，dpi 仅用于图片清晰度占位
    if mode == "native" and layout == "16:9":
        pass  # 保留用户显式选择的版面

    doc = fitz.open(pdf_path)
    if len(doc) == 0:
        doc.close()
        raise ValueError("PDF 文件为空")

    report = {
        "input": pdf_path,
        "output": output_path,
        "mode": mode,
        "layout": layout,
        "dpi": dpi,
        "pages": len(doc),
    }

    try:
        # ---- 1. 水印检测（只读，不擦除） ----
        wm_report = WatermarkReport()
        wm_count = 0
        wm_pages = []
        if remove_watermark:
            if progress:
                progress(0, len(doc), "检测水印")
            wm_report = detect_watermarks(
                doc,
                keywords=watermark_keywords,
                aggressive=watermark_aggressive,
            )
            wm_count = wm_report.count
            wm_pages = sorted(set(h.page_index + 1 for h in wm_report.hits))
        report["watermarks_removed"] = wm_count
        report["watermark_pages"] = wm_pages

        # ---- 2. 转换 ----
        if mode == "faithful":
            # 保真模式：在渲染用的副本上擦除水印（不影响分析）
            if wm_count:
                if progress:
                    progress(0, len(doc), f"擦除 {wm_count} 处水印")
                erase_watermarks_in_doc(doc, wm_report)
            result = B.build_faithful(
                doc, output_path, layout=layout, dpi=dpi, progress=progress
            )
        elif mode == "native":
            # 原生可编辑模式：只分析、不擦除；水印行不生成文本框即可消失
            if progress:
                progress(0, len(doc), "原生解析页面结构")
            # 关键：native 用 _detect_table_grids 自建表格，若 analyzer 这里也用
            # find_tables 剔除表格内文字，而 native 表格又因网格不完整被回退删除，
            # 文字就会两头落空（表格没了、文字也被 analyzer 删了）→ 大面积缺失。
            # 因此 native 模式保留全部文字行，由 build_native 按自身 table_rects 排除。
            analyses = analyze_document(
                doc, extract_tables=False, skip_image_watermarks=remove_watermark
            )
            result = NB.build_native(
                doc,
                analyses,
                wm_report,
                output_path,
                layout=layout,
                progress=progress,
                skip_watermarks=remove_watermark,
                use_ocr=use_ocr,
            )
        else:
            # 可编辑模式：必须先分析（提取文字/图表），再在副本上擦除水印渲染底图
            if progress:
                progress(0, len(doc), "解析页面结构")
            analyses = analyze_document(doc)
            result = B.build_editable(
                doc,
                analyses,
                wm_report,
                output_path,
                layout=layout,
                dpi=dpi,
                add_clean_background=add_clean_background,
                keep_vector_figures=keep_vector_figures,
                add_captions=add_captions,
                progress=progress,
            )
        report.update(result)

        # ---- 3. 质检 ----
        if audit:
            report["qa"] = B.audit_pptx(output_path)

        report["success"] = True
        return report

    except Exception as exc:
        logger.exception("转换失败")
        report["success"] = False
        report["error"] = str(exc)
        raise
    finally:
        doc.close()


def format_report(report: dict) -> str:
    """把报告格式化为可读文本。"""
    lines = [
        "=" * 52,
        "  转换报告",
        "=" * 52,
        f"  输入文件   : {report.get('input', '')}",
        f"  输出文件   : {report.get('output', '')}",
        f"  模式       : {report.get('mode')}",
        f"  版面比例   : {report.get('layout')}",
        f"  渲染 DPI   : {report.get('dpi')}",
        f"  页数       : {report.get('pages')}",
        f"  水印擦除   : {report.get('watermarks_removed', 0)} 处"
        + (f"（第 {','.join(map(str, report.get('watermark_pages', [])))} 页）"
           if report.get("watermark_pages") else ""),
    ]
    if report.get("mode") == "editable":
        lines += [
            f"  可编辑文本 : {report.get('textboxes', 0)} 个文本框",
            f"  表格       : {report.get('tables', 0)} 个",
            f"  矢量图表   : {report.get('vectors', 0)} 个",
        ]
    if report.get("mode") == "native":
        lines += [
            f"  原生文本框 : {report.get('textboxes', 0)} 个（逐 span 保样式）",
            f"  原生表格   : {report.get('tables', 0)} 个",
            f"  原生图片   : {report.get('images', 0)} 个",
            f"  原生形状   : {report.get('shapes', 0)} 个",
            f"  OCR文本框  : {report.get('ocr_textboxes', 0)} 个"
            f"（{'启用' if report.get('ocr_enabled') else '未启用'}）",
            f"  跳过水印行 : {report.get('watermark_lines_skipped', 0)} 行",
        ]
    if "qa" in report:
        qa = report["qa"]
        lines += [
            "-" * 52,
            "  质检结果",
            f"  幻灯片数   : {qa['slides']}",
            f"  可编辑文本 : {qa['editable_text_shapes']}",
            f"  表格       : {qa['tables']}",
            f"  图片       : {qa['pictures']}",
            f"  整页图片   : {qa['full_page_pictures']}",
            f"  可编辑性   : {'PASS' if qa['editable'] else '（保真图片模式）'}",
        ]
    lines.append("=" * 52)
    return "\n".join(lines)
