# -*- coding: utf-8 -*-
"""生成一个测试用 PDF：含标题、正文、矢量图表、跨页水印。用于验证转换效果。"""

import fitz  # PyMuPDF


def make_sample(path: str):
    doc = fitz.open()
    pages = 3
    for i in range(pages):
        page = doc.new_page(width=960, height=540)  # 16:9

        # 标题
        page.insert_text((60, 80), f"第 {i+1} 页  季度销售分析", fontsize=28, fontname="china-s", color=(0.1, 0.2, 0.5))
        # 副标题
        page.insert_text((60, 120), "Quarterly Sales Analysis Report", fontsize=14, fontname="helv", color=(0.3, 0.3, 0.3))
        # 正文
        body = [
            "本报告汇总了本季度各区域销售表现与增长趋势。",
            "核心指标：营收同比增长 18.6%，毛利率提升 2.3 个百分点。",
            "重点市场：华东、华南保持稳定增长，西部市场增速显著。",
            "下一阶段将加大渠道投入，优化产品结构。",
        ]
        y = 170
        for line in body:
            page.insert_text((60, y), line, fontsize=13, fontname="china-s", color=(0, 0, 0))
            y += 30

        # 矢量柱状图（图表）
        chart_x, chart_y = 560, 180
        page.draw_rect(fitz.Rect(chart_x - 10, chart_y - 10, chart_x + 330, chart_y + 220), color=(0.6, 0.6, 0.6), width=1)
        bars = [80, 130, 100, 170, 150]
        colors = [(0.2, 0.5, 0.8), (0.3, 0.7, 0.5), (0.9, 0.6, 0.2), (0.8, 0.3, 0.3), (0.5, 0.4, 0.8)]
        for idx, (h, c) in enumerate(zip(bars, colors)):
            x0 = chart_x + 20 + idx * 60
            rect = fitz.Rect(x0, chart_y + 190 - h, x0 + 40, chart_y + 190)
            page.draw_rect(rect, color=c, fill=c, width=1)
        page.insert_text((chart_x + 60, chart_y + 215), "Q1  Q2  Q3  Q4  Q5", fontsize=10, fontname="helv")

        # 表格
        page.draw_rect(fitz.Rect(60, 320, 460, 430), color=(0.5, 0.5, 0.5), width=1)
        rows = [["区域", "营收(万)", "同比"], ["华东", "1,280", "+22%"], ["华南", "960", "+15%"]]
        ty = 345
        for r in rows:
            page.insert_text((75, ty), "   ".join(r), fontsize=12, fontname="china-s")
            ty += 32

        # 跨页水印（每页相同，右下角 + 斜向大字）
        page.insert_text((700, 500), "内部资料  confidential", fontsize=10, fontname="china-s", color=(0.75, 0.75, 0.75))

    doc.save(path)
    doc.close()
    print(f"测试 PDF 已生成: {path}")


if __name__ == "__main__":
    import os
    here = os.path.dirname(os.path.abspath(__file__))
    make_sample(os.path.join(here, "sample.pdf"))
