# -*- coding: utf-8 -*-
"""图片表格重建：把「烘焙在位图里的表格」重建成 PowerPoint 原生表格。

背景：部分 WPS/PDF 导出的页面，整块资费表被烘焙成一张位图（xref 图），
没有文字层也没有矢量表格线。native 模式只能把它当图片插入，表格里的
文字不可编辑。本模块从位图反推网格 → 推断合并单元格 → OCR →
采样底纹/文字色 → 生成可编辑的原生表格。

关键经验（决定成败）：
  - OCR 必须对【原图整张】做（1058x464 这类正常比例），保留完整上下文；
    逐格裁切或裁成很扁的横条会让 RapidOCR 返回 0 行或严重串格/错字。
  - 网格线：数据区是中性浅灰(R≈G≈B≈180-235)；表头区是米色底(251,230,216)
    配灰棕线，判据不同 —— 表头用「暗像素占比」判有无竖线，无线的段即合并。
  - 合并单元格推断：逐段检测竖线/横线是否存在，缺失即合并；并查集求连通块，
    只保留矩形连通块（PPT merge 要求矩形），非矩形退化为单格。
  - 底纹按【单格】采样高亮像素中位数，避开文字；字号按该格 OCR bbox 高度。
"""
from __future__ import annotations

import logging
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

import cv2
import numpy as np

from .ocr_overlay import has_ocr

logger = logging.getLogger("pdf2ppt.image_table")


@dataclass
class Cell:
    row: int
    col: int
    text: str = ""
    bg: Tuple[int, int, int] = (255, 255, 255)
    fg: Tuple[int, int, int] = (0, 0, 0)
    bold: bool = False
    size_pt: float = 9.0
    colspan: int = 1
    rowspan: int = 1


@dataclass
class GridTable:
    xs: List[int]
    ys: List[int]
    cells: List[List[Cell]] = field(default_factory=list)
    # 合并区域：(r0,c0,r1,c1) -> 文字
    merges: List[Tuple[int, int, int, int, str]] = field(default_factory=list)
    img_w: int = 0
    img_h: int = 0
    scale: float = 1.0


def _ocr_engine():
    import core.ocr_overlay as oo
    if not has_ocr():
        return None
    return oo._ocr_engine


def _clus(vals: Sequence[int], gap: int) -> List[int]:
    vals = sorted(int(v) for v in vals)
    if not vals:
        return []
    out = []
    cur = [vals[0]]
    for v in vals[1:]:
        if v - cur[-1] <= gap:
            cur.append(v)
        else:
            out.append(int(round(sum(cur) / len(cur))))
            cur = [v]
    out.append(int(round(sum(cur) / len(cur))))
    return out


def _detect_grid_lines(hires_rgb: np.ndarray, x0: int, y0: int, x1: int, y1: int,
                       col_ratio: float = 0.45, row_ratio: float = 0.18,
                       mask_gray_lo: int = 180, mask_gray_hi: int = 232):
    """在数据区用中性灰投影检测规则网格 (xs,ys)，返回高清坐标。"""
    rgb = cv2.cvtColor(hires_rgb, cv2.COLOR_BGR2RGB).astype(np.int16)
    mx = rgb.max(2); mn = rgb.min(2); g = rgb[:, :, 1]
    mask = (((mx - mn) <= 14) & (g >= mask_gray_lo) & (g <= mask_gray_hi)).astype(np.uint8)
    h, w = y1 - y0, x1 - x0
    colcnt = mask[y0:y1, x0:x1].sum(0)
    rowcnt = mask[y0:y1, x0:x1].sum(1)
    xs = [x0 + x for x in _clus([i for i, c in enumerate(colcnt) if c > h * col_ratio], max(8, w // 200))]
    ys = [y0 + y for y in _clus([i for i, c in enumerate(rowcnt) if c > w * row_ratio], max(5, h // 40))]
    if xs and xs[0] - x0 > w * 0.03: xs = [x0] + xs
    if xs and x1 - xs[-1] > w * 0.03: xs = xs + [x1]
    if ys and ys[0] - y0 > h * 0.08: ys = [y0] + ys
    if ys and y1 - ys[-1] > h * 0.08: ys = ys + [y1]
    return xs, ys, mask


def _merge_flags(rgb_hi: np.ndarray, mask: np.ndarray, xs: List[int], ys: List[int],
                 header_rows: int = 0):
    """逐段判定竖/横线是否存在。缺失(True)=合并。

    header_rows: 前 N 个行带是表头区，用「暗像素占比」判据（米色底+灰棕线）。
    """
    nr, nc = len(ys) - 1, len(xs) - 1
    rgb = cv2.cvtColor(rgb_hi, cv2.COLOR_BGR2RGB).astype(np.int16)

    def v_has_line(x, ya, yb, is_header):
        ya2, yb2 = ya + 3, yb - 3
        if yb2 - ya2 < 5: return True
        if is_header:
            col = rgb[ya2:yb2, x - 1:x + 2].reshape(-1, 3)
            lum = col.mean(1)
            return float((lum < 222).mean()) > 0.35
        strip = mask[ya2:yb2, x - 2:x + 3] > 0
        return float(strip.any(1).mean()) > 0.30

    def h_has_line(y, xa, xb, is_header):
        xa2, xb2 = xa + 3, xb - 3
        if xb2 - xa2 < 5: return True
        if is_header:
            row = rgb[y - 1:y + 2, xa2:xb2].reshape(-1, 3)
            lum = row.mean(1)
            return float((lum < 222).mean()) > 0.35
        strip = mask[y - 2:y + 3, xa2:xb2] > 0
        return float(strip.any(0).mean()) > 0.30

    mr = [[not v_has_line(xs[c + 1], ys[r], ys[r + 1], r < header_rows) for c in range(nc)]
          for r in range(nr)]
    md = [[not h_has_line(ys[r + 1], xs[c], xs[c + 1], r < header_rows) for c in range(nc)]
          for r in range(nr - 1)]
    return mr, md


def _rect_regions(nr, nc, mr, md):
    """并查集求合并连通块，保留矩形块。返回 {(r0,c0,r1,c1): [(r,c),...]}。"""
    parent = [[(r, c) for c in range(nc)] for r in range(nr)]
    def find(a):
        while parent[a[0]][a[1]] != a:
            parent[a[0]][a[1]] = parent[parent[a[0]][a[1]][0]][parent[a[0]][a[1]][1]]
            a = parent[a[0]][a[1]]
        return a
    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb: parent[rb[0]][rb[1]] = ra
    for r in range(nr):
        for c in range(nc):
            if c + 1 < nc and mr[r][c]: union((r, c), (r, c + 1))
            if r + 1 < nr and md[r][c]: union((r, c), (r + 1, c))
    raw = {}
    for r in range(nr):
        for c in range(nc):
            raw.setdefault(find((r, c)), []).append((r, c))
    rects = {}
    for cells in raw.values():
        r0 = min(r for r, c in cells); r1 = max(r for r, c in cells)
        c0 = min(c for r, c in cells); c1 = max(c for r, c in cells)
        if (r1 - r0 + 1) * (c1 - c0 + 1) == len(cells):
            rects[(r0, c0, r1, c1)] = cells
        else:
            for rc in cells:
                rects[(rc[0], rc[1], rc[0], rc[1])] = [rc]
    return rects, find


def build_image_table(
    src_rgb: np.ndarray,
    hires_rgb: np.ndarray,
    grid_box_hi: Tuple[int, int, int, int],
    ocr_results: List[Tuple],
    header_rows: int = 0,
    scale_pt: float = 1.0,
    col_ratio: float = 0.45,
    enable_header_split: bool = True,
    fixed_grid_hi: Optional[Tuple[List[int], List[int]]] = None,
) -> GridTable:
    """完整构建一张图片表格。

    src_rgb: 源图像素（OCR 坐标、底纹采样都在此坐标系）
    hires_rgb: 高清渲染图（网格/线段检测在此坐标系，线更清晰）
    grid_box_hi: 表格区域在高清图的 (x0,y0,x1,y1)
    ocr_results: 源图整图 OCR [(box,text,score),...]
    header_rows: 表头行数（前 N 行用表头判据）
    scale_pt: 源图像素 -> pt
    """
    x0, y0, x1, y1 = grid_box_hi
    if fixed_grid_hi is not None:
        xsH, ysH = list(fixed_grid_hi[0]), list(fixed_grid_hi[1])
        rgb0 = cv2.cvtColor(hires_rgb, cv2.COLOR_BGR2RGB).astype(np.int16)
        g0 = rgb0[:, :, 1]
        mask = (((rgb0.max(2) - rgb0.min(2)) <= 16) & (g0 >= 180) & (g0 <= 235)).astype(np.uint8)
    else:
        xsH, ysH, mask = _detect_grid_lines(hires_rgb, x0, y0, x1, y1, col_ratio=col_ratio)
    if len(xsH) < 3 or len(ysH) < 2:
        return GridTable(xs=[], ys=[])
    # 表头区补横线：米色底上的深色横线，普通灰线检测会漏。
    # 在第一个数据行之前的区域，用暗像素行投影找分隔线并插入 ys。
    if enable_header_split and fixed_grid_hi is None and header_rows >= 1 and len(ysH) >= 2:
        rgb_hi = cv2.cvtColor(hires_rgb, cv2.COLOR_BGR2RGB).astype(np.int16)
        lum = rgb_hi.mean(2)
        if len(ysH) == 2:
            # 只检测到上下两条边：用暗像素投影在整个 box 重新找所有横线
            band = lum[y0:y1, x0:x1]
            rowdark = (band < 222).mean(1)
            cand = [y0 + i for i, c in enumerate(rowdark) if c > 0.4]
            ysH = _clus(cand, max(5, (y1 - y0) // 40))
            header_rows = 1
        else:
            top, first_data_bottom = ysH[0], ysH[1]
            band = lum[top:first_data_bottom, x0:x1]
            rowdark = (band < 222).mean(1)
            cand = [top + i for i, c in enumerate(rowdark) if c > 0.5]
            gaps = _clus(cand, max(4, (first_data_bottom - top) // 12))
            extra = [v for v in gaps if top + 6 < v < first_data_bottom - 6 and all(abs(v - e) > 8 for e in ysH)]
            for v in sorted(extra, reverse=True):
                ysH.insert(1, v)
            header_rows += len(extra)
    if len(ysH) < 3:
        return GridTable(xs=[], ys=[])
    H, W = src_rgb.shape[:2]
    HIH, HIW = hires_rgb.shape[:2]
    rx, ry = W / HIW, H / HIH
    xsS = [int(round(x * rx)) for x in xsH]
    ysS = [int(round(y * ry)) for y in ysH]
    nr, nc = len(ysH) - 1, len(xsH) - 1

    mr, md = _merge_flags(hires_rgb, mask, xsH, ysH, header_rows)
    rects, find = _rect_regions(nr, nc, mr, md)

    def locate(v, b):
        for i in range(len(b) - 1):
            if b[i] <= v < b[i + 1]: return i
        return None
    # 文字按中心落入格子，归入其所在合并块
    cell_of = {}
    for (r0, c0, r1, c1), cells in rects.items():
        for r, c in cells: cell_of[(r, c)] = (r0, c0, r1, c1)
    region_text: Dict[Tuple, List] = {}
    for box, text, score in ocr_results:
        t = str(text).strip()
        if not t or float(score) < 0.45: continue
        bx = [p[0] for p in box]; by = [p[1] for p in box]
        cx, cy = (min(bx) + max(bx)) / 2, (min(by) + max(by)) / 2
        r, c = locate(cy, ysS), locate(cx, xsS)
        if r is None or c is None: continue
        key = cell_of.get((r, c), (r, c, r, c))
        region_text.setdefault(key, []).append((min(by), min(bx), t, float(score), max(by) - min(by)))

    def cell_bg(r0, c0, r1, c1):
        xa, xb = xsS[c0] + 2, xsS[c1 + 1] - 2
        ya, yb = ysS[r0] + 2, ysS[r1 + 1] - 2
        if xb <= xa or yb <= ya: return (255, 255, 255)
        patch = src_rgb[ya:yb, xa:xb].reshape(-1, 3).astype(float)
        lum = patch.mean(1)
        bright = patch[lum > np.percentile(lum, 60)]
        return tuple(int(v) for v in np.median(bright, axis=0)) if len(bright) else (255, 255, 255)

    table = GridTable(xs=xsS, ys=ysS, img_w=W, img_h=H, scale=scale_pt)
    table.cells = [[Cell(r, c) for c in range(nc)] for r in range(nr)]
    for key, cells in rects.items():
        r0, c0, r1, c1 = key
        items = sorted(region_text.get(key, []))
        text = "\n".join(it[2] for it in items)
        heights = [it[4] for it in items]
        hmed = float(np.median(heights)) if heights else (ysS[r1 + 1] - ysS[r0]) / max(1, r1 - r0 + 1)
        size = max(6.5, min(15.0, hmed * scale_pt * 0.95))
        table.cells[r0][c0].text = text
        table.cells[r0][c0].bg = cell_bg(r0, c0, r1, c1)
        table.cells[r0][c0].size_pt = size
        table.cells[r0][c0].colspan = c1 - c0 + 1
        table.cells[r0][c0].rowspan = r1 - r0 + 1
        table.merges.append((r0, c0, r1, c1, text))
    return table


def detect_grid(rgb, min_cols=3, min_rows=3, edge_pad=0.03):
    """兼容旧接口：直接在源图上检测规则网格（不推断合并）。"""
    xs, ys, _ = _detect_grid_lines(cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR) if rgb.ndim == 3 else rgb,
                                    0, 0, rgb.shape[1], rgb.shape[0])
    if xs and len(xs) - 1 >= min_cols and len(ys) - 1 >= min_rows:
        return xs, ys
    return None


def build_table(full_rgb, grid, sub_xy, ocr_results, scale):
    """兼容旧接口：简单网格 + 文字分配（无合并）。"""
    xs_rel, ys_rel = grid
    ox, oy = sub_xy
    xs = [x + ox for x in xs_rel]; ys = [y + oy for y in ys_rel]
    H, W = full_rgb.shape[:2]
    nr, nc = len(ys) - 1, len(xs) - 1
    table = GridTable(xs=xs, ys=ys, img_w=W, img_h=H, scale=scale)
    table.cells = [[Cell(r, c) for c in range(nc)] for r in range(nr)]
    def locate(v, b):
        for i in range(len(b) - 1):
            if b[i] <= v < b[i + 1]: return i
        return None
    for box, text, score in ocr_results:
        t = str(text).strip()
        if not t or float(score) < 0.45: continue
        bx = [p[0] for p in box]; by = [p[1] for p in box]
        r = locate((min(by) + max(by)) / 2, ys)
        c = locate((min(bx) + max(bx)) / 2, xs)
        if r is None or c is None: continue
        prev = table.cells[r][c].text
        table.cells[r][c].text = (prev + "\n" + t) if prev else t
    return table


__all__ = ["detect_grid", "build_table", "build_image_table", "GridTable", "Cell"]
