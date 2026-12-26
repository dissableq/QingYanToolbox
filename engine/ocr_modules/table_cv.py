# -*- coding: utf-8 -*-
"""Bordered and borderless OCR table detection, cell filling, and cross-page merging."""
from __future__ import annotations

import re
from collections import deque
from typing import Any, Dict, List, Optional, Tuple

from engine.ocr_modules.preprocess import _box_bounds, _median, smart_join_segments


def _cluster_line_positions(indices: List[int], tol: int) -> List[int]:
    if not indices:
        return []
    groups: List[List[int]] = [[indices[0]]]
    for idx in indices[1:]:
        if idx - groups[-1][-1] <= max(1, tol):
            groups[-1].append(idx)
        else:
            groups.append([idx])
    return [round(sum(g) / len(g)) for g in groups]


def _detect_merged_spans(
    h_mask,
    v_mask,
    vxs: List[int],
    hys: List[int],
) -> List[Tuple[int, int, int, int]]:
    """检查内部网格墙是否存在，用连通域识别横向/纵向合并单元格。"""
    import numpy as np

    nrows = len(hys) - 1
    ncols = len(vxs) - 1
    if nrows <= 0 or ncols <= 0:
        return []

    img_h, img_w = h_mask.shape[:2]
    adj: Dict[Tuple[int, int], List[Tuple[int, int]]] = {
        (r, c): [] for r in range(nrows) for c in range(ncols)
    }

    for r in range(nrows):
        y0, y1 = hys[r], hys[r + 1]
        pad_y = max(2, int((y1 - y0) * 0.16))
        sy0 = min(y1 - 1, max(0, y0 + pad_y))
        sy1 = max(sy0 + 1, min(img_h, y1 - pad_y))
        if sy1 <= sy0 + 2:
            continue
        for c in range(1, ncols):
            vx = vxs[c]
            sx0 = max(0, vx - 4)
            sx1 = min(img_w, vx + 5)
            strip = v_mask[sy0:sy1, sx0:sx1]
            wall_ratio = float(np.mean(np.any(strip > 0, axis=1)))
            if wall_ratio < 0.35:
                adj[(r, c - 1)].append((r, c))
                adj[(r, c)].append((r, c - 1))

    for r in range(1, nrows):
        hy = hys[r]
        sy0 = max(0, hy - 4)
        sy1 = min(img_h, hy + 5)
        for c in range(ncols):
            x0, x1 = vxs[c], vxs[c + 1]
            pad_x = max(2, int((x1 - x0) * 0.16))
            sx0 = min(x1 - 1, max(0, x0 + pad_x))
            sx1 = max(sx0 + 1, min(img_w, x1 - pad_x))
            if sx1 <= sx0 + 2:
                continue
            strip = h_mask[sy0:sy1, sx0:sx1]
            wall_ratio = float(np.mean(np.any(strip > 0, axis=0)))
            if wall_ratio < 0.35:
                adj[(r - 1, c)].append((r, c))
                adj[(r, c)].append((r - 1, c))

    visited = set()
    merges: List[Tuple[int, int, int, int]] = []
    for r in range(nrows):
        for c in range(ncols):
            if (r, c) in visited:
                continue
            comp = []
            q = deque([(r, c)])
            visited.add((r, c))
            while q:
                cur = q.popleft()
                comp.append(cur)
                for nxt in adj[cur]:
                    if nxt not in visited:
                        visited.add(nxt)
                        q.append(nxt)
            if len(comp) > 1:
                rs = [p[0] for p in comp]
                cs = [p[1] for p in comp]
                r0, r1 = min(rs), max(rs)
                c0, c1 = min(cs), max(cs)
                if (r1 - r0 + 1) * (c1 - c0 + 1) == len(comp):
                    merges.append((r0, c0, r1, c1))
    merges.sort()
    return merges


def detect_bordered_tables(rgb_arr) -> List[Dict[str, Any]]:
    """通过 OpenCV 形态学横竖线检测扫描页中的有框线表格及合并单元格结构。"""
    try:
        import cv2
        import numpy as np
    except Exception:
        return []

    if rgb_arr is None or rgb_arr.ndim != 3:
        return []
    img_h, img_w = rgb_arr.shape[:2]
    if img_h < 60 or img_w < 80:
        return []

    gray = cv2.cvtColor(rgb_arr, cv2.COLOR_RGB2GRAY)
    bw = cv2.adaptiveThreshold(
        gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 19, 7,
    )

    hk_len = max(36, min(80, int(img_w * 0.045)))
    vk_len = max(32, min(70, int(img_h * 0.035)))
    h_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (hk_len, 1))
    v_kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (1, vk_len))

    h_mask = cv2.morphologyEx(bw, cv2.MORPH_OPEN, h_kernel, iterations=1)
    h_mask = cv2.dilate(h_mask, np.ones((1, 5), np.uint8), iterations=1)

    v_mask = cv2.morphologyEx(bw, cv2.MORPH_OPEN, v_kernel, iterations=1)
    v_mask = cv2.dilate(v_mask, np.ones((5, 1), np.uint8), iterations=1)

    joints = cv2.bitwise_and(
        cv2.dilate(h_mask, np.ones((5, 5), np.uint8)),
        cv2.dilate(v_mask, np.ones((5, 5), np.uint8)),
    )
    table_mask = cv2.dilate(cv2.bitwise_or(h_mask, v_mask), np.ones((5, 5), np.uint8))
    contours, _ = cv2.findContours(table_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    tables: List[Dict[str, Any]] = []
    min_tw = max(70, int(img_w * 0.14))
    min_th = max(36, int(img_h * 0.035))

    for cnt in contours:
        tx, ty, tw, th = cv2.boundingRect(cnt)
        if tw < min_tw or th < min_th:
            continue
        roi_joints = joints[ty:ty + th, tx:tx + tw]
        n_labels, _ = cv2.connectedComponents(roi_joints)
        if (n_labels - 1) < 6:
            continue

        h_roi = h_mask[ty:ty + th, tx:tx + tw]
        v_roi = v_mask[ty:ty + th, tx:tx + tw]

        n_vcomp, v_labels, v_stats, _ = cv2.connectedComponentsWithStats(v_roi)
        v_roi_clean = np.zeros_like(v_roi)
        for cid in range(1, n_vcomp):
            vx0 = int(v_stats[cid, cv2.CC_STAT_LEFT])
            vy0 = int(v_stats[cid, cv2.CC_STAT_TOP])
            vw = int(v_stats[cid, cv2.CC_STAT_WIDTH])
            vh = int(v_stats[cid, cv2.CC_STAT_HEIGHT])
            if vh < max(24, int(th * 0.08)):
                continue
            j_sub = roi_joints[max(0, vy0 - 3):min(th, vy0 + vh + 3), max(0, vx0 - 3):min(tw, vx0 + vw + 3)]
            n_j, _ = cv2.connectedComponents(j_sub)
            if (n_j - 1) >= 2:
                v_roi_clean[v_labels == cid] = 255

        row_counts = np.count_nonzero(h_roi, axis=1)
        col_counts = np.count_nonzero(v_roi_clean, axis=0)

        hy_indices = [int(i) + ty for i in np.where(row_counts >= max(16, int(tw * 0.14)))[0]]
        vx_indices = [int(i) + tx for i in np.where(col_counts >= max(24, int(th * 0.15)))[0]]

        hys = _cluster_line_positions(hy_indices, tol=max(6, int(th * 0.012)))
        vxs = _cluster_line_positions(vx_indices, tol=max(6, int(tw * 0.012)))

        if len(vxs) < 3 or len(hys) < 3:
            continue

        v_mask_use = v_mask.copy()
        v_mask_use[ty:ty + th, tx:tx + tw] = v_roi_clean
        merges = _detect_merged_spans(h_mask, v_mask_use, vxs, hys)
        tables.append({
            'bbox': (vxs[0], hys[0], vxs[-1], hys[-1]),
            'vxs': vxs,
            'hys': hys,
            'merges': merges,
        })

    tables.sort(key=lambda t: t['bbox'][1])
    return tables


def _locate_band(val: float, edges: List[int]) -> int:
    n = len(edges) - 1
    if n <= 0:
        return 0
    for i in range(n):
        if val < edges[i + 1]:
            return i
    return n - 1


def fill_bordered_table(
    table: Dict[str, Any],
    ocr_boxes: List[Tuple[List[Tuple[float, float]], str, float]],
) -> Tuple[List[List[str]], List[Tuple[int, int, int, int]], set[int], List[float]]:
    """把落在有线表格坐标范围内的 OCR 识别框精确填入网格与合并单元格。"""
    vxs = table['vxs']
    hys = table['hys']
    merges = list(table.get('merges') or [])
    nrows = len(hys) - 1
    ncols = len(vxs) - 1
    x0_b, y0_b, x1_b, y1_b = table['bbox']

    anchor_map: Dict[Tuple[int, int], Tuple[int, int]] = {}
    for r0, c0, r1, c1 in merges:
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                anchor_map[(r, c)] = (r0, c0)

    buckets: Dict[Tuple[int, int], List[Tuple[float, float, float, float, str]]] = {}
    consumed: set[int] = set()
    tol = 6.0

    for idx, (pts, text, _score) in enumerate(ocr_boxes):
        if not text or not str(text).strip():
            continue
        bx0, by0, bx1, by1 = _box_bounds(pts)
        cx = 0.5 * (bx0 + bx1)
        cy = 0.5 * (by0 + by1)
        if not (x0_b - tol <= cx <= x1_b + tol and y0_b - tol <= cy <= y1_b + tol):
            continue
        r = _locate_band(cy, hys)
        c = _locate_band(cx, vxs)
        anchor = anchor_map.get((r, c), (r, c))
        buckets.setdefault(anchor, []).append((by0, bx0, bx1, by1, str(text).strip()))
        consumed.add(idx)

    grid = [['' for _ in range(ncols)] for _ in range(nrows)]
    for (r, c), items in buckets.items():
        if not (0 <= r < nrows and 0 <= c < ncols):
            continue
        hs = [by1 - by0 for by0, _bx0, _bx1, by1, _t in items]
        med_h = max(10.0, _median(hs, 16.0))
        items_sorted = sorted(items, key=lambda it: (0.5 * (it[0] + it[3]), it[1]))
        lines: List[List[Tuple[float, float, float, float, str]]] = []
        for it in items_sorted:
            cy = 0.5 * (it[0] + it[3])
            if not lines:
                lines.append([it])
            else:
                prev_cy = _median([0.5 * (x[0] + x[3]) for x in lines[-1]], cy)
                if abs(cy - prev_cy) <= med_h * 0.55:
                    lines[-1].append(it)
                else:
                    lines.append([it])
        joined_lines = [
            smart_join_segments([(x[1], x[2], x[4]) for x in ln], med_h)
            for ln in lines
        ]
        grid[r][c] = '\n'.join(ln for ln in joined_lines if ln).strip()

    col_widths = [float(max(12, vxs[i + 1] - vxs[i])) for i in range(ncols)]
    return grid, merges, consumed, col_widths


def _group_ocr_rows(
    ocr_boxes: List[Tuple[List[Tuple[float, float]], str, float]],
) -> Tuple[List[List[Tuple[float, float, float, float, float, float, str]]], float]:
    norm_boxes = []
    heights = []
    for pts, text, _score in ocr_boxes:
        t = str(text or '').strip()
        if not t:
            continue
        x0, y0, x1, y1 = _box_bounds(pts)
        h = max(4.0, y1 - y0)
        heights.append(h)
        norm_boxes.append((x0, y0, x1, y1, 0.5 * (x0 + x1), 0.5 * (y0 + y1), t))
    if not norm_boxes:
        return [], 16.0
    med_h = max(10.0, _median(heights, 16.0))
    norm_boxes.sort(key=lambda b: (b[5], b[0]))
    rows: List[List[Tuple[float, float, float, float, float, float, str]]] = []
    for box in norm_boxes:
        if not rows:
            rows.append([box])
            continue
        prev_cy = _median([b[5] for b in rows[-1]], box[5])
        prev_h = _median([b[3] - b[1] for b in rows[-1]], med_h)
        cur_h = box[3] - box[1]
        tol = max(med_h * 0.52, min(prev_h, cur_h) * 0.62)
        if abs(box[5] - prev_cy) <= tol:
            rows[-1].append(box)
        else:
            rows.append([box])
    for r in rows:
        r.sort(key=lambda b: b[0])
    return rows, med_h


def extract_borderless_table(
    ocr_boxes: List[Tuple[List[Tuple[float, float]], str, float]],
    page_w: int,
    page_h: int,
) -> Optional[Dict[str, Any]]:
    """对无边框或三线表基于 1D 水平投影空隙聚类分列，还原多列表格。"""
    rows, med_h = _group_ocr_rows(ocr_boxes)
    if not rows:
        return None

    w_lim = max(100, int(page_w or 1000))
    multi_rows = [r for r in rows if len(r) >= 2]
    col_intervals: List[Tuple[float, float]] = []

    if len(multi_rows) >= 2:
        occ = [0] * w_lim
        for r in multi_rows:
            for x0, _y0, x1, _y1, _cx, _cy, _t in r:
                inset = min(4.0, max(1.0, (x1 - x0) * 0.08))
                a = max(0, min(w_lim - 1, int(round(x0 + inset))))
                b = max(a + 1, min(w_lim, int(round(x1 - inset))))
                for x in range(a, b):
                    occ[x] += 1
        thresh = max(0, int(len(multi_rows) * 0.12))
        in_col = False
        start_x = 0
        raw_spans: List[Tuple[int, int]] = []
        for x, cnt in enumerate(occ):
            active = cnt > thresh
            if active and not in_col:
                start_x = x
                in_col = True
            elif not active and in_col:
                raw_spans.append((start_x, x))
                in_col = False
        if in_col:
            raw_spans.append((start_x, w_lim))

        min_gap = max(5.0, med_h * 0.42)
        for sp in raw_spans:
            if not col_intervals:
                col_intervals.append((float(sp[0]), float(sp[1])))
            elif sp[0] - col_intervals[-1][1] < min_gap:
                col_intervals[-1] = (col_intervals[-1][0], float(sp[1]))
            else:
                col_intervals.append((float(sp[0]), float(sp[1])))

    if len(col_intervals) < 2 and multi_rows:
        all_boxes = sorted((b for r in multi_rows for b in r), key=lambda b: b[0])
        col_gap = max(med_h * 1.1, w_lim * 0.028)
        clusters: List[List[Tuple[float, float]]] = []
        for b in all_boxes:
            if not clusters or (b[0] - clusters[-1][-1][0]) > col_gap:
                clusters.append([(b[0], b[2])])
            else:
                clusters[-1].append((b[0], b[2]))
        if len(clusters) >= 2:
            col_intervals = [(min(p[0] for p in cl), max(p[1] for p in cl)) for cl in clusters]

    if not col_intervals:
        grid = [[smart_join_segments([(b[0], b[2], b[6]) for b in r], med_h)] for r in rows]
        return {
            'rows': grid,
            'merges': [],
            'col_widths': [float(max(120, w_lim * 0.5))],
            'is_tabular': False,
        }

    ncols = len(col_intervals)
    col_centers = [0.5 * (a + b) for a, b in col_intervals]
    grid_cells: List[List[List[Tuple[float, float, str]]]] = [
        [[] for _ in range(ncols)] for _ in range(len(rows))
    ]
    for r_idx, r in enumerate(rows):
        if len(r) == 1 and (r[0][2] - r[0][0]) > w_lim * 0.45 and ncols >= 2:
            grid_cells[r_idx][0].append((r[0][0], r[0][2], r[0][6]))
            continue
        for b in r:
            bx0, _by0, bx1, _by1, cx, _cy, txt = b
            best_c = 0
            best_ov = -1.0
            for c_idx, (ca, cb) in enumerate(col_intervals):
                ov = min(bx1, cb) - max(bx0, ca)
                if ov > best_ov:
                    best_ov = ov
                    best_c = c_idx
            if best_ov <= 0.0:
                best_c = min(range(ncols), key=lambda ci: abs(cx - col_centers[ci]))
            grid_cells[r_idx][best_c].append((bx0, bx1, txt))

    raw_grid = [
        [smart_join_segments(cell, med_h) for cell in row]
        for row in grid_cells
    ]
    keep_cols = [c for c in range(ncols) if any(raw_grid[r][c] for r in range(len(raw_grid)))]
    if not keep_cols:
        return None
    final_grid = [[row[c] for c in keep_cols] for row in raw_grid]
    final_grid = [row for row in final_grid if any(cell.strip() for cell in row)]
    col_widths = [max(24.0, col_intervals[c][1] - col_intervals[c][0]) for c in keep_cols]
    is_tab = len(keep_cols) >= 2 and sum(
        1 for row in final_grid if sum(1 for c in row if c.strip()) >= 2
    ) >= 2
    return {
        'rows': final_grid,
        'merges': [],
        'col_widths': col_widths,
        'is_tabular': is_tab,
    }


def _norm_header(row: List[str]) -> Tuple[str, ...]:
    return tuple(re.sub(r'\s+', '', str(c or '')).strip() for c in row)


def merge_table_pages(page_tables: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """将跨页且列数/表头一致的连续表格合并到单一工作表，并自动去重重复表头。"""
    if len(page_tables) <= 1:
        return list(page_tables)

    merged_out: List[Dict[str, Any]] = []
    for cur in page_tables:
        rows = [list(r) for r in (cur.get('rows') or [])]
        merges = list(cur.get('merges') or [])
        col_widths = list(cur.get('col_widths') or [])
        if not rows:
            continue
        ncols = len(rows[0])

        if not merged_out:
            merged_out.append({
                'sheet': cur.get('sheet') or '第1页',
                'rows': rows,
                'merges': merges,
                'col_widths': col_widths,
            })
            continue

        prev = merged_out[-1]
        prev_rows = prev['rows']
        prev_ncols = len(prev_rows[0]) if prev_rows else 0
        if ncols >= 2 and ncols == prev_ncols:
            base_hdr = _norm_header(prev_rows[0])
            cur_hdr = _norm_header(rows[0])
            same_hdr = bool(any(base_hdr) and base_hdr == cur_hdr)
            row_offset = len(prev_rows)
            if same_hdr and len(rows) >= 2:
                prev_rows.extend(rows[1:])
                for r0, c0, r1, c1 in merges:
                    if r0 >= 1:
                        prev['merges'].append((r0 - 1 + row_offset, c0, r1 - 1 + row_offset, c1))
            else:
                prev_rows.extend(rows)
                for r0, c0, r1, c1 in merges:
                    prev['merges'].append((r0 + row_offset, c0, r1 + row_offset, c1))
            if prev['sheet'].startswith('第') and '汇总' not in prev['sheet']:
                prev['sheet'] = '跨页合并表'
            if len(col_widths) == ncols:
                prev['col_widths'] = [
                    max(float(a), float(b))
                    for a, b in zip(prev.get('col_widths') or col_widths, col_widths)
                ]
            continue

        merged_out.append({
            'sheet': cur.get('sheet') or f'表{len(merged_out) + 1}',
            'rows': rows,
            'merges': merges,
            'col_widths': col_widths,
        })
    return merged_out
