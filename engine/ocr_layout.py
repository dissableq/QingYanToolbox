# -*- coding: utf-8 -*-
"""Offline scan preprocessing, table/layout reconstruction & optional AI vision OCR extractor."""
from __future__ import annotations

import base64
import io
import json
import math
import re
from collections import deque
from typing import Any, Callable, Dict, List, Optional, Tuple


def _is_cjk(ch: str) -> bool:
    if not ch:
        return False
    code = ord(ch)
    if (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0xF900 <= code <= 0xFAFF
        or 0x3000 <= code <= 0x303F
        or 0xFF00 <= code <= 0xFFEF
    ):
        return True
    return ch in '，。！？；：（）【】《》“”’‘、·—…'


def smart_join_segments(segs: List[Tuple[float, float, str]], avg_h: float = 18.0) -> str:
    """按水平间隙智能拼接同行的 OCR 片段，中文之间不乱插空格，英文数字保留空格。"""
    clean = [(float(x0), float(x1), str(t).strip()) for x0, x1, t in segs if str(t).strip()]
    if not clean:
        return ''
    clean.sort(key=lambda item: item[0])
    out = [clean[0][2]]
    prev_x1 = clean[0][1]
    for x0, x1, text in clean[1:]:
        gap = x0 - prev_x1
        prev_txt = out[-1]
        prev_ch = prev_txt[-1] if prev_txt else ''
        cur_ch = text[0] if text else ''
        if gap > max(10.0, avg_h * 1.15):
            out.append('  ')
        elif _is_cjk(prev_ch) and _is_cjk(cur_ch):
            if gap > max(12.0, avg_h * 0.9):
                out.append(' ')
        elif gap < 1.5 and (_is_cjk(prev_ch) or _is_cjk(cur_ch)):
            pass
        else:
            out.append(' ')
        out.append(text)
        prev_x1 = max(prev_x1, x1)
    return ''.join(out).strip()


def _box_bounds(pts) -> Tuple[float, float, float, float]:
    xs = [float(p[0]) for p in pts]
    ys = [float(p[1]) for p in pts]
    return min(xs), min(ys), max(xs), max(ys)


def _median(vals: List[float], default: float = 0.0) -> float:
    if not vals:
        return default
    s = sorted(vals)
    mid = len(s) // 2
    if len(s) % 2 == 1:
        return float(s[mid])
    return 0.5 * (float(s[mid - 1]) + float(s[mid]))


def _weighted_median(items: List[Tuple[float, float]]) -> float:
    if not items:
        return 0.0
    s = sorted(items, key=lambda kv: kv[0])
    total = sum(max(0.0, w) for _v, w in s)
    if total <= 0:
        return _median([v for v, _w in s])
    acc = 0.0
    half = total * 0.5
    for v, w in s:
        acc += max(0.0, w)
        if acc >= half:
            return float(v)
    return float(s[-1][0])


# ------------------------------------------------------------ 图像纠偏与去灰底增强
def preprocess_scan_image(
    pil_img,
    enhance: bool = True,
    deskew: bool = True,
) -> Tuple[Any, Dict[str, Any]]:
    """对扫描件或手机拍照图片做轻微自动纠偏（±12°）与温和去灰底增强（不做破坏性二值化）。"""
    from PIL import Image, ImageOps

    if pil_img is None:
        return pil_img, {'angle': 0.0, 'enhanced': False}
    try:
        rgb_img = ImageOps.exif_transpose(pil_img)
    except Exception:
        rgb_img = pil_img
    if rgb_img.mode != 'RGB':
        rgb_img = rgb_img.convert('RGB')

    meta: Dict[str, Any] = {'angle': 0.0, 'enhanced': False}
    if not enhance and not deskew:
        return rgb_img, meta

    try:
        import cv2
        import numpy as np
    except Exception:
        return rgb_img, meta

    arr = np.asarray(rgb_img)
    if arr.ndim != 3 or min(arr.shape[0], arr.shape[1]) < 40:
        return rgb_img, meta

    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    dyn_range = float(np.percentile(gray, 98) - np.percentile(gray, 2))
    if dyn_range < 10.0:
        return rgb_img, meta

    h, w = gray.shape

    if deskew:
        try:
            _, inv = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
            k_len = max(15, min(35, int(w * 0.025)))
            horiz = cv2.dilate(inv, np.ones((1, k_len), np.uint8), iterations=1)
            edges = cv2.Canny(horiz, 50, 150, apertureSize=3)
            min_len = max(36, int(w * 0.08))
            lines = cv2.HoughLinesP(edges, 1, np.pi / 360.0, threshold=70,
                                    minLineLength=min_len, maxLineGap=10)
            angles: List[Tuple[float, float]] = []
            if lines is not None and len(lines) > 0:
                for seg in np.reshape(lines, (-1, 4)):
                    x1, y1, x2, y2 = [float(v) for v in seg]
                    if x2 < x1:
                        x1, y1, x2, y2 = x2, y2, x1, y1
                    dx = x2 - x1
                    dy = y2 - y1
                    length = math.hypot(dx, dy)
                    if dx <= 1.0 or length < min_len:
                        continue
                    deg = math.degrees(math.atan2(dy, dx))
                    if abs(deg) <= 12.0:
                        angles.append((deg, length))
            if len(angles) >= 2:
                med_angle = _weighted_median(angles)
                if 0.45 <= abs(med_angle) <= 12.0:
                    center = (w / 2.0, h / 2.0)
                    rot_mat = cv2.getRotationMatrix2D(center, med_angle, 1.0)
                    arr = cv2.warpAffine(
                        arr, rot_mat, (w, h),
                        flags=cv2.INTER_CUBIC,
                        borderMode=cv2.BORDER_CONSTANT,
                        borderValue=(255, 255, 255),
                    )
                    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
                    meta['angle'] = round(med_angle, 2)
        except Exception:
            pass

    if enhance:
        try:
            lab = cv2.cvtColor(arr, cv2.COLOR_RGB2LAB)
            l_chan, a_chan, b_chan = cv2.split(lab)
            small_w = max(16, w // 4)
            small_h = max(16, h // 4)
            l_small = cv2.resize(l_chan, (small_w, small_h), interpolation=cv2.INTER_AREA)
            bg_small = cv2.morphologyEx(
                l_small, cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (15, 15)),
            )
            bg_small = cv2.GaussianBlur(bg_small, (11, 11), 0)
            bg_full = cv2.resize(bg_small, (w, h), interpolation=cv2.INTER_LINEAR)

            p95_bg = float(np.percentile(bg_full, 95))
            p10_bg = float(np.percentile(bg_full, 10))
            med_bg = float(np.median(bg_full))
            changed = False

            if (p95_bg - p10_bg > 22.0) or (med_bg < 236.0):
                norm_l = np.clip(
                    l_chan.astype(np.float32) * (248.0 / np.maximum(bg_full.astype(np.float32), 48.0)),
                    0.0, 255.0,
                ).astype(np.uint8)
                l_chan = norm_l
                changed = True

            if float(np.std(l_chan)) < 40.0 and float(np.percentile(l_chan, 95) - np.percentile(l_chan, 5)) > 15.0:
                clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
                l_chan = clahe.apply(l_chan)
                changed = True

            if changed:
                merged = cv2.merge([l_chan, a_chan, b_chan])
                arr = cv2.cvtColor(merged, cv2.COLOR_LAB2RGB)
                meta['enhanced'] = True
        except Exception:
            pass

    return Image.fromarray(arr), meta


# ------------------------------------------------------------ 有框线表格识别与合并格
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

    # 检查垂直分割墙 (r, c-1) <-> (r, c)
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

    # 检查水平分割墙 (r-1, c) <-> (r, c)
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

        # 只保留至少跨越两条横线交点的真实垂直网格线，过滤单元格内汉字竖笔误检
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


# ------------------------------------------------------------ 无线 / 三线表重构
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

        # 合并过窄空隙（防止同列两词之间的普通空格误拆为两列）
        min_gap = max(5.0, med_h * 0.42)
        for sp in raw_spans:
            if not col_intervals:
                col_intervals.append((float(sp[0]), float(sp[1])))
            elif sp[0] - col_intervals[-1][1] < min_gap:
                col_intervals[-1] = (col_intervals[-1][0], float(sp[1]))
            else:
                col_intervals.append((float(sp[0]), float(sp[1])))

    if len(col_intervals) < 2 and multi_rows:
        # 按框左边界 x0 聚类回退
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
        # 单列文本回退
        grid = [[smart_join_segments([(b[0], b[2], b[6]) for b in r], med_h)] for r in rows]
        return {
            'rows': grid,
            'merges': [],
            'col_widths': [float(max(120, w_lim * 0.5))],
            'is_tabular': False,
        }

    # 如果某行出现相邻同一列多框，按中心距离归入各列并智能拼接
    ncols = len(col_intervals)
    col_centers = [0.5 * (a + b) for a, b in col_intervals]
    grid_cells: List[List[List[Tuple[float, float, str]]]] = [
        [[] for _ in range(ncols)] for _ in range(len(rows))
    ]
    for r_idx, r in enumerate(rows):
        if len(r) == 1 and (r[0][2] - r[0][0]) > w_lim * 0.45 and ncols >= 2:
            # 跨整行标题/落款归到首列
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


# ------------------------------------------------------------ Word 混排版面还原
_SECTION_PREFIX_RE = re.compile(
    r'^(第[一二三四五六七八九十百千0-9]+[章节条款]|[一二三四五六七八九十]+[、.]|'
    r'[（(][一二三四五六七八九十0-9]+[)）]|[0-9]+[、.)）]\s*|[-•·]\s+)',
)


def reconstruct_page_blocks(
    rgb_arr,
    ocr_boxes: List[Tuple[List[Tuple[float, float]], str, float]],
) -> List[Dict[str, Any]]:
    """将单页扫描图像拆分为按从上到下顺序排列的 Word 块（标题/正文段落/真实有线表格）。"""
    img_h, img_w = rgb_arr.shape[:2]
    tables = detect_bordered_tables(rgb_arr)
    blocks: List[Dict[str, Any]] = []
    consumed_all: set[int] = set()

    for tbl in tables:
        grid, merges, consumed, col_widths = fill_bordered_table(tbl, ocr_boxes)
        non_empty = sum(1 for row in grid for cell in row if cell.strip())
        if non_empty >= 2 and grid:
            consumed_all.update(consumed)
            blocks.append({
                'type': 'table',
                'y0': float(tbl['bbox'][1]),
                'rows': grid,
                'merges': merges,
                'col_widths': col_widths,
            })

    rem_boxes = [box for idx, box in enumerate(ocr_boxes) if idx not in consumed_all]
    rows, med_h = _group_ocr_rows(rem_boxes)
    if rows:
        lines: List[Dict[str, Any]] = []
        for r in rows:
            txt = smart_join_segments([(b[0], b[2], b[6]) for b in r], med_h)
            if not txt:
                continue
            x0 = min(b[0] for b in r)
            x1 = max(b[2] for b in r)
            y0 = min(b[1] for b in r)
            y1 = max(b[3] for b in r)
            lh = _median([b[3] - b[1] for b in r], med_h)
            lines.append({
                'x0': x0, 'x1': x1, 'y0': y0, 'y1': y1, 'h': lh, 'text': txt,
            })

        if lines:
            body_h = max(10.0, _median([ln['h'] for ln in lines], med_h))
            xs0 = sorted(ln['x0'] for ln in lines)
            xs1 = sorted(ln['x1'] for ln in lines)
            left_m = xs0[max(0, int(len(xs0) * 0.15))]
            right_m = xs1[min(len(xs1) - 1, int(len(xs1) * 0.85))]
            span_w = max(80.0, right_m - left_m)

            para_buf: List[Dict[str, Any]] = []

            def _flush_para():
                if not para_buf:
                    return
                first = para_buf[0]
                text_parts = []
                for idx_l, item in enumerate(para_buf):
                    seg = item['text']
                    if idx_l == 0:
                        text_parts.append(seg)
                    else:
                        prev_c = text_parts[-1][-1] if text_parts[-1] else ''
                        cur_c = seg[0] if seg else ''
                        if _is_cjk(prev_c) and _is_cjk(cur_c):
                            text_parts.append(seg)
                        else:
                            text_parts.append(' ' + seg)
                blocks.append({
                    'type': 'paragraph',
                    'y0': first['y0'],
                    'text': ''.join(text_parts).strip(),
                    'centered': False,
                })
                para_buf.clear()

            for ln in lines:
                lh = ln['h']
                txt = ln['text']
                line_w = ln['x1'] - ln['x0']
                line_cx = 0.5 * (ln['x0'] + ln['x1'])
                centered = abs(line_cx - img_w * 0.5) <= max(24.0, img_w * 0.08) and line_w < span_w * 0.84

                level = 0
                if lh >= body_h * 1.48 and len(txt) <= 45:
                    level = 1
                elif (lh >= body_h * 1.22 or centered) and len(txt) <= 42 and not txt.endswith(('。', '；', '.')):
                    level = 2

                if level > 0:
                    _flush_para()
                    blocks.append({
                        'type': 'heading',
                        'level': level,
                        'y0': ln['y0'],
                        'text': txt,
                        'centered': centered,
                    })
                    continue

                if centered and len(txt) <= 50:
                    _flush_para()
                    blocks.append({
                        'type': 'paragraph',
                        'y0': ln['y0'],
                        'text': txt,
                        'centered': True,
                    })
                    continue

                if not para_buf:
                    para_buf.append(ln)
                    continue

                prev = para_buf[-1]
                v_gap = ln['y0'] - prev['y1']
                indented = (ln['x0'] - left_m) > body_h * 1.35
                prev_short_end = (
                    (right_m - prev['x1']) > body_h * 3.5
                    and prev['text'].endswith(('。', '！', '？', '；', '：', '.', '!', '?', ';', ':'))
                )
                list_start = bool(_SECTION_PREFIX_RE.match(txt))

                if v_gap > body_h * 0.85 or indented or prev_short_end or list_start:
                    _flush_para()
                para_buf.append(ln)

            _flush_para()

    blocks.sort(key=lambda b: b.get('y0', 0.0))
    return blocks


# ------------------------------------------------------------ 跨页同表自动合并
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


# ------------------------------------------------------------ 可选 AI 视觉大模型模式
def _extract_json_obj(raw_text: str) -> Optional[dict]:
    txt = str(raw_text or '').strip()
    if not txt:
        return None
    fence = re.search(r'```(?:json)?\s*([\s\S]*?)```', txt, re.I)
    candidates = [fence.group(1).strip()] if fence else []
    candidates.append(txt)
    lbrace = txt.find('{')
    rbrace = txt.rfind('}')
    if lbrace >= 0 and rbrace > lbrace:
        candidates.append(txt[lbrace:rbrace + 1])
    for cand in candidates:
        try:
            obj = json.loads(cand)
            if isinstance(obj, dict):
                return obj
        except Exception:
            continue
    return None


def _parse_markdown_table_lines(lines: List[str]) -> Tuple[List[List[str]], int]:
    rows: List[List[str]] = []
    idx = 0
    while idx < len(lines):
        ln = lines[idx].strip()
        if not ('|' in ln and (ln.startswith('|') or ln.count('|') >= 2)):
            break
        parts = [c.strip() for c in ln.strip('|').split('|')]
        if parts and all(re.fullmatch(r':?-{2,}:?', p or '') for p in parts):
            idx += 1
            continue
        rows.append(parts)
        idx += 1
    max_c = max((len(r) for r in rows), default=0)
    if max_c:
        rows = [r + [''] * (max_c - len(r)) for r in rows]
    return rows, idx


def _parse_markdown_blocks(raw_text: str) -> List[Dict[str, Any]]:
    lines = str(raw_text or '').splitlines()
    blocks: List[Dict[str, Any]] = []
    para: List[str] = []
    i = 0

    def _flush():
        if para:
            blocks.append({'type': 'paragraph', 'text': ' '.join(para).strip(), 'centered': False})
            para.clear()

    while i < len(lines):
        s = lines[i].strip()
        if not s:
            _flush()
            i += 1
            continue
        if s.startswith('```'):
            _flush()
            i += 1
            continue
        if s.startswith('#'):
            _flush()
            hashes = len(s) - len(s.lstrip('#'))
            title = s[hashes:].strip()
            if title:
                blocks.append({'type': 'heading', 'level': min(3, max(1, hashes)), 'text': title, 'centered': False})
            i += 1
            continue
        if '|' in s and (s.startswith('|') or s.count('|') >= 2):
            tbl_rows, consumed = _parse_markdown_table_lines(lines[i:])
            if tbl_rows and len(tbl_rows[0]) >= 2:
                _flush()
                blocks.append({'type': 'table', 'rows': tbl_rows, 'merges': [], 'col_widths': []})
                i += max(1, consumed)
                continue
        para.append(s)
        i += 1
    _flush()
    return blocks


def _image_to_data_uri(pil_img, max_side: int = 1600) -> str:
    from PIL import Image

    im = pil_img if pil_img.mode == 'RGB' else pil_img.convert('RGB')
    w, h = im.size
    longest = max(w, h, 1)
    if longest > max_side:
        scale = max_side / float(longest)
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
        im = im.resize((max(1, round(w * scale)), max(1, round(h * scale))), resample)
    buf = io.BytesIO()
    im.save(buf, format='JPEG', quality=90)
    b64 = base64.b64encode(buf.getvalue()).decode('ascii')
    return f'data:image/jpeg;base64,{b64}'


def ai_vision_extract_page(
    pil_img,
    target: str,
    ai_config: Optional[Dict[str, Any]],
    client_fn: Optional[Callable] = None,
) -> Dict[str, Any]:
    """调用多模态视觉模型（本地 Ollama/LM Studio 或自配 API）识别复杂手写/盖章/多级表格。"""
    cfg = dict(ai_config or {})
    if not (cfg.get('base_url') or '').strip() or not (cfg.get('model') or '').strip():
        raise ValueError('已启用 AI 视觉模式，但尚未在「AI 智能工作台」配置接口地址与视觉模型名称')

    data_uri = _image_to_data_uri(pil_img)
    if target == 'excel':
        sys_prompt = (
            '你是高精度文档表格 OCR 提取助手。请仔细查看图片中的所有表格（含手写数字、印章下方文字及合并单元格），'
            '仅返回合法 JSON，格式：{"tables": [{"title": "表名", "rows": [["列1", "列2"]], "merges": [[r0, c0, r1, c1]]}]}。'
            '每行 cell 数保持一致，空单元格用 ""，合并区域除左上角外其他格留 ""。不要输出解释文字。'
        )
        user_txt = '请把图片中的全部表格及内容准确提取为上述 JSON；若无表格但有清单文字，请整理为规整行列表格。'
    else:
        sys_prompt = (
            '你是高精度文档版面还原 OCR 助手。请查看图片里的标题、自然段与表格（含手写批注和印章附近文字），'
            '仅返回合法 JSON，格式：{"blocks": ['
            '{"type": "heading", "level": 1, "text": "...", "centered": true}, '
            '{"type": "paragraph", "text": "..."}, '
            '{"type": "table", "rows": [["...", "..."]], "merges": [[r0, c0, r1, c1]]}'
            ']}。不要输出多余解释。'
        )
        user_txt = '请按从上到下的阅读顺序提取图片全部内容与表格并输出 JSON。'

    messages = [
        {'role': 'system', 'content': sys_prompt},
        {
            'role': 'user',
            'content': [
                {'type': 'text', 'text': user_txt},
                {'type': 'image_url', 'image_url': {'url': data_uri}},
            ],
        },
    ]
    if client_fn is not None:
        raw = client_fn(cfg, messages)
    else:
        from engine import ai_ops
        raw = ai_ops.chat_completion(cfg, messages, temperature=0.1, timeout=90)

    obj = _extract_json_obj(raw)
    if target == 'excel':
        if obj and isinstance(obj.get('tables'), list):
            tables = []
            for idx, tbl in enumerate(obj['tables'], 1):
                if not isinstance(tbl, dict):
                    continue
                rows = [
                    [str(c if c is not None else '').strip() for c in r]
                    for r in (tbl.get('rows') or [])
                    if isinstance(r, (list, tuple))
                ]
                if not rows:
                    continue
                mc = max((len(r) for r in rows), default=0)
                rows = [r + [''] * (mc - len(r)) for r in rows]
                merges = []
                for m in (tbl.get('merges') or []):
                    if isinstance(m, (list, tuple)) and len(m) == 4:
                        try:
                            r0, c0, r1, c1 = [int(v) for v in m]
                            if 0 <= r0 <= r1 < len(rows) and 0 <= c0 <= c1 < mc and (r1 > r0 or c1 > c0):
                                merges.append((r0, c0, r1, c1))
                        except Exception:
                            continue
                tables.append({
                    'title': str(tbl.get('title') or f'表{idx}').strip(),
                    'rows': rows,
                    'merges': merges,
                })
            if tables:
                return {'tables': tables}
        # Markdown 回退解析
        md_blocks = _parse_markdown_blocks(raw)
        md_tables = [b for b in md_blocks if b['type'] == 'table']
        if md_tables:
            return {
                'tables': [
                    {'title': f'表{i}', 'rows': t['rows'], 'merges': []}
                    for i, t in enumerate(md_tables, 1)
                ],
            }
        text_lines = [ln.strip() for ln in str(raw or '').splitlines() if ln.strip()]
        return {'tables': [{'title': '识别文本', 'rows': [[ln] for ln in text_lines], 'merges': []}]} if text_lines else {'tables': []}

    # target == 'word'
    if obj and isinstance(obj.get('blocks'), list):
        cleaned: List[Dict[str, Any]] = []
        for blk in obj['blocks']:
            if not isinstance(blk, dict):
                continue
            btype = str(blk.get('type') or 'paragraph').lower()
            if btype == 'table':
                rows = [
                    [str(c if c is not None else '').strip() for c in r]
                    for r in (blk.get('rows') or [])
                    if isinstance(r, (list, tuple))
                ]
                if not rows:
                    continue
                mc = max((len(r) for r in rows), default=0)
                rows = [r + [''] * (mc - len(r)) for r in rows]
                merges = []
                for m in (blk.get('merges') or []):
                    if isinstance(m, (list, tuple)) and len(m) == 4:
                        try:
                            r0, c0, r1, c1 = [int(v) for v in m]
                            if 0 <= r0 <= r1 < len(rows) and 0 <= c0 <= c1 < mc and (r1 > r0 or c1 > c0):
                                merges.append((r0, c0, r1, c1))
                        except Exception:
                            continue
                cleaned.append({'type': 'table', 'rows': rows, 'merges': merges, 'col_widths': []})
            elif btype == 'heading':
                txt = str(blk.get('text') or '').strip()
                if txt:
                    cleaned.append({
                        'type': 'heading',
                        'level': max(1, min(3, int(blk.get('level') or 1))),
                        'text': txt,
                        'centered': bool(blk.get('centered', False)),
                    })
            else:
                txt = str(blk.get('text') or '').strip()
                if txt:
                    cleaned.append({
                        'type': 'paragraph',
                        'text': txt,
                        'centered': bool(blk.get('centered', False)),
                    })
        if cleaned:
            return {'blocks': cleaned}
    return {'blocks': _parse_markdown_blocks(raw)}
