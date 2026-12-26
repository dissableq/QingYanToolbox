# -*- coding: utf-8 -*-
"""OCR mixed-layout page reconstruction into headings, paragraphs, and tables."""
from __future__ import annotations

import re
from typing import Any, Dict, List, Tuple

from engine.ocr_modules.preprocess import _is_cjk, _median, smart_join_segments
from engine.ocr_modules.table_cv import _group_ocr_rows, detect_bordered_tables, fill_bordered_table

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
