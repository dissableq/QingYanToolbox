# -*- coding: utf-8 -*-
"""Excel 两表差异对账与多表按表头智能合并（纯离线，零网络）。"""
from __future__ import annotations

import os
from typing import List, Optional

from engine.core import FileResult
from engine.extra_ops import _style_header_row
from engine.office_ops import _uniq_path
from engine.safety import atomic_save


def _norm_val(v) -> str:
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _read_table(path: str, sheet_name: Optional[str] = None) -> tuple[list[str], list[list]]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in wb.sheetnames:
                raise ValueError(f'工作表不存在：{sheet_name}')
            ws = wb[sheet_name]
        else:
            ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        return [], []
    headers = [_norm_val(c) or f'列{i + 1}' for i, c in enumerate(rows[0])]
    data_rows = [list(r) + [None] * max(0, len(headers) - len(r)) for r in rows[1:]]
    data_rows = [r for r in data_rows if any(_norm_val(c) for c in r)]
    return headers, data_rows


def reconcile_excel_tables(
    left_path: str,
    right_path: str,
    key_col: str,
    out_dir: str,
    left_sheet: Optional[str] = None,
    right_sheet: Optional[str] = None,
    compare_cols: Optional[List[str]] = None,
) -> tuple[dict, str]:
    """按主键列对账两个 Excel 表，输出多 Sheet 差异报告（差异汇总 / 仅左表 / 仅右表 / 字段差异）。"""
    import openpyxl
    from openpyxl.styles import PatternFill

    lh, lrows = _read_table(left_path, left_sheet)
    rh, rrows = _read_table(right_path, right_sheet)
    key = (key_col or '').strip()
    if not key:
        raise ValueError('请指定用于对账的主键列名')
    if key not in lh:
        raise ValueError(f'左表缺少主键列「{key}」')
    if key not in rh:
        raise ValueError(f'右表缺少主键列「{key}」')

    l_idx = lh.index(key)
    r_idx = rh.index(key)
    common_cols = [c for c in lh if c in rh and c != key]
    if compare_cols:
        wanted = {c.strip() for c in compare_cols if c and c.strip()}
        common_cols = [c for c in common_cols if c in wanted]
        if not common_cols:
            raise ValueError('指定的对比列在两张表中均不存在')

    left_map: dict[str, dict] = {}
    left_dup_counts: dict[str, int] = {}
    left_blank = 0
    for row in lrows:
        k = _norm_val(row[l_idx])
        if not k:
            left_blank += 1
            continue
        if k in left_map:
            left_dup_counts[k] = left_dup_counts.get(k, 1) + 1
            continue
        left_map[k] = {lh[i]: row[i] for i in range(len(lh))}

    right_map: dict[str, dict] = {}
    right_dup_counts: dict[str, int] = {}
    right_blank = 0
    for row in rrows:
        k = _norm_val(row[r_idx])
        if not k:
            right_blank += 1
            continue
        if k in right_map:
            right_dup_counts[k] = right_dup_counts.get(k, 1) + 1
            continue
        right_map[k] = {rh[i]: row[i] for i in range(len(rh))}

    left_dups = sorted(left_dup_counts.items())
    right_dups = sorted(right_dup_counts.items())

    only_left_keys = [k for k in left_map if k not in right_map]
    only_right_keys = [k for k in right_map if k not in left_map]
    both_keys = [k for k in left_map if k in right_map]

    diffs = []
    exact_match = 0
    for k in both_keys:
        lv = left_map[k]
        rv = right_map[k]
        row_diff = []
        for col in common_cols:
            s_l = _norm_val(lv.get(col))
            s_r = _norm_val(rv.get(col))
            if s_l != s_r:
                row_diff.append((k, col, lv.get(col), rv.get(col)))
        if row_diff:
            diffs.extend(row_diff)
        else:
            exact_match += 1

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = '差异汇总'
    ws_sum.append(['统计项', '数量', '说明'])
    stats_rows = [
        ('左表记录数', len(left_map), os.path.basename(left_path)),
        ('右表记录数', len(right_map), os.path.basename(right_path)),
        ('主键列', key, '按该列精确对齐'),
        ('完全一致行数', exact_match, '所有对比列取值一致'),
        ('存在字段差异项', len(diffs), '详见「字段差异」工作表'),
        ('仅左表存在行数', len(only_left_keys), '详见「仅左表」工作表'),
        ('仅右表存在行数', len(only_right_keys), '详见「仅右表」工作表'),
        ('左表重复主键数', len(left_dups), '详见「重复主键」工作表（对比保留首行）' if left_dups else '无重复主键'),
        ('右表重复主键数', len(right_dups), '详见「重复主键」工作表（对比保留首行）' if right_dups else '无重复主键'),
        ('左表空主键行数', left_blank, '主键为空未参与对账'),
        ('右表空主键行数', right_blank, '主键为空未参与对账'),
    ]
    for r in stats_rows:
        ws_sum.append(list(r))
    _style_header_row(ws_sum, 3)

    ws_diff = wb.create_sheet('字段差异')
    ws_diff.append([key, '差异字段', '左表值', '右表值'])
    diff_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    for k, col, vl, vr in diffs:
        ws_diff.append([k, col, vl, vr])
        rnum = ws_diff.max_row
        ws_diff.cell(rnum, 3).fill = diff_fill
        ws_diff.cell(rnum, 4).fill = diff_fill
    _style_header_row(ws_diff, 4)

    ws_ol = wb.create_sheet('仅左表')
    ws_ol.append(lh)
    for k in only_left_keys:
        ws_ol.append([left_map[k].get(c) for c in lh])
    _style_header_row(ws_ol, len(lh))

    ws_or = wb.create_sheet('仅右表')
    ws_or.append(rh)
    for k in only_right_keys:
        ws_or.append([right_map[k].get(c) for c in rh])
    _style_header_row(ws_or, len(rh))

    if left_dups or right_dups:
        ws_dup = wb.create_sheet('重复主键')
        ws_dup.append(['来源表', key, '出现次数'])
        for k, cnt in left_dups:
            ws_dup.append(['左表', k, cnt])
        for k, cnt in right_dups:
            ws_dup.append(['右表', k, cnt])
        _style_header_row(ws_dup, 3)

    os.makedirs(out_dir, exist_ok=True)
    out_path = _uniq_path(os.path.join(out_dir, 'Excel_两表对账差异.xlsx'))
    atomic_save(wb.save, out_path)

    summary = {
        'left_count': len(left_map),
        'right_count': len(right_map),
        'exact_match': exact_match,
        'diff_cells': len(diffs),
        'only_left': len(only_left_keys),
        'only_right': len(only_right_keys),
    }
    return summary, out_path


def smart_merge_excel_files(
    files: List[str],
    out_dir: str,
    add_source_col: bool = True,
) -> tuple[list[FileResult], str]:
    """按表头名称智能对齐合并多份 Excel 工作簿，支持追加「来源文件」列。"""
    import openpyxl

    results: list[FileResult] = []
    all_headers: list[str] = []
    merged_records: list[tuple[str, dict]] = []

    for path in files:
        if not os.path.isfile(path):
            results.append(FileResult(path, 'skipped', '文件不存在'))
            continue
        try:
            headers, rows = _read_table(path)
            if not headers:
                results.append(FileResult(path, 'skipped', '表头为空'))
                continue
            for h in headers:
                if h not in all_headers:
                    all_headers.append(h)
            src_name = os.path.basename(path)
            for row in rows:
                merged_records.append((src_name, {headers[i]: row[i] for i in range(len(headers))}))
            results.append(FileResult(path, 'ok', f'读取 {len(rows)} 行 / {len(headers)} 列'))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))

    if not merged_records:
        return results, ''

    final_headers = (['来源文件'] + all_headers) if add_source_col else list(all_headers)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '智能合并结果'
    ws.append(final_headers)
    for src_name, row_dict in merged_records:
        row_vals = [row_dict.get(h) for h in all_headers]
        ws.append(([src_name] + row_vals) if add_source_col else row_vals)
    _style_header_row(ws, len(final_headers))

    os.makedirs(out_dir, exist_ok=True)
    out_path = _uniq_path(os.path.join(out_dir, 'Excel_智能合并汇总.xlsx'))
    atomic_save(wb.save, out_path)
    return results, out_path
