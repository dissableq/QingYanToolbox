# -*- coding: utf-8 -*-
"""Excel (.xlsx/.xlsm) 深度批量处理模块。"""
from __future__ import annotations

import os
import re
import zipfile

from engine.core import FileResult
from engine.ops_modules.common import _bak, _out, _uniq_out
from engine.safety import atomic_save


def xlsx_remove_images(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        n = 0
        for ws in wb.worksheets:
            imgs = getattr(ws, '_images', [])
            n += len(imgs)
            ws._images = []
        if n == 0:
            return FileResult(path, 'skipped', '无图片')
        out, undo = _out(path, options, '_noimg')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'删除图片 {n} 张', out, undo=undo)
    finally:
        wb.close()


def xlsx_remove_header_footer(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        for ws in wb.worksheets:
            for hf in (ws.oddHeader, ws.evenHeader, ws.oddFooter, ws.evenFooter):
                hf.center.text = None
                hf.left.text = None
                hf.right.text = None
        out, undo = _out(path, options, '_hf')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', '页眉页脚已清空', out, undo=undo)
    finally:
        wb.close()


def xlsx_set_header_footer(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        h = options.get('header_text', '')
        f = options.get('footer_text', '')
        for ws in wb.worksheets:
            if h:
                ws.oddHeader.center.text = h
                ws.oddHeader.center.size = 12
            if f:
                ws.oddFooter.center.text = f
                ws.oddFooter.center.size = 10
        out, undo = _out(path, options, '_hf')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', '页眉页脚已设置', out, undo=undo)
    finally:
        wb.close()


def xlsx_remove_macros(path: str, options: dict) -> FileResult:
    """xlsx 不含宏; xlsm 另存为 xlsx 即剔除。"""
    import openpyxl

    base, ext = os.path.splitext(path)
    if ext.lower() != '.xlsm':
        return FileResult(path, 'skipped', 'xlsx 本身不含宏')
    wb = openpyxl.load_workbook(path, keep_vba=False)
    # 注意: _out 的查重针对 .xlsm 文件名, 改成 .xlsx 后必须再查一次,
    # 否则第二次运行会覆盖用户已有的同名 xlsx。
    out_dir = options.get('out_dir')
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        out = _uniq_out(os.path.abspath(
            os.path.join(out_dir, os.path.basename(base) + '_nomacro.xlsx')))
        undo = []
    else:
        bak = _bak(path)
        out = _uniq_out(os.path.abspath(base + '_nomacro.xlsx'))
        undo = [{'src': bak, 'dst': path, 'kind': 'restore'}]
    atomic_save(wb.save, out)
    return FileResult(path, 'ok', '已另存为无宏 xlsx', out, undo=undo)


def xlsx_convert_format(path: str, options: dict) -> FileResult:
    """Excel → CSV / TXT / HTML。

    两个坑:
    - data_only=True 只能拿到"上一次由 Excel 保存时写入的缓存值"。openpyxl
      生成或第三方导出的 xlsx 没有缓存, 公式格全变成空字符串, 用户会以为
      "数据丢了"。这里同时打开不含 data_only 的副本, 缓存值缺失时回落成
      公式文本(=A1+A2), 至少不丢信息, 用 Excel 打开还能直接算。
    - 早期只转 wb.active 一张表, 多 Sheet 工作簿其余表整张丢失。现在逐表
      输出成 base_Sheet名.ext; 单 Sheet 工作簿仍沿用 base.ext, 不改变旧行为。
    """
    import openpyxl

    target = options.get('xlsx_target', 'csv')
    if target not in ('csv', 'txt', 'html'):
        return FileResult(path, 'skipped', '暂不支持 ' + str(target))
    wb_val = openpyxl.load_workbook(path, data_only=True)
    wb_raw = openpyxl.load_workbook(path, data_only=False)
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base, _ext = os.path.splitext(os.path.basename(path))
    sheets = list(wb_val.worksheets)
    multi = len(sheets) > 1

    def _val(cell, raw):
        v = cell.value
        if v is None and raw is not None and raw.data_type == 'f':
            return raw.value          # 无缓存值 → 用公式文本兜底
        return v

    outs = []
    try:
        for idx, ws in enumerate(sheets):
            raw_ws = wb_raw.worksheets[idx] if idx < len(wb_raw.worksheets) else None
            name = base
            if multi:
                safe = re.sub(r'[\\/:*?"<>|]', '_', ws.title).strip() or f'sheet{idx + 1}'
                name = base + '_' + safe
            out = os.path.abspath(os.path.join(out_dir, name + '.' + target))
            out = _uniq_out(out)
            if target == 'csv':
                import csv as _csv
                raw_iter = raw_ws.iter_rows() if raw_ws is not None else None
                with open(out, 'w', encoding='utf-8-sig', newline='') as fh:
                    w = _csv.writer(fh)
                    for row in ws.iter_rows():
                        raw_cells = None
                        if raw_iter is not None:
                            try:
                                raw_cells = list(next(raw_iter))
                            except StopIteration:
                                raw_cells = None
                        vals = []
                        for ci, cell in enumerate(row):
                            raw = raw_cells[ci] if raw_cells and ci < len(raw_cells) \
                                else None
                            v = _val(cell, raw)
                            vals.append('' if v is None else v)
                        w.writerow(vals)
            elif target == 'txt':
                raw_iter = raw_ws.iter_rows() if raw_ws is not None else None
                with open(out, 'w', encoding='utf-8') as fh:
                    for row in ws.iter_rows():
                        raw_cells = None
                        if raw_iter is not None:
                            try:
                                raw_cells = list(next(raw_iter))
                            except StopIteration:
                                raw_cells = None
                        vals = []
                        for ci, cell in enumerate(row):
                            raw = raw_cells[ci] if raw_cells and ci < len(raw_cells) \
                                else None
                            v = _val(cell, raw)
                            vals.append('' if v is None else str(v))
                        fh.write('\t'.join(vals) + '\n')
            else:
                from html import escape as _escape
                raw_iter = raw_ws.iter_rows() if raw_ws is not None else None
                with open(out, 'w', encoding='utf-8') as fh:
                    fh.write("<!DOCTYPE html>\n<html><head><meta charset='utf-8'>"
                             '<style>table{border-collapse:collapse}td,th{border:1px '
                             'solid #999;padding:4px 8px}</style></head><body>\n'
                             + (f'<h3>{_escape(ws.title)}</h3>\n' if multi else '')
                             + '<table>\n')
                    for row in ws.iter_rows():
                        raw_cells = None
                        if raw_iter is not None:
                            try:
                                raw_cells = list(next(raw_iter))
                            except StopIteration:
                                raw_cells = None
                        fh.write('<tr>')
                        for ci, cell in enumerate(row):
                            raw = raw_cells[ci] if raw_cells and ci < len(raw_cells) \
                                else None
                            v = _val(cell, raw)
                            fh.write('<td>' + ('' if v is None
                                               else _escape(str(v))) + '</td>')
                        fh.write('</tr>\n')
                    fh.write('</table>\n</body></html>\n')
            outs.append(out)
    finally:
        wb_val.close()
        wb_raw.close()

    if not outs:
        return FileResult(path, 'skipped', '工作簿里没有可转换的工作表')
    msg = '→ ' + target.upper()
    if multi:
        msg += f' ({len(outs)} 个 Sheet)'
    return FileResult(path, 'ok', msg, outs[0], outputs=outs)


def xlsx_split(path, options):
    import openpyxl
    from engine.office_ops import _load_xlsx
    from engine.workbooks import copy_sheet
    mode = options.get('xlsx_split_mode', 'sheet')
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base, ext = os.path.splitext(os.path.basename(path))
    outputs = []
    wb = _load_xlsx(path)
    try:
        if mode == 'sheet':
            for source in wb.worksheets:
                # Clone the source package so pictures, charts, widths and print layout survive.
                split = _load_xlsx(path)
                target = split[source.title]
                has_cross_refs = any(c.data_type == 'f' and '!' in str(c.value)
                                     for row in target for c in row)
                for other in list(split.worksheets):
                    if other.title != source.title:
                        if has_cross_refs:
                            other.sheet_state = 'hidden'
                        else:
                            split.remove(other)
                target.sheet_state = 'visible'
                split.active = split.index(target)
                title = re.sub(r'[\\/:*?"<>|]', '_', source.title)
                out = _uniq_out(os.path.join(out_dir, base + '_' + title + ext))
                atomic_save(split.save, out)
                split.close()
                outputs.append(out)
        else:
            per = max(1, int(options.get('xlsx_rows_per', 1000) or 1000))
            source = wb.active
            for i in range(2, max(3, source.max_row + 1), per):
                split = openpyxl.Workbook()
                target = split.active
                target.title = source.title
                rows = [1] + list(range(i, min(i + per, source.max_row + 1)))
                copy_sheet(source, target, rows)
                out = _uniq_out(os.path.join(out_dir, base + f'_part{len(outputs) + 1:03d}.xlsx'))
                atomic_save(split.save, out)
                split.close()
                outputs.append(out)
    finally:
        wb.close()
    return FileResult(path, 'ok', f'拆为 {len(outputs)} 个文件；跨表公式的依赖表保留为隐藏表',
                      outputs[-1] if outputs else '', outputs=outputs)


def xlsx_merge_files(paths, out_path):
    from engine.workbooks import merge_workbooks
    return merge_workbooks(paths, out_path)


def xlsx_sheet_delete_replace(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        s = str(options.get('sheet_names', '') or '')
        names = [x.strip() for x in s.split(',') if x.strip()]
        if not names:
            return FileResult(path, 'skipped', '未填写 Sheet 名(逗号分隔)')
        n = 0
        for nm in names:
            if nm in wb.sheetnames:
                wb.remove(wb[nm])
                n += 1
        if n == 0:
            return FileResult(path, 'skipped', '未找到指定 Sheet')
        if not wb.sheetnames:
            wb.create_sheet('Sheet1')
        out, undo = _out(path, options, '_sheet')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'删除 {n} 个 Sheet', out, undo=undo)
    finally:
        wb.close()


def xlsx_sheet_insert(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        try:
            pos = int(options.get('sheet_pos', 1) or 1)
        except (TypeError, ValueError):
            return FileResult(path, 'skipped', '插入位置需为整数')
        pos = max(1, pos)
        nm = str(options.get('new_sheet_name', '') or '').strip() or 'Sheet'
        nm = nm[:31]
        # openpyxl 遇到重名会静默改成 "数据1", 用户指定的名称被篡改
        if nm in wb.sheetnames:
            return FileResult(path, 'fail', f'已存在名为「{nm}」的 Sheet')
        if set(nm) & set(r'[]:*?/\\'):
            return FileResult(path, 'fail', f'Sheet 名含非法字符: {nm}')
        wb.create_sheet(title=nm, index=min(pos - 1, len(wb.sheetnames)))
        out, undo = _out(path, options, '_sheet')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'在第 {pos} 位插入 {nm}', out, undo=undo)
    finally:
        wb.close()


def xlsx_extract_images(path: str, options: dict) -> FileResult:
    out_dir = options.get('out_dir') or (
        os.path.join(os.path.dirname(path),
                     os.path.splitext(os.path.basename(path))[0] + '_图片'))
    base = os.path.splitext(os.path.basename(path))[0]
    n = 0
    last = ''
    with zipfile.ZipFile(path) as zf:
        for item in zf.namelist():
            if re.match(r'xl/media/', item):
                if n == 0:
                    os.makedirs(out_dir, exist_ok=True)
                fn = base + '_' + os.path.basename(item)
                dst = _uniq_out(os.path.abspath(os.path.join(out_dir, fn)))
                with open(dst, 'wb') as fh:
                    fh.write(zf.read(item))
                n += 1
                last = dst
    if n == 0:
        return FileResult(path, 'skipped', '无图片')
    return FileResult(path, 'ok', f'提取 {n} 张图片', last)


def xlsx_meta(path: str, options: dict) -> FileResult:
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        p = wb.properties
        mode = options.get('meta_mode', '清空')
        if mode == '清空':
            p.creator = p.lastModifiedBy = ''
            p.title = p.subject = p.keywords = p.description = ''
            detail = '元数据已清空'
        else:
            if options.get('meta_author'):
                p.creator = p.lastModifiedBy = options['meta_author']
            if options.get('meta_title'):
                p.title = options['meta_title']
            if options.get('meta_keywords'):
                p.keywords = options['meta_keywords']
            detail = '元数据已修改(作者=' + str(p.creator) + ')'
        out, undo = _out(path, options, '_meta')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', detail, out, undo=undo)
    finally:
        wb.close()


def xlsx_delete_blank_cols(path: str, options: dict) -> FileResult:
    """删除全部工作表中的空白列（保留 .xlsm 宏，原子落盘）。"""
    from engine.office_ops import _load_xlsx

    wb = _load_xlsx(path)
    try:
        n = 0
        for ws in wb.worksheets:
            for c in range(ws.max_column, 0, -1):
                if all(ws.cell(row=r, column=c).value in (None, '')
                       for r in range(1, ws.max_row + 1)):
                    ws.delete_cols(c)
                    n += 1
        if n == 0:
            return FileResult(path, 'skipped', '无空白列')
        out, undo = _out(path, options, '_nc')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'删除空白列 {n} 个', out, undo=undo)
    finally:
        wb.close()
