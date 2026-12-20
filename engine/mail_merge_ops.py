# -*- coding: utf-8 -*-
"""Word + Excel 批量模板套打（邮件合并）：读取 Excel 名单替换 {{列名}} 占位符生成独立 .docx。"""
from __future__ import annotations

import os
import re
from typing import Callable, Optional

from engine.core import FileResult
from engine.office_ops import _uniq_path
from engine.safety import atomic_save

_PLACEHOLDER_RE = re.compile(r'\{\{\s*([^{}]+?)\s*\}\}')


def _replace_in_paragraph(para, mapping: dict[str, str]) -> int:
    text = para.text or ''
    if '{{' not in text:
        return 0
    hits = 0

    def _sub(m):
        nonlocal hits
        key = m.group(1).strip()
        if key in mapping:
            hits += 1
            return mapping[key]
        return m.group(0)

    new_text = _PLACEHOLDER_RE.sub(_sub, text)
    if hits == 0 or new_text == text:
        return 0
    if para.runs:
        para.runs[0].text = new_text
        for r in para.runs[1:]:
            r.text = ''
    else:
        para.text = new_text
    return hits


def _safe_name(raw: str, fallback: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', (raw or '').strip()).strip(' .')
    return cleaned[:40] or fallback


def batch_mail_merge_docx(
    template_docx: str,
    excel_path: str,
    out_dir: str,
    filename_col: Optional[str] = None,
    progress: Optional[Callable[[int, int, str], None]] = None,
) -> tuple[list[FileResult], list[str]]:
    """根据 Excel 数据行批量填充 Word 模板中的 {{列名}}，每行输出一份独立 .docx。"""
    import docx
    import openpyxl

    if not os.path.isfile(template_docx):
        raise FileNotFoundError(f'Word 模板不存在：{template_docx}')
    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f'Excel 数据表不存在：{excel_path}')

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 2:
        raise ValueError('Excel 数据表至少需要 1 行表头和 1 行数据')

    headers = [str(c).strip() if c is not None else '' for c in rows[0]]
    data_rows = [r for r in rows[1:] if any(v is not None and str(v).strip() != '' for v in r)]
    os.makedirs(out_dir, exist_ok=True)
    tpl_stem = os.path.splitext(os.path.basename(template_docx))[0]

    results: list[FileResult] = []
    outputs: list[str] = []
    total = len(data_rows)
    for idx, row in enumerate(data_rows, 1):
        mapping: dict[str, str] = {}
        for ci, h in enumerate(headers):
            if not h:
                continue
            val = row[ci] if ci < len(row) else ''
            if isinstance(val, float) and val.is_integer():
                s_val = str(int(val))
            else:
                s_val = '' if val is None else str(val).strip()
            mapping[h] = s_val

        name_hint = mapping.get((filename_col or '').strip(), '') if filename_col else ''
        if not name_hint and headers and headers[0]:
            name_hint = mapping.get(headers[0], '')
        out_name = f'{tpl_stem}_{_safe_name(name_hint, f"记录{idx}")}.docx'
        out_path = _uniq_path(os.path.join(out_dir, out_name))

        try:
            d = docx.Document(template_docx)
            replaced = 0
            for p in d.paragraphs:
                replaced += _replace_in_paragraph(p, mapping)
            for tbl in d.tables:
                for tr in tbl.rows:
                    for cell in tr.cells:
                        for p in cell.paragraphs:
                            replaced += _replace_in_paragraph(p, mapping)
            atomic_save(d.save, out_path)
            outputs.append(out_path)
            results.append(FileResult(excel_path, 'ok', f'第 {idx} 行生成完成（替换 {replaced} 处占位符）', out_path))
        except Exception as exc:
            results.append(FileResult(excel_path, 'fail', f'第 {idx} 行失败: {exc}'))

        if progress:
            progress(idx, total, out_name)

    return results, outputs
