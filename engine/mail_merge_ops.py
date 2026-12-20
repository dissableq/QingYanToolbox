# -*- coding: utf-8 -*-
"""Word + Excel 批量模板套打（邮件合并）：读取 Excel 名单替换 {{列名}} 占位符生成独立 .docx。"""
from __future__ import annotations

import os
import re
from typing import Callable, Optional

from engine.core import FileResult
from engine.office_ops import _uniq_path
from engine.safety import atomic_save, replace_text_nodes, validate_filename

_W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
_PLACEHOLDER_RE = re.compile(r'\{\{\s*([^{}]+?)\s*\}\}')


def _replace_in_paragraph_el(p_el, mapping: dict[str, str]) -> int:
    # 仅收集当前段落直属的 <w:t> 节点，避免误扫内嵌文本框中的子段落
    nodes = [
        node for node in p_el.iter(f'{{{_W_NS}}}t')
        if next((a for a in node.iterancestors() if a.tag == f'{{{_W_NS}}}p'), None) is p_el
    ]
    if not nodes:
        return 0
    full = ''.join(n.text or '' for n in nodes)
    if '{{' not in full:
        return 0

    targets: list[tuple[str, str]] = []
    seen: set[str] = set()
    for m in _PLACEHOLDER_RE.finditer(full):
        raw_match = m.group(0)
        key = m.group(1).strip()
        if key in mapping and raw_match not in seen:
            seen.add(raw_match)
            targets.append((raw_match, mapping[key]))

    hits = 0
    for raw_match, val in targets:
        hits += replace_text_nodes(nodes, raw_match, val, regex=False)
    return hits


def _replace_in_paragraph(para, mapping: dict[str, str]) -> int:
    return _replace_in_paragraph_el(para._p, mapping)


def _safe_name(raw: str, fallback: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', (raw or '').strip()).strip(' .')
    cand = cleaned[:40] or fallback
    try:
        validate_filename(cand + '.docx')
    except ValueError:
        cand = '_' + cand
        try:
            validate_filename(cand + '.docx')
        except ValueError:
            return fallback
    return cand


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
            # 遍历所有去重后的 XML 故事部分：正文、表格/嵌套表格、文本框及全部页眉页脚
            seen_stories = set()
            story_parts = [d.element]
            for sec in d.sections:
                story_parts.extend((
                    sec.header._element,
                    sec.footer._element,
                    sec.first_page_header._element,
                    sec.first_page_footer._element,
                    sec.even_page_header._element,
                    sec.even_page_footer._element,
                ))
            for part_story in story_parts:
                if part_story in seen_stories:
                    continue
                seen_stories.add(part_story)
                for p_el in part_story.iter(f'{{{_W_NS}}}p'):
                    replaced += _replace_in_paragraph_el(p_el, mapping)
            atomic_save(d.save, out_path)
            outputs.append(out_path)
            results.append(FileResult(excel_path, 'ok', f'第 {idx} 行生成完成（替换 {replaced} 处占位符）', out_path))
        except Exception as exc:
            results.append(FileResult(excel_path, 'fail', f'第 {idx} 行失败: {exc}'))

        if progress:
            progress(idx, total, out_name)

    return results, outputs
