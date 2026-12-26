# -*- coding: utf-8 -*-
"""Shared helpers for engine.pdf_studio submodules (with facade mock-patch hook)."""
from __future__ import annotations

import os
import re
import sys
from typing import List, Optional

from engine.io_utils import parse_page_indices_1based as _io_parse_page_indices_1based
from engine.io_utils import safe_filename

_FACADE = 'engine.pdf_studio_ops'


def _facade_hook(name: str, default):
    mod = sys.modules.get(_FACADE)
    return getattr(mod, name, default) if mod is not None else default


def _open_fitz(path: str, password: str = ''):
    import pymupdf

    doc = pymupdf.open(path)
    if doc.is_encrypted:
        try:
            ok = doc.authenticate(password or '')
        except Exception as exc:
            doc.close()
            raise RuntimeError('PDF 解密失败: ' + str(exc)) from exc
        if not ok or doc.is_encrypted:
            doc.close()
            raise RuntimeError('PDF 已加密且口令不对')
    return doc


def _find_cjk_fontfile() -> Optional[str]:
    win = os.environ.get('WINDIR', r'C:\Windows')
    for fn in ('msyh.ttc', 'simhei.ttf', 'simsun.ttc', 'Deng.ttf'):
        fp = os.path.join(win, 'Fonts', fn)
        if os.path.isfile(fp):
            return fp
    return None


def _safe_name(text: str, fallback: str = '章节') -> str:
    return safe_filename(str(text or '').replace('\r', '_').replace('\n', '_').replace('\t', '_'), default=fallback, max_len=60)


def parse_page_indices_1based(spec: str, total: int) -> List[int]:
    """解析 '1, 3, 5-7, -2, 8-'（1 基）为去重排序的 0 基页码索引列表。"""
    clean = str(spec or '').replace('，', ',').strip()
    if not clean:
        raise ValueError('页码范围不能为空')
    tokens = [t.strip() for t in clean.split(',')]
    has_token = False
    for tok in tokens:
        if not tok:
            continue
        has_token = True
        if '-' in tok:
            parts = tok.split('-')
            if len(parts) != 2:
                raise ValueError(f'无效的页码区间: {tok}')
            left, right = parts[0].strip(), parts[1].strip()
            if not left and not right:
                raise ValueError(f'无效的页码区间: {tok}')
            try:
                start = int(left) if left else 1
                end = int(right) if right else max(1, total)
            except ValueError as exc:
                raise ValueError(f'页码必须是整数: {tok}') from exc
            if start < 1 or end < 1:
                raise ValueError(f'页码必须大于等于 1: {tok}')
            if right and start > end:
                raise ValueError(f'起始页不能大于结束页: {tok}')
        else:
            try:
                pg = int(tok)
            except ValueError as exc:
                raise ValueError(f'无效的页码: {tok}') from exc
            if pg < 1:
                raise ValueError(f'页码必须大于等于 1: {tok}')
    if not has_token:
        raise ValueError('页码范围格式无效')
    return _io_parse_page_indices_1based(clean, max(1, total)) if total > 0 else []


def parse_split_ranges(spec: str, total: int) -> List[List[int]]:
    """解析多段拆分规则，例如 '1-3; 4-6; 7-'。返回每段的 0 基页码列表。"""
    raw = str(spec or '').replace('；', ';').strip()
    if not raw:
        raise ValueError('拆分规则不能为空')
    groups = [g.strip() for g in re.split(r'[;\n]+', raw) if g.strip()]
    if not groups:
        raise ValueError('未解析到有效的拆分页码段')
    result: List[List[int]] = []
    for grp in groups:
        indices = parse_page_indices_1based(grp, total)
        if indices:
            result.append(indices)
    if not result:
        raise ValueError(f'所填范围全部超出 PDF 总页数 ({total} 页)')
    return result
