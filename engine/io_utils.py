# -*- coding: utf-8 -*-
"""Shared stdlib-first utility helpers reused across QingYanToolbox engine modules."""
from __future__ import annotations

import json
import re
from typing import Optional

_WIN_BAD_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')
_PAGE_RANGE_SPLIT_RE = re.compile(r'[,，;；\s]+')
_FENCED_JSON_RE = re.compile(r'```(?:json)?\s*([\s\S]*?)```', re.I)


def format_bytes(n: float) -> str:
    """Format a byte count into a compact human-readable string."""
    val = max(0.0, float(n or 0.0))
    for unit in ('B', 'KB', 'MB', 'GB', 'TB'):
        if val < 1024.0 or unit == 'TB':
            return f'{int(val)} B' if unit == 'B' else f'{val:.1f} {unit}'
        val /= 1024.0
    return f'{val:.1f} TB'


def safe_filename(name: str, default: str = 'output', max_len: int = 80) -> str:
    """Sanitize arbitrary text into a safe single path segment."""
    cleaned = _WIN_BAD_CHARS_RE.sub('_', str(name or '')).strip(' .')
    if max_len > 0:
        cleaned = cleaned[:max_len].strip(' .')
    return cleaned or default


def parse_page_indices_1based(spec: str, total_pages: int) -> list[int]:
    """Parse 1-based page selections (e.g. '1, 3-5, 8-') into sorted unique 0-based indices."""
    total = int(total_pages or 0)
    if total <= 0:
        return []
    raw = str(spec or '').strip()
    if not raw:
        return list(range(total))
    out: set[int] = set()
    for token in _PAGE_RANGE_SPLIT_RE.split(raw):
        part = token.strip()
        if not part:
            continue
        if '-' in part or '～' in part or '~' in part:
            norm = part.replace('～', '-').replace('~', '-')
            a_s, _, b_s = norm.partition('-')
            a_s, b_s = a_s.strip(), b_s.strip()
            if not a_s and not b_s:
                continue
            start = 1 if not a_s else int(a_s)
            end = total if not b_s else int(b_s)
            if start < 1 or end < 1 or start > end:
                raise ValueError(f'无效页码范围：{part}')
            for p in range(start, min(end, total) + 1):
                out.add(p - 1)
        else:
            p = int(part)
            if p < 1:
                raise ValueError(f'页码必须为正整数：{part}')
            if p <= total:
                out.add(p - 1)
    return sorted(out)


def extract_json_object(text: str) -> dict:
    """Extract the first valid JSON object dict from raw or Markdown-fenced model output."""
    raw = str(text or '').strip()
    if not raw:
        return {}
    candidates = [raw]
    for m in _FENCED_JSON_RE.finditer(raw):
        candidates.insert(0, m.group(1).strip())
    for cand in candidates:
        try:
            obj = json.loads(cand)
            if isinstance(obj, dict):
                return obj
        except Exception:
            pass
        start = cand.find('{')
        end = cand.rfind('}')
        if 0 <= start < end:
            try:
                obj = json.loads(cand[start:end + 1])
                if isinstance(obj, dict):
                    return obj
            except Exception:
                pass
    return {}


def _parse_markdown_table_lines(lines: list[str]) -> list[list[str]]:
    rows: list[list[str]] = []
    for ln in lines:
        s = ln.strip()
        if not s.startswith('|'):
            continue
        inner = s.strip('|')
        cells = [c.strip() for c in inner.split('|')]
        if cells and all(re.fullmatch(r':?-{2,}:?', c.replace(' ', '')) for c in cells):
            continue
        rows.append(cells)
    return rows


def parse_markdown_blocks(text: str) -> list[dict]:
    """Parse Markdown text into structured heading / table / paragraph blocks."""
    blocks: list[dict] = []
    lines = str(text or '').splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i].rstrip()
        s = ln.strip()
        if not s:
            i += 1
            continue
        if s.startswith('|') and '|' in s[1:]:
            tlines = []
            while i < len(lines) and lines[i].strip().startswith('|'):
                tlines.append(lines[i])
                i += 1
            rows = _parse_markdown_table_lines(tlines)
            if rows:
                blocks.append({'type': 'table', 'rows': rows})
            continue
        hm = re.match(r'^(#{1,4})\s+(.+)$', s)
        if hm:
            blocks.append({
                'type': 'heading',
                'level': min(3, len(hm.group(1))),
                'text': hm.group(2).strip(),
            })
            i += 1
            continue
        blocks.append({'type': 'paragraph', 'text': s})
        i += 1
    return blocks


def style_header_row(
    ws,
    row_idx: int = 1,
    cols: Optional[int] = None,
    fill_hex: str = '0F6B6B',
    font_color: str = 'FFFFFF',
) -> None:
    """Apply bold header styling to an openpyxl worksheet row (lazy openpyxl import)."""
    from openpyxl.styles import Alignment, Font, PatternFill

    col_count = int(cols if cols is not None else (ws.max_column or 0))
    fill = PatternFill('solid', fgColor=fill_hex)
    font = Font(bold=True, color=font_color)
    align = Alignment(vertical='center')
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = font
        cell.fill = fill
        cell.alignment = align
