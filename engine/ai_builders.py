# -*- coding: utf-8 -*-
"""Styled, atomic final-file builders shared by the AI Agent and Python sandbox."""
from __future__ import annotations

import html
import io
import os
import re

from engine.extra_ops import _style_header_row
from engine.office_ops import _uniq_path
from engine.safety import atomic_save, validate_filename

_ILLEGAL_WIN_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def resolve_out_path(out_dir: str, rel_name: str, unique: bool = False) -> str:
    """Resolve and sanitize a relative output path strictly inside out_dir."""
    base_real = os.path.realpath(os.path.abspath(out_dir))
    raw = str(rel_name or '').strip().replace('\\', '/')
    if not raw or raw.startswith('/') or re.match(r'^[A-Za-z]:', raw):
        raise ValueError(f'不允许的绝对或空输出路径: {rel_name!r}')
    raw_parts = [p.strip() for p in raw.split('/') if p.strip() not in ('', '.')]
    if not raw_parts or any(p == '..' for p in raw_parts):
        raise ValueError(f'输出路径不能越界或包含 ..: {rel_name!r}')
    clean_parts = []
    for p in raw_parts:
        cp = _ILLEGAL_WIN_RE.sub('_', p).strip(' .')
        if not cp:
            raise ValueError(f'输出文件名无效: {p!r}')
        validate_filename(cp)
        clean_parts.append(cp)
    target = os.path.realpath(os.path.join(base_real, *clean_parts))
    if os.path.commonpath([base_real, target]) != base_real:
        raise ValueError(f'输出路径越界: {rel_name!r}')
    os.makedirs(os.path.dirname(target), exist_ok=True)
    return _uniq_path(target) if unique else target


def _parse_markdown_blocks(content: str) -> list[dict]:
    """Parse lightweight Markdown (headings, bullets, pipe tables, paragraphs) into structured blocks."""
    lines = (content or '').replace('\r\n', '\n').replace('\r', '\n').split('\n')
    blocks: list[dict] = []
    i = 0
    n = len(lines)
    while i < n:
        line = lines[i].rstrip()
        stripped = line.strip()
        if not stripped:
            i += 1
            continue
        m_head = re.match(r'^(#{1,4})\s+(.+)$', stripped)
        if m_head:
            blocks.append({'type': 'heading', 'level': len(m_head.group(1)), 'text': m_head.group(2).strip()})
            i += 1
            continue
        if stripped in ('---', '***', '___'):
            blocks.append({'type': 'page_break'})
            i += 1
            continue
        if '|' in stripped and i + 1 < n and re.match(r'^\|?\s*[:\-| ]+\|[:\-| ]*$', lines[i + 1].strip()):
            hdrs = [c.strip() for c in stripped.strip('|').split('|')]
            i += 2
            rows = []
            while i < n and '|' in lines[i].strip():
                row = [c.strip() for c in lines[i].strip().strip('|').split('|')]
                if len(row) < len(hdrs):
                    row += [''] * (len(hdrs) - len(row))
                rows.append(row[:len(hdrs)])
                i += 1
            blocks.append({'type': 'table', 'headers': hdrs, 'rows': rows})
            continue
        if re.match(r'^(?:[-*•]|\d+[.)、])\s+.+$', stripped):
            items = []
            while i < n:
                s2 = lines[i].strip()
                m_b = re.match(r'^(?:[-*•]|\d+[.)、])\s+(.+)$', s2)
                if not m_b:
                    break
                items.append(m_b.group(1).strip())
                i += 1
            blocks.append({'type': 'bullets', 'items': items})
            continue
        para_lines = [stripped]
        i += 1
        while i < n:
            s2 = lines[i].strip()
            if (not s2 or re.match(r'^#{1,4}\s+', s2)
                    or re.match(r'^(?:[-*•]|\d+[.)、])\s+', s2)
                    or ('|' in s2 and i + 1 < n and re.match(r'^\|?\s*[:\-| ]+$', lines[i + 1].strip()))):
                break
            para_lines.append(s2)
            i += 1
        blocks.append({'type': 'paragraph', 'text': '\n'.join(para_lines)})
    return blocks


def _set_cell_shading(cell, fill_hex: str) -> None:
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def _apply_run_cn_font(run, font_name: str = '微软雅黑') -> None:
    from docx.oxml.ns import qn

    run.font.name = font_name
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn('w:eastAsia'), font_name)


def build_docx(out_path: str, title: str = '', blocks=None, content: str = '') -> str:
    """Create a clean Chinese-styled .docx report/document and save atomically."""
    import docx
    from docx.shared import Pt, RGBColor

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc = docx.Document()
    normal_style = doc.styles['Normal']
    normal_style.font.name = '微软雅黑'
    normal_style.font.size = Pt(10.5)
    try:
        from docx.oxml.ns import qn
        normal_style._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'), '微软雅黑')
    except Exception:
        pass

    if title and str(title).strip():
        h0 = doc.add_heading(str(title).strip(), level=0)
        for run in h0.runs:
            _apply_run_cn_font(run)
            run.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    parsed_blocks = list(blocks) if isinstance(blocks, (list, tuple)) and blocks else _parse_markdown_blocks(content)
    if not parsed_blocks and content:
        parsed_blocks = [{'type': 'paragraph', 'text': str(content)}]

    for blk in parsed_blocks:
        if not isinstance(blk, dict):
            p = doc.add_paragraph(str(blk))
            for run in p.runs:
                _apply_run_cn_font(run)
            continue
        btype = str(blk.get('type') or 'paragraph').lower()
        if btype == 'heading':
            lvl = max(1, min(4, int(blk.get('level') or 1)))
            h = doc.add_heading(str(blk.get('text') or ''), level=lvl)
            for run in h.runs:
                _apply_run_cn_font(run)
        elif btype == 'bullets':
            for item in blk.get('items') or []:
                p = doc.add_paragraph(str(item), style='List Bullet')
                for run in p.runs:
                    _apply_run_cn_font(run)
        elif btype == 'table':
            headers = [str(x) for x in (blk.get('headers') or [])]
            rows = blk.get('rows') or []
            cols = max(len(headers), max((len(r) for r in rows), default=0))
            if cols <= 0:
                continue
            row_offset = 1 if headers else 0
            tbl = doc.add_table(rows=row_offset + len(rows), cols=cols)
            tbl.style = 'Table Grid'
            if headers:
                for c_idx, htext in enumerate(headers[:cols]):
                    cell = tbl.cell(0, c_idx)
                    cell.text = htext
                    _set_cell_shading(cell, 'EEF2FF')
                    for para in cell.paragraphs:
                        for run in para.runs:
                            run.bold = True
                            _apply_run_cn_font(run)
            for r_idx, row in enumerate(rows):
                for c_idx in range(cols):
                    val = '' if c_idx >= len(row) or row[c_idx] is None else str(row[c_idx])
                    cell = tbl.cell(r_idx + row_offset, c_idx)
                    cell.text = val
                    for para in cell.paragraphs:
                        for run in para.runs:
                            _apply_run_cn_font(run)
        elif btype == 'page_break':
            doc.add_page_break()
        else:
            p = doc.add_paragraph(str(blk.get('text') or ''))
            for run in p.runs:
                _apply_run_cn_font(run)

    atomic_save(doc.save, out_path)
    return out_path


def _clean_sheet_name(name: str, fallback: str, used: set[str]) -> str:
    clean = re.sub(r'[:\\/?*\[\]]+', '_', str(name or '')).strip(" '") or fallback
    clean = clean[:31]
    cand = clean
    idx = 1
    while cand.lower() in used:
        suffix = f'_{idx}'
        cand = clean[:31 - len(suffix)] + suffix
        idx += 1
    used.add(cand.lower())
    return cand


def _coerce_excel_cell(val):
    if val is None:
        return ''
    if isinstance(val, (int, float, bool)):
        return val
    return str(val)


def build_xlsx(out_path: str, sheets: list) -> str:
    """Create a styled multi-sheet Excel workbook preserving formulas and numbers."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, PatternFill, Side

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb = openpyxl.Workbook()
    used_names: set[str] = set()
    thin = Side(style='thin', color='E2E8F0')
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra_fill = PatternFill('solid', fgColor='F8FAFC')

    sheet_list = list(sheets or [])
    if not sheet_list:
        sheet_list = [{'name': 'Sheet1', 'headers': ['结果'], 'rows': [['(空)']], 'auto_style': True}]

    for s_idx, spec in enumerate(sheet_list):
        ws = wb.active if s_idx == 0 else wb.create_sheet()
        ws.title = _clean_sheet_name(spec.get('name') or f'Sheet{s_idx + 1}', f'Sheet{s_idx + 1}', used_names)
        headers = [str(h) for h in (spec.get('headers') or [])]
        rows = spec.get('rows') or []
        auto_style = spec.get('auto_style', True)
        if headers:
            ws.append(headers)
        for r in rows:
            ws.append([_coerce_excel_cell(v) for v in (r or [])])
        col_count = max(len(headers), max((len(r or []) for r in rows), default=0))
        if auto_style and col_count > 0:
            if headers:
                _style_header_row(ws, col_count)
                start_row = 2
            else:
                start_row = 1
            for r_i in range(start_row, ws.max_row + 1):
                for c_i in range(1, col_count + 1):
                    c = ws.cell(row=r_i, column=c_i)
                    c.border = cell_border
                    c.alignment = Alignment(vertical='center')
                    if r_i % 2 == 1:
                        c.fill = zebra_fill

    atomic_save(wb.save, out_path)
    return out_path


def build_pptx(out_path: str, slides: list, accent_hex: str = '4F46E5') -> str:
    """Create a styled 16:9 PowerPoint presentation with clean typography, tables, and notes."""
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches, Pt

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    hx = re.sub(r'[^0-9A-Fa-f]', '', accent_hex or '4F46E5')
    if len(hx) != 6:
        hx = '4F46E5'
    accent_rgb = RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
    ink_rgb = RGBColor(0x0F, 0x17, 0x2A)
    muted_rgb = RGBColor(0x64, 0x74, 0x8B)

    slide_specs = list(slides or [])
    if not slide_specs:
        slide_specs = [{'title': '青雁工作台演示文稿', 'bullets': ['无幻灯片正文内容']}]

    for spec in slide_specs:
        if not isinstance(spec, dict):
            spec = {'title': str(spec)}
        slide = prs.slides.add_slide(blank_layout)
        # Top accent ribbon
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, Inches(0.14))
        bar.fill.solid()
        bar.fill.fore_color.rgb = accent_rgb
        bar.line.fill.background()

        title_text = str(spec.get('title') or '').strip()
        subtitle_text = str(spec.get('subtitle') or '').strip()
        bullets = [str(b) for b in (spec.get('bullets') or []) if str(b).strip()]
        table_spec = spec.get('table')

        tbox = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), Inches(11.7), Inches(0.95))
        tf = tbox.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = title_text or '内容页'
        p0.font.name = '微软雅黑'
        p0.font.size = Pt(28)
        p0.font.bold = True
        p0.font.color.rgb = ink_rgb

        top_y = 1.45
        if subtitle_text:
            sbox = slide.shapes.add_textbox(Inches(0.8), Inches(1.35), Inches(11.7), Inches(0.55))
            stf = sbox.text_frame
            stf.word_wrap = True
            sp = stf.paragraphs[0]
            sp.text = subtitle_text
            sp.font.name = '微软雅黑'
            sp.font.size = Pt(15)
            sp.font.color.rgb = muted_rgb
            top_y = 2.0

        if bullets:
            h_bullets = 2.6 if isinstance(table_spec, dict) else (7.0 - top_y)
            bbox = slide.shapes.add_textbox(Inches(0.85), Inches(top_y), Inches(11.6), Inches(h_bullets))
            btf = bbox.text_frame
            btf.word_wrap = True
            for b_idx, item in enumerate(bullets):
                bp = btf.paragraphs[0] if b_idx == 0 else btf.add_paragraph()
                bp.text = f'•  {item}'
                bp.font.name = '微软雅黑'
                bp.font.size = Pt(17)
                bp.font.color.rgb = ink_rgb
                bp.space_after = Pt(10)
            top_y += h_bullets + 0.2

        if isinstance(table_spec, dict):
            headers = [str(x) for x in (table_spec.get('headers') or [])]
            rows = table_spec.get('rows') or []
            cols = max(len(headers), max((len(r) for r in rows), default=0))
            if cols > 0:
                row_off = 1 if headers else 0
                r_total = row_off + len(rows)
                t_height = min(4.2, max(1.2, 0.45 * r_total))
                tbl_shape = slide.shapes.add_table(r_total, cols, Inches(0.8), Inches(top_y), Inches(11.7), Inches(t_height))
                tbl = tbl_shape.table
                if headers:
                    for c_i, htxt in enumerate(headers[:cols]):
                        cell = tbl.cell(0, c_i)
                        cell.text = htxt
                        for para in cell.text_frame.paragraphs:
                            para.font.name = '微软雅黑'
                            para.font.size = Pt(13)
                            para.font.bold = True
                for r_i, row in enumerate(rows):
                    for c_i in range(cols):
                        cell = tbl.cell(r_i + row_off, c_i)
                        cell.text = '' if c_i >= len(row) or row[c_i] is None else str(row[c_i])
                        for para in cell.text_frame.paragraphs:
                            para.font.name = '微软雅黑'
                            para.font.size = Pt(12)

        notes = str(spec.get('notes') or '').strip()
        if notes:
            slide.notes_slide.notes_text_frame.text = notes

    atomic_save(prs.save, out_path)
    return out_path


def _blocks_to_html(title: str, blocks: list[dict]) -> str:
    esc = html.escape
    parts = [
        '<html><head><meta charset="utf-8"><style>',
        'body{font-family:sans-serif;font-size:11pt;line-height:1.6;color:#0F172A;}',
        'h1{font-size:19pt;color:#1E293B;margin:0 0 12px 0;border-bottom:2px solid #4F46E5;padding-bottom:6px;}',
        'h2{font-size:14pt;color:#312E81;margin:16px 0 6px 0;}',
        'h3{font-size:12pt;color:#334155;margin:12px 0 4px 0;}',
        'p{margin:6px 0;}',
        'ul{margin:6px 0 10px 20px;}',
        'li{margin:3px 0;}',
        'table{border-collapse:collapse;width:100%;margin:10px 0;font-size:10pt;}',
        'th{background:#EEF2FF;color:#1E293B;font-weight:bold;border:1px solid #CBD5E1;padding:6px 8px;text-align:left;}',
        'td{border:1px solid #CBD5E1;padding:5px 8px;}',
        '</style></head><body>',
    ]
    if title and str(title).strip():
        parts.append(f'<h1>{esc(str(title).strip())}</h1>')
    for blk in blocks:
        if not isinstance(blk, dict):
            parts.append(f'<p>{esc(str(blk))}</p>')
            continue
        btype = str(blk.get('type') or 'paragraph').lower()
        if btype == 'heading':
            lvl = max(1, min(4, int(blk.get('level') or 2)))
            tag = f'h{min(lvl + 1, 4)}' if title else f'h{lvl}'
            parts.append(f'<{tag}>{esc(str(blk.get("text") or ""))}</{tag}>')
        elif btype == 'bullets':
            lis = ''.join(f'<li>{esc(str(x))}</li>' for x in (blk.get('items') or []))
            parts.append(f'<ul>{lis}</ul>')
        elif btype == 'table':
            headers = [str(x) for x in (blk.get('headers') or [])]
            rows = blk.get('rows') or []
            parts.append('<table>')
            if headers:
                parts.append('<tr>' + ''.join(f'<th>{esc(h)}</th>' for h in headers) + '</tr>')
            for r in rows:
                parts.append('<tr>' + ''.join(f'<td>{esc("" if v is None else str(v))}</td>' for v in r) + '</tr>')
            parts.append('</table>')
        elif btype == 'page_break':
            parts.append('<div style="page-break-after:always;"></div>')
        else:
            txt = esc(str(blk.get('text') or '')).replace('\n', '<br/>')
            parts.append(f'<p>{txt}</p>')
    parts.append('</body></html>')
    return '\n'.join(parts)


def build_pdf(out_path: str, title: str = '', content: str = '', blocks=None) -> str:
    """Render structured blocks or Markdown text into a multi-page CJK-capable A4 PDF."""
    import pymupdf

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    parsed = list(blocks) if isinstance(blocks, (list, tuple)) and blocks else _parse_markdown_blocks(content)
    if not parsed and content:
        parsed = [{'type': 'paragraph', 'text': str(content)}]
    html_src = _blocks_to_html(title, parsed)

    bio = io.BytesIO()
    story = pymupdf.Story(html=html_src)
    mediabox = pymupdf.paper_rect('a4')
    where = mediabox + (48, 48, -48, -48)
    writer = pymupdf.DocumentWriter(bio)
    more = 1
    page_count = 0
    max_pages = 500
    try:
        while more and page_count < max_pages:
            dev = writer.begin_page(mediabox)
            more, _ = story.place(where)
            story.draw(dev)
            writer.end_page()
            page_count += 1
    finally:
        writer.close()
    pdf_bytes = bio.getvalue()

    def _save(dst):
        with open(dst, 'wb') as fh:
            fh.write(pdf_bytes)

    atomic_save(_save, out_path)
    return out_path


def build_text(out_path: str, content: str, encoding: str = 'utf-8') -> str:
    """Write a text/md/csv/json/html output file atomically."""
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)

    def _save(dst):
        with open(dst, 'w', encoding=encoding, newline='\n') as fh:
            fh.write(str(content or ''))

    atomic_save(_save, out_path)
    return out_path
