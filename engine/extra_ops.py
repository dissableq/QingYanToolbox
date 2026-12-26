# -*- coding: utf-8 -*-
"""Additional high-value offline batch operations for QingYanToolbox v4."""
from __future__ import annotations

import hashlib
import io
import os
import re
import shutil

from engine.core import FileResult
from engine.office_ops import (_W_NS, _docx_finish, _load_xlsx, _open_docx_compat,
                               _out_or_inplace, _real_extent, _uniq_path)
from engine.ops import detect_encoding, read_text_auto
from engine.safety import (atomic_save, atomic_write_pdf, backup_file,
                           close_pdf_reader, open_pdf_reader, replace_text_nodes)


# ============================================================ 敏感信息脱敏
_RE_PHONE = re.compile(r'(?<!\d)(1[3-9]\d)\d{4}(\d{4})(?!\d)')
_RE_ID18 = re.compile(r'(?<!\d)([1-9]\d{5})\d{8}(\d{3}[\dXx])(?!\d)')
_RE_EMAIL = re.compile(r'([A-Za-z0-9._%+-])[A-Za-z0-9._%+-]*(@[A-Za-z0-9.-]+\.[A-Za-z]{2,})')
_RE_BANK = re.compile(r'(?<!\d)(\d{4})\d{8,11}(\d{4})(?!\d)')
_RE_URL = re.compile(r'https?://[^\s\u4e00-\u9fff<>"\']+')


def desensitize_text(text: str, mask_phone: bool = True, mask_id: bool = True,
                     mask_email: bool = True, mask_bank: bool = True) -> tuple[str, int]:
    """Mask mobile numbers, 18-digit IDs, emails, and bank cards; return (new_text, hits)."""
    hits = 0
    out = text
    if mask_id:
        out, c = _RE_ID18.subn(r'\1********\2', out)
        hits += c
    if mask_bank:
        out, c = _RE_BANK.subn(r'\1********\2', out)
        hits += c
    if mask_phone:
        out, c = _RE_PHONE.subn(r'\1****\2', out)
        hits += c
    if mask_email:
        out, c = _RE_EMAIL.subn(r'\1***\2', out)
        hits += c
    return out, hits


def _style_header_row(ws, col_count: int) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    fill = PatternFill('solid', fgColor='EEF2FF')
    font = Font(bold=True, color='1E293B')
    thin = Side(style='thin', color='CBD5E1')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, col_count + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = fill
        cell.font = font
        cell.border = border
        cell.alignment = Alignment(vertical='center')
    ws.freeze_panes = 'A2'
    for col in range(1, col_count + 1):
        max_w = 8
        for row in ws.iter_rows(min_col=col, max_col=col, values_only=True):
            val = '' if row[0] is None else str(row[0])
            w = sum(2 if ord(ch) > 127 else 1 for ch in val)
            if w > max_w:
                max_w = w
        ws.column_dimensions[get_column_letter(col)].width = min(max_w + 4, 52)


def _out_file(path: str, options: dict, suffix: str, ext: str) -> str:
    out_dir = (options.get('out_dir') or '').strip()
    base_dir = out_dir or os.path.dirname(os.path.abspath(path))
    os.makedirs(base_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(path))[0]
    return _uniq_path(os.path.join(base_dir, f'{stem}{suffix}{ext}'))


# ============================================================ Word 新增功能
def docx_desensitize(path: str, options: dict) -> FileResult:
    d, tmp = _open_docx_compat(path)
    try:
        from docx.text.paragraph import Paragraph

        total = 0
        seen = set()
        parts = [d.element] + [
            sp for sec in d.sections
            for sp in (sec.header._element, sec.footer._element,
                       sec.first_page_header._element, sec.first_page_footer._element,
                       sec.even_page_header._element, sec.even_page_footer._element)
        ]
        for part in parts:
            if part in seen:
                continue
            seen.add(part)
            for el in part.iter(f'{{{_W_NS}}}p'):
                p = Paragraph(el, None)
                nodes = [
                    node for node in p._p.iter(f'{{{_W_NS}}}t')
                    if next((a for a in node.iterancestors() if a.tag == f'{{{_W_NS}}}p'), None) is p._p
                ]
                if not nodes:
                    continue
                full = ''.join(n.text or '' for n in nodes)
                masked, hits = desensitize_text(full)
                if hits:
                    total += hits
                    if len(nodes) == 1:
                        nodes[0].text = masked
                    else:
                        # Replace exact matched spans inside nodes to preserve run styles.
                        for pat, repl in (
                            (_RE_ID18, lambda m: m.group(1) + '********' + m.group(2)),
                            (_RE_BANK, lambda m: m.group(1) + '********' + m.group(2)),
                            (_RE_PHONE, lambda m: m.group(1) + '****' + m.group(2)),
                            (_RE_EMAIL, lambda m: m.group(1) + '***' + m.group(2)),
                        ):
                            for m in list(pat.finditer(''.join(n.text or '' for n in nodes))):
                                replace_text_nodes(nodes, m.group(0), repl(m), regex=False)
        if total == 0:
            if tmp and os.path.exists(tmp):
                os.remove(tmp)
            return FileResult(path, 'skipped', '未发现需脱敏的敏感信息')
        out, undo = _out_or_inplace(path, options, '_脱敏')
        out = _docx_finish(d, tmp, path, out)
        return FileResult(path, 'ok', f'脱敏 {total} 处敏感信息', out, undo=undo)
    except Exception as exc:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        return FileResult(path, 'fail', f'Word 脱敏失败: {exc}')


def docx_extract_tables_excel(path: str, options: dict) -> FileResult:
    d, tmp = _open_docx_compat(path)
    try:
        if not d.tables:
            return FileResult(path, 'skipped', '文档中不含表格')
        import openpyxl

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for idx, tbl in enumerate(d.tables, 1):
            ws = wb.create_sheet(title=f'表格{idx}')
            max_cols = 0
            for row in tbl.rows:
                vals = [cell.text.strip() for cell in row.cells]
                max_cols = max(max_cols, len(vals))
                ws.append(vals)
            if max_cols:
                _style_header_row(ws, max_cols)
        out = _out_file(path, options, '_表格', '.xlsx')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'提取 {len(d.tables)} 个表格', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'提取表格失败: {exc}')
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def docx_split_by_heading(path: str, options: dict) -> FileResult:
    import docx

    level = int(options.get('heading_level') or 1)
    level = 2 if level == 2 else 1
    target_styles = {f'Heading {level}', f'标题 {level}'}
    d, tmp = _open_docx_compat(path)
    try:
        sections: list[tuple[str, list[str]]] = []
        cur_title = '前言'
        cur_lines: list[str] = []
        heading_count = 0
        for p in d.paragraphs:
            style_name = getattr(getattr(p, 'style', None), 'name', '') or ''
            txt = p.text.strip()
            if style_name in target_styles and txt:
                heading_count += 1
                if cur_lines:
                    sections.append((cur_title, cur_lines))
                cur_title = txt
                cur_lines = [txt]
            else:
                if txt:
                    cur_lines.append(p.text)
        if cur_lines:
            sections.append((cur_title, cur_lines))
        if heading_count == 0 or len(sections) <= 1:
            return FileResult(path, 'skipped', f'未检测到可拆分的 {level} 级标题')

        stem = os.path.splitext(os.path.basename(path))[0]
        out_dir = (options.get('out_dir') or '').strip()
        if not out_dir:
            out_dir = os.path.join(os.path.dirname(os.path.abspath(path)), f'{stem}_按标题拆分')
        os.makedirs(out_dir, exist_ok=True)
        outputs = []
        for idx, (title, lines) in enumerate(sections, 1):
            safe_title = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', title)[:36].strip(' ._') or f'第{idx}节'
            out_path = _uniq_path(os.path.join(out_dir, f'{idx:02d}_{safe_title}.docx'))
            sub = docx.Document()
            for i, line in enumerate(lines):
                if i == 0 and (idx > 1 or sections[0][0] != '前言'):
                    sub.add_heading(line, level=level)
                else:
                    sub.add_paragraph(line)
            atomic_save(sub.save, out_path)
            outputs.append(out_path)
        return FileResult(path, 'ok', f'按 {level} 级标题拆分为 {len(outputs)} 份', out_dir, outputs=outputs)
    except Exception as exc:
        return FileResult(path, 'fail', f'按标题拆分失败: {exc}')
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def docx_word_stats(path: str, options: dict) -> FileResult:
    d, tmp = _open_docx_compat(path)
    try:
        import openpyxl

        paras = len(d.paragraphs)
        full = '\n'.join(p.text for p in d.paragraphs)
        no_ws = len(re.sub(r'\s+', '', full))
        cjk = len(re.findall(r'[\u4e00-\u9fff]', full))
        tables = len(d.tables)
        images = len(d.inline_shapes)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '字数统计'
        ws.append(['文件名', '段落数', '总字数(不含空白)', '中文字符数', '表格数', '内嵌图片数'])
        ws.append([os.path.basename(path), paras, no_ws, cjk, tables, images])
        _style_header_row(ws, 6)
        out = _out_file(path, options, '_字数统计', '.xlsx')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'{no_ws} 字（中文 {cjk}），{tables} 表，{images} 图', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'字数统计失败: {exc}')
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


# ============================================================ Excel 新增功能
def xlsx_desensitize(path: str, options: dict) -> FileResult:
    try:
        wb = _load_xlsx(path)
        try:
            total = 0
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if isinstance(cell.value, str) and cell.data_type != 'f' and not cell.value.startswith('='):
                            masked, hits = desensitize_text(cell.value)
                            if hits:
                                cell.value = masked
                                total += hits
            if total == 0:
                return FileResult(path, 'skipped', '未发现需脱敏的敏感信息')
            out, undo = _out_or_inplace(path, options, '_脱敏')
            atomic_save(wb.save, out)
            return FileResult(path, 'ok', f'脱敏 {total} 处敏感信息', out, undo=undo)
        finally:
            wb.close()
    except Exception as exc:
        return FileResult(path, 'fail', f'Excel 脱敏失败: {exc}')


def xlsx_beautify(path: str, options: dict) -> FileResult:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    try:
        wb = _load_xlsx(path)
        try:
            thin = Side(style='thin', color='CBD5E1')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            header_fill = PatternFill('solid', fgColor='EEF2FF')
            header_font = Font(bold=True, color='1E293B')
            body_align = Alignment(vertical='center')
            styled_sheets = 0
            for ws in wb.worksheets:
                max_r, max_c = _real_extent(ws)
                if max_r < 1 or max_c < 1:
                    continue
                styled_sheets += 1
                ws.freeze_panes = 'A2'
                col_widths = [8] * max_c
                for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c), 1):
                    for c_idx, cell in enumerate(row):
                        cell.border = border
                        cell.alignment = body_align
                        if r_idx == 1:
                            cell.fill = header_fill
                            cell.font = header_font
                        val = '' if cell.value is None else str(cell.value)
                        if val:
                            w = sum(2 if ord(ch) > 127 else 1 for ch in val)
                            if w > col_widths[c_idx]:
                                col_widths[c_idx] = w
                for col_i, max_w in enumerate(col_widths, 1):
                    ws.column_dimensions[get_column_letter(col_i)].width = min(max_w + 4, 52)
            if styled_sheets == 0:
                return FileResult(path, 'skipped', '工作簿无有效数据')
            out, undo = _out_or_inplace(path, options, '_美化')
            atomic_save(wb.save, out)
            return FileResult(path, 'ok', f'美化 {styled_sheets} 个工作表', out, undo=undo)
        finally:
            wb.close()
    except Exception as exc:
        return FileResult(path, 'fail', f'Excel 美化失败: {exc}')


def xlsx_merge_vertical(files: list, out_path: str) -> None:
    """Merge active sheets of multiple Excel workbooks vertically into one sheet."""
    import openpyxl

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = '纵向汇总'
    header_written = False
    max_cols = 0
    for f in files:
        wb = openpyxl.load_workbook(f, data_only=True)
        try:
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            if not header_written:
                hdr = ['来源文件'] + [str(c) if c is not None else '' for c in rows[0]]
                ws_out.append(hdr)
                max_cols = len(hdr)
                header_written = True
                data_rows = rows[1:]
            else:
                # Skip duplicate header if it matches the first row of first file.
                first_row = [str(c) if c is not None else '' for c in rows[0]]
                existing_hdr = [ws_out.cell(1, i).value or '' for i in range(2, max_cols + 1)]
                data_rows = rows[1:] if first_row == existing_hdr else rows
            src_name = os.path.basename(f)
            for row in data_rows:
                if not any(v is not None and str(v).strip() != '' for v in row):
                    continue
                ws_out.append([src_name] + list(row))
        finally:
            wb.close()
    if max_cols:
        _style_header_row(ws_out, max_cols)
    atomic_save(wb_out.save, out_path)


# ============================================================ PDF 新增功能
def pdf_reorder_pages(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter

    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    mode = options.get('reorder_mode') or '页面倒序'
    reader = None
    try:
        reader = open_pdf_reader(path, options.get('password') or '')
        total = len(reader.pages)
        if total == 0:
            return FileResult(path, 'skipped', 'PDF 无页面')
        if mode == '页面倒序':
            indices = list(range(total - 1, -1, -1))
        elif mode == '仅保留奇数页':
            indices = [i for i in range(total) if (i + 1) % 2 == 1]
        elif mode == '仅保留偶数页':
            indices = [i for i in range(total) if (i + 1) % 2 == 0]
        else:
            return FileResult(path, 'fail', f'未知重排模式: {mode}')
        if not indices:
            return FileResult(path, 'skipped', f'执行「{mode}」后无剩余页面')
        writer = PdfWriter()
        for i in indices:
            writer.add_page(reader.pages[i])
        out, undo = _out_or_inplace(path, options, '_重排')
        atomic_write_pdf(writer, out, reader=reader)
        reader = None
        return FileResult(path, 'ok', f'{mode}（保留 {len(indices)}/{total} 页）', out, undo=undo)
    except Exception as exc:
        return FileResult(path, 'fail', f'PDF 页面重排失败: {exc}')
    finally:
        close_pdf_reader(reader)


def pdf_extract_toc(path: str, options: dict) -> FileResult:
    import pymupdf

    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    try:
        doc = pymupdf.open(path)
        try:
            toc = doc.get_toc()
        finally:
            doc.close()
        if not toc:
            return FileResult(path, 'skipped', '该 PDF 不含书签目录')
        lines = []
        for level, title, page_no in toc:
            indent = '  ' * max(0, level - 1)
            lines.append(f'{indent}- {title} ...... 第 {page_no} 页')
        out = _out_file(path, options, '_目录', '.txt')

        def _save(dst):
            with open(dst, 'w', encoding='utf-8', newline='\n') as fh:
                fh.write('\n'.join(lines) + '\n')

        atomic_save(_save, out)
        return FileResult(path, 'ok', f'提取 {len(toc)} 条书签目录', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'提取目录失败: {exc}')


# ============================================================ 图片 新增功能
def image_compress_to_kb(path: str, options: dict) -> FileResult:
    from PIL import Image

    target_kb = max(10, int(options.get('target_kb') or 200))
    limit = target_kb * 1024
    try:
        with Image.open(path) as im:
            img = im.convert('RGB')
        ext = os.path.splitext(path)[1].lower()
        fmt = 'WEBP' if ext == '.webp' else 'JPEG'
        out_ext = '.webp' if fmt == 'WEBP' else '.jpg'

        def _encode(cur_img, q: int) -> bytes:
            buf = io.BytesIO()
            cur_img.save(buf, format=fmt, quality=q, optimize=True)
            return buf.getvalue()

        best = None
        cur = img
        for _scale_step in range(6):
            lo, hi = 15, 95
            cand = None
            while lo <= hi:
                mid = (lo + hi) // 2
                raw = _encode(cur, mid)
                if len(raw) <= limit:
                    cand = raw
                    lo = mid + 1
                else:
                    hi = mid - 1
            if cand is not None:
                best = cand
                break
            w, h = cur.size
            if w < 120 or h < 120:
                best = _encode(cur, 15)
                break
            cur = cur.resize((max(64, int(w * 0.85)), max(64, int(h * 0.85))), Image.LANCZOS)
        if best is None:
            best = _encode(cur, 15)

        out = _out_file(path, options, f'_压至{target_kb}KB', out_ext)

        def _save(dst):
            with open(dst, 'wb') as fh:
                fh.write(best)

        atomic_save(_save, out)
        return FileResult(path, 'ok', f'压缩至 {len(best) / 1024:.1f} KB（目标 ≤{target_kb} KB）', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'图片压缩失败: {exc}')


def image_trim_border(path: str, options: dict) -> FileResult:
    from PIL import Image, ImageChops

    tol = max(0, min(100, int(options.get('trim_tol') or 18)))
    try:
        with Image.open(path) as im:
            rgb = im.convert('RGB')
            bg_color = rgb.getpixel((0, 0))
            bg = Image.new('RGB', rgb.size, bg_color)
            diff = ImageChops.difference(rgb, bg)
            diff = diff.point(lambda p: 255 if p > tol else 0)
            bbox = diff.getbbox()
            if not bbox or bbox == (0, 0, rgb.width, rgb.height):
                return FileResult(path, 'skipped', '未检测到可裁剪的纯色边框')
            cropped = im.crop(bbox)
            out_dir = (options.get('out_dir') or '').strip()
            if out_dir:
                out = _out_file(path, options, '_去白边', os.path.splitext(path)[1] or '.png')
                undo = []
            else:
                bak = backup_file(path)
                out = os.path.abspath(path)
                undo = [{'src': bak, 'dst': path, 'kind': 'restore'}]
            atomic_save(cropped.save, out)
        return FileResult(
            path, 'ok',
            f'裁剪边框 {rgb.width}x{rgb.height} → {cropped.width}x{cropped.height}',
            out, undo=undo)
    except Exception as exc:
        return FileResult(path, 'fail', f'裁剪白边失败: {exc}')


# ============================================================ 文本 新增功能
def _save_text_preserving_codec(path: str, text: str, options: dict, tag: str) -> tuple[str, list]:
    enc = detect_encoding(path)
    with open(path, 'rb') as _fh:
        raw = _fh.read()
    newline = '\r\n' if b'\r\n' in raw else '\n'
    bom = b''
    for marker in (b'\xef\xbb\xbf', b'\xff\xfe\x00\x00', b'\x00\x00\xfe\xff', b'\xff\xfe', b'\xfe\xff'):
        if raw.startswith(marker):
            bom = marker
            break
    body_text = text.replace('\r\n', '\n').replace('\n', newline)
    enc_body = enc.replace('-sig', '')
    if enc.lower().startswith('utf-16'):
        enc_body = 'utf-16-be' if bom == b'\xfe\xff' else 'utf-16-le'
    elif enc.lower().startswith('utf-32'):
        enc_body = 'utf-32-be' if bom == b'\x00\x00\xfe\xff' else 'utf-32-le'
    payload = bom + body_text.encode(enc_body, errors='replace')
    out, undo = _out_or_inplace(path, options, tag)

    def _write(dst):
        with open(dst, 'wb') as fh:
            fh.write(payload)

    atomic_save(_write, out)
    return out, undo


def text_desensitize(path: str, options: dict) -> FileResult:
    try:
        text = read_text_auto(path)
        masked, hits = desensitize_text(text)
        if hits == 0:
            return FileResult(path, 'skipped', '未发现需脱敏的敏感信息')
        out, undo = _save_text_preserving_codec(path, masked, options, '_脱敏')
        return FileResult(path, 'ok', f'脱敏 {hits} 处敏感信息', out, undo=undo)
    except Exception as exc:
        return FileResult(path, 'fail', f'文本脱敏失败: {exc}')


def text_extract_entities(path: str, options: dict) -> FileResult:
    import openpyxl

    try:
        text = read_text_auto(path)
        rows = []
        seen = set()
        for kind, pat in (
            ('身份证号', _RE_ID18),
            ('手机号', _RE_PHONE),
            ('邮箱', _RE_EMAIL),
            ('网址', _RE_URL),
        ):
            for m in pat.finditer(text):
                val = m.group(0)
                if (kind, val) not in seen:
                    seen.add((kind, val))
                    rows.append((kind, val, os.path.basename(path)))
        if not rows:
            return FileResult(path, 'skipped', '未提取到手机号/邮箱/网址/身份证')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '提取信息'
        ws.append(['类型', '内容', '来源文件'])
        for r in rows:
            ws.append(list(r))
        _style_header_row(ws, 3)
        out = _out_file(path, options, '_信息提取', '.xlsx')
        atomic_save(wb.save, out)
        return FileResult(path, 'ok', f'提取 {len(rows)} 条信息', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'信息提取失败: {exc}')


def text_line_transform(path: str, options: dict) -> FileResult:
    mode = options.get('line_mode') or '行升序排序'
    kw = options.get('line_kw') or ''
    prefix = options.get('line_prefix') or ''
    suffix = options.get('line_suffix') or ''
    try:
        text = read_text_auto(path)
        trailing = text.endswith('\n')
        lines = text.splitlines()
        if mode == '行升序排序':
            new_lines = sorted(lines)
        elif mode == '行降序排序':
            new_lines = sorted(lines, reverse=True)
        elif mode == '仅保留含关键词行':
            if not kw:
                return FileResult(path, 'skipped', '未填写筛选关键词')
            new_lines = [ln for ln in lines if kw in ln]
        elif mode == '删除含关键词行':
            if not kw:
                return FileResult(path, 'skipped', '未填写筛选关键词')
            new_lines = [ln for ln in lines if kw not in ln]
        elif mode == '每行加前后缀':
            new_lines = [f'{prefix}{ln}{suffix}' for ln in lines]
        else:
            return FileResult(path, 'fail', f'未知行处理模式: {mode}')
        if new_lines == lines:
            return FileResult(path, 'skipped', '文本内容未变化')
        new_text = '\n'.join(new_lines) + ('\n' if trailing and new_lines else '')
        out, undo = _save_text_preserving_codec(path, new_text, options, '_行处理')
        return FileResult(path, 'ok', f'{mode}（{len(lines)} → {len(new_lines)} 行）', out, undo=undo)
    except Exception as exc:
        return FileResult(path, 'fail', f'文本行处理失败: {exc}')


# ============================================================ 文件整理 新增功能
def files_flatten_dir(path: str, options: dict) -> FileResult:
    from engine.backups import is_backup_path

    root = os.path.abspath(path)
    if not os.path.isdir(root):
        return FileResult(path, 'skipped', '请选择文件夹以拍平子目录')
    out_dir = (options.get('out_dir') or '').strip()
    target_root = os.path.abspath(out_dir) if out_dir else root
    os.makedirs(target_root, exist_ok=True)
    moved = 0
    undo: list = []
    for dp, dns, fns in os.walk(root):
        dns[:] = [d for d in dns if d != '备份' and not is_backup_path(os.path.join(dp, d))]
        if os.path.abspath(dp) == target_root:
            continue
        for fn in fns:
            src = os.path.join(dp, fn)
            if is_backup_path(src):
                continue
            dst = _uniq_path(os.path.join(target_root, fn))
            if out_dir:
                shutil.copy2(src, dst)
            else:
                shutil.move(src, dst)
                undo.append({'src': src, 'dst': dst, 'kind': 'move'})
            moved += 1
    if moved == 0:
        return FileResult(path, 'skipped', '子目录中没有需要提取的文件')
    action_txt = '复制到' if out_dir else '拍平移动到'
    return FileResult(path, 'ok', f'已将子目录 {moved} 个文件{action_txt} {target_root}', target_root, undo=undo)


def _md5_file(fp: str) -> str:
    h = hashlib.md5()
    with open(fp, 'rb') as fh:
        for chunk in iter(lambda: fh.read(65536), b''):
            h.update(chunk)
    return h.hexdigest()


def files_diff_dirs(path: str, options: dict) -> FileResult:
    import openpyxl
    from engine.backups import is_backup_path

    left = os.path.abspath(path)
    right_raw = (options.get('compare_dir') or '').strip()
    if not os.path.isdir(left):
        return FileResult(path, 'fail', '请先选择左侧基准文件夹')
    if not right_raw or not os.path.isdir(right_raw):
        return FileResult(path, 'fail', '请先选择有效的对比文件夹')
    right = os.path.abspath(right_raw)

    def _scan(base_dir: str) -> dict[str, str]:
        mapping = {}
        for dp, dns, fns in os.walk(base_dir):
            dns[:] = [d for d in dns if d != '备份' and not is_backup_path(os.path.join(dp, d))]
            for fn in fns:
                fp = os.path.join(dp, fn)
                if is_backup_path(fp):
                    continue
                rel = os.path.relpath(fp, base_dir).replace('\\', '/')
                mapping[rel] = fp
        return mapping

    left_map = _scan(left)
    right_map = _scan(right)
    all_rels = sorted(set(left_map) | set(right_map))
    diffs = []
    for rel in all_rels:
        lf = left_map.get(rel)
        rf = right_map.get(rel)
        if lf and not rf:
            diffs.append((rel, '仅左侧有', os.path.getsize(lf), ''))
        elif rf and not lf:
            diffs.append((rel, '仅右侧有', '', os.path.getsize(rf)))
        else:
            ls, rs = os.path.getsize(lf), os.path.getsize(rf)
            if ls != rs or _md5_file(lf) != _md5_file(rf):
                diffs.append((rel, '内容不同', ls, rs))
    if not diffs:
        return FileResult(path, 'skipped', f'两个文件夹完全一致（共核对 {len(all_rels)} 个文件）')

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '目录差异'
    ws.append(['相对路径', '差异状态', '左侧大小(B)', '右侧大小(B)'])
    for r in diffs:
        ws.append(list(r))
    _style_header_row(ws, 4)
    out = _out_file(left, options, '_差异对比', '.xlsx')
    atomic_save(wb.save, out)
    return FileResult(path, 'ok', f'发现 {len(diffs)} 处差异（共核对 {len(all_rels)} 项）', out)
