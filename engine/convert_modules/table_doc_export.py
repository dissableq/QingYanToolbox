# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 表格、文本、HTML 与图片互转（Excel/CSV/TXT/HTML/图片 ↔ Office/PDF/JSON）。"""
from __future__ import annotations

import os
import shutil
import tempfile

from engine.convert_modules.com_session import (
    IMG_EXTS,
    _NoOfficeError,
    _conv_out_dir,
    _out_path,
    _xls_to_xlsx,
)
from engine.core import FileResult
from engine.ops import TXT_EXTS, read_text_auto
from engine.safety import atomic_save


# ============================================ Excel → CSV / HTML
def convert_excel_to_csv(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls', '.et'):
        return FileResult(path, 'skipped', f'非 Excel 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.csv')
    tmpdir = None
    try:
        import csv
        import openpyxl
        src = path
        if ext in ('.xls', '.et'):
            # openpyxl 只认 OOXML, 旧格式先用 Office/WPS 另存为 xlsx
            tmpdir = tempfile.mkdtemp(prefix='qy_xls_')
            src = _xls_to_xlsx(path, tmpdir)
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        with open(out, 'w', encoding='utf-8-sig', newline='') as fh:
            w = csv.writer(fh)
            n = 0
            for row in ws.iter_rows(values_only=True):
                w.writerow(['' if c is None else c for c in row])
                n += 1
        wb.close()
        if n == 0:
            os.remove(out)
            return FileResult(path, 'skipped', '首表无数据')
    except _NoOfficeError as e:
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'Excel→CSV 失败: {e}')
    finally:
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)
    return FileResult(path, 'ok', f'→ CSV ({n} 行)', out)


def convert_excel_to_html(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls', '.et'):
        return FileResult(path, 'skipped', f'非 Excel 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.html')
    tmpdir = None
    try:
        import datetime as _dt
        import openpyxl
        from html import escape
        src = path
        if ext in ('.xls', '.et'):
            tmpdir = tempfile.mkdtemp(prefix='qy_xls_')
            src = _xls_to_xlsx(path, tmpdir)
        wb = openpyxl.load_workbook(src, data_only=True)
        buf = ['<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">'
               '<title>' + escape(os.path.basename(path)) +
               '</title><style>body{font-family:"微软雅黑",sans-serif;'
               'margin:2em;}table{border-collapse:collapse;margin-bottom:2em;}'
               'td,th{border:1px solid #bbb;padding:5px 9px;font-size:13px;}'
               'th{background:#f0f4f8;}h3{margin-bottom:.3em;}'
               'td.r{text-align:right;}td.c{text-align:center;}'
               '</style></head><body>']

        def _cell_html(c):
            """单元格 → <td>…</td>, 保留粗斜/颜色/底色/对齐/数字格式。"""
            v = c.value
            if v is None:
                return '<td></td>'
            if isinstance(v, (_dt.datetime, _dt.date)):
                txt = (v.strftime('%Y-%m-%d %H:%M:%S')
                       if isinstance(v, _dt.datetime)
                       else v.strftime('%Y-%m-%d'))
                cls, style = ' class="r"', ''
            elif isinstance(v, bool):
                txt, cls, style = ('TRUE' if v else 'FALSE'), '', ''
            elif isinstance(v, (int, float)):
                nf = c.number_format or ''
                cls = ' class="r"'
                if '%' in nf:
                    txt = f'{v * 100:g}%'
                elif '¥' in nf or '$' in nf:
                    txt = ('¥' if '¥' in nf else '$') + f'{v:,.2f}'
                elif nf.startswith('#,##0'):
                    txt = f'{v:,.{2 if "0.00" in nf else 0}f}'
                else:
                    txt = f'{v:g}'
                style = ''
            else:
                txt, cls, style = str(v), '', ''
            styles = []
            f = c.font
            try:
                if f.bold:
                    styles.append('font-weight:bold')
                if f.italic:
                    styles.append('font-style:italic')
                rgb = getattr(f.color, 'rgb', None)
                if isinstance(rgb, str) and len(rgb) >= 6:
                    styles.append(f'color:#{rgb[-6:]}')
            except Exception:
                pass
            try:
                fill = c.fill
                fg = getattr(fill, 'fgColor', None)
                rgb = getattr(fg, 'rgb', None)
                if fill is not None and str(
                        getattr(fill, 'patternType', '')) != 'none' \
                        and isinstance(rgb, str) and len(rgb) >= 6 \
                        and rgb[-6:].upper() not in ('000000', 'FFFFFF'):
                    styles.append(f'background:#{rgb[-6:]}')
            except Exception:
                pass
            try:
                al = c.alignment
                h = str(getattr(al, 'horizontal', '') or '')
                if h in ('center', 'right') and not cls:
                    cls = f' class="{h[0]}"'
            except Exception:
                pass
            if styles:
                style = f' style="{";".join(styles)}"'
            return f'<td{cls}{style}>{escape(txt)}</td>'

        for ws in wb.worksheets:
            buf.append(f'<h3>{escape(ws.title)}</h3><table>')
            for row in ws.iter_rows():
                buf.append('<tr>' + ''.join(_cell_html(c) for c in row)
                           + '</tr>')
            buf.append('</table>')
        wb.close()
        buf.append('</body></html>')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(buf))
    except _NoOfficeError as e:
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'Excel→HTML 失败: {e}')
    finally:
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)
    return FileResult(path, 'ok', '→ HTML 网页(单元格格式保留)', out)


# ============================================ 图片 → PDF
def convert_image_to_pdf(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_EXTS:
        return FileResult(path, 'skipped', f'非图片文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.pdf')
    try:
        from reportlab.lib.utils import ImageReader
        from reportlab.pdfgen import canvas as rl_canvas
        from PIL import Image

        with Image.open(path) as im:
            # 动图(GIF)与多帧 TIFF: 每帧一页, 否则只保留首帧会丢内容
            frames = []
            try:
                n = getattr(im, 'n_frames', 1)
            except Exception:
                n = 1
            for i in range(max(1, n)):
                im.seek(i)
                frames.append(im.convert('RGB'))
        c = rl_canvas.Canvas(out)
        n_pages = 0
        for fr in frames:
            w, h = fr.size
            c.setPageSize((w, h))
            c.drawImage(ImageReader(fr), 0, 0, width=w, height=h)
            c.showPage()
            n_pages += 1
        c.save()
    except Exception as e:
        return FileResult(path, 'fail', f'图片→PDF 失败: {e}')
    return FileResult(path, 'ok',
                      f'→ PDF(原图尺寸, {n_pages} 页)', out)


# ============================================ 文本 → Word (HTML→PDF 类似)
def convert_text_to_word(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in TXT_EXTS and ext not in ('.md', '.ini', '.yaml', '.yml'):
        return FileResult(path, 'skipped', f'非文本文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.docx')
    try:
        import docx
        text = read_text_auto(path)
        d = docx.Document()
        try:
            d.styles['Normal'].font.name = '微软雅黑'
        except Exception:
            pass
        first = True
        for line in text.splitlines():
            p = d.add_paragraph()
            p.add_run(line.rstrip('\r'))
            if first and line.strip():
                # 首行非空 → 设为标题, 便于生成目录
                try:
                    p.style = d.styles['Heading 1']
                except Exception:
                    pass
                first = False
        atomic_save(d.save, out)
    except Exception as e:
        return FileResult(path, 'fail', f'文本→Word 失败: {e}')
    return FileResult(path, 'ok', '→ Word 可编辑文档', out)


# ==================================================== CSV → Excel
def convert_csv_to_excel(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.csv', '.tsv', '.txt'):
        return FileResult(path, 'skipped', f'非 CSV 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.xlsx')
    try:
        import csv
        import openpyxl
        delim = '\t' if ext == '.tsv' else ','
        # 编码自动探测: csv 常是 GBK/UTF-8-BOM
        text = read_text_auto(path)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = os.path.splitext(os.path.basename(path))[0][:31] or 'Sheet1'
        n = 0
        for row in csv.reader(text.splitlines(), delimiter=delim):
            if not row:
                continue
            ws.append(row)
            n += 1
        if n == 0:
            return FileResult(path, 'skipped', 'CSV 无数据行')
        for c in ws[1]:
            c.font = openpyxl.styles.Font(bold=True)
        ws.freeze_panes = 'A2'
        atomic_save(wb.save, out)
    except Exception as e:
        return FileResult(path, 'fail', f'CSV→Excel 失败: {e}')
    return FileResult(path, 'ok', f'→ Excel({n} 行, 表头已冻结)', out)


# ==================================================== Excel → Word
def convert_excel_to_word(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls', '.et'):
        return FileResult(path, 'skipped', f'非 Excel 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.docx')
    tmpdir = None
    try:
        import datetime as _dt
        import docx
        import openpyxl
        from docx.enum.table import WD_TABLE_ALIGNMENT
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Cm, Pt, RGBColor

        src = path
        if ext in ('.xls', '.et'):
            tmpdir = tempfile.mkdtemp(prefix='qy_xls_')
            src = _xls_to_xlsx(path, tmpdir)

        # 保真必须读单元格对象(values_only 拿不到字体/颜色/对齐),
        # 且要非只读模式才有 style 信息
        wb = openpyxl.load_workbook(src, data_only=True)
        d = docx.Document()
        try:
            d.styles['Normal'].font.name = '微软雅黑'
            d.styles['Normal'].font.size = Pt(10)
        except Exception:
            pass

        def _fmt_cell_val(v, num_fmt):
            """单元格值 → (文本, 右对齐?) 。日期按 Excel 显示格式走。"""
            if v is None:
                return '', False
            if isinstance(v, (_dt.datetime, _dt.date)):
                if isinstance(v, _dt.datetime):
                    return v.strftime('%Y-%m-%d %H:%M:%S'), True
                return v.strftime('%Y-%m-%d'), True
            if isinstance(v, bool):
                return ('TRUE' if v else 'FALSE'), False
            if isinstance(v, (int, float)):
                # 货币/百分比格式按 Excel 显示还原, 否则 1234.5 会变 1234.500
                nf = (num_fmt or '')
                if '%' in nf:
                    return f'{v * 100:g}%', True
                if '¥' in nf or '$' in nf:
                    sym = '¥' if '¥' in nf else '$'
                    return f'{sym}{v:,.2f}', True
                if nf.startswith('#,##0'):
                    dec = 2 if '0.00' in nf else 0
                    return f'{v:,.{dec}f}', True
                return (f'{v:g}', True)
            return str(v), False

        def _xl_color(c):
            """openpyxl 颜色对象 → RGBColor 或 None。"""
            rgb = getattr(c, 'rgb', None)
            if isinstance(rgb, str) and len(rgb) >= 6:
                h = rgb[-6:]
                try:
                    return RGBColor.from_string(h)
                except Exception:
                    return None
            return None

        def _apply_to_par(par, cell):
            """把 Excel 单元格格式搬到 Word 段落 run 上(par.runs 已非空)。"""
            if cell is None or not par.runs:
                return
            run = par.runs[0]
            f = cell.font
            try:
                if f.bold:
                    run.bold = True
                if f.italic:
                    run.italic = True
                if f.underline:
                    run.font.underline = True
                sz = f.size
                if sz:
                    # openpyxl Font.size is a float/int point value (no .pt attr)
                    pt_val = float(sz.pt) if hasattr(sz, 'pt') else float(sz)
                    run.font.size = Pt(round(pt_val, 1))
                col = _xl_color(f.color)
                if col is not None:
                    run.font.color.rgb = col
            except Exception:
                pass

        try:
            for ws in wb.worksheets:
                d.add_heading(ws.title, level=1)
                tbl = None
                for _ri, row in enumerate(ws.iter_rows(), 1):
                    vals, fmts = [], []
                    for c in row:
                        txt, right = _fmt_cell_val(c.value,
                                                  getattr(c, 'number_format', None))
                        vals.append(txt)
                        fmts.append((c, right))
                    if not any(v.strip() for v in vals):
                        continue
                    is_first_row = tbl is None
                    if is_first_row:
                        tbl = d.add_table(rows=1, cols=len(vals))
                        tbl.style = 'Table Grid'
                        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                        # 列宽: 按 Excel 列宽等比映射到 16cm 可用宽
                        widths = []
                        for i in range(len(vals)):
                            try:
                                cd = ws.column_dimensions[
                                    openpyxl.utils.get_column_letter(i + 1)]
                                widths.append(float(cd.width or 9))
                            except Exception:
                                widths.append(9.0)
                        tot = sum(widths) or 1.0
                        scale = 16.0 / tot
                        for i, w in enumerate(widths):
                            for r in tbl.rows:
                                r.cells[i].width = Cm(max(0.8, w * scale))
                    cells = tbl.rows[0].cells if is_first_row else tbl.add_row().cells
                    for i, (txt, right) in enumerate(fmts):
                        if i >= len(cells):
                            break
                        cell_obj = row[i] if i < len(row) else None
                        cells[i].text = ''
                        par = cells[i].paragraphs[0]
                        par.add_run(vals[i])
                        if right:
                            par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        if is_first_row:
                            par.runs[0].bold = True        # 表头行加粗
                        _apply_to_par(par, cell_obj)
                if tbl is None:
                    d.add_paragraph('(本工作表无数据)')
        finally:
            wb.close()
        atomic_save(d.save, out)
    except _NoOfficeError as e:
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'Excel→Word 失败: {e}')
    finally:
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)
    return FileResult(path, 'ok', '→ Word(单元格格式保留, 可编辑)', out)


# ==================================================== Excel → JSON
def convert_excel_to_json(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.xlsx', '.xlsm', '.xls', '.et'):
        return FileResult(path, 'skipped', f'非 Excel 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.json')
    tmpdir = None
    try:
        import json as _json
        import openpyxl
        src = path
        if ext in ('.xls', '.et'):
            tmpdir = tempfile.mkdtemp(prefix='qy_xls_')
            src = _xls_to_xlsx(path, tmpdir)
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        try:
            data = {}
            for ws in wb.worksheets:
                rows = [['' if c is None else c for c in row]
                        for row in ws.iter_rows(values_only=True)]
                rows = [r for r in rows if any(str(c).strip() for c in r)]
                if not rows:
                    data[ws.title] = []
                    continue
                header = [str(h) if str(h).strip() else f'列{i + 1}'
                          for i, h in enumerate(rows[0])]
                objs = []
                for r in rows[1:]:
                    # 列数多于表头时补键, 少于则留空, 保证对象结构一致
                    padded = list(r) + [''] * (len(header) - len(r))
                    objs.append({header[i]: (padded[i] if i < len(padded) else '')
                                 for i in range(len(header))})
                data[ws.title] = objs
        finally:
            wb.close()

        def _write_json(tmp_dst: str) -> None:
            with open(tmp_dst, 'w', encoding='utf-8') as fh:
                _json.dump(data, fh, ensure_ascii=False, indent=2, default=str)

        atomic_save(_write_json, out)
    except _NoOfficeError as e:
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'Excel→JSON 失败: {e}')
    finally:
        if tmpdir:
            shutil.rmtree(tmpdir, ignore_errors=True)
    return FileResult(path, 'ok',
                      f'→ JSON({len(data)} 个工作表, 按表头建对象)', out)


# ==================================================== HTML → Word
def convert_html_to_word(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.html', '.htm'):
        return FileResult(path, 'skipped', f'非 HTML 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.docx')
    try:
        import docx
        from html.parser import HTMLParser

        class _P(HTMLParser):
            """HTML → (样式名, [(文本, 是否加粗), ...]) 序列; 只认块级标签, 不执行任何脚本。"""

            SKIP = {'script', 'style', 'head', 'title'}
            VOID = {
                'meta', 'link', 'br', 'hr', 'img', 'input', 'area',
                'base', 'col', 'embed', 'source', 'track', 'wbr',
            }

            def __init__(self):
                super().__init__(convert_charrefs=True)
                self.blocks = []
                self.cur = []
                self.skip_depth = 0
                self.bold_depth = 0
                self.style = 'Normal'

            def handle_starttag(self, tag, attrs):
                if tag in self.VOID:
                    return
                if tag in self.SKIP:
                    self.skip_depth += 1
                    return
                if self.skip_depth:
                    return
                if tag in ('h1', 'h2', 'h3', 'h4'):
                    self._flush()
                    self.style = 'Heading ' + tag[1]
                elif tag in ('h5', 'h6'):
                    self._flush()
                    self.style = 'Heading 3'
                elif tag == 'p':
                    self._flush()
                    self.style = 'Normal'
                elif tag == 'li':
                    self._flush()
                    self.style = 'List Bullet'
                elif tag in ('strong', 'b'):
                    self.bold_depth += 1

            def handle_startendtag(self, tag, attrs):
                return

            def handle_endtag(self, tag):
                if tag in self.VOID:
                    return
                if tag in self.SKIP:
                    self.skip_depth = max(0, self.skip_depth - 1)
                    return
                if self.skip_depth:
                    return
                if tag in ('strong', 'b'):
                    self.bold_depth = max(0, self.bold_depth - 1)
                elif tag in ('p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li'):
                    self._flush()

            def handle_data(self, data):
                # data 可能为 None(某些 CDATA/注释边界), 直接拼会 TypeError
                if not self.skip_depth and data:
                    self.cur.append((data, self.bold_depth > 0))

            def _flush(self):
                full_text = ''.join(t for t, _b in self.cur).strip()
                if full_text:
                    # Trim leading/trailing whitespace across chunks while preserving bold spans
                    merged: list[tuple[str, bool]] = []
                    for txt, is_bold in self.cur:
                        if not txt:
                            continue
                        if merged and merged[-1][1] == is_bold:
                            merged[-1] = (merged[-1][0] + txt, is_bold)
                        else:
                            merged.append((txt, is_bold))
                    if merged:
                        merged[0] = (merged[0][0].lstrip(), merged[0][1])
                        merged[-1] = (merged[-1][0].rstrip(), merged[-1][1])
                    runs = [(t, b) for t, b in merged if t]
                    if runs:
                        self.blocks.append((self.style, runs))
                self.cur = []
                self.style = 'Normal'

        p = _P()
        p.feed(read_text_auto(path))
        p.close()
        p._flush()
        d = docx.Document()
        try:
            d.styles['Normal'].font.name = '微软雅黑'
        except Exception:
            pass
        for style, runs in p.blocks:
            par = d.add_paragraph()
            try:
                par.style = d.styles[style]
            except Exception:
                pass
            for txt, is_bold in runs:
                run = par.add_run(txt)
                if is_bold:
                    run.bold = True
        if not p.blocks:
            return FileResult(path, 'skipped', 'HTML 无正文文本')
        atomic_save(d.save, out)
    except Exception as e:
        return FileResult(path, 'fail', f'HTML→Word 失败: {e}')
    return FileResult(path, 'ok',
                      f'→ Word({len(p.blocks)} 段, 可编辑)', out)


# ==================================================== 图片 → Word
def convert_image_to_word(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_EXTS:
        return FileResult(path, 'skipped', f'非图片文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.docx')
    try:
        import docx
        from docx.shared import Cm
        from PIL import Image

        d = docx.Document()
        try:
            d.styles['Normal'].font.name = '微软雅黑'
        except Exception:
            pass
        # A4 可用宽度约 16cm, 超过则等比缩到页宽内(不放大不满页的小图)
        max_w_cm = 16.0
        n = 0
        frames = []
        try:
            with Image.open(path) as im:
                try:
                    nf = getattr(im, 'n_frames', 1)
                except Exception:
                    nf = 1
                for i in range(max(1, nf)):
                    im.seek(i)
                    frames.append(im.convert('RGB'))
            direct_ok = nf == 1 and ext in ('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.tif', '.tiff')
            for fr in frames:
                w_px, h_px = fr.size
                if w_px <= 0:
                    continue
                w_cm = min(max_w_cm, w_px / 96 * 2.54)
                h_cm = h_px / w_px * w_cm
                if direct_ok:
                    d.add_picture(path, width=Cm(w_cm))
                else:
                    import io
                    buf = io.BytesIO()
                    fr.save(buf, format='PNG')
                    buf.seek(0)
                    d.add_picture(buf, width=Cm(w_cm))
                if h_cm > 22:
                    d.add_page_break()
                n += 1
        finally:
            for fr in frames:
                try:
                    fr.close()
                except Exception:
                    pass
        if n == 0:
            return FileResult(path, 'skipped', '图片尺寸异常')
        atomic_save(d.save, out)
    except Exception as e:
        return FileResult(path, 'fail', f'图片→Word 失败: {e}')
    return FileResult(path, 'ok', f'→ Word(插入 {n} 张图片, 可编辑)', out)
