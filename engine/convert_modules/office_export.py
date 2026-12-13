# -*- coding: utf-8 -*-
"""青雁批量工具箱 — Office 文档导出转换（Office→PDF、Word→TXT/HTML/MD、PPT→TXT/图片）。"""
from __future__ import annotations

import os
import shutil
import tempfile

from engine.convert_modules.com_session import (
    OFFICE_EXTS,
    _NoOfficeError,
    _com_read_text,
    _conv_out_dir,
    _office_to_pdf,
    _out_path,
)
from engine.core import FileResult
from engine.office_ops import _uniq_path


def convert_office_to_pdf(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in OFFICE_EXTS:
        return FileResult(path, 'skipped', f'非 Office 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.pdf')
    try:
        _office_to_pdf(path, out)
    except _NoOfficeError as e:
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'转换失败: {e}')
    size = os.path.getsize(out) if os.path.exists(out) else 0
    return FileResult(path, 'ok', f'→ PDF ({size / 1024:.0f} KB)', out)


# ================================================ Word → TXT / HTML
def convert_word_to_text(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.docx', '.docm', '.doc', '.wps'):
        return FileResult(path, 'skipped', f'非 Word 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.txt')
    try:
        if ext in ('.docx', '.docm'):
            import docx
            d = docx.Document(path)
            parts = [p.text for p in d.paragraphs]
            for tbl in d.tables:
                for row in tbl.rows:
                    parts.append('\t'.join(c.text for c in row.cells))
            content = '\n'.join(parts)
        else:
            # .doc 二进制: 走 COM 读全文
            content = _com_read_text(path, 'word')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write(content)
    except Exception as e:
        return FileResult(path, 'fail', f'Word→TXT 失败: {e}')
    return FileResult(path, 'ok', '→ TXT 文本', out)


def _run_html(r, base_pt=None) -> str:
    """Word run → HTML 片段(粗体/斜体/删除线/下划线/颜色/字号/高亮)。

    颜色与字号只在与正文基准有差异时才写 style, 避免全文刷满内联样式。
    """
    from html import escape
    t = escape(r.text or '')
    if not t:
        return ''
    if r.font.strike:
        t = f'<del>{t}</del>'
    if r.bold:
        t = f'<strong>{t}</strong>'
    if r.italic:
        t = f'<em>{t}</em>'
    if r.font.underline:
        t = f'<u>{t}</u>'
    styles = []
    col = getattr(r.font.color, 'rgb', None)
    try:
        if col is not None and str(col) not in ('None', ''):
            styles.append(f'color:#{col}')
    except Exception:
        pass
    try:
        sz = r.font.size
        if sz is not None and base_pt and abs(float(sz.pt) - base_pt) > 0.5:
            styles.append(f'font-size:{round(float(sz.pt), 1)}pt')
        elif sz is not None and not base_pt:
            styles.append(f'font-size:{round(float(sz.pt), 1)}pt')
    except Exception:
        pass
    hl = getattr(r.font, 'highlight_color', None)
    try:
        if hl is not None and str(hl) not in ('None', 'NONE', '0'):
            styles.append(f'background-color:{WD_HL_CSS.get(str(hl), "yellow")}')
    except Exception:
        pass
    if styles:
        t = f'<span style="{";".join(styles)}">{t}</span>'
    return t


# python-docx 高亮枚举 → CSS 颜色
WD_HL_CSS = {
    'YELLOW': '#ffff00', 'BRIGHT_GREEN': '#00ff00', 'TURQUOISE': '#00ffff',
    'PINK': '#ff00ff', 'BLUE': '#0000ff', 'RED': '#ff0000',
    'DARK_BLUE': '#000080', 'TEAL': '#008080', 'GREEN': '#008000',
    'VIOLET': '#800080', 'DARK_RED': '#800000', 'DARK_YELLOW': '#808000',
    'GRAY_50': '#808080', 'GRAY_25': '#c0c0c0', 'BLACK': '#000000',
}


def _runs_md(runs, base_pt=None) -> str:
    """Word run 序列 → Markdown 行内文本。

    粗体/斜体/删除线用 Markdown 语法; 颜色/字号/下划线/高亮 Markdown
    没有对应记法, 退化为行内 HTML(主流 MD 渲染器都支持), 尽量不丢格式。
    先转义 Markdown 特殊字符, 避免正文里的 * _ 被误当格式符。
    """
    out = []
    for r in runs:
        t = (r.text or '')
        if not t:
            continue
        # 转义: 只转行内格式符, 不动中文标点
        t = t.replace('\\', '\\\\').replace('*', '\\*')
        t = t.replace('_', '\\_').replace('`', '\\`')
        if r.font.strike:
            t = f'~~{t}~~'
        if r.bold:
            t = f'**{t}**'
        if r.italic:
            t = f'*{t}*'
        styles = []
        try:
            if r.font.underline:
                t = f'<u>{t}</u>'
        except Exception:
            pass
        col = getattr(r.font.color, 'rgb', None)
        try:
            if col is not None and str(col) not in ('None', ''):
                styles.append(f'color:#{col}')
        except Exception:
            pass
        try:
            sz = r.font.size
            if sz is not None and base_pt and abs(float(sz.pt) - base_pt) > 0.5:
                styles.append(f'font-size:{round(float(sz.pt), 1)}pt')
        except Exception:
            pass
        hl = getattr(r.font, 'highlight_color', None)
        try:
            if hl is not None and str(hl) not in ('None', 'NONE', '0'):
                styles.append(
                    f'background-color:{WD_HL_CSS.get(str(hl), "yellow")}')
        except Exception:
            pass
        if styles:
            t = f'<span style="{";".join(styles)}">{t}</span>'
        out.append(t)
    return ''.join(out)


def convert_word_to_html(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.docx', '.docm'):
        return FileResult(path, 'skipped',
                          f'Word→HTML 仅支持 .docx(收到 {ext}); '
                          '旧版 .doc 可先转 PDF 或另存为 docx')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.html')
    try:
        import docx
        from html import escape
        d = docx.Document(path)
        # 正文基准字号(用于只标差异, 不给全文刷内联样式)
        try:
            base_pt = float(d.styles['Normal'].font.size.pt)
        except Exception:
            base_pt = 11.0
        buf = ['<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">'
               '<title>' + escape(os.path.basename(path)) +
               '</title><style>body{font-family:"微软雅黑",sans-serif;'
               'max-width:860px;margin:2em auto;line-height:1.8;}'
               'table{border-collapse:collapse;width:100%;}'
               'td,th{border:1px solid #bbb;padding:6px 10px;}'
               '</style></head><body>']
        for p in d.paragraphs:
            # run 级格式: 粗体/斜体/删除线/下划线/颜色/字号/高亮逐段拼装
            html_text = ''.join(_run_html(r, base_pt)
                                for r in p.runs) if p.runs else escape(p.text)
            text = html_text
            if not (text and text.strip()):
                buf.append('<p>&nbsp;</p>')
                continue
            style = (p.style.name or '').lower()
            if style.startswith('title'):
                buf.append(f'<h1>{text}</h1>')
            elif style.startswith('heading 1'):
                buf.append(f'<h1>{text}</h1>')
            elif style.startswith('heading 2'):
                buf.append(f'<h2>{text}</h2>')
            elif style.startswith('heading 3'):
                buf.append(f'<h3>{text}</h3>')
            elif 'list' in style:
                buf.append(f'<li>{text}</li>')
            else:
                buf.append(f'<p>{text}</p>')
        for tbl in d.tables:
            buf.append('<table>')
            for row in tbl.rows:
                buf.append('<tr>' + ''.join(
                    f'<td>{escape(c.text)}</td>' for c in row.cells) + '</tr>')
            buf.append('</table>')
        buf.append('</body></html>')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(buf))
    except Exception as e:
        return FileResult(path, 'fail', f'Word→HTML 失败: {e}')
    return FileResult(path, 'ok', '→ HTML 网页', out)


# ==================================================== Word → Markdown
def convert_word_to_md(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.docx', '.docm'):
        return FileResult(path, 'skipped',
                          f'Word→Markdown 仅支持 .docx(收到 {ext})')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.md')
    try:
        import docx
        d = docx.Document(path)
        try:
            base_pt = float(d.styles['Normal'].font.size.pt)
        except Exception:
            base_pt = 11.0
        buf = []
        for p in d.paragraphs:
            style = (p.style.name or '').lower()
            text = _runs_md(p.runs, base_pt) if p.runs else (p.text or '')
            if not text.strip():
                buf.append('')
                continue
            if style.startswith('title'):
                buf.append(f'# {text}')
            elif style.startswith('heading 1'):
                buf.append(f'# {text}')
            elif style.startswith('heading 2'):
                buf.append(f'## {text}')
            elif style.startswith('heading 3'):
                buf.append(f'### {text}')
            elif style.startswith('heading 4'):
                buf.append(f'#### {text}')
            elif 'list number' in style:
                buf.append(f'1. {text}')
            elif 'list' in style:
                buf.append(f'- {text}')
            elif 'quote' in style:
                buf.append(f'> {text}')
            else:
                buf.append(text)
        for tbl in d.tables:
            buf.append('')
            for ri, row in enumerate(tbl.rows):
                cells = [c.text.replace('\n', ' ').strip() for c in row.cells]
                buf.append('| ' + ' | '.join(cells) + ' |')
                if ri == 0:
                    buf.append('|' + ' --- |' * len(cells))
            buf.append('')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(buf).strip() + '\n')
    except Exception as e:
        return FileResult(path, 'fail', f'Word→Markdown 失败: {e}')
    return FileResult(path, 'ok', '→ Markdown 文档', out)


# ============================================ PPT → TXT / 图片
def convert_ppt_to_text(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.pptx', '.pptm', '.ppt', '.dps'):
        return FileResult(path, 'skipped', f'非 PPT 文件 {ext}')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.txt')
    try:
        if ext in ('.pptx', '.pptm'):
            from pptx import Presentation
            prs = Presentation(path)
            parts = []
            for i, slide in enumerate(prs.slides, 1):
                parts.append(f'===== 第 {i} 页 =====')
                for sh in slide.shapes:
                    if sh.has_text_frame:
                        t = sh.text_frame.text.strip()
                        if t:
                            parts.append(t)
            content = '\n'.join(parts)
        else:
            content = _com_read_text(path, 'ppt')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write(content)
    except Exception as e:
        return FileResult(path, 'fail', f'PPT→TXT 失败: {e}')
    return FileResult(path, 'ok', '→ TXT 文本', out)


def convert_ppt_to_images(path: str, options: dict) -> FileResult:
    ext = os.path.splitext(path)[1].lower()
    if ext not in ('.pptx', '.pptm', '.ppt', '.dps'):
        return FileResult(path, 'skipped', f'非 PPT 文件 {ext}')
    dpi = max(72, min(200, int(options.get('dpi', 120) or 120)))
    out_dir = os.path.join(_conv_out_dir(path, options), '图片')
    os.makedirs(out_dir, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix='qyconv_')
    try:
        try:
            pdf_tmp = os.path.join(tmp, 'slide.pdf')
            _office_to_pdf(path, pdf_tmp)
        except _NoOfficeError as e:
            return FileResult(path, 'fail', str(e) + '(PPT 转图片需要 Office)')
        import pymupdf
        doc = pymupdf.open(pdf_tmp)
        stem = os.path.splitext(os.path.basename(path))[0]
        mat = pymupdf.Matrix(dpi / 72, dpi / 72)
        n = 0
        first = None
        outputs = []
        for page in doc:
            pix = page.get_pixmap(matrix=mat, alpha=False)
            out = _uniq_path(
                os.path.join(out_dir, f'{stem}_p{page.number + 1}.png'))
            pix.save(out)
            first = first or out
            outputs.append(out)
            n += 1
        doc.close()
    except Exception as e:
        return FileResult(path, 'fail', f'PPT→图片失败: {e}')
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return FileResult(path, 'ok', f'→ {n} 张 PNG 图片', first or '', outputs=outputs)
