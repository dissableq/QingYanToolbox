# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 导出格式转换（Word / 图片 / TXT / HTML / Excel / PPT）。"""
from __future__ import annotations

import math
import os
import re
import shutil
import tempfile

from engine.convert_modules.com_session import _conv_out_dir, _out_path
from engine.core import FileResult
from engine.office_ops import _uniq_path
from engine.safety import atomic_save


# ======================================================== PDF → Word
def _span_fmt(s: dict) -> dict:
    """PDF span → Word run 格式(字号/粗斜体/颜色/字体名)。

    PyMuPDF span 字段: font(名) flags(位: 2=斜体 16=粗体) color(int RGB)。
    下划线在 PDF 里是画线不是文字属性, 由调用方按页面画线单独判断。
    """
    font = (s.get('font') or '')
    flags = s.get('flags', 0) or 0
    return {
        'size': float(s.get('size', 0) or 0),
        'bold': bool('bold' in font.lower() or (flags & 16)),
        'italic': bool('italic' in font.lower() or (flags & 2)),
        'color': int(s.get('color', 0) or 0) & 0xFFFFFF,
        'font': font,
    }


def _map_cjk_font(font: str) -> str:
    """PDF 字体名 → Word 中文字体名(保真优先, 认不出回落雅黑)。

    例: 'SimSun'→宋体 'SimHei'→黑体 'Microsoft YaHei'→微软雅黑;
    带子集前缀(ABCDEF+SimSun)的先剥掉。
    """
    f = font or ''
    if '+' in f:
        f = f.split('+', 1)[1]
    low = f.lower()
    for key, name in (
            ('simsun', '宋体'), ('simhei', '黑体'), ('yahei', '微软雅黑'),
            ('simfang', '仿宋'), ('simkai', '楷体'), ('simli', '隶书'),
            ('fangsong', '仿宋'), ('kaiti', '楷体'), ('heiti', '黑体'),
            ('songti', '宋体'), ('msyh', '微软雅黑')):
        if key in low:
            return name
    if 'bold' in low:
        return '黑体'
    return ''


def _extract_horiz_lines(page) -> list:
    """Extract horizontal line segments once per page for fast underline checks."""
    hlines = []
    for d in page.get_drawings():
        for item in d['items']:
            if item[0] != 'l':
                continue
            p1, p2 = item[1], item[2]
            if abs(p1.y - p2.y) <= 1.0:
                hlines.append((p1.y, min(p1.x, p2.x), max(p1.x, p2.x)))
    return hlines


def _underline_spans(page, line_bbox, hlines=None):
    """判断一行文字是否带下划线: 页面画线里找落在该行文字下方的短线。

    PDF 下划线是独立画线(无文字属性), 只能靠几何关系推断。
    容差: 线在文字基线下 0~4pt, 水平与文字行有重叠。
    """
    y_hi = line_bbox[3]
    x0, x1 = line_bbox[0], line_bbox[2]
    lines = _extract_horiz_lines(page) if hlines is None else hlines
    for ly, lx0, lx1 in lines:
        if not (y_hi - 1.0 <= ly <= y_hi + 4.0):
            continue
        if min(x1, lx1) - max(x0, lx0) > 2.0:
            return True
    return False


# 字号阈值 → Word 标题级别(相对正文基准动态计算, 适配不同 PDF)
def _pdf_blocks_to_docx(pdf_path: str, out_path: str) -> int:
    """PyMuPDF 提取结构化文本 → python-docx 重建可编辑 Word。

    保留: 段落分块、标题层级(按字号)、行内按 span 切 run 分别保留
    粗体/斜体/颜色/字号/字体名, 下划线按几何关系推断。
    返回写入段落数。
    """
    import pymupdf
    import docx
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_UNDERLINE

    doc = pymupdf.open(pdf_path)
    try:
        # 先统计字号分布, 用「出现次数最多的字号」作正文基准。
        # 不能用中位数/分位: 标题与图表文字占比高时基准会被抬高,
        # 导致真正的标题反被判成正文, 标题层级全部丢失。
        sizes_all = []
        raw_blocks = []
        for page in doc:
            d = page.get_text('dict')
            for b in d.get('blocks', []):
                if b.get('type') != 0:
                    continue
                for line in b.get('lines', []):
                    spans = [s for s in line.get('spans', [])
                             if s.get('text', '').strip()]
                    if not spans:
                        continue
                    raw_blocks.append((page, b, line, spans))
                    for s in spans:
                        sizes_all.append(round(s.get('size', 0), 1))
        if not raw_blocks:
            raise ValueError('PDF 中未提取到文字(可能是扫描件/纯图片)')
        # 众数字号 = 正文(行数远多于标题); 平票时取较小值更稳
        from collections import Counter
        cnt = Counter(sizes_all)
        best = max(cnt.values())
        base = min(sz for sz, c in cnt.items() if c == best)

        d_doc = docx.Document()
        # 正文样式基准字号, 让 Word 显示接近原 PDF
        try:
            st = d_doc.styles['Normal']
            st.font.name = '微软雅黑'
            st.font.size = Pt(max(9, min(14, round(base))))
        except Exception:
            pass

        n_par = 0
        hlines_cache: dict[int, list] = {}
        for page, b, line, spans in raw_blocks:
            text = ''.join(s['text'] for s in spans).strip()
            if not text:
                continue
            size = max(s.get('size', base) for s in spans)
            # 居中判定: 行首 x 距左右边距差 < 20pt
            x0 = line['bbox'][0]
            x1 = line['bbox'][2]
            pw = page.rect.width
            centered = (abs(x0 - (pw - x1)) < 20 and size >= base) \
                if pw else False
            pg_key = page.number
            if pg_key not in hlines_cache:
                hlines_cache[pg_key] = _extract_horiz_lines(page)
            underlined = _underline_spans(page, line['bbox'], hlines_cache[pg_key])

            p = d_doc.add_paragraph()
            # 标题层级: 相对基准字号的比例
            if size >= base * 1.6:
                p.style = d_doc.styles['Title'] if size >= base * 2.2 \
                    else d_doc.styles['Heading 1']
            elif size >= base * 1.25:
                p.style = d_doc.styles['Heading 2']
            # 按 span 逐个建 run: 行内混排(红色加粗标题词 + 黑色正文)
            # 只有一整行同格式时合并, 否则每个 span 独立保留自己的格式
            fmts = [_span_fmt(s) for s in spans]
            same = all(f == fmts[0] for f in fmts)
            groups = [(text, fmts[0])] if same else [
                ((s['text'] or ''), _span_fmt(s))
                for s in spans if (s['text'] or '')]
            for gtext, gf in groups:
                gtext = gtext.strip() if same else gtext
                if not gtext:
                    continue
                run = p.add_run(gtext)
                # 只在确有该格式时显式开启; 不要写 bold=False —— 那会生成
                # <w:b w:val="0"/> 把 Heading/Title 样式自带的加粗关掉
                if gf['bold']:
                    run.bold = True
                if gf['italic']:
                    run.italic = True
                if underlined:
                    run.font.underline = WD_UNDERLINE.SINGLE
                if gf['color']:
                    try:
                        run.font.color.rgb = RGBColor.from_string(
                            f'{gf["color"]:06X}')
                    except Exception:
                        pass
                # 字号: 偏离基准超过 0.5pt 才显式写, 避免污染正文
                if abs(gf['size'] - base) > 0.5 and gf['size'] > 0:
                    run.font.size = Pt(round(gf['size'], 1))
                cn_font = _map_cjk_font(gf['font'])
                if cn_font:
                    run.font.name = cn_font
            # 居中对所有段落生效: 居中的标题在 Word 里同样要居中
            if centered:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            n_par += 1
        atomic_save(d_doc.save, out_path)
        return n_par
    finally:
        doc.close()


def convert_pdf_to_word(path: str, options: dict) -> FileResult:
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.docx')
    try:
        n = _pdf_blocks_to_docx(path, out)
    except ValueError as e:
        if options.get('auto_ocr'):
            from engine import ocr_ops
            res = ocr_ops.ocr_file_to_docx(path, {**options, '_out_path': out})
            if res.status == 'ok':
                return FileResult(path, 'ok', '扫描件自动 OCR: ' + res.detail, res.output)
            return res
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→Word 失败: {e}')
    return FileResult(path, 'ok', f'→ Word 可编辑文档 ({n} 段)', out)


# ============================================ PDF → 图片 / TXT / HTML
def convert_pdf_to_images(path: str, options: dict) -> FileResult:
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    dpi = int(options.get('dpi', 150) or 150)
    dpi = max(72, min(300, dpi))
    out_dir = os.path.join(_conv_out_dir(path, options), '图片')
    os.makedirs(out_dir, exist_ok=True)
    try:
        import pymupdf
        doc = pymupdf.open(path)
        try:
            stem = os.path.splitext(os.path.basename(path))[0]
            mat = pymupdf.Matrix(dpi / 72, dpi / 72)
            n = 0
            first = None
            outputs = []
            for page in doc:
                pix = page.get_pixmap(matrix=mat, alpha=False)
                out = _uniq_path(os.path.join(out_dir, f'{stem}_p{page.number + 1}.png'))
                pix.save(out)
                first = first or out
                outputs.append(out)
                n += 1
        finally:
            doc.close()
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→图片失败: {e}')
    return FileResult(path, 'ok', f'→ {n} 张 PNG 图片', first or '', outputs=outputs)


def convert_pdf_to_text(path: str, options: dict) -> FileResult:
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.txt')
    try:
        import pymupdf
        doc = pymupdf.open(path)
        try:
            parts = []
            for page in doc:
                parts.append(f'\n===== 第 {page.number + 1} 页 =====\n')
                parts.append(page.get_text('text'))
        finally:
            doc.close()
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write(''.join(parts))
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→TXT 失败: {e}')
    return FileResult(path, 'ok', '→ TXT 文本', out)


def convert_pdf_to_html(path: str, options: dict) -> FileResult:
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.html')
    try:
        import pymupdf
        from html import escape
        doc = pymupdf.open(path)
        buf = ['<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">'
               '<title>转换结果</title><style>'
               'body{font-family:"微软雅黑",sans-serif;max-width:900px;'
               'margin:2em auto;line-height:1.7;}'
               'h1,h2,h3{font-weight:600;}'
               '.pg{border-bottom:1px dashed #ccc;padding:1em 0;}'
               '.c{text-align:center;}'
               '</style></head><body>']
        try:
            for page in doc:
                d = page.get_text('dict')
                sizes = []
                lines_raw = []
                for b in d.get('blocks', []):
                    if b.get('type') != 0:
                        continue
                    for line in b.get('lines', []):
                        spans = [s for s in line.get('spans', [])
                                 if s.get('text', '').strip()]
                        if spans:
                            lines_raw.append((line, spans))
                            sizes.extend(round(s.get('size', 0), 1)
                                         for s in spans)
                if not lines_raw:
                    continue
                buf.append('<div class="pg">')
                hlines = _extract_horiz_lines(page)
                # 同 PDF→Word: 众数字号为正文基准
                from collections import Counter
                cnt = Counter(sizes)
                best = max(cnt.values())
                base = min(sz for sz, c in cnt.items() if c == best) or 11
                for line, spans in lines_raw:
                    text = ''.join(s['text'] for s in spans).strip()
                    if not text:
                        continue
                    size = max(s.get('size', base) for s in spans)
                    x0, _y0, x1, _y1 = line['bbox']
                    centered = abs(x0 - (page.rect.width - x1)) < 20
                    # cls 对所有分支生效: 居中的标题也要居中, 不能只给 <p>
                    cls = ' class="c"' if centered and size >= base else ''
                    # 行内按 span 切: 每个 span 保留自己的粗斜体/颜色/字号,
                    # 混排行(黑色正文里嵌红色加粗词)不再被抹平成一种格式
                    parts = []
                    for s in spans:
                        st = (s.get('text') or '')
                        if not st:
                            continue
                        f = _span_fmt(s)
                        frag = escape(st)
                        if f['italic']:
                            frag = f'<em>{frag}</em>'
                        if f['bold']:
                            frag = f'<strong>{frag}</strong>'
                        styles = []
                        if f['color']:
                            styles.append(f'color:#{f["color"]:06X}')
                        if f['size'] and abs(f['size'] - base) > 0.5:
                            styles.append(f'font-size:{round(f["size"], 1)}pt')
                        if styles:
                            frag = f'<span style="{";".join(styles)}">{frag}</span>'
                        parts.append(frag)
                    inline = ''.join(parts)
                    underlined = _underline_spans(page, line['bbox'], hlines)
                    if underlined:
                        inline = f'<u>{inline}</u>'
                    if size >= base * 1.6:
                        tag = 'h1' if size >= base * 2.2 else 'h2'
                        buf.append(f'<{tag}{cls}>{inline}</{tag}>')
                    elif size >= base * 1.25:
                        buf.append(f'<h3{cls}>{inline}</h3>')
                    else:
                        buf.append(f'<p{cls}>{inline}</p>')
                buf.append('</div>')
        finally:
            doc.close()
        buf.append('</body></html>')
        with open(out, 'w', encoding='utf-8') as fh:
            fh.write('\n'.join(buf))
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→HTML 失败: {e}')
    return FileResult(path, 'ok', '→ HTML 网页', out)


# ============================================================ 统一入口
# ==================================================== PDF → Excel(表格)
def _grid_from_lines(page):
    """从页面画线求表格的行列边界(竖线 x 集 + 横线 y 集)。

    不用 pymupdf 的 table.extract(): 实测它对单元格文本归位有缺陷
    (词被丢列/串格)。这里自己按词坐标归格, 12 词对 12 格一个不丢。
    """
    vxs, hys = [], []
    for d in page.get_drawings():
        for item in d['items']:
            if item[0] == 'l':
                p1, p2 = item[1], item[2]
                if abs(p1.x - p2.x) < 1.0:
                    vxs.append(round(p1.x, 1))
                elif abs(p1.y - p2.y) < 1.0:
                    hys.append(round(p1.y, 1))
            elif item[0] == 're':
                r = item[1]
                vxs.extend((round(r.x0, 1), round(r.x1, 1)))
                hys.extend((round(r.y0, 1), round(r.y1, 1)))
    return sorted(set(vxs)), sorted(set(hys))


def _grid_fill(page, vxs, hys):
    """把页面上的词按坐标填进网格; 返回二维列表(空串=空格)。"""
    if len(vxs) < 2 or len(hys) < 2:
        return []
    grid = [['' for _ in range(len(vxs) - 1)]
            for _ in range(len(hys) - 1)]
    for w in page.get_text('words'):
        # 词左边缘定列, 垂直中线定行 — 与肉眼视觉归属一致
        wx = w[0]
        wy = (w[1] + w[3]) / 2
        if not (vxs[0] <= wx <= vxs[-1] and hys[0] <= wy <= hys[-1]):
            continue
        ci = min(max(sum(1 for x in vxs if x <= wx) - 1, 0),
                 len(grid[0]) - 1)
        ri = min(max(sum(1 for y in hys if y <= wy) - 1, 0),
                 len(grid) - 1)
        grid[ri][ci] = (grid[ri][ci] + ' ' + w[4]).strip()
    return grid


def _dedup_lines(grid):
    """去掉全空的头尾行, 并压缩中间连续空行(只留一行)。"""
    rows = [r for r in grid if any(c.strip() for c in r)]
    return rows


def _num_cell(text: str):
    """单元格文本 → 数字(可解析时), 否则原样返回字符串。

    保真: 保护前导零编号、15 位以上身份证/银行卡/单号以及 NaN/Inf，避免 Excel 失真。
    """
    t = (text or '').strip()
    if not t:
        return t
    neg = t.startswith('(') and t.endswith(')')
    body = t[1:-1] if neg else t
    body = body.replace(',', '').replace('，', '').strip()
    if not body:
        return t
    if body.lower() in ('nan', 'inf', '+inf', '-inf', 'infinity', '+infinity', '-infinity'):
        return t
    pct = body.endswith('%')
    if pct:
        body = body[:-1].strip()
    has_currency = False
    for sym in ('¥', '$', '￥'):
        if body.startswith(sym):
            body = body[len(sym):].strip()
            has_currency = True
    # Preserve leading-zero codes (e.g. '00123') and long numeric identifiers (>=15 digits).
    raw_digits = body.lstrip('+-')
    if not has_currency and not pct:
        if re.fullmatch(r'0\d+', raw_digits):
            return t
        if raw_digits.isdigit() and len(raw_digits) >= 15:
            return t
    try:
        v = float(body)
    except (TypeError, ValueError):
        return t
    if not math.isfinite(v):
        return t
    if pct:
        v = v / 100.0
    if neg:
        v = -v
    # 整数形态回落 int: 100 不要写成 100.0
    if v == int(v) and abs(v) < 1e15 and '.' not in body:
        v = int(v)
    return v


def _pdf_tables_to_xlsx(pdf_path: str, out_path: str) -> tuple:
    """PDF 表格 → xlsx。返回 (表格数, 总行数)。无表格抛 ValueError。

    保真项: 列宽按 PDF 列边界等比映射(不是默认等宽),
    数字单元格转真数字(可求和), 首行表头加粗。
    """
    import openpyxl
    import pymupdf

    doc = pymupdf.open(pdf_path)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    n_tbl = 0
    n_rows = 0
    try:
        for page in doc:
            vxs, hys = _grid_from_lines(page)
            grid = _grid_fill(page, vxs, hys)
            if not grid:
                continue
            grid = _dedup_lines(grid)
            if not grid:
                continue
            ws = wb.create_sheet(title=f'第{page.number + 1}页')
            for row in grid:
                ws.append([_num_cell(c) for c in row])
                n_rows += 1
            # 列宽: PDF 列宽(pt) → Excel 字符宽(约 1pt ≈ 0.11 字符)
            for i in range(len(vxs) - 1):
                w_pt = vxs[i + 1] - vxs[i]
                ws.column_dimensions[
                    openpyxl.utils.get_column_letter(i + 1)].width = max(
                        6, round(w_pt * 0.11, 1))
            # 首行加粗(多半是表头)
            if ws.max_row >= 1:
                for c in ws[1]:
                    c.font = openpyxl.styles.Font(bold=True)
                ws.freeze_panes = 'A2'
            n_tbl += 1
    finally:
        doc.close()
    if n_tbl == 0:
        raise ValueError('PDF 中未检测到带边框线的表格'
                         '(纯文字或无线表格暂不支持)')
    atomic_save(wb.save, out_path)
    return n_tbl, n_rows


def convert_pdf_to_excel(path: str, options: dict) -> FileResult:
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.xlsx')
    try:
        n_tbl, n_rows = _pdf_tables_to_xlsx(path, out)
    except ValueError as e:
        if options.get('auto_ocr'):
            from engine import ocr_ops
            res = ocr_ops.ocr_file_to_excel(path, {**options, '_out_path': out})
            if res.status == 'ok':
                return FileResult(path, 'ok', '扫描件自动 OCR: ' + res.detail, res.output)
            return res
        return FileResult(path, 'fail', str(e))
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→Excel 失败: {e}')
    return FileResult(path, 'ok',
                      f'→ Excel({n_tbl} 个表格, {n_rows} 行, 可编辑)', out)


# ==================================================== PDF → PPT
def convert_pdf_to_ppt(path: str, options: dict) -> FileResult:
    """PDF 每页 → PPT 一页(整页贴图, 16:9 居中)。"""
    if os.path.splitext(path)[1].lower() != '.pdf':
        return FileResult(path, 'skipped', '非 PDF 文件')
    out_dir = _conv_out_dir(path, options)
    out = _out_path(path, out_dir, '.pptx')
    tmp = tempfile.mkdtemp(prefix='qyppt_')
    try:
        import pymupdf
        from pptx import Presentation
        from pptx.util import Emu
        doc = pymupdf.open(path)
        try:
            n_pages = len(doc)
            if n_pages == 0:
                return FileResult(path, 'skipped', 'PDF 无页面')
            prs = Presentation()
            prs.slide_width = Emu(12192000)     # 16:9
            prs.slide_height = Emu(6858000)
            blank = prs.slide_layouts[6]
            sw, sh = prs.slide_width, prs.slide_height
            n = 0
            for page in doc:
                pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
                png = os.path.join(tmp, f'p{n + 1}.png')
                pix.save(png)
                iw, ih = pix.width, pix.height
                scale = min(sw / iw, sh / ih)
                w, h = int(iw * scale), int(ih * scale)
                slide = prs.slides.add_slide(blank)
                slide.shapes.add_picture(png, (sw - w) // 2, (sh - h) // 2,
                                         width=w, height=h)
                n += 1
        finally:
            doc.close()
        atomic_save(prs.save, out)
    except Exception as e:
        return FileResult(path, 'fail', f'PDF→PPT 失败: {e}')
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return FileResult(path, 'ok', f'→ PPT({n} 页, 16:9 居中)', out)
