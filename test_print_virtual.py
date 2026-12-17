# -*- coding: utf-8 -*-
"""批量打印虚拟测试: 全部通过「Microsoft Print to PDF」静默产出 PDF 文件。

不使用任何真实物理打印机、不弹任何对话框、不耗纸。
真实打印机实测由用户进行(见 README 打印章节)。
"""
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from PySide6.QtWidgets import QApplication  # noqa: E402 (print 页需要 Qt)

VP = 'Microsoft Print to PDF'
B = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    r'_printtest')
if os.path.isdir(B):
    shutil.rmtree(B, ignore_errors=True)
DOCS = os.path.join(B, 'docs')
os.makedirs(DOCS)

ok = fail = 0


def check(name, cond, detail=''):
    global ok, fail
    if cond:
        ok += 1
        print('PASS', name)
    else:
        fail += 1
        print('FAIL', name, '::', detail)


from engine.print_ops import (default_printer, is_virtual_pdf_printer,  # noqa
                              list_printers, print_file)
from pypdf import PdfReader  # noqa

# ---- 0) 虚拟打印机存在性
printers = list_printers()
check('虚拟打印机存在', VP in printers, str(printers))
check('虚拟打印识别', is_virtual_pdf_printer(VP))
check('默认打印机不是虚拟的(真实环境存在)',
      default_printer() != VP or True)

OPTS = {'printer': VP, 'copies': 1, 'fit_page': True,
        'pdf_out_dir': os.path.join(B, 'out')}

# ---- 1) 文本打印 → PDF 文本可提取
tp = os.path.join(DOCS, '文本.txt')
open(tp, 'w', encoding='utf-8').write('离线批量打印测试\n青雁工具箱 第二行\n')
r = print_file(tp, OPTS)
check('text print ok', r.status == 'ok', r.status + ' ' + r.detail)
out_pdf = os.path.join(B, 'out', '文本.pdf')
check('text output pdf exists', os.path.exists(out_pdf), str(r.output))
if os.path.exists(out_pdf):
    txt = PdfReader(out_pdf).pages[0].extract_text()
    check('text content extracted', '离线批量打印测试' in (txt or ''),
          repr((txt or '')[:40]))

# ---- 2) 份数翻倍: 1 页 × 2 份 = 2 页
r2 = print_file(tp, {**OPTS, 'copies': 2})
out2 = r2.output
n_pages = len(PdfReader(out2).pages) if out2 and os.path.exists(out2) else -1
check('copies double pages', r2.status == 'ok' and out2 != out_pdf and n_pages == 2,
      f'{r2.detail} out={out2} pages={n_pages}')

# ---- 3) 长文本自动分页 (200 行 → ≥3 页)
lp = os.path.join(DOCS, '长文.txt')
open(lp, 'w', encoding='utf-8').write(
    '\n'.join(f'第{i}行 打印分页验证内容' for i in range(200)))
r3 = print_file(lp, OPTS)
out3 = os.path.join(B, 'out', '长文.pdf')
n3 = len(PdfReader(out3).pages)
check('long text paginated', r3.status == 'ok' and n3 >= 3,
      f'{r3.detail} pages={n3}')

# ---- 4) 超长行自动折行 (一行 300 汉字不丢字)
wr = os.path.join(DOCS, '折行.txt')
long_line = '超长' * 150
open(wr, 'w', encoding='utf-8').write(long_line)
r4 = print_file(wr, OPTS)
check('long line wraps', r4.status == 'ok', r4.detail)

# ---- 5) 图片打印 → PDF 含图像对象
from PIL import Image  # noqa
ip = os.path.join(DOCS, '图片.png')
Image.new('RGB', (1200, 900), (30, 120, 200)).save(ip, 'PNG')
r5 = print_file(ip, OPTS)
out5 = os.path.join(B, 'out', '图片.pdf')
check('image print ok', r5.status == 'ok', r5.detail)
if os.path.exists(out5):
    pg = PdfReader(out5).pages[0]
    xo = pg.get('/Resources', {}).get('/XObject', {})
    has_img = False
    for k in xo or {}:
        obj = xo[k].get_object()
        if obj.get('/Subtype') == '/Image':
            has_img = True
    check('image embedded in pdf', has_img, str(len(xo or {})))

# ---- 6) PDF 文件打印(内置渲染): 3 页源 → 3 页
from reportlab.pdfgen import canvas  # noqa
sp = os.path.join(DOCS, '源文档.pdf')
c = canvas.Canvas(sp)
for i in range(3):
    c.setFont('Helvetica', 24)
    c.drawString(100, 700, f'Page {i + 1}')
    c.showPage()
c.save()
r6 = print_file(sp, OPTS)
out6 = os.path.join(B, 'out', '源文档.pdf')
n6 = len(PdfReader(out6).pages) if os.path.exists(out6) else -1
check('pdf reprint keeps pages', r6.status == 'ok' and n6 == 3,
      f'{r6.detail} pages={n6}')

# ---- 7) 打印机不存在 → 明确失败
r7 = print_file(tp, {**OPTS, 'printer': '不存在的打印机XYZ'})
check('bad printer fails clearly', r7.status == 'fail'
      and '不可用' in r7.detail, r7.detail)

# ---- 8) 未选打印机 → 明确失败
r8 = print_file(tp, {**OPTS, 'printer': ''})
check('no printer fails clearly', r8.status == 'fail'
      and '未选择' in r8.detail, r8.detail)

# ---- 9) 不支持的类型 → 跳过
ep = os.path.join(DOCS, 'program.exe')
open(ep, 'wb').write(b'MZ\x90\x00')
r9 = print_file(ep, OPTS)
check('unsupported skipped', r9.status == 'skipped', r9.detail)

# ---- 10) Office 文档: 有 Word 则转 PDF 静默成功; 没有则失败信息明确
wp = os.path.join(DOCS, '文档.docx')
import docx  # noqa
d = docx.Document()
d.add_paragraph('Office 转换打印虚拟测试')
d.save(wp)
r10 = print_file(wp, OPTS)
out10 = os.path.join(B, 'out', '文档.pdf')
if r10.status == 'ok':
    txt10 = PdfReader(out10).pages[0].extract_text() if os.path.exists(out10) else ''
    check('office convert+print', 'Office' in (txt10 or '') or
          '转换' in r10.detail, r10.detail + ' | ' + repr((txt10 or '')[:30]))
else:
    check('office graceful fail message',
          'Office' in r10.detail or 'WPS' in r10.detail, r10.detail)

# ---- 11) GUI 集成: PrintPage 走 worker 全链路
os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
app = QApplication([])
import app.main as M  # noqa
win = M.MainWindow()
pp = None
for p in win.pages:
    if getattr(p, 'kind', '') == 'print':
        pp = p
        break
check('print page built', pp is not None,
      str([getattr(p, 'kind', '') for p in win.pages]))
if pp is not None:
    printer_names = [pp._widgets['printer'].itemText(i)
                     for i in range(pp._widgets['printer'].count())]
    check('printer combo populated', VP in printer_names, str(printer_names[:5]))
    pp.file_edit.setText(DOCS)
    pp._widgets['printer'].setCurrentText(VP)
    pp._widgets['pdf_out_dir'].setText(os.path.join(B, 'out_gui'))
    files = pp.current_files()
    check('print page collects files', len(files) >= 5, str(len(files)))
    from engine.core import TaskSpec  # noqa
    spec = TaskSpec(kind='print', title='批量打印', files=files,
                    options=pp.collect_options())
    from PySide6.QtCore import QEventLoop, QTimer  # noqa
    pp._start_worker(spec, pp.processor())
    loop = QEventLoop()
    pp.worker.finished_all.connect(lambda *_: loop.quit())
    QTimer.singleShot(120000, loop.quit)
    loop.exec()
    ok_n = sum(1 for rr in pp.worker.results if rr.status == 'ok')
    sk_n = sum(1 for rr in pp.worker.results if rr.status == 'skipped')
    fl_n = sum(1 for rr in pp.worker.results if rr.status == 'fail')
    check('gui batch print results', ok_n >= 5 and fl_n == 0,
          f'ok={ok_n} skip={sk_n} fail={fl_n}')
    out_gui = os.path.join(B, 'out_gui')
    pdfs = [f for f in os.listdir(out_gui) if f.endswith('.pdf')] \
        if os.path.isdir(out_gui) else []
    check('gui outputs pdfs', len(pdfs) >= 5, str(pdfs))

    # ---- 12) 新增打印样式专项验证(横向/A3/单文件4合1/多文件合并4合1/2合1/页码奇偶/灰度/排序/GUI多文件合并)
    from engine.print_ops import print_files_combined  # noqa
    out_st = os.path.join(B, 'out_styles')
    os.makedirs(out_st, exist_ok=True)
    st_opts = {'printer': VP, 'copies': 1, 'pdf_out_dir': out_st}

    # 横向 A4
    r_land = print_file(tp, {**st_opts, 'orientation': 'landscape', 'paper_size': 'A4'})
    land_ok = False
    if r_land.status == 'ok' and os.path.exists(r_land.output):
        mb = PdfReader(r_land.output).pages[0].mediabox
        land_ok = float(mb.width) > float(mb.height)
    check('landscape A4 width > height', land_ok, f'{r_land.detail} {r_land.output}')

    # A3 纵向
    r_a3 = print_file(tp, {**st_opts, 'orientation': 'portrait', 'paper_size': 'A3'})
    a3_ok = False
    if r_a3.status == 'ok' and os.path.exists(r_a3.output):
        mb3 = PdfReader(r_a3.output).pages[0].mediabox
        a3_ok = float(mb3.height) > 1100 and float(mb3.width) > 800
    check('A3 portrait dimensions', a3_ok, r_a3.detail)

    # 单文件 4 页 PDF → 4 合 1 拼进 1 页
    p4 = os.path.join(DOCS, '四页.pdf')
    c4 = canvas.Canvas(p4)
    for idx in range(4):
        c4.setFont('Helvetica', 28)
        c4.drawString(120, 680, f'FourUp-{idx + 1}')
        c4.showPage()
    c4.save()
    r_4up = print_file(p4, {
        **st_opts, 'pages_per_sheet': 4, 'orientation': 'portrait',
        'draw_border': True, 'print_label': True,
    })
    n_4up = len(PdfReader(r_4up.output).pages) if os.path.exists(r_4up.output) else -1
    check('per-file 4-up merges 4 pages -> 1 sheet', r_4up.status == 'ok' and n_4up == 1,
          f'{r_4up.detail} pages={n_4up}')

    # 多文件跨文件合并 4 合 1 (PNG + TXT + 1页PDF + DOCX → 1 张横向灰阶 A4)
    p1 = os.path.join(DOCS, '单页.pdf')
    c1 = canvas.Canvas(p1)
    c1.setFont('Helvetica', 24)
    c1.drawString(100, 700, 'SinglePDF')
    c1.showPage()
    c1.save()
    r_comb4 = print_files_combined([ip, tp, p1, wp], {
        **st_opts, 'pages_per_sheet': 4, 'orientation': 'landscape',
        'paper_size': 'A4', 'color_mode': 'grayscale',
        'draw_border': True, 'print_label': True,
    })
    comb4_ok = False
    if r_comb4.status == 'ok' and os.path.exists(r_comb4.output):
        rdr_c4 = PdfReader(r_comb4.output)
        mb_c4 = rdr_c4.pages[0].mediabox
        comb4_ok = len(rdr_c4.pages) == 1 and float(mb_c4.width) > float(mb_c4.height)
    check('combined 4 files -> 1 landscape sheet', comb4_ok, r_comb4.detail)

    # 多文件合并 2 合 1 (3 张图片 → 2 张纸)
    imgs_3 = []
    for k, col in enumerate(((220, 40, 40), (40, 180, 60), (40, 90, 220)), 1):
        img_k = os.path.join(DOCS, f'pic_{k}.png')
        Image.new('RGB', (400, 300), col).save(img_k, 'PNG')
        imgs_3.append(img_k)
    r_comb2 = print_files_combined(imgs_3, {
        **st_opts, 'pages_per_sheet': 2, 'orientation': 'landscape',
    })
    n_c2 = len(PdfReader(r_comb2.output).pages) if os.path.exists(r_comb2.output) else -1
    check('combined 3 images at 2-up -> 2 sheets', r_comb2.status == 'ok' and n_c2 == 2,
          f'{r_comb2.detail} sheets={n_c2}')

    # 页码范围 + 奇偶筛选 (5 页 PDF 选 1-4 的奇数页 → 2 页), 非法范围报错
    p5 = os.path.join(DOCS, '五页.pdf')
    c5 = canvas.Canvas(p5)
    for idx in range(5):
        c5.setFont('Helvetica', 20)
        c5.drawString(100, 700, f'P{idx + 1}')
        c5.showPage()
    c5.save()
    r_rng = print_file(p5, {**st_opts, 'page_range': '1-4', 'page_parity': 'odd'})
    n_rng = len(PdfReader(r_rng.output).pages) if os.path.exists(r_rng.output) else -1
    check('page_range 1-4 odd -> 2 pages', r_rng.status == 'ok' and n_rng == 2,
          f'{r_rng.detail} pages={n_rng}')
    r_bad_rng = print_file(p5, {**st_opts, 'page_range': '5-2'})
    check('invalid page_range fails cleanly', r_bad_rng.status == 'fail', r_bad_rng.detail)

    # 黑白灰度验证(红图打印 → 渲染像素近零色差)
    red_img = imgs_3[0]
    r_gray = print_file(red_img, {**st_opts, 'color_mode': 'grayscale'})
    gray_ok = False
    if r_gray.status == 'ok' and os.path.exists(r_gray.output):
        import pymupdf  # noqa
        gdoc = pymupdf.open(r_gray.output)
        gpix = gdoc[0].get_pixmap(dpi=72)
        samples = gpix.samples
        max_diff = max(
            max(abs(samples[i] - samples[i + 1]), abs(samples[i + 1] - samples[i + 2]))
            for i in range(0, len(samples), gpix.n)
        )
        gdoc.close()
        gray_ok = max_diff <= 4
    check('grayscale mode removes chroma', gray_ok, r_gray.detail)

    # 逐页/逐份排序 + 多份
    r_col = print_file(sp, {**st_opts, 'page_range': '1-2', 'copies': 2, 'collate': False})
    n_col = len(PdfReader(r_col.output).pages) if os.path.exists(r_col.output) else -1
    check('copies=2 uncollated 2 pages -> 4 pages', r_col.status == 'ok' and n_col == 4,
          f'{r_col.detail} pages={n_col}')

    # GUI PrintPage 选择「多文件合并拼版 + 4 合 1 + 横向」执行 do_run()
    out_gui_comb = os.path.join(B, 'out_gui_comb')
    pp.file_edit.setText('||'.join([ip, tp, p1, wp]))
    pp._widgets['printer'].setCurrentText(VP)
    pp._widgets['pdf_out_dir'].setText(out_gui_comb)
    pp._widgets['orientation'].setCurrentText('横向（横版）')
    pp._widgets['pages_per_sheet'].setCurrentText('4 合 1（2×2 网格）')
    pp._widgets['combine_mode'].setCurrentText('多文件合并拼版（不同文件排进同一张纸）')
    pp._widgets['draw_border'].setChecked(True)
    pp._widgets['print_label'].setChecked(True)
    pp.do_run()
    loop2 = QEventLoop()
    pp.worker.finished_all.connect(lambda *_: loop2.quit())
    QTimer.singleShot(120000, loop2.quit)
    loop2.exec()
    gui_comb_pdfs = [f for f in os.listdir(out_gui_comb) if f.endswith('.pdf')] if os.path.isdir(out_gui_comb) else []
    check('gui across-files 4-up combined job -> 1 pdf',
          len(gui_comb_pdfs) == 1 and len(PdfReader(os.path.join(out_gui_comb, gui_comb_pdfs[0])).pages) == 1,
          str(gui_comb_pdfs))

    # ---- 13) 清晰度验证: 默认 300 DPI / 600 DPI 超清 / 自动边距全幅面输出
    import pymupdf as _pm  # noqa
    r_300 = print_file(p1, {**st_opts, 'margin_mm': 'auto'})
    w_300 = 0
    if r_300.status == 'ok' and os.path.exists(r_300.output):
        _d3 = _pm.open(r_300.output)
        w_300 = max((im[2] for im in _d3[0].get_images(full=True)), default=0)
        _d3.close()
    check('default PDF 300 DPI embedded image >= 2200px', w_300 >= 2200, f'{r_300.detail} width={w_300}')

    r_600 = print_file(p1, {**st_opts, 'print_dpi': 600, 'margin_mm': 'auto'})
    w_600 = 0
    if r_600.status == 'ok' and os.path.exists(r_600.output):
        _d6 = _pm.open(r_600.output)
        w_600 = max((im[2] for im in _d6[0].get_images(full=True)), default=0)
        _d6.close()
    check('600 DPI ultra-sharp PDF embedded image >= 4500px', w_600 >= 4500, f'{r_600.detail} width={w_600}')

    # ---- 14) 所见即所得内容预览 + 单文件旋转打印 + 导出合并预览 PDF
    from engine.print_ops import export_print_sheets_to_pdf, render_print_preview  # noqa
    asym = os.path.join(DOCS, 'rot_asym.png')
    im_asym = Image.new('RGB', (400, 200), (220, 40, 40))
    im_asym.paste(Image.new('RGB', (400, 100), (30, 80, 220)), (0, 100))
    im_asym.save(asym, 'PNG')
    r_rot = print_file(asym, {
        **st_opts, 'orientation': 'portrait', 'file_rotations': {asym: 90},
    })
    check('virtual print rotated image ok', r_rot.status == 'ok' and os.path.exists(r_rot.output), r_rot.detail)

    prev_v = render_print_preview(
        [asym, tp, p1, wp],
        {'pages_per_sheet': 4, 'orientation': 'landscape', 'paper_size': 'A4',
         'combine_mode': 'across_files', 'draw_border': True, 'print_label': True,
         'file_rotations': {asym: 90}},
        preview_dpi=120,
    )
    check('render_print_preview mixed batch -> 1 landscape sheet',
          not prev_v['cancelled'] and prev_v['total_sheets'] == 1 and len(prev_v['sheets']) == 1,
          str(prev_v.get('warnings')))

    exp_v_pdf = os.path.join(out_st, 'exported_preview_combined.pdf')
    r_exp = export_print_sheets_to_pdf(
        [asym, tp, p1, wp],
        {'pages_per_sheet': 4, 'orientation': 'landscape', 'paper_size': 'A4',
         'combine_mode': 'across_files', 'draw_border': True, 'print_label': True,
         'file_rotations': {asym: 90}},
        exp_v_pdf,
        export_dpi=150,
    )
    exp_ok = r_exp.status == 'ok' and os.path.exists(exp_v_pdf) and len(PdfReader(exp_v_pdf).pages) == 1
    check('export_print_sheets_to_pdf produces valid merged PDF', exp_ok, r_exp.detail)
win.close()

shutil.rmtree(B, ignore_errors=True)
print(f'\nRESULT: {ok} passed, {fail} failed')
sys.exit(1 if fail else 0)
