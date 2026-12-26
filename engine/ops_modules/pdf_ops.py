# -*- coding: utf-8 -*-
"""PDF 深度批量处理模块。"""
from __future__ import annotations

import io
import os

from engine.core import FileResult
from engine.ops_modules.common import _drop_bak, _out, _uniq_out
from engine.safety import atomic_save, atomic_write_pdf, close_pdf_reader, open_pdf_reader, validate_filename


def _pdf_reader(path: str, options: dict):
    """打开 PDF; 已加密时用 options['password'] 解锁。"""
    return open_pdf_reader(path, options.get('password') or '')


def pdf_delete_blank_pages(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    w = PdfWriter()
    removed = 0
    for pg in reader.pages:
        text = ''
        try:
            text = (pg.extract_text() or '').strip()
        except Exception:
            pass
        has_img = False
        try:
            res = pg.get('/Resources')
            if res and '/XObject' in res:
                xo = res['/XObject'].get_object()
                has_img = len(xo) > 0
        except Exception:
            has_img = False
        has_annot = False
        try:
            has_annot = '/Annots' in pg
        except Exception:
            pass
        if not text and not has_img and not has_annot:
            removed += 1
            continue
        w.add_page(pg)
    if removed == 0:
        return FileResult(path, 'skipped', '无空白页')
    if len(w.pages) == 0:
        return FileResult(path, 'fail',
                          '所有页面均为空白, 已中止(会产生无效 PDF)')
    out, undo = _out(path, options, '_nob')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'删除空白页 {removed} 页', out, undo=undo)


def pdf_delete_pages(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    total = len(reader.pages)
    spec = str(options.get('pages_spec', '') or '').strip()
    if not spec:
        return FileResult(path, 'skipped', '未填写页码(如 1,3,5-7)')
    kill = set()
    for part in spec.split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, _, b = part.partition('-')
            if a.strip().isdigit() and b.strip().isdigit():
                lo = max(1, min(total, int(a)))
                hi = max(1, min(total, int(b)))
                kill.update(range(lo, hi + 1))
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= total:
                kill.add(p)
    if not kill:
        return FileResult(path, 'fail', '页码范围无效')
    if len(kill) >= total:
        return FileResult(path, 'fail',
                          '所选页码会删除全部页面, 已中止(会产生无效 PDF)')
    w = PdfWriter()
    for i, pg in enumerate(reader.pages, 1):
        if i not in kill:
            w.add_page(pg)
    out, undo = _out(path, options, '_pages')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'删除 {len(kill)} 页', out, undo=undo)


def pdf_extract_images(path: str, options: dict) -> FileResult:
    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    out_dir = options.get('out_dir') or (
        os.path.join(os.path.dirname(path),
                     os.path.splitext(os.path.basename(path))[0] + '_图片'))
    base = os.path.splitext(os.path.basename(path))[0]
    n = 0
    last = ''
    try:
        for pi, pg in enumerate(reader.pages, 1):
            try:
                for img in pg.images:
                    raw_name = os.path.basename(str(img.name or 'img.bin').replace('\\', '/'))
                    try:
                        safe_name = validate_filename(raw_name)
                    except ValueError:
                        safe_name = 'img.bin'
                    fn = f'{base}_p{pi}_{safe_name}'
                    if n == 0:
                        os.makedirs(out_dir, exist_ok=True)
                    dst = _uniq_out(os.path.abspath(os.path.join(out_dir, fn)))
                    with open(dst, 'wb') as fh:
                        fh.write(img.data)
                    n += 1
                    last = dst
            except Exception:
                continue
    finally:
        close_pdf_reader(reader)
    if n == 0:
        return FileResult(path, 'skipped', '未提取到图片')
    return FileResult(path, 'ok', f'提取 {n} 张图片', last)


def pdf_meta(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    w = PdfWriter()
    w.append(reader)
    mode = options.get('meta_mode', '清空')
    if mode == '清空':
        w.add_metadata({'/Producer': '', '/Creator': '', '/Author': '',
                        '/Title': '', '/Subject': '', '/Keywords': ''})
        detail = '元数据已清空'
    else:
        meta = {}
        if options.get('meta_author'):
            meta['/Author'] = options['meta_author']
        if options.get('meta_title'):
            meta['/Title'] = options['meta_title']
        if options.get('meta_subject'):
            meta['/Subject'] = options['meta_subject']
        w.add_metadata(meta)
        detail = '元数据已修改'
    out, undo = _out(path, options, '_meta')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', detail, out, undo=undo)


def pdf_compress(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    w = PdfWriter()
    for pg in reader.pages:
        w.add_page(pg)
    try:
        w.compress_identical_objects(remove_identicals=True,
                                     remove_orphans=True)
    except Exception:
        pass
    so = os.path.getsize(path)      # 必须在覆盖前取
    out, undo = _out(path, options, '_c')
    atomic_write_pdf(w, out, reader=reader)
    sn = os.path.getsize(out)
    pct = (so - sn) / so * 100 if so else 0
    return FileResult(path, 'ok',
                      f'{so} → {sn} 字节({"减少" if pct >= 0 else "增加"} '
                      f'{abs(pct):.1f}%)', out, undo=undo)


def pdf_add_link(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter
    from pypdf.annotations import Link

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    url = str(options.get('link_url', '') or '').strip()
    if not url:
        return FileResult(path, 'skipped', '未填写网址')
    w = PdfWriter()
    w.append(reader)
    for i, pg in enumerate(w.pages):
        box = pg.mediabox
        ann = Link(rect=(0, 0, float(box.width), float(box.height)), url=url)
        w.add_annotation(page_number=i, annotation=ann)
    out, undo = _out(path, options, '_link')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', '全页链接 ' + url, out, undo=undo)


def pdf_remove_links(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter
    from pypdf.generic import ArrayObject, NameObject

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    w = PdfWriter()
    n = 0
    for pg in reader.pages:
        annots = pg.get('/Annots')
        if annots:
            keep = ArrayObject()
            for a in annots:
                obj = a.get_object()
                if obj.get('/Subtype') == NameObject('/Link'):
                    n += 1
                    continue
                keep.append(a)
            if keep:
                pg[NameObject('/Annots')] = keep
            else:
                pg.pop(NameObject('/Annots'), None)
        w.add_page(pg)
    if n == 0:
        return FileResult(path, 'skipped', '无链接注释')
    out, undo = _out(path, options, '_nolink')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'移除 {n} 个链接', out, undo=undo)


def pdf_crop(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter
    from pypdf.generic import RectangleObject

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    raw = str(options.get('crop_margin', '0,0,0,0') or '')
    try:
        l, t, r, b = (float(x.strip()) for x in raw.split(','))
    except Exception:
        return FileResult(path, 'skipped', '裁剪边距格式: 左,上,右,下(pt)')
    if min(l, t, r, b) < 0:
        return FileResult(path, 'fail', '裁剪边距不能为负数')
    w = PdfWriter()
    for i, pg in enumerate(reader.pages, 1):
        mb = pg.mediabox
        x0, y0 = float(mb.left) + l, float(mb.bottom) + b
        x1, y1 = float(mb.right) - r, float(mb.top) - t
        # left>right 或 bottom>top 会产出非法 cropbox, 后续阅读器行为未定义
        if x1 - x0 < 1 or y1 - y0 < 1:
            return FileResult(path, 'fail',
                              f'裁剪边距过大(第 {i} 页裁剪后不足 1pt)')
        pg.cropbox = RectangleObject((x0, y0, x1, y1))
        w.add_page(pg)
    out, undo = _out(path, options, '_crop')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'四边裁剪 {l}/{t}/{r}/{b} pt', out, undo=undo)


def pdf_resize(path: str, options: dict) -> FileResult:
    from pypdf import PdfWriter
    from pypdf.generic import RectangleObject

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    sizes = {'A4': (595.28, 841.89), 'A3': (841.89, 1190.55),
             'A5': (419.53, 595.28), 'Letter': (612, 792)}
    target = str(options.get('page_size', 'A4') or 'A4')
    # page_size 会拼进输出文件名, 必须走白名单, 否则 '..\\..\\x' 可逃出输出目录
    if target not in sizes:
        return FileResult(path, 'skipped', '不支持的纸张规格: ' + target)
    tw, th = sizes[target]
    w = PdfWriter()
    for pg in reader.pages:
        pw = float(pg.mediabox.width)
        ph = float(pg.mediabox.height)
        scale = min(tw / pw, th / ph)
        pg.scale_by(scale)
        pg.mediabox = RectangleObject((0, 0, tw, th))
        w.add_page(pg)
    out, undo = _out(path, options, '_' + target)
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', '统一为 ' + target, out, undo=undo)


def pdf_grayscale(path: str, options: dict) -> FileResult:
    """彩色转黑白: 逐页栅格化需要渲染引擎 — 如装了 PyMuPDF 则真转灰度。"""
    try:
        import fitz  # PyMuPDF
    except Exception:
        return FileResult(path, 'skipped',
                          '彩色转黑白需渲染引擎(PyMuPDF), 未安装时无法执行')
    out, undo = _out(path, options, '_gray')
    doc = None
    ndoc = None
    try:
        doc = fitz.open(path)
        ndoc = fitz.open()
        for pg in doc:
            pix = pg.get_pixmap(dpi=150, colorspace=fitz.csGRAY)
            npg = ndoc.new_page(width=pg.rect.width, height=pg.rect.height)
            npg.insert_image(npg.rect, pixmap=pix)
        atomic_save(
            lambda tmp: ndoc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc, ndoc),
        )
    except Exception:
        _drop_bak(undo)
        raise
    finally:
        for handle in (ndoc, doc):
            if handle is not None:
                try:
                    handle.close()
                except Exception:
                    pass
    return FileResult(path, 'ok', '已转灰度(150dpi 栅格化)', out, undo=undo)


def pdf_remove_header_footer(path: str, options: dict) -> FileResult:
    """通过 cropbox 裁掉顶部/底部条带。"""
    from pypdf import PdfWriter
    from pypdf.generic import RectangleObject

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    try:
        top = float(options.get('hf_top', 0) or 0)
        bottom = float(options.get('hf_bottom', 0) or 0)
    except (TypeError, ValueError):
        return FileResult(path, 'skipped', '页眉/页脚高度需为数字(pt)')
    if top <= 0 and bottom <= 0:
        return FileResult(path, 'skipped', '填写要裁掉的页眉/页脚高度(pt)')
    w = PdfWriter()
    for i, pg in enumerate(reader.pages, 1):
        mb = pg.mediabox
        if float(mb.height) - top - bottom < 1:
            return FileResult(path, 'fail',
                              f'页眉+页脚高度超过第 {i} 页页高, 已中止')
        pg.cropbox = RectangleObject((mb.left, mb.bottom + bottom,
                                      mb.right, mb.top - top))
        w.add_page(pg)
    out, undo = _out(path, options, '_hf')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'裁掉顶部{top:g}pt/底部{bottom:g}pt',
                      out, undo=undo)


def pdf_add_seal(path: str, options: dict) -> FileResult:
    """骑缝章: 将印章图片按页竖切, 依次贴到每页右边缘。"""
    from PIL import Image
    from pypdf import PdfReader, PdfWriter
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas as rl_canvas

    try:
        reader = _pdf_reader(path, options)
    except RuntimeError as e:
        return FileResult(path, 'fail', str(e))
    seal_path = str(options.get('seal_image', '') or '').strip()
    if not seal_path or not os.path.exists(seal_path):
        return FileResult(path, 'skipped', '未选择印章图片')
    pages = list(reader.pages)
    total = len(pages)
    if total == 0:
        return FileResult(path, 'skipped', 'PDF 没有页面')
    seal = Image.open(seal_path).convert('RGBA')
    sw, sh = seal.size
    strip_w = max(1, sw // total)
    w = PdfWriter()
    for i, pg in enumerate(pages):
        piece = seal.crop((i * strip_w, 0, (i + 1) * strip_w, sh))
        _io = io.BytesIO()
        piece.save(_io, 'PNG')
        _io.seek(0)
        pw = float(pg.mediabox.width)
        ph = float(pg.mediabox.height)
        draw_h = ph * 0.25
        draw_w = draw_h * (strip_w / sh)
        buf = io.BytesIO()
        c = rl_canvas.Canvas(buf, pagesize=(pw, ph))
        c.drawImage(ImageReader(_io), pw - draw_w, (ph - draw_h) / 2,
                    width=draw_w, height=draw_h, mask='auto')
        c.save()
        buf.seek(0)
        overlay = PdfReader(buf).pages[0]
        pg.merge_page(overlay)
        w.add_page(pg)
    out, undo = _out(path, options, '_seal')
    atomic_write_pdf(w, out, reader=reader)
    return FileResult(path, 'ok', f'骑缝章已加({total} 页)', out, undo=undo)
