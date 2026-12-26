# -*- coding: utf-8 -*-
"""PDF strong compression, dynamic page numbering, image flattening, and form/annot cleanup."""
from __future__ import annotations

import io
import os

from engine.core import FileResult
from engine.ops_modules.common import _out
from engine.pdf_studio.common import _facade_hook, _find_cjk_fontfile, _open_fitz
from engine.safety import atomic_save

_COMPRESS_PRESETS = {
    '轻度（高清 · 180 DPI）': (180, 82),
    '均衡（推荐 · 144 DPI）': (144, 72),
    '极限瘦身（小体积 · 100 DPI）': (100, 55),
}


def pdf_compress_strong(path: str, options: dict) -> FileResult:
    """强力瘦身压缩：按目标 DPI/画质重压缩内嵌大图并深度清理冗余对象（保持文字可复制）。"""
    from PIL import Image

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    level = str(options.get('compress_level', '均衡（推荐 · 144 DPI）') or '')
    target_dpi, jpeg_q = _COMPRESS_PRESETS.get(level, (144, 72))
    max_px = max(1100, round(target_dpi * 11.7))

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    orig_size = os.path.getsize(path)
    out, undo = _out(path, options, '_slim')
    repacked = 0

    try:
        seen_xrefs: set[int] = set()
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)

        for page in doc:
            for img_info in page.get_images(full=True):
                xref = int(img_info[0])
                smask = int(img_info[1]) if len(img_info) > 1 else 0
                if xref in seen_xrefs or smask != 0:
                    continue
                seen_xrefs.add(xref)
                try:
                    extracted = doc.extract_image(xref)
                except Exception:
                    continue
                if not extracted or not extracted.get('image'):
                    continue
                raw_bytes = extracted['image']
                iw = int(extracted.get('width') or 0)
                ih = int(extracted.get('height') or 0)
                if len(raw_bytes) < 20 * 1024 and max(iw, ih) < 900:
                    continue
                try:
                    with Image.open(io.BytesIO(raw_bytes)) as pil_im:
                        if pil_im.mode == 'RGBA':
                            bg = Image.new('RGB', pil_im.size, (255, 255, 255))
                            bg.paste(pil_im, mask=pil_im.split()[-1])
                            rgb = bg
                        else:
                            rgb = pil_im.convert('RGB')
                        w, h = rgb.size
                        longest = max(w, h, 1)
                        if longest > max_px:
                            sc = max_px / float(longest)
                            rgb = rgb.resize((max(1, round(w * sc)), max(1, round(h * sc))), resample)
                        buf = io.BytesIO()
                        rgb.save(buf, format='JPEG', quality=jpeg_q, optimize=True)
                        new_bytes = buf.getvalue()
                        if len(new_bytes) < len(raw_bytes) * 0.92:
                            page.replace_image(xref, stream=new_bytes)
                            repacked += 1
                except Exception:
                    continue

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=4, deflate=True, clean=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'强力压缩失败: {exc}')

    new_size = os.path.getsize(out)
    pct = (orig_size - new_size) / orig_size * 100.0 if orig_size else 0.0
    return FileResult(
        path, 'ok',
        f'{orig_size} → {new_size} 字节（减少 {max(0.0, pct):.1f}%，优化大图 {repacked} 张）',
        out, undo=undo,
    )


def pdf_add_page_numbers(path: str, options: dict) -> FileResult:
    """为 PDF 自动添加动态页码，支持自定义模板、位置、起始值与跳过封面页。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    find_cjk = _facade_hook('_find_cjk_fontfile', _find_cjk_fontfile)
    tmpl = str(options.get('pn_template') or '第 {page} 页 / 共 {total} 页').strip() or '{page} / {total}'
    pos = str(options.get('pn_position') or '底部居中')
    start_num = max(1, int(options.get('pn_start', 1) or 1))
    skip_first = bool(options.get('pn_skip_first', False))
    fs = max(7, min(36, int(options.get('pn_font_size', 10) or 10)))

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_num')
    cjk_fontfile = find_cjk()
    written = 0

    try:
        n_total = len(doc)
        if n_total == 0:
            return FileResult(path, 'skipped', 'PDF 无页面')
        if skip_first and n_total == 1:
            return FileResult(path, 'skipped', '共 1 页且勾选跳过首页，无需添加页码')

        eff_total = (n_total - 1) if (skip_first and n_total > 1) else n_total
        for idx, page in enumerate(doc):
            if skip_first and idx == 0:
                continue
            disp_page = (idx - 1 if skip_first else idx) + start_num
            disp_total = eff_total + (start_num - 1)
            label = tmpl.replace('{page}', str(disp_page)).replace('{total}', str(disp_total))

            pw = float(page.rect.width)
            ph = float(page.rect.height)
            margin_x = 28.0
            box_h = max(20.0, fs * 1.8)
            is_top = pos.startswith('顶部')
            y0 = 14.0 if is_top else max(8.0, ph - box_h - 12.0)
            rect = pymupdf.Rect(margin_x, y0, max(margin_x + 40.0, pw - margin_x), y0 + box_h)

            if '左' in pos:
                align = pymupdf.TEXT_ALIGN_LEFT
            elif '右' in pos:
                align = pymupdf.TEXT_ALIGN_RIGHT
            else:
                align = pymupdf.TEXT_ALIGN_CENTER

            try:
                if cjk_fontfile:
                    page.insert_textbox(
                        rect, label, fontsize=fs, fontname='qynumfont', fontfile=cjk_fontfile,
                        color=(0.24, 0.27, 0.27), align=align,
                    )
                else:
                    page.insert_textbox(
                        rect, label, fontsize=fs, fontname='china-s',
                        color=(0.24, 0.27, 0.27), align=align,
                    )
            except Exception:
                page.insert_textbox(
                    rect, label, fontsize=fs, fontname='helv',
                    color=(0.24, 0.27, 0.27), align=align,
                )
            written += 1

        if cjk_fontfile and hasattr(doc, 'subset_fonts'):
            try:
                doc.subset_fonts()
            except Exception:
                pass

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'添加页码失败: {exc}')

    return FileResult(path, 'ok', f'已添加动态页码（共标注 {written} 页）', out, undo=undo)


def pdf_flatten_to_images(path: str, options: dict) -> FileResult:
    """将 PDF 渲染为高清图片 PDF，彻底消除可选文本、表单与矢量图层（防复制/防编辑）。"""
    import pymupdf
    from PIL import Image

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    dpi = max(120, min(300, int(options.get('flatten_dpi', 200) or 200)))
    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_flat')
    out_doc = pymupdf.open()
    pages_done = 0

    try:
        if len(doc) == 0:
            doc.close()
            out_doc.close()
            return FileResult(path, 'skipped', 'PDF 无页面')

        for pg in doc:
            pw, ph = float(pg.rect.width), float(pg.rect.height)
            pix = pg.get_pixmap(dpi=dpi, alpha=False, annots=True)
            im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
            buf = io.BytesIO()
            im.save(buf, format='JPEG', quality=90, optimize=True)
            npg = out_doc.new_page(width=pw, height=ph)
            npg.insert_image(npg.rect, stream=buf.getvalue())
            pages_done += 1

        atomic_save(
            lambda tmp: out_doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc, out_doc),
        )
    except Exception as exc:
        for h in (out_doc, doc):
            try:
                h.close()
            except Exception:
                pass
        return FileResult(path, 'fail', f'防复制扁平化失败: {exc}')

    return FileResult(path, 'ok', f'已生成防复制图片 PDF（{pages_done} 页 · {dpi} DPI）', out, undo=undo)


def pdf_clean_annots_and_forms(path: str, options: dict) -> FileResult:
    """清理审阅批注与高亮标记，或将交互式可填表单字段永久固化到页面。"""
    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    mode = str(options.get('clean_mode') or '清理批注并固化表单')
    clean_annots = '批注' in mode
    bake_forms = '表单' in mode

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_clean')
    removed_annots = 0
    baked_widgets = 0

    try:
        for pg in doc:
            if clean_annots:
                annots = list(pg.annots() or ())
                for a in annots:
                    if getattr(a, 'type', (None,))[0] != 20:
                        pg.delete_annot(a)
                        removed_annots += 1
            if bake_forms:
                baked_widgets += len(list(pg.widgets() or ()))

        baked_unsupported = False
        if bake_forms and baked_widgets > 0:
            if hasattr(doc, 'bake'):
                doc.bake(annots=False, widgets=True)
            else:
                baked_widgets = 0
                baked_unsupported = True

        if removed_annots == 0 and baked_widgets == 0:
            doc.close()
            if baked_unsupported:
                return FileResult(path, 'skipped', '当前 PyMuPDF 版本不支持固化表单（缺少 bake 接口）')
            return FileResult(path, 'skipped', '未检测到可清理的批注或可固化的表单控件')

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'清理批注/固化表单失败: {exc}')

    notes = []
    if removed_annots:
        notes.append(f'清理批注 {removed_annots} 条')
    if baked_widgets:
        notes.append(f'固化表单域 {baked_widgets} 个')
    return FileResult(path, 'ok', '，'.join(notes), out, undo=undo)
