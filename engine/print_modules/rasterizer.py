# -*- coding: utf-8 -*-
"""Unified PDF / Office / Image / Text page rasterization for printing and preview."""
from __future__ import annotations

import os
import shutil
import tempfile

from engine.ops import TXT_EXTS, read_text_auto
from engine.print_modules.gdi_win32 import _load_image_file, _probe_dc_canvas
from engine.print_modules.imposition import _render_text_to_images
from engine.print_modules.options import (
    IMG_PRINT_EXTS,
    OFFICE_EXTS,
    _NoOfficeError,
    _effective_margin_mm,
    _facade_hook,
    _get_file_rotation,
    _rotate_pil_cw,
    _virtual_paper_canvas,
    parse_page_range,
    resolve_orientation_and_grid,
)


def _pdf_to_images(
    pdf_path: str,
    dpi: int = 300,
    grayscale: bool = False,
    page_indices: list[int] | None = None,
) -> list:
    """PDF → 位图列表 (PyMuPDF; 未安装时抛 ImportError)。"""
    try:
        import pymupdf
    except ImportError:
        raise ImportError('PyMuPDF 未安装')
    from PIL import Image

    imgs = []
    cs = pymupdf.csGRAY if grayscale else pymupdf.csRGB
    mode = 'L' if grayscale else 'RGB'
    doc = pymupdf.open(pdf_path)
    try:
        indices = range(len(doc)) if page_indices is None else page_indices
        for idx in indices:
            if 0 <= idx < len(doc):
                pix = doc[idx].get_pixmap(dpi=dpi, colorspace=cs, alpha=False)
                img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                imgs.append(img)
    finally:
        doc.close()
    return imgs


def _office_to_pdf(path: str, workdir: str) -> str:
    """复用 convert_ops 的 COM 导出逻辑（支持批内 ComOfficeSession 复用）。"""
    from engine import convert_ops

    ext = os.path.splitext(path)[1].lower()
    pdf_path = os.path.join(workdir, 'conv.pdf')
    try:
        convert_ops._office_to_pdf(path, pdf_path)
    except convert_ops._NoOfficeError as exc:
        if '0x80040154' in str(exc):
            raise _NoOfficeError('本机未安装 Office/WPS, 无法直接打印 ' + ext + ' 文档') from exc
        raise _NoOfficeError('Office/WPS 转换失败: ' + str(exc)) from exc
    if not os.path.exists(pdf_path):
        raise _NoOfficeError('Office/WPS 转换失败: 转换未产出文件')
    return pdf_path


def _resolve_office_pdf(
    path: str,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, str | None]:
    """解析或转换 Office 文档为 PDF，可选复用预览会话缓存避免反复启动 Office。"""
    office_to_pdf = _facade_hook('_office_to_pdf', _office_to_pdf)
    key = os.path.normcase(os.path.abspath(path))
    if isinstance(office_pdf_cache, dict):
        cached = office_pdf_cache.get(key)
        if cached and os.path.isfile(cached):
            return cached, None
        if office_cache_dir:
            os.makedirs(office_cache_dir, exist_ok=True)
            sub = tempfile.mkdtemp(prefix='qyprev_', dir=office_cache_dir)
            try:
                pdf_path = office_to_pdf(path, sub)
            except Exception:
                shutil.rmtree(sub, ignore_errors=True)
                raise
            office_pdf_cache[key] = pdf_path
            return pdf_path, None
    workdir = tempfile.mkdtemp(prefix='qyprint_')
    try:
        pdf_path = office_to_pdf(path, workdir)
        return pdf_path, workdir
    except Exception:
        shutil.rmtree(workdir, ignore_errors=True)
        raise


def _probe_preview_image_size(path: str, rotation: int) -> tuple[int, int] | None:
    try:
        from PIL import Image

        with Image.open(path) as raw:
            w, h = raw.size
            try:
                if raw.getexif().get(274) in (5, 6, 7, 8):
                    w, h = h, w
            except Exception:
                pass
        if rotation % 180 == 90:
            w, h = h, w
        return max(1, int(w)), max(1, int(h))
    except Exception:
        return None


def _extract_file_pages(
    path: str,
    norm: dict,
    *,
    src_dpi: int,
    printer: str = '',
    max_items: int | None = None,
    canvas_override: tuple[int, int, int] | None = None,
    use_virtual_canvas: bool = False,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, list, int, list[tuple[int, int]], str]:
    """统一光栅化入口：同时支撑打印与限量预览，消除 PDF/Office/TXT 重复逻辑。"""
    ext = os.path.splitext(path)[1].lower()
    base = os.path.basename(path)
    grayscale = norm['color_mode'] == 'grayscale'
    rot = _get_file_rotation(path, norm)
    limit = None if max_items is None else max(0, int(max_items))
    pdf_to_images = _facade_hook('_pdf_to_images', _pdf_to_images)

    if ext in IMG_PRINT_EXTS:
        indices = parse_page_range(norm['page_range'], 1, norm['page_parity'])
        if not indices:
            return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
        if limit == 0:
            sz = _probe_preview_image_size(path, rot)
            return 'ok', [], 1, [sz] if sz else [], ''
        im = _rotate_pil_cw(_load_image_file(path), rot)
        return 'ok', [(im, base)], 1, [im.size], ''

    if ext == '.pdf' or ext in OFFICE_EXTS:
        try:
            import pymupdf
        except ImportError:
            raise ImportError('PyMuPDF 未安装')
        tmp_workdir = None
        pdf_path = path
        if ext in OFFICE_EXTS:
            key = os.path.normcase(os.path.abspath(path))
            cached_hit = isinstance(office_pdf_cache, dict) and os.path.isfile(office_pdf_cache.get(key, '') or '')
            if limit == 0 and not cached_hit:
                return 'ok', [], 1, [], '待加载（点击“加载全部”统计完整页数）'
            pdf_path, tmp_workdir = _resolve_office_pdf(path, office_pdf_cache, office_cache_dir)
        try:
            doc = pymupdf.open(pdf_path)
            try:
                total = len(doc)
                indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
                if not indices:
                    return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
                r0 = doc[indices[0]].rect
                rw, rh = max(1, int(round(r0.width))), max(1, int(round(r0.height)))
                if rot % 180 == 90:
                    rw, rh = rh, rw
            finally:
                doc.close()
            take = indices if limit is None else indices[:limit]
            if not take:
                return 'ok', [], len(indices), [(rw, rh)], ''
            sel_imgs = pdf_to_images(pdf_path, dpi=src_dpi, grayscale=grayscale, page_indices=take)
            items = [
                (_rotate_pil_cw(im, rot), base if total == 1 else f'{base} · 第{idx + 1}页')
                for idx, im in zip(take, sel_imgs)
            ]
            return 'ok', items, len(indices), [im.size for im, _ in items] or [(rw, rh)], ''
        finally:
            if tmp_workdir:
                shutil.rmtree(tmp_workdir, ignore_errors=True)

    if ext in TXT_EXTS:
        text = read_text_auto(path)
        if not text.strip():
            return 'skipped', [], 0, [], '空文件不打印'
        if canvas_override is not None:
            cw, ch, cdpi = canvas_override
        elif use_virtual_canvas:
            est_orient, _, _ = resolve_orientation_and_grid(
                norm['pages_per_sheet'], norm['orientation'], (),
            )
            cw, ch, _ = _virtual_paper_canvas(norm, est_orient, src_dpi)
            cdpi = src_dpi
        else:
            est_orient, _, _ = resolve_orientation_and_grid(
                norm['pages_per_sheet'], norm['orientation'], (),
            )
            probe_canvas = _facade_hook('_probe_dc_canvas', _probe_dc_canvas)
            cw, ch, cdpi = probe_canvas(printer, norm, est_orient)
        is_nup = norm['pages_per_sheet'] > 1 or norm['draw_border'] or norm['print_label']
        eff_margin = _effective_margin_mm(norm, 'text', is_nup=is_nup)
        raw_imgs = _render_text_to_images(
            text, cw, ch, cdpi,
            margin_mm=eff_margin,
            font_pt=norm['text_font_size'],
        )
        total = len(raw_imgs)
        indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
        if not indices:
            return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
        take = indices if limit is None else indices[:limit]
        items = [
            (_rotate_pil_cw(raw_imgs[idx], rot), base if total == 1 else f'{base} · 第{idx + 1}页')
            for idx in take
        ]
        sample_size = _rotate_pil_cw(raw_imgs[indices[0]], rot).size if not items else items[0][0].size
        return 'ok', items, len(indices), [sample_size], ''

    return 'skipped', [], 0, [], f'不支持的打印类型 {ext}'


def _extract_file_page_images(
    path: str,
    norm: dict,
    printer: str,
    virtual: bool,
    src_dpi: int | None = None,
    canvas_override: tuple[int, int, int] | None = None,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, list, str]:
    """将单个输入文件解析为按页码/奇偶筛选后的 [(PIL.Image, label), ...] 列表。"""
    del virtual
    render_dpi = int(src_dpi or norm.get('print_dpi', 300) or 300)
    st, items, _total, _sizes, msg = _extract_file_pages(
        path, norm,
        src_dpi=render_dpi,
        printer=printer,
        max_items=None,
        canvas_override=canvas_override,
        use_virtual_canvas=False,
        office_pdf_cache=office_pdf_cache,
        office_cache_dir=office_cache_dir,
    )
    return st, items, msg


def _extract_file_preview_pages(
    path: str,
    norm: dict,
    src_dpi: int,
    max_items: int | None = None,
    text_canvas: tuple[int, int, int] | None = None,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, list, int, list[tuple[int, int]], str]:
    """为打印内容预览解析单个文件：支持限量光栅化，同时返回精确筛选页数。"""
    return _extract_file_pages(
        path, norm,
        src_dpi=src_dpi,
        max_items=max_items,
        canvas_override=text_canvas,
        use_virtual_canvas=True,
        office_pdf_cache=office_pdf_cache,
        office_cache_dir=office_cache_dir,
    )
