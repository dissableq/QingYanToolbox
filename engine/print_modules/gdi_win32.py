# -*- coding: utf-8 -*-
"""Windows GDI printer DC setup, text/image printing, and streaming PDF output."""
from __future__ import annotations

from engine.print_modules.options import (
    COLOR_MAP,
    DUPLEX_MAP,
    PAPER_SIZE_MAP,
    _effective_margin_mm,
    _facade_hook,
    _rotate_pil_cw,
    normalize_print_options,
    parse_page_range,
    resolve_orientation_and_grid,
)


def _open_printer_dc(printer: str, options: dict | None = None, eff_orientation: str | None = None):
    """创建并按打印样式(方向/纸张/双面/黑白)配置 Windows 打印机 DC。"""
    import win32con
    import win32gui
    import win32print
    import win32ui

    norm = normalize_print_options(options)
    orient = eff_orientation or norm['orientation']
    if orient == 'auto':
        orient = 'portrait'

    dm = None
    h = None
    try:
        h = win32print.OpenPrinter(printer)
        try:
            info = win32print.GetPrinter(h, 2)
            dm = info.get('pDevMode')
        except Exception:
            dm = None
        if dm is None:
            try:
                dm = win32print.DocumentProperties(0, h, printer, None, None, win32con.DM_OUT_BUFFER)
            except Exception:
                dm = None
        if dm is not None:
            fields = dm.Fields | win32con.DM_ORIENTATION
            dm.Orientation = (
                win32con.DMORIENT_LANDSCAPE if orient == 'landscape' else win32con.DMORIENT_PORTRAIT
            )
            paper_code = PAPER_SIZE_MAP.get(norm['paper_size'])
            if paper_code is not None:
                dm.PaperSize = paper_code
                fields |= win32con.DM_PAPERSIZE
                fields &= ~(getattr(win32con, 'DM_PAPERLENGTH', 4) | getattr(win32con, 'DM_PAPERWIDTH', 8))
            duplex_code = DUPLEX_MAP.get(norm['duplex'])
            if duplex_code is not None:
                dm.Duplex = duplex_code
                fields |= win32con.DM_DUPLEX
            color_code = COLOR_MAP.get(norm['color_mode'])
            if color_code is not None:
                dm.Color = color_code
                fields |= win32con.DM_COLOR
            dm.Fields = fields
            try:
                win32print.DocumentProperties(
                    0, h, printer, dm, dm, win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER,
                )
            except Exception:
                pass
    except Exception:
        dm = None
    finally:
        if h is not None:
            try:
                win32print.ClosePrinter(h)
            except Exception:
                pass

    if dm is not None:
        try:
            hdc = win32gui.CreateDC('WINSPOOL', printer, dm)
            return win32ui.CreateDCFromHandle(hdc)
        except Exception:
            pass

    dc = win32ui.CreateDC()
    dc.CreatePrinterDC(printer)
    return dc


def _page_metrics(dc):
    HORZRES, VERTRES, LOGPIXELSX = 8, 10, 88
    page_w = dc.GetDeviceCaps(HORZRES)
    page_h = dc.GetDeviceCaps(VERTRES)
    dpi = max(72, dc.GetDeviceCaps(LOGPIXELSX))
    return page_w, page_h, dpi


def _select_cjk_font(dc, dpi: int, pt: int = 11):
    import win32ui
    font = win32ui.CreateFont({
        'name': 'Microsoft YaHei UI',
        'height': -int(max(6, pt) * dpi / 72),
        'weight': 400,
        'charset': 134,
    })
    dc.SelectObject(font)
    return font


def _wrap_lines(dc, text: str, max_w: int) -> list:
    """按像素宽度把逻辑行折成物理行(制表符展开为 4 空格)。"""
    phys: list = []
    for raw in text.replace('\t', '    ').splitlines():
        line = raw.rstrip('\r')
        if not line:
            phys.append('')
            continue
        while True:
            if dc.GetTextExtent(line)[0] <= max_w or not line:
                phys.append(line)
                break
            lo, hi, fit = 1, len(line), 1
            while lo <= hi:
                mid = (lo + hi) // 2
                if dc.GetTextExtent(line[:mid])[0] <= max_w:
                    fit = mid
                    lo = mid + 1
                else:
                    hi = mid - 1
            phys.append(line[:fit])
            line = line[fit:]
    return phys


def _build_copy_sequence(items: list, copies: int, collate: bool) -> list:
    c = max(1, int(copies))
    if collate:
        seq = []
        for _ in range(c):
            seq.extend(items)
        return seq
    seq = []
    for item in items:
        seq.extend([item] * c)
    return seq


def gdi_print_text(
    printer: str,
    text: str,
    copies: int,
    doc_name: str,
    output: str = None,
    options: dict | None = None,
    eff_orientation: str | None = None,
) -> int:
    """GDI 打印文本(可选字号/页边距/方向/页码奇偶筛选/逐份排序), 返回总物理页数。"""
    norm = normalize_print_options(options)
    open_dc = _facade_hook('_open_printer_dc', _open_printer_dc)
    dc = open_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
        eff_margin = _effective_margin_mm(norm, 'text', is_nup=False)
        margin = min(
            max(8, round(eff_margin * dpi / 25.4)),
            min(page_w, page_h) // 4,
        )
        font_pt = norm['text_font_size']
        line_h = max(1, int(dpi * font_pt / 72 * 1.4))
        max_w = max(40, page_w - 2 * margin)

        _select_cjk_font(dc, dpi, font_pt)
        phys = _wrap_lines(dc, text, max_w)
        lpp = max(1, (page_h - 2 * margin) // line_h)
        all_pages = [phys[i : i + lpp] for i in range(0, len(phys), lpp)] or [[]]

        sel_idx = parse_page_range(norm['page_range'], len(all_pages), norm['page_parity'])
        pages = [all_pages[i] for i in sel_idx]
        if not pages:
            return 0

        seq = _build_copy_sequence(pages, copies, norm['collate'])
        dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
        doc_started = True
        printed = 0
        old_font = None
        font_handle = None
        try:
            import win32gui
            old_font = _select_cjk_font(dc, dpi, font_pt)
            font_handle = win32gui.GetCurrentObject(dc.GetHandleOutput(), 6)
        except Exception:
            pass
        try:
            for pg in seq:
                dc.StartPage()
                if font_handle:
                    try:
                        import win32gui
                        win32gui.SelectObject(dc.GetHandleOutput(), font_handle)
                    except Exception:
                        pass
                y = margin
                for ln in pg:
                    if ln:
                        dc.TextOut(margin, y, ln)
                    y += line_h
                dc.EndPage()
                printed += 1
            dc.EndDoc()
            doc_started = False
            return printed
        except Exception:
            if doc_started:
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
        finally:
            if old_font is not None:
                try:
                    import win32gui
                    win32gui.SelectObject(dc.GetHandleOutput(), old_font)
                except Exception:
                    pass
            if font_handle is not None and font_handle != old_font:
                try:
                    import win32gui
                    win32gui.DeleteObject(font_handle)
                except Exception:
                    pass
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass


def _draw_image(
    dc,
    im,
    page_w: int,
    page_h: int,
    dpi: int,
    scale_mode: str = 'fit',
    margin_mm: float = 10.0,
    color_mode: str = 'color',
):
    from PIL import Image, ImageOps, ImageWin

    if color_mode == 'grayscale':
        im = im.convert('L').convert('RGB')
    elif im.mode not in ('RGB', 'L'):
        im = im.convert('RGB')

    margin = min(
        max(0, round(margin_mm * dpi / 25.4)),
        min(page_w, page_h) // 4,
    )
    max_w = max(16, page_w - 2 * margin)
    max_h = max(16, page_h - 2 * margin)
    iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return

    if scale_mode == 'fill':
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
        im = ImageOps.fit(im, (max_w, max_h), method=resample)
        dw, dh = max_w, max_h
    elif scale_mode == 'fit':
        scale = min(max_w / iw, max_h / ih)
        dw, dh = max(1, int(iw * scale)), max(1, int(ih * scale))
    else:
        if iw <= max_w and ih <= max_h:
            dw, dh = iw, ih
        else:
            scale = min(max_w / iw, max_h / ih)
            dw, dh = max(1, int(iw * scale)), max(1, int(ih * scale))

    x = (page_w - dw) // 2
    y = (page_h - dh) // 2
    dib = ImageWin.Dib(im)
    dib.draw(dc.GetHandleOutput(), (x, y, x + dw, y + dh))


def _configure_gdi_quality(dc) -> None:
    """启用 Windows GDI HALFTONE 高质量位图缩放，减轻细线与小字发虚/锯齿。"""
    try:
        import ctypes
        import win32con
        import win32gui

        hdc = dc.GetHandleOutput()
        win32gui.SetStretchBltMode(hdc, win32con.HALFTONE)
        ctypes.windll.gdi32.SetBrushOrgEx(int(hdc), 0, 0, None)
    except Exception:
        pass


def gdi_print_images(
    printer: str,
    images: list,
    copies: int,
    doc_name: str,
    output: str = None,
    fit: bool = True,
    options: dict | None = None,
    eff_orientation: str | None = None,
    precomposed: bool = False,
    doc_kind: str = 'image',
) -> int:
    """GDI 打印一组位图(直印或预拼版物理页), 返回总物理页数。"""
    if not images:
        return 0
    norm = normalize_print_options(options if options is not None else {'fit_page': fit})
    open_dc = _facade_hook('_open_printer_dc', _open_printer_dc)
    dc = open_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
        eff_margin = _effective_margin_mm(norm, doc_kind, is_nup=False)
        seq = _build_copy_sequence(images, copies, norm['collate'])
        dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
        doc_started = True
        printed = 0
        from PIL import ImageWin
        try:
            for im in seq:
                if norm['color_mode'] == 'grayscale' and im.mode != 'L':
                    im = im.convert('L')
                elif norm['color_mode'] != 'grayscale' and im.mode not in ('RGB', 'L'):
                    im = im.convert('RGB')
                dc.StartPage()
                _configure_gdi_quality(dc)
                if precomposed:
                    ImageWin.Dib(im).draw(dc.GetHandleOutput(), (0, 0, page_w, page_h))
                else:
                    _draw_image(
                        dc, im, page_w, page_h, dpi,
                        scale_mode=norm['scale_mode'],
                        margin_mm=eff_margin,
                        color_mode=norm['color_mode'],
                    )
                dc.EndPage()
                printed += 1
            dc.EndDoc()
            doc_started = False
            return printed
        except Exception:
            if doc_started:
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass


def _probe_dc_canvas(printer: str, options: dict, eff_orientation: str) -> tuple[int, int, int]:
    """查询目标打印机的有效比例与用于 N 合 1 拼版的高清画布尺寸(最高 600 DPI)。"""
    norm = normalize_print_options(options)
    open_dc = _facade_hook('_open_printer_dc', _open_printer_dc)
    dc = open_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass
    comp_dpi = min(max(150, dpi), norm['print_dpi'])
    cw = max(400, round(page_w * comp_dpi / max(72, dpi)))
    ch = max(400, round(page_h * comp_dpi / max(72, dpi)))
    return cw, ch, comp_dpi


def _load_image_file(img_path: str):
    from PIL import Image, ImageOps

    with Image.open(img_path) as raw:
        try:
            im = ImageOps.exif_transpose(raw)
        except Exception:
            im = raw.copy()
        if im is raw:
            im = raw.copy()
        return im


def gdi_print_image_file(
    printer: str,
    img_path: str,
    copies: int,
    doc_name: str,
    output: str = None,
    fit: bool = True,
    options: dict | None = None,
    eff_orientation: str | None = None,
) -> int:
    im = _load_image_file(img_path)
    print_imgs = _facade_hook('gdi_print_images', gdi_print_images)
    return print_imgs(
        printer, [im], copies, doc_name, output, fit,
        options=options, eff_orientation=eff_orientation,
    )


def _gdi_print_pdf_streaming(
    printer: str,
    pdf_path: str,
    doc_name: str,
    output: str | None,
    norm: dict,
    doc_kind: str = 'pdf',
    rotation: int = 0,
) -> tuple[int, str]:
    """逐页高分辨率渲染并立即输出 PDF 页面，避免 300/600 DPI 整本预渲染撑爆内存。"""
    try:
        import pymupdf
    except ImportError:
        raise ImportError('PyMuPDF 未安装')
    from PIL import Image

    open_dc = _facade_hook('_open_printer_dc', _open_printer_dc)
    doc = pymupdf.open(pdf_path)
    try:
        sel_idx = parse_page_range(norm['page_range'], len(doc), norm['page_parity'])
        if not sel_idx:
            return 0, 'portrait'
        first_rect = doc[sel_idx[0]].rect
        rw = int(round(first_rect.width))
        rh = int(round(first_rect.height))
        if rotation % 180 == 90:
            rw, rh = rh, rw
        eff_orient, _, _ = resolve_orientation_and_grid(
            1, norm['orientation'], [(rw, rh)],
        )

        dc = open_dc(printer, norm, eff_orient)
        try:
            page_w, page_h, dev_dpi = _page_metrics(dc)
            render_dpi = min(max(150, norm['print_dpi']), max(300, dev_dpi))
            eff_margin = _effective_margin_mm(norm, doc_kind, is_nup=False)
            grayscale = norm['color_mode'] == 'grayscale'
            cs = pymupdf.csGRAY if grayscale else pymupdf.csRGB
            mode = 'L' if grayscale else 'RGB'

            seq = _build_copy_sequence(sel_idx, norm['copies'], norm['collate'])
            dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
            doc_started = True
            printed = 0
            last_idx = None
            last_im = None
            try:
                for idx in seq:
                    if idx != last_idx or last_im is None:
                        pix = doc[idx].get_pixmap(dpi=render_dpi, colorspace=cs, alpha=False)
                        im = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                        last_im = _rotate_pil_cw(im, rotation)
                        last_idx = idx
                    dc.StartPage()
                    _configure_gdi_quality(dc)
                    _draw_image(
                        dc, last_im, page_w, page_h, dev_dpi,
                        scale_mode=norm['scale_mode'],
                        margin_mm=eff_margin,
                        color_mode=norm['color_mode'],
                    )
                    dc.EndPage()
                    printed += 1
                dc.EndDoc()
                doc_started = False
                return printed, eff_orient
            except Exception:
                if doc_started:
                    try:
                        dc.AbortDoc()
                    except Exception:
                        pass
                raise
        finally:
            try:
                dc.DeleteDC()
            except Exception:
                pass
    finally:
        doc.close()
