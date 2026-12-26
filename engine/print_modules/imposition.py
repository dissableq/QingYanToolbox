# -*- coding: utf-8 -*-
"""N-up imposition composition and text-page raster rendering."""
from __future__ import annotations

import os


def _load_pil_font(px_size: int):
    from PIL import ImageFont

    size = max(10, int(px_size))
    fonts_dir = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
    for fname in ('msyh.ttc', 'msyhbd.ttc', 'simsun.ttc', 'simhei.ttf', 'segoeui.ttf'):
        fp = os.path.join(fonts_dir, fname)
        if os.path.isfile(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _text_width(draw, txt: str, font) -> float:
    try:
        return float(draw.textlength(txt, font=font))
    except Exception:
        bbox = draw.textbbox((0, 0), txt, font=font)
        return float(max(0, bbox[2] - bbox[0]))


def _truncate_text(draw, txt: str, font, max_w: int) -> str:
    if max_w <= 12 or not txt:
        return ''
    if _text_width(draw, txt, font) <= max_w:
        return txt
    ell = '…'
    lo, hi, best = 0, len(txt), ''
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = txt[:mid] + ell
        if _text_width(draw, cand, font) <= max_w:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best or ell


def _draw_dashed_rect(
    draw,
    box: tuple[int, int, int, int],
    color=(165, 172, 170),
    dash: int = 8,
    gap: int = 5,
    width: int = 1,
):
    x0, y0, x1, y1 = box
    w = max(1, int(width))
    step = max(2, dash + gap)
    for x in range(x0, x1, step):
        draw.line([(x, y0), (min(x + dash, x1), y0)], fill=color, width=w)
        draw.line([(x, y1), (min(x + dash, x1), y1)], fill=color, width=w)
    for y in range(y0, y1, step):
        draw.line([(x0, y), (x0, min(y + dash, y1))], fill=color, width=w)
        draw.line([(x1, y), (x1, min(y + dash, y1))], fill=color, width=w)


def _apply_scale_fit(im, box_w: int, box_h: int, scale_mode: str):
    from PIL import Image, ImageOps

    iw, ih = im.size
    if iw <= 0 or ih <= 0 or box_w <= 0 or box_h <= 0:
        return im
    resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
    if scale_mode == 'fill':
        return ImageOps.fit(im, (box_w, box_h), method=resample)
    if scale_mode == 'actual':
        if iw <= box_w and ih <= box_h:
            return im
        scale = min(box_w / iw, box_h / ih)
        return im.resize((max(1, int(iw * scale)), max(1, int(ih * scale))), resample)
    scale = min(box_w / iw, box_h / ih)
    return im.resize((max(1, int(iw * scale)), max(1, int(ih * scale))), resample)


def compose_nup_sheets(
    items: list[tuple],
    canvas_w: int,
    canvas_h: int,
    dpi: int,
    cols: int,
    rows: int,
    margin_mm: float = 10.0,
    scale_mode: str = 'fit',
    color_mode: str = 'color',
    draw_border: bool = False,
    print_label: bool = False,
) -> list:
    """将多张位图按 cols×rows 拼版合成为物理纸张位图列表。"""
    from PIL import Image, ImageDraw

    if not items:
        return []
    cols = max(1, int(cols))
    rows = max(1, int(rows))
    per_sheet = cols * rows
    margin_px = min(
        max(0, round(margin_mm * max(72, dpi) / 25.4)),
        min(canvas_w, canvas_h) // 4,
    )
    gutter_px = max(6, round(4.0 * max(72, dpi) / 25.4)) if per_sheet > 1 else 0

    usable_w = max(cols * 20, canvas_w - 2 * margin_px - (cols - 1) * gutter_px)
    usable_h = max(rows * 20, canvas_h - 2 * margin_px - (rows - 1) * gutter_px)
    cell_w = usable_w // cols
    cell_h = usable_h // rows

    cap_font = _load_pil_font(max(11, round(dpi * 0.085))) if print_label else None
    cap_band = max(18, round(dpi * 0.14)) if print_label else 0
    pad_in = max(4, round(dpi * 0.03)) if (draw_border or per_sheet > 1) else 0

    sheets = []
    for start in range(0, len(items), per_sheet):
        chunk = items[start : start + per_sheet]
        sheet = Image.new('RGB', (canvas_w, canvas_h), (255, 255, 255))
        draw = ImageDraw.Draw(sheet)
        for idx, (raw_im, label) in enumerate(chunk):
            r = idx // cols
            c = idx % cols
            cx = margin_px + c * (cell_w + gutter_px)
            cy = margin_px + r * (cell_h + gutter_px)

            im = raw_im
            if color_mode == 'grayscale':
                im = im.convert('L').convert('RGB')
            elif im.mode != 'RGB':
                im = im.convert('RGB')

            lbl_h = cap_band if (print_label and label and cell_h > cap_band + 24) else 0
            img_area_w = max(8, cell_w - 2 * pad_in)
            img_area_h = max(8, cell_h - 2 * pad_in - lbl_h)

            fitted = _apply_scale_fit(im, img_area_w, img_area_h, scale_mode)
            px = cx + pad_in + max(0, (img_area_w - fitted.width) // 2)
            py = cy + pad_in + max(0, (img_area_h - fitted.height) // 2)
            sheet.paste(fitted, (px, py))

            if lbl_h > 0 and cap_font is not None:
                cap_txt = _truncate_text(draw, str(label), cap_font, max(12, cell_w - 2 * pad_in))
                tw = _text_width(draw, cap_txt, cap_font)
                tx = cx + max(pad_in, (cell_w - tw) / 2.0)
                ty = cy + cell_h - lbl_h + max(2, (lbl_h - cap_font.size) // 2 - 1)
                draw.text((tx, ty), cap_txt, fill=(68, 76, 74), font=cap_font)

            if draw_border:
                b_scale = max(1, round(max(72, dpi) / 200))
                _draw_dashed_rect(
                    draw,
                    (cx, cy, cx + cell_w - 1, cy + cell_h - 1),
                    dash=8 * b_scale,
                    gap=5 * b_scale,
                    width=b_scale,
                )
        sheets.append(sheet)
    return sheets


def _render_text_to_images(
    text: str,
    page_w: int,
    page_h: int,
    dpi: int,
    margin_mm: float = 10.0,
    font_pt: int = 11,
) -> list:
    """将纯文本渲染为分页位图列表，供 N 合 1 拼版、跨文件合并与边框/文件名打印使用。"""
    from PIL import Image, ImageDraw

    px_size = max(12, round(font_pt * max(72, dpi) / 72.0))
    font = _load_pil_font(px_size)
    probe = Image.new('RGB', (16, 16), (255, 255, 255))
    pdraw = ImageDraw.Draw(probe)

    margin = min(
        max(8, round(margin_mm * max(72, dpi) / 25.4)),
        min(page_w, page_h) // 4,
    )
    max_w = max(40, page_w - 2 * margin)
    line_h = max(px_size + 4, int(px_size * 1.42))
    lpp = max(1, (page_h - 2 * margin) // line_h)

    phys: list[str] = []
    for raw in text.replace('\t', '    ').splitlines():
        line = raw.rstrip('\r')
        if not line:
            phys.append('')
            continue
        while line:
            if _text_width(pdraw, line, font) <= max_w:
                phys.append(line)
                break
            lo, hi, fit = 1, len(line), 1
            while lo <= hi:
                mid = (lo + hi) // 2
                if _text_width(pdraw, line[:mid], font) <= max_w:
                    fit = mid
                    lo = mid + 1
                else:
                    hi = mid - 1
            phys.append(line[:fit])
            line = line[fit:]

    chunks = [phys[i : i + lpp] for i in range(0, len(phys), lpp)] or [[]]
    imgs = []
    for pg in chunks:
        im = Image.new('RGB', (page_w, page_h), (255, 255, 255))
        draw = ImageDraw.Draw(im)
        y = margin
        for ln in pg:
            if ln:
                draw.text((margin, y), ln, fill=(24, 28, 28), font=font)
            y += line_h
        imgs.append(im)
    return imgs
