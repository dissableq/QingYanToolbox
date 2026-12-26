# -*- coding: utf-8 -*-
"""证照 1:1 A4 拼版与多票据网格排版 PDF 生成器（纯离线，基于 reportlab）。"""
from __future__ import annotations

import math
import os
from typing import List, Optional

from engine.safety import atomic_save

# ISO/IEC 7810 ID-1（中国二代身份证物理尺寸：85.6mm × 54.0mm）
ID_CARD_W_MM = 85.6
ID_CARD_H_MM = 54.0


def _open_oriented_rgb(path: str, grayscale: bool = False):
    from PIL import Image, ImageOps

    with Image.open(path) as raw:
        im = ImageOps.exif_transpose(raw).convert('RGB')
        if grayscale:
            im = im.convert('L').convert('RGB')
    return im


def build_id_card_a4_pdf(
    front_path: str,
    back_path: str,
    out_path: str,
    gap_mm: float = 28.0,
    grayscale: bool = False,
    cut_marks: bool = True,
) -> str:
    """将身份证正反面按 1:1 真实物理尺寸（85.6mm × 54.0mm）居中排版到 A4 PDF。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    if not os.path.isfile(front_path):
        raise FileNotFoundError(f'正面图片不存在：{front_path}')
    if not os.path.isfile(back_path):
        raise FileNotFoundError(f'反面图片不存在：{back_path}')

    front_im = _open_oriented_rgb(front_path, grayscale=grayscale)
    back_im = _open_oriented_rgb(back_path, grayscale=grayscale)

    pw, ph = A4
    cw = ID_CARD_W_MM * mm
    ch = ID_CARD_H_MM * mm
    gap = max(8.0, float(gap_mm)) * mm
    max_gap = max(8.0 * mm, ph - ch * 2.0 - 8.0 * mm)
    if gap > max_gap:
        gap = max_gap
    x0 = (pw - cw) / 2.0
    total_h = ch * 2.0 + gap
    y_bottom = (ph - total_h) / 2.0
    y_top = y_bottom + ch + gap

    def _render(dst: str):
        c = canvas.Canvas(dst, pagesize=A4)
        c.drawImage(ImageReader(front_im), x0, y_top, width=cw, height=ch, preserveAspectRatio=False)
        c.drawImage(ImageReader(back_im), x0, y_bottom, width=cw, height=ch, preserveAspectRatio=False)
        if cut_marks:
            c.setStrokeColorRGB(0.6, 0.6, 0.6)
            c.setLineWidth(0.5)
            c.setDash(3, 3)
            c.rect(x0, y_top, cw, ch, stroke=1, fill=0)
            c.rect(x0, y_bottom, cw, ch, stroke=1, fill=0)
        c.showPage()
        c.save()

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    try:
        atomic_save(_render, out_path)
    finally:
        for im_obj in (front_im, back_im):
            try:
                im_obj.close()
            except Exception:
                pass
    return out_path


def build_receipts_a4_pdf(
    image_paths: List[str],
    out_path: str,
    cols: int = 2,
    rows: int = 2,
    margin_mm: float = 12.0,
    gap_mm: float = 6.0,
    draw_border: bool = True,
    grayscale: bool = False,
    title: Optional[str] = None,
) -> tuple[str, int]:
    """将多张票据/回单图片按网格自动排版为多页 A4 PDF（等比缩放不拉伸）。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    valid_paths = [p for p in image_paths if p and os.path.isfile(p)]
    if not valid_paths:
        raise ValueError('没有可用于拼版的有效图片')

    cols = max(1, min(4, int(cols)))
    rows = max(1, min(5, int(rows)))
    per_page = cols * rows
    total_pages = int(math.ceil(len(valid_paths) / per_page))

    pw, ph = A4
    m = max(4.0, float(margin_mm)) * mm
    g = max(2.0, float(gap_mm)) * mm
    top_reserve = (8.0 * mm) if title else 0.0
    cell_w = (pw - 2 * m - (cols - 1) * g) / cols
    cell_h = (ph - 2 * m - top_reserve - (rows - 1) * g) / rows
    if cell_w <= 12.0 or cell_h <= 12.0:
        raise ValueError('页边距或间距过大，没有足够的票据排版空间，请调小边距或间距')

    def _render(dst: str):
        c = canvas.Canvas(dst, pagesize=A4)
        title_font = 'Helvetica'
        if title:
            from engine.office_ops import _pdf_cjk_font
            title_font = _pdf_cjk_font(title)
        for p_idx in range(total_pages):
            if title:
                c.setFont(title_font, 10)
                c.drawString(m, ph - m - 2 * mm, f'{title} ({p_idx + 1}/{total_pages})')
            chunk = valid_paths[p_idx * per_page:(p_idx + 1) * per_page]
            for i, img_path in enumerate(chunk):
                r = i // cols
                col = i % cols
                cx = m + col * (cell_w + g)
                cy = ph - m - top_reserve - (r + 1) * cell_h - r * g
                im = _open_oriented_rgb(img_path, grayscale=grayscale)
                try:
                    if draw_border:
                        c.setStrokeColorRGB(0.75, 0.75, 0.75)
                        c.setLineWidth(0.5)
                        c.rect(cx, cy, cell_w, cell_h, stroke=1, fill=0)
                    pad = 2.0 * mm
                    c.drawImage(
                        ImageReader(im),
                        cx + pad,
                        cy + pad,
                        width=max(10.0, cell_w - 2 * pad),
                        height=max(10.0, cell_h - 2 * pad),
                        preserveAspectRatio=True,
                        anchor='c',
                    )
                finally:
                    try:
                        im.close()
                    except Exception:
                        pass
            c.showPage()
        c.save()

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    atomic_save(_render, out_path)
    return out_path, total_pages
