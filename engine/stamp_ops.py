# -*- coding: utf-8 -*-
"""扫描件进阶增强（去阴影漂白 / 去红章）与 PDF 批量电子印章/签名叠加（纯离线）。"""
from __future__ import annotations

import io
import os

from engine.safety import atomic_save


def remove_background_shadow(im):
    """自适应光照均衡去阴影漂白：让手机拍照或暗底扫描件变成干净白底，提升 OCR 准确率与省墨。"""
    import numpy as np
    from PIL import Image, ImageFilter

    rgb = im.convert('RGB')
    gray = rgb.convert('L')
    # 使用大半径模糊估算局部背景光照分布
    bg = gray.filter(ImageFilter.GaussianBlur(radius=25))
    arr_g = np.asarray(gray, dtype=np.float32)
    arr_bg = np.maximum(np.asarray(bg, dtype=np.float32), 1.0)
    norm = np.clip((arr_g / arr_bg) * 250.0, 0, 255).astype(np.uint8)
    return Image.fromarray(norm, mode='L').convert('RGB')


def remove_red_stamp(im, threshold: int = 45):
    """去除扫描件中的红色印章像素（保留黑色/深灰文字），降低印章压字对 OCR 的干扰。"""
    import numpy as np
    from PIL import Image

    arr = np.asarray(im.convert('RGB'), dtype=np.int16).copy()
    r, g, b = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2]
    is_red = (r - np.maximum(g, b)) > int(threshold)
    is_red &= r > 120
    arr[is_red] = (255, 255, 255)
    return Image.fromarray(arr.astype(np.uint8), mode='RGB')


def apply_image_stamp_to_pdf(
    pdf_path: str,
    stamp_img_path: str,
    out_path: str,
    pages: str = 'last',
    width_mm: float = 42.0,
    margin_mm: float = 18.0,
    opacity: float = 0.88,
) -> tuple[str, int]:
    """将透明 PNG 印章或手写签名批量叠加到 PDF 指定页右下角（支持 last / first / all）。"""
    import pymupdf
    from PIL import Image

    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f'PDF 不存在：{pdf_path}')
    if not os.path.isfile(stamp_img_path):
        raise FileNotFoundError(f'印章/签名图片不存在：{stamp_img_path}')

    with Image.open(stamp_img_path) as raw:
        stamp = raw.convert('RGBA')
        alpha = max(0.05, min(1.0, float(opacity)))
        if alpha < 0.999:
            r, g, b, a = stamp.split()
            a = a.point(lambda p: int(p * alpha))
            stamp = Image.merge('RGBA', (r, g, b, a))
        sw, sh = stamp.size
        buf = io.BytesIO()
        stamp.save(buf, format='PNG')
        stamp_bytes = buf.getvalue()

    pt_per_mm = 72.0 / 25.4
    w_pt = max(12.0, float(width_mm) * pt_per_mm)
    h_pt = w_pt * (sh / max(1.0, float(sw)))
    m_pt = max(4.0, float(margin_mm) * pt_per_mm)

    doc = pymupdf.open(pdf_path)
    stamped_pages = 0
    try:
        total = len(doc)
        if total == 0:
            raise ValueError('PDF 无页面')
        mode = (pages or 'last').strip().lower()
        target_indices = (
            list(range(total)) if mode == 'all'
            else ([0] if mode == 'first' else [total - 1])
        )
        for idx in target_indices:
            pg = doc[idx]
            x1 = pg.rect.width - m_pt
            y1 = pg.rect.height - m_pt
            rect = pymupdf.Rect(max(0.0, x1 - w_pt), max(0.0, y1 - h_pt), x1, y1)
            pg.insert_image(rect, stream=stamp_bytes, overlay=True)
            stamped_pages += 1
        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        atomic_save(lambda dst: doc.save(dst, deflate=True, garbage=3), out_path)
    finally:
        doc.close()

    return out_path, stamped_pages
