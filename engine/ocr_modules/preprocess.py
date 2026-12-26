# -*- coding: utf-8 -*-
"""OCR scan image preprocessing and text-segment joining helpers."""
from __future__ import annotations

import math
from typing import Any, Dict, List, Tuple


def _is_cjk(ch: str) -> bool:
    if not ch:
        return False
    code = ord(ch)
    if (
        0x4E00 <= code <= 0x9FFF
        or 0x3400 <= code <= 0x4DBF
        or 0xF900 <= code <= 0xFAFF
        or 0x3000 <= code <= 0x303F
        or 0xFF00 <= code <= 0xFFEF
    ):
        return True
    return ch in '，。！？；：（）【】《》“”’‘、·—…'


def smart_join_segments(segs: List[Tuple[float, float, str]], avg_h: float = 18.0) -> str:
    """按水平间隙智能拼接同行的 OCR 片段，中文之间不乱插空格，英文数字保留空格。"""
    clean = [(float(x0), float(x1), str(t).strip()) for x0, x1, t in segs if str(t).strip()]
    if not clean:
        return ''
    clean.sort(key=lambda item: item[0])
    out = [clean[0][2]]
    prev_x1 = clean[0][1]
    for x0, x1, text in clean[1:]:
        gap = x0 - prev_x1
        prev_txt = out[-1]
        prev_ch = prev_txt[-1] if prev_txt else ''
        cur_ch = text[0] if text else ''
        if gap > max(10.0, avg_h * 1.15):
            out.append('  ')
        elif _is_cjk(prev_ch) and _is_cjk(cur_ch):
            if gap > max(12.0, avg_h * 0.9):
                out.append(' ')
        elif gap < 1.5 and (_is_cjk(prev_ch) or _is_cjk(cur_ch)):
            pass
        else:
            out.append(' ')
        out.append(text)
        prev_x1 = max(prev_x1, x1)
    return ''.join(out).strip()


def _box_bounds(pts) -> Tuple[float, float, float, float]:
    xs = [float(p[0]) for p in pts]
    ys = [float(p[1]) for p in pts]
    return min(xs), min(ys), max(xs), max(ys)


def _median(vals: List[float], default: float = 0.0) -> float:
    if not vals:
        return default
    s = sorted(vals)
    mid = len(s) // 2
    if len(s) % 2 == 1:
        return float(s[mid])
    return 0.5 * (float(s[mid - 1]) + float(s[mid]))


def _weighted_median(items: List[Tuple[float, float]]) -> float:
    if not items:
        return 0.0
    s = sorted(items, key=lambda kv: kv[0])
    total = sum(max(0.0, w) for _v, w in s)
    if total <= 0:
        return _median([v for v, _w in s])
    acc = 0.0
    half = total * 0.5
    for v, w in s:
        acc += max(0.0, w)
        if acc >= half:
            return float(v)
    return float(s[-1][0])


def preprocess_scan_image(
    pil_img,
    enhance: bool = True,
    deskew: bool = True,
) -> Tuple[Any, Dict[str, Any]]:
    """对扫描件或手机拍照图片做轻微自动纠偏（±12°）与温和去灰底增强（不做破坏性二值化）。"""
    from PIL import Image, ImageOps

    if pil_img is None:
        return pil_img, {'angle': 0.0, 'enhanced': False}
    try:
        rgb_img = ImageOps.exif_transpose(pil_img)
    except Exception:
        rgb_img = pil_img
    if rgb_img.mode != 'RGB':
        rgb_img = rgb_img.convert('RGB')

    meta: Dict[str, Any] = {'angle': 0.0, 'enhanced': False}
    if not enhance and not deskew:
        return rgb_img, meta

    try:
        import cv2
        import numpy as np
    except Exception:
        return rgb_img, meta

    arr = np.asarray(rgb_img)
    if arr.ndim != 3 or min(arr.shape[0], arr.shape[1]) < 40:
        return rgb_img, meta

    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
    dyn_range = float(np.percentile(gray, 98) - np.percentile(gray, 2))
    if dyn_range < 10.0:
        return rgb_img, meta

    h, w = gray.shape

    if deskew:
        try:
            _, inv = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV | cv2.THRESH_OTSU)
            k_len = max(15, min(35, int(w * 0.025)))
            horiz = cv2.dilate(inv, np.ones((1, k_len), np.uint8), iterations=1)
            edges = cv2.Canny(horiz, 50, 150, apertureSize=3)
            min_len = max(36, int(w * 0.08))
            lines = cv2.HoughLinesP(
                edges, 1, np.pi / 360.0, threshold=70,
                minLineLength=min_len, maxLineGap=10,
            )
            angles: List[Tuple[float, float]] = []
            if lines is not None and len(lines) > 0:
                for seg in np.reshape(lines, (-1, 4)):
                    x1, y1, x2, y2 = [float(v) for v in seg]
                    if x2 < x1:
                        x1, y1, x2, y2 = x2, y2, x1, y1
                    dx = x2 - x1
                    dy = y2 - y1
                    length = math.hypot(dx, dy)
                    if dx <= 1.0 or length < min_len:
                        continue
                    deg = math.degrees(math.atan2(dy, dx))
                    if abs(deg) <= 12.0:
                        angles.append((deg, length))
            if len(angles) >= 2:
                med_angle = _weighted_median(angles)
                if 0.45 <= abs(med_angle) <= 12.0:
                    center = (w / 2.0, h / 2.0)
                    rot_mat = cv2.getRotationMatrix2D(center, med_angle, 1.0)
                    arr = cv2.warpAffine(
                        arr, rot_mat, (w, h),
                        flags=cv2.INTER_CUBIC,
                        borderMode=cv2.BORDER_CONSTANT,
                        borderValue=(255, 255, 255),
                    )
                    gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
                    meta['angle'] = round(med_angle, 2)
        except Exception:
            pass

    if enhance:
        try:
            lab = cv2.cvtColor(arr, cv2.COLOR_RGB2LAB)
            l_chan, a_chan, b_chan = cv2.split(lab)
            small_w = max(16, w // 4)
            small_h = max(16, h // 4)
            l_small = cv2.resize(l_chan, (small_w, small_h), interpolation=cv2.INTER_AREA)
            bg_small = cv2.morphologyEx(
                l_small, cv2.MORPH_CLOSE,
                cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (15, 15)),
            )
            bg_small = cv2.GaussianBlur(bg_small, (11, 11), 0)
            bg_full = cv2.resize(bg_small, (w, h), interpolation=cv2.INTER_LINEAR)

            p95_bg = float(np.percentile(bg_full, 95))
            p10_bg = float(np.percentile(bg_full, 10))
            med_bg = float(np.median(bg_full))
            changed = False

            if (p95_bg - p10_bg > 22.0) or (med_bg < 236.0):
                norm_l = np.clip(
                    l_chan.astype(np.float32) * (248.0 / np.maximum(bg_full.astype(np.float32), 48.0)),
                    0.0, 255.0,
                ).astype(np.uint8)
                l_chan = norm_l
                changed = True

            if float(np.std(l_chan)) < 40.0 and float(np.percentile(l_chan, 95) - np.percentile(l_chan, 5)) > 15.0:
                clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
                l_chan = clahe.apply(l_chan)
                changed = True

            if changed:
                merged = cv2.merge([l_chan, a_chan, b_chan])
                arr = cv2.cvtColor(merged, cv2.COLOR_LAB2RGB)
                meta['enhanced'] = True
        except Exception:
            pass

    return Image.fromarray(arr), meta
