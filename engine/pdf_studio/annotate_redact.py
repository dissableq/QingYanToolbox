# -*- coding: utf-8 -*-
"""PDF stamp/signature placement and permanent text redaction."""
from __future__ import annotations

import io
import os
import re
from typing import List

from engine.core import FileResult
from engine.ops_modules.common import _out
from engine.pdf_studio.common import _facade_hook, _open_fitz, parse_page_indices_1based
from engine.safety import atomic_save

_REDACT_PATTERNS = {
    'phone': re.compile(r'(?<!\d)(1[3-9]\d{9})(?!\d)'),
    'idcard': re.compile(r'(?<!\d)([1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx])(?!\d)'),
    'email': re.compile(r'([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})'),
    'bankcard': re.compile(r'(?<!\d)(\d{16,19})(?!\d)'),
}


def pdf_add_stamp(path: str, options: dict) -> FileResult:
    """在 PDF 首页/末页/指定页/全部页的指定位置加盖透明图章或电子签名。"""
    import pymupdf
    from PIL import Image

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    stamp_path = str(options.get('stamp_image') or options.get('seal_image') or '').strip()
    if not stamp_path or not os.path.isfile(stamp_path):
        return FileResult(path, 'skipped', '未选择有效的印章/签名图片')

    scope = str(options.get('stamp_pages') or '全部页')
    scope_spec = str(options.get('stamp_pages_spec') or '').strip()
    pos = str(options.get('stamp_position') or '右下角')
    scale_pct = max(5, min(60, int(options.get('stamp_scale_pct', 18) or 18)))
    opacity_pct = max(10, min(100, int(options.get('stamp_opacity', 85) or 85)))

    try:
        with Image.open(stamp_path) as raw_im:
            rgba = raw_im.convert('RGBA')
            if opacity_pct < 100:
                r_c, g_c, b_c, a_c = rgba.split()
                a_c = a_c.point(lambda v: round(v * opacity_pct / 100.0))
                rgba = Image.merge('RGBA', (r_c, g_c, b_c, a_c))
            buf = io.BytesIO()
            rgba.save(buf, format='PNG')
            png_bytes = buf.getvalue()
            sw, sh = max(1, rgba.width), max(1, rgba.height)
    except Exception as exc:
        return FileResult(path, 'fail', f'读取印章/签名图片失败: {exc}')

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_stamp')
    stamped = 0

    try:
        total = len(doc)
        if total == 0:
            return FileResult(path, 'skipped', 'PDF 无页面')

        if scope == '仅首页':
            targets = {0}
        elif scope == '仅末页':
            targets = {total - 1}
        elif scope == '指定页码':
            if not scope_spec:
                return FileResult(path, 'skipped', '请填写需要盖章的页码（如 1, 3-5）')
            targets = set(parse_page_indices_1based(scope_spec, total))
        else:
            targets = set(range(total))

        if not targets:
            return FileResult(path, 'skipped', '指定页码范围内无可盖章页面')

        pad = 28.0
        for idx in sorted(targets):
            pg = doc[idx]
            pw, ph = float(pg.rect.width), float(pg.rect.height)
            dw = max(24.0, pw * (scale_pct / 100.0))
            dh = max(24.0, dw * (sh / sw))
            if pos == '左下角':
                x0, y0 = pad, max(pad, ph - pad - dh)
            elif pos == '右上角':
                x0, y0 = max(pad, pw - pad - dw), pad
            elif pos == '左上角':
                x0, y0 = pad, pad
            elif pos == '页面居中':
                x0, y0 = (pw - dw) / 2.0, (ph - dh) / 2.0
            else:
                x0, y0 = max(pad, pw - pad - dw), max(pad, ph - pad - dh)
            rect = pymupdf.Rect(x0, y0, min(pw, x0 + dw), min(ph, y0 + dh))
            pg.insert_image(rect, stream=png_bytes, overlay=True)
            stamped += 1

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc,),
        )
    except ValueError as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', str(exc))
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'PDF 盖章失败: {exc}')

    return FileResult(path, 'ok', f'已在 {stamped} 页加盖印章/签名', out, undo=undo)


def pdf_redact_text(path: str, options: dict) -> FileResult:
    """不可逆永久涂黑脱敏：彻底删除底层匹配文本并覆盖实心黑块（无法复制或恢复）。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    preset = str(options.get('redact_preset') or '手机号 + 身份证 + 邮箱 + 银行卡（全部敏感信息）')
    kw_raw = str(options.get('redact_keywords') or '').strip()
    use_regex = bool(options.get('redact_regex', False))

    regex_list: List[re.Pattern] = []
    literal_tokens: List[str] = []

    if '全部敏感信息' in preset:
        regex_list.extend(_REDACT_PATTERNS.values())
    elif '仅手机号' in preset:
        regex_list.append(_REDACT_PATTERNS['phone'])
    elif '仅身份证' in preset:
        regex_list.append(_REDACT_PATTERNS['idcard'])

    if kw_raw:
        parts = [p.strip() for p in re.split(r'[,，;\n]+', kw_raw) if p.strip()]
        if use_regex:
            for p in parts:
                try:
                    regex_list.append(re.compile(p))
                except re.error as exc:
                    return FileResult(path, 'fail', f'正则表达式语法有误 ({p}): {exc}')
        else:
            literal_tokens.extend(parts)

    if not regex_list and not literal_tokens:
        return FileResult(path, 'skipped', '请选择脱敏预设或填写涂黑关键词')

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_redact')
    hits = 0

    try:
        for page in doc:
            tokens_to_erase: List[str] = list(literal_tokens)
            if regex_list:
                pg_txt = page.get_text('text') or ''
                seen_tok: set[str] = set(tokens_to_erase)
                for pat in regex_list:
                    for m in pat.finditer(pg_txt):
                        tok = m.group(1) if pat.groups else m.group(0)
                        if tok and tok not in seen_tok:
                            seen_tok.add(tok)
                            tokens_to_erase.append(tok)

            page_hits = 0
            for tok in tokens_to_erase:
                for rect in page.search_for(tok):
                    page.add_redact_annot(rect, fill=(0, 0, 0))
                    page_hits += 1

            if page_hits > 0:
                img_none = getattr(pymupdf, 'PDF_REDACT_IMAGE_NONE', 0)
                page.apply_redactions(images=img_none)
                hits += page_hits

        if hits == 0:
            doc.close()
            return FileResult(path, 'skipped', '未在 PDF 中找到匹配的敏感信息或关键词')

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=4, deflate=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'永久涂黑脱敏失败: {exc}')

    return FileResult(path, 'ok', f'已永久擦除并涂黑 {hits} 处内容（不可复制恢复）', out, undo=undo)
