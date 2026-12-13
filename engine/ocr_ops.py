# -*- coding: utf-8 -*-
"""Offline OCR engine using RapidOCR (ONNX Runtime, zero network access)."""
from __future__ import annotations

import io
import os
from typing import List, Tuple

from engine.core import FileResult
from engine.office_ops import _uniq_path
from engine.safety import atomic_save

IMG_OCR_EXTS = frozenset({'.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tif', '.tiff'})
_OCR_ENGINE = None


def _get_ocr():
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        try:
            from rapidocr_onnxruntime import RapidOCR
        except Exception as exc:
            raise RuntimeError(
                '未安装离线 OCR 组件 rapidocr-onnxruntime: ' + str(exc)) from exc
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE


def _ocr_out_dir(path: str, options: dict) -> str:
    d = (options.get('out_dir') or '').strip()
    if not d:
        d = os.path.join(os.path.dirname(os.path.abspath(path)), '_转换结果')
    os.makedirs(d, exist_ok=True)
    return d


def ocr_image_boxes(img_or_path) -> List[Tuple[List[Tuple[float, float]], str, float]]:
    """Return RapidOCR text regions as [(box_pts, text, score), ...] completely offline."""
    import numpy as np
    from PIL import Image

    ocr = _get_ocr()
    if isinstance(img_or_path, Image.Image):
        img = img_or_path.convert('RGB')
    else:
        with Image.open(img_or_path) as im:
            img = im.convert('RGB')
    arr = np.asarray(img)
    result, _ = ocr(arr)
    if not result:
        return []
    boxes: List[Tuple[List[Tuple[float, float]], str, float]] = []
    for item in result:
        if not isinstance(item, (list, tuple)) or len(item) < 2 or not item[1]:
            continue
        text = str(item[1]).strip()
        if not text:
            continue
        raw_box = item[0] or ()
        pts: List[Tuple[float, float]] = []
        for pt in raw_box:
            if isinstance(pt, (list, tuple)) and len(pt) >= 2:
                pts.append((float(pt[0]), float(pt[1])))
        if len(pts) < 2:
            pts = [(0.0, 0.0), (float(img.width), float(img.height))]
        try:
            score = float(item[2]) if len(item) >= 3 else 1.0
        except (TypeError, ValueError):
            score = 1.0
        boxes.append((pts, text, score))
    return boxes


def ocr_image_to_text(img_or_path) -> str:
    """Recognize text from a PIL Image or image file path completely offline."""
    boxes = ocr_image_boxes(img_or_path)
    return '\n'.join(text for _pts, text, _score in boxes if text)


def ocr_pdf_pages(path: str, zoom: float = 2.0) -> List[Tuple[int, str]]:
    """Render each PDF page to RGB and recognize text offline."""
    import pymupdf
    from PIL import Image

    pages: List[Tuple[int, str]] = []
    doc = pymupdf.open(path)
    try:
        mat = pymupdf.Matrix(zoom, zoom)
        for idx, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
            text = ocr_image_to_text(im)
            pages.append((idx, text))
    finally:
        doc.close()
    return pages


def _insert_invisible_ocr_layer(page, boxes, scale_x: float, scale_y: float) -> int:
    """Overlay invisible CJK searchable text boxes (render_mode=3) over a PDF page."""
    inserted = 0
    pw = max(10.0, float(page.rect.width))
    ph = max(10.0, float(page.rect.height))
    for box_pts, text, _score in boxes:
        if not text:
            continue
        xs = [p[0] * scale_x for p in box_pts]
        ys = [p[1] * scale_y for p in box_pts]
        x0 = max(0.0, min(pw - 4.0, min(xs)))
        x1 = max(x0 + 8.0, min(pw, max(xs)))
        y0 = max(0.0, min(ph - 4.0, min(ys)))
        y1 = max(y0 + 6.0, min(ph, max(ys)))
        box_h = max(6.0, y1 - y0)
        box_w = max(8.0, x1 - x0)
        fontsize = max(5.0, min(72.0, box_h * 0.85))
        est_w = max(1.0, len(text) * fontsize * 0.85)
        if est_w > box_w * 1.25:
            fontsize = max(4.0, fontsize * (box_w * 1.1 / est_w))
        baseline_y = min(ph - 2.0, max(4.0, y0 + box_h * 0.85))
        try:
            page.insert_text(
                (x0, baseline_y), text,
                fontname='china-s', fontsize=fontsize, render_mode=3,
            )
            inserted += 1
        except Exception:
            try:
                page.insert_text(
                    (x0, baseline_y), text,
                    fontname='helv', fontsize=fontsize, render_mode=3,
                )
                inserted += 1
            except Exception:
                pass
    return inserted


def ocr_file_to_searchable_pdf(path: str, options: dict) -> FileResult:
    """Create a dual-layer searchable PDF with invisible RapidOCR text over original imagery."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_OCR_EXTS and ext != '.pdf':
        return FileResult(path, 'skipped', f'OCR 暂不支持 {ext}')
    out_dir = _ocr_out_dir(path, options)
    stem = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_path(os.path.join(out_dir, f'{stem}_双层可搜索.pdf'))

    try:
        import pymupdf
        from PIL import Image

        if ext in IMG_OCR_EXTS:
            with Image.open(path) as im:
                rgb = im.convert('RGB')
                raw_dpi = im.info.get('dpi')
            w, h = rgb.size
            dx = dy = 96.0
            if (isinstance(raw_dpi, (tuple, list)) and len(raw_dpi) >= 2
                    and isinstance(raw_dpi[0], (int, float))
                    and isinstance(raw_dpi[1], (int, float))
                    and 10.0 <= float(raw_dpi[0]) <= 2400.0
                    and 10.0 <= float(raw_dpi[1]) <= 2400.0):
                dx, dy = float(raw_dpi[0]), float(raw_dpi[1])
            pt_w = w * 72.0 / dx
            pt_h = h * 72.0 / dy
            max_side = max(pt_w, pt_h, 1.0)
            if max_side < 144.0:
                factor = 144.0 / max_side
                pt_w *= factor
                pt_h *= factor
            elif max_side > 1684.0:
                factor = 1684.0 / max_side
                pt_w *= factor
                pt_h *= factor

            buf = io.BytesIO()
            rgb.save(buf, format='PNG')
            img_bytes = buf.getvalue()
            boxes = ocr_image_boxes(rgb)

            out_doc = pymupdf.open()
            try:
                pg = out_doc.new_page(width=pt_w, height=pt_h)
                pg.insert_image(pg.rect, stream=img_bytes)
                inserted = _insert_invisible_ocr_layer(
                    pg, boxes, pt_w / max(1, w), pt_h / max(1, h),
                )
                atomic_save(lambda dst: out_doc.save(dst, deflate=True, garbage=3), out)
            finally:
                out_doc.close()

            if inserted:
                detail = f'离线 OCR 生成双层可搜索 PDF（识别 {inserted} 处文本）'
            else:
                detail = '离线 OCR 生成双层可搜索 PDF（未检出文字，已保留原图）'
            return FileResult(path, 'ok', detail, out)

        src_doc = pymupdf.open(path)
        if src_doc.is_encrypted:
            try:
                src_doc.authenticate('')
            except Exception:
                pass
            if src_doc.is_encrypted:
                src_doc.close()
                return FileResult(path, 'fail', 'PDF 已加密，请先解密后再执行 OCR')
        if len(src_doc) == 0:
            src_doc.close()
            return FileResult(path, 'skipped', 'PDF 无页面')

        out_doc = pymupdf.open()
        try:
            out_doc.insert_pdf(src_doc)
            try:
                toc = src_doc.get_toc()
                if toc:
                    out_doc.set_toc(toc)
            except Exception:
                pass
        finally:
            src_doc.close()

        ocr_pages = 0
        total_boxes = 0
        force_ocr = bool(options.get('force_ocr'))
        mat = pymupdf.Matrix(2.0, 2.0)
        try:
            for page in out_doc:
                existing_chars = len(''.join(page.get_text('text').split()))
                if not force_ocr and existing_chars >= 20:
                    continue
                pix = page.get_pixmap(matrix=mat, alpha=False)
                im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
                boxes = ocr_image_boxes(im)
                total_boxes += _insert_invisible_ocr_layer(
                    page, boxes,
                    page.rect.width / max(1, pix.width),
                    page.rect.height / max(1, pix.height),
                )
                ocr_pages += 1
            atomic_save(lambda dst: out_doc.save(dst, deflate=True, garbage=3), out)
        finally:
            n_pages = len(out_doc)
            out_doc.close()

        detail = f'离线 OCR 生成双层可搜索 PDF（共 {n_pages} 页，OCR {ocr_pages} 页 / {total_boxes} 处文本）'
        return FileResult(path, 'ok', detail, out)
    except Exception as exc:
        return FileResult(path, 'fail', f'生成双层可搜索 PDF 失败: {exc}')


def ocr_file_to_txt(path: str, options: dict) -> FileResult:
    """Offline OCR for image or scanned PDF -> UTF-8 .txt."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_OCR_EXTS and ext != '.pdf':
        return FileResult(path, 'skipped', f'OCR 暂不支持 {ext}')
    out_dir = _ocr_out_dir(path, options)
    stem = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_path(os.path.join(out_dir, f'{stem}_ocr.txt'))
    try:
        if ext == '.pdf':
            page_texts = ocr_pdf_pages(path)
            if not page_texts:
                return FileResult(path, 'skipped', 'PDF 无页面')
            chunks = []
            non_empty = 0
            for pno, txt in page_texts:
                if txt.strip():
                    non_empty += 1
                chunks.append(f'--- 第 {pno} 页 ---\n{txt}'.rstrip())
            body = '\n\n'.join(chunks) + '\n'
            detail = f'离线 OCR 识别 {len(page_texts)} 页（有效 {non_empty} 页）'
        else:
            body = ocr_image_to_text(path)
            if not body.strip():
                return FileResult(path, 'skipped', '未识别到文字')
            detail = f'离线 OCR 识别 {len(body.splitlines())} 行文字'

        def _save(dst):
            with open(dst, 'w', encoding='utf-8', newline='\n') as fh:
                fh.write(body)

        atomic_save(_save, out)
        return FileResult(path, 'ok', detail, out)
    except Exception as exc:
        return FileResult(path, 'fail', f'离线 OCR 失败: {exc}')


def ocr_file_to_docx(path: str, options: dict) -> FileResult:
    """Offline OCR for image or scanned PDF -> editable .docx."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_OCR_EXTS and ext != '.pdf':
        return FileResult(path, 'skipped', f'OCR 暂不支持 {ext}')
    out_dir = _ocr_out_dir(path, options)
    stem = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_path(os.path.join(out_dir, f'{stem}_ocr.docx'))
    try:
        import docx

        document = docx.Document()
        if ext == '.pdf':
            page_texts = ocr_pdf_pages(path)
            if not page_texts:
                return FileResult(path, 'skipped', 'PDF 无页面')
            multi = len(page_texts) > 1
            non_empty = 0
            for pno, txt in page_texts:
                if multi:
                    document.add_heading(f'第 {pno} 页', level=2)
                lines = [ln for ln in txt.splitlines() if ln.strip()]
                if lines:
                    non_empty += 1
                for ln in lines:
                    document.add_paragraph(ln)
            detail = f'离线 OCR 转 Word（{len(page_texts)} 页，有效 {non_empty} 页）'
        else:
            txt = ocr_image_to_text(path)
            if not txt.strip():
                return FileResult(path, 'skipped', '未识别到文字')
            lines = [ln for ln in txt.splitlines() if ln.strip()]
            for ln in lines:
                document.add_paragraph(ln)
            detail = f'离线 OCR 转 Word（{len(lines)} 段文字）'

        atomic_save(document.save, out)
        return FileResult(path, 'ok', detail, out)
    except Exception as exc:
        return FileResult(path, 'fail', f'离线 OCR 转 Word 失败: {exc}')
