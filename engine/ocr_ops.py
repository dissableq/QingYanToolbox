# -*- coding: utf-8 -*-
"""Offline OCR engine using RapidOCR (ONNX Runtime, zero network access)."""
from __future__ import annotations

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


def ocr_image_to_text(img_or_path) -> str:
    """Recognize text from a PIL Image or image file path completely offline."""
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
        return ''
    lines = []
    for item in result:
        if isinstance(item, (list, tuple)) and len(item) >= 2 and item[1]:
            lines.append(str(item[1]).strip())
    return '\n'.join(line for line in lines if line)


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
