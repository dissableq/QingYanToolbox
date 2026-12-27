# -*- coding: utf-8 -*-
"""Offline OCR engine using RapidOCR (ONNX Runtime, zero network access)."""
from __future__ import annotations

import io
import os
import threading
from typing import List, Tuple

from engine.core import FileResult
from engine.office_ops import _uniq_path
from engine.safety import atomic_save

IMG_OCR_EXTS = frozenset({'.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tif', '.tiff'})
_OCR_ENGINE = None
_OCR_LOCK = threading.Lock()
_OCR_INFER_LOCK = threading.Lock()


def _get_ocr():
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        with _OCR_LOCK:
            if _OCR_ENGINE is None:
                try:
                    from rapidocr_onnxruntime import RapidOCR
                except Exception as exc:
                    raise RuntimeError(
                        '未安装离线 OCR 组件 rapidocr-onnxruntime: ' + str(exc)) from exc
                try:
                    _OCR_ENGINE = RapidOCR(box_thresh=0.35, unclip_ratio=1.8, text_score=0.4)
                except TypeError:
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
    from PIL import Image, ImageOps

    ocr = _get_ocr()
    if isinstance(img_or_path, Image.Image):
        img = img_or_path.convert('RGB')
    else:
        with Image.open(img_or_path) as im:
            img = ImageOps.exif_transpose(im).convert('RGB')
    arr = np.asarray(img)
    with _OCR_INFER_LOCK:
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


def _render_pdf_page_image(page, target_dpi: int = 240, max_side: int = 3200):
    import pymupdf
    from PIL import Image

    rect = page.rect
    long_pt = max(float(rect.width), float(rect.height), 1.0)
    scale = min(float(target_dpi) / 72.0, float(max_side) / long_pt)
    scale = max(1.0, min(4.0, scale))
    pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
    return Image.frombytes('RGB', [pix.width, pix.height], pix.samples)


def ocr_pdf_pages(path: str, zoom: float = 2.0, preprocess: bool = True, cancel=None) -> List[Tuple[int, str]]:
    """Render each PDF page to RGB and recognize text offline."""
    import pymupdf
    from engine.ocr_layout import preprocess_scan_image

    pages: List[Tuple[int, str]] = []
    doc = pymupdf.open(path)
    try:
        target_dpi = max(144, round(float(zoom or 2.0) * 72.0))
        for idx, page in enumerate(doc, 1):
            if cancel and cancel():
                break
            im = _render_pdf_page_image(page, target_dpi=target_dpi)
            try:
                if preprocess:
                    im, _ = preprocess_scan_image(im, enhance=True, deskew=True)
                text = ocr_image_to_text(im)
                pages.append((idx, text))
            finally:
                try:
                    im.close()
                except Exception:
                    pass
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
        from PIL import Image, ImageOps

        if ext in IMG_OCR_EXTS:
            with Image.open(path) as im:
                raw_dpi = im.info.get('dpi')
                rgb = ImageOps.exif_transpose(im).convert('RGB')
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
            if bool(options.get('ocr_preprocess', True)):
                from engine.ocr_layout import preprocess_scan_image
                ocr_im, _ = preprocess_scan_image(rgb, enhance=True, deskew=False)
            else:
                ocr_im = rgb
            boxes = ocr_image_boxes(ocr_im)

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
        preprocess = bool(options.get('ocr_preprocess', True))
        try:
            for page in out_doc:
                existing_chars = len(''.join(page.get_text('text').split()))
                if not force_ocr and existing_chars >= 20:
                    continue
                im = _render_pdf_page_image(page, target_dpi=180)
                if preprocess:
                    from engine.ocr_layout import preprocess_scan_image
                    im_ocr, _ = preprocess_scan_image(im, enhance=True, deskew=False)
                else:
                    im_ocr = im
                boxes = ocr_image_boxes(im_ocr)
                total_boxes += _insert_invisible_ocr_layer(
                    page, boxes,
                    page.rect.width / max(1, im.width),
                    page.rect.height / max(1, im.height),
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
    preprocess = bool(options.get('ocr_preprocess', True))
    cancel_fn = options.get('_cancel')
    try:
        if ext == '.pdf':
            page_texts = ocr_pdf_pages(path, zoom=3.0, preprocess=preprocess, cancel=cancel_fn)
            if cancel_fn and cancel_fn():
                return FileResult(path, 'skipped', '已取消离线 OCR')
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
            st, img_iter, reason = _iter_scan_page_images(path, target_dpi=240)
            if st != 'ok':
                return FileResult(path, st, reason)
            chunks = []
            non_empty = 0
            total_frames = 0
            for pno, im in enumerate(img_iter, 1):
                if cancel_fn and cancel_fn():
                    return FileResult(path, 'skipped', '已取消离线 OCR')
                total_frames += 1
                try:
                    if preprocess:
                        from engine.ocr_layout import preprocess_scan_image
                        im, _ = preprocess_scan_image(im, enhance=True, deskew=True)
                    txt = ocr_image_to_text(im)
                    if txt.strip():
                        non_empty += 1
                    chunks.append((pno, txt))
                finally:
                    try:
                        im.close()
                    except Exception:
                        pass
            if non_empty == 0:
                return FileResult(path, 'skipped', '未识别到文字')
            if total_frames == 1:
                body = chunks[0][1]
                detail = f'离线 OCR 识别 {len(body.splitlines())} 行文字'
            else:
                body = '\n\n'.join(f'--- 第 {pno} 页 ---\n{txt}'.rstrip() for pno, txt in chunks) + '\n'
                detail = f'离线 OCR 识别 {total_frames} 帧（有效 {non_empty} 帧）'

        def _save(dst):
            with open(dst, 'w', encoding='utf-8', newline='\n') as fh:
                fh.write(body)

        atomic_save(_save, out)
        return FileResult(path, 'ok', detail, out)
    except Exception as exc:
        return FileResult(path, 'fail', f'离线 OCR 失败: {exc}')


def _iter_scan_page_images(path: str, target_dpi: int = 240):
    """流式逐页/逐帧生成 RGB PIL.Image，避免多页高分辨率扫描件撑爆内存（支持多页 TIFF）。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in IMG_OCR_EXTS:
        from PIL import Image, ImageOps, ImageSequence

        def _img_gen():
            with Image.open(path) as raw:
                n_frames = int(getattr(raw, 'n_frames', 1) or 1)
                if ext in ('.tif', '.tiff') and n_frames > 1:
                    for frame in ImageSequence.Iterator(raw):
                        yield ImageOps.exif_transpose(frame).convert('RGB')
                else:
                    yield ImageOps.exif_transpose(raw).convert('RGB')

        return 'ok', _img_gen(), ''
    if ext == '.pdf':
        import pymupdf
        doc = pymupdf.open(path)
        if doc.is_encrypted:
            try:
                doc.authenticate('')
            except Exception:
                pass
            if doc.is_encrypted:
                doc.close()
                return 'fail', iter(()), 'PDF 已加密，请先解密后再执行 OCR'
        if len(doc) == 0:
            doc.close()
            return 'skipped', iter(()), 'PDF 无页面'

        def _pdf_gen():
            try:
                for pg in doc:
                    yield _render_pdf_page_image(pg, target_dpi=target_dpi)
            finally:
                doc.close()

        return 'ok', _pdf_gen(), ''
    return 'skipped', iter(()), f'OCR 暂不支持 {ext}'


def _load_scan_page_images(path: str, target_dpi: int = 240) -> tuple[str, list, str]:
    """统一读取图片或扫描 PDF 每页为 RGB PIL.Image 列表（保留兼容包装）。"""
    st, gen, reason = _iter_scan_page_images(path, target_dpi=target_dpi)
    if st != 'ok':
        return st, [], reason
    return 'ok', list(gen), ''


def _resolve_ai_vision_config(options: dict) -> dict:
    cfg = options.get('ai_config')
    if isinstance(cfg, dict) and (cfg.get('base_url') or cfg.get('model')):
        return dict(cfg)
    try:
        from engine.store import ParamStore
        loaded = ParamStore().load_ai_config()
        if isinstance(loaded, dict):
            return loaded
    except Exception:
        pass
    return {}


def _set_docx_table_borders(table) -> None:
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls

    tbl_pr = table._tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement('w:tblPr')
        table._tbl.insert(0, tbl_pr)
    for child in list(tbl_pr):
        if child.tag.endswith('tblBorders'):
            tbl_pr.remove(child)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="B0B8B5"/>'
        '</w:tblBorders>'
    )
    tbl_pr.append(borders)


def _write_docx_table(document, rows: list, merges: list, col_widths_px=None) -> None:
    from docx.shared import Inches, Pt

    if not rows:
        return
    nrows = len(rows)
    ncols = max((len(r) for r in rows), default=0)
    if nrows <= 0 or ncols <= 0:
        return

    norm_rows = [list(r) + [''] * (ncols - len(r)) for r in rows]
    tbl = document.add_table(rows=nrows, cols=ncols)
    _set_docx_table_borders(tbl)

    used_spans: set[tuple[int, int]] = set()
    valid_merges: list[tuple[int, int, int, int]] = []
    for span in merges or ():
        try:
            r0, c0, r1, c1 = [int(v) for v in span]
        except Exception:
            continue
        if not (0 <= r0 <= r1 < nrows and 0 <= c0 <= c1 < ncols and (r1 > r0 or c1 > c0)):
            continue
        cells_in = {(rr, cc) for rr in range(r0, r1 + 1) for cc in range(c0, c1 + 1)}
        if cells_in & used_spans:
            continue
        used_spans.update(cells_in)
        valid_merges.append((r0, c0, r1, c1))

    for r0, c0, r1, c1 in valid_merges:
        tbl.cell(r0, c0).merge(tbl.cell(r1, c1))

    for r_idx, row in enumerate(norm_rows):
        for c_idx, val in enumerate(row):
            if (r_idx, c_idx) in used_spans and not any(
                r_idx == m[0] and c_idx == m[1] for m in valid_merges
            ):
                continue
            cell = tbl.cell(r_idx, c_idx)
            cell.text = str(val or '')
            if r_idx == 0 and any(str(x or '').strip() for x in norm_rows[0]):
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.bold = True
                        run.font.size = Pt(10)

    if col_widths_px and len(col_widths_px) == ncols:
        total_w = max(1.0, sum(max(12.0, float(w)) for w in col_widths_px))
        total_in = 6.2
        try:
            tbl.autofit = False
            for c_idx, cw in enumerate(col_widths_px):
                w_in = max(0.45, total_in * max(12.0, float(cw)) / total_w)
                tbl.columns[c_idx].width = Inches(w_in)
        except Exception:
            pass


def _safe_sheet_name(name: str, existing: set[str]) -> str:
    clean = ''.join('_' if c in '[]:*?/\\' else c for c in str(name or '表')).strip("'") or '表'
    clean = clean[:31]
    cand = clean
    idx = 2
    while cand in existing:
        sfx = f'_{idx}'
        cand = clean[:31 - len(sfx)] + sfx
        idx += 1
    existing.add(cand)
    return cand


def ocr_file_to_excel(path: str, options: dict) -> FileResult:
    """Offline OCR (or optional AI Vision) for image / scanned PDF -> editable .xlsx tables."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_OCR_EXTS and ext != '.pdf':
        return FileResult(path, 'skipped', f'OCR 暂不支持 {ext}')

    custom_out = (options.get('_out_path') or '').strip()
    if custom_out:
        out = custom_out
    else:
        out_dir = _ocr_out_dir(path, options)
        stem = os.path.splitext(os.path.basename(path))[0]
        out = _uniq_path(os.path.join(out_dir, f'{stem}_ocr.xlsx'))

    st, page_imgs, reason = _iter_scan_page_images(path, target_dpi=240)
    if st != 'ok':
        return FileResult(path, st, reason)

    cancel_fn = options.get('_cancel')
    use_vision = bool(options.get('use_ai_vision', False))
    preprocess = bool(options.get('ocr_preprocess', True))
    table_mode = str(options.get('ocr_table_mode', 'auto') or 'auto').strip().lower()
    if table_mode not in ('auto', 'bordered', 'borderless'):
        table_mode = 'auto'
    merge_pages = bool(options.get('ocr_merge_pages', False))

    try:
        import numpy as np
        import openpyxl
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
        from engine.convert_modules.pdf_export import _num_cell
        from engine.ocr_layout import (
            ai_vision_extract_page,
            detect_bordered_tables,
            extract_borderless_table,
            fill_bordered_table,
            merge_table_pages,
            preprocess_scan_image,
        )

        vision_cfg = _resolve_ai_vision_config(options) if use_vision else {}
        vision_fn = options.get('vision_client_fn')

        extracted_tables: list[dict] = []
        deskew_cnt = 0

        for pno, raw_im in enumerate(page_imgs, 1):
            if cancel_fn and cancel_fn():
                return FileResult(path, 'skipped', '已取消 OCR 转 Excel')
            im = raw_im
            try:
                if preprocess:
                    im, meta = preprocess_scan_image(im, enhance=True, deskew=True)
                    if abs(meta.get('angle', 0.0)) >= 0.45:
                        deskew_cnt += 1

                if use_vision:
                    vres = ai_vision_extract_page(im, 'excel', vision_cfg, client_fn=vision_fn)
                    for tidx, tbl in enumerate(vres.get('tables') or (), 1):
                        rows = tbl.get('rows') or []
                        if not any(any(str(c or '').strip() for c in r) for r in rows):
                            continue
                        extracted_tables.append({
                            'sheet': tbl.get('title') or (f'第{pno}页' if tidx == 1 else f'第{pno}页_{tidx}'),
                            'rows': rows,
                            'merges': list(tbl.get('merges') or []),
                            'col_widths': [],
                        })
                    continue

                boxes = ocr_image_boxes(im)
                if not boxes:
                    continue

                page_added = 0
                consumed_all: set[int] = set()
                if table_mode in ('auto', 'bordered'):
                    arr = np.asarray(im)
                    btables = detect_bordered_tables(arr)
                    for btbl in btables:
                        grid, merges, consumed, col_widths = fill_bordered_table(btbl, boxes)
                        if not grid or not any(cell.strip() for row in grid for cell in row):
                            continue
                        consumed_all.update(consumed)
                        page_added += 1
                        extracted_tables.append({
                            'sheet': f'第{pno}页' if page_added == 1 else f'第{pno}页_表{page_added}',
                            'rows': grid,
                            'merges': merges,
                            'col_widths': col_widths,
                        })

                if table_mode == 'borderless':
                    bl = extract_borderless_table(boxes, im.width, im.height)
                    if bl and bl.get('rows'):
                        extracted_tables.append({
                            'sheet': f'第{pno}页',
                            'rows': bl['rows'],
                            'merges': [],
                            'col_widths': bl.get('col_widths') or [],
                        })
                elif table_mode == 'auto':
                    rem_boxes = [box for idx, box in enumerate(boxes) if idx not in consumed_all]
                    if page_added == 0:
                        bl = extract_borderless_table(rem_boxes, im.width, im.height)
                        if bl and bl.get('rows'):
                            extracted_tables.append({
                                'sheet': f'第{pno}页',
                                'rows': bl['rows'],
                                'merges': [],
                                'col_widths': bl.get('col_widths') or [],
                            })
                    elif rem_boxes:
                        bl = extract_borderless_table(rem_boxes, im.width, im.height)
                        if bl and bl.get('is_tabular') and bl.get('rows'):
                            page_added += 1
                            extracted_tables.append({
                                'sheet': f'第{pno}页_表{page_added}',
                                'rows': bl['rows'],
                                'merges': [],
                                'col_widths': bl.get('col_widths') or [],
                            })
            finally:
                for _h in ((raw_im,) if im is raw_im else (raw_im, im)):
                    try:
                        _h.close()
                    except Exception:
                        pass

        if not extracted_tables:
            return FileResult(path, 'skipped', '未识别到可导出的表格或文字')

        if merge_pages and len(extracted_tables) > 1:
            extracted_tables = merge_table_pages(extracted_tables)

        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        used_names: set[str] = set()
        thin_side = Side(style='thin', color='D0D7D5')
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        hdr_fill = PatternFill('solid', fgColor='EFF4F3')
        hdr_font = Font(bold=True)
        total_rows = 0

        for tbl in extracted_tables:
            rows = tbl.get('rows') or []
            if not rows:
                continue
            ncols = max((len(r) for r in rows), default=0)
            if ncols <= 0:
                continue
            norm_rows = [list(r) + [''] * (ncols - len(r)) for r in rows]
            sname = _safe_sheet_name(tbl.get('sheet') or '表', used_names)
            ws = wb.create_sheet(title=sname)

            for r_idx, row in enumerate(norm_rows, 1):
                for c_idx, val in enumerate(row, 1):
                    parsed = _num_cell(val)
                    cell = ws.cell(row=r_idx, column=c_idx, value=parsed)
                    cell.border = cell_border
                    if r_idx == 1:
                        cell.font = hdr_font
                        cell.fill = hdr_fill
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                    else:
                        cell.alignment = Alignment(vertical='center', wrap_text=True)
                total_rows += 1

            # 合并单元格
            used_cells: set[tuple[int, int]] = set()
            for span in (tbl.get('merges') or ()):
                try:
                    r0, c0, r1, c1 = [int(v) for v in span]
                except Exception:
                    continue
                if not (0 <= r0 <= r1 < len(norm_rows) and 0 <= c0 <= c1 < ncols and (r1 > r0 or c1 > c0)):
                    continue
                span_set = {(rr, cc) for rr in range(r0, r1 + 1) for cc in range(c0, c1 + 1)}
                if span_set & used_cells:
                    continue
                used_cells.update(span_set)
                ws.merge_cells(
                    start_row=r0 + 1, start_column=c0 + 1,
                    end_row=r1 + 1, end_column=c1 + 1,
                )

            if len(norm_rows) >= 2:
                ws.freeze_panes = 'A2'

            col_widths_px = tbl.get('col_widths') or []
            for c_idx in range(ncols):
                max_len = 6
                for row in norm_rows:
                    txt = str(row[c_idx] or '')
                    for seg in txt.splitlines():
                        w_est = sum(2 if ord(ch) > 127 else 1 for ch in seg)
                        if w_est > max_len:
                            max_len = w_est
                px_hint = float(col_widths_px[c_idx]) * 0.08 if c_idx < len(col_widths_px) else 0.0
                ws.column_dimensions[get_column_letter(c_idx + 1)].width = round(
                    min(48.0, max(8.0, max(max_len + 3.0, px_hint))), 1,
                )

        if not wb.sheetnames:
            return FileResult(path, 'skipped', '未识别到可导出的表格或文字')

        atomic_save(wb.save, out)
        mode_tag = 'AI 视觉' if use_vision else '离线 OCR'
        notes = [f'{len(wb.sheetnames)} 个工作表', f'{total_rows} 行']
        if deskew_cnt:
            notes.append(f'已纠偏 {deskew_cnt} 页')
        return FileResult(path, 'ok', f'{mode_tag} 转 Excel（{"，".join(notes)}）', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'识别转 Excel 失败: {exc}')


def ocr_file_to_docx(path: str, options: dict) -> FileResult:
    """Offline OCR (or optional AI Vision) for image / scanned PDF -> layout-preserving editable .docx."""
    ext = os.path.splitext(path)[1].lower()
    if ext not in IMG_OCR_EXTS and ext != '.pdf':
        return FileResult(path, 'skipped', f'OCR 暂不支持 {ext}')

    custom_out = (options.get('_out_path') or '').strip()
    if custom_out:
        out = custom_out
    else:
        out_dir = _ocr_out_dir(path, options)
        stem = os.path.splitext(os.path.basename(path))[0]
        out = _uniq_path(os.path.join(out_dir, f'{stem}_ocr.docx'))

    st, page_imgs, reason = _iter_scan_page_images(path, target_dpi=240)
    if st != 'ok':
        return FileResult(path, st, reason)

    cancel_fn = options.get('_cancel')
    use_vision = bool(options.get('use_ai_vision', False))
    preprocess = bool(options.get('ocr_preprocess', True))

    try:
        import docx
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        import numpy as np
        from engine.ocr_layout import (
            ai_vision_extract_page,
            preprocess_scan_image,
            reconstruct_page_blocks,
        )

        vision_cfg = _resolve_ai_vision_config(options) if use_vision else {}
        vision_fn = options.get('vision_client_fn')

        document = docx.Document()
        n_tables = 0
        n_paras = 0
        valid_pages = 0
        total_pages = 0

        for pno, raw_im in enumerate(page_imgs, 1):
            if cancel_fn and cancel_fn():
                return FileResult(path, 'skipped', '已取消 OCR 转 Word')
            total_pages += 1
            im = raw_im
            try:
                if preprocess:
                    im, _ = preprocess_scan_image(im, enhance=True, deskew=True)

                if use_vision:
                    vres = ai_vision_extract_page(im, 'word', vision_cfg, client_fn=vision_fn)
                    blocks = vres.get('blocks') or []
                else:
                    boxes = ocr_image_boxes(im)
                    blocks = reconstruct_page_blocks(np.asarray(im), boxes) if boxes else []
            finally:
                for _h in ((raw_im,) if im is raw_im else (raw_im, im)):
                    try:
                        _h.close()
                    except Exception:
                        pass

            if not blocks:
                continue

            if valid_pages > 0:
                document.add_page_break()
            valid_pages += 1

            for blk in blocks:
                btype = blk.get('type')
                if btype == 'table':
                    rows = blk.get('rows') or []
                    if rows:
                        _write_docx_table(
                            document, rows, blk.get('merges') or [], blk.get('col_widths'),
                        )
                        n_tables += 1
                elif btype == 'heading':
                    txt = str(blk.get('text') or '').strip()
                    if not txt:
                        continue
                    lvl = max(1, min(3, int(blk.get('level') or 1)))
                    h = document.add_heading(txt, level=lvl)
                    if blk.get('centered'):
                        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    n_paras += 1
                else:
                    txt = str(blk.get('text') or '').strip()
                    if not txt:
                        continue
                    p = document.add_paragraph(txt)
                    if blk.get('centered'):
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    n_paras += 1

        if valid_pages == 0:
            return FileResult(path, 'skipped', '未识别到文字')

        atomic_save(document.save, out)
        mode_tag = 'AI 视觉' if use_vision else '离线 OCR'
        parts = [f'{n_paras} 段文字']
        if n_tables:
            parts.append(f'{n_tables} 个表格')
        if total_pages > 1:
            parts.insert(0, f'{valid_pages}/{total_pages} 页')
        return FileResult(path, 'ok', f'{mode_tag} 转 Word（{"，".join(parts)}）', out)
    except Exception as exc:
        return FileResult(path, 'fail', f'识别转 Word 失败: {exc}')
