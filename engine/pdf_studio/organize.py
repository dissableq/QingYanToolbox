# -*- coding: utf-8 -*-
"""PDF thumbnail rendering, visual page-spec rebuild/split, and page insertion."""
from __future__ import annotations

import os
from typing import Any, Dict, List

from engine.core import FileResult
from engine.ops_modules.common import _out
from engine.pdf_studio.common import _facade_hook, _open_fitz
from engine.safety import atomic_save, unique_output_path


def pdf_render_page_thumbnails(
    pdf_path: str,
    thumb_height: int = 190,
    password: str = '',
    cancel=None,
) -> List[Dict[str, Any]]:
    """渲染 PDF 全部页面为轻量 RGB 缩略图供可视化整理工作台显示。"""
    import pymupdf
    from PIL import Image

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    doc = open_fitz(pdf_path, password)
    items: List[Dict[str, Any]] = []
    try:
        for i, page in enumerate(doc):
            if cancel and cancel():
                break
            h_pt = max(1.0, float(page.rect.height))
            scale = min(1.8, max(0.15, float(thumb_height) / h_pt))
            pix = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
            im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
            items.append({
                'kind': 'page',
                'source': os.path.abspath(pdf_path),
                'page_index': i,
                'rotation': 0,
                'width_pt': float(page.rect.width),
                'height_pt': float(page.rect.height),
                'thumb': im,
            })
    finally:
        doc.close()
    return items


def pdf_build_from_page_specs(
    page_specs: List[Dict[str, Any]],
    out_path: str,
    password: str = '',
) -> FileResult:
    """按可视化页面的顺序、旋转角度、复制项与空白页规格无损导出新 PDF。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    if not page_specs:
        return FileResult('', 'skipped', '没有可导出的页面')

    target = os.path.abspath(out_path)
    out_doc = pymupdf.open()
    opened: Dict[str, Any] = {}
    lead_src = ''

    try:
        for spec in page_specs:
            kind = spec.get('kind', 'page')
            if kind == 'blank':
                pw = max(72.0, float(spec.get('width_pt') or 595.28))
                ph = max(72.0, float(spec.get('height_pt') or 841.89))
                rot = int(spec.get('rotation') or 0) % 360
                if rot % 180 == 90:
                    pw, ph = ph, pw
                out_doc.new_page(width=pw, height=ph)
                continue

            src_path = os.path.abspath(str(spec.get('source') or ''))
            if not src_path or not os.path.isfile(src_path):
                continue
            lead_src = lead_src or src_path
            key = os.path.normcase(src_path)
            if key not in opened:
                opened[key] = open_fitz(src_path, password)
            src_doc = opened[key]
            p_idx = int(spec.get('page_index') or 0)
            if not (0 <= p_idx < len(src_doc)):
                continue
            out_doc.insert_pdf(src_doc, from_page=p_idx, to_page=p_idx)
            rot = int(spec.get('rotation') or 0) % 360
            if rot:
                npg = out_doc[-1]
                npg.set_rotation((npg.rotation + rot) % 360)

        if len(out_doc) == 0:
            return FileResult(lead_src, 'skipped', '没有有效页面可写入')

        total = len(out_doc)
        atomic_save(
            lambda tmp: out_doc.save(tmp, garbage=3, deflate=True),
            target,
            close_handles=(out_doc,),
        )
    except Exception as exc:
        try:
            out_doc.close()
        except Exception:
            pass
        return FileResult(lead_src, 'fail', f'生成整理后 PDF 失败: {exc}')
    finally:
        for d in opened.values():
            try:
                d.close()
            except Exception:
                pass

    return FileResult(lead_src, 'ok', f'已导出整理后 PDF（共 {total} 页）', target)


def pdf_split_from_page_specs(
    page_specs: List[Dict[str, Any]],
    split_after_indices: List[int],
    out_dir: str,
    stem: str = '整理拆分',
    password: str = '',
) -> FileResult:
    """按可视化工作台中标记的拆分断点把页面列表切片导出为多份 PDF。"""
    if not page_specs:
        return FileResult('', 'skipped', '没有可拆分的页面')

    os.makedirs(out_dir, exist_ok=True)
    cuts = sorted({int(i) for i in (split_after_indices or ()) if 0 <= int(i) < len(page_specs) - 1})
    groups: List[List[Dict[str, Any]]] = []
    start = 0
    for cut in cuts:
        groups.append(page_specs[start : cut + 1])
        start = cut + 1
    if start < len(page_specs):
        groups.append(page_specs[start:])

    outputs: List[str] = []
    for idx, grp in enumerate(groups, 1):
        target = unique_output_path(os.path.join(out_dir, f'{stem}_part{idx:02d}.pdf'))
        res = pdf_build_from_page_specs(grp, target, password=password)
        if res.status != 'ok':
            return res
        outputs.append(res.output)

    return FileResult('', 'ok', f'已按拆分点生成 {len(outputs)} 份 PDF', outputs[0], outputs=outputs)


def pdf_insert_pdf_at_page(path: str, options: dict) -> FileResult:
    """在目标 PDF 指定页之前或之后插入并合并另一份 PDF 的全部页面。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    insert_pdf_path = str(options.get('insert_pdf_path') or '').strip()
    if not insert_pdf_path:
        return FileResult(path, 'skipped', '未选择要插入的 PDF 文件')
    if not os.path.isfile(insert_pdf_path) or os.path.splitext(insert_pdf_path)[1].lower() != '.pdf':
        return FileResult(path, 'fail', '待插入的 PDF 文件不存在或格式不支持')

    try:
        insert_at = max(1, int(options.get('insert_at') or 1))
    except (TypeError, ValueError):
        insert_at = 1
    pos_label = str(options.get('insert_position') or '指定页之前')
    before = ('后' not in pos_label)
    password = str(options.get('password') or '')

    try:
        doc = open_fitz(path, password)
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    ins_doc = None
    try:
        same_file = (
            os.path.normcase(os.path.abspath(insert_pdf_path))
            == os.path.normcase(os.path.abspath(path))
        )
        if same_file:
            with open(insert_pdf_path, 'rb') as fh:
                raw_bytes = fh.read()
            ins_doc = pymupdf.open(stream=raw_bytes, filetype='pdf')
            if ins_doc.is_encrypted:
                ok = ins_doc.authenticate(password)
                if not ok or ins_doc.is_encrypted:
                    raise RuntimeError('待插入的 PDF 已加密且口令不对')
        else:
            ins_doc = open_fitz(insert_pdf_path, password)

        ins_n = len(ins_doc)
        if ins_n <= 0:
            doc.close()
            ins_doc.close()
            return FileResult(path, 'fail', '待插入的 PDF 没有有效页面')

        orig_n = len(doc)
        if before:
            pos_idx = max(0, min(orig_n, insert_at - 1))
        else:
            pos_idx = max(0, min(orig_n, insert_at))
        start_at = -1 if pos_idx >= orig_n else pos_idx

        doc.insert_pdf(ins_doc, start_at=start_at)
        out, undo = _out(path, options, '_ins')
        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc, ins_doc),
        )
    except Exception as exc:
        for h in (ins_doc, doc):
            if h is not None:
                try:
                    h.close()
                except Exception:
                    pass
        return FileResult(path, 'fail', f'插入合并 PDF 失败: {exc}')

    ref_page = min(insert_at, max(1, orig_n))
    pos_txt = '之前' if before else '之后'
    return FileResult(
        path, 'ok',
        f'已在第 {ref_page} 页{pos_txt}插入 {ins_n} 页（共 {orig_n + ins_n} 页）',
        out, undo=undo,
    )
