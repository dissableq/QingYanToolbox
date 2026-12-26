# -*- coding: utf-8 -*-
"""Offline print preview rendering and imposed PDF export."""
from __future__ import annotations

import io
import os
import sys

from engine.core import FileResult
from engine.ops import TXT_EXTS
from engine.print_modules.imposition import compose_nup_sheets
from engine.print_modules.options import (
    OFFICE_EXTS,
    _chunk_sources,
    _effective_margin_mm,
    _get_file_rotation,
    _virtual_paper_canvas,
    normalize_print_options,
    parse_page_range,
    resolve_orientation_and_grid,
)
from engine.print_modules.rasterizer import _extract_file_preview_pages


def render_print_preview(
    paths: list[str],
    options: dict | None = None,
    preview_dpi: int = 130,
    max_sheets: int = 12,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
    cancel_check=None,
) -> dict:
    """所见即所得打印内容预览引擎（离线复用实际拼版规则，不依赖物理打印机）。"""
    clean_paths = [p for p in (paths or ()) if p and os.path.exists(p)]
    norm = normalize_print_options(options)
    parse_page_range(norm['page_range'], 10000, norm['page_parity'])

    dpi = max(72, int(preview_dpi or 130))
    pps = norm['pages_per_sheet']
    limit_sheets = max(0, int(max_sheets or 0))
    if not clean_paths:
        eff_orient, cols, rows = resolve_orientation_and_grid(pps, norm['orientation'], ())
        return {
            'cancelled': False,
            'sheets': [],
            'sheet_meta': [],
            'total_sheets': 0,
            'truncated': False,
            'total_logical_pages': 0,
            'file_summaries': [],
            'warnings': ['没有找到可预览的有效文件'],
            'effective_orientation': eff_orient,
            'cols': cols,
            'rows': rows,
        }

    _, est_cols, est_rows = resolve_orientation_and_grid(pps, norm['orientation'], ())
    src_dpi = max(110, min(260, round(dpi * (1.45 if pps > 1 else 1.15))))
    est_orient, _, _ = resolve_orientation_and_grid(pps, norm['orientation'], ())
    tcw, tch, _ = _virtual_paper_canvas(norm, est_orient, dpi)

    sheets: list = []
    sheet_meta: list[dict] = []
    file_summaries: list[dict] = []
    warnings: list[str] = []
    total_sheets = 0
    total_logical_pages = 0
    summary_orient, summary_cols, summary_rows = est_orient, est_cols, est_rows
    cancelled = False

    def _run_preview():
        nonlocal total_sheets, total_logical_pages, summary_orient, summary_cols, summary_rows, cancelled

        if norm['combine_mode'] == 'across_files':
            all_items: list[tuple] = []
            sample_sizes: list[tuple[int, int]] = []
            budget = (limit_sheets * pps) if limit_sheets > 0 else None

            for fp in clean_paths:
                if cancel_check and cancel_check():
                    cancelled = True
                    return
                base = os.path.basename(fp)
                rot = _get_file_rotation(fp, norm)
                try:
                    st, items, f_pages, f_samples, msg = _extract_file_preview_pages(
                        fp, norm, src_dpi,
                        max_items=budget,
                        text_canvas=(tcw, tch, dpi),
                        office_pdf_cache=office_pdf_cache,
                        office_cache_dir=office_cache_dir,
                    )
                except Exception as exc:
                    warnings.append(f'{base}: {exc}')
                    file_summaries.append({
                        'path': fp, 'name': base, 'status': 'fail',
                        'pages': 0, 'rotation': rot, 'reason': str(exc),
                    })
                    continue

                file_summaries.append({
                    'path': fp, 'name': base, 'status': st,
                    'pages': f_pages, 'rotation': rot, 'reason': msg,
                })
                if st == 'ok':
                    all_items.extend(items)
                    sample_sizes.extend(f_samples)
                    total_logical_pages += f_pages
                    if budget is not None:
                        budget = max(0, budget - len(items))
                else:
                    warnings.append(f'{base}: {msg}')

            if cancelled or not all_items:
                eff_o, c, r = resolve_orientation_and_grid(pps, norm['orientation'], sample_sizes)
                summary_orient, summary_cols, summary_rows = eff_o, c, r
                return

            eff_orient, cols, rows = resolve_orientation_and_grid(pps, norm['orientation'], sample_sizes)
            summary_orient, summary_cols, summary_rows = eff_orient, cols, rows
            per_sheet = cols * rows
            total_sheets = (total_logical_pages + per_sheet - 1) // per_sheet if total_logical_pages else 0
            cw, ch, paper_mm = _virtual_paper_canvas(norm, eff_orient, dpi)
            eff_margin = _effective_margin_mm(norm, 'image', is_nup=True)
            rendered = compose_nup_sheets(
                all_items, cw, ch, dpi, cols, rows,
                margin_mm=eff_margin,
                scale_mode=norm['scale_mode'],
                color_mode=norm['color_mode'],
                draw_border=norm['draw_border'],
                print_label=norm['print_label'],
            )
            if limit_sheets > 0:
                rendered = rendered[:limit_sheets]
            for s_idx, sheet_im in enumerate(rendered):
                chunk = all_items[s_idx * per_sheet : (s_idx + 1) * per_sheet]
                sources = _chunk_sources(chunk)
                sheets.append(sheet_im)
                sheet_meta.append({
                    'index': len(sheets),
                    'title': '多文件合并排布',
                    'orientation': eff_orient,
                    'cols': cols,
                    'rows': rows,
                    'paper_mm': paper_mm,
                    'cell_count': len(chunk),
                    'sources': sources,
                })
            return

        remaining = limit_sheets if limit_sheets > 0 else None
        first_file_layout_captured = False
        for fp in clean_paths:
            if cancel_check and cancel_check():
                cancelled = True
                return
            base = os.path.basename(fp)
            ext = os.path.splitext(fp)[1].lower()
            rot = _get_file_rotation(fp, norm)
            doc_kind = 'pdf' if (ext == '.pdf' or ext in OFFICE_EXTS) else ('text' if ext in TXT_EXTS else 'image')
            item_limit = None if remaining is None else (0 if remaining <= 0 else remaining * pps)
            try:
                st, items, f_pages, f_samples, msg = _extract_file_preview_pages(
                    fp, norm, src_dpi,
                    max_items=item_limit,
                    text_canvas=None,
                    office_pdf_cache=office_pdf_cache,
                    office_cache_dir=office_cache_dir,
                )
            except Exception as exc:
                warnings.append(f'{base}: {exc}')
                file_summaries.append({
                    'path': fp, 'name': base, 'status': 'fail',
                    'pages': 0, 'rotation': rot, 'reason': str(exc),
                })
                continue

            file_summaries.append({
                'path': fp, 'name': base, 'status': st,
                'pages': f_pages, 'rotation': rot, 'reason': msg,
            })
            if st != 'ok':
                warnings.append(f'{base}: {msg}')
                continue

            eff_orient, cols, rows = resolve_orientation_and_grid(pps, norm['orientation'], f_samples)
            if not first_file_layout_captured:
                summary_orient, summary_cols, summary_rows = eff_orient, cols, rows
                first_file_layout_captured = True
            per_sheet = cols * rows
            total_logical_pages += f_pages
            total_sheets += (f_pages + per_sheet - 1) // per_sheet if f_pages else 0

            if items and (remaining is None or remaining > 0):
                cw, ch, paper_mm = _virtual_paper_canvas(norm, eff_orient, dpi)
                true_nup = pps > 1 or norm['draw_border'] or norm['print_label']
                eff_margin = (
                    0.0 if (doc_kind == 'text' and not true_nup)
                    else _effective_margin_mm(norm, doc_kind, is_nup=true_nup)
                )
                f_sheets = compose_nup_sheets(
                    items, cw, ch, dpi, cols, rows,
                    margin_mm=eff_margin,
                    scale_mode=norm['scale_mode'],
                    color_mode=norm['color_mode'],
                    draw_border=norm['draw_border'],
                    print_label=norm['print_label'],
                )
                if remaining is not None:
                    f_sheets = f_sheets[:remaining]
                    remaining = max(0, remaining - len(f_sheets))
                for s_idx, sheet_im in enumerate(f_sheets):
                    chunk = items[s_idx * per_sheet : (s_idx + 1) * per_sheet]
                    sheets.append(sheet_im)
                    sheet_meta.append({
                        'index': len(sheets),
                        'title': base,
                        'orientation': eff_orient,
                        'cols': cols,
                        'rows': rows,
                        'paper_mm': paper_mm,
                        'cell_count': len(chunk),
                        'sources': [base],
                    })

    def _uncached_office(p: str) -> bool:
        if os.path.splitext(p)[1].lower() not in OFFICE_EXTS:
            return False
        if not isinstance(office_pdf_cache, dict):
            return True
        k = os.path.normcase(os.path.abspath(p))
        return not os.path.isfile(office_pdf_cache.get(k, '') or '')

    uncached_office = sum(1 for fp in clean_paths if _uncached_office(fp))
    if sys.platform == 'win32' and uncached_office >= 2:
        from engine.convert_ops import ComOfficeSession, active_com_session
        if active_com_session() is None:
            with ComOfficeSession():
                _run_preview()
        else:
            _run_preview()
    else:
        _run_preview()

    if cancelled:
        return {
            'cancelled': True,
            'sheets': [],
            'sheet_meta': [],
            'total_sheets': 0,
            'truncated': False,
            'total_logical_pages': 0,
            'file_summaries': file_summaries,
            'warnings': warnings,
            'effective_orientation': summary_orient,
            'cols': summary_cols,
            'rows': summary_rows,
        }

    return {
        'cancelled': False,
        'sheets': sheets,
        'sheet_meta': sheet_meta,
        'total_sheets': total_sheets,
        'truncated': total_sheets > len(sheets),
        'total_logical_pages': total_logical_pages,
        'file_summaries': file_summaries,
        'warnings': warnings,
        'effective_orientation': summary_orient,
        'cols': summary_cols,
        'rows': summary_rows,
    }


def export_print_sheets_to_pdf(
    paths: list[str],
    options: dict | None,
    out_pdf_path: str,
    export_dpi: int | None = None,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
    cancel_check=None,
) -> FileResult:
    """将当前打印排版/拼版/旋转后的完整纸张效果直接导出为单个 PDF 文件。"""
    target = os.path.abspath(out_pdf_path)
    norm = normalize_print_options(options)
    dpi = max(120, int(export_dpi or min(norm.get('print_dpi', 300) or 300, 300)))

    try:
        import pymupdf
    except ImportError:
        return FileResult(target, 'fail', '导出拼版 PDF 需要内置 PyMuPDF 组件')

    try:
        res = render_print_preview(
            paths,
            options=norm,
            preview_dpi=dpi,
            max_sheets=0,
            office_pdf_cache=office_pdf_cache,
            office_cache_dir=office_cache_dir,
            cancel_check=cancel_check,
        )
    except Exception as exc:
        return FileResult(target, 'fail', type(exc).__name__ + ': ' + str(exc))

    if res.get('cancelled'):
        return FileResult(target, 'skipped', '已取消导出拼版 PDF')

    sheets = res.get('sheets') or []
    metas = res.get('sheet_meta') or []
    if not sheets:
        msg = '; '.join((res.get('warnings') or ['无可导出的打印页面'])[:3])
        return FileResult(target, 'skipped', msg)

    from engine.safety import atomic_save

    out_doc = pymupdf.open()
    try:
        for sheet_im, meta in zip(sheets, metas):
            if cancel_check and cancel_check():
                out_doc.close()
                return FileResult(target, 'skipped', '已取消导出拼版 PDF')
            pw_mm, ph_mm = meta.get('paper_mm', (210.0, 297.0))
            w_pt = max(72.0, float(pw_mm) * 72.0 / 25.4)
            h_pt = max(72.0, float(ph_mm) * 72.0 / 25.4)
            page = out_doc.new_page(width=w_pt, height=h_pt)
            buf = io.BytesIO()
            rgb = sheet_im if sheet_im.mode == 'RGB' else sheet_im.convert('RGB')
            rgb.save(buf, format='PNG', optimize=False)
            page.insert_image(page.rect, stream=buf.getvalue())

        atomic_save(lambda tmp: out_doc.save(tmp, garbage=3, deflate=True), target, close_handles=(out_doc,))
    except Exception as exc:
        try:
            out_doc.close()
        except Exception:
            pass
        return FileResult(target, 'fail', type(exc).__name__ + ': ' + str(exc))

    return FileResult(
        target, 'ok',
        f'已导出 {len(sheets)} 张排布页至 PDF ({dpi} DPI)',
        target,
    )
