# -*- coding: utf-8 -*-
"""Top-level batch print dispatchers for single and combined print jobs."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile

from engine.core import FileResult
from engine.ops import TXT_EXTS, read_text_auto
from engine.print_modules.gdi_win32 import (
    _gdi_print_pdf_streaming,
    _load_image_file,
    _probe_dc_canvas,
    gdi_print_images,
    gdi_print_text,
)
from engine.print_modules.imposition import compose_nup_sheets
from engine.print_modules.options import (
    IMG_PRINT_EXTS,
    OFFICE_EXTS,
    _NoOfficeError,
    _effective_margin_mm,
    _facade_hook,
    _get_file_rotation,
    _pdf_output_path,
    _rotate_pil_cw,
    _source_render_dpi,
    _style_summary,
    is_virtual_pdf_printer,
    list_printers,
    normalize_print_options,
    parse_page_range,
    resolve_orientation_and_grid,
)
from engine.print_modules.rasterizer import _extract_file_page_images, _office_to_pdf


def print_file(path: str, options: dict) -> FileResult:
    """批量打印单文件路由: (path, options) -> FileResult。"""
    get_printers = _facade_hook('list_printers', list_printers)
    is_virt = _facade_hook('is_virtual_pdf_printer', is_virtual_pdf_printer)
    probe_canvas = _facade_hook('_probe_dc_canvas', _probe_dc_canvas)
    print_imgs = _facade_hook('gdi_print_images', gdi_print_images)
    print_txt = _facade_hook('gdi_print_text', gdi_print_text)
    print_pdf_stream = _facade_hook('_gdi_print_pdf_streaming', _gdi_print_pdf_streaming)
    office_to_pdf = _facade_hook('_office_to_pdf', _office_to_pdf)

    printer = (options.get('printer') or '').strip()
    if not printer or printer.startswith('未检测到'):
        return FileResult(path, 'fail', '未选择可用打印机')
    if printer not in get_printers():
        return FileResult(path, 'fail', '打印机不可用或已断开: ' + printer)

    norm = normalize_print_options(options)
    try:
        parse_page_range(norm['page_range'], 10000, norm['page_parity'])
    except ValueError as exc:
        return FileResult(path, 'fail', '页码范围设置错误: ' + str(exc))

    copies = norm['copies']
    ext = os.path.splitext(path)[1].lower()
    doc_name = os.path.basename(path)
    virtual = is_virt(printer)
    output = _pdf_output_path(options, path) if virtual else None

    import win32ui
    try:
        _ = win32ui.CreateDC
    except AttributeError as e:
        return FileResult(path, 'fail', '打印组件不可用(pywin32): ' + str(e))

    file_rot = _get_file_rotation(path, norm)
    needs_nup = (
        norm['pages_per_sheet'] > 1
        or norm['draw_border']
        or norm['print_label']
        or (ext in TXT_EXTS and file_rot != 0)
    )

    try:
        if needs_nup and ext in (IMG_PRINT_EXTS | OFFICE_EXTS | TXT_EXTS | {'.pdf'}):
            _, est_cols, est_rows = resolve_orientation_and_grid(
                norm['pages_per_sheet'], norm['orientation'], (),
            )
            src_dpi = _source_render_dpi(norm, est_cols, est_rows)
            try:
                st, items, msg = _extract_file_page_images(
                    path, norm, printer, virtual, src_dpi=src_dpi,
                )
            except ImportError:
                return FileResult(path, 'fail', 'PDF N 合 1 拼版需要内置 PyMuPDF 组件')
            except _NoOfficeError as exc:
                return FileResult(path, 'fail', str(exc))
            if st != 'ok':
                return FileResult(path, st, msg)

            eff_orient, cols, rows = resolve_orientation_and_grid(
                norm['pages_per_sheet'],
                norm['orientation'],
                [im.size for im, _ in items],
            )
            cw, ch, cdpi = probe_canvas(printer, norm, eff_orient)
            if ext == '.pdf' or ext in OFFICE_EXTS:
                doc_kind = 'pdf'
            elif ext in TXT_EXTS:
                doc_kind = 'text'
            else:
                doc_kind = 'image'
            true_nup = norm['pages_per_sheet'] > 1 or norm['draw_border'] or norm['print_label']
            eff_margin = 0.0 if (doc_kind == 'text' and not true_nup) else _effective_margin_mm(norm, doc_kind, is_nup=True)
            sheets = compose_nup_sheets(
                items, cw, ch, cdpi, cols, rows,
                margin_mm=eff_margin,
                scale_mode=norm['scale_mode'],
                color_mode=norm['color_mode'],
                draw_border=norm['draw_border'],
                print_label=norm['print_label'],
            )
            pages = print_imgs(
                printer, sheets, copies, doc_name, output,
                options=norm, eff_orientation=eff_orient, precomposed=True,
            )
            style_tag = _style_summary(norm, eff_orient)
            detail = f'[{style_tag}] {len(items)} 逻辑页 → {pages} 张纸 ({copies} 份)'
            return FileResult(path, 'ok', detail + f' → {printer}', output or '')

        if ext in IMG_PRINT_EXTS:
            im = _rotate_pil_cw(_load_image_file(path), file_rot)
            sel = parse_page_range(norm['page_range'], 1, norm['page_parity'])
            if not sel:
                return FileResult(path, 'skipped', '按页码范围/奇偶页筛选后无可打印页面')
            eff_orient, _, _ = resolve_orientation_and_grid(1, norm['orientation'], [im.size])
            pages = print_imgs(
                printer, [im], copies, doc_name, output,
                fit=norm['fit_page'], options=norm, eff_orientation=eff_orient, doc_kind='image',
            )
            detail = f'[{_style_summary(norm, eff_orient)}] 已打印 {pages} 页 ({copies} 份)'
        elif ext == '.pdf':
            try:
                pages, eff_orient = print_pdf_stream(
                    printer, path, doc_name, output, norm, doc_kind='pdf', rotation=file_rot,
                )
            except ImportError:
                try:
                    os.startfile(path, 'print')
                    return FileResult(
                        path, 'ok',
                        '已发送到系统关联程序打印(未内置 PDF 渲染组件)')
                except Exception as e:
                    return FileResult(
                        path, 'fail',
                        'PDF 打印失败且无系统关联: ' + str(e))
            if pages == 0:
                return FileResult(path, 'skipped', '按页码范围/奇偶页筛选后无可打印页面')
            detail = f'[{_style_summary(norm, eff_orient)}] 已打印 {pages} 页 ({copies} 份)'
        elif ext in OFFICE_EXTS:
            workdir = tempfile.mkdtemp(prefix='qyprint_')
            try:
                pdf_path = office_to_pdf(path, workdir)
                pages, eff_orient = print_pdf_stream(
                    printer, pdf_path, doc_name, output, norm, doc_kind='office', rotation=file_rot,
                )
                if pages == 0:
                    return FileResult(path, 'skipped', '按页码范围/奇偶页筛选后无可打印页面')
                detail = (
                    f'[{_style_summary(norm, eff_orient)}] '
                    f'Office→PDF 转换成功, 已打印 {pages} 页 ({copies} 份)'
                )
            except _NoOfficeError as e:
                if virtual:
                    return FileResult(
                        path, 'fail', str(e) +
                        '; 虚拟打印机需要内置转换, 无法回退系统关联')
                try:
                    os.startfile(path, 'print')
                    return FileResult(
                        path, 'ok',
                        '未安装 Office/WPS, 已改用系统关联程序打印到系统默认打印机')
                except Exception:
                    return FileResult(path, 'fail', str(e))
            finally:
                shutil.rmtree(workdir, ignore_errors=True)
        elif ext in TXT_EXTS:
            text = read_text_auto(path)
            if not text.strip():
                return FileResult(path, 'skipped', '空文件不打印')
            eff_orient, _, _ = resolve_orientation_and_grid(1, norm['orientation'], ())
            pages = print_txt(
                printer, text, copies, doc_name, output,
                options=norm, eff_orientation=eff_orient,
            )
            if pages == 0:
                return FileResult(path, 'skipped', '按页码范围/奇偶页筛选后无可打印页面')
            detail = f'[{_style_summary(norm, eff_orient)}] 已打印 {pages} 页 ({copies} 份)'
        else:
            return FileResult(
                path, 'skipped',
                f'不支持的打印类型 {ext} (支持图片/文本/PDF/Office)',
            )
        return FileResult(path, 'ok', detail + f' → {printer}', output or '')
    except Exception as e:
        return FileResult(path, 'fail', type(e).__name__ + ': ' + str(e))


def print_files_combined(paths: list[str], options: dict) -> FileResult:
    """将多个文件(图片/PDF/Office/文本)合并成单一打印作业输出，支持 N 合 1 拼版排布。"""
    get_printers = _facade_hook('list_printers', list_printers)
    is_virt = _facade_hook('is_virtual_pdf_printer', is_virtual_pdf_printer)
    probe_canvas = _facade_hook('_probe_dc_canvas', _probe_dc_canvas)
    print_imgs = _facade_hook('gdi_print_images', gdi_print_images)

    clean_paths = [p for p in (paths or ()) if p and os.path.exists(p)]
    lead = clean_paths[0] if clean_paths else (paths[0] if paths else '')
    if not clean_paths:
        return FileResult(lead, 'fail', '没有可打印的有效文件')

    printer = (options.get('printer') or '').strip()
    if not printer or printer.startswith('未检测到'):
        return FileResult(lead, 'fail', '未选择可用打印机')
    if printer not in get_printers():
        return FileResult(lead, 'fail', '打印机不可用或已断开: ' + printer)

    norm = normalize_print_options(options)
    try:
        parse_page_range(norm['page_range'], 10000, norm['page_parity'])
    except ValueError as exc:
        return FileResult(lead, 'fail', '页码范围设置错误: ' + str(exc))

    virtual = is_virt(printer)
    _, est_cols, est_rows = resolve_orientation_and_grid(
        norm['pages_per_sheet'], norm['orientation'], (),
    )
    src_dpi = _source_render_dpi(norm, est_cols, est_rows)
    all_items: list[tuple] = []
    ok_files = 0
    skipped: list[str] = []
    failed: list[str] = []

    def _collect_all():
        nonlocal ok_files
        for fp in clean_paths:
            try:
                st, items, msg = _extract_file_page_images(
                    fp, norm, printer, virtual, src_dpi=src_dpi,
                )
            except Exception as exc:
                failed.append(f'{os.path.basename(fp)}: {exc}')
                continue
            if st == 'ok':
                all_items.extend(items)
                ok_files += 1
            elif st == 'skipped':
                skipped.append(f'{os.path.basename(fp)} ({msg})')
            else:
                failed.append(f'{os.path.basename(fp)}: {msg}')

    office_cnt = sum(1 for fp in clean_paths if os.path.splitext(fp)[1].lower() in OFFICE_EXTS)
    if sys.platform == 'win32' and office_cnt >= 2:
        from engine.convert_ops import ComOfficeSession, active_com_session
        if active_com_session() is None:
            with ComOfficeSession():
                _collect_all()
        else:
            _collect_all()
    else:
        _collect_all()

    if not all_items:
        if failed:
            return FileResult(lead, 'fail', '合并打印失败: ' + '; '.join(failed[:3]))
        return FileResult(lead, 'skipped', '没有可合并打印的内容: ' + '; '.join(skipped[:3]))

    eff_orient, cols, rows = resolve_orientation_and_grid(
        norm['pages_per_sheet'],
        norm['orientation'],
        [im.size for im, _ in all_items],
    )
    cw, ch, cdpi = probe_canvas(printer, norm, eff_orient)
    eff_margin = _effective_margin_mm(norm, 'image', is_nup=True)
    sheets = compose_nup_sheets(
        all_items, cw, ch, cdpi, cols, rows,
        margin_mm=eff_margin,
        scale_mode=norm['scale_mode'],
        color_mode=norm['color_mode'],
        draw_border=norm['draw_border'],
        print_label=norm['print_label'],
    )
    doc_name = f'合并打印_{ok_files}个文件'
    output = _pdf_output_path(options, doc_name + '.pdf') if virtual else None
    try:
        pages = print_imgs(
            printer, sheets, norm['copies'], doc_name, output,
            options=norm, eff_orientation=eff_orient, precomposed=True,
        )
    except Exception as exc:
        return FileResult(lead, 'fail', type(exc).__name__ + ': ' + str(exc))

    style_tag = _style_summary(norm, eff_orient)
    notes = []
    if skipped:
        notes.append(f'跳过 {len(skipped)} 项')
    if failed:
        notes.append(f'失败 {len(failed)} 项')
    extra = (' · ' + ', '.join(notes)) if notes else ''
    detail = (
        f'[{style_tag}] 已合并 {ok_files} 个文件 ({len(all_items)} 页) → '
        f'共 {pages} 张纸 ({norm["copies"]} 份){extra} → {printer}'
    )
    return FileResult(lead, 'ok', detail, output or '')
