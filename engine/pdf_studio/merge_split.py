# -*- coding: utf-8 -*-
"""PDF merge-with-TOC, duplex interleave merge, and flexible split operations."""
from __future__ import annotations

import os
from typing import List, Tuple

from engine.core import FileResult
from engine.pdf_studio.common import _facade_hook, _open_fitz, _safe_name, parse_split_ranges
from engine.safety import atomic_save, unique_output_path


def pdf_merge_with_bookmarks(
    paths: List[str],
    out_path: str,
    add_bookmarks: bool = True,
    password: str = '',
) -> FileResult:
    """按顺序合并多个 PDF，并自动为每个源文件生成一级书签目录（保留原嵌套目录）。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    clean_paths = [p for p in (paths or ()) if p and os.path.isfile(p)]
    if not clean_paths:
        return FileResult('', 'fail', '未选择有效的 PDF 文件')

    target = os.path.abspath(out_path)
    out_doc = pymupdf.open()
    toc: List[list] = []
    total_pages = 0
    ok_sources = 0

    try:
        for fp in clean_paths:
            src = open_fitz(fp, password)
            try:
                n_src = len(src)
                if n_src == 0:
                    continue
                start_1b = total_pages + 1
                stem = os.path.splitext(os.path.basename(fp))[0] or '文档'
                if add_bookmarks:
                    toc.append([1, stem, start_1b])
                try:
                    for item in src.get_toc() or ():
                        lvl = int(item[0]) if len(item) >= 1 else 1
                        title = str(item[1] if len(item) >= 2 else '')
                        pg = int(item[2]) if len(item) >= 3 else 1
                        if 1 <= pg <= n_src and title.strip():
                            nested_lvl = min(6, lvl + (1 if add_bookmarks else 0))
                            toc.append([nested_lvl, title, total_pages + pg])
                except Exception:
                    pass
                out_doc.insert_pdf(src)
                total_pages += n_src
                ok_sources += 1
            finally:
                src.close()

        if total_pages == 0:
            return FileResult(clean_paths[0], 'skipped', '所选 PDF 均无页面')

        if toc:
            try:
                out_doc.set_toc(toc)
            except Exception:
                pass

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
        return FileResult(clean_paths[0], 'fail', f'PDF 合并失败: {exc}')

    bm_cnt = len(toc)
    detail = f'已合并 {ok_sources} 个 PDF（共 {total_pages} 页，生成 {bm_cnt} 条书签目录）'
    return FileResult(clean_paths[0], 'ok', detail, target)


def pdf_merge_toc_op(path: str, options: dict) -> FileResult:
    """批量工作台单任务包装：合并已选多个 PDF 并生成书签目录。"""
    files = [
        p for p in (options.get('batch_files') or [path])
        if p and os.path.splitext(p)[1].lower() == '.pdf' and os.path.isfile(p)
    ]
    if not files:
        return FileResult(path, 'skipped', '没有可合并的 PDF 文件')
    out_dir = (options.get('out_dir') or '').strip() or os.path.dirname(os.path.abspath(files[0]))
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(files[0]))[0]
    default_name = f'{stem}_合并含目录.pdf' if len(files) == 1 else f'合并文档_{len(files)}份_含目录.pdf'
    out = unique_output_path(os.path.join(out_dir, default_name))
    return pdf_merge_with_bookmarks(
        files, out, add_bookmarks=True, password=options.get('password') or '',
    )


def pdf_interleave_merge(
    odd_path: str,
    even_path: str,
    out_path: str,
    reverse_even: bool = True,
    password: str = '',
) -> FileResult:
    """双面扫描奇偶页交叉合并：正面（奇数页）+ 反面（偶数页，默认倒序还原）。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    if not os.path.isfile(odd_path) or not os.path.isfile(even_path):
        return FileResult(odd_path, 'fail', '双面交叉合并需要两个有效的 PDF 文件')

    target = os.path.abspath(out_path)
    out_doc = pymupdf.open()
    try:
        d_odd = open_fitz(odd_path, password)
        d_even = open_fitz(even_path, password)
        try:
            n_odd = len(d_odd)
            n_even = len(d_even)
            if n_odd == 0 and n_even == 0:
                return FileResult(odd_path, 'skipped', '两个 PDF 均无页面')
            even_order = list(range(n_even - 1, -1, -1)) if reverse_even else list(range(n_even))
            pairs = max(n_odd, n_even)
            for idx in range(pairs):
                if idx < n_odd:
                    out_doc.insert_pdf(d_odd, from_page=idx, to_page=idx)
                if idx < len(even_order):
                    e_pg = even_order[idx]
                    out_doc.insert_pdf(d_even, from_page=e_pg, to_page=e_pg)
        finally:
            d_odd.close()
            d_even.close()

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
        return FileResult(odd_path, 'fail', f'奇偶交叉合并失败: {exc}')

    order_txt = '反面倒序' if reverse_even else '反面正序'
    return FileResult(odd_path, 'ok', f'双面交叉合并完成（{order_txt}，共 {total} 页）', target)


def pdf_interleave_op(path: str, options: dict) -> FileResult:
    """功能页入口包装：交叉合并第 1 个（正面奇数页）与第 2 个（反面偶数页）PDF。"""
    files = [
        p for p in (options.get('batch_files') or [path])
        if p and os.path.splitext(p)[1].lower() == '.pdf' and os.path.isfile(p)
    ]
    if len(files) < 2:
        return FileResult(
            path, 'skipped',
            '双面交叉合并需要同时选中 2 个 PDF（第 1 个为正面奇数页，第 2 个为反面偶数页）',
        )
    out_dir = (options.get('out_dir') or '').strip() or os.path.dirname(os.path.abspath(files[0]))
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(files[0]))[0]
    out = unique_output_path(os.path.join(out_dir, f'{stem}_双面合并.pdf'))
    return pdf_interleave_merge(
        files[0], files[1], out,
        reverse_even=bool(options.get('reverse_even', True)),
        password=options.get('password') or '',
    )


def pdf_split_by_ranges(path: str, options: dict) -> FileResult:
    """按分号/换行分隔的自定义页码段一次性拆分为多个 PDF（如 1-3; 4-7; 8-）。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    spec = str(options.get('split_ranges') or '').strip()
    if not spec:
        return FileResult(path, 'skipped', '请填写自定义拆分页码段，如 1-2; 3-')

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    outputs: List[str] = []
    try:
        total = len(doc)
        groups = parse_split_ranges(spec, total)
        out_dir = (options.get('out_dir') or '').strip() or os.path.dirname(os.path.abspath(path))
        os.makedirs(out_dir, exist_ok=True)
        stem = os.path.splitext(os.path.basename(path))[0]

        for idx, page_indices in enumerate(groups, 1):
            part_doc = pymupdf.open()
            try:
                for p_idx in page_indices:
                    part_doc.insert_pdf(doc, from_page=p_idx, to_page=p_idx)
                target = unique_output_path(os.path.join(out_dir, f'{stem}_段{idx:02d}.pdf'))
                atomic_save(
                    lambda tmp, _d=part_doc: _d.save(tmp, garbage=3, deflate=True),
                    target,
                    close_handles=(part_doc,),
                )
                outputs.append(target)
            finally:
                try:
                    part_doc.close()
                except Exception:
                    pass
    except ValueError as exc:
        return FileResult(path, 'fail', str(exc))
    except Exception as exc:
        return FileResult(path, 'fail', f'按页码段拆分失败: {exc}')
    finally:
        try:
            doc.close()
        except Exception:
            pass

    return FileResult(path, 'ok', f'按页码段拆分为 {len(outputs)} 份', outputs[-1], outputs=outputs)


def pdf_split_by_bookmarks(path: str, options: dict) -> FileResult:
    """按顶层书签章节自动拆分为多个 PDF 文件，并以章节标题命名。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    outputs: List[str] = []
    try:
        total = len(doc)
        toc = doc.get_toc() or []
        if not toc:
            return FileResult(path, 'skipped', '该 PDF 不包含书签目录，无法按章节拆分')

        min_lvl = min(int(item[0]) for item in toc)
        chapters: List[Tuple[int, str]] = []
        seen_starts: set[int] = set()
        for item in toc:
            lvl = int(item[0])
            if lvl != min_lvl:
                continue
            pg_1b = int(item[2]) if len(item) >= 3 else 1
            pg_0b = max(0, min(total - 1, pg_1b - 1))
            if pg_0b in seen_starts:
                continue
            seen_starts.add(pg_0b)
            chapters.append((pg_0b, _safe_name(item[1] if len(item) >= 2 else '', f'章节{len(chapters) + 1}')))

        chapters.sort(key=lambda x: x[0])
        if not chapters:
            return FileResult(path, 'skipped', '未提取到有效顶层书签')
        if chapters[0][0] > 0:
            chapters.insert(0, (0, '封面与前言'))

        out_dir = (options.get('out_dir') or '').strip() or os.path.dirname(os.path.abspath(path))
        os.makedirs(out_dir, exist_ok=True)
        stem = os.path.splitext(os.path.basename(path))[0]
        cancel_fn = options.get('_cancel')

        for idx, (start_pg, ch_title) in enumerate(chapters, 1):
            if cancel_fn and cancel_fn():
                return FileResult(path, 'skipped', '已取消按书签拆分')
            end_pg = (chapters[idx][0] - 1) if idx < len(chapters) else (total - 1)
            if end_pg < start_pg:
                continue
            part_doc = pymupdf.open()
            try:
                part_doc.insert_pdf(doc, from_page=start_pg, to_page=end_pg)
                target = unique_output_path(os.path.join(out_dir, f'{stem}_{idx:02d}_{ch_title}.pdf'))
                atomic_save(
                    lambda tmp, _d=part_doc: _d.save(tmp, garbage=3, deflate=True),
                    target,
                    close_handles=(part_doc,),
                )
                outputs.append(target)
            finally:
                try:
                    part_doc.close()
                except Exception:
                    pass
    except Exception as exc:
        return FileResult(path, 'fail', f'按书签拆分失败: {exc}')
    finally:
        try:
            doc.close()
        except Exception:
            pass

    if not outputs:
        return FileResult(path, 'skipped', '没有可拆分的书签页区间')
    return FileResult(path, 'ok', f'按书签目录拆分为 {len(outputs)} 份', outputs[0], outputs=outputs)


def pdf_split_by_size_mb(path: str, options: dict) -> FileResult:
    """按目标体积上限（MB）自动将大 PDF 切分为多个分卷，适应上传限额。"""
    import pymupdf

    open_fitz = _facade_hook('_open_fitz', _open_fitz)
    try:
        max_mb = max(0.05, float(options.get('max_mb', 10.0) or 10.0))
    except (TypeError, ValueError):
        return FileResult(path, 'fail', '目标大小必须为有效数字(MB)')
    limit_bytes = int(max_mb * 1024 * 1024)

    try:
        doc = open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    outputs: List[str] = []
    try:
        total = len(doc)
        if total == 0:
            return FileResult(path, 'skipped', 'PDF 无页面')

        out_dir = (options.get('out_dir') or '').strip() or os.path.dirname(os.path.abspath(path))
        os.makedirs(out_dir, exist_ok=True)
        stem = os.path.splitext(os.path.basename(path))[0]

        def _flush_chunk(chunk_pages: List[int], vol_idx: int) -> str:
            part_doc = pymupdf.open()
            try:
                for p_idx in chunk_pages:
                    part_doc.insert_pdf(doc, from_page=p_idx, to_page=p_idx)
                target = unique_output_path(os.path.join(out_dir, f'{stem}_卷{vol_idx:02d}.pdf'))
                atomic_save(
                    lambda tmp, _d=part_doc: _d.save(tmp, garbage=3, deflate=True),
                    target,
                    close_handles=(part_doc,),
                )
                return target
            finally:
                try:
                    part_doc.close()
                except Exception:
                    pass

        def _probe_range_bytes(start_idx: int, end_idx: int) -> int:
            pd = pymupdf.open()
            try:
                pd.insert_pdf(doc, from_page=start_idx, to_page=end_idx)
                return len(pd.tobytes(garbage=3, deflate=True))
            finally:
                try:
                    pd.close()
                except Exception:
                    pass

        cancel_fn = options.get('_cancel')
        vol = 1
        pos = 0
        while pos < total:
            if cancel_fn and cancel_fn():
                return FileResult(path, 'skipped', '已取消按体积拆分')
            if _probe_range_bytes(pos, total - 1) <= limit_bytes:
                outputs.append(_flush_chunk(list(range(pos, total)), vol))
                break
            hi = pos
            step = 1
            while hi + step < total and _probe_range_bytes(pos, hi + step) <= limit_bytes:
                hi += step
                step *= 2
            lo = hi
            right = min(total - 1, hi + step)
            while lo < right:
                mid = (lo + right + 1) // 2
                if _probe_range_bytes(pos, mid) <= limit_bytes:
                    lo = mid
                else:
                    right = mid - 1
            outputs.append(_flush_chunk(list(range(pos, lo + 1)), vol))
            vol += 1
            pos = lo + 1
    except Exception as exc:
        return FileResult(path, 'fail', f'按体积拆分失败: {exc}')
    finally:
        try:
            doc.close()
        except Exception:
            pass

    return FileResult(
        path, 'ok', f'已按 {max_mb:g} MB 上限拆分为 {len(outputs)} 卷', outputs[0], outputs=outputs,
    )
