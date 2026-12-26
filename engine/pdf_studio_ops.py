# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 高级工作台与专业批处理引擎（PyMuPDF）。

涵盖：
- 合并增强（自动生成可点击书签目录）、双面扫描奇偶交叉合并
- 灵活拆分（自定义页码段、书签目录章节、目标体积 MB）
- 可视化页面整理底层（缩略图生成、多文件自由重组/旋转/插空白页/按拆分点切片）
- 大图/扫描件强力压缩瘦身、动态页码（支持跳过封面）、单页透明盖章/签名
- 敏感信息永久涂黑脱敏（真 Redaction）、防复制扁平化 PDF、批注清理与表单固化
"""
from __future__ import annotations

import io
import os
import re
from typing import Any, Dict, List, Optional, Tuple

from engine.core import FileResult
from engine.ops_modules.common import _out
from engine.safety import atomic_save, unique_output_path


def _open_fitz(path: str, password: str = ''):
    import pymupdf

    doc = pymupdf.open(path)
    if doc.is_encrypted:
        try:
            ok = doc.authenticate(password or '')
        except Exception as exc:
            doc.close()
            raise RuntimeError('PDF 解密失败: ' + str(exc)) from exc
        if not ok or doc.is_encrypted:
            doc.close()
            raise RuntimeError('PDF 已加密且口令不对')
    return doc


def _find_cjk_fontfile() -> Optional[str]:
    win = os.environ.get('WINDIR', r'C:\Windows')
    for fn in ('msyh.ttc', 'simhei.ttf', 'simsun.ttc', 'Deng.ttf'):
        fp = os.path.join(win, 'Fonts', fn)
        if os.path.isfile(fp):
            return fp
    return None


def _safe_name(text: str, fallback: str = '章节') -> str:
    clean = re.sub(r'[\\/:*?"<>|\r\n\t]+', '_', str(text or '')).strip(' .')
    return (clean[:60].strip(' .')) or fallback


def parse_page_indices_1based(spec: str, total: int) -> List[int]:
    """解析 '1, 3, 5-7, -2, 8-'（1 基）为去重排序的 0 基页码索引列表。"""
    clean = str(spec or '').replace('，', ',').strip()
    if not clean:
        raise ValueError('页码范围不能为空')
    selected: set[int] = set()
    tokens = [t.strip() for t in clean.split(',')]
    has_token = False
    for tok in tokens:
        if not tok:
            continue
        has_token = True
        if '-' in tok:
            parts = tok.split('-')
            if len(parts) != 2:
                raise ValueError(f'无效的页码区间: {tok}')
            left, right = parts[0].strip(), parts[1].strip()
            if not left and not right:
                raise ValueError(f'无效的页码区间: {tok}')
            try:
                start = int(left) if left else 1
                end = int(right) if right else max(1, total)
            except ValueError as exc:
                raise ValueError(f'页码必须是整数: {tok}') from exc
            if start < 1 or end < 1:
                raise ValueError(f'页码必须大于等于 1: {tok}')
            if right and start > end:
                raise ValueError(f'起始页不能大于结束页: {tok}')
            hi = min(total, end)
            for pg in range(start, hi + 1):
                selected.add(pg - 1)
        else:
            try:
                pg = int(tok)
            except ValueError as exc:
                raise ValueError(f'无效的页码: {tok}') from exc
            if pg < 1:
                raise ValueError(f'页码必须大于等于 1: {tok}')
            if 1 <= pg <= total:
                selected.add(pg - 1)
    if not has_token:
        raise ValueError('页码范围格式无效')
    return sorted(selected)


def parse_split_ranges(spec: str, total: int) -> List[List[int]]:
    """解析多段拆分规则，例如 '1-3; 4-6; 7-'。返回每段的 0 基页码列表。"""
    raw = str(spec or '').replace('；', ';').strip()
    if not raw:
        raise ValueError('拆分规则不能为空')
    groups = [g.strip() for g in re.split(r'[;\n]+', raw) if g.strip()]
    if not groups:
        raise ValueError('未解析到有效的拆分页码段')
    result: List[List[int]] = []
    for grp in groups:
        indices = parse_page_indices_1based(grp, total)
        if indices:
            result.append(indices)
    if not result:
        raise ValueError(f'所填范围全部超出 PDF 总页数 ({total} 页)')
    return result


# ------------------------------------------------------------ 合并与拆分增强
def pdf_merge_with_bookmarks(
    paths: List[str],
    out_path: str,
    add_bookmarks: bool = True,
    password: str = '',
) -> FileResult:
    """按顺序合并多个 PDF，并自动为每个源文件生成一级书签目录（保留原嵌套目录）。"""
    import pymupdf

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
            src = _open_fitz(fp, password)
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

    if not os.path.isfile(odd_path) or not os.path.isfile(even_path):
        return FileResult(odd_path, 'fail', '双面交叉合并需要两个有效的 PDF 文件')

    target = os.path.abspath(out_path)
    out_doc = pymupdf.open()
    try:
        d_odd = _open_fitz(odd_path, password)
        d_even = _open_fitz(even_path, password)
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

    spec = str(options.get('split_ranges') or '').strip()
    if not spec:
        return FileResult(path, 'skipped', '请填写自定义拆分页码段，如 1-2; 3-')

    try:
        doc = _open_fitz(path, options.get('password') or '')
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

    try:
        doc = _open_fitz(path, options.get('password') or '')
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
            # Preserve front-matter pages before the first bookmark instead of dropping them silently.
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

    try:
        max_mb = max(0.05, float(options.get('max_mb', 10.0) or 10.0))
    except (TypeError, ValueError):
        return FileResult(path, 'fail', '目标大小必须为有效数字(MB)')
    limit_bytes = int(max_mb * 1024 * 1024)

    try:
        doc = _open_fitz(path, options.get('password') or '')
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
        # Exponential doubling + binary search cuts tobytes() calls from O(N^2) to O(K log N).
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


# ------------------------------------------------------------ 可视化页面整理底座
def pdf_render_page_thumbnails(
    pdf_path: str,
    thumb_height: int = 190,
    password: str = '',
    cancel=None,
) -> List[Dict[str, Any]]:
    """渲染 PDF 全部页面为轻量 RGB 缩略图供可视化整理工作台显示。"""
    import pymupdf
    from PIL import Image

    doc = _open_fitz(pdf_path, password)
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
                opened[key] = _open_fitz(src_path, password)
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


# ------------------------------------------------------------ 压缩、页码、盖章与安全处理
_COMPRESS_PRESETS = {
    '轻度（高清 · 180 DPI）': (180, 82),
    '均衡（推荐 · 144 DPI）': (144, 72),
    '极限瘦身（小体积 · 100 DPI）': (100, 55),
}


def pdf_compress_strong(path: str, options: dict) -> FileResult:
    """强力瘦身压缩：按目标 DPI/画质重压缩内嵌大图并深度清理冗余对象（保持文字可复制）。"""
    from PIL import Image

    level = str(options.get('compress_level', '均衡（推荐 · 144 DPI）') or '')
    target_dpi, jpeg_q = _COMPRESS_PRESETS.get(level, (144, 72))
    max_px = max(1100, round(target_dpi * 11.7))

    try:
        doc = _open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    orig_size = os.path.getsize(path)
    out, undo = _out(path, options, '_slim')
    repacked = 0

    try:
        seen_xrefs: set[int] = set()
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)

        for page in doc:
            for img_info in page.get_images(full=True):
                xref = int(img_info[0])
                smask = int(img_info[1]) if len(img_info) > 1 else 0
                if xref in seen_xrefs or smask != 0:
                    continue
                seen_xrefs.add(xref)
                try:
                    extracted = doc.extract_image(xref)
                except Exception:
                    continue
                if not extracted or not extracted.get('image'):
                    continue
                raw_bytes = extracted['image']
                iw = int(extracted.get('width') or 0)
                ih = int(extracted.get('height') or 0)
                if len(raw_bytes) < 20 * 1024 and max(iw, ih) < 900:
                    continue
                try:
                    with Image.open(io.BytesIO(raw_bytes)) as pil_im:
                        if pil_im.mode == 'RGBA':
                            bg = Image.new('RGB', pil_im.size, (255, 255, 255))
                            bg.paste(pil_im, mask=pil_im.split()[-1])
                            rgb = bg
                        else:
                            rgb = pil_im.convert('RGB')
                        w, h = rgb.size
                        longest = max(w, h, 1)
                        if longest > max_px:
                            sc = max_px / float(longest)
                            rgb = rgb.resize((max(1, round(w * sc)), max(1, round(h * sc))), resample)
                        buf = io.BytesIO()
                        rgb.save(buf, format='JPEG', quality=jpeg_q, optimize=True)
                        new_bytes = buf.getvalue()
                        if len(new_bytes) < len(raw_bytes) * 0.92:
                            page.replace_image(xref, stream=new_bytes)
                            repacked += 1
                except Exception:
                    continue

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=4, deflate=True, clean=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'强力压缩失败: {exc}')

    new_size = os.path.getsize(out)
    pct = (orig_size - new_size) / orig_size * 100.0 if orig_size else 0.0
    return FileResult(
        path, 'ok',
        f'{orig_size} → {new_size} 字节（减少 {max(0.0, pct):.1f}%，优化大图 {repacked} 张）',
        out, undo=undo,
    )


def pdf_add_page_numbers(path: str, options: dict) -> FileResult:
    """为 PDF 自动添加动态页码，支持自定义模板、位置、起始值与跳过封面页。"""
    import pymupdf

    tmpl = str(options.get('pn_template') or '第 {page} 页 / 共 {total} 页').strip() or '{page} / {total}'
    pos = str(options.get('pn_position') or '底部居中')
    start_num = max(1, int(options.get('pn_start', 1) or 1))
    skip_first = bool(options.get('pn_skip_first', False))
    fs = max(7, min(36, int(options.get('pn_font_size', 10) or 10)))

    try:
        doc = _open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_num')
    cjk_fontfile = _find_cjk_fontfile()
    written = 0

    try:
        n_total = len(doc)
        if n_total == 0:
            return FileResult(path, 'skipped', 'PDF 无页面')
        if skip_first and n_total == 1:
            return FileResult(path, 'skipped', '共 1 页且勾选跳过首页，无需添加页码')

        eff_total = (n_total - 1) if (skip_first and n_total > 1) else n_total
        for idx, page in enumerate(doc):
            if skip_first and idx == 0:
                continue
            disp_page = (idx - 1 if skip_first else idx) + start_num
            disp_total = eff_total + (start_num - 1)
            label = tmpl.replace('{page}', str(disp_page)).replace('{total}', str(disp_total))

            pw = float(page.rect.width)
            ph = float(page.rect.height)
            margin_x = 28.0
            box_h = max(20.0, fs * 1.8)
            is_top = pos.startswith('顶部')
            y0 = 14.0 if is_top else max(8.0, ph - box_h - 12.0)
            rect = pymupdf.Rect(margin_x, y0, max(margin_x + 40.0, pw - margin_x), y0 + box_h)

            if '左' in pos:
                align = pymupdf.TEXT_ALIGN_LEFT
            elif '右' in pos:
                align = pymupdf.TEXT_ALIGN_RIGHT
            else:
                align = pymupdf.TEXT_ALIGN_CENTER

            try:
                if cjk_fontfile:
                    page.insert_textbox(
                        rect, label, fontsize=fs, fontname='qynumfont', fontfile=cjk_fontfile,
                        color=(0.24, 0.27, 0.27), align=align,
                    )
                else:
                    page.insert_textbox(
                        rect, label, fontsize=fs, fontname='china-s',
                        color=(0.24, 0.27, 0.27), align=align,
                    )
            except Exception:
                page.insert_textbox(
                    rect, label, fontsize=fs, fontname='helv',
                    color=(0.24, 0.27, 0.27), align=align,
                )
            written += 1

        if cjk_fontfile and hasattr(doc, 'subset_fonts'):
            try:
                doc.subset_fonts()
            except Exception:
                pass

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'添加页码失败: {exc}')

    return FileResult(path, 'ok', f'已添加动态页码（共标注 {written} 页）', out, undo=undo)


def pdf_add_stamp(path: str, options: dict) -> FileResult:
    """在 PDF 首页/末页/指定页/全部页的指定位置加盖透明图章或电子签名。"""
    import pymupdf
    from PIL import Image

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
        doc = _open_fitz(path, options.get('password') or '')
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
            else:  # 右下角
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


_REDACT_PATTERNS = {
    'phone': re.compile(r'(?<!\d)(1[3-9]\d{9})(?!\d)'),
    'idcard': re.compile(r'(?<!\d)([1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx])(?!\d)'),
    'email': re.compile(r'([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})'),
    'bankcard': re.compile(r'(?<!\d)(\d{16,19})(?!\d)'),
}


def pdf_redact_text(path: str, options: dict) -> FileResult:
    """不可逆永久涂黑脱敏：彻底删除底层匹配文本并覆盖实心黑块（无法复制或恢复）。"""
    import pymupdf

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
        doc = _open_fitz(path, options.get('password') or '')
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


def pdf_flatten_to_images(path: str, options: dict) -> FileResult:
    """将 PDF 渲染为高清图片 PDF，彻底消除可选文本、表单与矢量图层（防复制/防编辑）。"""
    import pymupdf
    from PIL import Image

    dpi = max(120, min(300, int(options.get('flatten_dpi', 200) or 200)))
    try:
        doc = _open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_flat')
    out_doc = pymupdf.open()
    pages_done = 0

    try:
        if len(doc) == 0:
            doc.close()
            out_doc.close()
            return FileResult(path, 'skipped', 'PDF 无页面')

        for pg in doc:
            pw, ph = float(pg.rect.width), float(pg.rect.height)
            pix = pg.get_pixmap(dpi=dpi, alpha=False, annots=True)
            im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
            buf = io.BytesIO()
            im.save(buf, format='JPEG', quality=90, optimize=True)
            npg = out_doc.new_page(width=pw, height=ph)
            npg.insert_image(npg.rect, stream=buf.getvalue())
            pages_done += 1

        atomic_save(
            lambda tmp: out_doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc, out_doc),
        )
    except Exception as exc:
        for h in (out_doc, doc):
            try:
                h.close()
            except Exception:
                pass
        return FileResult(path, 'fail', f'防复制扁平化失败: {exc}')

    return FileResult(path, 'ok', f'已生成防复制图片 PDF（{pages_done} 页 · {dpi} DPI）', out, undo=undo)


def pdf_clean_annots_and_forms(path: str, options: dict) -> FileResult:
    """清理审阅批注与高亮标记，或将交互式可填表单字段永久固化到页面。"""
    mode = str(options.get('clean_mode') or '清理批注并固化表单')
    clean_annots = '批注' in mode
    bake_forms = '表单' in mode

    try:
        doc = _open_fitz(path, options.get('password') or '')
    except Exception as exc:
        return FileResult(path, 'fail', str(exc))

    out, undo = _out(path, options, '_clean')
    removed_annots = 0
    baked_widgets = 0

    try:
        for pg in doc:
            if clean_annots:
                annots = list(pg.annots() or ())
                for a in annots:
                    # 保留表单控件 widget(type 20)，只删批注/高亮/便签等
                    if getattr(a, 'type', (None,))[0] != 20:
                        pg.delete_annot(a)
                        removed_annots += 1
            if bake_forms:
                baked_widgets += len(list(pg.widgets() or ()))

        baked_unsupported = False
        if bake_forms and baked_widgets > 0:
            if hasattr(doc, 'bake'):
                doc.bake(annots=False, widgets=True)
            else:
                baked_widgets = 0
                baked_unsupported = True

        if removed_annots == 0 and baked_widgets == 0:
            doc.close()
            if baked_unsupported:
                return FileResult(path, 'skipped', '当前 PyMuPDF 版本不支持固化表单（缺少 bake 接口）')
            return FileResult(path, 'skipped', '未检测到可清理的批注或可固化的表单控件')

        atomic_save(
            lambda tmp: doc.save(tmp, garbage=3, deflate=True),
            out,
            close_handles=(doc,),
        )
    except Exception as exc:
        try:
            doc.close()
        except Exception:
            pass
        return FileResult(path, 'fail', f'清理批注/固化表单失败: {exc}')

    notes = []
    if removed_annots:
        notes.append(f'清理批注 {removed_annots} 条')
    if baked_widgets:
        notes.append(f'固化表单域 {baked_widgets} 个')
    return FileResult(path, 'ok', '，'.join(notes), out, undo=undo)


def pdf_insert_pdf_at_page(path: str, options: dict) -> FileResult:
    """在目标 PDF 指定页之前或之后插入并合并另一份 PDF 的全部页面。"""
    import pymupdf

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
        doc = _open_fitz(path, password)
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
            ins_doc = _open_fitz(insert_pdf_path, password)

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
