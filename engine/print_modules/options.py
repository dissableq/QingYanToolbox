# -*- coding: utf-8 -*-
"""Print option normalization, printer discovery, paper/grid geometry, and facade hook."""
from __future__ import annotations

import os
import sys

from engine.safety import unique_output_path

IMG_PRINT_EXTS = frozenset({
    '.jpg', '.jpeg', '.png', '.bmp', '.gif', '.webp', '.tif', '.tiff',
})
OFFICE_EXTS = frozenset({
    '.doc', '.docx', '.wps',
    '.xls', '.xlsx', '.et',
    '.ppt', '.pptx', '.dps',
})

PAPER_SIZE_MAP = {
    'default': None,
    'A4': 9,
    'A3': 8,
    'A5': 11,
    'B5': 13,
    'Letter': 1,
}

PAPER_MM_MAP = {
    'A4': (210.0, 297.0),
    'A3': (297.0, 420.0),
    'A5': (148.0, 210.0),
    'B5': (182.0, 257.0),
    'Letter': (215.9, 279.4),
}

DUPLEX_MAP = {
    'simplex': 1,
    'long_edge': 2,
    'short_edge': 3,
}

COLOR_MAP = {
    'color': 2,
    'grayscale': 1,
}

_FACADE = 'engine.print_ops'


def _facade_hook(name: str, default):
    mod = sys.modules.get(_FACADE)
    return getattr(mod, name, default) if mod is not None else default


class _NoOfficeError(RuntimeError):
    pass


def list_printers() -> list:
    try:
        import win32print
        flags = (
            win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        )
        return [p[2] for p in win32print.EnumPrinters(flags)]
    except Exception:
        return []


def default_printer() -> str:
    try:
        import win32print
        return win32print.GetDefaultPrinter()
    except Exception:
        return ''


def is_virtual_pdf_printer(name: str) -> bool:
    low = (name or '').lower()
    return 'print to pdf' in low or 'xps' in low or 'pdf editor' in low


def _pdf_output_path(options: dict, src: str):
    """虚拟打印机(Print to PDF 等)时的静默输出文件; 未填输出目录返回 None。"""
    out_dir = (options.get('pdf_out_dir') or '').strip()
    if not out_dir:
        return None
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0] or 'print_output'
    return unique_output_path(os.path.join(out_dir, stem + '.pdf'))


def _normalize_file_rotations(raw) -> dict[str, int]:
    """规范化逐文件旋转角度映射（仅保留 90/180/270 度非零条目，按规范化绝对路径索引）。"""
    out: dict[str, int] = {}
    if not isinstance(raw, dict):
        return out
    for k, v in raw.items():
        if not k:
            continue
        try:
            deg = (round(float(v) / 90.0) * 90) % 360
        except Exception:
            continue
        if deg:
            key = os.path.normcase(os.path.abspath(str(k)))
            out[key] = deg
    return out


def _get_file_rotation(path: str, norm_or_opts: dict | None) -> int:
    if not path or not isinstance(norm_or_opts, dict):
        return 0
    raw = norm_or_opts.get('file_rotations')
    if not isinstance(raw, dict) or not raw:
        return 0
    norm_key = os.path.normcase(os.path.abspath(str(path)))
    deg = raw.get(norm_key)
    if deg is None:
        deg = raw.get(str(path), 0)
    try:
        return (round(float(deg) / 90.0) * 90) % 360
    except Exception:
        return 0


def _rotate_pil_cw(im, deg: int):
    """顺时针旋转 PIL 位图（deg 为 0/90/180/270）。"""
    d = int(deg or 0) % 360
    if d == 0:
        return im
    from PIL import Image

    trans = getattr(Image, 'Transpose', Image)
    if d == 90:
        return im.transpose(getattr(trans, 'ROTATE_270', Image.ROTATE_270))
    if d == 180:
        return im.transpose(getattr(trans, 'ROTATE_180', Image.ROTATE_180))
    if d == 270:
        return im.transpose(getattr(trans, 'ROTATE_90', Image.ROTATE_90))
    return im.rotate(-d, expand=True)


def normalize_print_options(options: dict | None) -> dict:
    """规范化打印样式与排版参数，完整向后兼容旧版选项键。"""
    opts = dict(options or {})
    try:
        copies = max(1, min(99, int(opts.get('copies', 1) or 1)))
    except Exception:
        copies = 1

    orientation = str(opts.get('orientation', 'portrait') or 'portrait').strip().lower()
    if orientation not in ('portrait', 'landscape', 'auto'):
        orientation = 'portrait'

    raw_paper = str(opts.get('paper_size', 'default') or 'default').strip()
    paper_size = next(
        (k for k in PAPER_SIZE_MAP if k.lower() == raw_paper.lower()),
        'default',
    )

    try:
        pps = int(opts.get('pages_per_sheet', 1) or 1)
    except Exception:
        pps = 1
    if pps not in (1, 2, 4, 6, 9):
        pps = 1

    combine_mode = str(opts.get('combine_mode', 'per_file') or 'per_file').strip().lower()
    if combine_mode not in ('per_file', 'across_files'):
        combine_mode = 'per_file'

    duplex = str(opts.get('duplex', 'simplex') or 'simplex').strip().lower()
    if duplex not in DUPLEX_MAP:
        duplex = 'simplex'

    color_mode = str(opts.get('color_mode', 'color') or 'color').strip().lower()
    if color_mode not in COLOR_MAP:
        color_mode = 'color'

    raw_scale = opts.get('scale_mode')
    if raw_scale is None:
        scale_mode = 'fit' if opts.get('fit_page', True) else 'actual'
    else:
        scale_mode = str(raw_scale).strip().lower()
        if scale_mode not in ('fit', 'fill', 'actual'):
            scale_mode = 'fit'

    try:
        margin_raw = opts.get('margin_mm')
        if margin_raw is None or str(margin_raw).strip().lower() == 'auto':
            margin_auto = True
            margin_mm = 10.0
        else:
            margin_auto = False
            margin_mm = max(0.0, min(40.0, float(margin_raw)))
    except Exception:
        margin_auto = True
        margin_mm = 10.0

    try:
        print_dpi = int(opts.get('print_dpi', 300) or 300)
    except Exception:
        print_dpi = 300
    if print_dpi not in (200, 300, 600):
        print_dpi = 300

    page_parity = str(opts.get('page_parity', 'all') or 'all').strip().lower()
    if page_parity not in ('all', 'odd', 'even'):
        page_parity = 'all'

    try:
        text_font_size = max(8, min(20, int(opts.get('text_font_size', 11) or 11)))
    except Exception:
        text_font_size = 11

    return {
        'copies': copies,
        'collate': bool(opts.get('collate', True)),
        'orientation': orientation,
        'paper_size': paper_size,
        'pages_per_sheet': pps,
        'combine_mode': combine_mode,
        'duplex': duplex,
        'color_mode': color_mode,
        'scale_mode': scale_mode,
        'fit_page': scale_mode != 'actual',
        'margin_mm': margin_mm,
        'margin_auto': margin_auto,
        'print_dpi': print_dpi,
        'draw_border': bool(opts.get('draw_border', False)),
        'print_label': bool(opts.get('print_label', False)),
        'page_range': str(opts.get('page_range', '') or '').strip(),
        'page_parity': page_parity,
        'text_font_size': text_font_size,
        'file_rotations': _normalize_file_rotations(opts.get('file_rotations')),
    }


def _effective_margin_mm(norm: dict, doc_kind: str = 'image', is_nup: bool = False) -> float:
    """自动边距模式下避开对自带页边距的 PDF/Office 文档叠加多余白边。"""
    if not norm.get('margin_auto', True):
        return float(norm.get('margin_mm', 10.0))
    if is_nup:
        return 6.0
    if doc_kind in ('pdf', 'office'):
        return 0.0
    return 10.0


def _source_render_dpi(norm: dict, cols: int, rows: int) -> int:
    """按目标清晰度与拼版网格估算子页渲染 DPI，兼顾锐利度与内存占用。"""
    target_dpi = int(norm.get('print_dpi', 300) or 300)
    if max(1, int(cols)) * max(1, int(rows)) <= 1:
        return target_dpi
    grid_div = max(1, min(int(cols), int(rows)))
    return max(200, min(target_dpi, int(round(target_dpi / grid_div * 1.35))))


def parse_page_range(spec: str, total_pages: int, parity: str = 'all') -> list[int]:
    """解析页码范围（1 基，如 '1-3, 5'、'2-'、'-4'）与奇偶筛选，返回排序去重的 0 基索引。"""
    clean = str(spec or '').replace('，', ',').strip()
    parity_clean = str(parity or 'all').strip().lower()
    if parity_clean not in ('all', 'odd', 'even'):
        parity_clean = 'all'

    if not clean:
        indices = list(range(max(0, total_pages)))
    else:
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
                    end = int(right) if right else max(1, total_pages)
                except ValueError as exc:
                    raise ValueError(f'页码必须是整数: {tok}') from exc
                if start < 1 or end < 1:
                    raise ValueError(f'页码必须大于等于 1: {tok}')
                if right and start > end:
                    raise ValueError(f'起始页不能大于结束页: {tok}')
                if total_pages > 0:
                    hi = min(total_pages, end)
                    for pg in range(start, hi + 1):
                        selected.add(pg - 1)
            else:
                try:
                    pg = int(tok)
                except ValueError as exc:
                    raise ValueError(f'无效的页码: {tok}') from exc
                if pg < 1:
                    raise ValueError(f'页码必须大于等于 1: {tok}')
                if 1 <= pg <= total_pages:
                    selected.add(pg - 1)
        if not has_token:
            raise ValueError('页码范围格式无效')
        indices = sorted(selected)

    if parity_clean == 'odd':
        return [i for i in indices if (i + 1) % 2 == 1]
    if parity_clean == 'even':
        return [i for i in indices if (i + 1) % 2 == 0]
    return indices


def resolve_orientation_and_grid(
    pages_per_sheet: int,
    orientation: str,
    sample_sizes: list[tuple[int, int]] | tuple[tuple[int, int], ...] = (),
) -> tuple[str, int, int]:
    """计算有效纸张方向 ('portrait'/'landscape') 与拼版网格 (cols, rows)。"""
    pps = pages_per_sheet if pages_per_sheet in (1, 2, 4, 6, 9) else 1
    orient = str(orientation or 'portrait').strip().lower()
    if orient not in ('portrait', 'landscape', 'auto'):
        orient = 'portrait'

    if orient == 'auto':
        first_valid = next(((w, h) for w, h in (sample_sizes or ()) if w > 0 and h > 0), None)
        is_wide = bool(first_valid and first_valid[0] > first_valid[1] * 1.05)
        if pps in (2, 6):
            eff_orient = 'portrait' if is_wide else 'landscape'
        else:
            eff_orient = 'landscape' if is_wide else 'portrait'
    else:
        eff_orient = orient

    if pps == 1:
        cols, rows = 1, 1
    elif pps == 2:
        cols, rows = (2, 1) if eff_orient == 'landscape' else (1, 2)
    elif pps == 4:
        cols, rows = 2, 2
    elif pps == 6:
        cols, rows = (3, 2) if eff_orient == 'landscape' else (2, 3)
    else:
        cols, rows = 3, 3
    return eff_orient, cols, rows


def _style_summary(norm: dict, eff_orient: str | None = None) -> str:
    orient_lbl = {
        'portrait': '纵向',
        'landscape': '横向',
        'auto': '自动方向',
    }.get(eff_orient or norm['orientation'], '纵向')
    parts = [orient_lbl]
    if norm['paper_size'] != 'default':
        parts.append(norm['paper_size'])
    if norm['pages_per_sheet'] > 1:
        parts.append(f"{norm['pages_per_sheet']}合1")
    parts.append(f"{norm.get('print_dpi', 300)}DPI")
    if norm['color_mode'] == 'grayscale':
        parts.append('黑白')
    if norm['duplex'] == 'long_edge':
        parts.append('双面长边')
    elif norm['duplex'] == 'short_edge':
        parts.append('双面短边')
    return '·'.join(parts)


def _virtual_paper_canvas(
    norm: dict,
    eff_orientation: str,
    dpi: int,
) -> tuple[int, int, tuple[float, float]]:
    """按纸张规格与方向生成离线高清画布尺寸，不依赖物理打印机 DC。"""
    pw_mm, ph_mm = PAPER_MM_MAP.get(norm.get('paper_size', 'default'), (210.0, 297.0))
    if eff_orientation == 'landscape':
        pw_mm, ph_mm = max(pw_mm, ph_mm), min(pw_mm, ph_mm)
    else:
        pw_mm, ph_mm = min(pw_mm, ph_mm), max(pw_mm, ph_mm)
    d = max(72, int(dpi))
    return (
        max(200, round(pw_mm * d / 25.4)),
        max(200, round(ph_mm * d / 25.4)),
        (pw_mm, ph_mm),
    )


def _chunk_sources(chunk: list[tuple]) -> list[str]:
    seen = []
    for _im, label in chunk:
        name = str(label or '').split(' · 第')[0].strip()
        if name and name not in seen:
            seen.append(name)
    return seen
