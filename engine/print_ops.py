# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 批量打印引擎 (Windows GDI, 全离线)。

路由与能力:
- 图片 (jpg/png/bmp/tif/webp/gif) → GDI 直印或 N 合 1 拼版
- 文本 (txt/md/csv/json...)       → GDI 文本绘制(单页)或光栅拼版(N 合 1 / 多文件合并)
- PDF                             → PyMuPDF 渲染为位图 → GDI 直印 / 拼版
                                    (未安装 PyMuPDF 时回退系统关联程序)
- Office (doc/xls/ppt/wps/et/dps) → 本机 COM 转 PDF (Word/Excel/PowerPoint
                                    或 WPS) → 按 PDF 打印; 无 Office/WPS 时
                                    回退系统关联打印(用系统默认打印机)

支持样式: 纸张方向(纵向/横向/自动)、纸张尺寸(A4/A3/A5/B5/Letter)、
多页/多文件合并拼版(1/2/4/6/9 合 1)、裁剪分隔线与格底文件名标注、
双面打印(长边/短边)、黑白灰度、缩放模式(适应/铺满/原尺寸)、页边距、
页码范围与奇偶页筛选、逐份/逐页排序、纯文本字号。
"""
from __future__ import annotations

import io
import os
import shutil
import sys
import tempfile

from engine.core import FileResult
from engine.ops import TXT_EXTS, read_text_auto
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
    'A4': 9,       # DMPAPER_A4
    'A3': 8,       # DMPAPER_A3
    'A5': 11,      # DMPAPER_A5
    'B5': 13,      # DMPAPER_B5
    'Letter': 1,   # DMPAPER_LETTER
}

PAPER_MM_MAP = {
    'A4': (210.0, 297.0),
    'A3': (297.0, 420.0),
    'A5': (148.0, 210.0),
    'B5': (182.0, 257.0),
    'Letter': (215.9, 279.4),
}

DUPLEX_MAP = {
    'simplex': 1,     # DMDUP_SIMPLEX
    'long_edge': 2,   # DMDUP_VERTICAL
    'short_edge': 3,  # DMDUP_HORIZONTAL
}

COLOR_MAP = {
    'color': 2,       # DMCOLOR_COLOR
    'grayscale': 1,   # DMCOLOR_MONOCHROME
}


class _NoOfficeError(RuntimeError):
    pass


# ---------------------------------------------------------------- 打印机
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


# ------------------------------------------------------- 输出路径(虚拟)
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


# ------------------------------------------------------- 样式规范与筛选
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


def _load_pil_font(px_size: int):
    from PIL import ImageFont

    size = max(10, int(px_size))
    fonts_dir = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts')
    for fname in ('msyh.ttc', 'msyhbd.ttc', 'simsun.ttc', 'simhei.ttf', 'segoeui.ttf'):
        fp = os.path.join(fonts_dir, fname)
        if os.path.isfile(fp):
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _text_width(draw, txt: str, font) -> float:
    try:
        return float(draw.textlength(txt, font=font))
    except Exception:
        bbox = draw.textbbox((0, 0), txt, font=font)
        return float(max(0, bbox[2] - bbox[0]))


def _truncate_text(draw, txt: str, font, max_w: int) -> str:
    if max_w <= 12 or not txt:
        return ''
    if _text_width(draw, txt, font) <= max_w:
        return txt
    ell = '…'
    lo, hi, best = 0, len(txt), ''
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = txt[:mid] + ell
        if _text_width(draw, cand, font) <= max_w:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best or ell


def _draw_dashed_rect(
    draw,
    box: tuple[int, int, int, int],
    color=(165, 172, 170),
    dash: int = 8,
    gap: int = 5,
    width: int = 1,
):
    x0, y0, x1, y1 = box
    w = max(1, int(width))
    step = max(2, dash + gap)
    for x in range(x0, x1, step):
        draw.line([(x, y0), (min(x + dash, x1), y0)], fill=color, width=w)
        draw.line([(x, y1), (min(x + dash, x1), y1)], fill=color, width=w)
    for y in range(y0, y1, step):
        draw.line([(x0, y), (x0, min(y + dash, y1))], fill=color, width=w)
        draw.line([(x1, y), (x1, min(y + dash, y1))], fill=color, width=w)


def _apply_scale_fit(im, box_w: int, box_h: int, scale_mode: str):
    from PIL import Image, ImageOps

    iw, ih = im.size
    if iw <= 0 or ih <= 0 or box_w <= 0 or box_h <= 0:
        return im
    resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
    if scale_mode == 'fill':
        return ImageOps.fit(im, (box_w, box_h), method=resample)
    if scale_mode == 'actual':
        if iw <= box_w and ih <= box_h:
            return im
        scale = min(box_w / iw, box_h / ih)
        return im.resize((max(1, int(iw * scale)), max(1, int(ih * scale))), resample)
    scale = min(box_w / iw, box_h / ih)
    return im.resize((max(1, int(iw * scale)), max(1, int(ih * scale))), resample)


def compose_nup_sheets(
    items: list[tuple],
    canvas_w: int,
    canvas_h: int,
    dpi: int,
    cols: int,
    rows: int,
    margin_mm: float = 10.0,
    scale_mode: str = 'fit',
    color_mode: str = 'color',
    draw_border: bool = False,
    print_label: bool = False,
) -> list:
    """将多张位图按 cols×rows 拼版合成为物理纸张位图列表。"""
    from PIL import Image, ImageDraw

    if not items:
        return []
    cols = max(1, int(cols))
    rows = max(1, int(rows))
    per_sheet = cols * rows
    margin_px = min(
        max(0, round(margin_mm * max(72, dpi) / 25.4)),
        min(canvas_w, canvas_h) // 4,
    )
    gutter_px = max(6, round(4.0 * max(72, dpi) / 25.4)) if per_sheet > 1 else 0

    usable_w = max(cols * 20, canvas_w - 2 * margin_px - (cols - 1) * gutter_px)
    usable_h = max(rows * 20, canvas_h - 2 * margin_px - (rows - 1) * gutter_px)
    cell_w = usable_w // cols
    cell_h = usable_h // rows

    cap_font = _load_pil_font(max(11, round(dpi * 0.085))) if print_label else None
    cap_band = max(18, round(dpi * 0.14)) if print_label else 0
    pad_in = max(4, round(dpi * 0.03)) if (draw_border or per_sheet > 1) else 0

    sheets = []
    for start in range(0, len(items), per_sheet):
        chunk = items[start : start + per_sheet]
        sheet = Image.new('RGB', (canvas_w, canvas_h), (255, 255, 255))
        draw = ImageDraw.Draw(sheet)
        for idx, (raw_im, label) in enumerate(chunk):
            r = idx // cols
            c = idx % cols
            cx = margin_px + c * (cell_w + gutter_px)
            cy = margin_px + r * (cell_h + gutter_px)

            im = raw_im
            if color_mode == 'grayscale':
                im = im.convert('L').convert('RGB')
            elif im.mode != 'RGB':
                im = im.convert('RGB')

            lbl_h = cap_band if (print_label and label and cell_h > cap_band + 24) else 0
            img_area_w = max(8, cell_w - 2 * pad_in)
            img_area_h = max(8, cell_h - 2 * pad_in - lbl_h)

            fitted = _apply_scale_fit(im, img_area_w, img_area_h, scale_mode)
            px = cx + pad_in + max(0, (img_area_w - fitted.width) // 2)
            py = cy + pad_in + max(0, (img_area_h - fitted.height) // 2)
            sheet.paste(fitted, (px, py))

            if lbl_h > 0 and cap_font is not None:
                cap_txt = _truncate_text(draw, str(label), cap_font, max(12, cell_w - 2 * pad_in))
                tw = _text_width(draw, cap_txt, cap_font)
                tx = cx + max(pad_in, (cell_w - tw) / 2.0)
                ty = cy + cell_h - lbl_h + max(2, (lbl_h - cap_font.size) // 2 - 1)
                draw.text((tx, ty), cap_txt, fill=(68, 76, 74), font=cap_font)

            if draw_border:
                b_scale = max(1, round(max(72, dpi) / 200))
                _draw_dashed_rect(
                    draw,
                    (cx, cy, cx + cell_w - 1, cy + cell_h - 1),
                    dash=8 * b_scale,
                    gap=5 * b_scale,
                    width=b_scale,
                )
        sheets.append(sheet)
    return sheets


def _render_text_to_images(
    text: str,
    page_w: int,
    page_h: int,
    dpi: int,
    margin_mm: float = 10.0,
    font_pt: int = 11,
) -> list:
    """将纯文本渲染为分页位图列表，供 N 合 1 拼版、跨文件合并与边框/文件名打印使用。"""
    from PIL import Image, ImageDraw

    px_size = max(12, round(font_pt * max(72, dpi) / 72.0))
    font = _load_pil_font(px_size)
    probe = Image.new('RGB', (16, 16), (255, 255, 255))
    pdraw = ImageDraw.Draw(probe)

    margin = min(
        max(8, round(margin_mm * max(72, dpi) / 25.4)),
        min(page_w, page_h) // 4,
    )
    max_w = max(40, page_w - 2 * margin)
    line_h = max(px_size + 4, int(px_size * 1.42))
    lpp = max(1, (page_h - 2 * margin) // line_h)

    phys: list[str] = []
    for raw in text.replace('\t', '    ').splitlines():
        line = raw.rstrip('\r')
        if not line:
            phys.append('')
            continue
        while line:
            if _text_width(pdraw, line, font) <= max_w:
                phys.append(line)
                break
            lo, hi, fit = 1, len(line), 1
            while lo <= hi:
                mid = (lo + hi) // 2
                if _text_width(pdraw, line[:mid], font) <= max_w:
                    fit = mid
                    lo = mid + 1
                else:
                    hi = mid - 1
            phys.append(line[:fit])
            line = line[fit:]

    chunks = [phys[i : i + lpp] for i in range(0, len(phys), lpp)] or [[]]
    imgs = []
    for pg in chunks:
        im = Image.new('RGB', (page_w, page_h), (255, 255, 255))
        draw = ImageDraw.Draw(im)
        y = margin
        for ln in pg:
            if ln:
                draw.text((margin, y), ln, fill=(24, 28, 28), font=font)
            y += line_h
        imgs.append(im)
    return imgs


# ------------------------------------------------------------- GDI 底层
def _open_printer_dc(printer: str, options: dict | None = None, eff_orientation: str | None = None):
    """创建并按打印样式(方向/纸张/双面/黑白)配置 Windows 打印机 DC。"""
    import win32con
    import win32gui
    import win32print
    import win32ui

    norm = normalize_print_options(options)
    orient = eff_orientation or norm['orientation']
    if orient == 'auto':
        orient = 'portrait'

    dm = None
    h = None
    try:
        h = win32print.OpenPrinter(printer)
        try:
            info = win32print.GetPrinter(h, 2)
            dm = info.get('pDevMode')
        except Exception:
            dm = None
        if dm is None:
            try:
                dm = win32print.DocumentProperties(0, h, printer, None, None, win32con.DM_OUT_BUFFER)
            except Exception:
                dm = None
        if dm is not None:
            fields = dm.Fields | win32con.DM_ORIENTATION
            dm.Orientation = (
                win32con.DMORIENT_LANDSCAPE if orient == 'landscape' else win32con.DMORIENT_PORTRAIT
            )
            paper_code = PAPER_SIZE_MAP.get(norm['paper_size'])
            if paper_code is not None:
                dm.PaperSize = paper_code
                fields |= win32con.DM_PAPERSIZE
                # Ensure driver recalculates physical paper dimensions cleanly instead of stale length/width
                fields &= ~(getattr(win32con, 'DM_PAPERLENGTH', 4) | getattr(win32con, 'DM_PAPERWIDTH', 8))
            duplex_code = DUPLEX_MAP.get(norm['duplex'])
            if duplex_code is not None:
                dm.Duplex = duplex_code
                fields |= win32con.DM_DUPLEX
            color_code = COLOR_MAP.get(norm['color_mode'])
            if color_code is not None:
                dm.Color = color_code
                fields |= win32con.DM_COLOR
            dm.Fields = fields
            try:
                win32print.DocumentProperties(
                    0, h, printer, dm, dm, win32con.DM_IN_BUFFER | win32con.DM_OUT_BUFFER,
                )
            except Exception:
                pass
    except Exception:
        dm = None
    finally:
        if h is not None:
            try:
                win32print.ClosePrinter(h)
            except Exception:
                pass

    if dm is not None:
        try:
            hdc = win32gui.CreateDC('WINSPOOL', printer, dm)
            return win32ui.CreateDCFromHandle(hdc)
        except Exception:
            pass

    dc = win32ui.CreateDC()
    dc.CreatePrinterDC(printer)
    return dc


def _page_metrics(dc):
    HORZRES, VERTRES, LOGPIXELSX = 8, 10, 88   # GetDeviceCaps 索引
    page_w = dc.GetDeviceCaps(HORZRES)
    page_h = dc.GetDeviceCaps(VERTRES)
    dpi = max(72, dc.GetDeviceCaps(LOGPIXELSX))
    return page_w, page_h, dpi


def _select_cjk_font(dc, dpi: int, pt: int = 11):
    import win32ui
    font = win32ui.CreateFont({
        'name': 'Microsoft YaHei UI',
        'height': -int(max(6, pt) * dpi / 72),
        'weight': 400,
        'charset': 134,           # GB2312 确保中文字形
    })
    dc.SelectObject(font)
    return font


def _wrap_lines(dc, text: str, max_w: int) -> list:
    """按像素宽度把逻辑行折成物理行(制表符展开为 4 空格)。"""
    phys: list = []
    for raw in text.replace('\t', '    ').splitlines():
        line = raw.rstrip('\r')
        if not line:
            phys.append('')
            continue
        while True:
            if dc.GetTextExtent(line)[0] <= max_w or not line:
                phys.append(line)
                break
            lo, hi, fit = 1, len(line), 1
            while lo <= hi:
                mid = (lo + hi) // 2
                if dc.GetTextExtent(line[:mid])[0] <= max_w:
                    fit = mid
                    lo = mid + 1
                else:
                    hi = mid - 1
            phys.append(line[:fit])
            line = line[fit:]
    return phys


def _build_copy_sequence(items: list, copies: int, collate: bool) -> list:
    c = max(1, int(copies))
    if collate:
        seq = []
        for _ in range(c):
            seq.extend(items)
        return seq
    seq = []
    for item in items:
        seq.extend([item] * c)
    return seq


def gdi_print_text(
    printer: str,
    text: str,
    copies: int,
    doc_name: str,
    output: str = None,
    options: dict | None = None,
    eff_orientation: str | None = None,
) -> int:
    """GDI 打印文本(可选字号/页边距/方向/页码奇偶筛选/逐份排序), 返回总物理页数。"""
    norm = normalize_print_options(options)
    dc = _open_printer_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
        eff_margin = _effective_margin_mm(norm, 'text', is_nup=False)
        margin = min(
            max(8, round(eff_margin * dpi / 25.4)),
            min(page_w, page_h) // 4,
        )
        font_pt = norm['text_font_size']
        line_h = max(1, int(dpi * font_pt / 72 * 1.4))
        max_w = max(40, page_w - 2 * margin)

        _select_cjk_font(dc, dpi, font_pt)
        phys = _wrap_lines(dc, text, max_w)
        lpp = max(1, (page_h - 2 * margin) // line_h)
        all_pages = [phys[i : i + lpp] for i in range(0, len(phys), lpp)] or [[]]

        sel_idx = parse_page_range(norm['page_range'], len(all_pages), norm['page_parity'])
        pages = [all_pages[i] for i in sel_idx]
        if not pages:
            return 0

        seq = _build_copy_sequence(pages, copies, norm['collate'])
        dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
        doc_started = True
        printed = 0
        old_font = None
        font_handle = None
        try:
            import win32gui
            old_font = _select_cjk_font(dc, dpi, font_pt)
            font_handle = win32gui.GetCurrentObject(dc.GetHandleOutput(), 6)  # OBJ_FONT
        except Exception:
            pass
        try:
            for pg in seq:
                dc.StartPage()
                if font_handle:
                    try:
                        import win32gui
                        win32gui.SelectObject(dc.GetHandleOutput(), font_handle)
                    except Exception:
                        pass
                y = margin
                for ln in pg:
                    if ln:
                        dc.TextOut(margin, y, ln)
                    y += line_h
                dc.EndPage()
                printed += 1
            dc.EndDoc()
            doc_started = False
            return printed
        except Exception:
            if doc_started:
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
        finally:
            if old_font is not None:
                try:
                    import win32gui
                    win32gui.SelectObject(dc.GetHandleOutput(), old_font)
                except Exception:
                    pass
            if font_handle is not None and font_handle != old_font:
                try:
                    import win32gui
                    win32gui.DeleteObject(font_handle)
                except Exception:
                    pass
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass


def _draw_image(
    dc,
    im,
    page_w: int,
    page_h: int,
    dpi: int,
    scale_mode: str = 'fit',
    margin_mm: float = 10.0,
    color_mode: str = 'color',
):
    from PIL import Image, ImageOps, ImageWin

    if color_mode == 'grayscale':
        im = im.convert('L').convert('RGB')
    elif im.mode not in ('RGB', 'L'):
        im = im.convert('RGB')

    margin = min(
        max(0, round(margin_mm * dpi / 25.4)),
        min(page_w, page_h) // 4,
    )
    max_w = max(16, page_w - 2 * margin)
    max_h = max(16, page_h - 2 * margin)
    iw, ih = im.size
    if iw <= 0 or ih <= 0:
        return

    if scale_mode == 'fill':
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
        im = ImageOps.fit(im, (max_w, max_h), method=resample)
        dw, dh = max_w, max_h
    elif scale_mode == 'fit':
        scale = min(max_w / iw, max_h / ih)
        dw, dh = max(1, int(iw * scale)), max(1, int(ih * scale))
    else:  # actual
        if iw <= max_w and ih <= max_h:
            dw, dh = iw, ih
        else:
            scale = min(max_w / iw, max_h / ih)
            dw, dh = max(1, int(iw * scale)), max(1, int(ih * scale))

    x = (page_w - dw) // 2
    y = (page_h - dh) // 2
    dib = ImageWin.Dib(im)
    dib.draw(dc.GetHandleOutput(), (x, y, x + dw, y + dh))


def _configure_gdi_quality(dc) -> None:
    """启用 Windows GDI HALFTONE 高质量位图缩放，减轻细线与小字发虚/锯齿。"""
    try:
        import ctypes
        import win32con
        import win32gui

        hdc = dc.GetHandleOutput()
        win32gui.SetStretchBltMode(hdc, win32con.HALFTONE)
        ctypes.windll.gdi32.SetBrushOrgEx(int(hdc), 0, 0, None)
    except Exception:
        pass


def gdi_print_images(
    printer: str,
    images: list,
    copies: int,
    doc_name: str,
    output: str = None,
    fit: bool = True,
    options: dict | None = None,
    eff_orientation: str | None = None,
    precomposed: bool = False,
    doc_kind: str = 'image',
) -> int:
    """GDI 打印一组位图(直印或预拼版物理页), 返回总物理页数。"""
    if not images:
        return 0
    norm = normalize_print_options(options if options is not None else {'fit_page': fit})
    dc = _open_printer_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
        eff_margin = _effective_margin_mm(norm, doc_kind, is_nup=False)
        seq = _build_copy_sequence(images, copies, norm['collate'])
        dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
        doc_started = True
        printed = 0
        from PIL import ImageWin
        try:
            for im in seq:
                if norm['color_mode'] == 'grayscale' and im.mode != 'L':
                    im = im.convert('L')
                elif norm['color_mode'] != 'grayscale' and im.mode not in ('RGB', 'L'):
                    im = im.convert('RGB')
                dc.StartPage()
                _configure_gdi_quality(dc)
                if precomposed:
                    ImageWin.Dib(im).draw(dc.GetHandleOutput(), (0, 0, page_w, page_h))
                else:
                    _draw_image(
                        dc, im, page_w, page_h, dpi,
                        scale_mode=norm['scale_mode'],
                        margin_mm=eff_margin,
                        color_mode=norm['color_mode'],
                    )
                dc.EndPage()
                printed += 1
            dc.EndDoc()
            doc_started = False
            return printed
        except Exception:
            if doc_started:
                try:
                    dc.AbortDoc()
                except Exception:
                    pass
            raise
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass


def _probe_dc_canvas(printer: str, options: dict, eff_orientation: str) -> tuple[int, int, int]:
    """查询目标打印机的有效比例与用于 N 合 1 拼版的高清画布尺寸(最高 600 DPI)。"""
    norm = normalize_print_options(options)
    dc = _open_printer_dc(printer, norm, eff_orientation)
    try:
        page_w, page_h, dpi = _page_metrics(dc)
    finally:
        try:
            dc.DeleteDC()
        except Exception:
            pass
    comp_dpi = min(max(150, dpi), norm['print_dpi'])
    cw = max(400, round(page_w * comp_dpi / max(72, dpi)))
    ch = max(400, round(page_h * comp_dpi / max(72, dpi)))
    return cw, ch, comp_dpi


def _load_image_file(img_path: str):
    from PIL import Image, ImageOps

    with Image.open(img_path) as raw:
        try:
            im = ImageOps.exif_transpose(raw)
        except Exception:
            im = raw.copy()
        if im is raw:
            im = raw.copy()
        return im


def gdi_print_image_file(
    printer: str,
    img_path: str,
    copies: int,
    doc_name: str,
    output: str = None,
    fit: bool = True,
    options: dict | None = None,
    eff_orientation: str | None = None,
) -> int:
    im = _load_image_file(img_path)
    return gdi_print_images(
        printer, [im], copies, doc_name, output, fit,
        options=options, eff_orientation=eff_orientation,
    )


# ----------------------------------------------------------------- PDF
def _pdf_to_images(
    pdf_path: str,
    dpi: int = 300,
    grayscale: bool = False,
    page_indices: list[int] | None = None,
) -> list:
    """PDF → 位图列表 (PyMuPDF; 未安装时抛 ImportError)。"""
    try:
        import pymupdf
    except ImportError:
        raise ImportError('PyMuPDF 未安装')
    from PIL import Image

    imgs = []
    cs = pymupdf.csGRAY if grayscale else pymupdf.csRGB
    mode = 'L' if grayscale else 'RGB'
    doc = pymupdf.open(pdf_path)
    try:
        indices = range(len(doc)) if page_indices is None else page_indices
        for idx in indices:
            if 0 <= idx < len(doc):
                pix = doc[idx].get_pixmap(dpi=dpi, colorspace=cs, alpha=False)
                img = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                imgs.append(img)
    finally:
        doc.close()
    return imgs


def _gdi_print_pdf_streaming(
    printer: str,
    pdf_path: str,
    doc_name: str,
    output: str | None,
    norm: dict,
    doc_kind: str = 'pdf',
    rotation: int = 0,
) -> tuple[int, str]:
    """逐页高分辨率渲染并立即输出 PDF 页面，避免 300/600 DPI 整本预渲染撑爆内存。"""
    try:
        import pymupdf
    except ImportError:
        raise ImportError('PyMuPDF 未安装')
    from PIL import Image

    doc = pymupdf.open(pdf_path)
    try:
        sel_idx = parse_page_range(norm['page_range'], len(doc), norm['page_parity'])
        if not sel_idx:
            return 0, 'portrait'
        first_rect = doc[sel_idx[0]].rect
        rw = int(round(first_rect.width))
        rh = int(round(first_rect.height))
        if rotation % 180 == 90:
            rw, rh = rh, rw
        eff_orient, _, _ = resolve_orientation_and_grid(
            1, norm['orientation'], [(rw, rh)],
        )

        dc = _open_printer_dc(printer, norm, eff_orient)
        try:
            page_w, page_h, dev_dpi = _page_metrics(dc)
            render_dpi = min(max(150, norm['print_dpi']), max(300, dev_dpi))
            eff_margin = _effective_margin_mm(norm, doc_kind, is_nup=False)
            grayscale = norm['color_mode'] == 'grayscale'
            cs = pymupdf.csGRAY if grayscale else pymupdf.csRGB
            mode = 'L' if grayscale else 'RGB'

            seq = _build_copy_sequence(sel_idx, norm['copies'], norm['collate'])
            dc.StartDoc(doc_name, output) if output else dc.StartDoc(doc_name)
            doc_started = True
            printed = 0
            last_idx = None
            last_im = None
            try:
                for idx in seq:
                    if idx != last_idx or last_im is None:
                        pix = doc[idx].get_pixmap(dpi=render_dpi, colorspace=cs, alpha=False)
                        im = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
                        last_im = _rotate_pil_cw(im, rotation)
                        last_idx = idx
                    dc.StartPage()
                    _configure_gdi_quality(dc)
                    _draw_image(
                        dc, last_im, page_w, page_h, dev_dpi,
                        scale_mode=norm['scale_mode'],
                        margin_mm=eff_margin,
                        color_mode=norm['color_mode'],
                    )
                    dc.EndPage()
                    printed += 1
                dc.EndDoc()
                doc_started = False
                return printed, eff_orient
            except Exception:
                if doc_started:
                    try:
                        dc.AbortDoc()
                    except Exception:
                        pass
                raise
        finally:
            try:
                dc.DeleteDC()
            except Exception:
                pass
    finally:
        doc.close()


# -------------------------------------------------------------- Office
def _office_to_pdf(path: str, workdir: str) -> str:
    """复用 convert_ops 的 COM 导出逻辑（支持批内 ComOfficeSession 复用）。"""
    from engine import convert_ops

    ext = os.path.splitext(path)[1].lower()
    pdf_path = os.path.join(workdir, 'conv.pdf')
    try:
        convert_ops._office_to_pdf(path, pdf_path)
    except convert_ops._NoOfficeError as exc:
        if '0x80040154' in str(exc):
            raise _NoOfficeError('本机未安装 Office/WPS, 无法直接打印 ' + ext + ' 文档') from exc
        raise _NoOfficeError('Office/WPS 转换失败: ' + str(exc)) from exc
    if not os.path.exists(pdf_path):
        raise _NoOfficeError('Office/WPS 转换失败: 转换未产出文件')
    return pdf_path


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


def _resolve_office_pdf(
    path: str,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, str | None]:
    """解析或转换 Office 文档为 PDF，可选复用预览会话缓存避免反复启动 Office。"""
    key = os.path.normcase(os.path.abspath(path))
    if isinstance(office_pdf_cache, dict):
        cached = office_pdf_cache.get(key)
        if cached and os.path.isfile(cached):
            return cached, None
        if office_cache_dir:
            os.makedirs(office_cache_dir, exist_ok=True)
            sub = tempfile.mkdtemp(prefix='qyprev_', dir=office_cache_dir)
            try:
                pdf_path = _office_to_pdf(path, sub)
            except Exception:
                shutil.rmtree(sub, ignore_errors=True)
                raise
            office_pdf_cache[key] = pdf_path
            return pdf_path, None
    workdir = tempfile.mkdtemp(prefix='qyprint_')
    try:
        pdf_path = _office_to_pdf(path, workdir)
        return pdf_path, workdir
    except Exception:
        shutil.rmtree(workdir, ignore_errors=True)
        raise


def _extract_file_page_images(
    path: str,
    norm: dict,
    printer: str,
    virtual: bool,
    src_dpi: int | None = None,
    canvas_override: tuple[int, int, int] | None = None,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, list, str]:
    """将单个输入文件解析为按页码/奇偶筛选后的 [(PIL.Image, label), ...] 列表。

    返回 (status, items, reason): status 为 'ok' | 'skipped' | 'fail'。
    """
    ext = os.path.splitext(path)[1].lower()
    base = os.path.basename(path)
    render_dpi = int(src_dpi or norm.get('print_dpi', 300) or 300)
    grayscale = norm['color_mode'] == 'grayscale'
    rot = _get_file_rotation(path, norm)

    if ext in IMG_PRINT_EXTS:
        indices = parse_page_range(norm['page_range'], 1, norm['page_parity'])
        if not indices:
            return 'skipped', [], '按页码范围/奇偶页筛选后无可打印页面'
        im = _rotate_pil_cw(_load_image_file(path), rot)
        return 'ok', [(im, base)], ''

    if ext == '.pdf':
        try:
            import pymupdf
        except ImportError:
            raise ImportError('PyMuPDF 未安装')
        doc = pymupdf.open(path)
        try:
            total = len(doc)
        finally:
            doc.close()
        indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
        if not indices:
            return 'skipped', [], '按页码范围/奇偶页筛选后无可打印页面'
        sel_imgs = _pdf_to_images(path, dpi=render_dpi, grayscale=grayscale, page_indices=indices)
        items = [
            (_rotate_pil_cw(im, rot), base if total == 1 else f'{base} · 第{idx + 1}页')
            for idx, im in zip(indices, sel_imgs)
        ]
        return 'ok', items, ''

    if ext in OFFICE_EXTS:
        try:
            import pymupdf
        except ImportError:
            raise ImportError('PyMuPDF 未安装')
        pdf_path, tmp_workdir = _resolve_office_pdf(path, office_pdf_cache, office_cache_dir)
        try:
            doc = pymupdf.open(pdf_path)
            try:
                total = len(doc)
            finally:
                doc.close()
            indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
            if not indices:
                return 'skipped', [], '按页码范围/奇偶页筛选后无可打印页面'
            sel_imgs = _pdf_to_images(pdf_path, dpi=render_dpi, grayscale=grayscale, page_indices=indices)
            items = [
                (_rotate_pil_cw(im, rot), base if total == 1 else f'{base} · 第{idx + 1}页')
                for idx, im in zip(indices, sel_imgs)
            ]
            return 'ok', items, ''
        finally:
            if tmp_workdir:
                shutil.rmtree(tmp_workdir, ignore_errors=True)

    if ext in TXT_EXTS:
        text = read_text_auto(path)
        if not text.strip():
            return 'skipped', [], '空文件不打印'
        if canvas_override is not None:
            cw, ch, cdpi = canvas_override
        else:
            est_orient, _, _ = resolve_orientation_and_grid(
                norm['pages_per_sheet'], norm['orientation'], (),
            )
            cw, ch, cdpi = _probe_dc_canvas(printer, norm, est_orient)
        is_nup = norm['pages_per_sheet'] > 1 or norm['draw_border'] or norm['print_label']
        eff_margin = _effective_margin_mm(norm, 'text', is_nup=is_nup)
        raw_imgs = _render_text_to_images(
            text, cw, ch, cdpi,
            margin_mm=eff_margin,
            font_pt=norm['text_font_size'],
        )
        total = len(raw_imgs)
        indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
        if not indices:
            return 'skipped', [], '按页码范围/奇偶页筛选后无可打印页面'
        items = [
            (_rotate_pil_cw(raw_imgs[idx], rot), base if total == 1 else f'{base} · 第{idx + 1}页')
            for idx in indices
        ]
        return 'ok', items, ''

    return 'skipped', [], f'不支持的打印类型 {ext}'


# ---------------------------------------------------------------- 路由
def print_file(path: str, options: dict) -> FileResult:
    """批量打印单文件路由: (path, options) -> FileResult。"""
    printer = (options.get('printer') or '').strip()
    if not printer or printer.startswith('未检测到'):
        return FileResult(path, 'fail', '未选择可用打印机')
    if printer not in list_printers():
        return FileResult(path, 'fail', '打印机不可用或已断开: ' + printer)

    norm = normalize_print_options(options)
    try:
        parse_page_range(norm['page_range'], 10000, norm['page_parity'])
    except ValueError as exc:
        return FileResult(path, 'fail', '页码范围设置错误: ' + str(exc))

    copies = norm['copies']
    ext = os.path.splitext(path)[1].lower()
    doc_name = os.path.basename(path)
    virtual = is_virtual_pdf_printer(printer)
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
        # N 合 1 或启用了裁剪线 / 文件名格标: 统一渲染后拼版出纸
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
            cw, ch, cdpi = _probe_dc_canvas(printer, norm, eff_orient)
            if ext in ('.pdf',) or ext in OFFICE_EXTS:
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
            pages = gdi_print_images(
                printer, sheets, copies, doc_name, output,
                options=norm, eff_orientation=eff_orient, precomposed=True,
            )
            style_tag = _style_summary(norm, eff_orient)
            detail = f'[{style_tag}] {len(items)} 逻辑页 → {pages} 张纸 ({copies} 份)'
            return FileResult(path, 'ok', detail + f' → {printer}', output or '')

        # 标准 1 合 1 逐文件路由
        if ext in IMG_PRINT_EXTS:
            im = _rotate_pil_cw(_load_image_file(path), file_rot)
            sel = parse_page_range(norm['page_range'], 1, norm['page_parity'])
            if not sel:
                return FileResult(path, 'skipped', '按页码范围/奇偶页筛选后无可打印页面')
            eff_orient, _, _ = resolve_orientation_and_grid(1, norm['orientation'], [im.size])
            pages = gdi_print_images(
                printer, [im], copies, doc_name, output,
                fit=norm['fit_page'], options=norm, eff_orientation=eff_orient, doc_kind='image',
            )
            detail = f'[{_style_summary(norm, eff_orient)}] 已打印 {pages} 页 ({copies} 份)'
        elif ext == '.pdf':
            try:
                pages, eff_orient = _gdi_print_pdf_streaming(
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
                pdf_path = _office_to_pdf(path, workdir)
                pages, eff_orient = _gdi_print_pdf_streaming(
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
            pages = gdi_print_text(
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
    clean_paths = [p for p in (paths or ()) if p and os.path.exists(p)]
    lead = clean_paths[0] if clean_paths else (paths[0] if paths else '')
    if not clean_paths:
        return FileResult(lead, 'fail', '没有可打印的有效文件')

    printer = (options.get('printer') or '').strip()
    if not printer or printer.startswith('未检测到'):
        return FileResult(lead, 'fail', '未选择可用打印机')
    if printer not in list_printers():
        return FileResult(lead, 'fail', '打印机不可用或已断开: ' + printer)

    norm = normalize_print_options(options)
    try:
        parse_page_range(norm['page_range'], 10000, norm['page_parity'])
    except ValueError as exc:
        return FileResult(lead, 'fail', '页码范围设置错误: ' + str(exc))

    virtual = is_virtual_pdf_printer(printer)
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
    cw, ch, cdpi = _probe_dc_canvas(printer, norm, eff_orient)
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
        pages = gdi_print_images(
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


def _probe_preview_image_size(path: str, rotation: int) -> tuple[int, int] | None:
    try:
        from PIL import Image

        with Image.open(path) as raw:
            w, h = raw.size
            try:
                if raw.getexif().get(274) in (5, 6, 7, 8):
                    w, h = h, w
            except Exception:
                pass
        if rotation % 180 == 90:
            w, h = h, w
        return max(1, int(w)), max(1, int(h))
    except Exception:
        return None


def _extract_file_preview_pages(
    path: str,
    norm: dict,
    src_dpi: int,
    max_items: int | None = None,
    text_canvas: tuple[int, int, int] | None = None,
    office_pdf_cache: dict[str, str] | None = None,
    office_cache_dir: str | None = None,
) -> tuple[str, list, int, list[tuple[int, int]], str]:
    """为打印内容预览解析单个文件：支持限量光栅化，同时返回精确筛选页数。

    返回 (status, items, total_pages, sample_sizes, reason)。
    """
    ext = os.path.splitext(path)[1].lower()
    base = os.path.basename(path)
    grayscale = norm['color_mode'] == 'grayscale'
    rot = _get_file_rotation(path, norm)
    limit = None if max_items is None else max(0, int(max_items))

    if ext in IMG_PRINT_EXTS:
        indices = parse_page_range(norm['page_range'], 1, norm['page_parity'])
        if not indices:
            return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
        if limit == 0:
            sz = _probe_preview_image_size(path, rot)
            return 'ok', [], 1, [sz] if sz else [], ''
        im = _rotate_pil_cw(_load_image_file(path), rot)
        return 'ok', [(im, base)], 1, [im.size], ''

    if ext == '.pdf':
        try:
            import pymupdf
        except ImportError:
            raise ImportError('PyMuPDF 未安装')
        doc = pymupdf.open(path)
        try:
            total = len(doc)
            indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
            if not indices:
                return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
            r0 = doc[indices[0]].rect
            rw, rh = max(1, int(round(r0.width))), max(1, int(round(r0.height)))
            if rot % 180 == 90:
                rw, rh = rh, rw
        finally:
            doc.close()
        take = indices if limit is None else indices[:limit]
        if not take:
            return 'ok', [], len(indices), [(rw, rh)], ''
        sel_imgs = _pdf_to_images(path, dpi=src_dpi, grayscale=grayscale, page_indices=take)
        items = [
            (_rotate_pil_cw(im, rot), base if total == 1 else f'{base} · 第{idx + 1}页')
            for idx, im in zip(take, sel_imgs)
        ]
        return 'ok', items, len(indices), [im.size for im, _ in items] or [(rw, rh)], ''

    if ext in OFFICE_EXTS:
        try:
            import pymupdf
        except ImportError:
            raise ImportError('PyMuPDF 未安装')
        key = os.path.normcase(os.path.abspath(path))
        cached_hit = isinstance(office_pdf_cache, dict) and os.path.isfile(office_pdf_cache.get(key, '') or '')
        if limit == 0 and not cached_hit:
            return 'ok', [], 1, [], '待加载（点击“加载全部”统计完整页数）'
        pdf_path, tmp_workdir = _resolve_office_pdf(path, office_pdf_cache, office_cache_dir)
        try:
            doc = pymupdf.open(pdf_path)
            try:
                total = len(doc)
                indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
                if not indices:
                    return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
                r0 = doc[indices[0]].rect
                rw, rh = max(1, int(round(r0.width))), max(1, int(round(r0.height)))
                if rot % 180 == 90:
                    rw, rh = rh, rw
            finally:
                doc.close()
            take = indices if limit is None else indices[:limit]
            if not take:
                return 'ok', [], len(indices), [(rw, rh)], ''
            sel_imgs = _pdf_to_images(pdf_path, dpi=src_dpi, grayscale=grayscale, page_indices=take)
            items = [
                (_rotate_pil_cw(im, rot), base if total == 1 else f'{base} · 第{idx + 1}页')
                for idx, im in zip(take, sel_imgs)
            ]
            return 'ok', items, len(indices), [im.size for im, _ in items] or [(rw, rh)], ''
        finally:
            if tmp_workdir:
                shutil.rmtree(tmp_workdir, ignore_errors=True)

    if ext in TXT_EXTS:
        text = read_text_auto(path)
        if not text.strip():
            return 'skipped', [], 0, [], '空文件不打印'
        if text_canvas is not None:
            cw, ch, cdpi = text_canvas
        else:
            est_orient, _, _ = resolve_orientation_and_grid(
                norm['pages_per_sheet'], norm['orientation'], (),
            )
            cw, ch, _ = _virtual_paper_canvas(norm, est_orient, src_dpi)
            cdpi = src_dpi
        is_nup = norm['pages_per_sheet'] > 1 or norm['draw_border'] or norm['print_label']
        eff_margin = _effective_margin_mm(norm, 'text', is_nup=is_nup)
        raw_imgs = _render_text_to_images(
            text, cw, ch, cdpi,
            margin_mm=eff_margin,
            font_pt=norm['text_font_size'],
        )
        total = len(raw_imgs)
        indices = parse_page_range(norm['page_range'], total, norm['page_parity'])
        if not indices:
            return 'skipped', [], 0, [], '按页码范围/奇偶页筛选后无可打印页面'
        take = indices if limit is None else indices[:limit]
        items = [
            (_rotate_pil_cw(raw_imgs[idx], rot), base if total == 1 else f'{base} · 第{idx + 1}页')
            for idx in take
        ]
        sample_size = _rotate_pil_cw(raw_imgs[indices[0]], rot).size if not items else items[0][0].size
        return 'ok', items, len(indices), [sample_size], ''

    return 'skipped', [], 0, [], f'不支持的打印类型 {ext}'


def _chunk_sources(chunk: list[tuple]) -> list[str]:
    seen = []
    for _im, label in chunk:
        name = str(label or '').split(' · 第')[0].strip()
        if name and name not in seen:
            seen.append(name)
    return seen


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
                    err = f'{base}: {exc}'
                    warnings.append(err)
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
                elif st == 'skipped':
                    warnings.append(f'{base}: {msg}')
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

        # per_file 模式：每个文件独立成纸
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
