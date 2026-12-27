# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 批量打印功能页。

支持丰富的打印样式与拼版排版：
- 纸张方向（纵向/横向/自动）与纸张尺寸（A4/A3/A5/B5/Letter）
- N 合 1 拼版（1/2/4/6/9 合 1）与「多文件合并排进同一张纸」模式
- 可选裁剪分隔线与格底文件名/页码小字
- 双面打印（长边/短边）、色彩模式（彩色/黑白灰度）
- 缩放模式（适应页面/铺满填充/原始尺寸）与页边距预设
- 页码范围、奇偶页筛选、逐份/逐页排序与纯文本字号
- 实时可视化排版示意图 + 虚拟打印机（Microsoft Print to PDF）静默输出
"""
from __future__ import annotations

import os

from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QFont, QGuiApplication, QPainter, QPen
from PySide6.QtWidgets import (
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from app import icons
from app.pages.base import (
    FunctionPage,
    install_scroll_wheel_guard,
    make_combo as _combo,
)
from engine.print_ops import (
    IMG_PRINT_EXTS,
    OFFICE_EXTS,
    PAPER_MM_MAP,
    normalize_print_options,
    parse_page_range,
    print_files_combined,
    resolve_orientation_and_grid,
)
from engine.ops import TXT_EXTS

ORIENT_OPTIONS = (
    ('纵向（竖版）', 'portrait'),
    ('横向（横版）', 'landscape'),
    ('自动（按内容宽窄）', 'auto'),
)
PAPER_OPTIONS = (
    ('跟随打印机默认', 'default'),
    ('A4 (210×297mm)', 'A4'),
    ('A3 (297×420mm)', 'A3'),
    ('A5 (148×210mm)', 'A5'),
    ('B5 (182×257mm)', 'B5'),
    ('Letter (216×279mm)', 'Letter'),
)
NUP_OPTIONS = (
    ('1 合 1（常规单页）', 1),
    ('2 合 1（1张打2页）', 2),
    ('4 合 1（2×2 网格）', 4),
    ('6 合 1（2×3 网格）', 6),
    ('9 合 1（3×3 网格）', 9),
)
COMBINE_OPTIONS = (
    ('单文件分别打印（每文件另起新纸）', 'per_file'),
    ('多文件合并拼版（不同文件排进同一张纸）', 'across_files'),
)
DUPLEX_OPTIONS = (
    ('单面打印', 'simplex'),
    ('双面（长边翻页 · 书籍式）', 'long_edge'),
    ('双面（短边翻页 · 日历式）', 'short_edge'),
)
COLOR_OPTIONS = (
    ('彩色（默认）', 'color'),
    ('黑白 / 灰度（省彩墨）', 'grayscale'),
)
SCALE_OPTIONS = (
    ('适应页面（完整不裁切）', 'fit'),
    ('铺满填充（居中裁切无白边）', 'fill'),
    ('原始尺寸（100% 不缩放）', 'actual'),
)
DPI_OPTIONS = (
    ('高清 300 DPI（推荐，清晰流畅）', 300),
    ('超清 600 DPI（矢量级锐利，适合发票/小字）', 600),
    ('快速 200 DPI（大批量草稿）', 200),
)
MARGIN_OPTIONS = (
    ('自动（文档原边距 · 图片/拼版留边距）', 'auto'),
    ('标准 (10mm)', 10.0),
    ('窄边距 (5mm)', 5.0),
    ('宽边距 (18mm)', 18.0),
    ('无边距 (0mm)', 0.0),
)
PARITY_OPTIONS = (
    ('全部页面', 'all'),
    ('仅奇数页', 'odd'),
    ('仅偶数页', 'even'),
)


def _lookup(pairs, display: str, default):
    for label, val in pairs:
        if label == display:
            return val
    return default


class _PrintLayoutPreview(QFrame):
    """实时绘制当前打印样式与拼版效果的缩略示意图卡片。"""

    def __init__(self, page: PrintPage, parent: QWidget | None = None):
        super().__init__(parent)
        self._page = page
        self._opts: dict = normalize_print_options({})
        self.setObjectName('printLayoutPreview')
        self.setProperty('subtleCard', True)
        self.setMinimumHeight(108)

        row = QHBoxLayout(self)
        row.setContentsMargins(14, 10, 14, 10)
        row.setSpacing(14)

        self._canvas_spacer = QWidget(self)
        self._canvas_spacer.setFixedSize(112, 86)
        row.addWidget(self._canvas_spacer, 0, Qt.AlignVCenter)

        text_col = QVBoxLayout()
        text_col.setContentsMargins(0, 0, 0, 0)
        text_col.setSpacing(4)
        self.title_lbl = QLabel('', self)
        self.title_lbl.setProperty('role', 'section')
        self.detail_lbl = QLabel('', self)
        self.detail_lbl.setProperty('role', 'muted')
        self.detail_lbl.setWordWrap(True)
        self.extra_lbl = QLabel('', self)
        self.extra_lbl.setProperty('role', 'muted')
        self.extra_lbl.setWordWrap(True)
        text_col.addStretch(1)
        text_col.addWidget(self.title_lbl)
        text_col.addWidget(self.detail_lbl)
        text_col.addWidget(self.extra_lbl)
        text_col.addStretch(1)
        row.addLayout(text_col, 1)

        th = getattr(self._page.main, 'theme', None)
        clr = getattr(th, 'ACCENT_BRIGHT', '#0F6B6B') if th else '#0F6B6B'
        self.open_preview_btn = QPushButton('内容预览与调序', self)
        self.open_preview_btn.setObjectName('printOpenPreviewCardBtn')
        self.open_preview_btn.setProperty('chip', True)
        self.open_preview_btn.setIcon(icons.get_icon('search', 14, clr))
        self.open_preview_btn.setCursor(Qt.PointingHandCursor)
        self.open_preview_btn.setToolTip('查看真实出纸内容效果、拖动调整文件顺序、旋转单页及导出合并 PDF')
        self.open_preview_btn.clicked.connect(self._page.do_preview)
        row.addWidget(self.open_preview_btn, 0, Qt.AlignVCenter)
        self.set_options(self._opts)

    def set_options(self, opts: dict) -> None:
        self._opts = normalize_print_options(opts)
        norm = self._opts
        eff_orient, cols, rows = resolve_orientation_and_grid(
            norm['pages_per_sheet'], norm['orientation'], (),
        )
        orient_txt = {
            'portrait': '纵向',
            'landscape': '横向',
            'auto': f'自动({"横向" if eff_orient == "landscape" else "纵向"})',
        }.get(norm['orientation'], '纵向')
        paper_txt = '默认纸张' if norm['paper_size'] == 'default' else norm['paper_size']
        nup_txt = f'{norm["pages_per_sheet"]} 合 1 ({cols}×{rows})' if norm['pages_per_sheet'] > 1 else '1 合 1 单页'
        self.title_lbl.setText(f'排版预览：{orient_txt} · {paper_txt} · {nup_txt}')

        comb_txt = '多文件合并排进同一张纸' if norm['combine_mode'] == 'across_files' else '单文件各自独立出纸'
        scale_txt = {'fit': '适应页面', 'fill': '铺满填充', 'actual': '原始尺寸'}[norm['scale_mode']]
        margin_txt = '自动边距' if norm.get('margin_auto', True) else f'边距 {int(norm["margin_mm"])}mm'
        self.detail_lbl.setText(
            f'{comb_txt} · {scale_txt} · {margin_txt} · {norm["print_dpi"]} DPI'
        )

        tags = []
        if norm['color_mode'] == 'grayscale':
            tags.append('黑白灰度')
        if norm['duplex'] == 'long_edge':
            tags.append('双面长边')
        elif norm['duplex'] == 'short_edge':
            tags.append('双面短边')
        if norm['draw_border']:
            tags.append('裁剪分隔线')
        if norm['print_label']:
            tags.append('格底文件名')
        if norm['page_range']:
            tags.append(f'页码 {norm["page_range"]}')
        if norm['page_parity'] == 'odd':
            tags.append('仅奇数页')
        elif norm['page_parity'] == 'even':
            tags.append('仅偶数页')
        tags.append(f'{norm["copies"]} 份 · {"逐份" if norm["collate"] else "逐页"}')
        self.extra_lbl.setText('样式参数：' + ' · '.join(tags))
        self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        th = getattr(self._page.main, 'theme', None)
        accent = QColor(getattr(th, 'ACCENT', '#0F6B6B'))
        accent_soft = QColor(getattr(th, 'ACCENT_SOFT', '#E4F2F0'))
        muted = QColor(getattr(th, 'MUTED', '#6B7774'))
        line_c = QColor(getattr(th, 'LINE', '#DCE2DE'))

        norm = self._opts
        eff_orient, cols, rows = resolve_orientation_and_grid(
            norm['pages_per_sheet'], norm['orientation'], (),
        )
        pw_mm, ph_mm = PAPER_MM_MAP.get(norm['paper_size'], (210.0, 297.0))
        if eff_orient == 'landscape':
            pw_mm, ph_mm = max(pw_mm, ph_mm), min(pw_mm, ph_mm)
        else:
            pw_mm, ph_mm = min(pw_mm, ph_mm), max(pw_mm, ph_mm)

        box = self._canvas_spacer.geometry()
        max_w = max(40.0, box.width() - 8.0)
        max_h = max(40.0, box.height() - 8.0)
        ratio = pw_mm / max(1.0, ph_mm)
        if max_w / max_h > ratio:
            draw_h = max_h
            draw_w = draw_h * ratio
        else:
            draw_w = max_w
            draw_h = draw_w / ratio
        sx = box.left() + (box.width() - draw_w) / 2.0
        sy = box.top() + (box.height() - draw_h) / 2.0

        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)

        # Subtle shadow & crisp white paper sheet
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 22))
        p.drawRoundedRect(QRectF(sx + 2.0, sy + 2.5, draw_w, draw_h), 4.0, 4.0)

        p.setBrush(QColor('#FFFFFF'))
        p.setPen(QPen(line_c, 1.0))
        p.drawRoundedRect(QRectF(sx, sy, draw_w, draw_h), 3.0, 3.0)

        # Inner margin region
        m_ratio = norm['margin_mm'] / max(1.0, min(pw_mm, ph_mm))
        pad = max(2.5, min(draw_w, draw_h) * m_ratio)
        ix, iy = sx + pad, sy + pad
        iw, ih = max(12.0, draw_w - 2.0 * pad), max(12.0, draw_h - 2.0 * pad)
        gap = 3.0 if (cols * rows) > 1 else 0.0
        cw = max(6.0, (iw - (cols - 1) * gap) / cols)
        ch = max(6.0, (ih - (rows - 1) * gap) / rows)

        gray = norm['color_mode'] == 'grayscale'
        multi_palette = [
            QColor('#64748B') if gray else accent,
            QColor('#475569') if gray else QColor('#1D6391'),
            QColor('#94A3B8') if gray else QColor('#9A5B25'),
            QColor('#52525B') if gray else QColor('#2E5E4E'),
        ]
        fill_bg = QColor('#F1F3F3') if gray else QColor(
            accent_soft.red(), accent_soft.green(), accent_soft.blue(), 170,
        )

        f = QFont(self.font())
        f.setPixelSize(max(7, min(11, int(min(cw, ch) * 0.34))))
        f.setWeight(QFont.DemiBold)
        p.setFont(f)

        idx = 0
        for r in range(rows):
            for c in range(cols):
                idx += 1
                rx = ix + c * (cw + gap)
                ry = iy + r * (ch + gap)
                cell_rect = QRectF(rx, ry, cw, ch)
                p.setPen(Qt.NoPen)
                p.setBrush(fill_bg)
                p.drawRoundedRect(cell_rect, 2.0, 2.0)

                if norm['draw_border']:
                    pen = QPen(muted, 1.0, Qt.DashLine)
                    p.setPen(pen)
                    p.setBrush(Qt.NoBrush)
                    p.drawRect(cell_rect)

                # Tile number & simulated lines
                ink = (
                    multi_palette[(idx - 1) % len(multi_palette)]
                    if norm['combine_mode'] == 'across_files'
                    else multi_palette[0]
                )
                p.setPen(ink)
                lbl_area = QRectF(rx + 2, ry + 1, cw - 4, ch - (5 if norm['print_label'] else 2))
                p.drawText(lbl_area, Qt.AlignCenter, str(idx))

                if norm['print_label'] and ch > 10:
                    p.setPen(Qt.NoPen)
                    p.setBrush(QColor(muted.red(), muted.green(), muted.blue(), 145))
                    bar_w = max(4.0, cw * 0.62)
                    p.drawRoundedRect(
                        QRectF(rx + (cw - bar_w) / 2.0, ry + ch - 4.0, bar_w, 2.0),
                        1.0, 1.0,
                    )
        p.end()


class PrintPage(FunctionPage):
    title = '批量打印'
    kind = 'print'
    MODIFIES_SOURCE = False     # 打印不改动源文件
    desc = ('把图片/文本/PDF/Office 文档批量送到打印机，支持横竖方向、A3/A4/A5 纸张、'
            '多文件/多页 N 合 1 拼版、裁剪分隔线、双面、黑白省墨及页码筛选。\n'
            '虚拟测试: 选择「Microsoft Print to PDF」并填写输出目录，'
            '即可先生成 PDF 核对排版，不耗纸张。')
    OPS = ('批量打印',)
    OP_FIELDS = {}
    ALWAYS_VISIBLE = (
        'printer',
        'orientation',
        'paper_size',
        'pages_per_sheet',
        'combine_mode',
        'draw_border',
        'print_label',
        'duplex',
        'print_dpi',
        'color_mode',
        'scale_mode',
        'margin_mode',
        'page_range',
        'page_parity',
        'copies',
        'collate',
        'text_font_size',
        'pdf_out_dir',
    )
    REQUIRED_FIELDS = {'批量打印': (('printer', '打印机'),)}
    EXPECTED_EXTS = ()

    def _build_ui(self):
        super()._build_ui()
        if hasattr(self, 'preview_btn'):
            self.preview_btn.setText('内容预览与调序')
            self.preview_btn.setToolTip('打开所见即所得打印内容预览、文件排序与样式微调')

    def build_options(self, form):
        self._file_rotations: dict[str, int] = {}
        self._syncing_preview = False
        self._field(form, 'op', '操作', _combo(self.OPS))

        # 实时排版预览卡片
        self._layout_preview = _PrintLayoutPreview(self, self._form_box)
        form.addRow('版式预览', self._layout_preview)

        # 打印机 + 刷新按钮合并为紧凑单行
        p_row = QWidget(self._form_box)
        ph = QHBoxLayout(p_row)
        ph.setContentsMargins(0, 0, 0, 0)
        ph.setSpacing(8)
        cb = _combo(())
        rb = QPushButton('刷新列表', p_row)
        rb.clicked.connect(self._reload_printers)
        ph.addWidget(cb, 1)
        ph.addWidget(rb)
        self._widgets['printer'] = cb
        self._field_rows['printer'] = p_row
        form.addRow('打印机', p_row)

        self._field(form, 'orientation', '纸张方向', _combo([k for k, _ in ORIENT_OPTIONS]))
        self._field(form, 'paper_size', '纸张尺寸', _combo([k for k, _ in PAPER_OPTIONS]))
        self._field(form, 'pages_per_sheet', '每张纸版数', _combo([k for k, _ in NUP_OPTIONS]))
        self._field(form, 'combine_mode', '合并方式', _combo([k for k, _ in COMBINE_OPTIONS]))

        # 拼版辅件(裁剪线 + 格底文件名)
        flag_row = QWidget(self._form_box)
        fh = QHBoxLayout(flag_row)
        fh.setContentsMargins(0, 0, 0, 0)
        fh.setSpacing(14)
        border_cb = QCheckBox('打印裁剪分隔线', flag_row)
        border_cb.setToolTip('在每个拼版格子周围绘制浅灰虚线裁切参考边框')
        label_cb = QCheckBox('每格底部印文件名/页码', flag_row)
        label_cb.setToolTip('多文件或长文档拼版时，在每格下方标注源文件名与页码')
        fh.addWidget(border_cb)
        fh.addWidget(label_cb)
        fh.addStretch(1)
        self._widgets['draw_border'] = border_cb
        self._widgets['print_label'] = label_cb
        self._field_rows['draw_border'] = flag_row
        self._field_rows['print_label'] = flag_row
        form.addRow('拼版辅件', flag_row)

        self._field(form, 'duplex', '双面打印', _combo([k for k, _ in DUPLEX_OPTIONS]))
        self._field(form, 'print_dpi', '打印清晰度', _combo([k for k, _ in DPI_OPTIONS]))
        self._adv_toggle_btn = QPushButton('高级打印选项（色彩/缩放/边距/页码/份数/纯文本字号）', self._form_box)
        self._adv_toggle_btn.setObjectName('printAdvToggleBtn')
        self._adv_toggle_btn.setProperty('chip', True)
        self._adv_toggle_btn.setCheckable(True)
        self._adv_toggle_btn.setChecked(False)
        self._adv_toggle_btn.setCursor(Qt.PointingHandCursor)
        self._adv_toggle_btn.toggled.connect(self._sync_print_visibility)
        form.addRow('', self._adv_toggle_btn)

        self._adv_attrs = (
            'color_mode', 'scale_mode', 'margin_mode', 'page_range',
            'page_parity', 'copies', 'collate', 'text_font_size',
        )
        self._field(form, 'color_mode', '色彩模式', _combo([k for k, _ in COLOR_OPTIONS]))
        self._field(form, 'scale_mode', '缩放方式', _combo([k for k, _ in SCALE_OPTIONS]))
        self._field(form, 'margin_mode', '页边距', _combo([k for k, _ in MARGIN_OPTIONS]))

        rng = QLineEdit()
        rng.setPlaceholderText('留空=全部页，如 1 或 1-3, 5')
        rng.setToolTip('支持单页（如 1）、连续区间（1-3）及逗号组合（1-2, 5）')
        self._field(form, 'page_range', '页码范围', rng)
        self._field(form, 'page_parity', '奇偶页', _combo([k for k, _ in PARITY_OPTIONS]))

        # 打印份数 + 逐份打印复选框
        c_row = QWidget(self._form_box)
        ch = QHBoxLayout(c_row)
        ch.setContentsMargins(0, 0, 0, 0)
        ch.setSpacing(14)
        cp = QSpinBox(c_row)
        cp.setRange(1, 99)
        cp.setValue(1)
        cp.setToolTip('每个打印作业输出的份数')
        install_scroll_wheel_guard(cp)
        collate_cb = QCheckBox('逐份打印 (1-2-3, 1-2-3)', c_row)
        collate_cb.setChecked(True)
        collate_cb.setToolTip('取消勾选则为逐页连打 (1-1, 2-2)')
        ch.addWidget(cp)
        ch.addWidget(collate_cb)
        ch.addStretch(1)
        self._widgets['copies'] = cp
        self._widgets['collate'] = collate_cb
        self._field_rows['copies'] = c_row
        self._field_rows['collate'] = c_row
        form.addRow('打印份数', c_row)

        tfs = QSpinBox()
        tfs.setRange(8, 20)
        tfs.setValue(11)
        tfs.setSuffix(' pt')
        tfs.setToolTip('打印 TXT / Markdown / 日志等纯文本文件时的正文字号')
        self._field(form, 'text_font_size', '纯文本字号', tfs)

        self._dir_field(
            form, 'pdf_out_dir', 'PDF 输出目录',
            placeholder='仅虚拟打印机(Print to PDF)生效: PDF 输出目录',
            btn_text='选输出目录', slot=self._pick_out,
        )
        info = QLabel(
            '类型路由: 图片/文本 → GDI 打印 · PDF → 内置渲染 · '
            'Office(doc/xls/ppt) → 本机转 PDF 后打印（选择多文件合并拼版时所有文件排入同一组纸）'
        )
        info.setWordWrap(True)
        info.setStyleSheet(f'color:{self.main.theme.MUTED};font-size:12px;')
        form.addRow('', info)

        self._wire_preview_signals()
        self._reload_printers()
        self._sync_print_visibility()
        self._update_layout_preview()

    def _sync_print_visibility(self, *_args):
        nup_w = self._widgets.get('pages_per_sheet')
        nup = _lookup(NUP_OPTIONS, nup_w.currentText(), 1) if nup_w is not None else 1
        is_nup = nup > 1
        for attr in ('combine_mode', 'draw_border', 'print_label'):
            self._set_row_visible(attr, is_nup)
        adv_open = bool(getattr(self, '_adv_toggle_btn', None) and self._adv_toggle_btn.isChecked())
        for attr in getattr(self, '_adv_attrs', ()):
            self._set_row_visible(attr, adv_open)
        try:
            from engine.print_ops import is_virtual_pdf_printer
            pw = self._widgets.get('printer')
            pname = pw.currentText().strip() if pw is not None else ''
            is_pdf = bool(pname and not pname.startswith('未检测到') and is_virtual_pdf_printer(pname))
        except Exception:
            is_pdf = True
        self._set_row_visible('pdf_out_dir', is_pdf)

    def apply_op_fields(self):
        super().apply_op_fields()
        self._sync_print_visibility()

    def _wire_preview_signals(self):
        pw = self._widgets.get('printer')
        if pw is not None and hasattr(pw, 'currentIndexChanged'):
            pw.currentIndexChanged.connect(self._sync_print_visibility)
        npw = self._widgets.get('pages_per_sheet')
        if npw is not None and hasattr(npw, 'currentIndexChanged'):
            npw.currentIndexChanged.connect(self._sync_print_visibility)
        for attr in (
            'orientation',
            'paper_size',
            'pages_per_sheet',
            'combine_mode',
            'duplex',
            'print_dpi',
            'color_mode',
            'scale_mode',
            'margin_mode',
            'page_parity',
        ):
            w = self._widgets.get(attr)
            if w is not None and hasattr(w, 'currentIndexChanged'):
                w.currentIndexChanged.connect(self._update_layout_preview)
        for attr in ('draw_border', 'print_label', 'collate'):
            w = self._widgets.get(attr)
            if w is not None and hasattr(w, 'toggled'):
                w.toggled.connect(self._update_layout_preview)
        for attr in ('copies', 'text_font_size'):
            w = self._widgets.get(attr)
            if w is not None and hasattr(w, 'valueChanged'):
                w.valueChanged.connect(self._update_layout_preview)
        rng = self._widgets.get('page_range')
        if rng is not None:
            rng.textChanged.connect(self._update_layout_preview)

    def _update_layout_preview(self, *_args):
        if getattr(self, '_syncing_preview', False):
            return
        preview = getattr(self, '_layout_preview', None)
        if preview is not None:
            preview.set_options(self.collect_options())

    def refresh_theme_icons(self):
        super().refresh_theme_icons()
        if hasattr(self, '_layout_preview'):
            if hasattr(self._layout_preview, 'open_preview_btn'):
                th = getattr(self.main, 'theme', None)
                clr = getattr(th, 'ACCENT_BRIGHT', '#0F6B6B') if th else '#0F6B6B'
                self._layout_preview.open_preview_btn.setIcon(icons.get_icon('search', 14, clr))
            self._layout_preview.update()

    def _reload_printers(self):
        from engine.print_ops import default_printer, list_printers
        cb = self._widgets['printer']
        # 必须在 clear() 之前读: clear() 会把 currentText 清成 '',
        # 之后再读就取不到用户原来的选择(刷新后选择被重置)
        cur = cb.currentText()
        cb.clear()
        ps = list_printers()
        if ps:
            cb.addItems(ps)
            d = default_printer()
            if cur in ps:
                cb.setCurrentText(cur)
            elif d in ps:
                cb.setCurrentText(d)
        else:
            cb.addItem('未检测到打印机')

    def _pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择 PDF 输出目录')
        if d:
            self._widgets['pdf_out_dir'].setText(d)

    def collect_options(self):
        printer = self._widgets['printer'].currentText()
        if printer.startswith('未检测到'):
            printer = ''
        scale_mode = _lookup(SCALE_OPTIONS, self._widgets['scale_mode'].currentText(), 'fit')
        return {
            'printer': printer,
            'orientation': _lookup(ORIENT_OPTIONS, self._widgets['orientation'].currentText(), 'portrait'),
            'paper_size': _lookup(PAPER_OPTIONS, self._widgets['paper_size'].currentText(), 'default'),
            'pages_per_sheet': _lookup(NUP_OPTIONS, self._widgets['pages_per_sheet'].currentText(), 1),
            'combine_mode': _lookup(COMBINE_OPTIONS, self._widgets['combine_mode'].currentText(), 'per_file'),
            'draw_border': self._widgets['draw_border'].isChecked(),
            'print_label': self._widgets['print_label'].isChecked(),
            'duplex': _lookup(DUPLEX_OPTIONS, self._widgets['duplex'].currentText(), 'simplex'),
            'print_dpi': _lookup(DPI_OPTIONS, self._widgets['print_dpi'].currentText(), 300),
            'color_mode': _lookup(COLOR_OPTIONS, self._widgets['color_mode'].currentText(), 'color'),
            'scale_mode': scale_mode,
            'fit_page': scale_mode != 'actual',
            'margin_mm': _lookup(MARGIN_OPTIONS, self._widgets['margin_mode'].currentText(), 'auto'),
            'page_range': self._widgets['page_range'].text().strip(),
            'page_parity': _lookup(PARITY_OPTIONS, self._widgets['page_parity'].currentText(), 'all'),
            'copies': self._widgets['copies'].value(),
            'collate': self._widgets['collate'].isChecked(),
            'text_font_size': self._widgets['text_font_size'].value(),
            'pdf_out_dir': self._widgets['pdf_out_dir'].text().strip(),
            'file_rotations': dict(getattr(self, '_file_rotations', {})),
            'op_name': '批量打印',
        }

    def apply_options_from_preview(self, opts: dict) -> None:
        """从预览窗口同步样式调整到当前表单并刷新排版卡片。"""
        norm = normalize_print_options(opts)
        mapping = (
            ('orientation', ORIENT_OPTIONS, norm['orientation']),
            ('paper_size', PAPER_OPTIONS, norm['paper_size']),
            ('pages_per_sheet', NUP_OPTIONS, norm['pages_per_sheet']),
            ('combine_mode', COMBINE_OPTIONS, norm['combine_mode']),
            ('scale_mode', SCALE_OPTIONS, norm['scale_mode']),
            ('margin_mode', MARGIN_OPTIONS, 'auto' if norm.get('margin_auto', True) else norm['margin_mm']),
            ('color_mode', COLOR_OPTIONS, norm['color_mode']),
            ('page_parity', PARITY_OPTIONS, norm['page_parity']),
        )
        self._syncing_preview = True
        try:
            for attr, pairs, val in mapping:
                cb = self._widgets.get(attr)
                if cb is None:
                    continue
                label = next((lbl for lbl, v in pairs if v == val), None)
                if label is not None:
                    pos = cb.findText(label)
                    if pos >= 0:
                        cb.setCurrentIndex(pos)
            if 'draw_border' in self._widgets:
                self._widgets['draw_border'].setChecked(bool(norm['draw_border']))
            if 'print_label' in self._widgets:
                self._widgets['print_label'].setChecked(bool(norm['print_label']))
            if 'page_range' in self._widgets:
                self._widgets['page_range'].setText(norm['page_range'])
            if 'text_font_size' in self._widgets:
                self._widgets['text_font_size'].setValue(int(norm['text_font_size']))
        finally:
            self._syncing_preview = False
        self._update_layout_preview()

    def apply_queue_changes(self, ordered_files: list[str], rotations: dict[str, int]) -> None:
        """从预览窗口同步调整后的文件顺序、移除项与逐文件旋转角度。"""
        cleaned_rot: dict[str, int] = {}
        for k, v in (rotations or {}).items():
            if not k:
                continue
            try:
                deg = (round(float(v) / 90.0) * 90) % 360
            except Exception:
                continue
            if deg:
                cleaned_rot[os.path.normcase(os.path.abspath(str(k)))] = deg
        self._file_rotations = cleaned_rot

        clean_list = [str(p) for p in (ordered_files or ()) if p]
        if clean_list != self.current_files():
            self._excluded_selection = ('', set())
            self._files_immediate = True
            try:
                self.file_edit.setText('||'.join(clean_list))
            finally:
                self._files_immediate = False
            self._refresh_file_stats()
        elif self.expand_btn.isChecked():
            self._refresh_file_list()

    def _file_rotation_deg(self, path: str) -> int:
        key = os.path.normcase(os.path.abspath(path))
        return int(getattr(self, '_file_rotations', {}).get(key, 0) or 0)

    def _refresh_file_list(self, files=None):
        self.file_list.clear()
        if files is None:
            try:
                files = self.current_files()
            except Exception:
                files = []
        for idx, f in enumerate(files, 1):
            try:
                size = os.path.getsize(f)
                text = f'{idx}. {os.path.basename(f)}   ({size / 1024:.0f} KB)'
            except OSError:
                text = f'{idx}. {os.path.basename(f)}'
            rot = self._file_rotation_deg(f)
            if rot:
                text += f'  [旋转{rot}°]'
            item = QListWidgetItem(text)
            item.setToolTip(f)
            self.file_list.addItem(item)

    def _reorder_single_file(self, path: str, delta: int):
        files = self.current_files()
        target = os.path.normcase(os.path.abspath(path))
        idx = next((i for i, p in enumerate(files) if os.path.normcase(os.path.abspath(p)) == target), -1)
        if idx < 0:
            return
        new_idx = idx + delta
        if not (0 <= new_idx < len(files)):
            return
        files[idx], files[new_idx] = files[new_idx], files[idx]
        self.apply_queue_changes(files, getattr(self, '_file_rotations', {}))
        if 0 <= new_idx < self.file_list.count():
            self.file_list.setCurrentRow(new_idx)

    def _rotate_single_file(self, path: str):
        key = os.path.normcase(os.path.abspath(path))
        rot_map = dict(getattr(self, '_file_rotations', {}))
        nxt = (rot_map.get(key, 0) + 90) % 360
        if nxt:
            rot_map[key] = nxt
        else:
            rot_map.pop(key, None)
        self._file_rotations = rot_map
        if self.expand_btn.isChecked():
            cur = self.file_list.currentRow()
            self._refresh_file_list()
            if 0 <= cur < self.file_list.count():
                self.file_list.setCurrentRow(cur)

    def _file_menu(self, pos):
        item = self.file_list.itemAt(pos)
        if not item:
            return
        path = item.toolTip()
        menu = QMenu(self)
        menu.addAction('内容预览与调序…', self.do_preview)
        menu.addAction('上移一位', lambda: self._reorder_single_file(path, -1))
        menu.addAction('下移一位', lambda: self._reorder_single_file(path, 1))
        menu.addAction('顺时针旋转 90°', lambda: self._rotate_single_file(path))
        menu.addSeparator()
        menu.addAction('打开文件', lambda: self.main.open_path(path))
        menu.addAction('打开所在位置', lambda: self.main.open_path(os.path.dirname(path)))
        menu.addAction('复制路径', lambda: QGuiApplication.clipboard().setText(path))
        menu.addSeparator()
        menu.addAction('从本次选择中移除', lambda: self._remove_selected_file(path))
        menu.exec(self.file_list.mapToGlobal(pos))

    def clear_files(self):
        if hasattr(self, '_file_rotations'):
            self._file_rotations.clear()
        super().clear_files()

    def do_preview(self):
        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
            return
        from app.print_preview_dialog import PrintPreviewDialog

        dlg = PrintPreviewDialog(self, files, parent=self)
        dlg.exec()
        if getattr(dlg, 'start_print_requested', False):
            QTimer.singleShot(0, self.do_run)

    def processor(self):
        from engine.print_ops import print_file
        return print_file

    def _reset_params(self):
        if hasattr(self, '_file_rotations'):
            self._file_rotations.clear()
        super()._reset_params()
        try:
            self._widgets['copies'].setValue(1)
            self._widgets['collate'].setChecked(True)
            self._widgets['text_font_size'].setValue(11)
        except Exception:
            pass
        if self.expand_btn.isChecked():
            self._refresh_file_list()
        self._reload_printers()
        self._update_layout_preview()

    def do_run(self):
        options = self.collect_options()
        try:
            parse_page_range(options.get('page_range', ''), 10000, options.get('page_parity', 'all'))
        except ValueError as exc:
            QMessageBox.warning(self, self.main.APP_NAME, '页码范围设置无效：\n' + str(exc))
            return

        if options.get('combine_mode') == 'across_files':
            files = self.current_files()
            if not files:
                QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
                return
            missing = self.validate_required()
            if missing:
                QMessageBox.warning(self, self.main.APP_NAME, '请填写以下参数后再执行：\n' + '、'.join(missing))
                return
            self._autosave_params()
            from engine.core import TaskSpec
            spec = TaskSpec(
                kind=self.kind,
                title=self.title,
                files=files[:1],
                options={**options, 'batch_files': list(files)},
            )
            self._start_worker(spec, lambda _p, opts: print_files_combined(opts.get('batch_files') or [], opts))
            return

        super().do_run()

    def validate_required(self):
        """在基类必填校验之上, 追加"未检测到可用打印机"与"虚拟打印机必须填输出目录"。"""
        missing = list(super().validate_required())
        try:
            from engine.print_ops import is_virtual_pdf_printer
            printer = self._widgets['printer'].currentText().strip()
            if (not printer or printer == '未检测到打印机') and '打印机' not in missing:
                missing.insert(0, '打印机')
            out = self._widgets['pdf_out_dir'].text().strip()
            if printer and printer != '未检测到打印机' and is_virtual_pdf_printer(printer) and not out:
                missing.append('PDF 输出目录(虚拟打印机必填)')
        except Exception:
            pass
        return missing

    def supports_preview(self):
        return True

    def build_preview(self, files, options):
        from engine.print_ops import is_virtual_pdf_printer, list_printers
        norm = normalize_print_options(options)
        printer = options.get('printer', '')
        known = printer in list_printers()

        orient_lbl = {'portrait': '纵向', 'landscape': '横向', 'auto': '自动方向'}[norm['orientation']]
        paper_lbl = '默认纸张' if norm['paper_size'] == 'default' else norm['paper_size']
        tags = [orient_lbl, paper_lbl, f'{norm["pages_per_sheet"]}合1', f'{norm["print_dpi"]}DPI']
        if norm['color_mode'] == 'grayscale':
            tags.append('黑白')
        if norm['duplex'] != 'simplex':
            tags.append('双面')
        if norm['draw_border']:
            tags.append('裁剪线')
        if norm['print_label']:
            tags.append('含文件名')
        if norm['page_range']:
            tags.append(f'页码:{norm["page_range"]}')
        style_tag = '·'.join(tags)

        rows = [('文件', '打印方式与样式')]
        supported = IMG_PRINT_EXTS | OFFICE_EXTS | TXT_EXTS | {'.pdf'}
        printable_count = sum(1 for f in files if os.path.splitext(f)[1].lower() in supported)

        if norm['combine_mode'] == 'across_files':
            est_sheets = (
                f'约 {max(1, (printable_count + norm["pages_per_sheet"] - 1) // norm["pages_per_sheet"])} 张起'
                if printable_count else '0 张'
            )
            tail = '（虚拟打印 → 单个合并 PDF）' if (printer and is_virtual_pdf_printer(printer)) else f' → {printer or "未选打印机"}'
            rows.append((
                f'[合并打印队列 · {len(files)} 个文件]',
                f'跨文件 {norm["pages_per_sheet"]} 合 1 合并出纸（{est_sheets} · {style_tag}）{tail}',
            ))

        for f in files[:100]:
            ext = os.path.splitext(f)[1].lower()
            if ext in IMG_PRINT_EXTS:
                how = f'GDI 图片打印 [{style_tag}]'
            elif ext == '.pdf':
                how = f'PDF 内置渲染直印 [{style_tag}]'
            elif ext in OFFICE_EXTS:
                how = f'本机转 PDF 后直印 [{style_tag}]'
            elif ext in TXT_EXTS:
                how = f'GDI 文本打印 ({norm["text_font_size"]}pt) [{style_tag}]'
            else:
                how = '跳过(不支持的类型)'
            if printer and not known:
                how += ' — 打印机不可用'
            elif printer and is_virtual_pdf_printer(printer) and norm['combine_mode'] != 'across_files':
                how += ' (虚拟打印 → PDF 文件)'
            rows.append((os.path.basename(f), how))
        return rows
