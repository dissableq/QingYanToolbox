# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 所见即所得打印内容预览、实时调样与排布调整对话框。"""
from __future__ import annotations

import os
import shutil
import tempfile
import threading

_DETACHED_PREVIEW_WORKERS: set = set()

from PySide6.QtCore import QPoint, QRectF, QSize, Qt, QThread, QTimer, Signal
from PySide6.QtGui import (
    QColor,
    QIcon,
    QImage,
    QKeySequence,
    QPainter,
    QPen,
    QPixmap,
    QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListView,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from app import icons
from app.pages.base import install_scroll_wheel_guard, make_combo
from engine.print_ops import (
    export_print_sheets_to_pdf,
    normalize_print_options,
    parse_page_range,
    render_print_preview,
)


def _pil_to_qpixmap(im) -> QPixmap:
    if im is None:
        return QPixmap()
    rgb = im if im.mode == 'RGB' else im.convert('RGB')
    w, h = rgb.size
    raw = rgb.tobytes('raw', 'RGB')
    qimg = QImage(raw, w, h, w * 3, QImage.Format_RGB888).copy()
    return QPixmap.fromImage(qimg)


def _norm_path_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(str(path)))


class _PreviewRenderWorker(QThread):
    """后台渲染真实纸张预览（支持防重入取消）。"""

    rendered = Signal(int, dict)
    failed = Signal(int, str)

    def __init__(
        self,
        request_id: int,
        paths: list[str],
        options: dict,
        preview_dpi: int,
        max_sheets: int,
        office_pdf_cache: dict[str, str],
        office_cache_dir: str,
        parent=None,
    ):
        super().__init__(parent)
        self.request_id = int(request_id)
        self.paths = list(paths)
        self.options = dict(options)
        self.preview_dpi = int(preview_dpi)
        self.max_sheets = int(max_sheets)
        self.office_pdf_cache = office_pdf_cache
        self.office_cache_dir = office_cache_dir
        self.cancel_event = threading.Event()

    def run(self):
        try:
            res = render_print_preview(
                self.paths,
                options=self.options,
                preview_dpi=self.preview_dpi,
                max_sheets=self.max_sheets,
                office_pdf_cache=self.office_pdf_cache,
                office_cache_dir=self.office_cache_dir,
                cancel_check=self.cancel_event.is_set,
            )
            if not self.cancel_event.is_set() and not res.get('cancelled'):
                self.rendered.emit(self.request_id, res)
        except Exception as exc:
            if not self.cancel_event.is_set():
                self.failed.emit(self.request_id, str(exc))


class _PaperCanvasWidget(QWidget):
    """居中绘制带柔和投影与清晰纸张边界的物理出纸画布。"""

    def __init__(self, theme=None, parent=None):
        super().__init__(parent)
        self._pixmap: QPixmap | None = None
        self._paper_mm: tuple[float, float] = (210.0, 297.0)
        self._scale_mode = 'fit'
        self._zoom_factor = 1.0
        self._viewport_size = QSize(680, 560)
        self._empty_text = '正在准备预览…'
        self._theme = theme
        self.setMinimumSize(240, 240)

    def set_theme(self, theme) -> None:
        self._theme = theme
        self.update()

    def set_sheet(
        self,
        pixmap: QPixmap | None,
        paper_mm: tuple[float, float] = (210.0, 297.0),
        empty_text: str = '',
    ) -> None:
        self._pixmap = pixmap
        self._paper_mm = paper_mm or (210.0, 297.0)
        self._empty_text = empty_text or ''
        self._recompute_geometry()
        self.update()

    def set_viewport_size(self, sz: QSize) -> None:
        if sz.isValid():
            self._viewport_size = QSize(sz)
            if self._scale_mode == 'fit':
                self._recompute_geometry()
                self.update()

    def set_fit_mode(self) -> None:
        self._scale_mode = 'fit'
        self._recompute_geometry()
        self.update()

    def set_zoom_factor(self, z: float) -> None:
        self._scale_mode = 'manual'
        self._zoom_factor = max(0.35, min(2.5, float(z)))
        self._recompute_geometry()
        self.update()

    def effective_zoom(self) -> float:
        pw_mm, ph_mm = self._paper_mm
        base_w = max(240.0, pw_mm * 96.0 / 25.4)
        base_h = max(240.0, ph_mm * 96.0 / 25.4)
        if self._scale_mode == 'manual':
            return self._zoom_factor
        vw = max(200.0, float(self._viewport_size.width() - 44))
        vh = max(200.0, float(self._viewport_size.height() - 44))
        return max(0.2, min(2.5, min(vw / base_w, vh / base_h)))

    def _paper_draw_size(self) -> tuple[int, int]:
        pw_mm, ph_mm = self._paper_mm
        base_w = max(240.0, pw_mm * 96.0 / 25.4)
        base_h = max(240.0, ph_mm * 96.0 / 25.4)
        z = self.effective_zoom()
        return max(120, round(base_w * z)), max(120, round(base_h * z))

    def _recompute_geometry(self) -> None:
        if self._pixmap is None or self._pixmap.isNull():
            vw = max(320, self._viewport_size.width() - 4)
            vh = max(260, self._viewport_size.height() - 4)
            self.setFixedSize(vw, vh)
            return
        dw, dh = self._paper_draw_size()
        pad = 24
        cw = max(self._viewport_size.width() - 4, dw + pad * 2)
        ch = max(self._viewport_size.height() - 4, dh + pad * 2)
        self.setFixedSize(cw, ch)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.SmoothPixmapTransform, True)

        dark = getattr(self._theme, 'mode', 'light') == 'dark'
        desk_c = QColor('#0C1212') if dark else QColor('#E7ECEA')
        line_c = QColor(getattr(self._theme, 'c', {}).get('LINE2', '#344745' if dark else '#C4CEC9'))
        muted_c = QColor(getattr(self._theme, 'MUTED', '#7A8C88'))
        p.fillRect(self.rect(), desk_c)

        if self._pixmap is None or self._pixmap.isNull():
            p.setPen(muted_c)
            p.drawText(self.rect().adjusted(24, 24, -24, -24), Qt.AlignCenter | Qt.TextWordWrap, self._empty_text)
            p.end()
            return

        dw, dh = self._paper_draw_size()
        sx = (self.width() - dw) / 2.0
        sy = (self.height() - dh) / 2.0

        p.setPen(Qt.NoPen)
        p.setBrush(QColor(0, 0, 0, 56 if dark else 28))
        p.drawRoundedRect(QRectF(sx + 3.0, sy + 4.5, dw, dh), 3.0, 3.0)

        paper_rect = QRectF(sx, sy, dw, dh)
        p.setBrush(QColor('#FFFFFF'))
        p.setPen(Qt.NoPen)
        p.drawRect(paper_rect)

        scaled = self._pixmap.scaled(
            int(round(dw)),
            int(round(dh)),
            Qt.IgnoreAspectRatio,
            Qt.SmoothTransformation,
        )
        p.drawPixmap(QPoint(round(sx), round(sy)), scaled)

        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(line_c, 1.0))
        p.drawRect(paper_rect)
        p.end()


class _PaperScrollArea(QScrollArea):
    """支持鼠标左键拖动平移 + Ctrl+滚轮缩放 + 适应页滚轮翻页的纸张视口。"""

    zoom_step_requested = Signal(int)
    page_step_requested = Signal(int)

    def __init__(self, canvas: _PaperCanvasWidget, parent=None):
        super().__init__(parent)
        self._canvas = canvas
        self._dragging = False
        self._drag_origin = QPoint()
        self._drag_hbar = 0
        self._drag_vbar = 0
        self.setWidget(canvas)
        self.setWidgetResizable(False)
        self.setAlignment(Qt.AlignCenter)
        self.setFrameShape(QFrame.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.viewport().setCursor(Qt.OpenHandCursor)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._canvas.set_viewport_size(self.viewport().size())

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._dragging = True
            self._drag_origin = event.position().toPoint()
            self._drag_hbar = self.horizontalScrollBar().value()
            self._drag_vbar = self.verticalScrollBar().value()
            self.viewport().setCursor(Qt.ClosedHandCursor)
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._dragging:
            delta = event.position().toPoint() - self._drag_origin
            self.horizontalScrollBar().setValue(self._drag_hbar - delta.x())
            self.verticalScrollBar().setValue(self._drag_vbar - delta.y())
            event.accept()
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self._dragging:
            self._dragging = False
            self.viewport().setCursor(Qt.OpenHandCursor)
            event.accept()
            return
        super().mouseReleaseEvent(event)

    def wheelEvent(self, event):
        dy = event.angleDelta().y()
        if dy == 0:
            super().wheelEvent(event)
            return
        if event.modifiers() & Qt.ControlModifier:
            self.zoom_step_requested.emit(1 if dy > 0 else -1)
            event.accept()
            return
        vbar = self.verticalScrollBar()
        if vbar is not None and vbar.maximum() > vbar.minimum():
            super().wheelEvent(event)
            return
        self.page_step_requested.emit(-1 if dy > 0 else 1)
        event.accept()


class PrintPreviewDialog(QDialog):
    """所见即所得真实打印内容预览、实时样式调节与队列排布对话框。"""

    def __init__(self, page, files: list[str], parent=None):
        super().__init__(parent)
        self._page = page
        self._files = list(files)
        self._rotations: dict[str, int] = dict(getattr(page, '_file_rotations', {}) or {})
        self._file_page_counts: dict[str, str] = {}
        self._office_cache_dir = tempfile.mkdtemp(prefix='qy_print_prev_')
        self._office_pdf_cache: dict[str, str] = {}

        self._worker: _PreviewRenderWorker | None = None
        self._request_seq = 0
        self._pending_render = False
        self._closing = False
        self._syncing = False
        self._max_sheets = 12
        self._sheets_pix: list[QPixmap] = []
        self._sheet_meta: list[dict] = []
        self._total_sheets = 0
        self._truncated = False
        self._cur_sheet_idx = 0
        self.start_print_requested = False

        self._debounce = QTimer(self)
        self._debounce.setSingleShot(True)
        self._debounce.setInterval(160)
        self._debounce.timeout.connect(self._trigger_render)

        self.setObjectName('printPreviewDialog')
        self.setWindowTitle('打印内容实时预览与排布')
        self.resize(1180, 780)
        self.setMinimumSize(900, 600)

        self._build_ui()
        self._load_initial_options()
        self._populate_queue_list(select_idx=0)
        self._schedule_render(delay_ms=20)

    def _build_ui(self):
        from app.pages.print_page import (
            COLOR_OPTIONS,
            COMBINE_OPTIONS,
            MARGIN_OPTIONS,
            NUP_OPTIONS,
            ORIENT_OPTIONS,
            PAPER_OPTIONS,
            PARITY_OPTIONS,
            SCALE_OPTIONS,
        )

        th = getattr(self._page.main, 'theme', None)
        muted = getattr(th, 'MUTED', '#5E6D6A')

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        # 顶栏标题与实况摘要
        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        title_lbl = QLabel('打印内容实时预览与排布', self)
        title_lbl.setProperty('role', 'title')
        self.summary_lbl = QLabel('正在计算打印排布…', self)
        self.summary_lbl.setProperty('role', 'muted')
        self.summary_lbl.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        hdr.addWidget(title_lbl)
        hdr.addStretch(1)
        hdr.addWidget(self.summary_lbl)
        root.addLayout(hdr)

        # 主体左右分栏
        splitter = QSplitter(Qt.Horizontal, self)
        splitter.setChildrenCollapsible(False)
        splitter.setHandleWidth(8)
        root.addWidget(splitter, 1)

        # ---------------- 左栏: 滚动控制台 (队列调序/旋转 + 样式联动)
        left_panel = QWidget(self)
        lv = QVBoxLayout(left_panel)
        lv.setContentsMargins(0, 0, 6, 0)
        lv.setSpacing(12)

        # 卡片1: 文件队列与排布顺序
        q_card = QFrame(left_panel)
        q_card.setProperty('surfaceCard', True)
        qv = QVBoxLayout(q_card)
        qv.setContentsMargins(12, 12, 12, 12)
        qv.setSpacing(8)
        q_hdr = QLabel('打印文件顺序（支持拖放调序）', q_card)
        q_hdr.setProperty('role', 'section')
        qv.addWidget(q_hdr)

        self.queue_list = QListWidget(q_card)
        self.queue_list.setObjectName('previewQueueList')
        self.queue_list.setMinimumHeight(150)
        self.queue_list.setMaximumHeight(230)
        self.queue_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.queue_list.setDragDropMode(QAbstractItemView.InternalMove)
        self.queue_list.setDefaultDropAction(Qt.MoveAction)
        self.queue_list.currentRowChanged.connect(lambda _r=-1: self._update_action_buttons())
        self.queue_list.model().rowsMoved.connect(lambda *_: QTimer.singleShot(0, self._on_rows_moved))
        qv.addWidget(self.queue_list)

        q_row1 = QHBoxLayout()
        q_row1.setSpacing(6)
        self.move_up_btn = QPushButton('上移', q_card)
        self.move_down_btn = QPushButton('下移', q_card)
        self.move_top_btn = QPushButton('置顶', q_card)
        self.rotate_btn = QPushButton('旋转 90°', q_card)
        self.rotate_btn.setToolTip('将当前选中的文件顺时针旋转 90°（同步应用到正式打印）')
        self.move_up_btn.clicked.connect(self._move_up)
        self.move_down_btn.clicked.connect(self._move_down)
        self.move_top_btn.clicked.connect(self._move_top)
        self.rotate_btn.clicked.connect(self._rotate_selected)
        for btn in (self.move_up_btn, self.move_down_btn, self.move_top_btn, self.rotate_btn):
            btn.setProperty('compactBtn', True)
            q_row1.addWidget(btn)
        qv.addLayout(q_row1)

        q_row2 = QHBoxLayout()
        q_row2.setSpacing(6)
        self.sort_asc_btn = QPushButton('按名称升序', q_card)
        self.sort_desc_btn = QPushButton('按名称降序', q_card)
        self.remove_btn = QPushButton('移除选中', q_card)
        self.sort_asc_btn.clicked.connect(lambda: self._sort_queue(False))
        self.sort_desc_btn.clicked.connect(lambda: self._sort_queue(True))
        self.remove_btn.clicked.connect(self._remove_selected)
        for btn in (self.sort_asc_btn, self.sort_desc_btn, self.remove_btn):
            btn.setProperty('compactBtn', True)
            q_row2.addWidget(btn)
        qv.addLayout(q_row2)
        lv.addWidget(q_card)

        # 卡片2: 实时样式调节
        s_card = QFrame(left_panel)
        s_card.setProperty('surfaceCard', True)
        sv = QVBoxLayout(s_card)
        sv.setContentsMargins(12, 12, 12, 12)
        sv.setSpacing(8)
        s_hdr = QLabel('实时调整打印样式', s_card)
        s_hdr.setProperty('role', 'section')
        sv.addWidget(s_hdr)

        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignLeft)
        form.setSpacing(8)
        form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
        sv.addLayout(form)

        self._style_widgets: dict = {}

        def _add_combo(key: str, label: str, pairs):
            cb = make_combo([k for k, _ in pairs])
            cb.setParent(s_card)
            cb.currentIndexChanged.connect(self._on_style_changed)
            self._style_widgets[key] = cb
            form.addRow(label, cb)
            return cb

        _add_combo('orientation', '纸张方向', ORIENT_OPTIONS)
        _add_combo('paper_size', '纸张尺寸', PAPER_OPTIONS)
        _add_combo('pages_per_sheet', '每张纸版数', NUP_OPTIONS)
        _add_combo('combine_mode', '合并方式', COMBINE_OPTIONS)

        self.draw_border_cb = QCheckBox('打印裁剪分隔线', s_card)
        self.draw_border_cb.toggled.connect(self._on_style_changed)
        self.print_label_cb = QCheckBox('每格底部印文件名/页码', s_card)
        self.print_label_cb.toggled.connect(self._on_style_changed)
        self._style_widgets['draw_border'] = self.draw_border_cb
        self._style_widgets['print_label'] = self.print_label_cb
        cb_box = QWidget(s_card)
        cb_col = QVBoxLayout(cb_box)
        cb_col.setContentsMargins(0, 0, 0, 0)
        cb_col.setSpacing(4)
        cb_col.addWidget(self.draw_border_cb)
        cb_col.addWidget(self.print_label_cb)
        form.addRow('拼版辅件', cb_box)

        _add_combo('scale_mode', '缩放方式', SCALE_OPTIONS)
        _add_combo('margin_mode', '页边距', MARGIN_OPTIONS)
        _add_combo('color_mode', '色彩模式', COLOR_OPTIONS)

        self.page_range_edit = QLineEdit(s_card)
        self.page_range_edit.setPlaceholderText('留空=全部页，如 1-3, 5')
        self.page_range_edit.textChanged.connect(self._on_style_changed)
        self._style_widgets['page_range'] = self.page_range_edit
        form.addRow('页码范围', self.page_range_edit)

        _add_combo('page_parity', '奇偶页', PARITY_OPTIONS)

        self.text_size_spin = QSpinBox(s_card)
        self.text_size_spin.setRange(8, 20)
        self.text_size_spin.setSuffix(' pt')
        install_scroll_wheel_guard(self.text_size_spin)
        self.text_size_spin.valueChanged.connect(self._on_style_changed)
        self._style_widgets['text_font_size'] = self.text_size_spin
        form.addRow('文本字号', self.text_size_spin)

        lv.addWidget(s_card)
        lv.addStretch(1)

        left_scroll = QScrollArea(self)
        left_scroll.setWidget(left_panel)
        left_scroll.setWidgetResizable(True)
        left_scroll.setFrameShape(QFrame.NoFrame)
        left_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        left_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        left_scroll.setMinimumWidth(330)
        splitter.addWidget(left_scroll)

        # ---------------- 右栏: 纸张查看器 + 工具栏 + 缩略图条
        right_card = QFrame(self)
        right_card.setProperty('surfaceCard', True)
        rv = QVBoxLayout(right_card)
        rv.setContentsMargins(12, 10, 12, 10)
        rv.setSpacing(8)

        # 顶部翻页与缩放栏
        tbar = QHBoxLayout()
        tbar.setSpacing(6)
        self.prev_btn = QPushButton('上一张', right_card)
        self.prev_btn.clicked.connect(lambda: self._go_sheet(self._cur_sheet_idx - 1))
        self.page_spin = QSpinBox(right_card)
        self.page_spin.setRange(1, 1)
        self.page_spin.setMinimumWidth(68)
        install_scroll_wheel_guard(self.page_spin)
        self.page_spin.valueChanged.connect(self._on_page_spin_changed)
        self.page_total_lbl = QLabel('/ 0 张纸', right_card)
        self.page_total_lbl.setProperty('role', 'muted')
        self.next_btn = QPushButton('下一张', right_card)
        self.next_btn.clicked.connect(lambda: self._go_sheet(self._cur_sheet_idx + 1))

        tbar.addWidget(self.prev_btn)
        tbar.addWidget(self.page_spin)
        tbar.addWidget(self.page_total_lbl)
        tbar.addWidget(self.next_btn)
        tbar.addStretch(1)

        self.load_all_btn = QPushButton('加载全部页', right_card)
        self.load_all_btn.setProperty('chip', True)
        self.load_all_btn.setVisible(False)
        self.load_all_btn.clicked.connect(self._load_all_sheets)
        tbar.addWidget(self.load_all_btn)

        self.zoom_out_btn = QPushButton('缩小', right_card)
        self.zoom_lbl = QLabel('适应', right_card)
        self.zoom_lbl.setProperty('role', 'badge')
        self.zoom_lbl.setMinimumWidth(52)
        self.zoom_lbl.setAlignment(Qt.AlignCenter)
        self.zoom_in_btn = QPushButton('放大', right_card)
        self.fit_btn = QPushButton('适应窗口', right_card)
        self.zoom_100_btn = QPushButton('100%', right_card)
        self.zoom_out_btn.clicked.connect(lambda: self._step_zoom(-1))
        self.zoom_in_btn.clicked.connect(lambda: self._step_zoom(1))
        self.fit_btn.clicked.connect(self._zoom_fit)
        self.zoom_100_btn.clicked.connect(self._zoom_100)
        for btn in (self.zoom_out_btn, self.zoom_in_btn, self.fit_btn, self.zoom_100_btn):
            btn.setProperty('headerBtn', True)
        tbar.addWidget(self.zoom_out_btn)
        tbar.addWidget(self.zoom_lbl)
        tbar.addWidget(self.zoom_in_btn)
        tbar.addWidget(self.fit_btn)
        tbar.addWidget(self.zoom_100_btn)
        rv.addLayout(tbar)

        # 状态/提示条
        self.notice_lbl = QLabel('', right_card)
        self.notice_lbl.setProperty('role', 'runHint')
        self.notice_lbl.setProperty('tone', 'muted')
        self.notice_lbl.setWordWrap(True)
        self.notice_lbl.setVisible(False)
        rv.addWidget(self.notice_lbl)

        # 主纸张画布
        self.canvas = _PaperCanvasWidget(th, right_card)
        self.paper_scroll = _PaperScrollArea(self.canvas, right_card)
        self.paper_scroll.setMinimumHeight(320)
        self.paper_scroll.zoom_step_requested.connect(self._step_zoom)
        self.paper_scroll.page_step_requested.connect(lambda d: self._go_sheet(self._cur_sheet_idx + d))
        rv.addWidget(self.paper_scroll, 1)

        # 当前纸张详情标注
        self.sheet_caption_lbl = QLabel('拖动纸面可平移查看，Ctrl+滚轮缩放，左右方向键翻页', right_card)
        self.sheet_caption_lbl.setProperty('role', 'muted')
        self.sheet_caption_lbl.setStyleSheet(f'color:{muted};font-size:12px;')
        rv.addWidget(self.sheet_caption_lbl)

        # 底部缩略图条
        self.thumb_list = QListWidget(right_card)
        self.thumb_list.setObjectName('previewThumbList')
        self.thumb_list.setViewMode(QListView.IconMode)
        self.thumb_list.setFlow(QListView.LeftToRight)
        self.thumb_list.setWrapping(False)
        self.thumb_list.setMovement(QListView.Static)
        self.thumb_list.setResizeMode(QListView.Adjust)
        self.thumb_list.setIconSize(QSize(56, 72))
        self.thumb_list.setGridSize(QSize(84, 96))
        self.thumb_list.setFixedHeight(106)
        self.thumb_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self.thumb_list.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.thumb_list.currentRowChanged.connect(self._on_thumb_selected)
        self.thumb_list.setVisible(False)
        rv.addWidget(self.thumb_list)

        splitter.addWidget(right_card)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([355, 800])

        # ---------------- 底部操作栏
        bottom = QHBoxLayout()
        bottom.setSpacing(10)
        sync_hint = QLabel('队列顺序、旋转角度与样式修改已实时同步至「批量打印」页面', self)
        sync_hint.setProperty('role', 'muted')
        bottom.addWidget(sync_hint)
        bottom.addStretch(1)

        self.export_pdf_btn = QPushButton('导出预览 PDF…', self)
        self.export_pdf_btn.setObjectName('previewExportPdfBtn')
        self.export_pdf_btn.clicked.connect(self._export_pdf)
        bottom.addWidget(self.export_pdf_btn)

        self.close_btn = QPushButton('关闭返回', self)
        self.close_btn.clicked.connect(self.reject)
        bottom.addWidget(self.close_btn)

        self.print_btn = QPushButton('确认并开始打印', self)
        self.print_btn.setObjectName('previewConfirmPrintBtn')
        self.print_btn.setProperty('accent', True)
        self.print_btn.setIcon(icons.get_icon('play', 14, '#FFFFFF'))
        self.print_btn.clicked.connect(self._confirm_and_print)
        bottom.addWidget(self.print_btn)
        root.addLayout(bottom)

        # 快捷键（编辑输入框/数字框时不劫持左右方向键）
        QShortcut(QKeySequence(Qt.Key_Left), self, activated=lambda: self._go_sheet_if_not_editing(-1))
        QShortcut(QKeySequence(Qt.Key_Right), self, activated=lambda: self._go_sheet_if_not_editing(1))
        QShortcut(QKeySequence(Qt.Key_PageUp), self, activated=lambda: self._go_sheet(self._cur_sheet_idx - 1))
        QShortcut(QKeySequence(Qt.Key_PageDown), self, activated=lambda: self._go_sheet(self._cur_sheet_idx + 1))

    def _go_sheet_if_not_editing(self, delta: int):
        from PySide6.QtWidgets import QAbstractSpinBox, QComboBox, QLineEdit, QPlainTextEdit
        fw = QApplication.focusWidget()
        if isinstance(fw, (QLineEdit, QAbstractSpinBox, QComboBox, QPlainTextEdit)):
            return
        self._go_sheet(self._cur_sheet_idx + delta)

    # ----------------------------------------------------------- 初始化与同步
    def _load_initial_options(self):
        from app.pages.print_page import (
            COLOR_OPTIONS,
            COMBINE_OPTIONS,
            MARGIN_OPTIONS,
            NUP_OPTIONS,
            ORIENT_OPTIONS,
            PAPER_OPTIONS,
            PARITY_OPTIONS,
            SCALE_OPTIONS,
        )

        opts = self._page.collect_options()
        self._syncing = True
        try:
            mappings = (
                ('orientation', ORIENT_OPTIONS, opts.get('orientation', 'portrait')),
                ('paper_size', PAPER_OPTIONS, opts.get('paper_size', 'default')),
                ('pages_per_sheet', NUP_OPTIONS, opts.get('pages_per_sheet', 1)),
                ('combine_mode', COMBINE_OPTIONS, opts.get('combine_mode', 'per_file')),
                ('scale_mode', SCALE_OPTIONS, opts.get('scale_mode', 'fit')),
                ('margin_mode', MARGIN_OPTIONS, opts.get('margin_mm', 'auto')),
                ('color_mode', COLOR_OPTIONS, opts.get('color_mode', 'color')),
                ('page_parity', PARITY_OPTIONS, opts.get('page_parity', 'all')),
            )
            for key, pairs, val in mappings:
                cb = self._style_widgets[key]
                label = next((lbl for lbl, v in pairs if v == val), pairs[0][0])
                pos = cb.findText(label)
                if pos >= 0:
                    cb.setCurrentIndex(pos)

            self.draw_border_cb.setChecked(bool(opts.get('draw_border', False)))
            self.print_label_cb.setChecked(bool(opts.get('print_label', False)))
            self.page_range_edit.setText(str(opts.get('page_range', '') or ''))
            self.text_size_spin.setValue(int(opts.get('text_font_size', 11) or 11))
        finally:
            self._syncing = False

    def _collect_dialog_options(self) -> dict:
        from app.pages.print_page import (
            COLOR_OPTIONS,
            COMBINE_OPTIONS,
            MARGIN_OPTIONS,
            NUP_OPTIONS,
            ORIENT_OPTIONS,
            PAPER_OPTIONS,
            PARITY_OPTIONS,
            SCALE_OPTIONS,
            _lookup,
        )

        base = dict(self._page.collect_options())
        scale_mode = _lookup(SCALE_OPTIONS, self._style_widgets['scale_mode'].currentText(), 'fit')
        base.update({
            'orientation': _lookup(ORIENT_OPTIONS, self._style_widgets['orientation'].currentText(), 'portrait'),
            'paper_size': _lookup(PAPER_OPTIONS, self._style_widgets['paper_size'].currentText(), 'default'),
            'pages_per_sheet': _lookup(NUP_OPTIONS, self._style_widgets['pages_per_sheet'].currentText(), 1),
            'combine_mode': _lookup(COMBINE_OPTIONS, self._style_widgets['combine_mode'].currentText(), 'per_file'),
            'draw_border': self.draw_border_cb.isChecked(),
            'print_label': self.print_label_cb.isChecked(),
            'scale_mode': scale_mode,
            'fit_page': scale_mode != 'actual',
            'margin_mm': _lookup(MARGIN_OPTIONS, self._style_widgets['margin_mode'].currentText(), 'auto'),
            'color_mode': _lookup(COLOR_OPTIONS, self._style_widgets['color_mode'].currentText(), 'color'),
            'page_range': self.page_range_edit.text().strip(),
            'page_parity': _lookup(PARITY_OPTIONS, self._style_widgets['page_parity'].currentText(), 'all'),
            'text_font_size': self.text_size_spin.value(),
            'file_rotations': dict(self._rotations),
        })
        return base

    def _on_style_changed(self, *_args):
        if self._syncing or self._closing:
            return
        opts = self._collect_dialog_options()
        if hasattr(self._page, 'apply_options_from_preview'):
            self._page.apply_options_from_preview(opts)
        self._schedule_render()

    # ----------------------------------------------------------- 队列调序/旋转
    def _populate_queue_list(self, select_idx: int | None = None):
        if select_idx is None:
            select_idx = self.queue_list.currentRow()
        self.queue_list.blockSignals(True)
        try:
            self.queue_list.clear()
            for idx, fp in enumerate(self._files, 1):
                key = _norm_path_key(fp)
                rot = self._rotations.get(key, 0)
                pg_note = self._file_page_counts.get(key, '')
                parts = [f'{idx}. {os.path.basename(fp)}']
                if rot:
                    parts.append(f'[旋转{rot}°]')
                if pg_note:
                    parts.append(f'({pg_note})')
                item = QListWidgetItem('  '.join(parts))
                item.setFlags(item.flags() & ~Qt.ItemIsDropEnabled)
                item.setData(Qt.UserRole, fp)
                item.setToolTip(fp)
                self.queue_list.addItem(item)
            if self._files:
                clamp = max(0, min(len(self._files) - 1, select_idx if select_idx >= 0 else 0))
                self.queue_list.setCurrentRow(clamp)
        finally:
            self.queue_list.blockSignals(False)
        self._update_action_buttons()

    def _update_action_buttons(self):
        has_files = bool(self._files)
        row = self.queue_list.currentRow()
        n = len(self._files)
        self.move_up_btn.setEnabled(has_files and row > 0)
        self.move_down_btn.setEnabled(has_files and 0 <= row < n - 1)
        self.move_top_btn.setEnabled(has_files and row > 0)
        self.rotate_btn.setEnabled(has_files and row >= 0)
        self.remove_btn.setEnabled(has_files and row >= 0)
        self.sort_asc_btn.setEnabled(n >= 2)
        self.sort_desc_btn.setEnabled(n >= 2)
        self.export_pdf_btn.setEnabled(has_files)
        self.print_btn.setEnabled(has_files)

    def _sync_queue_back(self):
        if hasattr(self._page, 'apply_queue_changes'):
            self._page.apply_queue_changes(list(self._files), dict(self._rotations))

    def _on_rows_moved(self):
        new_files = []
        for i in range(self.queue_list.count()):
            fp = self.queue_list.item(i).data(Qt.UserRole)
            if fp:
                new_files.append(fp)
        if new_files != self._files:
            cur_row = self.queue_list.currentRow()
            self._files = new_files
            self._populate_queue_list(select_idx=cur_row)
            self._sync_queue_back()
            self._schedule_render(immediate=True)

    def _move_up(self):
        row = self.queue_list.currentRow()
        if row <= 0 or row >= len(self._files):
            return
        self._files[row - 1], self._files[row] = self._files[row], self._files[row - 1]
        self._populate_queue_list(select_idx=row - 1)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    def _move_down(self):
        row = self.queue_list.currentRow()
        if row < 0 or row >= len(self._files) - 1:
            return
        self._files[row + 1], self._files[row] = self._files[row], self._files[row + 1]
        self._populate_queue_list(select_idx=row + 1)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    def _move_top(self):
        row = self.queue_list.currentRow()
        if row <= 0 or row >= len(self._files):
            return
        fp = self._files.pop(row)
        self._files.insert(0, fp)
        self._populate_queue_list(select_idx=0)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    def _sort_queue(self, reverse: bool = False):
        if len(self._files) < 2:
            return
        self._files.sort(key=lambda p: os.path.basename(p).lower(), reverse=reverse)
        self._populate_queue_list(select_idx=0)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    def _rotate_selected(self):
        row = self.queue_list.currentRow()
        if row < 0 or row >= len(self._files):
            return
        fp = self._files[row]
        key = _norm_path_key(fp)
        nxt = (self._rotations.get(key, 0) + 90) % 360
        if nxt:
            self._rotations[key] = nxt
        else:
            self._rotations.pop(key, None)
        self._populate_queue_list(select_idx=row)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    def _remove_selected(self):
        row = self.queue_list.currentRow()
        if row < 0 or row >= len(self._files):
            return
        fp = self._files.pop(row)
        self._rotations.pop(_norm_path_key(fp), None)
        next_row = min(row, len(self._files) - 1) if self._files else -1
        self._populate_queue_list(select_idx=next_row)
        self._sync_queue_back()
        self._schedule_render(immediate=True)

    # ----------------------------------------------------------- 异步渲染调度
    def _schedule_render(self, immediate: bool = False, delay_ms: int = 160):
        if self._closing:
            return
        self._debounce.stop()
        if immediate:
            self._trigger_render()
        else:
            self._debounce.start(max(0, int(delay_ms)))

    def _set_notice(self, text: str = '', tone: str = 'muted'):
        self.notice_lbl.setText(text)
        self.notice_lbl.setProperty('tone', tone)
        self.notice_lbl.style().unpolish(self.notice_lbl)
        self.notice_lbl.style().polish(self.notice_lbl)
        self.notice_lbl.setVisible(bool(text))

    def _trigger_render(self):
        if self._closing:
            return
        if self._worker is not None and self._worker.isRunning():
            self._pending_render = True
            self._worker.cancel_event.set()
            return
        self._start_render_now()

    def _start_render_now(self):
        self._pending_render = False
        self._update_action_buttons()

        if not self._files:
            self._sheets_pix = []
            self._sheet_meta = []
            self._total_sheets = 0
            self._truncated = False
            self._apply_rendered_view()
            self._set_notice('当前队列为空，请返回添加待打印文件', 'warn')
            self.summary_lbl.setText('未选择文件')
            return

        opts = self._collect_dialog_options()
        try:
            parse_page_range(opts.get('page_range', ''), 10000, opts.get('page_parity', 'all'))
        except ValueError as exc:
            self._set_notice('页码范围无效：' + str(exc), 'warn')
            self.canvas.set_sheet(None, empty_text='请修正左侧“页码范围”后自动刷新预览')
            self.summary_lbl.setText('页码范围格式有误')
            return

        self._request_seq += 1
        req_id = self._request_seq
        self._set_notice('正在后台渲染打印纸张预览（首次转换 Office 文档可能需要几秒）…', 'muted')
        self.summary_lbl.setText('正在渲染…')

        worker = _PreviewRenderWorker(
            req_id,
            self._files,
            opts,
            preview_dpi=130,
            max_sheets=self._max_sheets,
            office_pdf_cache=self._office_pdf_cache,
            office_cache_dir=self._office_cache_dir,
            parent=self,
        )
        worker.rendered.connect(self._on_worker_rendered)
        worker.failed.connect(self._on_worker_failed)
        worker.finished.connect(self._on_worker_finished)
        self._worker = worker
        worker.start()

    def _on_worker_rendered(self, req_id: int, res: dict):
        if self._closing or req_id != self._request_seq:
            return
        pil_sheets = res.get('sheets') or []
        self._sheets_pix = [_pil_to_qpixmap(im) for im in pil_sheets]
        self._sheet_meta = list(res.get('sheet_meta') or [])
        self._total_sheets = int(res.get('total_sheets', len(self._sheets_pix)) or 0)
        self._truncated = bool(res.get('truncated', False))

        # 更新各文件页数角标
        for fsum in res.get('file_summaries') or ():
            key = _norm_path_key(fsum.get('path', ''))
            st = fsum.get('status')
            pg = int(fsum.get('pages', 0) or 0)
            if st == 'ok':
                self._file_page_counts[key] = f'{pg}页'
            elif st == 'skipped':
                self._file_page_counts[key] = '已跳过'
            elif st == 'fail':
                self._file_page_counts[key] = '失败'
        self._populate_queue_list()

        warnings = res.get('warnings') or []
        if warnings:
            self._set_notice('提示：' + '；'.join(warnings[:3]), 'warn')
        elif self._truncated:
            self._set_notice(
                f'为保持流畅仅先渲染前 {len(self._sheets_pix)} 张纸（共 {self._total_sheets} 张），可点击「加载全部页」完整查看',
                'muted',
            )
        else:
            self._set_notice('')

        n_files = len(self._files)
        n_pages = int(res.get('total_logical_pages', 0) or 0)
        norm = normalize_print_options(self._collect_dialog_options())
        eff_o = '横向' if res.get('effective_orientation') == 'landscape' else '纵向'
        paper = '默认纸张' if norm['paper_size'] == 'default' else norm['paper_size']
        self.summary_lbl.setText(
            f'{n_files} 个文件 · {n_pages} 逻辑页 → 预计共 {self._total_sheets} 张纸 ({eff_o} · {paper} · {norm["pages_per_sheet"]}合1)'
        )
        self._apply_rendered_view()

    def _on_worker_failed(self, req_id: int, err: str):
        if self._closing or req_id != self._request_seq:
            return
        self._sheets_pix = []
        self._sheet_meta = []
        self._total_sheets = 0
        self._truncated = False
        self._apply_rendered_view()
        self._set_notice('预览渲染失败：' + err, 'warn')
        self.summary_lbl.setText('预览渲染失败')

    def _on_worker_finished(self):
        w = self._worker
        if w is not None and not w.isRunning():
            w.deleteLater()
            if self._worker is w:
                self._worker = None
        if not self._closing and self._pending_render:
            QTimer.singleShot(0, self._start_render_now)

    # ----------------------------------------------------------- 查看、翻页与缩放
    def _apply_rendered_view(self):
        count = len(self._sheets_pix)
        self.load_all_btn.setVisible(self._truncated and count > 0)
        if self._truncated:
            self.load_all_btn.setText(f'加载全部 {self._total_sheets} 张')

        self.page_spin.blockSignals(True)
        self.page_spin.setRange(1, max(1, count))
        if count == 0:
            self._cur_sheet_idx = 0
            self.page_spin.setValue(1)
        else:
            self._cur_sheet_idx = max(0, min(count - 1, self._cur_sheet_idx))
            self.page_spin.setValue(self._cur_sheet_idx + 1)
        self.page_spin.blockSignals(False)

        self.page_spin.setEnabled(count > 0)
        self.page_total_lbl.setText(
            f'/ {count} 张（共 {self._total_sheets} 张）' if self._truncated else f'/ {count} 张纸'
        )
        self.prev_btn.setEnabled(count > 1 and self._cur_sheet_idx > 0)
        self.next_btn.setEnabled(count > 1 and self._cur_sheet_idx < count - 1)

        # 缩略图条
        self.thumb_list.blockSignals(True)
        try:
            self.thumb_list.clear()
            if count >= 2:
                for i, pm in enumerate(self._sheets_pix):
                    thumb = pm.scaled(52, 68, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                    it = QListWidgetItem(QIcon(thumb), f'第{i + 1}张')
                    self.thumb_list.addItem(it)
                self.thumb_list.setCurrentRow(self._cur_sheet_idx)
                self.thumb_list.setVisible(True)
            else:
                self.thumb_list.setVisible(False)
        finally:
            self.thumb_list.blockSignals(False)

        self._show_current_sheet()

    def _show_current_sheet(self):
        count = len(self._sheets_pix)
        self.prev_btn.setEnabled(count > 1 and self._cur_sheet_idx > 0)
        self.next_btn.setEnabled(count > 1 and self._cur_sheet_idx < count - 1)
        if count == 0:
            self.canvas.set_sheet(None, empty_text='暂无可显示的打印内容\n请检查左侧文件、页码范围或参数设置')
            self.sheet_caption_lbl.setText('无预览纸张')
            self._update_zoom_label()
            return

        pm = self._sheets_pix[self._cur_sheet_idx]
        meta = self._sheet_meta[self._cur_sheet_idx] if self._cur_sheet_idx < len(self._sheet_meta) else {}
        paper_mm = meta.get('paper_mm', (210.0, 297.0))
        self.canvas.set_viewport_size(self.paper_scroll.viewport().size())
        self.canvas.set_sheet(pm, paper_mm=paper_mm)
        self._update_zoom_label()

        orient_cn = '横向' if meta.get('orientation') == 'landscape' else '纵向'
        grid_txt = f'{meta.get("cols", 1)}×{meta.get("rows", 1)}'
        srcs = '、'.join((meta.get('sources') or ())[:4])
        if len(meta.get('sources') or ()) > 4:
            srcs += ' 等'
        self.sheet_caption_lbl.setText(
            f'第 {self._cur_sheet_idx + 1} / {count} 张纸 · {orient_cn} ({grid_txt}) · '
            f'{paper_mm[0]:.0f}×{paper_mm[1]:.0f}mm' + (f' · 内容：{srcs}' if srcs else '')
        )

    def _go_sheet(self, idx: int):
        count = len(self._sheets_pix)
        if count <= 0:
            return
        idx = max(0, min(count - 1, int(idx)))
        if idx == self._cur_sheet_idx:
            return
        self._cur_sheet_idx = idx
        self.page_spin.blockSignals(True)
        self.page_spin.setValue(idx + 1)
        self.page_spin.blockSignals(False)
        if self.thumb_list.isVisible():
            self.thumb_list.blockSignals(True)
            self.thumb_list.setCurrentRow(idx)
            self.thumb_list.blockSignals(False)
        self._show_current_sheet()

    def _on_page_spin_changed(self, val: int):
        self._go_sheet(val - 1)

    def _on_thumb_selected(self, row: int):
        if row >= 0:
            self._go_sheet(row)

    def _update_zoom_label(self):
        pct = round(self.canvas.effective_zoom() * 100)
        if self.canvas._scale_mode == 'fit':
            self.zoom_lbl.setText(f'适应 {pct}%')
        else:
            self.zoom_lbl.setText(f'{pct}%')

    def _step_zoom(self, direction: int):
        cur = self.canvas.effective_zoom()
        nxt = cur + (0.15 if direction > 0 else -0.15)
        self.canvas.set_zoom_factor(nxt)
        self._update_zoom_label()

    def _zoom_fit(self):
        self.canvas.set_viewport_size(self.paper_scroll.viewport().size())
        self.canvas.set_fit_mode()
        self._update_zoom_label()

    def _zoom_100(self):
        self.canvas.set_zoom_factor(1.0)
        self._update_zoom_label()

    def _load_all_sheets(self):
        self._max_sheets = 0
        self._schedule_render(immediate=True)

    # ----------------------------------------------------------- 导出与送印
    def _export_pdf(self):
        if not self._files:
            return
        opts = self._collect_dialog_options()
        default_dir = opts.get('pdf_out_dir') or os.path.dirname(self._files[0])
        default_name = os.path.join(default_dir, '打印预览拼版输出.pdf')
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            '导出排布后 PDF 文件',
            default_name,
            'PDF 文件 (*.pdf)',
        )
        if not save_path:
            return
        if not save_path.lower().endswith('.pdf'):
            save_path += '.pdf'
        w = self._worker
        if w is not None and w.isRunning():
            w.cancel_event.set()
            w.wait(2000)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = export_print_sheets_to_pdf(
                self._files,
                opts,
                save_path,
                office_pdf_cache=self._office_pdf_cache,
                office_cache_dir=self._office_cache_dir,
            )
        finally:
            QApplication.restoreOverrideCursor()

        if res.status == 'ok':
            if hasattr(self._page.main, 'show_toast'):
                self._page.main.show_toast('已导出预览 PDF：' + os.path.basename(save_path), tone='ok')
            QMessageBox.information(self, '青雁批量工具箱', f'{res.detail}\n保存位置：{res.output}')
        elif res.status == 'skipped':
            QMessageBox.warning(self, '青雁批量工具箱', '未导出：' + res.detail)
        else:
            QMessageBox.critical(self, '青雁批量工具箱', '导出失败：' + res.detail)

    def _confirm_and_print(self):
        self._sync_queue_back()
        opts = self._collect_dialog_options()
        if hasattr(self._page, 'apply_options_from_preview'):
            self._page.apply_options_from_preview(opts)
        self.start_print_requested = True
        self.accept()

    # ----------------------------------------------------------- 清理退出
    def _cleanup_resources(self):
        if self._closing:
            return
        self._closing = True
        self._debounce.stop()
        cache_dir = self._office_cache_dir
        self._office_cache_dir = ''
        w = self._worker
        self._worker = None
        if w is not None:
            w.cancel_event.set()
            try:
                w.rendered.disconnect()
                w.failed.disconnect()
                w.finished.disconnect()
            except Exception:
                pass
            if w.isRunning() and not w.wait(1500):
                w.setParent(None)
                _DETACHED_PREVIEW_WORKERS.add(w)

                def _release_later(_w=w, _dir=cache_dir):
                    _DETACHED_PREVIEW_WORKERS.discard(_w)
                    if _dir and os.path.isdir(_dir):
                        shutil.rmtree(_dir, ignore_errors=True)
                    _w.deleteLater()

                w.finished.connect(_release_later)
                return
            w.deleteLater()
        if cache_dir and os.path.isdir(cache_dir):
            shutil.rmtree(cache_dir, ignore_errors=True)

    def done(self, r: int):
        self._cleanup_resources()
        super().done(r)

    def closeEvent(self, event):
        self._cleanup_resources()
        super().closeEvent(event)
