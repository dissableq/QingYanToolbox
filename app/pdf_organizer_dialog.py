# -*- coding: utf-8 -*-
"""青雁批量工具箱 — PDF 可视化页面整理工作台。

支持载入单份或多份 PDF，在缩略图网格中自由拖拽/按键调整页面顺序、
对单页或多选页旋转 ±90°、删除、复制、插入空白页、设定拆分断点，
以及直接提取选中页、按断点拆分为多份或无损导出整理后的新 PDF。
"""
from __future__ import annotations

import io
import os
import threading

_DETACHED_ORG_WORKERS: set = set()

from PySide6.QtCore import QItemSelectionModel, QPoint, QRectF, QSize, Qt, QThread, QTimer, Signal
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
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListView,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
)

from app import icons
from app.layouts import WrapRow
from engine.pdf_studio_ops import (
    pdf_build_from_page_specs,
    pdf_render_page_thumbnails,
    pdf_split_from_page_specs,
)


def _pil_to_qpixmap(im) -> QPixmap:
    if im is None:
        return QPixmap()
    rgb = im if im.mode == 'RGB' else im.convert('RGB')
    w, h = rgb.size
    qimg = QImage(rgb.tobytes('raw', 'RGB'), w, h, w * 3, QImage.Format_RGB888).copy()
    return QPixmap.fromImage(qimg)


def _rotate_pil_cw(im, deg: int):
    d = int(deg or 0) % 360
    if d == 0 or im is None:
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


def _decorate_thumb(
    raw_im,
    rotation: int,
    split_after: bool,
    theme=None,
    badge: str = '',
) -> QPixmap:
    """生成带圆润投影纸框、实时旋转效果、操作状态角标及右缘拆分标记的缩略图。"""
    box_w, box_h = 132, 174
    pm = QPixmap(box_w, box_h)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)

    accent = QColor(getattr(theme, 'ACCENT', '#0F6B6B'))
    fail_c = QColor(getattr(theme, 'FAILC', '#DC2626'))
    line_c = QColor(getattr(theme, 'c', {}).get('LINE2', '#CAD4CF'))
    muted_c = QColor(getattr(theme, 'MUTED', '#647471'))
    dark = getattr(theme, 'mode', 'light') == 'dark'

    rot_im = _rotate_pil_cw(raw_im, rotation) if raw_im is not None else None
    if rot_im is not None:
        iw, ih = max(1, rot_im.width), max(1, rot_im.height)
    else:
        iw, ih = 595, 842
        if int(rotation or 0) % 180 == 90:
            iw, ih = ih, iw

    avail_w = float(box_w - 14)
    avail_h = float(box_h - 10)
    sc = min(avail_w / iw, avail_h / ih)
    dw = max(24.0, iw * sc)
    dh = max(24.0, ih * sc)
    sx = (avail_w - dw) / 2.0 + 3.0
    sy = (avail_h - dh) / 2.0 + 4.0

    # Subtle paper drop shadow
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(0, 0, 0, 26))
    p.drawRoundedRect(QRectF(sx + 2.0, sy + 2.5, dw, dh), 3.0, 3.0)

    paper_rect = QRectF(sx, sy, dw, dh)
    p.setBrush(QColor('#FFFFFF'))
    p.drawRect(paper_rect)

    if rot_im is not None:
        qpm = _pil_to_qpixmap(rot_im).scaled(
            int(round(dw)), int(round(dh)),
            Qt.IgnoreAspectRatio, Qt.SmoothTransformation,
        )
        p.drawPixmap(QPoint(round(sx), round(sy)), qpm)
    else:
        p.setPen(muted_c)
        p.drawText(paper_rect, Qt.AlignCenter, '空白页')

    border_pen = QPen(line_c, 1.0)
    if badge == 'delete':
        p.setPen(Qt.NoPen)
        fill_del = QColor(fail_c)
        fill_del.setAlpha(64 if dark else 52)
        p.setBrush(fill_del)
        p.drawRect(paper_rect)
        p.setPen(QPen(fail_c, 2.2))
        p.drawLine(paper_rect.topLeft(), paper_rect.bottomRight())
        p.drawLine(paper_rect.topRight(), paper_rect.bottomLeft())
        border_pen = QPen(fail_c, 2.0)
    elif badge == 'insert':
        p.setPen(Qt.NoPen)
        fill_ins = QColor(accent)
        fill_ins.setAlpha(48 if dark else 36)
        p.setBrush(fill_ins)
        p.drawRect(paper_rect)
        border_pen = QPen(accent, 2.5)
    elif badge == 'dim':
        p.setPen(Qt.NoPen)
        dim_hex = getattr(theme, 'c', {}).get('PAPER2', '#F0F4F3')
        dim_c = QColor(dim_hex)
        dim_c.setAlpha(155 if dark else 145)
        p.setBrush(dim_c)
        p.drawRect(paper_rect)

    p.setBrush(Qt.NoBrush)
    p.setPen(border_pen)
    p.drawRect(paper_rect)

    if split_after:
        bar_x = float(box_w - 6)
        p.setPen(QPen(accent, 3.0, Qt.DashLine))
        p.drawLine(QPoint(round(bar_x), 8), QPoint(round(bar_x), box_h - 8))
    p.end()
    return pm


class _OrganizerListWidget(QListWidget):
    """支持内部拖拽排序 + 外部拖入 PDF 文件直接插入到指定位置。"""

    external_pdfs_dropped = Signal(list, int)

    def _external_pdf_paths(self, mime) -> list[str]:
        if mime is None or not mime.hasUrls():
            return []
        out = []
        for u in mime.urls():
            fp = u.toLocalFile()
            if fp and os.path.isfile(fp) and os.path.splitext(fp)[1].lower() == '.pdf':
                out.append(fp)
        return out

    def dragEnterEvent(self, event):
        if event.source() is not self and self._external_pdf_paths(event.mimeData()):
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.source() is not self and self._external_pdf_paths(event.mimeData()):
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.source() is not self:
            pdfs = self._external_pdf_paths(event.mimeData())
            if pdfs:
                pos = event.position().toPoint() if hasattr(event, 'position') else event.pos()
                it = self.itemAt(pos)
                row = self.row(it) if it is not None else -1
                self.external_pdfs_dropped.emit(pdfs, row)
                event.acceptProposedAction()
                return
        super().dropEvent(event)


class _ThumbLoaderWorker(QThread):
    """后台渲染追加 PDF 的全部页面缩略图，避免大文档阻塞主界面。"""

    loaded = Signal(int, list)
    failed = Signal(int, str)

    def __init__(self, req_id: int, paths: list[str], password: str = '', parent=None):
        super().__init__(parent)
        self.req_id = int(req_id)
        self.paths = list(paths)
        self.password = password
        self.cancel_event = threading.Event()

    def run(self):
        out: list[dict] = []
        try:
            for fp in self.paths:
                if self.cancel_event.is_set():
                    return
                if not fp or not os.path.isfile(fp) or os.path.splitext(fp)[1].lower() != '.pdf':
                    continue
                items = pdf_render_page_thumbnails(
                    fp, thumb_height=200, password=self.password, cancel=self.cancel_event.is_set,
                )
                out.extend(items)
            if not self.cancel_event.is_set():
                self.loaded.emit(self.req_id, out)
        except Exception as exc:
            if not self.cancel_event.is_set():
                self.failed.emit(self.req_id, str(exc))


class PdfOrganizerDialog(QDialog):
    """可视化 PDF 页面整理工作台（重排/多文件拼合/单页旋转/插空白页/提取与断点拆分）。"""

    def __init__(self, main_win, initial_pdfs: list[str] | None = None, password: str = '', parent=None):
        super().__init__(parent)
        self._main = main_win
        self._theme = getattr(main_win, 'theme', None)
        self._password = password or ''
        self._pages: list[dict] = []
        self._split_uids: set[int] = set()
        self._next_uid = 1
        self._worker: _ThumbLoaderWorker | None = None
        self._pending_jobs: list[tuple[list[str], int | None, str]] = []
        self._active_job_target: tuple[int | None, str] = (None, 'append')
        self._req_seq = 0
        self._closing = False
        self._syncing_list = False
        self._dirty = False
        self._undo_stack: list[tuple[list[dict], set[int]]] = []
        self._redo_stack: list[tuple[list[dict], set[int]]] = []

        self.setObjectName('pdfOrganizerDialog')
        self.setWindowTitle('PDF 可视化页面整理工作台')
        self.resize(1120, 760)
        self.setMinimumSize(860, 560)

        self._build_ui()
        clean_init = [
            p for p in (initial_pdfs or ())
            if p and os.path.isfile(p) and os.path.splitext(p)[1].lower() == '.pdf'
        ]
        if clean_init:
            self._queue_load_pdfs(clean_init)
        else:
            self._update_status()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        # 顶栏标题与实时页数/拆分提示
        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        title_lbl = QLabel('PDF 可视化页面整理工作台', self)
        title_lbl.setProperty('role', 'title')
        self.status_lbl = QLabel('请点击「添加 PDF」载入文件', self)
        self.status_lbl.setProperty('role', 'muted')
        hdr.addWidget(title_lbl)
        hdr.addStretch(1)
        hdr.addWidget(self.status_lbl)
        root.addLayout(hdr)

        # 工具条卡片
        tcard = QFrame(self)
        tcard.setProperty('surfaceCard', True)
        tv = QVBoxLayout(tcard)
        tv.setContentsMargins(12, 10, 12, 10)
        tv.setSpacing(8)
        trow = WrapRow()
        trow.setSpacing(6)

        def _tbtn(text: str, slot, tip: str = '', accent: bool = False):
            b = QPushButton(text, tcard)
            b.setProperty('headerBtn', True)
            if accent:
                b.setProperty('chip', True)
            if tip:
                b.setToolTip(tip)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            trow.addWidget(b)
            return b

        self.add_pdf_btn = _tbtn('添加 PDF…', self._pick_pdfs, '追加一个或多个 PDF 页面到工作台末尾', accent=True)
        self.insert_before_btn = _tbtn(
            '在选中页前插入 PDF…',
            lambda: self._pick_insert_pdfs('before'),
            '把另一份 PDF 的页面插入到当前选中页之前',
        )
        self.insert_after_btn = _tbtn(
            '在选中页后插入 PDF…',
            lambda: self._pick_insert_pdfs('after'),
            '把另一份 PDF 的页面插入到当前选中页之后',
        )
        self.rot_left_btn = _tbtn('左旋 90°', lambda: self._rotate_selected(-90), '将选中页面逆时针旋转 90°')
        self.rot_right_btn = _tbtn('右旋 90°', lambda: self._rotate_selected(90), '将选中页面顺时针旋转 90°')
        self.up_btn = _tbtn('上/前移', lambda: self._move_selected(-1), '把选中的单页向前移动一格')
        self.down_btn = _tbtn('下/后移', lambda: self._move_selected(1), '把选中的单页向后移动一格')
        self.dup_btn = _tbtn('复制页', self._duplicate_selected, '在选中页后方复制出相同副本')
        self.blank_btn = _tbtn('插空白页', self._insert_blank_page, '在选中页后方（或末尾）插入一页空白页')
        self.del_btn = _tbtn('删除选中', self._delete_selected, '从当前整理稿中删去选中的页面')
        self.split_mark_btn = _tbtn('设/撤拆分点', self._toggle_split_mark, '在选中页右侧设置或取消拆文件断点（虚线标记）')
        self.clear_splits_btn = _tbtn('清空拆分点', self._clear_split_marks, '清除所有拆分断点标记')
        self.reverse_btn = _tbtn('全部倒序', self._reverse_all, '把当前全部页面顺序前后倒转')
        self.undo_btn = _tbtn('撤销', self._undo_edit, '撤销上一次整理操作 (Ctrl+Z)')
        self.redo_btn = _tbtn('重做', self._redo_edit, '重做已撤销的操作 (Ctrl+Y)')
        self.inspect_btn = _tbtn('放大查看', self._inspect_selected, '双击页面或点击此按钮高清查看单页详情')
        trow.addStretch(1)
        tv.addLayout(trow)
        root.addWidget(tcard)

        # 中央缩略图网格
        gcard = QFrame(self)
        gcard.setProperty('surfaceCard', True)
        gv = QVBoxLayout(gcard)
        gv.setContentsMargins(10, 10, 10, 10)
        gv.setSpacing(6)

        self.page_list = _OrganizerListWidget(gcard)
        self.page_list.setObjectName('pdfOrganizerGrid')
        self.page_list.setViewMode(QListView.IconMode)
        self.page_list.setFlow(QListView.LeftToRight)
        self.page_list.setWrapping(True)
        self.page_list.setResizeMode(QListView.Adjust)
        self.page_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.page_list.setDragDropMode(QAbstractItemView.InternalMove)
        self.page_list.setDefaultDropAction(Qt.MoveAction)
        self.page_list.setMovement(QListWidget.Snap)
        self.page_list.setIconSize(QSize(132, 174))
        self.page_list.setGridSize(QSize(166, 224))
        self.page_list.setSpacing(8)
        self.page_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.page_list.customContextMenuRequested.connect(self._on_grid_context_menu)
        self.page_list.external_pdfs_dropped.connect(self._on_external_pdfs_dropped)
        self.page_list.itemSelectionChanged.connect(self._update_buttons)
        self.page_list.itemDoubleClicked.connect(lambda _it: self._inspect_selected())
        self.page_list.model().rowsMoved.connect(lambda *_: QTimer.singleShot(0, self._on_rows_moved))
        self._del_shortcut = QShortcut(QKeySequence.Delete, self.page_list, self._delete_selected)
        self._undo_shortcut = QShortcut(QKeySequence('Ctrl+Z'), self, self._undo_edit)
        self._redo_shortcut = QShortcut(QKeySequence('Ctrl+Y'), self, self._redo_edit)
        gv.addWidget(self.page_list, 1)

        hint_lbl = QLabel(
            '提示：按住 Ctrl/Shift 多选，直接拖拽缩略图调整页序，右键任意页面（或直接拖入外部 PDF）可在指定页前/后插入合并 PDF，'
            '按 Delete 删除选中页，双击放大核对。右侧青色虚线代表拆文件断点。',
            gcard,
        )
        hint_lbl.setProperty('role', 'muted')
        gv.addWidget(hint_lbl)
        root.addWidget(gcard, 1)

        # 底部操作栏
        bottom = QHBoxLayout()
        bottom.setSpacing(8)
        self.extract_btn = QPushButton('提取选中页为 PDF…', self)
        self.extract_btn.setObjectName('pdfOrgExtractBtn')
        self.extract_btn.clicked.connect(self._export_selected)
        bottom.addWidget(self.extract_btn)

        self.split_export_btn = QPushButton('按拆分点拆分为多份…', self)
        self.split_export_btn.setObjectName('pdfOrgSplitBtn')
        self.split_export_btn.clicked.connect(self._export_splits)
        bottom.addWidget(self.split_export_btn)

        bottom.addStretch(1)
        self.close_btn = QPushButton('关闭', self)
        self.close_btn.clicked.connect(self.reject)
        bottom.addWidget(self.close_btn)

        self.export_btn = QPushButton('导出整理后 PDF…', self)
        self.export_btn.setObjectName('pdfOrgExportBtn')
        self.export_btn.setProperty('accent', True)
        self.export_btn.setIcon(icons.get_icon('play', 14, '#FFFFFF'))
        self.export_btn.clicked.connect(self._export_all)
        bottom.addWidget(self.export_btn)
        root.addLayout(bottom)

        self._update_buttons()

    # ----------------------------------------------------------- 异步加载页面
    def _queue_load_pdfs(self, paths: list[str], anchor_uid: int | None = None, mode: str = 'append'):
        if self._closing or not paths:
            return
        if self._worker is not None and self._worker.isRunning():
            self._pending_jobs.append((list(paths), anchor_uid, mode))
            return
        self._start_load_worker(paths, anchor_uid=anchor_uid, mode=mode)

    def _start_load_worker(self, paths: list[str], anchor_uid: int | None = None, mode: str = 'append'):
        self._req_seq += 1
        req_id = self._req_seq
        self._active_job_target = (anchor_uid, mode)
        self.status_lbl.setText(f'正在加载 {len(paths)} 份 PDF 页面缩略图…')
        self.add_pdf_btn.setEnabled(False)
        w = _ThumbLoaderWorker(req_id, paths, password=self._password, parent=self)
        w.loaded.connect(self._on_worker_loaded)
        w.failed.connect(self._on_worker_failed)
        w.finished.connect(self._on_worker_finished)
        self._worker = w
        w.start()

    def _on_worker_loaded(self, req_id: int, items: list):
        if self._closing or req_id != self._req_seq:
            return
        anchor_uid, mode = self._active_job_target
        new_entries: list[dict] = []
        new_uids: set[int] = set()
        for item in items:
            entry = dict(item)
            entry['uid'] = self._next_uid
            self._next_uid += 1
            new_entries.append(entry)
            new_uids.add(entry['uid'])

        inserted_at_anchor = False
        if anchor_uid is not None and mode in ('before', 'after') and new_entries:
            idx = next((i for i, p in enumerate(self._pages) if p['uid'] == anchor_uid), -1)
            if idx >= 0:
                pos = idx if mode == 'before' else idx + 1
                self._pages[pos:pos] = new_entries
                inserted_at_anchor = True
        if not inserted_at_anchor:
            self._pages.extend(new_entries)

        if inserted_at_anchor:
            self._rebuild_list(select_uids=new_uids)
        else:
            self._rebuild_list()

    def _on_worker_failed(self, req_id: int, err: str):
        if self._closing or req_id != self._req_seq:
            return
        self._update_status()
        QMessageBox.warning(self, '青雁批量工具箱', '载入 PDF 页面失败：\n' + err)

    def _on_worker_finished(self):
        w = self._worker
        if w is not None and not w.isRunning():
            w.deleteLater()
            if self._worker is w:
                self._worker = None
        if not self._closing:
            self.add_pdf_btn.setEnabled(True)
            if self._pending_jobs:
                nxt_paths, nxt_anchor, nxt_mode = self._pending_jobs.pop(0)
                self._start_load_worker(nxt_paths, anchor_uid=nxt_anchor, mode=nxt_mode)
            else:
                self._update_status()

    # ----------------------------------------------------------- 列表绘制与同步
    def _format_card_caption(self, idx_1b: int, spec: dict, split_after: bool) -> str:
        if spec.get('kind') == 'blank':
            title = f'#{idx_1b} · 空白页'
        else:
            src_name = os.path.basename(str(spec.get('source') or ''))
            if len(src_name) > 14:
                src_name = src_name[:12] + '…'
            title = f'#{idx_1b} · {src_name} p{int(spec.get("page_index") or 0) + 1}'
        tags = []
        rot = int(spec.get('rotation') or 0) % 360
        if rot:
            tags.append(f'{rot}°')
        if split_after:
            tags.append('后拆分')
        if tags:
            title += '\n[' + ' · '.join(tags) + ']'
        return title

    def _rebuild_list(self, select_uids: set[int] | None = None):
        if select_uids is None:
            select_uids = self._selected_uids()
        self._syncing_list = True
        self.page_list.blockSignals(True)
        first_sel_item = None
        try:
            self.page_list.clear()
            last_idx = len(self._pages) - 1
            for idx, spec in enumerate(self._pages):
                uid = spec['uid']
                split_after = uid in self._split_uids and idx < last_idx
                pm = _decorate_thumb(spec.get('thumb'), spec.get('rotation', 0), split_after, self._theme)
                cap = self._format_card_caption(idx + 1, spec, split_after)
                it = QListWidgetItem(QIcon(pm), cap)
                it.setFlags(it.flags() & ~Qt.ItemIsDropEnabled)
                it.setData(Qt.UserRole, uid)
                if spec.get('kind') == 'blank':
                    it.setToolTip('插入的空白页')
                else:
                    it.setToolTip(f'{spec.get("source")} — 第 {int(spec.get("page_index") or 0) + 1} 页')
                self.page_list.addItem(it)
                if uid in select_uids:
                    it.setSelected(True)
                    if first_sel_item is None:
                        first_sel_item = it
            if first_sel_item is not None:
                self.page_list.setCurrentItem(first_sel_item, QItemSelectionModel.NoUpdate)
                self.page_list.scrollToItem(first_sel_item)
        finally:
            self.page_list.blockSignals(False)
            self._syncing_list = False
        self._update_status()
        self._update_buttons()

    def _selected_indices(self) -> list[int]:
        rows = sorted({self.page_list.row(it) for it in self.page_list.selectedItems()})
        return [r for r in rows if 0 <= r < len(self._pages)]

    def _selected_uids(self) -> set[int]:
        return {
            self._pages[i]['uid']
            for i in self._selected_indices()
            if 0 <= i < len(self._pages)
        }

    def _snapshot_state(self) -> tuple[list[dict], set[int]]:
        return ([dict(p) for p in self._pages], set(self._split_uids))

    def _push_undo(self):
        self._undo_stack.append(self._snapshot_state())
        if len(self._undo_stack) > 40:
            self._undo_stack.pop(0)
        self._redo_stack.clear()
        self._dirty = True

    def _undo_edit(self):
        if not self._undo_stack:
            return
        self._redo_stack.append(self._snapshot_state())
        pages, splits = self._undo_stack.pop()
        self._pages = [dict(p) for p in pages]
        self._split_uids = set(splits)
        self._dirty = bool(self._undo_stack)
        self._rebuild_list()

    def _redo_edit(self):
        if not self._redo_stack:
            return
        self._undo_stack.append(self._snapshot_state())
        pages, splits = self._redo_stack.pop()
        self._pages = [dict(p) for p in pages]
        self._split_uids = set(splits)
        self._dirty = True
        self._rebuild_list()

    def _update_single_item(self, idx: int):
        if not (0 <= idx < len(self._pages) and idx < self.page_list.count()):
            return
        spec = self._pages[idx]
        it = self.page_list.item(idx)
        if it is None:
            return
        split_after = spec['uid'] in self._split_uids and idx < len(self._pages) - 1
        pm = _decorate_thumb(spec.get('thumb'), spec.get('rotation', 0), split_after, self._theme)
        it.setIcon(QIcon(pm))
        it.setText(self._format_card_caption(idx + 1, spec, split_after))

    def _on_rows_moved(self):
        if self._syncing_list:
            return
        uid_map = {p['uid']: p for p in self._pages}
        new_pages = []
        for i in range(self.page_list.count()):
            uid = self.page_list.item(i).data(Qt.UserRole)
            if uid in uid_map:
                new_pages.append(uid_map[uid])
        if len(new_pages) == len(self._pages) and [p['uid'] for p in new_pages] != [p['uid'] for p in self._pages]:
            self._push_undo()
            sel = self._selected_uids()
            self._pages = new_pages
            self._rebuild_list(select_uids=sel)

    def _update_status(self):
        n = len(self._pages)
        valid_cuts = sum(1 for i, p in enumerate(self._pages[:-1]) if p['uid'] in self._split_uids)
        parts_txt = f' · 已设 {valid_cuts} 处拆分点（将拆为 {valid_cuts + 1} 份）' if valid_cuts else ''
        self.status_lbl.setText(f'当前共 {n} 页{parts_txt}')

    def _update_buttons(self):
        n = len(self._pages)
        sel = self._selected_indices()
        has_sel = bool(sel)
        valid_cuts = sum(1 for i, p in enumerate(self._pages[:-1]) if p['uid'] in self._split_uids)
        for b in (
            self.insert_before_btn,
            self.insert_after_btn,
            self.rot_left_btn,
            self.rot_right_btn,
            self.dup_btn,
            self.del_btn,
            self.extract_btn,
        ):
            b.setEnabled(has_sel)
        self.inspect_btn.setEnabled(len(sel) == 1)
        self.up_btn.setEnabled(len(sel) == 1 and sel[0] > 0)
        self.down_btn.setEnabled(len(sel) == 1 and sel[0] < n - 1)
        self.split_mark_btn.setEnabled(n >= 2 and any(i < n - 1 for i in sel))
        self.clear_splits_btn.setEnabled(valid_cuts > 0)
        self.split_export_btn.setEnabled(n >= 2 and valid_cuts > 0)
        self.reverse_btn.setEnabled(n >= 2)
        if hasattr(self, 'undo_btn'):
            self.undo_btn.setEnabled(bool(self._undo_stack))
        if hasattr(self, 'redo_btn'):
            self.redo_btn.setEnabled(bool(self._redo_stack))
        self.export_btn.setEnabled(n >= 1)

    # ----------------------------------------------------------- 页面操作
    def _pick_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(self, '添加 PDF 文件', '', 'PDF 文件 (*.pdf)')
        if files:
            self._queue_load_pdfs(files)

    def _pick_insert_pdfs(self, mode: str):
        sel = self._selected_indices()
        if not sel:
            return
        anchor_idx = sel[0] if mode == 'before' else sel[-1]
        anchor_uid = self._pages[anchor_idx]['uid']
        title = '选择要插入到选中页之前的 PDF' if mode == 'before' else '选择要插入到选中页之后的 PDF'
        files, _ = QFileDialog.getOpenFileNames(self, title, self._default_dir(), 'PDF 文件 (*.pdf)')
        if files:
            self._queue_load_pdfs(files, anchor_uid=anchor_uid, mode=mode)

    def _on_external_pdfs_dropped(self, paths: list[str], row: int):
        if 0 <= row < len(self._pages):
            self._queue_load_pdfs(paths, anchor_uid=self._pages[row]['uid'], mode='after')
        else:
            self._queue_load_pdfs(paths, anchor_uid=None, mode='append')

    def _on_grid_context_menu(self, pos: QPoint):
        it = self.page_list.itemAt(pos)
        if it is None:
            return
        row = self.page_list.row(it)
        if row < 0 or row >= len(self._pages):
            return
        if not it.isSelected():
            self.page_list.clearSelection()
            self.page_list.setCurrentItem(it, QItemSelectionModel.SelectCurrent)
        menu = QMenu(self)
        menu.addAction('在此页前插入合并 PDF…', lambda: self._pick_insert_pdfs('before'))
        menu.addAction('在此页后插入合并 PDF…', lambda: self._pick_insert_pdfs('after'))
        menu.addSeparator()
        menu.addAction('在此页前插入空白页', lambda: self._insert_blank_page(before=True))
        menu.addAction('在此页后插入空白页', lambda: self._insert_blank_page(before=False))
        menu.addSeparator()
        menu.addAction('左旋 90°', lambda: self._rotate_selected(-90))
        menu.addAction('右旋 90°', lambda: self._rotate_selected(90))
        menu.addAction('复制选中页', self._duplicate_selected)
        menu.addAction('删除选中页', self._delete_selected)
        if len(self._pages) >= 2 and row < len(self._pages) - 1:
            menu.addSeparator()
            menu.addAction('在此页后设/撤拆分点', self._toggle_split_mark)
        if len(self._selected_indices()) == 1:
            menu.addAction('放大查看此页', self._inspect_selected)
        menu.exec(self.page_list.viewport().mapToGlobal(pos))

    def _rotate_selected(self, delta_deg: int):
        sel = self._selected_indices()
        if not sel:
            return
        self._push_undo()
        for i in sel:
            self._pages[i]['rotation'] = (int(self._pages[i].get('rotation') or 0) + delta_deg) % 360
            self._update_single_item(i)
        self._update_status()
        self._update_buttons()

    def _move_selected(self, delta: int):
        sel = self._selected_indices()
        if len(sel) != 1:
            return
        idx = sel[0]
        nxt = idx + delta
        if not (0 <= nxt < len(self._pages)):
            return
        self._push_undo()
        self._pages[idx], self._pages[nxt] = self._pages[nxt], self._pages[idx]
        uid = self._pages[nxt]['uid']
        self._rebuild_list(select_uids={uid})

    def _duplicate_selected(self):
        sel = self._selected_indices()
        if not sel:
            return
        self._push_undo()
        new_sel: set[int] = set()
        offset = 0
        for orig_i in sel:
            pos = orig_i + offset
            copy_spec = dict(self._pages[pos])
            copy_spec['uid'] = self._next_uid
            self._next_uid += 1
            self._pages.insert(pos + 1, copy_spec)
            new_sel.add(copy_spec['uid'])
            offset += 1
        self._rebuild_list(select_uids=new_sel)

    def _insert_blank_page(self, before: bool = False):
        self._push_undo()
        sel = self._selected_indices()
        if sel:
            insert_at = sel[0] if before else (sel[-1] + 1)
            ref = self._pages[sel[0] if before else sel[-1]]
        else:
            insert_at = 0 if before else len(self._pages)
            ref = self._pages[-1] if self._pages else {}
        blank = {
            'kind': 'blank',
            'uid': self._next_uid,
            'width_pt': float(ref.get('width_pt') or 595.28),
            'height_pt': float(ref.get('height_pt') or 841.89),
            'rotation': 0,
            'thumb': None,
        }
        self._next_uid += 1
        self._pages.insert(insert_at, blank)
        self._rebuild_list(select_uids={blank['uid']})

    def _delete_selected(self):
        sel = self._selected_indices()
        if not sel:
            return
        self._push_undo()
        del_uids = {self._pages[i]['uid'] for i in sel}
        self._pages = [p for p in self._pages if p['uid'] not in del_uids]
        self._split_uids -= del_uids
        next_sel: set[int] = set()
        if self._pages:
            pick = min(sel[0], len(self._pages) - 1)
            next_sel.add(self._pages[pick]['uid'])
        self._rebuild_list(select_uids=next_sel)

    def _toggle_split_mark(self):
        sel = [i for i in self._selected_indices() if i < len(self._pages) - 1]
        if not sel:
            return
        self._push_undo()
        for i in sel:
            uid = self._pages[i]['uid']
            if uid in self._split_uids:
                self._split_uids.remove(uid)
            else:
                self._split_uids.add(uid)
            self._update_single_item(i)
        self._update_status()
        self._update_buttons()

    def _clear_split_marks(self):
        if not self._split_uids:
            return
        self._push_undo()
        self._split_uids.clear()
        self._rebuild_list()

    def _reverse_all(self):
        if len(self._pages) < 2:
            return
        self._push_undo()
        sel = self._selected_uids()
        self._pages.reverse()
        self._rebuild_list(select_uids=sel)

    def _inspect_selected(self):
        sel = self._selected_indices()
        if len(sel) != 1:
            return
        spec = self._pages[sel[0]]
        if spec.get('kind') == 'blank':
            QMessageBox.information(self, '青雁批量工具箱', '当前选中为插入的空白页（A4 / 继承参考尺寸）。')
            return
        import pymupdf
        from PIL import Image

        src = spec.get('source')
        idx = int(spec.get('page_index') or 0)
        rot = int(spec.get('rotation') or 0) % 360
        try:
            doc = pymupdf.open(src)
            try:
                if doc.is_encrypted:
                    doc.authenticate(self._password or '')
                pix = doc[idx].get_pixmap(dpi=150, alpha=False)
            finally:
                doc.close()
            im = _rotate_pil_cw(Image.frombytes('RGB', [pix.width, pix.height], pix.samples), rot)
        except Exception as exc:
            QMessageBox.warning(self, '青雁批量工具箱', '放大预览失败：' + str(exc))
            return

        dlg = QDialog(self)
        dlg.setWindowTitle(f'第 #{sel[0] + 1} 页 · {os.path.basename(src)} 第 {idx + 1} 页')
        dlg.resize(760, 820)
        v = QVBoxLayout(dlg)
        sa = QScrollArea(dlg)
        sa.setWidgetResizable(True)
        lbl = QLabel(sa)
        lbl.setAlignment(Qt.AlignCenter)
        lbl.setPixmap(_pil_to_qpixmap(im))
        sa.setWidget(lbl)
        v.addWidget(sa, 1)
        close_b = QPushButton('关闭', dlg)
        close_b.clicked.connect(dlg.accept)
        v.addWidget(close_b, 0, Qt.AlignRight)
        dlg.exec()

    # ----------------------------------------------------------- 导出与拆分
    def _default_dir(self) -> str:
        for spec in self._pages:
            src = spec.get('source')
            if src and os.path.isfile(src):
                return os.path.dirname(src)
        return os.path.expanduser('~')

    def _export_specs(self, specs: list[dict], default_filename: str):
        if not specs:
            return
        save_path, _ = QFileDialog.getSaveFileName(
            self, '保存整理后 PDF', os.path.join(self._default_dir(), default_filename), 'PDF 文件 (*.pdf)',
        )
        if not save_path:
            return
        if not save_path.lower().endswith('.pdf'):
            save_path += '.pdf'
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = pdf_build_from_page_specs(specs, save_path, password=self._password)
        finally:
            QApplication.restoreOverrideCursor()
        if res.status == 'ok':
            self._dirty = False
            if hasattr(self._main, 'show_toast'):
                self._main.show_toast('已保存：' + os.path.basename(res.output), tone='ok')
            QMessageBox.information(self, '青雁批量工具箱', f'{res.detail}\n保存路径：{res.output}')
        else:
            QMessageBox.warning(self, '青雁批量工具箱', res.detail)

    def _export_all(self):
        self._export_specs(self._pages, '整理合并结果.pdf')

    def _export_selected(self):
        sel = self._selected_indices()
        if not sel:
            return
        specs = [self._pages[i] for i in sel]
        self._export_specs(specs, '提取选中页.pdf')

    def _export_splits(self):
        cut_indices = [i for i, p in enumerate(self._pages[:-1]) if p['uid'] in self._split_uids]
        if not cut_indices:
            return
        out_dir = QFileDialog.getExistingDirectory(self, '选择拆分输出目录', self._default_dir())
        if not out_dir:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            res = pdf_split_from_page_specs(
                self._pages, cut_indices, out_dir, stem='整理拆分', password=self._password,
            )
        finally:
            QApplication.restoreOverrideCursor()
        if res.status == 'ok':
            self._dirty = False
            if hasattr(self._main, 'show_toast'):
                self._main.show_toast(f'已拆分为 {len(res.outputs or [])} 个 PDF', tone='ok')
            QMessageBox.information(self, '青雁批量工具箱', f'{res.detail}\n输出目录：{out_dir}')
        else:
            QMessageBox.warning(self, '青雁批量工具箱', res.detail)

    # ----------------------------------------------------------- 退出清理
    def _cleanup(self):
        if self._closing:
            return
        self._closing = True
        self._pending_jobs.clear()
        w = self._worker
        self._worker = None
        if w is not None:
            w.cancel_event.set()
            try:
                w.loaded.disconnect()
                w.failed.disconnect()
            except Exception:
                pass
            if w.isRunning() and not w.wait(1500):
                w.setParent(None)
                _DETACHED_ORG_WORKERS.add(w)
                w.finished.connect(lambda _w=w: (_DETACHED_ORG_WORKERS.discard(_w), _w.deleteLater()))
            else:
                w.deleteLater()

    def _confirm_discard_if_dirty(self) -> bool:
        if not getattr(self, '_dirty', False) or self._closing:
            return True
        if os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen':
            return True
        ret = QMessageBox.question(
            self, '青雁批量工具箱',
            '当前页面整理有尚未导出的修改，确定关闭并放弃修改吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        return ret == QMessageBox.Yes

    def done(self, r: int):
        if r == QDialog.Rejected and not self._confirm_discard_if_dirty():
            return
        self._cleanup()
        super().done(r)

    def closeEvent(self, event):
        if not self._confirm_discard_if_dirty():
            event.ignore()
            return
        self._cleanup()
        super().closeEvent(event)


def parse_delete_pages_1based(spec: str, total: int) -> set[int]:
    """与 engine/ops_modules/pdf_ops.py:pdf_delete_pages 保持一致的 1 基页码解析。"""
    kill: set[int] = set()
    clean = str(spec or '').replace('，', ',').strip()
    if not clean or total <= 0:
        return kill
    for part in clean.split(','):
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            a, _, b = part.partition('-')
            if a.strip().isdigit() and b.strip().isdigit():
                lo = max(1, min(total, int(a)))
                hi = max(1, min(total, int(b)))
                kill.update(range(lo, hi + 1))
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= total:
                kill.add(p)
    return kill


class PdfOperationPreviewDialog(QDialog):
    """PDF 操作可视化缩略图预览弹窗（删除标红叉、插入高亮标注、拆分虚线、旋转/重排实时效果）。"""

    _MAX_CARDS = 40

    def __init__(
        self,
        main_win,
        files: list[str],
        options: dict,
        on_open_organizer=None,
        on_confirm_run=None,
        parent=None,
    ):
        super().__init__(parent)
        self._main = main_win
        self._theme = getattr(main_win, 'theme', None)
        self._files = [
            f for f in (files or ())
            if f and os.path.isfile(f) and os.path.splitext(f)[1].lower() == '.pdf'
        ]
        self._options = dict(options or {})
        self._password = str(self._options.get('password') or '')
        self._on_open_organizer = on_open_organizer
        self._on_confirm_run = on_confirm_run
        self._cards: list[dict] = []

        op_name = str(self._options.get('op') or self._options.get('op_name') or 'PDF 操作')
        self.setObjectName('pdfOpPreviewDialog')
        self.setWindowTitle(f'PDF 可视化预览 — {op_name}')
        self.resize(1020, 700)
        self.setMinimumSize(780, 500)

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        hdr = QHBoxLayout()
        hdr.setSpacing(10)
        title_lbl = QLabel(f'可视化预览：{op_name}', self)
        title_lbl.setProperty('role', 'title')
        hdr.addWidget(title_lbl)
        hdr.addStretch(1)
        self.file_combo = QComboBox(self)
        self.file_combo.setMinimumWidth(240)
        for fp in self._files:
            self.file_combo.addItem(os.path.basename(fp), fp)
        is_multi_single = len(self._files) > 1 and self._options.get('pdf_op') not in ('merge_toc', 'interleave')
        self.file_combo.setVisible(is_multi_single)
        self.file_combo.currentIndexChanged.connect(self._reload_preview)
        hdr.addWidget(self.file_combo)
        root.addLayout(hdr)

        self.summary_lbl = QLabel('', self)
        self.summary_lbl.setProperty('role', 'section')
        self.summary_lbl.setWordWrap(True)
        root.addWidget(self.summary_lbl)

        gcard = QFrame(self)
        gcard.setProperty('surfaceCard', True)
        gv = QVBoxLayout(gcard)
        gv.setContentsMargins(10, 10, 10, 10)
        gv.setSpacing(6)

        self.preview_list = QListWidget(gcard)
        self.preview_list.setObjectName('pdfOpPreviewGrid')
        self.preview_list.setViewMode(QListView.IconMode)
        self.preview_list.setFlow(QListView.LeftToRight)
        self.preview_list.setWrapping(True)
        self.preview_list.setResizeMode(QListView.Adjust)
        self.preview_list.setSelectionMode(QAbstractItemView.SingleSelection)
        self.preview_list.setMovement(QListView.Static)
        self.preview_list.setIconSize(QSize(132, 174))
        self.preview_list.setGridSize(QSize(166, 224))
        self.preview_list.setSpacing(8)
        self.preview_list.itemDoubleClicked.connect(self._inspect_card)
        gv.addWidget(self.preview_list, 1)

        tip_lbl = QLabel('提示：双击任意缩略图可放大查看清晰页面。红色叉号=将删除，青框=新插入/合并，虚线=拆分位置。', gcard)
        tip_lbl.setProperty('role', 'muted')
        gv.addWidget(tip_lbl)
        root.addWidget(gcard, 1)

        brow = QHBoxLayout()
        brow.setSpacing(8)
        self.org_btn = QPushButton('打开可视化页面整理工作台…', self)
        self.org_btn.setProperty('chip', True)
        self.org_btn.setCursor(Qt.PointingHandCursor)
        self.org_btn.setVisible(callable(self._on_open_organizer))
        self.org_btn.clicked.connect(self._jump_organizer)
        brow.addWidget(self.org_btn)
        brow.addStretch(1)

        self.close_btn = QPushButton('关闭', self)
        self.close_btn.clicked.connect(self.reject)
        brow.addWidget(self.close_btn)

        self.run_btn = QPushButton('确认并开始处理', self)
        self.run_btn.setProperty('accent', True)
        self.run_btn.setVisible(callable(self._on_confirm_run))
        self.run_btn.clicked.connect(self._confirm_run)
        brow.addWidget(self.run_btn)
        root.addLayout(brow)

        self._reload_preview()

    def _render_thumbs(self, path: str, max_pages: int | None = None,
                       from_end: bool = False) -> tuple[list[dict], int]:
        import pymupdf
        from PIL import Image

        doc = pymupdf.open(path)
        try:
            if doc.is_encrypted:
                ok = doc.authenticate(self._password or '')
                if not ok or doc.is_encrypted:
                    raise RuntimeError('PDF 已加密且口令不对')
            total = len(doc)
            limit = total if max_pages is None else min(total, max_pages)
            if from_end:
                indices = list(range(total - 1, max(-1, total - 1 - limit), -1))
            else:
                indices = list(range(limit))
            items = []
            for i in indices:
                pg = doc[i]
                scale = 200.0 / max(1.0, float(pg.rect.height))
                pix = pg.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=False)
                im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
                items.append({
                    'kind': 'page',
                    'source': path,
                    'page_index': i,
                    'rotation': 0,
                    'thumb': im,
                })
            return items, total
        finally:
            doc.close()

    def _reload_preview(self):
        self.preview_list.clear()
        self._cards = []
        if not self._files:
            self.summary_lbl.setText('未选择有效的 PDF 文件')
            return

        pdf_op = str(self._options.get('pdf_op') or '')
        cur_path = self.file_combo.currentData() or self._files[0]
        summary_txt = ''
        cards: list[dict] = []

        try:
            if pdf_op == 'merge_toc':
                total_all = 0
                for fp in self._files:
                    rem = max(0, self._MAX_CARDS - len(cards))
                    items, n_f = self._render_thumbs(fp, max_pages=rem if rem > 0 else 0)
                    total_all += n_f
                    for idx_p, it in enumerate(items):
                        it['caption'] = f'#{len(cards) + 1} · {os.path.basename(fp)[:10]} p{idx_p + 1}'
                        it['split_after'] = (idx_p == len(items) - 1 and fp != self._files[-1])
                        it['badge'] = ''
                        cards.append(it)
                summary_txt = f'将按顺序合并 {len(self._files)} 份 PDF，预计共 {total_all} 页（并自动生成书签目录）'
                if total_all > len(cards):
                    summary_txt += f' · 预览显示前 {len(cards)} 页'

            elif pdf_op == 'interleave':
                if len(self._files) < 2:
                    items, n_f = self._render_thumbs(self._files[0], max_pages=self._MAX_CARDS)
                    for i, it in enumerate(items):
                        it['caption'] = f'#{i + 1} · 正面 p{i + 1}'
                        it['badge'] = ''
                        cards.append(it)
                    summary_txt = '双面奇偶交叉合并需要至少 2 份 PDF（正面奇数页 + 反面偶数页）'
                else:
                    rev_even = bool(self._options.get('reverse_even', True))
                    odd_items, n_odd = self._render_thumbs(self._files[0], max_pages=self._MAX_CARDS)
                    even_items, n_even = self._render_thumbs(
                        self._files[1], max_pages=self._MAX_CARDS, from_end=rev_even,
                    )
                    m = max(len(odd_items), len(even_items))
                    for i in range(m):
                        if i < len(odd_items) and len(cards) < self._MAX_CARDS:
                            it = dict(odd_items[i])
                            it['caption'] = f'#{len(cards) + 1} · 正 p{it["page_index"] + 1}'
                            it['badge'] = ''
                            cards.append(it)
                        if i < len(even_items) and len(cards) < self._MAX_CARDS:
                            it = dict(even_items[i])
                            it['caption'] = f'#{len(cards) + 1} · 反 p{it["page_index"] + 1}'
                            it['badge'] = 'insert'
                            cards.append(it)
                    summary_txt = f'交叉合并：正面 {n_odd} 页 + 反面 {n_even} 页（{"倒序" if rev_even else "正序"}），预计共 {n_odd + n_even} 页'
                    if n_odd + n_even > len(cards):
                        summary_txt += f' · 预览显示前 {len(cards)} 页'

            else:
                items, total = self._render_thumbs(cur_path, max_pages=self._MAX_CARDS)
                trunc = total > len(items)

                if pdf_op == 'del_pages':
                    spec = str(self._options.get('pages_spec') or '').strip()
                    kill = parse_delete_pages_1based(spec, total)
                    kept_seq = 0
                    for it in items:
                        pno = it['page_index'] + 1
                        if pno in kill:
                            it['badge'] = 'delete'
                            it['caption'] = f'#{pno} · 将删除'
                        else:
                            kept_seq += 1
                            it['badge'] = ''
                            it['caption'] = f'#{pno} → 新#{kept_seq}' if kill else f'#{pno}'
                        cards.append(it)
                    if not spec:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 尚未填写要删除的页码（可对照下方页号填写，或点左下角进入工作台点击删页）'
                    elif not kill:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 当前页码「{spec}」未命中任何有效页'
                    elif len(kill) >= total:
                        summary_txt = f'警告：{os.path.basename(cur_path)} 共 {total} 页，当前页码将删光全部页面，执行时会被安全拦截'
                    else:
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将删除 {len(kill)} 页（红叉标注），剩余 {total - len(kill)} 页'

                elif pdf_op == 'insert_pdf':
                    ins_path = str(self._options.get('insert_pdf_path') or '').strip()
                    ins_at = max(1, int(self._options.get('insert_at') or 1))
                    before = '后' not in str(self._options.get('insert_position') or '指定页之前')
                    if not ins_path or not os.path.isfile(ins_path):
                        for it in items:
                            it['badge'] = ''
                            it['caption'] = f'#{it["page_index"] + 1}'
                            cards.append(it)
                        summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 尚未选择待插入的 PDF 文件'
                    else:
                        ins_items, ins_total = self._render_thumbs(ins_path, max_pages=self._MAX_CARDS)
                        pos_idx = max(0, min(total, (ins_at - 1) if before else ins_at))
                        combined = []
                        if pos_idx <= len(items):
                            for it in items[:pos_idx]:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                            for it in ins_items:
                                combined.append((it, 'insert', f'新插 p{it["page_index"] + 1}'))
                            for it in items[pos_idx:]:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                        else:
                            for it in items:
                                combined.append((it, '', f'原#{it["page_index"] + 1}'))
                            for it in ins_items:
                                combined.append((it, 'insert', f'新插 p{it["page_index"] + 1}'))
                        for idx_c, (it, badge, lbl) in enumerate(combined[:self._MAX_CARDS], 1):
                            it2 = dict(it)
                            it2['badge'] = badge
                            it2['caption'] = f'#{idx_c} · {lbl}'
                            cards.append(it2)
                        ref_p = min(ins_at, max(1, total))
                        summary_txt = (
                            f'将在 {os.path.basename(cur_path)} 第 {ref_p} 页{"之前" if before else "之后"}'
                            f'插入 {os.path.basename(ins_path)}（{ins_total} 页），合并后预计共 {total + ins_total} 页'
                        )
                        if pos_idx > len(items):
                            summary_txt += f'（插入位置在第 {len(items)} 页之后，当前预览仅展示前 {len(items)} 原页与新插页示意）'

                elif pdf_op == 'extract':
                    pf = max(1, int(self._options.get('page_from') or 1))
                    pt = int(self._options.get('page_to') or 0)
                    hi = total if pt <= 0 else min(total, pt)
                    kept_cnt = max(0, hi - pf + 1) if pf <= hi else 0
                    for it in items:
                        pno = it['page_index'] + 1
                        if pf <= pno <= hi:
                            it['badge'] = ''
                            it['caption'] = f'#{pno} · 保留'
                        else:
                            it['badge'] = 'dim'
                            it['caption'] = f'#{pno} · 不保留'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将提取第 {pf}–{hi} 页（共 {kept_cnt} 页）'

                elif pdf_op == 'rotate':
                    angle = int(self._options.get('angle') or 90) % 360
                    for it in items:
                        it['rotation'] = angle
                        it['badge'] = ''
                        it['caption'] = f'#{it["page_index"] + 1} · {angle}°'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 全部页面将顺时针旋转 {angle}°'

                elif pdf_op == 'insert_blank':
                    ins_at = max(1, min(total + 1, int(self._options.get('insert_at') or 1)))
                    seq = []
                    for it in items:
                        if it['page_index'] + 1 == ins_at:
                            seq.append({'kind': 'blank', 'source': '', 'page_index': 0, 'rotation': 0, 'thumb': None, 'badge': 'insert', 'caption': f'#{len(seq) + 1} · 空白页'})
                        it['badge'] = ''
                        it['caption'] = f'#{len(seq) + 1} · 原#{it["page_index"] + 1}'
                        seq.append(it)
                    if ins_at > total and len(seq) < self._MAX_CARDS:
                        seq.append({'kind': 'blank', 'source': '', 'page_index': 0, 'rotation': 0, 'thumb': None, 'badge': 'insert', 'caption': f'#{len(seq) + 1} · 空白页'})
                    cards = seq[:self._MAX_CARDS]
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 将在第 {ins_at} 页前插入空白页（共 {total + 1} 页）'

                elif pdf_op == 'reorder':
                    mode = str(self._options.get('reorder_mode') or '页面倒序')
                    if '倒序' in mode:
                        seq, _ = self._render_thumbs(cur_path, max_pages=self._MAX_CARDS, from_end=True)
                    elif '奇' in mode:
                        seq = [it for it in items if (it['page_index'] + 1) % 2 == 1]
                    else:
                        seq = [it for it in items if (it['page_index'] + 1) % 2 == 0]
                    for idx_c, it in enumerate(seq, 1):
                        it['badge'] = ''
                        it['caption'] = f'#{idx_c} · 原#{it["page_index"] + 1}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 模式：{mode}'

                elif pdf_op == 'split':
                    chunk = max(1, int(self._options.get('chunk_size') or 1))
                    parts = (total + chunk - 1) // chunk if total else 0
                    for idx_i, it in enumerate(items):
                        pno = it['page_index'] + 1
                        it['split_after'] = (pno % chunk == 0 and idx_i < len(items) - 1)
                        it['badge'] = ''
                        it['caption'] = f'#{pno} · 第 {(pno - 1) // chunk + 1} 份'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 每 {chunk} 页拆分，预计生成 {parts} 份 PDF'

                elif pdf_op == 'split_ranges':
                    from engine.pdf_studio_ops import parse_page_indices_1based
                    raw_r = str(self._options.get('split_ranges') or '').replace('；', ';').strip()
                    segments = [s.strip() for s in raw_r.split(';') if s.strip()]
                    cut_pages = set()
                    for seg in segments:
                        try:
                            idxs = parse_page_indices_1based(seg, total)
                            if idxs:
                                cut_pages.add(idxs[-1] + 1)
                        except ValueError:
                            pass
                    for idx_i, it in enumerate(items):
                        pno = it['page_index'] + 1
                        it['split_after'] = (pno in cut_pages and idx_i < len(items) - 1)
                        it['badge'] = ''
                        it['caption'] = f'#{pno}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页 · 自定义页段数：{len(segments)} 份'

                else:
                    for it in items:
                        it['badge'] = ''
                        it['caption'] = f'#{it["page_index"] + 1}'
                        cards.append(it)
                    summary_txt = f'{os.path.basename(cur_path)} 共 {total} 页'

                if trunc:
                    summary_txt += f'（仅展示前 {self._MAX_CARDS} 页缩略图，执行时会处理全部 {total} 页）'
        except Exception as exc:
            summary_txt = f'预览加载失败：{exc}'

        self.summary_lbl.setText(summary_txt)
        self._cards = cards
        for spec in cards:
            pm = _decorate_thumb(
                spec.get('thumb'),
                int(spec.get('rotation') or 0),
                bool(spec.get('split_after', False)),
                self._theme,
                badge=str(spec.get('badge') or ''),
            )
            it = QListWidgetItem(QIcon(pm), str(spec.get('caption') or ''))
            if spec.get('kind') == 'blank':
                it.setToolTip('插入的空白页')
            else:
                it.setToolTip(f'{spec.get("source")} — 第 {int(spec.get("page_index") or 0) + 1} 页')
            self.preview_list.addItem(it)

    def _inspect_card(self, item: QListWidgetItem):
        row = self.preview_list.row(item)
        if row < 0 or row >= len(self._cards):
            return
        spec = self._cards[row]
        if spec.get('kind') == 'blank':
            QMessageBox.information(self, '青雁批量工具箱', '此处为即将插入的空白页。')
            return
        import pymupdf
        from PIL import Image

        src = spec.get('source')
        idx = int(spec.get('page_index') or 0)
        rot = int(spec.get('rotation') or 0) % 360
        try:
            doc = pymupdf.open(src)
            try:
                if doc.is_encrypted:
                    doc.authenticate(self._password or '')
                pix = doc[idx].get_pixmap(dpi=150, alpha=False)
                im = _rotate_pil_cw(Image.frombytes('RGB', [pix.width, pix.height], pix.samples), rot)
            finally:
                doc.close()
        except Exception as exc:
            QMessageBox.warning(self, '青雁批量工具箱', '放大预览失败：' + str(exc))
            return

        dlg = QDialog(self)
        dlg.setWindowTitle(f'{spec.get("caption")} · {os.path.basename(src)} 第 {idx + 1} 页')
        dlg.resize(760, 820)
        v = QVBoxLayout(dlg)
        sa = QScrollArea(dlg)
        sa.setWidgetResizable(True)
        lbl = QLabel(sa)
        lbl.setAlignment(Qt.AlignCenter)
        lbl.setPixmap(_pil_to_qpixmap(im))
        sa.setWidget(lbl)
        v.addWidget(sa, 1)
        close_b = QPushButton('关闭', dlg)
        close_b.clicked.connect(dlg.accept)
        v.addWidget(close_b, 0, Qt.AlignRight)
        dlg.exec()

    def _jump_organizer(self):
        self.accept()
        if callable(self._on_open_organizer):
            QTimer.singleShot(0, self._on_open_organizer)

    def _confirm_run(self):
        self.accept()
        if callable(self._on_confirm_run):
            QTimer.singleShot(0, self._on_confirm_run)
