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

from PySide6.QtCore import QItemSelectionModel, QPoint, QRectF, QSize, Qt, QThread, QTimer, Signal
from PySide6.QtGui import (
    QColor,
    QIcon,
    QImage,
    QPainter,
    QPen,
    QPixmap,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListView,
    QListWidget,
    QListWidgetItem,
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


def _decorate_thumb(raw_im, rotation: int, split_after: bool, theme=None) -> QPixmap:
    """生成带圆润投影纸框、实时旋转效果及右缘拆分标记的缩略图。"""
    box_w, box_h = 132, 174
    pm = QPixmap(box_w, box_h)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing, True)
    p.setRenderHint(QPainter.SmoothPixmapTransform, True)

    accent = QColor(getattr(theme, 'ACCENT', '#0F6B6B'))
    line_c = QColor(getattr(theme, 'c', {}).get('LINE2', '#CAD4CF'))
    muted_c = QColor(getattr(theme, 'MUTED', '#647471'))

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

    p.setBrush(Qt.NoBrush)
    p.setPen(QPen(line_c, 1.0))
    p.drawRect(paper_rect)

    if split_after:
        bar_x = float(box_w - 6)
        p.setPen(QPen(accent, 3.0, Qt.DashLine))
        p.drawLine(QPoint(round(bar_x), 8), QPoint(round(bar_x), box_h - 8))
    p.end()
    return pm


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
                items = pdf_render_page_thumbnails(fp, thumb_height=200, password=self.password)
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
        self._pending_paths: list[str] = []
        self._req_seq = 0
        self._closing = False
        self._syncing_list = False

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

        self.page_list = QListWidget(gcard)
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
        self.page_list.itemSelectionChanged.connect(self._update_buttons)
        self.page_list.itemDoubleClicked.connect(lambda _it: self._inspect_selected())
        self.page_list.model().rowsMoved.connect(lambda *_: QTimer.singleShot(0, self._on_rows_moved))
        gv.addWidget(self.page_list, 1)

        hint_lbl = QLabel('提示：支持按住 Ctrl/Shift 多选，直接拖拽缩略图调整页序，双击页面高清放大核对。右侧青色虚线代表拆文件断点。', gcard)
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
    def _queue_load_pdfs(self, paths: list[str]):
        if self._closing:
            return
        if self._worker is not None and self._worker.isRunning():
            self._pending_paths.extend(paths)
            return
        self._start_load_worker(paths)

    def _start_load_worker(self, paths: list[str]):
        self._req_seq += 1
        req_id = self._req_seq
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
        for item in items:
            entry = dict(item)
            entry['uid'] = self._next_uid
            self._next_uid += 1
            self._pages.append(entry)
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
            if self._pending_paths:
                nxt = list(self._pending_paths)
                self._pending_paths.clear()
                self._start_load_pdfs(nxt)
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
        for b in (self.rot_left_btn, self.rot_right_btn, self.dup_btn, self.del_btn, self.extract_btn):
            b.setEnabled(has_sel)
        self.inspect_btn.setEnabled(len(sel) == 1)
        self.up_btn.setEnabled(len(sel) == 1 and sel[0] > 0)
        self.down_btn.setEnabled(len(sel) == 1 and sel[0] < n - 1)
        self.split_mark_btn.setEnabled(n >= 2 and any(i < n - 1 for i in sel))
        self.clear_splits_btn.setEnabled(valid_cuts > 0)
        self.split_export_btn.setEnabled(n >= 2 and valid_cuts > 0)
        self.reverse_btn.setEnabled(n >= 2)
        self.export_btn.setEnabled(n >= 1)

    # ----------------------------------------------------------- 页面操作
    def _pick_pdfs(self):
        files, _ = QFileDialog.getOpenFileNames(self, '添加 PDF 文件', '', 'PDF 文件 (*.pdf)')
        if files:
            self._queue_load_pdfs(files)

    def _rotate_selected(self, delta_deg: int):
        sel = self._selected_indices()
        if not sel:
            return
        sel_uids = set()
        for i in sel:
            self._pages[i]['rotation'] = (int(self._pages[i].get('rotation') or 0) + delta_deg) % 360
            sel_uids.add(self._pages[i]['uid'])
        self._rebuild_list(select_uids=sel_uids)

    def _move_selected(self, delta: int):
        sel = self._selected_indices()
        if len(sel) != 1:
            return
        idx = sel[0]
        nxt = idx + delta
        if not (0 <= nxt < len(self._pages)):
            return
        self._pages[idx], self._pages[nxt] = self._pages[nxt], self._pages[idx]
        uid = self._pages[nxt]['uid']
        self._rebuild_list(select_uids={uid})

    def _duplicate_selected(self):
        sel = self._selected_indices()
        if not sel:
            return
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

    def _insert_blank_page(self):
        sel = self._selected_indices()
        insert_at = (sel[-1] + 1) if sel else len(self._pages)
        ref = self._pages[sel[-1]] if sel else (self._pages[-1] if self._pages else {})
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
        sel_uids = self._selected_uids()
        for i in sel:
            uid = self._pages[i]['uid']
            if uid in self._split_uids:
                self._split_uids.remove(uid)
            else:
                self._split_uids.add(uid)
        self._rebuild_list(select_uids=sel_uids)

    def _clear_split_marks(self):
        self._split_uids.clear()
        self._rebuild_list()

    def _reverse_all(self):
        if len(self._pages) < 2:
            return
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
            if doc.is_encrypted:
                doc.authenticate(self._password or '')
            pix = doc[idx].get_pixmap(dpi=150, alpha=False)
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
        self._pending_paths.clear()
        if self._worker is not None:
            self._worker.cancel_event.set()
            if self._worker.isRunning():
                self._worker.wait(5000)

    def done(self, r: int):
        self._cleanup()
        super().done(r)

    def closeEvent(self, event):
        self._cleanup()
        super().closeEvent(event)
