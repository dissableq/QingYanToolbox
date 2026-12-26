# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 合并与拆分页面。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QCheckBox, QFileDialog, QFormLayout, QFrame,
                               QHBoxLayout, QLabel, QListWidget, QMessageBox,
                               QPushButton, QSpinBox, QVBoxLayout, QWidget)

from app import icons
from app.design import PageHeader
from app.layouts import WrapRow
from app.pages.base import install_scroll_wheel_guard, make_combo


class FileDropList(QListWidget):
    """支持外部文件拖入与内部顺序拖动的文件列表。"""
    paths_dropped = Signal(list)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event):
        if event.mimeData().hasUrls():
            existing = {os.path.normcase(os.path.abspath(self.item(i).text())) for i in range(self.count())}
            added = []
            for url in event.mimeData().urls():
                p = url.toLocalFile()
                if not p or not os.path.isfile(p):
                    continue
                key = os.path.normcase(os.path.abspath(p))
                if key in existing:
                    continue
                existing.add(key)
                self.addItem(p)
                added.append(p)
            self.paths_dropped.emit(added)
            event.acceptProposedAction()
        else:
            super().dropEvent(event)


class MergePage(QWidget):
    """多格式合并与 PDF 按页拆分页面。"""
    title = '合并与拆分'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self._last_out_path = ''
        self.setAcceptDrops(True)
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '合并与拆分', 'merge',
            '把多个 PDF / Word / 文本 / Excel / 图片按列表顺序合并为一个文件；PDF 支持按页数拆分；图片支持拼接长图或合并 PDF。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        list_card = QFrame()
        list_card.setProperty('surfaceCard', True)
        lv = QVBoxLayout(list_card)
        lv.setContentsMargins(16, 14, 16, 12)
        lv.setSpacing(10)
        lhdr = QLabel('待处理文件列表（支持直接拖入或上下拖动排序）')
        lhdr.setProperty('role', 'section')
        lv.addWidget(lhdr)

        self.listw = FileDropList()
        self.listw.paths_dropped.connect(lambda paths: self.main.show_status(f'已拖入 {len(paths)} 个文件'))
        self.listw.setAcceptDrops(True)
        self.listw.setDragDropMode(QListWidget.InternalMove)
        lv.addWidget(self.listw, 1)

        brow = WrapRow()
        for text, cb in (('添加文件', self.add_files),
                         ('移除选中', self.remove_sel),
                         ('清空列表', self.clear_list),
                         ('上移', lambda: self.move(-1)),
                         ('下移', lambda: self.move(1))):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(cb)
            brow.addWidget(b)
        self.org_btn = QPushButton('可视化页面整理工作台…')
        self.org_btn.setProperty('chip', True)
        self.org_btn.setCursor(Qt.PointingHandCursor)
        self.org_btn.setToolTip('将列表中的 PDF 载入缩略图网格自由拖拽排序、单页旋转、插空白页或按断点拆分')
        self.org_btn.clicked.connect(self.open_organizer)
        brow.addWidget(self.org_btn)
        brow.addStretch(1)
        lv.addLayout(brow)
        v.addWidget(list_card, 1)

        opt_card = QFrame()
        opt_card.setProperty('surfaceCard', True)
        ov = QVBoxLayout(opt_card)
        ov.setContentsMargins(16, 12, 16, 12)
        form = QFormLayout()
        form.setSpacing(10)
        self.type_box = make_combo((
            'PDF 合并', 'PDF 合并(自动生成书签目录)', 'PDF 双面扫描奇偶交叉合并',
            'PDF 每 N 页拆分', '文本合并',
            'Word 合并(追加段落)', 'Excel 合并(多 Sheet)',
            'Excel 纵向合并(同结构单 Sheet)',
            'PPT 合并', '图片拼接长图', '图片合并 PDF',
        ))
        form.addRow('合并类型', self.type_box)
        self.chunk = QSpinBox()
        self.chunk.setValue(1)
        self.chunk.setRange(1, 10000)
        install_scroll_wheel_guard(self.chunk)
        form.addRow('每份页数(拆分)', self.chunk)
        self.pdf_bookmarks_cb = QCheckBox('合并 PDF 时按原文件名自动生成一级书签目录', opt_card)
        self.pdf_bookmarks_cb.setChecked(True)
        form.addRow('PDF 目录书签', self.pdf_bookmarks_cb)
        self.reverse_even_cb = QCheckBox('反面（第 2 个 PDF）为倒序扫描', opt_card)
        self.reverse_even_cb.setChecked(True)
        form.addRow('双面顺序', self.reverse_even_cb)
        self._merge_form = form
        ov.addLayout(form)
        v.addWidget(opt_card)
        self.type_box.currentTextChanged.connect(self._sync_mode_fields)
        self._sync_mode_fields(self.type_box.currentText())

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(12)
        self.run = QPushButton('执行合并/拆分')
        self.run.setProperty('accent', True)
        self.run.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run.setCursor(Qt.PointingHandCursor)
        self.run.clicked.connect(self.do_merge)
        self.status = QLabel('')
        self.status.setProperty('role', 'section')
        self.status.setWordWrap(True)
        self.open_out_btn = QPushButton('打开输出位置')
        self.open_out_btn.setCursor(Qt.PointingHandCursor)
        self.open_out_btn.setVisible(False)
        self.open_out_btn.clicked.connect(self._open_last_output)
        ab_l.addWidget(self.run)
        ab_l.addWidget(self.status, 1)
        ab_l.addWidget(self.open_out_btn)
        v.addWidget(action_bar)

    def refresh_theme_icons(self):
        if hasattr(self, 'run'):
            self.run.setIcon(icons.get_icon('play', 15, '#FFFFFF'))

    def add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, '选择文件(按住 Ctrl 多选)')
        for f in files:
            self.listw.addItem(f)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        existing = {os.path.normcase(os.path.abspath(self.listw.item(i).text())) for i in range(self.listw.count())}
        n = 0
        skipped_dirs = 0
        for url in event.mimeData().urls():
            p = url.toLocalFile()
            if not p or not os.path.exists(p):
                continue
            if not os.path.isfile(p):
                skipped_dirs += 1
                continue
            key = os.path.normcase(os.path.abspath(p))
            if key in existing:
                continue
            existing.add(key)
            self.listw.addItem(p)
            n += 1
        if n:
            msg = f'已从拖放加入 {n} 个文件' + (f'（已忽略 {skipped_dirs} 个文件夹）' if skipped_dirs else '')
            self.main.show_status(msg)
        elif skipped_dirs:
            self.main.show_status('合并与拆分仅支持拖入文件，不支持文件夹')

    def _sync_mode_fields(self, kind: str):
        is_pdf_merge = (kind == 'PDF 合并')
        is_split = (kind == 'PDF 每 N 页拆分')
        is_duplex = (kind == 'PDF 双面扫描奇偶交叉合并')
        self.pdf_bookmarks_cb.setEnabled(is_pdf_merge)
        self.pdf_bookmarks_cb.setVisible(is_pdf_merge)
        lbl_b = self._merge_form.labelForField(self.pdf_bookmarks_cb)
        if lbl_b is not None:
            lbl_b.setVisible(is_pdf_merge)
        self.chunk.setEnabled(is_split)
        self.chunk.setVisible(is_split)
        lbl_c = self._merge_form.labelForField(self.chunk)
        if lbl_c is not None:
            lbl_c.setVisible(is_split)
        self.reverse_even_cb.setEnabled(is_duplex)
        self.reverse_even_cb.setVisible(is_duplex)
        lbl_r = self._merge_form.labelForField(self.reverse_even_cb)
        if lbl_r is not None:
            lbl_r.setVisible(is_duplex)

    _sync_merge_options = _sync_mode_fields

    def open_organizer(self):
        from app.pdf_organizer_dialog import PdfOrganizerDialog

        pdfs = [
            self.listw.item(i).text()
            for i in range(self.listw.count())
            if self.listw.item(i).text().lower().endswith('.pdf')
        ]
        dlg = PdfOrganizerDialog(self.main, initial_pdfs=pdfs, parent=self)
        dlg.exec()

    def clear_list(self):
        self.listw.clear()
        self.status.setText('')
        self._last_out_path = ''
        if hasattr(self, 'open_out_btn'):
            self.open_out_btn.setVisible(False)

    def _open_last_output(self):
        p = self._last_out_path
        if not p:
            return
        target = p if os.path.isdir(p) else os.path.dirname(os.path.abspath(p))
        if target and os.path.exists(target):
            self.main.open_path(target)

    def remove_sel(self):
        for item in self.listw.selectedItems():
            self.listw.takeItem(self.listw.row(item))

    def move(self, delta):
        row = self.listw.currentRow()
        n = self.listw.count()
        if row < 0 or n == 0:
            return
        new = max(0, min(n - 1, row + delta))
        if new == row:
            return
        item = self.listw.takeItem(row)
        self.listw.insertItem(new, item)
        self.listw.setCurrentRow(new)

    def do_merge(self):
        from engine.core import BatchWorker, TaskSpec
        from engine.merge_ops import merge_files
        if getattr(self.main, '_task_running', False) or any(getattr(p, 'worker', None) is not None and p.worker.isRunning()
               for p in self.main.pages):
            QMessageBox.information(self, self.main.APP_NAME, '请等待当前任务完成。')
            return
        files = [self.listw.item(i).text() for i in range(self.listw.count())]
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先添加要合并的文件')
            return
        kind = self.type_box.currentText()
        if kind == 'PDF 双面扫描奇偶交叉合并' and len(files) < 2:
            QMessageBox.information(self, self.main.APP_NAME, '双面扫描奇偶交叉合并至少需要 2 个 PDF 文件（正面 + 反面）')
            return
        if kind.endswith('合并') or '合并(' in kind or kind in ('图片拼接长图', '图片合并 PDF'):
            if len(files) < 2 and kind != 'PDF 合并(自动生成书签目录)':
                ret = QMessageBox.question(
                    self, self.main.APP_NAME,
                    f'当前仅添加了 {len(files)} 个文件，确定仍要执行「{kind}」吗？',
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
                if ret != QMessageBox.Yes:
                    return
        if kind == 'PDF 每 N 页拆分':
            out = QFileDialog.getExistingDirectory(self, '选择拆分输出目录')
        else:
            extension = {'PDF 合并': 'pdf',
                         'PDF 合并(自动生成书签目录)': 'pdf',
                         'PDF 双面扫描奇偶交叉合并': 'pdf',
                         '文本合并': 'txt', 'Word 合并(追加段落)': 'docx',
                         'Excel 合并(多 Sheet)': 'xlsx',
                         'Excel 纵向合并(同结构单 Sheet)': 'xlsx',
                         'PPT 合并': 'pptx',
                         '图片拼接长图': 'png', '图片合并 PDF': 'pdf'}[kind]
            out, _ = QFileDialog.getSaveFileName(self, '保存结果', 'merged.' + extension,
                                                 '*.' + extension)
        if not out:
            return
        spec = TaskSpec('merge', self.title, [files[0]],
                        {'files': files, 'type': kind, 'destination': out,
                         'chunk': self.chunk.value(),
                         'pdf_bookmarks': self.pdf_bookmarks_cb.isChecked(),
                         'reverse_even': bool(self.reverse_even_cb.isChecked())})
        self.worker = BatchWorker(spec, merge_files, self.main.RECORDS_DIR, self.main.UNDO_MANIFEST)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.finished_all.connect(self._merge_finished)
        self.worker.cancelled.connect(lambda: self._merge_finished(self.worker.results, ''))
        self.main.set_running(True, self.title)
        self.run.setEnabled(False)
        self.status.setText('正在处理，请稍候…')
        self.worker.start()

    def _merge_finished(self, results, task_id):
        self.run.setEnabled(True)
        self.main.set_running(False)
        self.main.records_dirty = True
        if results:
            r = results[0]
            self.status.setText(('完成 · ' if r.status == 'ok' else '未完成 · ') + r.detail +
                                (' → ' + r.output if r.output else ''))
            if r.status == 'ok' and r.output and os.path.exists(r.output):
                self._last_out_path = r.output
                self.open_out_btn.setVisible(True)
            else:
                self._last_out_path = ''
                self.open_out_btn.setVisible(False)
        else:
            self.status.setText('任务已取消')
            self._last_out_path = ''
            self.open_out_btn.setVisible(False)
