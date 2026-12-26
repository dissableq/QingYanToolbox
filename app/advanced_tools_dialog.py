# -*- coding: utf-8 -*-
"""扩展办公工具可视化中心：统一提供对账合并、证照拼版、发票台账、印章增强、监控目录、批量套打与归档书签 7 个界面。"""
from __future__ import annotations

import os
import sys
from typing import Callable, Optional

from PySide6.QtCore import Qt, QThread, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app.pages.base import make_combo
from app.ui_utils import open_local_path, retire_qthread
from engine import (
    archive_ops,
    imposition_ops,
    invoice_ops,
    mail_merge_ops,
    reconcile_ops,
    stamp_ops,
    watch_folder,
)
from engine.office_ops import _uniq_path
from engine.safety import atomic_save
from engine.store import ParamStore


class _DropLineEdit(QLineEdit):
    """支持直接拖放文件或文件夹的路径输入框。"""

    def __init__(self, mode: str = 'file', parent=None):
        super().__init__(parent)
        self._mode = mode
        self.setAcceptDrops(True)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return
        super().dragMoveEvent(event)

    def dropEvent(self, event):
        if not event.mimeData().hasUrls():
            super().dropEvent(event)
            return
        raw_paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
        paths = [p for p in raw_paths if os.path.exists(p)]
        if not paths:
            event.ignore()
            return
        if self._mode == 'dir':
            target = next((p for p in paths if os.path.isdir(p)), '')
            if not target:
                target = os.path.dirname(os.path.abspath(paths[0]))
            self.setText(target)
        elif self._mode == 'files':
            files = [p for p in paths if os.path.isfile(p)]
            self.setText('||'.join(files or paths))
        else:
            first_file = next((p for p in paths if os.path.isfile(p)), paths[0])
            self.setText(first_file)
        event.acceptProposedAction()


class _AdvTaskWorker(QThread):
    """在后台线程执行扩展工具任务，避免大文件处理阻塞界面。"""

    succeeded = Signal(object)
    failed = Signal(str)

    def __init__(self, work_fn: Callable[[], object], parent=None):
        super().__init__(parent)
        self._work_fn = work_fn
        self._cancelled = False

    def cancel(self):
        self._cancelled = True

    def run(self):
        try:
            result = self._work_fn()
            if not self._cancelled:
                self.succeeded.emit(result)
        except Exception as exc:
            if not self._cancelled:
                self.failed.emit(str(exc))


def _pick_row(parent: QWidget, placeholder: str, mode: str = 'file', flt: str = '') -> tuple[QHBoxLayout, QLineEdit]:
    row = QHBoxLayout()
    edit = _DropLineEdit(mode=mode, parent=parent)
    edit.setClearButtonEnabled(True)
    edit.setPlaceholderText(placeholder)
    btn = QPushButton('浏览')

    def _browse():
        if mode == 'dir':
            p = QFileDialog.getExistingDirectory(parent, '选择目录')
            if p:
                edit.setText(p)
        elif mode == 'files':
            ps, _ = QFileDialog.getOpenFileNames(parent, '选择文件', '', flt)
            if ps:
                edit.setText('||'.join(ps))
        else:
            p, _ = QFileDialog.getOpenFileName(parent, '选择文件', '', flt)
            if p:
                edit.setText(p)

    btn.clicked.connect(_browse)
    row.addWidget(edit, 1)
    row.addWidget(btn)
    return row, edit


def _open_directory(path: str) -> None:
    if not path:
        return
    target = path if os.path.isdir(path) else os.path.dirname(os.path.abspath(path))
    open_local_path(target, show_error=False)


class AdvancedToolsDialog(QDialog):
    """青雁扩展工具箱可视化窗口（纯离线本地执行，后台线程防卡顿，零非 BMP Emoji）。"""

    _watch_file_detected = Signal(str)

    def __init__(self, parent=None, initial_tab: int = 0):
        super().__init__(parent)
        self.setWindowTitle('青雁扩展办公工具箱')
        self.resize(820, 560)
        self.setMinimumSize(660, 460)
        self._watcher: Optional[watch_folder.WatchFolderService] = None
        self._worker: Optional[_AdvTaskWorker] = None
        self._main = parent
        self._last_out_dir: str = ''
        self._action_btns: list[QPushButton] = []
        self._watch_file_detected.connect(self._on_watch_file_detected)

        root = QVBoxLayout(self)
        root.setContentsMargins(16, 14, 16, 14)
        root.setSpacing(10)

        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_reconcile_tab(), 'Excel 对账/合并')
        self.tabs.addTab(self._build_imposition_tab(), '证照/票据拼版')
        self.tabs.addTab(self._build_invoice_tab(), '发票台账/重命名')
        self.tabs.addTab(self._build_stamp_tab(), '印章/扫描增强')
        self.tabs.addTab(self._build_watch_tab(), '自动监控目录')
        self.tabs.addTab(self._build_mail_merge_tab(), '批量模板套打')
        self.tabs.addTab(self._build_archive_tab(), '压缩包/PDF书签')
        if 0 <= initial_tab < self.tabs.count():
            self.tabs.setCurrentIndex(initial_tab)
        root.addWidget(self.tabs, 1)

        footer = QHBoxLayout()
        footer.setSpacing(10)
        self.status_lbl = QLabel('就绪 · 所有扩展工具均为纯本地离线处理（支持直接拖放文件/文件夹）')
        self.status_lbl.setProperty('role', 'muted')
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setMaximumHeight(10)
        self.progress_bar.setMaximumWidth(140)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.setVisible(False)
        self.cancel_btn = QPushButton('取消')
        self.cancel_btn.setCursor(Qt.PointingHandCursor)
        self.cancel_btn.setVisible(False)
        self.cancel_btn.clicked.connect(self._cancel_task)
        self.open_out_btn = QPushButton('打开输出目录')
        self.open_out_btn.setCursor(Qt.PointingHandCursor)
        self.open_out_btn.setVisible(False)
        self.open_out_btn.clicked.connect(lambda: _open_directory(self._last_out_dir))
        footer.addWidget(self.status_lbl, 1)
        footer.addWidget(self.progress_bar)
        footer.addWidget(self.cancel_btn)
        footer.addWidget(self.open_out_btn)
        root.addLayout(footer)
        self._restore_saved_paths()

    def _saved_path_edits(self) -> dict[str, QLineEdit]:
        return {
            'rec_out': self.rec_out,
            'imp_out': self.imp_out,
            'inv_out': self.inv_out,
            'st_out': self.st_out,
            'watch_dir': self.watch_dir,
            'watch_exts': self.watch_exts,
            'mm_out': self.mm_out,
            'arc_out': self.arc_out,
        }

    def _restore_saved_paths(self):
        try:
            saved = (ParamStore().load_ui().get('advanced_tools_paths') or {})
            for k, ed in self._saved_path_edits().items():
                val = saved.get(k)
                if isinstance(val, str) and val:
                    ed.setText(val)
        except Exception:
            pass

    def _save_paths(self):
        try:
            data = {k: ed.text().strip() for k, ed in self._saved_path_edits().items()}
            ParamStore().save_ui({'advanced_tools_paths': data})
        except Exception:
            pass

    def _cancel_task(self):
        w = self._worker
        if w is not None and w.isRunning():
            w.cancel()
            retire_qthread(w, timeout_ms=200, disconnect_signals=('succeeded', 'failed'))
            self._worker = None
            self._set_busy(False, '已请求取消当前扩展工具任务（后台线程正在安全收尾）')

    def _register_btn(self, btn: QPushButton) -> QPushButton:
        self._action_btns.append(btn)
        return btn

    def _set_busy(self, busy: bool, msg: str = '') -> None:
        self.progress_bar.setVisible(busy)
        if hasattr(self, 'cancel_btn'):
            self.cancel_btn.setVisible(busy)
        for btn in self._action_btns:
            btn.setEnabled(not busy)
        if msg:
            self._set_status(msg)

    def _remember_output(self, path_or_dir: str) -> None:
        if not path_or_dir:
            return
        d = path_or_dir if os.path.isdir(path_or_dir) else os.path.dirname(os.path.abspath(path_or_dir))
        if d:
            self._last_out_dir = d
            self.open_out_btn.setVisible(os.path.isdir(d))

    def _run_async(self, busy_msg: str, work_fn: Callable[[], object],
                   on_success: Callable[[object], None], err_title: str) -> None:
        if self._worker is not None and self._worker.isRunning():
            QMessageBox.information(self, '任务进行中', '请等待当前扩展工具任务完成后再试。')
            return
        worker = _AdvTaskWorker(work_fn, self)
        self._worker = worker

        def _ok(res):
            self._worker = None
            self._set_busy(False)
            on_success(res)

        def _err(message: str):
            self._worker = None
            self._set_busy(False, f'{err_title}：{message}')
            QMessageBox.warning(self, err_title, message)

        worker.succeeded.connect(_ok)
        worker.failed.connect(_err)
        self._set_busy(True, busy_msg)
        worker.start()

    def _stop_watcher(self):
        if self._main is not None and hasattr(self._main, 'stop_background_watch'):
            self._main.stop_background_watch()
        if self._watcher is not None:
            self._watcher.stop()
            self._watcher = None

    def _on_watch_file_detected(self, path: str):
        self.watch_log.appendPlainText(f'检测到新文件：{path}')

    def closeEvent(self, event):
        self._save_paths()
        if self._worker is not None and self._worker.isRunning():
            if not self._worker.wait(200):
                QMessageBox.information(self, '任务进行中', '后台处理尚未结束，请点击「取消」或稍候再关闭窗口。')
                event.ignore()
                return
        # Note: background watcher owned by MainWindow intentionally keeps running after dialog closes.
        if self._watcher is not None and (self._main is None or not hasattr(self._main, 'start_background_watch')):
            self._watcher.stop()
            self._watcher = None
        super().closeEvent(event)

    def done(self, result):
        self._save_paths()
        if self._worker is not None and self._worker.isRunning():
            if not self._worker.wait(200):
                QMessageBox.information(self, '任务进行中', '后台处理尚未结束，请点击「取消」或稍候再关闭窗口。')
                return
        if self._watcher is not None and (self._main is None or not hasattr(self._main, 'start_background_watch')):
            self._watcher.stop()
            self._watcher = None
        super().done(result)

    def _set_status(self, msg: str):
        self.status_lbl.setText(msg)

    # ------------------------------------------------------------ Tab 1: Excel 对账 / 智能合并
    def _build_reconcile_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        lay.setSpacing(10)

        gb_rec = QGroupBox('两表差异对账')
        f_rec = QFormLayout(gb_rec)
        r_l, self.rec_left = _pick_row(w, '选择或拖入左表（基准 Excel .xlsx）', 'file', 'Excel (*.xlsx *.xlsm)')
        r_r, self.rec_right = _pick_row(w, '选择或拖入右表（核对 Excel .xlsx）', 'file', 'Excel (*.xlsx *.xlsm)')
        self.rec_key = QLineEdit()
        self.rec_key.setPlaceholderText('例如：订单号 / 工号 / 身份证号')
        f_rec.addRow('对账左表：', r_l)
        f_rec.addRow('对账右表：', r_r)
        f_rec.addRow('主键列名：', self.rec_key)
        b_rec = self._register_btn(QPushButton('执行两表差异对账'))
        b_rec.setProperty('accent', True)
        b_rec.setCursor(Qt.PointingHandCursor)
        b_rec.clicked.connect(self._run_reconcile)
        f_rec.addRow('', b_rec)
        lay.addWidget(gb_rec)

        gb_mrg = QGroupBox('多表智能合并')
        f_mrg = QFormLayout(gb_mrg)
        r_merge, self.merge_files = _pick_row(w, '选择或拖入多个 .xlsx 文件', 'files', 'Excel (*.xlsx *.xlsm)')
        self.merge_src_cb = QCheckBox('合并时追加「来源文件」列')
        self.merge_src_cb.setChecked(True)
        f_mrg.addRow('合并文件：', r_merge)
        f_mrg.addRow('', self.merge_src_cb)
        b_mrg = self._register_btn(QPushButton('执行多表智能合并'))
        b_mrg.setCursor(Qt.PointingHandCursor)
        b_mrg.clicked.connect(self._run_smart_merge)
        f_mrg.addRow('', b_mrg)
        lay.addWidget(gb_mrg)

        out_form = QFormLayout()
        r_out, self.rec_out = _pick_row(w, '选择或拖入共用输出目录（留空=源文件旁）', 'dir')
        out_form.addRow('输出目录：', r_out)
        lay.addLayout(out_form)
        lay.addStretch(1)
        return w

    def _run_reconcile(self):
        left, right, key = self.rec_left.text().strip(), self.rec_right.text().strip(), self.rec_key.text().strip()
        if not os.path.isfile(left) or not os.path.isfile(right):
            QMessageBox.information(self, 'Excel 对账', '请先选择有效的左表与右表 Excel 文件')
            return
        if not key:
            QMessageBox.information(self, 'Excel 对账', '请填写用于对齐的主键列名')
            return
        out_dir = self.rec_out.text().strip() or os.path.dirname(left)

        def _ok(res):
            summary, out_path = res
            msg = (
                f'对账完成：一致 {summary["exact_match"]} 行，差异 {summary["diff_cells"]} 处，'
                f'仅左表 {summary["only_left"]} 行，仅右表 {summary["only_right"]} 行。'
            )
            self._set_status(msg)
            self._remember_output(out_path)
            QMessageBox.information(self, 'Excel 对账完成', f'{msg}\n输出：{out_path}')

        self._run_async(
            '正在后台执行两表差异对账…',
            lambda: reconcile_ops.reconcile_excel_tables(left, right, key, out_dir),
            _ok,
            'Excel 对账失败',
        )

    def _run_smart_merge(self):
        files = [x.strip() for x in self.merge_files.text().split('||') if x.strip()]
        if not files:
            QMessageBox.information(self, '多表智能合并', '请先选择要合并的 Excel 文件')
            return
        out_dir = self.rec_out.text().strip() or os.path.dirname(files[0])
        add_src = self.merge_src_cb.isChecked()

        def _ok(res):
            results, out_path = res
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            self._set_status(f'智能合并完成：{ok_cnt}/{len(files)} 个文件')
            self._remember_output(out_path or out_dir)
            QMessageBox.information(self, '智能合并完成', f'已合并 {ok_cnt} 个工作簿\n输出：{out_path}')

        self._run_async(
            f'正在后台合并 {len(files)} 个 Excel 工作簿…',
            lambda: reconcile_ops.smart_merge_excel_files(files, out_dir, add_source_col=add_src),
            _ok,
            '智能合并失败',
        )

    # ------------------------------------------------------------ Tab 2: 证照/票据 A4 拼版
    def _build_imposition_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_f, self.imp_front = _pick_row(w, '选择或拖入身份证正面图片', 'file', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
        r_b, self.imp_back = _pick_row(w, '选择或拖入身份证反面图片', 'file', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
        r_m, self.imp_receipts = _pick_row(w, '多张票据图片（可多选/拖入）', 'files', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
        self.imp_cols = QSpinBox()
        self.imp_cols.setRange(1, 4)
        self.imp_cols.setValue(2)
        self.imp_rows = QSpinBox()
        self.imp_rows.setRange(1, 5)
        self.imp_rows.setValue(2)
        self.imp_gray = QCheckBox('输出灰度省墨版')
        self.imp_cut = QCheckBox('身份证外框绘制虚线裁切参考')
        self.imp_cut.setChecked(True)
        r_out, self.imp_out = _pick_row(w, '输出目录', 'dir')
        grid_row = QHBoxLayout()
        grid_row.addWidget(QLabel('列数：'))
        grid_row.addWidget(self.imp_cols)
        grid_row.addWidget(QLabel('行数：'))
        grid_row.addWidget(self.imp_rows)
        grid_row.addStretch(1)
        form.addRow('身份证正面：', r_f)
        form.addRow('身份证反面：', r_b)
        form.addRow('票据图片组：', r_m)
        form.addRow('票据网格：', grid_row)
        form.addRow('', self.imp_gray)
        form.addRow('', self.imp_cut)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_id = self._register_btn(QPushButton('生成 1:1 身份证 A4 PDF'))
        b_id.setProperty('accent', True)
        b_id.setCursor(Qt.PointingHandCursor)
        b_id.clicked.connect(self._run_id_card)
        b_rc = self._register_btn(QPushButton('生成多票据网格 A4 PDF'))
        b_rc.setCursor(Qt.PointingHandCursor)
        b_rc.clicked.connect(self._run_receipts)
        btns.addWidget(b_id)
        btns.addWidget(b_rc)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_id_card(self):
        front, back = self.imp_front.text().strip(), self.imp_back.text().strip()
        if not os.path.isfile(front) or not os.path.isfile(back):
            QMessageBox.information(self, '身份证拼版', '请先选择有效的身份证正面与反面图片')
            return
        out_dir = self.imp_out.text().strip() or os.path.dirname(front)
        out_path = _uniq_path(os.path.join(out_dir, '身份证_1比1_A4拼版.pdf'))
        grayscale = self.imp_gray.isChecked()
        cut_marks = self.imp_cut.isChecked()

        def _ok(_res):
            self._set_status(f'已生成：{out_path}')
            self._remember_output(out_path)
            QMessageBox.information(self, '身份证拼版完成', f'已按 85.6mm x 54.0mm 真实尺寸生成：\n{out_path}')

        self._run_async(
            '正在生成 1:1 身份证 A4 PDF…',
            lambda: imposition_ops.build_id_card_a4_pdf(
                front, back, out_path, grayscale=grayscale, cut_marks=cut_marks,
            ),
            _ok,
            '拼版失败',
        )

    def _run_receipts(self):
        paths = [x.strip() for x in self.imp_receipts.text().split('||') if x.strip()]
        if not paths:
            QMessageBox.information(self, '票据拼版', '请先选择票据图片')
            return
        out_dir = self.imp_out.text().strip() or os.path.dirname(paths[0])
        out_path = _uniq_path(os.path.join(out_dir, '票据_A4网格拼版.pdf'))
        cols = self.imp_cols.value()
        rows = self.imp_rows.value()
        grayscale = self.imp_gray.isChecked()

        def _ok(res):
            _p, pages = res
            self._set_status(f'已生成 {pages} 页票据拼版 PDF')
            self._remember_output(out_path)
            QMessageBox.information(self, '票据拼版完成', f'共 {pages} 页，已保存：\n{out_path}')

        self._run_async(
            f'正在拼版 {len(paths)} 张票据图片…',
            lambda: imposition_ops.build_receipts_a4_pdf(
                paths, out_path, cols=cols, rows=rows, grayscale=grayscale,
            ),
            _ok,
            '票据拼版失败',
        )

    # ------------------------------------------------------------ Tab 3: 发票台账与重命名
    def _build_invoice_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_f, self.inv_files = _pick_row(w, '选择或拖入发票 PDF / 扫描图片（可多选）', 'files', 'PDF/Images (*.pdf *.png *.jpg *.jpeg)')
        r_out, self.inv_out = _pick_row(w, '台账输出目录', 'dir')
        self.inv_rename_cb = QCheckBox('自动按「日期_销售方_金额」重命名原文件（支持撤销）')
        form.addRow('发票文件：', r_f)
        form.addRow('输出目录：', r_out)
        form.addRow('', self.inv_rename_cb)
        lay.addLayout(form)

        b_run = self._register_btn(QPushButton('批量离线识别并生成 Excel 台账'))
        b_run.setProperty('accent', True)
        b_run.setCursor(Qt.PointingHandCursor)
        b_run.clicked.connect(self._run_invoices)
        lay.addWidget(b_run, 0, Qt.AlignLeft)
        lay.addStretch(1)
        return w

    def _run_invoices(self):
        files = [x.strip() for x in self.inv_files.text().split('||') if x.strip()]
        if not files:
            QMessageBox.information(self, '发票台账', '请先选择发票文件')
            return
        out_dir = self.inv_out.text().strip() or os.path.dirname(files[0])
        rename = self.inv_rename_cb.isChecked()

        def _ok(res):
            results, xlsx_path, undos = res
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            undo_note = ''
            if undos and getattr(self._main, 'UNDO_MANIFEST', ''):
                try:
                    from uuid import uuid4
                    from engine.store import _atomic_write
                    _atomic_write(
                        self._main.UNDO_MANIFEST,
                        {'task_id': 'invoice_' + uuid4().hex, 'actions': list(undos)},
                    )
                    undo_note = f'\n已记录 {len(undos)} 条重命名撤销项（可在「任务台账」撤销上次操作）。'
                except OSError as exc:
                    undo_note = f'\n警告：撤销清单写入失败：{exc}'
            self._set_status(f'发票识别完成：{ok_cnt}/{len(files)} 份')
            self._remember_output(xlsx_path or out_dir)
            QMessageBox.information(self, '发票台账完成', f'成功处理 {ok_cnt} 份发票\n台账：{xlsx_path}{undo_note}')

        self._run_async(
            f'正在后台离线识别 {len(files)} 份发票并生成台账…',
            lambda: invoice_ops.batch_extract_invoices(files, out_dir, rename=rename),
            _ok,
            '发票识别失败',
        )

    # ------------------------------------------------------------ Tab 4: 扫描增强 & PDF 电子印章
    def _build_stamp_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_pdf, self.st_pdf = _pick_row(w, '选择或拖入待盖章 PDF', 'file', 'PDF (*.pdf)')
        r_img, self.st_img = _pick_row(w, '选择或拖入透明 PNG 印章或签名', 'file', 'Images (*.png)')
        self.st_pages = make_combo(['仅最后一页 (last)', '仅第一页 (first)', '全部页面 (all)'])
        self.st_width = QDoubleSpinBox()
        self.st_width.setRange(10.0, 120.0)
        self.st_width.setValue(42.0)
        self.st_width.setSuffix(' mm')
        r_scan, self.st_scan = _pick_row(w, '扫描件去阴影/去红章图片', 'file', 'Images (*.png *.jpg *.jpeg *.bmp)')
        self.st_red_cb = QCheckBox('同时去除红色印章像素（保留黑字）')
        r_out, self.st_out = _pick_row(w, '输出目录', 'dir')
        form.addRow('目标 PDF：', r_pdf)
        form.addRow('印章图片：', r_img)
        form.addRow('盖章页码：', self.st_pages)
        form.addRow('印章宽度：', self.st_width)
        form.addRow('扫描图片：', r_scan)
        form.addRow('', self.st_red_cb)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_stamp = self._register_btn(QPushButton('批量叠加电子印章到 PDF'))
        b_stamp.setProperty('accent', True)
        b_stamp.setCursor(Qt.PointingHandCursor)
        b_stamp.clicked.connect(self._run_stamp_pdf)
        b_clean = self._register_btn(QPushButton('扫描件去阴影漂白/去红章'))
        b_clean.setCursor(Qt.PointingHandCursor)
        b_clean.clicked.connect(self._run_scan_clean)
        btns.addWidget(b_stamp)
        btns.addWidget(b_clean)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_stamp_pdf(self):
        pdf_p, img_p = self.st_pdf.text().strip(), self.st_img.text().strip()
        if not os.path.isfile(pdf_p) or not os.path.isfile(img_p):
            QMessageBox.information(self, '电子印章', '请先选择有效的目标 PDF 与印章图片')
            return
        out_dir = self.st_out.text().strip() or os.path.dirname(pdf_p)
        out_path = _uniq_path(os.path.join(out_dir, f'{os.path.splitext(os.path.basename(pdf_p))[0]}_已盖章.pdf'))
        idx = self.st_pages.currentIndex()
        mode = 'first' if idx == 1 else ('all' if idx == 2 else 'last')
        width_mm = self.st_width.value()

        def _ok(res):
            _p, cnt = res
            self._set_status(f'已为 {cnt} 页添加电子印章')
            self._remember_output(out_path)
            QMessageBox.information(self, '电子印章完成', f'已盖章 {cnt} 页\n输出：{out_path}')

        self._run_async(
            '正在叠加电子印章到 PDF…',
            lambda: stamp_ops.apply_image_stamp_to_pdf(pdf_p, img_p, out_path, pages=mode, width_mm=width_mm),
            _ok,
            '盖章失败',
        )

    def _run_scan_clean(self):
        from PIL import Image, ImageOps

        scan_p = self.st_scan.text().strip()
        if not os.path.isfile(scan_p):
            QMessageBox.information(self, '扫描件增强', '请先选择扫描图片')
            return
        out_dir = self.st_out.text().strip() or os.path.dirname(scan_p)
        try:
            os.makedirs(out_dir, exist_ok=True)
        except OSError as exc:
            QMessageBox.warning(self, '扫描件增强', f'无法创建输出目录：{exc}')
            return
        out_path = _uniq_path(os.path.join(out_dir, f'{os.path.splitext(os.path.basename(scan_p))[0]}_漂白增强.png'))
        remove_red = self.st_red_cb.isChecked()

        def _work():
            with Image.open(scan_p) as im:
                res = ImageOps.exif_transpose(im).convert('RGB')
                if remove_red:
                    res = stamp_ops.remove_red_stamp(res)
                res = stamp_ops.remove_background_shadow(res)
                atomic_save(lambda dst: res.save(dst, 'PNG'), out_path)
            return out_path

        def _ok(saved_path):
            self._set_status(f'已完成扫描件漂白：{saved_path}')
            self._remember_output(saved_path)
            QMessageBox.information(self, '扫描件增强完成', f'输出：{saved_path}')

        self._run_async(
            '正在后台执行扫描件去阴影漂白/去红章…',
            _work,
            _ok,
            '扫描件增强失败',
        )

    # ------------------------------------------------------------ Tab 5: 文件夹自动监控
    def _build_watch_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_dir, self.watch_dir = _pick_row(w, '选择或拖入需要监控的收件目录', 'dir')
        self.watch_exts = QLineEdit('.pdf,.png,.jpg,.xlsx,.docx')
        self.watch_pipe_combo = make_combo(())
        self.watch_pipe_combo.addItem('（仅记录检测到新文件，不自动执行）', '')
        try:
            for pname in sorted(ParamStore().load_pipelines()):
                self.watch_pipe_combo.addItem(pname, pname)
        except Exception:
            pass
        form.addRow('监控目录：', r_dir)
        form.addRow('过滤后缀：', self.watch_exts)
        form.addRow('联动流水线：', self.watch_pipe_combo)
        lay.addLayout(form)

        active = bool(self._main is not None and getattr(self._main, '_bg_watcher', None) is not None)
        btns = QHBoxLayout()
        self.watch_start_btn = QPushButton('停止监控' if active else '启动后台监控')
        self.watch_start_btn.setProperty('accent', True)
        self.watch_start_btn.setCursor(Qt.PointingHandCursor)
        self.watch_start_btn.clicked.connect(self._toggle_watch)
        note = QLabel('关闭此弹窗后监控仍会在主窗口底部状态栏继续运行')
        note.setProperty('role', 'muted')
        btns.addWidget(self.watch_start_btn)
        btns.addWidget(note)
        btns.addStretch(1)
        lay.addLayout(btns)

        self.watch_log = QPlainTextEdit()
        self.watch_log.setReadOnly(True)
        self.watch_log.setPlaceholderText('启动后，新放入目录且写入稳定的文件会记录在这里…')
        if self._main is not None and getattr(self._main, '_bg_watch_log', None):
            self.watch_log.setPlainText('\n'.join(self._main._bg_watch_log[-100:]))
        lay.addWidget(self.watch_log, 1)
        return w

    def _toggle_watch(self):
        running_bg = bool(self._main is not None and getattr(self._main, '_bg_watcher', None) is not None)
        if self._watcher is not None or running_bg:
            self._stop_watcher()
            self.watch_start_btn.setText('启动后台监控')
            self._set_status('已停止目录监控')
            return
        d = self.watch_dir.text().strip()
        if not os.path.isdir(d):
            QMessageBox.information(self, '自动监控目录', '请先选择有效的监控目录')
            return
        exts = [x.strip() for x in self.watch_exts.text().split(',') if x.strip()]
        pipe_name = str(self.watch_pipe_combo.currentData() or '')

        def _on_new(path: str):
            self._watch_file_detected.emit(path)

        if self._main is not None and hasattr(self._main, 'start_background_watch'):
            self._watcher = self._main.start_background_watch(d, exts, pipeline_name=pipe_name, on_detect=_on_new)
        else:
            self._watcher = watch_folder.WatchFolderService(d, _on_new, poll_interval_sec=2.0, extensions=exts)
            self._watcher.start()
        self.watch_start_btn.setText('停止监控')
        tip = f'并联动流水线「{pipe_name}」' if pipe_name else ''
        self._set_status(f'正在后台监控：{d} {tip}'.strip())

    # ------------------------------------------------------------ Tab 6: 批量模板套打
    def _build_mail_merge_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_tpl, self.mm_tpl = _pick_row(w, '选择或拖入含 {{列名}} 占位符的 Word 模板', 'file', 'Word (*.docx)')
        r_xls, self.mm_xls = _pick_row(w, '选择或拖入数据来源 Excel', 'file', 'Excel (*.xlsx *.xlsm)')
        self.mm_name_col = QLineEdit()
        self.mm_name_col.setPlaceholderText('可选：用于命名输出文件的列名（默认取首列）')
        r_out, self.mm_out = _pick_row(w, '输出目录', 'dir')
        form.addRow('Word 模板：', r_tpl)
        form.addRow('Excel 名单：', r_xls)
        form.addRow('命名字段：', self.mm_name_col)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        hint = QLabel('提示：支持正文、表格/嵌套表格、文本框及页眉页脚中的 {{列名}} 占位符，并完整保留原字体样式。')
        hint.setProperty('role', 'muted')
        hint.setWordWrap(True)
        lay.addWidget(hint)

        b_run = self._register_btn(QPushButton('一键批量套打生成独立 Word'))
        b_run.setProperty('accent', True)
        b_run.setCursor(Qt.PointingHandCursor)
        b_run.clicked.connect(self._run_mail_merge)
        lay.addWidget(b_run, 0, Qt.AlignLeft)
        lay.addStretch(1)
        return w

    def _run_mail_merge(self):
        tpl, xls = self.mm_tpl.text().strip(), self.mm_xls.text().strip()
        if not os.path.isfile(tpl) or not os.path.isfile(xls):
            QMessageBox.information(self, '批量模板套打', '请先选择有效的 Word 模板与 Excel 数据表')
            return
        out_dir = self.mm_out.text().strip() or os.path.dirname(tpl)
        name_col = self.mm_name_col.text().strip() or None

        def _ok(res):
            results, outputs = res
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            self._set_status(f'批量套打完成：生成 {len(outputs)} 份 Word')
            self._remember_output(out_dir)
            QMessageBox.information(self, '批量套打完成', f'成功生成 {ok_cnt} 份文件\n目录：{out_dir}')

        self._run_async(
            '正在后台执行 Word 批量模板套打…',
            lambda: mail_merge_ops.batch_mail_merge_docx(tpl, xls, out_dir, filename_col=name_col),
            _ok,
            '批量套打失败',
        )

    # ------------------------------------------------------------ Tab 7: 压缩包中文修复解压 / PDF 带书签合并
    def _build_archive_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_zip, self.arc_zip = _pick_row(w, '选择或拖入待解压的 .zip 压缩包', 'file', 'ZIP (*.zip)')
        r_pdfs, self.arc_pdfs = _pick_row(w, '选择或拖入多个待合并 PDF 文件', 'files', 'PDF (*.pdf)')
        self.arc_pdf_name = QLineEdit('合并带书签目录.pdf')
        self.arc_pdf_name.setPlaceholderText('输出 PDF 文件名')
        r_out, self.arc_out = _pick_row(w, '输出目录', 'dir')
        form.addRow('ZIP 压缩包：', r_zip)
        form.addRow('合并 PDF 组：', r_pdfs)
        form.addRow('合并文件名：', self.arc_pdf_name)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        hint = QLabel('提示：ZIP 解压自动识别 UTF-8/GB18030 中文文件名并拦截目录穿越与符号链接；PDF 合并自动按原文件名生成一级书签目录。')
        hint.setProperty('role', 'muted')
        hint.setWordWrap(True)
        lay.addWidget(hint)

        btns = QHBoxLayout()
        b_zip = self._register_btn(QPushButton('修复中文乱码并安全解压 ZIP'))
        b_zip.setProperty('accent', True)
        b_zip.setCursor(Qt.PointingHandCursor)
        b_zip.clicked.connect(self._run_extract_zip)
        b_pdf = self._register_btn(QPushButton('合并 PDF 并自动生成一级书签'))
        b_pdf.setCursor(Qt.PointingHandCursor)
        b_pdf.clicked.connect(self._run_pdf_bookmark_merge)
        btns.addWidget(b_zip)
        btns.addWidget(b_pdf)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_extract_zip(self):
        zpath = self.arc_zip.text().strip()
        if not os.path.isfile(zpath):
            QMessageBox.information(self, 'ZIP 安全解压', '请先选择有效的 ZIP 压缩包')
            return
        stem = os.path.splitext(os.path.basename(zpath))[0]
        base_out = self.arc_out.text().strip()
        out_dir = base_out if base_out else os.path.join(os.path.dirname(zpath), stem)

        def _ok(extracted):
            self._set_status(f'安全解压完成：共 {len(extracted)} 个文件')
            self._remember_output(out_dir)
            QMessageBox.information(self, 'ZIP 安全解压完成', f'共解压 {len(extracted)} 个文件\n目录：{out_dir}')

        self._run_async(
            '正在后台安全解压 ZIP…',
            lambda: archive_ops.extract_zip_utf8(zpath, out_dir),
            _ok,
            'ZIP 解压失败',
        )

    def _run_pdf_bookmark_merge(self):
        paths = [x.strip() for x in self.arc_pdfs.text().split('||') if x.strip()]
        if not paths:
            QMessageBox.information(self, 'PDF 带书签合并', '请先选择至少一个 PDF 文件')
            return
        out_dir = self.arc_out.text().strip() or os.path.dirname(paths[0])
        fname = os.path.basename((self.arc_pdf_name.text().strip() or '合并带书签目录.pdf').replace('\\', '/'))
        if not fname:
            fname = '合并带书签目录.pdf'
        if not fname.lower().endswith('.pdf'):
            fname += '.pdf'
        out_path = _uniq_path(os.path.join(out_dir, fname))

        def _ok(res):
            saved_path, pages = res
            self._set_status(f'带书签合并完成：共 {pages} 页，{len(paths)} 条目录书签')
            self._remember_output(saved_path)
            QMessageBox.information(
                self, 'PDF 带书签合并完成',
                f'已合并 {len(paths)} 个文件（共 {pages} 页）\n输出：{saved_path}',
            )

        self._run_async(
            f'正在合并 {len(paths)} 个 PDF 并生成一级书签目录…',
            lambda: archive_ops.pdf_merge_with_bookmarks(paths, out_path),
            _ok,
            'PDF 合并失败',
        )
