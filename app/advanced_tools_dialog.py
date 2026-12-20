# -*- coding: utf-8 -*-
"""扩展办公工具可视化中心：统一提供对账合并、证照拼版、发票台账、印章增强、监控目录、批量套打 6 个界面。"""
from __future__ import annotations

import os
from typing import Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from engine.office_ops import _uniq_path
from engine.safety import atomic_save
from engine import (
    imposition_ops,
    invoice_ops,
    mail_merge_ops,
    reconcile_ops,
    stamp_ops,
    watch_folder,
)


def _pick_row(parent: QWidget, placeholder: str, mode: str = 'file', flt: str = '') -> tuple[QHBoxLayout, QLineEdit]:
    row = QHBoxLayout()
    edit = QLineEdit()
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


class AdvancedToolsDialog(QDialog):
    """青雁扩展工具箱可视化窗口（纯离线本地执行，零非 BMP Emoji）。"""

    _watch_file_detected = Signal(str)

    def __init__(self, parent=None, initial_tab: int = 0):
        super().__init__(parent)
        self.setWindowTitle('青雁扩展办公工具箱')
        self.resize(780, 540)
        self.setMinimumSize(640, 440)
        self._watcher: Optional[watch_folder.WatchFolderService] = None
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
        if 0 <= initial_tab < self.tabs.count():
            self.tabs.setCurrentIndex(initial_tab)
        root.addWidget(self.tabs, 1)

        self.status_lbl = QLabel('就绪 · 所有扩展工具均为纯本地离线处理')
        self.status_lbl.setProperty('role', 'muted')
        root.addWidget(self.status_lbl)

    def _stop_watcher(self):
        if self._watcher is not None:
            self._watcher.stop()
            self._watcher = None

    def _on_watch_file_detected(self, path: str):
        self.watch_log.appendPlainText(f'检测到新文件：{path}')

    def closeEvent(self, event):
        self._stop_watcher()
        super().closeEvent(event)

    def done(self, result):
        self._stop_watcher()
        super().done(result)

    def _set_status(self, msg: str):
        self.status_lbl.setText(msg)

    # ------------------------------------------------------------ Tab 1: Excel 对账 / 智能合并
    def _build_reconcile_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_l, self.rec_left = _pick_row(w, '选择左表（基准 Excel .xlsx）', 'file', 'Excel (*.xlsx *.xlsm)')
        r_r, self.rec_right = _pick_row(w, '选择右表（核对 Excel .xlsx）', 'file', 'Excel (*.xlsx *.xlsm)')
        self.rec_key = QLineEdit()
        self.rec_key.setPlaceholderText('例如：订单号 / 工号 / 身份证号')
        r_out, self.rec_out = _pick_row(w, '选择输出目录', 'dir')
        r_merge, self.merge_files = _pick_row(w, '多表智能合并：选择多个 .xlsx 文件', 'files', 'Excel (*.xlsx *.xlsm)')
        self.merge_src_cb = QCheckBox('合并时追加「来源文件」列')
        self.merge_src_cb.setChecked(True)
        form.addRow('对账左表：', r_l)
        form.addRow('对账右表：', r_r)
        form.addRow('主键列名：', self.rec_key)
        form.addRow('合并文件：', r_merge)
        form.addRow('', self.merge_src_cb)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        btns = QHBoxLayout()
        b_rec = QPushButton('执行两表差异对账')
        b_rec.setProperty('accent', True)
        b_rec.clicked.connect(self._run_reconcile)
        b_mrg = QPushButton('执行多表智能合并')
        b_mrg.clicked.connect(self._run_smart_merge)
        btns.addWidget(b_rec)
        btns.addWidget(b_mrg)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_reconcile(self):
        left, right, key = self.rec_left.text().strip(), self.rec_right.text().strip(), self.rec_key.text().strip()
        out_dir = self.rec_out.text().strip() or os.path.dirname(left or '.') or '.'
        try:
            summary, out_path = reconcile_ops.reconcile_excel_tables(left, right, key, out_dir)
            msg = (
                f'对账完成：一致 {summary["exact_match"]} 行，差异 {summary["diff_cells"]} 处，'
                f'仅左表 {summary["only_left"]} 行，仅右表 {summary["only_right"]} 行。'
            )
            self._set_status(msg)
            QMessageBox.information(self, 'Excel 对账完成', f'{msg}\n输出：{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, 'Excel 对账失败', str(exc))

    def _run_smart_merge(self):
        files = [x.strip() for x in self.merge_files.text().split('||') if x.strip()]
        if not files:
            QMessageBox.information(self, '多表智能合并', '请先选择要合并的 Excel 文件')
            return
        out_dir = self.rec_out.text().strip() or os.path.dirname(files[0])
        try:
            results, out_path = reconcile_ops.smart_merge_excel_files(
                files, out_dir, add_source_col=self.merge_src_cb.isChecked(),
            )
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            self._set_status(f'智能合并完成：{ok_cnt}/{len(files)} 个文件')
            QMessageBox.information(self, '智能合并完成', f'已合并 {ok_cnt} 个工作簿\n输出：{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, '智能合并失败', str(exc))

    # ------------------------------------------------------------ Tab 2: 证照/票据 A4 拼版
    def _build_imposition_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_f, self.imp_front = _pick_row(w, '身份证正面图片', 'file', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
        r_b, self.imp_back = _pick_row(w, '身份证反面图片', 'file', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
        r_m, self.imp_receipts = _pick_row(w, '多张票据图片（多选）', 'files', 'Images (*.png *.jpg *.jpeg *.webp *.bmp)')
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
        b_id = QPushButton('生成 1:1 身份证 A4 PDF')
        b_id.setProperty('accent', True)
        b_id.clicked.connect(self._run_id_card)
        b_rc = QPushButton('生成多票据网格 A4 PDF')
        b_rc.clicked.connect(self._run_receipts)
        btns.addWidget(b_id)
        btns.addWidget(b_rc)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_id_card(self):
        front, back = self.imp_front.text().strip(), self.imp_back.text().strip()
        out_dir = self.imp_out.text().strip() or os.path.dirname(front or '.') or '.'
        out_path = os.path.join(out_dir, '身份证_1比1_A4拼版.pdf')
        try:
            imposition_ops.build_id_card_a4_pdf(
                front, back, out_path, grayscale=self.imp_gray.isChecked(), cut_marks=self.imp_cut.isChecked(),
            )
            self._set_status(f'已生成：{out_path}')
            QMessageBox.information(self, '身份证拼版完成', f'已按 85.6mm x 54.0mm 真实尺寸生成：\n{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, '拼版失败', str(exc))

    def _run_receipts(self):
        paths = [x.strip() for x in self.imp_receipts.text().split('||') if x.strip()]
        if not paths:
            QMessageBox.information(self, '票据拼版', '请先选择票据图片')
            return
        out_dir = self.imp_out.text().strip() or os.path.dirname(paths[0])
        out_path = os.path.join(out_dir, '票据_A4网格拼版.pdf')
        try:
            _, pages = imposition_ops.build_receipts_a4_pdf(
                paths, out_path, cols=self.imp_cols.value(), rows=self.imp_rows.value(),
                grayscale=self.imp_gray.isChecked(),
            )
            self._set_status(f'已生成 {pages} 页票据拼版 PDF')
            QMessageBox.information(self, '票据拼版完成', f'共 {pages} 页，已保存：\n{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, '票据拼版失败', str(exc))

    # ------------------------------------------------------------ Tab 3: 发票台账与重命名
    def _build_invoice_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_f, self.inv_files = _pick_row(w, '选择发票 PDF 或扫描图片（可多选）', 'files', 'PDF/Images (*.pdf *.png *.jpg *.jpeg)')
        r_out, self.inv_out = _pick_row(w, '台账输出目录', 'dir')
        self.inv_rename_cb = QCheckBox('自动按「日期_销售方_金额」重命名原文件（支持撤销）')
        form.addRow('发票文件：', r_f)
        form.addRow('输出目录：', r_out)
        form.addRow('', self.inv_rename_cb)
        lay.addLayout(form)

        b_run = QPushButton('批量离线识别并生成 Excel 台账')
        b_run.setProperty('accent', True)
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
        try:
            results, xlsx_path, _undos = invoice_ops.batch_extract_invoices(
                files, out_dir, rename=self.inv_rename_cb.isChecked(),
            )
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            self._set_status(f'发票识别完成：{ok_cnt}/{len(files)} 份')
            QMessageBox.information(self, '发票台账完成', f'成功处理 {ok_cnt} 份发票\n台账：{xlsx_path}')
        except Exception as exc:
            QMessageBox.warning(self, '发票识别失败', str(exc))

    # ------------------------------------------------------------ Tab 4: 扫描增强 & PDF 电子印章
    def _build_stamp_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_pdf, self.st_pdf = _pick_row(w, '选择待盖章 PDF', 'file', 'PDF (*.pdf)')
        r_img, self.st_img = _pick_row(w, '选择透明 PNG 印章或签名', 'file', 'Images (*.png)')
        self.st_pages = QComboBox()
        self.st_pages.addItems(['仅最后一页 (last)', '仅第一页 (first)', '全部页面 (all)'])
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
        b_stamp = QPushButton('批量叠加电子印章到 PDF')
        b_stamp.setProperty('accent', True)
        b_stamp.clicked.connect(self._run_stamp_pdf)
        b_clean = QPushButton('扫描件去阴影漂白/去红章')
        b_clean.clicked.connect(self._run_scan_clean)
        btns.addWidget(b_stamp)
        btns.addWidget(b_clean)
        btns.addStretch(1)
        lay.addLayout(btns)
        lay.addStretch(1)
        return w

    def _run_stamp_pdf(self):
        pdf_p, img_p = self.st_pdf.text().strip(), self.st_img.text().strip()
        out_dir = self.st_out.text().strip() or os.path.dirname(pdf_p or '.') or '.'
        out_path = os.path.join(out_dir, f'{os.path.splitext(os.path.basename(pdf_p))[0]}_已盖章.pdf')
        idx = self.st_pages.currentIndex()
        mode = 'first' if idx == 1 else ('all' if idx == 2 else 'last')
        try:
            _, cnt = stamp_ops.apply_image_stamp_to_pdf(pdf_p, img_p, out_path, pages=mode, width_mm=self.st_width.value())
            self._set_status(f'已为 {cnt} 页添加电子印章')
            QMessageBox.information(self, '电子印章完成', f'已盖章 {cnt} 页\n输出：{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, '盖章失败', str(exc))

    def _run_scan_clean(self):
        from PIL import Image, ImageOps

        scan_p = self.st_scan.text().strip()
        if not os.path.isfile(scan_p):
            QMessageBox.information(self, '扫描件增强', '请先选择扫描图片')
            return
        out_dir = self.st_out.text().strip() or os.path.dirname(scan_p)
        os.makedirs(out_dir, exist_ok=True)
        out_path = _uniq_path(os.path.join(out_dir, f'{os.path.splitext(os.path.basename(scan_p))[0]}_漂白增强.png'))
        try:
            with Image.open(scan_p) as im:
                res = ImageOps.exif_transpose(im).convert('RGB')
                if self.st_red_cb.isChecked():
                    res = stamp_ops.remove_red_stamp(res)
                res = stamp_ops.remove_background_shadow(res)
                atomic_save(lambda dst: res.save(dst, 'PNG'), out_path)
            self._set_status(f'已完成扫描件漂白：{out_path}')
            QMessageBox.information(self, '扫描件增强完成', f'输出：{out_path}')
        except Exception as exc:
            QMessageBox.warning(self, '扫描件增强失败', str(exc))

    # ------------------------------------------------------------ Tab 5: 文件夹自动监控
    def _build_watch_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_dir, self.watch_dir = _pick_row(w, '选择需要监控的收件目录', 'dir')
        self.watch_exts = QLineEdit('.pdf,.png,.jpg,.xlsx,.docx')
        form.addRow('监控目录：', r_dir)
        form.addRow('过滤后缀：', self.watch_exts)
        lay.addLayout(form)

        btns = QHBoxLayout()
        self.watch_start_btn = QPushButton('启动后台监控')
        self.watch_start_btn.setProperty('accent', True)
        self.watch_start_btn.clicked.connect(self._toggle_watch)
        btns.addWidget(self.watch_start_btn)
        btns.addStretch(1)
        lay.addLayout(btns)

        self.watch_log = QPlainTextEdit()
        self.watch_log.setReadOnly(True)
        self.watch_log.setPlaceholderText('启动后，新放入目录且写入稳定的文件会记录在这里…')
        lay.addWidget(self.watch_log, 1)
        return w

    def _toggle_watch(self):
        if self._watcher is not None:
            self._watcher.stop()
            self._watcher = None
            self.watch_start_btn.setText('启动后台监控')
            self._set_status('已停止目录监控')
            return
        d = self.watch_dir.text().strip()
        if not os.path.isdir(d):
            QMessageBox.information(self, '自动监控目录', '请先选择有效的监控目录')
            return
        exts = [x.strip() for x in self.watch_exts.text().split(',') if x.strip()]

        def _on_new(path: str):
            self._watch_file_detected.emit(path)

        self._watcher = watch_folder.WatchFolderService(d, _on_new, poll_interval_sec=2.0, extensions=exts)
        self._watcher.start()
        self.watch_start_btn.setText('停止监控')
        self._set_status(f'正在监控：{d}')

    # ------------------------------------------------------------ Tab 6: 批量模板套打
    def _build_mail_merge_tab(self) -> QWidget:
        w = QWidget()
        lay = QVBoxLayout(w)
        form = QFormLayout()
        r_tpl, self.mm_tpl = _pick_row(w, '选择含 {{列名}} 占位符的 Word 模板', 'file', 'Word (*.docx)')
        r_xls, self.mm_xls = _pick_row(w, '选择数据来源 Excel', 'file', 'Excel (*.xlsx *.xlsm)')
        self.mm_name_col = QLineEdit()
        self.mm_name_col.setPlaceholderText('可选：用于命名输出文件的列名（默认取首列）')
        r_out, self.mm_out = _pick_row(w, '输出目录', 'dir')
        form.addRow('Word 模板：', r_tpl)
        form.addRow('Excel 名单：', r_xls)
        form.addRow('命名字段：', self.mm_name_col)
        form.addRow('输出目录：', r_out)
        lay.addLayout(form)

        b_run = QPushButton('一键批量套打生成独立 Word')
        b_run.setProperty('accent', True)
        b_run.clicked.connect(self._run_mail_merge)
        lay.addWidget(b_run, 0, Qt.AlignLeft)
        lay.addStretch(1)
        return w

    def _run_mail_merge(self):
        tpl, xls = self.mm_tpl.text().strip(), self.mm_xls.text().strip()
        out_dir = self.mm_out.text().strip() or os.path.dirname(tpl or '.') or '.'
        try:
            results, outputs = mail_merge_ops.batch_mail_merge_docx(
                tpl, xls, out_dir, filename_col=self.mm_name_col.text().strip() or None,
            )
            ok_cnt = sum(1 for r in results if r.status == 'ok')
            self._set_status(f'批量套打完成：生成 {len(outputs)} 份 Word')
            QMessageBox.information(self, '批量套打完成', f'成功生成 {ok_cnt} 份文件\n目录：{out_dir}')
        except Exception as exc:
            QMessageBox.warning(self, '批量套打失败', str(exc))
