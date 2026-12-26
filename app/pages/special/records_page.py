# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 任务台账页面。"""
from __future__ import annotations

import json
import os

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (QDialog, QFileDialog, QFrame, QHBoxLayout,
                               QHeaderView, QLabel, QLineEdit, QMessageBox,
                               QPushButton, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from app import icons, motion
from app.design import PageHeader
from app.layouts import WrapRow
from app.pages.special.helpers import _rec_files, _to_int
from engine.store import _atomic_write, load_records_index, update_records_index


class RecordsPage(QWidget):
    """任务执行台账、明细查看、导出与多步任务撤销。"""
    title = '任务台账'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '任务台账', 'records',
            f'每条批量任务自动记录于本机：{self.main.RECORDS_DIR}',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        self.stats_row = WrapRow()
        self.stats_row.setSpacing(10)
        self._stat_cards = {}
        self._stat_frames = []
        tone_map = {'ok': 'ok', 'fail': 'fail'}
        for key, label in (('tasks', '任务总数'), ('files', '处理文件数'),
                           ('ok', '成功'), ('fail', '失败'),
                           ('recent', '最近 7 天')):
            card = QFrame()
            card.setProperty('statCard', True)
            cv = QVBoxLayout(card)
            cv.setContentsMargins(16, 12, 16, 12)
            cv.setSpacing(3)
            num = QLabel('0')
            num.setProperty('role', 'statValue')
            if key in tone_map:
                num.setProperty('tone', tone_map[key])
            lbl = QLabel(label)
            lbl.setProperty('role', 'muted')
            cv.addWidget(num)
            cv.addWidget(lbl)
            self._stat_cards[key] = num
            self._stat_frames.append(card)
            motion.apply_soft_shadow(card, dark=(self.main.theme.mode == 'dark'), blur=14, y_offset=2)
            self.stats_row.addWidget(card)
        v.addLayout(self.stats_row)

        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText(
            '过滤台账（按功能名/编号/文件关键字）')
        self.filter_edit.setClearButtonEnabled(True)
        self._filter_act = self.filter_edit.addAction(
            icons.get_icon('search', 14, self.main.theme.MUTED),
            QLineEdit.LeadingPosition)
        # 防抖: refresh() 会把台账目录下所有 JSON 重新打开解析再重建表格
        # (2500 条台账实测 450ms/键), 每敲一个字符同步跑一次会明显卡顿。
        # 攒 250ms 再刷新, 打字过程只会在停顿后刷一次。
        self._filter_timer = QTimer(self)
        self._filter_timer.setSingleShot(True)
        self._filter_timer.setInterval(250)
        self._filter_timer.timeout.connect(self.refresh)
        self.filter_edit.textChanged.connect(
            lambda _=None: self._filter_timer.start())
        v.addWidget(self.filter_edit)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels(
            ('台账编号', '时间', '功能', '总数', '成功/失败/跳过', '耗时(秒)', '可撤销'))
        hdr = self.table.horizontalHeader()
        for col in (0, 1, 3, 4, 5, 6):
            hdr.setSectionResizeMode(col, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.doubleClicked.connect(lambda _=None: self.show_detail())
        v.addWidget(self.table, 1)

        brow = WrapRow()
        self._rec_btns = []
        for text, icon_nm, cb in (('刷新', 'refresh', self.refresh),
                                  ('查看明细', 'search', self.show_detail),
                                  ('导出选中任务 CSV', None, self.export_csv),
                                  ('撤销选中任务', 'undo', self.undo_selected),
                                  ('撤销上次操作', 'undo', self.undo_last),
                                  ('导出全部台账 Excel', None, self.export_all_excel)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            if icon_nm:
                b.setIcon(icons.get_icon(icon_nm, 14, self.main.theme.INK))
                self._rec_btns.append((icon_nm, b))
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        v.addLayout(brow)
        self._loaded = False

    def refresh_theme_icons(self):
        th = self.main.theme
        dark = th.mode == 'dark'
        for card in getattr(self, '_stat_frames', ()):
            motion.apply_soft_shadow(card, dark=dark, blur=14, y_offset=2)
        if hasattr(self, '_filter_act'):
            self._filter_act.setIcon(icons.get_icon('search', 14, th.MUTED))
        for icon_nm, btn in getattr(self, '_rec_btns', ()):
            btn.setIcon(icons.get_icon(icon_nm, 14, th.INK))

    def refresh(self):
        self._loaded = True
        self.table.setRowCount(0)
        kw = (self.filter_edit.text().strip().lower()
              if hasattr(self, 'filter_edit') else '')
        from datetime import datetime, timedelta
        week_ago = (datetime.now() - timedelta(days=7)).strftime(
            '%Y-%m-%d %H:%M:%S')
        recs = load_records_index(self.main.RECORDS_DIR)
        st_tasks = st_files = st_ok = st_fail = st_recent = 0
        for r in recs:
            blob = (str(r.get('title', '')) + ' ' + str(r.get('task_id', ''))).lower()
            file_blob = str(r.get('file_blob') or '')
            if kw and kw not in blob and kw not in file_blob:
                continue
            st_tasks += 1
            st_files += _to_int(r.get('total'))
            st_ok += _to_int(r.get('ok'))
            st_fail += _to_int(r.get('fail'))
            if str(r.get('time', '')) >= week_ago:
                st_recent += 1
            undo_n = _to_int(r.get('undo_count'))
            undo_txt = f'{undo_n} 项' if undo_n > 0 else '—'
            row = self.table.rowCount()
            self.table.insertRow(row)
            vals = (str(r.get('task_id', '')), str(r.get('time', '')),
                    str(r.get('title', '')), str(r.get('total', '')),
                    f"{r.get('ok', 0)} / {r.get('fail', 0)} / "
                    f"{r.get('skipped', 0)}",
                    str(r.get('duration_sec', '')),
                    undo_txt)
            for j, val in enumerate(vals):
                self.table.setItem(row, j, QTableWidgetItem(val))
        self._stat_cards['tasks'].setText(str(st_tasks))
        self._stat_cards['files'].setText(str(st_files))
        self._stat_cards['ok'].setText(str(st_ok))
        self._stat_cards['fail'].setText(str(st_fail))
        self._stat_cards['recent'].setText(str(st_recent))

    def _current_record(self):
        row = self.table.currentRow()
        if row < 0 and self.table.selectionModel():
            sel = self.table.selectionModel().selectedRows()
            if sel:
                row = sel[0].row()
        if row < 0:
            return None
        item = self.table.item(row, 0)
        if item is None:
            return None
        task_id = item.text()
        path = os.path.join(self.main.RECORDS_DIR, task_id + '.json')
        if not os.path.exists(path):
            return None
        with open(path, encoding='utf-8') as fh:
            return json.load(fh)

    def show_detail(self):
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        dlg = QDialog(self)
        dlg.setWindowTitle('台账明细 ' + str(r.get('task_id', '')))
        dlg.resize(840, 540)
        v = QVBoxLayout(dlg)
        head = QLabel(f"{r.get('time', '')}  {r.get('title', '')}  "
                      f"总数 {r.get('total', '')}  成功 {r.get('ok', 0)} "
                      f"失败 {r.get('fail', 0)} 跳过 {r.get('skipped', 0)}")
        head.setWordWrap(True)
        v.addWidget(head)
        files = _rec_files(r)
        t = QTableWidget(len(files), 4)
        t.setHorizontalHeaderLabels(('文件', '状态', '说明', '输出'))
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        for i, fr in enumerate(files):
            t.setItem(i, 0, QTableWidgetItem(str(fr.get('path', ''))))
            t.setItem(i, 1, QTableWidgetItem(str(fr.get('status', ''))))
            t.setItem(i, 2, QTableWidgetItem(str(fr.get('detail', ''))))
            t.setItem(i, 3, QTableWidgetItem(str(fr.get('output', ''))))
        v.addWidget(t)
        b = QPushButton('关闭')
        b.clicked.connect(dlg.accept)
        v.addWidget(b)
        dlg.exec()

    def export_csv(self):
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        import csv as _csv
        out, _ = QFileDialog.getSaveFileName(
            self, '导出 CSV', str(r.get('task_id', 'task')) + '.csv',
            'CSV (*.csv)')
        if not out:
            return
        try:
            with open(out, 'w', encoding='utf-8-sig', newline='') as fh:
                w = _csv.writer(fh)
                w.writerow(('台账', str(r.get('task_id', ''))))
                w.writerow(('时间', str(r.get('time', ''))))
                w.writerow(('功能', str(r.get('title', ''))))
                w.writerow(())
                w.writerow(('文件', '状态', '说明', '输出'))
                for fr in _rec_files(r):
                    w.writerow((fr.get('path', ''), fr.get('status', ''),
                                fr.get('detail', ''), fr.get('output', '')))
        except OSError as exc:
            QMessageBox.warning(self, self.main.APP_NAME, f'导出 CSV 失败：{exc}')
            return
        self.main.show_status('已导出: ' + out)

    def export_all_excel(self):
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        recs = []
        if os.path.isdir(self.main.RECORDS_DIR):
            for fn in sorted(os.listdir(self.main.RECORDS_DIR), reverse=True):
                if not fn.endswith('.json'):
                    continue
                try:
                    with open(os.path.join(self.main.RECORDS_DIR, fn),
                              encoding='utf-8') as fh:
                        _r = json.load(fh)
                    # 台账目录里可能有手工编辑/外部工具写入的 JSON(数组或字符串),
                    # 直接追加会让后面 r.get() 抛 AttributeError, 导出整个崩掉
                    if isinstance(_r, dict):
                        recs.append(_r)
                except Exception:
                    continue
        if not recs:
            QMessageBox.information(self, self.main.APP_NAME, '还没有台账记录')
            return
        out, _ = QFileDialog.getSaveFileName(self, '导出全部台账 Excel',
                                             '青雁台账汇总.xlsx',
                                             'Excel (*.xlsx)')
        if not out:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = '任务汇总'
        headers = ('台账编号', '时间', '功能', '总数', '成功', '失败', '跳过',
                   '耗时(秒)')
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='0F6E8C')
        for r in recs:
            ws.append((str(r.get('task_id', '')), str(r.get('time', '')),
                       str(r.get('title', '')), r.get('total', 0),
                       r.get('ok', 0), r.get('fail', 0),
                       r.get('skipped', 0), r.get('duration_sec', 0)))
        for col, wd in (('A', 30), ('B', 20), ('C', 22), ('D', 8), ('E', 8),
                        ('F', 8), ('G', 8), ('H', 10)):
            ws.column_dimensions[col].width = wd
        ws2 = wb.create_sheet('文件明细')
        h2 = ('台账编号', '任务功能', '文件', '状态', '说明', '输出')
        ws2.append(h2)
        for c in range(1, len(h2) + 1):
            cell = ws2.cell(row=1, column=c)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = PatternFill('solid', fgColor='0F6E8C')
        for r in recs:
            for fr in _rec_files(r):
                ws2.append((str(r.get('task_id', '')),
                            str(r.get('title', '')),
                            str(fr.get('path', '')),
                            str(fr.get('status', '')),
                            str(fr.get('detail', '')),
                            str(fr.get('output', ''))))
        for col, wd in (('A', 30), ('B', 22), ('C', 46), ('D', 8), ('E', 28),
                        ('F', 40)):
            ws2.column_dimensions[col].width = wd
        try:
            wb.save(out)
        except OSError as exc:
            QMessageBox.warning(self, self.main.APP_NAME, f'导出 Excel 失败：{exc}')
            return
        self.main.show_status('已导出全部台账 Excel: ' + out)

    def _sync_record_undo(self, task_id: str, remaining: list,
                          fails: list, sync_manifest: bool = True):
        if task_id and getattr(self.main, 'RECORDS_DIR', ''):
            rec_path = os.path.join(self.main.RECORDS_DIR, task_id + '.json')
            if os.path.isfile(rec_path):
                try:
                    with open(rec_path, encoding='utf-8') as fh:
                        rec = json.load(fh)
                    if isinstance(rec, dict):
                        rec['undo_actions'] = list(remaining)
                        _atomic_write(rec_path, rec)
                        update_records_index(self.main.RECORDS_DIR, task_id + '.json', rec)
                except OSError as exc:
                    fails.append('台账撤销记录更新失败：' + str(exc))
        if sync_manifest and os.path.isfile(self.main.UNDO_MANIFEST):
            try:
                with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                    m = json.load(fh)
                if isinstance(m, dict) and str(m.get('task_id') or '') == task_id:
                    _atomic_write(self.main.UNDO_MANIFEST, {**m, 'actions': list(remaining)})
            except OSError as exc:
                fails.append('最近撤销清单更新失败：' + str(exc))

    def undo_selected(self):
        """撤销台账表中选中任务的文件改动（多步任务回退）。"""
        r = self._current_record()
        if not r:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择一条台账')
            return
        if getattr(self.main, '_task_running', False):
            self.main.show_status('请等待当前任务完成后再撤销')
            return
        task_id = str(r.get('task_id') or '')
        actions = list(r.get('undo_actions') or []) if isinstance(r.get('undo_actions'), list) else []
        if not actions and task_id and os.path.isfile(self.main.UNDO_MANIFEST):
            try:
                with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                    m = json.load(fh)
                if isinstance(m, dict) and str(m.get('task_id') or '') == task_id:
                    actions = list(m.get('actions') or [])
            except Exception:
                pass
        if not actions:
            QMessageBox.information(self, self.main.APP_NAME, '该任务没有可撤销的文件改动')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'将撤销任务 {task_id} 的 {len(actions)} 项文件改动。\n'
            '若原文件在任务完成后被手动修改过，该修改会被覆盖。\n继续吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        from engine.undo import undo_actions
        completed, remaining, fails = undo_actions(actions)
        self._sync_record_undo(task_id, remaining, fails, sync_manifest=True)
        msg = f'已撤销 {len(completed)} 项'
        if fails:
            msg += f'；剩余 {len(remaining)} 项已保留，可重试。' + fails[0]
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if not fails else 'warn')
        if fails:
            QMessageBox.warning(self, self.main.APP_NAME, msg)
        self.refresh()

    def undo_last(self):
        """撤销上次操作: 交换 undo 清单中的 src/dst。"""
        if not os.path.exists(self.main.UNDO_MANIFEST):
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        try:
            with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                m = json.load(fh)
        except Exception:
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        actions = m.get('actions', [])
        if not actions:
            QMessageBox.information(self, self.main.APP_NAME, '没有可撤销的操作')
            return
        if getattr(self.main, '_task_running', False):
            self.main.show_status('请等待当前任务完成后再撤销')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'将撤销上次任务的 {len(actions)} 项文件改动。\n'
            '若原文件在任务完成后被手动修改过，该修改会被覆盖。\n继续吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        from engine.undo import undo_actions
        completed, remaining, fails = undo_actions(actions)
        try:
            _atomic_write(self.main.UNDO_MANIFEST, {**m, 'actions': remaining})
        except OSError as exc:
            fails.append('撤销记录保存失败：' + str(exc))
        self._sync_record_undo(str(m.get('task_id') or ''), remaining, fails, sync_manifest=False)
        msg = f'已撤销 {len(completed)} 项'
        if fails:
            msg += f'；剩余 {len(remaining)} 项已保留，可重试。' + fails[0]
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if not fails else 'warn')
        if fails:
            QMessageBox.warning(self, self.main.APP_NAME, msg)
        self.refresh()
