# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 任务流水线页面。"""
from __future__ import annotations

import json
import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (QDialog, QFrame, QHBoxLayout, QLabel,
                               QListWidget, QMessageBox, QPushButton,
                               QVBoxLayout, QWidget)

from app import icons
from app.design import PageHeader
from app.layouts import WrapRow
from app.pages.base import make_combo
from app.pages.special.helpers import page_index
from engine.store import ParamStore, _atomic_write


class PipelinePage(QWidget):
    """多步骤批量处理流水线编排与执行页面。"""
    title = '任务流水线'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self._steps = []
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '任务流水线', 'pipeline',
            '把多个处理操作串联成一条自动化流程：上一步的输出文件将自动作为下一步输入，并支持保存为命名方案随时载入。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        steps_card = QFrame()
        steps_card.setProperty('surfaceCard', True)
        sc_v = QVBoxLayout(steps_card)
        sc_v.setContentsMargins(16, 14, 16, 12)
        sc_v.setSpacing(10)
        sc_hdr = QLabel('流水线步骤顺序')
        sc_hdr.setProperty('role', 'section')
        sc_v.addWidget(sc_hdr)

        self.steps_list = QListWidget()
        sc_v.addWidget(self.steps_list, 1)

        brow = WrapRow()
        for text, cb in (('添加步骤', self.add_step),
                         ('编辑选中步骤', self.edit_step),
                         ('移除选中', self.remove_step),
                         ('上移', lambda: self.move(-1)),
                         ('下移', lambda: self.move(1))):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        sc_v.addLayout(brow)
        v.addWidget(steps_card, 1)

        preset_card = QFrame()
        preset_card.setProperty('subtleCard', True)
        saverow = QHBoxLayout(preset_card)
        saverow.setContentsMargins(14, 10, 14, 10)
        saverow.setSpacing(8)
        saverow.addWidget(QLabel('命名方案:'))
        self.pipe_combo = make_combo(())
        self._reload_pipelines()
        saverow.addWidget(self.pipe_combo, 1)
        saveb = QPushButton('保存当前流水线')
        saveb.setCursor(Qt.PointingHandCursor)
        saveb.clicked.connect(self._save_pipeline)
        saverow.addWidget(saveb)
        loadb = QPushButton('载入')
        loadb.setCursor(Qt.PointingHandCursor)
        loadb.clicked.connect(self._load_pipeline)
        saverow.addWidget(loadb)
        delb = QPushButton('删除方案')
        delb.setCursor(Qt.PointingHandCursor)
        delb.clicked.connect(self._delete_pipeline)
        saverow.addWidget(delb)
        v.addWidget(preset_card)

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(10)
        self.run_btn = QPushButton('执行流水线')
        self.run_btn.setProperty('accent', True)
        self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run_btn.setCursor(Qt.PointingHandCursor)
        self.run_btn.clicked.connect(self.run_pipeline)
        ab_l.addWidget(self.run_btn)
        from app.pipeline import cancel
        self.cancel_pipeline_btn = QPushButton('取消流水线')
        self.cancel_pipeline_btn.setEnabled(False)
        self.cancel_pipeline_btn.clicked.connect(lambda: cancel(self))
        ab_l.addWidget(self.cancel_pipeline_btn)
        self.status = QLabel('')
        self.status.setProperty('role', 'section')
        self.status.setWordWrap(True)
        ab_l.addWidget(self.status, 1)
        v.addWidget(action_bar)

    def refresh_theme_icons(self):
        if hasattr(self, 'run_btn'):
            self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))

    # ------------------------------------------------------------ 步骤管理
    def _show_page_in_dialog(self, page, title, note_text=None):
        """把功能页临时放进模态对话框编辑; 关闭后归还给主窗口堆栈。

        必须在结束后把 page 放回 stack 原位置, 否则对话框销毁时会连同
        页面一起销毁, 导致主界面崩溃(v3 修复)。
        """
        stack = self.main.stack
        idx = stack.indexOf(page)
        cur = stack.currentIndex()
        dlg = QDialog(self)
        dlg.setWindowTitle(title)
        scr = QGuiApplication.primaryScreen()
        avail_h = scr.availableGeometry().height() if scr is not None else 768
        avail_w = scr.availableGeometry().width() if scr is not None else 1366
        dlg.resize(min(860, max(640, avail_w - 80)), min(720, max(480, avail_h - 80)))
        dv = QVBoxLayout(dlg)
        hidden = [page._splitter.widget(1), page.action_bar]
        states = [widget.isHidden() for widget in hidden]
        try:
            for widget in hidden:
                widget.hide()
            dv.addWidget(page)
            page.show()
            if note_text:
                note = QLabel(note_text)
                note.setWordWrap(True)
                note.setStyleSheet(f'color:{self.main.theme.MUTED};')
                dv.addWidget(note)
            okb = QPushButton('确定')
            okb.clicked.connect(dlg.accept)
            dv.addWidget(okb)
            cancelb = QPushButton('取消')
            cancelb.clicked.connect(dlg.reject)
            dv.addWidget(cancelb)
            dlg.exec()
        finally:
            stack.insertWidget(idx, page)
            stack.setCurrentIndex(cur)
            for widget, was_hidden in zip(hidden, states):
                widget.setVisible(not was_hidden)
        return dlg

    def add_step(self):
        from PySide6.QtWidgets import QInputDialog
        # _page_defs 是 (title, cls) 二元组, 不是三元组。
        # 只收 FunctionPage 子类: 合并/台账/设置等页没有 _op_widget/processor。
        from app.pages.base import FunctionPage
        page_map = {}
        for _n, _cls in self.main._page_defs:
            if _cls is not None and issubclass(_cls, FunctionPage):
                page_map[_n] = _cls
        names = sorted(page_map)
        if not names:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '没有可用的功能页')
            return
        name, ok = QInputDialog.getItem(self, '添加步骤 - 选择功能',
                                        '功能页:', names, 0, False)
        if not ok:
            return
        tidx = page_index(self.main._page_defs, name)
        if tidx < 0:
            QMessageBox.warning(self, self.main.APP_NAME,
                                f'未找到页面: {name}')
            return
        page = self.main.pages[tidx]
        combo = page._op_widget()
        ops_list = []
        if combo is not None:
            ops_list = [combo.itemText(i) for i in range(combo.count())]
        op_name = None
        before = page.capture_state()
        if ops_list:
            op_name, ok2 = QInputDialog.getItem(self, '添加步骤 - 选择操作',
                                                '操作:', ops_list, 0, False)
            if not ok2:
                return
            pos = combo.findText(op_name)
            if pos >= 0:
                combo.setCurrentIndex(pos)
        dlg = self._show_page_in_dialog(
            page, f'步骤参数 — {name} / {op_name or "(无操作下拉)"}',
            '提示: 「文件/文件夹」可不填 — 若此步不是第一步，运行时自动使用'
            '上一步的输出目录；若是第一步则执行时询问。')
        if dlg is not None and hasattr(dlg, 'result') \
                and dlg.result() != QDialog.Accepted:
            page.restore_state(before)
            return
        options = page.collect_options()
        options.pop('_rows', None)
        ui_state = page.capture_state()
        # Keep the standalone page state unchanged after creating a step snapshot.
        page.restore_state(before)
        if isinstance(options, dict):
            actual_op = str(options.get('op_name') or options.get('op') or '')
            if actual_op and (combo is not None and combo.findText(actual_op) >= 0):
                op_name = actual_op
            elif combo is not None:
                op_name = str(ui_state.get(page._op_key() or 'op') or op_name or '')
        self._steps.append({'page': name, 'op': op_name or '',
                            'page_obj': page, 'options': options,
                            'ui_state': ui_state})
        self.steps_list.addItem(
            f'{len(self._steps)}. [{name}] {op_name or "—"}')

    def edit_step(self):
        row = self.steps_list.currentRow()
        if row < 0 or row >= len(self._steps):
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要编辑的步骤')
            return
        step = self._steps[row]
        page = step.get('page_obj')
        if page is None or not hasattr(page, 'restore_state'):
            QMessageBox.warning(self, self.main.APP_NAME,
                                f'步骤 {row + 1} 找不到对应功能页'
                                f'(「{step.get("page")}」), 请移除后重新添加')
            return
        # 先把页面参数恢复成步骤记录的值, 编辑所见即所得
        before = page.capture_state()
        page.restore_state(step.get('ui_state') or step.get('options', {}))
        dlg = self._show_page_in_dialog(
            page, f"编辑步骤 {row + 1} — {step.get('page')} / {step.get('op')}")
        if dlg is not None and hasattr(dlg, 'result') and dlg.result() != QDialog.Accepted:
            page.restore_state(before)
            return
        step['options'] = page.collect_options()
        step['ui_state'] = page.capture_state()
        # 用户在对话框里改了操作, 标签和台账里的 op 也必须跟着改 ——
        # 早期只回写 options/ui_state, 列表仍显示旧操作, 让人以为没改成。
        _o = step['options']
        new_op = ''
        if isinstance(_o, dict):
            new_op = str(_o.get('op_name') or _o.get('op') or '')
        if new_op:
            step['op'] = new_op
        self.steps_list.item(row).setText(
            f"{row + 1}. [{step.get('page')}] {step.get('op') or '—'}")

    def remove_step(self):
        row = self.steps_list.currentRow()
        if row < 0:
            return
        self.steps_list.takeItem(row)
        if row < len(self._steps):
            self._steps.pop(row)
        for i in range(self.steps_list.count()):
            txt = self.steps_list.item(i).text()
            parts = txt.split('. ', 1)
            if len(parts) == 2:
                self.steps_list.item(i).setText(f'{i + 1}. {parts[1]}')

    def move(self, delta):
        row = self.steps_list.currentRow()
        n = self.steps_list.count()
        if row < 0 or n == 0:
            return
        new = max(0, min(n - 1, row + delta))
        if new == row:
            return
        item = self.steps_list.takeItem(row)
        self.steps_list.insertItem(new, item)
        self.steps_list.setCurrentRow(new)
        if 0 <= row < len(self._steps):
            s = self._steps.pop(row)
            self._steps.insert(max(0, min(len(self._steps), row + delta)), s)
        # 编号必须重排: 早期只挪控件, 列表会显示 "2. [B] 1. [A]"
        for i in range(self.steps_list.count()):
            txt = self.steps_list.item(i).text()
            parts = txt.split('. ', 1)
            if len(parts) == 2:
                self.steps_list.item(i).setText(f'{i + 1}. {parts[1]}')

    # ----------------------------------------------------------- 命名方案
    def _reload_pipelines(self):
        self.pipe_combo.clear()
        for name in sorted(ParamStore().load_pipelines()):
            self.pipe_combo.addItem(name)

    def _save_pipeline(self):
        from PySide6.QtWidgets import QInputDialog
        if not self._steps:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '当前没有步骤可保存')
            return
        name, ok = QInputDialog.getText(self, '保存流水线方案', '方案名称:')
        if ok and name.strip():
            steps = [{'page': s.get('page'), 'op': s.get('op'),
                      'options': s.get('options', {}),
                      'ui_state': s.get('ui_state', {})} for s in self._steps]
            ParamStore().save_pipeline(name.strip(), steps)
            self._reload_pipelines()
            self.main.show_status('流水线方案已保存: ' + name.strip())

    def _load_pipeline(self):
        name = self.pipe_combo.currentText()
        if not name:
            return
        pl = ParamStore().load_pipelines().get(name, {})
        steps = pl.get('steps', [])
        self._steps = []
        self.steps_list.clear()
        for i, s in enumerate(steps, 1):
            # 找回对应页面实例, 步骤参数保留在字典里(运行时恢复)
            page = None
            try:
                idx = page_index(self.main._page_defs, s.get('page', ''))
                if idx >= 0:
                    page = self.main.pages[idx]
            except Exception:
                page = None
            self._steps.append({'page': s.get('page', ''),
                                'op': s.get('op', ''),
                                'page_obj': page,
                                'options': dict(s.get('options', {})),
                                'ui_state': dict(s.get('ui_state', {}))})
            self.steps_list.addItem(
                f"{i}. [{s.get('page')}] {s.get('op') or '—'}")
        if not self._steps:
            QMessageBox.information(self, self.main.APP_NAME, '该方案没有步骤')
        else:
            self.main.show_status(f'已载入流水线方案: {name} '
                                  f'({len(self._steps)} 个步骤)')

    def _delete_pipeline(self):
        name = self.pipe_combo.currentText()
        if not name:
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'确定删除流水线方案「{name}」吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        ParamStore().delete_pipeline(name)
        self._reload_pipelines()
        self.main.pipelines_dirty = False

    # --------------------------------------------------------------- 执行
    def run_pipeline(self):
        from app.pipeline import start
        start(self)

    def _write_pipe_undo(self, actions):
        """把整条流水线的撤销动作合并写入清单(schema 与 BatchWorker 一致)。"""
        from datetime import datetime as _dt
        now = _dt.now()
        task_id = now.strftime('%Y%m%d_%H%M%S_') + format(
            now.microsecond // 1000, '03d')
        try:
            _atomic_write(self.main.UNDO_MANIFEST, {'task_id': task_id, 'actions': actions})
        except Exception:
            pass
