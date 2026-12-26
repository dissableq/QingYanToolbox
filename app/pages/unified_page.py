"""A single previewable task for content and name replacement."""
from pathlib import Path
import json
from PySide6.QtCore import QThread, Signal, QEvent, Qt
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton,
    QCheckBox, QTableWidget, QTableWidgetItem, QHeaderView, QFileDialog, QMessageBox,
    QFrame, QSplitter)
from app import icons
from app.design import PageHeader, repolish
from app.layouts import WrapRow
from engine import unified_replace as engine
from engine.store import ParamStore
from engine.undo import undo_actions


class UnifiedWorker(QThread):
    progress = Signal(int, int, str, float)
    ready = Signal(object)
    error = Signal(str)

    def __init__(self, options, plan=None):
        super().__init__()
        self.options = options
        self.plan = plan
        self.stopped = False

    def cancel(self):
        self.stopped = True

    def run(self):
        try:
            result = (engine.make_plan(self.options, lambda: self.stopped, self.progress.emit)
                      if self.plan is None
                      else engine.execute(self.plan, lambda: self.stopped, self.progress.emit))
            self.ready.emit(result)
        except engine.Cancelled:
            self.error.emit('已取消，未开始的项目保持原样')
        except Exception as exc:
            self.error.emit(str(exc))


class UnifiedPage(QWidget):
    title = '统一替换'
    kind = 'unified'
    OPS = ('内容与名称统一替换',)
    OP_HINTS = {'内容与名称统一替换': '多组规则同时处理文件内容、文件名与文件夹名'}

    def _op_widget(self):
        return None

    def __init__(self, main):
        super().__init__()
        self.main = main
        self.worker = None
        self.plan = None
        self.undo_actions = []
        self._initialized = False
        self.setAcceptDrops(True)
        self.setObjectName('unifiedPage')

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 18, 24, 16)
        layout.setSpacing(10)

        self._page_header = PageHeader(
            '统一替换', 'unified',
            '先预览，再执行。多组规则从上到下依次替换；文件扩展名保持不变，备份目录自动跳过。',
            self.main.theme,
        )
        layout.addWidget(self._page_header)

        drop_card = QFrame()
        drop_card.setProperty('dropZone', True)
        self.drop_card = drop_card
        dc_l = QVBoxLayout(drop_card)
        dc_l.setContentsMargins(16, 12, 16, 12)
        dc_l.setSpacing(8)

        drop_hdr = QHBoxLayout()
        drop_hdr.setSpacing(8)
        self._drop_icon_lbl = QLabel()
        self._drop_icon_lbl.setPixmap(
            icons.get_icon_pixmap('upload', 18, self.main.theme.ACCENT_BRIGHT))
        drop_title = QLabel('目标文件夹（支持直接拖入文件夹）')
        drop_title.setProperty('role', 'section')
        drop_hdr.addWidget(self._drop_icon_lbl)
        drop_hdr.addWidget(drop_title)
        drop_hdr.addStretch(1)
        dc_l.addLayout(drop_hdr)

        folder = QHBoxLayout()
        folder.setSpacing(8)
        self.root_edit = QLineEdit()
        self.root_edit.setObjectName('unified_root')
        self.root_edit.setClearButtonEnabled(True)
        self.root_edit.setPlaceholderText('选择目标文件夹，或直接拖入文件夹')
        folder.addWidget(self.root_edit, 1)
        pick = QPushButton('选择文件夹')
        pick.setCursor(Qt.PointingHandCursor)
        self.pick_btn = pick
        pick.clicked.connect(self.pick)
        folder.addWidget(pick)
        dc_l.addLayout(folder)

        scope = WrapRow()
        self.checks = {}
        for key, label, default in [
            ('contents', '文件内容', True),
            ('file_names', '文件名', True),
            ('folder_names', '文件夹名', True),
            ('recursive', '包含子文件夹', True),
            ('include_root', '也修改所选文件夹本身', False),
        ]:
            cb = QCheckBox(label)
            cb.setObjectName('unified_' + key)
            cb.setChecked(default)
            cb.toggled.connect(self.invalidate)
            self.checks[key] = cb
            scope.addWidget(cb)
        dc_l.addLayout(scope)

        formats = QLabel('内容支持 Word（docx/docm）、Excel（xlsx/xlsm）、PPT（pptx/pptm）和文本文件。'
                         'PDF、图片、旧版 doc/xls/ppt 仅处理名称；Excel 公式保持不变。')
        formats.setProperty('role', 'muted')
        formats.setWordWrap(True)
        dc_l.addWidget(formats)
        layout.addWidget(drop_card)

        rules_box = QFrame()
        rules_box.setProperty('surfaceCard', True)
        self.rules_box = rules_box
        rv = QVBoxLayout(rules_box)
        rv.setContentsMargins(16, 12, 16, 12)
        rv.setSpacing(8)
        r_hdr = QLabel('替换规则')
        r_hdr.setProperty('role', 'section')
        rv.addWidget(r_hdr)
        self.rules = QTableWidget(0, 3)
        self.rules.setObjectName('unified_rules')
        self.rules.setHorizontalHeaderLabels(['查找内容（区分大小写）', '替换为（留空表示删除）', ''])
        self.rules.verticalHeader().setVisible(False)
        self.rules.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.rules.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.rules.horizontalHeader().setSectionResizeMode(2, QHeaderView.Fixed)
        self.rules.setColumnWidth(2, 44)
        self.rules.setMinimumHeight(110)
        rv.addWidget(self.rules, 1)

        buttons = WrapRow()
        for label, slot in [
            ('添加规则', self.add_rule),
            ('删除选中规则', self.remove_rule),
            ('上移', lambda: self.move_rule(-1)),
            ('下移', lambda: self.move_rule(1)),
            ('导入规则', self.import_rules),
            ('导出规则', self.export_rules),
        ]:
            b = QPushButton(label)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            buttons.addWidget(b)
        rv.addLayout(buttons)

        result_box = QFrame()
        result_box.setProperty('surfaceCard', True)
        self.result_box = result_box
        result_box.setMinimumHeight(160)
        pv = QVBoxLayout(result_box)
        pv.setContentsMargins(16, 12, 16, 12)
        pv.setSpacing(8)
        p_hdr = QLabel('预览与结果')
        p_hdr.setProperty('role', 'section')
        pv.addWidget(p_hdr)
        self.summary = QLabel('填写目标文件夹与替换规则后，点击「预览统一任务」。')
        self.summary.setWordWrap(True)
        self.summary.setObjectName('unified_summary')
        pv.addWidget(self.summary)
        self.table = QTableWidget(0, 4)
        self.table.setObjectName('unified_results')
        self.table.setHorizontalHeaderLabels(['类型 / 状态', '原路径', '完成后路径', '内容 / 说明'])
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 100)
        self.table.setColumnWidth(3, 230)
        self.table.setMinimumHeight(110)
        pv.addWidget(self.table, 1)

        self._splitter = QSplitter(Qt.Vertical)
        self._splitter.setHandleWidth(8)
        self._splitter.setChildrenCollapsible(False)
        self._splitter.addWidget(rules_box)
        self._splitter.addWidget(result_box)
        self._splitter.setSizes([230, 310])
        layout.addWidget(self._splitter, 1)

        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_layout = QVBoxLayout(action_bar)
        ab_layout.setContentsMargins(16, 10, 16, 10)
        actions = WrapRow()
        for attr, label, slot in [
            ('preview_btn', '预览统一任务', self.preview),
            ('run_btn', '执行统一任务', self.run_task),
            ('cancel_btn', '取消任务', self.cancel),
            ('undo_btn', '撤销本次统一任务', self.undo),
        ]:
            b = QPushButton(label)
            b.setObjectName('unified_' + attr)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            setattr(self, attr, b)
            actions.addWidget(b)
        self.preview_btn.setProperty('accent', True)
        self.run_btn.setProperty('accent', False)
        self.run_btn.setEnabled(False)
        self.cancel_btn.setEnabled(False)
        self.undo_btn.setEnabled(False)
        ab_layout.addLayout(actions)
        layout.addWidget(action_bar)

        self.root_edit.textChanged.connect(self.invalidate)
        saved = ParamStore().load_ui().get('unified_task', {})
        self.root_edit.setText(saved.get('root', ''))
        for key, cb in self.checks.items():
            cb.setChecked(saved.get(key, cb.isChecked()))
        for rule in saved.get('rules') or [{'find': '', 'replace': ''}]:
            self.add_rule(rule)
        self._initialized = True
        self.summary.setText('填写目标文件夹与替换规则后，点击「预览统一任务」。')
        self._update_cta_focus()

    def values(self):
        return [
            {'find': self.rules.cellWidget(i, 0).text(),
             'replace': self.rules.cellWidget(i, 1).text()}
            for i in range(self.rules.rowCount())
        ]

    def options(self):
        return dict(
            root=self.root_edit.text().strip(),
            rules=self.values(),
            **{k: cb.isChecked() for k, cb in self.checks.items()},
        )

    def _update_cta_focus(self):
        if not hasattr(self, 'run_btn') or not hasattr(self, 'preview_btn'):
            return
        can_run = (
            self.plan is not None
            and not any(r['error'] for r in self.plan['rows'])
            and any(r['content'] or r['new_name'] != r['name'] for r in self.plan['rows'])
        )
        self.run_btn.setProperty('accent', bool(can_run))
        self.preview_btn.setProperty('accent', not can_run)
        th = self.main.theme
        self.preview_btn.setIcon(
            icons.get_icon('search', 15, '#FFFFFF' if not can_run else th.MUTED))
        self.run_btn.setIcon(
            icons.get_icon('play', 15, '#FFFFFF' if can_run else th.MUTED))
        if hasattr(self, 'undo_btn'):
            self.undo_btn.setIcon(icons.get_icon('undo', 14, th.INK))
        repolish(self.run_btn)
        repolish(self.preview_btn)

    def refresh_theme_icons(self):
        th = self.main.theme
        if hasattr(self, '_drop_icon_lbl'):
            self._drop_icon_lbl.setPixmap(
                icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
        for r in range(self.rules.rowCount()):
            holder = self.rules.cellWidget(r, 2)
            if holder is not None:
                for btn in holder.findChildren(QPushButton):
                    btn.setIcon(icons.get_icon('close', 14, th.MUTED))
        self._update_cta_focus()

    def invalidate(self, *_):
        self.plan = None
        if hasattr(self, 'run_btn'):
            self.run_btn.setEnabled(False)
        if hasattr(self, 'summary') and getattr(self, '_initialized', False):
            self.summary.setText('设置已变化，请重新预览。')
        self._update_cta_focus()

    def add_rule(self, rule=None):
        interactive = isinstance(rule, bool)
        rule = rule if isinstance(rule, dict) else {'find': '', 'replace': ''}
        row = self.rules.rowCount()
        self.rules.insertRow(row)
        for j, key in enumerate(('find', 'replace')):
            edit = QLineEdit(rule[key])
            edit.setObjectName(f'unified_{key}_{row}')
            edit.setProperty('tableCell', True)
            edit.setProperty('rule_cell', (row, j))
            edit.setPlaceholderText('输入要查找的文字' if j == 0 else '留空表示删除')
            edit.installEventFilter(self)
            edit.textChanged.connect(self.invalidate)
            self.rules.setCellWidget(row, j, edit)

        del_holder = QWidget()
        dl = QHBoxLayout(del_holder)
        dl.setContentsMargins(0, 0, 0, 0)
        dl.setAlignment(Qt.AlignCenter)
        del_btn = QPushButton()
        del_btn.setIcon(icons.get_icon('close', 14, self.main.theme.MUTED))
        del_btn.setProperty('iconBtn', True)
        del_btn.setProperty('compact', True)
        del_btn.setFixedSize(26, 26)
        del_btn.setCursor(Qt.PointingHandCursor)
        del_btn.setToolTip('删除此规则')
        del_btn.clicked.connect(lambda _=False, h=del_holder: self._remove_rule_holder(h))
        dl.addWidget(del_btn)
        self.rules.setCellWidget(row, 2, del_holder)
        self.rules.setRowHeight(row, 38)
        self.invalidate()
        if interactive:
            self.rules.scrollToBottom()
            self.rules.cellWidget(row, 0).setFocus()

    def _remove_rule_holder(self, holder):
        for r in range(self.rules.rowCount()):
            if self.rules.cellWidget(r, 2) is holder:
                rules = self.values()
                rules.pop(r)
                self.set_rules(rules or [{'find': '', 'replace': ''}])
                break

    def eventFilter(self, watched, event):
        cell = watched.property('rule_cell')
        if cell is not None and event.type() == QEvent.FocusIn:
            for r in range(self.rules.rowCount()):
                for c in (0, 1):
                    if self.rules.cellWidget(r, c) is watched:
                        self.rules.setCurrentCell(r, c)
                        return super().eventFilter(watched, event)
        return super().eventFilter(watched, event)

    def set_rules(self, rules):
        self.rules.setRowCount(0)
        for rule in rules:
            self.add_rule(rule)

    def remove_rule(self):
        row = self.rules.currentRow()
        if row >= 0:
            rules = self.values()
            rules.pop(row)
            self.set_rules(rules or [{'find': '', 'replace': ''}])

    def move_rule(self, delta):
        row = self.rules.currentRow()
        new = row + delta
        if 0 <= row < self.rules.rowCount() and 0 <= new < self.rules.rowCount():
            rules = self.values()
            rules[row], rules[new] = rules[new], rules[row]
            self.set_rules(rules)
            self.rules.setCurrentCell(new, 0)

    def pick(self):
        folder = QFileDialog.getExistingDirectory(self, '选择统一替换的目标文件夹')
        if folder:
            self.root_edit.setText(folder)

    def import_rules(self):
        path, _ = QFileDialog.getOpenFileName(self, '导入替换规则', '', '规则文件 (*.json)')
        if not path:
            return
        try:
            rows = json.loads(Path(path).read_text(encoding='utf-8'))
            if (not isinstance(rows, list) or not rows
                    or not all(isinstance(r, dict) and isinstance(r.get('find'), str)
                               and r['find'] and isinstance(r.get('replace'), str)
                               for r in rows)):
                raise ValueError('规则需要包含非空的 find 和文字 replace')
            self.set_rules(rows)
        except Exception as exc:
            QMessageBox.warning(self, '导入失败', str(exc))

    def export_rules(self):
        path, _ = QFileDialog.getSaveFileName(self, '导出替换规则', '替换规则.json', '规则文件 (*.json)')
        if path:
            try:
                Path(path).write_text(json.dumps(self.values(), ensure_ascii=False, indent=2), encoding='utf-8')
            except OSError as exc:
                QMessageBox.warning(self, '导出失败', str(exc))

    def busy(self, on):
        for w in (self.root_edit, self.pick_btn, self.rules_box, self.preview_btn, *self.checks.values()):
            w.setEnabled(not on)
        self.run_btn.setEnabled(not on and self.plan is not None and not any(r['error'] for r in self.plan['rows']))
        self.undo_btn.setEnabled(not on and bool(self.undo_actions))
        self.cancel_btn.setEnabled(on)
        self.main.set_running(on, '统一替换')
        self._update_cta_focus()

    def start(self, plan=None):
        if getattr(self.main, '_task_running', False):
            QMessageBox.information(self, '任务进行中', '请等待当前任务完成。')
            return
        try:
            options = self.options()
            engine.validate_options(options)
            ParamStore().save_ui({'unified_task': options})
        except Exception as exc:
            QMessageBox.warning(self, '检查设置', str(exc))
            return
        self.worker = UnifiedWorker(options, plan)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.ready.connect(self.completed)
        self.worker.error.connect(self.failed)
        self.busy(True)
        self.worker.start()

    def preview(self):
        self.plan = None
        self.start()

    def run_task(self):
        if self.plan is None:
            return
        changes = sum(r['content'] or r['name'] != r['new_name'] for r in self.plan['rows'])
        if not changes:
            QMessageBox.information(self, '无需处理', '没有找到需要修改的内容或名称。')
            return
        if QMessageBox.question(
                self, '执行统一替换',
                f'将修改 {changes} 个文件或文件夹。原文件内容先备份到各自的“备份”文件夹，随后修改内容与名称。\n确认按当前预览执行？',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) == QMessageBox.Yes:
            self.start(self.plan)

    def cancel(self):
        if self.worker:
            self.worker.cancel()
            self.summary.setText('正在取消，当前文件完成保存后停止。')

    def fill(self, rows):
        self.table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                display = str(value)
                if j in (1, 2) and value:
                    try:
                        display = str(Path(value).relative_to(Path(self.root_edit.text()).parent))
                    except ValueError:
                        display = str(Path(value).name)
                item = QTableWidgetItem(display)
                item.setToolTip(str(value))
                self.table.setItem(i, j, item)
        self.table.resizeRowsToContents()

    def completed(self, result):
        if isinstance(result, dict):
            self.plan = result
            rows = result['rows']
            changes = sum(r['content'] or r['new_name'] != r['name'] for r in rows)
            errors = sum(bool(r['error']) for r in rows)
            unsupported = sum(bool(r['note']) for r in rows)
            self.fill([
                ('错误' if r['error'] else '文件夹' if r['directory'] else '文件',
                 r['path'], r['final_path'],
                 r['error'] or (f"内容 {r['hits']} 处；" if r['content'] else '') + (r['note'] or ''))
                for r in rows if r['content'] or r['new_name'] != r['name'] or r['error'] or r['note']
            ])
            self.summary.setText(f'已扫描 {len(rows)} 项：{changes} 项将修改，{errors} 项错误，{unsupported} 项格式仅支持改名。预览未修改文件。')
        else:
            results, self.undo_actions, cancelled, task_id = result
            self.plan = None
            self.fill([(dict(ok='成功', fail='失败', skipped='跳过')[r.status], r.path, r.output, r.detail) for r in results])
            self.summary.setText(
                ('已取消' if cancelled else '任务完成')
                + f"：成功 {sum(r.status == 'ok' for r in results)} 步，失败 {sum(r.status == 'fail' for r in results)} 步。已完成的操作可撤销。"
            )
            self.undo_btn.setEnabled(bool(self.undo_actions))
            self.main.records_dirty = True
        self.busy(False)
        self.main.show_status(self.summary.text())

    def failed(self, message):
        self.plan = None
        self.busy(False)
        self.summary.setText(message)
        self.main.show_status(message)
        QMessageBox.warning(self, '任务提示', message)

    def undo(self):
        if getattr(self.main, '_task_running', False):
            return
        if not self.undo_actions:
            return
        completed, remaining, errors = undo_actions(self.undo_actions)
        self.undo_actions = remaining
        self.undo_btn.setEnabled(bool(remaining))
        from engine.store import _atomic_write, update_records_index
        p = Path(getattr(self.main, 'UNDO_MANIFEST', '')) if getattr(self.main, 'UNDO_MANIFEST', '') else None
        task_id = ''
        if p is not None and p.exists():
            try:
                data = json.loads(p.read_text(encoding='utf-8'))
                task_id = str(data.get('task_id') or '')
                data['actions'] = [a for a in data.get('actions', []) if a not in completed]
                _atomic_write(str(p), data)
            except (OSError, ValueError) as exc:
                errors.append('撤销记录保存失败：' + str(exc))
        if task_id and getattr(self.main, 'RECORDS_DIR', ''):
            rec_path = Path(self.main.RECORDS_DIR) / (task_id + '.json')
            if rec_path.is_file():
                try:
                    rec = json.loads(rec_path.read_text(encoding='utf-8'))
                    if isinstance(rec, dict):
                        rec['undo_actions'] = list(remaining)
                        _atomic_write(str(rec_path), rec)
                        update_records_index(self.main.RECORDS_DIR, task_id + '.json', rec)
                        self.main.records_dirty = True
                except Exception:
                    pass
        self.invalidate()
        self.summary.setText(f'已撤销 {len(completed)} 步。' + ('\n'.join(errors) if errors else '可用的撤销步骤已完成。'))
        self.main.show_status(self.summary.text())

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            self.root_edit.setProperty('dragActive', True)
            repolish(self.root_edit)
            if hasattr(self, 'drop_card'):
                self.drop_card.setProperty('dragActive', True)
                repolish(self.drop_card)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        self.root_edit.setProperty('dragActive', False)
        repolish(self.root_edit)
        if hasattr(self, 'drop_card'):
            self.drop_card.setProperty('dragActive', False)
            repolish(self.drop_card)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self.root_edit.setProperty('dragActive', False)
        repolish(self.root_edit)
        if hasattr(self, 'drop_card'):
            self.drop_card.setProperty('dragActive', False)
            repolish(self.drop_card)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
        if not paths or getattr(self.main, '_task_running', False):
            return
        if Path(paths[0]).is_dir():
            self.root_edit.setText(paths[0])
            event.acceptProposedAction()
        elif Path(paths[0]).exists():
            parent_dir = str(Path(paths[0]).resolve().parent)
            self.main.show_status(f'统一替换仅支持文件夹，已跳过文件（如需处理所在目录请选择：{parent_dir}）')
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast('请拖入文件夹（统一替换不支持直接拖入单个文件）', tone='warn')
