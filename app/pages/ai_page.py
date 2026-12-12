# -*- coding: utf-8 -*-
"""AI 智能工作台: OpenAI 兼容协议 + 本地离线 OCR 文本抽取。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (QCheckBox, QComboBox, QFileDialog, QFormLayout,
                               QFrame, QGroupBox, QHBoxLayout, QHeaderView,
                               QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QMessageBox, QPlainTextEdit, QPushButton,
                               QSplitter, QTableWidget, QTableWidgetItem,
                               QVBoxLayout, QWidget)

from app.design import repolish
from app.layouts import WrapRow
from engine import ai_ops
from engine.core import collect_files
from engine.store import ParamStore
from engine.undo import undo_actions


class AiWorker(QThread):
    progress = Signal(int, int, str, float)
    ready = Signal(object)
    error = Signal(str)

    def __init__(self, task_fn):
        super().__init__()
        self.task_fn = task_fn
        self.stopped = False

    def cancel(self):
        self.stopped = True

    def run(self):
        try:
            res = self.task_fn(lambda: self.stopped, self.progress.emit)
            self.ready.emit(res)
        except Exception as exc:
            self.error.emit(str(exc))


class AiWorkbenchPage(QWidget):
    title = 'AI 智能工作台'
    kind = 'ai'
    OPS = (
        '批量文档摘要汇总',
        '批量结构化提取→Excel',
        'AI 智能重命名',
        'AI 智能分类归档',
        '批量翻译与润色',
        '自然语言助手与正则生成',
    )
    OP_HINTS = {
        '批量文档摘要汇总': '批量读取 Word/PDF/Excel/PPT/文本/图片，输出摘要汇总 Excel 与 Markdown',
        '批量结构化提取→Excel': '按自定义字段从大量文档里提取结构化信息并汇总入表',
        'AI 智能重命名': '按内容语义智能生成规范文件名，先预览确认，执行后支持撤销',
        'AI 智能分类归档': '按内容自动分类并整理进子文件夹，先预览确认，支持复制或移动撤销',
        '批量翻译与润色': '批量翻译或润色文档并保存到新目录，原文件保持不动',
        '自然语言助手与正则生成': '用大白话描述需求，自动推荐合适工具并生成正则表达式（支持纯离线兜底）',
    }

    def _op_widget(self):
        return self.mode_combo

    def __init__(self, main):
        super().__init__()
        self.main = main
        self.worker = None
        self._plan = None
        self._plan_mode = None
        self.undo_actions = []
        self._last_out_dir = ''
        self.setAcceptDrops(True)
        self.setObjectName('aiWorkbenchPage')

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 16)
        root.setSpacing(12)

        cap = QLabel('AI 智能工作台')
        cap.setProperty('role', 'title')
        root.addWidget(cap)
        desc = QLabel('支持本机离线 Ollama / LM Studio 及各类 OpenAI 兼容接口（默认不联网，仅在测试连接或执行 AI 任务时按需请求）。')
        desc.setProperty('role', 'muted')
        desc.setWordWrap(True)
        root.addWidget(desc)

        # ------------------------------------------------ 模型连接配置条
        cfg_box = QGroupBox('模型连接配置（支持纯本地离线 Ollama / LM Studio 或自带 API Key）')
        cfg_v = QVBoxLayout(cfg_box)
        cfg_v.setSpacing(8)
        r1 = QHBoxLayout()
        r1.setSpacing(8)
        self.preset_combo = QComboBox()
        self.preset_combo.setMinimumWidth(165)
        for name, _u, _m in ai_ops.AI_PRESETS:
            self.preset_combo.addItem(name)
        self.base_url_edit = QLineEdit()
        self.base_url_edit.setMinimumWidth(260)
        self.base_url_edit.setPlaceholderText('Base URL，如 http://127.0.0.1:11434/v1')
        self.model_edit = QLineEdit()
        self.model_edit.setMinimumWidth(140)
        self.model_edit.setPlaceholderText('模型名，如 qwen2.5:7b')
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setEchoMode(QLineEdit.Password)
        self.api_key_edit.setPlaceholderText('API Key（本地 Ollama 可留空）')
        self.session_key_cb = QCheckBox('仅本次会话保存 Key')
        self.session_key_cb.setChecked(True)
        self.test_btn = QPushButton('测试连接')
        self.test_btn.setCursor(Qt.PointingHandCursor)
        self.test_btn.clicked.connect(self.do_test_conn)
        self.conn_status = QLabel('未测试 · 默认零联网')
        self.conn_status.setProperty('role', 'muted')

        r1.addWidget(QLabel('预设：'))
        r1.addWidget(self.preset_combo)
        r1.addWidget(QLabel('接口地址：'))
        r1.addWidget(self.base_url_edit, 2)
        r1.addWidget(QLabel('模型：'))
        r1.addWidget(self.model_edit, 1)
        cfg_v.addLayout(r1)

        r2 = QHBoxLayout()
        r2.setSpacing(8)
        r2.addWidget(QLabel('API Key：'))
        r2.addWidget(self.api_key_edit, 1)
        r2.addWidget(self.session_key_cb)
        r2.addWidget(self.test_btn)
        r2.addWidget(self.conn_status)
        cfg_v.addLayout(r2)
        root.addWidget(cfg_box)

        # ------------------------------------------------ 主分栏
        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        splitter.setHandleWidth(8)

        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        lv.setSpacing(10)

        file_box = QGroupBox('01  输入文件（支持拖入）')
        self.file_box = file_box
        fv = QVBoxLayout(file_box)
        fv.setSpacing(8)
        self.file_edit = QLineEdit()
        self.file_edit.setObjectName('ai_input')
        self.file_edit.setClearButtonEnabled(True)
        self.file_edit.setPlaceholderText('选择文件或文件夹路径(支持直接拖入)')
        self.file_edit.textChanged.connect(self._update_count)
        fv.addWidget(self.file_edit)
        fb_row = QHBoxLayout()
        b_files = QPushButton('添加文件')
        b_files.clicked.connect(self.pick_files)
        b_dir = QPushButton('添加文件夹')
        b_dir.clicked.connect(self.pick_dir)
        b_clr = QPushButton('清空')
        b_clr.clicked.connect(self.file_edit.clear)
        self.recursive_cb = QCheckBox('包含子文件夹')
        self.recursive_cb.toggled.connect(self._update_count)
        self.count_label = QLabel('已选 0 个文件')
        self.count_label.setProperty('role', 'muted')
        fb_row.addWidget(b_files)
        fb_row.addWidget(b_dir)
        fb_row.addWidget(b_clr)
        fb_row.addWidget(self.recursive_cb)
        fb_row.addStretch(1)
        fb_row.addWidget(self.count_label)
        fv.addLayout(fb_row)
        lv.addWidget(file_box)

        param_box = QGroupBox('02  AI 任务与参数')
        self.form = QFormLayout(param_box)
        self.form.setLabelAlignment(Qt.AlignLeft)
        self.form.setSpacing(10)
        self.mode_combo = QComboBox()
        self.mode_combo.setObjectName('ai_mode')
        self.mode_combo.addItems(self.OPS)
        self.mode_combo.currentIndexChanged.connect(self._sync_mode_fields)
        self.form.addRow('任务模式', self.mode_combo)

        self.mode_hint = QLabel('')
        self.mode_hint.setWordWrap(True)
        self.mode_hint.setProperty('role', 'muted')
        self.form.addRow('', self.mode_hint)

        self.fields_edit = QLineEdit()
        self.fields_edit.setPlaceholderText('逗号分隔字段，如：合同编号,甲方,金额,签约日期')
        self._add_form_row('fields', '提取字段', self.fields_edit)

        self.rename_rule_edit = QLineEdit()
        self.rename_rule_edit.setPlaceholderText('如：YYYYMMDD_客户名_文档主题')
        self._add_form_row('rename_rule', '命名规则', self.rename_rule_edit)

        self.cats_edit = QLineEdit()
        self.cats_edit.setPlaceholderText('逗号分隔候选分类(留空则自动归纳)，如：合同,发票,报告')
        self._add_form_row('cats', '分类标签', self.cats_edit)

        self.copy_mode_cb = QCheckBox('归档时仅复制（保留原文件）')
        self._add_form_row('copy_mode', '', self.copy_mode_cb)

        self.trans_mode_combo = QComboBox()
        self.trans_mode_combo.addItems(('翻译文档', '专业润色与纠偏'))
        self._add_form_row('trans_mode', '处理方式', self.trans_mode_combo)

        self.lang_combo = QComboBox()
        self.lang_combo.addItems(('中文', '英文', '日文', '韩文', '法文', '德文'))
        self._add_form_row('lang', '目标语言', self.lang_combo)

        self.nl_query_edit = QPlainTextEdit()
        self.nl_query_edit.setMaximumHeight(82)
        self.nl_query_edit.setPlaceholderText('用大白话描述需求，如：我想把扫描件 PDF 里的手机号全部脱敏，并提取匹配手机号的正则')
        self._add_form_row('nl_query', '需求描述', self.nl_query_edit)

        self.extra_edit = QLineEdit()
        self.extra_edit.setPlaceholderText('可选附加要求（如输出风格/重点关注内容）')
        self._add_form_row('extra', '补充要求', self.extra_edit)

        self.use_ocr_cb = QCheckBox('遇到图片或扫描件 PDF 时自动启用本地离线 OCR 取字')
        self.use_ocr_cb.setChecked(True)
        self._add_form_row('use_ocr', '', self.use_ocr_cb)

        od_row = QWidget()
        oh = QHBoxLayout(od_row)
        oh.setContentsMargins(0, 0, 0, 0)
        oh.setSpacing(8)
        self.out_dir_edit = QLineEdit()
        self.out_dir_edit.setPlaceholderText('留空=保存到首个源文件旁「_AI结果」目录')
        ob = QPushButton('选择目录')
        ob.clicked.connect(self.pick_out)
        oh.addWidget(self.out_dir_edit, 1)
        oh.addWidget(ob)
        self._add_form_row('out_dir', '输出目录', od_row)
        lv.addWidget(param_box, 1)

        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)
        rv.setSpacing(8)
        self.result_summary = QLabel('选择模式并配置好参数后即可预览或执行。')
        self.result_summary.setProperty('role', 'section')
        self.result_summary.setWordWrap(True)
        rv.addWidget(self.result_summary)

        self.table = QTableWidget(0, 4)
        self.table.setObjectName('ai_results')
        self.table.setHorizontalHeaderLabels(('项目', '状态 / 分类', '结果 / 推荐路径', '说明 / 依据'))
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Interactive)
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 170)
        self.table.doubleClicked.connect(self._on_table_double_click)
        rv.addWidget(self.table, 1)

        self.nl_panel = QFrame()
        self.nl_panel.setProperty('card', True)
        nlv = QVBoxLayout(self.nl_panel)
        nlv.setContentsMargins(14, 12, 14, 12)
        nlv.setSpacing(8)
        self.nl_answer = QLabel('')
        self.nl_answer.setWordWrap(True)
        nlv.addWidget(self.nl_answer)
        rx_row = QHBoxLayout()
        self.nl_regex_edit = QLineEdit()
        self.nl_regex_edit.setReadOnly(True)
        self.nl_regex_edit.setPlaceholderText('生成的正则表达式将显示在这里')
        copy_rx = QPushButton('复制正则')
        copy_rx.clicked.connect(lambda: QGuiApplication.clipboard().setText(self.nl_regex_edit.text()))
        rx_row.addWidget(self.nl_regex_edit, 1)
        rx_row.addWidget(copy_rx)
        nlv.addLayout(rx_row)
        self.nl_list = QListWidget()
        self.nl_list.setMaximumHeight(140)
        self.nl_list.itemDoubleClicked.connect(self._jump_recommended)
        nlv.addWidget(self.nl_list)
        self.nl_panel.hide()
        rv.addWidget(self.nl_panel)

        splitter.addWidget(left)
        splitter.addWidget(right)
        splitter.setSizes([520, 520])
        root.addWidget(splitter, 1)

        # ------------------------------------------------ 动作栏
        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(10)

        self.preview_btn = QPushButton('生成 AI 预览方案')
        self.preview_btn.setObjectName('ai_preview')
        self.preview_btn.clicked.connect(self.do_preview)

        self.run_btn = QPushButton('开始执行')
        self.run_btn.setObjectName('ai_run')
        self.run_btn.setProperty('accent', True)
        self.run_btn.clicked.connect(self.do_run)

        self.cancel_btn = QPushButton('取消任务')
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.do_cancel)

        self.open_out_btn = QPushButton('打开结果目录')
        self.open_out_btn.setVisible(False)
        self.open_out_btn.clicked.connect(self._open_out)

        self.undo_btn = QPushButton('撤销本次操作')
        self.undo_btn.setEnabled(False)
        self.undo_btn.clicked.connect(self.do_undo)

        ab_l.addWidget(self.preview_btn)
        ab_l.addWidget(self.run_btn)
        ab_l.addWidget(self.cancel_btn)
        ab_l.addStretch(1)
        ab_l.addWidget(self.open_out_btn)
        ab_l.addWidget(self.undo_btn)
        root.addWidget(action_bar)

        self._load_config()
        self.preset_combo.currentIndexChanged.connect(self._apply_preset)
        self._sync_mode_fields()

    def _add_form_row(self, key: str, label: str, widget):
        if not hasattr(self, '_mode_rows'):
            self._mode_rows = {}
        self._mode_rows[key] = widget
        self.form.addRow(label, widget)

    def _load_config(self):
        cfg = ParamStore().load_ai_config()
        preset_name = cfg.get('preset') or ai_ops.AI_PRESETS[0][0]
        idx = self.preset_combo.findText(preset_name)
        if idx >= 0:
            self.preset_combo.setCurrentIndex(idx)
        default_url, default_model = ai_ops.AI_PRESETS[max(0, idx)][1:]
        self.base_url_edit.setText(cfg.get('base_url') or default_url)
        self.model_edit.setText(cfg.get('model') or default_model)
        self.session_key_cb.setChecked(cfg.get('session_only_key', True))
        if not cfg.get('session_only_key', True):
            self.api_key_edit.setText(cfg.get('api_key') or '')

    def _apply_preset(self, idx: int):
        if 0 <= idx < len(ai_ops.AI_PRESETS):
            _name, url, model = ai_ops.AI_PRESETS[idx]
            self.base_url_edit.setText(url)
            self.model_edit.setText(model)
            self._save_config()

    def _current_config(self) -> dict:
        return {
            'preset': self.preset_combo.currentText(),
            'base_url': self.base_url_edit.text().strip(),
            'model': self.model_edit.text().strip(),
            'api_key': self.api_key_edit.text().strip(),
            'session_only_key': self.session_key_cb.isChecked(),
        }

    def _save_config(self):
        try:
            ParamStore().save_ai_config(self._current_config())
        except Exception:
            pass

    def _sync_mode_fields(self):
        mode = self.mode_combo.currentText()
        self.mode_hint.setText('提示：' + self.OP_HINTS.get(mode, ''))
        vis_map = {
            '批量文档摘要汇总': {'extra', 'use_ocr', 'out_dir'},
            '批量结构化提取→Excel': {'fields', 'use_ocr', 'out_dir'},
            'AI 智能重命名': {'rename_rule', 'use_ocr'},
            'AI 智能分类归档': {'cats', 'copy_mode', 'use_ocr', 'out_dir'},
            '批量翻译与润色': {'trans_mode', 'lang', 'extra', 'use_ocr', 'out_dir'},
            '自然语言助手与正则生成': {'nl_query'},
        }
        active = vis_map.get(mode, set())
        for key, w in self._mode_rows.items():
            vis = key in active
            lbl = self.form.labelForField(w)
            w.setVisible(vis)
            if lbl is not None:
                lbl.setVisible(vis)

        is_plan_mode = mode in ('AI 智能重命名', 'AI 智能分类归档')
        self.preview_btn.setVisible(is_plan_mode)
        self.nl_panel.setVisible(mode == '自然语言助手与正则生成')
        if is_plan_mode:
            has_plan = self._plan is not None and self._plan_mode == mode
            self.run_btn.setText('执行已预览方案')
            self.run_btn.setEnabled(has_plan)
            self.preview_btn.setProperty('accent', not has_plan)
            self.run_btn.setProperty('accent', has_plan)
        else:
            self.run_btn.setText('开始分析与推荐' if mode == '自然语言助手与正则生成' else '开始处理')
            self.run_btn.setEnabled(True)
            self.run_btn.setProperty('accent', True)
            self.preview_btn.setProperty('accent', False)
        repolish(self.preview_btn)
        repolish(self.run_btn)

    def pick_files(self):
        files, _ = QFileDialog.getOpenFileNames(self, '选择要处理的文件')
        if files:
            self.file_edit.setText('||'.join(files))

    def pick_dir(self):
        d = QFileDialog.getExistingDirectory(self, '选择文件夹')
        if d:
            self.file_edit.setText(d)

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self.out_dir_edit.setText(d)

    def current_files(self) -> list:
        raw = self.file_edit.text().strip()
        if not raw:
            return []
        files = []
        for p in [x.strip() for x in raw.split('||') if x.strip()]:
            if os.path.isfile(p):
                files.append(p)
            elif os.path.isdir(p):
                files.extend(collect_files(p, self.recursive_cb.isChecked()))
        seen = set()
        out = []
        for f in files:
            k = os.path.normcase(os.path.abspath(f))
            if k not in seen:
                seen.add(k)
                out.append(f)
        return out

    def _update_count(self):
        n = len(self.current_files())
        self.count_label.setText(f'已选 {n} 个文件')
        self._plan = None
        if self.mode_combo.currentText() in ('AI 智能重命名', 'AI 智能分类归档'):
            self._sync_mode_fields()

    def _set_busy(self, on: bool):
        self.test_btn.setEnabled(not on)
        self.preview_btn.setEnabled(not on)
        self.cancel_btn.setEnabled(on)
        self.mode_combo.setEnabled(not on)
        self.main.set_running(on, 'AI 智能工作台')
        if not on:
            self._sync_mode_fields()
        else:
            self.run_btn.setEnabled(False)

    def do_test_conn(self):
        cfg = self._current_config()
        self._save_config()
        self.conn_status.setText('正在测试连接…')

        def _work(_cancel, _prog):
            return ('test', ai_ops.test_connection(cfg))

        self._launch(_work)

    def _resolve_out_dir(self, files: list) -> str:
        d = self.out_dir_edit.text().strip()
        if d:
            return d
        base = os.path.dirname(os.path.abspath(files[0])) if files else os.getcwd()
        return os.path.join(base, '_AI结果')

    def do_preview(self):
        mode = self.mode_combo.currentText()
        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择要处理的文件或文件夹')
            return
        cfg = self._current_config()
        self._save_config()
        use_ocr = self.use_ocr_cb.isChecked()
        if mode == 'AI 智能重命名':
            rule = self.rename_rule_edit.text().strip()
            self._launch(lambda c, p: ('plan_rename', ai_ops.ai_plan_smart_rename(
                files, cfg, rule, use_ocr=use_ocr, cancel=c, progress=p)))
        elif mode == 'AI 智能分类归档':
            cats = [x.strip() for x in self.cats_edit.text().replace('，', ',').split(',') if x.strip()]
            target_root = self.out_dir_edit.text().strip() or os.path.dirname(os.path.abspath(files[0]))
            self._launch(lambda c, p: ('plan_classify', ai_ops.ai_plan_smart_classify(
                files, cfg, cats, target_root, use_ocr=use_ocr, cancel=c, progress=p)))

    def do_run(self):
        mode = self.mode_combo.currentText()
        cfg = self._current_config()
        self._save_config()
        if mode == '自然语言助手与正则生成':
            query = self.nl_query_edit.toPlainText().strip()
            if not query:
                QMessageBox.information(self, self.main.APP_NAME, '请先输入需求描述')
                return
            tools = []
            home = self.main.pages[0] if self.main.pages else None
            if home and hasattr(home, '_entries'):
                tools = list(home._entries)
            self._launch(lambda _c, _p: ('nl', ai_ops.ai_nl_assistant(query, cfg, tools)))
            return

        if mode in ('AI 智能重命名', 'AI 智能分类归档'):
            if self._plan is None or self._plan_mode != mode:
                self.do_preview()
                return
            plan = list(self._plan)
            if mode == 'AI 智能重命名':
                self._launch(lambda _c, _p: ('exec_undo', ai_ops.ai_apply_rename_plan(plan)))
            else:
                copy_mode = self.copy_mode_cb.isChecked()
                self._launch(lambda _c, _p: ('exec_undo', ai_ops.ai_apply_classify_plan(plan, copy_mode=copy_mode)))
            return

        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择要处理的文件或文件夹')
            return
        out_dir = self._resolve_out_dir(files)
        use_ocr = self.use_ocr_cb.isChecked()
        extra = self.extra_edit.text().strip()
        if mode == '批量文档摘要汇总':
            self._launch(lambda c, p: ('summary', ai_ops.ai_summarize_files(
                files, cfg, out_dir, extra, use_ocr=use_ocr, cancel=c, progress=p), out_dir))
        elif mode == '批量结构化提取→Excel':
            fields = [x.strip() for x in self.fields_edit.text().replace('，', ',').split(',') if x.strip()]
            if not fields:
                QMessageBox.warning(self, self.main.APP_NAME, '请填写提取字段（逗号分隔）')
                return
            self._launch(lambda c, p: ('extract', ai_ops.ai_extract_to_excel(
                files, cfg, fields, out_dir, use_ocr=use_ocr, cancel=c, progress=p), out_dir))
        elif mode == '批量翻译与润色':
            tmode = 'translate' if self.trans_mode_combo.currentIndex() == 0 else 'polish'
            lang = self.lang_combo.currentText()
            self._launch(lambda c, p: ('translate', ai_ops.ai_translate_or_polish(
                files, cfg, tmode, lang, out_dir, extra, use_ocr=use_ocr, cancel=c, progress=p), out_dir))

    def _launch(self, task_fn):
        if getattr(self.main, '_task_running', False):
            QMessageBox.information(self, self.main.APP_NAME, '请等待当前任务完成后再试。')
            return
        self.worker = AiWorker(task_fn)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.ready.connect(self._on_ready)
        self.worker.error.connect(self._on_error)
        self._set_busy(True)
        self.worker.start()

    def do_cancel(self):
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.result_summary.setText('正在取消…')

    def _on_error(self, message: str):
        self._set_busy(False)
        self.result_summary.setText('执行未完成：' + message)
        self.main.show_status(message)
        QMessageBox.warning(self, self.main.APP_NAME, message)

    def _on_ready(self, payload):
        kind = payload[0]
        self._set_busy(False)
        if kind == 'test':
            ok, msg = payload[1]
            self.conn_status.setText(msg if ok else '连接失败：' + msg)
            self.main.show_status(self.conn_status.text())
            if not ok:
                QMessageBox.warning(self, '连接测试', msg)
            return

        if kind in ('summary', 'extract'):
            results, out_file = payload[1]
            self._last_out_dir = payload[2]
            self._fill_results(results)
            ok_n = sum(1 for r in results if r.status == 'ok')
            self.result_summary.setText(f'完成：成功 {ok_n}/{len(results)}' + (f' · 已导出 {out_file}' if out_file else ''))
            self.open_out_btn.setVisible(bool(out_file or self._last_out_dir))
            self.main.show_status(self.result_summary.text())
            return

        if kind == 'translate':
            results = payload[1]
            self._last_out_dir = payload[2]
            self._fill_results(results)
            ok_n = sum(1 for r in results if r.status == 'ok')
            self.result_summary.setText(f'处理完成：成功 {ok_n}/{len(results)} · 输出目录：{self._last_out_dir}')
            self.open_out_btn.setVisible(True)
            self.main.show_status(self.result_summary.text())
            return

        if kind == 'plan_rename':
            plan = payload[1]
            self._plan = plan
            self._plan_mode = 'AI 智能重命名'
            rows = [(r['old_name'], '错误' if r['error'] else '重命名', r['new_name'], r['error'] or r['reason']) for r in plan]
            self._fill_table(rows)
            self.result_summary.setText(f'已生成 {len(plan)} 项重命名预览，请核对后点击「执行已预览方案」。')
            self._sync_mode_fields()
            return

        if kind == 'plan_classify':
            plan = payload[1]
            self._plan = plan
            self._plan_mode = 'AI 智能分类归档'
            rows = [(os.path.basename(r['path']), '错误' if r['error'] else r['category'], r['dest'], r['error'] or r['reason']) for r in plan]
            self._fill_table(rows)
            self.result_summary.setText(f'已生成 {len(plan)} 项智能分类预览，请核对后点击「执行已预览方案」。')
            self._sync_mode_fields()
            return

        if kind == 'exec_undo':
            results, actions = payload[1]
            self._plan = None
            self.undo_actions = actions
            self.undo_btn.setEnabled(bool(actions))
            self._fill_results(results)
            ok_n = sum(1 for r in results if r.status == 'ok')
            self.result_summary.setText(f'执行完成：成功 {ok_n}/{len(results)}' + ('（支持一键撤销）' if actions else ''))
            self._sync_mode_fields()
            return

        if kind == 'nl':
            data = payload[1]
            self.nl_panel.show()
            self.nl_answer.setText(data.get('explanation', ''))
            self.nl_regex_edit.setText(data.get('regex', ''))
            self.nl_list.clear()
            rows = []
            for p, o, reason in data.get('recommended') or []:
                it = QListWidgetItem(f'[{p}] {o or p} — {reason}')
                it.setData(Qt.UserRole, (p, o or None))
                self.nl_list.addItem(it)
                rows.append((o or p, p, '双击可跳转该工具', reason))
            self._fill_table(rows)
            self.result_summary.setText(f'已匹配 {len(rows)} 个推荐工具（双击条目直达）。')

    def _fill_results(self, results):
        rows = [
            (os.path.basename(r.path),
             {'ok': '成功', 'fail': '失败', 'skipped': '跳过'}.get(r.status, r.status),
             r.output or '',
             r.detail or '')
            for r in results
        ]
        self._fill_table(rows)

    def _fill_table(self, rows):
        self.table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                it = QTableWidgetItem(str(val))
                it.setToolTip(str(val))
                self.table.setItem(i, j, it)

    def _jump_recommended(self, item: QListWidgetItem):
        pair = item.data(Qt.UserRole)
        if isinstance(pair, tuple) and len(pair) == 2:
            self.main.goto_feature(pair[0], pair[1])

    def _on_table_double_click(self, index):
        if self.mode_combo.currentText() == '自然语言助手与正则生成':
            row = index.row()
            if 0 <= row < self.nl_list.count():
                self._jump_recommended(self.nl_list.item(row))

    def _open_out(self):
        if self._last_out_dir and os.path.isdir(self._last_out_dir):
            self.main.open_path(self._last_out_dir)

    def do_undo(self):
        if not self.undo_actions:
            return
        completed, remaining, errors = undo_actions(self.undo_actions)
        self.undo_actions = remaining
        self.undo_btn.setEnabled(bool(remaining))
        msg = f'已撤销 {len(completed)} 项。' + ('\n'.join(errors[:3]) if errors else '')
        self.result_summary.setText(msg)
        self.main.show_status(msg)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            self.file_box.setProperty('dragActive', True)
            repolish(self.file_box)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        self.file_box.setProperty('dragActive', False)
        repolish(self.file_box)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        self.file_box.setProperty('dragActive', False)
        repolish(self.file_box)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if os.path.exists(u.toLocalFile())]
        if paths:
            self.file_edit.setText(paths[0] if len(paths) == 1 and os.path.isdir(paths[0]) else '||'.join(paths))
            event.acceptProposedAction()
