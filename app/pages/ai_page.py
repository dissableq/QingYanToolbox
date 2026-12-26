# -*- coding: utf-8 -*-
"""AI 智能工作台: 输入需求直出最终文件（混合工具编排 + AST 安全沙箱 + 本地离线 OCR）。"""
from __future__ import annotations

import os
import re
import threading

from PySide6.QtCore import QEvent, Qt, QThread, Signal
from PySide6.QtWidgets import (QCheckBox, QDialog, QFileDialog, QFrame,
                               QGridLayout, QHBoxLayout,
                               QHeaderView, QInputDialog, QLabel, QLineEdit, QListWidget,
                               QMessageBox, QPlainTextEdit, QPushButton, QScrollArea,
                               QSplitter, QTableWidget, QTableWidgetItem, QVBoxLayout,
                               QWidget)

from app import icons
from app.design import PageHeader, repolish
from app.layouts import WrapRow
from app.pages.base import make_combo
from app.preview_drawer import FilePreviewDrawer
from app.web_ai_dialog import WebAiBridgeDialog
from engine import ai_agent, ai_ops, web_ai_bridge
from engine.core import collect_files
from engine.store import ParamStore
from engine.undo import undo_actions


class AiWorker(QThread):
    progress = Signal(int, int, str, float)
    step_update = Signal(int, str, str, str, str)
    stream_update = Signal(str)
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
            res = self.task_fn(
                lambda: self.stopped,
                self.progress.emit,
                self.step_update.emit,
                self.stream_update.emit,
            )
            self.ready.emit(res)
        except Exception as exc:
            self.error.emit(str(exc))


def _format_size_label(path: str) -> str:
    ext = os.path.splitext(path)[1].lstrip('.').upper() or 'FILE'
    try:
        sz = os.path.getsize(path)
    except OSError:
        return ext
    if sz < 1024:
        return f'{ext} · {sz} B'
    if sz < 1024 * 1024:
        return f'{ext} · {sz / 1024:.1f} KB'
    return f'{ext} · {sz / (1024 * 1024):.2f} MB'


class AiWorkbenchPage(QWidget):
    _web_bridge_request = Signal(object)

    title = 'AI 智能工作台'
    kind = 'ai'
    OPS = ('按需求直接处理并输出文件',)
    OP_HINTS = {
        '按需求直接处理并输出文件': '拖入文件并直接用大白话输入要求，AI 自动读取、处理并输出最终文件（默认不动原文件）',
    }

    def _op_widget(self):
        return None

    def __init__(self, main):
        super().__init__()
        self.main = main
        self.worker = None
        self._plan = None
        self.undo_actions = []
        self._last_out_dir = ''
        self._step_rows: list[dict] = []
        self._session_history: list[dict] = []
        self._last_outputs: list[str] = []
        self._last_req = ''
        self._active_web_dlg = None
        self.setAcceptDrops(True)
        self.setObjectName('aiWorkbenchPage')

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 16)
        root.setSpacing(12)

        self._page_header = PageHeader(
            'AI 智能工作台', 'ai',
            '拖入文件（或留空直接生成）→ 用大白话输入最终目的 → AI 自动读文件、编排工具或运行安全沙箱脚本，直接产出 Word / Excel / PPT / PDF / 整理文件（默认零联网、不动原文件）。',
            self.main.theme,
        )
        root.addWidget(self._page_header)

        # ------------------------------------------------ 模型连接配置条（静默浅底卡片）
        cfg_box = QFrame()
        cfg_box.setProperty('subtleCard', True)
        cfg_v = QVBoxLayout(cfg_box)
        cfg_v.setContentsMargins(14, 12, 14, 12)
        cfg_v.setSpacing(8)
        r1 = WrapRow()
        r1.setSpacing(8)
        self.preset_combo = make_combo(())
        self.preset_combo.setMinimumWidth(140)
        for name, _u, _m in ai_ops.AI_PRESETS:
            self.preset_combo.addItem(name)
        self.base_url_edit = QLineEdit()
        self.base_url_edit.setMinimumWidth(180)
        self.base_url_edit.setPlaceholderText('Base URL，如 http://127.0.0.1:11434/v1')
        self.model_edit = QLineEdit()
        self.model_edit.setMinimumWidth(120)
        self.model_edit.setPlaceholderText('模型名，如 qwen2.5:7b')
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setEchoMode(QLineEdit.Password)
        self.api_key_edit.setPlaceholderText('API Key（本地 Ollama 可留空）')
        self.session_key_cb = QCheckBox('仅本次会话保存 Key')
        self.session_key_cb.setChecked(True)
        self.test_btn = QPushButton('测试连接')
        self.test_btn.setIcon(icons.get_icon('refresh', 14, self.main.theme.INK))
        self.test_btn.setCursor(Qt.PointingHandCursor)
        self.test_btn.clicked.connect(self.do_test_conn)
        self.conn_status = QLabel('未测试 · 默认零联网')
        self.conn_status.setProperty('role', 'muted')

        r1.addWidget(QLabel('预设：'))
        r1.addWidget(self.preset_combo)
        r1.addWidget(QLabel('接口地址：'))
        r1.addWidget(self.base_url_edit, 2)
        self.fetch_models_btn = QPushButton('拉取模型')
        self.fetch_models_btn.setCursor(Qt.PointingHandCursor)
        self.fetch_models_btn.setToolTip('从当前接口拉取可用模型列表并快速选择')
        self.fetch_models_btn.clicked.connect(self.do_fetch_models)
        r1.addWidget(QLabel('模型：'))
        r1.addWidget(self.model_edit, 1)
        r1.addWidget(self.fetch_models_btn)
        cfg_v.addLayout(r1)

        r2 = WrapRow()
        r2.setSpacing(8)
        r2.addWidget(QLabel('API Key：'))
        r2.addWidget(self.api_key_edit, 1)
        r2.addWidget(self.session_key_cb)
        r2.addWidget(self.test_btn)
        r2.addWidget(self.conn_status)
        cfg_v.addLayout(r2)

        self.web_ai_bar = QWidget()
        wb_l = QHBoxLayout(self.web_ai_bar)
        wb_l.setContentsMargins(0, 2, 0, 0)
        wb_l.setSpacing(8)
        self.web_ai_hint_lbl = QLabel('')
        self.web_ai_hint_lbl.setProperty('role', 'muted')
        self.web_login_btn = QPushButton('打开网页登录')
        self.web_login_btn.setCursor(Qt.PointingHandCursor)
        self.web_login_btn.clicked.connect(self._open_web_ai_login)
        self.web_clear_btn = QPushButton('清除登录缓存')
        self.web_clear_btn.setCursor(Qt.PointingHandCursor)
        self.web_clear_btn.clicked.connect(self._clear_web_ai_session)
        wb_l.addWidget(self.web_ai_hint_lbl, 1)
        wb_l.addWidget(self.web_login_btn)
        wb_l.addWidget(self.web_clear_btn)
        self.web_ai_bar.setVisible(False)
        cfg_v.addWidget(self.web_ai_bar)
        root.addWidget(cfg_box)
        self._web_bridge_request.connect(self._handle_web_bridge_request)

        # ------------------------------------------------ 主分栏
        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)
        splitter.setHandleWidth(8)
        self._main_splitter = splitter

        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 4, 0)
        lv.setSpacing(10)
        left_scroll = QScrollArea()
        left_scroll.setWidget(left)
        left_scroll.setWidgetResizable(True)
        left_scroll.setFrameShape(QFrame.NoFrame)
        left_scroll.setMinimumWidth(340)
        left_scroll.viewport().setAutoFillBackground(False)

        file_box = QFrame()
        file_box.setProperty('dropZone', True)
        self.file_box = file_box
        fv = QVBoxLayout(file_box)
        fv.setContentsMargins(16, 14, 16, 12)
        fv.setSpacing(8)
        fhdr = QHBoxLayout()
        fhdr.setSpacing(8)
        from app import icons as _icons
        f_ico = QLabel()
        f_ico.setPixmap(_icons.get_icon_pixmap('upload', 18, self.main.theme.ACCENT_BRIGHT))
        self._drop_icon_lbl = f_ico
        f_lbl = QLabel('输入文件（可选，支持拖入）')
        f_lbl.setProperty('role', 'section')
        self.count_label = QLabel('未选文件 · 可直接按需求生成')
        self.count_label.setProperty('role', 'muted')
        fhdr.addWidget(f_ico)
        fhdr.addWidget(f_lbl)
        fhdr.addStretch(1)
        fhdr.addWidget(self.count_label)
        fv.addLayout(fhdr)
        self.file_edit = QLineEdit()
        self.file_edit.setObjectName('ai_input')
        self.file_edit.setClearButtonEnabled(True)
        self.file_edit.setPlaceholderText('选择或拖入要处理的文件 / 文件夹（留空也可按要求从零生成新文件）')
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
        fb_row.addWidget(b_files)
        fb_row.addWidget(b_dir)
        fb_row.addWidget(b_clr)
        fb_row.addStretch(1)
        fb_row.addWidget(self.recursive_cb)
        fv.addLayout(fb_row)
        lv.addWidget(file_box)

        req_box = QFrame()
        req_box.setProperty('surfaceCard', True)
        rv_req = QVBoxLayout(req_box)
        rv_req.setContentsMargins(16, 14, 16, 14)
        rv_req.setSpacing(8)
        req_hdr = QLabel('直接告诉我你要做什么')
        req_hdr.setProperty('role', 'section')
        rv_req.addWidget(req_hdr)

        self.prompt_edit = QPlainTextEdit()
        self.prompt_edit.setObjectName('ai_prompt')
        self.prompt_edit.setMinimumHeight(112)
        self.prompt_edit.setPlaceholderText(
            '直接输入最终要求（按 Ctrl+Enter 立即执行），例如：\n'
            '· 读取这些合同，提取「编号、甲方、金额、日期」，生成带汇总行和美观样式的《合同台账.xlsx》\n'
            '· 把这批扫描件 PDF 先离线 OCR 识字再对手机号和身份证脱敏，最后合并输出为《归档件.docx》'
        )
        self.prompt_edit.textChanged.connect(self._on_prompt_changed)
        self.prompt_edit.installEventFilter(self)
        rv_req.addWidget(self.prompt_edit, 1)

        chips_hdr = QHBoxLayout()
        chips_hdr.setSpacing(6)
        chips_label = QLabel('常用场景示例（点击填入，可自由改写）：')
        chips_label.setProperty('role', 'muted')
        self.save_tpl_btn = QPushButton('收藏当前需求')
        self.save_tpl_btn.setProperty('chip', True)
        self.save_tpl_btn.setCursor(Qt.PointingHandCursor)
        self.save_tpl_btn.clicked.connect(self._save_prompt_template)
        self.load_tpl_btn = QPushButton('我的模板')
        self.load_tpl_btn.setProperty('chip', True)
        self.load_tpl_btn.setCursor(Qt.PointingHandCursor)
        self.load_tpl_btn.clicked.connect(self._pick_prompt_template)
        chips_hdr.addWidget(chips_label)
        chips_hdr.addStretch(1)
        chips_hdr.addWidget(self.save_tpl_btn)
        chips_hdr.addWidget(self.load_tpl_btn)
        rv_req.addLayout(chips_hdr)
        chips_wrap = WrapRow()
        self.example_chips: list[QPushButton] = []
        for idx, (label, text) in enumerate(ai_agent.QUICK_EXAMPLES):
            btn = QPushButton(label)
            btn.setObjectName(f'aiExample_{idx}')
            btn.setProperty('exampleChip', True)
            btn.setCursor(Qt.PointingHandCursor)
            btn.setToolTip(text)
            btn.clicked.connect(lambda _=False, t=text: self._apply_example(t))
            chips_wrap.addWidget(btn)
            self.example_chips.append(btn)
        rv_req.addLayout(chips_wrap)

        od_row = QHBoxLayout()
        od_row.setSpacing(8)
        od_row.addWidget(QLabel('输出目录：'))
        self.out_dir_edit = QLineEdit()
        self.out_dir_edit.setPlaceholderText('留空=保存到首个源文件旁「_AI结果」目录（绝不覆盖源文件）')
        ob = QPushButton('选择目录')
        ob.clicked.connect(self.pick_out)
        od_row.addWidget(self.out_dir_edit, 1)
        od_row.addWidget(ob)
        rv_req.addLayout(od_row)

        opt_grid = QGridLayout()
        opt_grid.setHorizontalSpacing(14)
        opt_grid.setVerticalSpacing(6)
        self.use_ocr_cb = QCheckBox('扫描件/图片自动离线 OCR 取字')
        self.use_ocr_cb.setChecked(True)
        self.preview_first_cb = QCheckBox('执行前先预览方案')
        self.preview_first_cb.setChecked(False)
        self.preview_first_cb.toggled.connect(self._sync_action_buttons)
        self.allow_inplace_cb = QCheckBox('允许原地修改/重命名（自动备份可撤销）')
        self.allow_inplace_cb.setChecked(False)
        self.allow_sandbox_cb = QCheckBox('允许安全沙箱脚本（复杂计算/排版）')
        self.allow_sandbox_cb.setChecked(True)
        opt_grid.addWidget(self.use_ocr_cb, 0, 0)
        opt_grid.addWidget(self.preview_first_cb, 0, 1)
        opt_grid.addWidget(self.allow_inplace_cb, 1, 0)
        opt_grid.addWidget(self.allow_sandbox_cb, 1, 1)
        rv_req.addLayout(opt_grid)

        lv.addWidget(req_box, 1)

        # ------------------------------------------------ 右栏：实时步骤与最终产出文件
        right = QWidget()
        rv = QVBoxLayout(right)
        rv.setContentsMargins(0, 0, 0, 0)
        rv.setSpacing(8)

        self.result_summary = QLabel('输入需求后点击「按需求直接执行」，执行步骤与最终文件将显示在下方。')
        self.result_summary.setProperty('role', 'section')
        self.result_summary.setWordWrap(True)
        rv.addWidget(self.result_summary)

        right_split = QSplitter(Qt.Vertical)
        right_split.setChildrenCollapsible(False)
        right_split.setHandleWidth(6)
        self._right_split = right_split

        steps_box = QFrame()
        steps_box.setProperty('surfaceCard', True)
        sb_l = QVBoxLayout(steps_box)
        sb_l.setContentsMargins(14, 12, 14, 12)
        sb_l.setSpacing(8)
        sb_hdr = QLabel('执行方案与实时进度')
        sb_hdr.setProperty('role', 'section')
        sb_l.addWidget(sb_hdr)
        self.steps_table = QTableWidget(0, 4)
        self.steps_table.setObjectName('ai_steps')
        self.steps_table.setHorizontalHeaderLabels(('步骤', '方式', '状态', '说明'))
        self.steps_table.verticalHeader().setVisible(False)
        self.steps_table.setShowGrid(False)
        self.steps_table.setAlternatingRowColors(True)
        self.steps_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.steps_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.steps_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.steps_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.steps_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        sb_l.addWidget(self.steps_table)
        self._steps_empty = QLabel(
            '执行方案拆解与实时进度会显示在这里', self.steps_table.viewport())
        self._steps_empty.setAlignment(Qt.AlignCenter)
        self._steps_empty.setWordWrap(True)
        self._steps_empty.setProperty('role', 'emptyOverlay')
        self._steps_empty.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.steps_table.viewport().installEventFilter(self)
        right_split.addWidget(steps_box)

        outputs_box = QFrame()
        outputs_box.setProperty('surfaceCard', True)
        ob_l = QVBoxLayout(outputs_box)
        ob_l.setContentsMargins(14, 12, 14, 12)
        ob_l.setSpacing(8)
        ob_top = QHBoxLayout()
        ob_top.setContentsMargins(0, 0, 0, 0)
        ob_top.setSpacing(8)
        ob_hdr = QLabel('最终产出文件（双击直接打开）')
        ob_hdr.setProperty('role', 'section')
        self.preview_drawer_btn = QPushButton('即时预览')
        self.preview_drawer_btn.setProperty('chip', True)
        self.preview_drawer_btn.setObjectName('ai_previewToggle')
        self.preview_drawer_btn.setCheckable(True)
        self.preview_drawer_btn.setCursor(Qt.PointingHandCursor)
        self.preview_drawer_btn.toggled.connect(self._toggle_preview_drawer)
        ob_top.addWidget(ob_hdr)
        ob_top.addStretch(1)
        ob_top.addWidget(self.preview_drawer_btn)
        ob_l.addLayout(ob_top)

        self.outputs_table = QTableWidget(0, 3)
        self.outputs_table.setObjectName('ai_outputs')
        self.outputs_table.setMinimumHeight(92)
        self.outputs_table.setHorizontalHeaderLabels(('产出文件', '格式 / 大小', '保存路径'))
        self.outputs_table.verticalHeader().setVisible(False)
        self.outputs_table.setShowGrid(False)
        self.outputs_table.setAlternatingRowColors(True)
        self.outputs_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.outputs_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Interactive)
        self.outputs_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.outputs_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.outputs_table.setColumnWidth(0, 180)
        self.outputs_table.doubleClicked.connect(self._open_selected_output)
        self.outputs_table.itemSelectionChanged.connect(self._on_output_selected)
        self.outputs_table.itemClicked.connect(lambda _it=None: self._on_output_selected())

        self.preview_drawer = FilePreviewDrawer(self.main)
        self.preview_drawer.closed.connect(self._on_preview_drawer_closed)
        self.preview_drawer.hide()

        self._out_splitter = QSplitter(Qt.Vertical)
        self._out_splitter.setChildrenCollapsible(False)
        self._out_splitter.setHandleWidth(6)
        self._out_splitter.addWidget(self.outputs_table)
        self._out_splitter.addWidget(self.preview_drawer)
        self._out_splitter.setStretchFactor(0, 1)
        self._out_splitter.setStretchFactor(1, 0)
        ob_l.addWidget(self._out_splitter, 1)

        self._outputs_empty = QLabel(
            '最终生成或整理完成的文件列表将显示在这里', self.outputs_table.viewport())
        self._outputs_empty.setAlignment(Qt.AlignCenter)
        self._outputs_empty.setWordWrap(True)
        self._outputs_empty.setProperty('role', 'emptyOverlay')
        self._outputs_empty.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.outputs_table.viewport().installEventFilter(self)
        right_split.addWidget(outputs_box)

        right_split.setSizes([220, 280])
        rv.addWidget(right_split, 1)

        # 多轮微调输入栏（产出文件后显示）
        self.followup_box = QFrame()
        self.followup_box.setProperty('subtleCard', True)
        self.followup_box.setObjectName('ai_followupBox')
        fb_l = QHBoxLayout(self.followup_box)
        fb_l.setContentsMargins(12, 8, 12, 8)
        fb_l.setSpacing(8)
        self.followup_edit = QLineEdit()
        self.followup_edit.setObjectName('ai_followup')
        self.followup_edit.setClearButtonEnabled(True)
        self.followup_edit.setPlaceholderText(
            '基于当前产出继续微调，例如：增加合计行、改用深青表头或另存为 PDF…')
        self.followup_edit.returnPressed.connect(self.do_followup)
        self.followup_btn = QPushButton('继续微调')
        self.followup_btn.setObjectName('ai_followup_btn')
        self.followup_btn.setProperty('accent', True)
        self.followup_btn.setCursor(Qt.PointingHandCursor)
        self.followup_btn.clicked.connect(self.do_followup)
        self.reset_session_btn = QPushButton('新对话')
        self.reset_session_btn.setObjectName('ai_reset_session')
        self.reset_session_btn.setCursor(Qt.PointingHandCursor)
        self.reset_session_btn.clicked.connect(self._reset_session)
        fb_l.addWidget(self.followup_edit, 1)
        fb_l.addWidget(self.followup_btn)
        fb_l.addWidget(self.reset_session_btn)
        self.followup_box.hide()
        rv.addWidget(self.followup_box)

        splitter.addWidget(left_scroll)
        splitter.addWidget(right)
        splitter.setSizes([540, 520])
        root.addWidget(splitter, 1)

        # ------------------------------------------------ 动作栏
        action_bar = QFrame()
        action_bar.setProperty('actionBar', True)
        self.action_bar = action_bar
        ab_l = QHBoxLayout(action_bar)
        ab_l.setContentsMargins(16, 10, 16, 10)
        ab_l.setSpacing(10)

        self.run_btn = QPushButton('按需求直接执行')
        self.run_btn.setObjectName('ai_run')
        self.run_btn.setProperty('accent', True)
        self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run_btn.clicked.connect(self.do_run)

        self.replan_btn = QPushButton('重新生成方案')
        self.replan_btn.setIcon(icons.get_icon('refresh', 14, self.main.theme.INK))
        self.replan_btn.setVisible(False)
        self.replan_btn.clicked.connect(self.do_replan)

        self.cancel_btn = QPushButton('取消任务')
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.do_cancel)

        self.open_out_btn = QPushButton('打开输出目录')
        self.open_out_btn.setIcon(icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))
        self.open_out_btn.setVisible(False)
        self.open_out_btn.clicked.connect(self._open_out)

        self.export_report_btn = QPushButton('导出执行报告')
        self.export_report_btn.setVisible(False)
        self.export_report_btn.setCursor(Qt.PointingHandCursor)
        self.export_report_btn.clicked.connect(self._export_run_report)

        self.undo_btn = QPushButton('撤销原地修改')
        self.undo_btn.setIcon(icons.get_icon('undo', 14, self.main.theme.INK))
        self.undo_btn.setEnabled(False)
        self.undo_btn.clicked.connect(self.do_undo)

        ab_l.addWidget(self.run_btn)
        ab_l.addWidget(self.replan_btn)
        ab_l.addWidget(self.cancel_btn)
        ab_l.addStretch(1)
        ab_l.addWidget(self.export_report_btn)
        ab_l.addWidget(self.open_out_btn)
        ab_l.addWidget(self.undo_btn)
        root.addWidget(action_bar)

        self._load_config()
        self.preset_combo.currentIndexChanged.connect(self._apply_preset)
        self.base_url_edit.textChanged.connect(self._sync_web_ai_bar)
        self._sync_web_ai_bar()
        self._sync_action_buttons()
        self._update_empty_overlays()

    def _update_empty_overlays(self):
        for tbl, lbl in (
            (getattr(self, 'steps_table', None), getattr(self, '_steps_empty', None)),
            (getattr(self, 'outputs_table', None), getattr(self, '_outputs_empty', None)),
        ):
            if tbl is not None and lbl is not None:
                vp = tbl.viewport()
                lbl.setGeometry(10, 0, max(20, vp.width() - 20), vp.height())
                lbl.setVisible(tbl.rowCount() == 0)
                lbl.raise_()

    def refresh_theme_icons(self):
        th = self.main.theme
        if hasattr(self, '_drop_icon_lbl'):
            self._drop_icon_lbl.setPixmap(icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
        if hasattr(self, 'test_btn'):
            self.test_btn.setIcon(icons.get_icon('refresh', 14, th.INK))
        if hasattr(self, 'replan_btn'):
            self.replan_btn.setIcon(icons.get_icon('refresh', 14, th.INK))
        if hasattr(self, 'run_btn'):
            self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        if hasattr(self, 'open_out_btn'):
            self.open_out_btn.setIcon(icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
        if hasattr(self, 'undo_btn'):
            self.undo_btn.setIcon(icons.get_icon('undo', 14, th.INK))
        if hasattr(self, 'preview_drawer'):
            self.preview_drawer.refresh_theme_icons(th)

    def eventFilter(self, obj, event):
        if obj is getattr(self, 'prompt_edit', None) and event.type() == QEvent.KeyPress:
            if (event.key() in (Qt.Key_Return, Qt.Key_Enter)
                    and (event.modifiers() & Qt.ControlModifier)):
                self.do_run()
                return True
        if event.type() == QEvent.Resize:
            try:
                vps = [
                    t.viewport()
                    for t in (getattr(self, 'steps_table', None),
                              getattr(self, 'outputs_table', None))
                    if t is not None
                ]
                if obj in vps:
                    self._update_empty_overlays()
            except RuntimeError:
                pass
        return super().eventFilter(obj, event)

    def _apply_example(self, text: str):
        self.prompt_edit.setPlainText(text)
        self.prompt_edit.setFocus()

    def _on_prompt_changed(self):
        if self._plan is not None:
            self._plan = None
            self._sync_action_buttons()

    def _sync_action_buttons(self):
        if getattr(self.main, '_task_running', False) and self.worker and self.worker.isRunning():
            return
        preview_mode = self.preview_first_cb.isChecked()
        if not preview_mode:
            self._plan = None
            self.run_btn.setText('按需求直接执行')
            self.replan_btn.setVisible(False)
        elif self._plan is not None:
            self.run_btn.setText('确认执行方案')
            self.replan_btn.setVisible(True)
        else:
            self.run_btn.setText('生成执行方案')
            self.replan_btn.setVisible(False)
        self.run_btn.setEnabled(True)
        repolish(self.run_btn)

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
            self._sync_web_ai_bar()
            self._save_config()

    def _sync_web_ai_bar(self):
        url = self.base_url_edit.text().strip()
        is_web = web_ai_bridge.is_web_bridge_url(url)
        self.web_ai_bar.setVisible(is_web)
        self.api_key_edit.setEnabled(not is_web)
        if is_web:
            ch = web_ai_bridge.resolve_web_channel(url)
            self.api_key_edit.setPlaceholderText('网页反代模式免 API Key')
            if ch:
                saved = web_ai_bridge.has_saved_profile(ch['key'])
                state = '已保存独立登录会话' if saved else '首次使用请先点右侧登录'
                self.web_ai_hint_lbl.setText(f'网页反代：{ch["name"]} · {state}（{ch["hint"]}）')
            else:
                self.web_ai_hint_lbl.setText('网页反代地址格式：web_bridge://deepseek-web 或 web_bridge://https://...')
        else:
            self.api_key_edit.setPlaceholderText('API Key（本地 Ollama 可留空）')

    def _open_web_ai_login(self):
        url = self.base_url_edit.text().strip()
        ok, msg = web_ai_bridge.open_web_ai_window(url)
        self.conn_status.setText(msg)
        self.main.show_status(msg)
        self._sync_web_ai_bar()
        if not ok:
            QMessageBox.warning(self, '打开网页 AI', msg)

    def _clear_web_ai_session(self):
        ch = web_ai_bridge.resolve_web_channel(self.base_url_edit.text().strip())
        if not ch:
            return
        ok, msg = web_ai_bridge.clear_web_ai_profile(ch['key'])
        self.conn_status.setText(msg)
        self.main.show_status(msg)
        self._sync_web_ai_bar()
        if not ok:
            QMessageBox.warning(self, '清除登录缓存', msg)

    def _handle_web_bridge_request(self, payload: dict):
        ch = payload.get('channel') or {}
        prompt_text = payload.get('prompt') or ''
        ev = payload['event']
        dlg = WebAiBridgeDialog(ch, prompt_text, parent=self)
        self._active_web_dlg = dlg
        try:
            if dlg.exec() == WebAiBridgeDialog.Accepted:
                payload['reply'] = dlg.reply_text
            else:
                payload['cancelled'] = True
        finally:
            self._active_web_dlg = None
            ev.set()

    def _make_client_fn(self, cfg: dict, cancel_fn):
        base_url = (cfg.get('base_url') or '').strip()
        if not web_ai_bridge.is_web_bridge_url(base_url):
            return None
        ch = web_ai_bridge.resolve_web_channel(base_url)
        if not ch:
            raise ValueError('无效的网页反代通道地址：' + base_url)

        def _bridge_client(_config, messages, **_kwargs):
            prompt_text = web_ai_bridge.format_messages_for_web_prompt(messages)
            ev = threading.Event()
            payload = {'channel': ch, 'prompt': prompt_text, 'event': ev, 'reply': '', 'cancelled': False}
            self._web_bridge_request.emit(payload)
            while not ev.wait(0.1):
                if cancel_fn and cancel_fn():
                    raise RuntimeError('任务已取消')
            if payload.get('cancelled'):
                raise RuntimeError('已取消网页 AI 反代桥接')
            return str(payload.get('reply') or '').strip()

        return _bridge_client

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
        self.count_label.setText(f'已选 {n} 个文件' if n else '未选文件 · 可直接按需求生成')
        if self._plan is not None:
            self._plan = None
            self._sync_action_buttons()

    def _set_busy(self, on: bool):
        self.test_btn.setEnabled(not on)
        if hasattr(self, 'fetch_models_btn'):
            self.fetch_models_btn.setEnabled(not on)
        self.replan_btn.setEnabled(not on)
        self.cancel_btn.setEnabled(on)
        self.run_btn.setEnabled(not on)
        if hasattr(self, 'followup_btn'):
            self.followup_btn.setEnabled(not on)
        if hasattr(self, 'followup_edit'):
            self.followup_edit.setEnabled(not on)
        if hasattr(self, 'reset_session_btn'):
            self.reset_session_btn.setEnabled(not on)
        self.main.set_running(on, 'AI 智能工作台')
        if not on:
            self._sync_action_buttons()

    def do_test_conn(self):
        cfg = self._current_config()
        self._save_config()
        self.conn_status.setText('正在测试连接…')

        def _work(_cancel, _prog, _step, _stream=None):
            return ('test', ai_ops.test_connection(cfg))

        self._launch(_work)

    def do_fetch_models(self):
        cfg = self._current_config()
        self._save_config()
        self.conn_status.setText('正在拉取可用模型列表…')

        def _work(_cancel, _prog, _step, _stream=None):
            return ('models', ai_ops.fetch_models(cfg))

        self._launch(_work)

    def _save_prompt_template(self):
        prompt = self.prompt_edit.toPlainText().strip()
        if not prompt:
            QMessageBox.information(self, self.main.APP_NAME, '请先在需求输入框填写内容后再收藏')
            return
        default_name = prompt.splitlines()[0][:18]
        name, ok = QInputDialog.getText(self, '收藏常用需求', '给这条常用需求起个名字：', text=default_name)
        if ok and name.strip():
            ParamStore().save_ai_template(name.strip(), prompt)
            self.main.show_status(f'已收藏需求模板「{name.strip()}」')

    def _pick_prompt_template(self):
        store = ParamStore()
        tpls = store.load_ai_templates()
        if not tpls:
            QMessageBox.information(self, '我的模板', '还没有收藏过自定义需求模板，输入需求后点击「收藏当前需求」即可保存。')
            return
        dlg = QDialog(self)
        dlg.setWindowTitle('我的需求模板')
        dlg.resize(600, 400)
        lay = QVBoxLayout(dlg)
        lay.setContentsMargins(16, 14, 16, 14)
        lay.setSpacing(10)

        split = QSplitter(Qt.Horizontal)
        lst = QListWidget()
        preview = QPlainTextEdit()
        preview.setReadOnly(True)
        preview.setPlaceholderText('选择左侧模板以预览内容…')
        split.addWidget(lst)
        split.addWidget(preview)
        split.setSizes([210, 360])
        lay.addWidget(split, 1)

        def _prompt_of(name: str) -> str:
            item = tpls.get(name)
            return item.get('prompt', '') if isinstance(item, dict) else str(item or '')

        def _reload(select_name: str = ''):
            lst.clear()
            for n in tpls.keys():
                lst.addItem(n)
            if lst.count() == 0:
                preview.clear()
                return
            target = 0
            if select_name:
                matches = lst.findItems(select_name, Qt.MatchExactly)
                if matches:
                    target = lst.row(matches[0])
            lst.setCurrentRow(target)

        def _sync_preview():
            it = lst.currentItem()
            preview.setPlainText(_prompt_of(it.text()) if it is not None else '')

        lst.currentItemChanged.connect(lambda *_: _sync_preview())
        _reload()

        brow = QHBoxLayout()
        del_btn = QPushButton('删除选中')
        close_btn = QPushButton('关闭')
        use_btn = QPushButton('填入需求')
        use_btn.setProperty('accent', True)
        use_btn.setCursor(Qt.PointingHandCursor)

        def _do_delete():
            it = lst.currentItem()
            if it is None:
                return
            name = it.text()
            ret = QMessageBox.question(
                dlg, '我的模板', f'确定删除需求模板「{name}」吗？',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if ret != QMessageBox.Yes:
                return
            store.delete_ai_template(name)
            tpls.pop(name, None)
            self.main.show_status(f'已删除需求模板「{name}」')
            if not tpls:
                dlg.reject()
                return
            _reload()

        def _do_use():
            it = lst.currentItem()
            if it is None:
                return
            text = _prompt_of(it.text())
            if text:
                self._apply_example(text)
            dlg.accept()

        del_btn.clicked.connect(_do_delete)
        close_btn.clicked.connect(dlg.reject)
        use_btn.clicked.connect(_do_use)
        lst.itemDoubleClicked.connect(lambda *_: _do_use())
        brow.addWidget(del_btn)
        brow.addStretch(1)
        brow.addWidget(close_btn)
        brow.addWidget(use_btn)
        lay.addLayout(brow)
        dlg.exec()

    def _export_run_report(self):
        out_dir = self._last_out_dir or self._resolve_out_dir(self.current_files())
        try:
            report_path = ai_ops.export_ai_run_report(
                out_dir, self._last_req, self._step_rows, self._last_outputs,
            )
            self.main.show_status(f'已导出执行报告：{report_path}')
            QMessageBox.information(self, '导出执行报告', f'已保存到：\n{report_path}')
        except Exception as exc:
            QMessageBox.warning(self, '导出执行报告', f'导出失败：{exc}')

    def _resolve_out_dir(self, files: list) -> str:
        d = self.out_dir_edit.text().strip()
        if d:
            return d
        if files:
            base = os.path.dirname(os.path.abspath(files[0]))
        else:
            base = os.path.join(os.path.expanduser('~'), 'Desktop')
            if not os.path.isdir(base):
                base = os.getcwd()
        return os.path.join(base, '_AI结果')

    def do_replan(self):
        self._plan = None
        self._sync_action_buttons()
        self.do_run()

    def do_run(self):
        req = self.prompt_edit.toPlainText().strip()
        if not req:
            QMessageBox.information(self, self.main.APP_NAME, '请先直接输入你希望完成的任务需求')
            self.prompt_edit.setFocus()
            return
        cfg = self._current_config()
        self._save_config()
        files = self.current_files()
        out_dir = self._resolve_out_dir(files)
        allow_inplace = self.allow_inplace_cb.isChecked()
        allow_sandbox = self.allow_sandbox_cb.isChecked()
        use_ocr = self.use_ocr_cb.isChecked()
        self._last_req = req

        if self.preview_first_cb.isChecked() and self._plan is None:
            self.result_summary.setText('正在分析输入文件并规划执行方案…')
            self.outputs_table.setRowCount(0)
            self._launch(lambda c, p, _s, st: (
                'plan',
                ai_agent.plan_ai_task(
                    req, files, cfg, out_dir,
                    allow_inplace=allow_inplace,
                    allow_sandbox=allow_sandbox,
                    use_ocr=use_ocr,
                    client_fn=self._make_client_fn(cfg, c),
                    cancel=c, progress=p, on_stream=st,
                ),
                out_dir,
            ))
            return

        if self._plan is not None:
            plan = dict(self._plan)
            self._init_steps_table(plan.get('steps') or [])
            self.result_summary.setText('正在按已确认方案执行并生成最终文件…')
            self.outputs_table.setRowCount(0)
            self._launch(lambda c, p, s, _st: (
                'exec',
                ai_agent.execute_ai_plan(
                    plan, files, cfg, out_dir,
                    allow_inplace=allow_inplace,
                    allow_sandbox=allow_sandbox,
                    use_ocr=use_ocr,
                    client_fn=self._make_client_fn(cfg, c),
                    cancel=c, progress=p, on_step=s,
                ),
                out_dir,
            ))
            return

        self.steps_table.setRowCount(0)
        self.outputs_table.setRowCount(0)
        self._step_rows = []
        self.result_summary.setText('正在理解需求并直接处理输出最终文件…')
        self._launch(lambda c, p, s, st: (
            'exec',
            ai_agent.run_ai_requirement(
                req, files, cfg, out_dir,
                allow_inplace=allow_inplace,
                allow_sandbox=allow_sandbox,
                use_ocr=use_ocr,
                client_fn=self._make_client_fn(cfg, c),
                cancel=c, progress=p, on_step=s, on_stream=st,
            ),
            out_dir,
        ))

    def do_followup(self):
        followup = self.followup_edit.text().strip() if hasattr(self, 'followup_edit') else ''
        if not followup:
            QMessageBox.information(self, self.main.APP_NAME, '请输入要基于当前结果继续微调的要求')
            if hasattr(self, 'followup_edit'):
                self.followup_edit.setFocus()
            return
        cfg = self._current_config()
        self._save_config()
        files = self.current_files()
        out_dir = self._last_out_dir or self._resolve_out_dir(files)
        allow_inplace = self.allow_inplace_cb.isChecked()
        allow_sandbox = self.allow_sandbox_cb.isChecked()
        use_ocr = self.use_ocr_cb.isChecked()
        hist = list(self._session_history)
        prev_outs = list(self._last_outputs)
        self._last_req = followup
        self.followup_edit.clear()
        self.steps_table.setRowCount(0)
        self.outputs_table.setRowCount(0)
        self._step_rows = []
        self.result_summary.setText('正在结合上一轮产出执行多轮微调…')
        self._launch(lambda c, p, s, st: (
            'exec',
            ai_agent.run_ai_requirement(
                followup, files, cfg, out_dir,
                allow_inplace=allow_inplace,
                allow_sandbox=allow_sandbox,
                use_ocr=use_ocr,
                client_fn=self._make_client_fn(cfg, c),
                cancel=c, progress=p, on_step=s, on_stream=st,
                history=hist, previous_outputs=prev_outs,
            ),
            out_dir,
        ))

    def _reset_session(self):
        self._session_history.clear()
        self._last_outputs.clear()
        self._last_req = ''
        if hasattr(self, 'followup_edit'):
            self.followup_edit.clear()
        if hasattr(self, 'followup_box'):
            self.followup_box.hide()
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast('已开启新的 AI 对话上下文', tone='info')

    def _on_stream_update(self, snippet: str):
        clean = re.sub(r'\s+', ' ', str(snippet or '')).strip()
        if clean:
            self.result_summary.setText(f'AI 实时规划中：{clean[-72:]}')

    def _launch(self, task_fn):
        if getattr(self.main, '_task_running', False):
            QMessageBox.information(self, self.main.APP_NAME, '请等待当前任务完成后再试。')
            return
        self.worker = AiWorker(task_fn)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.step_update.connect(self._on_step_update)
        self.worker.stream_update.connect(self._on_stream_update)
        self.worker.ready.connect(self._on_ready)
        self.worker.error.connect(self._on_error)
        self._set_busy(True)
        self.worker.start()

    def do_cancel(self):
        if self._active_web_dlg is not None:
            try:
                self._active_web_dlg.reject()
            except RuntimeError:
                pass
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.result_summary.setText('正在取消…')

    def _init_steps_table(self, steps: list):
        self._step_rows = [
            {
                'title': str(s.get('title') or s.get('action') or f'步骤 {i + 1}'),
                'action': str(s.get('action') or ''),
                'status': '待执行',
                'detail': '',
            }
            for i, s in enumerate(steps)
        ]
        self._render_steps_table()

    def _render_steps_table(self):
        self.steps_table.setRowCount(len(self._step_rows))
        for i, row in enumerate(self._step_rows):
            vals = (row['title'], row['action'], row['status'], row['detail'])
            for j, val in enumerate(vals):
                it = QTableWidgetItem(str(val))
                it.setToolTip(str(val))
                self.steps_table.setItem(i, j, it)

    def _on_step_update(self, idx: int, action: str, title: str, status: str, detail: str):
        while len(self._step_rows) <= idx:
            self._step_rows.append({'title': '', 'action': '', 'status': '', 'detail': ''})
        self._step_rows[idx] = {
            'title': title,
            'action': action,
            'status': status,
            'detail': detail,
        }
        self._render_steps_table()

    def _fill_outputs_table(self, outputs: list):
        self.outputs_table.setRowCount(len(outputs))
        for i, path in enumerate(outputs):
            vals = (os.path.basename(path), _format_size_label(path), path)
            for j, val in enumerate(vals):
                it = QTableWidgetItem(str(val))
                it.setToolTip(str(val))
                if j == 0:
                    it.setData(Qt.UserRole, path)
                self.outputs_table.setItem(i, j, it)
        self._update_empty_overlays()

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

        if kind == 'models':
            ok, models, msg = payload[1]
            self.conn_status.setText(msg if ok else '拉取失败：' + msg)
            self.main.show_status(self.conn_status.text())
            if not ok:
                QMessageBox.warning(self, '拉取模型列表', msg)
                return
            if len(models) == 1:
                self.model_edit.setText(models[0])
                self._save_config()
                return
            cur = self.model_edit.text().strip()
            cur_idx = models.index(cur) if cur in models else 0
            picked, accepted = QInputDialog.getItem(
                self, '选择可用模型', f'共获取到 {len(models)} 个模型，请选择：', models, cur_idx, False,
            )
            if accepted and picked:
                self.model_edit.setText(picked)
                self._save_config()
            return

        if kind == 'plan':
            plan = payload[1]
            self._last_out_dir = payload[2]
            self._plan = plan
            self._init_steps_table(plan.get('steps') or [])
            self.result_summary.setText(
                f'已规划 {len(plan.get("steps") or [])} 个步骤：{plan.get("summary") or ""}（核对后点击「确认执行方案」）'
            )
            self._sync_action_buttons()
            self.main.show_status('AI 方案已生成，等待确认执行')
            return

        if kind == 'exec':
            res = payload[1]
            self._last_out_dir = payload[2]
            self._plan = None
            steps = res.get('steps') or []
            if steps:
                self._step_rows = [
                    {
                        'title': s.get('title', ''),
                        'action': s.get('action', ''),
                        'status': s.get('status', ''),
                        'detail': s.get('detail', ''),
                    }
                    for s in steps
                ]
                self._render_steps_table()
            self._update_empty_overlays()
            outputs = [p for p in (res.get('outputs') or []) if os.path.exists(p)]
            self._fill_outputs_table(outputs)
            actions = res.get('undo_actions') or []
            self.undo_actions = actions
            self.undo_btn.setEnabled(bool(actions))
            has_out = bool(outputs or os.path.isdir(self._last_out_dir))
            self.open_out_btn.setVisible(has_out)
            if hasattr(self, 'export_report_btn'):
                self.export_report_btn.setVisible(bool(steps or outputs))
            if res.get('ok'):
                self._session_history.append({
                    'requirement': self._last_req or self.prompt_edit.toPlainText().strip(),
                    'summary': res.get('summary') or '已输出最终文件',
                })
                if outputs:
                    self._last_outputs = list(outputs)
                if hasattr(self, 'followup_box'):
                    self.followup_box.show()
                if hasattr(self, 'preview_drawer') and self.preview_drawer.isVisible() and outputs:
                    self.preview_drawer.preview_file(outputs[0])
                self.result_summary.setText(
                    f'完成：{res.get("summary") or "已输出最终文件"} · 共产出 {len(outputs)} 个文件（双击可打开）'
                )
            else:
                self.result_summary.setText(res.get('error') or '部分步骤执行失败')
                QMessageBox.warning(self, self.main.APP_NAME, res.get('error') or '执行失败')
            self.main.show_status(self.result_summary.text())
            self._sync_action_buttons()

    def _toggle_preview_drawer(self, on: bool):
        if not hasattr(self, 'preview_drawer'):
            return
        self.preview_drawer.setVisible(bool(on))
        if on:
            if hasattr(self, '_right_split'):
                self._right_split.setSizes([145, 375])
            if hasattr(self, '_out_splitter'):
                self._out_splitter.setSizes([125, 200])
            self._on_output_selected()
        elif hasattr(self, '_right_split'):
            self._right_split.setSizes([220, 280])

    def _on_preview_drawer_closed(self):
        if hasattr(self, 'preview_drawer_btn'):
            self.preview_drawer_btn.blockSignals(True)
            self.preview_drawer_btn.setChecked(False)
            self.preview_drawer_btn.blockSignals(False)

    def _on_output_selected(self):
        if not hasattr(self, 'preview_drawer') or not self.preview_drawer.isVisible():
            return
        row = self.outputs_table.currentRow()
        if row < 0 and self.outputs_table.rowCount() > 0:
            row = 0
        target = ''
        if row >= 0:
            it = self.outputs_table.item(row, 0)
            if it is not None:
                target = str(it.data(Qt.UserRole) or '')
        self.preview_drawer.preview_file(target)

    def _open_selected_output(self, index):
        it = self.outputs_table.item(index.row(), 0)
        if it is not None:
            path = it.data(Qt.UserRole)
            if path and os.path.exists(path):
                self.main.open_path(path)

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

    def resizeEvent(self, event):
        super().resizeEvent(event)
        sp = getattr(self, '_main_splitter', None)
        if sp is not None:
            orient = Qt.Vertical if self.width() < 920 else Qt.Horizontal
            if sp.orientation() != orient:
                sp.setOrientation(orient)
                total = max(360, sp.height() if orient == Qt.Vertical else sp.width())
                sp.setSizes([int(total * 0.52), int(total * 0.48)])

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
