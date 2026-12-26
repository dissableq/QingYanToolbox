# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 功能页基类。

在 v2 基础上的改进:
- 文件清单面板: 展开可见已解析文件(名称/大小), 右键可打开/移除;
- 结果区汇总条: 成功/失败/跳过实时统计;
- 执行后自动定位失败项, 「只看失败」过滤;
- ETA 与速度显示(配合主窗口底部任务条);
- 参数自动记忆 + 命名方案 + 重置;
- Ctrl+Enter 快捷执行。
"""
from __future__ import annotations

import os

from PySide6.QtCore import QEvent, QObject, Qt, QTimer
from PySide6.QtGui import QColor, QGuiApplication
from PySide6.QtWidgets import (QAbstractSpinBox, QApplication, QCheckBox,
                               QColorDialog, QComboBox, QDialog, QDoubleSpinBox,
                               QFileDialog, QFormLayout, QFrame,
                               QHBoxLayout, QHeaderView, QInputDialog, QLabel,
                               QLineEdit, QListWidget, QListWidgetItem, QMenu,
                               QMessageBox, QPlainTextEdit, QPushButton,
                               QScrollArea, QSpinBox, QSplitter,
                               QTableWidget, QTableWidgetItem, QVBoxLayout,
                               QWidget)

from engine.core import BatchWorker, FileResult, TaskSpec
from engine.store import ParamStore
from app import icons, motion, search_utils
from app.design import PageHeader, repolish
from app.layouts import WrapRow
from app.preview_drawer import FilePreviewDrawer
from app.ui_utils import open_local_path


class _WheelPassComboBox(QComboBox):
    """未展开下拉列表时忽略滚轮事件，避免选中选项后页面滚轮被劫持。"""

    def wheelEvent(self, event):
        view = self.view()
        if view is not None and view.isVisible():
            super().wheelEvent(event)
            return
        event.ignore()


class _WheelToScrollFilter(QObject):
    """将表单数值框/微调框上的滚轮事件转发给外层可滚动区域。"""

    def eventFilter(self, obj, event):
        if event is not None and event.type() == QEvent.Wheel:
            p = obj.parentWidget() if hasattr(obj, 'parentWidget') else None
            while p is not None:
                if isinstance(p, QScrollArea):
                    bar = p.verticalScrollBar()
                    if bar is not None and bar.maximum() > bar.minimum():
                        QApplication.sendEvent(bar, event)
                        event.accept()
                        return True
                p = p.parentWidget()
            event.ignore()
            return True
        return False


def install_scroll_wheel_guard(widget) -> None:
    """防止表单内的数字微调框或下拉框劫持外层页面的鼠标滚轮。"""
    if widget is None or widget.property('_qy_wheel_guarded'):
        return
    flt = _WheelToScrollFilter(widget)
    widget.setProperty('_qy_wheel_guarded', True)
    widget._qy_wheel_filter = flt
    widget.installEventFilter(flt)


def make_combo(items):
    """创建并填充支持滚轮透传的下拉框。"""
    c = _WheelPassComboBox()
    c.addItems(list(items))
    return c


class FunctionPage(QWidget):
    """功能页基类。子类定义: title/kind/desc/OPS/OP_FIELDS/REQUIRED_FIELDS,
    并实现 build_options(form) / collect_options() / processor()。"""

    title = '功能'
    kind = 'generic'
    group = ''
    desc = ''
    OPS: tuple = ()
    OP_FIELDS: dict = {}
    REQUIRED_FIELDS: dict = {}
    ALWAYS_VISIBLE: tuple = ()
    EXPECTED_EXTS: tuple = ()   # 非空时, 扩展名不符的文件优雅跳过(v3)
    # False = 该页操作不改动源文件(转换/打印/只读查询), 执行前说明条
    # 不再谎称"将直接修改原文件"
    MODIFIES_SOURCE: bool = True

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self.worker = None
        self._last_task_id = ''
        self._widgets: dict = {}
        self._field_rows: dict = {}
        self._field_defaults: dict = {}
        self._in_restore_state: bool = False
        self._restoring_auto: bool = False
        self._invalid_date_msg: str = ''
        self._noparam_hint = None
        self._extra: dict = {}      # 页面级缓存(规则表/计划等)
        self._summary_counts = {'ok': 0, 'fail': 0, 'skipped': 0}
        self.setObjectName("page_" + self.kind)
        self._build_ui()

    # ================================================================ UI 骨架
    def _build_ui(self):
        th = self.main.theme
        # 拖放: Qt 只在 acceptDrops 为真时才投递 drag/drop 事件。少了这一行,
        # 下面重写的 dragEnterEvent/dropEvent 永远不会被调用, 用户按提示
        # 拖文件进来毫无反应。
        self.setAcceptDrops(True)
        root = QVBoxLayout(self)
        root.setContentsMargins(26, 22, 26, 18)
        root.setSpacing(14)

        # ------------------------------------------------ 左栏: 输入与参数
        left_container = QWidget(self)
        left = QVBoxLayout(left_container)
        left.setContentsMargins(0, 0, 0, 0)
        left.setSpacing(10)

        self._page_header = PageHeader(
            self.title, icons.NAV_ICONS.get(self.title, 'star'), self.desc, th
        )
        root.addWidget(self._page_header)

        # 文件选择区：宽敞触觉拖放区（无厚重线框与数字标号）
        file_box = QFrame()
        file_box.setProperty('dropZone', True)
        file_box.setObjectName(self.kind + '_dropZone')
        self.file_box = file_box
        fv = QVBoxLayout(file_box)
        fv.setContentsMargins(16, 14, 16, 12)
        fv.setSpacing(10)

        drop_hdr = QHBoxLayout()
        drop_hdr.setSpacing(8)
        dz_ico = QLabel()
        dz_ico.setPixmap(icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
        self._drop_icon_lbl = dz_ico
        dz_title = QLabel('将文件或文件夹拖放到此处')
        dz_title.setProperty('role', 'section')
        self.count_label = QLabel('已选 0 个文件')
        self.count_label.setProperty('role', 'muted')
        self.expand_btn = QPushButton('展开文件清单')
        self.expand_btn.setCheckable(True)
        self.expand_btn.setFlat(True)
        self.expand_btn.setCursor(Qt.PointingHandCursor)
        self.expand_btn.toggled.connect(self._toggle_file_list)
        drop_hdr.addWidget(dz_ico)
        drop_hdr.addWidget(dz_title)
        drop_hdr.addWidget(self.count_label)
        drop_hdr.addStretch(1)
        drop_hdr.addWidget(self.expand_btn)
        fv.addLayout(drop_hdr)

        row1 = QHBoxLayout()
        row1.setSpacing(8)
        self.file_edit = QLineEdit()
        self.file_edit.setObjectName(self.kind + '_input')
        self.file_edit.setAccessibleName('输入文件或文件夹')
        self.file_edit.setClearButtonEnabled(True)
        self.file_edit.setPlaceholderText('选择或拖入待处理的文件 / 文件夹路径')
        self.file_edit.textChanged.connect(self._on_files_changed)
        b1 = QPushButton('添加文件')
        b1.setToolTip('从电脑里挑几个文件(支持按住 Ctrl 多选)')
        b1.clicked.connect(self.pick_files)
        b2 = QPushButton('添加文件夹')
        b2.setToolTip('选中整个文件夹(可配合「包含子文件夹」)')
        b2.clicked.connect(self.pick_dir)
        self.clear_files_btn = QPushButton('清空')
        self.clear_files_btn.setObjectName(self.kind + '_clearFiles')
        self.clear_files_btn.setToolTip('清空已选文件或文件夹')
        self.clear_files_btn.clicked.connect(self.clear_files)
        row1.addWidget(self.file_edit, 1)
        row1.addWidget(b1)
        row1.addWidget(b2)
        row1.addWidget(self.clear_files_btn)
        fv.addLayout(row1)

        row2 = QHBoxLayout()
        row2.setSpacing(8)
        self.recursive_cb = QCheckBox('包含子文件夹')
        self.recursive_cb.toggled.connect(self._on_files_changed)
        self.ext_edit = QLineEdit()
        self.ext_edit.setObjectName(self.kind + '_extensions')
        self.ext_edit.setPlaceholderText('扩展名过滤(逗号分隔, 留空=全部)')
        self.ext_edit.textChanged.connect(self._on_files_changed)
        row2.addWidget(self.recursive_cb)
        row2.addWidget(QLabel('扩展名:'))
        row2.addWidget(self.ext_edit, 1)
        fv.addLayout(row2)

        row3 = QHBoxLayout()
        self.filter_min_kb = QSpinBox()
        install_scroll_wheel_guard(self.filter_min_kb)
        self.filter_min_kb.setRange(0, 1048576)
        self.filter_min_kb.setValue(0)
        self.filter_min_kb.setToolTip('只处理大于该值的文件, 0=不限')
        self.filter_date_from = QLineEdit()
        self.filter_date_from.setPlaceholderText('如 2026-01-01')
        self.filter_date_to = QLineEdit()
        self.filter_date_to.setPlaceholderText('如 2026-12-31')
        self.filter_min_kb.valueChanged.connect(self._on_files_changed)
        self.filter_date_from.textChanged.connect(self._on_files_changed)
        self.filter_date_to.textChanged.connect(self._on_files_changed)
        row3.addWidget(QLabel('最小KB:'))
        row3.addWidget(self.filter_min_kb)
        row3.addWidget(QLabel('日期从:'))
        row3.addWidget(self.filter_date_from)
        row3.addWidget(QLabel('到:'))
        row3.addWidget(self.filter_date_to)
        filters = QWidget()
        filters.setLayout(row3)
        filters.hide()
        filter_toggle = QPushButton('更多筛选')
        filter_toggle.setCheckable(True)
        filter_toggle.toggled.connect(filters.setVisible)
        row2.addWidget(filter_toggle)
        fv.addWidget(filters)

        self.file_list = QListWidget()
        self.file_list.setVisible(False)
        self.file_list.setMaximumHeight(220)
        self.file_list.setContextMenuPolicy(Qt.CustomContextMenu)
        self.file_list.customContextMenuRequested.connect(self._file_menu)
        self.file_list.itemSelectionChanged.connect(self._on_input_file_selected)
        fv.addWidget(self.file_list)
        left.addWidget(file_box)

        # 参数白纸卡片
        form_box = QFrame(left_container)
        form_box.setProperty('surfaceCard', True)
        self._form_box = form_box
        left.addWidget(form_box)
        form_wrap = QVBoxLayout(form_box)
        form_wrap.setContentsMargins(16, 14, 16, 14)
        form_wrap.setSpacing(10)
        form_hdr = QLabel('处理方式与参数')
        form_hdr.setProperty('role', 'section')
        form_wrap.addWidget(form_hdr)
        fsep = QFrame()
        fsep.setObjectName('hairlineSep')
        form_wrap.addWidget(fsep)
        self.form = QFormLayout()
        self.form.setLabelAlignment(Qt.AlignLeft)
        self.form.setSpacing(10)
        self.form.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
        self.form.setRowWrapPolicy(QFormLayout.WrapLongRows)
        form_wrap.addLayout(self.form)
        self.build_options(self.form)
        self._setup_op_fields()

        # v3: 执行前说明条 — 用大白话告诉用户接下来会发生什么
        self.run_hint = QLabel('')
        self.run_hint.setWordWrap(True)
        self.run_hint.setProperty('role', 'runHint')
        self.run_hint.setProperty('tone', 'muted')
        self.run_hint.setVisible(False)
        left.addWidget(self.run_hint)
        left.addStretch(1)

        # 动作条
        btn_row = WrapRow()
        self.preview_btn = QPushButton('预览处理结果')
        self.preview_btn.setObjectName(self.kind + '_preview')
        self.preview_btn.setIcon(icons.get_icon('search', 15, th.MUTED))
        self.preview_btn.clicked.connect(self.do_preview)
        self.run_btn = QPushButton('开始处理')
        self.run_btn.setObjectName(self.kind + '_run')
        self.run_btn.setProperty('accent', True)
        self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        self.run_btn.clicked.connect(self.do_run)
        self.cancel_btn = QPushButton('取消任务')
        self.cancel_btn.setObjectName(self.kind + '_cancel')
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.do_cancel)
        preset_btn = QPushButton('方案')
        preset_btn.setToolTip('保存当前参数为命名方案 / 载入 / 管理 / 导出导入')
        preset_menu = QMenu(self)
        preset_menu.addAction('保存当前参数为方案…', self._save_preset_dialog)
        preset_menu.addAction('载入方案…', self._load_preset_dialog)
        preset_menu.addAction('管理方案…', self._manage_presets)
        preset_menu.addSeparator()
        preset_menu.addAction('导出全部方案…', self._export_presets)
        preset_menu.addAction('导入方案…', self._import_presets)
        preset_menu.addSeparator()
        preset_menu.addAction('重置当前参数', self._reset_params)
        preset_btn.setMenu(preset_menu)
        btn_row.addWidget(self.preview_btn)
        btn_row.addWidget(self.run_btn)
        btn_row.addWidget(self.cancel_btn)
        btn_row.addWidget(preset_btn)
        btn_row.addStretch(1)
        self.open_out_cb = QCheckBox('完成后打开输出目录')
        self.open_out_cb.setToolTip('任务结束后自动在资源管理器中打开输出目录')
        extra_row = QHBoxLayout()
        extra_row.addWidget(self.open_out_cb)
        extra_row.addStretch(1)
        self.fail_only_cb = QCheckBox('只看失败', self)
        self.fail_only_cb.setToolTip('勾选后结果表只显示失败项, 便于快速定位')
        self.fail_only_cb.toggled.connect(self._filter_fail_only)
        self.fail_only_cb.hide()
        # Execution controls remain outside the scrolling options.

        scroll = QScrollArea()
        scroll.setObjectName(self.kind + '_optionsScroll')
        scroll.setWidget(left_container)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        # 左栏允许横向滚动: 拖窄分割条时内容可滚动而不是被裁掉
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        scroll.setMinimumWidth(330)
        scroll.setMinimumHeight(160)
        scroll.viewport().setAutoFillBackground(False)

        # ------------------------------------------------ 右栏: 全高结果卡片台
        right = QFrame()
        right.setProperty('surfaceCard', True)
        right.setMinimumWidth(270)
        right.setMinimumHeight(150)
        rv = QVBoxLayout(right)
        rv.setContentsMargins(16, 14, 16, 14)
        rv.setSpacing(10)
        rcap = QHBoxLayout()
        rtitle = QLabel('执行结果')
        rtitle.setProperty('role', 'section')
        self.summary_label = QLabel('')
        self.summary_label.setProperty('role', 'muted')
        rcap.addWidget(rtitle)
        rcap.addStretch(1)
        rcap.addWidget(self.summary_label)
        rv.addLayout(rcap)

        filter_row = QHBoxLayout()
        filter_row.setSpacing(6)
        self._result_filter = 'all'
        self._result_filters = {}
        for key, label in (('all', '全部'), ('ok', '成功'),
                           ('fail', '失败'), ('skipped', '跳过')):
            btn = QPushButton(label)
            btn.setProperty('chip', True)
            btn.setObjectName(f'{self.kind}_filter_{key}')
            btn.setCheckable(True)
            btn.setChecked(key == 'all')
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda _=False, k=key: self._set_result_filter(k))
            filter_row.addWidget(btn)
            self._result_filters[key] = btn
        filter_row.addStretch(1)
        self.preview_drawer_btn = QPushButton('预览输出')
        self.preview_drawer_btn.setProperty('chip', True)
        self.preview_drawer_btn.setObjectName(f'{self.kind}_previewDrawerToggle')
        self.preview_drawer_btn.setCheckable(True)
        self.preview_drawer_btn.setCursor(Qt.PointingHandCursor)
        self.preview_drawer_btn.setToolTip('在下方展开或收起所选结果文件的内嵌预览')
        self.preview_drawer_btn.toggled.connect(self._toggle_preview_drawer)
        filter_row.addWidget(self.preview_drawer_btn)
        rv.addLayout(filter_row)

        # v3: 完成后快捷条 — 打开输出目录 / 撤销本次操作
        self.result_banner = QFrame()
        self.result_banner.setProperty('role', 'resultBanner')
        self.result_banner.setProperty('tone', 'ok')
        bl = QHBoxLayout(self.result_banner)
        bl.setContentsMargins(12, 8, 12, 8)
        bl.setSpacing(8)
        self.banner_icon_lbl = QLabel()
        self.banner_icon_lbl.setFixedSize(18, 18)
        bl.addWidget(self.banner_icon_lbl)
        self.banner_label = QLabel('')
        self.banner_label.setWordWrap(True)
        self.banner_label.setProperty('role', 'section')
        bl.addWidget(self.banner_label, 1)
        self.banner_open_btn = QPushButton('打开输出目录')
        self.banner_open_btn.setIcon(icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
        self.banner_open_btn.setCursor(Qt.PointingHandCursor)
        self.banner_open_btn.clicked.connect(self._banner_open)
        bl.addWidget(self.banner_open_btn)
        self.banner_undo_btn = QPushButton('撤销本次操作')
        self.banner_undo_btn.setIcon(icons.get_icon('undo', 14, th.INK))
        self.banner_undo_btn.setCursor(Qt.PointingHandCursor)
        self.banner_undo_btn.setToolTip(
            '把本次任务改动过的文件恢复到执行前的状态')
        self.banner_undo_btn.clicked.connect(self._banner_undo)
        bl.addWidget(self.banner_undo_btn)
        banner_close = QPushButton('')
        banner_close.setIcon(icons.get_icon('close', 14, th.MUTED))
        banner_close.setAccessibleName('关闭结果提示')
        banner_close.setObjectName(self.kind + '_dismissResult')
        banner_close.setProperty('compact', True)
        banner_close.setStyleSheet('padding:0;border:none;background:transparent;')
        banner_close.setFlat(True)
        banner_close.setFixedSize(26, 26)
        banner_close.clicked.connect(lambda: self.result_banner.hide())
        self._banner_close_btn = banner_close
        bl.addWidget(banner_close)
        self.result_banner.hide()
        self._banner_outputs: list = []
        self._banner_undo_actions: list = []
        rv.addWidget(self.result_banner)

        self.result_table = QTableWidget(0, 3)
        self.result_table.setHorizontalHeaderLabels(('文件', '状态', '说明 / 输出'))
        self.result_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.Stretch)
        self.result_table.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.ResizeToContents)
        self.result_table.horizontalHeader().setSectionResizeMode(
            2, QHeaderView.Stretch)
        self.result_table.verticalHeader().setVisible(False)
        self.result_table.setShowGrid(False)
        self.result_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.result_table.setAlternatingRowColors(True)
        self.result_table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.result_table.customContextMenuRequested.connect(self._result_menu)
        self.result_table.itemSelectionChanged.connect(self._on_result_selected)
        self.result_table.itemClicked.connect(lambda _it=None: self._on_result_selected())

        self.preview_drawer = FilePreviewDrawer(self.main)
        self.preview_drawer.closed.connect(self._on_preview_drawer_closed)
        self.preview_drawer.hide()

        self._result_splitter = QSplitter(Qt.Vertical)
        self._result_splitter.setChildrenCollapsible(False)
        self._result_splitter.setHandleWidth(6)
        self._result_splitter.addWidget(self.result_table)
        self._result_splitter.addWidget(self.preview_drawer)
        self._result_splitter.setStretchFactor(0, 1)
        self._result_splitter.setStretchFactor(1, 0)
        rv.addWidget(self._result_splitter, 1)

        # 空态提示: 必须挂到表格 viewport 上(否则会成为独立顶层窗口,
        # 在屏幕左上角出现黑色悬浮框 — v3.0.0 缺陷, 已修复)
        self.result_empty = QLabel(
            '还没有执行记录\n\n选好文件与参数后点「开始处理」，\n'
            '每个文件的处理结果会逐行显示在这里', self.result_table.viewport())
        self.result_empty.setAlignment(Qt.AlignCenter)
        self.result_empty.setWordWrap(True)
        self.result_empty.setContentsMargins(12, 12, 12, 12)
        self.result_empty.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.result_empty.setProperty('role', 'emptyOverlay')
        self.result_empty.hide()
        self.result_table.viewport().installEventFilter(self)

        # ------------------- 左右分栏: 可拖动调节, 系统自适应并记住偏好
        # (v3 修复: 原来"左参数固定宽 + 右结果占满", 结果区空白偏大
        #  且无法调整; 现在用 QSplitter, 拖动手柄即可分配两侧宽度)
        self._splitter = QSplitter(Qt.Horizontal)
        self._splitter.setHandleWidth(8)
        self._splitter.setChildrenCollapsible(False)
        self._splitter.addWidget(scroll)     # 0: 左侧 输入与参数
        self._splitter.addWidget(right)      # 1: 右侧 执行结果
        self._splitter.setStretchFactor(0, 0)
        self._splitter.setStretchFactor(1, 1)
        self._splitter.setStyleSheet(
            'QSplitter::handle { background: transparent; }'
            f'QSplitter::handle:hover {{ background: {th.ACCENT_SOFT}; }}')
        root.addWidget(self._splitter, 1)
        actions = QFrame()
        actions.setProperty('actionBar', True)
        actions_layout = QVBoxLayout(actions)
        actions_layout.setContentsMargins(16, 12, 16, 12)
        actions_layout.addLayout(btn_row)
        actions_layout.addLayout(extra_row)
        root.addWidget(actions)
        self.action_bar = actions
        # 初始分配: 左侧给足参数区宽度, 其余给结果; 之后随窗口缩放自适应
        self._splitter.setSizes([600, 420])
        # 恢复用户上次拖动的宽度
        try:
            saved = (ParamStore().load_ui().get('splitters') or {}).get(
                self.kind)
            if (isinstance(saved, list) and len(saved) == 2
                    and all(isinstance(x, int) for x in saved)
                    and sum(saved) > 400):
                QTimer.singleShot(0, lambda: self._splitter.setSizes(saved))
        except Exception:
            pass

        self.result_table.setObjectName(self.kind + '_results')
        self.banner_label.setObjectName(self.kind + '_resultSummary')
        self._update_result_empty()
        # 恢复上次参数(自动记忆)
        self._restore_autosave()
        self._update_run_hint()

    # ----------------------------------------------------------- 文件区
    def pick_files(self):
        files, _ = QFileDialog.getOpenFileNames(self, '选择文件')
        if files:
            self._excluded_selection = ('', set())
            self._files_immediate = True
            try:
                self.file_edit.setText('||'.join(files))
            finally:
                self._files_immediate = False
            self._refresh_file_stats()

    def pick_dir(self):
        d = QFileDialog.getExistingDirectory(self, '选择文件夹')
        if d:
            self._excluded_selection = ('', set())
            self._files_immediate = True
            try:
                self.file_edit.setText(d)
            finally:
                self._files_immediate = False
            self._refresh_file_stats()

    def clear_files(self):
        self._excluded_selection = ('', set())
        self._files_immediate = True
        try:
            self.file_edit.clear()
        finally:
            self._files_immediate = False
        self._refresh_file_stats()

    def _toggle_file_list(self, on: bool):
        self.expand_btn.setText('收起文件清单' if on else '展开文件清单')
        self.file_list.setVisible(on)
        if on:
            self._refresh_file_list()

    def _refresh_file_list(self, files=None):
        self.file_list.clear()
        if files is None:
            try:
                files = self.current_files()
            except Exception:
                files = []
        for f in files:
            try:
                size = os.path.getsize(f)
                text = f'{os.path.basename(f)}   ({size / 1024:.0f} KB)'
            except OSError:
                text = os.path.basename(f)
            item = QListWidgetItem(text)
            item.setToolTip(f)
            self.file_list.addItem(item)

    def _file_menu(self, pos):
        item = self.file_list.itemAt(pos)
        if not item:
            return
        path = item.toolTip()
        menu = QMenu(self)
        menu.addAction('打开文件', lambda: self.main.open_path(path))
        menu.addAction('打开所在位置',
                       lambda: self.main.open_path(os.path.dirname(path)))
        menu.addSeparator()
        menu.addAction('复制路径', lambda: QGuiApplication.clipboard().setText(path))
        menu.addSeparator()
        menu.addAction('从本次选择中移除', lambda: self._remove_selected_file(path))
        menu.exec(self.file_list.mapToGlobal(pos))

    def _remove_selected_file(self, path):
        raw = self.file_edit.text()
        previous, excluded = getattr(self, '_excluded_selection', ('', set()))
        excluded = set(excluded) if previous == raw else set()
        excluded.add(os.path.normcase(os.path.abspath(path)))
        self._excluded_selection = (raw, excluded)
        self._refresh_file_stats()

    def _on_files_changed(self):
        previous, _ = getattr(self, '_excluded_selection', ('', set()))
        if previous != self.file_edit.text():
            self._excluded_selection = ('', set())
        # 防抖: 输入框每敲一个字符都会触发, 而 current_files() 要遍历整个
        # 目录(还可能 stat 每个文件)。大目录里逐字符全量扫描会把主线程
        # 卡住。延迟到用户停止输入后再算。
        if getattr(self, '_files_timer', None) is None:
            from PySide6.QtCore import QTimer
            self._files_timer = QTimer(self)
            self._files_timer.setSingleShot(True)
            self._files_timer.setInterval(280)
            self._files_timer.timeout.connect(self._refresh_file_stats)
        self._files_timer.start()
        # 选文件/选文件夹/拖放这类"一次性确定"的变更需要立刻反映到计数上,
        # 否则用户点完按钮要等 0.3 秒才看到数字
        if getattr(self, '_files_immediate', False):
            self._refresh_file_stats()

    def _refresh_file_stats(self):
        if getattr(self, '_files_timer', None) is not None and self._files_timer.isActive():
            self._files_timer.stop()
        files = self.current_files()      # 只算一次, 不再重复遍历目录
        self._cached_files = files
        n = len(files)
        total = 0
        for f in files:
            try:
                total += os.path.getsize(f)
            except OSError:
                pass
        self.count_label.setText(
            f'已选 {n} 个文件' + (f' · 共 {total / 1048576:.1f} MB' if total else '')
            + (f' · {self._invalid_date_msg}' if getattr(self, '_invalid_date_msg', '') else ''))
        # v3: 首次选到文件时自动展开文件清单, 让新手直观看到将处理什么
        if n > 0 and not self.expand_btn.isChecked() \
                and not getattr(self, '_auto_expanded', False):
            self._auto_expanded = True
            self.expand_btn.setChecked(True)
        elif n > 0 and self.expand_btn.isChecked():
            self._refresh_file_list(files)
        elif n == 0:
            self.file_list.clear()
        if hasattr(self, 'run_hint'):
            self._update_run_hint(file_count=n)
        if (hasattr(self, 'preview_drawer') and self.preview_drawer.isVisible()
                and self.result_table.rowCount() == 0):
            self._preview_current_result()

    def current_files(self):
        from engine.core import collect_files
        raw = self.file_edit.text().strip()
        if not raw:
            return []
        paths = [p.strip() for p in raw.split('||') if p.strip()]
        exts = None
        ext_text = self.ext_edit.text().replace('，', ',').strip()
        if ext_text:
            exts = [e.strip().lstrip('*.') for e in ext_text.split(',')
                    if e.strip()]
        files = []
        for p in paths:
            try:
                if os.path.isfile(p):
                    # 手动指定的文件不做扩展名过滤(用户明确选择了它)
                    files.append(p)
                else:
                    files.extend(collect_files(p, self.recursive_cb.isChecked(),
                                               exts))
            except Exception:
                continue
        return self._apply_filters(files)

    def _apply_filters(self, files):
        """应用大小/日期筛选器(对全部操作生效)。"""
        from datetime import datetime, timedelta
        min_kb = 0
        d_from = d_to = None
        invalid_dates = []
        if hasattr(self, 'filter_min_kb'):
            min_kb = self.filter_min_kb.value()
            s1 = self.filter_date_from.text().strip()
            s2 = self.filter_date_to.text().strip()
            if s1:
                try:
                    d_from = datetime.strptime(s1, '%Y-%m-%d').timestamp()
                except ValueError:
                    invalid_dates.append('起始日期')
            if s2:
                try:
                    d_to = (datetime.strptime(s2, '%Y-%m-%d')
                            + timedelta(days=1)).timestamp()
                except ValueError:
                    invalid_dates.append('结束日期')
        self._invalid_date_msg = (
            f'日期格式错误（需 YYYY-MM-DD）：{"/".join(invalid_dates)}'
            if invalid_dates else ''
        )
        out = []
        seen = set()
        selection, excluded = getattr(self, '_excluded_selection', ('', set()))
        if selection != self.file_edit.text():excluded = set()
        for f in files:
            # 同一文件可能因"选了父文件夹又选了它本身"等路径重复出现。
            # 不去重会让重命名多占序号, 移动/删除第二次必然失败。
            key = os.path.normcase(os.path.abspath(f))
            if key in seen or key in excluded:
                continue
            seen.add(key)
            try:
                st = os.stat(f)
                if min_kb and st.st_size < min_kb * 1024:
                    continue
                if d_from and st.st_mtime < d_from:
                    continue
                if d_to and st.st_mtime > d_to:
                    continue
            except OSError:
                continue
            out.append(f)
        return out

    # ----------------------------------------------------------- 参数区
    def _field(self, form, attr, label, widget):
        """注册字段控件: 页面在 build_options 中调用。"""
        widget.setObjectName(self.kind + '_' + attr)
        widget.setAccessibleName(label or attr)
        if isinstance(widget, (QAbstractSpinBox, QSpinBox, QDoubleSpinBox)) or (
                isinstance(widget, QComboBox) and not isinstance(widget, _WheelPassComboBox)):
            install_scroll_wheel_guard(widget)
        self._widgets[attr] = widget
        form.addRow(label, widget)
        return widget

    def _dir_field(self, form, attr, label, placeholder='', btn_text='选择目录',
                   slot=None):
        """注册同行目录选择框(输入框 + 浏览按钮), 避免按钮独占整行。"""
        od = QLineEdit()
        od.setPlaceholderText(placeholder)
        od.setObjectName(self.kind + '_' + attr)
        od.setAccessibleName(label or attr)
        ob = QPushButton(btn_text)
        ob.setCursor(Qt.PointingHandCursor)
        if slot is not None:
            ob.clicked.connect(slot)
        row_w = QWidget()
        hl = QHBoxLayout(row_w)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)
        hl.addWidget(od, 1)
        hl.addWidget(ob)
        self._widgets[attr] = od
        self._field_rows[attr] = row_w
        form.addRow(label, row_w)
        return od

    def _file_field(self, form, attr, label, placeholder='', btn_text='浏览…',
                    filt='', slot=None):
        """注册同行文件选择框(输入框 + 浏览按钮), 避免按钮独占整行。"""
        edit = QLineEdit()
        edit.setPlaceholderText(placeholder)
        edit.setClearButtonEnabled(True)
        edit.setObjectName(self.kind + '_' + attr)
        edit.setAccessibleName(label or attr)
        btn = QPushButton(btn_text)
        btn.setCursor(Qt.PointingHandCursor)
        if slot is not None:
            btn.clicked.connect(slot)
        else:
            def _pick(_checked=False, e=edit, flt=filt, ttl=label or '选择文件'):
                p, _ = QFileDialog.getOpenFileName(self, f'选择{ttl}', '', flt)
                if p:
                    e.setText(p)
            btn.clicked.connect(_pick)
        row_w = QWidget()
        hl = QHBoxLayout(row_w)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)
        hl.addWidget(edit, 1)
        hl.addWidget(btn)
        self._widgets[attr] = edit
        self._field_rows[attr] = row_w
        form.addRow(label, row_w)
        return edit

    def _color_field(self, form, attr, label, default='', placeholder='#RRGGBB'):
        """注册同行颜色输入框(色块取色按钮 + Hex 输入框)。"""
        edit = QLineEdit()
        edit.setPlaceholderText(placeholder)
        if default:
            edit.setText(default)
        edit.setObjectName(self.kind + '_' + attr)
        edit.setAccessibleName(label or attr)
        btn = QPushButton('取色')
        btn.setCursor(Qt.PointingHandCursor)
        btn.setFixedWidth(56)

        def _sync_btn(txt=None):
            val = (edit.text() if txt is None else txt).strip()
            c = QColor(val) if val else QColor()
            if c.isValid():
                lum = 0.299 * c.red() + 0.587 * c.green() + 0.114 * c.blue()
                fg = '#141C1B' if lum > 150 else '#FFFFFF'
                btn.setStyleSheet(
                    f'background:{c.name()};color:{fg};border-radius:8px;padding:4px 6px;')
            else:
                btn.setStyleSheet('')

        def _pick_color():
            initial = QColor(edit.text().strip()) if edit.text().strip() else QColor('#FFFFFF')
            chosen = QColorDialog.getColor(initial if initial.isValid() else QColor('#FFFFFF'), self, f'选择{label or "颜色"}')
            if chosen.isValid():
                edit.setText(chosen.name().upper())

        btn.clicked.connect(_pick_color)
        edit.textChanged.connect(_sync_btn)
        _sync_btn()
        row_w = QWidget()
        hl = QHBoxLayout(row_w)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)
        hl.addWidget(edit, 1)
        hl.addWidget(btn)
        self._widgets[attr] = edit
        self._field_rows[attr] = row_w
        form.addRow(label, row_w)
        return edit

    def _install_op_search_bar(self, combo: QComboBox):
        """为操作数 >= 12 的功能页增加可搜索/拼音过滤按钮，不改变底层 QComboBox API。"""
        if combo is None or combo.count() < 12 or hasattr(self, '_op_search_btn'):
            return
        try:
            row_idx, role = self.form.getWidgetPosition(combo)
        except Exception:
            return
        if row_idx < 0 or role != QFormLayout.FieldRole:
            return
        lbl_item = self.form.itemAt(row_idx, QFormLayout.LabelRole)
        lbl_txt = lbl_item.widget().text() if (lbl_item and isinstance(lbl_item.widget(), QLabel)) else '操作'
        # Wrap existing combo beside a compact filter trigger button
        holder = QWidget(self._form_box)
        hl = QHBoxLayout(holder)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(6)
        self.form.takeAt(self.form.indexOf(combo))
        hl.addWidget(combo, 1)
        sbtn = QPushButton('筛选…', holder)
        sbtn.setObjectName(self.kind + '_opSearchBtn')
        sbtn.setProperty('chip', True)
        sbtn.setCursor(Qt.PointingHandCursor)
        sbtn.setToolTip('按关键词、拼音首字母或同义词快速筛选操作')
        sbtn.setIcon(icons.get_icon('search', 13, self.main.theme.ACCENT_BRIGHT))
        sbtn.clicked.connect(self._open_op_search_dialog)
        hl.addWidget(sbtn)
        self._op_search_btn = sbtn
        self._field_rows[self._op_key() or 'op'] = holder
        self.form.setWidget(row_idx, QFormLayout.FieldRole, holder)
        if lbl_item is not None and lbl_item.widget() is not None:
            lbl_item.widget().setText(lbl_txt)

    def _open_op_search_dialog(self):
        combo = self._op_widget()
        if combo is None:
            return
        dlg = QDialog(self)
        dlg.setWindowTitle(f'{self.title} — 快速筛选操作')
        dlg.resize(480, 400)
        dv = QVBoxLayout(dlg)
        dv.setContentsMargins(14, 14, 14, 14)
        dv.setSpacing(8)
        inp = QLineEdit(dlg)
        inp.setClearButtonEnabled(True)
        inp.setPlaceholderText('输入中文、拼音首字母或同义词（回车切换）…')
        dv.addWidget(inp)
        lst = QListWidget(dlg)
        dv.addWidget(lst, 1)
        hints = getattr(self, 'OP_HINTS', {}) or {}
        cats = getattr(self, 'OP_CATEGORIES', {}) or {}
        ops_all = [(i, combo.itemText(i)) for i in range(combo.count())]

        def _refill(query: str = ''):
            lst.clear()
            scored = []
            for idx, name in ops_all:
                cat = cats.get(name, '')
                sc = search_utils.score_match(query, name, cat, hints.get(name, '')) if query.strip() else 1
                if sc > 0:
                    scored.append((sc, -idx, idx, name, cat))
            if query.strip():
                scored.sort(reverse=True)
            for _sc, _neg, idx, name, cat in scored:
                txt = f'[{cat}] {name}' if cat else name
                it = QListWidgetItem(txt)
                it.setData(Qt.UserRole, idx)
                tip = hints.get(name, '')
                if tip:
                    it.setToolTip(tip)
                lst.addItem(it)
            if lst.count() > 0:
                lst.setCurrentRow(0)
            else:
                empty = QListWidgetItem('未找到匹配的操作')
                empty.setFlags(Qt.NoItemFlags)
                lst.addItem(empty)

        def _pick(it=None):
            cur = it or lst.currentItem()
            if cur is None:
                return
            idx = cur.data(Qt.UserRole)
            if isinstance(idx, int) and 0 <= idx < combo.count():
                combo.setCurrentIndex(idx)
                dlg.accept()

        inp.textChanged.connect(_refill)
        inp.returnPressed.connect(lambda: _pick())
        lst.itemActivated.connect(_pick)
        _refill('')
        inp.setFocus()
        dlg.exec()

    def _snapshot_field_defaults(self):
        self._field_defaults = self.capture_state(include_files=False)

    def _op_widget(self):
        """操作/模式下拉(兼容 op 与 mode 两种命名)。"""
        w = self._widgets.get('op')
        if w is None:
            w = self._widgets.get('mode')
        return w

    def _op_key(self):
        if 'op' in self._widgets:
            return 'op'
        if 'mode' in self._widgets:
            return 'mode'
        return None

    def _set_row_visible(self, attr, vis):
        w = self._widgets.get(attr)
        if w is None:
            return
        target = self._field_rows.get(attr, w)
        label = self.form.labelForField(target)
        target.setVisible(vis)
        if label is not None:
            label.setVisible(vis)

    def _setup_op_fields(self):
        combo = self._op_widget()
        if combo is not None and isinstance(combo, QComboBox):
            self._install_op_search_bar(combo)
            combo.currentIndexChanged.connect(lambda _=None: self._on_op_switched())
        self._make_op_hint()
        self._snapshot_field_defaults()
        self.apply_op_fields()
        self._wire_run_hint()

    def _on_op_switched(self):
        self.apply_op_fields()
        if getattr(self, '_in_restore_state', False) or getattr(self, '_restoring_auto', False):
            return
        if not getattr(self, '_restored_once', False):
            return
        combo = self._op_widget()
        if combo is None:
            return
        op = combo.currentText()
        try:
            saved = ParamStore().load_auto(self.kind, op)
            if saved:
                saved = dict(saved)
                saved.pop('file_edit', None)
                saved.pop(self._op_key() or 'op', None)
                saved.pop('op_name', None)
                self._restoring_auto = True
                try:
                    self.restore_state(saved)
                finally:
                    self._restoring_auto = False
        except Exception:
            pass

    def _make_op_hint(self):
        """v3: 操作白话说明 — 在操作下拉下方显示一句人话解释。"""
        key = self._op_key()
        if key is None:
            return
        w = self._widgets[key]
        try:
            pos = self.form.getWidgetPosition(w)[0]
        except Exception:
            return
        if pos < 0:
            return
        self._op_hint = QLabel('')
        self._op_hint.setWordWrap(True)
        self._op_hint.setStyleSheet(
            f'color:{self.main.theme.MUTED};font-size:12px;')
        self._op_hint.setVisible(False)
        self.form.insertRow(pos + 1, '', self._op_hint)

    def apply_op_fields(self):
        combo = self._op_widget()
        sel = combo.currentText() if combo is not None else ''
        rows = self.OP_FIELDS.get(sel, [])
        has_params = bool(rows) or bool(self.ALWAYS_VISIBLE)
        # op_key 同时认 'op' 与 'mode'(如重命名页用 mode 命名),
        # 显隐循环必须豁免操作下拉本身, 否则它会被自己的规则藏掉
        op_key = self._op_key()
        for attr in self._widgets:
            if attr == op_key:
                continue
            vis = attr in rows or attr in self.ALWAYS_VISIBLE or attr == "out_dir"
            self._set_row_visible(attr, vis)
        if self._noparam_hint is not None:
            self._noparam_hint.setVisible(not has_params)
        # 操作白话说明
        hint_w = getattr(self, '_op_hint', None)
        if hint_w is not None:
            hints = getattr(self, 'OP_HINTS', {})
            text = hints.get(sel, '')
            changed = ('提示：' + text if text else '') != hint_w.text()
            hint_w.setText('提示：' + text if text else '')
            hint_w.setVisible(bool(text))
            if changed and text and self.isVisible():
                motion.fade_in(hint_w, duration=140, start_opacity=0.35)
        if hasattr(self, 'run_hint'):
            self._update_run_hint()

    def _wire_run_hint(self):
        """v3: 执行说明条的联动信号（输入路径变化由防抖后的 _refresh_file_stats 统一触发）。"""
        for attr in ('out_dir',):
            w = self._widgets.get(attr)
            if isinstance(w, QLineEdit):
                w.textChanged.connect(lambda _=None: self._update_run_hint(use_cached=True))

    def _update_run_hint(self, file_count=None, use_cached=False):
        """v3: 用大白话预告执行行为(就地修改 or 输出到目录 + 必填检查)。"""
        hint_w = getattr(self, 'run_hint', None)
        if hint_w is None:
            return
        if file_count is not None:
            n = int(file_count)
        elif use_cached and getattr(self, '_cached_files', None) is not None:
            n = len(self._cached_files)
        else:
            try:
                n = len(self.current_files())
            except Exception:
                n = 0
        th = self.main.theme
        parts = []
        tone = 'muted'
        combo = self._op_widget()
        operation = combo.currentText() if combo is not None else ''
        if n == 0:
            parts.append('先在上方选择要处理的文件或文件夹（支持直接拖入窗口）')
            tone = 'muted'
        elif self.kind == 'rename' or (self.kind == 'files' and any(
                word in operation for word in ('删除', '清理', '分类', '修改时间'))):
            if '删除' in operation or '清理空' in operation or '自动清理重复' in operation:
                parts.append('所选范围内的目标将移入回收备份区，可在「回收站」恢复。输出目录不会阻止此操作。')
            elif '修改时间' in operation:
                parts.append('将修改原文件的时间属性，完成后可撤销本次操作。')
            else:
                parts.append('将调整原文件或文件夹的名称、位置，完成后可撤销本次操作。')
            tone = 'warn'
        elif getattr(self, 'MODIFIES_SOURCE', True) is False:
            # 转换/打印/只读查询类操作从不改动原文件, 说成"直接修改原文件"
            # 会让用户以为有风险而不敢点, 或反过来以为有备份而放心乱点。
            parts.append(f'将处理 {n} 个文件，原文件保持不动')
            tone = 'ok'
        else:
            out_dir = ''
            w = self._widgets.get('out_dir')
            if isinstance(w, QLineEdit):
                out_dir = w.text().strip()
            if out_dir:
                parts.append(f'将处理 {n} 个文件，结果输出到：{out_dir}（原文件保持不动）')
                tone = 'ok'
            else:
                parts.append(f'提醒：将直接修改 {n} 个原文件（已自动备份到“备份”文件夹，'
                             '可在保留备份时恢复）。若想保留原文件，请先在下方'
                             '「输出目录」选择新位置')
                tone = 'warn'
        missing = []
        try:
            missing = self.validate_required()
        except Exception:
            pass
        if missing:
            parts.append('还有必填参数未填：' + '、'.join(missing))
            if n > 0:
                tone = 'warn'
        hint_w.setText('\n'.join(parts))
        hint_w.setProperty('tone', tone)
        repolish(hint_w)
        hint_w.setVisible(True)

    def collect_options(self) -> dict:
        return {}

    def processor(self):
        return None

    def validate_required(self):
        """返回当前操作语境下缺失的必填参数显示名列表。"""
        combo = self._op_widget()
        op_name = combo.currentText() if combo is not None else ''
        fields = self.REQUIRED_FIELDS.get(op_name, ())
        missing = []
        for attr, disp in fields:
            w = self._widgets.get(attr)
            v = ''
            if isinstance(w, QLineEdit):
                v = w.text().strip()
            elif isinstance(w, QPlainTextEdit):
                v = w.toPlainText().strip()
            elif isinstance(w, QComboBox):
                # 打印机这类必填项是下拉框。早期只认输入框, 导致"打印机"
                # 永远被判为空, 每次执行都弹"必填参数为空"把任务拦掉。
                v = w.currentText().strip()
            elif isinstance(w, QSpinBox):
                v = str(w.value())
            if not v:
                missing.append(disp)
        return missing

    # ------------------------------------------------------- 状态记忆
    def capture_state(self, include_files: bool = True) -> dict:
        """保存页面参数。

        include_files: 是否把当前文件路径一并存入。方案(preset)场景必须
        为 False —— 用户保存方案是为了复用**参数**, 之后选了新文件再载入
        方案时, 若连路径一起恢复, 会把他刚选的文件悄悄换成旧的, 接着处理
        错文件。流水线步骤相反, 每步各有自己的输入路径, 必须为 True。
        """
        state = {}
        for attr, w in self._widgets.items():
            try:
                if isinstance(w, QLineEdit):
                    state[attr] = w.text()
                elif isinstance(w, QPlainTextEdit):
                    state[attr] = w.toPlainText()
                elif isinstance(w, QComboBox):
                    state[attr] = w.currentText()
                elif isinstance(w, QCheckBox):
                    state[attr] = w.isChecked()
                elif isinstance(w, (QSpinBox, QDoubleSpinBox)):
                    state[attr] = w.value()
            except Exception:
                continue
        if include_files:
            fe = getattr(self, 'file_edit', None)
            if fe is not None:
                state['file_edit'] = fe.text()
        return state

    def restore_state(self, state: dict):
        prev_in = getattr(self, '_in_restore_state', False)
        self._in_restore_state = True
        try:
            for attr, w in self._widgets.items():
                if attr not in state:
                    continue
                v = state[attr]
                try:
                    if isinstance(w, QLineEdit) and isinstance(v, str):
                        w.setText(v)
                    elif isinstance(w, QPlainTextEdit) and isinstance(v, str):
                        w.setPlainText(v)
                    elif isinstance(w, QComboBox) and isinstance(v, str):
                        pos = w.findText(v)
                        if pos >= 0:
                            w.setCurrentIndex(pos)
                    elif isinstance(w, QCheckBox):
                        w.setChecked(bool(v))
                    elif isinstance(w, QSpinBox):
                        w.setValue(int(v))
                    elif isinstance(w, QDoubleSpinBox):
                        w.setValue(float(v))
                except Exception:
                    continue
            # 文件路径: 空值表示"保持现状"(自动记忆场景), 非空才覆盖
            fe = getattr(self, 'file_edit', None)
            v = state.get('file_edit')
            if fe is not None and isinstance(v, str) and v:
                fe.setText(v)
            # 操作/模式下拉兜底: state['op'] 可能是机内名(如 'del_blank'),
            # 下拉框是显示名 — findText 失败时用 op_name 反查(v3 修复)
            op_w = self._op_widget()
            if op_w is not None:
                vo = state.get('op')
                if isinstance(vo, str) and vo and op_w.findText(vo) < 0:
                    disp = state.get('op_name')
                    if isinstance(disp, str) and disp:
                        pos = op_w.findText(disp)
                        if pos >= 0:
                            op_w.setCurrentIndex(pos)
        finally:
            self._in_restore_state = prev_in
        self.apply_op_fields()

    def _state_attrs(self):
        return set(self._widgets.keys()) | {'file_edit'}

    def _autosave_params(self):
        try:
            combo = self._op_widget()
            op = combo.currentText() if combo is not None else ''
            state = self.capture_state()
            state['file_edit'] = ''
            ParamStore().save_auto(self.kind, op, state)
        except Exception:
            pass

    def _restore_autosave(self):
        try:
            combo = self._op_widget()
            op = combo.currentText() if combo is not None else ''
            state = ParamStore().load_auto(self.kind, op)
            if state:
                # file_edit 不走 capture/restore(它是文件路径, 不该被参数方案带走)
                f = state.pop('file_edit', '')
                self.restore_state(state)
                if f:
                    self.file_edit.setText(f)
        except Exception:
            pass
        # 页面级缓存(首次打开恢复一次)
        if not getattr(self, '_restored_once', False):
            self._restored_once = True
            self._restore_page_extras()

    def _restore_page_extras(self):
        """子类可覆盖: 恢复页面级缓存(如文件路径之外的输入)。"""
        pass

    # -------------------------------------------------------- 方案菜单
    def _reset_params(self):
        defaults = getattr(self, '_field_defaults', {}) or {}
        op_key = self._op_key()
        prev_in = getattr(self, '_in_restore_state', False)
        self._in_restore_state = True
        try:
            for attr, w in self._widgets.items():
                if attr == op_key:
                    continue
                has_def = attr in defaults
                dv = defaults.get(attr)
                try:
                    if isinstance(w, QLineEdit):
                        w.setText(str(dv) if has_def and isinstance(dv, str) else '')
                    elif isinstance(w, QPlainTextEdit):
                        w.setPlainText(str(dv) if has_def and isinstance(dv, str) else '')
                    elif isinstance(w, QCheckBox):
                        w.setChecked(bool(dv) if has_def else False)
                    elif isinstance(w, QComboBox):
                        pos = w.findText(dv) if (has_def and isinstance(dv, str)) else 0
                        w.setCurrentIndex(pos if pos >= 0 else 0)
                    elif isinstance(w, QSpinBox):
                        w.setValue(int(dv) if has_def else w.minimum() if w.minimum() > 0 else 0)
                    elif isinstance(w, QDoubleSpinBox):
                        w.setValue(float(dv) if has_def else w.minimum() if w.minimum() > 0 else 0.0)
                except Exception:
                    continue
        finally:
            self._in_restore_state = prev_in
        self.apply_op_fields()
        self.main.show_status('参数已重置为默认值')
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast('已重置当前操作参数', tone='info')

    def _save_preset_dialog(self):
        combo = self._op_widget()
        default = combo.currentText() if combo is not None else '方案'
        name, ok = QInputDialog.getText(self, '保存参数方案', '方案名称:',
                                        text=default)
        if ok and name.strip():
            op = combo.currentText() if combo is not None else ''
            ParamStore().save_preset(name.strip(), self.title, op,
                                     self.capture_state(include_files=False))
            self.main.show_status('参数方案已保存: ' + name.strip())
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast('已保存方案：' + name.strip(), tone='ok')

    def _load_preset_dialog(self):
        presets = {k: v for k, v in ParamStore().load_presets().items()
                   if v.get('page') == self.title}
        if not presets:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '本页面还没有已保存的方案')
            return
        names = sorted(presets)
        name, ok = QInputDialog.getItem(self, '载入参数方案', '选择方案:',
                                        names, 0, False)
        if ok and name:
            self.restore_state(presets[name].get('state', {}))
            self.main.show_status('已载入方案: ' + name)

    def _manage_presets(self):
        presets = {k: v for k, v in ParamStore().load_presets().items()
                   if v.get('page') == self.title}
        dlg = QDialog(self)
        dlg.setWindowTitle('管理参数方案')
        dlg.resize(520, 420)
        v = QVBoxLayout(dlg)
        t = QTableWidget(len(presets), 4)
        t.setHorizontalHeaderLabels(('方案名', '页面', '操作', '保存时间'))
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        for r, (name, p) in enumerate(sorted(presets.items())):
            t.setItem(r, 0, QTableWidgetItem(name))
            t.setItem(r, 1, QTableWidgetItem(p.get('page', '')))
            t.setItem(r, 2, QTableWidgetItem(p.get('op') or '—'))
            t.setItem(r, 3, QTableWidgetItem(p.get('time', '')))
        v.addWidget(t)

        def _del():
            r = t.currentRow()
            if r >= 0:
                name = t.item(r, 0).text()
                ret = QMessageBox.question(
                    dlg, self.main.APP_NAME,
                    f'确定删除参数方案「{name}」吗？',
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
                if ret != QMessageBox.Yes:
                    return
                ParamStore().delete_preset(name)
                t.removeRow(r)

        h = QHBoxLayout()
        delb = QPushButton('删除选中方案')
        delb.clicked.connect(_del)
        h.addWidget(delb)
        h.addStretch(1)
        closeb = QPushButton('关闭')
        closeb.clicked.connect(dlg.accept)
        h.addWidget(closeb)
        v.addLayout(h)
        dlg.exec()

    def _export_presets(self):
        out, _ = QFileDialog.getSaveFileName(self, '导出方案',
                                             'qingyan_presets.json',
                                             'JSON (*.json)')
        if out:
            n = ParamStore().export_presets(out)
            QMessageBox.information(self, self.main.APP_NAME,
                                    f'已导出 {n} 个方案:\n{out}')

    def _import_presets(self):
        f, _ = QFileDialog.getOpenFileName(self, '导入方案', '',
                                           'JSON (*.json)')
        if f:
            n = ParamStore().import_presets(f)
            QMessageBox.information(self, self.main.APP_NAME, f'已导入 {n} 个方案')

    # -------------------------------------------------------------- 预览
    def build_preview(self, files, options):
        return None

    @staticmethod
    def _split_preview(data):
        """归一化 build_preview 的返回值 → (header, rows)。

        子类有两种写法: (header, rows) 二元组, 或直接返回 rows(首行当表头)。
        早期 do_preview 固定按二元组解包, 后一种页面选 2 个以上文件时
        会抛 "too many values to unpack" 把预览整个打崩。
        """
        if (isinstance(data, tuple) and len(data) == 2
                and isinstance(data[1], (list, tuple))
                and (not data[1] or isinstance(data[1][0], (list, tuple)))):
            return list(data[0]), list(data[1])
        rows = list(data)
        if not rows:
            return [], []
        header = list(rows[0])
        return header, rows[1:]

    def do_preview(self):
        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
            return
        try:
            options = self.collect_options()
            data = self.build_preview(files, options)
        except Exception as error:
            QMessageBox.warning(self, self.main.APP_NAME,
                                '无法预览，请检查文件是否完整、参数是否正确。\n' + str(error))
            return
        plan_only = not data
        if plan_only:
            combo = self._op_widget()
            operation = combo.currentText() if combo is not None else self.title
            destination = options.get('out_dir') or options.get('pdf_out_dir') or '按当前操作保存到原位置或旁边'
            if self.kind == 'rename':destination = '在原位置调整名称'
            if self.kind == 'files' and ('删除' in operation or '清理' in operation):destination = '按操作移入回收备份区或调整名称'
            data = (('输入项目', '将执行', '输出设置'), [(path, operation, destination) for path in files])
        header, rows = self._split_preview(data)
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME, '该功能暂无预览')
            return
        dlg = QDialog(self)
        dlg.setWindowTitle('预览(不修改文件)')
        dlg.resize(780, 500)
        v = QVBoxLayout(dlg)
        if plan_only:
            note = QLabel('请核对文件与处理方式。这里展示处理计划，文档的排版效果请在处理后打开输出文件查看。')
            note.setWordWrap(True)
            v.addWidget(note)
        if len(rows) > 500:
            note = QLabel(f'共 {len(rows)} 项，预览显示前 500 项；执行时会处理全部所选项目。')
            note.setWordWrap(True)
            v.addWidget(note)
            rows = rows[:500]
        t = QTableWidget(len(rows), len(header))
        t.setHorizontalHeaderLabels(header)
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        if t.columnCount() > 2:
            t.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        t.setEditTriggers(QTableWidget.NoEditTriggers)
        for i, row in enumerate(rows):
            for j, cell in enumerate(row):
                t.setItem(i, j, QTableWidgetItem(str(cell)))
        v.addWidget(t)
        brow = QHBoxLayout()
        brow.addStretch(1)
        b = QPushButton('关闭')
        b.clicked.connect(dlg.reject)
        brow.addWidget(b)
        confirm = QPushButton('确认并开始处理')
        confirm.setProperty('accent', True)
        confirm.setEnabled(self.processor() is not None)
        confirm.clicked.connect(lambda: (dlg.accept(), QTimer.singleShot(0, self.do_run)))
        brow.addWidget(confirm)
        v.addLayout(brow)
        dlg.exec()

    # -------------------------------------------------------------- 执行
    def do_run(self):
        files = self.current_files()
        if not files:
            QMessageBox.information(self, self.main.APP_NAME, '请先选择文件')
            return
        # v3: 删除/清理类操作先确认, 防止误操作
        combo = self._op_widget()
        op_name = combo.currentText() if combo is not None else ''
        confirm_tpl = getattr(self, 'CONFIRM_OPS', {}).get(op_name)
        if confirm_tpl:
            ret = QMessageBox.question(
                self, self.main.APP_NAME, confirm_tpl.format(n=len(files)))
            if ret != QMessageBox.Yes:
                return
        proc = self.processor()
        if proc is None:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '该功能需要专用流程, 请查看手册')
            return
        options = self.collect_options()
        missing = self.validate_required()
        if missing:
            QMessageBox.warning(self, self.main.APP_NAME,
                                '请填写以下参数后再执行：\n' + '、'.join(missing))
            return
        self._autosave_params()
        spec = TaskSpec(kind=self.kind, title=self.title, files=files,
                        options=options)
        self._start_worker(spec, proc)

    def _guarded(self, proc):
        """v3: 扩展名守卫 — 格式不符的文件跳过并给出说明, 不报错。"""
        exts = getattr(self, 'EXPECTED_EXTS', ())
        if not exts:
            return proc

        def wrapper(path, options):
            ext = os.path.splitext(str(path))[1].lower()
            if ext and ext not in exts:
                return FileResult(
                    path, 'skipped',
                    f'格式不符 {ext} (本操作支持: {" ".join(exts)})')
            return proc(path, options)

        return wrapper

    def _start_worker(self, spec: TaskSpec, proc):
        combo = self._op_widget()
        if combo is not None:
            spec.options.setdefault('op_name', combo.currentText())
        elif len(self.OPS) == 1:
            spec.options.setdefault('op_name', self.OPS[0])
        if getattr(self.main, '_task_running', False) or any(getattr(p, 'worker', None) is not None and p.worker.isRunning()
               for p in self.main.pages):
            QMessageBox.information(self, self.main.APP_NAME, '请等待当前任务完成，或先取消当前任务。')
            return
        self.result_banner.hide()
        self.result_table.setRowCount(0)
        self._summary_counts = {'ok': 0, 'fail': 0, 'skipped': 0}
        self._update_summary()
        self._update_result_empty()
        max_workers = 1
        store = getattr(self.main, 'store', None)
        if store is not None and hasattr(store, 'get_max_workers'):
            try:
                max_workers = store.get_max_workers()
            except Exception:
                max_workers = 1
        self.worker = BatchWorker(spec, self._guarded(proc),
                                  self.main.RECORDS_DIR,
                                  self.main.UNDO_MANIFEST,
                                  max_workers=max_workers)
        self.worker.progress.connect(self.main.on_progress)
        self.worker.file_done.connect(self.on_file_done)
        self.worker.finished_all.connect(self.on_finished)
        self.worker.cancelled.connect(self.on_cancelled)
        self.run_btn.setEnabled(False)
        self.preview_btn.setEnabled(False)
        self.cancel_btn.setEnabled(True)
        self.main.set_running(True, self.title)
        self.worker.start()

    def do_cancel(self):
        if self.worker:
            self.worker.cancel()

    def on_file_done(self, r):
        self._update_result_empty()
        th = self.main.theme
        row = self.result_table.rowCount()
        self.result_table.insertRow(row)
        label = {'ok': '成功', 'fail': '失败', 'skipped': '跳过'}.get(
            r.status, r.status)
        s_item = QTableWidgetItem(label)
        s_item.setData(Qt.UserRole, r.status)
        color_hex = th.OKC
        icon_name = 'status_ok'
        if r.status == 'fail':
            color_hex = th.FAILC
            icon_name = 'status_fail'
        elif r.status == 'skipped':
            # 跳过与成功用同一强调色时, 批量扫结果很容易漏看
            color_hex = th.MUTED
            icon_name = 'status_skip'
        s_item.setIcon(icons.get_icon(icon_name, 14, color_hex))
        s_item.setForeground(QColor(color_hex))
        detail = r.detail or ''
        if r.output:
            detail = (detail + '  → ' + r.output).strip(' →')
        self.result_table.setItem(row, 0, QTableWidgetItem(os.path.basename(r.path)))
        self.result_table.setItem(row, 1, s_item)
        self.result_table.setItem(row, 2, QTableWidgetItem(detail))
        self.result_table.item(row, 0).setToolTip(r.path)
        self.result_table.item(row, 0).setData(Qt.UserRole, r.output)
        if r.duration_sec:
            self.result_table.item(row, 1).setText(
                s_item.text() + f'  {r.duration_sec:.1f}s')
        self._summary_counts[r.status if r.status in self._summary_counts
                             else 'skipped'] += 1
        self._update_summary()
        target = getattr(self, '_result_filter', 'all')
        self.result_table.setRowHidden(row, target != 'all' and r.status != target)

    def _update_summary(self):
        c = self._summary_counts
        total = c['ok'] + c['fail'] + c['skipped']
        if not total:
            self.summary_label.setText('')
            return
        th = self.main.theme
        self.summary_label.setText(
            f'共 {total} · <span style="color:{th.OKC}">成功 {c["ok"]}</span>'
            f' · <span style="color:{th.FAILC}">失败 {c["fail"]}</span>'
            f' · 跳过 {c["skipped"]}')

    def on_finished(self, results, task_id, cancelled: bool = False):
        self.run_btn.setEnabled(True)
        self.preview_btn.setEnabled(True)
        self.cancel_btn.setEnabled(False)
        self.main.set_running(False)
        self._last_task_id = task_id or ''
        ok = sum(1 for r in results if r.status == 'ok')
        fail = sum(1 for r in results if r.status == 'fail')
        skip = sum(1 for r in results if r.status == 'skipped')
        if cancelled:
            self.main.show_status(
                f'任务已取消 — 已完成 {ok} / 失败 {fail} / 跳过 {skip}')
        else:
            self.main.show_status(
                f'任务完成 {task_id} — 成功 {ok} / 失败 {fail} / 跳过 {skip}')
        self.main.records_dirty = True
        if self.open_out_cb.isChecked() and not cancelled:
            dirs = []
            for r in results:
                if r.status == 'ok' and r.output:
                    d = os.path.dirname(r.output) if os.path.isabs(r.output) \
                        else os.path.dirname(os.path.abspath(r.path))
                    if os.path.isdir(d) and d not in dirs:
                        dirs.append(d)
            for d in dirs[:2]:
                open_local_path(d, parent=self, app_name=self.main.APP_NAME, show_error=False)
        # v3: 完成后快捷条
        outs = []
        for r in results:
            if r.status == 'ok' and r.output:
                d = r.output if os.path.isabs(r.output) else \
                    os.path.abspath(os.path.join(os.path.dirname(r.path),
                                                 r.output))
                d2 = os.path.dirname(d)
                if os.path.isdir(d2) and d2 not in outs:
                    outs.append(d2)
        self._banner_outputs = outs[:3]
        self._banner_undo_actions = list(self.worker.undo_actions) \
            if self.worker is not None else []
        # 全部失败时不能还打勾说"任务完成", 否则用户扫一眼就走, 以为成了
        th = self.main.theme
        if cancelled:
            self.banner_icon_lbl.setPixmap(
                icons.get_icon_pixmap('status_warn', 18, th.WARNC))
            self.banner_label.setText('任务已取消 · 已完成的结果和撤销记录已保留')
            self.result_banner.setProperty('tone', 'warn')
        elif ok == 0 and fail > 0:
            self.banner_icon_lbl.setPixmap(
                icons.get_icon_pixmap('status_fail', 18, th.FAILC))
            self.banner_label.setText(
                f'全部失败 — {fail} 个文件都没处理成功'
                '（看下方结果表的原因列）')
            self.result_banner.setProperty('tone', 'fail')
        else:
            self.banner_icon_lbl.setPixmap(
                icons.get_icon_pixmap('status_ok', 18, th.OKC))
            self.banner_label.setText(
                f'任务完成 — 成功 {ok} 个'
                + (f'，失败 {fail} 个（可点击上方「失败」筛选定位）' if fail else '')
                + (f'，跳过 {skip} 个' if skip else ''))
            self.result_banner.setProperty('tone', 'ok')
        repolish(self.result_banner)
        self.banner_open_btn.setVisible(bool(self._banner_outputs))
        self.banner_undo_btn.setVisible(bool(self._banner_undo_actions))
        self.result_banner.show()
        motion.fade_in(self.result_banner, duration=170, start_opacity=0.25)
        self._update_result_empty()
        if hasattr(self.main, 'show_toast') and (cancelled or ok or fail or skip):
            tone = 'warn' if cancelled else ('fail' if (ok == 0 and fail > 0) else ('warn' if fail > 0 else 'ok'))
            self.main.show_toast(self.banner_label.text(), tone=tone, duration=3000)

    def refresh_theme_icons(self):
        th = self.main.theme
        if hasattr(self, '_drop_icon_lbl'):
            self._drop_icon_lbl.setPixmap(
                icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
        if hasattr(self, 'preview_btn'):
            self.preview_btn.setIcon(icons.get_icon('search', 15, th.MUTED))
        if hasattr(self, 'run_btn'):
            self.run_btn.setIcon(icons.get_icon('play', 15, '#FFFFFF'))
        if hasattr(self, 'banner_open_btn'):
            self.banner_open_btn.setIcon(
                icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
        if hasattr(self, 'banner_undo_btn'):
            self.banner_undo_btn.setIcon(icons.get_icon('undo', 14, th.INK))
        if hasattr(self, '_banner_close_btn'):
            self._banner_close_btn.setIcon(icons.get_icon('close', 14, th.MUTED))
        if hasattr(self, '_op_search_btn'):
            self._op_search_btn.setIcon(icons.get_icon('search', 13, th.ACCENT_BRIGHT))
        if hasattr(self, 'preview_drawer'):
            self.preview_drawer.refresh_theme_icons(th)
        if hasattr(self, '_splitter'):
            self._splitter.setStyleSheet(
                'QSplitter::handle { background: transparent; }'
                f'QSplitter::handle:hover {{ background: {th.ACCENT_SOFT}; }}')

    def _toggle_preview_drawer(self, on: bool):
        if not hasattr(self, 'preview_drawer'):
            return
        self.preview_drawer.setVisible(bool(on))
        if on:
            if hasattr(self, '_result_splitter'):
                self._result_splitter.setSizes([240, 220])
            self._preview_current_result()

    def _on_preview_drawer_closed(self):
        if hasattr(self, 'preview_drawer_btn'):
            self.preview_drawer_btn.blockSignals(True)
            self.preview_drawer_btn.setChecked(False)
            self.preview_drawer_btn.blockSignals(False)

    def _on_result_selected(self):
        if hasattr(self, 'preview_drawer') and self.preview_drawer.isVisible():
            self._preview_current_result()

    def _on_input_file_selected(self):
        if (hasattr(self, 'preview_drawer') and self.preview_drawer.isVisible()
                and self.result_table.rowCount() == 0):
            self._preview_current_result()

    def _preview_current_result(self):
        if not hasattr(self, 'preview_drawer'):
            return
        row = self.result_table.currentRow()
        if row < 0 and self.result_table.rowCount() > 0:
            row = 0
        target = ''
        if row >= 0:
            it0 = self.result_table.item(row, 0)
            if it0 is not None:
                out_p = it0.data(Qt.UserRole) or ''
                src_p = it0.toolTip() or ''
                if out_p and os.path.exists(out_p):
                    target = out_p
                elif src_p and os.path.exists(src_p):
                    target = src_p
        if not target and self.result_table.rowCount() == 0:
            cur_in = self.file_list.currentItem() if hasattr(self, 'file_list') else None
            if cur_in is not None:
                in_p = cur_in.toolTip() or ''
                if in_p and os.path.isfile(in_p):
                    target = in_p
            if not target:
                try:
                    for fp in self.current_files():
                        if fp and os.path.isfile(fp):
                            target = fp
                            break
                except Exception:
                    pass
        self.preview_drawer.preview_file(target)

    def on_cancelled(self):
        self.on_finished(self.worker.results, '', cancelled=True)

    # ------------------------------------------------- 完成后快捷条动作
    def _banner_open(self):
        for d in self._banner_outputs[:1]:
            if not open_local_path(d, parent=self, app_name=self.main.APP_NAME, show_error=False):
                self.main.show_status('打开失败: ' + d)

    def _banner_undo(self):
        """撤销本次任务: move 类换回位置, restore 类用备份覆盖回原文件。"""
        from engine.undo import undo_actions
        from engine.store import _atomic_write, update_records_index
        import json
        if getattr(self.main, '_task_running', False):
            self.main.show_status('请等待当前任务完成后再撤销')
            return
        completed, remaining, errors = undo_actions(self._banner_undo_actions)
        try:
            with open(self.main.UNDO_MANIFEST, encoding='utf-8') as fh:
                manifest = json.load(fh)
            actions = list(manifest.get('actions', []))
            for action in completed:
                if action in actions:
                    actions.remove(action)
            _atomic_write(self.main.UNDO_MANIFEST, {**manifest, 'actions': actions})
        except (OSError, ValueError) as exc:
            errors.append('撤销记录保存失败：' + str(exc))
        last_tid = getattr(self, '_last_task_id', '')
        if last_tid and getattr(self.main, 'RECORDS_DIR', ''):
            rec_path = os.path.join(self.main.RECORDS_DIR, last_tid + '.json')
            if os.path.isfile(rec_path):
                try:
                    with open(rec_path, encoding='utf-8') as fh:
                        rec = json.load(fh)
                    if isinstance(rec, dict):
                        rec['undo_actions'] = list(remaining)
                        _atomic_write(rec_path, rec)
                        update_records_index(self.main.RECORDS_DIR, last_tid + '.json', rec)
                        self.main.records_dirty = True
                except Exception:
                    pass
        self._banner_undo_actions = remaining
        self.banner_undo_btn.setVisible(bool(remaining))
        msg = f'已撤销 {len(completed)} 项'
        if errors:
            msg += f'；剩余 {len(remaining)} 项已保留，可重试。' + errors[0]
        self.banner_label.setText(msg)
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if not errors else 'warn')

    # ---------------------------------------------------------- 右键菜单
    def _result_menu(self, pos):
        # 用右键点中的行, 而不是"上次左键选中的行": 先选第 1 行再右键第 5 行
        # 时, 打开文件/打开位置会作用到第 1 行, 用户会打开错误的文件。
        item = self.result_table.itemAt(pos)
        row = item.row() if item is not None else self.result_table.currentRow()
        if row < 0:
            return
        detail = self.result_table.item(row, 2).text() if \
            self.result_table.item(row, 2) else ''
        out_path = self.result_table.item(row, 0).data(Qt.UserRole) or ''
        name_item = self.result_table.item(row, 0)
        src_name = name_item.toolTip() if name_item else ''
        menu = QMenu(self)
        added = False
        if out_path and os.path.isabs(out_path) and os.path.isfile(out_path):
            a1 = menu.addAction('打开文件')
            a1.triggered.connect(lambda: self.main.open_path(out_path))
            added = True
        d = os.path.dirname(out_path) if out_path else ''
        if d and os.path.isdir(d):
            a2 = menu.addAction('打开所在位置')
            a2.triggered.connect(lambda: self.main.open_path(d))
            added = True
        if src_name and os.path.exists(src_name):
            a3 = menu.addAction('打开源文件位置')
            a3.triggered.connect(
                lambda: self.main.open_path(os.path.dirname(src_name)))
            added = True
        if added:
            menu.addSeparator()
        a4 = menu.addAction('复制说明内容')
        a4.triggered.connect(lambda: QGuiApplication.clipboard().setText(detail))
        menu.exec(self.result_table.viewport().mapToGlobal(pos))

    def _open_path(self, path):
        open_local_path(path, parent=self, app_name=self.main.APP_NAME)

    def _set_result_filter(self, key: str):
        self._result_filter = key
        for k, btn in getattr(self, '_result_filters', {}).items():
            btn.blockSignals(True)
            btn.setChecked(k == key)
            btn.blockSignals(False)
        if hasattr(self, 'fail_only_cb'):
            self.fail_only_cb.blockSignals(True)
            self.fail_only_cb.setChecked(key == 'fail')
            self.fail_only_cb.blockSignals(False)
        self._filter_results()

    def _filter_fail_only(self, only):
        self._set_result_filter('fail' if only else 'all')

    def _filter_results(self):
        target = getattr(self, '_result_filter', 'all')
        for r in range(self.result_table.rowCount()):
            item = self.result_table.item(r, 1)
            status = item.data(Qt.UserRole) if item else ''
            if not status and item is not None:
                txt = item.text()
                status = 'fail' if '失败' in txt else ('ok' if '成功' in txt else 'skipped')
            self.result_table.setRowHidden(r, target != 'all' and status != target)

    # --------------------------------------------------------- 空态与事件
    def _update_result_empty(self):
        vp = self.result_table.viewport()
        if vp.height() < 120:
            self.result_empty.setText('处理结果将显示在这里')
        else:
            self.result_empty.setText('还没有执行记录\n\n选好文件与参数后点「开始处理」，\n每个文件的处理结果会显示在这里')
        self.result_empty.setGeometry(0, 0, vp.width(), vp.height())
        self.result_empty.setVisible(self.result_table.rowCount() == 0)
        self.result_empty.raise_()

    def eventFilter(self, obj, event):
        if obj is self.result_table.viewport() and event.type() in (QEvent.Resize, QEvent.Show):
            self._update_result_empty()
        return super().eventFilter(obj, event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        splitter = getattr(self, '_splitter', None)
        if splitter is not None:
            orientation = Qt.Vertical if self.width() < 880 else Qt.Horizontal
            if splitter.orientation() != orientation:
                splitter.setOrientation(orientation)
                if orientation == Qt.Vertical:
                    h = max(320, splitter.height() or self.height())
                    splitter.setSizes([int(h * 0.58), int(h * 0.42)])
                else:
                    w = max(720, splitter.width() or self.width())
                    splitter.setSizes([int(w * 0.55), int(w * 0.45)])
        self._update_result_empty()

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            if hasattr(self, 'file_box'):
                self.file_box.setProperty('dragActive', True)
                repolish(self.file_box)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        if hasattr(self, 'file_box'):
            self.file_box.setProperty('dragActive', False)
            repolish(self.file_box)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        if hasattr(self, 'file_box'):
            self.file_box.setProperty('dragActive', False)
            repolish(self.file_box)
        paths = []
        seen = set()
        for url in event.mimeData().urls():
            p = url.toLocalFile()
            if not os.path.exists(p):
                continue
            # 同时拖入父文件夹和它里面的文件时会出现重复/包含关系, 同一
            # 文件被处理两次(重命名多占号、移动/删除第二次必然失败)
            key = os.path.normcase(os.path.abspath(p))
            if key in seen:
                continue
            seen.add(key)
            paths.append(p)
        if paths:
            self._files_immediate = True
            try:
                if len(paths) == 1 and os.path.isdir(paths[0]):
                    self.file_edit.setText(paths[0])
                else:
                    # 已有内容时追加, 避免拖入一次就把之前选的清空
                    old = [x for x in self.file_edit.text().split('||') if x.strip()]
                    merged = list(old)
                    for p in paths:
                        if os.path.normcase(os.path.abspath(p)) not in {
                                os.path.normcase(os.path.abspath(x)) for x in old}:
                            merged.append(p)
                    self.file_edit.setText('||'.join(merged))
            finally:
                self._files_immediate = False
            self.main.show_status(f'已从拖放导入 {len(paths)} 项')
