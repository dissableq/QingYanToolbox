# -*- coding: utf-8 -*-
"""Result card panel, row population, status filtering, and CSV export helpers."""
from __future__ import annotations

import csv
import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
)

from app import icons
from app.preview_drawer import FilePreviewDrawer


def build_result_panel(page, th) -> QFrame:
    """Build the right-hand execution result card and bind controls onto page."""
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
    page.summary_label = QLabel('')
    page.summary_label.setProperty('role', 'muted')
    rcap.addWidget(rtitle)
    rcap.addStretch(1)
    rcap.addWidget(page.summary_label)
    rv.addLayout(rcap)

    filter_row = QHBoxLayout()
    filter_row.setSpacing(6)
    page._result_filter = 'all'
    page._result_filters = {}
    for key, label in (('all', '全部'), ('ok', '成功'),
                       ('fail', '失败'), ('skipped', '跳过')):
        btn = QPushButton(label)
        btn.setProperty('chip', True)
        btn.setObjectName(f'{page.kind}_filter_{key}')
        btn.setCheckable(True)
        btn.setChecked(key == 'all')
        btn.setCursor(Qt.PointingHandCursor)
        btn.clicked.connect(lambda _=False, k=key: page._set_result_filter(k))
        filter_row.addWidget(btn)
        page._result_filters[key] = btn
    filter_row.addStretch(1)
    page.preview_drawer_btn = QPushButton('预览输出')
    page.preview_drawer_btn.setProperty('chip', True)
    page.preview_drawer_btn.setObjectName(f'{page.kind}_previewDrawerToggle')
    page.preview_drawer_btn.setCheckable(True)
    page.preview_drawer_btn.setCursor(Qt.PointingHandCursor)
    page.preview_drawer_btn.setToolTip('在下方展开或收起所选结果文件的内嵌预览')
    page.preview_drawer_btn.toggled.connect(page._toggle_preview_drawer)
    filter_row.addWidget(page.preview_drawer_btn)
    rv.addLayout(filter_row)

    page.result_banner = QFrame()
    page.result_banner.setProperty('role', 'resultBanner')
    page.result_banner.setProperty('tone', 'ok')
    bl = QHBoxLayout(page.result_banner)
    bl.setContentsMargins(12, 8, 12, 8)
    bl.setSpacing(8)
    page.banner_icon_lbl = QLabel()
    page.banner_icon_lbl.setFixedSize(18, 18)
    bl.addWidget(page.banner_icon_lbl)
    page.banner_label = QLabel('')
    page.banner_label.setWordWrap(True)
    page.banner_label.setProperty('role', 'section')
    bl.addWidget(page.banner_label, 1)
    page.banner_open_btn = QPushButton('打开输出目录')
    page.banner_open_btn.setIcon(icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
    page.banner_open_btn.setCursor(Qt.PointingHandCursor)
    page.banner_open_btn.clicked.connect(page._banner_open)
    bl.addWidget(page.banner_open_btn)
    page.banner_undo_btn = QPushButton('撤销本次操作')
    page.banner_undo_btn.setIcon(icons.get_icon('undo', 14, th.INK))
    page.banner_undo_btn.setCursor(Qt.PointingHandCursor)
    page.banner_undo_btn.setToolTip('把本次任务改动过的文件恢复到执行前的状态')
    page.banner_undo_btn.clicked.connect(page._banner_undo)
    bl.addWidget(page.banner_undo_btn)
    banner_close = QPushButton('')
    banner_close.setIcon(icons.get_icon('close', 14, th.MUTED))
    banner_close.setAccessibleName('关闭结果提示')
    banner_close.setObjectName(page.kind + '_dismissResult')
    banner_close.setProperty('compact', True)
    banner_close.setStyleSheet('padding:0;border:none;background:transparent;')
    banner_close.setFlat(True)
    banner_close.setFixedSize(26, 26)
    banner_close.clicked.connect(lambda: page.result_banner.hide())
    page._banner_close_btn = banner_close
    bl.addWidget(banner_close)
    page.result_banner.hide()
    page._banner_outputs = []
    page._banner_undo_actions = []
    rv.addWidget(page.result_banner)

    page.result_table = QTableWidget(0, 3)
    page.result_table.setHorizontalHeaderLabels(('文件', '状态', '说明 / 输出'))
    page.result_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
    page.result_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
    page.result_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
    page.result_table.verticalHeader().setVisible(False)
    page.result_table.setShowGrid(False)
    page.result_table.setEditTriggers(QTableWidget.NoEditTriggers)
    page.result_table.setAlternatingRowColors(True)
    page.result_table.setContextMenuPolicy(Qt.CustomContextMenu)
    page.result_table.customContextMenuRequested.connect(page._result_menu)
    page.result_table.itemSelectionChanged.connect(page._on_result_selected)
    page.result_table.itemClicked.connect(lambda _it=None: page._on_result_selected())

    page.preview_drawer = FilePreviewDrawer(page.main)
    page.preview_drawer.closed.connect(page._on_preview_drawer_closed)
    page.preview_drawer.hide()

    page._result_splitter = QSplitter(Qt.Vertical)
    page._result_splitter.setChildrenCollapsible(False)
    page._result_splitter.setHandleWidth(6)
    page._result_splitter.addWidget(page.result_table)
    page._result_splitter.addWidget(page.preview_drawer)
    page._result_splitter.setStretchFactor(0, 1)
    page._result_splitter.setStretchFactor(1, 0)
    rv.addWidget(page._result_splitter, 1)

    page.result_empty = QLabel(
        '还没有执行记录\n\n选好文件与参数后点「开始处理」，\n'
        '每个文件的处理结果会逐行显示在这里',
        page.result_table.viewport(),
    )
    page.result_empty.setAlignment(Qt.AlignCenter)
    page.result_empty.setWordWrap(True)
    page.result_empty.setContentsMargins(12, 12, 12, 12)
    page.result_empty.setAttribute(Qt.WA_TransparentForMouseEvents)
    page.result_empty.setProperty('role', 'emptyOverlay')
    page.result_empty.hide()
    page.result_table.viewport().installEventFilter(page)
    return right


def populate_result_table(page, r) -> None:
    """Append a single FileResult row into page.result_table and update summary counts."""
    th = page.main.theme
    row = page.result_table.rowCount()
    page.result_table.insertRow(row)
    label = {'ok': '成功', 'fail': '失败', 'skipped': '跳过'}.get(r.status, r.status)
    s_item = QTableWidgetItem(label)
    s_item.setData(Qt.UserRole, r.status)
    color_hex = th.OKC
    icon_name = 'status_ok'
    if r.status == 'fail':
        color_hex = th.FAILC
        icon_name = 'status_fail'
    elif r.status == 'skipped':
        color_hex = th.MUTED
        icon_name = 'status_skip'
    s_item.setIcon(icons.get_icon(icon_name, 14, color_hex))
    s_item.setForeground(QColor(color_hex))
    detail = r.detail or ''
    if r.output:
        detail = (detail + '  → ' + r.output).strip(' →')
    page.result_table.setItem(row, 0, QTableWidgetItem(os.path.basename(r.path)))
    page.result_table.setItem(row, 1, s_item)
    page.result_table.setItem(row, 2, QTableWidgetItem(detail))
    page.result_table.item(row, 0).setToolTip(r.path)
    page.result_table.item(row, 0).setData(Qt.UserRole, r.output)
    if r.duration_sec:
        page.result_table.item(row, 1).setText(s_item.text() + f'  {r.duration_sec:.1f}s')
    page._summary_counts[r.status if r.status in page._summary_counts else 'skipped'] += 1
    page._update_summary()
    target = getattr(page, '_result_filter', 'all')
    page.result_table.setRowHidden(row, target != 'all' and r.status != target)


def filter_result_table(table: QTableWidget, target: str) -> None:
    """Show/hide result table rows matching the active status filter."""
    for r in range(table.rowCount()):
        item = table.item(r, 1)
        status = item.data(Qt.UserRole) if item else ''
        if not status and item is not None:
            txt = item.text()
            status = 'fail' if '失败' in txt else ('ok' if '成功' in txt else 'skipped')
        table.setRowHidden(r, target != 'all' and status != target)


def export_results_csv(table: QTableWidget, out_path: str) -> int:
    """Export visible result table rows to a UTF-8 BOM CSV file."""
    rows_written = 0
    with open(out_path, 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(('文件', '状态', '说明 / 输出', '输出路径'))
        for r in range(table.rowCount()):
            if table.isRowHidden(r):
                continue
            it0 = table.item(r, 0)
            it1 = table.item(r, 1)
            it2 = table.item(r, 2)
            w.writerow((
                it0.toolTip() if it0 else '',
                it1.text() if it1 else '',
                it2.text() if it2 else '',
                (it0.data(Qt.UserRole) or '') if it0 else '',
            ))
            rows_written += 1
    return rows_written
