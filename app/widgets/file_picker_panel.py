# -*- coding: utf-8 -*-
"""File-picker drop zone panel builder and stdlib-pure file filtering helper."""
from __future__ import annotations

import os
from datetime import datetime, timedelta


def match_file_filters(
    files: list[str],
    *,
    min_kb: int = 0,
    date_from: str = '',
    date_to: str = '',
    excluded: set[str] | None = None,
) -> tuple[list[str], str]:
    """Deduplicate and filter file paths by size/date/exclusions without Qt dependencies.

    Returns (filtered_paths, invalid_date_message).
    """
    d_from = d_to = None
    invalid_dates: list[str] = []
    s1 = str(date_from or '').strip()
    s2 = str(date_to or '').strip()
    if s1:
        try:
            d_from = datetime.strptime(s1, '%Y-%m-%d').timestamp()
        except ValueError:
            invalid_dates.append('起始日期')
    if s2:
        try:
            d_to = (datetime.strptime(s2, '%Y-%m-%d') + timedelta(days=1)).timestamp()
        except ValueError:
            invalid_dates.append('结束日期')
    err_msg = (
        f'日期格式错误（需 YYYY-MM-DD）：{"/".join(invalid_dates)}'
        if invalid_dates else ''
    )

    excl = set(excluded or ())
    seen: set[str] = set()
    out: list[str] = []
    min_bytes = max(0, int(min_kb or 0)) * 1024
    for f in files or ():
        key = os.path.normcase(os.path.abspath(f))
        if key in seen or key in excl:
            continue
        seen.add(key)
        try:
            st = os.stat(f)
            if min_bytes and st.st_size < min_bytes:
                continue
            if d_from and st.st_mtime < d_from:
                continue
            if d_to and st.st_mtime > d_to:
                continue
        except OSError:
            continue
        out.append(f)
    return out, err_msg


def build_file_picker_panel(page, th, install_wheel_guard):
    """Build the drop-zone file picker QFrame and attach expected attributes onto page."""
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import (
        QCheckBox,
        QFrame,
        QHBoxLayout,
        QLabel,
        QLineEdit,
        QListWidget,
        QPushButton,
        QSpinBox,
        QVBoxLayout,
        QWidget,
    )
    from app import icons

    file_box = QFrame()
    file_box.setProperty('dropZone', True)
    file_box.setObjectName(page.kind + '_dropZone')
    page.file_box = file_box
    fv = QVBoxLayout(file_box)
    fv.setContentsMargins(16, 14, 16, 12)
    fv.setSpacing(10)

    drop_hdr = QHBoxLayout()
    drop_hdr.setSpacing(8)
    dz_ico = QLabel()
    dz_ico.setPixmap(icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
    page._drop_icon_lbl = dz_ico
    dz_title = QLabel('将文件或文件夹拖放到此处')
    dz_title.setProperty('role', 'section')
    page.count_label = QLabel('已选 0 个文件')
    page.count_label.setProperty('role', 'muted')
    page.expand_btn = QPushButton('展开文件清单')
    page.expand_btn.setCheckable(True)
    page.expand_btn.setFlat(True)
    page.expand_btn.setCursor(Qt.PointingHandCursor)
    page.expand_btn.toggled.connect(page._toggle_file_list)
    drop_hdr.addWidget(dz_ico)
    drop_hdr.addWidget(dz_title)
    drop_hdr.addWidget(page.count_label)
    drop_hdr.addStretch(1)
    drop_hdr.addWidget(page.expand_btn)
    fv.addLayout(drop_hdr)

    row1 = QHBoxLayout()
    row1.setSpacing(8)
    page.file_edit = QLineEdit()
    page.file_edit.setObjectName(page.kind + '_input')
    page.file_edit.setAccessibleName('输入文件或文件夹')
    page.file_edit.setClearButtonEnabled(True)
    page.file_edit.setPlaceholderText('选择或拖入待处理的文件 / 文件夹路径')
    page.file_edit.textChanged.connect(page._on_files_changed)
    b1 = QPushButton('添加文件')
    b1.setToolTip('从电脑里挑几个文件(支持按住 Ctrl 多选)')
    b1.clicked.connect(page.pick_files)
    b2 = QPushButton('添加文件夹')
    b2.setToolTip('选中整个文件夹(可配合「包含子文件夹」)')
    b2.clicked.connect(page.pick_dir)
    page.clear_files_btn = QPushButton('清空')
    page.clear_files_btn.setObjectName(page.kind + '_clearFiles')
    page.clear_files_btn.setToolTip('清空已选文件或文件夹')
    page.clear_files_btn.clicked.connect(page.clear_files)
    row1.addWidget(page.file_edit, 1)
    row1.addWidget(b1)
    row1.addWidget(b2)
    row1.addWidget(page.clear_files_btn)
    fv.addLayout(row1)

    row2 = QHBoxLayout()
    row2.setSpacing(8)
    page.recursive_cb = QCheckBox('包含子文件夹')
    page.recursive_cb.toggled.connect(page._on_files_changed)
    page.ext_edit = QLineEdit()
    page.ext_edit.setObjectName(page.kind + '_extensions')
    page.ext_edit.setPlaceholderText('扩展名过滤(逗号分隔, 留空=全部)')
    page.ext_edit.textChanged.connect(page._on_files_changed)
    row2.addWidget(page.recursive_cb)
    row2.addWidget(QLabel('扩展名:'))
    row2.addWidget(page.ext_edit, 1)
    fv.addLayout(row2)

    row3 = QHBoxLayout()
    page.filter_min_kb = QSpinBox()
    install_wheel_guard(page.filter_min_kb)
    page.filter_min_kb.setRange(0, 1048576)
    page.filter_min_kb.setValue(0)
    page.filter_min_kb.setToolTip('只处理大于该值的文件, 0=不限')
    page.filter_date_from = QLineEdit()
    page.filter_date_from.setPlaceholderText('如 2026-01-01')
    page.filter_date_to = QLineEdit()
    page.filter_date_to.setPlaceholderText('如 2026-12-31')
    page.filter_min_kb.valueChanged.connect(page._on_files_changed)
    page.filter_date_from.textChanged.connect(page._on_files_changed)
    page.filter_date_to.textChanged.connect(page._on_files_changed)
    row3.addWidget(QLabel('最小KB:'))
    row3.addWidget(page.filter_min_kb)
    row3.addWidget(QLabel('日期从:'))
    row3.addWidget(page.filter_date_from)
    row3.addWidget(QLabel('到:'))
    row3.addWidget(page.filter_date_to)
    filters = QWidget()
    filters.setLayout(row3)
    filters.hide()
    filter_toggle = QPushButton('更多筛选')
    filter_toggle.setCheckable(True)
    filter_toggle.toggled.connect(filters.setVisible)
    row2.addWidget(filter_toggle)
    fv.addWidget(filters)

    page.file_list = QListWidget()
    page.file_list.setVisible(False)
    page.file_list.setMaximumHeight(220)
    page.file_list.setContextMenuPolicy(Qt.CustomContextMenu)
    page.file_list.customContextMenuRequested.connect(page._file_menu)
    page.file_list.itemSelectionChanged.connect(page._on_input_file_selected)
    fv.addWidget(page.file_list)
    return file_box
