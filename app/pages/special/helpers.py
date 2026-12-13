# -*- coding: utf-8 -*-
"""特殊页面子模块的共享辅助函数。"""
from __future__ import annotations

from PySide6.QtWidgets import QHBoxLayout, QLabel, QWidget

from app import icons


def _to_int(v, default: int = 0) -> int:
    """宽松取整数: 台账 JSON 可能被手工编辑或由外部工具写入, 直接 int() 会崩。"""
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _rec_files(rec: dict) -> list:
    """取台账的文件明细列表, 非 list 时返回空列表避免遍历崩溃。"""
    files = rec.get('files') if isinstance(rec, dict) else None
    if not isinstance(files, list):
        return []
    return [f for f in files if isinstance(f, dict)]


def _section_header(label: str, icon_name: str, color: str) -> QWidget:
    """统一区块标题: 图标 + 文字。"""
    w = QWidget()
    h = QHBoxLayout(w)
    h.setContentsMargins(0, 4, 0, 4)
    h.setSpacing(8)
    ic = QLabel()
    ic.setPixmap(icons.get_icon_pixmap(icon_name, 18, color))
    cap = QLabel(label)
    cap.setStyleSheet(
        f'font-size:14px;font-weight:600;letter-spacing:1px;color:{color};')
    h.addWidget(ic)
    h.addWidget(cap)
    h.addStretch(1)
    return w


def page_index(page_defs, title):
    """按页面标题在 _page_defs 中查找索引, 未命中返回 -1。"""
    for i, (name, _cls) in enumerate(page_defs):
        if name == title:
            return i
    return -1        # 原先兜底返回 0, 会把步骤静默绑到 pages[0](首页)
