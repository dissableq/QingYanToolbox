# -*- coding: utf-8 -*-
"""Ctrl+K global command palette for jumping across all pages, operations, and quick actions."""
from __future__ import annotations

from PySide6.QtCore import QEvent, Qt
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QLineEdit,
                               QListWidget, QListWidgetItem, QVBoxLayout)

from app import icons, motion, search_utils
from engine.store import load_recent


class CommandPaletteDialog(QDialog):
    def __init__(self, main):
        super().__init__(main)
        self.main = main
        self.setObjectName('commandPalette')
        self.setWindowTitle('命令面板 — 搜索工具、页面与操作')
        self.resize(620, 460)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 18, 18, 16)
        layout.setSpacing(10)

        top = QHBoxLayout()
        tip = QLabel('搜索工具、页面或快捷动作（方向键选择，Enter 直达）')
        tip.setProperty('role', 'section')
        top.addWidget(tip, 1)
        layout.addLayout(top)

        self.search_edit = QLineEdit()
        self.search_edit.setObjectName('paletteSearch')
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.setPlaceholderText(
            '支持关键词、拼音首字母、空格多词与同义词（如：pdf 水印、tm、ocr、深色）…')
        self.search_edit.installEventFilter(self)
        self.search_edit.textChanged.connect(self._refresh)
        layout.addWidget(self.search_edit)

        self.listw = QListWidget()
        self.listw.setObjectName('paletteList')
        self.listw.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.listw.setTextElideMode(Qt.ElideRight)
        self.listw.itemActivated.connect(self._activate)
        self.listw.itemDoubleClicked.connect(self._activate)
        layout.addWidget(self.listw, 1)

        self._recent_freq = {}
        try:
            for p, o, _t, cnt in load_recent(main.RECORDS_DIR, 24):
                self._recent_freq[(p, o)] = cnt
        except Exception:
            pass
        self._items = self._collect_entries()
        self._refresh()
        self.search_edit.setFocus()

    def _collect_entries(self) -> list:
        entries = [
            ('action', '切换浅色 / 深色主题', '快捷动作', '立即切换工作台配色主题',
             lambda: self.main.toggle_theme_mode()),
            ('action', '收起 / 展开左侧导航栏', '快捷动作', '切换侧边栏图标/完整模式',
             lambda: self.main.toggle_sidebar()),
            ('action', '打开原文件备份管理', '快捷动作', '查看或清理各目录“备份”文件',
             lambda: self.main.manage_backups()),
        ]
        for idx, (title, _cls) in enumerate(self.main._page_defs):
            entries.append((
                'page', title, '功能页面', f'打开「{title}」',
                lambda i=idx: self.main.goto_page(i),
            ))
        for page in self.main.pages:
            if not hasattr(page, 'OPS'):
                continue
            combo = page._op_widget() if hasattr(page, '_op_widget') else None
            ops = [combo.itemText(i) for i in range(combo.count())] if combo is not None else list(page.OPS)
            hints = getattr(page, 'OP_HINTS', {})
            for op in ops:
                entries.append((
                    'op', f'{op}', page.title, hints.get(op, page.title),
                    lambda p=page.title, o=op: self.main.goto_feature(p, o),
                ))
        return entries

    def _refresh(self):
        q = self.search_edit.text().strip().casefold()
        self.listw.clear()
        ink = self.main.theme.INK
        matches = []
        for idx, (kind, title, cat, hint, cb) in enumerate(self._items):
            sc = search_utils.score_match(q, title, cat, hint) if q else 1
            if sc <= 0:
                continue
            freq = self._recent_freq.get((cat if kind == 'op' else title, title if kind == 'op' else ''), 0)
            boost = min(20, freq * 2) if kind != 'action' else 5
            matches.append((sc + boost, -idx, kind, title, cat, hint, cb))
        if q:
            matches.sort(reverse=True)
        for _score, _neg, kind, title, cat, hint, cb in matches[:80]:
            icon_name = icons.NAV_ICONS.get(title if kind == 'page' else cat, 'command')
            text = f'{title}    [{cat}]' + (f'  —  {hint}' if hint and hint != cat else '')
            it = QListWidgetItem(icons.get_icon(icon_name, 18, ink), text)
            it.setData(Qt.UserRole, cb)
            self.listw.addItem(it)
        if self.listw.count() > 0:
            self.listw.setCurrentRow(0)

    def showEvent(self, event):
        super().showEvent(event)
        motion.fade_in(self, duration=140, start_opacity=0.65)

    def _activate(self, item: QListWidgetItem):
        if item is None:
            return
        cb = item.data(Qt.UserRole)
        self.accept()
        if callable(cb):
            cb()

    def eventFilter(self, obj, event):
        if obj is self.search_edit and event.type() == QEvent.KeyPress:
            key = event.key()
            if key in (Qt.Key_Down, Qt.Key_Up) and self.listw.count() > 0:
                cur = self.listw.currentRow()
                nxt = (cur + 1) % self.listw.count() if key == Qt.Key_Down else (cur - 1) % self.listw.count()
                self.listw.setCurrentRow(nxt)
                return True
            if key in (Qt.Key_Return, Qt.Key_Enter):
                self._activate(self.listw.currentItem())
                return True
        return super().eventFilter(obj, event)
