# -*- coding: utf-8 -*-
"""Ctrl+K global command palette for jumping across all pages, operations, and quick actions."""
from __future__ import annotations

from PySide6.QtCore import QEvent, Qt, QTimer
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
            ('action', '检查软件更新', '快捷动作', '检查 GitHub 新版本（自动选择直连或国内公益加速代理）',
             lambda: self.main.check_updates()),
            ('action', '打开扩展办公工具箱', '扩展工具', '对账合并、证照拼版、发票台账、印章增强、监控目录、批量套打、归档书签',
             lambda: self.main.open_advanced_tools(0)),
            ('action', 'Excel 两表对账 / 多表智能合并', '扩展工具', '按主键差异对比或按表头对齐合并多份 Excel',
             lambda: self.main.open_advanced_tools(0)),
            ('action', '证照 1:1 / 多票据 A4 拼版', '扩展工具', '身份证正反面真实尺寸拼版或票据网格 A4 PDF',
             lambda: self.main.open_advanced_tools(1)),
            ('action', '发票离线识别台账与重命名', '扩展工具', '离线识别增值税发票生成 Excel 台账并支持撤销重命名',
             lambda: self.main.open_advanced_tools(2)),
            ('action', 'PDF 电子印章 / 扫描件去阴影去红章', '扩展工具', '叠加透明 PNG 印章或扫描件漂白去红章',
             lambda: self.main.open_advanced_tools(3)),
            ('action', '文件夹自动监控 (Watch Folder)', '扩展工具', '后台监听目录新落盘稳定文件',
             lambda: self.main.open_advanced_tools(4)),
            ('action', 'Word + Excel 批量模板套打', '扩展工具', '保格式替换 {{列名}} 生成多份独立 Word',
             lambda: self.main.open_advanced_tools(5)),
            ('action', 'ZIP 中文乱码修复解压 / PDF 带书签合并', '扩展工具', 'GB18030 中文解压防穿越与带目录书签 PDF 合并',
             lambda: self.main.open_advanced_tools(6)),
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
            if kind == 'op':
                freq = self._recent_freq.get((cat, title), 0)
            elif kind == 'page':
                freq = sum(v for (pg, _op), v in self._recent_freq.items() if pg == title)
            else:
                freq = 0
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
        else:
            empty_it = QListWidgetItem('未找到匹配的工具或命令')
            empty_it.setFlags(Qt.NoItemFlags)
            self.listw.addItem(empty_it)

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, '_shown_once', False):
            self._shown_once = True
            motion.fade_in(self, duration=140, start_opacity=0.65)

    def _activate(self, item: QListWidgetItem):
        if item is None:
            return
        cb = item.data(Qt.UserRole)
        self.accept()
        if callable(cb):
            QTimer.singleShot(0, cb)

    def eventFilter(self, obj, event):
        if obj is self.search_edit and event.type() == QEvent.KeyPress:
            key = event.key()
            if key in (Qt.Key_Down, Qt.Key_Up, Qt.Key_PageDown, Qt.Key_PageUp, Qt.Key_Home, Qt.Key_End) and self.listw.count() > 0:
                cnt = self.listw.count()
                cur = self.listw.currentRow()
                if key == Qt.Key_Down:
                    nxt = (cur + 1) % cnt
                elif key == Qt.Key_Up:
                    nxt = (cur - 1) % cnt
                elif key == Qt.Key_PageDown:
                    nxt = min(cnt - 1, max(0, cur) + 8)
                elif key == Qt.Key_PageUp:
                    nxt = max(0, cur - 8)
                elif key == Qt.Key_Home:
                    nxt = 0
                else:
                    nxt = cnt - 1
                self.listw.setCurrentRow(nxt)
                return True
            if key in (Qt.Key_Return, Qt.Key_Enter):
                self._activate(self.listw.currentItem())
                return True
        return super().eventFilter(obj, event)
