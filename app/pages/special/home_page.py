# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 首页工作区包装类。"""
from __future__ import annotations

import os

from PySide6.QtWidgets import QWidget

from app.design import repolish


class HomePage(QWidget):
    """首页工作区容器: 拖拽分流、最近使用与收藏夹托管。"""

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self.setAcceptDrops(True)
        from app.home_workspace import build_home
        build_home(self)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        from app.home_workspace import layout_hero_cards
        layout_hero_cards(self)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            if hasattr(self, 'hero_card'):
                self.hero_card.setProperty('dragActive', True)
                repolish(self.hero_card)
            event.acceptProposedAction()

    def dragLeaveEvent(self, event):
        if hasattr(self, 'hero_card'):
            self.hero_card.setProperty('dragActive', False)
            repolish(self.hero_card)
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        if hasattr(self, 'hero_card'):
            self.hero_card.setProperty('dragActive', False)
            repolish(self.hero_card)
        paths = [u.toLocalFile() for u in event.mimeData().urls() if os.path.exists(u.toLocalFile())]
        if paths:
            from app.home_workspace import show_triage
            show_triage(self, paths)
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast(f'已识别拖入的 {len(paths)} 项，请选择下方推荐操作', tone='info')
            event.acceptProposedAction()

    def _rebuild_recent(self):
        from app.home_workspace import refresh_recent
        refresh_recent(self)

    def refresh_recent(self):
        self._rebuild_recent()

    def _rebuild_favs(self):
        from app.home_workspace import refresh_favorites
        refresh_favorites(self)

    def _toggle_fav(self, fname, tp, op, remove):
        from app.home_workspace import toggle_favorite
        toggle_favorite(self, fname, tp, op, remove)

    def _fav_menu(self, pos, btn, fname, tp, op):
        from PySide6.QtWidgets import QMenu
        menu = QMenu(self)
        favorite = self._fav.is_favorite(fname, tp)
        action = menu.addAction('取消收藏' if favorite else '加入收藏')
        action.triggered.connect(lambda: self._toggle_fav(fname, tp, op, favorite))
        menu.exec(btn.mapToGlobal(pos))
