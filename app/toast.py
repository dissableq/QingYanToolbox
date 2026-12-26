# -*- coding: utf-8 -*-
"""Non-blocking Porcelain & Ink floating Toast notification overlay."""
from __future__ import annotations

from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel

from app import icons, motion


class ToastHost(QFrame):
    """Floating bottom-right pill overlay anchored inside MainWindow."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setObjectName('toastPill')
        self.setProperty('tone', 'info')
        self.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)

        row = QHBoxLayout(self)
        row.setContentsMargins(14, 9, 14, 9)
        row.setSpacing(8)

        self._icon_lbl = QLabel()
        self._icon_lbl.setFixedSize(16, 16)
        self._icon_lbl.setAlignment(Qt.AlignCenter)
        row.addWidget(self._icon_lbl)

        self._text_lbl = QLabel('')
        self._text_lbl.setProperty('role', 'toastText')
        self._text_lbl.setWordWrap(False)
        row.addWidget(self._text_lbl)

        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)
        self._tone = 'info'
        self.hide()

    def text(self) -> str:
        return self._text_lbl.text()

    def _icon_for(self, tone: str, th):
        if tone == 'ok':
            return 'status_ok', th.OKC
        if tone == 'warn':
            return 'status_warn', th.WARNC
        if tone == 'fail':
            return 'status_fail', th.FAILC
        return 'brand', th.ACCENT_BRIGHT

    def refresh_theme(self, th) -> None:
        if th is None:
            return
        name, color = self._icon_for(self._tone, th)
        self._icon_lbl.setPixmap(icons.get_icon_pixmap(name, 15, color))
        motion.apply_soft_shadow(self, dark=(th.mode == 'dark'), blur=20, y_offset=4)

    def show_message(self, text: str, tone: str = 'info',
                     duration_ms: int = 2400, theme=None) -> None:
        msg = (text or '').strip()
        if not msg:
            return
        th = theme or getattr(self.parent(), 'theme', None)
        self._tone = tone if tone in ('info', 'ok', 'warn', 'fail') else 'info'
        self._text_lbl.setText(msg)
        self.setProperty('tone', self._tone)
        if th is not None:
            self.refresh_theme(th)
        from app.design import repolish
        repolish(self)
        self.adjustSize()
        self.reposition()
        self.show()
        self.raise_()
        if motion.animations_enabled():
            motion.fade_in(self, duration=150, start_opacity=0.25)
            if th is not None:
                QTimer.singleShot(180, lambda _th=th: self.isVisible() and motion.apply_soft_shadow(self, dark=(_th.mode == 'dark'), blur=20, y_offset=4))
        self._timer.start(max(800, int(duration_ms)))

    def reposition(self) -> None:
        p = self.parentWidget()
        if p is None:
            return
        max_w = max(220, p.width() - 48)
        if self.width() > max_w:
            self.setFixedWidth(max_w)
        else:
            self.setMinimumWidth(0)
            self.setMaximumWidth(max_w)
            self.adjustSize()
        x = max(16, p.width() - self.width() - 22)
        y = max(68, p.height() - self.height() - 52)
        self.move(x, y)
