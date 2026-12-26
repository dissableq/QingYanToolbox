# -*- coding: utf-8 -*-
"""Windows 10/11 DWM native dark titlebar & rounded corner helpers."""
from __future__ import annotations

import os
import sys

from PySide6.QtCore import QEvent, QObject
from PySide6.QtWidgets import QApplication, QWidget

_DWMWA_USE_IMMERSIVE_DARK_MODE = 20
_DWMWA_USE_IMMERSIVE_DARK_MODE_OLD = 19
_DWMWA_WINDOW_CORNER_PREFERENCE = 33
_DWMWCP_ROUND = 2


def apply_window_chrome(widget: QWidget | None, dark: bool) -> bool:
    """Apply Windows DWM immersive dark titlebar and subtle Win11 rounded corners."""
    if sys.platform != 'win32' or widget is None:
        return False
    if os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen':
        return False
    try:
        import ctypes
        hwnd = int(widget.winId())
        if not hwnd:
            return False
        dwmapi = ctypes.windll.dwmapi
        val = ctypes.c_int(1 if dark else 0)
        hr = dwmapi.DwmSetWindowAttribute(
            ctypes.c_void_p(hwnd),
            ctypes.c_uint(_DWMWA_USE_IMMERSIVE_DARK_MODE),
            ctypes.byref(val),
            ctypes.sizeof(val),
        )
        if hr != 0:
            hr = dwmapi.DwmSetWindowAttribute(
                ctypes.c_void_p(hwnd),
                ctypes.c_uint(_DWMWA_USE_IMMERSIVE_DARK_MODE_OLD),
                ctypes.byref(val),
                ctypes.sizeof(val),
            )
        # Best-effort rounded corners on Windows 11 (harmlessly ignored on Windows 10)
        try:
            corner = ctypes.c_int(_DWMWCP_ROUND)
            dwmapi.DwmSetWindowAttribute(
                ctypes.c_void_p(hwnd),
                ctypes.c_uint(_DWMWA_WINDOW_CORNER_PREFERENCE),
                ctypes.byref(corner),
                ctypes.sizeof(corner),
            )
        except Exception:
            pass
        return hr == 0
    except Exception:
        return False


def sync_all_windows(dark: bool) -> int:
    """Sync native DWM dark/light titlebar across all visible top-level windows."""
    if sys.platform != 'win32':
        return 0
    if os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen':
        return 0
    app = QApplication.instance()
    if app is None:
        return 0
    updated = 0
    for w in app.topLevelWidgets():
        try:
            if w is not None and w.isWindow() and w.isVisible():
                if apply_window_chrome(w, dark):
                    updated += 1
        except Exception:
            continue
    return updated


class WindowChromeFilter(QObject):
    """App-level filter that syncs native dark titlebars for every shown window/dialog."""

    def __init__(self, main_window, parent=None):
        app_inst = parent or QApplication.instance()
        super().__init__(app_inst)
        self._main = main_window

    def eventFilter(self, obj, event):
        etype = event.type()
        if etype in (QEvent.Show, QEvent.WinIdChange):
            try:
                from PySide6.QtCore import Qt
                from PySide6.QtWidgets import QMenu
                if isinstance(obj, QWidget) and obj.isWindow() and not isinstance(obj, QMenu):
                    wtype = obj.windowFlags() & Qt.WindowType_Mask
                    if wtype in (Qt.Popup, Qt.ToolTip):
                        return super().eventFilter(obj, event)
                    if obj.metaObject().className() == 'QComboBoxPrivateContainer':
                        return super().eventFilter(obj, event)
                    dark = getattr(getattr(self._main, 'theme', None), 'mode', 'light') == 'dark'
                    apply_window_chrome(obj, dark)
            except Exception:
                pass
        return super().eventFilter(obj, event)
