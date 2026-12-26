# -*- coding: utf-8 -*-
"""Shared UI helper utilities (cross-platform opener, byte formatting, QThread retirement, PIL bridge)."""
from __future__ import annotations

import os
import subprocess
import sys

_RETIRED_THREADS: set = set()


def format_bytes(num: float) -> str:
    """Format a byte count into a compact human-readable string."""
    n = float(max(0.0, num or 0.0))
    if n < 1024.0:
        return f'{int(n)} B'
    if n < 1024.0 * 1024.0:
        return f'{n / 1024.0:.1f} KB'
    if n < 1024.0 * 1024.0 * 1024.0:
        return f'{n / (1024.0 * 1024.0):.2f} MB'
    return f'{n / (1024.0 * 1024.0 * 1024.0):.2f} GB'


def open_local_path(path: str, parent=None, app_name: str = '青雁批量工具箱',
                    ensure_dir: bool = False, show_error: bool = True) -> bool:
    """Open a local file or folder across Windows/macOS/Linux safely."""
    target = str(path or '').strip()
    if not target:
        return False
    try:
        if ensure_dir:
            os.makedirs(target, exist_ok=True)
        if not os.path.exists(target):
            if show_error and parent is not None:
                from PySide6.QtWidgets import QMessageBox
                QMessageBox.warning(parent, app_name, f'路径不存在：{target}')
            return False
        if sys.platform == 'win32':
            os.startfile(target)
            return True
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        if QDesktopServices.openUrl(QUrl.fromLocalFile(target)):
            return True
        opener = 'open' if sys.platform == 'darwin' else 'xdg-open'
        subprocess.Popen([opener, target], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except Exception as exc:
        if show_error and parent is not None:
            try:
                from PySide6.QtWidgets import QMessageBox
                QMessageBox.warning(parent, app_name, f'打开失败：{target}\n{exc}')
            except Exception:
                pass
        return False


def pil_to_qpixmap(im):
    """Convert a PIL Image cleanly into a detached QPixmap."""
    from PySide6.QtGui import QImage, QPixmap

    rgba = im.convert('RGBA')
    data = rgba.tobytes('raw', 'RGBA')
    qimg = QImage(data, rgba.width, rgba.height, rgba.width * 4, QImage.Format_RGBA8888).copy()
    return QPixmap.fromImage(qimg)


def retire_qthread(worker, timeout_ms: int = 1500, disconnect_signals: tuple = ()) -> bool:
    """Safely request cancellation, wait briefly, and detach a slow QThread to avoid Qt abort."""
    if worker is None:
        return True
    try:
        if hasattr(worker, 'cancel'):
            worker.cancel()
    except Exception:
        pass
    for sig_name in disconnect_signals:
        sig = getattr(worker, sig_name, None)
        if sig is not None:
            try:
                sig.disconnect()
            except Exception:
                pass
    try:
        running = worker.isRunning()
    except RuntimeError:
        return True
    if not running:
        try:
            worker.deleteLater()
        except Exception:
            pass
        return True
    if worker.wait(timeout_ms):
        try:
            worker.deleteLater()
        except Exception:
            pass
        return True
    try:
        worker.setParent(None)
    except Exception:
        pass
    _RETIRED_THREADS.add(worker)
    try:
        worker.finished.connect(lambda _w=worker: (_RETIRED_THREADS.discard(_w), _w.deleteLater()))
    except Exception:
        pass
    return False
