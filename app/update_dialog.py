# -*- coding: utf-8 -*-
"""检查更新对话框：自动按网络环境选择直连 GitHub 或国内公益加速代理。"""
from __future__ import annotations

import os
import sys
import webbrowser
from typing import Optional

from PySide6.QtCore import Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from app import icons
from app.design import repolish
from engine import update_ops
from engine.store import ParamStore

_MODE_ITEMS = (
    ('auto', '自动选择（推荐：按网络环境智能切换直连 / 国内公益代理）'),
    ('direct', '仅直连 GitHub（遵循系统代理）'),
    ('proxy', '优先国内公益 GitHub 加速代理'),
    ('custom', '自定义加速镜像前缀或本地代理'),
)


def _format_bytes(num: float) -> str:
    n = float(max(0.0, num))
    if n < 1024.0:
        return f'{int(n)} B'
    if n < 1024.0 * 1024.0:
        return f'{n / 1024.0:.1f} KB'
    return f'{n / (1024.0 * 1024.0):.2f} MB'


def _open_local(path: str) -> None:
    if not path or not os.path.exists(path):
        return
    if sys.platform == 'win32':
        os.startfile(path)
    else:
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))


_DETACHED_WORKERS: set = set()


def _retire_worker(worker, timeout_ms: int = 1500) -> None:
    """Safely stop a QThread without aborting if a slow socket outlives the dialog."""
    if worker is None:
        return
    try:
        worker.cancel()
    except Exception:
        pass
    for sig_name in ('ready', 'failed', 'progress'):
        sig = getattr(worker, sig_name, None)
        if sig is not None:
            try:
                sig.disconnect()
            except Exception:
                pass
    try:
        running = worker.isRunning()
    except RuntimeError:
        return
    if not running:
        worker.deleteLater()
        return
    if worker.wait(timeout_ms):
        worker.deleteLater()
        return
    worker.setParent(None)
    _DETACHED_WORKERS.add(worker)
    worker.finished.connect(lambda _w=worker: (_DETACHED_WORKERS.discard(_w), _w.deleteLater()))


class _CheckUpdateWorker(QThread):
    ready = Signal(dict)
    failed = Signal(str)

    def __init__(self, current_version: str, mode: str, custom_proxy: str, parent=None):
        super().__init__(parent)
        self._current_version = current_version
        self._mode = mode
        self._custom_proxy = custom_proxy
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        try:
            res = update_ops.check_for_updates(
                self._current_version,
                mode=self._mode,
                custom_proxy=self._custom_proxy,
                cancel=lambda: self._cancelled,
            )
            if not self._cancelled:
                self.ready.emit(res)
        except Exception as exc:
            if not self._cancelled:
                self.failed.emit(str(exc))


class _DownloadUpdateWorker(QThread):
    progress = Signal(int, int, float)
    ready = Signal(dict)
    failed = Signal(str)

    def __init__(self, official_url: str, dest_path: str, route: dict,
                 fallback_routes: list[dict], expected_sha256: str = '', parent=None):
        super().__init__(parent)
        self._official_url = official_url
        self._dest_path = dest_path
        self._route = route
        self._fallback_routes = fallback_routes
        self._expected_sha256 = expected_sha256
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        try:
            res = update_ops.download_release_asset(
                self._official_url,
                self._dest_path,
                self._route,
                fallback_routes=self._fallback_routes,
                expected_sha256=self._expected_sha256,
                progress=self.progress.emit,
                cancel=lambda: self._cancelled,
            )
            if not self._cancelled:
                self.ready.emit(res)
        except Exception as exc:
            if not self._cancelled:
                self.failed.emit(str(exc))


class UpdateDialog(QDialog):
    """青雁批量工具箱手动检查更新窗口（默认零联网，按需触发）。"""

    def __init__(self, parent=None, auto_check: bool = True):
        super().__init__(parent)
        self.main = parent
        self.current_version = str(getattr(parent, 'APP_VERSION', '5.13.0') or '5.13.0')
        self._theme = getattr(parent, 'theme', None)
        self._check_worker: Optional[_CheckUpdateWorker] = None
        self._dl_worker: Optional[_DownloadUpdateWorker] = None
        self._result: Optional[dict] = None
        self._downloaded_path: str = ''

        self.setWindowTitle('检查更新 — 青雁批量工具箱')
        self.resize(680, 520)
        self.setMinimumSize(580, 440)

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(12)

        # ------------------------------------------------ 状态卡片
        status_card = QFrame()
        status_card.setProperty('surfaceCard', True)
        sc_l = QVBoxLayout(status_card)
        sc_l.setContentsMargins(18, 14, 18, 14)
        sc_l.setSpacing(6)

        hdr_row = QHBoxLayout()
        hdr_row.setSpacing(10)
        self.ver_pill = QLabel(f'当前 v{self.current_version.lstrip("vV")}')
        self.ver_pill.setProperty('role', 'accentTag')
        self.status_title = QLabel('准备检查更新')
        self.status_title.setProperty('role', 'section')
        hdr_row.addWidget(self.ver_pill)
        hdr_row.addWidget(self.status_title, 1)
        sc_l.addLayout(hdr_row)

        self.route_lbl = QLabel('仅在您主动点击检查时联网查询公开 Release，不上传任何本机文件。')
        self.route_lbl.setProperty('role', 'muted')
        self.route_lbl.setWordWrap(True)
        sc_l.addWidget(self.route_lbl)
        root.addWidget(status_card)

        # ------------------------------------------------ 网络通道卡片
        net_card = QFrame()
        net_card.setProperty('subtleCard', True)
        nc_l = QVBoxLayout(net_card)
        nc_l.setContentsMargins(16, 12, 16, 12)
        nc_l.setSpacing(8)

        form = QFormLayout()
        form.setSpacing(8)
        self.mode_combo = QComboBox()
        for key, label in _MODE_ITEMS:
            self.mode_combo.addItem(label, key)

        proxy_row = QHBoxLayout()
        proxy_row.setSpacing(8)
        self.custom_proxy_edit = QLineEdit()
        self.custom_proxy_edit.setClearButtonEnabled(True)
        self.custom_proxy_edit.setPlaceholderText('可选：如 https://gh-proxy.com/ 或 http://127.0.0.1:7890')
        self.recheck_btn = QPushButton('重新检查')
        self.recheck_btn.setCursor(Qt.PointingHandCursor)
        if self._theme is not None:
            self.recheck_btn.setIcon(icons.get_icon('refresh', 14, self._theme.INK))
        proxy_row.addWidget(self.custom_proxy_edit, 1)
        proxy_row.addWidget(self.recheck_btn)

        form.addRow('连接方式：', self.mode_combo)
        form.addRow('自定义代理：', proxy_row)
        nc_l.addLayout(form)

        builtin_names = ' / '.join(name for name, _prefix in update_ops.BUILTIN_GITHUB_PROXIES[:4])
        self.proxy_hint_lbl = QLabel(
            f'内置国内公益加速：{builtin_names} 等（仅用于只读拉取公开版本与安装包，下载后自动校验 SHA-256）。'
        )
        self.proxy_hint_lbl.setProperty('role', 'muted')
        self.proxy_hint_lbl.setWordWrap(True)
        nc_l.addWidget(self.proxy_hint_lbl)
        root.addWidget(net_card)

        # ------------------------------------------------ 更新说明 / 诊断信息
        notes_lbl = QLabel('版本说明：')
        notes_lbl.setProperty('role', 'section')
        root.addWidget(notes_lbl)

        self.notes_view = QPlainTextEdit()
        self.notes_view.setReadOnly(True)
        self.notes_view.setPlaceholderText('点击「重新检查」获取最新版本发布说明与网络通道探测结果…')
        root.addWidget(self.notes_view, 1)

        # ------------------------------------------------ 下载进度条
        self.dl_bar_box = QWidget(self)
        dl_l = QHBoxLayout(self.dl_bar_box)
        dl_l.setContentsMargins(0, 0, 0, 0)
        dl_l.setSpacing(10)
        self.dl_progress = QProgressBar()
        self.dl_progress.setRange(0, 100)
        self.dl_progress.setMaximumHeight(12)
        self.dl_info_lbl = QLabel('')
        self.dl_info_lbl.setProperty('role', 'muted')
        self.dl_cancel_btn = QPushButton('取消下载')
        self.dl_cancel_btn.setCursor(Qt.PointingHandCursor)
        self.dl_cancel_btn.clicked.connect(self._cancel_download)
        dl_l.addWidget(self.dl_progress, 1)
        dl_l.addWidget(self.dl_info_lbl)
        dl_l.addWidget(self.dl_cancel_btn)
        root.addWidget(self.dl_bar_box)
        self.dl_bar_box.setVisible(False)

        # ------------------------------------------------ 底部动作条
        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.open_page_btn = QPushButton('打开 GitHub 发布页')
        self.open_page_btn.setCursor(Qt.PointingHandCursor)
        self.open_page_btn.clicked.connect(self._open_release_page)

        self.dl_portable_btn = QPushButton('下载便携版 (.zip)')
        self.dl_portable_btn.setCursor(Qt.PointingHandCursor)
        self.dl_portable_btn.setEnabled(False)
        self.dl_portable_btn.clicked.connect(lambda: self._start_download('portable'))

        self.dl_setup_btn = QPushButton('下载安装包 (.exe)')
        self.dl_setup_btn.setProperty('accent', True)
        self.dl_setup_btn.setCursor(Qt.PointingHandCursor)
        self.dl_setup_btn.setEnabled(False)
        self.dl_setup_btn.clicked.connect(lambda: self._start_download('setup'))

        self.open_dl_btn = QPushButton('打开下载目录')
        self.open_dl_btn.setCursor(Qt.PointingHandCursor)
        self.open_dl_btn.clicked.connect(self._open_downloaded)

        self.close_btn = QPushButton('关闭')
        self.close_btn.clicked.connect(self.close)

        btn_row.addWidget(self.open_page_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.open_dl_btn)
        btn_row.addWidget(self.dl_portable_btn)
        btn_row.addWidget(self.dl_setup_btn)
        btn_row.addWidget(self.close_btn)
        root.addLayout(btn_row)
        self.open_dl_btn.setVisible(False)

        self._load_config()
        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        self.custom_proxy_edit.editingFinished.connect(self._save_config)
        self.recheck_btn.clicked.connect(self._start_check)
        self._sync_custom_hint()

        if auto_check:
            QTimer.singleShot(0, self._start_check)

    def _load_config(self) -> None:
        try:
            cfg = ParamStore().load_update_config()
        except Exception:
            cfg = {'mode': 'auto', 'custom_proxy': ''}
        mode = cfg.get('mode', 'auto')
        idx = self.mode_combo.findData(mode)
        if idx >= 0:
            self.mode_combo.setCurrentIndex(idx)
        self.custom_proxy_edit.setText(cfg.get('custom_proxy', ''))

    def _current_mode(self) -> str:
        return str(self.mode_combo.currentData() or 'auto')

    def _save_config(self) -> None:
        try:
            ParamStore().save_update_config({
                'mode': self._current_mode(),
                'custom_proxy': self.custom_proxy_edit.text().strip(),
            })
        except Exception:
            pass

    def _sync_custom_hint(self) -> None:
        mode = self._current_mode()
        if mode == 'direct':
            self.custom_proxy_edit.setPlaceholderText('当前为仅直连 GitHub 模式（遵循系统代理）')
            self.custom_proxy_edit.setEnabled(False)
        elif mode == 'custom':
            self.custom_proxy_edit.setPlaceholderText('必填：如 https://gh-proxy.com/ 或 http://127.0.0.1:7890')
            self.custom_proxy_edit.setEnabled(True)
        else:
            self.custom_proxy_edit.setPlaceholderText('可选：如 https://gh-proxy.com/ 或 http://127.0.0.1:7890')
            self.custom_proxy_edit.setEnabled(True)

    def _on_mode_changed(self) -> None:
        self._sync_custom_hint()
        self._save_config()

    def _set_checking_busy(self, busy: bool) -> None:
        self.recheck_btn.setEnabled(not busy)
        self.mode_combo.setEnabled(not busy)
        self.custom_proxy_edit.setEnabled(not busy and self._current_mode() != 'direct')
        if busy:
            self.dl_setup_btn.setEnabled(False)
            self.dl_portable_btn.setEnabled(False)

    def _start_check(self) -> None:
        if self._dl_worker is not None and self._dl_worker.isRunning():
            return
        if self._check_worker is not None and self._check_worker.isRunning():
            return
        mode = self._current_mode()
        custom_proxy = self.custom_proxy_edit.text().strip()
        if mode == 'custom' and not custom_proxy:
            QMessageBox.information(self, '检查更新', '请先填写自定义代理或加速镜像地址。')
            self.custom_proxy_edit.setFocus()
            return
        self._save_config()
        self._result = None
        self.open_dl_btn.setVisible(False)
        self.status_title.setText('正在自动检测网络环境并检查更新…')
        self.route_lbl.setText('并发探测 GitHub 直连与国内公益加速节点中，请稍候…')
        self._set_checking_busy(True)

        worker = _CheckUpdateWorker(self.current_version, mode, custom_proxy, self)
        self._check_worker = worker
        worker.ready.connect(self._on_check_ready)
        worker.failed.connect(self._on_check_failed)
        worker.start()

    def _on_check_ready(self, res: dict) -> None:
        w = self._check_worker
        self._check_worker = None
        if w is not None:
            w.deleteLater()
        self._set_checking_busy(False)
        self._apply_check_result(res)

    def _apply_check_result(self, res: dict) -> None:
        self._result = res
        route = res.get('route') or {}
        r_label = route.get('label') or '未知通道'
        r_ms = route.get('latency_ms')
        ms_txt = f'（{r_ms} ms）' if r_ms else ''
        mode_map = {'auto': '自动选择', 'direct': '仅直连', 'proxy': '公益代理优先', 'custom': '自定义通道'}
        m_txt = mode_map.get(res.get('mode', 'auto'), '自动选择')
        if route.get('kind') == 'mirror' and res.get('mode') == 'auto':
            tip = '（已自动切换至国内公益加速）'
        elif route.get('kind') == 'direct' and res.get('mode') == 'auto':
            tip = '（直连可用，优先使用官方通道）'
        else:
            tip = ''
        self.route_lbl.setText(f'网络通道：{m_txt} -> {r_label}{ms_txt}{tip}')

        latest = res.get('latest_version') or ''
        has_update = bool(res.get('has_update'))
        pub = (res.get('published_at') or '')[:10]
        if has_update:
            self.status_title.setText(f'发现新版本 v{latest}' + (f'（发布于 {pub}）' if pub else ''))
            assets = res.get('assets') or {}
            self.dl_setup_btn.setEnabled(bool(assets.get('setup')))
            self.dl_portable_btn.setEnabled(bool(assets.get('portable')))
            self.dl_setup_btn.setProperty('accent', True)
            repolish(self.dl_setup_btn)
        else:
            self.status_title.setText(f'当前已是最新版本 v{res.get("current_version", "")}' + (f'（最新 v{latest}）' if latest else ''))
            self.dl_setup_btn.setEnabled(bool(res.get('assets', {}).get('setup')))
            self.dl_portable_btn.setEnabled(bool(res.get('assets', {}).get('portable')))

        notes = res.get('notes_text') or '（暂无详细更新说明）'
        attempts = res.get('attempts') or []
        if attempts:
            diag_lines = [
                f"  - {a['label']}: {'可用 ' + str(a['latency_ms']) + 'ms' if a['ok'] else '失败 (' + (a['error'] or '不可达') + ')'}"
                for a in attempts
            ]
            notes = notes + '\n\n---\n本次通道探测：\n' + '\n'.join(diag_lines)
        self.notes_view.setPlainText(notes)

    def _on_check_failed(self, msg: str) -> None:
        w = self._check_worker
        self._check_worker = None
        if w is not None:
            w.deleteLater()
        self._set_checking_busy(False)
        self.status_title.setText('检查更新失败')
        self.route_lbl.setText('未能连接 GitHub 或任何内置国内公益加速节点。')
        self.notes_view.setPlainText(
            f'错误详情：\n{msg}\n\n'
            '建议：\n'
            '1. 确认本机网络已连接；\n'
            '2. 可切换为「优先国内公益 GitHub 加速代理」或填写可用的自定义代理地址后重试。'
        )

    def _open_release_page(self) -> None:
        url = (self._result or {}).get('release_url') or update_ops.RELEASES_PAGE_URL
        try:
            webbrowser.open(url)
        except Exception as exc:
            QMessageBox.warning(self, '打开发布页', str(exc))

    def _start_download(self, asset_key: str) -> None:
        if not self._result:
            return
        if self._dl_worker is not None and self._dl_worker.isRunning():
            return
        asset = (self._result.get('assets') or {}).get(asset_key)
        if not asset:
            return
        default_dir = os.path.join(os.path.expanduser('~'), 'Downloads')
        if not os.path.isdir(default_dir):
            default_dir = os.path.expanduser('~')
        default_path = os.path.join(default_dir, asset['filename'])
        flt = '安装包 (*.exe)' if asset_key == 'setup' else '压缩包 (*.zip)'
        dest, _ = QFileDialog.getSaveFileName(self, '保存更新文件', default_path, flt)
        if not dest:
            return

        self._downloaded_path = ''
        self.open_dl_btn.setVisible(False)
        self.dl_bar_box.setVisible(True)
        self.dl_progress.setRange(0, 100)
        self.dl_progress.setValue(0)
        self.dl_info_lbl.setText('准备下载…')
        self.dl_setup_btn.setEnabled(False)
        self.dl_portable_btn.setEnabled(False)
        self.recheck_btn.setEnabled(False)
        self.dl_cancel_btn.setEnabled(True)

        worker = _DownloadUpdateWorker(
            asset['official_url'],
            dest,
            self._result['route'],
            self._result.get('fallback_routes') or [],
            expected_sha256=asset.get('sha256', ''),
            parent=self,
        )
        self._dl_worker = worker
        worker.progress.connect(self._on_download_progress)
        worker.ready.connect(self._on_download_ready)
        worker.failed.connect(self._on_download_failed)
        worker.start()

    def _on_download_progress(self, done: int, total: int, speed_bps: float) -> None:
        if total > 0:
            pct = max(0, min(100, int(round(done * 100.0 / total))))
            self.dl_progress.setRange(0, 100)
            self.dl_progress.setValue(pct)
            self.dl_info_lbl.setText(f'{pct}% · {_format_bytes(done)} / {_format_bytes(total)} · {_format_bytes(speed_bps)}/s')
        else:
            self.dl_progress.setRange(0, 0)
            self.dl_info_lbl.setText(f'{_format_bytes(done)} · {_format_bytes(speed_bps)}/s')

    def _on_download_ready(self, res: dict) -> None:
        w = self._dl_worker
        self._dl_worker = None
        if w is not None:
            w.deleteLater()
        assets = (self._result or {}).get('assets') or {}
        self.recheck_btn.setEnabled(True)
        self.dl_setup_btn.setEnabled(bool(assets.get('setup')))
        self.dl_portable_btn.setEnabled(bool(assets.get('portable')))
        self.dl_cancel_btn.setEnabled(False)
        self.dl_progress.setRange(0, 100)
        self.dl_progress.setValue(100)
        self._downloaded_path = res['path']
        self.open_dl_btn.setVisible(True)
        sha_txt = 'SHA-256 校验通过' if res.get('verified') else '已下载（发布页未提供校验清单）'
        self.dl_info_lbl.setText(f'完成 · {sha_txt}')
        self.status_title.setText('更新文件下载完成')
        QMessageBox.information(
            self,
            '下载完成',
            f'已保存到：\n{res["path"]}\n\n通道：{res.get("route_label", "")}\n状态：{sha_txt}',
        )

    def _on_download_failed(self, msg: str) -> None:
        w = self._dl_worker
        self._dl_worker = None
        if w is not None:
            w.deleteLater()
        assets = (self._result or {}).get('assets') or {}
        self.recheck_btn.setEnabled(True)
        self.dl_setup_btn.setEnabled(bool(assets.get('setup')))
        self.dl_portable_btn.setEnabled(bool(assets.get('portable')))
        self.dl_cancel_btn.setEnabled(False)
        self.dl_progress.setRange(0, 100)
        self.dl_progress.setValue(0)
        self.dl_info_lbl.setText('已取消' if '已取消下载' in msg else '下载失败')
        if '已取消下载' not in msg:
            QMessageBox.warning(self, '下载更新失败', msg)

    def _cancel_download(self) -> None:
        if self._dl_worker is not None and self._dl_worker.isRunning():
            self._dl_worker.cancel()
            self.dl_info_lbl.setText('正在取消…')

    def _open_downloaded(self) -> None:
        if not self._downloaded_path:
            return
        d = os.path.dirname(os.path.abspath(self._downloaded_path))
        _open_local(d if os.path.isdir(d) else self._downloaded_path)

    def _stop_workers(self) -> None:
        for w in (self._check_worker, self._dl_worker):
            _retire_worker(w, timeout_ms=1500)
        self._check_worker = None
        self._dl_worker = None

    def closeEvent(self, event) -> None:
        self._stop_workers()
        super().closeEvent(event)

    def done(self, result) -> None:
        self._stop_workers()
        super().done(result)
