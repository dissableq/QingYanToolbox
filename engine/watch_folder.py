# -*- coding: utf-8 -*-
"""文件夹自动监控处理（Watch Folder，纯离线轻量轮询）。"""
from __future__ import annotations

import logging
import os
import threading
from typing import Callable, Iterable, Optional

_LOG = logging.getLogger('qingyan.watch_folder')

_SKIP_DIR_NAMES = frozenset({'_转换结果', '_AI结果', '备份', '__pycache__'})
_SKIP_SUFFIXES = ('.qingyanbak', '.tmp', '.part', '.crdownload', '.partial')


class WatchFolderService:
    """轻量线程安全目录监控器：检测到新文件落盘稳定后自动触发处理回调。"""

    def __init__(
        self,
        watch_dir: str,
        on_new_file: Callable[[str], None],
        poll_interval_sec: float = 2.0,
        extensions: Optional[Iterable[str]] = None,
    ):
        self.watch_dir = os.path.abspath(watch_dir)
        self.on_new_file = on_new_file
        self.poll_interval_sec = max(0.1, float(poll_interval_sec))
        self.extensions = {
            ('.' + e.lower().lstrip('.')) for e in (extensions or ()) if str(e).strip()
        } or None

        self._seen: dict[str, tuple[int, int]] = {}
        self._processed: dict[str, tuple[int, int]] = {}
        self._initialized = False
        self._stop = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._lock = threading.Lock()
        self._lifecycle_lock = threading.Lock()

    def _is_eligible(self, name: str) -> bool:
        low = name.lower()
        if name.startswith('.qingyan_') or name.startswith('~$'):
            return False
        if low.endswith(_SKIP_SUFFIXES):
            return False
        if self.extensions is not None:
            ext = os.path.splitext(low)[1]
            if ext not in self.extensions:
                return False
        return True

    def scan_once(self, trigger_existing: bool = False) -> list[str]:
        """执行一次单轮扫描；返回本轮新触发处理的文件列表。"""
        triggered: list[str] = []
        if not os.path.isdir(self.watch_dir):
            return triggered

        current: dict[str, tuple[int, int]] = {}
        try:
            with os.scandir(self.watch_dir) as it:
                for entry in it:
                    if entry.name in _SKIP_DIR_NAMES or not self._is_eligible(entry.name):
                        continue
                    try:
                        if not entry.is_file():
                            continue
                        st = entry.stat()
                        current[os.path.abspath(entry.path)] = (st.st_size, st.st_mtime_ns)
                    except OSError:
                        continue
        except OSError as exc:
            _LOG.warning('扫描监控目录失败 (%s): %s', self.watch_dir, exc)
            return triggered

        with self._lock:
            if not self._initialized and not trigger_existing:
                # 首次扫描默认记录基线（包括初始为空目录的场景，避免首个真实新文件被误吞为基线）
                self._initialized = True
                if current:
                    self._seen = dict(current)
                    self._processed = dict(current)
                return triggered
            self._initialized = True

            for path, sig in current.items():
                if self._processed.get(path) == sig:
                    continue
                prev = self._seen.get(path)
                if prev is not None and prev == sig:
                    # 连续两轮大小与修改时间未变，视为写入完成（若文件后续被再次修改，sig 变化将重新触发）
                    self._processed[path] = sig
                    triggered.append(path)
                else:
                    self._seen[path] = sig

            # 清理已移走的文件记录
            stale = [p for p in self._seen if p not in current]
            for p in stale:
                self._seen.pop(p, None)
                self._processed.pop(p, None)

        for path in triggered:
            try:
                self.on_new_file(path)
            except Exception as exc:
                _LOG.warning('监控任务处理文件失败 (%s): %s', path, exc)
        return triggered

    def is_running(self) -> bool:
        with self._lifecycle_lock:
            return bool(self._thread and self._thread.is_alive())

    def start(self) -> None:
        with self._lifecycle_lock:
            if self._thread and self._thread.is_alive():
                return
            self._stop.clear()
            self.scan_once(trigger_existing=False)

            def _loop():
                while not self._stop.wait(self.poll_interval_sec):
                    self.scan_once(trigger_existing=True)

            self._thread = threading.Thread(target=_loop, name='QingYanWatchFolder', daemon=True)
            self._thread.start()

    def stop(self, timeout: float = 2.0) -> None:
        with self._lifecycle_lock:
            self._stop.set()
            th = self._thread
            self._thread = None
        if th and th.is_alive() and th is not threading.current_thread():
            th.join(timeout=timeout)
