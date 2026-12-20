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
        self._processed: set[str] = set()
        self._stop = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._lock = threading.Lock()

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
            if not self._seen and not trigger_existing and current:
                # 首次扫描默认记录基线，避免误把历史文件全量重跑
                self._seen = dict(current)
                self._processed.update(current.keys())
                return triggered

            for path, sig in current.items():
                if path in self._processed:
                    continue
                prev = self._seen.get(path)
                if prev is not None and prev == sig:
                    # 连续两轮大小与修改时间未变，视为写入完成
                    self._processed.add(path)
                    triggered.append(path)
                else:
                    self._seen[path] = sig

            # 清理已移走的文件记录
            stale = [p for p in self._seen if p not in current]
            for p in stale:
                self._seen.pop(p, None)
                self._processed.discard(p)

        for path in triggered:
            try:
                self.on_new_file(path)
            except Exception as exc:
                _LOG.warning('监控任务处理文件失败 (%s): %s', path, exc)
        return triggered

    def start(self) -> None:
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
        self._stop.set()
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=timeout)
        self._thread = None
