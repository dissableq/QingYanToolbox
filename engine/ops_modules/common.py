# -*- coding: utf-8 -*-
"""高级处理引擎共享路径、备份与 Zip 校验工具。"""
from __future__ import annotations

import os
import time
import zipfile

from engine.safety import backup_file


def _replace(tmp: str, dst: str, attempts: int = 6) -> None:
    """带重试的原子替换。

    Windows 上目标文件刚被本进程/杀软/索引器碰过时, os.replace 会瞬时抛
    [WinError 5] 拒绝访问, 隔几十毫秒再试就过了。不重试的话用户会看到
    "处理失败", 而临时文件已经写好, 只是没换上去。
    """
    last = None
    for i in range(attempts):
        try:
            os.replace(tmp, dst)
            return
        except PermissionError as e:
            last = e
            time.sleep(0.05 * (i + 1))
    if last is not None:
        raise last


def _uniq_out(p: str) -> str:
    """输出文件名冲突时追加 (1)(2), 避免静默覆盖已有文件。"""
    if not os.path.exists(p):
        return p
    b, e = os.path.splitext(p)
    k = 1
    while os.path.exists(f'{b}({k}){e}'):
        k += 1
    return f'{b}({k}){e}'


def _bak(path: str) -> str:
    """就地修改前备份, 返回本次使用的备份路径。

    旧实现是"备份已存在就复用", 导致对同一文件连续处理两次时, 第二次的撤销会
    退回到第一次操作之前(而非本次操作之前), 第一次的撤销也同时失效。
    这里每次都重新备份, 保证撤销精确回退一步。
    """
    return backup_file(path)


def _out(path: str, options: dict, tag: str):
    """输出路径: out_dir 指定则输出到输出目录; 否则就地(先备份)。"""
    out_dir = options.get('out_dir')
    base, ext = os.path.splitext(os.path.basename(path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
        out = os.path.abspath(os.path.join(out_dir, base + tag + ext))
        return _uniq_out(out), []
    bak = _bak(path)
    return os.path.abspath(path), [{'src': bak, 'dst': path, 'kind': 'restore'}]


def _drop_bak(undo: list):
    """撤销 _out 刚做的备份。

    _out 是"先备份再改", 但改之前的判断可能得出 skipped / fail —— 那种情况
    下 .qingyanbak 就是纯垃圾文件 (早期 pptx 无宏、坏包两份都留下)。
    """
    for u in undo or []:
        src = (u or {}).get('src') or ''
        if src and os.path.exists(src):
            try:
                os.remove(src)
            except OSError:
                pass
    return []


def _zip_ok(path: str) -> bool:
    """能当 zip 打开才算有效的 Office 文件。"""
    try:
        with zipfile.ZipFile(path) as z:
            z.namelist()
        return True
    except (zipfile.BadZipFile, OSError):
        return False
