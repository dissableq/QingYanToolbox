# -*- coding: utf-8 -*-
"""Windows Explorer HKCU context menu integration (current user only, zero UAC)."""
from __future__ import annotations

import os
import sys

MENU_LABEL = '用青雁批量工具箱处理'
FILE_KEY = r'Software\Classes\*\shell\QingYanToolbox'
DIR_KEY = r'Software\Classes\Directory\shell\QingYanToolbox'
DIR_BG_KEY = r'Software\Classes\Directory\Background\shell\QingYanToolbox'
ALL_KEYS = (FILE_KEY, DIR_KEY, DIR_BG_KEY)


def resolve_launch_command(exe_path: str = '') -> tuple[str, str, str]:
    """Return (file_or_dir_cmd, bg_dir_cmd, icon_path) for Explorer HKCU commands."""
    if exe_path:
        target = os.path.abspath(exe_path)
        return f'"{target}" "%1"', f'"{target}" "%V"', target
    if getattr(sys, 'frozen', False):
        target = os.path.abspath(sys.executable)
        return f'"{target}" "%1"', f'"{target}" "%V"', target

    root_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    main_py = os.path.join(root_dir, 'main.py')
    py_exe = sys.executable
    pyw = os.path.join(os.path.dirname(py_exe), 'pythonw.exe')
    launcher = pyw if os.path.isfile(pyw) else py_exe
    ico = os.path.join(root_dir, 'icon.ico')
    icon_spec = ico if os.path.isfile(ico) else launcher
    return f'"{launcher}" "{main_py}" "%1"', f'"{launcher}" "{main_py}" "%V"', icon_spec


def _get_winreg(_reg=None):
    if _reg is not None:
        return _reg
    if sys.platform != 'win32':
        return None
    import winreg
    return winreg


def _extract_command_executable(cmd: str) -> str:
    s = str(cmd or '').strip()
    if not s:
        return ''
    if s.startswith('"'):
        end = s.find('"', 1)
        if end > 1:
            return s[1:end]
    return s.split(None, 1)[0]


def is_context_menu_enabled(_reg=None) -> bool:
    """Return True when the HKCU Explorer menu entries are registered (and target exists on Windows)."""
    reg = _get_winreg(_reg)
    if reg is None:
        return False
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, FILE_KEY + r'\command') as key:
            val, _ = reg.QueryValueEx(key, '')
            cmd = str(val or '').strip()
            if not cmd:
                return False
            if _reg is None:
                exe = _extract_command_executable(cmd)
                return bool(exe and os.path.isfile(exe))
            return True
    except OSError:
        return False


def register_context_menu(exe_path: str = '', _reg=None) -> bool:
    """Register HKCU context menu items for files, folders, and folder background."""
    reg = _get_winreg(_reg)
    if reg is None:
        return False
    file_cmd, bg_cmd, icon_spec = resolve_launch_command(exe_path)
    mapping = (
        (FILE_KEY, file_cmd),
        (DIR_KEY, file_cmd),
        (DIR_BG_KEY, bg_cmd),
    )
    try:
        for base_key, cmd_str in mapping:
            with reg.CreateKey(reg.HKEY_CURRENT_USER, base_key) as key:
                reg.SetValueEx(key, '', 0, reg.REG_SZ, MENU_LABEL)
                reg.SetValueEx(key, 'Icon', 0, reg.REG_SZ, icon_spec)
            with reg.CreateKey(reg.HKEY_CURRENT_USER, base_key + r'\command') as ckey:
                reg.SetValueEx(ckey, '', 0, reg.REG_SZ, cmd_str)
        return True
    except OSError:
        return False


def unregister_context_menu(_reg=None) -> bool:
    """Remove HKCU context menu items cleanly."""
    reg = _get_winreg(_reg)
    if reg is None:
        return False
    ok = True
    for base_key in ALL_KEYS:
        for sub in (base_key + r'\command', base_key):
            try:
                reg.DeleteKey(reg.HKEY_CURRENT_USER, sub)
            except FileNotFoundError:
                pass
            except OSError:
                ok = False
    return ok
