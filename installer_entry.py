# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 安装器(由 PyInstaller 打成单文件 exe)。

为什么不直接用 Inno Setup: ISCC.exe 需从 GitHub 下载, 本机网络不可达
(InternetOpenUrl 0x80072efd)。本文件自实现等价安装流程。

安装向导(PySide6 实现, 提供常规安装体验):
  1. 欢迎页 —— 显示版本、占用空间、可选"安装后启动"
  2. 路径选择 —— 默认 %LOCALAPPDATA%\\Programs\\青雁批量工具箱, 可自选
  3. 安装前校验 —— 磁盘空间、可写性、覆盖已有安装确认
  4. 安装进度 —— 后台线程解压, 界面不卡死, 可取消
  5. 完成页 —— 建快捷方式、可立即启动

命令行(供自动化/无人值守):
    安装包.exe            # 交互式安装向导
    安装包.exe /S         # 静默安装到默认目录
    安装包.exe /S /D=路径  # 静默安装到指定目录
    安装包.exe /U         # 静默卸载
"""
from __future__ import annotations

import json
import hashlib
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile


APP_NAME = '青雁批量工具箱'
APP_DIR = '青雁批量工具箱'
LEGACY_APP_DIRS = ('青雁批量工具箱v3',)
LEGACY_EXES = ('青雁批量工具箱v3.exe',)
_VALID_APP_DIRS = (APP_DIR, *LEGACY_APP_DIRS)
VERSION = '5.14.0'
INSTALL_ROOT_DEFAULT = 'Programs'

MANIFEST = '.qingyan-install.json'

def _target_path(target):
    target = os.path.realpath(os.path.abspath(target))
    local_app = os.environ.get('LOCALAPPDATA', '')
    windir = os.environ.get('WINDIR', r'C:\Windows')
    raw_forbidden = [
        os.path.abspath(os.sep),
        os.path.expanduser('~'),
        windir,
        os.path.join(windir, 'System32') if windir else '',
        os.environ.get('ProgramFiles', r'C:\Program Files'),
        os.environ.get('ProgramFiles(x86)', ''),
        local_app,
        os.path.join(local_app, INSTALL_ROOT_DEFAULT) if local_app else '',
        os.environ.get('APPDATA', ''),
        desktop_dir(),
    ]
    forbidden = [x for x in raw_forbidden if x]
    if os.path.dirname(target) == target or any(os.path.normcase(target) == os.path.normcase(x) for x in forbidden):
        raise ValueError('请选择独立的应用安装文件夹')
    return target

def _inside(target, name):
    from pathlib import PurePosixPath
    normalized = str(name).replace('\\', '/')
    parts = PurePosixPath(normalized).parts
    if not parts or normalized.startswith('/') or '..' in parts or ':' in normalized:
        raise ValueError('安装文件路径无效: ' + str(name))
    out = os.path.realpath(os.path.join(target, *parts))
    if os.path.commonpath([target, out]) != target or out == target:
        raise ValueError('安装文件超出目标目录: ' + str(name))
    return out

def desktop_dir():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
            r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
            return os.path.expandvars(winreg.QueryValueEx(key, 'Desktop')[0])
    except (ImportError, OSError):
        return os.path.join(os.environ.get('USERPROFILE', os.path.expanduser('~')), 'Desktop')



def _log(msg: str) -> None:
    """安装日志: 同时写文件与控制台, 便于排查 onefile 下的问题。"""
    try:
        print(msg, flush=True)
    except Exception:
        pass
    try:
        d = os.path.join(tempfile.gettempdir(), 'qingyan_install_log.txt')
        with open(d, 'a', encoding='utf-8') as fh:
            fh.write(msg + '\n')
    except Exception:
        pass


def appdata_local() -> str:
    return os.environ.get('LOCALAPPDATA') or os.path.expanduser('~')


def default_install_dir() -> str:
    return os.path.join(appdata_local(), INSTALL_ROOT_DEFAULT, APP_DIR)


def detect_legacy_install_dir(base_local: str = '') -> str:
    """探测旧版（如 v3）独立安装目录；仅用于提示升级与清理旧入口，绝不删除用户数据。"""
    root = base_local or appdata_local()
    for leg in LEGACY_APP_DIRS:
        cand = os.path.join(root, INSTALL_ROOT_DEFAULT, leg)
        if not os.path.isdir(cand):
            continue
        if os.path.isfile(os.path.join(cand, MANIFEST)) or any(
            os.path.isfile(os.path.join(cand, ex)) for ex in LEGACY_EXES
        ):
            return os.path.abspath(cand)
    return ''


def _normalize_browse_dir(d: str) -> str:
    """避免浏览选中已包含应用目录名的路径时出现双层目录。"""
    norm = os.path.normpath(str(d or '').strip())
    if not norm or norm == '.':
        return ''
    valid_names = {os.path.normcase(n) for n in _VALID_APP_DIRS}
    if os.path.normcase(os.path.basename(norm)) in valid_names:
        return norm
    return os.path.join(norm, APP_DIR)


def user_data_dir() -> str:
    return os.path.join(os.environ.get('APPDATA')
                        or appdata_local(), 'QingYanBatchToolbox')


def shortcut_dir() -> str:
    rd = os.environ.get('APPDATA') or appdata_local()
    return os.path.join(rd, 'Microsoft', 'Windows', 'Start Menu', 'Programs')


def free_space_mb(path: str) -> int:
    """目标盘剩余空间(MB); 取最近的已存在父目录。"""
    p = path
    while p and not os.path.isdir(p):
        parent = os.path.dirname(p)
        if parent == p:
            break
        p = parent
    try:
        return shutil.disk_usage(p).free // (1024 * 1024)
    except Exception:
        return 0


def _writable(path: str) -> bool:
    """目录是否可写（Windows 上执行真实临时文件探测以反映 ACL / 受控文件夹限制）。"""
    p = path
    while p and not os.path.isdir(p):
        parent = os.path.dirname(p)
        if parent == p:
            break
        p = parent
    if not os.path.isdir(p):
        return False
    if sys.platform == 'win32':
        fd = None
        tmp_path = ''
        try:
            fd, tmp_path = tempfile.mkstemp(prefix='.qy_wtest_', dir=p)
            return True
        except OSError:
            return False
        finally:
            if fd is not None:
                try:
                    os.close(fd)
                except OSError:
                    pass
            if tmp_path:
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
    return os.access(p, os.W_OK)


# ============================================================ 快捷方式
def _create_shortcut(exe_path: str, lnk_path: str, desc: str) -> None:
    """创建快捷方式。

    实现说明: 早期尝试用 ctypes 手工调 IShellLinkW 的 vtable, 但 vtable 索引
    极易写错(实测直接触发 access violation), 属于不可靠的底层代码。
    这里改用系统自带 PowerShell + WScript.Shell —— Windows 自带,
    不引入第三方依赖, 行为稳定。
    """
    def q(s: str) -> str:
        return str(s).replace("'", "''")

    ps = (
        "$s = New-Object -ComObject WScript.Shell; "
        f"$l = $s.CreateShortcut('{q(lnk_path)}'); "
        f"$l.TargetPath = '{q(os.path.abspath(exe_path))}'; "
        f"$l.WorkingDirectory = '{q(os.path.dirname(os.path.abspath(exe_path)))}'; "
        f"$l.Description = '{q(desc)}'; "
        "$l.Save()"
    )
    try:
        subprocess.run(
            ['powershell', '-NoProfile', '-NonInteractive',
             '-ExecutionPolicy', 'Bypass', '-Command', ps],
            capture_output=True, timeout=60,
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
    except Exception as e:
        _log(f'  快捷方式创建异常(可忽略): {e}')
    return os.path.exists(lnk_path)


def _cleanup_legacy_shortcuts(target: str) -> None:
    """清理指向同安装目录的旧版 v3 快捷方式, 避免升级后并存两个入口。"""
    sd = shortcut_dir()
    dk = desktop_dir()
    candidates = []
    for leg in LEGACY_APP_DIRS:
        candidates.append(os.path.join(sd, f'{leg}.lnk'))
        candidates.append(os.path.join(sd, f'卸载 {leg}.lnk'))
        if dk and os.path.isdir(dk):
            candidates.append(os.path.join(dk, f'{leg}.lnk'))
    existing = [p for p in candidates if os.path.exists(p)]
    if not existing:
        return

    def quote(value):
        return "'" + str(value).replace("'", "''") + "'"

    ps = (
        "$shell = New-Object -ComObject WScript.Shell\n"
        "$shortcutRoot = " + quote(os.path.abspath(target).rstrip('\\') + '\\') + "\n"
        "foreach ($link in @(" + ','.join(quote(p) for p in existing) + ")) {\n"
        " if (Test-Path -LiteralPath $link) {\n"
        "  $destination = $shell.CreateShortcut($link).TargetPath\n"
        "  if ($destination.StartsWith($shortcutRoot, [StringComparison]::OrdinalIgnoreCase)) {\n"
        "   Remove-Item -LiteralPath $link -Force -ErrorAction SilentlyContinue\n"
        "  }\n"
        " }\n"
        "}\n"
    )
    subprocess.run(
        ['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', ps],
        capture_output=True, timeout=30,
        creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0),
    )


def create_shortcuts(target: str, meta: dict,
                     desktop: bool = True) -> None:
    """建快捷方式。开始菜单始终创建; 桌面快捷方式按需。"""
    exe_path = os.path.join(target, meta.get('exe', f'{APP_DIR}.exe'))
    ver = meta.get('version', VERSION)
    try:
        sd = shortcut_dir()
        os.makedirs(sd, exist_ok=True)
        _create_shortcut(exe_path, os.path.join(sd, f'{APP_DIR}.lnk'),
                         f'{APP_NAME} v{ver}')
        _create_shortcut(os.path.join(target, '卸载.bat'),
                         os.path.join(sd, f'卸载 {APP_DIR}.lnk'),
                         f'卸载 {APP_NAME}')
        if desktop:
            dk = desktop_dir()
            if os.path.isdir(dk):
                _create_shortcut(exe_path, os.path.join(dk, f'{APP_DIR}.lnk'),
                                 f'{APP_NAME} v{ver}')
        _cleanup_legacy_shortcuts(target)
    except Exception as e:
        _log(f'快捷方式部分失败(不影响使用): {e}')
    try:
        import winreg
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, registry_key(target)) as key:
            values = {'DisplayName': APP_NAME, 'DisplayVersion': ver,
                      'InstallLocation': target, 'DisplayIcon': exe_path,
                      'UninstallString': 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' +
                                         os.path.join(target, 'uninstall.ps1') + '"'}
            for name, value in values.items():
                winreg.SetValueEx(key, name, 0, winreg.REG_SZ, value)
    except OSError as exc:
        _log('系统应用列表登记失败：' + str(exc))


def registry_key(target):
    identity = hashlib.sha256(os.path.normcase(os.path.abspath(target)).encode('utf-8')).hexdigest()[:12]
    return r'Software\Microsoft\Windows\CurrentVersion\Uninstall\QingYan_' + identity


_CONTEXT_MENU_LABEL = '用青雁批量工具箱处理'
_CONTEXT_MENU_KEYS = (
    r'Software\Classes\*\shell\QingYanToolbox',
    r'Software\Classes\Directory\shell\QingYanToolbox',
    r'Software\Classes\Directory\Background\shell\QingYanToolbox',
)


def _is_context_menu_registered() -> bool:
    if sys.platform != 'win32':
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _CONTEXT_MENU_KEYS[0] + r'\command') as ck:
            val, _ = winreg.QueryValueEx(ck, '')
            return bool(str(val or '').strip())
    except OSError:
        return False


def register_context_menu(exe_path: str) -> bool:
    if sys.platform != 'win32':
        return False
    try:
        import winreg
        abs_exe = os.path.abspath(exe_path)
        entries = (
            (_CONTEXT_MENU_KEYS[0], f'"{abs_exe}" "%1"'),
            (_CONTEXT_MENU_KEYS[1], f'"{abs_exe}" "%1"'),
            (_CONTEXT_MENU_KEYS[2], f'"{abs_exe}" "%V"'),
        )
        for base_key, cmd in entries:
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base_key) as key:
                winreg.SetValueEx(key, '', 0, winreg.REG_SZ, _CONTEXT_MENU_LABEL)
                winreg.SetValueEx(key, 'Icon', 0, winreg.REG_SZ, abs_exe)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, base_key + r'\command') as ck:
                winreg.SetValueEx(ck, '', 0, winreg.REG_SZ, cmd)
        return True
    except OSError as exc:
        _log(f'右键菜单注册跳过: {exc}')
        return False


def unregister_context_menu(target_root: str = '') -> bool:
    if sys.platform != 'win32':
        return False
    try:
        import winreg
    except ImportError:
        return False
    root_norm = os.path.normcase(os.path.abspath(target_root).rstrip('\\') + '\\') if target_root else ''
    ok = True
    for base_key in _CONTEXT_MENU_KEYS:
        if root_norm:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, base_key + r'\command') as ck:
                    val, _ = winreg.QueryValueEx(ck, '')
                if root_norm not in os.path.normcase(str(val or '')):
                    continue
            except OSError:
                continue
        for sub in (base_key + r'\command', base_key):
            try:
                winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
            except FileNotFoundError:
                pass
            except OSError:
                ok = False
    return ok


def shortcut_cleanup_script(target, desktop=True):
    def quote(value): return "'" + value.replace("'", "''") + "'"
    paths = []
    for name in _VALID_APP_DIRS:
        paths.append(os.path.join(shortcut_dir(), f'{name}.lnk'))
        paths.append(os.path.join(shortcut_dir(), f'卸载 {name}.lnk'))
        if desktop:
            paths.append(os.path.join(desktop_dir(), f'{name}.lnk'))
    ctx_keys = ','.join(quote('HKCU:\\' + k) for k in _CONTEXT_MENU_KEYS)
    return ("$shell = New-Object -ComObject WScript.Shell\n" +
            "$shortcutRoot = " + quote(os.path.abspath(target).rstrip('\\') + '\\') + "\n" +
            "foreach ($link in @(" + ','.join(quote(p) for p in paths) + ")) {\n" +
            " if (Test-Path -LiteralPath $link) {\n" +
            "  $destination = $shell.CreateShortcut($link).TargetPath\n" +
            "  if ($destination.StartsWith($shortcutRoot, [StringComparison]::OrdinalIgnoreCase)) {\n" +
            "   Remove-Item -LiteralPath $link -Force\n  }\n }\n}\n" +
            f"foreach ($ck in @({ctx_keys})) {{\n" +
            " $cmdKey = $ck + '\\command'\n" +
            " if (Test-Path -LiteralPath $cmdKey) {\n" +
            "  $cmdVal = (Get-ItemProperty -LiteralPath $cmdKey -ErrorAction SilentlyContinue).'(default)'\n" +
            "  if ($cmdVal -and ($cmdVal.IndexOf($shortcutRoot, [StringComparison]::OrdinalIgnoreCase) -ge 0)) {\n" +
            "   Remove-Item -LiteralPath $ck -Recurse -Force -ErrorAction SilentlyContinue\n  }\n }\n}\n" +
            "$key = " + quote('HKCU:\\' + registry_key(target)) + "\n" +
            "if (Test-Path -LiteralPath $key) { Remove-Item -LiteralPath $key -Force }\n")


def remove_shortcuts(target, desktop=True):
    subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command',
                    shortcut_cleanup_script(target, desktop)], capture_output=True,
                   timeout=30, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))


def write_uninstaller(target, meta, install_target=None):
    # PowerShell uses literal paths and validates every manifest entry before removal.
    valid_apps_ps = ', '.join("'" + name.replace("'", "''") + "'" for name in _VALID_APP_DIRS)
    script = r"""$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath($PSScriptRoot).TrimEnd('\')
$manifestPath = Join-Path $root '.qingyan-install.json'
try {
    $manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($manifest.app -notin @(__VALID_APPS__)) { throw '安装清单无效' }
    $paths = @($manifest.files | ForEach-Object {
        $p = [IO.Path]::GetFullPath((Join-Path $root $_))
        if (-not $p.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { throw '路径无效' }
        $check = $p
        while ($check -ne $root) {
            if ((Test-Path -LiteralPath $check) -and
                ((Get-Item -LiteralPath $check -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) {
                throw '安装目录内存在链接，请先移走链接再卸载'
            }
            $check = Split-Path -Parent $check
        }
        $p
    })
    foreach ($p in $paths) { if (Test-Path -LiteralPath $p -PathType Leaf) { Remove-Item -LiteralPath $p -Force } }
    # SHORTCUT_CLEANUP
    Remove-Item -LiteralPath $manifestPath -Force
    $folders = @($paths | ForEach-Object { Split-Path -Parent $_ } | Sort-Object -Unique) |
        Sort-Object Length -Descending
    foreach ($folder in $folders) {
        if ($folder.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase) -and
            (Test-Path -LiteralPath $folder) -and @(Get-ChildItem -LiteralPath $folder -Force).Count -eq 0) {
            [IO.Directory]::Delete($folder)
        }
    }
    if ((Test-Path -LiteralPath $root) -and @(Get-ChildItem -LiteralPath $root -Force).Count -eq 0) {
        [IO.Directory]::Delete($root)
    }
    Write-Host '卸载完成。个人文件与用户数据已保留。'
} catch { Write-Host ('卸载未完成，请关闭应用后重试：' + $_.Exception.Message) }
if ([Environment]::UserInteractive -and -not [Console]::IsInputRedirected) { Read-Host '按回车关闭' }
"""
    script = script.replace('__VALID_APPS__', valid_apps_ps)
    script = script.replace('# SHORTCUT_CLEANUP', shortcut_cleanup_script(install_target or target))
    with open(os.path.join(target, '卸载.ps1'), 'w', encoding='utf-8-sig') as f:
        f.write(script)
    with open(os.path.join(target, '卸载.bat'), 'w', encoding='ascii') as f:
        f.write('@echo off\r\npowershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0'+
                'uninstall.ps1'+'"\r\n')
    # ASCII launcher avoids cmd code-page ambiguity for the script filename.
    os.replace(os.path.join(target, '卸载.ps1'), os.path.join(target, 'uninstall.ps1'))


def uninstall(target):
    target = _target_path(target)
    manifest_path = os.path.join(target, MANIFEST)
    try:
        with open(manifest_path, encoding='utf-8') as f:
            manifest = json.load(f)
    except (OSError, ValueError) as e:
        raise ValueError('无法确认安装目录，未删除任何文件') from e
    if manifest.get('app') not in _VALID_APP_DIRS or not isinstance(manifest.get('files'), list):
        raise ValueError('安装清单无效')
    paths = [_inside(target, name) for name in manifest['files']]
    failures = []
    for path in paths:
        try:
            if os.path.isfile(path): os.remove(path)
        except OSError as e:
            failures.append(str(e))
    if failures:
        raise OSError('部分程序文件正在使用，请关闭程序后重试。安装清单已保留。')
    remove_shortcuts(target)
    unregister_context_menu(target)
    os.remove(manifest_path)
    for dp, _, _ in os.walk(target, topdown=False):
        try: os.rmdir(dp)
        except OSError: pass
    _log('卸载完成，个人文件与用户数据已保留')


# ============================================================ 解压核心
def extract_payload(zip_path, target, progress_cb=None, should_cancel=None):
    target = _target_path(target)
    with zipfile.ZipFile(zip_path) as zf:
        items = zf.infolist()
        paths = [_inside(target, item.filename) for item in items]
        if len({os.path.normcase(p) for p in paths}) != len(paths):
            raise ValueError('安装包含重名文件')
        for item in items:
            if (item.external_attr >> 16) & 0o170000 == 0o120000:
                raise ValueError('安装包不支持符号链接')
        for index, (item, destination) in enumerate(zip(items, paths), 1):
            if should_cancel and should_cancel():
                return index - 1, True
            if item.is_dir():
                os.makedirs(destination, exist_ok=True)
            else:
                os.makedirs(os.path.dirname(destination), exist_ok=True)
                with zf.open(item) as source, open(destination, 'wb') as output:
                    shutil.copyfileobj(source, output)
            if progress_cb:
                progress_cb(index, len(items), item.filename)
        return len(items), False


def do_install(zip_path, target, meta, progress_cb=None, should_cancel=None,
               desktop_shortcut=True, context_menu=False, error_out=None):
    target = _target_path(target)
    parent = os.path.dirname(target)
    os.makedirs(parent, exist_ok=True)
    # Both scratch directories are owned by this transaction, beside the target.
    stage = tempfile.mkdtemp(prefix='.qingyan-stage-', dir=parent)
    rollback = tempfile.mkdtemp(prefix='.qingyan-rollback-', dir=parent)
    installed = []
    retired = []
    existed = os.path.isdir(target)
    try:
        _, cancelled = extract_payload(zip_path, stage, progress_cb, should_cancel)
        if cancelled:
            return -1
        exe = meta.get('exe', f'{APP_DIR}.exe')
        if not os.path.isfile(_inside(stage, exe)):
            _log('安装包中缺少主程序')
            return 1
        known_exes = (exe, *LEGACY_EXES)
        if existed and os.listdir(target) and not any(
            os.path.isfile(os.path.join(target, cand)) for cand in known_exes
        ):
            raise ValueError('目标不是现有应用目录，请选择空文件夹或原安装目录')
        previous_names = []
        previous_manifest = os.path.join(target, MANIFEST)
        if os.path.isfile(previous_manifest):
            with open(previous_manifest, encoding='utf-8') as f:
                previous = json.load(f)
            if previous.get('app') not in _VALID_APP_DIRS or not isinstance(previous.get('files'), list):
                raise ValueError('原安装清单无效，请选择新的空文件夹')
            previous_names = previous['files']
            for name in previous_names: _inside(target, name)
        for leg in LEGACY_EXES:
            if leg != exe and leg not in previous_names and os.path.isfile(os.path.join(target, leg)):
                previous_names.append(leg)
        write_uninstaller(stage, meta, target)
        names = [os.path.relpath(os.path.join(dp, fn), stage).replace('\\', '/')
                 for dp, _, fs in os.walk(stage) for fn in fs]
        with open(os.path.join(stage, MANIFEST), 'w', encoding='utf-8') as f:
            json.dump({'app': APP_DIR, 'version': meta.get('version', VERSION),
                       'files': names}, f, ensure_ascii=False)
        names.append(MANIFEST)
        # Cancellation is checked before committing. Once committing, finish or roll back.
        if should_cancel and should_cancel():
            return -1
        for name in previous_names:
            if name not in names:
                old_file = _inside(target, name)
                if os.path.isfile(old_file):
                    backup = _inside(rollback, name)
                    os.makedirs(os.path.dirname(backup), exist_ok=True)
                    os.replace(old_file, backup)
                    retired.append(name)
        for name in names:
            destination = _inside(target, name)
            backup = _inside(rollback, name)
            os.makedirs(os.path.dirname(destination), exist_ok=True)
            had_old = os.path.isfile(destination)
            if had_old:
                os.makedirs(os.path.dirname(backup), exist_ok=True)
                shutil.copy2(destination, backup)
            os.replace(_inside(stage, name), destination)
            installed.append((name, had_old))
        if meta.get('shortcuts', True):
            create_shortcuts(target, meta, desktop=desktop_shortcut)
            leg_dir = detect_legacy_install_dir()
            if leg_dir and os.path.normcase(leg_dir) != os.path.normcase(target) and sys.platform == 'win32':
                try:
                    remove_shortcuts(leg_dir, desktop=True)
                except Exception as exc:
                    _log(f'清理旧版快捷方式跳过: {exc}')
        if context_menu:
            register_context_menu(os.path.join(target, exe))
        _log(f'安装完成: {target}')
        return 0
    except Exception as e:
        if isinstance(error_out, list):
            error_out.append(f'{type(e).__name__}: {e}')
        errors = []
        for name, had_old in reversed(installed):
            try:
                destination = _inside(target, name)
                if had_old:
                    os.replace(_inside(rollback, name), destination)
                elif os.path.isfile(destination):
                    os.remove(destination)
            except OSError as restore_error:
                errors.append(str(restore_error))
        for name in retired:
            try:
                os.replace(_inside(rollback, name), _inside(target, name))
            except OSError as restore_error:
                errors.append(str(restore_error))
        if errors:
            _log('回滚未完成，备份保留在: ' + rollback)
        _log(f'安装失败，旧文件已尝试还原: {e}')
        return 1
    finally:
        for scratch in (stage, rollback):
            # Never delete a directory other than the exact transaction directory.
            if os.path.dirname(os.path.realpath(scratch)) == parent:
                if scratch == rollback and 'errors' in locals() and errors:
                    continue
                shutil.rmtree(scratch, ignore_errors=True)
        if not existed and os.path.isdir(target):
            for dp, _, _ in os.walk(target, topdown=False):
                try: os.rmdir(dp)
                except OSError: pass


# ============================================================ 安装向导 GUI
# Signal 必须在模块级导入, 且承载它的类必须继承 QObject —— 否则在实例上
# 访问到的仍是未绑定的 Signal 描述符, connect() 会抛
# "Signal object has no attribute 'connect'"。
try:
    from PySide6.QtCore import QObject, Signal
except Exception as exc:       # 未装 PySide6 时仍可做静默安装
    _log('界面组件加载失败：' + str(exc))
    QObject = object
    def Signal(*args):
        return None


def _paint_brand_emblem(p, sz: float, on_dark: bool = True):
    """Draw the layered celadon flying-swallow emblem cleanly at any size."""
    from PySide6.QtCore import QRectF, Qt
    from PySide6.QtGui import QColor, QLinearGradient, QPainterPath, QPen
    s = float(sz)
    grad = QLinearGradient(0.0, 0.0, s, s)
    if on_dark:
        grad.setColorAt(0.0, QColor(127, 224, 216, 48))
        grad.setColorAt(1.0, QColor(255, 255, 255, 16))
        border_pen = QPen(QColor(168, 238, 232, 80), 1.3)
        wing_col = QColor('#9CF0E9')
        sheen_col = QColor(255, 255, 255, 115)
    else:
        grad.setColorAt(0.0, QColor('#E4F2F0'))
        grad.setColorAt(1.0, QColor('#D1EAE7'))
        border_pen = QPen(QColor('#9ED4CE'), 1.2)
        wing_col = QColor('#0F6B6B')
        sheen_col = QColor('#2EC4B6')
    p.setPen(border_pen)
    p.setBrush(grad)
    p.drawRoundedRect(QRectF(1.5, 1.5, s - 3.0, s - 3.0), s * 0.30, s * 0.30)
    p.setPen(Qt.NoPen)
    sc = s / 24.0
    p.setBrush(wing_col)
    wing = QPainterPath()
    wing.moveTo(3.8 * sc, 16.5 * sc)
    wing.quadTo(11.0 * sc, 4.6 * sc, 20.4 * sc, 5.4 * sc)
    wing.quadTo(15.0 * sc, 11.4 * sc, 13.8 * sc, 18.6 * sc)
    wing.quadTo(10.2 * sc, 13.6 * sc, 3.8 * sc, 16.5 * sc)
    wing.closeSubpath()
    p.drawPath(wing)
    p.setBrush(sheen_col)
    inner = QPainterPath()
    inner.moveTo(6.5 * sc, 15.6 * sc)
    inner.quadTo(11.8 * sc, 7.6 * sc, 18.8 * sc, 6.2 * sc)
    inner.quadTo(14.5 * sc, 10.6 * sc, 13.4 * sc, 15.8 * sc)
    inner.quadTo(10.8 * sc, 13.0 * sc, 6.5 * sc, 15.6 * sc)
    inner.closeSubpath()
    p.drawPath(inner)


class InstallWizard(QObject):
    """Porcelain & Ink Atelier two-pane interactive installer wizard."""

    sig_progress = Signal(int, int, str)     # done, total, current file
    sig_finished = Signal(str, int)          # target, rc

    def __init__(self, zip_path: str, meta: dict, splash=None):
        from PySide6.QtWidgets import QApplication
        super().__init__()
        self.zip_path = zip_path
        self.meta = meta
        self.target = default_install_dir()
        self.install_size_mb = (self._payload_mb() * 3 + 40) if zip_path and os.path.isfile(zip_path) else 0
        self._cancel = False
        self._done = False
        self._installing = False
        self._rc = 0
        self._last_error = ''

        self.app = QApplication.instance() or QApplication(sys.argv)
        if splash is not None:
            try:
                splash.close()
            except Exception:
                pass
        self._build()

    # ---------------------------------------------------------- UI 构建
    def _build(self):
        from PySide6.QtCore import QEasingCurve, QPointF, QRectF, QSize, Qt, QVariantAnimation
        from PySide6.QtGui import QColor, QFont, QLinearGradient, QPainter, QPainterPath, QPen
        from PySide6.QtWidgets import (QCheckBox, QFrame, QGraphicsOpacityEffect,
                                       QHBoxLayout, QLabel, QLineEdit, QProgressBar,
                                       QPushButton, QStackedWidget, QVBoxLayout, QWidget)

        self.sig_progress.connect(self._on_progress)
        self.sig_finished.connect(self._on_finish)

        wizard = self
        is_offscreen = os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen'

        class _SmoothCheckBox(QCheckBox):
            """Custom painted 6px-rounded Porcelain & Ink checkbox (zero external SVGs)."""

            def __init__(self, text: str, parent=None):
                super().__init__(text, parent)
                self.setCursor(Qt.PointingHandCursor)
                self.setMinimumHeight(26)

            def hitButton(self, pos):
                return self.rect().contains(pos)

            def sizeHint(self):
                fm = self.fontMetrics()
                w = 28 + fm.horizontalAdvance(self.text()) + 8
                h = max(26, fm.height() + 8)
                return QSize(w, h)

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                h = float(self.height())
                box_sz = 18.0
                by = (h - box_sz) * 0.5
                rect = QRectF(1.0, by, box_sz, box_sz)
                checked = self.isChecked()
                hovered = self.underMouse()
                if checked:
                    p.setPen(Qt.NoPen)
                    p.setBrush(QColor('#0A5456' if hovered else '#0F6B6B'))
                    p.drawRoundedRect(rect, 6.0, 6.0)
                    pen = QPen(QColor('#FFFFFF'), 2.1)
                    pen.setCapStyle(Qt.RoundCap)
                    pen.setJoinStyle(Qt.RoundJoin)
                    p.setPen(pen)
                    p.drawLine(QPointF(5.2, by + 9.2), QPointF(8.2, by + 12.2))
                    p.drawLine(QPointF(8.2, by + 12.2), QPointF(14.0, by + 5.8))
                else:
                    p.setPen(QPen(QColor('#0F6B6B' if hovered else '#A9B8B3'), 1.5))
                    p.setBrush(QColor('#F2F7F6' if hovered else '#FFFFFF'))
                    p.drawRoundedRect(rect, 6.0, 6.0)
                p.setFont(self.font())
                p.setPen(QColor('#141C1B' if self.isEnabled() else '#94A3A0'))
                p.drawText(QRectF(27.0, 0.0, max(10.0, self.width() - 28.0), h),
                           Qt.AlignLeft | Qt.AlignVCenter, self.text())
                p.end()

        class _BrandEmblem(QWidget):
            def __init__(self, sz: int = 56, parent=None):
                super().__init__(parent)
                self.setFixedSize(sz, sz)
                self._sz = sz

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                _paint_brand_emblem(p, float(self._sz), on_dark=True)
                p.end()

        class _RailDot(QWidget):
            def __init__(self, parent=None):
                super().__init__(parent)
                self.setFixedSize(12, 16)

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(111, 227, 218, 90))
                p.drawEllipse(QPointF(6.0, 8.0), 4.5, 4.5)
                p.setBrush(QColor('#7FE0D8'))
                p.drawEllipse(QPointF(6.0, 8.0), 2.1, 2.1)
                p.end()

        self._QVariantAnimation = QVariantAnimation
        self._QEasingCurve = QEasingCurve
        self._QGraphicsOpacityEffect = QGraphicsOpacityEffect
        self._is_offscreen = is_offscreen
        self._pg_anim = None
        self._fade_anim = None

        class _StepTimeline(QWidget):
            _STEPS = (
                ('配置安装', '选择位置与偏好'),
                ('写入程序', '原子校验与部署'),
                ('准备就绪', '创建快捷方式'),
            )

            def __init__(self, parent=None):
                super().__init__(parent)
                self._step = 0
                self._anim_pos = 0.0
                self._line_anim = None
                self._failed = False
                self.setMinimumHeight(176)

            def set_step(self, step: int, failed: bool = False):
                target = max(0, min(2, step))
                self._step = target
                self._failed = bool(failed)
                if is_offscreen:
                    self._anim_pos = float(target)
                    self.update()
                    return
                if self._line_anim is not None:
                    try:
                        self._line_anim.stop()
                    except Exception:
                        pass
                anim = QVariantAnimation(self)
                anim.setDuration(240)
                anim.setStartValue(float(self._anim_pos))
                anim.setEndValue(float(target))
                anim.setEasingCurve(QEasingCurve.OutCubic)

                def _tick(val):
                    self._anim_pos = float(val)
                    self.update()

                anim.valueChanged.connect(_tick)
                self._line_anim = anim
                anim.start()

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                cx = 16.0
                ys = [24.0, 82.0, 140.0]
                for idx in range(len(self._STEPS) - 1):
                    y1, y2 = ys[idx] + 12.0, ys[idx + 1] - 12.0
                    p.setPen(QPen(QColor('#2C5C5E'), 1.8))
                    p.drawLine(QPointF(cx, y1), QPointF(cx, y2))
                    frac = max(0.0, min(1.0, self._anim_pos - float(idx)))
                    if frac > 0.0:
                        p.setPen(QPen(QColor('#6FE3DA'), 2.0))
                        p.drawLine(QPointF(cx, y1), QPointF(cx, y1 + (y2 - y1) * frac))

                for idx, (title_txt, sub_txt) in enumerate(self._STEPS):
                    cy = ys[idx]
                    completed = idx < self._step or (idx == 2 and self._step == 2 and not self._failed)
                    active = idx == self._step and not completed
                    if completed:
                        p.setPen(Qt.NoPen)
                        p.setBrush(QColor('#2EC4B6'))
                        p.drawEllipse(QPointF(cx, cy), 10.5, 10.5)
                        pen = QPen(QColor('#083335'), 2.0)
                        pen.setCapStyle(Qt.RoundCap)
                        pen.setJoinStyle(Qt.RoundJoin)
                        p.setPen(pen)
                        p.drawLine(QPointF(cx - 4.0, cy + 0.5), QPointF(cx - 1.2, cy + 3.4))
                        p.drawLine(QPointF(cx - 1.2, cy + 3.4), QPointF(cx + 4.4, cy - 3.0))
                    elif active:
                        pen_col = '#F59E0B' if self._failed else '#7FE0D8'
                        p.setPen(QPen(QColor(pen_col), 2.0))
                        p.setBrush(QColor('#0D4B4E'))
                        p.drawEllipse(QPointF(cx, cy), 10.5, 10.5)
                        p.setPen(Qt.NoPen)
                        p.setBrush(QColor(pen_col))
                        p.drawEllipse(QPointF(cx, cy), 4.0, 4.0)
                    else:
                        p.setPen(QPen(QColor('#3E6F72'), 1.5))
                        p.setBrush(QColor('#0A393B'))
                        p.drawEllipse(QPointF(cx, cy), 10.5, 10.5)

                    tf = QFont(self.font())
                    tf.setPixelSize(13)
                    tf.setWeight(QFont.DemiBold if (active or completed) else QFont.Normal)
                    p.setFont(tf)
                    p.setPen(QColor('#FFFFFF' if (active or completed) else '#8BB7B9'))
                    p.drawText(QRectF(36.0, cy - 13.0, self.width() - 40.0, 18.0), Qt.AlignLeft | Qt.AlignVCenter, title_txt)

                    sf = QFont(self.font())
                    sf.setPixelSize(11)
                    p.setFont(sf)
                    p.setPen(QColor('#A8D2D4' if active else '#6D9B9D'))
                    p.drawText(QRectF(36.0, cy + 4.0, self.width() - 40.0, 16.0), Qt.AlignLeft | Qt.AlignVCenter, sub_txt)
                p.end()

        class _StatusBadge(QWidget):
            def __init__(self, parent=None):
                super().__init__(parent)
                self.setFixedSize(64, 64)
                self._state = 'ok'  # ok | warn | fail

            def set_state(self, state: str):
                self._state = state
                self.update()

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                fill_map = {'ok': '#E4F2F0', 'warn': '#FEF3C7', 'fail': '#FEE2E2'}
                stroke_map = {'ok': '#0F6B6B', 'warn': '#B45309', 'fail': '#B91C1C'}
                fill = QColor(fill_map.get(self._state, '#E4F2F0'))
                stroke = QColor(stroke_map.get(self._state, '#0F6B6B'))
                p.setPen(QPen(stroke, 2.0))
                p.setBrush(fill)
                p.drawEllipse(QRectF(4.0, 4.0, 56.0, 56.0))
                pen = QPen(stroke, 3.0)
                pen.setCapStyle(Qt.RoundCap)
                pen.setJoinStyle(Qt.RoundJoin)
                p.setPen(pen)
                if self._state == 'ok':
                    p.drawLine(QPointF(21.0, 33.0), QPointF(29.0, 41.0))
                    p.drawLine(QPointF(29.0, 41.0), QPointF(44.0, 24.0))
                elif self._state == 'warn':
                    p.drawLine(QPointF(32.0, 21.0), QPointF(32.0, 35.0))
                    p.drawPoint(QPointF(32.0, 43.0))
                else:
                    p.drawLine(QPointF(23.0, 23.0), QPointF(41.0, 41.0))
                    p.drawLine(QPointF(41.0, 23.0), QPointF(23.0, 41.0))
                p.end()

        class WizardWindow(QWidget):
            def closeEvent(self, event):
                if wizard._installing:
                    wizard._cancel = True
                    wizard.lbl_status.setText('正在取消，请等待文件安全还原…')
                    event.ignore()
                else:
                    event.accept()

        ver = self.meta.get('version', VERSION)
        self.w = WizardWindow()
        self.w.setObjectName('installerWindow')
        self.w.setWindowTitle(f'{APP_NAME} v{ver} 安装程序')
        self.w.setStyleSheet(_wizard_stylesheet())
        self.w.setMinimumSize(840, 520)
        self.w.resize(880, 550)

        shell = QHBoxLayout(self.w)
        shell.setContentsMargins(0, 0, 0, 0)
        shell.setSpacing(0)

        # ------------------------------------------------ 左栏：青黛品牌视觉栏
        left = QFrame()
        left.setObjectName('installerRail')
        left.setFixedWidth(276)
        lv = QVBoxLayout(left)
        lv.setContentsMargins(24, 28, 22, 24)
        lv.setSpacing(14)

        lv.addWidget(_BrandEmblem(54))
        brand_title = QLabel(APP_NAME)
        brand_title.setObjectName('railTitle')
        lv.addWidget(brand_title)

        ver_row = QHBoxLayout()
        ver_row.setContentsMargins(0, 0, 0, 0)
        ver_pill = QLabel(f'v{ver}  ·  Windows 64-bit')
        ver_pill.setObjectName('railBadge')
        ver_row.addWidget(ver_pill)
        ver_row.addStretch(1)
        lv.addLayout(ver_row)

        lv.addSpacing(8)
        self._timeline = _StepTimeline()
        lv.addWidget(self._timeline)
        lv.addStretch(1)

        hl_card = QFrame()
        hl_card.setObjectName('railInfoCard')
        hl_l = QVBoxLayout(hl_card)
        hl_l.setContentsMargins(14, 12, 14, 12)
        hl_l.setSpacing(7)
        for line_txt in (
            '200+ 项离线批处理与 RapidOCR',
            'AI 需求直出工作台，默认零联网',
            '永久免费开源，卸载保留个人数据',
        ):
            rrow = QHBoxLayout()
            rrow.setContentsMargins(0, 0, 0, 0)
            rrow.setSpacing(7)
            rrow.addWidget(_RailDot(), 0, Qt.AlignVCenter)
            lbl = QLabel(line_txt)
            lbl.setObjectName('railNote')
            lbl.setWordWrap(True)
            rrow.addWidget(lbl, 1)
            hl_l.addLayout(rrow)
        lv.addWidget(hl_card)
        shell.addWidget(left)

        # ------------------------------------------------ 右栏：白纸工坊向导区
        right = QFrame()
        right.setObjectName('installerMain')
        rv = QVBoxLayout(right)
        rv.setContentsMargins(32, 28, 32, 22)
        rv.setSpacing(14)

        self.stack = QStackedWidget()

        # ---------- Page 0: Setup
        pg_setup = QWidget()
        sv = QVBoxLayout(pg_setup)
        sv.setContentsMargins(0, 0, 0, 0)
        sv.setSpacing(12)

        t_setup = QLabel('选择安装位置与偏好')
        t_setup.setProperty('role', 'title')
        sv.addWidget(t_setup)
        s_setup = QLabel('程序将进行原子覆盖部署；如已安装旧版，将自动整理变更并保留您的个人配置。')
        s_setup.setProperty('role', 'muted')
        s_setup.setWordWrap(True)
        sv.addWidget(s_setup)

        self.lbl_path = QLabel('安装文件夹')
        self.lbl_path.setProperty('role', 'section')
        sv.addWidget(self.lbl_path)
        prow = QHBoxLayout()
        prow.setSpacing(8)
        self.ed_path = QLineEdit(self.target)
        self.ed_path.setPlaceholderText('选择安装目录，留空则使用默认位置')
        self.ed_path.textChanged.connect(self._on_path_changed)
        self.btn_browse = QPushButton('浏览…')
        self.btn_browse.setFixedWidth(84)
        self.btn_browse.setCursor(Qt.PointingHandCursor)
        self.btn_browse.clicked.connect(self._browse)
        self.btn_reset_dir = QPushButton('恢复默认')
        self.btn_reset_dir.setProperty('ghostBtn', True)
        self.btn_reset_dir.setCursor(Qt.PointingHandCursor)
        self.btn_reset_dir.clicked.connect(lambda: self.ed_path.setText(default_install_dir()))
        prow.addWidget(self.ed_path, 1)
        prow.addWidget(self.btn_browse)
        prow.addWidget(self.btn_reset_dir)
        sv.addLayout(prow)

        space_card = QFrame()
        space_card.setProperty('surfaceCard', True)
        spc_l = QVBoxLayout(space_card)
        spc_l.setContentsMargins(14, 12, 14, 12)
        spc_l.setSpacing(6)
        self.lbl_space = QLabel('')
        self.lbl_space.setWordWrap(True)
        self.lbl_space.setProperty('role', 'muted')
        spc_l.addWidget(self.lbl_space)
        self.space_bar = QProgressBar()
        self.space_bar.setObjectName('spaceMeter')
        self.space_bar.setTextVisible(False)
        self.space_bar.setFixedHeight(7)
        self.space_bar.setRange(0, 100)
        spc_l.addWidget(self.space_bar)
        sv.addWidget(space_card)

        opt_card = QFrame()
        opt_card.setProperty('surfaceCard', True)
        oc_l = QVBoxLayout(opt_card)
        oc_l.setContentsMargins(14, 12, 14, 12)
        oc_l.setSpacing(8)
        self.cb_shortcut = _SmoothCheckBox('创建桌面快捷方式（同时登记开始菜单与系统卸载入口）')
        self.cb_shortcut.setChecked(True)
        self.cb_context_menu = _SmoothCheckBox('添加「用青雁批量工具箱处理」到右键菜单（仅当前用户）')
        self.cb_context_menu.setChecked(_is_context_menu_registered())
        self.cb_launch = _SmoothCheckBox('安装完成后立即启动青雁批量工具箱')
        self.cb_launch.setChecked(True)
        oc_l.addWidget(self.cb_shortcut)
        oc_l.addWidget(self.cb_context_menu)
        oc_l.addWidget(self.cb_launch)
        sv.addWidget(opt_card)

        leg_dir = detect_legacy_install_dir()
        if leg_dir and os.path.normcase(leg_dir) != os.path.normcase(os.path.abspath(self.target)):
            leg_tip = QLabel(f'检测到旧版安装目录：{leg_dir}\n安装完成后将自动清理旧版快捷方式并保留您的个人数据与配置。')
            leg_tip.setProperty('role', 'warn')
            leg_tip.setWordWrap(True)
            sv.addWidget(leg_tip)

        tip = QLabel(
            f'用户数据（收藏 / 参数方案 / 任务台账）保存在：\n{user_data_dir()}\n'
            '卸载时保留这些数据，重新安装即可继续使用。'
        )
        tip.setProperty('role', 'tip')
        tip.setWordWrap(True)
        sv.addWidget(tip)
        sv.addStretch(1)
        self.stack.addWidget(pg_setup)

        # ---------- Page 1: Installing Progress
        pg_prog = QWidget()
        pv = QVBoxLayout(pg_prog)
        pv.setContentsMargins(0, 16, 0, 0)
        pv.setSpacing(14)

        t_prog = QLabel('正在写入程序文件')
        t_prog.setProperty('role', 'title')
        pv.addWidget(t_prog)
        s_prog = QLabel('正在从内置安装包校验并解压运行环境与离线 OCR 组件，请稍候…')
        s_prog.setProperty('role', 'muted')
        s_prog.setWordWrap(True)
        pv.addWidget(s_prog)

        pv.addSpacing(12)
        self.lbl_pct = QLabel('0%')
        self.lbl_pct.setObjectName('installPct')
        pv.addWidget(self.lbl_pct)

        self.pg = QProgressBar()
        self.pg.setObjectName('installProgress')
        self.pg.setTextVisible(False)
        self.pg.setFixedHeight(10)
        self.pg.setRange(0, 100)
        pv.addWidget(self.pg)

        self.lbl_status = QLabel('正在准备解压…')
        self.lbl_status.setWordWrap(True)
        self.lbl_status.setProperty('role', 'muted')
        pv.addWidget(self.lbl_status)

        pv.addStretch(1)
        safe_card = QLabel('事务部署保障：文件先写入临时暂存区并校验清单；如取消或磁盘异常，将自动还原既有程序文件。')
        safe_card.setProperty('role', 'tip')
        safe_card.setWordWrap(True)
        pv.addWidget(safe_card)
        self.stack.addWidget(pg_prog)

        # ---------- Page 2: Finish / Result
        pg_fin = QWidget()
        fv = QVBoxLayout(pg_fin)
        fv.setContentsMargins(0, 12, 0, 0)
        fv.setSpacing(12)

        self._status_icon = _StatusBadge()
        fv.addWidget(self._status_icon)

        self.lbl_finish_title = QLabel('安装已完成')
        self.lbl_finish_title.setProperty('role', 'title')
        fv.addWidget(self.lbl_finish_title)

        self.lbl_finish_sub = QLabel('')
        self.lbl_finish_sub.setProperty('role', 'muted')
        self.lbl_finish_sub.setWordWrap(True)
        fv.addWidget(self.lbl_finish_sub)

        fin_box = QFrame()
        fin_box.setProperty('surfaceCard', True)
        fb_l = QVBoxLayout(fin_box)
        fb_l.setContentsMargins(14, 12, 14, 12)
        fb_l.setSpacing(6)
        fb_top = QHBoxLayout()
        fb_top.setContentsMargins(0, 0, 0, 0)
        fb_cap = QLabel('部署路径')
        fb_cap.setProperty('role', 'section')
        self.btn_open_target = QPushButton('打开目录')
        self.btn_open_target.setCursor(Qt.PointingHandCursor)
        self.btn_open_target.clicked.connect(self._open_finish_target)
        fb_top.addWidget(fb_cap)
        fb_top.addStretch(1)
        fb_top.addWidget(self.btn_open_target)
        fb_l.addLayout(fb_top)
        self.finish_path_lbl = QLabel('')
        self.finish_path_lbl.setProperty('role', 'muted')
        self.finish_path_lbl.setWordWrap(True)
        self.finish_path_lbl.setTextInteractionFlags(Qt.TextSelectableByMouse)
        fb_l.addWidget(self.finish_path_lbl)
        fv.addWidget(fin_box)
        fv.addStretch(1)
        self.stack.addWidget(pg_fin)

        rv.addWidget(self.stack, 1)

        # ---------- Footer
        f_sep = QFrame()
        f_sep.setObjectName('footerDivider')
        rv.addWidget(f_sep)

        brow = QHBoxLayout()
        brow.setSpacing(10)
        brow.addStretch(1)
        self.btn_cancel = QPushButton('取消')
        self.btn_cancel.setCursor(Qt.PointingHandCursor)
        self.btn_cancel.clicked.connect(self._on_cancel)
        self.btn_ok = QPushButton('开始安装')
        self.btn_ok.setProperty('accent', True)
        self.btn_ok.setCursor(Qt.PointingHandCursor)
        self.btn_ok.clicked.connect(self._on_install)
        brow.addWidget(self.btn_cancel)
        brow.addWidget(self.btn_ok)
        rv.addLayout(brow)

        shell.addWidget(right, 1)

        self._update_space()
        self.w.show()

    @staticmethod
    def _repolish(widget):
        st = widget.style()
        if st is not None:
            st.unpolish(widget)
            st.polish(widget)
        widget.update()

    def _browse(self):
        from PySide6.QtWidgets import QFileDialog
        d = QFileDialog.getExistingDirectory(self.w, '选择安装位置',
                                             self.ed_path.text())
        if d:
            self.ed_path.setText(_normalize_browse_dir(d))

    def _on_path_changed(self, text):
        self.target = text.strip()
        self._update_space()

    def _update_space(self):
        need = self.install_size_mb or (self._payload_mb() * 3 + 40)
        free = free_space_mb(self.target or default_install_dir())
        ok_w = _writable(self.target or default_install_dir())
        parts = [f'所需空间约 {need} MB', f'目标盘可用 {free} MB']
        tone = 'ok'
        if free and free < need:
            parts.append('空间不足，请更换安装位置')
            tone = 'fail'
        elif not ok_w:
            parts.append('该位置不可写，请更换安装位置')
            tone = 'fail'
        elif os.path.isdir(self.target or '') and os.listdir(self.target or ''):
            parts.append('检测到已有文件，将安全覆盖更新')
            tone = 'warn'
        self.lbl_space.setText('  ·  '.join(parts))
        self.lbl_space.setProperty('role', 'warn' if tone != 'ok' else 'muted')
        self._repolish(self.lbl_space)
        if hasattr(self, 'space_bar'):
            pct = max(8, min(100, round(need * 100 / max(free, need)))) if free else 100
            self.space_bar.setValue(pct)
            self.space_bar.setProperty('tone', tone)
            self._repolish(self.space_bar)
        self._refresh_btn()

    def _payload_mb(self) -> int:
        try:
            with zipfile.ZipFile(self.zip_path) as zf:
                return sum(item.file_size for item in zf.infolist()) // (1024 * 1024)
        except (OSError, zipfile.BadZipFile):
            return 0

    def _refresh_btn(self):
        free = free_space_mb(self.target or default_install_dir())
        need = self.install_size_mb or (self._payload_mb() * 3 + 40)
        self.btn_ok.setEnabled(bool(self.target) and _writable(self.target)
                               and free >= need)

    def _open_finish_target(self):
        path = self.target if self._done else os.path.join(tempfile.gettempdir(), 'qingyan_install_log.txt')
        try:
            if os.path.exists(path):
                os.startfile(path)
        except OSError:
            pass

    # ---------------------------------------------------------- 安装流程
    def _on_cancel(self):
        if self._done or (self.stack.currentIndex() == 2 and not self._installing):
            self.app.quit()
            return
        if self._installing:
            self._cancel = True
            self.lbl_status.setText('正在取消，等待文件安全回滚…')
            return
        self.w.close()

    def _switch_page(self, idx: int):
        self.stack.setCurrentIndex(idx)
        w = self.stack.currentWidget()
        if w is None or self._is_offscreen:
            return
        if self._fade_anim is not None:
            try:
                self._fade_anim.stop()
            except Exception:
                pass
        eff = self._QGraphicsOpacityEffect(w)
        eff.setOpacity(0.42)
        w.setGraphicsEffect(eff)
        anim = self._QVariantAnimation(w)
        anim.setDuration(180)
        anim.setStartValue(0.42)
        anim.setEndValue(1.0)
        anim.setEasingCurve(self._QEasingCurve.OutCubic)
        anim.valueChanged.connect(lambda v, e=eff: e.setOpacity(float(v)))

        def _done():
            w.setGraphicsEffect(None)

        anim.finished.connect(_done)
        self._fade_anim = anim
        anim.start()

    def _set_progress_smooth(self, pct: int):
        pct = max(0, min(100, int(pct)))
        if self._is_offscreen or pct <= self.pg.value():
            if self._pg_anim is not None:
                try:
                    self._pg_anim.stop()
                except Exception:
                    pass
            self.pg.setValue(pct)
            return
        if self._pg_anim is not None:
            try:
                self._pg_anim.stop()
            except Exception:
                pass
        anim = self._QVariantAnimation(self.pg)
        anim.setDuration(140)
        anim.setStartValue(self.pg.value())
        anim.setEndValue(pct)
        anim.setEasingCurve(self._QEasingCurve.OutCubic)
        anim.valueChanged.connect(lambda v: self.pg.setValue(int(v)))
        self._pg_anim = anim
        anim.start()

    def _on_install(self):
        if self.stack.currentIndex() == 2 and not self._done:
            self._switch_page(0)
            self._timeline.set_step(0)
            self.btn_ok.setText('开始安装')
            self.btn_cancel.setText('取消')
            self._update_space()
            return
        if self._done and self._rc == 0:
            if self.cb_launch.isChecked():
                try:
                    os.startfile(os.path.join(self.target, self.meta.get('exe', f'{APP_DIR}.exe')))
                except OSError as exc:
                    from PySide6.QtWidgets import QMessageBox
                    QMessageBox.warning(self.w, APP_NAME, '程序已安装，启动失败：' + str(exc))
                    return
            self.app.quit()
            return
        target = self.ed_path.text().strip()
        if not target:
            return
        if os.path.isdir(target) and os.listdir(target):
            from PySide6.QtWidgets import QMessageBox
            r = QMessageBox.question(
                self.w, f'{APP_NAME} 安装程序',
                f'检测到该目录已有文件:\n{target}\n\n'
                '继续将安全覆盖更新应用文件（个人文件不受影响），是否继续？',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if r != QMessageBox.Yes:
                return
        self._run_install(target)

    def _run_install(self, target: str):
        self.target = target
        self._done = False
        self._installing = True
        self._cancel = False
        desktop = self.cb_shortcut.isChecked()
        add_ctx = self.cb_context_menu.isChecked()
        self._switch_page(1)
        self._timeline.set_step(1)
        self.btn_ok.setEnabled(False)
        self.btn_ok.setText('安装中…')
        self.btn_cancel.setText('取消安装')
        self.pg.setRange(0, 100)
        self.pg.setValue(0)
        self.lbl_pct.setText('0%')
        self.lbl_status.setText('正在准备解压与清单校验…')

        self._last_error = ''

        def worker():
            err_buf = []
            try:
                rc = do_install(
                    self.zip_path, target, self.meta,
                    progress_cb=lambda d, t, n: self.sig_progress.emit(d, t, n),
                    should_cancel=lambda: self._cancel,
                    desktop_shortcut=desktop,
                    context_menu=add_ctx,
                    error_out=err_buf)
            except Exception as e:
                err_buf.append(f'{type(e).__name__}: {e}')
                _log(f'安装异常: {type(e).__name__}: {e}')
                rc = 1
            if err_buf:
                self._last_error = err_buf[-1]
            self.sig_finished.emit(target, rc)

        th = threading.Thread(target=worker, daemon=True)
        th.start()
        self._th = th

    def _on_progress(self, done, total, name):
        pct = int(done * 100 / total) if total else 0
        self._set_progress_smooth(pct)
        self.lbl_pct.setText(f'{pct}%')
        self.lbl_status.setText(
            f'正在写入 ({done}/{total})  {os.path.basename(name)[:42]}')

    def _on_finish(self, target, rc):
        self._installing = False
        self._rc = rc
        self._done = rc == 0
        self._switch_page(2)
        self.btn_ok.setEnabled(True)
        self.btn_cancel.setText('关闭')
        if rc != 0:
            self._timeline.set_step(2, failed=True)
            log_path = os.path.join(tempfile.gettempdir(), 'qingyan_install_log.txt')
            if rc == -1:
                self._status_icon.set_state('warn')
                self.lbl_finish_title.setText('安装已取消')
                self.lbl_finish_sub.setText('您取消了本次安装，原有的程序与个人文件均已完整保留。')
            else:
                self._status_icon.set_state('fail')
                self.lbl_finish_title.setText('安装未完成')
                err_hint = f'\n原因：{self._last_error}' if self._last_error else ''
                self.lbl_finish_sub.setText(
                    '请先关闭正在运行的青雁工作台后重试，或点击「重新安装」返回修改安装路径。' + err_hint
                )
            self.finish_path_lbl.setText(f'目标位置：{target}\n排查日志：{log_path}')
            self.btn_open_target.setText('查看日志')
            self.btn_ok.setText('重新安装')
            return

        self._timeline.set_step(2, failed=False)
        self._status_icon.set_state('ok')
        self._set_progress_smooth(100)
        self.lbl_pct.setText('100%')
        self.lbl_finish_title.setText('安装已完成')
        ver = self.meta.get('version', VERSION)
        self.lbl_finish_sub.setText(f'{APP_NAME} v{ver} 已部署到下方目录，快捷方式与卸载入口已就绪。')
        self.finish_path_lbl.setText(target)
        self.btn_open_target.setText('打开目录')
        self.btn_ok.setText('立即启动' if self.cb_launch.isChecked() else '完成')

    def run(self) -> int:
        self.app.exec()
        return self._rc


def _wizard_stylesheet() -> str:
    return '''
QWidget { font-family: "Microsoft YaHei UI"; font-size: 13px; color: #141C1B; }
QWidget#installerWindow { background: #FAFBFA; }
QFrame#installerRail {
  background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #0C4A4D, stop:1 #093235);
  border-right: 1px solid #0E5457;
}
QLabel#railTitle { font-size: 18px; font-weight: 700; color: #FFFFFF; background: transparent; }
QLabel#railBadge {
  background: rgba(255, 255, 255, 0.14); color: #C5F0EC;
  border: 1px solid rgba(255, 255, 255, 0.18); border-radius: 9px;
  padding: 3px 10px; font-size: 11px; font-weight: 600;
}
QFrame#railInfoCard {
  background: rgba(255, 255, 255, 0.09);
  border: 1px solid rgba(255, 255, 255, 0.15); border-radius: 12px;
}
QLabel#railNote { color: #D4ECEA; font-size: 11px; background: transparent; }

QFrame#installerMain { background: #FAFBFA; }
QFrame#footerDivider { background: #E3E8E5; min-height: 1px; max-height: 1px; border: none; }
QLabel { background: transparent; }
QLabel[role="title"] { font-size: 20px; font-weight: 700; color: #141C1B; }
QLabel[role="section"] { font-weight: 600; font-size: 13px; color: #141C1B; }
QLabel[role="muted"] { color: #5E6D6A; font-size: 12px; }
QLabel[role="warn"] { color: #B45309; font-size: 12px; font-weight: 600; }
QLabel[role="tip"] {
  color: #4D5E5B; font-size: 11px; background: #F2F5F4;
  border: 1px solid #E1E7E4; border-radius: 10px; padding: 10px 12px;
}
QLabel#installPct { font-size: 32px; font-weight: 700; color: #0F6B6B; }

QFrame[surfaceCard="true"] {
  background: #FFFFFF; border: 1px solid #E1E7E4; border-radius: 14px;
}
QLineEdit {
  border: 1px solid #C8D1CC; border-radius: 10px;
  padding: 7px 11px; background: #FFFFFF; min-height: 22px;
}
QLineEdit:focus { border: 2px solid #0F6B6B; padding: 6px 10px; }
QPushButton {
  border: 1px solid #CBD4CF; border-radius: 10px;
  padding: 7px 16px; background: #FFFFFF; color: #141C1B;
}
QPushButton:hover { border-color: #0F6B6B; background: #EEF6F5; }
QPushButton:pressed { background: #E4F2F0; }
QPushButton[ghostBtn="true"] {
  border: 1px solid transparent; background: transparent; color: #5E6D6A; padding: 7px 12px;
}
QPushButton[ghostBtn="true"]:hover { color: #0F6B6B; background: #E4F2F0; }
QPushButton[accent="true"] {
  background: #0F6B6B; color: #FFFFFF; border: 1px solid #0F6B6B;
  font-weight: 600; padding: 8px 24px;
}
QPushButton[accent="true"]:hover { background: #0A5456; border-color: #0A5456; }
QPushButton[accent="true"]:pressed { background: #084244; border-color: #084244; }
QPushButton:disabled { color: #94A3A0; border-color: #E3E8E5; background: #F4F6F5; }
QPushButton[accent="true"]:disabled { background: #CBD5D2; color: #FFFFFF; border-color: #CBD5D2; }

QCheckBox { spacing: 8px; color: #141C1B; }
QProgressBar#installProgress { border: none; border-radius: 5px; background: #E7ECEA; }
QProgressBar#installProgress::chunk { background: #0F6B6B; border-radius: 5px; }
QProgressBar#spaceMeter { border: none; border-radius: 3px; background: #E7ECEA; }
QProgressBar#spaceMeter::chunk { background: #0F6B6B; border-radius: 3px; }
QProgressBar#spaceMeter[tone="warn"]::chunk { background: #D97706; }
QProgressBar#spaceMeter[tone="fail"]::chunk { background: #DC2626; }

QFrame#splashCard {
  background: #FFFFFF; border: 1px solid #DFE5E2; border-radius: 14px;
}
QFrame#splashRibbon {
  background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #0F6B6B, stop:1 #2EC4B6);
  border-top-left-radius: 14px; border-top-right-radius: 14px;
}
'''


# ============================================================ 入口
def _load_embedded(base: str) -> tuple:
    """读取内嵌的 payload.zip 与 meta.json。"""
    pf = os.path.join(base, 'payload.zip')
    mf = os.path.join(base, 'meta.json')
    if not os.path.exists(pf):
        return '', '{}'
    meta = '{}'
    if os.path.exists(mf):
        with open(mf, encoding='utf-8') as fh:
            meta = fh.read().strip()
    return pf, meta


def _show_splash(app):
    """Show a crisp Porcelain & Ink splash card while PyInstaller unpacks onefile runtime."""
    try:
        from PySide6.QtCore import Qt
        from PySide6.QtGui import QPainter
        from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QProgressBar, QVBoxLayout, QWidget

        class _SplashEmblem(QWidget):
            def __init__(self, sz: int = 40, parent=None):
                super().__init__(parent)
                self.setFixedSize(sz, sz)
                self._sz = sz

            def paintEvent(self, _ev):
                p = QPainter(self)
                p.setRenderHint(QPainter.Antialiasing, True)
                _paint_brand_emblem(p, float(self._sz), on_dark=False)
                p.end()

        w = QWidget()
        w.setWindowTitle(f'{APP_NAME} v{VERSION} 安装程序')
        w.setWindowFlags(Qt.SplashScreen | Qt.FramelessWindowHint)
        w.setFixedSize(444, 196)
        w.setStyleSheet(_wizard_stylesheet())

        outer = QVBoxLayout(w)
        outer.setContentsMargins(0, 0, 0, 0)
        card = QFrame()
        card.setObjectName('splashCard')
        cv = QVBoxLayout(card)
        cv.setContentsMargins(0, 0, 0, 18)
        cv.setSpacing(10)

        ribbon = QFrame()
        ribbon.setObjectName('splashRibbon')
        ribbon.setFixedHeight(8)
        cv.addWidget(ribbon)

        body = QVBoxLayout()
        body.setContentsMargins(24, 12, 24, 0)
        body.setSpacing(10)

        brand_wrap = QWidget()
        brand_row = QHBoxLayout(brand_wrap)
        brand_row.setContentsMargins(0, 0, 0, 0)
        brand_row.setSpacing(14)
        brand_row.addStretch(1)
        brand_row.addWidget(_SplashEmblem(42), 0, Qt.AlignVCenter)
        txt_box = QWidget()
        txt_col = QVBoxLayout(txt_box)
        txt_col.setContentsMargins(0, 0, 0, 0)
        txt_col.setSpacing(3)
        t = QLabel(f'{APP_NAME}  v{VERSION}')
        t.setProperty('role', 'title')
        tip = QLabel('正在准备安装环境，请稍候…')
        tip.setProperty('role', 'muted')
        txt_col.addWidget(t)
        txt_col.addWidget(tip)
        brand_row.addWidget(txt_box, 0, Qt.AlignVCenter)
        brand_row.addStretch(1)
        body.addWidget(brand_wrap)

        body.addSpacing(4)
        bar = QProgressBar()
        bar.setObjectName('installProgress')
        bar.setTextVisible(False)
        bar.setFixedHeight(6)
        bar.setRange(0, 0)
        body.addWidget(bar)
        cv.addLayout(body)
        outer.addWidget(card)

        w.show()
        app.processEvents()
        return w
    except Exception as e:
        _log(f'splash 跳过: {e}')
        return None


def parse_installer_args(argv) -> dict:
    """Parse installer CLI flags safely without misinterpreting drive letters like S:\\ or U:\\."""
    argv = list(argv or ())

    def flag(a: str) -> str:
        s = str(a).strip().strip('"')
        if not s:
            return ''
        # Explicit switch prefixes: /S, -S, --silent, /CONTEXTMENU, etc.
        if s.startswith(('/', '-')):
            body = s.lstrip('/-').split('=', 1)[0].split(':', 1)[0]
            return body.upper()
        # Git Bash mangled single-letter switch form only (e.g. 'S:/' or 'U:/')
        if re.fullmatch(r'[A-Za-z]:/', s.replace('\\', '/')):
            return s[0].upper()
        return ''

    flags = {flag(a) for a in argv}
    silent = bool(flags & {'S', 'SILENT'})
    do_uninstall = bool(flags & {'U', 'UNINSTALL'})
    add_ctx = 'CONTEXTMENU' in flags
    no_shortcuts = 'NOSHORTCUTS' in flags

    custom = ''
    for a in argv:
        s = str(a).strip().strip('"')
        m = re.match(r'^(?:/DIR=|-DIR=|/D=|-D=)(.+)$', s, re.IGNORECASE)
        if m:
            custom = m.group(1).strip().strip('"')
            break
    if custom:
        if re.match(r'^/[A-Za-z]:', custom):
            custom = custom[1:]
        custom = os.path.normpath(custom)

    return {
        'silent': silent,
        'uninstall': do_uninstall,
        'context_menu': add_ctx,
        'no_shortcuts': no_shortcuts,
        'dir': custom,
    }


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    parsed = parse_installer_args(argv)
    silent = parsed['silent']
    do_uninstall = parsed['uninstall']
    add_ctx = parsed['context_menu']
    custom = parsed['dir']
    if custom:
        _log(f'custom target={custom}')

    base = getattr(sys, '_MEIPASS', None) or os.path.dirname(sys.executable)
    zip_path, meta_json = _load_embedded(base)
    if not zip_path:
        print('这是安装器内部组件, 请运行完整的「安装包.exe」。')
        return 1
    meta = json.loads(meta_json)
    if parsed['no_shortcuts']:
        meta['shortcuts'] = False

    # ---- 卸载
    if do_uninstall:
        tgt = custom or default_install_dir()
        try:
            uninstall(tgt)
            return 0
        except Exception as exc:
            _log(f'静默卸载失败: {exc}')
            print(f'uninstall failed: {exc}')
            return 1

    # ---- 静默安装
    if silent:
        tgt = custom or default_install_dir()
        if not _writable(os.path.dirname(tgt) or tgt):
            print(f'目标目录不可写: {tgt}')
            return 1
        _log(f'silent install -> {tgt}')
        rc = do_install(zip_path, tgt, meta, context_menu=add_ctx)
        print('installed' if rc == 0 else f'failed rc={rc}')
        return rc

    # ---- 交互式安装向导
    try:
        from PySide6.QtWidgets import QApplication
        _app = QApplication.instance() or QApplication(sys.argv)
        _sp = _show_splash(_app)
        wiz = InstallWizard(zip_path, meta, splash=_sp)
        if custom:
            wiz.ed_path.setText(custom)
        return wiz.run()
    except ImportError as e:
        _log(f'向导不可用({e}), 回退到静默安装')
        rc = do_install(zip_path, custom or default_install_dir(), meta, context_menu=add_ctx)
        return rc


if __name__ == '__main__':
    sys.exit(main())
