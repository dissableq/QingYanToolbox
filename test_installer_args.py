# -*- coding: utf-8 -*-
"""安装器参数解析测试（直接调用真实 installer_entry.parse_installer_args）。"""
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import installer_entry as IE

BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_testinstall')
if os.path.isdir(BASE):
    shutil.rmtree(BASE, ignore_errors=True)
os.makedirs(BASE)

ok = fail = 0


def check(name, cond, detail=''):
    global ok, fail
    if cond:
        ok += 1
        print('PASS', name)
    else:
        fail += 1
        print('FAIL', name, '::', detail)


try:
    BS = chr(92)

    p = IE.parse_installer_args(['/SILENT', '/SUPPRESSMSGBOXES', '/NORESTART'])
    check('SILENT 开关被识别', p['silent'] and not p['uninstall'] and not p['dir'], p)

    p = IE.parse_installer_args(['/S', '/DIR=D:' + BS + 'qy315_probe', '/CONTEXTMENU', '/NOSHORTCUTS'])
    check('/S /DIR= /CONTEXTMENU /NOSHORTCUTS',
          p['silent'] and p['context_menu'] and p['no_shortcuts'] and p['dir'].endswith('qy315_probe'), p)

    p = IE.parse_installer_args(['/SILENT', '/DIR=D:' + BS + '探针'])
    check('/DIR= 不产生 IR= 残路径', not p['dir'].startswith('IR=') and p['dir'].endswith('探针'), p)

    p = IE.parse_installer_args(['/SILENT', '/DIR=C:' + BS + 'Program Files' + BS + '青雁'])
    check('/DIR= 含空格的路径', 'Program Files' in p['dir'] and p['dir'].endswith('青雁'), p)

    p = IE.parse_installer_args(['/SILENT', '/DIR=/D:/x'])
    check('/DIR=/D:/x 前导斜杠被剥掉', not p['dir'].startswith('/D:') and p['dir'].endswith('x'), p)

    p = IE.parse_installer_args(['/SILENT', '/D=D:' + BS + 'a'])
    check('/D= 兼容形式', p['dir'].endswith('a'), p)

    p = IE.parse_installer_args(['/SILENT', '-D=D:' + BS + 'b'])
    check('-D= 兼容形式', p['dir'].endswith('b'), p)

    p = IE.parse_installer_args(['/UNINSTALL'])
    check('UNINSTALL 开关被识别', p['uninstall'] and not p['silent'], p)

    p = IE.parse_installer_args(['-U'])
    check('-U 开关被识别', p['uninstall'] and not p['silent'], p)

    # 回归: 盘符 S:\ 与 U:\ 不能被误判为静默安装/卸载开关
    p = IE.parse_installer_args([r'S:\Apps\QingYan', r'U:\Backup'])
    check('盘符路径 S:\\ U:\\ 不误判为开关', not p['silent'] and not p['uninstall'], p)

    p = IE.parse_installer_args(['S:/'])
    check('Git Bash 形态 S:/ 识别为静默', p['silent'] and not p['uninstall'], p)

    p = IE.parse_installer_args(['/SILENT', '/LOG=D:' + BS + 'l.txt'])
    check('无 /DIR= 时 dir 为空', p['dir'] == '', p)

    check('_writable 对真实可写目录为真', IE._writable(BASE), BASE)
    check('_writable 对不存在路径的祖先判断',
          IE._writable(os.path.join(BASE, 'no', 'such', 'deep')) is True, BASE)
    check('_writable 对空串为假', not IE._writable(''), '')

    d = IE.default_install_dir()
    check('默认安装目录为绝对路径且含应用目录名', os.path.isabs(d) and IE.APP_DIR in d, d)

    already = os.path.join(BASE, IE.APP_DIR)
    check('_normalize_browse_dir 不重复拼接应用目录名',
          IE._normalize_browse_dir(already) == os.path.normpath(already), already)
finally:
    shutil.rmtree(BASE, ignore_errors=True)

print(f'\nRESULT: {ok} passed, {fail} failed')
sys.exit(1 if fail else 0)
