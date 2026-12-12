# -*- coding: utf-8 -*-
"""AST-validated & audit-hook-guarded Python sandbox for complex AI batch tasks."""
from __future__ import annotations

import ast
import builtins
import collections
import csv
import datetime
import io
import json
import math
import os
import re
import shutil
import statistics
import tempfile
import threading
import traceback

from engine import ai_builders
from engine.extra_ops import desensitize_text

ALLOWED_MODULES = frozenset({
    're', 'json', 'csv', 'math', 'statistics', 'datetime', 'collections',
    'itertools', 'functools', 'decimal', 'fractions', 'io', 'zipfile',
    'xml', 'html', 'unicodedata', 'hashlib', 'textwrap', 'difflib',
    'copy', 'operator', 'string', 'base64', 'struct', 'random', 'pathlib',
    'os.path',
    'docx', 'docxcompose', 'openpyxl', 'pptx', 'pypdf', 'pymupdf', 'fitz',
    'PIL', 'reportlab', 'lxml', 'chardet', 'charset_normalizer',
    'engine.extra_ops', 'engine.ocr_ops', 'engine.office_ops',
    'engine.merge_ops', 'engine.ops', 'engine.convert_ops',
    'engine.safety', 'engine.ai_builders',
})

FORBIDDEN_NAMES = frozenset({
    'eval', 'exec', 'compile', '__import__', 'breakpoint', 'input',
    'globals', 'locals', 'vars', 'memoryview', 'setattr', 'delattr',
})

_SAFE_ROOTS = {m for m in ALLOWED_MODULES if '.' not in m} | {'xml', 'html', 'PIL', 'docx', 'openpyxl', 'pptx'}

_HOOK_LOCK = threading.Lock()
_HOOK_INSTALLED = False
_SANDBOX_THREADS: dict[int, dict] = {}

_WRITE_OPEN_FLAGS = (
    os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND
)


def _is_within(path_str, base_real: str) -> bool:
    if isinstance(path_str, bytes):
        path_str = os.fsdecode(path_str)
    if not isinstance(path_str, (str, os.PathLike)):
        return False
    try:
        real = os.path.realpath(os.path.abspath(os.fspath(path_str)))
        return os.path.commonpath([base_real, real]) == base_real
    except Exception:
        return False


def _sandbox_audit_hook(event: str, args: tuple) -> None:
    tid = threading.get_ident()
    state = _SANDBOX_THREADS.get(tid)
    if state is None:
        return

    if (event in ('os.system', 'os.startfile', 'subprocess.Popen', 'ctypes.dlopen')
            or event.startswith(('winreg.', 'os.spawn', 'os.exec', 'os.fork'))):
        raise PermissionError(f'沙箱禁止系统调用或启动外部进程: {event}')

    if event in ('socket.connect', 'socket.getaddrinfo', 'socket.sendto',
                 'urllib.Request', 'http.client.connect'):
        if not state.get('allow_net'):
            raise PermissionError(f'沙箱禁止脚本直接发起网络请求: {event}')
        return

    out_dir = state['out_dir']
    if event == 'open' and args:
        path = args[0]
        mode = args[1] if len(args) > 1 else None
        flags = args[2] if len(args) > 2 else None
        if isinstance(path, int):
            return
        is_write = False
        if isinstance(mode, str) and any(ch in mode for ch in ('w', 'a', 'x', '+')):
            is_write = True
        if isinstance(flags, int) and (flags & _WRITE_OPEN_FLAGS):
            is_write = True
        if is_write and not _is_within(path, out_dir):
            raise PermissionError(f'沙箱禁止向输出目录之外写入文件: {path}')
        return

    if event in ('os.remove', 'os.unlink', 'os.rmdir', 'os.mkdir', 'os.chmod',
                 'shutil.rmtree') and args:
        target = args[0]
        if not _is_within(target, out_dir):
            raise PermissionError(f'沙箱禁止修改输出目录之外的路径: {target}')
        return

    if event in ('os.rename', 'os.replace', 'shutil.move') and len(args) >= 2:
        src, dst = args[0], args[1]
        if not (_is_within(src, out_dir) and _is_within(dst, out_dir)):
            raise PermissionError(f'沙箱禁止移动或覆盖输出目录之外的文件: {src} -> {dst}')


def _install_audit_hook() -> None:
    global _HOOK_INSTALLED
    if _HOOK_INSTALLED:
        return
    with _HOOK_LOCK:
        if not _HOOK_INSTALLED:
            import sys
            _orig_gettempdir = tempfile.gettempdir
            _orig_gettempdirb = tempfile.gettempdirb

            def _sandbox_gettempdir():
                st = _SANDBOX_THREADS.get(threading.get_ident())
                return st['work_tmp'] if st is not None else _orig_gettempdir()

            def _sandbox_gettempdirb():
                st = _SANDBOX_THREADS.get(threading.get_ident())
                return os.fsencode(st['work_tmp']) if st is not None else _orig_gettempdirb()

            tempfile.gettempdir = _sandbox_gettempdir
            tempfile.gettempdirb = _sandbox_gettempdirb
            sys.addaudithook(_sandbox_audit_hook)
            _HOOK_INSTALLED = True


def _is_module_allowed(mod_name: str) -> bool:
    if not mod_name:
        return False
    if mod_name in ALLOWED_MODULES:
        return True
    for allowed in ALLOWED_MODULES:
        if mod_name == allowed or mod_name.startswith(allowed + '.'):
            # Reject raw 'os' except 'os.path'
            if allowed == 'os.path' and not (mod_name == 'os.path' or mod_name.startswith('os.path.')):
                return False
            return True
    return False


def validate_script_ast(code: str) -> ast.Module:
    """Validate script AST against module allowlist and attribute/builtin escape vectors."""
    src = (code or '').strip()
    if not src:
        raise ValueError('沙箱脚本为空')
    tree = ast.parse(src, mode='exec')
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if not _is_module_allowed(alias.name):
                    raise ValueError(f'沙箱禁止导入模块: {alias.name}')
        elif isinstance(node, ast.ImportFrom):
            if node.level and node.level > 0:
                raise ValueError('沙箱禁止相对导入')
            mod = node.module or ''
            if mod == 'os':
                if not all(a.name == 'path' for a in node.names):
                    raise ValueError('沙箱仅允许 from os import path，禁止直接导入 os')
            elif not _is_module_allowed(mod):
                raise ValueError(f'沙箱禁止从模块导入: {mod}')
        elif isinstance(node, ast.Attribute):
            if node.attr.startswith('__'):
                raise ValueError(f'沙箱禁止访问双下划线属性: {node.attr}')
        elif isinstance(node, ast.Name):
            if node.id in FORBIDDEN_NAMES:
                raise ValueError(f'沙箱禁止调用内建符号: {node.id}')
    return tree


class _SafePyMuPDFDoc:
    def __init__(self, doc, out_real: str):
        self._doc = doc
        self._out_real = out_real

    def save(self, filename, *args, **kwargs):
        if not _is_within(filename, self._out_real):
            raise PermissionError(f'沙箱禁止保存 PDF 到输出目录之外: {filename}')
        return self._doc.save(filename, *args, **kwargs)

    def __getattr__(self, item: str):
        if item.startswith('_'):
            raise AttributeError(item)
        return getattr(self._doc, item)

    def __len__(self):
        return len(self._doc)

    def __iter__(self):
        return iter(self._doc)

    def __getitem__(self, idx):
        return self._doc[idx]

    def __enter__(self):
        self._doc.__enter__()
        return self

    def __exit__(self, *args):
        return self._doc.__exit__(*args)


class _SafePyMuPDF:
    def __init__(self, out_real: str):
        import pymupdf
        self._mod = pymupdf
        self._out_real = out_real

    def open(self, *args, **kwargs):
        return _SafePyMuPDFDoc(self._mod.open(*args, **kwargs), self._out_real)

    def Document(self, *args, **kwargs):
        return _SafePyMuPDFDoc(self._mod.Document(*args, **kwargs), self._out_real)

    def __getattr__(self, item: str):
        if item.startswith('_'):
            raise AttributeError(item)
        return getattr(self._mod, item)


def _snapshot_tree(root: str) -> dict[str, tuple[int, int]]:
    snap: dict[str, tuple[int, int]] = {}
    if not os.path.isdir(root):
        return snap
    for dp, dns, fns in os.walk(root):
        dns[:] = [d for d in dns if d != '_work_tmp']
        for fn in fns:
            p = os.path.join(dp, fn)
            try:
                st = os.stat(p)
                snap[os.path.abspath(p)] = (st.st_mtime_ns, st.st_size)
            except OSError:
                pass
    return snap


def run_sandbox_script(code: str, input_files: list, out_dir: str,
                       ai_ask_fn=None, use_ocr: bool = True, cancel=None) -> dict:
    """Execute AST-verified Python script inside an output-confined audit sandbox."""
    import docx
    import openpyxl
    from PIL import Image, ImageDraw, ImageFilter, ImageOps
    from pptx import Presentation

    out_real = os.path.realpath(os.path.abspath(out_dir))
    os.makedirs(out_real, exist_ok=True)
    work_tmp = os.path.join(out_real, '_work_tmp')
    os.makedirs(work_tmp, exist_ok=True)
    before = _snapshot_tree(out_real)

    logs = io.StringIO()
    tid = threading.get_ident()
    _install_audit_hook()

    def _safe_print(*args, **kwargs):
        kwargs['file'] = logs
        builtins.print(*args, **kwargs)

    def _safe_open(file, mode='r', *args, **kwargs):
        if any(ch in str(mode or 'r') for ch in ('w', 'a', 'x', '+')):
            if not _is_within(file, out_real):
                raise PermissionError(f'沙箱禁止写入输出目录之外: {file}')
            os.makedirs(os.path.dirname(os.path.realpath(os.path.abspath(os.fspath(file)))), exist_ok=True)
        return builtins.open(file, mode, *args, **kwargs)

    def _safe_getattr(obj, name, *default):
        if isinstance(name, str) and name.startswith('_'):
            raise PermissionError(f'沙箱禁止通过 getattr 访问内部属性: {name}')
        return builtins.getattr(obj, name, *default)

    def _safe_type(*args):
        if len(args) != 1:
            raise PermissionError('沙箱仅允许单参数 type(obj)')
        return builtins.type(args[0])

    safe_pymupdf = _SafePyMuPDF(out_real)

    def _safe_import(name, globals=None, locals=None, fromlist=(), level=0):
        if level and level > 0:
            raise ImportError('沙箱禁止相对导入')
        if name == 'os' and fromlist and all(f == 'path' for f in fromlist):
            return builtins.__import__('os', globals, locals, ('path',), 0)
        if not _is_module_allowed(name):
            raise ImportError(f'沙箱禁止导入模块: {name}')
        if name in ('pymupdf', 'fitz') and not fromlist:
            return safe_pymupdf
        return builtins.__import__(name, globals, locals, fromlist, 0)

    safe_builtins = {
        '__import__': _safe_import,
        'open': _safe_open,
        'print': _safe_print,
        'getattr': _safe_getattr,
        'hasattr': builtins.hasattr,
        'type': _safe_type,
        'isinstance': builtins.isinstance,
        'issubclass': builtins.issubclass,
        'len': builtins.len,
        'range': builtins.range,
        'enumerate': builtins.enumerate,
        'zip': builtins.zip,
        'map': builtins.map,
        'filter': builtins.filter,
        'sorted': builtins.sorted,
        'reversed': builtins.reversed,
        'min': builtins.min,
        'max': builtins.max,
        'sum': builtins.sum,
        'any': builtins.any,
        'all': builtins.all,
        'abs': builtins.abs,
        'round': builtins.round,
        'divmod': builtins.divmod,
        'pow': builtins.pow,
        'int': builtins.int,
        'float': builtins.float,
        'str': builtins.str,
        'bool': builtins.bool,
        'bytes': builtins.bytes,
        'bytearray': builtins.bytearray,
        'list': builtins.list,
        'dict': builtins.dict,
        'set': builtins.set,
        'frozenset': builtins.frozenset,
        'tuple': builtins.tuple,
        'slice': builtins.slice,
        'iter': builtins.iter,
        'next': builtins.next,
        'chr': builtins.chr,
        'ord': builtins.ord,
        'repr': builtins.repr,
        'ascii': builtins.ascii,
        'format': builtins.format,
        'id': builtins.id,
        'hash': builtins.hash,
        'callable': builtins.callable,
        'Exception': builtins.Exception,
        'ValueError': builtins.ValueError,
        'TypeError': builtins.TypeError,
        'KeyError': builtins.KeyError,
        'IndexError': builtins.IndexError,
        'RuntimeError': builtins.RuntimeError,
        'FileNotFoundError': builtins.FileNotFoundError,
        'PermissionError': builtins.PermissionError,
        'StopIteration': builtins.StopIteration,
        'ZeroDivisionError': builtins.ZeroDivisionError,
        'True': True,
        'False': False,
        'None': None,
    }

    def _out_path(rel_name: str, unique: bool = False) -> str:
        return ai_builders.resolve_out_path(out_real, rel_name, unique=unique)

    def _read_text(path: str, max_chars: int = 30000) -> str:
        from engine.ai_ops import extract_file_text
        return extract_file_text(path, max_chars=max_chars, use_ocr=use_ocr)

    def _ocr_text(path: str) -> str:
        from engine.ocr_ops import ocr_image_to_text, ocr_pdf_pages
        ext = os.path.splitext(path)[1].lower()
        if ext == '.pdf':
            return '\n'.join(txt for _p, txt in ocr_pdf_pages(path) if txt.strip())
        return ocr_image_to_text(path)

    def _desensitize(txt: str) -> str:
        masked, _cnt = desensitize_text(str(txt or ''))
        return masked

    def _save_docx(rel_name: str, title: str = '', blocks=None, content: str = '') -> str:
        return ai_builders.build_docx(_out_path(rel_name), title=title, blocks=blocks, content=content)

    def _save_xlsx(rel_name: str, sheets: list) -> str:
        return ai_builders.build_xlsx(_out_path(rel_name), sheets)

    def _save_pptx(rel_name: str, slides: list) -> str:
        return ai_builders.build_pptx(_out_path(rel_name), slides)

    def _save_pdf(rel_name: str, title: str = '', content: str = '', blocks=None) -> str:
        return ai_builders.build_pdf(_out_path(rel_name), title=title, content=content, blocks=blocks)

    def _save_text(rel_name: str, content: str, encoding: str = 'utf-8') -> str:
        return ai_builders.build_text(_out_path(rel_name), content, encoding=encoding)

    def _safe_copy(src: str, rel_dst: str) -> str:
        dst = _out_path(rel_dst)
        shutil.copy2(src, dst)
        return dst

    def _ai_ask(prompt: str) -> str:
        if cancel and cancel():
            raise RuntimeError('任务已取消')
        if ai_ask_fn is None:
            raise RuntimeError('当前未配置 AI 模型，无法在脚本中调用 ai_ask')
        st = _SANDBOX_THREADS.get(tid)
        if st is not None:
            st['allow_net'] = True
        try:
            return str(ai_ask_fn(str(prompt)))
        finally:
            if st is not None:
                st['allow_net'] = False

    env_globals = {
        '__builtins__': safe_builtins,
        'INPUT_FILES': list(input_files or []),
        'OUT_DIR': out_real,
        'out_path': _out_path,
        'read_text': _read_text,
        'ocr_text': _ocr_text,
        'desensitize': _desensitize,
        'save_docx': _save_docx,
        'save_xlsx': _save_xlsx,
        'save_pptx': _save_pptx,
        'save_pdf': _save_pdf,
        'save_text': _save_text,
        'safe_copy': _safe_copy,
        'ai_ask': _ai_ask,
        'os_path': os.path,
        're': re,
        'json': json,
        'csv': csv,
        'math': math,
        'statistics': statistics,
        'datetime': datetime,
        'collections': collections,
        'docx': docx,
        'openpyxl': openpyxl,
        'Presentation': Presentation,
        'pymupdf': safe_pymupdf,
        'Image': Image,
        'ImageDraw': ImageDraw,
        'ImageFilter': ImageFilter,
        'ImageOps': ImageOps,
    }

    err_msg = ''
    ok = False
    _SANDBOX_THREADS[tid] = {'out_dir': out_real, 'work_tmp': work_tmp, 'allow_net': False}
    try:
        tree = validate_script_ast(code)
        compiled = compile(tree, '<ai_sandbox>', 'exec')
        exec(compiled, env_globals, env_globals)
        ok = True
    except Exception:
        err_msg = traceback.format_exc(limit=8)
    finally:
        _SANDBOX_THREADS.pop(tid, None)
        if os.path.isdir(work_tmp):
            shutil.rmtree(work_tmp, ignore_errors=True)

    after = _snapshot_tree(out_real)
    created = sorted(p for p, meta in after.items() if before.get(p) != meta)
    return {
        'ok': ok,
        'logs': logs.getvalue(),
        'error': err_msg,
        'created_files': created,
    }
