# -*- coding: utf-8 -*-
"""AST-validated & subprocess-isolated Python sandbox for complex AI batch tasks."""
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
import queue
import re
import shutil
import site
import statistics
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import uuid

from engine import ai_builders
from engine.extra_ops import desensitize_text
from engine.store import data_dir

ALLOWED_MODULES = frozenset({
    're', 'json', 'csv', 'math', 'statistics', 'datetime', 'collections',
    'itertools', 'functools', 'decimal', 'fractions', 'io', 'zipfile',
    'xml', 'html', 'unicodedata', 'hashlib', 'textwrap', 'difflib',
    'copy', 'operator', 'string', 'base64', 'struct', 'random', 'pathlib',
    'os.path',
    'docx', 'docxcompose', 'openpyxl', 'pptx', 'pypdf', 'pymupdf', 'fitz',
    'PIL', 'reportlab', 'lxml', 'charset_normalizer',
    'engine.extra_ops', 'engine.ocr_ops', 'engine.office_ops',
    'engine.merge_ops', 'engine.ops', 'engine.convert_ops',
    'engine.safety', 'engine.ai_builders',
    'engine.reconcile_ops', 'engine.imposition_ops', 'engine.invoice_ops',
    'engine.mail_merge_ops', 'engine.stamp_ops', 'engine.archive_ops',
})

FORBIDDEN_NAMES = frozenset({
    'eval', 'exec', 'compile', '__import__', 'breakpoint', 'input',
    'globals', 'locals', 'vars', 'memoryview', 'setattr', 'delattr',
})

_PROJECT_ROOT = os.path.realpath(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
_PROTO_ASK = '__QY_AI_ASK__:'
_PROTO_RES = '__QY_RESULT__:'

_HOOK_LOCK = threading.Lock()
_HOOK_INSTALLED = False
_SANDBOX_THREADS: dict[int, dict] = {}
_PROCESS_SANDBOX_STATE: dict | None = None
_MAX_AI_ASKS = 40
_FORBIDDEN_ATTR_MODULES = frozenset({
    'os', 'threading', '_thread', 'subprocess', 'ctypes', 'socket', 'winreg', 'format_map',
})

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


def _build_read_allowlist(input_files: list, out_real: str) -> dict:
    allowed_files: set[str] = set()
    input_dirs: list[str] = []
    for p in (input_files or ()):
        if not p:
            continue
        try:
            real = os.path.realpath(os.path.abspath(os.fspath(p)))
        except Exception:
            continue
        if os.path.isdir(real):
            input_dirs.append(real)
        else:
            allowed_files.add(os.path.normcase(real))

    runtime_candidates = [
        os.path.join(_PROJECT_ROOT, 'engine'),
        sys.prefix,
        sys.base_prefix,
        sys.exec_prefix,
        sys.base_exec_prefix,
        os.path.dirname(os.path.abspath(sys.executable)),
        getattr(sys, '_MEIPASS', ''),
        os.environ.get('SystemRoot', ''),
        os.environ.get('windir', ''),
    ]
    try:
        runtime_candidates.extend(site.getsitepackages())
    except Exception:
        pass
    try:
        user_site = site.getusersitepackages()
        if user_site:
            runtime_candidates.append(user_site)
    except Exception:
        pass

    runtime_dirs: list[str] = []
    seen_rt: set[str] = set()
    for d in runtime_candidates:
        if not d:
            continue
        try:
            rd = os.path.realpath(os.path.abspath(d))
        except Exception:
            continue
        norm = os.path.normcase(rd)
        if os.path.isdir(rd) and norm not in seen_rt:
            seen_rt.add(norm)
            runtime_dirs.append(rd)

    denied_appdata = ''
    try:
        denied_appdata = os.path.realpath(os.path.abspath(data_dir()))
    except Exception:
        denied_appdata = ''

    return {
        'out_dir': out_real,
        'allowed_files': allowed_files,
        'input_dirs': input_dirs,
        'runtime_dirs': runtime_dirs,
        'denied_appdata': denied_appdata,
    }


def _is_read_allowed(path_str, state: dict) -> bool:
    if isinstance(path_str, int):
        return True
    if isinstance(path_str, bytes):
        path_str = os.fsdecode(path_str)
    if not isinstance(path_str, (str, os.PathLike)):
        return False
    try:
        fsp = os.fspath(path_str)
        if os.path.normcase(fsp) == os.path.normcase(os.devnull):
            return True
        real = os.path.realpath(os.path.abspath(fsp))
    except Exception:
        return False

    norm = os.path.normcase(real)
    if norm in state.get('allowed_files', ()):
        return True
    out_dir = state.get('out_dir', '')
    if out_dir and _is_within(real, out_dir):
        return True
    for d in state.get('input_dirs', ()):
        if _is_within(real, d):
            return True
    denied_appdata = state.get('denied_appdata', '')
    if denied_appdata and _is_within(real, denied_appdata):
        return False
    for d in state.get('runtime_dirs', ()):
        if _is_within(real, d):
            return True
    return False


def _sandbox_audit_hook(event: str, args: tuple) -> None:
    tid = threading.get_ident()
    state = _SANDBOX_THREADS.get(tid) or _PROCESS_SANDBOX_STATE
    if state is None:
        return

    if (event in ('os.system', 'os.startfile', 'os.symlink', 'os.link', 'os.chown',
                  'subprocess.Popen', 'ctypes.dlopen', 'ctypes.dlsym')
            or event.startswith(('winreg.', 'os.spawn', 'os.exec', 'os.fork'))):
        raise PermissionError(f'沙箱禁止系统调用或启动外部进程: {event}')

    if event in ('os.listdir', 'os.scandir') and args:
        if not _is_read_allowed(args[0], state):
            raise PermissionError(f'沙箱禁止枚举输入文件与输出目录之外的路径: {args[0]}')
        return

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
        if is_write:
            if not _is_within(path, out_dir):
                raise PermissionError(f'沙箱禁止向输出目录之外写入文件: {path}')
        elif not _is_read_allowed(path, state):
            raise PermissionError(f'沙箱禁止读取输入文件与输出目录之外的路径: {path}')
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
            _orig_gettempdir = tempfile.gettempdir
            _orig_gettempdirb = tempfile.gettempdirb

            def _sandbox_gettempdir():
                st = _SANDBOX_THREADS.get(threading.get_ident()) or _PROCESS_SANDBOX_STATE
                return st['work_tmp'] if st is not None else _orig_gettempdir()

            def _sandbox_gettempdirb():
                st = _SANDBOX_THREADS.get(threading.get_ident()) or _PROCESS_SANDBOX_STATE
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
            if node.attr in _FORBIDDEN_ATTR_MODULES:
                raise ValueError(f'沙箱禁止访问受限属性: {node.attr}')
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
    def __init__(self, out_real: str, rw_state: dict):
        import pymupdf
        self._mod = pymupdf
        self._out_real = out_real
        self._rw_state = rw_state

    def _guard_open_target(self, args: tuple, kwargs: dict) -> None:
        target = args[0] if args else kwargs.get('filename')
        if target is not None and isinstance(target, (str, bytes, os.PathLike)):
            if not _is_read_allowed(target, self._rw_state):
                raise PermissionError(f'沙箱禁止读取输入文件与输出目录之外的路径: {target}')

    def open(self, *args, **kwargs):
        self._guard_open_target(args, kwargs)
        return _SafePyMuPDFDoc(self._mod.open(*args, **kwargs), self._out_real)

    def Document(self, *args, **kwargs):
        self._guard_open_target(args, kwargs)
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


def _execute_in_current_process(
    code: str,
    input_files: list,
    out_dir: str,
    ai_ask_fn=None,
    use_ocr: bool = True,
    cancel=None,
    cleanup_work_tmp: bool = True,
    process_wide: bool = False,
) -> dict:
    """Execute AST-verified Python script inside the current thread's audit sandbox."""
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

    rw_state = _build_read_allowlist(input_files, out_real)
    rw_state['work_tmp'] = work_tmp
    rw_state['allow_net'] = False

    def _safe_print(*args, **kwargs):
        kwargs['file'] = logs
        builtins.print(*args, **kwargs)

    def _safe_open(file, mode='r', *args, **kwargs):
        m = str(mode or 'r')
        if any(ch in m for ch in ('w', 'a', 'x', '+')):
            if not _is_within(file, out_real):
                raise PermissionError(f'沙箱禁止写入输出目录之外: {file}')
            os.makedirs(os.path.dirname(os.path.realpath(os.path.abspath(os.fspath(file)))), exist_ok=True)
        elif not _is_read_allowed(file, rw_state):
            raise PermissionError(f'沙箱禁止读取输入文件与输出目录之外的路径: {file}')
        return builtins.open(file, mode, *args, **kwargs)

    def _safe_getattr(obj, name, *default):
        if isinstance(name, str) and name.startswith('_'):
            raise PermissionError(f'沙箱禁止通过 getattr 访问内部属性: {name}')
        return builtins.getattr(obj, name, *default)

    def _safe_type(*args):
        if len(args) != 1:
            raise PermissionError('沙箱仅允许单参数 type(obj)')
        return builtins.type(args[0])

    safe_pymupdf = _SafePyMuPDF(out_real, rw_state)

    def _safe_import(name, globals=None, locals=None, fromlist=(), level=0):
        if level and level > 0:
            raise ImportError('沙箱禁止相对导入')
        if name == 'os' and fromlist and all(f == 'path' for f in fromlist):
            return builtins.__import__('os', globals, locals, ('path',), 0)
        if not _is_module_allowed(name):
            raise ImportError(f'沙箱禁止导入模块: {name}')
        if name.startswith(('pymupdf.', 'fitz.')):
            raise ImportError(f'沙箱禁止导入子模块: {name}')
        if name in ('pymupdf', 'fitz'):
            if fromlist and any(str(item).startswith('_') for item in fromlist):
                raise ImportError('沙箱禁止导入内部属性')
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
        if not _is_read_allowed(path, rw_state):
            raise PermissionError(f'沙箱禁止读取输入文件与输出目录之外的路径: {path}')
        from engine.ai_ops import extract_file_text
        return extract_file_text(path, max_chars=max_chars, use_ocr=use_ocr)

    def _ocr_text(path: str) -> str:
        if not _is_read_allowed(path, rw_state):
            raise PermissionError(f'沙箱禁止读取输入文件与输出目录之外的路径: {path}')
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
        if not _is_read_allowed(src, rw_state):
            raise PermissionError(f'沙箱禁止复制输入文件与输出目录之外的路径: {src}')
        dst = _out_path(rel_dst)
        shutil.copy2(src, dst)
        return dst

    def _ai_ask(prompt: str) -> str:
        if cancel and cancel():
            raise RuntimeError('任务已取消')
        if ai_ask_fn is None:
            raise RuntimeError('当前未配置 AI 模型，无法在脚本中调用 ai_ask')
        return str(ai_ask_fn(str(prompt)))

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

    global _PROCESS_SANDBOX_STATE
    prev_proc_state = _PROCESS_SANDBOX_STATE
    err_msg = ''
    ok = False
    _SANDBOX_THREADS[tid] = rw_state
    if process_wide:
        _PROCESS_SANDBOX_STATE = rw_state
    try:
        tree = validate_script_ast(code)
        compiled = compile(tree, '<ai_sandbox>', 'exec')
        exec(compiled, env_globals, env_globals)
        ok = True
    except Exception:
        err_msg = traceback.format_exc(limit=8)
    finally:
        _SANDBOX_THREADS.pop(tid, None)
        if process_wide:
            _PROCESS_SANDBOX_STATE = prev_proc_state
        if cleanup_work_tmp and os.path.isdir(work_tmp):
            shutil.rmtree(work_tmp, ignore_errors=True)

    after = _snapshot_tree(out_real)
    created = sorted(p for p, meta in after.items() if before.get(p) != meta)
    return {
        'ok': ok,
        'logs': logs.getvalue(),
        'error': err_msg,
        'created_files': created,
    }


def _run_worker_cli(job_path: str) -> int:
    """Subprocess entrypoint for isolated AI sandbox script execution."""
    proto_out = sys.stdout
    proto_in = sys.stdin
    try:
        if hasattr(proto_out, 'reconfigure'):
            proto_out.reconfigure(encoding='utf-8', errors='replace')
        if hasattr(proto_in, 'reconfigure'):
            proto_in.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    sys.stdout = io.StringIO()

    try:
        with open(job_path, encoding='utf-8') as fh:
            job = json.load(fh)
        ask_lock = threading.Lock()

        def _ipc_ai_ask(prompt: str) -> str:
            with ask_lock:
                payload = json.dumps({'prompt': str(prompt)}, ensure_ascii=True)
                proto_out.write(_PROTO_ASK + payload + '\n')
                proto_out.flush()
                line = proto_in.readline()
                if not line:
                    raise RuntimeError('父进程 IPC 通道已关闭')
                resp = json.loads(line)
                if not resp.get('ok'):
                    raise RuntimeError(resp.get('error') or 'ai_ask 调用失败')
                return str(resp.get('text') or '')

        res = _execute_in_current_process(
            code=str(job.get('code') or ''),
            input_files=list(job.get('input_files') or []),
            out_dir=str(job.get('out_dir') or ''),
            ai_ask_fn=_ipc_ai_ask if job.get('has_ai_ask') else None,
            use_ocr=bool(job.get('use_ocr', True)),
            cancel=None,
            cleanup_work_tmp=False,
            process_wide=True,
        )
        out_payload = json.dumps({
            'ok': bool(res.get('ok')),
            'logs': str(res.get('logs') or ''),
            'error': str(res.get('error') or ''),
        }, ensure_ascii=True)
    except Exception:
        out_payload = json.dumps({
            'ok': False,
            'logs': '',
            'error': traceback.format_exc(limit=8),
        }, ensure_ascii=True)

    proto_out.write(_PROTO_RES + out_payload + '\n')
    proto_out.flush()
    return 0


def _terminate_proc(proc: subprocess.Popen) -> None:
    if proc.poll() is not None:
        return
    try:
        proc.terminate()
        proc.wait(timeout=0.5)
    except Exception:
        try:
            proc.kill()
            proc.wait(timeout=1.0)
        except Exception:
            pass


def run_sandbox_script(
    code: str,
    input_files: list,
    out_dir: str,
    ai_ask_fn=None,
    use_ocr: bool = True,
    cancel=None,
    timeout_sec: float = 60.0,
) -> dict:
    """Execute AST-verified Python script inside an isolated child process with timeout & cancel."""
    out_real = os.path.realpath(os.path.abspath(out_dir))
    os.makedirs(out_real, exist_ok=True)
    before = _snapshot_tree(out_real)

    try:
        validate_script_ast(code)
    except Exception:
        return {
            'ok': False,
            'logs': '',
            'error': traceback.format_exc(limit=8),
            'created_files': [],
        }

    work_tmp = os.path.join(out_real, '_work_tmp')
    os.makedirs(work_tmp, exist_ok=True)
    job_path = os.path.join(work_tmp, f'_sandbox_job_{uuid.uuid4().hex[:8]}.json')
    with open(job_path, 'w', encoding='utf-8') as fh:
        json.dump({
            'code': code,
            'input_files': list(input_files or []),
            'out_dir': out_real,
            'use_ocr': bool(use_ocr),
            'has_ai_ask': bool(ai_ask_fn is not None),
        }, fh, ensure_ascii=False)

    if getattr(sys, 'frozen', False):
        cmd = [sys.executable, '--_qy-sandbox-worker', job_path]
    else:
        cmd = [sys.executable, os.path.join(_PROJECT_ROOT, 'main.py'), '--_qy-sandbox-worker', job_path]

    _SAFE_ENV_KEYS = (
        'PATH', 'SYSTEMROOT', 'WINDIR', 'COMSPEC', 'PATHEXT',
        'APPDATA', 'LOCALAPPDATA', 'USERPROFILE', 'HOME',
        'TEMP', 'TMP', 'TMPDIR', 'PYTHONHOME', 'PYTHONPATH',
        'LANG', 'LC_ALL', 'QT_QPA_PLATFORM', 'SYSTEMDRIVE',
        'NUMBER_OF_PROCESSORS', 'PROCESSOR_ARCHITECTURE',
    )
    env = {k: os.environ[k] for k in _SAFE_ENV_KEYS if k in os.environ}
    env['PYTHONIOENCODING'] = 'utf-8'
    env['PYTHONUTF8'] = '1'
    creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0) if sys.platform == 'win32' else 0

    ok = False
    logs_txt = ''
    err_msg = ''
    proc = None
    try:
        proc = subprocess.Popen(
            cmd,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
            bufsize=1,
            env=env,
            creationflags=creationflags,
        )
        out_q: queue.Queue = queue.Queue()
        stderr_chunks: list[str] = []

        def _read_stdout():
            try:
                assert proc.stdout is not None
                for line in proc.stdout:
                    out_q.put(line)
            finally:
                out_q.put(None)

        def _read_stderr():
            try:
                assert proc.stderr is not None
                stderr_chunks.append(proc.stderr.read())
            except Exception:
                pass

        t_out = threading.Thread(target=_read_stdout, daemon=True)
        t_err = threading.Thread(target=_read_stderr, daemon=True)
        t_out.start()
        t_err.start()

        start_t0 = time.monotonic()
        max_total_wall = max(float(timeout_sec) * 3.0, 300.0)
        deadline = start_t0 + max(0.5, float(timeout_sec))
        ask_count = 0
        got_result = False
        while True:
            if cancel and cancel():
                _terminate_proc(proc)
                ok = False
                err_msg = '任务已取消'
                break
            if time.monotonic() > deadline:
                _terminate_proc(proc)
                ok = False
                err_msg = f'沙箱脚本执行超时（>{float(timeout_sec):.1f}s），已强制终止'
                break
            try:
                line = out_q.get(timeout=0.05)
            except queue.Empty:
                if proc.poll() is not None and not t_out.is_alive():
                    break
                continue
            if line is None:
                break
            if line.startswith(_PROTO_ASK):
                req_json = line[len(_PROTO_ASK):].strip()
                if cancel and cancel():
                    _terminate_proc(proc)
                    ok = False
                    err_msg = '任务已取消'
                    break
                ask_t0 = time.monotonic()
                extend_deadline = False
                try:
                    if ask_count >= _MAX_AI_ASKS:
                        raise RuntimeError(f'沙箱脚本 ai_ask 调用次数超过上限（{_MAX_AI_ASKS}）')
                    req_obj = json.loads(req_json)
                    prompt = str(req_obj.get('prompt') or '')
                    if ai_ask_fn is None:
                        raise RuntimeError('当前未配置 AI 模型，无法在脚本中调用 ai_ask')
                    ask_count += 1
                    ans = str(ai_ask_fn(prompt))
                    reply_line = json.dumps({'ok': True, 'text': ans}, ensure_ascii=True)
                    extend_deadline = True
                except Exception as exc:
                    reply_line = json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=True)
                if extend_deadline:
                    deadline = min(start_t0 + max_total_wall, deadline + (time.monotonic() - ask_t0))
                if proc.stdin is not None and proc.poll() is None:
                    try:
                        proc.stdin.write(reply_line + '\n')
                        proc.stdin.flush()
                    except Exception:
                        pass
            elif line.startswith(_PROTO_RES):
                res_json = line[len(_PROTO_RES):].strip()
                try:
                    res_obj = json.loads(res_json)
                    ok = bool(res_obj.get('ok'))
                    logs_txt = str(res_obj.get('logs') or '')
                    err_msg = str(res_obj.get('error') or '')
                    got_result = True
                except Exception as exc:
                    ok = False
                    err_msg = f'沙箱结果解析失败: {exc}'
                break

        try:
            proc.wait(timeout=2.0)
        except Exception:
            _terminate_proc(proc)
        t_err.join(timeout=0.5)
        if not got_result and not err_msg:
            stderr_txt = ''.join(stderr_chunks).strip()
            err_msg = stderr_txt[-1200:] if stderr_txt else f'沙箱子进程异常退出 (exit={proc.returncode})'
    finally:
        if proc is not None:
            for stream in (proc.stdin, proc.stdout, proc.stderr):
                if stream is not None:
                    try:
                        stream.close()
                    except Exception:
                        pass
            _terminate_proc(proc)
        if os.path.isdir(work_tmp):
            shutil.rmtree(work_tmp, ignore_errors=True)

    after = _snapshot_tree(out_real)
    created = sorted(p for p, meta in after.items() if before.get(p) != meta)
    return {
        'ok': ok,
        'logs': logs_txt,
        'error': err_msg,
        'created_files': created,
    }
