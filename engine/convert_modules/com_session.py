# -*- coding: utf-8 -*-
"""青雁批量工具箱 — Office COM 转换会话与输出路径公共基础设施。"""
from __future__ import annotations

import logging
import os
import threading
import time
from typing import Optional

from engine.office_ops import _uniq_path


# 转换方向表: (源扩展名组, 目标格式, 处理器名)
IMG_EXTS = frozenset({'.jpg', '.jpeg', '.png', '.bmp', '.gif', '.webp',
                      '.tif', '.tiff'})


OFFICE_EXTS = frozenset({'.doc', '.docx', '.wps',
                         '.xls', '.xlsx', '.et',
                         '.ppt', '.pptx', '.dps'})


_log = logging.getLogger('qingyan.convert_ops')


_COM_TLS = threading.local()


class _NoOfficeError(RuntimeError):
    pass


def active_com_session() -> Optional['ComOfficeSession']:
    """返回当前线程激活的 Office COM 复用会话, 无会话时返回 None。"""
    return getattr(_COM_TLS, 'session', None)


def _configure_com_app(app, kind: str) -> None:
    if kind != 'ppt':
        try:
            # PowerPoint 无 Visible 属性(设置会抛 com_error), 仅 Word/Excel 隐藏。
            app.Visible = False
        except Exception as exc:
            _log.debug('COM Visible 属性设置跳过 (%s): %s', kind, exc)
    try:
        app.DisplayAlerts = 0
    except Exception as exc:
        _log.debug('COM DisplayAlerts 属性设置跳过 (%s): %s', kind, exc)


def _dispatch_single_prog(kind: str, prog: str):
    import win32com.client

    last_err = None
    # PowerPoint 单实例: 上一个实例 Quit 后服务器可能仍在退出,
    # 此时 DispatchEx 会误报「无效的类字符串」— 短重试一次
    for attempt in range(3):
        try:
            app = win32com.client.DispatchEx(prog)
            _configure_com_app(app, kind)
            return app, None
        except Exception as exc:
            last_err = exc
            if attempt < 2:
                time.sleep(0.4)
    return None, last_err


class ComOfficeSession:
    """批量转换期间复用本机 Word/Excel/PPT COM 实例, 避免每文件冷启动与退出。"""

    def __init__(self):
        self._apps: dict[str, tuple[object, str]] = {}
        self._co_initialized = False
        self._prev = None

    def __enter__(self) -> 'ComOfficeSession':
        self._prev = getattr(_COM_TLS, 'session', None)
        _COM_TLS.session = self
        return self

    def acquire(self, kind: str, progs: list[tuple[str, str]]) -> tuple[object, str]:
        cached = self._apps.get(kind)
        if cached is not None:
            return cached
        import pythoncom

        if not self._co_initialized:
            pythoncom.CoInitialize()
            self._co_initialized = True
        last_err = None
        tried = []
        for prog, _k in progs:
            tried.append(prog)
            app, err = _dispatch_single_prog(kind, prog)
            if app is not None:
                self._apps[kind] = (app, prog)
                return app, prog
            last_err = err
        need = {'word': 'Word', 'excel': 'Excel', 'ppt': 'PowerPoint'}.get(kind, 'Office')
        raise _NoOfficeError(
            f'未检测到可用的 {need}/WPS 组件(已尝试: {", ".join(tried)})'
            + (f' — {last_err}' if last_err else '')
        )

    def drop(self, kind: str) -> None:
        cached = self._apps.pop(kind, None)
        if cached is None:
            return
        app, prog = cached
        try:
            app.Quit()
        except Exception as exc:
            _log.debug('COM Quit(%s) 异常: %s', prog, exc)

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            for kind in list(self._apps.keys()):
                self.drop(kind)
        finally:
            _COM_TLS.session = self._prev
            if self._co_initialized:
                try:
                    import pythoncom
                    pythoncom.CoUninitialize()
                except Exception as ex:
                    _log.debug('CoUninitialize 异常: %s', ex)
                self._co_initialized = False


def _run_with_com(kind: str, progs: list[tuple[str, str]],
                  worker_fn, build_err):
    """优先在 ComOfficeSession 中复用 COM 实例执行, 失败时重建实例重试一次。"""
    sess = active_com_session()
    if sess is not None:
        last_err = None
        used_progs = []
        for attempt in range(2):
            app, prog = sess.acquire(kind, progs)
            if prog not in used_progs:
                used_progs.append(prog)
            try:
                return worker_fn(app, prog)
            except Exception as exc:
                last_err = exc
                _log.debug('COM 会话执行异常 (%s/%s, 第 %d 次): %s',
                           kind, prog, attempt + 1, exc)
                sess.drop(kind)
        raise _NoOfficeError(build_err(used_progs or [p for p, _ in progs], last_err))

    import pythoncom

    pythoncom.CoInitialize()
    try:
        last_err = None
        tried = []
        for prog, _k in progs:
            tried.append(prog)
            app, err = _dispatch_single_prog(kind, prog)
            if app is None:
                last_err = err
                continue
            try:
                return worker_fn(app, prog)
            except Exception as exc:
                last_err = exc
                _log.debug('COM 独立实例执行异常 (%s/%s): %s', kind, prog, exc)
            finally:
                try:
                    app.Quit()
                except Exception as ex:
                    _log.debug('COM Quit(%s) 异常: %s', prog, ex)
        raise _NoOfficeError(build_err(tried, last_err))
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception as ex:
            _log.debug('CoUninitialize 异常: %s', ex)


def _xls_to_xlsx(path: str, workdir: str) -> str:
    """旧版 .xls/.et → 临时 .xlsx(openpyxl 只认 OOXML)。

    openpyxl 打不开 .xls, 但 UI 把 .xls 列为支持格式(用户手里老表很多),
    不转换就会每个文件都失败。这里借本机 Office/WPS 另存为 xlsx。
    没有 Office 时抛 _NoOfficeError, 由调用方给出明确提示。
    """
    abs_src = os.path.abspath(path)
    out = os.path.join(workdir, 'conv.xlsx')
    progs = [('Excel.Application', 'excel'), ('KET.Application', 'excel')]

    def _work(app, _prog):
        wb = app.Workbooks.Open(abs_src, ReadOnly=True)
        try:
            # 51 = xlOpenXMLWorkbook (.xlsx)
            wb.SaveAs(os.path.abspath(out), FileFormat=51)
        finally:
            wb.Close(False)
        return out

    return _run_with_com(
        'excel',
        progs,
        _work,
        lambda _tried, last_err: (
            f'读取 {os.path.splitext(path)[1]} 需要本机安装 Excel 或 WPS({last_err})'
        ),
    )


# ============================================================ 输出路径
def _conv_out_dir(path: str, options: dict) -> str:
    """转换输出目录: 指定 out_dir 用指定; 否则源文件旁建「_转换结果」。"""
    out_dir = (options.get('out_dir') or '').strip()
    if not out_dir:
        out_dir = os.path.join(os.path.dirname(os.path.abspath(path)),
                               '_转换结果')
    os.makedirs(out_dir, exist_ok=True)
    return out_dir


def _out_path(src: str, out_dir: str, ext: str) -> str:
    stem = os.path.splitext(os.path.basename(src))[0]
    return _uniq_path(os.path.join(out_dir, stem + ext))


# ==================================================== Office → PDF (COM)
def _office_to_pdf(path: str, out_path: str) -> None:
    """本机 Office/WPS COM 静默导出 PDF。失败抛 _NoOfficeError。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.doc', '.docx', '.wps'):
        kind = 'word'
        progs = [('Word.Application', 'word'), ('KWPS.Application', 'word')]
    elif ext in ('.xls', '.xlsx', '.et'):
        kind = 'excel'
        progs = [('Excel.Application', 'excel'), ('KET.Application', 'excel')]
    else:
        kind = 'ppt'
        progs = [('PowerPoint.Application', 'ppt'),
                 ('KWPP.Application', 'ppt')]

    abspath = os.path.abspath(path)
    need = {'word': 'Word', 'excel': 'Excel', 'ppt': 'PowerPoint'}[kind]

    def _export(app, _prog):
        if kind == 'word':
            doc = app.Documents.Open(abspath, ReadOnly=True)
            try:
                doc.ExportAsFixedFormat(out_path, 17)      # wdExportFormatPDF
            finally:
                doc.Close(False)
        elif kind == 'excel':
            wb = app.Workbooks.Open(abspath, ReadOnly=True)
            try:
                wb.ExportAsFixedFormat(0, out_path)        # xlTypePDF
            finally:
                wb.Close(False)
        else:
            pres = app.Presentations.Open(abspath, True, False, False)
            try:
                # PowerPoint 的 ExportAsFixedFormat 在 pywin32 早期绑定下
                # 参数转换失败(「无法转换为 COM 对象」), 改用等价的
                # SaveAs(Path, ppSaveAsPDF=32)
                pres.SaveAs(out_path, 32)
            finally:
                pres.Close()
        if not os.path.exists(out_path):
            raise RuntimeError('转换未产出文件')

    _run_with_com(
        kind,
        progs,
        _export,
        lambda tried, last_err: (
            f'未检测到可用的 {need}/WPS 组件'
            f'(已尝试: {", ".join(tried)})'
            + (f' — {last_err}' if last_err else '')
        ),
    )


# ============================================ COM 读全文(旧版二进制)
def _com_read_text(path: str, kind: str) -> str:
    """旧版 .doc/.ppt 二进制: 用 COM 打开读全文。"""
    progs = {
        'word': [('Word.Application', 'word'), ('KWPS.Application', 'word')],
        'ppt': [('PowerPoint.Application', 'ppt'), ('KWPP.Application', 'ppt')],
    }[kind]
    abspath = os.path.abspath(path)

    def _read(app, _prog):
        if kind == 'word':
            doc = app.Documents.Open(abspath, ReadOnly=True)
            try:
                return doc.Content.Text
            finally:
                doc.Close(False)
        pres = app.Presentations.Open(abspath, True, False, False)
        try:
            parts = []
            for i, slide in enumerate(pres.Slides, 1):
                parts.append(f'===== 第 {i} 页 =====')
                for sh in slide.Shapes:
                    try:
                        if sh.HasTextFrame:
                            parts.append(sh.TextFrame.TextRange.Text)
                    except Exception as exc:
                        _log.debug('读取幻灯片文本框跳过: %s', exc)
                        continue
            return '\n'.join(parts)
        finally:
            pres.Close()

    return _run_with_com(
        kind,
        progs,
        _read,
        lambda tried, last_err: (
            f'读取旧版二进制文档失败(已尝试: {", ".join(tried)})'
            + (f' — {last_err}' if last_err else '')
        ),
    )
