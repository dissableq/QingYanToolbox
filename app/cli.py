# -*- coding: utf-8 -*-
"""Command-line interface for headless pipeline execution and Explorer launch paths."""
from __future__ import annotations

import argparse
import json
import os
import sys


def parse_cli_args(argv: list[str] | None = None) -> dict:
    """Parse CLI switches (--help, --version, --list-pipelines, --pipeline, --input, --out)."""
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument('-h', '--help', action='store_true', dest='show_help')
    parser.add_argument('-V', '--version', action='store_true', dest='show_version')
    parser.add_argument('--list-pipelines', action='store_true', dest='list_pipelines')
    parser.add_argument('--pipeline', default='')
    parser.add_argument('--input', action='append', default=[])
    parser.add_argument('--out', default='')
    parser.add_argument('paths', nargs='*')
    ns, _unknown = parser.parse_known_args(list(argv or ()))

    if ns.show_help:
        return {'mode': 'help', 'pipeline': '', 'inputs': [], 'out_dir': '', 'paths': []}
    if ns.show_version:
        return {'mode': 'version', 'pipeline': '', 'inputs': [], 'out_dir': '', 'paths': []}
    if ns.list_pipelines:
        return {'mode': 'list_pipelines', 'pipeline': '', 'inputs': [], 'out_dir': '', 'paths': []}

    pipeline_name = str(ns.pipeline or '').strip()
    raw_inputs = [p for p in list(ns.input or []) if str(p).strip()]
    raw_paths = [p for p in list(ns.paths or []) if str(p).strip()]

    if pipeline_name:
        inputs = raw_inputs + raw_paths
        return {
            'mode': 'pipeline',
            'pipeline': pipeline_name,
            'inputs': inputs,
            'out_dir': str(ns.out or '').strip(),
            'paths': [],
        }
    return {
        'mode': 'gui',
        'pipeline': '',
        'inputs': [],
        'out_dir': str(ns.out or '').strip(),
        'paths': raw_inputs + raw_paths,
    }


def run_info_command(parsed: dict) -> int:
    """Handle --help, --version, and --list-pipelines commands cleanly on stdout without Qt."""
    from engine.version import APP_NAME, APP_VERSION

    mode = (parsed or {}).get('mode')
    if hasattr(sys.stdout, 'reconfigure'):
        try:
            sys.stdout.reconfigure(encoding='utf-8')
        except Exception:
            pass
    if mode == 'version':
        print(f'{APP_NAME} v{APP_VERSION}')
        return 0
    if mode == 'list_pipelines':
        from engine.store import ParamStore
        pipes = ParamStore().load_pipelines()
        items = [
            {'name': name, 'steps': len(spec.get('steps') or []), 'time': spec.get('time', '')}
            for name, spec in sorted(pipes.items())
            if isinstance(spec, dict)
        ]
        print(json.dumps({'pipelines': items}, ensure_ascii=False))
        return 0
    if mode == 'help':
        print(
            f'{APP_NAME} v{APP_VERSION} — 命令行用法：\n'
            '  青雁批量工具箱.exe [文件或文件夹...]                   启动界面并智能分诊传入文件\n'
            '  青雁批量工具箱.exe --list-pipelines                  列出已保存的命名流水线方案\n'
            '  青雁批量工具箱.exe --pipeline 方案名 --input 路径    无界面批量执行命名流水线\n'
            '                     [--out 输出目录]\n'
            '  青雁批量工具箱.exe --smoke                           运行打包环境组件自检\n'
            '  青雁批量工具箱.exe --version / -V                    显示程序版本\n'
            '  青雁批量工具箱.exe --help / -h                       显示本帮助说明'
        )
        return 0
    return 2


def run_headless_pipeline(pipeline_name: str, inputs: list[str],
                          out_dir: str = '', timeout_sec: float = 180.0) -> int:
    """Execute a saved Pipeline preset headlessly without blocking GUI interaction."""
    from engine.store import ParamStore

    pl = ParamStore().load_pipelines().get(pipeline_name)
    if not isinstance(pl, dict) or not pl.get('steps'):
        print(f'未找到名为「{pipeline_name}」的流水线方案或步骤为空', file=sys.stderr)
        return 2

    valid_inputs = [os.path.abspath(p) for p in (inputs or ()) if p and os.path.exists(p)]
    if not valid_inputs:
        print('未提供有效的输入文件或目录（请使用 --input <路径>）', file=sys.stderr)
        return 2

    from engine.pipeline_runner import can_run_headless, run_pipeline_headless
    from engine.store import data_dir

    steps_cfg = list(pl.get('steps') or [])
    if can_run_headless(steps_cfg):
        import threading

        cancel_ev = threading.Event()
        holder: dict = {}

        def _exec():
            app_dir = data_dir()
            holder['res'] = run_pipeline_headless(
                pipeline_name,
                valid_inputs,
                steps=steps_cfg,
                output_dir=out_dir,
                cancel=cancel_ev.is_set,
                records_dir=os.path.join(app_dir, 'records'),
                undo_manifest=os.path.join(app_dir, 'last_undo.json'),
            )

        t = threading.Thread(target=_exec, daemon=True)
        t.start()
        t.join(timeout=max(5.0, float(timeout_sec)))
        timed_out = t.is_alive()
        if timed_out:
            cancel_ev.set()
            t.join(timeout=2.0)
        res = holder.get('res') or {
            'pipeline': pipeline_name, 'ok': 0, 'fail': 0, 'skipped': 0,
            'outputs': [], 'error': '执行超时' if timed_out else '',
        }
        summary = {
            'pipeline': pipeline_name,
            'ok': int(res.get('ok', 0)),
            'fail': int(res.get('fail', 0)),
            'skipped': int(res.get('skipped', 0)),
            'timed_out': timed_out,
            'outputs': list(res.get('outputs') or []),
        }
        if res.get('error'):
            summary['error'] = res['error']
        print(json.dumps(summary, ensure_ascii=False))
        if timed_out:
            return 124
        return 1 if (summary['fail'] > 0 or bool(res.get('error'))) else 0

    from PySide6.QtCore import QEventLoop, QTimer
    from PySide6.QtWidgets import QApplication

    created_app = QApplication.instance() is None
    if created_app:
        os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
        app = QApplication([])
    else:
        app = QApplication.instance()

    from app import pipeline as app_pipeline
    from app.main import MainWindow
    from app.pages.special_pages import page_index

    win = MainWindow()
    win._headless_cli = True
    try:
        pipe_idx = win.page_index_by_title.get('任务流水线', -1)
        if pipe_idx < 0:
            print('内部错误：未找到「任务流水线」页面', file=sys.stderr)
            return 2
        pipe_page = win.pages[pipe_idx]
        steps = []
        for s in pl.get('steps', []):
            if not isinstance(s, dict):
                continue
            pidx = page_index(win._page_defs, s.get('page', ''))
            pobj = win.pages[pidx] if pidx >= 0 else None
            opts = dict(s.get('options') or {})
            ui_state = dict(s.get('ui_state') or {})
            if out_dir:
                opts['out_dir'] = out_dir
                ui_state['out_dir'] = out_dir
            steps.append({
                'page': s.get('page', ''),
                'op': s.get('op', ''),
                'page_obj': pobj,
                'options': opts,
                'ui_state': ui_state,
            })
        pipe_page._steps = steps

        timed_out = False
        app_pipeline.start(pipe_page, override_files=valid_inputs, quiet=True)
        if getattr(pipe_page, '_pipeline_active', False):
            loop = QEventLoop()
            poll = QTimer()

            def _check():
                if not getattr(pipe_page, '_pipeline_active', False):
                    loop.quit()

            def _on_timeout():
                nonlocal timed_out
                timed_out = True
                app_pipeline.cancel(pipe_page)
                w = getattr(pipe_page, 'worker', None)
                if w is not None and w.isRunning():
                    w.wait(2000)
                loop.quit()

            poll.timeout.connect(_check)
            poll.start(25)
            timeout_timer = QTimer()
            timeout_timer.setSingleShot(True)
            timeout_timer.timeout.connect(_on_timeout)
            timeout_timer.start(int(max(5.0, float(timeout_sec)) * 1000))
            loop.exec()
            poll.stop()
            timeout_timer.stop()

        state = getattr(pipe_page, '_pipeline_state', {}) or {}
        results = list(state.get('results') or [])
        ok_n = sum(1 for r in results if getattr(r, 'status', '') == 'ok')
        fail_n = sum(1 for r in results if getattr(r, 'status', '') == 'fail')
        skip_n = sum(1 for r in results if getattr(r, 'status', '') == 'skipped')
        outputs = []
        for r in results:
            if getattr(r, 'status', '') != 'ok':
                continue
            for o in (getattr(r, 'outputs', None) or ([r.output] if getattr(r, 'output', '') else [])):
                if o and o not in outputs:
                    outputs.append(o)
        summary = {
            'pipeline': pipeline_name,
            'ok': ok_n,
            'fail': fail_n,
            'skipped': skip_n,
            'timed_out': timed_out,
            'outputs': outputs,
        }
        print(json.dumps(summary, ensure_ascii=False))
        app.processEvents()
        if timed_out:
            return 124
        return 1 if fail_n > 0 else 0
    finally:
        win.close()
