# -*- coding: utf-8 -*-
"""Pure-Python headless pipeline runner (zero PySide6 / Qt imports)."""
from __future__ import annotations

import os
import time
from datetime import datetime
from typing import Callable, Optional
from uuid import uuid4

from engine.core import FileResult, collect_files
from engine.registry import OperationSpec, find_operation, get_operation, resolve_handler
from engine.store import ParamStore, _atomic_write, update_records_index

_DIR_LEVEL_OP_IDS = frozenset({
    'files.delete_dir',
    'files.merge_src',
    'files.flatten',
    'files.diff_dirs',
    'files.empty_dirs',
})
_BATCH_OP_IDS = frozenset({
    'files.pack',
    'files.merge_src',
    'pdf.merge_toc',
    'pdf.interleave',
})
_DIR_MODE_OP_IDS = frozenset({
    'rename.dir_seq',
    'rename.excel_dir',
})
_DELETE_CLEANUP_OP_IDS = frozenset({
    'files.delete',
    'files.delete_dir',
    'files.empty_dirs',
    'files.empty_files',
    'files.dup_clean',
})


def resolve_step_spec(step: dict) -> Optional[OperationSpec]:
    """Resolve a saved pipeline step dict to an OperationSpec."""
    if not isinstance(step, dict):
        return None
    op_id = str(step.get('op_id') or '').strip()
    if op_id:
        spec = get_operation(op_id)
        if spec is not None:
            return spec
    page = str(step.get('page') or '').strip()
    op = str(step.get('op') or '').strip()
    if not op:
        return None
    return find_operation(page, op)


def can_run_headless(steps: list[dict]) -> bool:
    """Return True iff every step resolves to a registered engine handler."""
    if not steps:
        return False
    return all(isinstance(s, dict) and resolve_step_spec(s) is not None for s in steps)


def _expand_step_inputs(files: list[str], spec: OperationSpec) -> list[str]:
    if spec.op_id in _BATCH_OP_IDS or spec.op_id in _DIR_LEVEL_OP_IDS:
        return [p for p in files if p and os.path.exists(p)]
    if spec.op_id in _DIR_MODE_OP_IDS:
        out: list[str] = []
        for p in files:
            if os.path.isdir(p):
                for name in sorted(os.listdir(p)):
                    sub = os.path.join(p, name)
                    if os.path.isdir(sub):
                        out.append(sub)
        return out
    expanded: list[str] = []
    for p in files:
        if os.path.isdir(p):
            expanded.extend(collect_files(p, True))
        elif os.path.isfile(p):
            expanded.append(p)
    return list(dict.fromkeys(expanded))


def _save_step_record(records_dir: str, title: str, step_results: list[FileResult],
                      undo_actions: list[dict], elapsed: float) -> str:
    if not records_dir:
        return ''
    os.makedirs(records_dir, exist_ok=True)
    task_id = f'pipe_{datetime.now().strftime("%Y%m%d_%H%M%S")}_{uuid4().hex[:6]}'
    rec = {
        'task_id': task_id,
        'kind': 'pipe',
        'title': title,
        'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'total': len(step_results),
        'ok': sum(1 for r in step_results if r.status == 'ok'),
        'fail': sum(1 for r in step_results if r.status == 'fail'),
        'skipped': sum(1 for r in step_results if r.status == 'skipped'),
        'duration_sec': round(elapsed, 3),
        'files': [
            {
                'path': r.path,
                'status': r.status,
                'detail': r.detail,
                'output': r.output,
            }
            for r in step_results
        ],
        'undo_actions': list(undo_actions),
    }
    fn = task_id + '.json'
    _atomic_write(os.path.join(records_dir, fn), rec)
    update_records_index(records_dir, fn, rec)
    return task_id


def run_pipeline_headless(
    pipeline_name: str,
    input_paths: list[str],
    *,
    steps: Optional[list[dict]] = None,
    output_dir: str = '',
    cancel: Optional[Callable[[], bool]] = None,
    progress_cb: Optional[Callable[[int, int, str], None]] = None,
    records_dir: str = '',
    undo_manifest: str = '',
    store=None,
) -> dict:
    """Execute a multi-step pipeline purely via engine.registry without PySide6."""
    if steps is None:
        ps = store or ParamStore()
        pl = ps.load_pipelines().get(pipeline_name)
        if not isinstance(pl, dict) or not pl.get('steps'):
            return {
                'pipeline': pipeline_name,
                'ok': 0,
                'fail': 0,
                'skipped': 0,
                'cancelled': False,
                'timed_out': False,
                'outputs': [],
                'results': [],
                'error': f'未找到名为「{pipeline_name}」的流水线方案或步骤为空',
            }
        step_list = list(pl['steps'])
    else:
        step_list = list(steps)

    cur_files = [os.path.abspath(p) for p in (input_paths or ()) if p and os.path.exists(p)]
    if not cur_files:
        return {
            'pipeline': pipeline_name,
            'ok': 0,
            'fail': 0,
            'skipped': 0,
            'cancelled': False,
            'timed_out': False,
            'outputs': [],
            'results': [],
            'error': '未提供有效的输入文件或目录',
        }

    if not can_run_headless(step_list):
        return {
            'pipeline': pipeline_name,
            'ok': 0,
            'fail': 0,
            'skipped': 0,
            'cancelled': False,
            'timed_out': False,
            'outputs': [],
            'results': [],
            'error': '流水线包含未注册的界面专属步骤，无法无界面执行',
        }

    all_results: list[FileResult] = []
    all_undo: list[dict] = []
    error = ''
    cancelled = False

    for step_idx, raw_step in enumerate(step_list):
        if cancel and cancel():
            cancelled = True
            break
        if not cur_files:
            error = '上一步没有可用输出，后续步骤已停止'
            break

        spec = resolve_step_spec(raw_step)
        assert spec is not None
        opts = dict(raw_step.get('options') or {})
        ui_state = dict(raw_step.get('ui_state') or {})
        for k, v in ui_state.items():
            opts.setdefault(k, v)
        opts['op_name'] = raw_step.get('op') or spec.title
        for k, v in spec.extra_options.items():
            opts.setdefault(k, v)
        if output_dir:
            opts['out_dir'] = os.path.abspath(output_dir)
        elif not opts.get('out_dir'):
            base_dir = os.path.dirname(os.path.abspath(cur_files[0]))
            opts['out_dir'] = os.path.join(base_dir, f'qingyan_pipe_{step_idx + 1}')

        try:
            handler = resolve_handler(spec)
            work_files = _expand_step_inputs(cur_files, spec)
            if spec.op_id in _BATCH_OP_IDS:
                opts['_src_paths'] = list(work_files)
                opts['batch_files'] = list(work_files)
                work_files = work_files[:1]
            elif spec.op_id == 'template.generate':
                from engine.office_ops import load_template_rows
                data_path = opts.get('data') or opts.get('data_edit') or ''
                rows = load_template_rows(data_path)
                if not rows:
                    raise ValueError('数据源 Excel 为空')
                opts['_rows'] = rows
                work_files = [f'row{i}' for i in range(len(rows))]
            elif spec.domain == 'rename':
                from engine import ops as _ops
                if spec.op_id in ('rename.excel', 'rename.excel_dir'):
                    xlsx = opts.get('excel_map') or opts.get('excel_edit') or ''
                    if xlsx and os.path.exists(xlsx):
                        opts['_excel_map'] = _ops.load_excel_map(xlsx)
                elif spec.op_id != 'rename.dir_seq':
                    opts['_rename_plan'] = _ops.build_rename_plan(work_files, opts)
        except Exception as exc:
            error = f'步骤 {step_idx + 1} 未执行：{exc}'
            break

        step_results: list[FileResult] = []
        step_undo: list[dict] = []
        t0 = time.monotonic()
        total_w = len(work_files)

        for idx_f, fp in enumerate(work_files):
            if cancel and cancel():
                cancelled = True
                break
            per_opts = dict(opts)
            if spec.op_id == 'template.generate':
                per_opts['_row_idx'] = idx_f
            elif spec.op_id == 'rename.dir_seq':
                per_opts['_dir_idx'] = idx_f

            ext = os.path.splitext(str(fp))[1].lower()
            if spec.expected_exts and spec.op_id != 'template.generate' and ext and ext not in spec.expected_exts:
                res = FileResult(
                    fp, 'skipped',
                    f'格式不符 {ext} (本操作支持: {" ".join(spec.expected_exts)})',
                )
            else:
                try:
                    res = handler(fp, per_opts)
                except Exception as exc:
                    res = FileResult(fp, 'fail', f'{type(exc).__name__}: {exc}')

            step_results.append(res)
            if getattr(res, 'undo', None):
                step_undo.extend(res.undo)
            if progress_cb is not None:
                progress_cb(idx_f + 1, total_w, f'{spec.title}: {os.path.basename(str(fp))}')

        all_results.extend(step_results)
        all_undo.extend(step_undo)
        if records_dir:
            try:
                _save_step_record(records_dir, spec.page_title, step_results, step_undo, time.monotonic() - t0)
            except OSError:
                pass
        if cancelled:
            break

        next_files: list[str] = []
        for res in step_results:
            if res.status == 'skipped' and os.path.exists(res.path):
                next_files.append(res.path)
                continue
            if res.status != 'ok':
                continue
            if spec.op_id in _DELETE_CLEANUP_OP_IDS:
                if os.path.exists(res.path):
                    next_files.append(res.path)
                continue
            for out_p in (res.outputs or ([res.output] if res.output else [])):
                if out_p and (os.path.isdir(out_p) or os.path.isfile(out_p)):
                    next_files.append(out_p)
        cur_files = list(dict.fromkeys(next_files))

    if undo_manifest and all_undo:
        try:
            _atomic_write(undo_manifest, {'task_id': 'pipeline_' + uuid4().hex, 'actions': all_undo})
        except OSError as exc:
            error = (error + '; ' if error else '') + '撤销记录保存失败：' + str(exc)

    outputs: list[str] = []
    for res in all_results:
        if res.status != 'ok':
            continue
        for out_p in (res.outputs or ([res.output] if res.output else [])):
            if out_p and out_p not in outputs:
                outputs.append(out_p)

    ok_n = sum(1 for r in all_results if r.status == 'ok')
    fail_n = sum(1 for r in all_results if r.status == 'fail')
    skip_n = sum(1 for r in all_results if r.status == 'skipped')
    return {
        'pipeline': pipeline_name,
        'ok': ok_n,
        'fail': fail_n,
        'skipped': skip_n,
        'cancelled': cancelled,
        'timed_out': False,
        'outputs': outputs,
        'results': all_results,
        'error': error,
    }
