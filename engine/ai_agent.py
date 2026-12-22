# -*- coding: utf-8 -*-
"""Autonomous hybrid AI task planner & executor for direct natural-language file processing."""
from __future__ import annotations

import json
import os
import re
import shutil
import time

from engine import ai_builders, ai_ops, ai_sandbox
from engine.core import FileResult
from engine.office_ops import _uniq_path

QUICK_EXAMPLES = (
    (
        '合同提表→Excel',
        '读取这些合同文件，提取「合同编号、甲方、乙方、金额、签署日期」，生成一份带汇总统计和美观表头的《合同台账.xlsx》。',
    ),
    (
        '多文档汇总→Word',
        '分析所有选中的文档内容，按主题分类提炼关键结论、待办风险与数字指标，输出一份排版规范的《综合分析报告.docx》。',
    ),
    (
        '扫描件 OCR 脱敏→Word',
        '把这些图片或扫描件 PDF 先做离线 OCR 文字识别转为 Word，再对手机号、身份证号、邮箱和银行卡号全部脱敏，并合并成最终文档。',
    ),
    (
        'Excel 统计汇总→美化表',
        '读取这些 Excel 表格并纵向合并数据，按类别做求和与数量统计后新增「汇总统计」工作表，统一美化表头、边框与列宽后输出新 Excel。',
    ),
    (
        '批量翻译→新目录',
        '将选中文档全文翻译为流畅自然的英文商务风格，输出对应翻译后的新文件到结果目录，不修改原文件。',
    ),
    (
        '智能重命名与归档',
        '阅读每个文档的内容摘要、日期与主题，按「YYYYMMDD_主题_类型」规范命名并按主题分类归档输出。',
    ),
)

_TOOL_CATALOG_DOC = """可用步骤类型（按需组合 1~N 步，直接完成任务并产出最终文件）：

1. write_docx — 直接生成排版规范的 Word(.docx) 文档
   参数: {"filename": "报告.docx", "title": "主标题", "content": "Markdown文本(支持 # 标题、- 列表、| 表格 |)" 或 "blocks": [{"type":"heading","level":1,"text":""}, {"type":"bullets","items":[]}, {"type":"table","headers":[],"rows":[]}]}

2. write_xlsx — 直接生成多 Sheet 美化 Excel(.xlsx)
   参数: {"filename": "统计表.xlsx", "sheets": [{"name": "明细", "headers": ["列1","列2"], "rows": [[...]], "auto_style": true}]}

3. write_pptx — 直接生成 16:9 PowerPoint(.pptx)
   参数: {"filename": "汇报.pptx", "slides": [{"title": "页标题", "subtitle": "副标题", "bullets": ["要点1"], "table": {"headers":[], "rows":[]}, "notes": ""}]}

4. write_pdf — 直接生成带中文排版的 A4 PDF(.pdf)
   参数: {"filename": "总结.pdf", "title": "主标题", "content": "Markdown正文" 或 "blocks": [...]}

5. write_text — 直接生成 .txt/.md/.csv/.json/.html 等纯文本文件
   参数: {"filename": "result.md", "content": "文本内容"}

6. toolbox_op — 调用青雁工具箱内置高速离线引擎（支持 use_previous_outputs: true 串联上一步产出）
   可用 op_name:
   - "ocr_to_txt" / "ocr_to_docx" / "ocr_to_excel" / "ocr_to_searchable_pdf": 图片或扫描件 PDF 离线 OCR 识别（转 TXT / 版面表格还原 Word / 可编辑表格 Excel / 双层可搜索 PDF）
   - "desensitize": Word/Excel/TXT 手机号、身份证、邮箱、银行卡脱敏
   - "docx_extract_tables": 批量提取 Word 表格为 Excel
   - "docx_split_heading": Word 按标题层级拆分为多个文件
   - "docx_word_stats": Word 字数与结构统计 Excel
   - "xlsx_beautify": Excel 表头/边框/冻结/自适应列宽一键美化
   - "xlsx_merge_vertical": 同结构多 Excel 纵向合并（带来源文件名列）
   - "xlsx_extract_images": 提取 Excel 内嵌图片
   - "docx_merge": 合并多个 Word 文档 (options 可填 filename)
   - "pdf_merge": 合并多个 PDF (options 可填 filename)
   - "pdf_merge_toc": 合并多个 PDF 并自动按文件名生成一级书签目录 (options 可填 filename)
   - "pdf_insert_at_page": 在目标 PDF 指定页之前或之后插入合并另一份 PDF (options: {"insert_pdf_path": "完整路径", "insert_at": 1, "insert_position": "指定页之前"|"指定页之后"})
   - "pdf_split": PDF 按页数拆分 (options: {"chunk": 1})
   - "pdf_compress_strong": PDF 大图/扫描件强力瘦身压缩 (options: {"compress_level": "均衡（推荐 · 144 DPI）"})
   - "pdf_add_page_numbers": PDF 自动添加动态页码 (options: {"pn_template": "第 {page} 页 / 共 {total} 页", "pn_skip_first": false})
   - "pdf_redact": PDF 敏感信息(手机号/身份证/邮箱/银行卡/关键词)永久涂黑脱敏 (options: {"redact_keywords": ""})
   - "pdf_reorder": PDF 页面倒序或提取奇偶页 (options: {"reorder_mode": "页面倒序"|"仅保留奇数页"|"仅保留偶数页"})
   - "pdf_grayscale": PDF 转黑白灰度省墨
   - "pdf_extract_toc": 提取 PDF 书签目录为 TXT
   - "pdf_watermark": PDF 加水印 (options: {"wm_text": "内部资料"})
   - "image_compress_kb": 图片按目标 KB 体积压缩 (options: {"target_kb": 200})
   - "image_trim_border": 图片自动去纯色白边
   - "text_extract_entities": 提取文本里的手机号/邮箱/身份证/网址/日期汇总到 Excel
   - "text_line_transform": 行级排序/筛选/前后缀 (options: {"line_mode": "行升序排序"|"行降序排序"|"仅保留含关键词行"|"删除含关键词行"|"每行加前后缀", "line_kw": "", "line_prefix": "", "line_suffix": ""})
   - "rename_sanitize_or_case": 文件名大小写或非法字符清洗 (options: {"mode": "case"|"sanitize", "case_mode": "全小写"|"全大写"|"单词首字母大写"})
   - "files_flatten": 扁平提取子目录全部文件到输出目录

7. batch_ai_files — 对大量输入文件逐份调用 AI 批处理
   参数: {"task": "summarize"|"extract_excel"|"translate"|"polish"|"rewrite"|"smart_rename"|"smart_classify", "fields": [...], "target_lang": "英文", "instruction": "改写/提取具体要求", "rule": "命名规则", "categories": [...]}

8. run_python — 运行安全 Python 脚本执行复杂数据计算、条件统计、定制 Excel 公式、定制图表/文档或图像拼接
   脚本预置全局变量与函数（禁止 import os/subprocess/socket/urllib）:
   - INPUT_FILES: list[str] (输入文件绝对路径列表)
   - OUT_DIR: str (唯一允许写入的输出目录)
   - out_path(rel_name, unique=False) -> str
   - read_text(path, max_chars=30000) -> str (自动兼容 docx/xlsx/pptx/pdf/ocr/文本)
   - ocr_text(path) -> str, desensitize(text) -> str
   - save_docx(rel_name, title='', blocks=None, content='')
   - save_xlsx(rel_name, sheets)
   - save_pptx(rel_name, slides)
   - save_pdf(rel_name, title='', content='', blocks=None)
   - save_text(rel_name, content)
   - safe_copy(src, rel_dst)
   - ai_ask(prompt) -> str (脚本内需要逐段调用大模型语义判断时可用)
   - 预置模块: re, json, csv, math, statistics, datetime, collections, docx, openpyxl, Presentation, pymupdf, Image, ImageDraw, ImageFilter, ImageOps, os_path
   - 可导入扩展离线引擎: engine.reconcile_ops (两表对账/智能合并), engine.imposition_ops (身份证/票据A4拼版), engine.invoice_ops (发票台账提取), engine.mail_merge_ops (Word+Excel批量套打), engine.stamp_ops (去阴影/去红章/电子印章), engine.archive_ops (中文ZIP安全解压/带书签PDF合并)
"""


def inspect_input_files(files: list, use_ocr: bool = True, max_preview_files: int = 12) -> str:
    """Build a compact structured overview of selected input files for AI planning."""
    if not files:
        return '(未选择输入文件，可根据需求直接从零创作或生成最终文件)'

    lines = [f'共选择 {len(files)} 个输入文件：']
    ocr_budget = 5
    for idx, path in enumerate(files[:max_preview_files], 1):
        name = os.path.basename(path)
        ext = os.path.splitext(path)[1].lower()
        try:
            size_kb = max(1, round(os.path.getsize(path) / 1024))
        except OSError:
            size_kb = 0
        head = f'{idx}. {name} ({ext or "无后缀"}, ~{size_kb} KB) [路径: {path}]'
        detail = ''
        try:
            if ext in ('.xlsx', '.xlsm'):
                import openpyxl
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
                try:
                    parts = []
                    for ws in wb.worksheets[:3]:
                        rows = []
                        for r_i, row in enumerate(ws.iter_rows(values_only=True)):
                            if r_i >= 3:
                                break
                            rows.append(' | '.join('' if v is None else str(v)[:30] for v in row[:8]))
                        parts.append(f'Sheet[{ws.title}]: ' + (' // '.join(rows) if rows else '空表'))
                    detail = '; '.join(parts)
                finally:
                    wb.close()
            elif ext in ('.docx', '.docm'):
                txt = ai_ops.extract_file_text(path, max_chars=500, use_ocr=False)
                detail = '正文预览: ' + re.sub(r'\s+', ' ', txt)[:260]
            elif ext == '.pdf':
                import pymupdf
                doc = pymupdf.open(path)
                try:
                    n_pg = len(doc)
                    txt = (doc[0].get_text('text') if n_pg else '').strip()
                finally:
                    doc.close()
                if not txt and use_ocr and ocr_budget > 0:
                    ocr_budget -= 1
                    txt = ai_ops.extract_file_text(path, max_chars=400, use_ocr=True)
                    detail = f'{n_pg}页扫描件(OCR预览): ' + re.sub(r'\s+', ' ', txt)[:240]
                else:
                    detail = f'{n_pg}页PDF: ' + (re.sub(r'\s+', ' ', txt)[:240] or '(无内嵌文字)')
            elif ext in ai_ops.IMG_EXTS:
                from PIL import Image
                with Image.open(path) as im:
                    w, h = im.size
                ocr_hint = ''
                if use_ocr and ocr_budget > 0:
                    ocr_budget -= 1
                    from engine.ocr_ops import ocr_image_to_text
                    t = ocr_image_to_text(path)
                    if t:
                        ocr_hint = ' OCR: ' + re.sub(r'\s+', ' ', t)[:180]
                detail = f'图片 {w}x{h}.{ocr_hint}'
            elif ext in ('.pptx', '.pptm'):
                txt = ai_ops.extract_file_text(path, max_chars=400, use_ocr=False)
                detail = 'PPT预览: ' + re.sub(r'\s+', ' ', txt)[:240]
            else:
                txt = ai_ops.extract_file_text(path, max_chars=450, use_ocr=False)
                detail = '文本预览: ' + re.sub(r'\s+', ' ', txt)[:260]
        except Exception as exc:
            detail = f'预览跳过: {exc}'
        lines.append(f'{head}\n   {detail}')

    if len(files) > max_preview_files:
        lines.append(f'... 另有 {len(files) - max_preview_files} 个文件未在此列出（脚本中可通过 INPUT_FILES 全部读取）')
    return '\n'.join(lines)


def _extract_json_or_code(raw: str) -> dict:
    try:
        return ai_ops._parse_json_obj(raw)
    except Exception:
        m = re.search(r'```python\s*([\s\S]*?)```', raw or '', re.I)
        if m:
            return {
                'summary': '执行定制脚本完成用户需求',
                'steps': [{'action': 'run_python', 'title': '运行定制处理脚本', 'code': m.group(1).strip()}],
            }
        raise


def plan_ai_task(requirement: str, files: list, config: dict, out_dir: str,
                 allow_inplace: bool = False, allow_sandbox: bool = True,
                 use_ocr: bool = True, client_fn=None, cancel=None,
                 progress=None, on_stream=None, history: list | None = None,
                 previous_outputs: list | None = None) -> dict:
    """Ask the LLM to synthesize an executable multi-step plan yielding final files."""
    req = (requirement or '').strip()
    if not req:
        raise ValueError('请直接输入你的需求描述')
    if cancel and cancel():
        raise RuntimeError('任务已取消')

    fn = client_fn or ai_ops.chat_completion
    if progress:
        progress(0, 1, '正在读取文件结构并规划方案', 0.1)

    prev_existing = [p for p in (previous_outputs or ()) if p and os.path.exists(p)]
    inspect_list = list(dict.fromkeys(prev_existing + list(files or ())))
    manifest = inspect_input_files(inspect_list, use_ocr=use_ocr)

    # For small self-contained prompts, include full readable text when helpful
    inline_corpus = ''
    if inspect_list and len(inspect_list) <= 4:
        chunks = []
        total_len = 0
        for fp in inspect_list:
            try:
                txt = ai_ops.extract_file_text(fp, max_chars=4000, use_ocr=use_ocr)
                if txt:
                    part = f'--- 文件: {os.path.basename(fp)} ---\n{txt}'
                    chunks.append(part)
                    total_len += len(part)
            except Exception:
                pass
            if total_len > 10000:
                break
        if chunks:
            inline_corpus = '\n\n部分输入文件正文参考（若数量多或需精确读取请优先使用 batch_ai_files / run_python）：\n' + '\n\n'.join(chunks)

    followup_section = ''
    if history or prev_existing:
        ctx_lines = ['多轮上下文（用户正基于前序结果继续微调或追加处理）：']
        for i, h in enumerate((history or ())[-4:], 1):
            if isinstance(h, dict):
                ctx_lines.append(
                    f'- 第 {i} 轮需求：{h.get("requirement", "")}\n'
                    f'  已完成方案：{h.get("summary", "")}'
                )
        if prev_existing:
            ctx_lines.append('上一轮已产出文件（已自动纳入 INPUT_FILES 前部，可直接读取或二次加工）：')
            for p in prev_existing[:10]:
                ctx_lines.append(f'  * {os.path.basename(p)} [{p}]')
        followup_section = '\n'.join(ctx_lines) + '\n\n'

    sandbox_note = (
        '允许使用 `run_python` 编写安全 Python 脚本处理复杂统计、数据清洗、精确表格计算或逐份文件处理。'
        if allow_sandbox else
        '当前已关闭脚本沙箱，禁止使用 `run_python`，请仅使用 write_* / toolbox_op / batch_ai_files。'
    )
    inplace_note = (
        '用户允许就地修改/重命名原文件（将自动备份）。'
        if allow_inplace else
        f'严禁修改源文件！所有结果必须作为新文件保存到输出目录 `{out_dir}`。'
    )

    prompt = (
        f'{followup_section}'
        f'用户需求：\n{req}\n\n'
        f'输出目录：{out_dir}\n'
        f'权限约束：{inplace_note} {sandbox_note}\n\n'
        f'输入文件概况：\n{manifest}{inline_corpus}\n\n'
        f'{_TOOL_CATALOG_DOC}\n\n'
        '请直接输出严格合法的 JSON 对象（不要有多余说明文字），格式如下：\n'
        '{\n'
        '  "summary": "对如何完成该需求并输出最终文件的简明中文说明",\n'
        '  "steps": [\n'
        '    {"action": "步骤类型", "title": "本步中文说明", ...对应参数}\n'
        '  ]\n'
        '}\n'
        '要求：\n'
        '1. 必须确保最后能产出用户想要的实际文件（Word/Excel/PPT/PDF/TXT/整理后的文件），绝不要只回复“建议用户打开某页面”。\n'
        '2. `write_*` 中的 `filename` 只能填相对文件名（如 "汇总报告.docx"），不要填绝对路径。\n'
        '3. 如果文件多且要按固定字段提表或分类/重命名，优先用 `batch_ai_files` 或 `run_python` + `ai_ask`。\n'
    )

    messages = [
        {'role': 'system', 'content': '你是青雁批量工具箱的全自主文件处理智能体，必须规划可直接执行并产出最终文件的步骤，只输出合法 JSON 对象。'},
        {'role': 'user', 'content': prompt},
    ]
    if client_fn is None and on_stream is not None:
        stream_state = {'len': 0, 'ts': 0.0}

        def _stream_cb(_delta: str, full_txt: str):
            now_ts = time.monotonic()
            if len(full_txt) - stream_state['len'] >= 12 or now_ts - stream_state['ts'] >= 0.12:
                stream_state['len'] = len(full_txt)
                stream_state['ts'] = now_ts
                on_stream(re.sub(r'\s+', ' ', full_txt)[-160:])

        reply = ai_ops.chat_completion_stream(
            config, messages, temperature=0.15, timeout=90,
            on_chunk=_stream_cb, cancel=cancel,
        )
    else:
        reply = fn(config, messages, temperature=0.15, timeout=90)
    plan = _extract_json_or_code(reply)
    steps = plan.get('steps')
    if not isinstance(steps, list) or not steps:
        raise ValueError('AI 未返回可执行的步骤列表')
    if not allow_sandbox and any(isinstance(s, dict) and s.get('action') == 'run_python' for s in steps):
        raise ValueError('当前已禁用沙箱脚本模式，但方案包含 run_python；请开启沙箱或换一种指令重试')
    return {
        'requirement': req,
        'summary': str(plan.get('summary') or '按需求处理并输出最终文件'),
        'steps': [s for s in steps if isinstance(s, dict)],
    }


def _rewrite_files_with_ai(files: list, config: dict, instruction: str, out_dir: str,
                           use_ocr: bool = True, client_fn=None, cancel=None,
                           progress=None) -> list[FileResult]:
    fn = client_fn or ai_ops.chat_completion
    os.makedirs(out_dir, exist_ok=True)
    results = []
    t0 = time.monotonic()
    total = len(files)
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        try:
            content = ai_ops.extract_file_text(path, max_chars=12000, use_ocr=use_ocr)
            if not content:
                results.append(FileResult(path, 'skipped', '未提取到可处理文本'))
                continue
            reply = fn(config, [
                {'role': 'system', 'content': '你是专业办公文档编辑助手，请严格按用户要求处理文本，直接输出最终完整正文。'},
                {'role': 'user', 'content': f'处理要求：{instruction or "梳理结构、润色语言并优化排版"}\n\n原文件内容：\n{content}'},
            ], temperature=0.2, timeout=90)
            stem, ext = os.path.splitext(os.path.basename(path))
            if ext.lower() in ('.docx', '.docm'):
                out_p = _uniq_path(os.path.join(out_dir, f'{stem}_AI处理.docx'))
                ai_builders.build_docx(out_p, content=reply)
            else:
                out_ext = ext if ext.lower() in ('.txt', '.md') else '.txt'
                out_p = _uniq_path(os.path.join(out_dir, f'{stem}_AI处理{out_ext}'))
                ai_builders.build_text(out_p, reply)
            results.append(FileResult(path, 'ok', '按需求生成新文档', out_p))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))
    if progress:
        progress(total, total, '完成', time.monotonic() - t0)
    return results


def _collect_result_outputs(res_list: list) -> list[str]:
    out = []
    for r in res_list:
        if getattr(r, 'status', '') != 'ok':
            continue
        outs = getattr(r, 'outputs', None) or []
        if outs:
            out.extend(x for x in outs if x and os.path.exists(x))
        elif getattr(r, 'output', None) and os.path.exists(r.output):
            out.append(r.output)
    return out


def _run_toolbox_step(step: dict, orig_files: list, prev_outputs: list,
                      out_dir: str, allow_inplace: bool) -> tuple[list[FileResult], list[str], list]:
    from engine import advanced_ops, extra_ops, merge_ops, ocr_ops, office_ops, ops

    op = str(step.get('op_name') or '').strip()
    opts = dict(step.get('options') or {})
    use_prev = bool(step.get('use_previous_outputs'))
    target_files = [p for p in (prev_outputs if use_prev and prev_outputs else orig_files) if os.path.exists(p)]
    if not target_files:
        raise ValueError(f'步骤 {op} 没有可处理的输入文件')

    step_out_dir = out_dir if allow_inplace is False else (opts.get('out_dir') or '')
    if not allow_inplace:
        opts['out_dir'] = out_dir

    results: list[FileResult] = []
    undo: list = []

    if op == 'ocr_to_txt':
        for f in target_files:
            results.append(ocr_ops.ocr_file_to_txt(f, {**opts, 'out_dir': out_dir}))
    elif op == 'ocr_to_docx':
        for f in target_files:
            results.append(ocr_ops.ocr_file_to_docx(f, {**opts, 'out_dir': out_dir}))
    elif op == 'ocr_to_excel':
        for f in target_files:
            results.append(ocr_ops.ocr_file_to_excel(f, {**opts, 'out_dir': out_dir}))
    elif op == 'ocr_to_searchable_pdf':
        for f in target_files:
            results.append(ocr_ops.ocr_file_to_searchable_pdf(f, {**opts, 'out_dir': out_dir}))
    elif op == 'desensitize':
        for f in target_files:
            ext = os.path.splitext(f)[1].lower()
            if ext in ('.docx', '.docm'):
                r = extra_ops.docx_desensitize(f, opts)
            elif ext in ('.xlsx', '.xlsm'):
                r = extra_ops.xlsx_desensitize(f, opts)
            else:
                r = extra_ops.text_desensitize(f, opts)
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'docx_extract_tables':
        for f in target_files:
            results.append(extra_ops.docx_extract_tables_excel(f, {**opts, 'out_dir': out_dir}))
    elif op == 'docx_split_heading':
        for f in target_files:
            results.append(extra_ops.docx_split_by_heading(f, {**opts, 'out_dir': out_dir}))
    elif op == 'docx_word_stats':
        for f in target_files:
            results.append(extra_ops.docx_word_stats(f, {**opts, 'out_dir': out_dir}))
    elif op == 'xlsx_beautify':
        for f in target_files:
            r = extra_ops.xlsx_beautify(f, opts)
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'xlsx_merge_vertical':
        dst = ai_builders.resolve_out_path(out_dir, opts.get('filename') or '纵向合并汇总.xlsx', unique=True)
        results.append(merge_ops.merge_files(target_files[0], {
            'files': target_files, 'type': 'Excel 纵向合并(同结构单 Sheet)', 'destination': dst,
        }))
    elif op == 'xlsx_extract_images':
        for f in target_files:
            results.append(advanced_ops.xlsx_extract_images(f, {**opts, 'out_dir': out_dir}))
    elif op == 'docx_merge':
        dst = ai_builders.resolve_out_path(out_dir, opts.get('filename') or '合并文档.docx', unique=True)
        results.append(merge_ops.merge_files(target_files[0], {
            'files': target_files, 'type': 'Word 合并(追加段落)', 'destination': dst,
        }))
    elif op == 'pdf_merge':
        dst = ai_builders.resolve_out_path(out_dir, opts.get('filename') or '合并文档.pdf', unique=True)
        results.append(merge_ops.merge_files(target_files[0], {
            'files': target_files, 'type': 'PDF 合并', 'destination': dst,
        }))
    elif op == 'pdf_merge_toc':
        dst = ai_builders.resolve_out_path(out_dir, opts.get('filename') or '合并文档_含目录.pdf', unique=True)
        from engine import pdf_studio_ops
        results.append(pdf_studio_ops.pdf_merge_with_bookmarks(target_files, dst, add_bookmarks=True))
    elif op == 'pdf_insert_at_page':
        from engine import pdf_studio_ops
        for f in target_files:
            results.append(pdf_studio_ops.pdf_insert_pdf_at_page(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_compress_strong':
        from engine import pdf_studio_ops
        for f in target_files:
            results.append(pdf_studio_ops.pdf_compress_strong(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_add_page_numbers':
        from engine import pdf_studio_ops
        for f in target_files:
            results.append(pdf_studio_ops.pdf_add_page_numbers(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_redact':
        from engine import pdf_studio_ops
        for f in target_files:
            results.append(pdf_studio_ops.pdf_redact_text(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_split':
        results.append(merge_ops.merge_files(target_files[0], {
            'files': target_files, 'type': 'PDF 每 N 页拆分',
            'chunk': int(opts.get('chunk') or 1), 'destination': out_dir,
        }))
    elif op == 'pdf_reorder':
        for f in target_files:
            results.append(extra_ops.pdf_reorder_pages(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_grayscale':
        for f in target_files:
            r = advanced_ops.pdf_grayscale(f, opts)
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'pdf_extract_toc':
        for f in target_files:
            results.append(extra_ops.pdf_extract_toc(f, {**opts, 'out_dir': out_dir}))
    elif op == 'pdf_watermark':
        for f in target_files:
            results.append(office_ops.pdf_watermark(f, {**opts, 'out_dir': out_dir}))
    elif op == 'image_compress_kb':
        for f in target_files:
            r = extra_ops.image_compress_to_kb(f, {**opts, 'out_dir': out_dir})
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'image_trim_border':
        for f in target_files:
            r = extra_ops.image_trim_border(f, opts)
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'text_extract_entities':
        for f in target_files:
            results.append(extra_ops.text_extract_entities(f, {**opts, 'out_dir': out_dir}))
    elif op == 'text_line_transform':
        mode_alias = {
            '按行升序': '行升序排序',
            '按行降序': '行降序排序',
            '包含关键词保留行': '仅保留含关键词行',
            '每行添加前后缀': '每行加前后缀',
        }
        raw_mode = opts.get('line_mode') or opts.get('transform') or '行升序排序'
        norm_opts = {
            **opts,
            'line_mode': mode_alias.get(raw_mode, raw_mode),
            'line_kw': opts.get('line_kw') or opts.get('keyword') or '',
            'line_prefix': opts.get('line_prefix') or opts.get('prefix') or '',
            'line_suffix': opts.get('line_suffix') or opts.get('suffix') or '',
        }
        for f in target_files:
            r = extra_ops.text_line_transform(f, norm_opts)
            results.append(r)
            undo.extend(r.undo or [])
    elif op == 'rename_sanitize_or_case':
        plan = ops.build_rename_plan(target_files, {
            'mode': opts.get('mode') or 'sanitize',
            'case_mode': opts.get('case_mode') or '全小写',
        })
        if allow_inplace:
            for old, _new, _new_name in plan:
                r = ops.process_rename(old, {'_rename_plan': plan})
                results.append(r)
                undo.extend(r.undo or [])
        else:
            for old, _new, new_name in plan:
                dst = ai_builders.resolve_out_path(out_dir, new_name, unique=True)
                shutil.copy2(old, dst)
                results.append(FileResult(old, 'ok', f'另存为 {os.path.basename(dst)}', dst))
    elif op == 'files_flatten':
        dirs = sorted({os.path.dirname(os.path.abspath(f)) for f in target_files})
        for d in dirs:
            results.append(extra_ops.files_flatten_dir(d, {**opts, 'out_dir': step_out_dir}))
    else:
        raise ValueError(f'未知内置工具操作: {op}')

    outputs = _collect_result_outputs(results)
    if not allow_inplace:
        # Remove undo records created by out_dir writes since originals are untouched
        undo = []
    return results, outputs, undo


def _heal_sandbox_script(requirement: str, code: str, error_trace: str,
                         files: list, out_dir: str, config: dict,
                         client_fn=None) -> str:
    fn = client_fn or ai_ops.chat_completion
    prompt = (
        f'你为青雁工作台编写的 Python 处理脚本运行失败，请修复并返回新的完整脚本。\n'
        f'用户原需求：{requirement}\n'
        f'输出目录 OUT_DIR：{out_dir}\n'
        f'输入文件数量：{len(files)}（通过 INPUT_FILES 访问）\n\n'
        f'失败脚本：\n```python\n{code}\n```\n\n'
        f'错误信息：\n{error_trace[-1600:]}\n\n'
        '请输出 JSON 对象：{"code": "修复后的完整可执行 Python 代码"}（禁止 import os/subprocess/socket/urllib，写文件请用 out_path / save_docx / save_xlsx / save_pptx / save_pdf / save_text）。'
    )
    reply = fn(config, [
        {'role': 'system', 'content': '你是 Python 数据处理脚本修复助手，只输出包含 code 字段的合法 JSON 对象。'},
        {'role': 'user', 'content': prompt},
    ], temperature=0.1, timeout=60)
    try:
        data = ai_ops._parse_json_obj(reply)
        if data.get('code'):
            return str(data['code'])
    except Exception:
        pass
    m = re.search(r'```python\s*([\s\S]*?)```', reply or '', re.I)
    if m:
        return m.group(1).strip()
    raise ValueError('AI 未返回有效的修复后脚本')


def execute_ai_plan(plan: dict, files: list, config: dict, out_dir: str,
                    allow_inplace: bool = False, allow_sandbox: bool = True,
                    use_ocr: bool = True, client_fn=None, cancel=None,
                    progress=None, on_step=None) -> dict:
    """Execute a planned list of steps and return step statuses, produced files, and undo actions."""
    os.makedirs(out_dir, exist_ok=True)
    steps = list(plan.get('steps') or [])
    fn = client_fn or ai_ops.chat_completion
    can_llm = bool(client_fn) or bool((config.get('base_url') or '').strip())
    req_text = str(plan.get('requirement') or '')

    step_records = [
        {
            'index': i,
            'action': str(s.get('action') or ''),
            'title': str(s.get('title') or s.get('action') or f'步骤 {i + 1}'),
            'status': '待执行',
            'detail': '',
        }
        for i, s in enumerate(steps)
    ]

    def _emit_step(idx: int, status: str, detail: str = ''):
        step_records[idx]['status'] = status
        step_records[idx]['detail'] = detail
        if on_step:
            on_step(idx, step_records[idx]['action'], step_records[idx]['title'], status, detail)

    all_outputs: list[str] = []
    last_step_outputs: list[str] = []
    undo_actions: list = []
    t0 = time.monotonic()
    total_steps = max(1, len(steps))

    for i, step in enumerate(steps):
        if cancel and cancel():
            _emit_step(i, '已取消', '用户取消执行')
            break
        if progress:
            progress(i, total_steps, step_records[i]['title'], time.monotonic() - t0)
        _emit_step(i, '执行中', '')

        action = str(step.get('action') or '').strip()
        try:
            produced: list[str] = []
            if action == 'write_docx':
                rel = step.get('filename') or 'AI_生成报告.docx'
                if not rel.lower().endswith('.docx'):
                    rel += '.docx'
                dst = ai_builders.resolve_out_path(out_dir, rel, unique=True)
                ai_builders.build_docx(
                    dst,
                    title=str(step.get('title_doc') or step.get('doc_title') or step.get('title') or ''),
                    blocks=step.get('blocks'),
                    content=str(step.get('content') or ''),
                )
                produced = [dst]
                _emit_step(i, '完成', f'生成 {os.path.basename(dst)}')

            elif action == 'write_xlsx':
                rel = step.get('filename') or 'AI_汇总表.xlsx'
                if not rel.lower().endswith('.xlsx'):
                    rel += '.xlsx'
                dst = ai_builders.resolve_out_path(out_dir, rel, unique=True)
                ai_builders.build_xlsx(dst, step.get('sheets') or [])
                produced = [dst]
                _emit_step(i, '完成', f'生成 {os.path.basename(dst)}')

            elif action == 'write_pptx':
                rel = step.get('filename') or 'AI_演示文稿.pptx'
                if not rel.lower().endswith('.pptx'):
                    rel += '.pptx'
                dst = ai_builders.resolve_out_path(out_dir, rel, unique=True)
                ai_builders.build_pptx(dst, step.get('slides') or [])
                produced = [dst]
                _emit_step(i, '完成', f'生成 {os.path.basename(dst)}')

            elif action == 'write_pdf':
                rel = step.get('filename') or 'AI_文档.pdf'
                if not rel.lower().endswith('.pdf'):
                    rel += '.pdf'
                dst = ai_builders.resolve_out_path(out_dir, rel, unique=True)
                ai_builders.build_pdf(
                    dst,
                    title=str(step.get('title_doc') or step.get('doc_title') or step.get('title') or ''),
                    content=str(step.get('content') or ''),
                    blocks=step.get('blocks'),
                )
                produced = [dst]
                _emit_step(i, '完成', f'生成 {os.path.basename(dst)}')

            elif action == 'write_text':
                rel = step.get('filename') or 'AI_文本结果.txt'
                dst = ai_builders.resolve_out_path(out_dir, rel, unique=True)
                ai_builders.build_text(dst, str(step.get('content') or ''))
                produced = [dst]
                _emit_step(i, '完成', f'生成 {os.path.basename(dst)}')

            elif action == 'toolbox_op':
                res_list, produced, step_undo = _run_toolbox_step(
                    step, files, last_step_outputs, out_dir, allow_inplace
                )
                undo_actions.extend(step_undo)
                ok_n = sum(1 for r in res_list if r.status == 'ok')
                fail_n = sum(1 for r in res_list if r.status == 'fail')
                msg = f'成功 {ok_n} 项' + (f'，失败 {fail_n} 项' if fail_n else '')
                _emit_step(i, '完成' if ok_n or not fail_n else '失败', msg)

            elif action == 'batch_ai_files':
                task = str(step.get('task') or 'summarize').strip()
                target_list = [p for p in (last_step_outputs if step.get('use_previous_outputs') and last_step_outputs else files) if os.path.exists(p)]
                if not target_list:
                    raise ValueError('batch_ai_files 没有可处理的输入文件')
                if task == 'summarize':
                    res_list, out_xlsx = ai_ops.ai_summarize_files(
                        target_list, config, out_dir,
                        instruction=str(step.get('instruction') or req_text),
                        use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    if out_xlsx and os.path.exists(out_xlsx):
                        produced.append(out_xlsx)
                        md_p = os.path.splitext(out_xlsx)[0] + '.md'
                        if os.path.exists(md_p):
                            produced.append(md_p)
                    _emit_step(i, '完成', f'摘要 {len(res_list)} 份文件')
                elif task == 'extract_excel':
                    fields = step.get('fields') or ['主题', '关键内容']
                    if isinstance(fields, str):
                        fields = [x.strip() for x in fields.replace('，', ',').split(',') if x.strip()]
                    res_list, out_xlsx = ai_ops.ai_extract_to_excel(
                        target_list, config, fields, out_dir,
                        use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    if out_xlsx and os.path.exists(out_xlsx):
                        produced.append(out_xlsx)
                    _emit_step(i, '完成', f'结构化提表 {len(res_list)} 份')
                elif task in ('translate', 'polish'):
                    res_list = ai_ops.ai_translate_or_polish(
                        target_list, config, task,
                        str(step.get('target_lang') or '中文'),
                        out_dir, instruction=str(step.get('instruction') or ''),
                        use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    produced = _collect_result_outputs(res_list)
                    _emit_step(i, '完成', f'产出 {len(produced)} 个新文件')
                elif task == 'rewrite':
                    res_list = _rewrite_files_with_ai(
                        target_list, config,
                        str(step.get('instruction') or req_text),
                        out_dir, use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    produced = _collect_result_outputs(res_list)
                    _emit_step(i, '完成', f'改写输出 {len(produced)} 个文件')
                elif task == 'smart_rename':
                    rplan = ai_ops.ai_plan_smart_rename(
                        target_list, config, str(step.get('rule') or req_text),
                        use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    if allow_inplace:
                        res_list, u_acts = ai_ops.ai_apply_rename_plan(rplan)
                        undo_actions.extend(u_acts)
                        produced = _collect_result_outputs(res_list)
                        _emit_step(i, '完成', f'原地重命名 {len(produced)} 个文件（可撤销）')
                    else:
                        for item in rplan:
                            if item.get('error'):
                                continue
                            dst = ai_builders.resolve_out_path(out_dir, item['new_name'], unique=True)
                            shutil.copy2(item['path'], dst)
                            produced.append(dst)
                        _emit_step(i, '完成', f'按新文件名复制输出 {len(produced)} 个文件')
                elif task == 'smart_classify':
                    cats = step.get('categories') or []
                    if isinstance(cats, str):
                        cats = [x.strip() for x in cats.replace('，', ',').split(',') if x.strip()]
                    base_root = out_dir
                    cplan = ai_ops.ai_plan_smart_classify(
                        target_list, config, cats, base_root,
                        use_ocr=use_ocr, client_fn=fn, cancel=cancel,
                    )
                    res_list, u_acts = ai_ops.ai_apply_classify_plan(cplan, copy_mode=(not allow_inplace))
                    if allow_inplace:
                        undo_actions.extend(u_acts)
                    produced = _collect_result_outputs(res_list)
                    _emit_step(i, '完成', f'分类整理 {len(produced)} 个文件')
                else:
                    raise ValueError(f'未知批处理子任务: {task}')

            elif action == 'run_python':
                if not allow_sandbox:
                    raise PermissionError('当前未开启安全沙箱脚本权限')
                code = str(step.get('code') or '')

                def _ask(prompt_txt: str) -> str:
                    return fn(config, [{'role': 'user', 'content': prompt_txt}], temperature=0.1)

                src_inputs = (
                    list(last_step_outputs)
                    if step.get('use_previous_outputs') and last_step_outputs
                    else list(files)
                )
                run_res = ai_sandbox.run_sandbox_script(
                    code, src_inputs, out_dir,
                    ai_ask_fn=_ask if can_llm else None,
                    use_ocr=use_ocr, cancel=cancel,
                )
                attempt = 0
                while not run_res['ok'] and attempt < 2 and can_llm and not (cancel and cancel()):
                    attempt += 1
                    _emit_step(i, '自动修复中', f'脚本报错，第 {attempt} 次尝试自动修复…')
                    code = _heal_sandbox_script(
                        req_text, code, run_res['error'], src_inputs, out_dir, config, client_fn=fn,
                    )
                    run_res = ai_sandbox.run_sandbox_script(
                        code, src_inputs, out_dir,
                        ai_ask_fn=_ask if can_llm else None,
                        use_ocr=use_ocr, cancel=cancel,
                    )
                if not run_res['ok']:
                    raise RuntimeError(run_res['error'] or '沙箱脚本执行失败')
                produced = list(run_res.get('created_files') or [])
                detail = f'生成 {len(produced)} 个文件' if produced else '脚本执行成功'
                if attempt:
                    detail += f'（自动修复 {attempt} 次）'
                _emit_step(i, '完成', detail)

            else:
                raise ValueError(f'不支持的步骤动作: {action}')

            if produced:
                last_step_outputs = produced
                for p in produced:
                    if p not in all_outputs:
                        all_outputs.append(p)
        except Exception as exc:
            _emit_step(i, '失败', str(exc))
            if progress:
                progress(total_steps, total_steps, '出现错误', time.monotonic() - t0)
            return {
                'ok': False,
                'summary': plan.get('summary') or '',
                'steps': step_records,
                'outputs': all_outputs,
                'undo_actions': undo_actions,
                'error': f'步骤 {i + 1}（{step_records[i]["title"]}）失败：{exc}',
            }

    if progress:
        progress(total_steps, total_steps, '完成', time.monotonic() - t0)
    return {
        'ok': True,
        'summary': plan.get('summary') or '',
        'steps': step_records,
        'outputs': all_outputs,
        'undo_actions': undo_actions,
        'error': '',
    }


def run_ai_requirement(requirement: str, files: list, config: dict, out_dir: str,
                       allow_inplace: bool = False, allow_sandbox: bool = True,
                       use_ocr: bool = True, client_fn=None, cancel=None,
                       progress=None, on_step=None, on_stream=None,
                       history: list | None = None,
                       previous_outputs: list | None = None) -> dict:
    """One-shot entry: inspect files, plan steps via AI, execute, self-heal, and return deliverables."""
    prev_existing = [p for p in (previous_outputs or ()) if p and os.path.exists(p)]
    effective_files = list(dict.fromkeys(prev_existing + list(files or ())))
    plan = plan_ai_task(
        requirement, files, config, out_dir,
        allow_inplace=allow_inplace, allow_sandbox=allow_sandbox,
        use_ocr=use_ocr, client_fn=client_fn, cancel=cancel, progress=progress,
        on_stream=on_stream, history=history, previous_outputs=previous_outputs,
    )
    return execute_ai_plan(
        plan, effective_files, config, out_dir,
        allow_inplace=allow_inplace, allow_sandbox=allow_sandbox,
        use_ocr=use_ocr, client_fn=client_fn, cancel=cancel,
        progress=progress, on_step=on_step,
    )
