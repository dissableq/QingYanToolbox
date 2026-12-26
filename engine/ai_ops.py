# -*- coding: utf-8 -*-
"""OpenAI-compatible AI batch engine (supports local Ollama/LM Studio & BYOK API)."""
from __future__ import annotations

import json
import os
import re
import shutil
import time
import urllib.error
import urllib.parse
import urllib.request

from engine.core import FileResult
from engine.extra_ops import _style_header_row
from engine.office_ops import _open_docx_compat, _uniq_path
from engine.ops import read_text_auto
from engine.safety import atomic_save, validate_filename
from engine.version import APP_VERSION
from engine.web_ai_bridge import (
    WEB_AI_CHANNELS,
    WEB_BRIDGE_PREFIX,
    is_web_bridge_url,
    resolve_web_channel,
)

AI_PRESETS = (
    ('Ollama (本地离线)', 'http://127.0.0.1:11434/v1', 'qwen2.5:7b'),
    ('LM Studio (本地离线)', 'http://127.0.0.1:1234/v1', 'local-model'),
    ('本地网页反代 (Free-API / 8000)', 'http://127.0.0.1:8000/v1', 'deepseek-chat'),
    *(
        (ch['preset'], WEB_BRIDGE_PREFIX + ch['key'], ch['model'])
        for ch in WEB_AI_CHANNELS
    ),
    ('DeepSeek API', 'https://api.deepseek.com/v1', 'deepseek-chat'),
    ('通义千问 (Qwen)', 'https://dashscope.aliyuncs.com/compatible-mode/v1', 'qwen-plus'),
    ('智谱 GLM', 'https://open.bigmodel.cn/api/paas/v4', 'glm-4-flash'),
    ('豆包 (火山方舟)', 'https://ark.cn-beijing.volces.com/api/v3', 'doubao-1-5-pro-32k-250115'),
    ('Moonshot Kimi', 'https://api.moonshot.cn/v1', 'moonshot-v1-8k'),
    ('硅基流动 (SiliconFlow)', 'https://api.siliconflow.cn/v1', 'Qwen/Qwen2.5-7B-Instruct'),
    ('OpenAI / 自定义兼容接口', 'https://api.openai.com/v1', 'gpt-4o-mini'),
)

IMG_EXTS = frozenset({'.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tif', '.tiff'})
_USER_AGENT = f'QingYanToolbox/{APP_VERSION} (OpenAI-Compatible Client)'
_FIXED_TEMP_MODEL_RE = re.compile(r'^(?:o1|o3|o4)(?:$|-)', re.I)


def _is_fixed_temperature_model(model: str) -> bool:
    name = (model or '').strip().rsplit('/', 1)[-1]
    return bool(_FIXED_TEMP_MODEL_RE.match(name))


def _build_chat_payload(model: str, messages: list, temperature: float,
                        stream: bool = False) -> bytes:
    payload = {'model': model, 'messages': messages}
    if not _is_fixed_temperature_model(model):
        payload['temperature'] = temperature
    if stream:
        payload['stream'] = True
    return json.dumps(payload, ensure_ascii=False).encode('utf-8')


def _retry_delay(attempt: int, exc=None) -> float:
    hdrs = getattr(exc, 'headers', None)
    if hdrs is not None:
        raw = hdrs.get('Retry-After')
        if raw is not None:
            try:
                sec = float(str(raw).strip())
                if sec > 0:
                    return max(0.2, min(8.0, sec))
            except (TypeError, ValueError):
                pass
    return min(4.0, 0.8 * (2 ** attempt))


def _validate_ai_base_url(raw_url: str) -> str:
    """校验 AI 接口 Base URL：仅允许带有效主机名的 http:// 或 https:// 协议。"""
    base_url = (raw_url or '').strip().rstrip('/')
    if not base_url:
        raise ValueError('请先填写 AI 接口地址 (Base URL)')
    parsed = urllib.parse.urlparse(base_url)
    if parsed.scheme.lower() not in ('http', 'https') or not parsed.netloc:
        raise ValueError('AI 接口地址仅支持 http:// 或 https:// 协议，且需包含有效主机名')
    return base_url


def chat_completion(config: dict, messages: list, temperature: float = 0.2,
                    timeout: int = 60, max_retries: int = 2) -> str:
    """Call an OpenAI-compatible /chat/completions endpoint via stdlib urllib with backoff retry."""
    base_url = _validate_ai_base_url(config.get('base_url') or '')
    model = (config.get('model') or '').strip()
    api_key = (config.get('api_key') or '').strip()
    if not model:
        raise ValueError('请先填写模型名称 (Model)')

    url = base_url if base_url.endswith('/chat/completions') else base_url + '/chat/completions'
    body = _build_chat_payload(model, messages, temperature, stream=False)
    headers = {
        'Content-Type': 'application/json',
        'User-Agent': _USER_AGENT,
    }
    if api_key:
        headers['Authorization'] = f'Bearer {api_key}'

    retries = max(0, int(max_retries))
    retryable_http = (429, 502, 503, 504)
    raw = ''
    for attempt in range(retries + 1):
        req = urllib.request.Request(url, data=body, headers=headers, method='POST')
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode('utf-8', errors='replace')
            break
        except urllib.error.HTTPError as exc:
            detail = ''
            try:
                detail = exc.read().decode('utf-8', errors='replace')[:240]
            except Exception:
                pass
            if exc.code == 401:
                raise RuntimeError('API Key 鉴权失败 (HTTP 401)') from exc
            if exc.code == 403:
                raise RuntimeError(f'API 权限被拒或接口拦截 (HTTP 403): {detail or exc.reason}') from exc
            if exc.code in retryable_http and attempt < retries:
                time.sleep(_retry_delay(attempt, exc))
                continue
            raise RuntimeError(f'模型接口返回 HTTP {exc.code}: {detail or exc.reason}') from exc
        except urllib.error.URLError as exc:
            if attempt < retries:
                time.sleep(min(4.0, 0.8 * (2 ** attempt)))
                continue
            raise RuntimeError(f'无法连接模型接口 ({base_url}): {exc.reason}') from exc
        except TimeoutError as exc:
            if attempt < retries:
                time.sleep(min(4.0, 0.8 * (2 ** attempt)))
                continue
            raise RuntimeError(f'模型请求超时 ({timeout}s)') from exc

    try:
        payload = json.loads(raw)
        content = payload['choices'][0]['message']['content']
    except Exception as exc:
        raise RuntimeError(f'无法解析模型响应: {raw[:200]}') from exc
    return str(content or '').strip()


def parse_sse_chunk(line: str) -> str | None:
    """Parse one OpenAI SSE data line. Returns None on [DONE], text delta otherwise."""
    s = (line or '').strip()
    if not s or not s.startswith('data:'):
        return ''
    payload_str = s[5:].strip()
    if payload_str == '[DONE]':
        return None
    try:
        data = json.loads(payload_str)
    except Exception:
        return ''
    if not isinstance(data, dict):
        return ''
    choices = data.get('choices')
    if isinstance(choices, list) and choices:
        c0 = choices[0]
        if isinstance(c0, dict):
            delta = c0.get('delta')
            if isinstance(delta, dict) and isinstance(delta.get('content'), str):
                return delta['content']
            msg = c0.get('message')
            if isinstance(msg, dict) and isinstance(msg.get('content'), str):
                return msg['content']
    return ''


def chat_completion_stream(config: dict, messages: list, temperature: float = 0.2,
                           timeout: int = 90, max_retries: int = 2,
                           on_chunk=None, cancel=None) -> str:
    """Call an OpenAI-compatible SSE stream endpoint with backoff retry & non-stream fallback."""
    base_url = _validate_ai_base_url(config.get('base_url') or '')
    model = (config.get('model') or '').strip()
    api_key = (config.get('api_key') or '').strip()
    if not model:
        raise ValueError('请先填写模型名称 (Model)')

    url = base_url if base_url.endswith('/chat/completions') else base_url + '/chat/completions'
    body = _build_chat_payload(model, messages, temperature, stream=True)
    headers = {
        'Content-Type': 'application/json',
        'Accept': 'text/event-stream, application/json',
        'User-Agent': _USER_AGENT,
    }
    if api_key:
        headers['Authorization'] = f'Bearer {api_key}'

    retries = max(0, int(max_retries))
    retryable_http = (429, 502, 503, 504)
    chunks: list[str] = []

    for attempt in range(retries + 1):
        if cancel and cancel():
            raise RuntimeError('任务已取消')
        req = urllib.request.Request(url, data=body, headers=headers, method='POST')
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                resp_hdrs = getattr(resp, 'headers', None)
                ctype = str(resp_hdrs.get('Content-Type', '') if resp_hdrs else '').lower()
                if 'application/json' in ctype:
                    raw = resp.read().decode('utf-8', errors='replace')
                    payload = json.loads(raw)
                    content = str(payload['choices'][0]['message']['content'] or '').strip()
                    if on_chunk and content:
                        try:
                            on_chunk(content, content)
                        except Exception:
                            pass
                    return content
                for raw_line in resp:
                    if cancel and cancel():
                        raise RuntimeError('任务已取消')
                    line = raw_line.decode('utf-8', errors='replace') if isinstance(raw_line, (bytes, bytearray)) else str(raw_line)
                    delta = parse_sse_chunk(line)
                    if delta is None:
                        break
                    if delta:
                        chunks.append(delta)
                        if on_chunk:
                            try:
                                on_chunk(delta, ''.join(chunks))
                            except Exception:
                                pass
                return ''.join(chunks).strip()
        except urllib.error.HTTPError as exc:
            detail = ''
            try:
                detail = exc.read().decode('utf-8', errors='replace')[:240]
            except Exception:
                pass
            if exc.code == 401:
                raise RuntimeError('API Key 鉴权失败 (HTTP 401)') from exc
            if exc.code == 403:
                raise RuntimeError(f'API 权限被拒或接口拦截 (HTTP 403): {detail or exc.reason}') from exc
            if exc.code in (400, 422) and not chunks:
                res = chat_completion(
                    config, messages, temperature=temperature, timeout=timeout, max_retries=0,
                )
                if on_chunk and res:
                    try:
                        on_chunk(res, res)
                    except Exception:
                        pass
                return res
            if exc.code in retryable_http and not chunks and attempt < retries:
                time.sleep(_retry_delay(attempt, exc))
                continue
            raise RuntimeError(f'模型接口返回 HTTP {exc.code}: {detail or exc.reason}') from exc
        except urllib.error.URLError as exc:
            if not chunks and attempt < retries:
                time.sleep(min(4.0, 0.8 * (2 ** attempt)))
                continue
            raise RuntimeError(f'无法连接模型接口 ({base_url}): {exc.reason}') from exc
        except TimeoutError as exc:
            if not chunks and attempt < retries:
                time.sleep(min(4.0, 0.8 * (2 ** attempt)))
                continue
            raise RuntimeError(f'模型请求超时 ({timeout}s)') from exc

    return ''.join(chunks).strip()


def fetch_models(config: dict, timeout: int = 12) -> tuple[bool, list[str], str]:
    """拉取 OpenAI 兼容接口（或本地 Ollama）的可用模型列表。"""
    raw_url = (config.get('base_url') or '').strip()
    if is_web_bridge_url(raw_url):
        ch = resolve_web_channel(raw_url)
        if not ch:
            return False, [], '无法识别的网页反代通道地址'
        return True, [ch['model']], f'网页反代通道无需拉取模型：{ch["name"]}'

    base_url = _validate_ai_base_url(raw_url)
    api_key = (config.get('api_key') or '').strip()
    headers = {'User-Agent': _USER_AGENT, 'Accept': 'application/json'}
    if api_key:
        headers['Authorization'] = f'Bearer {api_key}'

    candidates = [base_url + '/models']
    parsed = urllib.parse.urlparse(base_url)
    if parsed.path.rstrip('/').endswith('/v1'):
        root_origin = f'{parsed.scheme}://{parsed.netloc}'
        candidates.append(root_origin + '/api/tags')

    last_err = '未能获取到模型列表'
    for url in candidates:
        req = urllib.request.Request(url, headers=headers, method='GET')
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read().decode('utf-8', errors='replace')
            payload = json.loads(raw)
            names: list[str] = []
            if isinstance(payload, dict):
                if isinstance(payload.get('data'), list):
                    for item in payload['data']:
                        if isinstance(item, dict) and item.get('id'):
                            names.append(str(item['id']).strip())
                elif isinstance(payload.get('models'), list):
                    for item in payload['models']:
                        if isinstance(item, dict):
                            mid = item.get('id') or item.get('name')
                            if mid:
                                names.append(str(mid).strip())
            unique = sorted({n for n in names if n})
            if unique:
                return True, unique, f'成功获取 {len(unique)} 个可用模型'
            last_err = '接口返回成功，但模型列表为空'
        except urllib.error.HTTPError as exc:
            if exc.code == 401:
                return False, [], 'API Key 鉴权失败 (HTTP 401)'
            if exc.code == 403:
                return False, [], 'API 权限被拒或被拦截 (HTTP 403)'
            last_err = f'HTTP {exc.code}: {exc.reason}'
        except Exception as exc:
            last_err = str(exc)
    return False, [], last_err


def export_ai_run_report(out_dir: str, requirement: str, steps: list, outputs: list) -> str:
    """将本次 AI 工作台执行过程与产出清单导出为 Markdown 报告。"""
    os.makedirs(out_dir, exist_ok=True)
    stamp = time.strftime('%Y%m%d_%H%M%S')
    out_path = _uniq_path(os.path.join(out_dir, f'AI_执行报告_{stamp}.md'))
    lines = [
        '# 青雁 AI 智能工作台执行报告',
        '',
        f'- **生成时间**：{time.strftime("%Y-%m-%d %H:%M:%S")}',
        f'- **任务需求**：{(requirement or "").strip() or "（无）"}',
        f'- **产出文件数**：{len(outputs or [])}',
        '',
        '## 执行步骤',
    ]
    if steps:
        for i, st in enumerate(steps, 1):
            title = str(st.get('title') or st.get('action') or f'步骤 {i}')
            status = str(st.get('status') or '')
            detail = str(st.get('detail') or '')
            lines.append(f'{i}. **{title}** [{status}] {detail}'.rstrip())
    else:
        lines.append('- （无步骤明细）')
    lines.append('')
    lines.append('## 产出文件清单')
    if outputs:
        for p in outputs:
            lines.append(f'- `{os.path.basename(p)}` — {p}')
    else:
        lines.append('- （无产出文件）')
    body = '\n'.join(lines) + '\n'

    def _save(dst):
        with open(dst, 'w', encoding='utf-8', newline='\n') as fh:
            fh.write(body)

    atomic_save(_save, out_path)
    return out_path


def test_connection(config: dict, client_fn=None) -> tuple[bool, str]:
    base_url = (config.get('base_url') or '').strip()
    if client_fn is None and is_web_bridge_url(base_url):
        ch = resolve_web_channel(base_url)
        if not ch:
            return False, '无法识别的网页反代通道地址'
        return True, f'网页反代通道已就绪：{ch["name"]}（免 API Key，可点击「打开网页登录」）'
    fn = client_fn or chat_completion
    try:
        reply = fn(config, [{'role': 'user', 'content': '请只回复 OK'}],
                   temperature=0.0, timeout=15)
        model = (config.get('model') or '').strip() or 'model'
        return True, f'连接成功：{model}（响应：{reply[:40]}）'
    except Exception as exc:
        return False, str(exc)


def _parse_json_obj(raw: str) -> dict:
    txt = (raw or '').lstrip('\ufeff').strip()
    m = re.search(r'```(?:json)?\s*([\s\S]*?)```', txt, re.I)
    if m:
        txt = m.group(1).strip()
    start = txt.find('{')
    end = txt.rfind('}')
    if start >= 0 and end > start:
        txt = txt[start:end + 1]
    try:
        data = json.loads(txt)
    except json.JSONDecodeError:
        # 兼容部分大模型在 JSON 末尾多输出尾随逗号的情况
        cleaned = re.sub(r',\s*([}\]])', r'\1', txt)
        data = json.loads(cleaned)
    if not isinstance(data, dict):
        raise ValueError('模型返回不是 JSON 对象')
    return data


def extract_file_text(path: str, max_chars: int = 8000, use_ocr: bool = True) -> str:
    """Extract readable plain text from Office, PDF, image, or text files."""
    ext = os.path.splitext(path)[1].lower()
    text = ''
    if ext in ('.docx', '.docm'):
        d, tmp = _open_docx_compat(path)
        try:
            parts = [p.text for p in d.paragraphs if p.text.strip()]
            for tbl in d.tables:
                for row in tbl.rows:
                    parts.append(' | '.join(c.text.strip() for c in row.cells))
            text = '\n'.join(parts)
        finally:
            if tmp and os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
    elif ext in ('.xlsx', '.xlsm'):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            parts = []
            for ws in wb.worksheets[:5]:
                parts.append(f'[{ws.title}]')
                for idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if idx >= 120:
                        break
                    vals = [str(v) for v in row if v is not None]
                    if vals:
                        parts.append(' | '.join(vals))
            text = '\n'.join(parts)
        finally:
            wb.close()
    elif ext in ('.pptx', '.pptm'):
        from pptx import Presentation
        prs = Presentation(path)
        parts = []
        for idx, slide in enumerate(prs.slides, 1):
            slide_bits = []
            for sh in slide.shapes:
                if getattr(sh, 'has_text_frame', False) and sh.text_frame.text.strip():
                    slide_bits.append(sh.text_frame.text.strip())
            if slide_bits:
                parts.append(f'[Slide {idx}] ' + ' '.join(slide_bits))
        text = '\n'.join(parts)
    elif ext == '.pdf':
        import pymupdf
        doc = pymupdf.open(path)
        try:
            parts = [p.get_text('text').strip() for p in doc]
        finally:
            doc.close()
        text = '\n'.join(p for p in parts if p)
        if not text.strip() and use_ocr:
            from engine.ocr_ops import ocr_pdf_pages
            text = '\n'.join(t for _pno, t in ocr_pdf_pages(path) if t.strip())
    elif ext in IMG_EXTS:
        if use_ocr:
            from engine.ocr_ops import ocr_image_to_text
            text = ocr_image_to_text(path)
    else:
        text = read_text_auto(path)

    text = (text or '').strip()
    if len(text) > max_chars:
        text = text[:max_chars] + '\n...(已截断)'
    return text


def ai_summarize_files(files: list, config: dict, out_dir: str,
                       instruction: str = '', use_ocr: bool = True,
                       client_fn=None, cancel=None, progress=None):
    import openpyxl

    fn = client_fn or chat_completion
    os.makedirs(out_dir, exist_ok=True)
    results = []
    rows = []
    t0 = time.monotonic()
    total = len(files)
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        try:
            content = extract_file_text(path, use_ocr=use_ocr)
            if not content:
                results.append(FileResult(path, 'skipped', '未提取到文本内容'))
                continue
            prompt = (
                '请阅读以下文档内容，输出 JSON 对象：'
                '{"summary": "一句话核心摘要", "key_points": ["要点1", "要点2"], "category": "文档类型/主题"}。\n'
                + (f'附加要求：{instruction}\n' if instruction else '')
                + f'文件名：{os.path.basename(path)}\n内容：\n{content}'
            )
            reply = fn(config, [
                {'role': 'system', 'content': '你是严谨的中文办公文档分析助手，只输出合法 JSON 对象。'},
                {'role': 'user', 'content': prompt},
            ])
            try:
                data = _parse_json_obj(reply)
                summary = str(data.get('summary') or reply)
                pts = data.get('key_points')
                points = '；'.join(str(x) for x in pts) if isinstance(pts, list) else str(pts or '')
                cat = str(data.get('category') or '')
            except Exception:
                summary, points, cat = reply, '', ''
            rows.append((os.path.basename(path), cat, summary, points, path))
            results.append(FileResult(path, 'ok', summary[:80]))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))

    summary_xlsx = ''
    if rows:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'AI文档摘要'
        ws.append(['文件名', '分类/主题', '核心摘要', '关键要点', '原路径'])
        for r in rows:
            ws.append(list(r))
        _style_header_row(ws, 5)
        summary_xlsx = _uniq_path(os.path.join(out_dir, 'AI_文档摘要汇总.xlsx'))
        atomic_save(wb.save, summary_xlsx)
        md_path = os.path.splitext(summary_xlsx)[0] + '.md'
        md_lines = ['# AI 文档摘要汇总\n']
        for name, cat, summary, points, _p in rows:
            md_lines.append(f'## {name}' + (f'（{cat}）' if cat else ''))
            md_lines.append(f'- **摘要**：{summary}')
            if points:
                md_lines.append(f'- **要点**：{points}')
            md_lines.append('')
        with open(md_path, 'w', encoding='utf-8', newline='\n') as fh:
            fh.write('\n'.join(md_lines))
    if progress:
        progress(total, total, '完成', time.monotonic() - t0)
    return results, summary_xlsx


def ai_extract_to_excel(files: list, config: dict, fields: list, out_dir: str,
                        use_ocr: bool = True, client_fn=None, cancel=None,
                        progress=None):
    import openpyxl

    fn = client_fn or chat_completion
    clean_fields = [f.strip() for f in fields if f and f.strip()]
    if not clean_fields:
        raise ValueError('请至少填写一个需要提取的字段名')
    os.makedirs(out_dir, exist_ok=True)
    results = []
    rows = []
    t0 = time.monotonic()
    total = len(files)
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        try:
            content = extract_file_text(path, use_ocr=use_ocr)
            if not content:
                results.append(FileResult(path, 'skipped', '未提取到文本内容'))
                continue
            prompt = (
                f'从以下文档中提取这些字段：{json.dumps(clean_fields, ensure_ascii=False)}。\n'
                '请严格返回 JSON 对象，键为上述字段名，缺失字段填 ""。\n'
                f'文件名：{os.path.basename(path)}\n内容：\n{content}'
            )
            reply = fn(config, [
                {'role': 'system', 'content': '你是精确的信息抽取助手，只输出合法 JSON 对象。'},
                {'role': 'user', 'content': prompt},
            ], temperature=0.0)
            data = _parse_json_obj(reply)
            row = [os.path.basename(path)] + [str(data.get(k, '') or '') for k in clean_fields]
            rows.append(row)
            results.append(FileResult(path, 'ok', f'提取 {len(clean_fields)} 个字段'))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))

    out_xlsx = ''
    if rows:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = '结构化提取'
        headers = ['文件名'] + clean_fields
        ws.append(headers)
        for r in rows:
            ws.append(r)
        _style_header_row(ws, len(headers))
        out_xlsx = _uniq_path(os.path.join(out_dir, 'AI_结构化提取.xlsx'))
        atomic_save(wb.save, out_xlsx)
    if progress:
        progress(total, total, '完成', time.monotonic() - t0)
    return results, out_xlsx


def ai_plan_smart_rename(files: list, config: dict, rule_hint: str,
                         use_ocr: bool = True, client_fn=None, cancel=None,
                         progress=None) -> list:
    fn = client_fn or chat_completion
    plan = []
    used: dict[str, set[str]] = {}
    for f in files:
        dp = os.path.abspath(os.path.dirname(f))
        if dp not in used and os.path.isdir(dp):
            used[dp] = {os.path.normcase(n) for n in os.listdir(dp)}

    t0 = time.monotonic()
    total = len(files)
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        old_name = os.path.basename(path)
        stem, ext = os.path.splitext(old_name)
        dp = os.path.abspath(os.path.dirname(path))
        try:
            content = extract_file_text(path, max_chars=4000, use_ocr=use_ocr)
            prompt = (
                f'请根据文档内容与命名规则为文件起一个新的主文件名（不含扩展名）。\n'
                f'命名规则：{rule_hint or "提炼日期、主题或核心实体，简明规范"}\n'
                f'原文件名：{old_name}\n'
                f'输出 JSON 对象：{{"stem": "新主文件名", "reason": "简短依据"}}\n'
                f'内容：\n{content or "(无正文，仅根据原文件名规范化)"}'
            )
            reply = fn(config, [
                {'role': 'system', 'content': '你是文件命名助手，禁止输出路径分隔符和非法字符，只输出 JSON。'},
                {'role': 'user', 'content': prompt},
            ], temperature=0.1)
            data = _parse_json_obj(reply)
            new_stem = str(data.get('stem') or stem).strip()
            new_stem = os.path.splitext(new_stem)[0] if new_stem.lower().endswith(ext.lower()) and ext else new_stem
            new_stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', new_stem).strip(' .') or stem
            new_name = new_stem + ext
            validate_filename(new_name)
            taken = used.setdefault(dp, set())
            if (os.path.normcase(new_name) != os.path.normcase(old_name)
                    and os.path.normcase(new_name) in taken):
                k = 1
                while os.path.normcase(f'{new_stem}_{k}{ext}') in taken:
                    k += 1
                new_name = f'{new_stem}_{k}{ext}'
            taken.discard(os.path.normcase(old_name))
            taken.add(os.path.normcase(new_name))
            plan.append({
                'path': path,
                'old_name': old_name,
                'new_name': new_name,
                'reason': str(data.get('reason') or ''),
                'error': '',
            })
        except Exception as exc:
            plan.append({
                'path': path,
                'old_name': old_name,
                'new_name': old_name,
                'reason': '',
                'error': str(exc),
            })
    if progress:
        progress(total, total, '预览完成', time.monotonic() - t0)
    return plan


def ai_apply_rename_plan(plan: list) -> tuple[list, list]:
    results = []
    undo_actions = []
    for row in plan:
        src = row['path']
        if row.get('error'):
            results.append(FileResult(src, 'fail', row['error']))
            continue
        new_name = row['new_name']
        if new_name == row['old_name']:
            results.append(FileResult(src, 'skipped', '名称未变化'))
            continue
        dst = os.path.join(os.path.dirname(os.path.abspath(src)), new_name)
        try:
            if os.path.exists(dst):
                results.append(FileResult(src, 'fail', f'目标文件已存在：{new_name}'))
                continue
            os.rename(src, dst)
            act = {'src': src, 'dst': dst, 'kind': 'move'}
            undo_actions.append(act)
            results.append(FileResult(src, 'ok', f'→ {new_name}', dst, undo=[act]))
        except Exception as exc:
            results.append(FileResult(src, 'fail', str(exc)))
    return results, undo_actions


def ai_plan_smart_classify(files: list, config: dict, categories: list,
                           target_root: str, use_ocr: bool = True,
                           client_fn=None, cancel=None, progress=None) -> list:
    fn = client_fn or chat_completion
    cats = [c.strip() for c in categories if c and c.strip()]
    plan = []
    t0 = time.monotonic()
    total = len(files)
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        try:
            content = extract_file_text(path, max_chars=4000, use_ocr=use_ocr)
            cat_hint = f'候选分类：{json.dumps(cats, ensure_ascii=False)}' if cats else '请自动归纳一个简短中文分类名'
            prompt = (
                f'请判断以下文件最适合归入哪个分类目录。\n{cat_hint}\n'
                f'文件名：{os.path.basename(path)}\n'
                '输出 JSON 对象：{"category": "分类目录名", "reason": "分类理由"}\n'
                f'内容：\n{content or "(无正文，按文件名判断)"}'
            )
            reply = fn(config, [
                {'role': 'system', 'content': '你是文档归档分类助手，只输出合法 JSON。'},
                {'role': 'user', 'content': prompt},
            ], temperature=0.1)
            data = _parse_json_obj(reply)
            cat = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', '_', str(data.get('category') or '未分类')).strip(' .') or '未分类'
            base_root = target_root.strip() if target_root and target_root.strip() else os.path.dirname(os.path.abspath(path))
            dest = os.path.join(base_root, cat, os.path.basename(path))
            plan.append({
                'path': path,
                'category': cat,
                'dest': dest,
                'reason': str(data.get('reason') or ''),
                'error': '',
            })
        except Exception as exc:
            plan.append({
                'path': path,
                'category': '',
                'dest': '',
                'reason': '',
                'error': str(exc),
            })
    if progress:
        progress(total, total, '预览完成', time.monotonic() - t0)
    return plan


def ai_apply_classify_plan(plan: list, copy_mode: bool = False) -> tuple[list, list]:
    results = []
    undo_actions = []
    for row in plan:
        src = row['path']
        if row.get('error'):
            results.append(FileResult(src, 'fail', row['error']))
            continue
        if os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(row['dest'])):
            results.append(FileResult(src, 'skipped', '已在目标分类目录'))
            continue
        dest = _uniq_path(row['dest'])
        try:
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            if copy_mode:
                shutil.copy2(src, dest)
                results.append(FileResult(src, 'ok', f'复制到 [{row["category"]}]', dest))
            else:
                shutil.move(src, dest)
                act = {'src': src, 'dst': dest, 'kind': 'move'}
                undo_actions.append(act)
                results.append(FileResult(src, 'ok', f'归档到 [{row["category"]}]', dest, undo=[act]))
        except Exception as exc:
            results.append(FileResult(src, 'fail', str(exc)))
    return results, undo_actions


def ai_translate_or_polish(files: list, config: dict, mode: str, target_lang: str,
                           out_dir: str, instruction: str = '',
                           use_ocr: bool = True, client_fn=None,
                           cancel=None, progress=None):
    import docx

    fn = client_fn or chat_completion
    os.makedirs(out_dir, exist_ok=True)
    results = []
    t0 = time.monotonic()
    total = len(files)
    task_desc = f'翻译为{target_lang}' if mode == 'translate' else '专业润色与错别字纠偏（保留原意）'
    for idx, path in enumerate(files, 1):
        if cancel and cancel():
            break
        if progress:
            progress(idx - 1, total, os.path.basename(path), time.monotonic() - t0)
        try:
            content = extract_file_text(path, max_chars=12000, use_ocr=use_ocr)
            if not content:
                results.append(FileResult(path, 'skipped', '未提取到可处理文本'))
                continue
            prompt = (
                f'任务：{task_desc}\n'
                + (f'补充要求：{instruction}\n' if instruction else '')
                + '请直接输出处理后的完整正文，不要附加多余解释。\n\n'
                + content
            )
            out_text = fn(config, [
                {'role': 'system', 'content': '你是专业的文档翻译与编辑助手。'},
                {'role': 'user', 'content': prompt},
            ], temperature=0.2)
            stem, ext = os.path.splitext(os.path.basename(path))
            suffix = f'_{target_lang}' if mode == 'translate' else '_润色'
            if ext.lower() in ('.docx', '.docm'):
                out_path = _uniq_path(os.path.join(out_dir, f'{stem}{suffix}.docx'))
                doc = docx.Document()
                for line in out_text.splitlines():
                    doc.add_paragraph(line)
                atomic_save(doc.save, out_path)
            else:
                out_ext = ext if ext.lower() in ('.txt', '.md') else '.txt'
                out_path = _uniq_path(os.path.join(out_dir, f'{stem}{suffix}{out_ext}'))

                def _save(dst):
                    with open(dst, 'w', encoding='utf-8', newline='\n') as fh:
                        fh.write(out_text)

                atomic_save(_save, out_path)
            results.append(FileResult(path, 'ok', task_desc, out_path))
        except Exception as exc:
            results.append(FileResult(path, 'fail', str(exc)))
    if progress:
        progress(total, total, '完成', time.monotonic() - t0)
    return results


_LOCAL_REGEX_HINTS = (
    (('手机号', '电话', '手机'), r'1[3-9]\d{9}', '匹配中国大陆 11 位手机号'),
    (('身份证', '证件'), r'[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx]', '匹配 18 位身份证号'),
    (('邮箱', 'email', '邮件'), r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}', '匹配常见电子邮箱地址'),
    (('日期', '年月日'), r'\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?', '匹配 YYYY-MM-DD / 中文日期'),
    (('网址', 'url', '链接', 'http'), r'https?://[^\s]+', '匹配 HTTP/HTTPS 网址'),
)


def ai_nl_assistant(query: str, config: dict, available_tools: list,
                    client_fn=None) -> dict:
    """Recommend toolbox operations and generate regex from natural language."""
    q = (query or '').strip()
    if not q:
        raise ValueError('请输入你的需求描述')

    # Local offline matching fallback
    q_low = q.casefold()
    tokens = [t for t in re.split(r'[\s,，。；;、/]+', q_low) if t]
    scored = []
    for page, op, hint in available_tools:
        hay = f'{page} {op} {hint}'.casefold()
        score = sum(2 if tok in op.casefold() else 1 for tok in tokens if tok in hay)
        if any(k in q_low for k in ('ocr', '扫描', '识别文字')) and 'ocr' in hay:
            score += 4
        if any(k in q_low for k in ('脱敏', '隐私', '打码', '隐藏手机')) and '脱敏' in hay:
            score += 4
        if score > 0:
            scored.append((score, page, op, hint))
    scored.sort(key=lambda x: -x[0])
    local_recs = [(p, o, h or p) for _s, p, o, h in scored[:5]]
    local_regex = ''
    local_exp = '基于本地关键词离线匹配推荐以上工具（无需联网）。'
    for keys, rx, desc in _LOCAL_REGEX_HINTS:
        if any(k in q_low for k in keys):
            local_regex = rx
            local_exp += f'\n正则说明：{desc}'
            break

    has_remote = bool(client_fn) or bool((config.get('base_url') or '').strip())
    if not has_remote:
        return {'recommended': local_recs, 'regex': local_regex, 'explanation': local_exp}

    fn = client_fn or chat_completion
    catalog = '\n'.join(f'- [{p}] {o}: {h}' for p, o, h in available_tools[:120])
    prompt = (
        f'用户需求：{q}\n'
        f'可选工具目录：\n{catalog}\n\n'
        '请输出 JSON 对象：{"recommended": [{"page": "页面名", "op": "操作名", "reason": "推荐原因"}], '
        '"regex": "如果用户需要正则匹配则给出正则表达式，否则为空字符串", "explanation": "简明操作建议"}。'
    )
    try:
        reply = fn(config, [
            {'role': 'system', 'content': '你是青雁批量工具箱的智能向导，只输出合法 JSON 对象。'},
            {'role': 'user', 'content': prompt},
        ], temperature=0.1)
        data = _parse_json_obj(reply)
        recs = []
        for item in data.get('recommended') or []:
            if isinstance(item, dict) and item.get('page'):
                recs.append((str(item['page']), str(item.get('op') or ''), str(item.get('reason') or '')))
        return {
            'recommended': recs or local_recs,
            'regex': str(data.get('regex') or local_regex),
            'explanation': str(data.get('explanation') or local_exp),
        }
    except Exception:
        return {'recommended': local_recs, 'regex': local_regex, 'explanation': local_exp}
