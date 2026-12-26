# -*- coding: utf-8 -*-
"""Optional multimodal AI vision OCR bridge for complex tables and layouts."""
from __future__ import annotations

import base64
import io
import re
from typing import Any, Callable, Dict, List, Optional, Tuple

from engine.io_utils import extract_json_object


def _extract_json_obj(raw_text: str) -> Optional[dict]:
    obj = extract_json_object(raw_text)
    return obj if obj else None


def _parse_markdown_table_lines(lines: List[str]) -> Tuple[List[List[str]], int]:
    rows: List[List[str]] = []
    idx = 0
    while idx < len(lines):
        ln = lines[idx].strip()
        if not ('|' in ln and (ln.startswith('|') or ln.count('|') >= 2)):
            break
        parts = [c.strip() for c in ln.strip('|').split('|')]
        if parts and all(re.fullmatch(r':?-{2,}:?', p or '') for p in parts):
            idx += 1
            continue
        rows.append(parts)
        idx += 1
    max_c = max((len(r) for r in rows), default=0)
    if max_c:
        rows = [r + [''] * (max_c - len(r)) for r in rows]
    return rows, idx


def _parse_markdown_blocks(raw_text: str) -> List[Dict[str, Any]]:
    lines = str(raw_text or '').splitlines()
    blocks: List[Dict[str, Any]] = []
    para: List[str] = []
    i = 0

    def _flush():
        if para:
            blocks.append({'type': 'paragraph', 'text': ' '.join(para).strip(), 'centered': False})
            para.clear()

    while i < len(lines):
        s = lines[i].strip()
        if not s:
            _flush()
            i += 1
            continue
        if s.startswith('```'):
            _flush()
            i += 1
            continue
        if s.startswith('#'):
            _flush()
            hashes = len(s) - len(s.lstrip('#'))
            title = s[hashes:].strip()
            if title:
                blocks.append({'type': 'heading', 'level': min(3, max(1, hashes)), 'text': title, 'centered': False})
            i += 1
            continue
        if '|' in s and (s.startswith('|') or s.count('|') >= 2):
            tbl_rows, consumed = _parse_markdown_table_lines(lines[i:])
            if tbl_rows and len(tbl_rows[0]) >= 2:
                _flush()
                blocks.append({'type': 'table', 'rows': tbl_rows, 'merges': [], 'col_widths': []})
                i += max(1, consumed)
                continue
        para.append(s)
        i += 1
    _flush()
    return blocks


def _image_to_data_uri(pil_img, max_side: int = 1600) -> str:
    from PIL import Image

    im = pil_img if pil_img.mode == 'RGB' else pil_img.convert('RGB')
    w, h = im.size
    longest = max(w, h, 1)
    if longest > max_side:
        scale = max_side / float(longest)
        resample = getattr(getattr(Image, 'Resampling', Image), 'LANCZOS', Image.LANCZOS)
        im = im.resize((max(1, round(w * scale)), max(1, round(h * scale))), resample)
    buf = io.BytesIO()
    im.save(buf, format='JPEG', quality=90)
    b64 = base64.b64encode(buf.getvalue()).decode('ascii')
    return f'data:image/jpeg;base64,{b64}'


def ai_vision_extract_page(
    pil_img,
    target: str,
    ai_config: Optional[Dict[str, Any]],
    client_fn: Optional[Callable] = None,
) -> Dict[str, Any]:
    """调用多模态视觉模型（本地 Ollama/LM Studio 或自配 API）识别复杂手写/盖章/多级表格。"""
    cfg = dict(ai_config or {})
    if not (cfg.get('base_url') or '').strip() or not (cfg.get('model') or '').strip():
        raise ValueError('已启用 AI 视觉模式，但尚未在「AI 智能工作台」配置接口地址与视觉模型名称')

    data_uri = _image_to_data_uri(pil_img)
    if target == 'excel':
        sys_prompt = (
            '你是高精度文档表格 OCR 提取助手。请仔细查看图片中的所有表格（含手写数字、印章下方文字及合并单元格），'
            '仅返回合法 JSON，格式：{"tables": [{"title": "表名", "rows": [["列1", "列2"]], "merges": [[r0, c0, r1, c1]]}]}。'
            '每行 cell 数保持一致，空单元格用 ""，合并区域除左上角外其他格留 ""。不要输出解释文字。'
        )
        user_txt = '请把图片中的全部表格及内容准确提取为上述 JSON；若无表格但有清单文字，请整理为规整行列表格。'
    else:
        sys_prompt = (
            '你是高精度文档版面还原 OCR 助手。请查看图片里的标题、自然段与表格（含手写批注和印章附近文字），'
            '仅返回合法 JSON，格式：{"blocks": ['
            '{"type": "heading", "level": 1, "text": "...", "centered": true}, '
            '{"type": "paragraph", "text": "..."}, '
            '{"type": "table", "rows": [["...", "..."]], "merges": [[r0, c0, r1, c1]]}'
            ']}。不要输出多余解释。'
        )
        user_txt = '请按从上到下的阅读顺序提取图片全部内容与表格并输出 JSON。'

    messages = [
        {'role': 'system', 'content': sys_prompt},
        {
            'role': 'user',
            'content': [
                {'type': 'text', 'text': user_txt},
                {'type': 'image_url', 'image_url': {'url': data_uri}},
            ],
        },
    ]
    if client_fn is not None:
        raw = client_fn(cfg, messages)
    else:
        from engine import ai_ops
        raw = ai_ops.chat_completion(cfg, messages, temperature=0.1, timeout=90)

    obj = _extract_json_obj(raw)
    if target == 'excel':
        if obj and isinstance(obj.get('tables'), list):
            tables = []
            for idx, tbl in enumerate(obj['tables'], 1):
                if not isinstance(tbl, dict):
                    continue
                rows = [
                    [str(c if c is not None else '').strip() for c in r]
                    for r in (tbl.get('rows') or [])
                    if isinstance(r, (list, tuple))
                ]
                if not rows:
                    continue
                mc = max((len(r) for r in rows), default=0)
                rows = [r + [''] * (mc - len(r)) for r in rows]
                merges = []
                for m in (tbl.get('merges') or []):
                    if isinstance(m, (list, tuple)) and len(m) == 4:
                        try:
                            r0, c0, r1, c1 = [int(v) for v in m]
                            if 0 <= r0 <= r1 < len(rows) and 0 <= c0 <= c1 < mc and (r1 > r0 or c1 > c0):
                                merges.append((r0, c0, r1, c1))
                        except Exception:
                            continue
                tables.append({
                    'title': str(tbl.get('title') or f'表{idx}').strip(),
                    'rows': rows,
                    'merges': merges,
                })
            if tables:
                return {'tables': tables}
        md_blocks = _parse_markdown_blocks(raw)
        md_tables = [b for b in md_blocks if b['type'] == 'table']
        if md_tables:
            return {
                'tables': [
                    {'title': f'表{i}', 'rows': t['rows'], 'merges': []}
                    for i, t in enumerate(md_tables, 1)
                ],
            }
        text_lines = [ln.strip() for ln in str(raw or '').splitlines() if ln.strip()]
        return {'tables': [{'title': '识别文本', 'rows': [[ln] for ln in text_lines], 'merges': []}]} if text_lines else {'tables': []}

    if obj and isinstance(obj.get('blocks'), list):
        cleaned: List[Dict[str, Any]] = []
        for blk in obj['blocks']:
            if not isinstance(blk, dict):
                continue
            btype = str(blk.get('type') or 'paragraph').lower()
            if btype == 'table':
                rows = [
                    [str(c if c is not None else '').strip() for c in r]
                    for r in (blk.get('rows') or [])
                    if isinstance(r, (list, tuple))
                ]
                if not rows:
                    continue
                mc = max((len(r) for r in rows), default=0)
                rows = [r + [''] * (mc - len(r)) for r in rows]
                merges = []
                for m in (blk.get('merges') or []):
                    if isinstance(m, (list, tuple)) and len(m) == 4:
                        try:
                            r0, c0, r1, c1 = [int(v) for v in m]
                            if 0 <= r0 <= r1 < len(rows) and 0 <= c0 <= c1 < mc and (r1 > r0 or c1 > c0):
                                merges.append((r0, c0, r1, c1))
                        except Exception:
                            continue
                cleaned.append({'type': 'table', 'rows': rows, 'merges': merges, 'col_widths': []})
            elif btype == 'heading':
                txt = str(blk.get('text') or '').strip()
                if txt:
                    cleaned.append({
                        'type': 'heading',
                        'level': max(1, min(3, int(blk.get('level') or 1))),
                        'text': txt,
                        'centered': bool(blk.get('centered', False)),
                    })
            else:
                txt = str(blk.get('text') or '').strip()
                if txt:
                    cleaned.append({
                        'type': 'paragraph',
                        'text': txt,
                        'centered': bool(blk.get('centered', False)),
                    })
        if cleaned:
            return {'blocks': cleaned}
    return {'blocks': _parse_markdown_blocks(raw)}
