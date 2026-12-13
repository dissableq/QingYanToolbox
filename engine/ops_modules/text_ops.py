# -*- coding: utf-8 -*-
"""文本深度批量处理模块。"""
from __future__ import annotations

import os
import re

from engine.core import FileResult
from engine.ops import detect_encoding
from engine.ops_modules.common import _bak, _replace, _uniq_out
from engine.safety import atomic_save


def _sniff(path: str) -> str:
    try:
        return detect_encoding(path)
    except Exception:
        return 'utf-8'


def _text_out(path: str, options: dict, enc: str, text: str):
    """文本类输出: 保 CRLF、防覆盖、可撤销。返回 (out, undo)。

    - 读取用 splitlines 丢掉了行尾信息: 原文件是 CRLF 必须原样还原,
      否则 .bat/.ini/.sln 被"顺手"改成 LF 还报 ok。
    - out_dir 指向源文件所在目录时等同就地修改, 必须走备份+撤销,
      否则源文件被无提示覆盖且无法回退。
    - 其他输出目录里已有同名文件时改名 (1), 不静默覆盖。
    """
    out_dir = options.get('out_dir')
    if not out_dir:
        bak = _bak(path)
        return path, [{'src': bak, 'dst': path, 'kind': 'restore'}]
    os.makedirs(out_dir, exist_ok=True)
    out = os.path.join(out_dir, os.path.basename(path))
    if os.path.abspath(out) == os.path.abspath(path):
        bak = _bak(path)
        return path, [{'src': bak, 'dst': path, 'kind': 'restore'}]
    if os.path.exists(out):
        b, e = os.path.splitext(out)
        k = 1
        while os.path.exists(f'{b}({k}){e}'):
            k += 1
        out = f'{b}({k}){e}'
    return out, []


def _orig_eol(path: str) -> str:
    try:
        with open(path, 'rb') as fh:
            return '\r\n' if b'\r\n' in fh.read(65536) else '\n'
    except OSError:
        return '\n'


def text_delete_replace_lines(path: str, options: dict) -> FileResult:
    enc = _sniff(path)
    eol = _orig_eol(path)
    with open(path, 'r', encoding=enc, errors='replace',
              newline='') as fh:
        raw = fh.read()
    norm = raw.replace('\r\n', '\n').replace('\r', '\n')
    lines = norm.split('\n')
    tail = lines[-1] == '' if lines else False
    if tail:
        lines = lines[:-1]
    mode = options.get('line_mode', '删除')
    spec = str(options.get('lines_spec', '') or '').strip()
    match = str(options.get('line_match', '') or '').strip()
    new_text = options.get('line_new', '')

    def hit(i, ln):
        if spec:
            for part in spec.split(','):
                part = part.strip()
                if '-' in part:
                    a, _, b = part.partition('-')
                    if a.strip().isdigit() and b.strip().isdigit():
                        if int(a) <= i + 1 <= int(b):
                            return True
                elif part.isdigit() and int(part) == i + 1:
                    return True
            return False
        if match:
            return match in ln
        return False

    out_lines = []
    n = 0
    for i, ln in enumerate(lines):
        if hit(i, ln):
            n += 1
            if mode == '替换':
                out_lines.append(new_text)
            continue
        out_lines.append(ln)
    if n == 0:
        return FileResult(path, 'skipped', '没有命中的行')
    out, undo = _text_out(path, options, enc, '')
    text = eol.join(out_lines) + (eol if tail else '')
    tmp = out + '.qytmp'
    with open(tmp, 'w', encoding=enc, newline='') as fh:
        fh.write(text)
    _replace(tmp, out)
    return FileResult(path, 'ok', f'{mode} {n} 行', out, undo=undo)


def text_insert_lines(path: str, options: dict) -> FileResult:
    enc = _sniff(path)
    eol = _orig_eol(path)
    with open(path, 'r', encoding=enc, errors='replace',
              newline='') as fh:
        raw = fh.read()
    norm = raw.replace('\r\n', '\n').replace('\r', '\n')
    lines = norm.split('\n')
    tail = lines[-1] == '' if lines else False
    if tail:
        lines = lines[:-1]
    pos = max(1, int(options.get('insert_pos', 1) or 1))
    content = str(options.get('insert_text', '') or '')
    ins = content.split('\\n') if '\\n' in content else content.split('\n')
    out_lines = lines[:pos - 1] + ins + lines[pos - 1:]
    out, undo = _text_out(path, options, enc, '')
    text = eol.join(out_lines) + (eol if tail else '')
    tmp = out + '.qytmp'
    with open(tmp, 'w', encoding=enc, newline='') as fh:
        fh.write(text)
    _replace(tmp, out)
    return FileResult(path, 'ok', f'第 {pos} 行前插入 {len(ins)} 行', out,
                      undo=undo)


def text_md_to_docx(path: str, options: dict) -> FileResult:
    import docx
    from docx.shared import Pt

    enc = _sniff(path)
    with open(path, 'r', encoding=enc, errors='replace') as fh:
        md = fh.read()
    d = docx.Document()
    in_code = False
    for ln in md.splitlines():
        s = ln.strip()
        if s.startswith('```'):
            in_code = not in_code
            continue
        if in_code:
            p = d.add_paragraph()
            r = p.add_run(ln)
            r.font.name = 'Consolas'
            r.font.size = Pt(9)
            continue
        if s.startswith('### '):
            d.add_heading(s[4:], level=3)
        elif s.startswith('## '):
            d.add_heading(s[3:], level=2)
        elif s.startswith('# '):
            d.add_heading(s[2:], level=1)
        elif s.startswith('- ') or s.startswith('* '):
            d.add_paragraph(s[2:], style='List Bullet')
        elif s:
            segs = re.split(r'(\*\*.+?\*\*|\*.+?\*)', s)
            p = d.add_paragraph()
            for sgm in segs:
                if not sgm:
                    continue
                if sgm.startswith('**') and sgm.endswith('**') and len(sgm) > 4:
                    r = p.add_run(sgm[2:-2])
                    r.bold = True
                elif sgm.startswith('*') and sgm.endswith('*') and len(sgm) > 2:
                    r = p.add_run(sgm[1:-1])
                    r.italic = True
                else:
                    p.add_run(sgm)
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_out(os.path.abspath(os.path.join(out_dir, base + '.docx')))
    atomic_save(d.save, out)
    return FileResult(path, 'ok', 'md → docx', out)


def text_html_to_docx(path: str, options: dict) -> FileResult:
    import docx
    from html.parser import HTMLParser

    enc = _sniff(path)
    with open(path, 'r', encoding=enc, errors='replace') as fh:
        raw = fh.read()

    class P(HTMLParser):
        def __init__(self):
            super().__init__()
            self.lines = []
            self.in_body = False

        def handle_starttag(self, tag, attrs):
            if tag == 'body':
                self.in_body = True

        def handle_data(self, data):
            if self.in_body:
                s = data.strip()
                if s:
                    self.lines.append(s)

    p = P()
    p.feed(raw)
    d = docx.Document()
    for ln in p.lines:
        d.add_paragraph(ln)
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    out = _uniq_out(os.path.abspath(os.path.join(out_dir, base + '.docx')))
    atomic_save(d.save, out)
    return FileResult(path, 'ok', 'html → docx', out)


def text_json_convert(path: str, options: dict) -> FileResult:
    import json as _json

    enc = _sniff(path)
    with open(path, 'r', encoding=enc, errors='replace') as fh:
        try:
            obj = _json.load(fh)
        except Exception as e:
            return FileResult(path, 'fail', 'JSON 无效: ' + str(e))
    target = options.get('json_target', 'txt')
    out_dir = options.get('out_dir') or os.path.dirname(path)
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    if target == 'csv':
        import csv as _csv
        out = _uniq_out(os.path.abspath(os.path.join(out_dir, base + '.csv')))
        with open(out, 'w', encoding='utf-8-sig', newline='') as fh:
            w = _csv.writer(fh)
            if isinstance(obj, list) and obj and isinstance(obj[0], dict):
                headers = list(obj[0].keys())
                w.writerow(headers)
                for row in obj:
                    w.writerow([row.get(h, '') for h in headers])
            elif isinstance(obj, dict):
                w.writerow(('key', 'value'))
                for k, v in obj.items():
                    w.writerow((k, _json.dumps(v, ensure_ascii=False)))
            else:
                w.writerow(('value',))
                for v in (obj if isinstance(obj, list) else [obj]):
                    w.writerow((_json.dumps(v, ensure_ascii=False),))
    else:
        out = _uniq_out(os.path.abspath(os.path.join(out_dir, base + '.txt')))
        with open(out, 'w', encoding='utf-8') as fh:
            if isinstance(obj, dict):
                for k, v in obj.items():
                    fh.write(f'{k}\t{_json.dumps(v, ensure_ascii=False)}\n')
            else:
                fh.write(_json.dumps(obj, ensure_ascii=False, indent=2))
    return FileResult(path, 'ok', 'json → ' + target, out)


def text_replace_by_excel(path: str, options: dict) -> FileResult:
    import openpyxl

    rule_file = str(options.get('rules_file', '') or '')
    if not rule_file or not os.path.exists(rule_file):
        return FileResult(path, 'skipped', '未选择规则 Excel')
    wb = openpyxl.load_workbook(rule_file, read_only=True)
    ws = wb.active
    mapping = {}
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if len(row) < 2:
            continue
        k, v = row[0], row[1]
        # 空行/误填的数字 0 会被 str() 变成 '' / '0', 变成一条命中全文的规则
        # (原文 "A0B0C" 里的 0 全被替换)。只有非空、非零的键才算规则。
        if k is None or v is None:
            continue
        ks = str(k).strip()
        if not ks or ks in ('0', '0.0'):
            continue
        if isinstance(k, float) and k == int(k):
            ks = str(int(k))       # 10.0 -> "10", 否则规则永远匹配不上
        mapping[ks] = str(v)
    wb.close()
    if not mapping:
        return FileResult(path, 'skipped', '无规则')
    enc = _sniff(path)
    with open(path, 'r', encoding=enc, errors='replace',
              newline='') as fh:
        content = fh.read()
    # 逐条 replace 会让前面的结果被后面的规则再替换(分公司→集团, 集团→
    # 有限公司, 最终"分公司"变"有限公司")。单遍正则同时替换才符合直觉。
    keys = sorted(mapping.keys(), key=len, reverse=True)
    pattern = re.compile('|'.join(re.escape(k) for k in keys))
    n = len(pattern.findall(content))
    content = pattern.sub(lambda m: mapping[m.group(0)], content)
    out, undo = _text_out(path, options, enc, content)
    tmp = out + '.qytmp'
    with open(tmp, 'w', encoding=enc, newline='') as fh:
        fh.write(content)
    _replace(tmp, out)
    return FileResult(path, 'ok', f'按 {len(mapping)} 条规则替换 {n} 处', out,
                      undo=undo)
