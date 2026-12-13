# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 文本批量工具功能页。"""
from __future__ import annotations

import os

from PySide6.QtWidgets import (QCheckBox, QFileDialog, QLineEdit,
                               QPlainTextEdit, QPushButton, QSpinBox)

from app.pages.base import FunctionPage, make_combo as _combo
from engine import advanced_ops, extra_ops, ops


class TextPage(FunctionPage):
    title = '文本工具'
    kind = 'text'
    OP_HINTS = {
        '查找替换': '把文本里的指定内容替换成新内容，支持正则表达式',
        'Excel 规则批量替换': '按 Excel 里两列「查找|替换」的规则一次替换多条',
        '删除空行': '删除文本中的空白行',
        '删除重复行': '内容重复的行只保留第一次出现',
        '清理行尾空格': '去掉每行末尾多余的空格',
        '删除或替换指定行': '按行号（1,3,5-7）或内容匹配删除/替换指定行',
        '指定位置插入行': '在第 N 行前插入一行或多行内容',
        '换行符转换': '在 Windows(CRLF) 和 Linux/Mac(LF) 换行符之间转换',
        'BOM 添加/移除': '添加或移除 UTF-8 BOM 头（部分老软件需要）',
        '编码转换': '在 UTF-8 / GBK / GB18030 / UTF-16 之间转换编码',
        '按行数拆分': '把大文本按每 N 行拆成多个文件',
        'TXT→HTML': '把纯文本转成网页（每段一个 <p>）',
        'Markdown→HTML': '把 Markdown 转成带标题/列表/加粗的网页',
        'Markdown→Word': '把 Markdown 转成 Word 文档（标题/列表/加粗）',
        'HTML→TXT': '抽取网页里的纯文字',
        'HTML→Word': '把网页文字转成 Word 文档',
        'JSON 格式化': '把压缩的 JSON 排版成易读的缩进格式',
        'JSON→CSV': '把 JSON 数组转成 Excel 可打开的 CSV 表格',
        'JSON→TXT': '把 JSON 转成「键 Tab 值」的文本',
        '全角转半角': '把全角字母数字标点转成半角（排版清理常用）',
        '半角转全角': '把半角字母数字标点转成全角',
        '中文标点统一': '把中文语境里的英文标点替换成中文标点',
        '敏感信息一键脱敏': '自动打码文本里的手机号、身份证、邮箱和银行卡号',
        '批量提取联系信息→Excel': '从文本批量提取手机号、邮箱、网址、身份证号汇总成 Excel',
        '文本行排序/筛选/加前后缀': '对文本所有行做升/降序排序、按关键词保留或删除行、批量加前后缀',
    }
    desc = ('文本批量处理：替换(正则/Excel规则)、脱敏/提取/排序、行操作、编码、格式转换、拆分合并')
    OPS = ('查找替换', 'Excel 规则批量替换', '删除空行', '删除重复行',
           '清理行尾空格', '删除或替换指定行', '指定位置插入行', '换行符转换',
           'BOM 添加/移除', '编码转换', '按行数拆分', 'TXT→HTML',
           'Markdown→HTML', 'Markdown→Word', 'HTML→TXT', 'HTML→Word',
           'JSON 格式化', 'JSON→CSV', 'JSON→TXT', '全角转半角', '半角转全角',
           '中文标点统一', '敏感信息一键脱敏', '批量提取联系信息→Excel',
           '文本行排序/筛选/加前后缀')
    REQUIRED_FIELDS = {'查找替换': (('find', '查找内容'),),
                       'Excel 规则批量替换': (('rules_edit', '规则 Excel'),)}
    OP_FIELDS = {
        '查找替换': ('find', 'replace', 'regex_cb'),
        'Excel 规则批量替换': ('rules_edit',),
        '删除或替换指定行': ('lines_spec', 'line_match', 'line_new',
                            'line_mode'),
        '指定位置插入行': ('insert_pos', 'insert_text'),
        '换行符转换': ('eol',),
        'BOM 添加/移除': ('bom',),
        '编码转换': ('enc_to',),
        '按行数拆分': ('lines_per',),
        '文本行排序/筛选/加前后缀': ('tx_line_mode', 'line_kw', 'line_prefix', 'line_suffix'),
    }

    def build_options(self, form):
        self._field(form, 'op', '操作', _combo(self.OPS))
        self._field(form, 'find', '查找', QLineEdit())
        self._field(form, 'replace', '替换为', QLineEdit())
        self._field(form, 'regex_cb', '', QCheckBox('使用正则表达式'))
        re_ = QLineEdit()
        re_.setPlaceholderText('规则 Excel(xlsx): 两列 查找|替换')
        self._field(form, 'rules_edit', 'Excel 规则', re_)
        rb = QPushButton('选规则表')
        rb.clicked.connect(self.pick_rules)
        form.addRow('', rb)
        ls = QLineEdit()
        ls.setPlaceholderText('行号, 如 1,3,5-7 或留空按内容匹配')
        self._field(form, 'lines_spec', '行号', ls)
        self._field(form, 'line_match', '行匹配内容', QLineEdit())
        self._field(form, 'line_new', '行替换为', QLineEdit())
        self._field(form, 'line_mode', '行操作', _combo(('删除', '替换')))
        ip = QSpinBox()
        ip.setRange(1, 1000000)
        ip.setValue(1)
        self._field(form, 'insert_pos', '插入位置(第N行前)', ip)
        it = QPlainTextEdit()
        it.setMaximumHeight(70)
        it.setPlaceholderText('要插入的内容(可多行)')
        self._field(form, 'insert_text', '插入内容', it)
        self._field(form, 'eol', '目标换行符', _combo(('LF (\\n)', 'CRLF (\\r\\n)')))
        self._field(form, 'bom', 'BOM', _combo(('添加 BOM', '移除 BOM')))
        self._field(form, 'enc_to', '目标编码',
                    _combo(('UTF-8', 'GBK', 'GB18030', 'UTF-16')))
        lp = QSpinBox()
        lp.setRange(1, 1000000)
        lp.setValue(1000)
        self._field(form, 'lines_per', '每份行数(拆分)', lp)
        self._field(form, 'tx_line_mode', '处理方式',
                    _combo(('行升序排序', '行降序排序', '仅保留含关键词行',
                            '删除含关键词行', '每行加前后缀')))
        self._field(form, 'line_kw', '关键词(筛选时)', QLineEdit())
        self._field(form, 'line_prefix', '行前缀(加前后缀时)', QLineEdit())
        self._field(form, 'line_suffix', '行后缀(加前后缀时)', QLineEdit())
        self._dir_field(form, 'out_dir', '输出目录',
                        placeholder='留空=就地修改(自动保存到“备份”文件夹)',
                        btn_text='输出到…', slot=self.pick_out)
        self.ext_edit.setText(
            '.txt,.md,.csv,.log,.json,.xml,.html,.htm,.srt,.ini,.yaml,.yml')

    def pick_rules(self):
        f, _ = QFileDialog.getOpenFileName(self, '选择规则 Excel', '',
                                           'Excel (*.xlsx)')
        if f:
            self._widgets['rules_edit'].setText(f)

    def pick_out(self):
        d = QFileDialog.getExistingDirectory(self, '选择输出目录')
        if d:
            self._widgets['out_dir'].setText(d)

    def collect_options(self):
        op = self._widgets['op'].currentText()
        key_map = {'查找替换': 'replace', 'Excel 规则批量替换': 'rules_replace',
                   '删除空行': 'del_blank', '删除重复行': 'del_dup',
                   '清理行尾空格': 'trim', '删除或替换指定行': 'line_del',
                   '指定位置插入行': 'line_ins', '换行符转换': 'crlf',
                   'BOM 添加/移除': 'bom', '编码转换': 'encoding',
                   '按行数拆分': 'split_lines', 'TXT→HTML': 'txt2html',
                   'Markdown→HTML': 'md2html', 'Markdown→Word': 'md2docx',
                   'HTML→TXT': 'html2txt', 'HTML→Word': 'html2docx',
                   'JSON 格式化': 'json_fmt', 'JSON→CSV': 'json_csv',
                   'JSON→TXT': 'json_txt', '全角转半角': 'fw_half',
                   '半角转全角': 'fw_full', '中文标点统一': 'fw_punct',
                   '敏感信息一键脱敏': 'desensitize',
                   '批量提取联系信息→Excel': 'extract_entities',
                   '文本行排序/筛选/加前后缀': 'line_transform'}
        o = {'op': key_map.get(op, ''), 'op_name': op}
        if op == '查找替换':
            o['find'] = self._widgets['find'].text()
            o['replace'] = self._widgets['replace'].text()
            o['regex'] = self._widgets['regex_cb'].isChecked()
        elif op == 'Excel 规则批量替换':
            o['rules_file'] = self._widgets['rules_edit'].text()
        elif op == '删除或替换指定行':
            o['lines_spec'] = self._widgets['lines_spec'].text()
            o['line_match'] = self._widgets['line_match'].text()
            o['line_new'] = self._widgets['line_new'].text()
            o['line_mode'] = self._widgets['line_mode'].currentText()
        elif op == '指定位置插入行':
            o['insert_pos'] = self._widgets['insert_pos'].value()
            o['insert_text'] = self._widgets['insert_text'].toPlainText()
        elif op == '换行符转换':
            o['eol'] = 'lf' if self._widgets['eol'].currentText().startswith('LF') \
                else 'crlf'
        elif op == 'BOM 添加/移除':
            o['bom_to'] = 'add' if '添加' in self._widgets['bom'].currentText() \
                else 'remove'
        elif op == '编码转换':
            o['enc_to'] = self._widgets['enc_to'].currentText()
        elif op == '按行数拆分':
            o['lines_per'] = self._widgets['lines_per'].value()
        elif op in ('JSON→CSV', 'JSON→TXT'):
            # 引擎靠 json_target 决定输出格式, 默认是 txt。不传就等于
            # 用户点"JSON→CSV"却拿到 .txt。
            o['json_target'] = 'csv' if op == 'JSON→CSV' else 'txt'
        elif op == '文本行排序/筛选/加前后缀':
            o['line_mode'] = self._widgets['tx_line_mode'].currentText()
            o['line_kw'] = self._widgets['line_kw'].text()
            o['line_prefix'] = self._widgets['line_prefix'].text()
            o['line_suffix'] = self._widgets['line_suffix'].text()
        if 'out_dir' in self._widgets:
            o['out_dir'] = self._widgets['out_dir'].text().strip()
        return o

    def supports_preview(self):
        return self.collect_options().get('op') in ('replace', 'rules_replace',
                                                    'line_del')

    def build_preview(self, files, options):
        op = options.get('op')
        if op not in ('replace', 'rules_replace', 'line_del'):
            return None
        rows = [('文件', '命中数', '首个命中上下文')]
        from engine.ops import detect_encoding, load_excel_map
        mapping = None
        if op == 'rules_replace':
            rf = options.get('rules_file', '')
            if not rf or not os.path.exists(rf):
                return ('文件', '错误', ''), [('—', '规则表不存在', '')]
            mapping = load_excel_map(rf)
        for f in files[:100]:
            try:
                enc = detect_encoding(f)
                with open(f, 'r', encoding=enc, errors='replace') as fh:
                    content = fh.read()
            except Exception:
                rows.append((os.path.basename(f), '读取失败', ''))
                continue
            n, ctx = 0, ''
            if op == 'replace':
                find = options.get('find', '')
                if options.get('regex'):
                    # 勾了正则就得按正则数, 否则 \d+ 这种模式预览恒 0 命中,
                    # 用户以为没匹配就放弃了, 实际执行却能替换。
                    import re as _re
                    try:
                        pat = _re.compile(find) if find else None
                    except _re.error:
                        pat = None
                    if pat is not None:
                        hits = list(pat.finditer(content))
                        n = len(hits)
                        if hits:
                            m = hits[0]
                            start = max(0, m.start() - 15)
                            frag = content[start:m.end() + 15].replace('\n', ' ')
                            ctx = (content[start:m.start()] + '【' +
                                   m.group(0) + '】' + content[m.end():m.end() + 15]
                                   ).replace('\n', ' ')
                    else:
                        n = 0
                        ctx = '正则表达式无效'
                else:
                    n = content.count(find) if find else 0
                    if n:
                        idx = content.find(find)
                        start = max(0, idx - 15)
                        frag = content[start:idx + len(find) + 15].replace('\n', ' ')
                        ctx = frag.replace(find, '【' + find + '】')
            elif op == 'rules_replace':
                n = sum(content.count(k) for k in mapping)
                first_k = next((k for k in mapping if k in content), None)
                if first_k is not None:
                    idx = content.find(first_k)
                    start = max(0, idx - 15)
                    frag = content[start:idx + len(first_k) + 15].replace('\n', ' ')
                    ctx = frag.replace(first_k, '【' + first_k + '】')
            else:
                spec = options.get('lines_spec', '')
                match = options.get('line_match', '')
                lines = content.splitlines()
                for i, ln in enumerate(lines, 1):
                    hit = False
                    if spec:
                        for part in spec.split(','):
                            part = part.strip()
                            if '-' in part:
                                a, _, b = part.partition('-')
                                if a.strip().isdigit() and b.strip().isdigit() \
                                        and int(a) <= i <= int(b):
                                    hit = True
                            elif part.isdigit() and int(part) == i:
                                hit = True
                    elif match and match in ln:
                        hit = True
                    if hit:
                        n += 1
                        if n == 1:
                            ctx = f'第 {i} 行: ' + ln[:60]
            rows.append((os.path.basename(f), str(n), ctx))
        return rows

    def processor(self):
        key = self.collect_options().get('op')
        return {
            'replace': ops.process_text, 'del_blank': ops.process_text,
            'del_dup': ops.process_text, 'trim': ops.process_text,
            'crlf': ops.process_text, 'bom': ops.process_text,
            'encoding': ops.process_text, 'split_lines': ops.process_text,
            'txt2html': ops.process_text, 'md2html': ops.process_text,
            'html2txt': ops.process_text, 'json_fmt': ops.process_text,
            'rules_replace': advanced_ops.text_replace_by_excel,
            'line_del': advanced_ops.text_delete_replace_lines,
            'line_ins': advanced_ops.text_insert_lines,
            'md2docx': advanced_ops.text_md_to_docx,
            'html2docx': advanced_ops.text_html_to_docx,
            'json_csv': advanced_ops.text_json_convert,
            'json_txt': advanced_ops.text_json_convert,
            'fw_half': ops.text_fullwidth_convert,
            'fw_full': ops.text_fullwidth_convert,
            'fw_punct': ops.text_fullwidth_convert,
            'desensitize': extra_ops.text_desensitize,
            'extract_entities': extra_ops.text_extract_entities,
            'line_transform': extra_ops.text_line_transform,
        }.get(key)
