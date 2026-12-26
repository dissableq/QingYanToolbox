# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 辅助工具页面(正则/JSON/差异/剪贴板)。"""
from __future__ import annotations

import difflib

from PySide6.QtGui import QGuiApplication
from PySide6.QtWidgets import (QComboBox, QFormLayout, QHBoxLayout, QLabel,
                               QLineEdit, QListWidget, QPlainTextEdit,
                               QPushButton, QTabWidget, QVBoxLayout, QWidget)

from app.design import PageHeader


class ToolsPage(QWidget):
    """正则测试/生成器、JSON 工具、文本差异与剪贴板记录。"""
    title = '辅助工具'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '辅助工具', 'tools',
            '离线正则表达式测试与生成、JSON 格式化校验、文本差异对比及剪贴板记录。',
            self.main.theme,
        )
        v.addWidget(self._page_header)
        tabs = QTabWidget()

        # 正则测试
        rx = QWidget()
        rv = QVBoxLayout(rx)
        self.rx_pattern = QLineEdit()
        self.rx_pattern.setPlaceholderText('输入正则, 如 \\d{4}-\\d{2}-\\d{2}')
        rv.addWidget(self.rx_pattern)
        self.rx_text = QPlainTextEdit()
        self.rx_text.setPlaceholderText('粘贴待测文本…')
        rv.addWidget(self.rx_text)
        self.rx_result = QLabel('')
        self.rx_result.setStyleSheet(
            f'color:{self.main.theme.ACCENT};font-weight:700;')
        self.rx_result.setWordWrap(True)
        rv.addWidget(self.rx_result)
        self.rx_common = QComboBox()
        self.rx_common.addItems(
            ('— 常用模板 —', '邮箱: [\\w.+-]+@[\\w-]+\\.[\\w.]+',
             '手机号: 1[3-9]\\d{9}', '日期: \\d{4}-\\d{2}-\\d{2}',
             'URL: https?://[^\\s]+', '整数: -?\\d+',
             '中文: [\u4e00-\u9fff]+', '身份证: \\d{17}[\\dXx]'))
        self.rx_common.currentIndexChanged.connect(self._rx_tpl)
        self.rx_pattern.textChanged.connect(self._rx_run)
        self.rx_text.textChanged.connect(self._rx_run)
        rv.addWidget(self.rx_common)
        tabs.addTab(rx, '正则测试')

        # 正则生成器
        rg = QWidget()
        gv = QVBoxLayout(rg)
        form = QFormLayout()
        self.rg_kind = QComboBox()
        self.rg_kind.addItems(('单个任意文本', '单个数字', '单个汉字',
                               '单个英文字母', '单个空白', '单个标点符号',
                               '中国大陆手机号', '邮箱',
                               '中国大陆18位身份证号', '网址', '日期', '整数',
                               '自定义文本'))
        self.rg_text = QLineEdit()
        self.rg_text.setPlaceholderText('自定义文本内容(选自定义文本时)')
        self.rg_count = QComboBox()
        self.rg_count.addItems(('任意次 (*)', '1 次以上 (+)', '恰好 1 次',
                                '恰好 2 次', '恰好 3 次', '恰好 4 次',
                                '恰好 6 次', '恰好 11 次', '恰好 17 次',
                                '恰好 18 次'))
        self.rg_pos = QComboBox()
        self.rg_pos.addItems(('', '某个文本的左边位置', '某个文本的右边位置'))
        self.rg_ref = QLineEdit()
        self.rg_ref.setPlaceholderText('参照文本(位置限定用)')
        form.addRow('内容类型', self.rg_kind)
        form.addRow('自定义文本', self.rg_text)
        form.addRow('重复次数', self.rg_count)
        form.addRow('位置限定', self.rg_pos)
        form.addRow('参照文本', self.rg_ref)
        gv.addLayout(form)
        rgr = QPushButton('生成正则')
        rgr.clicked.connect(self._rg_run)
        gv.addWidget(rgr)
        self.rg_out = QPlainTextEdit()
        self.rg_out.setReadOnly(True)
        self.rg_out.setMaximumHeight(90)
        gv.addWidget(self.rg_out)
        send = QPushButton('发送到正则测试')
        send.clicked.connect(self._rg_send)
        gv.addWidget(send)
        gv.addStretch(1)
        tabs.addTab(rg, '正则生成器')

        # JSON 工具
        js = QWidget()
        jv = QVBoxLayout(js)
        self.json_edit = QPlainTextEdit()
        self.json_edit.setPlaceholderText('粘贴 JSON…')
        jv.addWidget(self.json_edit)
        jrow = QHBoxLayout()
        for text, cb in (('格式化', self._json_fmt), ('压缩', self._json_min),
                         ('校验', self._json_check)):
            b = QPushButton(text)
            b.clicked.connect(cb)
            jrow.addWidget(b)
        jrow.addStretch(1)
        self.json_status = QLabel('')
        self.json_status.setStyleSheet('font-weight:700;')
        jrow.addWidget(self.json_status)
        jv.addLayout(jrow)
        tabs.addTab(js, 'JSON 工具')

        # 文本差异
        df = QWidget()
        dv = QVBoxLayout(df)
        self.diff_a = QPlainTextEdit()
        self.diff_a.setPlaceholderText('文本 A')
        self.diff_b = QPlainTextEdit()
        self.diff_b.setPlaceholderText('文本 B')
        dv.addWidget(self.diff_a)
        dv.addWidget(self.diff_b)
        dbtn = QPushButton('对比')
        dbtn.clicked.connect(self._diff)
        dv.addWidget(dbtn)
        self.diff_out = QPlainTextEdit()
        self.diff_out.setReadOnly(True)
        dv.addWidget(self.diff_out, 1)
        tabs.addTab(df, '文本差异')

        # 剪贴板
        cb = QWidget()
        cv = QVBoxLayout(cb)
        cbbtn = QPushButton('读取当前剪贴板')
        cbbtn.clicked.connect(self._clip)
        cv.addWidget(cbbtn)
        self.clip_list = QListWidget()
        cv.addWidget(self.clip_list, 1)
        tabs.addTab(cb, '剪贴板')

        v.addWidget(tabs, 1)

    def _rx_tpl(self, i):
        t = self.rx_common.currentText()
        if ': ' in t:
            self.rx_pattern.setText(t.split(': ', 1)[1])

    def _rx_run(self):
        import re
        pat = self.rx_pattern.text()
        if not pat:
            self.rx_result.setText('')
            return
        try:
            ms = re.findall(pat, self.rx_text.toPlainText())
            self.rx_result.setText(
                f'匹配 {len(ms)} 处：' + str(ms[:10])[:200])
        except re.error as e:
            self.rx_result.setText('正则错误：' + str(e))

    def _rg_run(self):
        from engine.advanced_ops import regexp_builder
        cnt_map = {'任意次 (*)': 0, '1 次以上 (+)': -1, '恰好 1 次': 1,
                   '恰好 2 次': 2, '恰好 3 次': 3, '恰好 4 次': 4,
                   '恰好 6 次': 6, '恰好 11 次': 11, '恰好 17 次': 17,
                   '恰好 18 次': 18}
        pat = regexp_builder(self.rg_kind.currentText(),
                             self.rg_text.text(),
                             cnt_map.get(self.rg_count.currentText(), 0),
                             self.rg_pos.currentText(), self.rg_ref.text())
        self.rg_out.setPlainText(pat)

    def _rg_send(self):
        pat = self.rg_out.toPlainText().strip()
        if pat:
            self.rx_pattern.setText(pat)
            tabs = self.findChild(QTabWidget)
            if tabs:
                tabs.setCurrentIndex(0)

    def _json_fmt(self):
        import json
        try:
            obj = json.loads(self.json_edit.toPlainText())
            self.json_edit.setPlainText(
                json.dumps(obj, ensure_ascii=False, indent=2))
            self.json_status.setText('已完成格式化')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _json_min(self):
        import json
        try:
            obj = json.loads(self.json_edit.toPlainText())
            self.json_edit.setPlainText(json.dumps(obj, ensure_ascii=False, separators=(',', ':')))
            self.json_status.setText('已完成压缩')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _json_check(self):
        import json
        try:
            json.loads(self.json_edit.toPlainText())
            self.json_status.setText('JSON 格式有效')
        except Exception as e:
            self.json_status.setText('格式错误：' + str(e))

    def _diff(self):
        a = self.diff_a.toPlainText().splitlines()
        b = self.diff_b.toPlainText().splitlines()
        d = difflib.unified_diff(a, b, lineterm='')
        self.diff_out.setPlainText('\n'.join(d) or '两段文本相同')

    def _clip(self):
        text = QGuiApplication.clipboard().text()
        if text:
            self.clip_list.insertItem(0, text[:500])
