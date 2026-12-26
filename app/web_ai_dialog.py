# -*- coding: utf-8 -*-
"""网页版 AI 反代桥接对话框（免 API Key 联动本地自动化执行）。"""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QVBoxLayout,
)

from engine.web_ai_bridge import open_web_ai_window


class WebAiBridgeDialog(QDialog):
    """在网页版 AI 反代模式下，将本地提取好的提示词交给用户网页端并收回模型结果。"""

    def __init__(self, channel: dict, prompt_text: str, parent=None):
        super().__init__(parent)
        self.channel = dict(channel or {})
        self.prompt_text = prompt_text or ''
        self.reply_text = ''

        ch_name = self.channel.get('name') or '网页版 AI'
        self.setWindowTitle(f'网页 AI 反代桥接 · {ch_name}')
        self.resize(760, 560)
        self.setMinimumSize(600, 460)

        root = QVBoxLayout(self)
        root.setContentsMargins(18, 16, 18, 16)
        root.setSpacing(10)

        guide = QLabel(
            f'当前通道：{ch_name}（免 API Key）\n'
            '1. 点击「复制提示词并打开网页」（避免自动覆盖您当前剪贴板），在网页版按 Ctrl+V 发送；\n'
            '2. 待网页版生成完毕后复制回复；\n'
            '3. 点击下方「从剪贴板粘贴」并「确认并继续执行」（或按 Ctrl+Enter），青雁将自动生成最终文件。'
        )
        guide.setWordWrap(True)
        root.addWidget(guide)

        # ---- 提示词预览与快捷操作
        p_hdr = QHBoxLayout()
        p_lbl = QLabel('已生成的任务提示词：')
        p_lbl.setProperty('role', 'section')
        self.open_web_btn = QPushButton(f'复制并打开 {ch_name}')
        self.open_web_btn.setCursor(Qt.PointingHandCursor)
        self.open_web_btn.clicked.connect(self._copy_and_open_web)
        self.copy_prompt_btn = QPushButton('复制提示词')
        self.copy_prompt_btn.setCursor(Qt.PointingHandCursor)
        self.copy_prompt_btn.clicked.connect(self._copy_prompt)
        p_hdr.addWidget(p_lbl)
        p_hdr.addStretch(1)
        p_hdr.addWidget(self.open_web_btn)
        p_hdr.addWidget(self.copy_prompt_btn)
        root.addLayout(p_hdr)

        self.prompt_view = QPlainTextEdit()
        self.prompt_view.setReadOnly(True)
        self.prompt_view.setPlainText(self.prompt_text)
        self.prompt_view.setMaximumHeight(165)
        root.addWidget(self.prompt_view)

        # ---- 粘贴回复区域
        r_hdr = QHBoxLayout()
        r_lbl = QLabel('粘贴网页 AI 的回复内容：')
        r_lbl.setProperty('role', 'section')
        self.paste_btn = QPushButton('从剪贴板粘贴')
        self.paste_btn.setCursor(Qt.PointingHandCursor)
        self.paste_btn.clicked.connect(self._paste_reply)
        self.clear_btn = QPushButton('清空')
        self.clear_btn.setCursor(Qt.PointingHandCursor)
        self.clear_btn.clicked.connect(lambda: self.reply_edit.clear())
        r_hdr.addWidget(r_lbl)
        r_hdr.addStretch(1)
        r_hdr.addWidget(self.paste_btn)
        r_hdr.addWidget(self.clear_btn)
        root.addLayout(r_hdr)

        self.reply_edit = QPlainTextEdit()
        self.reply_edit.setPlaceholderText(
            '把 DeepSeek / 豆包 / Kimi / 通义千问 / 腾讯元宝 / 智谱清言 / 文心一言 的回复完整粘贴到这里，'
            '青雁会自动提取其中的 JSON 方案或脚本并执行本地文件处理。'
        )
        root.addWidget(self.reply_edit, 1)

        self.status_lbl = QLabel('就绪：请点击「复制提示词」或「复制并打开网页」开始（不会擅自覆盖剪贴板）。')
        self.status_lbl.setProperty('role', 'muted')
        root.addWidget(self.status_lbl)

        # ---- 底部按钮
        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.cancel_btn = QPushButton('取消本次任务')
        self.cancel_btn.clicked.connect(self.reject)
        self.ok_btn = QPushButton('确认并继续执行')
        self.ok_btn.setProperty('accent', True)
        self.ok_btn.setCursor(Qt.PointingHandCursor)
        self.ok_btn.clicked.connect(self._confirm)
        btn_row.addWidget(self.cancel_btn)
        btn_row.addWidget(self.ok_btn)
        root.addLayout(btn_row)

        for seq in ('Ctrl+Return', 'Ctrl+Enter'):
            sc = QShortcut(QKeySequence(seq), self)
            sc.activated.connect(self._confirm)

    def _copy_and_open_web(self):
        self._copy_prompt(silent=True)
        self._open_web()

    def _copy_prompt(self, silent: bool = False):
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(self.prompt_text)
        if not silent:
            self.status_lbl.setText('已复制提示词到剪贴板，请去网页窗口 Ctrl+V 发送。')

    def _open_web(self):
        ok, msg = open_web_ai_window(self.channel.get('key') or self.channel.get('url') or '')
        self.status_lbl.setText(msg)
        if not ok:
            QMessageBox.warning(self, '打开网页 AI', msg)

    def _paste_reply(self):
        cb = QApplication.clipboard()
        txt = (cb.text() if cb is not None else '').strip()
        if not txt:
            self.status_lbl.setText('剪贴板为空，请先复制网页版 AI 的回复。')
            return
        if txt == self.prompt_text.strip():
            self.status_lbl.setText('剪贴板中仍是刚刚发出的提示词，请先复制网页 AI 的回复后再粘贴。')
            return
        self.reply_edit.setPlainText(txt)
        self.status_lbl.setText(f'已粘贴 {len(txt)} 字回复，点击「确认并继续执行」即可。')

    def _confirm(self):
        txt = self.reply_edit.toPlainText().strip()
        if not txt:
            QMessageBox.information(self, '网页 AI 反代桥接', '请先粘贴网页版 AI 的回复内容。')
            self.reply_edit.setFocus()
            return
        if txt == self.prompt_text.strip():
            QMessageBox.warning(self, '网页 AI 反代桥接', '粘贴的内容仍是发出的提示词，请先复制网页版 AI 的回复再确认。')
            self.reply_edit.setFocus()
            return
        self.reply_text = txt
        self.accept()
