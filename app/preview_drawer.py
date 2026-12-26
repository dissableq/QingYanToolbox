# -*- coding: utf-8 -*-
"""Inline preview drawer for images, PDFs, Office documents, spreadsheets, and text."""
from __future__ import annotations

import csv
import io
import os

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QImage, QPixmap
from PySide6.QtWidgets import (QFrame, QHBoxLayout, QHeaderView, QLabel,
                               QPlainTextEdit, QPushButton, QScrollArea,
                               QStackedWidget, QTableWidget, QTableWidgetItem,
                               QVBoxLayout)

from app import icons
from app.ui_utils import format_bytes, open_local_path

_IMG_EXTS = frozenset({'.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tif', '.tiff', '.gif'})
_TXT_EXTS = frozenset({
    '.txt', '.md', '.json', '.xml', '.html', '.htm', '.log',
    '.ini', '.yaml', '.yml', '.py', '.js', '.css', '.sql',
})


def _fmt_size(path: str) -> str:
    try:
        sz = os.path.getsize(path)
    except OSError:
        return ''
    if sz < 1024:
        return f'{sz} B'
    if sz < 1024 * 1024:
        return f'{sz / 1024:.1f} KB'
    return f'{sz / (1024 * 1024):.2f} MB'


def _icon_for_ext(ext: str) -> str:
    if ext == '.pdf':
        return 'pdf'
    if ext in ('.docx', '.docm', '.doc'):
        return 'word'
    if ext in ('.xlsx', '.xlsm', '.xls', '.csv', '.tsv'):
        return 'excel'
    if ext in ('.pptx', '.pptm', '.ppt'):
        return 'ppt'
    if ext in _IMG_EXTS:
        return 'image'
    if ext in _TXT_EXTS:
        return 'text'
    return 'files'


class FilePreviewDrawer(QFrame):
    """Collapsible inline preview panel for processed outputs."""

    closed = Signal()

    def __init__(self, main_window=None, parent=None):
        super().__init__(parent)
        self.main = main_window
        self._current_path = ''
        self._current_ext = ''
        self._pdf_page_idx = 0
        self._pdf_page_count = 0
        self._pdf_sz = ''
        self.setObjectName('filePreviewDrawer')
        self.setProperty('surfaceCard', True)
        self.setMinimumHeight(130)

        v = QVBoxLayout(self)
        v.setContentsMargins(12, 10, 12, 10)
        v.setSpacing(8)

        hdr = QHBoxLayout()
        hdr.setContentsMargins(0, 0, 0, 0)
        hdr.setSpacing(8)
        self._type_icon = QLabel()
        self._type_icon.setFixedSize(18, 18)
        self.title_lbl = QLabel('输出预览')
        self.title_lbl.setProperty('role', 'section')
        self.meta_lbl = QLabel('')
        self.meta_lbl.setProperty('role', 'pill')
        self.meta_lbl.hide()
        self.pdf_prev_btn = QPushButton('上一页', self)
        self.pdf_prev_btn.setObjectName('previewPdfPrev')
        self.pdf_prev_btn.setProperty('chip', True)
        self.pdf_prev_btn.setCursor(Qt.PointingHandCursor)
        self.pdf_prev_btn.clicked.connect(lambda: self._step_pdf_page(-1))
        self.pdf_prev_btn.hide()
        self.pdf_page_lbl = QLabel('', self)
        self.pdf_page_lbl.setObjectName('previewPdfPageLbl')
        self.pdf_page_lbl.setProperty('role', 'muted')
        self.pdf_page_lbl.hide()
        self.pdf_next_btn = QPushButton('下一页', self)
        self.pdf_next_btn.setObjectName('previewPdfNext')
        self.pdf_next_btn.setProperty('chip', True)
        self.pdf_next_btn.setCursor(Qt.PointingHandCursor)
        self.pdf_next_btn.clicked.connect(lambda: self._step_pdf_page(1))
        self.pdf_next_btn.hide()
        self.open_btn = QPushButton('打开文件')
        self.open_btn.setProperty('compact', True)
        self.open_btn.setCursor(Qt.PointingHandCursor)
        self.open_btn.clicked.connect(self._open_current)
        self.open_btn.hide()
        self.close_btn = QPushButton('')
        self.close_btn.setObjectName('previewDrawerClose')
        self.close_btn.setProperty('compact', True)
        self.close_btn.setFlat(True)
        self.close_btn.setFixedSize(24, 24)
        self.close_btn.setStyleSheet('padding:0;border:none;background:transparent;')
        self.close_btn.setToolTip('收起预览面板')
        self.close_btn.setCursor(Qt.PointingHandCursor)
        self.close_btn.clicked.connect(self._close_clicked)

        hdr.addWidget(self._type_icon)
        hdr.addWidget(self.title_lbl, 1)
        hdr.addWidget(self.meta_lbl)
        hdr.addWidget(self.pdf_prev_btn)
        hdr.addWidget(self.pdf_page_lbl)
        hdr.addWidget(self.pdf_next_btn)
        hdr.addWidget(self.open_btn)
        hdr.addWidget(self.close_btn)
        v.addLayout(hdr)

        self.stack = QStackedWidget()

        # 0: empty / message
        self.empty_lbl = QLabel('点击结果表中的任意文件即可在此快速预览')
        self.empty_lbl.setAlignment(Qt.AlignCenter)
        self.empty_lbl.setWordWrap(True)
        self.empty_lbl.setProperty('role', 'muted')
        self.stack.addWidget(self.empty_lbl)

        # 1: image / PDF render
        self._img_scroll = QScrollArea()
        self._img_scroll.setWidgetResizable(True)
        self._img_scroll.setFrameShape(QFrame.NoFrame)
        self.img_lbl = QLabel()
        self.img_lbl.setAlignment(Qt.AlignCenter)
        self._img_scroll.setWidget(self.img_lbl)
        self.stack.addWidget(self._img_scroll)

        # 2: text / docx / pptx
        self.text_edit = QPlainTextEdit()
        self.text_edit.setReadOnly(True)
        self.stack.addWidget(self.text_edit)

        # 3: spreadsheet table
        self.table_widget = QTableWidget(0, 0)
        self.table_widget.verticalHeader().setVisible(False)
        self.table_widget.setShowGrid(False)
        self.table_widget.setAlternatingRowColors(True)
        self.table_widget.setEditTriggers(QTableWidget.NoEditTriggers)
        self.stack.addWidget(self.table_widget)

        v.addWidget(self.stack, 1)
        self.refresh_theme_icons()

    def _theme(self):
        if self.main is not None and hasattr(self.main, 'theme'):
            return self.main.theme
        from app.theme import Theme
        return Theme()

    def refresh_theme_icons(self, theme=None):
        th = theme or self._theme()
        icon_name = _icon_for_ext(self._current_ext) if self._current_ext else 'search'
        self._type_icon.setPixmap(icons.get_icon_pixmap(icon_name, 16, th.ACCENT_BRIGHT))
        self.open_btn.setIcon(icons.get_icon('folder_open', 13, th.ACCENT_BRIGHT))
        self.close_btn.setIcon(icons.get_icon('close', 13, th.MUTED))

    def _close_clicked(self):
        self.hide()
        self.closed.emit()

    def _open_current(self):
        if self._current_path and os.path.exists(self._current_path):
            if self.main is not None and hasattr(self.main, 'open_path'):
                self.main.open_path(self._current_path)
            else:
                open_local_path(self._current_path, parent=self, show_error=False)

    def _set_pdf_nav_visible(self, visible: bool):
        for w in (self.pdf_prev_btn, self.pdf_page_lbl, self.pdf_next_btn):
            w.setVisible(bool(visible))

    def _step_pdf_page(self, delta: int):
        if self._current_ext != '.pdf' or self._pdf_page_count <= 1:
            return
        nxt = max(0, min(self._pdf_page_count - 1, self._pdf_page_idx + int(delta)))
        if nxt != self._pdf_page_idx:
            self._render_pdf_page(nxt)

    def _render_pdf_page(self, page_idx: int, doc=None) -> None:
        import pymupdf

        if not self._current_path or not os.path.isfile(self._current_path):
            return
        owns_doc = doc is None
        try:
            if owns_doc:
                doc = pymupdf.open(self._current_path)
                if doc.is_encrypted:
                    doc.authenticate('')
            n_pages = len(doc)
            self._pdf_page_count = n_pages
            if n_pages == 0:
                self._set_pdf_nav_visible(False)
                return
            idx = max(0, min(n_pages - 1, int(page_idx)))
            pix = doc[idx].get_pixmap(matrix=pymupdf.Matrix(1.35, 1.35), alpha=False)
            qimg = QImage(bytes(pix.samples), pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
            pm = QPixmap.fromImage(qimg)
        except Exception as exc:
            self._set_pdf_nav_visible(False)
            self.meta_lbl.setText('PDF 预览异常')
            self.meta_lbl.show()
            self.empty_lbl.setText(f'渲染 PDF 页面失败：{exc}')
            self.stack.setCurrentIndex(0)
            return
        finally:
            if owns_doc and doc is not None:
                try:
                    doc.close()
                except Exception:
                    pass
        if pm.width() > 680 or pm.height() > 620:
            pm = pm.scaled(680, 620, Qt.KeepAspectRatio, Qt.SmoothTransformation)
        self._pdf_page_idx = idx
        sz = self._pdf_sz
        self.meta_lbl.setText(f'PDF 第 {idx + 1}/{n_pages} 页' + (f' · {sz}' if sz else ''))
        self.meta_lbl.show()
        self.pdf_page_lbl.setText(f'{idx + 1} / {n_pages}')
        self.pdf_prev_btn.setEnabled(idx > 0)
        self.pdf_next_btn.setEnabled(idx < n_pages - 1)
        self._set_pdf_nav_visible(n_pages > 1)
        self.img_lbl.setPixmap(pm)
        self.stack.setCurrentIndex(1)

    def clear_preview(self, message: str = '点击结果表中的任意文件即可在此快速预览'):
        self._current_path = ''
        self._current_ext = ''
        self._pdf_page_idx = 0
        self._pdf_page_count = 0
        self._pdf_sz = ''
        self._set_pdf_nav_visible(False)
        self.title_lbl.setText('输出预览')
        self.meta_lbl.setText('')
        self.meta_lbl.hide()
        self.open_btn.hide()
        self.img_lbl.clear()
        self.text_edit.clear()
        self.table_widget.setRowCount(0)
        self.table_widget.setColumnCount(0)
        self.empty_lbl.setText(message)
        self.stack.setCurrentIndex(0)
        self.refresh_theme_icons()

    def preview_file(self, path: str) -> str:
        """Load an inline preview for the given file path and return its detected kind."""
        clean = str(path or '').strip()
        self._set_pdf_nav_visible(False)
        self._pdf_page_idx = 0
        self._pdf_page_count = 0
        self._pdf_sz = ''
        if not clean or not os.path.exists(clean):
            self.clear_preview('点击结果表中的任意文件即可在此快速预览')
            return 'empty'
        if os.path.isdir(clean):
            self._current_path = clean
            self._current_ext = ''
            self.title_lbl.setText(os.path.basename(clean) or clean)
            self.title_lbl.setToolTip(clean)
            self.meta_lbl.setText('文件夹')
            self.meta_lbl.show()
            self.open_btn.setText('打开目录')
            self.open_btn.show()
            self.empty_lbl.setText(f'输出目录：{clean}')
            self.stack.setCurrentIndex(0)
            self.refresh_theme_icons()
            return 'unsupported'

        ext = os.path.splitext(clean)[1].lower()
        name = os.path.basename(clean)
        sz = _fmt_size(clean)
        self._current_path = clean
        self._current_ext = ext
        self.title_lbl.setText(name)
        self.title_lbl.setToolTip(clean)
        self.open_btn.setText('打开文件')
        self.open_btn.show()
        self.refresh_theme_icons()

        try:
            if ext in _IMG_EXTS:
                if os.path.getsize(clean) > 40 * 1024 * 1024:
                    self.meta_lbl.setText('图片较大' + (f' · {sz}' if sz else ''))
                    self.meta_lbl.show()
                    self.empty_lbl.setText('图片文件超过 40 MB，请点击右上角「打开文件」使用系统看图工具查看')
                    self.stack.setCurrentIndex(0)
                    return 'unsupported'
                pm = QPixmap(clean)
                if pm.isNull():
                    from PIL import Image
                    with Image.open(clean) as im:
                        rgba = im.convert('RGBA')
                        data = rgba.tobytes('raw', 'RGBA')
                        qim = QImage(data, rgba.width, rgba.height, QImage.Format_RGBA8888).copy()
                        pm = QPixmap.fromImage(qim)
                if pm.isNull():
                    raise ValueError('图片无法解码')
                self.meta_lbl.setText(f'{ext.lstrip(".").upper()} · {pm.width()}×{pm.height()}' + (f' · {sz}' if sz else ''))
                self.meta_lbl.show()
                if pm.width() > 680 or pm.height() > 520:
                    pm = pm.scaled(680, 520, Qt.KeepAspectRatio, Qt.SmoothTransformation)
                self.img_lbl.setPixmap(pm)
                self.stack.setCurrentIndex(1)
                return 'image'

            if ext == '.pdf':
                import pymupdf
                doc = pymupdf.open(clean)
                try:
                    if doc.is_encrypted:
                        try:
                            doc.authenticate('')
                        except Exception:
                            pass
                        if doc.is_encrypted:
                            self.meta_lbl.setText(f'PDF · 已加密' + (f' · {sz}' if sz else ''))
                            self.meta_lbl.show()
                            self.empty_lbl.setText('PDF 已设置口令保护，无法直接内嵌预览')
                            self.stack.setCurrentIndex(0)
                            return 'unsupported'
                    n_pages = len(doc)
                    if n_pages == 0:
                        self.meta_lbl.setText('PDF · 0 页')
                        self.meta_lbl.show()
                        self.empty_lbl.setText('空白 PDF（0 页）')
                        self.stack.setCurrentIndex(0)
                        return 'pdf'
                    self._pdf_page_count = n_pages
                    self._pdf_sz = sz
                    self._render_pdf_page(0, doc=doc)
                finally:
                    doc.close()
                return 'pdf'

            if ext in ('.docx', '.docm'):
                from engine.office_ops import _open_docx_compat
                doc, tmp = _open_docx_compat(clean)
                try:
                    parts = [p.text for p in doc.paragraphs[:60] if p.text.strip()]
                    for tbl in doc.tables[:2]:
                        parts.append('')
                        for row in tbl.rows[:12]:
                            parts.append(' | '.join(c.text.strip() for c in row.cells))
                finally:
                    if tmp and os.path.exists(tmp):
                        try:
                            os.remove(tmp)
                        except OSError:
                            pass
                preview_txt = '\n'.join(parts)[:12000] or '（文档正文为空）'
                self.meta_lbl.setText(f'Word 文档' + (f' · {sz}' if sz else ''))
                self.meta_lbl.show()
                self.text_edit.setPlainText(preview_txt)
                self.stack.setCurrentIndex(2)
                return 'docx'

            if ext in ('.pptx', '.pptm'):
                from pptx import Presentation
                prs = Presentation(clean)
                lines = []
                for idx, slide in enumerate(prs.slides, 1):
                    if idx > 20:
                        break
                    texts = []
                    for sh in slide.shapes:
                        if getattr(sh, 'has_text_frame', False) and sh.text_frame.text.strip():
                            texts.append(sh.text_frame.text.strip())
                    lines.append(f'[幻灯片 {idx}] ' + (' / '.join(texts) if texts else '（无文本）'))
                self.meta_lbl.setText(f'PPT · {len(prs.slides)} 页' + (f' · {sz}' if sz else ''))
                self.meta_lbl.show()
                self.text_edit.setPlainText('\n\n'.join(lines)[:12000] or '（演示文稿为空）')
                self.stack.setCurrentIndex(2)
                return 'pptx'

            if ext in ('.xlsx', '.xlsm'):
                import openpyxl
                wb = openpyxl.load_workbook(clean, read_only=True, data_only=True)
                truncated_rows = False
                try:
                    ws = wb.active
                    ws_title = ws.title if ws is not None else 'Sheet1'
                    rows = []
                    if ws is not None:
                        for r_i, row in enumerate(ws.iter_rows(values_only=True)):
                            if r_i >= 25:
                                truncated_rows = True
                                break
                            rows.append(['' if v is None else str(v) for v in row[:12]])
                finally:
                    wb.close()
                self._fill_table(rows)
                trunc_tag = '（已截取前 25 行）' if truncated_rows else ''
                self.meta_lbl.setText(f'Excel · {ws_title}' + (f' · {sz}' if sz else '') + trunc_tag)
                self.meta_lbl.show()
                self.stack.setCurrentIndex(3)
                return 'xlsx'

            if ext in ('.csv', '.tsv'):
                from engine.ops import read_text_head
                raw, truncated = read_text_head(clean, max_bytes=262144, max_chars=24000)
                delim = '\t' if ext == '.tsv' else ','
                reader = csv.reader(io.StringIO(raw), delimiter=delim)
                rows = []
                truncated_rows = False
                for r_i, row in enumerate(reader):
                    if r_i >= 25:
                        truncated_rows = True
                        break
                    rows.append([str(c) for c in row[:12]])
                self._fill_table(rows)
                trunc_tag = '（已截取前 25 行）' if (truncated or truncated_rows) else ''
                self.meta_lbl.setText(f'{ext.lstrip(".").upper()}' + (f' · {sz}' if sz else '') + trunc_tag)
                self.meta_lbl.show()
                self.stack.setCurrentIndex(3)
                return 'csv'

            if ext in _TXT_EXTS:
                from engine.ops import read_text_head
                txt, truncated = read_text_head(clean, max_bytes=262144, max_chars=12000)
                if truncated:
                    txt = txt + '\n...(文件较大，仅展示前 12000 字)'
                self.meta_lbl.setText(f'{ext.lstrip(".").upper()}' + (f' · {sz}' if sz else ''))
                self.meta_lbl.show()
                self.text_edit.setPlainText(txt or '（文件为空）')
                self.stack.setCurrentIndex(2)
                return 'text'

            self.meta_lbl.setText((ext.lstrip('.').upper() or '文件') + (f' · {sz}' if sz else ''))
            self.meta_lbl.show()
            self.empty_lbl.setText('该文件格式暂不支持内嵌预览，可点击右上角「打开文件」查看完整内容')
            self.stack.setCurrentIndex(0)
            return 'unsupported'
        except Exception as exc:
            self.meta_lbl.setText('预览异常' + (f' · {sz}' if sz else ''))
            self.meta_lbl.show()
            self.empty_lbl.setText(f'无法预览该文件：{exc}')
            self.stack.setCurrentIndex(0)
            return 'error'

    def _fill_table(self, rows: list[list[str]]):
        self.table_widget.setRowCount(0)
        if not rows:
            self.table_widget.setColumnCount(1)
            self.table_widget.setHorizontalHeaderLabels(['空表'])
            return
        max_cols = max(1, max(len(r) for r in rows))
        first = rows[0]
        use_header = len(rows) > 1 and any(cell.strip() for cell in first)
        headers = [
            (first[c].strip() or f'列 {c + 1}') if (use_header and c < len(first)) else f'列 {c + 1}'
            for c in range(max_cols)
        ]
        data_rows = rows[1:] if use_header else rows
        self.table_widget.setColumnCount(max_cols)
        self.table_widget.setHorizontalHeaderLabels(headers)
        hdr = self.table_widget.horizontalHeader()
        for c in range(max_cols):
            hdr.setSectionResizeMode(c, QHeaderView.Interactive)
        self.table_widget.setRowCount(len(data_rows))
        for r_i, row in enumerate(data_rows):
            for c_i in range(max_cols):
                val = row[c_i] if c_i < len(row) else ''
                it = QTableWidgetItem(val)
                it.setToolTip(val)
                self.table_widget.setItem(r_i, c_i, it)
