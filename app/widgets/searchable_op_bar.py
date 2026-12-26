# -*- coding: utf-8 -*-
"""Searchable pinyin/synonym operation filter bar & dialog for high-density pages."""
from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from app import icons, search_utils


class SearchableOpDialog(QDialog):
    """Modal searchable operation picker supporting Chinese, pinyin initials, and synonyms."""

    def __init__(self, page, combo: QComboBox):
        super().__init__(page)
        self._combo = combo
        self.setWindowTitle(f'{page.title} — 快速筛选操作')
        self.resize(480, 400)
        dv = QVBoxLayout(self)
        dv.setContentsMargins(14, 14, 14, 14)
        dv.setSpacing(8)
        inp = QLineEdit(self)
        inp.setClearButtonEnabled(True)
        inp.setPlaceholderText('输入中文、拼音首字母或同义词（回车切换）…')
        dv.addWidget(inp)
        lst = QListWidget(self)
        dv.addWidget(lst, 1)
        self._inp = inp
        self._lst = lst
        self._hints = getattr(page, 'OP_HINTS', {}) or {}
        self._cats = getattr(page, 'OP_CATEGORIES', {}) or {}
        self._ops_all = [(i, combo.itemText(i)) for i in range(combo.count())]
        inp.textChanged.connect(self._refill)
        inp.returnPressed.connect(lambda: self._pick())
        lst.itemActivated.connect(self._pick)
        self._refill('')
        inp.setFocus()

    def _refill(self, query: str = ''):
        lst = self._lst
        lst.clear()
        scored = []
        for idx, name in self._ops_all:
            cat = self._cats.get(name, '')
            sc = search_utils.score_match(query, name, cat, self._hints.get(name, '')) if query.strip() else 1
            if sc > 0:
                scored.append((sc, -idx, idx, name, cat))
        if query.strip():
            scored.sort(reverse=True)
        for _sc, _neg, idx, name, cat in scored:
            txt = f'[{cat}] {name}' if cat else name
            it = QListWidgetItem(txt)
            it.setData(Qt.UserRole, idx)
            tip = self._hints.get(name, '')
            if tip:
                it.setToolTip(tip)
            lst.addItem(it)
        if lst.count() > 0:
            lst.setCurrentRow(0)
        else:
            empty = QListWidgetItem('未找到匹配的操作')
            empty.setFlags(Qt.NoItemFlags)
            lst.addItem(empty)

    def _pick(self, it=None):
        cur = it or self._lst.currentItem()
        if cur is None:
            return
        idx = cur.data(Qt.UserRole)
        if isinstance(idx, int) and 0 <= idx < self._combo.count():
            self._combo.setCurrentIndex(idx)
            self.accept()


def attach_searchable_op_button(page, combo: QComboBox) -> None:
    """Attach a compact filter trigger button beside combos with >= 12 operations."""
    if combo is None or combo.count() < 12 or hasattr(page, '_op_search_btn'):
        return
    try:
        row_idx, role = page.form.getWidgetPosition(combo)
    except Exception:
        return
    if row_idx < 0 or role != QFormLayout.FieldRole:
        return
    lbl_item = page.form.itemAt(row_idx, QFormLayout.LabelRole)
    lbl_txt = lbl_item.widget().text() if (lbl_item and isinstance(lbl_item.widget(), QLabel)) else '操作'
    holder = QWidget(page._form_box)
    hl = QHBoxLayout(holder)
    hl.setContentsMargins(0, 0, 0, 0)
    hl.setSpacing(6)
    page.form.takeAt(page.form.indexOf(combo))
    hl.addWidget(combo, 1)
    sbtn = QPushButton('筛选…', holder)
    sbtn.setObjectName(page.kind + '_opSearchBtn')
    sbtn.setProperty('chip', True)
    sbtn.setCursor(Qt.PointingHandCursor)
    sbtn.setToolTip('按关键词、拼音首字母或同义词快速筛选操作')
    sbtn.setIcon(icons.get_icon('search', 13, page.main.theme.ACCENT_BRIGHT))
    sbtn.clicked.connect(page._open_op_search_dialog)
    hl.addWidget(sbtn)
    page._op_search_btn = sbtn
    page._field_rows[page._op_key() or 'op'] = holder
    page.form.setWidget(row_idx, QFormLayout.FieldRole, holder)
    if lbl_item is not None and lbl_item.widget() is not None:
        lbl_item.widget().setText(lbl_txt)
