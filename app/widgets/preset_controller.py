# -*- coding: utf-8 -*-
"""Parameter preset menu actions extracted from FunctionPage."""
from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
)

from engine.store import ParamStore


def save_preset(page) -> None:
    combo = page._op_widget()
    default = combo.currentText() if combo is not None else '方案'
    name, ok = QInputDialog.getText(page, '保存参数方案', '方案名称:', text=default)
    if ok and name.strip():
        op = combo.currentText() if combo is not None else ''
        ParamStore().save_preset(name.strip(), page.title, op,
                                 page.capture_state(include_files=False))
        page.main.show_status('参数方案已保存: ' + name.strip())
        if hasattr(page.main, 'show_toast'):
            page.main.show_toast('已保存方案：' + name.strip(), tone='ok')


def load_preset(page) -> None:
    presets = {k: v for k, v in ParamStore().load_presets().items()
               if v.get('page') == page.title}
    if not presets:
        QMessageBox.information(page, page.main.APP_NAME, '本页面还没有已保存的方案')
        return
    names = sorted(presets)
    name, ok = QInputDialog.getItem(page, '载入参数方案', '选择方案:', names, 0, False)
    if ok and name:
        page.restore_state(presets[name].get('state', {}))
        page.main.show_status('已载入方案: ' + name)


def delete_preset(dlg, app_name: str, table: QTableWidget) -> None:
    r = table.currentRow()
    if r < 0:
        return
    name = table.item(r, 0).text()
    ret = QMessageBox.question(
        dlg, app_name, f'确定删除参数方案「{name}」吗？',
        QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
    )
    if ret != QMessageBox.Yes:
        return
    ParamStore().delete_preset(name)
    table.removeRow(r)


def show_preset_menu(page) -> None:
    """Open the preset management dialog for the current FunctionPage."""
    presets = {k: v for k, v in ParamStore().load_presets().items()
               if v.get('page') == page.title}
    dlg = QDialog(page)
    dlg.setWindowTitle('管理参数方案')
    dlg.resize(520, 420)
    v = QVBoxLayout(dlg)
    t = QTableWidget(len(presets), 4)
    t.setHorizontalHeaderLabels(('方案名', '页面', '操作', '保存时间'))
    t.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
    t.horizontalHeader().setSectionResizeMode(3, QHeaderView.Stretch)
    t.setEditTriggers(QTableWidget.NoEditTriggers)
    for r, (name, p) in enumerate(sorted(presets.items())):
        t.setItem(r, 0, QTableWidgetItem(name))
        t.setItem(r, 1, QTableWidgetItem(p.get('page', '')))
        t.setItem(r, 2, QTableWidgetItem(p.get('op') or '—'))
        t.setItem(r, 3, QTableWidgetItem(p.get('time', '')))
    v.addWidget(t)
    h = QHBoxLayout()
    delb = QPushButton('删除选中方案')
    delb.clicked.connect(lambda: delete_preset(dlg, page.main.APP_NAME, t))
    h.addWidget(delb)
    h.addStretch(1)
    closeb = QPushButton('关闭')
    closeb.clicked.connect(dlg.accept)
    h.addWidget(closeb)
    v.addLayout(h)
    dlg.exec()


def export_presets(page) -> None:
    out, _ = QFileDialog.getSaveFileName(page, '导出方案', 'qingyan_presets.json', 'JSON (*.json)')
    if out:
        n = ParamStore().export_presets(out)
        QMessageBox.information(page, page.main.APP_NAME, f'已导出 {n} 个方案:\n{out}')


def import_presets(page) -> None:
    f, _ = QFileDialog.getOpenFileName(page, '导入方案', '', 'JSON (*.json)')
    if f:
        n = ParamStore().import_presets(f)
        QMessageBox.information(page, page.main.APP_NAME, f'已导入 {n} 个方案')
