# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 回收备份区页面。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QHeaderView, QMessageBox, QPushButton,
                               QTableWidget, QTableWidgetItem, QVBoxLayout,
                               QWidget)

from app import icons
from app.design import PageHeader
from app.layouts import WrapRow


class TrashPage(QWidget):
    """回收备份区浏览、恢复与彻底清理页面。"""
    title = '回收站'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        self.manifest = None
        from engine.store import TrashManifest
        self.manifest = TrashManifest()
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '回收备份区', 'trash',
            f'删除的文件与文件夹暂存于 {self.main.TRASH_DIR}，可逐条恢复到原位置（彻底清除后不可恢复）。',
            self.main.theme,
        )
        v.addWidget(self._page_header)
        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(('备份文件名', '原路径', '删除时间'))
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        self.table.setShowGrid(False)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setSelectionBehavior(QTableWidget.SelectRows)
        self.table.setSelectionMode(QTableWidget.ExtendedSelection)
        v.addWidget(self.table, 1)
        brow = WrapRow()
        self._trash_btns = {}
        for text, icon_nm, cb in (('恢复选中到原位置', 'undo', self.restore_sel),
                                  ('打开备份目录', 'folder_open', self.open_trash),
                                  ('彻底清除选中', 'trash', self.purge_sel),
                                  ('刷新', 'refresh', self.refresh)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            b.setIcon(icons.get_icon(icon_nm, 14, self.main.theme.INK))
            self._trash_btns[icon_nm] = b
            b.clicked.connect(cb)
            brow.addWidget(b)
        brow.addStretch(1)
        v.addLayout(brow)
        self._loaded = False

    def refresh_theme_icons(self):
        th = self.main.theme
        for icon_nm, btn in getattr(self, '_trash_btns', {}).items():
            btn.setIcon(icons.get_icon(icon_nm, 14, th.INK))

    def refresh(self):
        self._loaded = True
        self.table.setRowCount(0)
        data = self.manifest.load()
        stale = []
        for trash_name in sorted(data, reverse=True):
            meta = data.get(trash_name, {})
            if not os.path.exists(os.path.join(self.main.TRASH_DIR, trash_name)):
                # 清单有但文件已不在(被手动清理/被杀软删除): 顺带清理清单,
                # 否则这条"幽灵"既看不到也清不掉, 清单还会无限增长
                stale.append(trash_name)
                continue
            row = self.table.rowCount()
            self.table.insertRow(row)
            self.table.setItem(row, 0, QTableWidgetItem(trash_name))
            self.table.setItem(row, 1, QTableWidgetItem(str(meta.get('src', ''))))
            self.table.setItem(row, 2, QTableWidgetItem(str(meta.get('time', ''))))
        for nm in stale:
            self.manifest.remove(nm)

    def _sel_names(self):
        sm = self.table.selectionModel()
        if sm is not None:
            sel_rows = {idx.row() for idx in sm.selectedRows()}
            if sel_rows:
                return sorted(sel_rows)
        rows = set()
        for idx in self.table.selectedIndexes():
            rows.add(idx.row())
        return sorted(rows)

    def restore_sel(self):
        import shutil
        rows = self._sel_names()
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要恢复的条目')
            return
        okn = failn = 0
        notes = []
        manifest_data = self.manifest.load()
        for r in rows:
            nm = self.table.item(r, 0).text()
            meta = manifest_data.get(nm, {})
            src = meta.get('src', '')
            dstp = os.path.join(self.main.TRASH_DIR, nm)
            # src 为空时既不算成功也不算失败, 用户只看到"成功 0, 失败 0"
            if not src:
                failn += 1
                notes.append(f'{nm}: 清单缺少原路径，无法恢复')
                continue
            try:
                parent = os.path.dirname(src)
                if parent:
                    os.makedirs(parent, exist_ok=True)
                dst = src
                if os.path.exists(dst):
                    base, ext = os.path.splitext(src)
                    dst = f'{base}.恢复_{os.path.getmtime(dstp):.0f}{ext}'
                    notes.append(f'{nm}: 原路径已占用，恢复为 {os.path.basename(dst)}')
                shutil.move(dstp, dst)
                self.manifest.remove(nm)
                okn += 1
            except Exception as e:
                failn += 1
                notes.append(f'{nm}: {e}')

        self.refresh()
        msg = f'恢复完成: 成功 {okn}, 失败 {failn}'
        if notes:
            msg += '\n\n' + '\n'.join(notes[:8])
        QMessageBox.information(self, self.main.APP_NAME, msg)

    def purge_sel(self):
        import shutil
        rows = self._sel_names()
        if not rows:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要彻底清除的条目')
            return
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'彻底清除 {len(rows)} 项? 此操作不可恢复。')
        if ret != QMessageBox.Yes:
            return
        errors = []
        for r in rows:
            nm = self.table.item(r, 0).text()
            p = os.path.join(self.main.TRASH_DIR, nm)
            try:
                if os.path.isdir(p):
                    shutil.rmtree(p)
                elif os.path.exists(p):
                    os.remove(p)
                self.manifest.remove(nm)
            except Exception as exc:
                errors.append(f'{nm}: {exc}')
        self.refresh()
        if errors:
            QMessageBox.warning(
                self, self.main.APP_NAME,
                '部分条目未能彻底清除：\n' + '\n'.join(errors[:8]),
            )

    def open_trash(self):
        os.makedirs(self.main.TRASH_DIR, exist_ok=True)
        self.main.open_path(self.main.TRASH_DIR)
