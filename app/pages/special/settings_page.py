# -*- coding: utf-8 -*-
"""青雁批量工具箱 — 全局设置页面。"""
from __future__ import annotations

import os

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QFileDialog, QFormLayout,
                               QFrame, QHBoxLayout, QHeaderView, QLabel,
                               QMessageBox, QPushButton, QScrollArea,
                               QTableWidget, QTableWidgetItem, QVBoxLayout,
                               QWidget)

from app import icons
from app.design import PageHeader
from app.layouts import WrapRow
from app.pages.base import make_combo
from app.ui_utils import open_local_path
from engine.store import ParamStore
from engine.version import APP_VERSION


class SettingsPage(QWidget):
    """外观主题、并发、右键菜单集成、数据目录与参数方案管理页面。"""
    title = '全局设置'

    def __init__(self, parent_main):
        super().__init__()
        self.main = parent_main
        v = QVBoxLayout(self)
        v.setContentsMargins(24, 18, 24, 16)
        v.setSpacing(12)
        self._page_header = PageHeader(
            '全局设置', 'settings',
            '自定义界面主题与强调色、默认启动页面、本地数据目录与已保存的参数方案。',
            self.main.theme,
        )
        v.addWidget(self._page_header)

        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.viewport().setAutoFillBackground(False)
        body_w = QWidget()
        bv = QVBoxLayout(body_w)
        bv.setContentsMargins(0, 0, 4, 0)
        bv.setSpacing(12)
        scroll.setWidget(body_w)
        v.addWidget(scroll, 1)

        # 外观与启动卡片
        appear_box = QFrame()
        appear_box.setProperty('surfaceCard', True)
        appear_v = QVBoxLayout(appear_box)
        appear_v.setContentsMargins(18, 14, 18, 14)
        appear_v.setSpacing(10)
        appear_hdr = QLabel('外观与启动')
        appear_hdr.setProperty('role', 'section')
        appear_v.addWidget(appear_hdr)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignLeft)
        form.setSpacing(10)
        self.startup_combo = make_combo(('首页', '任务台账', '办公模板库',
                                         '任务流水线'))
        self.startup_combo.setMaximumWidth(280)
        ui = ParamStore().load_ui()
        last = ui.get('startup_page', '首页')
        if last in ('任务台账', '办公模板库', '任务流水线'):
            self.startup_combo.setCurrentText(last)
        form.addRow('启动时显示', self.startup_combo)
        self.startup_combo.currentIndexChanged.connect(self._save_startup)

        self.mode_combo = make_combo(('浅色', '深色'))
        self.mode_combo.setMaximumWidth(280)
        th = ParamStore().get_theme()
        self.mode_combo.setCurrentIndex(1 if th.get('mode') == 'dark' else 0)
        form.addRow('界面主题', self.mode_combo)
        self.mode_combo.currentIndexChanged.connect(self._change_theme)

        self.accent_combo = make_combo(())
        self.accent_combo.setParent(self)
        from app.theme import ACCENT_PRESETS
        for name, _hex in ACCENT_PRESETS:
            self.accent_combo.addItem(name)
        cur = th.get('accent', '#0F6B6B')
        for i, (_n, hx) in enumerate(ACCENT_PRESETS):
            if hx.lower() == cur.lower():
                self.accent_combo.setCurrentIndex(i)
        self.accent_combo.hide()
        self.accent_combo.currentIndexChanged.connect(self._change_theme)

        swatch_row = QWidget()
        sh = QHBoxLayout(swatch_row)
        sh.setContentsMargins(0, 0, 0, 0)
        sh.setSpacing(10)
        self._accent_swatches = []
        for i, (name, hx) in enumerate(ACCENT_PRESETS):
            sw = QPushButton('')
            sw.setObjectName(f'accentSwatch_{name}')
            sw.setProperty('swatch', True)
            sw.setProperty('keepStyle', True)
            sw.setCheckable(True)
            sw.setFixedSize(28, 28)
            sw.setToolTip(f'{name} ({hx})')
            sw.setCursor(Qt.PointingHandCursor)
            sw.clicked.connect(lambda _=False, idx=i: self._pick_accent(idx))
            sh.addWidget(sw)
            self._accent_swatches.append((sw, hx))
        self._accent_name_lbl = QLabel('')
        self._accent_name_lbl.setProperty('role', 'accentTag')
        sh.addWidget(self._accent_name_lbl)
        sh.addStretch(1)
        form.addRow('强调色', swatch_row)

        self.font_combo = make_combo(('标准', '大', '特大'))
        self.font_combo.setMaximumWidth(280)
        fs = th.get('font_scale', 1.0)
        self.font_combo.setCurrentIndex(0 if fs <= 1.0 else (1 if fs <= 1.12
                                                             else 2))
        form.addRow('字号', self.font_combo)
        self.font_combo.currentIndexChanged.connect(self._change_theme)

        self.workers_combo = make_combo(())
        self.workers_combo.setMaximumWidth(280)
        self.workers_combo.setToolTip(
            '图片、PDF、文本及 Office 独立文件批处理自动并发提速；'
            'Office 格式转换、打印、重命名、合并与 OCR 自动保持单线程以确保稳定。')
        cur_w = ParamStore().get_max_workers()
        w_opts = [
            (1, '1 线程（单线程保守）'),
            (2, '2 线程'),
            (4, '4 线程（推荐）'),
            (6, '6 线程'),
            (8, '8 线程'),
        ]
        if all(n != cur_w for n, _lbl in w_opts):
            w_opts.append((cur_w, f'{cur_w} 线程（当前）'))
            w_opts.sort(key=lambda it: it[0])
        for n, lbl in w_opts:
            self.workers_combo.addItem(lbl, n)
        w_idx = self.workers_combo.findData(cur_w)
        if w_idx >= 0:
            self.workers_combo.setCurrentIndex(w_idx)
        self.workers_combo.currentIndexChanged.connect(self._save_workers)
        form.addRow('批处理并发', self.workers_combo)

        from app import shell_integration
        self.context_menu_cb = QCheckBox(
            '资源管理器右键菜单显示「用青雁批量工具箱处理」（仅当前用户）')
        self.context_menu_cb.setObjectName('settings_contextMenuCb')
        self.context_menu_cb.setToolTip(
            '仅写入当前用户 HKCU 注册表，无需管理员权限；可随时勾选关闭，卸载时自动清理。')
        self.context_menu_cb.setChecked(shell_integration.is_context_menu_enabled())
        self.context_menu_cb.toggled.connect(self._toggle_context_menu)
        form.addRow('右键菜单集成', self.context_menu_cb)

        upd_row = QWidget(appear_box)
        upd_l = QHBoxLayout(upd_row)
        upd_l.setContentsMargins(0, 0, 0, 0)
        upd_l.setSpacing(10)
        cur_ver = getattr(self.main, 'APP_VERSION', APP_VERSION)
        upd_ver_lbl = QLabel(f'当前版本 v{cur_ver}（默认零联网，手动按需检查）')
        upd_ver_lbl.setProperty('role', 'muted')
        self.check_update_btn = QPushButton('检查更新（自动选路）', upd_row)
        self.check_update_btn.setObjectName('settingsCheckUpdateBtn')
        self.check_update_btn.setIcon(icons.get_icon('refresh', 14, self.main.theme.INK))
        self.check_update_btn.setCursor(Qt.PointingHandCursor)
        self.check_update_btn.setToolTip('自动检测网络环境，智能选择直连 GitHub 或国内公益加速代理')
        self.check_update_btn.clicked.connect(
            lambda: self.main.check_updates() if hasattr(self.main, 'check_updates') else None
        )
        upd_l.addWidget(upd_ver_lbl)
        upd_l.addWidget(self.check_update_btn)
        upd_l.addStretch(1)
        form.addRow('软件更新', upd_row)

        appear_v.addLayout(form)
        bv.addWidget(appear_box)
        self._style_swatches()

        gb = QFrame()
        gb.setProperty('surfaceCard', True)
        gv = QVBoxLayout(gb)
        gv.setContentsMargins(18, 14, 18, 14)
        gv.setSpacing(10)
        gb_hdr = QLabel('数据与日志（全部本地）')
        gb_hdr.setProperty('role', 'section')
        gv.addWidget(gb_hdr)
        info = QLabel(
            '任务记录、收藏与参数均保存在本机。\n'
            f'{self.main.APP_DATA_DIR}\n'
            '卸载应用时保留这些数据，重新安装后可继续使用。')
        info.setProperty('role', 'muted')
        info.setWordWrap(True)
        info.setTextInteractionFlags(Qt.TextSelectableByMouse)
        gv.addWidget(info)
        brow = WrapRow()
        self._dir_btns = []
        for label, fn in (
            ('打开数据目录', lambda: open_local_path(self.main.APP_DATA_DIR, parent=self, app_name=self.main.APP_NAME, ensure_dir=True)),
            ('打开日志目录', lambda: open_local_path(os.path.join(self.main.APP_DATA_DIR, 'logs'), parent=self, app_name=self.main.APP_NAME, ensure_dir=True)),
            ('打开回收备份区', lambda: open_local_path(self.main.TRASH_DIR, parent=self, app_name=self.main.APP_NAME, ensure_dir=True)),
        ):
            btn = QPushButton(label)
            btn.setIcon(icons.get_icon('folder_open', 14, self.main.theme.ACCENT_BRIGHT))
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(fn)
            self._dir_btns.append(btn)
            brow.addWidget(btn)
        brow.addStretch(1)
        gv.addLayout(brow)
        bv.addWidget(gb)

        gb2 = QFrame()
        gb2.setProperty('surfaceCard', True)
        g2v = QVBoxLayout(gb2)
        g2v.setContentsMargins(18, 14, 18, 14)
        g2v.setSpacing(10)
        gb2_hdr = QLabel('参数方案管理')
        gb2_hdr.setProperty('role', 'section')
        g2v.addWidget(gb2_hdr)
        self.preset_table = QTableWidget(0, 4)
        self.preset_table.setHorizontalHeaderLabels(
            ('方案名', '页面', '操作', '保存时间'))
        self.preset_table.verticalHeader().setVisible(False)
        self.preset_table.setShowGrid(False)
        self.preset_table.setAlternatingRowColors(True)
        self.preset_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.preset_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.preset_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.preset_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        self.preset_table.setEditTriggers(QTableWidget.NoEditTriggers)
        g2v.addWidget(self.preset_table)
        pb = WrapRow()
        self._refresh_presets_btn = None
        for text, cb in (('删除选中方案', self._del_preset),
                         ('导出全部方案…', self._export_presets),
                         ('导入方案…', self._import_presets),
                         ('刷新', self.refresh_presets)):
            b = QPushButton(text)
            b.setCursor(Qt.PointingHandCursor)
            if text == '刷新':
                b.setIcon(icons.get_icon('refresh', 14, self.main.theme.INK))
                self._refresh_presets_btn = b
            b.clicked.connect(cb)
            pb.addWidget(b)
        pb.addStretch(1)
        g2v.addLayout(pb)
        bv.addWidget(gb2, 1)
        self._presets_loaded = False

    def _pick_accent(self, idx: int):
        if idx != self.accent_combo.currentIndex():
            self.accent_combo.setCurrentIndex(idx)
        else:
            self._style_swatches()

    def _style_swatches(self):
        cur = self.accent_combo.currentIndex()
        ring = '#FFFFFF' if self.main.theme.mode == 'dark' else '#141C1B'
        from app.theme import ACCENT_PRESETS
        if hasattr(self, '_accent_name_lbl') and 0 <= cur < len(ACCENT_PRESETS):
            self._accent_name_lbl.setText(ACCENT_PRESETS[cur][0])
        for i, (sw, hx) in enumerate(getattr(self, '_accent_swatches', [])):
            selected = i == cur
            sw.blockSignals(True)
            sw.setChecked(selected)
            sw.blockSignals(False)
            sw.setStyleSheet(
                f'background:{hx};border-radius:14px;'
                + (f'border:3px solid {ring};' if selected else 'border:2px solid transparent;')
            )

    def refresh_theme_icons(self):
        th = self.main.theme
        for btn in getattr(self, '_dir_btns', ()):
            btn.setIcon(icons.get_icon('folder_open', 14, th.ACCENT_BRIGHT))
        if getattr(self, '_refresh_presets_btn', None) is not None:
            self._refresh_presets_btn.setIcon(icons.get_icon('refresh', 14, th.INK))
        if hasattr(self, 'check_update_btn'):
            self.check_update_btn.setIcon(icons.get_icon('refresh', 14, th.INK))

    def sync_theme_controls(self):
        th = self.main.theme
        self.mode_combo.blockSignals(True)
        self.mode_combo.setCurrentIndex(1 if th.mode == 'dark' else 0)
        self.mode_combo.blockSignals(False)
        from app.theme import ACCENT_PRESETS
        self.accent_combo.blockSignals(True)
        for i, (_n, hx) in enumerate(ACCENT_PRESETS):
            if hx.lower() == th.accent.lower():
                self.accent_combo.setCurrentIndex(i)
                break
        self.accent_combo.blockSignals(False)
        self.font_combo.blockSignals(True)
        self.font_combo.setCurrentIndex(
            0 if th.font_scale <= 1.0 else (1 if th.font_scale <= 1.12 else 2))
        self.font_combo.blockSignals(False)
        self._style_swatches()

    def _change_theme(self, _idx=0):
        from app.theme import ACCENT_PRESETS
        mode = 'dark' if self.mode_combo.currentText() == '深色' else 'light'
        accent = ACCENT_PRESETS[self.accent_combo.currentIndex()][1]
        scale = (1.0, 1.12, 1.25)[self.font_combo.currentIndex()]
        self.main.apply_theme(mode, accent, scale)

    def _save_startup(self, _=None):
        try:
            ParamStore().save_ui({'startup_page':
                                  self.startup_combo.currentText()})
        except Exception:
            pass

    def _save_workers(self, _=None):
        n = self.workers_combo.currentData()
        if n is None:
            return
        try:
            ParamStore().set_max_workers(int(n))
            msg = f'批处理并发已设为 {int(n)} 线程'
            self.main.show_status(msg)
            if hasattr(self.main, 'show_toast'):
                self.main.show_toast(msg, tone='info')
        except Exception:
            pass

    def _toggle_context_menu(self, enabled: bool):
        from app import shell_integration
        if enabled:
            ok = shell_integration.register_context_menu()
            msg = '已添加资源管理器右键菜单（仅当前用户）' if ok else '添加右键菜单失败，请检查系统环境'
        else:
            ok = shell_integration.unregister_context_menu()
            msg = '已移除资源管理器右键菜单' if ok else '移除右键菜单失败'
        if not ok and enabled:
            self.context_menu_cb.blockSignals(True)
            self.context_menu_cb.setChecked(False)
            self.context_menu_cb.blockSignals(False)
        self.main.show_status(msg)
        if hasattr(self.main, 'show_toast'):
            self.main.show_toast(msg, tone='ok' if ok else 'warn')

    def refresh_presets(self):
        self._presets_loaded = True
        presets = ParamStore().load_presets()
        self.preset_table.setRowCount(0)
        for name, p in sorted(presets.items()):
            r = self.preset_table.rowCount()
            self.preset_table.insertRow(r)
            self.preset_table.setItem(r, 0, QTableWidgetItem(name))
            self.preset_table.setItem(r, 1, QTableWidgetItem(p.get('page', '')))
            self.preset_table.setItem(r, 2, QTableWidgetItem(p.get('op') or '—'))
            self.preset_table.setItem(r, 3, QTableWidgetItem(p.get('time', '')))

    def _del_preset(self):
        r = self.preset_table.currentRow()
        if r < 0:
            QMessageBox.information(self, self.main.APP_NAME,
                                    '请先选择要删除的方案')
            return
        name = self.preset_table.item(r, 0).text()
        ret = QMessageBox.question(
            self, self.main.APP_NAME,
            f'确定删除参数方案「{name}」吗？',
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
        if ret != QMessageBox.Yes:
            return
        ParamStore().delete_preset(name)
        self.refresh_presets()
        self.main.show_status('已删除方案: ' + name)

    def _export_presets(self):
        out, _ = QFileDialog.getSaveFileName(self, '导出全部方案',
                                             'qingyan_presets.json',
                                             'JSON (*.json)')
        if out:
            n = ParamStore().export_presets(out)
            QMessageBox.information(self, self.main.APP_NAME,
                                    f'已导出 {n} 个方案:\n{out}')

    def _import_presets(self):
        f, _ = QFileDialog.getOpenFileName(self, '导入方案', '', 'JSON (*.json)')
        if f:
            n = ParamStore().import_presets(f)
            self.refresh_presets()
            QMessageBox.information(self, self.main.APP_NAME, f'已导入 {n} 个方案')
