# -*- coding: utf-8 -*-
"""青雁批量工具箱 v3 — 主窗口与程序入口。

架构: 首页(功能网格导航) + 左侧功能树 + 中央堆叠页 + 底部任务条。
v3 新增: 亮/暗主题 + 强调色 + 字号缩放(全局设置可切换)、ETA/速度显示、
任务取消按钮、Ctrl+Enter 执行。
"""
from __future__ import annotations

import os
import sys
import traceback

from PySide6.QtCore import QPoint, QPointF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QGuiApplication, QIcon, QKeySequence, QPainter, QShortcut
from PySide6.QtWidgets import (QApplication, QFrame, QGridLayout, QHBoxLayout,
                               QLabel, QListWidget, QListWidgetItem, QMainWindow,
                               QMessageBox, QProgressBar, QPushButton,
                               QStackedWidget, QStyle, QStyleFactory,
                               QStyledItemDelegate,
                               QVBoxLayout, QWidget)

from app import icons, motion, win32_dwm
from app.theme import Theme
from app.toast import ToastHost
from engine.store import ParamStore, data_dir

APP_NAME = '青雁批量工具箱'
APP_VERSION = '5.13.0'


class NavGroupDelegate(QStyledItemDelegate):
    """Render clean Porcelain Atelier section headers, 3px celadon active strip, and icon rail."""

    _HEADERS = {
        1: '文档与媒体',
        7: '整理与批处理',
        15: '记录与流程',
        19: '系统',
        22: '智能助手',
    }
    _BAND = 24

    def __init__(self, parent=None):
        super().__init__(parent)
        self.collapsed = False
        self.accent = '#0F6B6B'
        self.accent_bright = '#0F6B6B'
        self.accent_soft = '#E4F2F0'
        self.ink = '#141C1B'
        self.muted = '#5E6D6A'
        self.hover_bg = '#E2E7E4'
        self.line = '#DCE2DE'

    def sizeHint(self, option, index):
        sz = super().sizeHint(option, index)
        if self.collapsed:
            return QSize(48, 38)
        row_h = max(34, sz.height() + 4)
        if index.row() in self._HEADERS:
            return QSize(sz.width(), row_h + self._BAND)
        return QSize(sz.width(), row_h)

    def paint(self, painter, option, index):
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        selected = bool(option.state & QStyle.State_Selected)
        hovered = bool(option.state & QStyle.State_MouseOver)

        if self.collapsed:
            r = option.rect.adjusted(5, 2, -5, -2)
            if selected:
                painter.setPen(Qt.NoPen)
                painter.setBrush(QColor(self.accent_soft))
                painter.drawRoundedRect(r, 10, 10)
                painter.setBrush(QColor(self.accent))
                painter.drawRoundedRect(r.left() + 2, r.center().y() - 9, 3, 18, 1.5, 1.5)
            elif hovered:
                painter.setPen(Qt.NoPen)
                painter.setBrush(QColor(self.hover_bg))
                painter.drawRoundedRect(r, 10, 10)
            icon = index.data(Qt.DecorationRole)
            if isinstance(icon, QIcon) and not icon.isNull():
                pm = icon.pixmap(20, 20)
                lw = pm.width() / max(1.0, pm.devicePixelRatio())
                lh = pm.height() / max(1.0, pm.devicePixelRatio())
                x = r.left() + (r.width() - lw) / 2.0
                y = r.top() + (r.height() - lh) / 2.0
                painter.drawPixmap(QPointF(x, y), pm)
            painter.restore()
            return

        title = self._HEADERS.get(index.row())
        band = self._BAND if title else 0
        if title:
            top_rect = option.rect.adjusted(0, 0, 0, -(option.rect.height() - band))
            if index.row() > 1:
                painter.setPen(QColor(self.line))
                y = top_rect.top() + 5
                painter.drawLine(top_rect.left() + 10, y, top_rect.right() - 10, y)
            hfont = QFont(option.font)
            hfont.setPixelSize(11)
            hfont.setWeight(QFont.DemiBold)
            painter.setFont(hfont)
            painter.setPen(QColor(self.muted))
            painter.drawText(top_rect.adjusted(10, 6, -8, 0), Qt.AlignLeft | Qt.AlignVCenter, title)

        r = option.rect.adjusted(3, band + 1, -3, -1)
        if selected:
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(self.accent_soft))
            painter.drawRoundedRect(r, 10, 10)
            painter.setBrush(QColor(self.accent))
            painter.drawRoundedRect(r.left() + 3, r.center().y() - 9, 3, 18, 1.5, 1.5)
        elif hovered:
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(self.hover_bg))
            painter.drawRoundedRect(r, 10, 10)

        icon = index.data(Qt.DecorationRole)
        if isinstance(icon, QIcon) and not icon.isNull():
            pm = icon.pixmap(18, 18)
            lh = pm.height() / max(1.0, pm.devicePixelRatio())
            painter.drawPixmap(QPointF(r.left() + 13, r.center().y() - lh / 2.0), pm)

        tfont = QFont(option.font)
        tfont.setWeight(QFont.DemiBold if selected else QFont.Normal)
        painter.setFont(tfont)
        painter.setPen(QColor(self.accent_bright if selected else self.ink))
        txt_rect = r.adjusted(38, 0, -8, 0)
        elided = painter.fontMetrics().elidedText(str(index.data(Qt.DisplayRole) or ''), Qt.ElideRight, txt_rect.width())
        painter.drawText(txt_rect, Qt.AlignLeft | Qt.AlignVCenter, elided)
        painter.restore()


def _icon_path():
    """图标资源路径: 打包后随 _internal 分发, 源码运行用 icon/ 目录。"""
    base = getattr(sys, '_MEIPASS', None)
    cands = []
    if base:
        cands.append(os.path.join(base, 'icon.ico'))
    cands.append(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                              '..', 'icon.ico'))
    for c in cands:
        if c and os.path.exists(c):
            return os.path.abspath(c)
    return None


class MainWindow(QMainWindow):
    APP_NAME = APP_NAME
    APP_VERSION = APP_VERSION

    def __init__(self):
        super().__init__()
        store = ParamStore()
        self.store = store
        th = store.get_theme()
        self.theme = Theme(th.get('mode', 'light'), th.get('accent', '#0F6B6B'),
                           th.get('font_scale', 1.0))
        self.records_dirty = False
        self.home_recent_dirty = False
        self.trash_dirty = False
        self.presets_dirty = False
        self.pipelines_dirty = False
        self._bg_watcher = None
        self._bg_watch_dir = ''
        self._bg_watch_pipeline = ''
        self._bg_watch_log: list[str] = []

        self.APP_DATA_DIR = data_dir()
        self.RECORDS_DIR = os.path.join(self.APP_DATA_DIR, 'records')
        self.TRASH_DIR = os.path.join(self.APP_DATA_DIR, 'trash')
        self.UNDO_MANIFEST = os.path.join(self.APP_DATA_DIR, 'last_undo.json')

        self.setWindowTitle(f'{APP_NAME} v{APP_VERSION} — 免费 · 离线 · 本地')
        self.resize(1380, 900)
        self.setMinimumSize(980, 640)
        _ic = _icon_path()
        if _ic:
            self.setWindowIcon(QIcon(_ic))

        self._page_defs = self._default_page_titles()
        self.page_index_by_title = {}
        self.feature_page_map = {}
        self.pages = []
        self._sidebar_collapsed = False

        central = QWidget()
        central.setObjectName("workspace")
        self.setCentralWidget(central)
        v = QVBoxLayout(central)
        v.setContentsMargins(0, 0, 0, 0)
        v.setSpacing(0)

        # ------------------------------------------------------------- 头部（56px 轻盈顶栏）
        header = QFrame()
        header.setObjectName("appHeader")
        header.setFixedHeight(56)
        hv = QHBoxLayout(header)
        hv.setContentsMargins(14, 10, 18, 10)
        hv.setSpacing(10)
        self.sidebar_toggle_btn = QPushButton('')
        self.sidebar_toggle_btn.setObjectName('sidebarToggleBtn')
        self.sidebar_toggle_btn.setProperty('iconBtn', True)
        self.sidebar_toggle_btn.setCursor(Qt.PointingHandCursor)
        self.sidebar_toggle_btn.setToolTip('收起 / 展开左侧导航栏')
        self.sidebar_toggle_btn.clicked.connect(lambda: self.toggle_sidebar())
        hv.addWidget(self.sidebar_toggle_btn)

        ver_short = '.'.join(APP_VERSION.split('.')[:2])
        self.logo_btn = QPushButton(f'青雁  v{ver_short}')
        self.logo_btn.setObjectName('brand')
        self.logo_btn.setCursor(Qt.PointingHandCursor)
        self.logo_btn.clicked.connect(lambda: self.goto_page(0))
        hv.addWidget(self.logo_btn)
        hv.addStretch(1)
        self.header_search_btn = QPushButton('搜索全部工具、页面或命令…   Ctrl+K')
        self.header_search_btn.setObjectName('headerSearchBtn')
        self.header_search_btn.setMinimumWidth(360)
        self.header_search_btn.setCursor(Qt.PointingHandCursor)
        self.header_search_btn.setToolTip('打开全局命令面板 (Ctrl+K)')
        self.header_search_btn.clicked.connect(self.open_command_palette)
        hv.addWidget(self.header_search_btn)
        hv.addStretch(1)
        backup_button = QPushButton("备份管理")
        backup_button.setObjectName("manageBackups")
        backup_button.setProperty('headerBtn', True)
        backup_button.setCursor(Qt.PointingHandCursor)
        backup_button.clicked.connect(self.manage_backups)
        self.backup_button = backup_button
        hv.addWidget(backup_button)
        adv_button = QPushButton("扩展工具")
        adv_button.setObjectName("openAdvancedTools")
        adv_button.setProperty('headerBtn', True)
        adv_button.setCursor(Qt.PointingHandCursor)
        adv_button.setToolTip("打开高级扩展工具（对账合并、证照拼版、发票台账、印章增强、监控目录、批量套打）")
        adv_button.clicked.connect(self.open_advanced_tools)
        self.advanced_tools_button = adv_button
        hv.addWidget(adv_button)
        update_button = QPushButton("检查更新")
        update_button.setObjectName("checkUpdatesBtn")
        update_button.setProperty('headerBtn', True)
        update_button.setCursor(Qt.PointingHandCursor)
        update_button.setToolTip("检查 GitHub 新版本（自动选择直连或国内公益加速代理）")
        update_button.clicked.connect(self.check_updates)
        self.update_button = update_button
        hv.addWidget(update_button)
        self.theme_toggle_btn = QPushButton('')
        self.theme_toggle_btn.setObjectName('themeToggleBtn')
        self.theme_toggle_btn.setProperty('iconBtn', True)
        self.theme_toggle_btn.setCursor(Qt.PointingHandCursor)
        self.theme_toggle_btn.clicked.connect(self.toggle_theme_mode)
        hv.addWidget(self.theme_toggle_btn)
        v.addWidget(header)

        # ------------------------------------------------------------- 主体（浅青瓷双区侧栏 + 内容区）
        body = QHBoxLayout()
        body.setSpacing(0)
        body.setContentsMargins(0, 0, 0, 0)

        rail = QFrame()
        rail.setObjectName('sidebarRail')
        rail.setFixedWidth(224)
        self._sidebar_rail = rail
        rv = QVBoxLayout(rail)
        rv.setContentsMargins(6, 12, 4, 8)
        rv.setSpacing(8)

        self._pinned_box = QWidget()
        pv = QVBoxLayout(self._pinned_box)
        pv.setContentsMargins(2, 0, 2, 2)
        pv.setSpacing(6)
        self._pinned_header = QLabel('快捷工坊')
        self._pinned_header.setProperty('role', 'navHeader')
        pv.addWidget(self._pinned_header)
        dock_grid = QGridLayout()
        dock_grid.setContentsMargins(2, 0, 2, 0)
        dock_grid.setSpacing(6)
        self._pinned_defs = (
            (22, 'AI 工作台', 'ai'),
            (18, '统一替换', 'unified'),
            (10, '格式转换', 'convert'),
            (17, '流水线', 'pipeline'),
        )
        self._pinned_btns: dict[int, QPushButton] = {}
        for i, (p_idx, p_label, p_icon) in enumerate(self._pinned_defs):
            pb = QPushButton(p_label)
            pb.setObjectName(f'pinnedNav_{p_idx}')
            pb.setProperty('quickDock', True)
            pb.setCheckable(True)
            pb.setCursor(Qt.PointingHandCursor)
            pb.setToolTip(p_label)
            pb.clicked.connect(lambda _=False, target=p_idx: self.goto_page(target))
            dock_grid.addWidget(pb, i // 2, i % 2)
            self._pinned_btns[p_idx] = pb
        pv.addLayout(dock_grid)
        rv.addWidget(self._pinned_box)

        sdiv = QFrame()
        sdiv.setObjectName('sidebarDivider')
        self._sidebar_divider = sdiv
        rv.addWidget(sdiv)

        self.nav = QListWidget()
        self.nav.setFixedWidth(216)
        self._nav_delegate = NavGroupDelegate(self.nav)
        self.nav.setItemDelegate(self._nav_delegate)
        rv.addWidget(self.nav, 1)
        body.addWidget(rail)

        self.stack = QStackedWidget()
        body.addWidget(self.stack, 1)
        v.addLayout(body, 1)

        # 构建页面
        from app.pages.ai_page import AiWorkbenchPage
        from app.pages.unified_page import UnifiedPage
        from app.pages.convert_page import ConvertPage
        from app.pages.feature_pages import (ExcelPage, FilesPage, ImagePage,
                                             PdfPage, PptPage, RenamePage,
                                             TemplatePage, TextPage, WordPage)
        from app.pages.print_page import PrintPage
        from app.pages.special_pages import (AboutPage, HelpPage, HomePage,
                                             MergePage, OfficeTemplatesPage,
                                             PipelinePage, RecordsPage,
                                             SettingsPage, ToolsPage,
                                             TrashPage)
        cls_map = {
            '首页': None,
            'Word 工具': WordPage, 'Excel 工具': ExcelPage, 'PPT 工具': PptPage,
            'PDF 工具': PdfPage, '文本工具': TextPage, '图片工具': ImagePage,
            '重命名工具': RenamePage, '文件整理工具': FilesPage,
            '批量打印': PrintPage, '格式转换': ConvertPage,
            '模板批量生成': TemplatePage, '办公模板库': OfficeTemplatesPage,
            '合并与拆分': MergePage, '辅助工具': ToolsPage,
            '任务台账': RecordsPage, '回收站': TrashPage,
            '任务流水线': PipelinePage, '统一替换': UnifiedPage, '帮助中心': HelpPage,
            '全局设置': SettingsPage, '关于': AboutPage,
            'AI 智能工作台': AiWorkbenchPage,
        }
        self._page_defs = [(title, cls_map.get(title)) for title, _ in
                           self._default_page_titles()]
        for name, cls in self._page_defs:
            if cls is None:
                continue
            page = cls(self)
            self.pages.append(page)
            self.stack.addWidget(page)
        # 首页插入最前
        home = HomePage(self)
        self.pages.insert(0, home)
        self.stack.insertWidget(0, home)

        for i, (name, _cls) in enumerate(self._page_defs):
            self.page_index_by_title[name] = i
            it = QListWidgetItem(name)
            it.setToolTip(name)
            it.setIcon(icons.get_icon(icons.NAV_ICONS.get(name, 'star'),
                                      20, self.theme.INK))
            self.nav.addItem(it)
        self.nav.currentRowChanged.connect(self._on_nav_changed)
        self.nav.setCurrentRow(0)

        # ------------------------------------------------------------- 底部
        bottom = QFrame()
        bottom.setObjectName("taskFooter")
        bv = QHBoxLayout(bottom)
        bv.setContentsMargins(18, 8, 18, 8)
        bv.setSpacing(8)
        self.status_icon = QLabel()
        self.status_icon.setFixedSize(16, 16)
        self.status_icon.setPixmap(
            icons.get_icon_pixmap('status_ok', 14, self.theme.OKC))
        self.status_label = QLabel('就绪 · 选择工具开始处理')
        self.status_label.setObjectName('globalStatus')
        self.status_label.setProperty('role', 'muted')
        self.progress = QProgressBar()
        self.progress.setVisible(False)
        self.progress.setFixedWidth(300)
        self.progress.setMaximumHeight(12)
        self.progress_label = QLabel('')
        self.progress_label.setProperty('role', 'muted')
        self.cancel_btn = QPushButton('取消任务')
        self.cancel_btn.setVisible(False)
        self.cancel_btn.clicked.connect(self._cancel_current)
        self.watch_status_btn = QPushButton('')
        self.watch_status_btn.setObjectName('footerWatchStatusBtn')
        self.watch_status_btn.setProperty('chip', True)
        self.watch_status_btn.setCursor(Qt.PointingHandCursor)
        self.watch_status_btn.setVisible(False)
        self.watch_status_btn.clicked.connect(lambda: self.open_advanced_tools(4))
        bv.addWidget(self.status_icon)
        bv.addWidget(self.status_label, 1)
        bv.addWidget(self.watch_status_btn)
        bv.addWidget(self.progress)
        bv.addWidget(self.progress_label)
        bv.addWidget(self.cancel_btn)
        v.addWidget(bottom)

        self._setup_shortcuts()
        app_inst = QApplication.instance()
        if (app_inst is not None and sys.platform == 'win32'
                and os.environ.get('QT_QPA_PLATFORM', '').lower() != 'offscreen'):
            flt = getattr(app_inst, '_qy_chrome_filter', None)
            if flt is None:
                flt = win32_dwm.WindowChromeFilter(self)
                app_inst._qy_chrome_filter = flt
                app_inst.installEventFilter(flt)
            else:
                flt._main = self
            self._chrome_filter = flt
        self._toast = ToastHost(self)
        self._apply_theme_hooks()
        win32_dwm.apply_window_chrome(self, self.theme.mode == 'dark')

        self._start_maximized = False
        # 恢复窗口状态
        try:
            ui = store.load_ui()
            self._start_maximized = bool(ui.get('maximized', False))
            size = ui.get('size')
            pos = ui.get('pos')
            w = int(size[0]) if isinstance(size, list) and len(size) == 2 else self.width()
            h = int(size[1]) if isinstance(size, list) and len(size) == 2 else self.height()
            if isinstance(pos, list) and len(pos) == 2:
                x, y, w, h = _clamp_window_geometry(int(pos[0]), int(pos[1]), w, h)
                self.resize(w, h)
                self.move(x, y)
            elif isinstance(size, list) and len(size) == 2:
                _cx, _cy, cw, ch = _clamp_window_geometry(self.x(), self.y(), w, h)
                self.resize(cw, ch)
            last = ui.get('last_page')
            startup = ui.get('startup_page', '首页')
            target = startup if startup in self.page_index_by_title else last
            if target and target in self.page_index_by_title:
                self.nav.setCurrentRow(self.page_index_by_title[target])
            if ui.get('sidebar_collapsed'):
                self.toggle_sidebar(True)
        except Exception:
            pass
        # The homepage provides onboarding without an interrupting first-run dialog.

    def manage_backups(self):
        from app.backup_dialog import BackupDialog
        if getattr(self, "_task_running", False):
            QMessageBox.information(self, "任务进行中", "请等待当前任务完成后管理备份。")
            return
        try:
            BackupDialog(self).exec()
        except Exception as exc:
            QMessageBox.warning(self, "备份管理", str(exc))

    # ------------------------------------------------------------- 页面定义
    @staticmethod
    def _default_page_titles():
        return (('首页', None), ('Word 工具', None), ('Excel 工具', None),
                ('PPT 工具', None), ('PDF 工具', None), ('文本工具', None),
                ('图片工具', None), ('重命名工具', None),
                ('文件整理工具', None), ('批量打印', None), ('格式转换', None),
                ('模板批量生成', None),
                ('办公模板库', None), ('合并与拆分', None),
                ('辅助工具', None), ('任务台账', None), ('回收站', None),
                ('任务流水线', None), ('统一替换', None), ('帮助中心', None),
                ('全局设置', None), ('关于', None), ('AI 智能工作台', None))

    # ------------------------------------------------------------- 主题
    def apply_theme(self, mode: str, accent: str, scale: float):
        self.theme = Theme(mode, accent, scale)
        ParamStore().set_theme(mode=mode, accent=accent, font_scale=scale)
        self._apply_theme_hooks()

    def toggle_theme_mode(self):
        new_mode = 'light' if self.theme.mode == 'dark' else 'dark'
        self.apply_theme(new_mode, self.theme.accent, self.theme.font_scale)
        msg = '已切换为深色主题' if new_mode == 'dark' else '已切换为浅色主题'
        self.show_status(msg)
        self.show_toast(msg, tone='info')

    def toggle_sidebar(self, collapsed=None):
        if collapsed is None:
            collapsed = not getattr(self, '_sidebar_collapsed', False)
        self._sidebar_collapsed = bool(collapsed)
        if hasattr(self, '_nav_delegate'):
            self._nav_delegate.collapsed = self._sidebar_collapsed
        if hasattr(self, '_pinned_box'):
            self._pinned_box.setVisible(not self._sidebar_collapsed)
        if hasattr(self, '_sidebar_divider'):
            self._sidebar_divider.setVisible(not self._sidebar_collapsed)
        if hasattr(self, '_sidebar_rail'):
            motion.animate_fixed_width(self._sidebar_rail, 64 if self._sidebar_collapsed else 224)
        motion.animate_fixed_width(self.nav, 64 if self._sidebar_collapsed else 216)
        self.nav.setProperty('collapsed', self._sidebar_collapsed)
        from app.design import repolish
        repolish(self.nav)
        self.nav.doItemsLayout()
        try:
            self.store.save_ui({'sidebar_collapsed': self._sidebar_collapsed})
        except Exception:
            pass

    def open_advanced_tools(self, initial_tab: int = 0):
        from app.advanced_tools_dialog import AdvancedToolsDialog
        try:
            AdvancedToolsDialog(self, initial_tab=initial_tab).exec()
        except Exception as exc:
            QMessageBox.warning(self, "扩展工具", str(exc))

    def check_updates(self):
        from app.update_dialog import UpdateDialog
        try:
            UpdateDialog(self).exec()
        except Exception as exc:
            QMessageBox.warning(self, "检查更新", str(exc))

    def open_command_palette(self):
        from app.command_palette import CommandPaletteDialog
        CommandPaletteDialog(self).exec()

    def _sync_pinned_nav(self, idx: int):
        for p_idx, btn in getattr(self, '_pinned_btns', {}).items():
            btn.blockSignals(True)
            btn.setChecked(idx == p_idx)
            btn.blockSignals(False)

    def _refresh_pinned_icons(self):
        th = self.theme
        cur = self.nav.currentRow()
        for p_idx, _label, icon_name in getattr(self, '_pinned_defs', ()):
            btn = self._pinned_btns.get(p_idx)
            if btn is not None:
                color = th.ACCENT_BRIGHT if cur == p_idx else th.MUTED
                btn.setIcon(icons.get_icon(icon_name, 15, color))

    def _refresh_header_icons(self):
        ink = self.theme.INK
        muted = self.theme.MUTED
        if hasattr(self, 'sidebar_toggle_btn'):
            self.sidebar_toggle_btn.setIcon(icons.get_icon('sidebar', 18, ink))
        if hasattr(self, 'logo_btn'):
            self.logo_btn.setIcon(icons.get_icon('brand', 20, self.theme.ACCENT_BRIGHT))
        if hasattr(self, 'header_search_btn'):
            self.header_search_btn.setIcon(icons.get_icon('search', 15, muted))
        if hasattr(self, 'backup_button'):
            self.backup_button.setIcon(icons.get_icon('backup', 15, muted))
        if hasattr(self, 'advanced_tools_button'):
            self.advanced_tools_button.setIcon(icons.get_icon('tools', 15, muted))
        if hasattr(self, 'update_button'):
            self.update_button.setIcon(icons.get_icon('refresh', 15, muted))
        if hasattr(self, 'theme_toggle_btn'):
            dark = self.theme.mode == 'dark'
            self.theme_toggle_btn.setIcon(
                icons.get_icon('sun' if dark else 'moon', 18, ink))
            self.theme_toggle_btn.setToolTip(
                '切换到浅色主题' if dark else '切换到深色主题')
        if hasattr(self, 'status_icon'):
            running = bool(getattr(self, '_task_running', False))
            self.status_icon.setPixmap(icons.get_icon_pixmap(
                'clock' if running else 'status_ok', 14,
                self.theme.ACCENT_BRIGHT if running else self.theme.OKC))

    def _apply_theme_hooks(self):
        if hasattr(self, '_nav_delegate'):
            t = self.theme
            self._nav_delegate.accent = t.ACCENT
            self._nav_delegate.accent_bright = t.ACCENT_BRIGHT
            self._nav_delegate.accent_soft = t.ACCENT_SOFT
            self._nav_delegate.ink = t.INK
            self._nav_delegate.muted = t.MUTED
            self._nav_delegate.hover_bg = t.c.get('SIDEBAR_HOVER', t.c['HOVER'])
            self._nav_delegate.line = t.LINE
        from app.design import apply_design
        apply_design(self)

    # ------------------------------------------------------------- 快捷键
    def _setup_shortcuts(self):
        sc = QShortcut(QKeySequence('Ctrl+K'), self)
        sc.activated.connect(self.open_command_palette)
        sc = QShortcut(QKeySequence('Ctrl+F'), self)
        sc.activated.connect(self._focus_search)
        for i in range(10):
            key = str((i + 1) % 10)
            sc = QShortcut(QKeySequence('Ctrl+' + key), self)
            sc.activated.connect(
                lambda _=False, idx=i: self.goto_page(idx))
        sc = QShortcut(QKeySequence('F1'), self)
        sc.activated.connect(
            lambda: self.goto_page(self.page_index_by_title.get('帮助中心', 0)))
        sc = QShortcut(QKeySequence('Ctrl+L'), self)
        sc.activated.connect(
            lambda: self.goto_page(self.page_index_by_title.get('任务台账', 0)))
        for seq in ('Ctrl+Return', 'Ctrl+Enter'):
            sc = QShortcut(QKeySequence(seq), self)
            sc.activated.connect(self._trigger_current_run)

    def _trigger_current_run(self):
        if getattr(self, '_task_running', False):
            return
        page = self.stack.currentWidget()
        if page is None:
            return
        from app.pages.base import FunctionPage
        if isinstance(page, FunctionPage):
            if page.run_btn.isEnabled():
                page.do_run()
        elif getattr(page, 'kind', '') == 'unified':
            if page.run_btn.isEnabled():
                page.run_task()
            elif page.preview_btn.isEnabled():
                page.preview()
        elif getattr(page, 'kind', '') == 'ai':
            if page.run_btn.isEnabled():
                page.do_run()
        elif getattr(page, 'title', '') == '合并与拆分' and hasattr(page, 'do_merge'):
            page.do_merge()

    def _focus_search(self):
        self.goto_page(0)
        home = self.pages[0]
        if hasattr(home, 'search_edit'):
            home.search_edit.setFocus()
            home.search_edit.selectAll()

    # ------------------------------------------------------------- 导航
    def goto_page(self, idx):
        if 0 <= idx < self.nav.count():
            self.nav.setCurrentRow(idx)
            title = self.nav.item(idx).text()
            page = self.pages[idx]
            if title == '任务台账':
                if hasattr(page, 'refresh'):
                    page.refresh()
                self.records_dirty = False
            elif title == '回收站':
                if hasattr(page, 'refresh'):
                    page.refresh()
            elif title == '全局设置':
                if not getattr(page, '_presets_loaded', True) and hasattr(page, 'refresh_presets'):
                    page.refresh_presets()

    def goto_feature(self, target_page, op_name):
        idx = self.page_index_by_title.get(target_page)
        if idx is None:
            self.show_status('未找到页面: ' + str(target_page))
            return
        self.nav.setCurrentRow(idx)
        page = self.pages[idx]
        if op_name:
            combo = page._op_widget() if hasattr(page, '_op_widget') else None
            if combo is not None:
                pos = combo.findText(op_name)
                if pos >= 0:
                    combo.setCurrentIndex(pos)
                    self.show_status(
                        f'已定位: {target_page} → 当前操作「{op_name}」, '
                        '其余操作已隐藏(可用上方「操作」下拉切回)')
                    return
        self.show_status('已定位: ' + target_page)

    # ------------------------------------------------------------- 任务条
    def set_running(self, running: bool, title: str = ''):
        self._task_running = running
        self.progress.setVisible(running)
        self.progress.setRange(0, 0)
        self.cancel_btn.setVisible(running)
        self._cancel_target = None
        if hasattr(self, 'status_icon'):
            self.status_icon.setPixmap(icons.get_icon_pixmap(
                'clock' if running else 'status_ok', 14,
                self.theme.ACCENT_BRIGHT if running else self.theme.OKC))
        if running:
            self.status_label.setText(f'正在执行: {title} …')
            self.progress_label.setText('')
        else:
            self.progress_label.setText('')

    def on_progress(self, done, total, name, elapsed):
        if total > 0 and elapsed > 0:
            self.progress.setRange(0, 100)
            motion.animate_progress(self.progress, round(done * 100 / total), duration=120)
            eta = elapsed / done * (total - done) if done else 0
            speed = done / elapsed * 60
            self.progress_label.setText(
                f'{done}/{total}  {name[:24]}  '
                f'速度 {speed:.0f} 个/分  预计剩余 {eta:.0f}s')
        else:
            self.progress_label.setText(f'{done}/{total}')

    def _cancel_current(self):
        for p in self.pages:
            if getattr(p, '_pipeline_active', False):
                from app.pipeline import cancel
                cancel(p)
            w = getattr(p, 'worker', None)
            if w is not None and w.isRunning():
                w.cancel()
                self.show_status('正在取消…')

    def show_toast(self, text: str, tone: str = 'info', duration: int = 2400):
        if hasattr(self, '_toast') and self._toast is not None:
            self._toast.show_message(text, tone=tone, duration_ms=duration, theme=self.theme)

    def goto_with_files(self, target_page: str, op_name, paths: list):
        clean = [p for p in (paths or []) if os.path.exists(p)]
        if op_name:
            self.goto_feature(target_page, op_name)
        else:
            idx = self.page_index_by_title.get(target_page)
            if idx is None:
                self.show_status('未找到页面: ' + str(target_page))
                return
            self.goto_page(idx)
        idx = self.page_index_by_title.get(target_page)
        if idx is None or not clean:
            return
        page = self.pages[idx]
        if hasattr(page, 'file_edit'):
            val = clean[0] if (len(clean) == 1 and os.path.isdir(clean[0])) else '||'.join(clean)
            page.file_edit.setText(val)
        elif hasattr(page, 'root_edit'):
            dirs = [p for p in clean if os.path.isdir(p)]
            folder = dirs[0] if dirs else os.path.dirname(os.path.abspath(clean[0]))
            page.root_edit.setText(folder)
        elif hasattr(page, 'listw'):
            files = [p for p in clean if os.path.isfile(p)]
            if files:
                page.listw.clear()
                for f in files:
                    page.listw.addItem(f)
        self.show_toast(f'已带入 {len(clean)} 项到「{target_page}」', tone='ok')

    def handle_external_paths(self, paths: list[str]) -> int:
        clean = [p for p in (paths or ()) if p and os.path.exists(p)]
        if not clean:
            return 0
        self.goto_page(0)
        home = self.pages[0]
        from app.home_workspace import show_triage
        show_triage(home, clean)
        self.show_toast(f'已从命令行/右键菜单导入 {len(clean)} 项，请选择处理方式', tone='info')
        return len(clean)

    def show_status(self, text):
        self.status_label.setText(text)

    def start_background_watch(self, watch_dir: str, extensions: list[str],
                               pipeline_name: str = '', on_detect=None):
        from engine import watch_folder
        self.stop_background_watch()

        def _handle(path: str):
            self._bg_watch_log.append(f'检测到稳定新文件：{path}')
            if len(self._bg_watch_log) > 200:
                self._bg_watch_log = self._bg_watch_log[-200:]
            if on_detect is not None:
                try:
                    on_detect(path)
                except Exception:
                    pass
            if pipeline_name:
                try:
                    from app.cli import run_headless_pipeline
                    run_headless_pipeline(pipeline_name, [path])
                    self._bg_watch_log.append(f'已自动触发流水线「{pipeline_name}」：{os.path.basename(path)}')
                except Exception as exc:
                    self._bg_watch_log.append(f'自动触发流水线失败：{exc}')

        svc = watch_folder.WatchFolderService(watch_dir, _handle, poll_interval_sec=2.0, extensions=extensions)
        svc.start()
        self._bg_watcher = svc
        self._bg_watch_dir = watch_dir
        self._bg_watch_pipeline = pipeline_name
        self._sync_watch_pill()
        return svc

    def stop_background_watch(self):
        svc = getattr(self, '_bg_watcher', None)
        self._bg_watcher = None
        self._bg_watch_dir = ''
        if svc is not None:
            try:
                svc.stop()
            except Exception:
                pass
        self._sync_watch_pill()

    def _sync_watch_pill(self):
        if not hasattr(self, 'watch_status_btn'):
            return
        if getattr(self, '_bg_watcher', None) is not None and self._bg_watch_dir:
            name = os.path.basename(self._bg_watch_dir.rstrip('\\/')) or self._bg_watch_dir
            self.watch_status_btn.setText(f'监控中：{name}')
            self.watch_status_btn.setToolTip(f'后台监控：{self._bg_watch_dir}（点击查看或停止）')
            self.watch_status_btn.setVisible(True)
        else:
            self.watch_status_btn.setVisible(False)

    def open_path(self, path):
        from app.ui_utils import open_local_path
        open_local_path(path, parent=self, app_name=APP_NAME)

    # ------------------------------------------------------------- 欢迎
    def _maybe_welcome(self):
        if os.environ.get('QT_QPA_PLATFORM') == 'offscreen':
            return  # 自动化测试环境跳过
        try:
            ui = self.store.load_ui()
            if ui.get('welcomed_v3'):
                return
            self.store.save_ui({'welcomed_v3': True})
        except Exception:
            return
        from PySide6.QtWidgets import QDialog, QFrame
        from app.design import PageHeader
        dlg = QDialog(self)
        dlg.setWindowTitle(f'欢迎使用 {APP_NAME} v{APP_VERSION}')
        dlg.setFixedSize(560, 470)
        v = QVBoxLayout(dlg)
        v.setContentsMargins(28, 24, 28, 22)
        v.setSpacing(14)
        hdr = PageHeader(f'欢迎使用 {APP_NAME}', 'brand',
                         f'v{APP_VERSION} · 完全免费 · 完全离线 · 数据不出本机',
                         self.theme)
        v.addWidget(hdr)

        line = QFrame()
        line.setObjectName('hairlineSep')
        v.addWidget(line)

        steps = (
            ('1', '首页点一个功能（或按 Ctrl+K 搜索）',
             '210 项批处理与 AI 能力按分类整理；点击星标可加入收藏'),
            ('2', '把文件拖进窗口，或点「添加文件 / 添加文件夹」',
             '可展开文件清单核对，支持扩展名/大小/日期过滤'),
            ('3', '点「开始处理」看结果',
             '参数只显示当前操作需要的部分，改错随时撤销，删除进回收站可恢复'),
        )
        for num, title, desc in steps:
            row = QHBoxLayout()
            badge = QLabel(num)
            # 居中要用 Qt 的 alignment 属性, 不能写进 QSS:
            # 'qproperty-alignment' 不是合法样式项(只会刷 "Unknown property" 警告)
            badge.setAlignment(Qt.AlignCenter)
            badge.setStyleSheet(
                f'background:{self.theme.ACCENT};color:white;border-radius:14px;'
                'min-width:28px;max-width:28px;min-height:28px;max-height:28px;'
                'font-weight:700;font-size:15px;')
            row.addWidget(badge)
            txt = QLabel(f'<b>{title}</b><br>'
                         f'<span style="color:{self.theme.MUTED};">{desc}</span>')
            txt.setWordWrap(True)
            row.addWidget(txt, 1)
            v.addLayout(row)

        tip = QLabel('提示：所有处理都在本机完成，不联网、不上传任何文件。')
        tip.setStyleSheet(
            f'color:{self.theme.MUTED};font-size:12px;padding:8px;'
            f'background:{self.theme.PAPER2};border-radius:8px;')
        v.addWidget(tip)
        v.addStretch(1)

        brow = QHBoxLayout()
        brow.addStretch(1)
        helpb = QPushButton('打开帮助中心')
        helpb.clicked.connect(
            lambda: (dlg.accept(),
                     self.goto_page(self.page_index_by_title.get('帮助中心', 0))))
        brow.addWidget(helpb)
        startb = QPushButton('开始使用')
        startb.setProperty('accent', True)
        startb.setStyleSheet(
            f'background:{self.theme.ACCENT};color:white;padding:8px 26px;'
            'font-weight:600;border:none;border-radius:9px;')
        startb.clicked.connect(dlg.accept)
        brow.addWidget(startb)
        v.addLayout(brow)
        motion.fade_in(dlg, duration=160, start_opacity=0.65)
        dlg.exec()

    def _on_nav_changed(self, idx: int):
        """切换左侧导航: 切页 + 柔和淡入 + 更新图标与常用高亮 + 按需刷新台账。"""
        from app.design import update_nav_icons
        self._sync_pinned_nav(idx)
        update_nav_icons(self)
        prev_idx = self.stack.currentIndex()
        self.stack.setCurrentIndex(idx)
        if idx < 0 or idx >= len(self.pages):
            return
        page = self.pages[idx]
        if prev_idx != idx and self.isVisible():
            motion.fade_in(page, duration=155, start_opacity=0.45)
        title = getattr(page, 'title', '')
        if title == '任务台账' and (self.records_dirty or not getattr(page, '_loaded', True)):
            try:
                page.refresh()
                self.records_dirty = False
                self.home_recent_dirty = True
            except Exception:
                pass
        elif title == '回收站' and (getattr(self, 'trash_dirty', False) or not getattr(page, '_loaded', True)):
            try:
                page.refresh()
                self.trash_dirty = False
            except Exception:
                pass
        elif title == '全局设置' and (getattr(self, 'presets_dirty', False) or not getattr(page, '_presets_loaded', True)):
            try:
                page.refresh_presets()
                self.presets_dirty = False
            except Exception:
                pass
        elif title == '任务流水线' and getattr(self, 'pipelines_dirty', False):
            try:
                if hasattr(page, '_reload_pipelines'):
                    page._reload_pipelines()
                self.pipelines_dirty = False
            except Exception:
                pass
        elif hasattr(page, 'refresh_recent') and (self.records_dirty or getattr(self, 'home_recent_dirty', False)):
            try:
                page.refresh_recent()
                self.home_recent_dirty = False
            except Exception:
                pass

    def closeEvent(self, event):
        if getattr(self, '_headless_cli', False):
            for p in self.pages:
                try:
                    if getattr(p, '_pipeline_active', False):
                        from app.pipeline import cancel
                        cancel(p)
                    w = getattr(p, 'worker', None)
                    if w is not None and w.isRunning():
                        w.cancel()
                        w.wait(1000)
                except Exception:
                    pass
            super().closeEvent(event)
            return
        # 先收尾正在跑的任务: 直接退出会让 QThread 在运行中被销毁
        # (Qt 报 "Destroyed while thread is still running" 并可能 abort),
        # 同时目标文件可能停在写了一半的状态。
        running = [p for p in self.pages
                   if getattr(p, '_pipeline_active', False) or
                   (getattr(p, 'worker', None) is not None and p.worker.isRunning())]
        if running:
            from PySide6.QtWidgets import QMessageBox
            r = QMessageBox.question(
                self, self.APP_NAME,
                f'还有 {len(running)} 个任务正在进行。\n'
                '现在退出会中断处理, 可能留下写了一半的文件。\n\n'
                '要先取消任务再退出吗?',
                QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
                QMessageBox.No)
            if r != QMessageBox.Yes:
                event.ignore()
                return
            if r == QMessageBox.Yes:
                for p in running:
                    try:
                        if getattr(p, '_pipeline_active', False):
                            from app.pipeline import cancel
                            cancel(p)
                        p.worker.cancel()
                    except Exception:
                        pass
                for p in running:
                    try:
                        if not p.worker.wait(300):
                            self.show_status("正在安全取消任务，处理结束后可关闭窗口。")
                            event.ignore()
                            return
                    except Exception:
                        pass
        from app.backup_dialog import allow_exit
        if not allow_exit(self):
            event.ignore()
            return
        self.stop_background_watch()
        try:
            is_max = bool(self.isMaximized())
            geom = self.normalGeometry() if is_max else None
            if geom is not None and geom.isValid() and geom.width() > 200 and geom.height() > 200:
                save_size = [geom.width(), geom.height()]
                save_pos = [geom.x(), geom.y()]
            else:
                save_size = [self.width(), self.height()]
                save_pos = [max(0, self.x()) if is_max else self.x(), max(0, self.y()) if is_max else self.y()]
            ui = {'size': save_size,
                  'pos': save_pos,
                  'maximized': is_max,
                  'sidebar_collapsed': bool(getattr(self, '_sidebar_collapsed', False)),
                  'last_page':
                      self.nav.item(self.nav.currentRow()).text()
                      if self.nav.currentRow() >= 0 else '首页'}
            # 记住每个功能页左右分栏的拖动宽度(v3)
            splitters = {}
            for p in self.pages:
                sp = getattr(p, '_splitter', None)
                if sp is not None:
                    try:
                        splitters[p.kind] = list(sp.sizes())
                    except Exception:
                        pass
            if splitters:
                ui['splitters'] = splitters
            self.store.save_ui(ui)
        except Exception:
            pass
        super().closeEvent(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, '_toast') and self._toast is not None and self._toast.isVisible():
            self._toast.reposition()


def _clamp_window_geometry(x: int, y: int, w: int, h: int) -> tuple[int, int, int, int]:
    """将恢复的窗口尺寸与坐标限制到当前可用屏幕工作区内，防止标题栏跑到屏幕外。"""
    scr = QGuiApplication.screenAt(QPoint(x + max(1, w) // 2, y + max(1, h) // 2))
    if scr is None:
        scr = QGuiApplication.primaryScreen()
    if scr is None:
        return max(0, x), max(0, y), max(980, w), max(640, h)
    avail = scr.availableGeometry()
    cw = max(980, min(int(w), max(980, avail.width())))
    ch = max(640, min(int(h), max(640, avail.height())))
    max_x = max(avail.left(), avail.left() + avail.width() - cw)
    max_y = max(avail.top(), avail.top() + avail.height() - ch)
    cx = max(avail.left(), min(int(x), max_x))
    cy = max(avail.top(), min(int(y), max_y))
    return cx, cy, cw, ch


def _focus_existing_instance() -> bool:
    """Windows 下重复启动时尝试唤醒并前置已有主窗口。"""
    if sys.platform != 'win32' or os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen':
        return False
    try:
        import ctypes
        import ctypes.wintypes as wt

        user32 = ctypes.windll.user32
        cur_pid = os.getpid()
        prefix = f'{APP_NAME} v'
        found = []
        enum_proc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)

        def _cb(hwnd, _lp):
            pid = wt.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value == cur_pid:
                return True
            ln = user32.GetWindowTextLengthW(hwnd)
            if ln <= len(prefix):
                return True
            buf = ctypes.create_unicode_buffer(ln + 1)
            user32.GetWindowTextW(hwnd, buf, ln + 1)
            if user32.IsWindowVisible(hwnd) and buf.value.startswith(prefix):
                found.append(hwnd)
                return False
            return True

        user32.EnumWindows(enum_proc(_cb), 0)
        if not found:
            return False
        hwnd = found[0]
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        else:
            user32.ShowWindow(hwnd, 5)  # SW_SHOW
        user32.SetForegroundWindow(hwnd)
        return True
    except Exception:
        return False


def _ipc_server_name() -> str:
    import hashlib
    h = hashlib.md5(os.path.normcase(os.path.abspath(data_dir())).encode('utf-8')).hexdigest()[:10]
    return f'QingYanToolbox_IPC_{h}'


def _send_paths_to_running_instance(paths: list[str] | None) -> bool:
    clean = [p for p in (paths or ()) if p and os.path.exists(p)]
    if not clean:
        return False
    try:
        import json
        from PySide6.QtNetwork import QLocalSocket
        sock = QLocalSocket()
        sock.connectToServer(_ipc_server_name())
        if not sock.waitForConnected(400):
            return False
        payload = json.dumps({'paths': clean}, ensure_ascii=False).encode('utf-8')
        sock.write(payload)
        sock.waitForBytesWritten(400)
        sock.disconnectFromServer()
        return True
    except Exception:
        return False


def _start_ipc_server(win):
    if os.environ.get('QT_QPA_PLATFORM', '').lower() == 'offscreen':
        return None
    try:
        import json
        from PySide6.QtNetwork import QLocalServer
        name = _ipc_server_name()
        QLocalServer.removeServer(name)
        srv = QLocalServer(win)

        def _on_conn():
            while srv.hasPendingConnections():
                sock = srv.nextPendingConnection()
                if sock is None:
                    continue
                sock.waitForReadyRead(300)
                raw = bytes(sock.readAll()).decode('utf-8', errors='replace')
                sock.disconnectFromServer()
                sock.deleteLater()
                if not raw:
                    continue
                try:
                    data = json.loads(raw)
                    paths = data.get('paths') if isinstance(data, dict) else None
                    if isinstance(paths, list) and paths:
                        win.handle_external_paths([str(p) for p in paths])
                        if win.isMinimized():
                            win.showNormal()
                        win.raise_()
                        win.activateWindow()
                except Exception:
                    pass

        srv.newConnection.connect(_on_conn)
        if not srv.listen(name):
            srv.deleteLater()
            return None
        return srv
    except Exception:
        return None


# ---------------------------------------------------------------- 单实例
def _acquire_single_instance(initial_paths: list[str] | None = None):
    """单实例锁: 防止重复启动叠出一堆窗口，并把右键传入的文件转交给已有实例。"""
    from PySide6.QtCore import QLockFile, QCoreApplication
    lock_path = os.path.join(data_dir(), 'app.lock')
    lock = QLockFile(lock_path)
    # 不设 setStaleLockTime(0): 那样 Qt 会认为锁永不过期, 上次异常退出留下的
    # 残锁会导致之后再也启动不了。默认 30s 陈旧判定能自动回收死进程留下的锁,
    # 同时活着的实例仍会被正确拦住。
    if not lock.tryLock(100):
        _send_paths_to_running_instance(initial_paths)
        _focus_existing_instance()
        # 已有实例在跑: 直接退出即可。
        # 注意不要用 QMessageBox 弹模态框 —— 此时还没有主窗口, 模态框会
        # 在事件循环里阻塞, 用户看不到就以为程序卡死; 无人值守场景
        # (双击多次) 也会把启动流程彻底卡住。改为写日志 + 立即退出。
        try:
            from datetime import datetime
            log_dir = os.path.join(data_dir(), 'logs')
            os.makedirs(log_dir, exist_ok=True)
            with open(os.path.join(log_dir, 'app.log'), 'a',
                      encoding='utf-8') as fh:
                fh.write(f'[{datetime.now():%Y-%m-%d %H:%M:%S}] '
                         '[INFO] 检测到已有实例在运行, 本次启动退出\n')
        except Exception:
            pass
        return None
    QCoreApplication.instance()  # 保持引用, 避免被 GC
    return lock


# ---------------------------------------------------------------- 日志/兜底
def _setup_logging():
    import logging
    import logging.handlers
    from PySide6.QtCore import qInstallMessageHandler, QtMsgType

    log_dir = os.path.join(data_dir(), 'logs')
    os.makedirs(log_dir, exist_ok=True)
    log_path = os.path.join(log_dir, 'app.log')

    root_log = logging.getLogger('qingyan')
    root_log.setLevel(logging.INFO)
    norm_target = os.path.normcase(os.path.abspath(log_path))
    has_handler = False
    for h in list(root_log.handlers):
        if getattr(h, '_qy_file_handler', False):
            if os.path.normcase(os.path.abspath(getattr(h, 'baseFilename', ''))) == norm_target:
                has_handler = True
            else:
                root_log.removeHandler(h)
                try:
                    h.close()
                except Exception:
                    pass
    if not has_handler:
        try:
            fh = logging.handlers.RotatingFileHandler(
                log_path,
                maxBytes=2 * 1024 * 1024,
                backupCount=3,
                encoding='utf-8',
                delay=True,
            )
            fh.setFormatter(logging.Formatter('[%(asctime)s] [%(levelname)s] %(name)s: %(message)s'))
            fh._qy_file_handler = True
            root_log.addHandler(fh)
        except OSError:
            pass

    qt_log = logging.getLogger('qingyan.qt')

    def handler(msg_type, ctx, message):
        lvl = {
            QtMsgType.QtDebugMsg: logging.DEBUG,
            QtMsgType.QtInfoMsg: logging.INFO,
            QtMsgType.QtWarningMsg: logging.WARNING,
            QtMsgType.QtCriticalMsg: logging.ERROR,
            QtMsgType.QtFatalMsg: logging.CRITICAL,
        }.get(msg_type, logging.INFO)
        qt_log.log(lvl, '%s', message)

    qInstallMessageHandler(handler)
    return log_path


def _excepthook(etype, value, tb):
    detail = ''.join(traceback.format_exception(etype, value, tb))
    try:
        log_dir = os.path.join(data_dir(), 'logs')
        os.makedirs(log_dir, exist_ok=True)
        from datetime import datetime
        with open(os.path.join(log_dir, 'crash.log'), 'a',
                  encoding='utf-8') as fh:
            fh.write('\n===== [' +
                     datetime.now().strftime('%Y-%m-%d %H:%M:%S') +
                     '] UNCAUGHT =====\n' + detail + '\n')
    except Exception:
        pass
    try:
        QMessageBox.critical(None, APP_NAME,
                             '遇到未预期的错误, 程序将尝试继续运行。\n\n'
                             '错误详情已写入日志目录 logs/crash.log。\n'
                             + type(value).__name__ + ': ' + str(value))
    except Exception:
        pass


def main(initial_paths: list[str] | None = None):
    log_path = _setup_logging()
    sys.excepthook = _excepthook

    # 高 DPI 策略必须在 QApplication 创建前设置, 否则无效。
    # Qt6 默认已启用 per-monitor DPI, 显式声明可避免在部分显卡驱动上
    # 出现窗口尺寸/DPI 缩放异常。
    from PySide6.QtCore import Qt
    QGuiApplication.setHighDpiScaleFactorRoundingPolicy(
        Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)

    app = QApplication(sys.argv)
    # 单实例: 重复启动时转发路径给已有实例并前置窗口, 不再叠出一堆窗口
    lock = _acquire_single_instance(initial_paths=initial_paths)
    if lock is None:
        return

    # setStyle 在找不到样式时返回 None, 直接设置会让后续 setStyleSheet 行为异常
    style = QStyleFactory.create('Fusion')
    if style is not None:
        app.setStyle(style)
    # 关闭不透明窗口: 某些远程桌面/虚拟机环境下, 合成器缺 alpha 通道会把
    # 窗口画成全黑
    try:
        app.setAttribute(Qt.ApplicationAttribute.AA_UseCompositor, False)
        app.setAttribute(Qt.ApplicationAttribute.AA_OpaquePaintEvent, False)
    except Exception:
        pass
    from PySide6.QtGui import QFontDatabase
    for font in ('msyh.ttc', 'msyhbd.ttc', 'segoeui.ttf'):
        fp = os.path.join(os.environ.get('WINDIR', r'C:\Windows'), 'Fonts', font)
        if os.path.isfile(fp):
            QFontDatabase.addApplicationFont(fp)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName('QingYan')
    app.setFont(QFont('Microsoft YaHei UI', 9))
    win = MainWindow()
    win._ipc_server = _start_ipc_server(win)
    if getattr(win, '_start_maximized', False):
        win.showMaximized()
    else:
        win.show()
    win.raise_()
    win.activateWindow()
    win.show_status('就绪 · 选择工具开始处理')
    win.status_label.setToolTip('运行日志：' + log_path)
    if initial_paths:
        win.handle_external_paths(initial_paths)
    rc = app.exec()
    try:
        lock.unlock()
    except Exception:
        pass
    sys.exit(rc)


if __name__ == '__main__':
    main()
