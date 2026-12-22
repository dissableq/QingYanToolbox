# -*- coding: utf-8 -*-
"""Porcelain & Ink Atelier organic home workspace with medallion quick cards & calm hierarchy."""
import os
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPainter, QPalette
from PySide6.QtWidgets import (QComboBox, QFrame, QGridLayout, QHBoxLayout,
                               QLabel, QLayout, QLineEdit, QMessageBox,
                               QPushButton, QScrollArea, QSizePolicy, QStyle,
                               QStyleOptionButton, QVBoxLayout, QWidget)

from app import icons, motion, search_utils
from app.home_registry import COMMON_ENTRIES
from app.layouts import WrapRow
from app.theme import _mix
from engine.store import Favorites, load_recent

_IMG_EXTS = {'.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tif', '.tiff', '.gif'}
_WORD_EXTS = {'.docx', '.docm', '.doc'}
_EXCEL_EXTS = {'.xlsx', '.xlsm', '.xls', '.csv'}
_PPT_EXTS = {'.pptx', '.pptm', '.ppt'}
_TEXT_EXTS = {'.txt', '.md', '.json', '.xml', '.html', '.htm', '.log', '.py', '.ini', '.yaml', '.yml'}


def suggest_triage_actions(paths: list) -> tuple[str, list]:
    """Recommend smart destination actions based on dropped file/folder types."""
    clean = [p for p in (paths or []) if p]
    if not clean:
        return ('', [])
    dirs = [p for p in clean if os.path.isdir(p)]
    files = [p for p in clean if os.path.isfile(p)]
    exts = {os.path.splitext(p)[1].lower() for p in files}

    if dirs and not files:
        summary = f'已识别 {len(dirs)} 个文件夹 — 选择要立即打开的功能：'
        actions = [
            ('统一内容与名称替换', '统一替换', None, 'unified'),
            ('批量文件整理', '文件整理工具', None, 'files'),
            ('批量重命名', '重命名工具', None, 'rename'),
            ('交给 AI 工作台分析', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts == {'.pdf'}:
        summary = f'已识别 {len(files)} 个 PDF 文件 — 推荐一键直达：'
        actions = [
            ('扫描件离线 OCR 转 Word', '格式转换', '扫描 PDF → Word (离线 OCR)', 'ocr'),
            ('扫描件离线 OCR 转 Excel', '格式转换', '扫描 PDF → Excel (离线 OCR)', 'excel'),
            ('PDF 整理 / 拆分 / 盖章 / 脱敏', 'PDF 工具', None, 'pdf'),
            ('合并多个 PDF', '合并与拆分', None, 'merge'),
            ('交给 AI 总结或提表', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts and exts <= _IMG_EXTS:
        summary = f'已识别 {len(files)} 张图片 — 推荐一键直达：'
        actions = [
            ('图片离线 OCR 转 Word', '格式转换', '图片 → Word (离线 OCR)', 'ocr'),
            ('图片离线 OCR 转 Excel', '格式转换', '图片 → Excel (离线 OCR)', 'excel'),
            ('按目标 KB 体积压缩', '图片工具', '按目标体积(KB)压缩', 'image'),
            ('合并为长图 / PDF', '合并与拆分', None, 'merge'),
            ('交给 AI 智能整理', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts and exts <= _WORD_EXTS:
        summary = f'已识别 {len(files)} 个 Word 文档 — 推荐一键直达：'
        actions = [
            ('批量查找替换', 'Word 工具', '查找替换', 'word'),
            ('批量转 PDF', '格式转换', 'Office → PDF', 'convert'),
            ('Word 工具（25 项操作）', 'Word 工具', None, 'word'),
            ('交给 AI 汇总分析', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts and exts <= _EXCEL_EXTS:
        summary = f'已识别 {len(files)} 个表格文件 — 推荐一键直达：'
        actions = [
            ('Excel 批量处理（26 项）', 'Excel 工具', None, 'excel'),
            ('合并多表 / 纵向合并', '合并与拆分', None, 'merge'),
            ('格式转换', '格式转换', None, 'convert'),
            ('交给 AI 统计出报告', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts and exts <= _PPT_EXTS:
        summary = f'已识别 {len(files)} 份演示文稿 — 推荐一键直达：'
        actions = [
            ('PPT 批量处理（17 项）', 'PPT 工具', None, 'ppt'),
            ('批量转 PDF', '格式转换', 'Office → PDF', 'convert'),
            ('交给 AI 提炼大纲', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    if exts and exts <= _TEXT_EXTS:
        summary = f'已识别 {len(files)} 个文本文件 — 推荐一键直达：'
        actions = [
            ('文本批量处理（25 项）', '文本工具', None, 'text'),
            ('文本合并', '合并与拆分', None, 'merge'),
            ('交给 AI 分析改写', 'AI 智能工作台', None, 'ai'),
        ]
        return summary, actions

    summary = f'已识别 {len(clean)} 项混合文件/目录 — 推荐一键直达：'
    actions = [
        ('交给 AI 工作台按需处理', 'AI 智能工作台', None, 'ai'),
        ('统一替换内容与名称', '统一替换', None, 'unified'),
        ('批量文件整理', '文件整理工具', None, 'files'),
        ('批量重命名', '重命名工具', None, 'rename'),
    ]
    return summary, actions


def layout_hero_cards(home):
    """Arrange Hero quick-start cards in 1x4 when wide and 2x2 when narrow."""
    layout = getattr(home, '_hero_grid', None)
    cards = getattr(home, '_hero_cards', [])
    if layout is None or not cards:
        return
    cols = 4 if home.width() >= 1020 else 2
    if getattr(home, '_hero_cols', None) == cols:
        return
    home._hero_cols = cols
    while layout.count():
        layout.takeAt(0)
    for c in range(4):
        layout.setColumnStretch(c, 0)
    for idx, scard in enumerate(cards):
        r, c = idx // cols, idx % cols
        layout.addWidget(scard, r, c)
        layout.setColumnStretch(c, 1)


def clear_triage(home):
    bar = getattr(home, 'triage_bar', None)
    if bar is not None:
        home._triage_paths = []
        bar.hide()


def show_triage(home, paths: list):
    clean = [p for p in (paths or []) if os.path.exists(p)]
    if not clean or not hasattr(home, 'triage_bar'):
        return
    home._triage_paths = clean
    summary, actions = suggest_triage_actions(clean)
    home._triage_summary.setText(summary)
    while home._triage_btns.count():
        item = home._triage_btns.takeAt(0)
        w = item.widget()
        if w is not None:
            w.deleteLater()
    th = home.main.theme
    for idx, (label, target_page, op_name, icon_name) in enumerate(actions):
        btn = QPushButton(label)
        btn.setCursor(Qt.PointingHandCursor)
        if idx == 0:
            btn.setProperty('accent', True)
            btn.setIcon(icons.get_icon(icon_name, 14, '#FFFFFF'))
        else:
            btn.setIcon(icons.get_icon(icon_name, 14, th.ACCENT_BRIGHT))
        btn.clicked.connect(
            lambda _=False, tp=target_page, op=op_name: (
                home.main.goto_with_files(tp, op, list(home._triage_paths)),
                clear_triage(home),
            )
        )
        home._triage_btns.addWidget(btn)
    if hasattr(home, '_triage_close_btn'):
        home._triage_close_btn.setIcon(icons.get_icon('close', 14, th.MUTED))
    home.triage_bar.show()
    if motion.animations_enabled():
        motion.fade_in(home.triage_bar, duration=160, start_opacity=0.35)


class CardGrid(QWidget):
    def __init__(self):
        super().__init__()
        self.grid = QGridLayout(self)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setSpacing(12)
        self.cards = []
        self.columns = 0
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)

    def set_cards(self, cards):
        while self.grid.count():
            self.grid.takeAt(0)
        for card in self.cards:
            card.hide()
            card.deleteLater()
        self.cards = list(cards)
        self.columns = 0
        self.reflow()

    def set_visible_cards(self, cards):
        visible_set = set(cards)
        while self.grid.count():
            self.grid.takeAt(0)
        for card in self.cards:
            if card not in visible_set:
                card.hide()
        self.cards = list(cards)
        self.columns = 0
        self.reflow()

    def reflow(self):
        columns = max(1, min(3, (max(self.width(), 260) + 12) // 300))
        if columns != self.columns:
            while self.grid.count():
                self.grid.takeAt(0)
            for i, card in enumerate(self.cards):
                self.grid.addWidget(card, i // columns, i % columns)
                card.show()
            for c in range(3):
                self.grid.setColumnStretch(c, 1 if c < columns else 0)
            self.columns = columns
        self.grid.invalidate()
        height = max(self.grid.minimumSize().height(), self.grid.sizeHint().height()) if self.cards else 0
        self.setFixedHeight(height)
        self.updateGeometry()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.reflow()


class WrappedTitle(QPushButton):
    """Keep a real accessible button while allowing two-line tool names."""

    def paintEvent(self, event):
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = ''
        painter = QPainter(self)
        self.style().drawControl(QStyle.CE_PushButton, option, painter, self)
        painter.setPen(self.palette().color(QPalette.ButtonText))
        painter.drawText(self.rect(), Qt.AlignLeft | Qt.AlignVCenter | Qt.TextWordWrap, self.text())


class _HeroStudioCard(QFrame):
    """Soft rounded studio card with HiDPI duotone medallion and right directional cue."""

    def __init__(self, idx: int, label: str, icon_name: str, sub: str,
                 tint_hex: str, target_page: str, target_op, home):
        super().__init__()
        self._home = home
        self._idx = idx
        self._icon_name = icon_name
        self._tint_hex = tint_hex
        self.setProperty('studioCard', True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumWidth(180)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)

        hl = QHBoxLayout(self)
        hl.setContentsMargins(12, 12, 12, 12)
        hl.setSpacing(10)

        self.medallion = QLabel()
        self.medallion.setFixedSize(40, 40)
        hl.addWidget(self.medallion)

        mid = QVBoxLayout()
        mid.setContentsMargins(0, 0, 0, 0)
        mid.setSpacing(2)
        self.btn = QPushButton(label)
        self.btn.setProperty('quickTile', True)
        self.btn.setObjectName(f'heroTile_{idx}')
        self.btn.setCursor(Qt.PointingHandCursor)
        self.btn.clicked.connect(
            lambda _=False, p=target_page, o=target_op: home.main.goto_feature(p, o))
        mid.addWidget(self.btn)

        sub_lbl = QLabel(sub)
        sub_lbl.setProperty('role', 'muted')
        sub_lbl.setWordWrap(True)
        mid.addWidget(sub_lbl)
        hl.addLayout(mid, 1)

        self.arrow_lbl = QLabel()
        self.arrow_lbl.setFixedSize(16, 16)
        hl.addWidget(self.arrow_lbl)
        self.refresh_icons()

    def refresh_icons(self):
        th = self._home.main.theme
        fg = th.ACCENT_BRIGHT if self._idx == 1 else self._tint_hex
        if th.mode == 'dark':
            fg = _mix(fg, '#FFFFFF', 0.42)
            bg = _mix(self._tint_hex, th.PAPER, 0.78)
        else:
            bg = _mix(self._tint_hex, th.PAPER, 0.88)
        self.medallion.setPixmap(icons.get_medallion_pixmap(self._icon_name, 40, 20, bg, fg, 12))
        self.arrow_lbl.setPixmap(icons.get_icon_pixmap('arrow_right', 15, th.MUTED))

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self.rect().contains(event.position().toPoint()):
            if self.childAt(event.position().toPoint()) is not self.btn:
                self.btn.click()
                event.accept()
                return
        super().mouseReleaseEvent(event)


class ToolCard(QFrame):
    def __init__(self, home, page, operation, hint='', favorite=False):
        super().__init__()
        self._home = home
        self._page = page
        self._operation = operation
        self.setProperty('toolCard', True)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setCursor(Qt.PointingHandCursor)
        scale = home.main.theme.font_scale
        self.setMinimumHeight(round(112 * scale))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(15, 12, 15, 12)
        layout.setSpacing(6)

        th = home.main.theme
        top = QHBoxLayout()
        top.setSpacing(6)
        self._cat_ico = QLabel()
        self._cat_ico.setFixedSize(16, 16)
        ico_name = icons.GROUP_ICONS.get(page, icons.NAV_ICONS.get(page, 'star'))
        self._cat_ico.setPixmap(icons.get_icon_pixmap(ico_name, 15, th.ACCENT_BRIGHT))
        top.addWidget(self._cat_ico)

        badge = QLabel(page)
        badge.setProperty('role', 'badge')
        badge.setObjectName(f'badge_{page}_{operation}')
        top.addWidget(badge)
        top.addStretch(1)

        star = QPushButton('已收藏' if favorite else '收藏')
        star.setProperty('favorite', True)
        star.setObjectName('favorite_' + page + '_' + operation)
        star.setAccessibleName(('取消收藏 ' if favorite else '收藏 ') + page + ' ' + operation)
        star.setCheckable(True)
        star.setChecked(favorite)
        star.setMinimumSize(round(64 * scale), round(26 * scale))
        star.setCursor(Qt.PointingHandCursor)
        star.clicked.connect(lambda checked: toggle_favorite(home, operation, page, operation, not checked))
        self._star = star
        self._sync_star_icon(favorite)
        top.addWidget(star)
        layout.addLayout(top)

        self.open = WrappedTitle(operation)
        self.open.setProperty('cardTitle', True)
        self.open.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        self.open.setObjectName('open_' + page + '_' + operation)
        self.open.setAccessibleName('打开 ' + page + ' ' + operation)
        self.open.setFixedHeight(round(32 * scale))
        self.open.setCursor(Qt.PointingHandCursor)
        self.open.setToolTip(page + ' · ' + operation)
        self.open.clicked.connect(lambda: home.main.goto_feature(page, operation))
        self.open.setContextMenuPolicy(Qt.CustomContextMenu)
        self.open.customContextMenuRequested.connect(
            lambda pos: home._fav_menu(pos, self.open, operation, page, operation))
        layout.addWidget(self.open)

        text = QLabel(hint or page)
        text.setProperty('role', 'muted')
        text.setWordWrap(True)
        text.setMinimumHeight(round(24 * scale))
        text.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        layout.addWidget(text, 1)

    def _sync_star_icon(self, favorite: bool):
        th = self._home.main.theme
        self._star.setIcon(icons.get_icon('star' if favorite else 'star_outline', 13,
                                          th.ACCENT_BRIGHT if favorite else th.MUTED))

    def set_favorite(self, favorite: bool):
        self._star.blockSignals(True)
        self._star.setChecked(favorite)
        self._star.setText('已收藏' if favorite else '收藏')
        self._star.setAccessibleName(('取消收藏 ' if favorite else '收藏 ') + self._page + ' ' + self._operation)
        self._sync_star_icon(favorite)
        self._star.blockSignals(False)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self.rect().contains(event.position().toPoint()):
            child = self.childAt(event.position().toPoint())
            if child is not self._star and child is not self.open:
                self.open.click()
                event.accept()
                return
        super().mouseReleaseEvent(event)


def build_home(home):
    home._fav = Favorites()
    home._buttons = {}
    home._all_cards = []
    home._group_caps = {}
    home._common_buttons = []
    home._entries = []
    for page in home.main.pages:
        if not hasattr(page, 'OPS'):
            continue
        combo = page._op_widget()
        ops = [combo.itemText(i) for i in range(combo.count())] if combo else list(page.OPS)
        home._entries.extend((page.title, o, getattr(page, 'OP_HINTS', {}).get(o, '')) for o in ops)

    outer = QVBoxLayout(home)
    outer.setContentsMargins(28, 22, 28, 16)
    outer.setSpacing(14)

    # ------------------------------------------------ 温润柔光工作台起点
    hero = QFrame()
    hero.setObjectName('homeHeroCard')
    home.hero_card = hero
    hv = QVBoxLayout(hero)
    hv.setContentsMargins(24, 20, 24, 20)
    hv.setSpacing(8)

    title = QLabel('你好，今天想处理什么文件？')
    title.setProperty('role', 'heroTitle')
    hv.addWidget(title)

    sub_lbl = QLabel(
        f'本地离线批处理与 AI 自主执行 · 涵盖 {len(home._entries)} 项能力；'
        '也可直接把文件或文件夹拖进首页自动分诊。'
    )
    sub_lbl.setProperty('role', 'muted')
    sub_lbl.setWordWrap(True)
    hv.addWidget(sub_lbl)
    hv.addSpacing(6)

    studio_row = QGridLayout()
    studio_row.setContentsMargins(0, 0, 0, 0)
    studio_row.setSpacing(10)
    home._hero_grid = studio_row
    home._hero_cards = []
    home._hero_cols = None
    quick_defs = (
        ('统一替换', 'unified', '内容与名称一步同步改', '#1D6391', '统一替换', '内容与名称统一替换'),
        ('AI 智能工作台', 'ai', '输入需求直出最终文件', '#0F6B6B', 'AI 智能工作台', None),
        ('格式转换与 OCR', 'ocr', '扫描件与图片离线 OCR', '#2E5E4E', '格式转换', None),
        ('任务流水线', 'pipeline', '多步操作串联自动执行', '#9A5B25', '任务流水线', None),
    )
    for idx, (label, icon_name, sub, tint_hex, target_page, target_op) in enumerate(quick_defs):
        scard = _HeroStudioCard(idx, label, icon_name, sub, tint_hex, target_page, target_op, home)
        home._hero_cards.append(scard)
    layout_hero_cards(home)
    hv.addLayout(studio_row)
    outer.addWidget(hero)

    # ------------------------------------------------ 智能拖放分诊推荐条（默认隐藏）
    triage = QFrame()
    triage.setProperty('triageBar', True)
    triage.setObjectName('homeTriageBar')
    home.triage_bar = triage
    home._triage_paths = []
    tv = QVBoxLayout(triage)
    tv.setContentsMargins(18, 12, 16, 12)
    tv.setSpacing(8)
    thdr = QHBoxLayout()
    thdr.setSpacing(8)
    home._triage_icon = QLabel()
    home._triage_icon.setPixmap(icons.get_icon_pixmap('upload', 16, home.main.theme.ACCENT_BRIGHT))
    home._triage_summary = QLabel('')
    home._triage_summary.setProperty('role', 'section')
    home._triage_close_btn = QPushButton('')
    home._triage_close_btn.setProperty('compact', True)
    home._triage_close_btn.setFlat(True)
    home._triage_close_btn.setFixedSize(26, 26)
    home._triage_close_btn.setCursor(Qt.PointingHandCursor)
    home._triage_close_btn.setToolTip('收起推荐')
    home._triage_close_btn.setIcon(icons.get_icon('close', 14, home.main.theme.MUTED))
    home._triage_close_btn.clicked.connect(lambda: clear_triage(home))
    thdr.addWidget(home._triage_icon)
    thdr.addWidget(home._triage_summary, 1)
    thdr.addWidget(home._triage_close_btn)
    tv.addLayout(thdr)
    home._triage_btns = WrapRow()
    tv.addLayout(home._triage_btns)
    triage.hide()
    outer.addWidget(triage)

    # ------------------------------------------------ 简洁分类筛选 + 轻量搜索条
    filter_bar = QHBoxLayout()
    filter_bar.setSpacing(12)

    categories = list(dict.fromkeys(e[0] for e in home._entries))
    home.category = QComboBox(home)
    home.category.setObjectName('toolCategory')
    home.category.setAccessibleName('工具分类')
    home.category.addItems(['全部分类'] + categories)
    home.category.hide()

    pills = WrapRow()
    home._cat_pills = {}
    for cat in ['全部分类'] + categories:
        pill = QPushButton(cat)
        pill.setProperty('chip', True)
        pill.setCheckable(True)
        pill.setChecked(cat == '全部分类')
        pill.setCursor(Qt.PointingHandCursor)
        pill.setObjectName(f'catPill_{cat}')
        pill.clicked.connect(lambda _=False, c=cat: home.category.setCurrentText(c))
        pills.addWidget(pill)
        home._cat_pills[cat] = pill
    filter_bar.addLayout(pills, 1)

    home.search_edit = QLineEdit()
    home.search_edit.setObjectName('featureSearch')
    home.search_edit.setAccessibleName('搜索工具')
    home.search_edit.setClearButtonEnabled(True)
    home.search_edit.setFixedWidth(260)
    home.search_edit.setPlaceholderText('筛选（拼音 / 多词 / 同义词）')
    home._search_action = home.search_edit.addAction(
        icons.get_icon('search', 14, home.main.theme.MUTED), QLineEdit.LeadingPosition)
    filter_bar.addWidget(home.search_edit, 0, Qt.AlignTop)
    outer.addLayout(filter_bar)

    scroll = QScrollArea()
    scroll.setWidgetResizable(True)
    scroll.setObjectName('homeScroll')
    inner = QWidget()
    contents = QVBoxLayout(inner)
    contents.setContentsMargins(0, 4, 12, 12)
    contents.setSpacing(12)
    contents.setSizeConstraint(QLayout.SetMinimumSize)

    def heading(text):
        label = QLabel(text)
        label.setProperty('role', 'section')
        contents.addWidget(label)
        return label

    home._fav_title = heading('我的收藏')
    home._fav_hint = QLabel('提示：点击任意工具卡片右上角的星标「收藏」，常用工具会置顶显示在这里。')
    home._fav_hint.setProperty('role', 'muted')
    home._fav_hint.setWordWrap(True)
    contents.addWidget(home._fav_hint)
    home.fav_area = CardGrid()
    home.fav_area.setObjectName('favoriteCards')
    contents.addWidget(home.fav_area)

    home._recent_title = heading('最近使用')
    home.recent_area = CardGrid()
    contents.addWidget(home.recent_area)
    home._recent_hint = QLabel(home)
    home._recent_hint.hide()

    home._tool_title = heading('全部工具')
    home.tool_area = CardGrid()
    contents.addWidget(home.tool_area)
    home.no_results = QLabel('没有找到相关工具，换个关键词或切换分类试试。')
    home.no_results.setProperty('role', 'emptyHint')
    contents.addWidget(home.no_results)

    heading('工作流程与记录')
    shortcuts = QGridLayout()
    shortcuts.setSpacing(8)
    for i, (name, target, op) in enumerate(COMMON_ENTRIES):
        button = QPushButton(name)
        button.setCursor(Qt.PointingHandCursor)
        button.clicked.connect(lambda _=False, p=target, o=op: home.main.goto_feature(p, o))
        shortcuts.addWidget(button, i // 3, i % 3)
        home._common_buttons.append((button, name))
    contents.addLayout(shortcuts)
    contents.addStretch()
    scroll.setWidget(inner)
    outer.addWidget(scroll, 1)

    def on_category_changed(cur):
        for c, p in home._cat_pills.items():
            p.blockSignals(True)
            p.setChecked(c == cur)
            p.blockSignals(False)
        refresh_tools(home)

    home.search_edit.textChanged.connect(lambda: refresh_tools(home))
    home.category.currentTextChanged.connect(on_category_changed)
    home._filter_features = lambda text: refresh_tools(home)
    refresh_home(home)


def _rebuild_tool_pool(home):
    for _, _, _, card in getattr(home, '_all_cards', []):
        card.hide()
        card.deleteLater()
    favorites = {(x['page'], x['name']) for x in home._fav.load()}
    home._all_cards = []
    home._buttons = {}
    home._card_theme_sig = (home.main.theme.mode, home.main.theme.accent, home.main.theme.font_scale)
    for page, op, hint in home._entries:
        card = ToolCard(home, page, op, hint, (page, op) in favorites)
        card.setParent(home.tool_area)
        home._all_cards.append((page, op, hint, card))
        home._buttons[(page, op)] = (card.open, page, op, page)


def refresh_tools(home):
    sig = (home.main.theme.mode, home.main.theme.accent, home.main.theme.font_scale)
    if (len(getattr(home, '_all_cards', [])) != len(home._entries)
            or getattr(home, '_card_theme_sig', None) != sig):
        _rebuild_tool_pool(home)
    query = home.search_edit.text().strip().casefold()
    category = home.category.currentText()
    favorites = {(x['page'], x['name']) for x in home._fav.load()}
    scored = []
    for idx, (page, op, hint, card) in enumerate(home._all_cards):
        card.set_favorite((page, op) in favorites)
        if category != '全部分类' and page != category:
            card.open.setVisible(False)
            card.hide()
            continue
        sc = search_utils.score_match(query, op, page, hint) if query else 1
        is_match = sc > 0
        card.open.setVisible(is_match)
        if is_match:
            scored.append((sc, -idx, card))
        else:
            card.hide()
    if query:
        scored.sort(key=lambda it: (it[0], it[1]), reverse=True)
    matching_cards = [it[2] for it in scored]
    home.tool_area.set_visible_cards(matching_cards)
    home._tool_title.setText(f'{category if category != "全部分类" else "全部工具"}  ·  {len(matching_cards)}')
    home.no_results.setVisible(not matching_cards)
    searching = bool(query) or category != '全部分类'
    if hasattr(home, 'hero_card'):
        home.hero_card.setVisible(not searching)
    has_favs = bool(home.fav_area.cards)
    home._fav_title.setVisible(not searching and has_favs)
    home.fav_area.setVisible(not searching and has_favs)
    home._fav_hint.setVisible(not searching and not has_favs)
    home._recent_title.setVisible(not searching and bool(home.recent_area.cards))
    home.recent_area.setVisible(not searching and bool(home.recent_area.cards))


def refresh_favorites(home):
    known = {(p, o): h for p, o, h in home._entries}
    cards = [ToolCard(home, x['page'], x['name'], known.get((x['page'], x['name']), x['page']), True)
             for x in home._fav.load() if (x['page'], x['name']) in known]
    home.fav_area.set_cards(cards)
    home._fav_title.setText(f'我的收藏  ·  {len(cards)}')
    searching = bool(home.search_edit.text().strip()) or home.category.currentText() != '全部分类'
    home._fav_title.setVisible(not searching and bool(cards))
    home.fav_area.setVisible(not searching and bool(cards))
    home._fav_hint.setVisible(not searching and not cards)


def refresh_recent(home):
    known = {(p, o): h for p, o, h in home._entries}
    favorites = {(x['page'], x['name']) for x in home._fav.load()}
    entries = [(p, o) for p, o, *_ in load_recent(home.main.RECORDS_DIR, 6) if (p, o) in known]
    home.recent_area.set_cards([ToolCard(home, p, o, known[(p, o)], (p, o) in favorites) for p, o in entries])
    searching = bool(home.search_edit.text().strip()) or home.category.currentText() != '全部分类'
    home._recent_title.setVisible(not searching and bool(entries))
    home.recent_area.setVisible(not searching and bool(entries))


def refresh_home(home):
    sig = (home.main.theme.mode, home.main.theme.accent, home.main.theme.font_scale)
    if (len(getattr(home, '_all_cards', [])) != len(home._entries)
            or getattr(home, '_card_theme_sig', None) != sig):
        _rebuild_tool_pool(home)
    for sc in getattr(home, '_hero_cards', []):
        sc.refresh_icons()
    if hasattr(home, '_search_action'):
        home._search_action.setIcon(icons.get_icon('search', 14, home.main.theme.MUTED))
    if hasattr(home, '_triage_icon'):
        home._triage_icon.setPixmap(icons.get_icon_pixmap('upload', 16, home.main.theme.ACCENT_BRIGHT))
    if hasattr(home, '_triage_close_btn'):
        home._triage_close_btn.setIcon(icons.get_icon('close', 14, home.main.theme.MUTED))
    refresh_favorites(home)
    refresh_recent(home)
    refresh_tools(home)


def toggle_favorite(home, name, page, op, remove):
    try:
        if remove:
            home._fav.remove(name, page)
        else:
            home._fav.add(name, page, op)
    except OSError:
        QMessageBox.warning(home, home.main.APP_NAME, '收藏未能保存，请检查用户数据目录是否可写。')
        QTimer.singleShot(0, lambda: refresh_home(home))
        return
    QTimer.singleShot(0, lambda: (refresh_favorites(home), refresh_recent(home), refresh_tools(home)))
    home.main.show_status(('已取消收藏：' if remove else '已收藏：') + name)
    if hasattr(home.main, 'show_toast'):
        home.main.show_toast(('已取消收藏：' if remove else '已加入收藏：') + name,
                             tone='ok' if not remove else 'info')
