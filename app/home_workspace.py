"""Responsive Studio Dashboard home page with Hero launchpad, category pills, and tool cards."""
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QPainter, QPalette
from PySide6.QtWidgets import (QVBoxLayout, QHBoxLayout, QGridLayout, QLabel, QLineEdit,
    QComboBox, QPushButton, QWidget, QScrollArea, QFrame, QSizePolicy, QLayout, QMessageBox,
    QStyle, QStyleOptionButton)
from app import icons
from app.layouts import WrapRow
from engine.store import Favorites, load_recent
from app.home_registry import COMMON_ENTRIES


class CardGrid(QWidget):
    def __init__(self):
        super().__init__()
        self.grid = QGridLayout(self)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setSpacing(10)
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
        columns = max(1, min(3, (max(self.width(), 260) + 10) // 300))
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
        self.setMinimumHeight(round(108 * scale))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(6)

        top = QHBoxLayout()
        top.setSpacing(6)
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
        star.setMinimumSize(round(58 * scale), round(26 * scale))
        star.setCursor(Qt.PointingHandCursor)
        star.clicked.connect(lambda checked: toggle_favorite(home, operation, page, operation, not checked))
        self._star = star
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

    def set_favorite(self, favorite: bool):
        self._star.blockSignals(True)
        self._star.setChecked(favorite)
        self._star.setText('已收藏' if favorite else '收藏')
        self._star.setAccessibleName(('取消收藏 ' if favorite else '收藏 ') + self._page + ' ' + self._operation)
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
    outer.setContentsMargins(24, 16, 24, 14)
    outer.setSpacing(12)

    # ------------------------------------------------ Studio Hero Banner
    hero = QFrame()
    hero.setProperty('heroCard', True)
    hero.setObjectName('homeHeroCard')
    home.hero_card = hero
    hv = QVBoxLayout(hero)
    hv.setContentsMargins(20, 16, 20, 16)
    hv.setSpacing(10)

    hero_top = QHBoxLayout()
    eyebrow = QLabel('QINGYAN STUDIO  ·  OFFLINE BATCH WORKBENCH')
    eyebrow.setProperty('role', 'eyebrow')
    hero_top.addWidget(eyebrow)
    hero_top.addStretch(1)
    stat_pill = QLabel(f'{len(home._entries)} 项批处理能力 · 离线 OCR · 备份可撤销')
    stat_pill.setProperty('role', 'pill')
    hero_top.addWidget(stat_pill)
    hv.addLayout(hero_top)

    title = QLabel('今天，少一点重复工作。')
    title.setProperty('role', 'heroTitle')
    hv.addWidget(title)

    tiles = WrapRow()
    home._hero_tiles = []
    quick_defs = (
        ('统一替换', 'unified', '内容+名称一步修改', '统一替换', '内容与名称统一替换'),
        ('AI 智能工作台', 'ai', '输入需求 · 直出文件', 'AI 智能工作台', None),
        ('格式转换与 OCR', 'ocr', '含扫描 PDF/图片识字', '格式转换', None),
        ('任务流水线', 'pipeline', '多步串联自动批处理', '任务流水线', None),
    )
    for idx, (label, icon_name, sub, target_page, target_op) in enumerate(quick_defs):
        btn = QPushButton(f'{label}\n{sub}')
        btn.setProperty('quickTile', True)
        btn.setObjectName(f'heroTile_{idx}')
        btn.setIcon(icons.get_icon(icon_name, 20, home.main.theme.ACCENT_BRIGHT))
        btn.setCursor(Qt.PointingHandCursor)
        btn.clicked.connect(lambda _=False, p=target_page, o=target_op: home.main.goto_feature(p, o))
        tiles.addWidget(btn)
        home._hero_tiles.append((btn, icon_name))
    hv.addLayout(tiles)
    outer.addWidget(hero)

    # ------------------------------------------------ Search + Category Pills
    row = QHBoxLayout()
    row.setSpacing(10)
    home.search_edit = QLineEdit()
    home.search_edit.setObjectName('featureSearch')
    home.search_edit.setAccessibleName('搜索工具')
    home.search_edit.setClearButtonEnabled(True)
    home.search_edit.setPlaceholderText('搜索工具名称或说明（或按 Ctrl+K 打开命令面板），例如：脱敏、OCR、拆分…')
    row.addWidget(home.search_edit, 1)

    categories = list(dict.fromkeys(e[0] for e in home._entries))
    home.category = QComboBox()
    home.category.setObjectName('toolCategory')
    home.category.setAccessibleName('工具分类')
    home.category.addItems(['全部分类'] + categories)
    home.category.hide()
    outer.addLayout(row)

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
    outer.addLayout(pills)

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
    home._fav_hint = QLabel('点击工具卡片右上角的「收藏」，常用工具会固定在这里。')
    home._fav_hint.setProperty('role', 'emptyHint')
    home._fav_hint.setWordWrap(True)
    contents.addWidget(home._fav_hint)
    home.fav_area = CardGrid()
    home.fav_area.setObjectName('favoriteCards')
    contents.addWidget(home.fav_area)

    home._recent_title = heading('最近使用')
    home.recent_area = CardGrid()
    contents.addWidget(home.recent_area)
    home._recent_hint = QLabel()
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
    home._card_scale = home.main.theme.font_scale
    for page, op, hint in home._entries:
        card = ToolCard(home, page, op, hint, (page, op) in favorites)
        card.setParent(home.tool_area)
        home._all_cards.append((page, op, hint, card))
        home._buttons[(page, op)] = (card.open, page, op, page)


def refresh_tools(home):
    if len(getattr(home, '_all_cards', [])) != len(home._entries):
        _rebuild_tool_pool(home)
    query = home.search_edit.text().strip().casefold()
    category = home.category.currentText()
    favorites = {(x['page'], x['name']) for x in home._fav.load()}
    matching_cards = []
    for page, op, hint, card in home._all_cards:
        card.set_favorite((page, op) in favorites)
        is_match = (category == '全部分类' or page == category) and (
            not query or query in f'{page} {op} {hint}'.casefold())
        card.open.setVisible(is_match)
        if is_match:
            matching_cards.append(card)
        else:
            card.hide()
    home.tool_area.set_visible_cards(matching_cards)
    home._tool_title.setText(f'{category if category != "全部分类" else "全部工具"}  ·  {len(matching_cards)}')
    home.no_results.setVisible(not matching_cards)
    searching = bool(query) or category != '全部分类'
    if hasattr(home, 'hero_card'):
        home.hero_card.setVisible(not searching)
    for w in (home._fav_title, home._fav_hint, home.fav_area, home._recent_title, home.recent_area):
        w.setVisible(not searching and (w is not home._fav_hint or not favorites))
    if not searching:
        home._recent_title.setVisible(bool(home.recent_area.cards))


def refresh_favorites(home):
    known = {(p, o): h for p, o, h in home._entries}
    cards = [ToolCard(home, x['page'], x['name'], known.get((x['page'], x['name']), x['page']), True)
             for x in home._fav.load() if (x['page'], x['name']) in known]
    home.fav_area.set_cards(cards)
    home._fav_title.setText(f'我的收藏  ·  {len(cards)}')
    home._fav_hint.setVisible(not cards)


def refresh_recent(home):
    known = {(p, o): h for p, o, h in home._entries}
    favorites = {(x['page'], x['name']) for x in home._fav.load()}
    entries = [(p, o) for p, o, *_ in load_recent(home.main.RECORDS_DIR, 6) if (p, o) in known]
    home.recent_area.set_cards([ToolCard(home, p, o, known[(p, o)], (p, o) in favorites) for p, o in entries])
    home._recent_title.setVisible(bool(entries))


def refresh_home(home):
    if (len(getattr(home, '_all_cards', [])) != len(home._entries)
            or getattr(home, '_card_scale', None) != home.main.theme.font_scale):
        _rebuild_tool_pool(home)
    for btn, icon_name in getattr(home, '_hero_tiles', []):
        btn.setIcon(icons.get_icon(icon_name, 20, home.main.theme.ACCENT_BRIGHT))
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
