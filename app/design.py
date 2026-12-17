# -*- coding: utf-8 -*-
"""Porcelain & Ink Atelier organic rounded design system & QSS (v5.1)."""
import re
from pathlib import Path
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QApplication, QFrame, QHBoxLayout, QLabel,
                               QPushButton, QVBoxLayout, QWidget)
from app import icons, motion


class PageHeader(QWidget):
    """Reusable Porcelain & Ink Atelier page header with 2x HiDPI medallion."""

    def __init__(self, title: str, icon_name: str = 'star', subtitle: str = '',
                 theme=None, parent=None):
        super().__init__(parent)
        self._icon_name = icon_name
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 2)
        row.setSpacing(12)

        self.icon_label = QLabel()
        self.icon_label.setFixedSize(38, 38)
        self.icon_label.setAlignment(Qt.AlignCenter)
        row.addWidget(self.icon_label, 0, Qt.AlignTop)

        text_col = QVBoxLayout()
        text_col.setContentsMargins(0, 0, 0, 0)
        text_col.setSpacing(3)
        self.title_label = QLabel(title, self)
        self.title_label.setProperty('role', 'title')
        text_col.addWidget(self.title_label)

        self.subtitle_label = QLabel(subtitle or '', self)
        self.subtitle_label.setProperty('role', 'muted')
        self.subtitle_label.setWordWrap(True)
        text_col.addWidget(self.subtitle_label)
        row.addLayout(text_col, 1)
        if not subtitle:
            self.subtitle_label.hide()

        self.right_layout = QHBoxLayout()
        self.right_layout.setContentsMargins(0, 0, 0, 0)
        self.right_layout.setSpacing(8)
        row.addLayout(self.right_layout)

        if theme is not None:
            self.refresh_theme(theme)

    def add_right_widget(self, widget: QWidget) -> None:
        self.right_layout.addWidget(widget)

    def set_subtitle(self, subtitle: str) -> None:
        self.subtitle_label.setText(subtitle or '')
        self.subtitle_label.setVisible(bool(subtitle))

    def refresh_theme(self, th) -> None:
        if th is None or not self._icon_name:
            return
        self.icon_label.setPixmap(
            icons.get_medallion_pixmap(
                self._icon_name, 38, 20, th.ACCENT_SOFT, th.ACCENT_BRIGHT, 11
            )
        )


def repolish(widget: QWidget) -> None:
    """Refresh QSS styling after dynamic property updates."""
    if widget is None:
        return
    style = widget.style()
    if style is not None:
        style.unpolish(widget)
        style.polish(widget)
    widget.update()


def update_nav_icons(main) -> None:
    """Keep active sidebar item icon celadon/bright and inactive items muted."""
    th = main.theme
    cur = main.nav.currentRow()
    for i in range(main.nav.count()):
        item = main.nav.item(i)
        name = item.text()
        color = th.ACCENT_BRIGHT if i == cur else th.MUTED
        item.setIcon(icons.get_icon(icons.NAV_ICONS.get(name, 'star'), 18, color))
    if hasattr(main, '_refresh_pinned_icons'):
        main._refresh_pinned_icons()


def apply_design(main):
    th = main.theme
    mutated = []
    for page in main.pages:
        for name, widget in vars(page).items():
            if name != 'main' and isinstance(widget, QWidget) and not widget.objectName():
                widget.setObjectName(type(page).__name__ + '_' + name)
    for widget in main.findChildren(QWidget):
        css = widget.styleSheet()
        changed = False
        if not widget.property('design_prepared'):
            if isinstance(widget, QLabel) and not widget.property('role'):
                size = re.search(r'font-size:\s*(\d+)px', css)
                if size and int(size[1]) >= 19:
                    widget.setProperty('role', 'title')
                    changed = True
                elif ('font-weight:600' in css or 'font-weight:700' in css):
                    widget.setProperty('role', 'section')
                    changed = True
                elif 'color:' in css:
                    widget.setProperty('role', 'muted')
                    changed = True
            if isinstance(widget, QPushButton) and 'color:white' in css:
                widget.setProperty('accent', True)
                changed = True
            if (type(widget) is QFrame and 'background:' in css
                    and not widget.objectName()
                    and not widget.property('surfaceCard')
                    and not widget.property('dropZone')
                    and not widget.property('subtleCard')):
                widget.setProperty('surfaceCard', True)
                changed = True
            widget.setProperty('design_prepared', True)
        if css and not widget.property('keepStyle'):
            widget.setStyleSheet('')
            changed = True
        if changed:
            mutated.append(widget)

    ver_short = '.'.join(str(main.APP_VERSION).split('.')[:2])
    main.logo_btn.setText(f'青雁  v{ver_short}')
    main.logo_btn.setObjectName('brand')
    main.nav.setObjectName('navigation')
    collapsed = bool(getattr(main, '_sidebar_collapsed', False))
    if hasattr(main, '_sidebar_rail'):
        main._sidebar_rail.setFixedWidth(64 if collapsed else 224)
    main.nav.setFixedWidth(64 if collapsed else 216)
    main.nav.setProperty('collapsed', collapsed)
    main.nav.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    update_nav_icons(main)
    if hasattr(main, '_refresh_header_icons'):
        main._refresh_header_icons()
    app = QApplication.instance()
    cur_sig = (th.mode, th.accent, th.font_scale)
    if app is not None:
        if getattr(app, '_qy_theme_sig', None) != cur_sig or not app.styleSheet():
            app.setStyleSheet(stylesheet(th))
            app._qy_theme_sig = cur_sig
        else:
            for w in mutated:
                repolish(w)
            repolish(main.logo_btn)
            repolish(main.nav)
    dark = th.mode == 'dark'
    for page in main.pages:
        if hasattr(page, '_entries') and getattr(page, '_card_theme_sig', None) != cur_sig:
            from app.home_workspace import refresh_home
            refresh_home(page)
        if hasattr(page, '_update_summary'):
            page._update_summary()
        for attr in ('run_hint', 'result_banner', 'file_box'):
            w = getattr(page, attr, None)
            if w is not None:
                repolish(w)
        if hasattr(page, 'hero_card') and page.hero_card is not None:
            motion.apply_soft_shadow(page.hero_card, dark=dark, blur=24, y_offset=5)
        if hasattr(page, 'action_bar') and page.action_bar is not None:
            motion.apply_soft_shadow(page.action_bar, dark=dark, blur=16, y_offset=2)
        if hasattr(page, '_drop_icon_lbl'):
            page._drop_icon_lbl.setPixmap(icons.get_icon_pixmap('upload', 18, th.ACCENT_BRIGHT))
        if hasattr(page, 'sync_theme_controls'):
            page.sync_theme_controls()
        if hasattr(page, 'refresh_theme_icons'):
            page.refresh_theme_icons()
    for hdr in main.findChildren(PageHeader):
        hdr.refresh_theme(th)
    if hasattr(main, '_toast') and main._toast is not None:
        main._toast.refresh_theme(th)
    try:
        from app.win32_dwm import sync_all_windows
        sync_all_windows(dark)
    except Exception:
        pass


def stylesheet(th):
    bg = th.c['PAPER2']
    surface = th.c['PAPER']
    subtle = th.c['PAPER3']
    sidebar_bg = th.c.get('SIDEBAR', subtle)
    sidebar_hover = th.c.get('SIDEBAR_HOVER', th.c['HOVER'])
    border = th.c['LINE']
    border2 = th.c['LINE2']
    ink = th.c['INK']
    muted = th.c['MUTED']
    scroll_track = subtle
    try:
        from app.theme import _mix
        scroll_thumb = _mix(border2, muted, 0.45 if th.mode == 'light' else 0.55)
    except Exception:
        scroll_thumb = border2
    soft = th.ACCENT_SOFT
    accent = th.ACCENT
    accent_bright = th.ACCENT_BRIGHT
    accent_dark = th.c.get('ACCENT_DARK', accent)
    okc = th.OKC
    warnc = th.WARNC
    failc = th.FAILC
    px = th.px
    assets = (Path(__file__).parent / 'assets').as_posix()
    return f'''
QWidget {{font-family:"Microsoft YaHei UI";font-size:{px(13)}px;color:{ink};}}
QMainWindow, QDialog, QMessageBox, QInputDialog {{background:{bg};color:{ink};}}
QMessageBox QLabel, QInputDialog QLabel {{color:{ink};}}
QFrame#toastPill {{
  background:{surface};border:1px solid {border2};border-left:3px solid {accent};
  border-radius:12px;
}}
QFrame#toastPill[tone="ok"] {{border-left-color:{okc};}}
QFrame#toastPill[tone="warn"] {{border-left-color:{warnc};}}
QFrame#toastPill[tone="fail"] {{border-left-color:{failc};}}
QLabel[role="toastText"] {{color:{ink};font-size:{px(12)}px;font-weight:600;background:transparent;}}
QWidget#workspace {{background:{bg};}}

QFrame#appHeader {{background:{surface};border-bottom:1px solid {border};}}
QFrame#taskFooter {{background:{surface};border-top:1px solid {border};}}

QFrame#sidebarRail {{
  background:{sidebar_bg};
  border-right:1px solid {border};
}}
QFrame#sidebarDivider {{
  background:{border};
  min-height:1px;max-height:1px;
  border:none;
}}
QLabel[role="navHeader"] {{
  color:{muted};font-size:{px(11)}px;font-weight:600;
  padding:2px 8px;background:transparent;
}}
QPushButton[quickDock="true"] {{
  background:{surface};border:1px solid {border};border-radius:10px;
  padding:7px 8px;text-align:left;color:{ink};font-size:{px(12)}px;font-weight:500;
}}
QPushButton[quickDock="true"]:hover {{
  background:{soft};border-color:{accent};color:{accent_bright};
}}
QPushButton[quickDock="true"]:checked {{
  background:{soft};border-color:{accent};color:{accent_bright};font-weight:600;
}}

QListWidget#navigation {{
  background:transparent;border:none;outline:none;
  padding:2px 4px;
}}
QListWidget#navigation[collapsed="true"] {{padding:4px 4px;}}
QListWidget#navigation::item {{
  color:{ink};padding:8px 10px;margin:2px 0;border-radius:10px;
}}
QListWidget#navigation::item:hover {{background:{sidebar_hover};}}
QListWidget#navigation::item:selected {{
  background:{soft};color:{accent_bright};font-weight:600;
}}

QLabel {{background:transparent;}}
QLabel[role="title"] {{font-size:{px(21)}px;font-weight:700;color:{ink};}}
QLabel[role="heroTitle"] {{font-size:{px(24)}px;font-weight:700;color:{ink};}}
QLabel[role="section"] {{font-size:{px(14)}px;font-weight:600;color:{ink};}}
QLabel[role="muted"] {{color:{muted};}}
QLabel[role="badge"] {{
  background:{subtle};color:{muted};border:1px solid {border};
  border-radius:8px;padding:2px 8px;font-size:{px(11)}px;font-weight:600;
}}
QLabel[role="accentTag"] {{
  background:{soft};color:{accent_bright};border:1px solid {soft};
  border-radius:10px;padding:2px 10px;font-size:{px(11)}px;font-weight:600;
}}
QLabel[role="pill"] {{
  background:{subtle};border:1px solid {border};color:{muted};
  border-radius:11px;padding:3px 11px;font-size:{px(11)}px;
}}
QLabel[role="stepNum"] {{
  background:{soft};color:{accent_bright};border-radius:13px;
  min-width:26px;max-width:26px;min-height:26px;max-height:26px;
  font-weight:700;font-size:{px(12)}px;
}}
QLabel[role="statValue"] {{
  font-size:{px(22)}px;font-weight:700;color:{accent_bright};background:transparent;
}}
QLabel[role="statValue"][tone="ok"] {{color:{okc};}}
QLabel[role="statValue"][tone="fail"] {{color:{failc};}}
QLabel[role="statValue"][tone="warn"] {{color:{warnc};}}
QLabel[role="emptyOverlay"] {{
  color:{muted};font-size:{px(13)}px;background:transparent;
}}
QFrame[statCard="true"] {{
  background:{surface};border:1px solid {border};border-radius:14px;
}}
QLabel[role="runHint"] {{
  background:{surface};border:1px solid {border};border-left:3px solid {muted};
  border-radius:12px;padding:10px 14px;font-size:{px(12)}px;color:{muted};
}}
QLabel[role="runHint"][tone="ok"] {{border-left-color:{okc};color:{okc};}}
QLabel[role="runHint"][tone="warn"] {{border-left-color:{warnc};color:{warnc};}}
QLabel[role="emptyHint"] {{
  background:{subtle};border:1px dashed {border2};
  border-radius:12px;padding:8px 14px;color:{muted};
}}

QFrame#homeHeroCard {{
  background:{surface};border:1px solid {border};border-radius:20px;
}}
QFrame#homeHeroCard[dragActive="true"] {{
  background:{soft};border:2px dashed {accent};border-radius:20px;
}}
QFrame[triageBar="true"] {{
  background:{soft};border:1px solid {accent};border-radius:14px;
}}
QFrame[surfaceCard="true"], QFrame[card="true"], QGroupBox {{
  background:{surface};border:1px solid {border};border-radius:16px;
}}
QFrame[subtleCard="true"] {{
  background:{subtle};border:1px solid {border};border-radius:14px;
}}
QFrame[dropZone="true"] {{
  background:{subtle};border:1.5px dashed {border2};border-radius:16px;
}}
QFrame[dropZone="true"][dragActive="true"], QGroupBox[dragActive="true"] {{
  background:{soft};border:2px solid {accent};border-radius:16px;
}}
QFrame#hairlineSep {{background:{border};min-height:1px;max-height:1px;border:none;}}

QGroupBox {{margin-top:14px;padding:14px 14px 12px;}}
QGroupBox::title {{subcontrol-origin:margin;left:14px;padding:0 6px;color:{ink};font-weight:600;}}

QFrame[role="resultBanner"] {{
  background:{surface};border:1px solid {border};border-left:3px solid {okc};
  border-radius:14px;
}}
QFrame[role="resultBanner"][tone="fail"] {{border-left-color:{failc};}}

QPushButton#brand {{
  font-size:{px(15)}px;font-weight:700;color:{ink};
  border:none;background:transparent;text-align:left;padding:5px 8px;border-radius:10px;
}}
QPushButton#brand:hover {{color:{accent_bright};background:{subtle};}}

QPushButton#headerSearchBtn {{
  background:{subtle};border:1px solid {border};border-radius:14px;
  padding:7px 16px;color:{muted};text-align:left;min-height:22px;
}}
QPushButton#headerSearchBtn:hover {{border-color:{accent};background:{surface};color:{ink};}}

QLineEdit, QPlainTextEdit, QSpinBox, QDoubleSpinBox, QComboBox {{
  background:{th.c['INPUT_BG']};border:1px solid {border};border-radius:10px;
  padding:6px 12px;min-height:22px;selection-background-color:{accent};
}}
QLineEdit:focus, QPlainTextEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {{
  border:2px solid {accent};background:{th.c['INPUT_FOCUS']};
}}
QLineEdit:focus, QPlainTextEdit:focus {{padding:5px 11px;}}
QLineEdit[tableCell="true"] {{
  border:1px solid transparent;border-radius:8px;background:transparent;padding:4px 8px;min-height:20px;
}}
QLineEdit[tableCell="true"]:focus {{border:1px solid {accent};background:{surface};}}
QLineEdit[dragActive="true"] {{border:2px solid {accent};background:{soft};}}
QPlainTextEdit#ai_prompt {{font-size:{px(13)}px;padding:12px 14px;border-radius:12px;}}

QSpinBox, QDoubleSpinBox {{padding-right:24px;}}
QSpinBox::up-button, QDoubleSpinBox::up-button {{
  subcontrol-origin:border;subcontrol-position:top right;
  width:20px;border:none;border-left:1px solid {border};
  border-top-right-radius:10px;background:transparent;
}}
QSpinBox::down-button, QDoubleSpinBox::down-button {{
  subcontrol-origin:border;subcontrol-position:bottom right;
  width:20px;border:none;border-left:1px solid {border};
  border-bottom-right-radius:10px;background:transparent;
}}
QSpinBox::up-button:hover, QSpinBox::down-button:hover,
QDoubleSpinBox::up-button:hover, QDoubleSpinBox::down-button:hover {{
  background:{soft};
}}
QSpinBox::up-arrow, QDoubleSpinBox::up-arrow {{image:url("{assets}/chevron_up.svg");width:10px;height:10px;}}
QSpinBox::down-arrow, QDoubleSpinBox::down-arrow {{image:url("{assets}/chevron_down.svg");width:10px;height:10px;}}

QFrame[toolCard="true"] {{
  background:{surface};border:1px solid {border};border-radius:15px;
}}
QFrame[toolCard="true"]:hover {{border-color:{accent};background:{subtle};}}

QFrame[studioCard="true"] {{
  background:{subtle};border:1px solid {border};border-radius:14px;
}}
QFrame[studioCard="true"]:hover {{
  border-color:{accent};background:{soft};
}}
QPushButton[quickTile="true"] {{
  background:transparent;border:none;border-radius:12px;
  padding:4px 2px;text-align:left;font-weight:600;color:{ink};
}}
QPushButton[quickTile="true"]:hover {{color:{accent_bright};}}

QPushButton[cardTitle="true"] {{
  background:transparent;border:none;text-align:left;
  font-size:{px(14)}px;font-weight:600;padding:0;color:{ink};
}}
QPushButton[cardTitle="true"]:hover {{color:{accent_bright};}}
QPushButton[favorite="true"] {{
  padding:3px 10px;background:transparent;border:1px solid transparent;
  border-radius:10px;color:{muted};font-size:{px(11)}px;
}}
QPushButton[favorite="true"]:hover {{border-color:{border2};color:{ink};background:{subtle};}}
QPushButton[favorite="true"]:checked {{background:{soft};color:{accent_bright};font-weight:600;border-color:{soft};}}

QFrame[actionBar="true"] {{background:{surface};border:1px solid {border};border-radius:14px;}}
QLineEdit#featureSearch {{font-size:{px(13)}px;padding:7px 14px;border-radius:18px;}}

QComboBox::drop-down {{width:24px;border:none;}}
QComboBox::down-arrow {{image:url("{assets}/chevron.svg");width:12px;height:12px;}}
QComboBox QAbstractItemView {{
  background:{surface};color:{ink};border:1px solid {border};
  border-radius:10px;padding:4px;
  selection-background-color:{soft};selection-color:{ink};
}}

QPushButton {{
  background:{surface};border:1px solid {border};border-radius:10px;padding:7px 16px;
}}
QPushButton:hover {{background:{subtle};border-color:{border2};}}
QPushButton:pressed {{background:{soft};}}
QPushButton::menu-indicator {{
  image:url("{assets}/chevron_down.svg");width:10px;height:10px;
  subcontrol-position:right center;subcontrol-origin:padding;left:-4px;
}}
QPushButton[accent="true"] {{
  background:{accent};color:#FFFFFF;border:1px solid {accent};font-weight:600;
}}
QPushButton[accent="true"]:hover {{background:{accent_dark};border-color:{accent_dark};}}
QPushButton:disabled {{background:{subtle};color:{muted};border-color:{border};}}
QPushButton[accent="true"]:disabled {{background:{border};color:{muted};border-color:{border};}}
QPushButton[compact="true"] {{padding:0;border:none;background:transparent;}}
QPushButton[headerBtn="true"] {{
  padding:6px 13px;border-radius:10px;font-size:{px(12)}px;background:{surface};
}}
QPushButton[headerBtn="true"]:hover {{background:{subtle};border-color:{border2};}}
QPushButton[iconBtn="true"] {{
  padding:6px 9px;border-radius:10px;background:transparent;border:1px solid transparent;
}}
QPushButton[iconBtn="true"]:hover {{background:{subtle};border-color:{border};}}

QPushButton[chip="true"] {{
  padding:5px 13px;border-radius:12px;font-size:{px(12)}px;
  background:{surface};border:1px solid {border};color:{muted};
}}
QPushButton[chip="true"]:hover {{border-color:{border2};color:{ink};background:{subtle};}}
QPushButton[chip="true"]:checked {{
  background:{soft};border-color:{accent};color:{accent_bright};font-weight:600;
}}

QPushButton[exampleChip="true"] {{
  padding:5px 12px;border-radius:10px;font-size:{px(11)}px;
  background:{subtle};border:1px solid {border};color:{ink};
}}
QPushButton[exampleChip="true"]:hover {{border-color:{accent};color:{accent_bright};background:{soft};}}

QScrollArea {{border:none;background:transparent;}}
QScrollArea > QWidget > QWidget {{background:transparent;}}

QTableWidget, QListWidget, QTreeWidget {{
  background:{surface};alternate-background-color:{subtle};
  border:1px solid {border};border-radius:14px;gridline-color:transparent;outline:none;
}}
QTableWidget::item {{padding:8px 10px;border-bottom:1px solid {border};}}
QTableWidget::item:hover {{background:{subtle};}}
QTableWidget::item:selected, QListWidget::item:selected {{background:{soft};color:{ink};}}
QListWidget::item {{padding:7px 10px;border-radius:8px;}}
QHeaderView::section {{
  background:{subtle};color:{muted};padding:9px 12px;
  border:none;border-bottom:1px solid {border};font-weight:600;
}}

QCheckBox {{spacing:8px;}}
QCheckBox::indicator {{
  width:18px;height:18px;border:1.5px solid {border2};
  border-radius:6px;background:{surface};
}}
QCheckBox::indicator:hover {{border-color:{accent};}}
QCheckBox::indicator:checked {{
  background:{accent};border-color:{accent};image:url("{assets}/check.svg");
}}

QProgressBar {{
  background:{subtle};border:none;border-radius:5px;
  text-align:center;color:{muted};
}}
QProgressBar::chunk {{background:{accent};border-radius:5px;}}

QTabWidget::pane {{border:1px solid {border};background:{surface};border-radius:14px;padding:12px;margin-top:-1px;}}
QTabBar::tab {{
  padding:9px 18px;background:transparent;color:{muted};
  border-top-left-radius:10px;border-top-right-radius:10px;
}}
QTabBar::tab:selected {{
  background:{surface};color:{accent_bright};
  border-bottom:2px solid {accent};font-weight:600;
}}

QScrollBar:vertical {{background:{scroll_track};border:none;border-radius:7px;width:14px;margin:2px 1px;padding:2px;}}
QScrollBar::handle:vertical {{background:{scroll_thumb};border-radius:5px;min-height:44px;}}
QScrollBar::handle:vertical:hover {{background:{muted};}}
QScrollBar::handle:vertical:pressed {{background:{accent};}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{height:0;border:none;background:transparent;}}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{background:transparent;}}
QScrollBar:horizontal {{background:{scroll_track};border:none;border-radius:7px;height:14px;margin:1px 2px;padding:2px;}}
QScrollBar::handle:horizontal {{background:{scroll_thumb};min-width:44px;border-radius:5px;}}
QScrollBar::handle:horizontal:hover {{background:{muted};}}
QScrollBar::handle:horizontal:pressed {{background:{accent};}}
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{width:0;border:none;background:transparent;}}
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal {{background:transparent;}}

QSplitter::handle {{background:transparent;}}
QSplitter::handle:hover {{background:{soft};border-radius:4px;}}

QMenu {{border-radius:12px;background:{surface};border:1px solid {border};padding:5px;}}
QMenu::item {{padding:8px 18px;border-radius:8px;}}
QMenu::item:selected {{background:{soft};color:{ink};}}

QToolTip {{background:{th.c['TIPBG']};color:{th.c['TIPFG']};padding:7px 11px;border:none;border-radius:8px;}}
QDialog#commandPalette {{background:{surface};border:1px solid {border2};border-radius:16px;}}
QLineEdit#paletteSearch {{font-size:{px(15)}px;padding:11px 16px;border-radius:12px;}}
'''
