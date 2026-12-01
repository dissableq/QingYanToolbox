"""The 3.4 workspace: semantic styling shared by every page."""
import re
from pathlib import Path
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QWidget, QLabel, QPushButton, QFrame, QApplication
from app import icons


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
    """Keep active sidebar item icon pure white and inactive items muted."""
    cur = main.nav.currentRow()
    for i in range(main.nav.count()):
        item = main.nav.item(i)
        name = item.text()
        color = '#FFFFFF' if i == cur else '#C4CDE0'
        item.setIcon(icons.get_icon(icons.NAV_ICONS.get(name, 'star'), 20, color))


def apply_design(main):
    th = main.theme
    for page in main.pages:
        for name, widget in vars(page).items():
            if name != 'main' and isinstance(widget, QWidget) and not widget.objectName():
                widget.setObjectName(type(page).__name__ + '_' + name)
    for widget in main.findChildren(QWidget):
        css = widget.styleSheet()
        if not widget.property('design_prepared'):
            if isinstance(widget, QLabel) and not widget.property('role'):
                size = re.search(r'font-size:\s*(\d+)px', css)
                if size and int(size[1]) >= 19:
                    widget.setProperty('role', 'title')
                elif ('font-weight:600' in css or 'font-weight:700' in css):
                    widget.setProperty('role', 'section')
                elif 'color:' in css:
                    widget.setProperty('role', 'muted')
            if isinstance(widget, QPushButton) and 'color:white' in css:
                widget.setProperty('accent', True)
            if (type(widget) is QFrame and 'background:' in css
                    and not widget.objectName()):
                widget.setProperty('card', True)
            widget.setProperty('design_prepared', True)
        if css and not widget.property('keepStyle'):
            widget.setStyleSheet('')
    main.logo_btn.setText('青雁   ·   文件工作台')
    main.logo_btn.setObjectName('brand')
    main.nav.setObjectName('navigation')
    main.nav.setFixedWidth(206)
    main.nav.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    update_nav_icons(main)
    if hasattr(main, '_refresh_header_icons'):
        main._refresh_header_icons()
    app = QApplication.instance()
    if app is not None:
        app.setStyleSheet(stylesheet(th))
    for page in main.pages:
        if hasattr(page, '_entries'):
            from app.home_workspace import refresh_home
            refresh_home(page)
        if hasattr(page, '_update_summary'):
            page._update_summary()
        for attr in ('run_hint', 'result_banner', 'file_box'):
            w = getattr(page, attr, None)
            if w is not None:
                repolish(w)
        if hasattr(page, 'sync_theme_controls'):
            page.sync_theme_controls()


def stylesheet(th):
    dark = th.mode == 'dark'
    bg = '#111722' if dark else '#F5F6FA'
    surface = '#1B2433' if dark else '#FFFFFF'
    border = '#303E54' if dark else '#E3E8F1'
    ink = '#E8EDF7' if dark else '#17233A'
    muted = '#A3B0C7' if dark else '#64748B'
    soft = '#253653' if dark else '#EDF2FF'
    accent = th.ACCENT
    accent_dark = th.c.get('ACCENT_DARK', accent)
    okc = th.OKC
    warnc = th.WARNC
    failc = th.FAILC
    px = th.px
    assets = (Path(__file__).parent / 'assets').as_posix()
    return f'''
QWidget {{font-family:"Microsoft YaHei UI";font-size:{px(13)}px;color:{ink};}}
QMainWindow, QDialog {{background:{bg};}}
QWidget#workspace {{background:{bg};}}
QFrame#appHeader {{background:{surface};border-bottom:1px solid {border};}}
QFrame#taskFooter {{background:{surface};border-top:1px solid {border};}}
QLabel {{background:transparent;}}
QLabel[role="title"] {{font-size:{px(22)}px;font-weight:700;color:{ink};}}
QLabel[role="section"] {{font-size:{px(14)}px;font-weight:600;color:{ink};}}
QLabel[role="muted"] {{color:{muted};}}
QLabel[role="eyebrow"] {{color:{accent};font-size:{px(11)}px;font-weight:700;letter-spacing:2px;}}
QLabel[role="badge"] {{
  background:{soft};color:{accent if not dark else th.ACCENT_BRIGHT};
  border-radius:8px;padding:2px 8px;font-size:{px(11)}px;font-weight:600;
}}
QLabel[role="runHint"] {{
  background:{surface};border:1px solid {border};border-left:4px solid {muted};
  border-radius:10px;padding:8px 12px;font-size:{px(12)}px;color:{muted};
}}
QLabel[role="runHint"][tone="ok"] {{border-left-color:{okc};color:{okc};}}
QLabel[role="runHint"][tone="warn"] {{border-left-color:{warnc};color:{warnc};}}
QFrame[role="resultBanner"] {{
  background:{surface};border:1px solid {border};border-left:4px solid {okc};
  border-radius:12px;
}}
QFrame[role="resultBanner"][tone="fail"] {{border-left-color:{failc};}}
QPushButton#brand {{font-size:{px(17)}px;font-weight:700;color:{ink};border:none;background:transparent;text-align:left;padding:4px 6px;}}
QPushButton#brand:hover {{color:{accent if not dark else th.ACCENT_BRIGHT};}}
QListWidget#navigation {{background:#23263D;border:none;border-radius:20px;padding:12px 8px;}}
QListWidget#navigation::item {{color:#C4CDE0;padding:9px 12px;margin:2px 1px;border-radius:12px;}}
QListWidget#navigation::item:hover {{background:#2C3554;color:#FFFFFF;}}
QListWidget#navigation::item:selected {{background:{accent};color:#FFFFFF;font-weight:600;}}
QListWidget#navigation QScrollBar:vertical {{background:transparent;width:6px;margin:6px 2px;}}
QListWidget#navigation QScrollBar::handle:vertical {{background:rgba(255,255,255,0.22);border-radius:3px;min-height:28px;}}
QListWidget#navigation QScrollBar::handle:vertical:hover {{background:rgba(255,255,255,0.38);}}
QListWidget#navigation QScrollBar::add-line:vertical, QListWidget#navigation QScrollBar::sub-line:vertical {{height:0;}}
QScrollArea {{border:none;background:transparent;}}
QScrollArea > QWidget > QWidget {{background:transparent;}}
QGroupBox, QFrame[card="true"] {{background:{surface};border:1px solid {border};border-radius:18px;}}
QGroupBox {{margin-top:16px;padding:16px 14px 12px;}}
QGroupBox::title {{subcontrol-origin:margin;left:14px;padding:0 6px;color:{ink};font-weight:600;}}
QGroupBox[dragActive="true"] {{border:2px dashed {accent};background:{soft};}}
QLineEdit, QPlainTextEdit, QSpinBox, QDoubleSpinBox, QComboBox {{background:{surface};border:1px solid {border};border-radius:10px;padding:6px 10px;min-height:22px;selection-background-color:{accent};}}
QLineEdit:focus,QPlainTextEdit:focus,QComboBox:focus,QSpinBox:focus,QDoubleSpinBox:focus {{border:1px solid {accent};}}
QLineEdit[tableCell="true"] {{border:1px solid transparent;border-radius:6px;background:transparent;padding:4px 8px;min-height:20px;}}
QLineEdit[tableCell="true"]:focus {{border:1px solid {accent};background:{surface};}}
QLineEdit[dragActive="true"] {{border:2px dashed {accent};background:{soft};}}
QFrame[toolCard="true"] {{background:{surface};border:1px solid {border};border-radius:16px;}}
QFrame[toolCard="true"]:hover {{border-color:{accent};background:{surface};}}
QPushButton[cardTitle="true"] {{background:transparent;border:none;text-align:left;font-size:{px(14)}px;font-weight:600;padding:0;color:{ink};}}
QPushButton[cardTitle="true"]:hover {{color:{accent if not dark else th.ACCENT_BRIGHT};}}
QPushButton[favorite="true"] {{padding:3px 10px;background:{bg};border:1px solid transparent;border-radius:12px;color:{muted};font-size:{px(11)}px;}}
QPushButton[favorite="true"]:hover {{border-color:{accent};color:{accent if not dark else th.ACCENT_BRIGHT};}}
QPushButton[favorite="true"]:checked {{background:{soft};color:{accent if not dark else th.ACCENT_BRIGHT};font-weight:600;}}
QLabel[role="emptyHint"] {{background:{surface};border:1px dashed {border};border-radius:14px;padding:12px 16px;color:{muted};}}
QFrame[actionBar="true"] {{background:{surface};border:1px solid {border};border-radius:18px;}}
QLineEdit#featureSearch {{font-size:{px(14)}px;padding:10px 14px;border-radius:12px;}}
QComboBox::drop-down {{width:22px;border:none;}}
QComboBox::down-arrow {{image:url("{assets}/chevron.svg");width:12px;height:12px;}}
QComboBox QAbstractItemView {{background:{surface};color:{ink};selection-background-color:{soft};selection-color:{ink};}}
QPushButton {{background:{surface};border:1px solid {border};border-radius:10px;padding:7px 14px;}}
QPushButton:hover {{background:{soft};border-color:{accent};}}
QPushButton:pressed {{background:{soft};}}
QPushButton[accent="true"] {{background:{accent};color:white;border:1px solid {accent};font-weight:600;}}
QPushButton[accent="true"]:hover {{background:{accent_dark};border-color:{accent_dark};}}
QPushButton:disabled {{background:{bg};color:{muted};border-color:{border};}}
QPushButton[accent="true"]:disabled {{background:{border};color:{muted};border-color:{border};}}
QPushButton[compact="true"] {{padding:0;}}
QPushButton[headerBtn="true"] {{padding:6px 12px;border-radius:10px;font-size:{px(12)}px;}}
QPushButton[iconBtn="true"] {{padding:6px 9px;border-radius:10px;}}
QPushButton[chip="true"] {{
  padding:5px 12px;border-radius:14px;font-size:{px(12)}px;
  background:{surface};border:1px solid {border};color:{muted};
}}
QPushButton[chip="true"]:hover {{border-color:{accent};color:{ink};background:{soft};}}
QPushButton[chip="true"]:checked {{
  background:{soft};border-color:{accent};
  color:{accent if not dark else th.ACCENT_BRIGHT};font-weight:600;
}}
QPushButton[feature="true"] {{text-align:left;padding:12px 14px;background:{surface};font-weight:500;}}
QPushButton[feature="true"]:hover {{background:{soft};border-color:{accent};}}
QPushButton[category="true"]:checked {{background:{soft};color:{accent};border-color:{accent};}}
QTableWidget,QListWidget,QTreeWidget {{background:{surface};alternate-background-color:{bg};border:1px solid {border};border-radius:12px;gridline-color:{border};outline:none;}}
QTableWidget::item {{padding:7px 8px;}}
QTableWidget::item:selected,QListWidget::item:selected {{background:{soft};color:{ink};}}
QListWidget::item {{padding:7px 8px;}}
QHeaderView::section {{background:{surface};color:{muted};padding:9px 10px;border:none;border-bottom:1px solid {border};font-weight:600;}}
QCheckBox {{spacing:6px;}}
QCheckBox::indicator {{width:16px;height:16px;border:1px solid {muted};border-radius:4px;background:{surface};}}
QCheckBox::indicator:checked {{background:{accent};border-color:{accent};image:url("{assets}/check.svg");}}
QProgressBar {{background:{soft};border:none;border-radius:5px;text-align:center;color:{muted};}}
QProgressBar::chunk {{background:{accent};border-radius:5px;}}
QTabWidget::pane {{border:1px solid {border};background:{surface};border-radius:12px;}}
QTabBar::tab {{padding:9px 16px;background:{bg};color:{muted};border-top-left-radius:8px;border-top-right-radius:8px;}}
QTabBar::tab:selected {{background:{surface};color:{accent if not dark else th.ACCENT_BRIGHT};border-bottom:2px solid {accent};font-weight:600;}}
QScrollBar:vertical {{background:transparent;width:8px;margin:2px;}}
QScrollBar::handle:vertical {{background:{border};border-radius:4px;min-height:30px;}}
QScrollBar::handle:vertical:hover {{background:{muted};}}
QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical {{height:0;}}
QScrollBar:horizontal {{background:transparent;height:8px;margin:2px;}}
QScrollBar::handle:horizontal {{background:{border};min-width:30px;border-radius:4px;}}
QScrollBar::add-line:horizontal,QScrollBar::sub-line:horizontal {{width:0;}}
QSplitter::handle {{background:transparent;}}
QSplitter::handle:hover {{background:{soft};border-radius:3px;}}
QMenu {{border-radius:12px;background:{surface};border:1px solid {border};padding:5px;}}
QMenu::item {{padding:8px 20px;border-radius:6px;}}
QMenu::item:selected {{background:{soft};color:{ink};}}
QToolTip {{background:#152238;color:#FFFFFF;padding:6px 10px;border:none;border-radius:6px;}}
'''
