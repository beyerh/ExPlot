"""Appearance: themes built from a few colour tokens, one style sheet, and tinted line icons.

Themes: Light, Dark, Graphite (mid grey, for long sessions) and Follow system (Light or Dark as
macOS / Windows is set).  The graph itself is always drawn as it exports: a white sheet on a grey
pasteboard.
"""

import tempfile
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QGuiApplication, QIcon, QPalette

APPEARANCES = ["Light", "Dark", "Graphite", "Follow system"]

# window: side panels; base: inputs; page: pasteboard behind the white sheet
THEMES = {
    "Light": dict(window="#F6F7F9", base="#FFFFFF", alt="#F3F4F6", text="#1C1F23", muted="#69707A",
                  border="#E1E4E8", strong="#C9CED6", hover="#ECEFF3", page="#E6E8EC", accent="#2F6FED",
                  accent_hover="#2560D6", scroll="#C9CED6", header="#3F454D", chrome="#FFFFFF",
                  error_bg="#FDECEA", error_border="#F5C2BC", error_text="#8A1C12",
                  warn_bg="#FFF4D6", warn_text="#6E5200"),
    "Dark": dict(window="#1F2023", base="#2A2C30", alt="#26282B", text="#E7E9EC", muted="#9AA1AA",
                 border="#34373C", strong="#474B52", hover="#30333A", page="#141517", accent="#4C84F3",
                 accent_hover="#3F74DF", scroll="#4A4E55", header="#C9CDD3", chrome="#18191B",
                 error_bg="#3A2224", error_border="#6B3236", error_text="#F2B8B5",
                 warn_bg="#3A3320", warn_text="#F0D48A"),
    "Graphite": dict(window="#3A3B3F", base="#2E2F33", alt="#35363A", text="#ECEDEF", muted="#A9ADB4",
                     border="#4A4B50", strong="#5C5E64", hover="#46474C", page="#2A2B2E", accent="#5A8DF5",
                     accent_hover="#4A7DE6", scroll="#5F6168", header="#D7D9DD", chrome="#333438",
                     error_bg="#4A2C2E", error_border="#7A3C40", error_text="#F5C1BE",
                     warn_bg="#4A4128", warn_text="#F2DA9A"),
}

# Line icons, 24 × 24, drawn with the text colour of the theme
ICONS = {
    "open": "M3 7.5A2.5 2.5 0 0 1 5.5 5H9l2 2h7.5A2.5 2.5 0 0 1 21 9.5v7a2.5 2.5 0 0 1-2.5 2.5h-13A2.5 2.5 0 0 1 3 16.5z",
    "example": "M9 3h6 M10 3v6.5L4.6 18.6A1.6 1.6 0 0 0 6 21h12a1.6 1.6 0 0 0 1.4-2.4L14 9.5V3 M7.2 15h9.6",
    "save": "M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z M7.5 3v5h8V3 M7 21v-7h10v7",
    "export": "M12 15V3 M7.5 7.5 12 3l4.5 4.5 M4 14v4.5A2.5 2.5 0 0 0 6.5 21h11a2.5 2.5 0 0 0 2.5-2.5V14",
    "copy": "M9 9.5A1.5 1.5 0 0 1 10.5 8h8A1.5 1.5 0 0 1 20 9.5v9a1.5 1.5 0 0 1-1.5 1.5h-8A1.5 1.5 0 0 1 9 18.5z "
            "M16 8V5.5A1.5 1.5 0 0 0 14.5 4h-8A1.5 1.5 0 0 0 5 5.5v9A1.5 1.5 0 0 0 6.5 16H9",
    "undo": "M9 14 4 9l5-5 M4 9h10.5a5.5 5.5 0 0 1 0 11H11",
    "redo": "M15 14l5-5-5-5 M20 9H9.5a5.5 5.5 0 0 0 0 11H13",
    "appearance": "M12 3a9 9 0 1 0 0 18a9 9 0 1 0 0-18z M12 3v18",
    "chevron-down": "M6 9l6 6 6-6",
    "chevron-right": "M9 6l6 6-6 6",
    "chevron-up": "M6 15l6-6 6 6",
    "chevron-left": "M15 6l-6 6 6 6",
    "check": "M5 12.5l4.5 4.5L19 7.5",
}
FILLED = {"appearance": "M12 3a9 9 0 0 1 0 18z"}

_current = {"name": "Light", "appearance": "Light"}


def resolve(appearance):
    if appearance == "Follow system":
        hints = QGuiApplication.styleHints()
        try:
            return "Dark" if hints.colorScheme() == Qt.ColorScheme.Dark else "Light"
        except AttributeError:
            return "Light"
    return appearance if appearance in THEMES else "Light"


def tokens():
    return THEMES[_current["name"]]


def appearance():
    return _current["appearance"]


def is_dark():
    return _current["name"] != "Light"


def _cache():
    d = Path(tempfile.gettempdir()) / "explot_icons"
    d.mkdir(exist_ok=True)
    return d


def icon_file(name, color, width=1.8):
    """An SVG file of the icon in the colour (style sheets need a file)."""
    p = _cache() / f"{name}-{color.strip('#')}-{width}.svg"
    if not p.exists():
        fill = f'<path d="{FILLED[name]}" fill="{color}" stroke="none"/>' if name in FILLED else ""
        p.write_text(f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="{color}" '
                     f'stroke-width="{width}" stroke-linecap="round" stroke-linejoin="round">'
                     f'<path d="{ICONS[name]}"/>{fill}</svg>', encoding="utf-8")
    return p.as_posix()


def icon(name, color=None):
    c = tokens()
    ic = QIcon(icon_file(name, color or c["text"]))
    ic.addFile(icon_file(name, c["muted"]), mode=QIcon.Disabled)
    return ic


def apply_theme(app, appearance="Light"):
    if appearance is True:          # older settings: dark mode on / off
        appearance = "Dark"
    elif appearance is False or appearance is None:
        appearance = "Light"
    _current["appearance"] = appearance
    _current["name"] = name = resolve(appearance)
    c = THEMES[name]
    app.setStyle("Fusion")
    pal = QPalette()
    for role, key in ((QPalette.Window, "window"), (QPalette.WindowText, "text"), (QPalette.Base, "base"),
                      (QPalette.AlternateBase, "alt"), (QPalette.Text, "text"), (QPalette.Button, "base"),
                      (QPalette.ButtonText, "text"), (QPalette.ToolTipBase, "base"), (QPalette.ToolTipText, "text"),
                      (QPalette.PlaceholderText, "muted"), (QPalette.Mid, "border"), (QPalette.Midlight, "border"),
                      (QPalette.Dark, "strong"), (QPalette.Light, "base")):
        pal.setColor(role, QColor(c[key]))
    pal.setColor(QPalette.Highlight, QColor(c["accent"]))
    pal.setColor(QPalette.HighlightedText, QColor("#FFFFFF"))
    for role in (QPalette.Text, QPalette.WindowText, QPalette.ButtonText):
        pal.setColor(QPalette.Disabled, role, QColor(c["muted"]))
    app.setPalette(pal)
    down, right, up = (icon_file(n, c["muted"], 2.2) for n in ("chevron-down", "chevron-right", "chevron-up"))
    check = icon_file("check", "#FFFFFF", 3)
    left = icon_file("chevron-left", c["text"], 2.2)
    right_dark = icon_file("chevron-right", c["text"], 2.2)
    app.setStyleSheet(f"""
        * {{ outline: 0; }}
        QWidget {{ font-size: 13px; }}
        QStatusBar, QStatusBar QLabel {{ font-size: 12px; }}
        QPlainTextEdit {{ font-size: 12px; }}
        QMainWindow, QDialog {{ background: {c['window']}; }}
        QMainWindow::separator {{ background: {c['border']}; width: 1px; height: 1px; }}
        QDockWidget {{ color: {c['muted']}; font-size: 11px; font-weight: 600; }}
        QDockWidget::title {{ padding: 7px 12px 5px 12px; background: {c['window']}; text-align: left; }}
        QWidget#dockBody {{ background: {c['window']}; }}
        QMenuBar {{ background: {c['chrome']}; }}
        QMenu {{ background: {c['base']}; border: 1px solid {c['border']}; padding: 4px; border-radius: 6px; }}
        QMenu::item {{ padding: 5px 22px 5px 12px; border-radius: 4px; }}
        QMenu::item:selected {{ background: {c['accent']}; color: white; }}
        QMenu::separator {{ height: 1px; background: {c['border']}; margin: 4px 6px; }}
        QToolBar {{ background: {c['chrome']}; border: none; border-bottom: 1px solid {c['border']};
                    spacing: 2px; padding: 5px 8px; }}
        QToolBar::separator {{ background: {c['border']}; width: 1px; margin: 4px 6px; }}
        QToolBar QToolButton {{ padding: 4px 8px; border: none; border-radius: 6px; background: transparent; }}
        QToolBar QToolButton:hover {{ background: {c['hover']}; }}
        QToolBar QToolButton:pressed, QToolBar QToolButton:checked {{ background: {c['strong']}; }}
        QToolBar QToolButton::menu-indicator {{ image: none; }}
        QStatusBar {{ background: {c['chrome']}; border-top: 1px solid {c['border']}; color: {c['muted']}; }}

        /* inspector sections */
        QGroupBox {{ background: transparent; border: none; border-top: 1px solid {c['border']};
                     margin-top: 26px; padding: 4px 2px 6px 2px; font-weight: 600; font-size: 12px; }}
        QGroupBox::title {{ subcontrol-origin: margin; subcontrol-position: top left; left: 0px;
                     padding: 7px 0 0 0; color: {c['header']}; }}
        QGroupBox QLabel, QGroupBox QCheckBox, QGroupBox QComboBox, QGroupBox QLineEdit,
        QGroupBox QAbstractSpinBox, QGroupBox QPushButton, QGroupBox QListWidget {{ font-weight: 400; font-size: 12px; }}
        QGroupBox#section::indicator {{ width: 12px; height: 12px; border: none; background: transparent;
                     image: url({down}); }}
        QGroupBox#section::indicator:unchecked {{ image: url({right}); }}

        QLabel#muted {{ color: {c['muted']}; font-size: 11px; }}
        QFrame#optionCard {{ border: 1px solid transparent; border-radius: 6px; }}
        QFrame#optionCard[selected="true"] {{ border: 1px solid {c['accent']}; background: {c['hover']}; }}
        QLabel#pipeline {{ background: {c['hover']}; border-left: 3px solid {c['accent']}; border-radius: 4px;
                          padding: 6px 8px; font-size: 12px; }}
        QLabel#figureTitle {{ font-size: 16px; font-weight: 600; }}
        QListWidget#gallery {{ background: {c['page']}; border: none; }}
        QLabel#heading {{ font-size: 22px; font-weight: 700; }}
        QLabel#fileName {{ font-weight: 700; }}

        /* inputs */
        QLineEdit, QAbstractSpinBox, QComboBox {{ border: 1px solid {c['border']}; border-radius: 5px;
                     background: {c['base']}; padding: 3px 7px; min-height: 18px;
                     selection-background-color: {c['accent']}; }}
        QLineEdit:hover, QAbstractSpinBox:hover, QComboBox:hover {{ border-color: {c['strong']}; }}
        QLineEdit:focus, QAbstractSpinBox:focus, QComboBox:focus, QComboBox:on {{ border-color: {c['accent']}; }}
        QLineEdit:disabled, QAbstractSpinBox:disabled, QComboBox:disabled {{ color: {c['muted']};
                     background: {c['alt']}; }}
        QComboBox {{ padding-right: 22px; }}
        QComboBox::drop-down {{ border: none; width: 20px; subcontrol-position: center right; }}
        QComboBox::down-arrow {{ image: url({down}); width: 11px; height: 11px; }}
        QComboBox QAbstractItemView {{ background: {c['base']}; border: 1px solid {c['border']};
                     selection-background-color: {c['accent']}; selection-color: white; padding: 3px; }}
        QAbstractSpinBox {{ padding-right: 18px; }}
        QAbstractSpinBox::up-button, QAbstractSpinBox::down-button {{ border: none; width: 16px;
                     subcontrol-origin: border; background: transparent; }}
        QAbstractSpinBox::up-button {{ subcontrol-position: top right; margin-top: 2px; }}
        QAbstractSpinBox::down-button {{ subcontrol-position: bottom right; margin-bottom: 2px; }}
        QAbstractSpinBox::up-arrow {{ image: url({up}); width: 9px; height: 9px; }}
        QAbstractSpinBox::down-arrow {{ image: url({down}); width: 9px; height: 9px; }}
        QAbstractSpinBox::up-button:hover, QAbstractSpinBox::down-button:hover {{ background: {c['hover']};
                     border-radius: 3px; }}

        QPushButton {{ padding: 4px 12px; border: 1px solid {c['border']}; border-radius: 5px;
                     background: {c['base']}; min-height: 18px; }}
        QPushButton:hover {{ background: {c['hover']}; border-color: {c['strong']}; }}
        QPushButton:pressed {{ background: {c['strong']}; }}
        QPushButton#primary {{ background: {c['accent']}; color: white; border: 1px solid {c['accent']};
                     font-weight: 600; padding: 6px 16px; }}
        QPushButton#primary:hover {{ background: {c['accent_hover']}; }}
        QToolButton {{ border: 1px solid {c['border']}; border-radius: 5px; background: {c['base']};
                     padding: 2px 7px; }}
        QToolButton:hover {{ background: {c['hover']}; border-color: {c['strong']}; }}

        QCheckBox {{ spacing: 7px; }}
        QCheckBox::indicator, QListWidget::indicator, QTableView::indicator {{ width: 14px; height: 14px; border-radius: 4px;
                     border: 1px solid {c['strong']}; background: {c['base']}; }}
        QCheckBox::indicator:hover, QListWidget::indicator:hover, QTableView::indicator:hover {{ border-color: {c['accent']}; }}
        QCheckBox::indicator:checked, QListWidget::indicator:checked,
        QTableView::indicator:checked {{ background: {c['accent']};
                     border-color: {c['accent']}; image: url({check}); }}
        QLabel:disabled, QCheckBox:disabled, QRadioButton:disabled, QPushButton:disabled, QToolButton:disabled,
        QGroupBox:disabled, QListWidget:disabled, QTableWidget:disabled {{ color: {c['muted']}; }}
        QCheckBox::indicator:disabled {{ background: {c['alt']}; border-color: {c['border']}; }}

        QListWidget, QTableView, QPlainTextEdit, QTextEdit {{ border: 1px solid {c['border']}; border-radius: 6px;
                     background: {c['base']}; selection-background-color: {c['accent']}; }}
        QListWidget::item {{ padding: 2px 4px; }}
        QHeaderView::section {{ background: {c['alt']}; border: none; border-right: 1px solid {c['border']};
                     border-bottom: 1px solid {c['border']}; padding: 4px 6px; font-weight: 600; color: {c['header']}; }}
        QTableView {{ gridline-color: {c['border']}; }}

        /* tabs: underline */
        QTabWidget::pane {{ border: none; border-top: 1px solid {c['border']}; top: -1px; }}
        QTabBar {{ qproperty-drawBase: 0; }}
        QTabBar::tab {{ font-size: 13px; padding: 7px 11px 6px 11px; margin-right: 2px; border: none;
                     border-bottom: 2px solid transparent; color: {c['muted']}; background: transparent; }}
        QTabBar::tab:hover {{ color: {c['text']}; }}
        QTabBar QToolButton {{ border: none; border-radius: 0; background: {c['window']}; width: 18px; padding: 0; }}
        QTabBar QToolButton:hover {{ background: {c['hover']}; }}
        QTabBar QToolButton::left-arrow {{ image: url({left}); width: 12px; height: 12px; }}
        QTabBar QToolButton::right-arrow {{ image: url({right_dark}); width: 12px; height: 12px; }}
        QTabBar QToolButton:disabled {{ background: {c['window']}; }}
        QTabBar::tab:selected {{ color: {c['text']}; border-bottom: 2px solid {c['accent']}; font-weight: 600; }}

        QScrollArea#page, QWidget#pageBody {{ background: {c['page']}; border: none; }}
        QWidget#welcome {{ background: {c['window']}; }}
        QScrollBar:vertical {{ width: 10px; background: transparent; margin: 0; }}
        QScrollBar:horizontal {{ height: 10px; background: transparent; margin: 0; }}
        QScrollBar::handle {{ background: {c['scroll']}; border-radius: 4px; min-height: 28px; min-width: 28px;
                     margin: 2px; }}
        QScrollBar::handle:hover {{ background: {c['muted']}; }}
        QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
        QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
        QToolTip {{ background: {c['base']}; color: {c['text']}; border: 1px solid {c['border']}; padding: 4px 6px; }}
        QFrame#errorBox {{ background: {c['error_bg']}; border: 1px solid {c['error_border']}; border-radius: 6px; }}
        QFrame#errorBox QLabel {{ color: {c['error_text']}; }}
        QGroupBox#section[flash="true"] {{ background: {c['hover']}; border-color: {c['accent']}; }}
        QFrame#viewBar {{ background: {c['chrome']}; border-bottom: 1px solid {c['border']}; }}
        QToolButton#segment {{ padding: 3px 12px; border: 1px solid {c['border']}; background: {c['base']};
                               color: {c['muted']}; }}
        QToolButton#segment:checked {{ background: {c['hover']}; color: {c['text']}; border-color: {c['strong']}; }}
        QLabel#tabNote {{ background: {c['base']}; color: {c['text']}; padding: 10px 12px;
                     border-bottom: 1px solid {c['border']}; }}
        QScrollArea#resultColumn, QWidget#resultColumn {{ background: transparent; }}
        QFrame#resultCard {{ background: {c['base']}; border: 1px solid {c['border']}; border-radius: 8px; }}
        QLabel#resultKicker {{ color: {c['muted']}; font-size: 11px; }}
        QLabel#resultTitle {{ font-size: 15px; font-weight: 600; }}
        QLabel#resultStat {{ color: {c['muted']}; font-family: Menlo, Consolas, "DejaVu Sans Mono", monospace;
                            font-size: 11px; }}
        QLabel#chip {{ background: {c['hover']}; color: {c['text']}; border-radius: 4px; padding: 1px 8px;
                      font-size: 11px; }}
        QLabel#infoNote {{ color: {c['muted']}; font-size: 11px; }}
        QLabel#warnNote {{ background: {c['warn_bg']}; color: {c['warn_text']}; border-radius: 5px;
                          padding: 4px 8px; font-size: 11px; }}
        QLabel#errNote {{ background: {c['error_bg']}; color: {c['error_text']}; border-radius: 5px;
                         padding: 4px 8px; font-size: 11px; }}
        QTableWidget#resultTable {{ background: {c['base']}; border: 1px solid {c['border']}; border-radius: 8px;
                                   selection-background-color: {c['hover']}; selection-color: {c['text']}; }}
        QTableWidget#resultTable QHeaderView::section {{ background: {c['base']}; color: {c['muted']};
                     border: none; border-bottom: 1px solid {c['border']}; padding: 3px 6px; font-size: 11px; }}
        QTableWidget#resultTable::item {{ padding: 0 6px; border-bottom: 1px solid {c['alt']}; }}
        QFrame#editBanner {{ background: {c['base']}; border-bottom: 2px solid {c['accent']}; }}
        QFrame#hintNote {{ background: {c['base']}; border: 1px solid {c['border']};
                          border-left: 3px solid {c['accent']}; border-radius: 5px; }}
        QFrame#hintWarn {{ background: {c['warn_bg']}; border: none; border-left: 3px solid {c['warn_text']};
                          border-radius: 5px; }}
        QLabel#hintText {{ color: {c['text']}; font-size: 11px; background: transparent; }}
        QFrame#hintWarn QLabel#hintText {{ color: {c['warn_text']}; }}
        QPushButton#hintButton {{ font-size: 11px; padding: 2px 10px; }}
    """)
    return name


def sheet_shadow(widget):
    """A soft shadow under the white figure sheet, as page-layout programs show paper."""
    from PySide6.QtWidgets import QGraphicsDropShadowEffect
    eff = widget.graphicsEffect()
    if not isinstance(eff, QGraphicsDropShadowEffect):
        eff = QGraphicsDropShadowEffect(widget)
        widget.setGraphicsEffect(eff)
    eff.setBlurRadius(22)
    eff.setOffset(0, 3)
    eff.setColor(QColor(0, 0, 0, 60 if not is_dark() else 150))
