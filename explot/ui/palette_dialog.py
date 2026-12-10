"""Manage palettes (graphs with groups) and single colours (graphs without groups).

Built-in entries cannot be changed but can be copied; your own are saved in palettes.json and are
available in every graph and project, for consistent colours over years of figures.
"""

from PySide6.QtCore import QSize, Qt, Signal
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QColorDialog, QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QInputDialog, QLabel, QListWidget,
    QListWidgetItem, QMessageBox, QPushButton, QTabWidget, QToolButton, QVBoxLayout, QWidget,
)

from .. import palettes as lib


def strip_icon(colors, w=64, h=14):
    """An icon showing the colours side by side."""
    pix = QPixmap(w, h)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    n = max(1, len(colors))
    for i, c in enumerate(colors):
        x0, x1 = round(i * w / n), round((i + 1) * w / n)
        p.fillRect(x0, 0, x1 - x0, h, QColor(c))
    p.setPen(QColor("#9a9a9a"))
    p.drawRect(0, 0, w - 1, h - 1)
    p.end()
    return QIcon(pix)


def fill_palette_combo(combo, current=None):
    """Your palettes first (if any), then the built-in ones, each with its colours."""
    current = current or combo.currentText() or lib.DEFAULT_PALETTE
    combo.blockSignals(True)
    combo.clear()
    combo.setIconSize(QSize(64, 14))
    user = lib.load_user()["palettes"]
    for name, cols in user.items():
        combo.addItem(strip_icon(cols), name)
    if user:
        combo.insertSeparator(combo.count())
    for name, cols in lib.BUILTIN_PALETTES.items():
        if name not in user:
            combo.addItem(strip_icon(cols), name)
    combo.setCurrentText(current if combo.findText(current) >= 0 else lib.DEFAULT_PALETTE)
    combo.blockSignals(False)


def fill_color_combo(combo, current=None):
    current = current or combo.currentText() or lib.DEFAULT_COLOR
    combo.blockSignals(True)
    combo.clear()
    combo.setIconSize(QSize(14, 14))
    for name, c in lib.colors().items():
        combo.addItem(strip_icon([c], 14, 14), name)
    combo.insertSeparator(combo.count())
    combo.addItem(lib.PER_CATEGORY)
    if combo.findText(current) < 0 and lib._hex(current):
        combo.insertItem(0, strip_icon([current], 14, 14), current)
    combo.setCurrentText(current if combo.findText(current) >= 0 else lib.DEFAULT_COLOR)
    combo.blockSignals(False)


class ChipRow(QWidget):
    """The colours of one palette as buttons: click to change, right-click to remove, + to add."""
    changed = Signal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.lay = QHBoxLayout(self)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(3)
        self.colors, self.editable = [], False

    def set_colors(self, colors, editable):
        self.colors, self.editable = list(colors), editable
        while self.lay.count():
            w = self.lay.takeAt(0).widget()
            if w:
                w.deleteLater()
        for i, c in enumerate(self.colors):
            b = QToolButton()
            b.setFixedSize(26, 26)
            b.setStyleSheet(f"QToolButton {{ background: {c}; border: 1px solid #888; border-radius: 3px; }}")
            b.setToolTip(f"{c}" + ("  (click: change, right-click: remove)" if editable else ""))
            b.setEnabled(True)
            if editable:
                b.clicked.connect(lambda _=False, k=i: self._change(k))
                b.setContextMenuPolicy(Qt.CustomContextMenu)
                b.customContextMenuRequested.connect(lambda _p, k=i: self._remove(k))
            self.lay.addWidget(b)
        if editable:
            add = QToolButton(text="+", toolTip="Add a colour")
            add.setFixedSize(26, 26)
            add.clicked.connect(self._add)
            self.lay.addWidget(add)
        self.lay.addStretch(1)

    def _change(self, k):
        c = QColorDialog.getColor(QColor(self.colors[k]), self, "Colour")
        if c.isValid():
            self.colors[k] = c.name()
            self.changed.emit(self.colors)

    def _remove(self, k):
        if len(self.colors) > 1:
            del self.colors[k]
            self.changed.emit(self.colors)

    def _add(self):
        c = QColorDialog.getColor(QColor(self.colors[-1] if self.colors else "#000000"), self, "Add colour")
        if c.isValid():
            self.colors.append(c.name())
            self.changed.emit(self.colors)


class PaletteDialog(QDialog):
    def __init__(self, parent=None, tab=0):
        super().__init__(parent)
        self.setWindowTitle("Palettes and colours")
        self.resize(560, 460)
        self.user = lib.load_user()
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        lay.addWidget(tabs)
        self.pages = {}
        for key, title, hint in (
                ("palettes", "Palettes (groups)", "Used in order for the groups of a graph; repeated when there "
                                                  "are more groups than colours."),
                ("colors", "Single colours (no groups)", "One colour for all bars, boxes or points of a graph "
                                                         "without groups.")):
            page = QWidget()
            v = QVBoxLayout(page)
            v.addWidget(QLabel(hint, objectName="muted", wordWrap=True))
            h = QHBoxLayout()
            lst = QListWidget()
            lst.setIconSize(QSize(64, 14) if key == "palettes" else QSize(14, 14))
            h.addWidget(lst, 1)
            side = QVBoxLayout()
            buttons = {}
            for name in ("New", "Copy", "Rename", "Delete"):
                b = QPushButton(name)
                side.addWidget(b)
                buttons[name] = b
            side.addStretch(1)
            h.addLayout(side)
            v.addLayout(h)
            chips = ChipRow()
            v.addWidget(chips)
            note = QLabel(objectName="muted", wordWrap=True)
            v.addWidget(note)
            tabs.addTab(page, title)
            pg = dict(list=lst, chips=chips, note=note, buttons=buttons)
            self.pages[key] = pg
            lst.currentRowChanged.connect(lambda _r, k=key: self._selected(k))
            chips.changed.connect(lambda cols, k=key: self._edited(k, cols))
            buttons["New"].clicked.connect(lambda _=False, k=key: self._new(k))
            buttons["Copy"].clicked.connect(lambda _=False, k=key: self._copy(k))
            buttons["Rename"].clicked.connect(lambda _=False, k=key: self._rename(k))
            buttons["Delete"].clicked.connect(lambda _=False, k=key: self._delete(k))
            self._fill(key)
        tabs.setCurrentIndex(tab)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(self.reject)
        bb.accepted.connect(self.accept)
        lay.addWidget(bb)

    # ------------------------------------------------------------ helpers
    def _builtin(self, key):
        return lib.BUILTIN_PALETTES if key == "palettes" else lib.BUILTIN_COLORS

    def _value(self, key, name):
        v = self.user[key].get(name, self._builtin(key).get(name))
        return v if key == "palettes" else [v]

    def _fill(self, key, select=None):
        lst = self.pages[key]["list"]
        lst.blockSignals(True)
        lst.clear()
        names = list(self.user[key]) + [n for n in self._builtin(key) if n not in self.user[key]]
        for n in names:
            it = QListWidgetItem(strip_icon(self._value(key, n), *((64, 14) if key == "palettes" else (14, 14))),
                                 n)
            it.setData(Qt.UserRole, n)
            lst.addItem(it)
        lst.blockSignals(False)
        row = names.index(select) if select in names else 0
        lst.setCurrentRow(row)
        self._selected(key)

    def _current(self, key):
        it = self.pages[key]["list"].currentItem()
        return it.data(Qt.UserRole) if it else None

    def _selected(self, key):
        pg, name = self.pages[key], self._current(key)
        if name is None:
            return
        own = name in self.user[key]
        pg["chips"].set_colors(self._value(key, name), own)
        pg["buttons"]["Rename"].setEnabled(own)
        pg["buttons"]["Delete"].setEnabled(own)
        pg["note"].setText("Your own: click a colour to change it, right-click to remove it, + to add one."
                           if own else "Built-in: make a copy to change it.")

    def _save(self, key, select):
        lib.save_user(self.user)
        self._fill(key, select)

    def _ask_name(self, key, title, default):
        name, ok = QInputDialog.getText(self, title, "Name:", text=default)
        name = name.strip()
        if not ok or not name:
            return None
        if name in self.user[key] or name in self._builtin(key):
            QMessageBox.warning(self, title, f"'{name}' exists already.")
            return None
        return name

    # ------------------------------------------------------------ actions
    def _new(self, key):
        name = self._ask_name(key, "New palette" if key == "palettes" else "New colour", "My palette"
                              if key == "palettes" else "My colour")
        if not name:
            return
        if key == "palettes":
            self.user[key][name] = list(lib.BUILTIN_PALETTES["Okabe-Ito"][:4])
        else:
            c = QColorDialog.getColor(QColor("#3366aa"), self, name)
            if not c.isValid():
                return
            self.user[key][name] = c.name()
        self._save(key, name)

    def _copy(self, key):
        src = self._current(key)
        if src is None:
            return
        name = self._ask_name(key, "Copy", f"{src} (mine)")
        if name:
            v = self._value(key, src)
            self.user[key][name] = list(v) if key == "palettes" else v[0]
            self._save(key, name)

    def _rename(self, key):
        old = self._current(key)
        if old not in self.user[key]:
            return
        name = self._ask_name(key, "Rename", old)
        if name:
            self.user[key] = {(name if k == old else k): v for k, v in self.user[key].items()}
            self._save(key, name)

    def _delete(self, key):
        name = self._current(key)
        if name in self.user[key] and QMessageBox.question(
                self, "Delete", f"Delete '{name}'? Graphs that use it fall back to the default.") == \
                QMessageBox.Yes:
            del self.user[key][name]
            self._save(key, None)

    def _edited(self, key, cols):
        name = self._current(key)
        if name in self.user[key]:
            self.user[key][name] = list(cols) if key == "palettes" else cols[0]
            self._save(key, name)


def save_as_palette(parent, colors):
    """Store the colours now in a graph (palette plus your own picks) as a new palette."""
    name, ok = QInputDialog.getText(parent, "Save colours as palette",
                                    "Name of the new palette (the colours of this graph, in order):",
                                    text="My palette")
    name = name.strip()
    if not ok or not name:
        return None
    user = lib.load_user()
    if name in lib.BUILTIN_PALETTES:
        QMessageBox.warning(parent, "Save palette", f"'{name}' is a built-in palette: choose another name.")
        return None
    if name in user["palettes"] and QMessageBox.question(parent, "Save palette", f"Replace '{name}'?") != \
            QMessageBox.Yes:
        return None
    user["palettes"][name] = list(colors)
    lib.save_user(user)
    return name


__all__ = ["PaletteDialog", "fill_palette_combo", "fill_color_combo", "save_as_palette", "strip_icon",
           "QComboBox"]
