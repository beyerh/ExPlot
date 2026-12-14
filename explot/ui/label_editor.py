"""Label editor: superscript, subscript, bold, italic, Greek letters, symbols and units, with a live preview.

Formatting uses matplotlib math text between $ signs (as ExPlot 0.8 did), so labels from old projects
still work: Concentration ($\\mu$M), Rate (s$^{-1}$), $\\mathbf{Bold}$.  Greek letters and symbols are
inserted as plain characters, which keeps them in the graph's font.
"""

from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QImage, QPixmap
from PySide6.QtWidgets import (
    QDialog, QDialogButtonBox, QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QPushButton, QToolButton,
    QVBoxLayout, QWidget,
)

from ..labels import math_rc, plain, safe  # noqa: E402

GREEK = "αβγδεζηθικλμνξπρστφχψω" + "ΓΔΘΛΞΠΣΦΨΩ"
SYMBOLS = ["±", "×", "·", "°", "°C", "‰", "%", "→", "≤", "≥", "≈", "∞", "Å", "√", "′", "″"]


def _in_math(text, pos):
    return text[:pos].replace("\\$", "").count("$") % 2 == 1


class LabelEditor(QDialog):
    def __init__(self, text, title="Label", font="Arial", font_size=10, vertical=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Format {title}")
        self.font, self.font_size, self.vertical = font, font_size, vertical
        lay = QVBoxLayout(self)
        self.edit = QLineEdit(text)
        self.edit.setMinimumWidth(460)
        lay.addWidget(self.edit)
        self.preview = QLabel(alignment=Qt.AlignCenter)
        self.preview.setMinimumHeight(110 if not vertical else 200)
        self.preview.setStyleSheet("background: white; border: 1px solid #ccc;")
        lay.addWidget(self.preview)
        self.message = QLabel(objectName="muted", wordWrap=True)
        lay.addWidget(self.message)

        fmt = QHBoxLayout()
        for label, tip, pre, post in (("x²", "Superscript (select text first)", "^{", "}"),
                                      ("x₂", "Subscript (select text first)", "_{", "}"),
                                      ("B", "Bold", "\\mathbf{", "}"), ("I", "Italic", "\\mathit{", "}")):
            b = QPushButton(label, toolTip=tip)
            b.setFixedWidth(46)
            if label == "B":
                f = b.font()
                f.setBold(True)
                b.setFont(f)
            elif label == "I":
                f = b.font()
                f.setItalic(True)
                b.setFont(f)
            b.clicked.connect(lambda _=False, a=pre, z=post: self.wrap(a, z))
            fmt.addWidget(b)
        nl = QPushButton("↵ New line", toolTip="Start a new line here (written as \\n). Long axis titles "
                                                "also wrap on their own at the length of the axis.")
        nl.clicked.connect(lambda: self.insert("\\n"))
        fmt.addWidget(nl)
        fmt.addStretch(1)
        lay.addLayout(fmt)
        lay.addWidget(self._grid("Greek", list(GREEK), 11))
        lay.addWidget(self._grid("Symbols", SYMBOLS, 8))
        lay.addWidget(QLabel("Formatting is written between $ signs, e.g. Concentration ($\\mu$M), "
                             "Rate (s$^{-1}$). \\n starts a new line. Leave the field empty to use the column name.",
                             objectName="muted", wordWrap=True))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.timer = QTimer(self, singleShot=True, interval=150, timeout=self.update_preview)
        self.edit.textChanged.connect(self.timer.start)
        self.update_preview()

    def _grid(self, title, items, cols):
        box = QGroupBox(title)
        g = QGridLayout(box)
        g.setSpacing(2)
        for i, t in enumerate(items):
            b = QToolButton(text=plain(t))
            b.setToolTip(t)
            b.setMinimumWidth(30)
            b.clicked.connect(lambda _=False, s=t: self.insert(s))
            g.addWidget(b, i // cols, i % cols)
        return box

    def text(self):
        return self.edit.text()

    def insert(self, s):
        """Insert at the cursor; math parts get their own $...$ unless the cursor already is in math."""
        t, pos = self.edit.text(), self.edit.cursorPosition()
        if self.edit.hasSelectedText():
            pos = self.edit.selectionStart()
            t = t[:pos] + t[pos + len(self.edit.selectedText()):]
        if _in_math(t, pos) and "$" in s:
            s = s.replace("$", "")
        self.edit.setText(t[:pos] + s + t[pos:])
        self.edit.setCursorPosition(pos + len(s))
        self.edit.setFocus()

    def wrap(self, pre, post):
        t = self.edit.text()
        if self.edit.hasSelectedText():
            a = self.edit.selectionStart()
            sel = self.edit.selectedText()
        else:
            a, sel = self.edit.cursorPosition(), ""
        body = sel.replace(" ", "\\ ") if pre.startswith("\\math") else sel
        inner = pre + body + post
        new = inner if _in_math(t, a) else f"${inner}$"
        self.edit.setText(t[:a] + new + t[a + len(sel):])
        # cursor inside the braces when nothing was selected, so one can type the exponent
        self.edit.setCursorPosition(a + new.index(post, len(new) - len(post) - (0 if _in_math(t, a) else 1))
                                    if not sel else a + len(new))
        self.edit.setFocus()

    def update_preview(self):
        import matplotlib as mpl
        text = self.edit.text() or "(column name)"
        shown = safe(text).replace("\\n", "\n")
        self.message.setText("" if shown == text else "The $ signs do not pair up into valid formatting, so they "
                             "are shown as plain $ characters.")
        with mpl.rc_context(math_rc(self.font)):
            fig = Figure(figsize=(4.6, 1.3) if not self.vertical else (1.3, 2.6), dpi=110)
            FigureCanvasAgg(fig)
            fig.text(0.5, 0.5, shown, ha="center", va="center", fontsize=self.font_size * 1.6,
                     rotation=90 if self.vertical else 0, family=self.font)
            fig.canvas.draw()
            buf = fig.canvas.buffer_rgba()
            img = QImage(bytes(buf), buf.shape[1], buf.shape[0], QImage.Format_RGBA8888)
        self.preview.setPixmap(QPixmap.fromImage(img))


class LabelField(QWidget):
    """A line edit with a Format… button that opens the label editor."""

    def __init__(self, placeholder="", title="Label", vertical=False, settings=None, parent=None):
        super().__init__(parent)
        self.title, self.vertical, self.settings = title, vertical, settings or (lambda: ("Arial", 10))
        h = QHBoxLayout(self)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(3)
        self.line = QLineEdit(placeholderText=placeholder)
        b = QToolButton(text="Aa", toolTip="Superscript, subscript, Greek letters, symbols and units")
        b.clicked.connect(self.open_editor)
        h.addWidget(self.line, 1)
        h.addWidget(b)

    def open_editor(self):
        font, size = self.settings()
        dlg = LabelEditor(self.line.text(), self.title, font, size, self.vertical, self)
        if dlg.exec():
            self.line.setText(dlg.text())
            self.line.editingFinished.emit()
