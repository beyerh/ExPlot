"""Label editor: italic, bold, superscript, subscript, Greek letters and symbols, edited as formatted text
(select letters, then I, B, x², x₂), with a live preview of the graph's text.

Labels are stored as matplotlib math text between $ signs (as ExPlot 0.8 did), so labels from old projects
still work: Concentration ($\\mu$M), Rate (s$^{-1}$), $\\mathbf{Bold}$.  "Show code" shows that text; a
label with formatting the editor cannot show (e.g. $\\frac{1}{2}$) is edited there.  Greek letters and
symbols are inserted as plain characters, which keeps them in the graph's font.
"""

from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QFont, QImage, QKeySequence, QPixmap, QShortcut, QTextCharFormat
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QDialogButtonBox, QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QPushButton,
    QTextEdit, QToolButton, QVBoxLayout, QWidget,
)

from ..labels import markup, math_rc, newlines, plain, rich_html, rich_ok, safe  # noqa: E402

GREEK = "αβγδεζηθικλμνξπρστφχψω" + "ΓΔΘΛΞΠΣΦΨΩ"
SYMBOLS = ["±", "×", "·", "°", "°C", "‰", "%", "→", "≤", "≥", "≈", "∞", "Å", "√", "′", "″"]
_SUPER, _SUB = QTextCharFormat.VerticalAlignment.AlignSuperScript, QTextCharFormat.VerticalAlignment.AlignSubScript
_NORMAL = QTextCharFormat.VerticalAlignment.AlignNormal


def _in_math(text, pos):
    return text[:pos].replace("\\$", "").count("$") % 2 == 1


def document_markup(doc):
    """The label text of a rich text document: formatted runs become $...$ math text, lines \\n."""
    runs, block = [], doc.begin()
    while block.isValid():
        if runs:
            runs.append(("\n", False, False, ""))
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                f = frag.charFormat()
                fmt = (f.fontItalic(), f.fontWeight() >= QFont.DemiBold,
                       {_SUPER: "^", _SUB: "_"}.get(f.verticalAlignment(), ""))
                for i, piece in enumerate(frag.text().replace("\u2029", "\u2028").split("\u2028")):
                    if i:
                        runs.append(("\n", False, False, ""))
                    runs.append((piece, *fmt))
            it += 1
        block = block.next()
    return markup(runs)


class RichLine(QTextEdit):
    """A few lines of formatted text; pasted text arrives plain."""

    def __init__(self, font, parent=None):
        super().__init__(parent)
        self.setAcceptRichText(False)
        self.setTabChangesFocus(True)
        self.setLineWrapMode(QTextEdit.NoWrap)
        f = QFont(font)
        f.setPointSizeF(max(self.font().pointSizeF(), 10) * 1.25)
        self.document().setDefaultFont(f)
        self.setFixedHeight(int(self.fontMetrics().height() * 1.25 * 3.2) + 12)


class LabelEditor(QDialog):
    def __init__(self, text, title="Label", font="Arial", font_size=10, vertical=False, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Format {title}")
        self.font, self.font_size, self.vertical = font, font_size, vertical
        self._syncing = False
        lay = QVBoxLayout(self)
        self.rich = RichLine(font)
        self.rich.setMinimumWidth(460)
        lay.addWidget(self.rich)
        self.code = QLineEdit(text)
        self.code.setToolTip("The label as stored: formatting between $ signs, \\n for a new line")
        lay.addWidget(self.code)

        fmt = QHBoxLayout()
        self.buttons = {}
        for key, label, tip in (("i", "I", "Italic (Ctrl+I)"), ("b", "B", "Bold (Ctrl+B)"),
                                ("^", "x²", "Superscript (Ctrl+Shift+=)"), ("_", "x₂", "Subscript (Ctrl+=)")):
            b = QPushButton(label, toolTip=tip + ": select letters first, or switch it on and type",
                            checkable=True)
            b.setFixedWidth(46)
            f = b.font()
            f.setBold(key == "b")
            f.setItalic(key == "i")
            b.setFont(f)
            b.clicked.connect(lambda _=False, k=key: self.toggle(k))
            fmt.addWidget(b)
            self.buttons[key] = b
        for seq, key in (("Ctrl+I", "i"), ("Ctrl+B", "b"), ("Ctrl+Shift+=", "^"), ("Ctrl+=", "_")):
            QShortcut(QKeySequence(seq), self, activated=lambda k=key: self.toggle(k))
        nl = QPushButton("↵ New line", toolTip="Start a new line here (Enter does the same). Long axis titles "
                                                "also wrap on their own at the length of the axis.")
        nl.clicked.connect(self.new_line)
        fmt.addWidget(nl)
        fmt.addStretch(1)
        self.show_code = QCheckBox("Show code", toolTip="The label as stored: formatting between $ signs, "
                                                        "e.g. Rate (s$^{-1}$); \\n starts a new line")
        self.show_code.toggled.connect(self.code.setVisible)
        fmt.addWidget(self.show_code)
        lay.addLayout(fmt)

        self.preview = QLabel(alignment=Qt.AlignCenter)
        self.preview.setMinimumHeight(110 if not vertical else 200)
        self.preview.setStyleSheet("background: white; border: 1px solid #ccc;")
        lay.addWidget(self.preview)
        self.message = QLabel(objectName="muted", wordWrap=True)
        lay.addWidget(self.message)
        lay.addWidget(self._grid("Greek", list(GREEK), 11))
        lay.addWidget(self._grid("Symbols", SYMBOLS, 8))
        lay.addWidget(QLabel("Select letters and press I, B, x² or x₂ to format them. Leave the field empty "
                             "to use the column name.", objectName="muted", wordWrap=True))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

        self.timer = QTimer(self, singleShot=True, interval=150, timeout=self.update_preview)
        self.code.textChanged.connect(self.timer.start)
        self.code.textEdited.connect(self._code_edited)
        self.rich.textChanged.connect(self._rich_edited)
        self.rich.currentCharFormatChanged.connect(self._show_format)
        self._code_edited(text)
        self.code.setVisible(not self.rich_mode)
        self.show_code.setChecked(not self.rich_mode)
        self.rich.moveCursor(self.rich.textCursor().MoveOperation.End)
        (self.rich if self.rich_mode else self.code).setFocus()
        self.update_preview()

    # -- the two views of the text ------------------------------------------------------------------
    def _code_edited(self, text):
        """The code was typed in: show it formatted, if the editor can."""
        self.rich_mode = rich_ok(text)
        self._syncing = True
        if self.rich_mode:
            self.rich.setHtml(rich_html(text))
        else:
            self.rich.setPlainText(newlines(plain(text)))
        self._syncing = False
        self.rich.setReadOnly(not self.rich_mode)
        for b in self.buttons.values():
            b.setCheckable(self.rich_mode)

    def _rich_edited(self):
        if self._syncing or not self.rich_mode:
            return
        self.code.setText(document_markup(self.rich.document()))

    def _show_format(self, f):
        if not self.rich_mode:
            return
        self.buttons["i"].setChecked(f.fontItalic())
        self.buttons["b"].setChecked(f.fontWeight() >= QFont.DemiBold)
        self.buttons["^"].setChecked(f.verticalAlignment() == _SUPER)
        self.buttons["_"].setChecked(f.verticalAlignment() == _SUB)

    def text(self):
        return self.code.text()

    # -- editing -----------------------------------------------------------------------------------
    def toggle(self, key):
        """Italic, bold, super- or subscript on the selected letters, or on what is typed next."""
        if not self.rich_mode:
            self.wrap(*{"i": ("\\mathit{", "}"), "b": ("\\mathbf{", "}"), "^": ("^{", "}"),
                        "_": ("_{", "}")}[key])
            return
        c = self.rich.textCursor()
        cur = c.charFormat() if c.hasSelection() else self.rich.currentCharFormat()
        f = QTextCharFormat()
        if key == "i":
            f.setFontItalic(not cur.fontItalic())
        elif key == "b":
            f.setFontWeight(QFont.Normal if cur.fontWeight() >= QFont.DemiBold else QFont.Bold)
        else:
            want = _SUPER if key == "^" else _SUB
            f.setVerticalAlignment(_NORMAL if cur.verticalAlignment() == want else want)
        if c.hasSelection():
            c.mergeCharFormat(f)
        self.rich.mergeCurrentCharFormat(f)
        self._show_format(self.rich.currentCharFormat())
        self.rich.setFocus()

    def new_line(self):
        if self.rich_mode:
            self.rich.textCursor().insertBlock()
            self.rich.setFocus()
        else:
            self.insert("\\n")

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

    def insert(self, s):
        """Insert at the cursor (in the code: math parts get their own $...$ unless already in math)."""
        if self.rich_mode and "$" not in s:
            self.rich.insertPlainText(s)
            self.rich.setFocus()
            return
        t, pos = self.code.text(), self.code.cursorPosition()
        if self.code.hasSelectedText():
            pos = self.code.selectionStart()
            t = t[:pos] + t[pos + len(self.code.selectedText()):]
        if _in_math(t, pos) and "$" in s:
            s = s.replace("$", "")
        self.code.setText(t[:pos] + s + t[pos:])
        self._code_edited(self.code.text())
        self.code.setCursorPosition(pos + len(s))
        self.code.setFocus()

    def wrap(self, pre, post):
        """Code view: wrap the selected code in a formatting command."""
        t = self.code.text()
        if self.code.hasSelectedText():
            a = self.code.selectionStart()
            sel = self.code.selectedText()
        else:
            a, sel = self.code.cursorPosition(), ""
        body = sel.replace(" ", "\\ ") if pre.startswith("\\math") else sel
        inner = pre + body + post
        new = inner if _in_math(t, a) else f"${inner}$"
        self.code.setText(t[:a] + new + t[a + len(sel):])
        self._code_edited(self.code.text())
        # cursor inside the braces when nothing was selected, so one can type the exponent
        self.code.setCursorPosition(a + new.index(post, len(new) - len(post) - (0 if _in_math(t, a) else 1))
                                    if not sel else a + len(new))
        self.code.setFocus()

    def update_preview(self):
        import matplotlib as mpl
        text = self.code.text() or "(column name)"
        shown = newlines(safe(text))
        if not self.rich_mode and rich_ok(text) is False and safe(text) == text:
            msg = "This label uses formatting the editor cannot show as text: edit it in the code."
        elif safe(text) != text:
            msg = "The $ signs do not pair up into valid formatting, so they are shown as plain $ characters."
        else:
            msg = ""
        self.message.setText(msg)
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
