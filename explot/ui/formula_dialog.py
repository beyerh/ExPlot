"""Calculate a column: a formula over the other columns of the sheet, kept up to date when they change."""
import html

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QCheckBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QLineEdit,
                               QVBoxLayout)

from ..core import formula as F


class FormulaDialog(QDialog):
    def __init__(self, df, name="", expr="", parent=None):
        super().__init__(parent)
        self.setWindowTitle("Calculate a column")
        self.df = df
        self.old = name
        v = QVBoxLayout(self)
        intro = QLabel("A column calculated from the others, e.g. <b>Firefly / Renilla * 100</b>, "
                       "<b>log2([Value 2] / [Value 1])</b> or <b>(Signal - Background) / Cells</b>. "
                       "It follows changes of those columns (also from the Plates tab).")
        intro.setWordWrap(True)
        v.addWidget(intro)
        form = QFormLayout()
        self.name = QLineEdit(name)
        self.name.setPlaceholderText("name of the new column")
        self.expr = QLineEdit(expr)
        self.expr.setPlaceholderText("e.g. Firefly / Renilla * 100")
        self.expr.setMinimumWidth(420)
        form.addRow("Column", self.name)
        form.addRow("Formula", self.expr)
        v.addLayout(form)
        cols = [str(c) for c in df.columns if str(c) != name]
        names = QLabel("Columns: " + ", ".join(html.escape(c if c.isidentifier() else f"[{c}]") for c in cols)
                       + "<br>Names with spaces or brackets in [ ]. + − * / ** ( ), log, log2, log10, sqrt, exp, "
                       "abs, min, max, where(condition, a, b).")
        names.setWordWrap(True)
        names.setTextInteractionFlags(Qt.TextSelectableByMouse)
        names.setStyleSheet("color: palette(placeholder-text);")
        v.addWidget(names)
        self.preview = QLabel("")
        self.preview.setWordWrap(True)
        v.addWidget(self.preview)
        self.remove = QCheckBox("No longer calculate it (keep the values as they are)")
        self.remove.setVisible(bool(expr))
        v.addWidget(self.remove)
        self.buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        v.addWidget(self.buttons)
        for w in (self.name, self.expr):
            w.textChanged.connect(self._check)
        self.remove.toggled.connect(self._check)
        self._check()

    def _check(self):
        name = self.name.text().strip()
        ok, msg = True, ""
        if self.remove.isChecked():
            msg = "The values stay, but no longer follow the other columns."
        elif not name:
            ok, msg = False, "Name the column."
        elif name != self.old and name in [str(c) for c in self.df.columns]:
            ok, msg = False, f"There is already a column '{name}'."
        elif self.expr.text().strip():
            out, err = F.apply_columns(self.df, {name: self.expr.text()})
            if err:
                ok, msg = False, err[name]
            else:
                vals = out[name].dropna()
                msg = (f"{len(vals)} of {len(out)} rows: " + ", ".join(f"{x:.4g}" for x in vals.head(5))
                       + (" …" if len(vals) > 5 else "")) if len(vals) else "No row gives a number yet."
        else:
            ok = False
        color = "#c0392b" if not ok and msg else "palette(text)"
        self.preview.setStyleSheet(f"color: {color};")
        self.preview.setText(msg)
        self.buttons.button(QDialogButtonBox.Ok).setEnabled(ok)

    def result_value(self):
        """(column, formula or None to stop calculating it)."""
        return self.name.text().strip(), (None if self.remove.isChecked() else self.expr.text().strip())
