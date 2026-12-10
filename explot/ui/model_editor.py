"""Dialog to view built-in models and create, edit, import and delete your own."""

import numpy as np
from PySide6.QtCore import Qt
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import (
    QDialog, QDialogButtonBox, QFileDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMessageBox, QPlainTextEdit, QPushButton, QSplitter, QVBoxLayout, QWidget,
)

from .. import models as lib
from ..core import fitting

HELP = ("Write the formula as  y = …  using x and the parameter names. Available: + - * / ** ( ), "
        "exp, log (natural), log10, sqrt, abs, sin, cos, tan, pi, e and more. "
        "Parameters: one per line as  name, start value.")


class ModelEditor(QDialog):
    def __init__(self, parent, all_models, builtin_names, current=None):
        super().__init__(parent)
        self.setWindowTitle("Curve-fitting models")
        self.resize(900, 560)
        self.builtin = set(builtin_names)
        self.user = {k: dict(v) for k, v in all_models.items() if k not in self.builtin}
        self.all = all_models
        self.changed = False
        self._editing = None

        self.list = QListWidget()
        self.list.currentItemChanged.connect(self._show)
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 0)
        ll.addWidget(QLabel("Models (built-in models are read-only)", objectName="muted"))
        ll.addWidget(self.list)
        row = QHBoxLayout()
        for text, slot in (("New", self.new), ("Duplicate", self.duplicate), ("Delete", self.delete),
                           ("Import…", self.import_file)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            row.addWidget(b)
            setattr(self, f"b_{text.strip('…').lower()}", b)
        ll.addLayout(row)

        right = QWidget()
        form = QFormLayout(right)
        mono = QFontDatabase.systemFont(QFontDatabase.FixedFont)
        self.name = QLineEdit()
        self.desc = QPlainTextEdit()
        self.desc.setMaximumHeight(70)
        self.formula = QPlainTextEdit()
        self.formula.setFont(mono)
        self.formula.setMaximumHeight(80)
        self.params = QPlainTextEdit()
        self.params.setFont(mono)
        self.params.setMaximumHeight(120)
        self.status = QLabel(wordWrap=True)
        help_ = QLabel(HELP, objectName="muted", wordWrap=True)
        form.addRow("Name", self.name)
        form.addRow("Description", self.desc)
        form.addRow("Formula", self.formula)
        form.addRow("Parameters", self.params)
        form.addRow(help_)
        form.addRow(self.status)
        self.b_save = QPushButton("Save model", objectName="primary")
        self.b_save.clicked.connect(self.save)
        form.addRow(self.b_save)
        for w in (self.formula, self.params):
            w.textChanged.connect(self._check)
        self.name.textChanged.connect(self._check)

        split = QSplitter()
        split.addWidget(left)
        split.addWidget(right)
        split.setSizes([320, 580])
        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.rejected.connect(self.accept)
        lay = QVBoxLayout(self)
        lay.addWidget(split)
        lay.addWidget(buttons)
        self._fill(current)

    # ----------------------------------------------------------------- list
    def models(self):
        return {**{k: v for k, v in self.all.items() if k in self.builtin}, **self.user}

    def _fill(self, select=None):
        self.list.blockSignals(True)
        self.list.clear()
        for name in sorted(self.models(), key=str.lower):
            item = QListWidgetItem(name + ("" if name in self.builtin else "   (yours)"))
            item.setData(Qt.UserRole, name)
            self.list.addItem(item)
        self.list.blockSignals(False)
        names = [self.list.item(i).data(Qt.UserRole) for i in range(self.list.count())]
        self.list.setCurrentRow(names.index(select) if select in names else 0)

    def _show(self, item, _prev=None):
        if item is None:
            return
        name = item.data(Qt.UserRole)
        m = self.models()[name]
        self._editing = name
        self.name.setText(name)
        self.desc.setPlainText(m.get("description", ""))
        self.formula.setPlainText(m.get("formula", ""))
        self.params.setPlainText("\n".join(f"{p[0]}, {p[1]:g}" for p in m.get("parameters", [])))
        ro = name in self.builtin
        for w in (self.name, self.desc, self.formula, self.params):
            w.setReadOnly(ro)
        self.b_save.setEnabled(not ro)
        self.b_delete.setEnabled(not ro)
        self._check()

    def _current(self):
        return {"description": self.desc.toPlainText().strip(), "formula": self.formula.toPlainText().strip(),
                "parameters": lib.parse_parameters(self.params.toPlainText())}

    def _check(self):
        if self._editing in self.builtin:
            self.status.setText("Built-in model. Use Duplicate to make an editable copy.")
            self.status.setStyleSheet("color: palette(mid);")
            return
        try:
            m = self._current()
            err = lib.validate(m)
            if not err:   # try it once on a few x values
                f = fitting.build_model_function(m["formula"], [p[0] for p in m["parameters"]])
                with np.errstate(all="ignore"):
                    y = np.asarray(f(np.linspace(0.1, 10, 5), *[p[1] for p in m["parameters"]]), float)
                if not np.isfinite(y).any():
                    err = "The formula gives no finite values for the start values (x = 0.1 … 10)."
        except Exception as e:
            err = str(e)
        name = self.name.text().strip()
        if not err and not name:
            err = "Enter a name."
        if not err and name in self.builtin:
            err = "This name is used by a built-in model."
        self.status.setText("✓ Formula and parameters are valid." if not err else f"✗ {err}")
        self.status.setStyleSheet(f"color: {'#1E8E3E' if not err else '#C5221F'};")
        self.b_save.setEnabled(not err)

    # -------------------------------------------------------------- actions
    def save(self):
        name = self.name.text().strip()
        m = self._current()
        if self._editing and self._editing != name and self._editing in self.user:
            del self.user[self._editing]
        self.user[name] = m
        self._persist()
        self._fill(name)

    def new(self):
        name, i = "My model", 1
        while name in self.models():
            i += 1
            name = f"My model {i}"
        self.user[name] = {"description": "", "formula": "y = A * x + B", "parameters": [["A", 1.0], ["B", 0.0]]}
        self._persist()
        self._fill(name)

    def duplicate(self):
        if not self._editing:
            return
        name = f"{self._editing} (copy)"
        while name in self.models():
            name += " (copy)"
        self.user[name] = dict(self.models()[self._editing])
        self._persist()
        self._fill(name)

    def delete(self):
        if self._editing not in self.user:
            return
        if QMessageBox.question(self, "Delete model", f"Delete '{self._editing}'?") != QMessageBox.Yes:
            return
        del self.user[self._editing]
        self._persist()
        self._fill()

    def import_file(self):
        path, _ = QFileDialog.getOpenFileName(self, "Import models (ExPlot 0.8 fitting_models.json or ExPlot)",
                                              "", "Model files (*.json)")
        if not path:
            return
        try:
            new, skipped = lib.import_models(path, self.models())
        except Exception as e:
            QMessageBox.critical(self, "Import failed", str(e))
            return
        self.user.update(new)
        self._persist()
        self._fill(next(iter(new), None))
        msg = f"Imported {len(new)} model(s)."
        if skipped:
            msg += f"\nSkipped (invalid): {', '.join(skipped)}"
        QMessageBox.information(self, "Import models", msg)

    def _persist(self):
        lib.save_user_models(self.user)
        self.changed = True
