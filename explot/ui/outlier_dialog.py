"""Analyze › Find outliers…: test each set of replicates of the graph on screen, list suspicious values,
and exclude the ticked ones (they stay in the data table, grey; Include values again brings them back)."""

import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QComboBox, QDialog, QDialogButtonBox, QFormLayout, QHBoxLayout, QHeaderView,
                               QLabel, QTableWidget, QTableWidgetItem, QVBoxLayout)

from ..core import outliers as out_lib

LEVELS = {"ROUT": [("Q = 0.1 % (strict)", 0.001), ("Q = 1 % (recommended)", 0.01), ("Q = 5 %", 0.05),
                   ("Q = 10 % (loose)", 0.10)],
          "Grubbs": [("α = 1 %", 0.01), ("α = 5 % (usual)", 0.05)]}


def replicate_sets(df, spec):
    """[(label, column, [row positions], values)]: the values tested together - one value column, one
    category / X value and one group, as the graph shows them."""
    keys = [c for c in (spec.x, spec.group) if c and c in df.columns]
    sets = []
    for y in spec.y or []:
        if y not in df.columns or y in keys:
            continue
        vals = pd.to_numeric(df[y], errors="coerce")
        frame = pd.DataFrame({"v": vals.to_numpy()}, index=range(len(df)))
        for k in keys:
            frame[k] = df[k].to_numpy()
        frame = frame[frame["v"].notna()]
        if not keys:
            sets.append((str(y), y, list(frame.index), frame["v"].to_numpy()))
            continue
        for name, part in frame.groupby(keys, sort=False, dropna=True):
            name = name if isinstance(name, tuple) else (name,)
            label = ", ".join(f"{k} = {v:g}" if isinstance(v, float) else f"{v}" for k, v in zip(keys, name))
            if len(spec.y) > 1:
                label = f"{y}: {label}"
            sets.append((label, y, list(part.index), part["v"].to_numpy()))
    return sets


def find_all(df, spec, method, level):
    """[(label, column, row position, value, statistic, P)] for every suspicious value."""
    found = []
    for label, col, rows, values in replicate_sets(df, spec):
        for pos, stat, p in out_lib.find(values, method, level):
            found.append((label, col, rows[pos], float(values[pos]), stat, p))
    return found


class OutlierDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.setWindowTitle("Find outliers")
        lay = QVBoxLayout(self)
        intro = QLabel("Each set of replicates of the graph (one category, X value and group) is tested on its own. "
                       "Values already excluded are not tested. Tick the values to exclude: they stay in the data "
                       "table (grey) and can be included again. Only exclude a value with a reason you can report.",
                       wordWrap=True)
        lay.addWidget(intro)
        form = QFormLayout()
        self.method = QComboBox()
        self.method.addItems(out_lib.METHODS)
        self.method.setToolTip("ROUT: GraphPad Prism's default, finds several outliers. Grubbs: the classic test; "
                               "one outlier can hide another (masking).")
        self.level = QComboBox()
        row = QHBoxLayout()
        row.addWidget(self.method, 1)
        row.addWidget(self.level, 1)
        form.addRow("Method", row)
        lay.addLayout(form)
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["Exclude", "Replicates", "Row", "Value", "Statistic", "P"])
        self.table.verticalHeader().hide()
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        lay.addWidget(self.table, 1)
        self.summary = QLabel(wordWrap=True)
        lay.addWidget(self.summary)
        bb = QDialogButtonBox()
        self.exclude = bb.addButton("Exclude ticked values", QDialogButtonBox.AcceptRole)
        bb.addButton(QDialogButtonBox.Close)
        bb.accepted.connect(self._exclude)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.method.currentTextChanged.connect(self._fill_levels)
        self.level.currentIndexChanged.connect(self.run)
        self.table.itemChanged.connect(self._update_button)
        self._fill_levels()
        self.resize(640, 420)

    def _fill_levels(self, *_):
        kind = "ROUT" if self.method.currentText() == "ROUT" else "Grubbs"
        self.level.blockSignals(True)
        self.level.clear()
        for text, v in LEVELS[kind]:
            self.level.addItem(text, v)
        self.level.setCurrentIndex(1)
        self.level.blockSignals(False)
        self.run()

    def run(self):
        spec = self.w.spec()
        self.found = find_all(self.w.df, spec, self.method.currentText(), self.level.currentData())
        n_sets = len(replicate_sets(self.w.df, spec))
        self.table.blockSignals(True)
        self.table.setRowCount(len(self.found))
        stat = "|res| / RSDR" if self.method.currentText() == "ROUT" else "G"
        self.table.setHorizontalHeaderItem(4, QTableWidgetItem(stat))
        for i, (label, col, row, value, st, p) in enumerate(self.found):
            tick = QTableWidgetItem()
            tick.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            tick.setCheckState(Qt.Checked)
            self.table.setItem(i, 0, tick)
            for j, text in enumerate((label, str(row + 1), f"{value:.6g}", f"{st:.3f}",
                                      f"{p:.2g}" if p >= 1e-4 else "< 0.0001"), start=1):
                it = QTableWidgetItem(text)
                if j > 1:
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.table.setItem(i, j, it)
        self.table.blockSignals(False)
        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        what = f"{n_sets} set{'s' if n_sets != 1 else ''} of replicates tested"
        self.summary.setText(f"{what}: no outliers found." if not self.found else
                             f"{what}: {len(self.found)} suspicious value{'s' if len(self.found) != 1 else ''}.")
        self._update_button()

    def chosen(self):
        cells = []
        cols = [str(c) for c in self.w.table_model.frame().columns]
        for i, (_, col, row, *_rest) in enumerate(self.found):
            if self.table.item(i, 0).checkState() == Qt.Checked and str(col) in cols:
                cells.append((row, cols.index(str(col))))
        return cells

    def _update_button(self, *_):
        n = len(self.chosen()) if self.found else 0
        self.exclude.setEnabled(n > 0)
        self.exclude.setText(f"Exclude {n} value{'s' if n != 1 else ''}" if n else "Exclude ticked values")

    def _exclude(self):
        cells = self.chosen()
        if cells:
            method = self.method.currentText() + ", " + self.level.currentText().split(" (")[0]
            self.w.table_model.set_excluded(cells, True, f"{len(cells)} outlier{'s' if len(cells) != 1 else ''} "
                                                         f"excluded ({method})")
        self.accept()
