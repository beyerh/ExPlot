"""Analyze › t-test or ANOVA from mean, SD and n…: type (or take from the graph) the mean, SD or SEM and n
of each group; the results equal those from the raw values."""

import numpy as np
import pandas as pd
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QFormLayout, QHBoxLayout, QLabel, QPlainTextEdit,
                               QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout)

from .. import plotting
from ..core import stats as st
from ..core import summary_stats as S

COLS = ["Group", "Mean", "SD or SEM", "n"]


def _num(text):
    try:
        return float(str(text).replace(",", ".").strip())
    except ValueError:
        return float("nan")


class SummaryDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.setWindowTitle("t-test or ANOVA from mean, SD and n")
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("For groups you only have summary values of (a paper, a plate reader's export). Type "
                             "or paste one group per row; the results equal those from the raw values.",
                             wordWrap=True))
        self.table = QTableWidget(4, len(COLS))
        self.table.setHorizontalHeaderLabels(COLS)
        self.table.horizontalHeader().setStretchLastSection(True)
        lay.addWidget(self.table, 1)
        row = QHBoxLayout()
        add = QPushButton("Add row")
        add.clicked.connect(lambda: self.table.insertRow(self.table.rowCount()))
        paste = QPushButton("Paste rows")
        paste.setToolTip("Paste cells copied from Excel: group, mean, SD or SEM, n")
        paste.clicked.connect(self.paste)
        row.addWidget(add)
        row.addWidget(paste)
        row.addStretch(1)
        lay.addLayout(row)
        form = QFormLayout()
        self.kind = QComboBox()
        self.kind.addItems(["SD", "SEM"])
        self.test = QComboBox()
        self.test.addItems(S.TESTS)
        form.addRow("The error values are", self.kind)
        form.addRow("Test", self.test)
        lay.addLayout(form)
        self.out = QPlainTextEdit(readOnly=True)
        self.out.setFont(QFontDatabase.systemFont(QFontDatabase.FixedFont))
        self.out.setMinimumHeight(140)
        lay.addWidget(self.out, 1)
        bb = QHBoxLayout()
        calc = QPushButton("Calculate")
        calc.setDefault(True)
        calc.clicked.connect(self.run)
        copy = QPushButton("Copy results")
        copy.clicked.connect(lambda: QApplication.clipboard().setText(self.out.toPlainText()))
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        bb.addWidget(calc)
        bb.addWidget(copy)
        bb.addStretch(1)
        bb.addWidget(close)
        lay.addLayout(bb)
        self.resize(600, 560)
        self._prefill()

    def _prefill(self):
        """From the graph on screen: one value per bar with its Error column."""
        try:
            spec = self.w.spec()
            data, x, value, hue = plotting.long_data(self.w.df, spec)
        except Exception:
            return
        if plotting.ERR not in data.columns or hue:
            return
        d = data.dropna(subset=[value])
        if d.empty or d[x].duplicated().any():
            return
        self.table.setRowCount(len(d))
        for i, (name, m, e) in enumerate(zip(d[x], d[value], d[plotting.ERR])):
            for j, v in enumerate((name, f"{m:g}", "" if pd.isna(e) else f"{e:g}")):
                self.table.setItem(i, j, QTableWidgetItem(str(v)))
        self.kind.setCurrentText("SEM" if "sem" in str(spec.error_col).lower() else "SD")

    def paste(self):
        from ..core.dataio import cells_from_text
        grid = cells_from_text(QApplication.clipboard().text())
        if not grid:
            return
        if len(grid[0]) > 1 and not np.isfinite(_num(grid[0][1])):
            grid = grid[1:]                     # a header row
        self.table.setRowCount(len(grid))
        for i, line in enumerate(grid):
            for j, v in enumerate(line[:4]):
                self.table.setItem(i, j, QTableWidgetItem(str(v)))

    def groups(self):
        rows = []
        sem = self.kind.currentText() == "SEM"
        for i in range(self.table.rowCount()):
            cells = [(self.table.item(i, j).text() if self.table.item(i, j) else "") for j in range(4)]
            if not any(c.strip() for c in cells):
                continue
            rows.append((cells[0].strip() or f"Group {i + 1}", _num(cells[1]), _num(cells[2]), _num(cells[3]), sem))
        return rows

    def run(self):
        try:
            g = [(n, m, e, int(k) if np.isfinite(k) else 0, sem) for n, m, e, k, sem in self.groups()]
            omni, rows = S.compare(g, welch=self.test.currentIndex() == 1)
        except ValueError as e:
            self.out.setPlainText(str(e))
            return
        lines = []
        if omni:
            lines.append(f"{omni['Test']}: F({omni['df1']:.4g}, {omni['df2']:.4g}) = {omni['F']:.4g}, "
                         f"p = {st.format_p(omni['P'])}")
            lines.append("")
        stat = "t" if "t" in rows[0] else "q"
        lines.append(f"{'Comparison':<28}{'Difference':>12}{'95% CI':>24}{stat:>9}{'df':>8}{'P':>10}  ")
        for r in rows:
            ci = f"{r['CI low']:.4g} to {r['CI high']:.4g}"
            lines.append(f"{(r['A'] + ' vs ' + r['B'])[:27]:<28}{r['Difference']:>12.4g}{ci:>24}{r[stat]:>9.3f}"
                         f"{r['df']:>8.3g}{st.format_p(r['P']):>10}  {st.pval_to_annotation(r['P'])}")
        lines.append("")
        lines.append(f"{rows[0]['Test']}" + (", adjusted for all pairs" if omni else "") +
                     f"; computed from the mean, {self.kind.currentText()} and n of each group.")
        self.out.setPlainText("\n".join(lines))
