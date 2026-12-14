"""Analyze › qPCR relative expression (ΔΔCt)…: Ct values of the current sheet to a new sheet of ΔCt,
ΔΔCt and fold changes, ready to graph."""

import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QComboBox, QDialog, QDoubleSpinBox, QFormLayout, QHBoxLayout, QLabel, QListWidget,
                               QListWidgetItem, QPushButton, QTableWidget, QVBoxLayout)

from ..core import ddct
from .auc_dialog import _fill


def _find(cols, *words):
    """The column named one of ``words`` (ignoring case), else the first one containing one."""
    for c in cols:
        if c.lower().strip() in words:
            return c
    for c in cols:
        if any(len(w) > 2 and w in c.lower() for w in words):
            return c
    return None


class DdctDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.df = window.df
        self.res = None
        self.setWindowTitle("qPCR relative expression (ΔΔCt)")
        cols = [str(c) for c in self.df.columns]
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("One well per row with its sample, gene (target) and Ct. Technical replicates are "
                             "averaged; ΔCt uses the mean Ct of the reference genes; ΔΔCt compares with the "
                             "control group's mean.", wordWrap=True))
        f = QFormLayout()
        self.sample, self.target, self.ct, self.group = QComboBox(), QComboBox(), QComboBox(), QComboBox()
        self.sample.addItems(cols)
        self.target.addItems(cols)
        self.ct.addItems(cols)
        self.group.addItems([ddct.EACH_SAMPLE] + cols)
        for box, words in ((self.sample, ("sample", "name")), (self.target, ("target", "gene", "detector")),
                           (self.ct, ("ct", "cq", "c(t)", "ct mean", "cq mean")), (self.group, ("group", "condition", "treatment"))):
            hit = _find(cols, *words)
            if hit:
                box.setCurrentText(hit)
        self.refs = QListWidget()
        self.refs.setMaximumHeight(100)
        self.control = QComboBox()
        self.eff = QDoubleSpinBox(minimum=1.5, maximum=2.2, singleStep=0.01, decimals=2, value=2.0)
        self.eff.setToolTip("Amplification factor per cycle: 2 = 100 % efficiency (from a standard curve: "
                            "E = 10^(−1/slope))")
        f.addRow("Sample", self.sample)
        f.addRow("Gene (target)", self.target)
        f.addRow("Ct", self.ct)
        f.addRow("Group", self.group)
        f.addRow("Reference genes", self.refs)
        f.addRow("Control group", self.control)
        f.addRow("Efficiency", self.eff)
        lay.addLayout(f)
        self.target.currentTextChanged.connect(self._genes)
        self.group.currentTextChanged.connect(self._groups)
        self.sample.currentTextChanged.connect(self._groups)
        self._genes()
        self._groups()
        self.table = QTableWidget()
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().hide()
        lay.addWidget(self.table, 1)
        self.notes = QLabel(wordWrap=True)
        lay.addWidget(self.notes)
        row = QHBoxLayout()
        calc = QPushButton("Calculate")
        calc.setDefault(True)
        calc.clicked.connect(self.run)
        self.b_sheet = QPushButton("New sheet with the results")
        self.b_sheet.setEnabled(False)
        self.b_sheet.clicked.connect(self.to_sheet)
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        row.addWidget(calc)
        row.addWidget(self.b_sheet)
        row.addStretch(1)
        row.addWidget(close)
        lay.addLayout(row)
        self.resize(820, 700)

    def _genes(self, *_):
        col = self.target.currentText()
        genes = [str(g) for g in pd.unique(self.df[col].dropna())] if col in self.df.columns else []
        self.refs.clear()
        house = ("gapdh", "actb", "b-actin", "β-actin", "18s", "rplp0", "hprt", "tbp", "b2m", "ubc", "ppia", "ywhaz")
        for g in genes:
            it = QListWidgetItem(g)
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if any(h in g.lower() for h in house) else Qt.Unchecked)
            self.refs.addItem(it)

    def _groups(self, *_):
        col = self.group.currentText()
        if col == ddct.EACH_SAMPLE:
            col = self.sample.currentText()
        levels = [str(v) for v in pd.unique(self.df[col].dropna())] if col in self.df.columns else []
        self.control.clear()
        self.control.addItems(levels)
        hit = _find(levels, "ctrl", "control", "vehicle", "untreated", "wt", "mock", "dmso")
        if hit:
            self.control.setCurrentText(hit)

    def references(self):
        return [self.refs.item(i).text() for i in range(self.refs.count())
                if self.refs.item(i).checkState() == Qt.Checked]

    def run(self):
        group = None if self.group.currentText() == ddct.EACH_SAMPLE else self.group.currentText()
        names = {str(c): c for c in self.df.columns}
        try:
            self.res, notes = ddct.calculate(self.df, names[self.sample.currentText()],
                                             names[self.target.currentText()], names[self.ct.currentText()],
                                             self.references(), names.get(group) if group else None,
                                             self.control.currentText(), self.eff.value())
        except (ValueError, KeyError) as e:
            self.res = None
            self.notes.setText(str(e))
            self.b_sheet.setEnabled(False)
            return
        _fill(self.table, self.res)
        self.notes.setText(" ".join(notes + ["Graph Relative expression (or its log2) by Gene and Group; test "
                                             "differences on ΔCt or the log2 values, not on the fold change."]))
        self.b_sheet.setEnabled(True)

    def to_sheet(self):
        if self.res is not None:
            self.w.new_sheet(self.res.copy(), name=f"ΔΔCt of {self.w.current_sheet}")
            self.accept()
