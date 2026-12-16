"""Analyze › qPCR relative expression from Ct values…: a sheet of Ct values (one well per row: pasted from
Excel, another instrument, a collaborator) to relative expression.  The dialog only says which column is
which; the calculation, its checks and its methods text are the qPCR tab's (explot.qpcr), so both routes
give the same numbers."""

import html

import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QDoubleSpinBox, QFormLayout, QHBoxLayout, QHeaderView,
                               QLabel, QListWidget, QListWidgetItem, QPushButton, QTableWidget, QTableWidgetItem,
                               QVBoxLayout)

from ..qpcr import analysis as A
from ..qpcr import qc
from ..qpcr.model import _num, well_type
from .auc_dialog import _fill
from .qpcr_page import REFERENCE_WORDS, show_guide

NONE = "(none)"
EACH_SAMPLE = "(each sample is its own group)"
NO_CT = ("undetermined", "no ct", "no cq", "n/a", "na", "nan", "-", "")


def _find(cols, *words):
    """The column named one of ``words`` (ignoring case), else the first one containing one."""
    for c in cols:
        if c.lower().strip() in words:
            return c
    for c in cols:
        if any(len(w) > 2 and w in c.lower() for w in words):
            return c
    return None


def _ct(v):
    if isinstance(v, str):
        return _num(v.strip().replace(",", "."))
    return _num(v)


def wells(df, sample, gene, ct, condition=None, replicate=None, kind=None):
    """The sheet as the wells of a run (explot.qpcr.model.Run.table): each row is a well, named by its row."""
    def col(c):
        if not c:
            return ["" for _ in range(len(df))]
        return ["" if pd.isna(v) else str(v).strip() for v in df[c]]

    def rep(v):
        x = _num(v)
        return int(x) if x is not None and float(x).is_integer() else v

    cts = [_ct(v) for v in df[ct]]
    return pd.DataFrame({
        "Run": "", "Well": [f"row {i + 1}" for i in range(len(df))], "Dye": "", "Gene": col(gene),
        "Sample": col(sample), "Condition": col(condition), "Replicate": [rep(v) for v in col(replicate)],
        "Type": [well_type(v) for v in col(kind)] if kind else "Sample", "Excluded": False,
        "Ct": pd.array([float("nan") if c is None else c for c in cts], dtype=float),
        "No Ct": [c is None for c in cts], "Tm": float("nan"), "Quantity": float("nan")})


class DdctDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.df = window.df
        self.res = None
        self.methods = ""
        self.setWindowTitle("qPCR relative expression from Ct values")
        cols = [str(c) for c in self.df.columns]
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("One well per row with its sample, gene and Ct. Wells of the same sample and gene are "
                             "technical replicates and are averaged; each sample is normalised to its reference "
                             "genes and compared with the control group's mean. For a run's export with well "
                             "positions, the qPCR tab also checks the wells and lets you exclude them.",
                             wordWrap=True))
        f = QFormLayout()
        self.sample, self.target, self.ct = QComboBox(), QComboBox(), QComboBox()
        self.group, self.replicate, self.kind = QComboBox(), QComboBox(), QComboBox()
        for box in (self.sample, self.target, self.ct):
            box.addItems(cols)
        self.group.addItems([EACH_SAMPLE] + cols)
        self.replicate.addItems([NONE] + cols)
        self.kind.addItems([NONE] + cols)
        for box, words in ((self.sample, ("sample", "sample name", "name")),
                           (self.target, ("target", "gene", "target name", "detector")),
                           (self.ct, ("ct", "cq", "c(t)", "ct mean", "cq mean")),
                           (self.group, ("condition", "group", "treatment")),
                           (self.replicate, ("replicate", "experiment", "biological replicate")),
                           (self.kind, ("sample type", "well type", "task"))):
            hit = _find(cols, *words)
            if hit:
                box.setCurrentText(hit)
        self.replicate.setToolTip("Optional: the independent experiment of each sample, so that samples of one "
                                  "experiment can be compared paired.")
        self.kind.setToolTip("Optional: a column saying which rows are controls (NTC, no RT, standards); only "
                             "samples are quantified, controls are checked.")
        self.refs = QListWidget()
        self.refs.setMaximumHeight(100)
        self.refs.setToolTip("The reference (housekeeping) genes: each sample is normalised to them (to their "
                             "geometric mean, when there are several).")
        self.control = QComboBox()
        self.eff = QTableWidget(0, 2)
        self.eff.setHorizontalHeaderLabels(["Gene", "Efficiency"])
        self.eff.verticalHeader().hide()
        self.eff.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.eff.setMaximumHeight(130)
        self.eff.setToolTip("100 % = the product doubles each cycle (the ΔΔCt method assumes it). With measured "
                            "efficiencies (a standard curve: E = 10^(−1/slope), or LinRegPCR) the result is "
                            "corrected (Pfaffl).")
        f.addRow("Sample", self.sample)
        f.addRow("Gene (target)", self.target)
        f.addRow("Ct", self.ct)
        f.addRow("Group (condition)", self.group)
        f.addRow("Replicate", self.replicate)
        f.addRow("Well type", self.kind)
        f.addRow("Reference genes", self.refs)
        f.addRow("Control group", self.control)
        f.addRow("Efficiency per gene", self.eff)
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
        self.notes = QLabel(wordWrap=True, textFormat=Qt.RichText)
        lay.addWidget(self.notes)
        row = QHBoxLayout()
        calc = QPushButton("Calculate")
        calc.setDefault(True)
        calc.clicked.connect(self.run)
        self.b_sheet = QPushButton("New sheet with the results")
        self.b_sheet.setEnabled(False)
        self.b_sheet.clicked.connect(self.to_sheet)
        self.b_methods = QPushButton("Copy methods text")
        self.b_methods.setEnabled(False)
        self.b_methods.clicked.connect(lambda: QApplication.clipboard().setText(self.methods))
        guide = QPushButton("qPCR guide…")
        guide.setToolTip("What the columns mean, how the relative expression is calculated, good practice")
        guide.clicked.connect(lambda: show_guide(self, "How it is calculated"))
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        for b in (calc, self.b_sheet, self.b_methods, guide):
            row.addWidget(b)
        row.addStretch(1)
        row.addWidget(close)
        lay.addLayout(row)
        self.resize(860, 820)

    def _genes(self, *_):
        col = self.target.currentText()
        genes = [str(g).strip() for g in pd.unique(self.df[col].dropna())] if col in self.df.columns else []
        genes = [g for g in dict.fromkeys(genes) if g]
        self.refs.clear()
        self.eff.setRowCount(len(genes))
        for i, g in enumerate(genes):
            it = QListWidgetItem(g)
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if REFERENCE_WORDS.search(g) else Qt.Unchecked)
            self.refs.addItem(it)
            name = QTableWidgetItem(g)
            name.setFlags(name.flags() & ~Qt.ItemIsEditable)
            self.eff.setItem(i, 0, name)
            self.eff.setCellWidget(i, 1, QDoubleSpinBox(minimum=50.0, maximum=150.0, singleStep=1.0, decimals=1,
                                                        value=100.0, suffix=" %"))

    def _groups(self, *_):
        col = self.group.currentText()
        if col == EACH_SAMPLE:
            col = self.sample.currentText()
        levels = [str(v).strip() for v in pd.unique(self.df[col].dropna())] if col in self.df.columns else []
        levels = [v for v in dict.fromkeys(levels) if v]
        self.control.clear()
        self.control.addItems(levels)
        hit = _find(levels, "ctrl", "control", "vehicle", "untreated", "wt", "mock", "dmso")
        if hit:
            self.control.setCurrentText(hit)

    def references(self):
        return [self.refs.item(i).text() for i in range(self.refs.count())
                if self.refs.item(i).checkState() == Qt.Checked]

    def efficiencies(self):
        return {self.eff.item(i, 0).text(): round(1 + self.eff.cellWidget(i, 1).value() / 100, 4)
                for i in range(self.eff.rowCount())}

    def run(self):
        names = {str(c): c for c in self.df.columns}

        def opt(box):
            return names.get(box.currentText()) if box.currentText() not in (NONE, EACH_SAMPLE) else None
        self.res = None
        self.b_sheet.setEnabled(False)
        self.b_methods.setEnabled(False)
        try:
            t = wells(self.df, names[self.sample.currentText()], names[self.target.currentText()],
                      names[self.ct.currentText()], opt(self.group), opt(self.replicate), opt(self.kind))
            s = {"references": self.references(), "control": self.control.currentText(),
                 "efficiency": {g: e for g, e in self.efficiencies().items() if abs(e - 2.0) > 1e-9}}
            self.res, notes = A.relative(t, s)
        except (ValueError, KeyError) as e:
            self.notes.setText(f"<span style='color:#c0392b'>{html.escape(str(e))}</span>")
            return
        dropped = int((t["No Ct"] & t["Type"].isin(A.DEFAULTS["types"])).sum())
        if dropped:
            notes.insert(0, f"{dropped} row{'s' if dropped != 1 else ''} without a Ct (Undetermined, No Ct or empty) "
                            "left out.")
        flags = [f["text"] for f in qc.flags(t, s) if f["level"] == "warn"]
        _fill(self.table, self.res)
        self.methods = A.methods(t, s)
        txt = "<br>".join(html.escape(n) for n in notes)
        if flags:
            txt += "<br><span style='color:#b9770e'>" + "<br>".join(html.escape(x) for x in flags[:5]) + \
                (f"<br>… and {len(flags) - 5} more" if len(flags) > 5 else "") + "</span>"
        self.notes.setText(txt + "<br>Statistics belong on the log scale (log2 fold change or ΔΔCt): the new "
                                 "sheet's graph compares the fold changes that way.")
        self.b_sheet.setEnabled(True)
        self.b_methods.setEnabled(True)

    def to_sheet(self):
        if self.res is not None:
            self.w.new_sheet(self.res.copy(), name=f"ΔΔCt of {self.w.current_sheet}")
            if hasattr(self.w, "stats_panel"):
                self.w.stats_panel.log.setChecked(True)
            self.accept()
