"""Analyze › Many t-tests and volcano plot…: one test per row (gene, protein) of the current sheet,
corrected for multiple testing, with a volcano plot and the results as a new sheet."""

import numpy as np
import pandas as pd
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.figure import Figure
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QDoubleSpinBox, QFileDialog, QFormLayout,
                               QHBoxLayout, QLabel, QListWidget, QListWidgetItem, QPushButton, QSplitter,
                               QStackedWidget, QTableWidget, QVBoxLayout, QWidget)

from ..core import multi_t
from .auc_dialog import _fill

LAYOUTS = ["One row per feature, replicates in columns", "One value per row (feature, group and value columns)"]
COLOURS = {"Up": "#c0392b", "Down": "#2e6db4", "Not significant": "#9a9a9a"}


def _checklist(names, ticked=()):
    w = QListWidget()
    for n in names:
        it = QListWidgetItem(str(n))
        it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
        it.setCheckState(Qt.Checked if n in ticked else Qt.Unchecked)
        w.addItem(it)
    w.setMaximumHeight(110)
    return w


def _ticked(w):
    return [w.item(i).text() for i in range(w.count()) if w.item(i).checkState() == Qt.Checked]


def volcano(fig, res, q=0.05, min_fold=0.0, label_top=10):
    """Draw the volcano plot of multi_t.run's result on ``fig``."""
    fig.clear()
    ax = fig.add_subplot(111)
    effect = "log2 fold change" if "log2 fold change" in res.columns else "Difference"
    d = res.dropna(subset=[effect, "P"])
    for kind in ("Not significant", "Down", "Up"):
        part = d[d["Result"] == kind]
        ax.scatter(part[effect], part["-log10 P"], s=14, c=COLOURS[kind], alpha=0.8, linewidths=0,
                   label=f"{kind} ({len(part)})")
    if min_fold > 0:
        for v in (-min_fold, min_fold):
            ax.axvline(v, color="#555", lw=0.7, ls="--")
    sig = d[d["Result"] != "Not significant"]
    if len(sig):                    # P of the least significant hit: the line where q crosses the threshold
        ax.axhline(sig["-log10 P"].min(), color="#555", lw=0.7, ls=":")
    for _, r in sig.nsmallest(label_top, "P").iterrows():
        ax.annotate(str(r["Feature"]), (r[effect], r["-log10 P"]), fontsize=7, xytext=(3, 3),
                    textcoords="offset points")
    ax.set_xlabel(r"log$_2$ fold change (B / A)" if effect.startswith("log2") else "Difference of means (B − A)")
    ax.set_ylabel(r"−log$_{10}$ P")
    ax.spines[["top", "right"]].set_visible(False)
    ax.legend(frameon=False, fontsize=8, loc="upper left")
    fig.tight_layout()
    return ax


class MultiTDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.df = window.df
        self.res = None
        self.setWindowTitle("Many t-tests and volcano plot")
        cols = [str(c) for c in self.df.columns]
        num = [str(c) for c in self.df.columns if pd.api.types.is_numeric_dtype(self.df[c])]
        text = [c for c in cols if c not in num]
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("One test per row (gene, protein, metabolite), corrected for testing many at once. "
                             "Group B is compared with group A (fold change = B / A).", wordWrap=True))
        self.layout_box = QComboBox()
        self.layout_box.addItems(LAYOUTS)
        lay.addWidget(self.layout_box)
        self.pages = QStackedWidget()
        # wide
        wide = QWidget()
        f = QFormLayout(wide)
        f.setContentsMargins(0, 0, 0, 0)
        self.feature = QComboBox()
        self.feature.addItems(["(row number)"] + cols)
        if text:
            self.feature.setCurrentText(text[0])
        half = len(num) // 2
        self.cols_a = _checklist(num, num[:half])
        self.cols_b = _checklist(num, num[half:])
        f.addRow("Feature names", self.feature)
        f.addRow("Group A (control)", self.cols_a)
        f.addRow("Group B", self.cols_b)
        self.pages.addWidget(wide)
        # long
        long = QWidget()
        f = QFormLayout(long)
        f.setContentsMargins(0, 0, 0, 0)
        self.l_feature, self.l_group, self.l_value = QComboBox(), QComboBox(), QComboBox()
        self.l_feature.addItems(cols)
        self.l_group.addItems(cols)
        self.l_value.addItems(num or cols)
        if len(text) >= 2:
            self.l_feature.setCurrentText(text[0])
            self.l_group.setCurrentText(text[1])
        self.l_a, self.l_b = QComboBox(), QComboBox()
        self.l_group.currentTextChanged.connect(self._levels)
        f.addRow("Feature column", self.l_feature)
        f.addRow("Group column", self.l_group)
        f.addRow("Value column", self.l_value)
        f.addRow("Group A (control)", self.l_a)
        f.addRow("Group B", self.l_b)
        self.pages.addWidget(long)
        self._levels()
        self.layout_box.currentIndexChanged.connect(self.pages.setCurrentIndex)
        if len(text) >= 2 and len(num) == 1:
            self.layout_box.setCurrentIndex(1)
        lay.addWidget(self.pages)

        f = QFormLayout()
        self.test = QComboBox()
        self.test.addItems(multi_t.TESTS)
        self.corr = QComboBox()
        self.corr.addItems(list(multi_t.CORRECTIONS))
        self.corr.setToolTip("FDR (false discovery rate): of the hits, at most this share is expected to be false - "
                             "the usual choice for many features. Holm-Šídák: strict, any false hit at all.")
        self.q = QDoubleSpinBox(minimum=0.001, maximum=0.25, singleStep=0.01, decimals=3, value=0.05)
        self.fold = QComboBox()
        self.fold.addItems(multi_t.FOLDS)
        self.min_fold = QDoubleSpinBox(minimum=0, maximum=20, singleStep=0.5, decimals=2, value=1.0)
        self.min_fold.setToolTip("A hit must also change at least this much (|log2 fold change| ≥ 1 is 2-fold). "
                                 "0: significance alone.")
        f.addRow("Test", self.test)
        f.addRow("Correction", self.corr)
        f.addRow("Q (FDR) or α", self.q)
        f.addRow("Fold change", self.fold)
        f.addRow("Minimum change", self.min_fold)
        lay.addLayout(f)

        split = QSplitter(Qt.Horizontal)
        self.fig = Figure(figsize=(4.5, 3.6), dpi=100)
        self.canvas = FigureCanvasQTAgg(self.fig)
        split.addWidget(self.canvas)
        self.table = QTableWidget()
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.verticalHeader().hide()
        self.table.setSortingEnabled(True)
        split.addWidget(self.table)
        lay.addWidget(split, 1)
        self.summary = QLabel()
        lay.addWidget(self.summary)

        row = QHBoxLayout()
        calc = QPushButton("Calculate")
        calc.setDefault(True)
        calc.clicked.connect(self.run)
        self.b_sheet = QPushButton("Results to a new sheet")
        self.b_sheet.clicked.connect(self.to_sheet)
        self.b_copy = QPushButton("Copy table")
        self.b_copy.clicked.connect(self.copy)
        self.b_save = QPushButton("Save plot…")
        self.b_save.clicked.connect(self.save_plot)
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        for b in (calc, self.b_sheet, self.b_copy, self.b_save):
            row.addWidget(b)
        row.addStretch(1)
        row.addWidget(close)
        lay.addLayout(row)
        self._enable(False)
        self.resize(980, 820)

    def _enable(self, on):
        for b in (self.b_sheet, self.b_copy, self.b_save):
            b.setEnabled(on)

    def _levels(self, *_):
        col = self.l_group.currentText()
        levels = [str(v) for v in pd.unique(self.df[col].dropna())] if col in self.df.columns else []
        for box, i in ((self.l_a, 0), (self.l_b, 1)):
            box.clear()
            box.addItems(levels)
            if len(levels) > i:
                box.setCurrentIndex(i)

    def features(self):
        if self.layout_box.currentIndex() == 0:
            a, b = _ticked(self.cols_a), _ticked(self.cols_b)
            if not a or not b:
                raise ValueError("Tick the replicate columns of group A and of group B.")
            if set(a) & set(b):
                raise ValueError(f"{', '.join(sorted(set(a) & set(b)))} is ticked in both groups.")
            names = {str(c): c for c in self.df.columns}
            feat = self.feature.currentText()
            return multi_t.features_wide(self.df, names.get(feat, feat), [names[c] for c in a],
                                         [names[c] for c in b])
        ga, gb = self.l_a.currentText(), self.l_b.currentText()
        if not ga or ga == gb:
            raise ValueError("Choose two different groups.")
        d = self.df.copy()
        g = self.l_group.currentText()
        d[g] = d[g].astype(str)
        return multi_t.features_long(d, self.l_feature.currentText(), g, self.l_value.currentText(), ga, gb)

    def run(self):
        try:
            feats = self.features()
            if not feats:
                raise ValueError("No rows to test.")
            self.res = multi_t.run(feats, self.test.currentText(), self.corr.currentText(), self.q.value(),
                                   self.fold.currentText(), self.min_fold.value())
        except ValueError as e:
            self.res = None
            self.summary.setText(str(e))
            self._enable(False)
            return
        r = self.res
        tested = int(r["P"].notna().sum())
        up, down = int((r["Result"] == "Up").sum()), int((r["Result"] == "Down").sum())
        skipped = len(r) - tested
        self.summary.setText(f"{tested} features tested: {up} up, {down} down at Q = {self.q.value():g}"
                             + (f" and a change of at least {self.min_fold.value():g}" if self.min_fold.value() else "")
                             + (f". {skipped} not tested (fewer than 2 values in a group)." if skipped else ".")
                             + (" With 3 or fewer values per group Welch's test has little power: if the scatter "
                                "is similar in both groups, Student's t-test is more sensitive."
                                if up + down == 0 and self.test.currentIndex() == 0
                                and r[["n A", "n B"]].median().min() <= 3 else ""))
        self.summary.setWordWrap(True)
        self.table.setSortingEnabled(False)
        _fill(self.table, r)
        self.table.setSortingEnabled(True)
        volcano(self.fig, r, self.q.value(), self.min_fold.value())
        self.canvas.draw_idle()
        self._enable(True)

    def to_sheet(self):
        if self.res is not None:
            self.w.new_sheet(self.res.copy(), name=f"t-tests of {self.w.current_sheet}")

    def copy(self):
        if self.res is not None:
            QApplication.clipboard().setText(self.res.to_csv(sep="\t", index=False))

    def save_plot(self):
        path, _ = QFileDialog.getSaveFileName(self, "Save volcano plot", "volcano.pdf",
                                              "PDF (*.pdf);;PNG (*.png);;SVG (*.svg);;TIFF (*.tif)")
        if path:
            self.fig.savefig(path, dpi=300, bbox_inches="tight")
