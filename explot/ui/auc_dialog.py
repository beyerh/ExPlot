"""Analyze › Area under the curve…: the AUC of each curve of the XY graph on screen and, with a
replicate (subject) column, of each subject - which can go to a new sheet to compare the groups."""

import numpy as np
import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QApplication, QComboBox, QDialog, QDoubleSpinBox, QHBoxLayout, QHeaderView, QLabel,
                               QPushButton, QTableWidget, QTableWidgetItem, QVBoxLayout)

from .. import plotting
from ..core import auc as auc_lib


def _fill(table, df):
    table.clear()
    table.setRowCount(len(df))
    table.setColumnCount(len(df.columns))
    table.setHorizontalHeaderLabels([str(c) for c in df.columns])
    for i, row in enumerate(df.itertuples(index=False)):
        for j, v in enumerate(row):
            if isinstance(v, (float, np.floating)):
                text = "" if not np.isfinite(v) else f"{v:.5g}"
            else:
                text = str(v)
            it = QTableWidgetItem(text)
            if isinstance(v, (int, float, np.number)):
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            table.setItem(i, j, it)
    table.resizeColumnsToContents()
    table.horizontalHeader().setStretchLastSection(True)


class AucDialog(QDialog):
    def __init__(self, window):
        super().__init__(window)
        self.w = window
        self.setWindowTitle("Area under the curve")
        spec = window.spec()
        self.data, self.x, self.value, self.hue = plotting.long_data(window.df, spec)
        self.subject = spec.replicate if spec.replicate and spec.replicate in self.data.columns else None
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Trapezoid rule over the X values of the graph. Areas below the baseline count "
                             "negative in the AUC and are also shown apart.", wordWrap=True))
        row = QHBoxLayout()
        row.addWidget(QLabel("Baseline"))
        self.base = QComboBox()
        self.base.addItems(auc_lib.BASELINES)
        self.base.setToolTip("First Y of each curve: the incremental AUC, as usual for glucose tolerance tests")
        self.base_value = QDoubleSpinBox(minimum=-1e9, maximum=1e9, decimals=4, value=0.0)
        row.addWidget(self.base, 1)
        row.addWidget(self.base_value)
        lay.addLayout(row)
        lay.addWidget(QLabel("<b>Mean curve of each group</b> (SE from the SEM at each X)"))
        self.curves = QTableWidget()
        self.curves.setEditTriggers(QTableWidget.NoEditTriggers)
        self.curves.verticalHeader().hide()
        lay.addWidget(self.curves, 1)
        self.subj_label = QLabel()
        lay.addWidget(self.subj_label)
        self.subjects = QTableWidget()
        self.subjects.setEditTriggers(QTableWidget.NoEditTriggers)
        self.subjects.verticalHeader().hide()
        lay.addWidget(self.subjects, 2)
        buttons = QHBoxLayout()
        copy = QPushButton("Copy tables")
        copy.clicked.connect(self.copy)
        self.to_sheet = QPushButton()
        self.to_sheet.clicked.connect(self.make_sheet)
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        buttons.addWidget(copy)
        buttons.addStretch(1)
        buttons.addWidget(self.to_sheet)
        buttons.addWidget(close)
        lay.addLayout(buttons)
        self.base.currentTextChanged.connect(self.run)
        self.base_value.valueChanged.connect(self.run)
        self.resize(720, 520)
        self.run()

    def run(self, *_):
        mode = self.base.currentText()
        self.base_value.setEnabled(mode == "Fixed Y value")
        self.curve_df = auc_lib.mean_curves(self.data, self.x, self.value, self.hue, mode, self.base_value.value())
        _fill(self.curves, self.curve_df)
        if self.subject:
            self.subj_df = auc_lib.per_subject(self.data, self.x, self.value, self.hue, self.subject, mode,
                                               self.base_value.value())
            self.subj_label.setText(f"<b>Each subject</b> ('{self.subject}'): compare these between the groups")
            self.to_sheet.setText("New sheet with the AUC of each subject")
        else:
            self.subj_df = pd.DataFrame()
            self.subj_label.setText("To get the AUC of each animal or donor, choose its column as Replicate "
                                    "(Format › Data); the groups can then be compared with a t-test or ANOVA.")
            self.to_sheet.setText("New sheet with these AUCs")
        _fill(self.subjects, self.subj_df)
        self.subjects.setVisible(bool(self.subject))

    def copy(self):
        parts = [self.curve_df.to_csv(sep="\t", index=False)]
        if len(self.subj_df):
            parts.append(self.subj_df.to_csv(sep="\t", index=False))
        QApplication.clipboard().setText("\n".join(parts))

    def make_sheet(self):
        df = self.subj_df if len(self.subj_df) else self.curve_df
        if df.empty:
            return
        keep = [c for c in ("Group", "Subject", "AUC", "Above baseline", "Below baseline") if c in df.columns]
        name = self.w.new_sheet(df[keep].reset_index(drop=True), name=f"AUC of {self.w.current_sheet}")
        self.accept()
        if name:
            self.w.statusBar().showMessage(f"New sheet '{name}': graph it as Scatter dot with Group as X to "
                                           "compare the AUCs.", 10000)
