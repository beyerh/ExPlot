"""The qPCR tab: runs read from instrument exports (qTOWER / qPCRsoft …), their plate layout (samples,
genes, conditions, replicates, controls), quality checks and relative expression (ΔΔCt with an
efficiency per gene), which becomes an ordinary data sheet linked to the run."""
import html
import json
import re
from pathlib import Path

import numpy as np
import pandas as pd
from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog, QHBoxLayout,
    QHeaderView, QInputDialog, QLabel, QListWidget, QListWidgetItem, QMenu, QMessageBox, QPlainTextEdit,
    QPushButton, QScrollArea, QSizePolicy, QSplitter, QTableWidget, QTableWidgetItem, QTabWidget, QToolButton,
    QVBoxLayout, QWidget,
)

from ..plates.model import well_rc
from ..qpcr import analysis as A
from ..qpcr import qc, readers
from ..qpcr.model import WELL_TYPES, Run
from .panels import combo, form_box, muted
from .plates_page import PlateView

EXAMPLES = Path(__file__).resolve().parents[2] / "sample_data" / "qpcr"
FILE_FILTER = "qPCR exports (*.xls *.xlsx *.csv *.txt);;All files (*)"
# common reference (housekeeping) genes: preselected as references
REFERENCE_WORDS = re.compile(r"(?i)gapdh|gadph|actb|actin|ubq|ubiquitin|18s|rpl\d|ef-?1|tubulin|hprt|tbp|ppia|b2m|"
                             r"ywhaz|sdha|pp2a|gblp|rps\d|cyclophilin")


def show_guide(parent, tab=None):
    from .qpcr_guide import QpcrGuideDialog
    QpcrGuideDialog(parent, tab).exec()


class QpcrView(PlateView):
    type_marks = {"NTC": "#8a8a8a", "Negative control": "#8a8a8a", "Positive control": "#2e7d32",
                  "Standard": "#d79b00", "Calibrator": "#7a4fb5"}
    type_fill = {"NTC": "#ececec", "Negative control": "#ececec"}
    tip_keys = (("sample", "Sample"), ("condition", "Condition"), ("treatment", "Gene"), ("replicate", "Replicate"))
    value_label = "Value"
    empty_text = ("Import a qPCR export (Import…): the results table of the run as Excel or CSV,\nor open the "
                  "example run. New to this? See the qPCR guide (left).")


class NamesDialog(QDialog):
    """Names written two ways (GAPDH / GADPH, Fluc / fluc): tick the pairs to write one way."""

    def __init__(self, pairs, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Names written two ways")
        lay = QVBoxLayout(self)
        lay.addWidget(muted("These names look like one name written two ways. Ticked pairs are written the "
                            "first way (the more common one) everywhere on the run."))
        self.list = QListWidget()
        for kind, keep, other, n_keep, n_other in pairs:
            it = QListWidgetItem(f"{kind}: {other} ({n_other} wells)  →  {keep} ({n_keep} wells)")
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked)
            it.setData(Qt.UserRole, (kind, keep, other))
            self.list.addItem(it)
        lay.addWidget(self.list)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def chosen(self):
        return [self.list.item(i).data(Qt.UserRole) for i in range(self.list.count())
                if self.list.item(i).checkState() == Qt.Checked]


class QpcrPage(QWidget):
    """qPCR runs, their layout and their analysis; host: the main window."""
    changed = Signal()

    def __init__(self, host):
        super().__init__(host)
        self.host = host
        self.runs = []
        self.analyses = {}            # run id -> analysis settings (explot.qpcr.analysis.DEFAULTS)
        self.result = None            # (sheet, notes) of the current run
        self._filling = False
        self._many = False            # several dyes (multiplex): genes are named per dye
        self._timer = QTimer(self, singleShot=True, interval=150)
        self._timer.timeout.connect(self._recompute)

        split = QSplitter(Qt.Horizontal)
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(8, 8, 4, 8)
        ll.addWidget(QLabel("<b>Runs</b>"))
        self.list = QListWidget()
        self.list.setEditTriggers(QListWidget.DoubleClicked | QListWidget.EditKeyPressed)
        self.list.currentRowChanged.connect(self._run_chosen)
        self.list.itemChanged.connect(self._renamed)
        ll.addWidget(self.list, 1)
        b_imp = QPushButton("Import…")
        b_imp.setToolTip("Read the results export of a run: qPCRsoft (qTOWER) as Excel (.xls) or CSV, or any table "
                         "with a Well and a Ct column. Its melt temperatures (Tm export) join the same run.")
        b_imp.clicked.connect(lambda: self.import_file())
        b_more = QToolButton(text="More ▾")
        b_more.setPopupMode(QToolButton.InstantPopup)
        m = QMenu(b_more)
        m.addAction("Add values or layout from a file to this run…", lambda: self.import_file(add=True))
        m.addAction("Rename run", lambda: self.list.editItem(self.list.currentItem()) if self.list.currentItem()
                    else None)
        m.addAction("Example run", self.load_examples)
        m.addSeparator()
        m.addAction("Remove run", self.remove_run)
        b_more.setMenu(m)
        row = QHBoxLayout()
        row.addWidget(b_imp)
        row.addWidget(b_more)
        ll.addLayout(row)
        self.b_examples = QPushButton("Open the example run")
        self.b_examples.setToolTip("A simulated qTOWER run: two conditions × three biological replicates, two "
                                   "genes of interest and two reference genes in triplicate, with NTCs and melt "
                                   "temperatures (Tm)")
        self.b_examples.clicked.connect(self.load_examples)
        ll.addWidget(self.b_examples)
        b_guide = QPushButton("qPCR guide…")
        b_guide.setToolTip("What to export, what to assign to the wells, how the relative expression is calculated and "
                           "what the checks mean: also for people new to qPCR")
        b_guide.clicked.connect(lambda: show_guide(self))
        ll.addWidget(b_guide)
        split.addWidget(left)

        centre = QWidget()
        cl = QVBoxLayout(centre)
        cl.setContentsMargins(4, 8, 4, 8)
        top = QHBoxLayout()
        top.addWidget(QLabel("Show"))
        self.mode = combo(["Layout", "Ct", "Tm"])
        self.mode.setToolTip("Layout: what the wells hold. Ct or Tm: the value of each well (colour: low to high).")
        self.mode.currentTextChanged.connect(self._show_values)
        top.addWidget(self.mode)
        self.dye_label = QLabel("Dye")
        top.addWidget(self.dye_label)
        self.dye = combo([])
        self.dye.setToolTip("Multiplex run: the dye (target) shown and named")
        self.dye.currentTextChanged.connect(self._show_values)
        top.addWidget(self.dye)
        top.addStretch(1)
        self.b_go = QPushButton("Create data sheet  ›", objectName="primary")
        self.b_go.setToolTip("The relative expression of each sample and gene as a data sheet (Ct, ΔCt, ΔΔCt, log2 "
                             "fold change, fold change) with a graph and its statistics. It stays linked to the run: "
                             "change the layout or the analysis, and it follows.")
        self.b_go.clicked.connect(self.make_sheet)
        top.addWidget(self.b_go)
        cl.addLayout(top)
        self.run_info = muted("")
        cl.addWidget(self.run_info)
        vsplit = QSplitter(Qt.Vertical)
        self.view = QpcrView()
        self.view.selectionChanged.connect(self._selection)
        self.view.pasted.connect(self.paste_names)
        self.view.menuWanted.connect(self._plate_menu)
        vsplit.addWidget(self.view)
        checks = QWidget()
        chl = QVBoxLayout(checks)
        chl.setContentsMargins(0, 4, 0, 0)
        self.checks_title = QLabel("<b>Checks</b>")
        chl.addWidget(self.checks_title)
        self.checks = QListWidget()
        self.checks.setWordWrap(True)
        self.checks.setToolTip("Click a check to select its wells on the plate (then exclude them, if needed).")
        self.checks.currentRowChanged.connect(self._check_chosen)
        chl.addWidget(self.checks, 1)
        vsplit.addWidget(checks)
        vsplit.setStretchFactor(0, 3)
        vsplit.setStretchFactor(1, 1)
        cl.addWidget(vsplit, 1)
        split.addWidget(centre)

        self.side = QTabWidget()
        self.side.addTab(self._layout_tab(), "Layout")
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sc.setWidget(self._analysis_tab())
        self.side.addTab(sc, "Analysis")
        split.addWidget(self.side)
        self.side.setMinimumWidth(340)
        split.setSizes([170, 900, 370])
        split.setStretchFactor(1, 1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(split)
        QShortcut(QKeySequence.Delete, self.view, activated=lambda: self.exclude(True))
        self._refresh_all()

    # ------------------------------------------------------------------------------ side: layout
    def _layout_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        v.addWidget(muted("Select wells (drag; a row letter or column number for the whole row or column; "
                          "Ctrl/⌘ adds), then say what they hold. Sample: the biological sample (its cDNA). "
                          "Condition: its group (e.g. control, treated). Replicate: the independent experiment. "
                          "Wells with the same sample and gene are technical replicates and are averaged."))
        box, form = form_box("Selected wells")
        self.sel_label = muted("")
        form.addRow(self.sel_label)
        self.f_type = combo(WELL_TYPES)
        self.f_type.setToolTip("Sample: quantified. NTC (no template) and Negative control (e.g. no RT): checked for "
                               "amplification. Standard, Calibrator, Positive control: kept, not quantified. "
                               "Empty: not used.")
        self.f_sample, self.f_gene, self.f_cond, self.f_rep = (QComboBox(editable=True) for _ in range(4))
        for f, tip in ((self.f_sample, "e.g. WT 1, KO 2 (the cDNA)"), (self.f_gene, "e.g. GAPDH, IL6"),
                       (self.f_cond, "e.g. Control, Treated (optional)"), (self.f_rep, "1, 2, 3 … (optional)")):
            f.setInsertPolicy(QComboBox.NoInsert)
            f.lineEdit().setPlaceholderText(tip)
            f.lineEdit().returnPressed.connect(self.apply_layout)
            f.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        form.addRow("Type", self.f_type)
        form.addRow("Sample", self.f_sample)
        form.addRow("Gene", self.f_gene)
        form.addRow("Condition", self.f_cond)
        form.addRow("Replicate", self.f_rep)
        btns = QHBoxLayout()
        b_apply = QPushButton("Apply")
        b_apply.setDefault(True)
        b_apply.setToolTip("Give the selected wells this type and the names typed (empty fields are kept). Enter in "
                           "a field does the same.")
        b_apply.clicked.connect(lambda: self.apply_layout())
        b_clear = QToolButton(text="Clear ▾")
        b_clear.setPopupMode(QToolButton.InstantPopup)
        cm = QMenu(b_clear)
        for key, label in (("sample", "sample name"), ("gene", "gene"), ("condition", "condition"),
                           ("replicate", "replicate")):
            cm.addAction(f"Remove the {label}", lambda k=key: self.clear_field(k))
        b_clear.setMenu(cm)
        b_num = QToolButton(text="Number ▾")
        b_num.setPopupMode(QToolButton.InstantPopup)
        nm = QMenu(b_num)
        nm.addAction("Samples 1, 2, 3 … across (by column)", lambda: self.number("sample", "across"))
        nm.addAction("Samples 1, 2, 3 … down (by row)", lambda: self.number("sample", "down"))
        nm.addSeparator()
        nm.addAction("Replicates 1, 2, 3 … across (by column)", lambda: self.number("replicate", "across"))
        nm.addAction("Replicates 1, 2, 3 … down (by row)", lambda: self.number("replicate", "down"))
        b_num.setMenu(nm)
        b_num.setToolTip("Number the selected wells: the sample name typed (e.g. 'WT ') followed by 1, 2, 3 …, or "
                         "replicates 1, 2, 3 … by column or row.")
        for b in (b_apply, b_clear, b_num):
            btns.addWidget(b)
        form.addRow(btns)
        v.addWidget(box)
        box2, f2 = form_box("Exclude")
        ex = QHBoxLayout()
        b_ex = QPushButton("Exclude wells…")
        b_ex.setToolTip("Leave the selected wells out of the analysis (crossed on the plate), with the reason. "
                        "The Delete key does the same.")
        b_ex.clicked.connect(lambda: self.exclude(True))
        b_in = QPushButton("Include again")
        b_in.clicked.connect(lambda: self.exclude(False))
        ex.addWidget(b_ex)
        ex.addWidget(b_in)
        f2.addRow(ex)
        v.addWidget(box2)
        box3, f3 = form_box("Names")
        self.names_info = muted("")
        f3.addRow(self.names_info)
        b_names = QPushButton("Check names…")
        b_names.setToolTip("Names written two ways (GAPDH / GADPH, Fluc / fluc) would be two genes or samples: "
                           "write them one way.")
        b_names.clicked.connect(self.check_names)
        f3.addRow(b_names)
        f3.addRow(muted("Names copied from Excel (a block of cells) paste as sample names at the first selected "
                        "well (Ctrl+V / ⌘V)."))
        v.addWidget(box3)
        v.addStretch(1)
        return w

    # ------------------------------------------------------------------------------ side: analysis
    def _analysis_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        box, form = form_box("Relative expression")
        self.a_refs = QListWidget()
        self.a_refs.setMaximumHeight(110)
        self.a_refs.setToolTip("The reference (housekeeping) genes: each sample is normalised to them (to their "
                               "geometric mean, when there are several).")
        self.a_refs.itemChanged.connect(self._spec_changed)
        form.addRow("Reference genes", self.a_refs)
        self.a_control = combo([])
        self.a_control.setToolTip("The group the others are compared with: its mean is 1 (fold change) or 0 "
                                  "(log2 fold change, ΔΔCt).")
        self.a_control.currentTextChanged.connect(self._spec_changed)
        form.addRow("Control", self.a_control)
        v.addWidget(box)
        box, form = form_box("Efficiency per gene")
        form.addRow(muted("100 % = the product doubles each cycle (the ΔΔCt method assumes it). With measured "
                          "efficiencies (a standard curve, or LinRegPCR) the result is corrected (Pfaffl)."))
        self.a_eff = QTableWidget(0, 2)
        self.a_eff.setHorizontalHeaderLabels(["Gene", "Efficiency"])
        self.a_eff.verticalHeader().setVisible(False)
        self.a_eff.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.a_eff.setMaximumHeight(170)
        form.addRow(self.a_eff)
        v.addWidget(box)
        box, form = form_box("Checks")
        self.a_sd = QDoubleSpinBox(minimum=0.05, maximum=5.0, singleStep=0.05, value=0.5, suffix=" cycles")
        self.a_sd.setToolTip("Technical replicates whose SD is above this are flagged.")
        self.a_ct = QDoubleSpinBox(minimum=20.0, maximum=50.0, singleStep=1.0, value=35.0, decimals=1)
        self.a_ct.setToolTip("Ct values above this are flagged: near the detection limit, imprecise.")
        for sp in (self.a_sd, self.a_ct):
            sp.valueChanged.connect(self._spec_changed)
        form.addRow("Replicate SD above", self.a_sd)
        form.addRow("Ct above", self.a_ct)
        v.addWidget(box)
        box, form = form_box("Result")
        self.notes = QLabel(wordWrap=True, textFormat=Qt.RichText)
        form.addRow(self.notes)
        self.methods = QPlainTextEdit(readOnly=True)
        self.methods.setMaximumHeight(120)
        self.methods.setToolTip("For the methods section (the statistics are described in the graph's Methods).")
        form.addRow(self.methods)
        b_copy = QPushButton("Copy methods text")
        b_copy.clicked.connect(lambda: QApplication.clipboard().setText(self.methods.toPlainText()))
        form.addRow(b_copy)
        v.addWidget(box)
        v.addStretch(1)
        return w

    # ---------------------------------------------------------------------------------- state
    def state(self):
        return {"runs": [r.to_json() for r in self.runs], "analyses": json.loads(json.dumps(self.analyses)),
                "current": self.current.id if self.current else None}

    def set_state(self, s):
        s = s or {}
        self.runs = [Run.from_json(j) for j in s.get("runs") or []]
        self.analyses = {k: dict(v) for k, v in (s.get("analyses") or {}).items()}
        self._refresh_all(s.get("current"))

    @property
    def current(self):
        i = self.list.currentRow()
        return self.runs[i] if 0 <= i < len(self.runs) else None

    def spec(self, run=None):
        run = run or self.current
        if run is None:
            return A.spec()
        return A.spec(self.analyses.setdefault(run.id, {}))

    def _edited(self, recompute=True):
        self.changed.emit()
        if recompute:
            self._timer.start()

    # ---------------------------------------------------------------------------------- runs
    def _refresh_all(self, current=None):
        self.b_examples.setVisible(not self.runs)
        self._filling = True
        self.list.clear()
        for r in self.runs:
            it = QListWidgetItem(r.name)
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            it.setToolTip(f"{r.name}\n{r.source}")
            self.list.addItem(it)
        self._filling = False
        idx = next((i for i, r in enumerate(self.runs) if r.id == current), len(self.runs) - 1 if self.runs else -1)
        self.list.setCurrentRow(idx)
        if idx < 0:
            self._run_chosen(-1)

    def _run_chosen(self, _row):
        if self._filling:
            return
        r = self.current
        self.view.plate = r
        self.view.selected = set()
        self._filling = True
        self.dye.clear()
        if r:
            self.dye.addItems(r.dyes())
        many = self._many = r is not None and len(r.dyes()) > 1
        self.dye.setVisible(many)
        self.dye_label.setVisible(many)
        self._filling = False
        self._show_run_info()
        self._fill_names()
        self._show_spec()
        self._selection()
        self._recompute()

    def _show_run_info(self):
        r = self.current
        if r is None:
            self.run_info.setText("")
            return
        m = r.meta
        bits = [m.get("device", ""), m.get("date", ""), (f"operator {m['operator']}" if m.get("operator") else ""),
                (f"“{m['title']}”" if m.get("title") else "")]
        n = len(r.used_wells())
        bits.append(f"{n} wells, {len(r.genes())} gene{'s' if len(r.genes()) != 1 else ''}")
        if m.get("layout_only"):
            bits.append("a layout without Ct values: add the results export (More › Add values …)")
        self.run_info.setText(html.escape("  ·  ".join(b for b in bits if b)))

    def _renamed(self, it):
        if self._filling:
            return
        i = self.list.row(it)
        if 0 <= i < len(self.runs) and it.text().strip():
            self.runs[i].name = it.text().strip()
            self._edited(False)

    def import_file(self, path=None, add=False):
        if path is None:
            paths, _ = QFileDialog.getOpenFileNames(self, "Import qPCR export", self.host._start_dir()
                                                    if hasattr(self.host, "_start_dir") else "", FILE_FILTER)
            if not paths:
                return
        else:
            paths = [path]
        self.import_files(paths, add=add)

    def import_files(self, paths, add=False):
        """Files dropped on the qPCR tab or chosen in Import…: each results table becomes a run; another export
        of a run already here (its Tm, the same date and device) joins it."""
        got, notes = [], []
        for p in paths:
            runs, ns = readers.load(p)
            notes += ns
            for run in runs:
                target = self.current if add else next((r for r in self.runs if r.same_run(run)), None)
                if target is not None:
                    n = target.merge(run)
                    target.meta.pop("layout_only", None) if not run.meta.get("layout_only") else None
                    notes.append(f"{run.name}: added to run '{target.name}' ({n} values).")
                    got.append(target)
                    continue
                self._ask_groups(run)
                self.runs.append(run)
                got.append(run)
        if got:
            self._refresh_all(got[-1].id)
            self._edited()
        if notes:
            QMessageBox.information(self, "qPCR import", "\n\n".join(notes))
        return got

    def _ask_groups(self, run):
        """The export's Group column means different things in different labs: ask once."""
        groups = run.meta.pop("groups", None)
        if not groups:
            return
        vals = list(dict.fromkeys(groups.values()))
        choice, ok = QInputDialog.getItem(
            self, "Group column", f"The export of '{run.name}' has a Group column ({', '.join(vals[:5])}"
            f"{' …' if len(vals) > 5 else ''}). What is it?", ["The condition", "The replicate", "Ignore it"], 0, False)
        if not ok or choice == "Ignore it":
            return
        key = "condition" if choice == "The condition" else "replicate"
        for w, g in groups.items():
            run.set_well(w, **{key: g})

    def load_examples(self):
        """The example run (sample_data/qpcr): a simulated qTOWER export with its layout and analysis."""
        try:
            spec = json.loads((EXAMPLES / "layouts.json").read_text(encoding="utf-8"))
        except OSError:
            return []
        added = []
        for name, info in spec.items():
            runs, _ = readers.load(str(EXAMPLES / name))
            if not runs:
                continue
            run = runs[0]
            for extra in info.get("add", []):
                more, _ = readers.load(str(EXAMPLES / extra))
                for m in more:
                    run.merge(m)
            for w, d in info.get("layout", {}).items():
                run.set_well(w, **d)
            self.runs.append(run)
            self.analyses[run.id] = dict(info.get("analysis", {}))
            added.append(run)
        if added:
            self._refresh_all(added[0].id)
            self._edited()
        return added

    def remove_run(self):
        r = self.current
        if r is None:
            return
        self.runs.remove(r)
        self.analyses.pop(r.id, None)
        self._refresh_all()
        self._edited(False)

    # ---------------------------------------------------------------------------------- layout
    def _selection(self):
        r, sel = self.current, sorted(self.view.selected, key=well_rc)
        if r is None or not sel:
            self.sel_label.setText("No wells selected." if r else "")
            return
        infos = [r.info(w) for w in sel]
        self.sel_label.setText(f"{len(sel)} well{'s' if len(sel) != 1 else ''}: {', '.join(sel[:8])}"
                               f"{' …' if len(sel) > 8 else ''}")
        self._filling = True
        one = lambda k: (infos[0][k] if len({str(i[k]) for i in infos}) == 1 else "")   # noqa: E731
        self.f_type.setCurrentText(one("type") or "Sample")
        for f, k in ((self.f_sample, "sample"), (self.f_gene, "treatment"), (self.f_cond, "condition"),
                     (self.f_rep, "replicate")):
            f.setCurrentText(str(one(k)))
        self._filling = False

    def _fill_names(self):
        r = self.current
        lists = {self.f_sample: set(), self.f_gene: set(), self.f_cond: set(), self.f_rep: set()}
        if r:
            for w in r.wells():
                i = r.info(w)
                lists[self.f_sample].add(str(i["sample"]))
                lists[self.f_cond].add(str(i["condition"]))
                lists[self.f_rep].add(str(i["replicate"]))
            lists[self.f_gene] = set(r.genes())
        for f, names in lists.items():
            t = f.currentText()
            f.clear()
            f.addItems(sorted((n for n in names if n), key=str.lower))
            f.setCurrentText(t)
        pairs = self._similar()
        self.names_info.setText(f"{len(pairs)} name{'s' if len(pairs) != 1 else ''} may be written two ways." if pairs
                                else "No names written two ways.")

    def _dye_records(self, run, wells):
        dye = self.dye.currentText() if self._many else None
        return [x for x in run.records if x["well"] in wells and (dye is None or x.get("dye") == dye)]

    def apply_layout(self, clear=False):
        r, sel = self.current, list(self.view.selected)
        if r is None or not sel:
            return
        values = {"type": self.f_type.currentText()}
        for key, f in (("sample", self.f_sample), ("condition", self.f_cond), ("replicate", self.f_rep)):
            t = f.currentText().strip()
            if t:
                values[key] = int(t) if key == "replicate" and t.isdigit() else t
        for w in sel:
            r.set_well(w, **values)
        gene = self.f_gene.currentText().strip()
        if gene:
            recs = self._dye_records(r, set(sel))
            for x in recs:
                x["gene"] = gene
            have = {x["well"] for x in r.records}
            if r.meta.get("layout_only"):
                for w in sel:
                    if w not in have:
                        r.records.append({"well": w, "dye": self.dye.currentText() or "", "gene": gene, "ct": None,
                                          "no_ct": False, "tm": None, "quantity": None})
        self._after_layout()
        self.host.statusBar().showMessage("Labelled. When the wells are named: choose the reference genes and the "
                                          "control (Analysis), then Create data sheet ›.", 8000)

    def clear_field(self, key):
        r, sel = self.current, list(self.view.selected)
        if r is None or not sel:
            return
        if key == "gene":
            for x in self._dye_records(r, set(sel)):
                x["gene"] = ""
        else:
            for w in sel:
                r.set_well(w, **{key: ""})
        self._after_layout()

    def number(self, key, direction):
        r, sel = self.current, list(self.view.selected)
        if r is None or not sel:
            return
        rc = [well_rc(w) for w in sel]
        lines = sorted({c for _, c in rc}) if direction == "across" else sorted({row for row, _ in rc})
        prefix = self.f_sample.currentText() if key == "sample" else ""
        if key == "sample" and prefix and prefix[-1].isdigit():
            prefix += " "
        for w, (row, c) in zip(sel, rc):
            n = lines.index(c if direction == "across" else row) + 1
            r.set_well(w, **{key: f"{prefix}{n}" if key == "sample" else n})
        self._after_layout()

    def exclude(self, on):
        r, sel = self.current, list(self.view.selected)
        if r is None or not sel:
            return
        note = ""
        if on:
            note, ok = QInputDialog.getText(self, "Exclude wells", f"Why are {len(sel)} well"
                                            f"{'s' if len(sel) != 1 else ''} left out? (optional, kept with the "
                                            "run)")
            if not ok:
                return
        for w in sel:
            r.set_well(w, excluded=on, note=note.strip() if on else "")
        self._after_layout()

    def paste_names(self, text):
        """A block of names copied from Excel: sample names from the first selected well on."""
        r = self.current
        if r is None or not text.strip():
            return
        r0, c0 = self.view.top_left()
        from ..plates.model import ROW_LETTERS
        for i, line in enumerate(text.rstrip("\n").split("\n")):
            for j, name in enumerate(line.rstrip("\r").split("\t")):
                if name.strip() and r0 + i < r.rows and c0 + j < r.cols:
                    r.set_well(f"{ROW_LETTERS[r0 + i]}{c0 + j + 1}", sample=name.strip())
        self._after_layout()

    def _plate_menu(self, pos):
        m = QMenu(self)
        m.addAction("Exclude wells…", lambda: self.exclude(True))
        m.addAction("Include again", lambda: self.exclude(False))
        m.exec(pos)

    def _after_layout(self):
        self._fill_names()
        self.view.update()
        self._selection()
        self._show_spec()
        self._edited()

    def _similar(self):
        r = self.current
        if r is None:
            return []
        t = r.table()
        out = []
        for kind, col in (("Gene", "Gene"), ("Sample", "Sample"), ("Condition", "Condition")):
            counts = t[col].astype(str).value_counts()
            for a, b in qc.similar_names(counts.index):
                keep, other = (a, b) if counts[a] >= counts[b] else (b, a)
                out.append((kind, keep, other, int(counts[keep]), int(counts[other])))
        return out

    def check_names(self):
        pairs = self._similar()
        r = self.current
        if r is None:
            return
        if not pairs:
            QMessageBox.information(self, "Names", "No names on this run look like one name written two ways.")
            return
        dlg = NamesDialog(pairs, self)
        if not dlg.exec():
            return
        for kind, keep, other in dlg.chosen():
            if kind == "Gene":
                for x in r.records:
                    if x.get("gene") == other:
                        x["gene"] = keep
            else:
                key = kind.lower()
                for w, d in r.layout.items():
                    if str(d.get(key, "")) == other:
                        d[key] = keep
        self._after_layout()

    # ---------------------------------------------------------------------------------- analysis
    def _show_spec(self):
        r = self.current
        s = self.spec(r)
        self._filling = True
        self.a_refs.clear()
        self.a_control.clear()
        self.a_eff.setRowCount(0)
        if r is not None:
            genes = r.genes()
            if not s["references"]:
                s["references"] = [g for g in genes if REFERENCE_WORDS.search(g)][:2]
                self.analyses[r.id]["references"] = s["references"]
            for g in genes:
                it = QListWidgetItem(g)
                it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
                it.setCheckState(Qt.Checked if g in s["references"] else Qt.Unchecked)
                self.a_refs.addItem(it)
            t = r.table()
            groups = A.groups(A.usable(t, s)) if len(t) else []
            self.a_control.addItems(groups)
            if s["control"] in groups:
                self.a_control.setCurrentText(s["control"])
            elif groups:
                ctrl = next((g for g in groups if g.lower().startswith(("ctrl", "control", "mock", "wt", "untreat",
                                                                        "dmso", "vehicle", "dark"))), groups[0])
                self.a_control.setCurrentText(ctrl)
                self.analyses[r.id]["control"] = ctrl
            self.a_eff.setRowCount(len(genes))
            for i, g in enumerate(genes):
                it = QTableWidgetItem(g)
                it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                self.a_eff.setItem(i, 0, it)
                sp = QDoubleSpinBox(minimum=50.0, maximum=150.0, singleStep=1.0, decimals=1, suffix=" %")
                sp.setValue(100 * (A.efficiency(s, g) - 1))
                sp.setToolTip(f"Amplification efficiency of {g}: 100 % = the product doubles each cycle "
                              "(E = 2). Typical good assays: 90–110 %.")
                sp.valueChanged.connect(lambda v, gene=g: self._eff_changed(gene, v))
                self.a_eff.setCellWidget(i, 1, sp)
            self.a_sd.setValue(float(s["max_sd"]))
            self.a_ct.setValue(float(s["max_ct"]))
        self._filling = False

    def _eff_changed(self, gene, value):
        if self._filling or self.current is None:
            return
        s = self.analyses.setdefault(self.current.id, {})
        s.setdefault("efficiency", {})[gene] = round(1 + value / 100, 4)
        self._edited()

    def _spec_changed(self, *_):
        if self._filling or self.current is None:
            return
        s = self.analyses.setdefault(self.current.id, {})
        s["references"] = [self.a_refs.item(i).text() for i in range(self.a_refs.count())
                           if self.a_refs.item(i).checkState() == Qt.Checked]
        s["control"] = self.a_control.currentText()
        s["max_sd"], s["max_ct"] = self.a_sd.value(), self.a_ct.value()
        self._edited()

    def _recompute(self):
        r = self.current
        self.result = None
        self.checks.clear()
        if r is None:
            self.notes.setText("")
            self.methods.setPlainText("")
            self.checks_title.setText("<b>Checks</b>")
            self._show_values()
            return
        s = self.spec(r)
        t = r.table()
        flags = qc.flags(t, s) if len(t) else []
        self._flags = flags
        for f in flags:
            it = QListWidgetItem(("⚠ " if f["level"] == "warn" else "ℹ ") + f["text"])
            if f["level"] == "warn":
                it.setForeground(QColor("#b9770e"))
            self.checks.addItem(it)
        nw = sum(f["level"] == "warn" for f in flags)
        self.checks_title.setText(f"<b>Checks</b> · {nw} warning{'s' if nw != 1 else ''}, "
                                  f"{len(flags) - nw} note{'s' if len(flags) - nw != 1 else ''}" if flags else
                                  "<b>Checks</b> · nothing to report")
        try:
            sheet, notes = A.relative(t, s)
            self.result = (sheet, notes)
            n = len(sheet)
            txt = f"{n} row{'s' if n != 1 else ''} (one per sample and gene of interest)."
            if notes:
                txt += "<br>" + "<br>".join(html.escape(x) for x in notes)
            self.notes.setText(txt)
            self.methods.setPlainText(A.methods(t, s))
            if s.get("sheet") and s["sheet"] in (getattr(self.host, "book", None) or {}) and n:
                self.host.put_sheet(s["sheet"], sheet, quiet=True)
        except ValueError as e:
            self.notes.setText(f"<span style='color:#c0392b'>{html.escape(str(e))}</span>")
            self.methods.setPlainText("")
        self._show_values()
        self.b_go.setEnabled(self.result is not None)

    def _check_chosen(self, row):
        flags = getattr(self, "_flags", [])
        if 0 <= row < len(flags):
            self.view.selected = set(flags[row]["wells"])
            self.view.update()
            self._selection()

    def _show_values(self, *_):
        r = self.current
        mode = self.mode.currentText()
        if r is None or mode == "Layout":
            self.view.mode, self.view.values = "Layout", None
        else:
            dye = self.dye.currentText() if self._many else None
            vals = r.values(mode.lower(), dye)
            self.view.mode = "Values"
            self.view.value_label = mode
            self.view.values = pd.Series({w: (np.nan if v is None else float(v)) for w, v in vals.items()}, dtype=float)
        self.view.update()

    def make_sheet(self):
        r = self.current
        if r is None:
            return
        self._recompute()
        if self.result is None or not len(self.result[0]):
            QMessageBox.information(self, "Data sheet", "Nothing to put in a sheet yet: name the samples and genes "
                                    "(Layout) and choose the reference genes (Analysis).")
            return
        s = self.analyses.setdefault(r.id, {})
        name = s.get("sheet") or f"{r.name} expression"
        new = name not in (getattr(self.host, "book", None) or {})
        name = self.host.put_sheet(name, self.result[0])
        if not name:
            return
        s["sheet"] = name
        if new and hasattr(self.host, "stats_panel"):    # fold changes are compared on a log scale (ΔΔCt)
            self.host.stats_panel.log.setChecked(True)
        if not new:
            self.host.open_sheet(name)
            self.host._go_view(0)
        self._edited(False)
