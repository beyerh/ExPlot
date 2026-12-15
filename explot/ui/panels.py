"""Statistics and curve-fit panels of the Format dock."""

import itertools

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDoubleSpinBox, QFormLayout, QGroupBox, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QPushButton, QSizePolicy, QStyledItemDelegate,
    QTableWidget, QTableWidgetItem, QSpinBox, QToolButton, QVBoxLayout, QWidget,
)

from .. import curvefit
from .. import settings as settings_lib
from ..core import fitting
from ..core import stats as st


class Section(QGroupBox):
    """An inspector section: a header line with a chevron; click the header to fold it away."""
    HEADER = 30

    def __init__(self, title, collapsed=False, parent=None):
        super().__init__(title, parent)
        self.setObjectName("section")
        self.setCheckable(True)
        self.setChecked(not collapsed)
        self.toggled.connect(self._fold)
        self._fold(not collapsed)

    def _fold(self, open_):
        self.setMaximumHeight(16777215 if open_ else self.HEADER)


def form_box(title, collapsed=False):
    box = Section(title, collapsed)
    form = QFormLayout(box)
    form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
    form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)
    form.setHorizontalSpacing(10)
    form.setVerticalSpacing(6)
    return box, form


def combo(items, current=None, wide=False):
    c = QComboBox()
    c.addItems(items)
    c.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    if wide:
        c.setMinimumContentsLength(14)
        c.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
    if current is not None:
        c.setCurrentText(current)
    return c


class LabelCombo(QComboBox):
    """A combo box that shows short names for long settings values: the values (what settings, projects and
    the statistics use) stay the full option texts, and each item's tooltip explains it in full."""

    def __init__(self, options, current=None):
        super().__init__()
        for value, label, tip in options:
            self.addItem(label, value)
            self.setItemData(self.count() - 1, tip, Qt.ToolTipRole)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setMinimumContentsLength(14)
        self.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        if current is not None:
            self.setCurrentText(current)

    def currentText(self):
        value = self.currentData()
        return value if value is not None else super().currentText()

    def findText(self, text, *args):
        i = self.findData(text)
        return i if i >= 0 else super().findText(text, *args)

    def setCurrentText(self, text):
        i = self.findText(text)
        if i >= 0:
            self.setCurrentIndex(i)


GROUPED_LABELS = [
    (st.GROUPED_SEPARATE_RAW, "No correction across categories",
     "Separate tests per category, each category on its own: a test in each category with its own variance, "
     "not corrected across the categories (with 3+ groups, the post-hoc test corrects within the category). "
     "Fits when each category is its own claim (\"it works in HEK\", separately \"in CHO\")."),
    (st.GROUPED_SEPARATE_HOLM, "Family-wise error (Holm-Šídák)",
     "Separate tests per category, corrected across the categories for the family-wise error (Holm-Šídák; with "
     "3+ groups, within each category and then Šídák across): the chance of any false positive on the graph "
     "stays at alpha. Fits when any single hit is the claim (\"it works in at least one\")."),
    (st.GROUPED_SEPARATE_FDR, "False discovery rate (BH)",
     "Separate tests per category, false discovery rate across the categories (Benjamini-Hochberg q-values over "
     "all comparisons of the graph): among the hits, the expected share of false ones stays at most alpha. Fits "
     "a screen whose result is a list of hits (\"these 3 of 20 genes respond\")."),
    (st.GROUPED_TWO_WAY, "Two-way ANOVA",
     "Two-way ANOVA + multiple comparisons (chosen by Compare): one model for categories × groups with the "
     "interaction, variance pooled over all cells, as GraphPad Prism does for grouped data."),
    (st.GROUPED_TWO_WAY_RM, "Two-way RM ANOVA (subjects = Replicate)",
     "Two-way repeated measures ANOVA (subjects = Replicate) + Šídák: the same subjects are measured in every "
     "group of every category."),
]


class FontCombo(QComboBox):
    """Font list that keeps a font that is not installed here (Arial on Linux, a project made on another
    computer): it is listed first and kept in the settings, and the graph uses a similar font."""

    def setCurrentText(self, text):
        text = str(text or "")
        if text and self.findText(text) < 0:
            self.insertItem(0, text)
            self.setItemData(0, "Not installed on this computer: the graph uses a similar font. Exported "
                                "files and other computers that have it use this font.", Qt.ToolTipRole)
        super().setCurrentText(text)


def font_combo(current="Arial"):
    """Usual journal fonts first, then every other installed font (type to jump)."""
    from .. import plotting
    common, rest = plotting.available_fonts()
    c = FontCombo()
    c.addItems(common)
    c.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    if rest:
        c.insertSeparator(c.count())
        c.addItems(rest)
    c.setMaxVisibleItems(20)
    c.setCurrentText(current)
    return c


def muted(text=""):
    return QLabel(text, objectName="muted", wordWrap=True)


# ----------------------------------------------------------------------------
# Statistics
# ----------------------------------------------------------------------------

BRACKET_STYLES = ["Brackets", "Stars above groups (vs control)"]


WILCOXON = "Wilcoxon signed-rank test (non-parametric)"


class StatsPanel(QWidget):
    changed = Signal()
    guide_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._groups = []
        self.family_asked = False      # the "one family or per category?" question was answered for this graph
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 4, 10, 10)
        self.enabled = QCheckBox("Run statistics and mark significance", checked=True)
        top = QHBoxLayout()
        top.addWidget(self.enabled, 1)
        guide = QToolButton(text="Test wizard…",
                            toolTip="A few questions about your experiment choose the tests, with a sketch "
                                    "of your graph")
        guide.clicked.connect(self.guide_requested)
        top.addWidget(guide)
        lay.addLayout(top)

        box, form = form_box("Tests")
        d = st.DEFAULT_SETTINGS
        self.ttest = combo(st.TTEST_OPTIONS, d["test_type"], True)
        self.alternative = combo(st.ALTERNATIVE_OPTIONS, d["alternative"])
        self.anova = combo(st.ANOVA_OPTIONS, d["anova_type"], True)
        self.posthoc = combo(st.POSTHOC_OPTIONS, d["posthoc_type"], True)
        self.grouped = LabelCombo(GROUPED_LABELS, d["grouped_analysis"])
        self.family = combo(st.FAMILY_OPTIONS, d["two_way_family"])
        self.family.setToolTip("After a two-way ANOVA, which comparisons are corrected together. One family "
                               "for the graph: across all categories (strictest; protects every claim of the "
                               "graph at once). One family per category: within each category only, as GraphPad "
                               "Prism recommends; fits when each category answers its own question.")
        self.zeros = combo(st.ZERO_OPTIONS, d["wilcoxon_zeros"])
        self.zeros.setToolTip("Pairs whose difference is zero in a Wilcoxon signed-rank test: ignored "
                              "(Wilcoxon's method, the usual default, also in Prism) or ranked with the other "
                              "differences and then left out of the signed ranks (Pratt's method, also used by "
                              "R). Without zero differences both give the same result.")
        self.alpha = QDoubleSpinBox(minimum=0.001, maximum=0.2, singleStep=0.01, decimals=3, value=0.05)
        self.log = QCheckBox("Compare on a log scale (fold changes)")
        self.log.setToolTip("The tests compare the logarithms of the values, and differences become ratios "
                            "(fold changes) of geometric means. Off by default: mean ± SD with Welch's tests suits "
                            "most data. Turn it on when the question is \u201cby how many fold?\u201d (induction "
                            "relative to a control, expression, titers over several orders of magnitude). "
                            "Needs values above 0. The graph keeps the original values. Rank tests give the "
                            "same result on either scale.")
        self._situation = None          # what the shown data needs (set_situation): None = everything applies
        self.pipeline = QLabel(objectName="pipeline", wordWrap=True, textFormat=Qt.RichText)
        self.pipeline.setToolTip("The tests run on the groups shown now. Settings that do not apply to them "
                                 "are greyed out.")
        self.pipeline.hide()
        form.addRow(self.pipeline)
        form.addRow("2 groups", self.ttest)
        form.addRow("Alternative", self.alternative)
        form.addRow("3+ groups", self.anova)
        form.addRow("Zero differences", self.zeros)
        form.addRow("Grouped data", self.grouped)
        form.addRow("Family", self.family)
        form.addRow("Scale", self.log)
        form.addRow("Alpha", self.alpha)
        self.tests_form = form
        self._tips = {w: w.toolTip() for w in (self.ttest, self.alternative, self.anova, self.grouped, self.zeros,
                                               self.family)}
        lay.addWidget(box)

        box, form = form_box("Multiple comparisons")
        self.compare = combo(st.COMPARE_OPTIONS, st.COMPARE_ALL)
        self.control = combo([])
        self.pairs = QListWidget()
        self.pairs.setMinimumHeight(110)
        self.compare_hint = muted()
        self.ref_value = QLineEdit()
        self.ref_value.setPlaceholderText("automatic: 100 after % of control, 1 after fold change, else 0")
        self.ref_value.setToolTip("The value every group is compared with (the hypothetical mean or median)")
        self.one_sample = combo(st.ONE_SAMPLE_TESTS, st.ONE_SAMPLE_TESTS[0])
        form.addRow("Compare", self.compare)
        form.addRow("Value", self.ref_value)
        form.addRow("Test", self.one_sample)
        form.addRow("Post-hoc", self.posthoc)
        self.method = QLabel(textFormat=Qt.RichText)
        self.method.setToolTip("After a two-way ANOVA the method follows Compare: all pairs → Tukey, each vs "
                               "control → Dunnett, selected pairs or two groups → Šídák (always Šídák after the "
                               "repeated-measures two-way ANOVA). All use the ANOVA's pooled variance.")
        form.addRow("Method", self.method)
        form.addRow("Control", self.control)
        form.addRow("Pairs", self.pairs)
        form.addRow(self.compare_hint)
        self.cmp_form = form
        lay.addWidget(box)

        box, form = form_box("On the graph")
        self.show_ns = QCheckBox("Also mark non-significant (ns)")
        self.bracket_style = combo(BRACKET_STYLES)
        form.addRow("Style", self.bracket_style)
        form.addRow(self.show_ns)
        self.graph_form = form          # the window adds the graph panel's star size and bracket spacing
        lay.addWidget(box)
        lay.addStretch(1)

        for w in (self.ttest, self.alternative, self.anova, self.posthoc, self.grouped, self.compare, self.control,
                  self.bracket_style, self.one_sample, self.zeros, self.family):
            w.currentTextChanged.connect(self._changed)
        self.ref_value.editingFinished.connect(self._changed)
        for w in (self.enabled, self.show_ns, self.log):
            w.toggled.connect(self._changed)
        self.alpha.valueChanged.connect(self._changed)
        self.pairs.itemChanged.connect(self._changed)
        self._update()
        self.anova.textActivated.connect(self._match_posthoc)     # user choice only, not when loading

    def _changed(self, *_):
        self._update()
        self.changed.emit()

    def _update(self):
        mode = self.compare.currentText()
        self.cmp_form.setRowVisible(self.posthoc, mode == st.COMPARE_ALL)
        self.cmp_form.setRowVisible(self.control, mode == st.COMPARE_CONTROL)
        self.cmp_form.setRowVisible(self.pairs, mode == st.COMPARE_SELECTED)
        self.cmp_form.setRowVisible(self.ref_value, mode == st.COMPARE_VALUE)
        self.cmp_form.setRowVisible(self.one_sample, mode == st.COMPARE_VALUE)
        hints = {st.COMPARE_ALL: "Every pair of groups, corrected by the post-hoc test.",
                 st.COMPARE_CONTROL: "Each group against the control: Dunnett's test after a one-way ANOVA "
                                     "(fewer comparisons, more power).",
                 st.COMPARE_SELECTED: "Only the ticked pairs, corrected for that number of comparisons (Šídák; "
                                      "Dunn after Kruskal-Wallis).",
                 st.COMPARE_VALUE: "Each group against a fixed value (one-sample tests, Holm-Šídák corrected), "
                                   "e.g. whether a treatment differs from 100 % of control. Shown as stars "
                                   "above the groups."}
        self.compare_hint.setText(hints[mode])
        self._apply_situation(mode)
        self._show_two_way_method(mode)
        self.bracket_style.setEnabled(mode == st.COMPARE_CONTROL)
        self.bracket_style.setToolTip("Brackets between the compared groups, or stars above each group"
                                      if mode == st.COMPARE_CONTROL else
                                      "Stars above the groups need Compare: 'Each vs control'; "
                                      "other comparisons are shown as brackets.")

    def _show_two_way_method(self, mode):
        """After a two-way ANOVA the Compare choice picks the method: say which, instead of a post-hoc box."""
        sit = self._situation
        grouped = self.grouped.currentText()
        two_way = (grouped in (st.GROUPED_TWO_WAY, st.GROUPED_TWO_WAY_RM) and mode != st.COMPARE_VALUE
                   and (sit is None or bool(sit.get("grouped"))))
        self.cmp_form.setRowVisible(self.method, two_way)
        if not two_way:
            return
        self.cmp_form.setRowVisible(self.posthoc, False)
        k = max((sit or {}).get("sizes") or [3])
        name = st.two_way_method(grouped, mode, k)
        why = {"Tukey": "all pairs of groups in each category",
               "Dunnett": "each group against the control in each category"}.get(
            name, "two groups per category" if k == 2 else
            "the ticked pairs" if mode == st.COMPARE_SELECTED else "the chosen pairs")
        self.method.setText(f"<b>{name}</b>: {why}")
        self.compare_hint.setText("After a two-way ANOVA, Compare picks the method: All pairs → Tukey, "
                                  "Each vs control → Dunnett, Selected pairs or two groups → Šídák"
                                  + (" (always Šídák with repeated measures)." if grouped == st.GROUPED_TWO_WAY_RM
                                     else "."))

    def set_situation(self, situation):
        """What the groups shown now need: {"grouped": bool, "sizes": {groups per comparison, ...},
        "n_cat": categories, "runs": text of the tests that ran}, or None (no statistics: all settings apply)."""
        self._situation = situation
        if situation and situation.get("runs"):
            self.pipeline.setText(situation["runs"])
            self.pipeline.show()
        else:
            self.pipeline.hide()
        self._update()

    def applicable(self):
        """{setting widget: reason it does not apply ("" = it applies)} for the data shown now."""
        out = {w: "" for w in (self.ttest, self.alternative, self.anova, self.grouped, self.posthoc, self.zeros,
                               self.family)}
        sit = self._situation
        mode = self.compare.currentText()
        sizes = set((sit or {}).get("sizes") or ())
        two_way = bool(sit and sit.get("grouped")) and self.grouped.currentText() in (st.GROUPED_TWO_WAY,
                                                                                        st.GROUPED_TWO_WAY_RM)
        wilcoxon = (self.one_sample.currentText().startswith("Wilcoxon") if mode == st.COMPARE_VALUE else
                    not two_way and ((self.ttest.currentText() == WILCOXON and (not sit or 2 in sizes))
                                     or (self.anova.currentText() == "Friedman test (non-parametric)"
                                         and (not sit or any(k >= 3 for k in sizes)))))
        if not wilcoxon:
            out[self.zeros] = "Not used: only Wilcoxon signed-rank tests (paired or vs a value) use this."
        if not two_way or mode == st.COMPARE_VALUE:
            out[self.family] = ("Not used: only for the comparisons after a two-way ANOVA (for separate tests, "
                                "'Grouped data' sets the family).")
        elif sit and (sit.get("n_cat") or 0) < 2:
            out[self.family] = "Not used: the graph has only one category."
        if not sit:
            return out
        grouped = bool(sit.get("grouped"))
        if not grouped:
            out[self.grouped] = "Not used: the graph has no groups within the categories."
        if mode == st.COMPARE_VALUE:
            why = "Not used: each group is compared with a fixed value (one-sample tests below)."
            out[self.ttest] = out[self.anova] = out[self.posthoc] = why
            return out
        if two_way:
            why = "Not used: the two-way ANOVA tests all groups and categories together."
            out[self.ttest] = out[self.anova] = out[self.alternative] = why
            out[self.posthoc] = ("Not used: after the two-way ANOVA, groups are compared by Tukey (all pairs), "
                                 "Dunnett (vs control) or Šídák (two groups).")
            return out
        where = "in each category" if grouped else "here"
        if 2 not in sizes:
            out[self.ttest] = out[self.alternative] = f"Not used: no comparison {where} has exactly 2 groups."
        if not any(k >= 3 for k in sizes):
            out[self.anova] = f"Not used: every comparison {where} has 2 groups (the 2-group test is used)."
            out[self.posthoc] = out[self.anova]
        elif out[self.anova] == "" and 2 not in sizes:
            out[self.alternative] = "Not used: ANOVA and post-hoc tests are two-sided."
        return out

    def _apply_situation(self, mode=None):
        reasons = self.applicable()
        if mode == st.COMPARE_ALL and reasons[self.posthoc]:
            self.compare_hint.setText(reasons[self.posthoc].replace("Not used: ", "No post-hoc test: "))
        for w, why in reasons.items():
            form = self.cmp_form if w is self.posthoc else self.tests_form
            w.setEnabled(not why)
            label = form.labelForField(w)
            if label is not None:
                label.setEnabled(not why)
            w.setToolTip(why or self._tips.get(w, ""))

    def set_groups(self, names):
        """Names of the groups being compared (x categories, or the groups within categories)."""
        names = [str(n) for n in names]
        if names == self._groups:
            return
        self._groups = names
        cur = self.control.currentText()
        checked = {self.pairs.item(i).data(Qt.UserRole) for i in range(self.pairs.count())
                   if self.pairs.item(i).checkState() == Qt.Checked}
        for w in (self.control, self.pairs):
            w.blockSignals(True)
        self.control.clear()
        self.control.addItems(names)
        if cur in names:
            self.control.setCurrentText(cur)
        self.pairs.clear()
        for a, b in itertools.combinations(names, 2):
            item = QListWidgetItem(f"{a}  vs  {b}")
            item.setData(Qt.UserRole, (a, b))
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if (a, b) in checked else Qt.Unchecked)
            self.pairs.addItem(item)
        pending = getattr(self, "_pending", None)
        if pending:   # control / pairs from a project, now that the groups are known
            if str(pending.get("control")) in names:
                self.control.setCurrentText(str(pending["control"]))
            wanted = {tuple(str(v) for v in p) for p in pending.get("pairs", [])}
            for i in range(self.pairs.count()):
                it = self.pairs.item(i)
                it.setCheckState(Qt.Checked if tuple(it.data(Qt.UserRole)) in wanted else Qt.Unchecked)
            self._pending = None
        for w in (self.control, self.pairs):
            w.blockSignals(False)

    def settings(self):
        pairs = [list(self.pairs.item(i).data(Qt.UserRole)) for i in range(self.pairs.count())
                 if self.pairs.item(i).checkState() == Qt.Checked]
        return {"test_type": self.ttest.currentText(), "alternative": self.alternative.currentText(),
                "anova_type": self.anova.currentText(), "posthoc_type": self.posthoc.currentText(),
                "grouped_analysis": self.grouped.currentText(), "alpha_level": self.alpha.value(),
                "comparisons": self.compare.currentText(), "control": self.control.currentText() or None,
                "pairs": pairs, "ref_value": self.ref_value.text().strip(),
                "one_sample_test": self.one_sample.currentText(), "wilcoxon_zeros": self.zeros.currentText(),
                "two_way_family": self.family.currentText(), "log_scale": self.log.isChecked()}

    def apply(self, changes):
        """Set some settings (from advice or the test wizard) and redraw once."""
        widgets = {"test_type": self.ttest, "alternative": self.alternative, "anova_type": self.anova,
                   "posthoc_type": self.posthoc, "grouped_analysis": self.grouped, "comparisons": self.compare,
                   "two_way_family": self.family}
        blocked = list(widgets.values()) + [self.control, self.enabled, self.log]
        for w in blocked:
            w.blockSignals(True)
        try:
            self.enabled.setChecked(True)
            for key, w in widgets.items():
                if key in changes and w.findText(str(changes[key])) >= 0:
                    w.setCurrentText(str(changes[key]))
            if changes.get("control") is not None and self.control.findText(str(changes["control"])) >= 0:
                self.control.setCurrentText(str(changes["control"]))
            if "log_scale" in changes:
                self.log.setChecked(bool(changes["log_scale"]))
        finally:
            for w in blocked:
                w.blockSignals(False)
        self._changed()

    def stars_above(self):
        return (self.compare.currentText() == st.COMPARE_CONTROL
                and self.bracket_style.currentText() == BRACKET_STYLES[1])

    # project files
    def state(self):
        return {**self.settings(), "enabled": self.enabled.isChecked(), "show_ns": self.show_ns.isChecked(),
                "bracket_style": self.bracket_style.currentText(), "family_asked": self.family_asked}

    def _match_posthoc(self, anova):
        """Pick a post-hoc test that suits the chosen ANOVA when the current one does not."""
        ph = self.posthoc.currentText()
        paired, blocked = st.PAIRED_POSTHOC, st.BLOCKED_POSTHOC
        nonpar = st.NONPARAMETRIC_POSTHOC
        if anova == "Repeated measures ANOVA":
            want = None if ph == paired else paired
        elif anova == "Friedman test (non-parametric)":
            want = None if ph in blocked or ph == paired else "Conover's test (non-parametric)"
        elif anova == "Kruskal-Wallis H test (non-parametric)":
            want = None if ph in nonpar else "Dunn's test"
        elif anova == "Welch's ANOVA":
            want = None if ph in ("Dunnett's T3", "Games-Howell", "Tamhane's T2") else "Dunnett's T3"
        else:
            want = None if ph not in nonpar and ph != paired else "Tukey's HSD"
        if want:
            self.posthoc.setCurrentText(want)

    def set_state(self, s):
        for key, w in (("test_type", self.ttest), ("alternative", self.alternative), ("anova_type", self.anova),
                       ("posthoc_type", self.posthoc), ("grouped_analysis", self.grouped),
                       ("comparisons", self.compare), ("bracket_style", self.bracket_style),
                       ("one_sample_test", self.one_sample), ("wilcoxon_zeros", self.zeros),
                       ("two_way_family", self.family)):
            if key in s:
                w.setCurrentText(st.LEGACY_OPTIONS.get(s[key], s[key]))
        self.ref_value.setText(str(s.get("ref_value", "") or ""))
        self.alpha.setValue(float(s.get("alpha_level", 0.05)))
        self.enabled.setChecked(bool(s.get("enabled", True)))
        self.show_ns.setChecked(bool(s.get("show_ns", False)))
        self.log.setChecked(bool(s.get("log_scale", False)))
        self.family_asked = bool(s.get("family_asked", False))
        self._pending = s   # control / pairs are applied once the groups are known
        if s.get("control"):
            if self.control.findText(str(s["control"])) < 0:
                self.control.addItem(str(s["control"]))
            self.control.setCurrentText(str(s["control"]))
        wanted = {tuple(p) for p in s.get("pairs", [])}
        for i in range(self.pairs.count()):
            it = self.pairs.item(i)
            it.setCheckState(Qt.Checked if tuple(it.data(Qt.UserRole)) in wanted else Qt.Unchecked)


# ----------------------------------------------------------------------------
# Curve fit
# ----------------------------------------------------------------------------

class FitPanel(QWidget):
    changed = Signal()
    estimate_requested = Signal()
    edit_models_requested = Signal()

    COLS = ["Parameter", "Start", "Fixed", "Shared", "Min", "Max"]

    def __init__(self, models, parent=None):
        super().__init__(parent)
        self.models = models
        self._loading = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 4, 10, 10)
        self.enabled = QCheckBox("Fit a curve (XY graphs)")
        lay.addWidget(self.enabled)

        box, form = form_box("Model")
        self.model = combo(sorted(models, key=str.lower), "Four-Parameter Logistic", True)
        self.b_models = QPushButton("Models…")
        self.b_models.setToolTip("View the formulas, write your own models or import ExPlot models.")
        self.b_models.clicked.connect(self.edit_models_requested)
        row = QHBoxLayout()
        row.addWidget(self.model, 1)
        row.addWidget(self.b_models)
        self.formula = muted()
        self.formula.setTextInteractionFlags(Qt.TextSelectableByMouse)
        form.addRow(row)
        form.addRow(self.formula)
        lay.addWidget(box)

        box, form = form_box("Parameters")
        self.table = QTableWidget(0, len(self.COLS))
        self.table.setHorizontalHeaderLabels(self.COLS)
        self.table.verticalHeader().hide()
        h = self.table.horizontalHeader()
        h.setSectionResizeMode(0, QHeaderView.Stretch)
        h.setSectionResizeMode(1, QHeaderView.Stretch)
        for c in (2, 3):
            h.setSectionResizeMode(c, QHeaderView.ResizeToContents)
        for c in (4, 5):
            h.setSectionResizeMode(c, QHeaderView.Stretch)
        self.table.setMinimumHeight(150)
        self.table.itemChanged.connect(self._item_changed)
        self.table.setToolTip("Start: initial value (also the value of a fixed parameter).\n"
                              "Fixed: keep the parameter constant (e.g. bottom = 0 or Hill slope = 1).\n"
                              "Shared: one value for all groups (global fit) – the results then test "
                              "whether the groups differ in it.\n"
                              "Min / Max: limits the value must stay within (e.g. Bottom ≥ 0); blank = none.")
        b_est = QPushButton("Estimate from data")
        b_est.clicked.connect(self.estimate_requested)
        b_reset = QPushButton("Reset")
        b_reset.clicked.connect(self.reset_params)
        row = QHBoxLayout()
        row.addWidget(b_est)
        row.addWidget(b_reset)
        row.addStretch(1)
        form.addRow(self.table)
        form.addRow(row)
        form.addRow(muted("Tick Shared to fit all groups together with one common value and to test "
                          "whether the groups differ (extra sum-of-squares F test, as in Prism)."))
        lay.addWidget(box)

        box, form = form_box("Curve")
        self.band = combo(fitting.BAND_OPTIONS, fitting.BAND_CONFIDENCE)
        self.level = combo(fitting.LEVEL_OPTIONS, fitting.DEFAULT_LEVEL)
        self.colour = combo(curvefit.CURVE_COLOURS)
        self.range = combo(curvefit.CURVE_RANGES)
        self.width = QDoubleSpinBox(minimum=0.5, maximum=5, singleStep=0.25, value=1.6, suffix=" pt")
        form.addRow("Band", self.band)
        form.addRow("Level", self.level)
        form.addRow("Colour", self.colour)
        self.band_colour = combo(curvefit.BAND_COLOURS)
        form.addRow("Band colour", self.band_colour)
        form.addRow("Extend", self.range)
        form.addRow("Line width", self.width)
        lay.addWidget(box)

        box, form = form_box("Method and model comparison", collapsed=True)
        self.weighting = combo(curvefit.WEIGHTINGS)
        self.weighting.setToolTip("1/Y²: when the scatter grows with Y (constant CV), e.g. many assays over a wide "
                                  "range. The weights come from the curve, as in Prism.")
        self.compare = combo([curvefit.NO_COMPARE] + sorted(self.models, key=str.lower))
        self.compare.setToolTip("Fit a second model to the same data and say which fits better (AICc; F test "
                                "when one model is a simpler case of the other). Results › Curve fit.")
        form.addRow("Weighting", self.weighting)
        form.addRow("Compare with", self.compare)
        lay.addWidget(box)

        box, form = form_box("Interpolate unknowns", collapsed=True)
        self.interp = QLineEdit(placeholderText="Y values, e.g. 0.25, 0.5, 1.2")
        self.interp.setToolTip("Read X from the fitted curve for each Y value (standard curves, e.g. ELISA or "
                               "Bradford). Results appear under Results › Curve fit.")
        form.addRow("Y", self.interp)
        lay.addWidget(box)
        lay.addStretch(1)

        self.model.currentTextChanged.connect(self._model_changed)
        for w in (self.band, self.level, self.colour, self.range, self.band_colour, self.weighting, self.compare):
            w.currentTextChanged.connect(self.changed)
        self.enabled.toggled.connect(self.changed)
        self.width.valueChanged.connect(self.changed)
        self.interp.editingFinished.connect(self.changed)
        self._model_changed()

    # ------------------------------------------------------------- models
    def set_models(self, models):
        cur = self.model.currentText()
        self.models = models
        self.model.blockSignals(True)
        self.model.clear()
        self.model.addItems(sorted(models, key=str.lower))
        self.model.setCurrentText(cur if cur in models else "Four-Parameter Logistic")
        self.model.blockSignals(False)
        other = self.compare.currentText()
        self.compare.blockSignals(True)
        self.compare.clear()
        self.compare.addItems([curvefit.NO_COMPARE] + sorted(models, key=str.lower))
        self.compare.setCurrentText(other if other in models else curvefit.NO_COMPARE)
        self.compare.blockSignals(False)
        self._model_changed()

    def _model_changed(self, *_):
        info = self.models.get(self.model.currentText(), {})
        rhs = fitting.formula_rhs(info.get("formula", ""))
        self.formula.setText(f"y = {rhs}" if rhs else "")
        self.formula.setToolTip(info.get("description", ""))
        self.reset_params(emit=False)
        self.changed.emit()

    def reset_params(self, *_, emit=True):
        info = self.models.get(self.model.currentText(), {})
        self._loading = True
        self.table.setRowCount(0)
        for name, default in info.get("parameters", []):
            r = self.table.rowCount()
            self.table.insertRow(r)
            it = QTableWidgetItem(str(name))
            it.setFlags(Qt.ItemIsEnabled)
            self.table.setItem(r, 0, it)
            self.table.setItem(r, 1, QTableWidgetItem(f"{float(default):g}"))
            for c in (2, 3):
                chk = QTableWidgetItem()
                chk.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
                chk.setCheckState(Qt.Unchecked)
                self.table.setItem(r, c, chk)
            for c in (4, 5):
                self.table.setItem(r, c, QTableWidgetItem(""))
        self._loading = False
        if emit:
            self.changed.emit()

    def _item_changed(self, item):
        if self._loading:
            return
        if item.column() in (1, 4, 5):
            try:
                if item.column() == 1 or item.text().strip():
                    float(item.text().replace(",", "."))
                item.setForeground(self.palette().text())
            except ValueError:
                item.setForeground(Qt.red)
        self.changed.emit()

    def set_starts(self, values):
        self._loading = True
        for r, v in enumerate(values):
            if self.table.item(r, 2).checkState() != Qt.Checked:   # fixed values stay as entered
                self.table.item(r, 1).setText(f"{v:.4g}")
        self._loading = False
        self.changed.emit()

    def param_state(self):
        out = {}
        for r in range(self.table.rowCount()):
            try:
                start = float(self.table.item(r, 1).text())
            except ValueError:
                start = None
            limits = []
            for c in (4, 5):
                it = self.table.item(r, c)
                try:
                    limits.append(float(it.text().replace(",", ".")) if it and it.text().strip() else None)
                except ValueError:
                    limits.append(None)
            out[self.table.item(r, 0).text()] = {
                "start": start, "fixed": self.table.item(r, 2).checkState() == Qt.Checked,
                "shared": self.table.item(r, 3).checkState() == Qt.Checked, "min": limits[0], "max": limits[1]}
        return out

    def options(self):
        if not self.enabled.isChecked():
            return None
        return curvefit.FitOptions(model=self.model.currentText(), params=self.param_state(),
                                   band=self.band.currentText(), level=self.level.currentText(),
                                   curve_colour=self.colour.currentText(), curve_range=self.range.currentText(),
                                   band_colour=self.band_colour.currentText(),
                                   line_width=self.width.value(), interpolate=self.interp.text(),
                                   weighting=self.weighting.currentText(), compare=self.compare.currentText())

    # project files
    def state(self):
        return {"enabled": self.enabled.isChecked(), "model": self.model.currentText(),
                "params": self.param_state(), "band": self.band.currentText(), "level": self.level.currentText(),
                "colour": self.colour.currentText(), "range": self.range.currentText(),
                "band_colour": self.band_colour.currentText(),
                "width": self.width.value(), "interpolate": self.interp.text(),
                "weighting": self.weighting.currentText(), "compare": self.compare.currentText()}

    def set_state(self, s):
        if s.get("model") in self.models:
            self.model.setCurrentText(s["model"])
        params = s.get("params", {})
        self._loading = True
        for r in range(self.table.rowCount()):
            p = params.get(self.table.item(r, 0).text())
            if p:
                self.table.item(r, 1).setText("" if p.get("start") is None else f"{p['start']:g}")
                self.table.item(r, 2).setCheckState(Qt.Checked if p.get("fixed") else Qt.Unchecked)
                self.table.item(r, 3).setCheckState(Qt.Checked if p.get("shared") else Qt.Unchecked)
                for c, key in ((4, "min"), (5, "max")):
                    v = p.get(key)
                    self.table.item(r, c).setText("" if v is None else f"{float(v):g}")
        self._loading = False
        self.weighting.setCurrentText(s.get("weighting", curvefit.WEIGHTINGS[0]))
        self.compare.setCurrentText(s.get("compare", curvefit.NO_COMPARE) or curvefit.NO_COMPARE)
        for key, w in (("band", self.band), ("level", self.level), ("colour", self.colour), ("range", self.range),
                       ("band_colour", self.band_colour)):
            if key in s:
                w.setCurrentText(s[key])
        self.width.setValue(float(s.get("width", 1.6)))
        self.interp.setText(s.get("interpolate", ""))
        self.enabled.setChecked(bool(s.get("enabled", False)))


# ----------------------------------------------------------------------------
# Graph (type, labels, axes, appearance)
# ----------------------------------------------------------------------------

class ColorSwatches(QWidget):
    """One colour button per group; a click picks a custom colour, right-click resets it."""
    changed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.lay = QVBoxLayout(self)
        self.lay.setContentsMargins(0, 0, 0, 0)
        self.lay.setSpacing(3)
        self.names, self.colors, self.overrides, self.grouped = [], [], {}, True

    def set_groups(self, names, colors):
        names = [str(n) for n in names]
        if names == self.names and colors == self.colors:
            return
        self.names, self.colors = names, colors
        while self.lay.count():
            w = self.lay.takeAt(0).widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        for name, col in zip(names[:12], colors):
            b = QPushButton(f"  {name}")
            b.setStyleSheet(f"QPushButton {{ text-align: left; padding: 3px 8px; border-left: 14px solid {col}; }}")
            b.setToolTip(f"{name}: click to choose a colour, right-click to reset")
            b.setMinimumHeight(24)
            b.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)    # long names must not widen the panel
            b.setMinimumWidth(80)
            b.clicked.connect(lambda _=False, n=name, c=col: self._pick(n, c))
            b.setContextMenuPolicy(Qt.CustomContextMenu)
            b.customContextMenuRequested.connect(lambda _p, n=name: self._reset(n))
            self.lay.addWidget(b)
        if len(names) > 12:
            self.lay.addWidget(muted(f"… and {len(names) - 12} more (palette colours)"))
        self.setMinimumHeight(len(names[:12]) * 27 + (20 if len(names) > 12 else 0))
        self.updateGeometry()

    def _pick(self, name, current):
        from PySide6.QtGui import QColor
        from PySide6.QtWidgets import QColorDialog
        c = QColorDialog.getColor(QColor(current), self, f"Colour for {name}")
        if c.isValid():
            self.overrides[name] = c.name()
            self.changed.emit()

    def pick(self, name):
        """Open the colour dialog of one group (a click on its bars or points in the graph)."""
        if name in self.names:
            self._pick(name, self.colors[self.names.index(name)])

    def _reset(self, name):
        if self.overrides.pop(name, None):
            self.changed.emit()

    def reset_all(self):
        if self.overrides:
            self.overrides = {}
            self.changed.emit()


def _optional_float(text):
    try:
        return float(str(text).replace(",", ".")) if str(text).strip() else None
    except ValueError:
        return None


class GraphPanel(QWidget):
    changed = Signal()

    def __init__(self, plotting, parent=None):
        super().__init__(parent)
        P = plotting
        # three pages (Format tabs Graph / Axes / Style); the window puts each in a scroll area
        self.pages, lays = {}, {}
        for name in ("Graph", "Axes", "Style"):
            page = QWidget()
            pl = QVBoxLayout(page)
            pl.setContentsMargins(10, 4, 10, 10)
            pl.setSpacing(4)
            self.pages[name], lays[name] = page, pl
        lay = lays["Graph"]

        box, form = form_box("Graph")
        self.kind = combo(P.PLOT_KINDS, "Bar")
        self.xy_display = combo(P.XY_DISPLAY)
        self.center = combo(P.CENTERS)
        self.error = combo(P.ERROR_KINDS, "SD")
        self.error.setToolTip("SD: spread of the data. SEM: precision of the mean. 95% CI: confidence interval "
                              "of the mean. Range / IQR: min–max / 25th–75th percentile (with the median).")
        self.show_points = QCheckBox("Show individual values", checked=True)
        self.connect = QCheckBox("Connect means")
        self.horizontal = QCheckBox("Horizontal")
        self.horizontal.setToolTip("Bars, boxes, violins or dots lying on their side (categories on the Y axis).")
        form.addRow("Type", self.kind)
        form.addRow("Display", self.xy_display)
        form.addRow("Centre", self.center)
        form.addRow("Error bars", self.error)
        self.xy_error_style = combo(P.XY_ERROR_STYLES)
        self.xy_error_style.setToolTip("Error bars at each point, a shaded band between the error limits, or both.")
        form.addRow("Show error as", self.xy_error_style)
        self.xy_error_style.currentTextChanged.connect(self._changed)
        form.addRow(self.show_points)
        form.addRow(self.horizontal)
        form.addRow(self.connect)
        self.graph_form = form
        lay.addWidget(box)

        self.hist_box, form = form_box("Histogram")
        self.bins = QDoubleSpinBox(minimum=0, maximum=200, decimals=0, value=0, specialValueText="auto")
        self.bins.setToolTip("Number of bins (auto: Freedman-Diaconis rule)")
        self.hist_norm = combo(P.HIST_NORMS)
        self.hist_style = combo(P.HIST_STYLES)
        self.cumulative = QCheckBox("Cumulative")
        form.addRow("Bins", self.bins)
        form.addRow("Y axis", self.hist_norm)
        form.addRow("Draw as", self.hist_style)
        form.addRow(self.cumulative)
        self.hist_stacked = QCheckBox("Stack the groups")
        self.hist_alpha = QSpinBox(minimum=0, maximum=100, singleStep=5, value=0, suffix=" %",
                                   specialValueText="auto")
        self.hist_alpha.setToolTip("Opacity of the bars (overlapping groups show through).")
        form.addRow(self.hist_stacked)
        form.addRow("Opacity", self.hist_alpha)
        self.hist_stacked.toggled.connect(self._changed)
        self.hist_alpha.valueChanged.connect(self._changed)
        lay.addWidget(self.hist_box)

        self.heat_box, form = form_box("Heatmap")
        self.heat_mode = combo(P.HEAT_MODES, wide=True)
        self.heat_cmap = combo(P.HEAT_CMAPS)
        self.heat_scale = combo(P.HEAT_SCALES)
        self.heat_annotate = QCheckBox("Show values in cells", checked=True)
        self.heat_cluster = QCheckBox("Cluster rows and columns")
        form.addRow("Show", self.heat_mode)
        self.heat_agg = combo(P.HEAT_AGGS)
        self.heat_agg.setToolTip("How the values of each cell are summarised.")
        form.addRow("Cell value", self.heat_agg)
        self.heat_agg.currentTextChanged.connect(self._changed)
        form.addRow("Colours", self.heat_cmap)
        form.addRow("Scale", self.heat_scale)
        form.addRow(self.heat_annotate)
        form.addRow(self.heat_cluster)
        self.heat_min = QLineEdit(placeholderText="auto")
        self.heat_max = QLineEdit(placeholderText="auto")
        hr = QHBoxLayout()
        hr.addWidget(self.heat_min)
        hr.addWidget(QLabel("to"))
        hr.addWidget(self.heat_max)
        form.addRow("Colour range", hr)
        self.heat_fmt = combo(P.HEAT_FORMATS)
        form.addRow("Numbers", self.heat_fmt)
        self.heat_annot_size = QDoubleSpinBox(minimum=0, maximum=24, singleStep=0.5, decimals=1, value=0,
                                              suffix=" pt", specialValueText="auto")
        self.heat_cbar_width = QSpinBox(minimum=1, maximum=30, value=5, suffix=" %")
        self.heat_cbar_width.setToolTip("Width of the colour bar, as a share of the plot width.")
        form.addRow("Number size", self.heat_annot_size)
        form.addRow("Colour bar", self.heat_cbar_width)
        self.heat_annot_size.valueChanged.connect(self._changed)
        self.heat_cbar_width.valueChanged.connect(self._changed)
        self.heat_invert = QCheckBox("Invert colours")
        form.addRow(self.heat_invert)
        form.addRow(muted("Mean: rows = X, columns = group. Correlation: tick two or more value columns."))
        self.heat_form = form
        lay.addWidget(self.heat_box)

        from ..kinds import contingency as K_ct, estimation as K_es, survival as K_sv
        self.cont_box, form = form_box("Contingency table")
        self.cont_display = combo(K_ct.DISPLAYS)
        self.cont_values = QCheckBox("Show values in the bars", checked=True)
        self.cont_compare = combo(K_ct.COMPARE)
        self.cont_expected = QLineEdit(placeholderText="e.g. 3:1 (optional)")
        self.cont_expected.setToolTip("Expected ratio of the outcomes for a goodness-of-fit test, e.g. 3:1 for a "
                                      "Mendelian cross or 1:2:1, one number per outcome in the outcome order.")
        self.cont_show_p = QCheckBox("Show the test on the graph", checked=True)
        form.addRow("Draw as", self.cont_display)
        form.addRow(self.cont_values)
        form.addRow("Compare", self.cont_compare)
        form.addRow("Expected ratio", self.cont_expected)
        form.addRow(self.cont_show_p)
        form.addRow(muted("X = condition, Outcome = the category of each subject (e.g. Normal / Abnormal). One "
                          "row per subject, or tick a count column. Fisher's exact test for 2 × 2, chi-square "
                          "for larger tables."))
        lay.addWidget(self.cont_box)

        self.surv_box, form = form_box("Survival")
        self.surv_test = combo(K_sv.TESTS)
        self.surv_percent = QCheckBox("Y axis in percent", checked=True)
        self.surv_censor = QCheckBox("Mark censored subjects", checked=True)
        self.surv_ci = QCheckBox("95% confidence bands")
        self.surv_median = QCheckBox("Mark median survival")
        self.surv_risk = QCheckBox("Number at risk below the graph", checked=True)
        self.surv_show_p = QCheckBox("Show the test on the graph", checked=True)
        form.addRow("Test", self.surv_test)
        for w in (self.surv_percent, self.surv_censor, self.surv_ci, self.surv_median, self.surv_risk,
                  self.surv_show_p):
            form.addRow(w)
        form.addRow(muted("X = time, value column = event (1 = event, 0 = censored: alive at the end or lost), "
                          "Group by = group. One row per subject."))
        lay.addWidget(self.surv_box)

        self.est_box, form = form_box("Estimation")
        self.est_effect = combo(K_es.EFFECTS)
        self.est_style = combo(K_es.STYLES, wide=True)
        self.est_level = QDoubleSpinBox(minimum=50, maximum=99.9, decimals=1, value=95, suffix=" %")
        self.est_resamples = QSpinBox(minimum=1000, maximum=50000, singleStep=1000, value=5000)
        self.est_paired = QCheckBox("Paired (match by the Replicate column)")
        form.addRow("Effect", self.est_effect)
        form.addRow("Layout", self.est_style)
        form.addRow("Confidence", self.est_level)
        form.addRow("Resamples", self.est_resamples)
        form.addRow(self.est_paired)
        form.addRow(muted("Each category is compared with the first (reorder under Categories). The interval "
                          "shows how large the difference is (bootstrap, BCa)."))
        lay.addWidget(self.est_box)
        for w in (self.cont_display, self.cont_compare, self.surv_test, self.est_effect, self.est_style):
            w.currentTextChanged.connect(self._changed)
        for w in (self.cont_values, self.cont_show_p, self.surv_percent, self.surv_censor, self.surv_ci,
                  self.surv_median, self.surv_risk, self.surv_show_p, self.est_paired):
            w.toggled.connect(self._changed)
        self.cont_expected.editingFinished.connect(self._changed)
        self.est_level.valueChanged.connect(self._changed)
        self.est_resamples.valueChanged.connect(self._changed)

        self.cat_box, form = form_box("Categories")
        self.x_order = OrderList()
        self.group_order = OrderList()
        form.addRow(muted("Drag to reorder, untick to hide. Double-click a name (or Aa) to rename or format it; "
                          "I and B: all italic or bold."))
        def with_sort(lst):
            row = QHBoxLayout()
            row.addWidget(lst, 1)
            tools = QVBoxLayout()
            b = QToolButton(text="Sort")
            b.setToolTip("Sort these categories (names and hidden ones are kept)")
            b.setPopupMode(QToolButton.InstantPopup)
            from PySide6.QtWidgets import QMenu
            m = QMenu(b)
            for mode in OrderList.SORTS:
                a = m.addAction(mode, lambda mode=mode: lst.sort(mode))
                if mode.startswith("Mean"):
                    a.setToolTip("By the mean of the values in each category")
            m.aboutToShow.connect(lambda m=m: [a.setEnabled(bool(getattr(lst, "_values", {})))
                                               for a in m.actions() if a.text().startswith("Mean")])
            b.setMenu(m)
            tools.addWidget(b)
            fonts = QHBoxLayout()
            fonts.addWidget(lst.italic)
            fonts.addWidget(lst.bold)
            fonts.addWidget(lst.fmt)
            tools.addLayout(fonts)
            tools.addStretch(1)
            row.addLayout(tools)
            return row
        self.x_order_row, self.group_order_row = with_sort(self.x_order), with_sort(self.group_order)
        form.addRow("X", self.x_order_row)
        form.addRow("Groups", self.group_order_row)
        self.cat_form = form
        reset = QPushButton("Original order and names")
        reset.clicked.connect(lambda: (self.x_order.restore_original(), self.group_order.restore_original()))
        form.addRow(reset)
        self.x_order.changed.connect(self._changed)
        self.group_order.changed.connect(self._changed)
        lay.addWidget(self.cat_box)

        lay = lays["Axes"]
        box, form = form_box("Labels")
        from .label_editor import LabelField
        look = lambda: (self.font.currentText(), self.font_size.value())   # noqa: E731
        fields = [LabelField("none", "title", False, look), LabelField("column name", "X-axis label", False, look),
                  LabelField("column name", "Y-axis label", True, look)]
        self.title, self.x_label, self.y_label = (f.line for f in fields)
        self.x_label.setToolTip("Aa: superscript, subscript, Greek, units. Or type $...$, e.g. "
                                "Concentration ($\\mu$M), Rate (s$^{-1}$). Long titles wrap at the axis length; \\n starts a new line.")
        self.y_label.setToolTip(self.x_label.toolTip())
        form.addRow("Title", fields[0])
        form.addRow("X axis", fields[1])
        form.addRow("Y axis", fields[2])
        lay.addWidget(box)

        self.log_x = QCheckBox("Logarithmic")
        self.log_y = QCheckBox("Logarithmic")
        self.y_min, self.y_max, self.y_step = (QLineEdit(placeholderText="auto") for _ in range(3))
        self.x_min, self.x_max, self.x_step = (QLineEdit(placeholderText="auto") for _ in range(3))

        def pair(a, b, tips):
            row = QHBoxLayout()
            for w, tip in zip((a, b), tips):
                w.setToolTip(tip)
                w.setMaximumWidth(90)
                row.addWidget(w)
            row.addStretch(1)
            return row

        def minor_spin():
            w = QSpinBox(minimum=-1, maximum=9, value=-1, specialValueText="style")
            w.setToolTip("Minor ticks between two major ticks (0: none; 'style': as the graph style).")
            return w
        self.y_minor, self.x_minor = minor_spin(), minor_spin()
        self.y_marks, self.x_marks = MarksButton("Y"), MarksButton("X")

        def log_row(chk, base):
            row = QHBoxLayout()
            row.addWidget(chk)
            row.addSpacing(10)
            row.addWidget(QLabel("base"))
            base.setMaximumWidth(70)
            row.addWidget(base)
            row.addStretch(1)
            chk.toggled.connect(base.setEnabled)
            base.setEnabled(False)
            base.currentTextChanged.connect(self._changed)
            return row
        self.y_log_base, self.x_log_base = combo(P.LOG_BASES), combo(P.LOG_BASES)

        def numbers_row(fmt, dec):
            fmt.setToolTip("How the numbers at the ticks are written: Plain 100000, Thousands separator "
                           "100,000, Scientific 1×10⁵, Power of 10 10⁵, Common factor: 1, 2, 3 at the ticks "
                           "and ×10⁵ once at the end of the axis.")
            dec.setToolTip("Decimals of the tick numbers ('auto': as many as the ticks need).")
            dec.setMaximumWidth(80)
            row = QHBoxLayout()
            row.addWidget(fmt, 1)
            row.addWidget(QLabel("decimals"))
            row.addWidget(dec)
            fmt.currentTextChanged.connect(self._changed)
            dec.valueChanged.connect(self._changed)
            return row
        self.y_numbers, self.x_numbers = combo(P.NUMBER_FORMATS), combo(P.NUMBER_FORMATS)
        self.y_decimals, self.x_decimals = (QSpinBox(minimum=-1, maximum=6, value=-1, specialValueText="auto")
                                            for _ in range(2))

        self.y_axis_box, form = form_box("Y axis")
        self.log_y_row = log_row(self.log_y, self.y_log_base)
        form.addRow(self.log_y_row)
        form.addRow("Range", pair(self.y_min, self.y_max, ("minimum", "maximum")))
        form.addRow("Step / minor", pair(self.y_step, self.y_minor, ("major tick interval", self.y_minor.toolTip())))
        form.addRow("Numbers", numbers_row(self.y_numbers, self.y_decimals))
        form.addRow("Marks", self.y_marks)
        self.y_form = form
        lay.addWidget(self.y_axis_box)

        self.x_axis_box, form = form_box("X axis")
        self.log_x_row = log_row(self.log_x, self.x_log_base)
        form.addRow(self.log_x_row)
        self.x_range_row = pair(self.x_min, self.x_max, ("minimum", "maximum"))
        form.addRow("Range", self.x_range_row)
        self.x_ticks_row = pair(self.x_step, self.x_minor, ("major tick interval", self.x_minor.toolTip()))
        form.addRow("Step / minor", self.x_ticks_row)
        self.x_numbers_row = numbers_row(self.x_numbers, self.x_decimals)
        form.addRow("Numbers", self.x_numbers_row)
        form.addRow("Marks", self.x_marks)
        self.x_form = form
        lay.addWidget(self.x_axis_box)

        self.ticks_box, form = form_box("Ticks")
        self.tick_dir = combo(P.TICK_DIRS)
        self.tick_dir.setToolTip("Ticks pointing out of the plot, into it, or across the axis "
                                 "('As style': as the graph style; ExPlot: in).")
        self.tick_len = QDoubleSpinBox(minimum=0, maximum=12, singleStep=0.5, decimals=1, value=4.0, suffix=" pt")
        self.minor_len = QDoubleSpinBox(minimum=0, maximum=12, singleStep=0.5, decimals=1, value=2.0, suffix=" pt")
        self.cat_ticks = combo(P.CAT_TICKS)
        self.cat_ticks.setToolTip("Ticks at the categories. 'As graph type': none under bars, shown for "
                                  "box, violin and scatter dot graphs.")
        form.addRow("Direction", self.tick_dir)
        tl = QHBoxLayout()
        for text, w, tip in (("major", self.tick_len, "Length of the major ticks (the ones with numbers)."),
                             ("minor", self.minor_len, "Length of the minor ticks. Minor ticks are off in the "
                                                       "ExPlot and Grid styles; turn them on with 'Step / minor' "
                                                       "in the axis boxes above (log axes always have them).")):
            lab = QLabel(text)
            lab.setObjectName("muted")
            w.setToolTip(tip)
            w.setMaximumWidth(80)
            tl.addWidget(lab)
            tl.addWidget(w)
        tl.addStretch(1)
        self.minor_label = tl.itemAt(2).widget()
        form.addRow("Length", tl)
        form.addRow(muted("Ticks are as thick as the axis lines: Style › Line width."))
        form.addRow("At categories", self.cat_ticks)
        self.ticks_form = form
        for w in (self.tick_dir, self.cat_ticks):
            w.currentTextChanged.connect(self._changed)
        for w in (self.tick_len, self.minor_len):
            w.valueChanged.connect(self._changed)
        lay.addWidget(self.ticks_box)

        self.break_box, form = form_box("Y-axis break", collapsed=True)
        self.y_break = QCheckBox("Leave out")
        self.y_break.setToolTip("Leave out a range of the Y axis, e.g. between low and very high values.")
        self.break_from = QLineEdit(placeholderText="from")
        self.break_to = QLineEdit(placeholderText="to")
        brk = QHBoxLayout()
        brk.addWidget(self.y_break)
        for w in (self.break_from, self.break_to):
            w.setMaximumWidth(80)
            brk.addWidget(w)
        form.addRow(brk)
        self.break_gap = QDoubleSpinBox(minimum=1, maximum=30, singleStep=1, decimals=0, value=5, suffix=" %")
        self.break_gap.setToolTip("Height of the gap, as a share of the axis.")
        self.break_upper = QSpinBox(minimum=0, maximum=90, singleStep=5, value=0, suffix=" %",
                                    specialValueText="in proportion")
        self.break_upper.setToolTip("Share of the axis above the break. 'In proportion': as the values need.")
        self.break_marks = combo(P.BREAK_MARKS)
        self.break_marks.setToolTip("Connected: the axis ends joined by a '>'. Diagonal: two slashes.")
        form.addRow("Gap", self.break_gap)
        form.addRow("Upper part", self.break_upper)
        form.addRow("Marks", self.break_marks)
        self.break_form = form
        lay.addWidget(self.break_box)

        self.y2_box, form = form_box("Second Y axis (right)", collapsed=True)
        self.y2_list = QListWidget()
        self.y2_list.setMaximumHeight(96)
        self.y2_list.setToolTip("Tick the series drawn on the right axis. Untick them all for one Y axis (the "
                                "graph type becomes XY).")
        self._y2_wanted = []
        self.legend_pos = []          # set by dragging the legend on the graph
        y2_field = LabelField("series name", "Right Y-axis label", True, look)
        self.y2_label = y2_field.line
        self.y2_log = QCheckBox("Logarithmic")
        self.y2_min, self.y2_max, self.y2_step = (QLineEdit(placeholderText="auto") for _ in range(3))
        self.y2_minor = minor_spin()
        self.y2_marker = combo(P.Y2_MARKERS, "Squares")
        self.y2_color = combo(P.Y2_COLORS)
        self.y2_color.setToolTip("An axis with one series takes its colour, so the reader knows which scale to use.")
        form.addRow("Series", self.y2_list)
        form.addRow("Label", y2_field)
        form.addRow(self.y2_log)
        form.addRow("Range", pair(self.y2_min, self.y2_max, ("minimum", "maximum")))
        form.addRow("Step / minor", pair(self.y2_step, self.y2_minor, ("major tick interval",
                                                                       self.y2_minor.toolTip())))
        form.addRow("Symbols", self.y2_marker)
        form.addRow("Axis colour", self.y2_color)
        lay.addWidget(self.y2_box)
        self.y2_list.itemChanged.connect(self._y2_changed)
        self.y2_log.toggled.connect(self._changed)
        self.y2_label.editingFinished.connect(self._changed)
        for w in (self.y2_min, self.y2_max, self.y2_step):
            w.editingFinished.connect(self._changed)
        self.y2_minor.valueChanged.connect(self._changed)
        self.y2_marker.currentTextChanged.connect(self._changed)
        self.y2_color.currentTextChanged.connect(self._changed)
        self.y_marks.changed.connect(self._changed)
        self.x_marks.changed.connect(self._changed)
        for w in (self.y_minor, self.x_minor, self.break_upper):
            w.valueChanged.connect(self._changed)
        self.break_gap.valueChanged.connect(self._changed)
        self.break_marks.currentTextChanged.connect(self._changed)

        self.band_box, form = form_box("Shaded ranges", collapsed=True)
        self.y_band = QCheckBox("Y range")
        self.y_band_min, self.y_band_max = QLineEdit(placeholderText="from"), QLineEdit(placeholderText="to")
        self.x_band = QCheckBox("X range")
        self.x_band_min, self.x_band_max = QLineEdit(placeholderText="from"), QLineEdit(placeholderText="to")
        self.band_rows = {}
        self.y_band_colour, self.x_band_colour = ColourButton("#808080"), ColourButton("#808080")
        self.x_band_min.setToolTip("On a category axis: a category name, or its number (1 = first).")
        self.x_band_max.setToolTip(self.x_band_min.toolTip())
        for chk, a, b, col in ((self.y_band, self.y_band_min, self.y_band_max, self.y_band_colour),
                               (self.x_band, self.x_band_min, self.x_band_max, self.x_band_colour)):
            row = QHBoxLayout()
            row.addWidget(chk)
            for w in (a, b):
                w.setMaximumWidth(80)
                row.addWidget(w)
            row.addWidget(col)
            col.changed.connect(self._changed)
            form.addRow(row)
            self.band_rows[chk] = row
        self.band_alpha = QSpinBox(minimum=3, maximum=100, singleStep=5, value=15, suffix=" %")
        self.band_alpha.setToolTip("Opacity of the shaded ranges")
        self.band_alpha.valueChanged.connect(self._changed)
        form.addRow("Opacity", self.band_alpha)
        self.tol_band = QCheckBox("Tolerance band around the mean")
        self.tol_mode = combo(P.TOL_MODES)
        self.tol_value = QDoubleSpinBox(minimum=0, maximum=1e6, decimals=2, value=10)
        self.tol_mean_line = QCheckBox("Mean line", checked=True)
        self.tol_mean_text = QCheckBox("Mean value as text")
        self.tol_x_min, self.tol_x_max = QLineEdit(placeholderText="start"), QLineEdit(placeholderText="end")
        tx = QHBoxLayout()
        for w in (self.tol_x_min, self.tol_x_max):
            w.setMaximumWidth(80)
            w.setToolTip("Draw the band, and take its mean, only over this X range (blank: all).")
            tx.addWidget(w)
            w.editingFinished.connect(self._changed)
        tx.addStretch(1)
        form.addRow(self.tol_band)
        form.addRow("Width", self.tol_mode)
        form.addRow("", self.tol_value)
        form.addRow("X range", tx)
        self.tol_x_row = tx
        form.addRow(self.tol_mean_line)
        form.addRow(self.tol_mean_text)
        self.tol_mean_text.toggled.connect(self._changed)
        self.band_form = form
        lay.addWidget(self.band_box)

        lay = lays["Style"]
        box, form = form_box("Style")
        self.style = combo(list(P.STYLES), "ExPlot")
        self.style.setToolTip("ExPlot: the look of ExPlot 0.8 (inward ticks, text at full size).")
        from .palette_dialog import fill_color_combo, fill_palette_combo
        self.palette = QComboBox()
        self.palette.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        fill_palette_combo(self.palette, "Viridis")
        self.palette.setToolTip("Colours of the groups, in order. Okabe-Ito and Tol are distinguishable with "
                                "colour-vision deficiencies.")
        self.single_color = QComboBox()
        self.single_color.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        fill_color_combo(self.single_color, "Black")
        self.single_color.setToolTip("Graphs without groups: one colour for everything, or one palette colour "
                                     "per category.")
        manage = QToolButton(text="Manage…", toolTip="Make your own palettes and colours, kept for all graphs")
        manage.clicked.connect(self._manage_colours)
        pal_row = QHBoxLayout()
        pal_row.addWidget(self.palette, 1)
        pal_row.addWidget(manage)
        # ◀ ▶: the first group starts at an earlier or later palette colour (lighter or darker with
        # palettes such as Viridis, Blues or Grayscale)
        self.palette_start = QSpinBox(minimum=1, maximum=len(P.palettes_lib.palette("Viridis")), value=1)
        self.palette_start.setWrapping(True)
        self.palette_start.setButtonSymbols(QSpinBox.NoButtons)
        self.palette_start.setAlignment(Qt.AlignCenter)
        self.palette_start.setPrefix("from colour ")
        self.palette_start.setToolTip("The palette colour the first group gets; the others follow it.")
        shift_row = QHBoxLayout()
        for text, tip, step in (("◀", "Start one colour earlier in the palette (with Viridis, Blues, Grayscale "
                                      "and similar: darker)", -1),
                                ("▶", "Start one colour later in the palette (with Viridis, Blues, Grayscale "
                                      "and similar: lighter)", 1)):
            b = QToolButton(text=text, toolTip=tip)
            b.setAutoRepeat(True)
            b.clicked.connect(lambda _=False, st=step: self.palette_start.stepBy(st))
            shift_row.addWidget(b)
            if step < 0:
                shift_row.addWidget(self.palette_start, 1)
        self.palette_start.valueChanged.connect(self._changed)
        self.palette.currentTextChanged.connect(self._palette_length)
        self.save_palette = QPushButton("Save these colours as a palette…")
        self.save_palette.setToolTip("Keep the colours of this graph (including your own picks) as a palette "
                                     "for other graphs.")
        self.save_palette.clicked.connect(self._save_palette)
        self.swatches = ColorSwatches()
        self.bar_style = combo(P.BAR_STYLES)
        self.point_size = QDoubleSpinBox(minimum=1, maximum=15, singleStep=0.5, value=5, suffix=" pt")
        self.line_width = QDoubleSpinBox(minimum=0.25, maximum=4, singleStep=0.25, value=1.0, suffix=" pt")
        self.legend = combo(P.LEGEND_POSITIONS)
        self.legend.setToolTip("The legend is placed outside the plot area: it adds space, the plot keeps its size.")
        self.label_angle = combo(P.LABEL_ANGLES)
        self.error_up = QCheckBox("Error bars upward only", checked=True)
        form.addRow("Style", self.style)
        self.frame = combo(P.FRAMES)
        self.grid = combo(P.GRIDS)
        self.grid.setToolTip("Light grey lines at the major ticks.")
        form.addRow("Frame", self.frame)
        form.addRow("Grid", self.grid)
        self.frame.currentTextChanged.connect(self._changed)
        self.grid.currentTextChanged.connect(self._changed)
        self.style_form = form
        lay.addWidget(box)
        box, form = form_box("Colours")
        self.colours_box = box
        form.addRow("Groups", pal_row)
        form.addRow("", shift_row)
        form.addRow("No groups", self.single_color)
        form.addRow("", self.swatches)
        form.addRow("", self.save_palette)
        form.addRow("Fill", self.bar_style)
        lay.addWidget(box)
        self.x_form.addRow("Labels", self.label_angle)
        self.legend_box, form = form_box("Legend")
        form.addRow("Position", self.legend)
        self.legend_cols = QSpinBox(minimum=0, maximum=8, value=0, specialValueText="auto")
        form.addRow("Columns", self.legend_cols)

        self.detail_box, form = form_box("Bars, points and lines")
        self.bar_width = QSpinBox(minimum=30, maximum=130, singleStep=5, value=100, suffix=" %")
        self.bar_width.setToolTip("Width of the bars, relative to ExPlot's spacing (100 %). Narrower bars leave "
                                  "wider gaps (ExPlot 0.8: 'bar gap multiplier').")
        self.outline = combo(P.OUTLINES)
        self.cap_size = combo(list(P.CAP_SIZES))
        self.error_colour = combo(P.ERROR_COLOURS)
        self.point_colour = combo(P.POINT_COLOURS)
        self.point_alpha = QSpinBox(minimum=10, maximum=100, singleStep=5, value=55, suffix=" %")
        self.jitter = QSpinBox(minimum=0, maximum=300, singleStep=10, value=100, suffix=" %")
        self.jitter.setToolTip("Horizontal spread of the points, relative to the default (0 %: in a line).")
        self.xy_markers = combo(P.XY_MARKERS)
        form.addRow("Point size", self.point_size)
        form.addRow("Line width", self.line_width)
        form.addRow("Bar width", self.bar_width)
        form.addRow("Bar outline", self.outline)
        form.addRow(self.error_up)
        form.addRow("Error bar caps", self.cap_size)
        form.addRow("Error bar colour", self.error_colour)
        self.point_custom = ColourButton("#000000")
        self.point_custom.changed.connect(self._changed)
        pc_row = QHBoxLayout()
        pc_row.addWidget(self.point_colour, 1)
        pc_row.addWidget(self.point_custom)
        self.point_colour.currentTextChanged.connect(
            lambda t: self.point_custom.setVisible(t == "Custom"))
        self.point_custom.setVisible(False)
        form.addRow("Point colour", pc_row)
        self.pc_row = pc_row
        self.point_marker = combo(list(P.POINT_MARKERS))
        form.addRow("Point symbol", self.point_marker)
        self.violin_inner = combo(P.VIOLIN_INNER)
        form.addRow("Inside violins", self.violin_inner)
        for w in (self.point_marker, self.violin_inner):
            w.currentTextChanged.connect(self._changed)
        form.addRow("Point opacity", self.point_alpha)
        form.addRow("Point spread", self.jitter)
        self.xy_alpha = QSpinBox(minimum=10, maximum=100, singleStep=5, value=90, suffix=" %")
        self.xy_alpha.setToolTip("Opacity of the points: overlapping points show darker.")
        self.xy_jitter = QSpinBox(minimum=0, maximum=50, singleStep=5, value=0, suffix=" %")
        self.xy_jitter.setToolTip("Sideways spread of the points at one X value, as a share of the gap to the next "
                                  "X value (0 %: none). Only the drawing moves: fits and statistics use the true X. "
                                  "Use it only when X has a few fixed levels (doses, time points).")
        form.addRow("Point opacity", self.xy_alpha)
        form.addRow("Point spread", self.xy_jitter)
        form.addRow("XY symbols", self.xy_markers)
        self.xy_hollow = QCheckBox("Open symbols")
        self.xy_line = combo(P.XY_LINES)
        self.xy_line_black = QCheckBox("Lines in black")
        form.addRow("", self.xy_hollow)
        form.addRow("XY lines", self.xy_line)
        form.addRow("", self.xy_line_black)
        self.xy_hollow.toggled.connect(self._changed)
        self.xy_line_black.toggled.connect(self._changed)
        self.xy_line.currentTextChanged.connect(self._changed)
        self.detail_form = form
        lay.addWidget(self.detail_box)
        lay.addWidget(self.legend_box)          # after the bars and points, which change more often

        from . import previews as pv
        pv.decorate(self.point_marker, pv.marker)
        pv.decorate(self.y2_marker, pv.marker)
        pv.decorate(self.xy_markers, lambda n: pv.marker(n, self.xy_hollow.isChecked()))
        self.xy_hollow.toggled.connect(
            lambda on: pv.decorate(self.xy_markers, lambda n: pv.marker(n, on)))
        pv.decorate(self.xy_line, pv.line)
        pv.decorate(self.cap_size, lambda n: pv.cap(n, P.CAP_SIZES[n]))
        pv.decorate(self.outline, pv.outline)
        pv.decorate(self.bar_style, pv.bar_style)
        pv.decorate(self.point_colour, pv.dots)
        pv.decorate(self.error_colour, pv.error_colour)
        pv.decorate(self.violin_inner, pv.violin)
        pv.decorate(self.tick_dir, pv.ticks)

        box, form = form_box("Text")
        self.font = font_combo()
        self.font_size = QDoubleSpinBox(minimum=5, maximum=24, singleStep=0.5, value=10, suffix=" pt")
        self.size_preset = combo(["Custom"] + list(P.SIZE_PRESETS))
        from . import lengths
        self.width = lengths.LengthBox(1, 30, P.DEFAULT_SIZE_CM, unit_shown=False)    # the unit: beside them
        self.height = lengths.LengthBox(1, 30, P.DEFAULT_SIZE_CM, unit_shown=False)
        self.size_preset.setCurrentIndex(1)
        size = QHBoxLayout()
        size.addWidget(self.width)
        size.addWidget(QLabel("×"))
        size.addWidget(self.height)
        self.size_unit = lengths.unit_combo()
        size.addWidget(self.size_unit)
        self.size_inch = QLabel()
        self.size_inch.setToolTip("The same size in the other unit (ExPlot 0.8 used 1.5 × 1.5 in).")
        size.addWidget(self.size_inch)
        size.addStretch(1)

        def show_other(*_):
            w, h = self.width.value(), self.height.value()
            self.size_inch.setText(f"= {w:.2f} × {h:.2f} cm" if lengths.unit() == "in" else
                                   f"= {w / 2.54:.2f} × {h / 2.54:.2f} in")
        for w in (self.width, self.height):
            w.valueChanged.connect(show_other)
        lengths.on_change(self.size_inch, show_other)
        show_other()
        form.addRow("Font", self.font)
        form.addRow("Font size", self.font_size)
        self.star_scale = QSpinBox(minimum=50, maximum=200, singleStep=10, value=120, suffix=" %")
        self.star_scale.setToolTip("Size of the significance stars and ns, relative to the font size "
                                   "(120 %: 12 pt stars with 10 pt text, as in ExPlot 0.8).")
        from ..plotting import BRACKET_SPACING
        self.bracket_spacing = combo(list(BRACKET_SPACING), "Medium")
        self.bracket_spacing.setToolTip(
            "Space around the significance brackets. Compact: close to the bars and to each other, the stars "
            "right on the line, so they take the least height; Relaxed: the most room (ExPlot 0.8). With a Y "
            "maximum set, brackets that do not fit stand above the axis.")
        # star size and bracket spacing: shown on the Statistics tab (the window puts them there)
        lay.addWidget(box)
        size_box, form = form_box("Size")
        self.size_box = size_box
        form.addRow("Plot area", self.size_preset)
        form.addRow("Width × height", size)
        form.addRow(muted("The size of the plot area (the axes). Labels and legend add space around it, so "
                          "3.8 × 3.8 cm (1.5 × 1.5 in, as ExPlot 0.8) gives axes of equal length. Drawn at real print size."))
        lays["Graph"].insertWidget(1, size_box)      # right after Type
        for pl in lays.values():
            pl.addStretch(1)

        self._presets = P.SIZE_PRESETS
        for w in (self.kind, self.xy_display, self.center, self.error, self.style, self.palette, self.bar_style,
                  self.legend, self.font, self.hist_norm, self.hist_style, self.heat_mode, self.heat_cmap,
                  self.heat_scale, self.label_angle, self.outline, self.cap_size, self.error_colour,
                  self.point_colour, self.xy_markers, self.heat_fmt, self.tol_mode, self.bracket_spacing):
            w.currentTextChanged.connect(self._changed)
        for w in (self.y_band_min, self.y_band_max, self.x_band_min, self.x_band_max, self.heat_min, self.heat_max):
            w.editingFinished.connect(self._changed)
        self.tol_value.valueChanged.connect(self._changed)
        for w in (self.legend_cols, self.bar_width, self.point_alpha, self.jitter, self.xy_alpha, self.xy_jitter):
            w.valueChanged.connect(self._changed)
        for w in (self.break_from, self.break_to):
            w.editingFinished.connect(self._changed)
        for w in (self.show_points, self.connect, self.log_x, self.log_y, self.cumulative, self.heat_annotate,
                  self.heat_cluster, self.error_up, self.horizontal, self.y_break, self.y_band, self.x_band,
                  self.tol_band, self.tol_mean_line, self.heat_invert):
            w.toggled.connect(self._changed)
        self.bins.valueChanged.connect(self._changed)
        for w in (self.title, self.x_label, self.y_label):
            w.textChanged.connect(self._changed)
        for w in (self.y_min, self.y_max, self.y_step, self.x_min, self.x_max, self.x_step):
            w.editingFinished.connect(self._changed)
        for w in (self.point_size, self.line_width, self.font_size, self.width, self.height, self.star_scale):
            w.valueChanged.connect(self._changed)
        self.palette.currentTextChanged.connect(lambda *_: self.swatches.reset_all())
        self.single_color.currentTextChanged.connect(lambda *_: self.swatches.reset_all())
        self.single_color.currentTextChanged.connect(self._changed)
        self.swatches.changed.connect(self._changed)
        self.size_preset.currentTextChanged.connect(self._preset)
        self.width.valueChanged.connect(lambda *_: self._mark_custom())
        self.height.valueChanged.connect(lambda *_: self._mark_custom())
        self._update()

    def _preset(self, name):
        if name in self._presets:
            w, h = self._presets[name]
            self._applying = True
            self.width.setValue(w)
            self.height.setValue(h)
            self._applying = False

    def _mark_custom(self):
        name = self.size_preset.currentText()
        if getattr(self, "_applying", False) or name not in self._presets:
            return
        if (self.width.value(), self.height.value()) != self._presets[name]:
            self.size_preset.blockSignals(True)
            self.size_preset.setCurrentText("Custom")
            self.size_preset.blockSignals(False)

    def _changed(self, *_):
        self._update()
        self.changed.emit()

    # ---------------------------------------------------------------- available / not for this graph
    @staticmethod
    def _widgets_of(item):
        """The widgets of a form row field: a widget, or every widget in a (nested) layout."""
        from PySide6.QtWidgets import QLayout
        if isinstance(item, QWidget):
            return [item]
        out = []
        if isinstance(item, QLayout):
            for i in range(item.count()):
                it = item.itemAt(i)
                out += GraphPanel._widgets_of(it.widget() or it.layout())
        return out

    @staticmethod
    def _grey(widgets, ok, why):
        """Enable or grey out; a greyed widget's tooltip says why (its own tooltip comes back later)."""
        for w in widgets:
            if w is None:
                continue
            if w.property("ownTip") is None:
                w.setProperty("ownTip", w.toolTip() or "")
            w.setEnabled(ok)
            own = w.property("ownTip")
            w.setToolTip(own if ok else (f"{why}\n\n{own}" if own else why))
            if isinstance(w, Section):           # a greyed section says so in its header
                if w.property("ownTitle") is None:
                    w.setProperty("ownTitle", w.title())
                w.setTitle(w.property("ownTitle") + ("" if ok else "  (not for this graph type)"))
                # a greyed header cannot be clicked: fold the section away, and open it again as the
                # user left it once it applies
                if not ok and w.property("openBefore") is None:
                    w.setProperty("openBefore", w.isChecked())
                    w.setChecked(False)
                elif ok and w.property("openBefore") is not None:
                    w.setChecked(bool(w.property("openBefore")))
                    w.setProperty("openBefore", None)

    def _avail(self, form, row, ok, why):
        """Show a form row, greyed out with the reason when it does not apply to this graph type."""
        form.setRowVisible(row, True)
        label = form.labelForField(row)
        self._grey(self._widgets_of(row) + ([label] if label else []), ok, why)

    def _update(self):
        kind = self.kind.currentText()
        xy = kind in ("XY", "XY two Y axes")
        means = (not xy or self.xy_display.currentText() != "All points") and kind not in ("Histogram", "Heatmap")
        self.graph_form.setRowVisible(self.xy_display, xy)
        categorical = kind in ("Bar", "Box", "Violin", "Scatter dot")
        own = kind in ("Contingency", "Survival", "Estimation")
        CAT = "For bar, box, violin and scatter dot graphs."
        XYONLY = "For XY graphs (Format › Graph › Type)."
        av = self._avail
        # --- Graph tab: type-specific sections stay hidden; options found on most graphs are greyed
        av(self.graph_form, self.horizontal, categorical, CAT)
        av(self.graph_form, self.show_points, kind in ("Bar", "Box", "Violin"),
           "For bar, box and violin graphs (scatter dot graphs always show the values).")
        av(self.graph_form, self.connect, xy, XYONLY)
        av(self.graph_form, self.center, kind in ("Scatter dot", "Bar") or (xy and means),
           "Box and violin graphs show the median and quartiles; histograms, heatmaps, contingency, survival "
           "and estimation graphs have their own summary.")
        av(self.graph_form, self.error, kind not in ("Box", "Violin") and means and not own,
           "No error bars on this graph type (or XY shows all points: choose Means in 'Show').")
        series = kind in ("XY", "XY two Y axes", "Histogram")       # groups only, no category axis
        self.cat_box.setVisible(categorical or own or (series and self.group_order.count() > 0))
        self.cat_form.setRowVisible(self.x_order_row, kind != "Survival" and not series)
        self.cont_box.setVisible(kind == "Contingency")
        self.surv_box.setVisible(kind == "Survival")
        self.est_box.setVisible(kind == "Estimation")
        self.cat_form.setRowVisible(self.group_order_row, self.group_order.count() > 0)
        self.hist_box.setVisible(kind == "Histogram")
        self.heat_box.setVisible(kind == "Heatmap")
        corr = self.heat_mode.currentText().startswith("Correlation")
        self.heat_form.setRowVisible(self.heat_scale, not corr)
        self.heat_form.setRowVisible(self.heat_agg, not corr)
        self.graph_form.setRowVisible(self.xy_error_style, kind == "XY" and means)

        # --- Axes tab: always shown, greyed where it does not apply
        heat = kind == "Heatmap"
        for box in (self.y_axis_box, self.x_axis_box, self.ticks_box):
            box.setVisible(True)
            self._grey([box], not heat, "A heatmap has no value axes: see Format › Graph › Heatmap.")
        av(self.y_form, self.log_y_row, kind not in ("Heatmap", "Contingency", "Survival", "Estimation"),
           "Not for this graph type (counts, survival fractions and effect sizes stay linear).")
        av(self.y_form, self.y_marks, not own, "Not for contingency, survival and estimation graphs.")
        numeric_x = xy or kind in ("Histogram", "Survival")
        why_x = ("For graphs with numbers on the X axis (XY, histogram, survival). "
                 "Here the X axis holds categories: order them in Format › Data › Categories.")
        for row in (self.x_range_row, self.x_ticks_row, self.x_numbers_row, self.x_marks):
            av(self.x_form, row, numeric_x, why_x)
        av(self.x_form, self.log_x_row, xy, XYONLY)
        av(self.x_form, self.label_angle, kind in ("Bar", "Box", "Violin", "Scatter dot", "Contingency",
                                                   "Estimation"), "For graphs with categories on the X axis.")
        av(self.ticks_form, self.cat_ticks, kind in ("Bar", "Box", "Violin", "Scatter dot", "Contingency"),
           "For graphs with categories on the X axis.")
        brk = categorical or kind == "XY"
        self.break_box.setVisible(True)
        self._grey([self.break_box], brk, "For bar, box, violin, scatter dot and XY graphs.")
        for w in (self.break_from, self.break_to, self.break_gap, self.break_upper, self.break_marks):
            w.setEnabled(self.y_break.isChecked())
        self.y2_box.setVisible(True)
        self._grey([self.y2_box], kind == "XY two Y axes",
                   "Choose Format › Graph › Type › 'XY two Y axes' to plot series against a second Y axis.")
        bands = categorical or xy
        self.band_box.setVisible(True)
        self._grey([self.band_box], bands, "For bar, box, violin, scatter dot and XY graphs.")
        av(self.band_form, self.band_rows[self.x_band], xy or categorical, CAT)
        tol_ok = kind == "XY" or categorical
        for w in (self.tol_band, self.tol_mode, self.tol_value, self.tol_mean_line, self.tol_mean_text):
            av(self.band_form, w, tol_ok, "For XY, bar, box, violin and scatter dot graphs "
                                          "(not with two Y axes).")
        av(self.band_form, self.tol_x_row, kind == "XY",
           "For XY graphs; on category graphs the band spans all categories.")
        for w in (self.tol_mode, self.tol_value, self.tol_mean_line, self.tol_mean_text, self.tol_x_min,
                  self.tol_x_max):
            w.setEnabled(tol_ok and self.tol_band.isChecked())

        # minor ticks: only with a style that has them, a log axis, or minor ticks set per axis
        from .. import plotting as P
        has_minor = (P.STYLES.get(self.style.currentText(), {}).get("minor", False) or self.log_x.isChecked()
                     or self.log_y.isChecked() or self.x_minor.value() > 0 or self.y_minor.value() > 0)
        self.minor_len.setEnabled(has_minor)
        self.minor_label.setEnabled(has_minor)
        # --- Style tab: details that belong to one graph type stay hidden
        self.detail_box.setVisible(categorical or xy or kind in ("Contingency", "Estimation"))
        f = self.detail_form
        for w in (self.bar_width, self.outline):
            f.setRowVisible(w, kind in ("Bar", "Contingency"))
        f.setRowVisible(self.error_up, kind == "Bar")
        for w in (self.pc_row, self.point_alpha, self.jitter):
            f.setRowVisible(w, kind in ("Bar", "Box", "Violin", "Estimation"))
        f.setRowVisible(self.point_marker, kind in ("Bar", "Box", "Violin", "Scatter dot", "Estimation"))
        f.setRowVisible(self.violin_inner, kind == "Violin")
        f.setRowVisible(self.jitter, categorical or kind == "Estimation")
        for w in (self.xy_markers, self.xy_hollow, self.xy_line, self.xy_line_black):
            f.setRowVisible(w, xy)
        all_points = xy and self.xy_display.currentText() == "All points"
        for w in (self.xy_alpha, self.xy_jitter):
            f.setRowVisible(w, all_points)
        for w in (self.cap_size, self.error_colour):
            av(f, w, kind in ("Bar", "Scatter dot", "XY", "XY two Y axes"),
               "For graphs with error bars (bar, scatter dot, XY).")
        self._grey([self.bar_style], kind in ("Bar", "Box", "Violin"), "For bar, box and violin graphs.")
        self._grey([self.palette, self.single_color], kind != "Heatmap",
                   "A heatmap uses a colour map: see Format › Graph › Heatmap.")

    def set_y2_series(self, names):
        """The series of an 'XY two Y axes' graph, ticked if they go on the right axis."""
        names = [str(n) for n in names]
        if names == [self.y2_list.item(i).text() for i in range(self.y2_list.count())]:
            return
        self.y2_list.blockSignals(True)
        self.y2_list.clear()
        for n in names:
            it = QListWidgetItem(n)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if n in self._y2_wanted else Qt.Unchecked)
            self.y2_list.addItem(it)
        self.y2_list.blockSignals(False)

    def _y2_changed(self, *_):
        had = bool(self._y2_wanted)
        self._y2_wanted = [self.y2_list.item(i).text() for i in range(self.y2_list.count())
                           if self.y2_list.item(i).checkState() == Qt.Checked]
        if had and not self._y2_wanted and self.kind.currentText() == "XY two Y axes":
            # nothing on the right axis any more: one Y axis, i.e. an XY graph (as if chosen by hand)
            self.kind.setCurrentText("XY")
            self.kind.textActivated.emit("XY")
            return
        self._changed()

    def spec_kwargs(self, cm):
        return dict(
            kind=self.kind.currentText(), error=self.error.currentText(), center=self.center.currentText(),
            show_points=self.show_points.isChecked(), xy_display=self.xy_display.currentText(),
            connect_means=self.connect.isChecked(), log_x=self.log_x.isChecked(), log_y=self.log_y.isChecked(),
            title=self.title.text(), x_label=self.x_label.text(), y_label=self.y_label.text(),
            x_min=_optional_float(self.x_min.text()), x_max=_optional_float(self.x_max.text()),
            y_min=_optional_float(self.y_min.text()), y_max=_optional_float(self.y_max.text()),
            x_step=_optional_float(self.x_step.text()), y_step=_optional_float(self.y_step.text()),
            style=self.style.currentText(), palette=self.palette.currentText(),
            single_color=self.single_color.currentText(),
            colors=dict(self.swatches.overrides), bar_style=self.bar_style.currentText(),
            point_size=self.point_size.value(), line_width=self.line_width.value(),
            legend=self.legend.currentText(), font=self.font.currentText(), font_size=self.font_size.value(),
            star_scale=self.star_scale.value() / 100, width=self.width.value() / cm, height=self.height.value() / cm,
            bins=int(self.bins.value()), hist_norm=self.hist_norm.currentText(),
            hist_style=self.hist_style.currentText(), cumulative=self.cumulative.isChecked(),
            heat_mode=self.heat_mode.currentText(), heat_cmap=self.heat_cmap.currentText(),
            heat_scale=self.heat_scale.currentText(), heat_annotate=self.heat_annotate.isChecked(),
            heat_cluster=self.heat_cluster.isChecked())

    # project files
    _COMBOS = settings_lib.keys("combo")
    _CHECKS = settings_lib.keys("check")
    _TEXTS = settings_lib.keys("text")
    _SPINS = settings_lib.keys("spin")

    def state(self):
        s = {k: getattr(self, k).currentText() for k in self._COMBOS}
        s["point_custom"] = self.point_custom.colour
        s["y_band_colour"], s["x_band_colour"] = self.y_band_colour.colour, self.x_band_colour.colour
        s.update({k: getattr(self, k).isChecked() for k in self._CHECKS})
        s.update({k: getattr(self, k).text() for k in self._TEXTS})
        s.update({k: getattr(self, k).value() for k in self._SPINS})
        s["colors"] = dict(self.swatches.overrides)
        s["x_marks"], s["y_marks"] = list(self.x_marks.marks), list(self.y_marks.marks)
        s["y2_series"] = list(self._y2_wanted)
        s["legend_pos"] = list(self.legend_pos)
        s["categories"] = {"x": self.x_order.state(), "group": self.group_order.state()}
        return s

    def _manage_colours(self):
        from .palette_dialog import PaletteDialog
        PaletteDialog(self).exec()
        self.reload_colours()
        self._changed()

    def _palette_length(self, *_):
        """The start can be any colour of the chosen palette."""
        from .. import palettes as pal_lib
        n = len(pal_lib.palette(self.palette.currentText()))
        self.palette_start.blockSignals(True)
        self.palette_start.setMaximum(max(n, 1))
        self.palette_start.blockSignals(False)

    def reload_colours(self):
        """Fill the palette and colour lists again (after palettes were added or changed)."""
        from .palette_dialog import fill_color_combo, fill_palette_combo
        pal, col = self.palette.currentText(), self.single_color.currentText()
        for combo in (self.palette, self.single_color):
            combo.blockSignals(True)
        fill_palette_combo(self.palette, pal)
        fill_color_combo(self.single_color, col)
        for combo in (self.palette, self.single_color):
            combo.blockSignals(False)

    def _save_palette(self):
        from .. import palettes as lib
        from .palette_dialog import fill_palette_combo, save_as_palette
        if not self.swatches.colors:
            return
        name = save_as_palette(self, self.swatches.colors)
        if not name:
            return
        self.blockSignals(True)
        fill_palette_combo(self.palette, name)
        self.palette.setCurrentText(name)
        if not self.swatches.grouped:
            self.single_color.setCurrentText(lib.PER_CATEGORY)
        self.swatches.overrides = {}
        self.blockSignals(False)
        self._changed()

    def set_category_values(self, x_values, group_values):
        self.x_order.set_values(x_values)
        self.group_order.set_values(group_values)

    def set_categories(self, x_levels, group_levels):
        self.x_order.set_levels(x_levels)
        self.group_order.set_levels(group_levels)
        self.cat_form.setRowVisible(self.group_order_row, bool(group_levels))
        self._update()                     # XY and histograms show the box only when there are groups

    def set_state(self, s):
        self.blockSignals(True)
        for k in self._COMBOS:
            if k in s:
                getattr(self, k).setCurrentText(str(s[k]))
        for k in self._CHECKS:
            if k in s:
                getattr(self, k).setChecked(bool(s[k]))
        for k in self._TEXTS:
            if k in s:
                getattr(self, k).setText(str(s[k]))
        for k in self._SPINS:
            if k in s:
                w = getattr(self, k)
                w.setValue(int(round(float(s[k]))) if isinstance(w, QSpinBox) else float(s[k]))
        if "colors" in s:
            self.swatches.overrides = dict(s.get("colors", {}))
        if s.get("point_custom"):
            self.point_custom.set_colour(s["point_custom"])
        for k in ("y_band_colour", "x_band_colour"):
            if s.get(k):
                getattr(self, k).set_colour(s[k])
        self.point_custom.setVisible(self.point_colour.currentText() == "Custom")
        for k in ("x_marks", "y_marks"):
            if k in s:
                getattr(self, k).set_marks(s.get(k))
        if "legend_pos" in s:
            self.legend_pos = list(s.get("legend_pos") or [])
        if "y2_series" in s:
            self._y2_wanted = [str(v) for v in s.get("y2_series") or []]
            self.y2_list.blockSignals(True)      # the list may still show another graph's series:
            for i in range(self.y2_list.count()):     # ticking them must not count as the user's choice
                it = self.y2_list.item(i)
                it.setCheckState(Qt.Checked if it.text() in self._y2_wanted else Qt.Unchecked)
            self.y2_list.blockSignals(False)
        if "categories" in s:          # a style (saved defaults) has no categories: keep the current ones
            cats = s.get("categories") or {}
            self.x_order.set_state(cats.get("x"))
            self.group_order.set_state(cats.get("group"))
        self.blockSignals(False)
        self._update()


# ----------------------------------------------------------------------------
# Transform / normalise (Format › Data)
# ----------------------------------------------------------------------------

class ProcessPanel(QGroupBox):
    changed = Signal()

    def __init__(self, parent=None):
        super().__init__("Transform and normalise", parent)
        from .. import transform as tf
        self.tf = tf
        form = QFormLayout(self)
        form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        form.setFieldGrowthPolicy(QFormLayout.ExpandingFieldsGrow)
        self.y_transform = combo(tf.Y_TRANSFORMS)
        self.normalize = combo(tf.NORMALIZE, wide=True)
        self.reference = combo([], wide=True)
        self.per_rep = QCheckBox("Separately for each replicate", checked=True)
        self.per_rep.setToolTip("Each experiment is normalised to its own control (needs a replicate column).")
        form.addRow("Y values", self.y_transform)
        form.addRow("Normalise", self.normalize)
        form.addRow("Control", self.reference)
        form.addRow(self.per_rep)
        self.form = form
        self._refs, self._pending = [], None
        for w in (self.y_transform, self.normalize, self.reference):
            w.currentIndexChanged.connect(self._changed)
        self.per_rep.toggled.connect(self._changed)
        self._update()

    def _changed(self, *_):
        self._update()
        self.changed.emit()

    def _update(self):
        need = self.normalize.currentText() in self.tf.NEEDS_REFERENCE
        self.form.setRowVisible(self.reference, need)
        self.per_rep.setVisible(self.normalize.currentText() != "None")

    def set_references(self, options, replicate_available):
        self.per_rep.setEnabled(replicate_available)
        if options == self._refs:
            return
        cur = self.reference.currentData()
        want = tuple(self._pending) if self._pending else cur
        self._refs = options
        self.reference.blockSignals(True)
        self.reference.clear()
        for col, level in options:
            self.reference.addItem(f"{level}   ({col})", (col, level))
        idx = next((i for i, o in enumerate(options) if tuple(o) == tuple(want or ())), 0)
        self.reference.setCurrentIndex(idx)
        self.reference.blockSignals(False)
        if self._pending:
            self._pending = None

    def state(self):
        ref = self.reference.currentData()
        if ref is None and self._pending:
            ref = self._pending
        return {"y_transform": self.y_transform.currentText(), "normalize": self.normalize.currentText(),
                "reference": list(ref) if ref else None, "per_replicate": self.per_rep.isChecked()}

    def set_state(self, s):
        self.y_transform.setCurrentText(s.get("y_transform", "None"))
        self.normalize.setCurrentText(s.get("normalize", "None"))
        self.per_rep.setChecked(bool(s.get("per_replicate", True)))
        ref = s.get("reference")
        idx = next((i for i, o in enumerate(self._refs) if ref and tuple(o) == tuple(ref)), -1)
        if idx >= 0:
            self.reference.setCurrentIndex(idx)
        else:
            self._pending = ref
        self._update()


# ----------------------------------------------------------------------------
# Category order / hide / rename
# ----------------------------------------------------------------------------

class ColourButton(QToolButton):
    """A small swatch; click to choose any colour."""
    changed = Signal()

    def __init__(self, colour="#000000", parent=None):
        super().__init__(parent)
        self.colour = colour
        self.setToolTip("Choose the colour")
        self.clicked.connect(self._pick)
        self.set_colour(colour)

    def set_colour(self, colour):
        self.colour = str(colour)
        self.setStyleSheet(f"QToolButton{{background:{self.colour};border:1px solid #888;border-radius:3px;"
                           "min-width:22px;min-height:18px;}")

    def _pick(self):
        from PySide6.QtGui import QColor
        from PySide6.QtWidgets import QColorDialog
        c = QColorDialog.getColor(QColor(self.colour), self, "Point colour")
        if c.isValid():
            self.set_colour(c.name())
            self.changed.emit()


class MarksButton(QPushButton):
    """Custom axis marks: a table of value, label and 'line across the plot'."""
    changed = Signal()

    def __init__(self, axis_name, parent=None):
        super().__init__(parent)
        self.axis_name = axis_name
        self.marks = []
        self.setToolTip("Extra ticks at chosen values with your own label (e.g. LOD, t½, a threshold), "
                        "optionally a dashed line across the plot.")
        self.clicked.connect(self.edit)
        self._caption()

    def _caption(self):
        n = len(self.marks)
        self.setText("Add marks…" if not n else f"{n} mark{'s' if n > 1 else ''}…")

    def set_marks(self, marks):
        self.marks = [list(m) for m in (marks or [])]
        self._caption()

    def edit(self, row=None):
        """The marks of this axis; ``row``: the mark whose line was clicked in the graph."""
        from PySide6.QtWidgets import QDialog, QDialogButtonBox
        from .. import plotting as P
        dlg = QDialog(self)
        dlg.setWindowTitle(f"Marks on the {self.axis_name} axis")
        lay = QVBoxLayout(dlg)
        lay.addWidget(muted("Value: where the mark goes. Label: its text (blank: the number; $...$ for "
                            "formatting, e.g. t$_{1/2}$). Line: a line across the plot, by default dashed, as "
                            "thick as the axis lines and black like the ticks (width 'axes': Style › Line "
                            "width). Click a line in the graph to come back here."))
        table = QTableWidget(0, 6)
        table.setHorizontalHeaderLabels(["Value", "Label", "Line", "Style", "Width", "Colour"])
        table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        table.verticalHeader().hide()
        from . import previews as pv

        def add(m=("", "", True)):
            mk = P.parse_marks([["0", *m[1:]]])[0] if len(m) > 1 else P.Mark(0.0, line=True)
            r = table.rowCount()
            table.insertRow(r)
            table.setItem(r, 0, QTableWidgetItem(str(m[0])))
            table.setItem(r, 1, QTableWidgetItem(mk.label))
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked if mk.line else Qt.Unchecked)
            table.setItem(r, 2, chk)
            style = combo(P.MARK_LINES, mk.style)
            pv.decorate(style, pv.line)
            width = QDoubleSpinBox(minimum=0, maximum=6, singleStep=0.25, value=mk.width, specialValueText="axes",
                                   suffix=" pt")
            colour = ColourButton(mk.colour)
            table.setCellWidget(r, 3, style)
            table.setCellWidget(r, 4, width)
            table.setCellWidget(r, 5, colour)
        for m in self.marks:
            add(m)
        if not self.marks:
            add()
        table.resizeColumnsToContents()
        table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        if row is not None and 0 <= row < table.rowCount():
            table.selectRow(row)
        lay.addWidget(table)
        buttons = QHBoxLayout()
        b_add, b_del = QPushButton("Add"), QPushButton("Remove")
        b_add.clicked.connect(lambda: add())
        b_del.clicked.connect(lambda: table.removeRow(table.currentRow()) if table.currentRow() >= 0 else None)
        buttons.addWidget(b_add)
        buttons.addWidget(b_del)
        buttons.addStretch(1)
        lay.addLayout(buttons)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lay.addWidget(bb)
        dlg.resize(640, 300)
        if dlg.exec() != QDialog.Accepted:
            return
        marks = []
        for r in range(table.rowCount()):
            v = table.item(r, 0).text().strip() if table.item(r, 0) else ""
            if not v:
                continue
            marks.append([v, table.item(r, 1).text() if table.item(r, 1) else "",
                          table.item(r, 2).checkState() == Qt.Checked, table.cellWidget(r, 3).currentText(),
                          table.cellWidget(r, 4).value(), table.cellWidget(r, 5).colour])
        self.set_marks(marks)
        self.changed.emit()


class _NameDelegate(QStyledItemDelegate):
    """Draws a name with its formatting (italic part, sub- and superscripts) instead of the $...$ code,
    and in italic / bold when the whole list is."""

    def paint(self, painter, option, index):
        from PySide6.QtGui import QTextDocument
        from PySide6.QtWidgets import QStyle, QStyleOptionViewItem
        from ..labels import html
        lst = self.parent()
        text = index.data(Qt.DisplayRole) or ""
        o = QStyleOptionViewItem(option)
        self.initStyleOption(o, index)
        o.font.setItalic(lst.italic.isChecked())
        o.font.setBold(lst.bold.isChecked())
        if "$" not in text:
            return super().paint(painter, o, index)
        o.text = ""
        style = o.widget.style() if o.widget else QApplication.style()
        style.drawControl(QStyle.CE_ItemViewItem, o, painter, o.widget)
        r = style.subElementRect(QStyle.SE_ItemViewItemText, o, o.widget)
        doc = QTextDocument()
        doc.setDocumentMargin(0)
        doc.setDefaultFont(o.font)
        from PySide6.QtGui import QPalette
        role = QPalette.HighlightedText if o.state & QStyle.State_Selected else QPalette.Text
        doc.setHtml(f'<span style="color:{o.palette.color(role).name()}">{html(text)}</span>')
        painter.save()
        painter.setClipRect(r)
        painter.translate(r.left() + 2, r.top() + (r.height() - doc.size().height()) / 2)
        doc.drawContents(painter)
        painter.restore()


class OrderList(QListWidget):
    """Categories of one column: drag to reorder, untick to hide, double-click to rename and format."""
    changed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setDragDropMode(QListWidget.InternalMove)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setEditTriggers(QListWidget.EditKeyPressed)          # double-click opens the editor
        self.itemDoubleClicked.connect(self.format_item)
        self.setItemDelegate(_NameDelegate(self))
        self.setMaximumHeight(130)
        self._cfg = {}
        self._filling = False
        self.model().rowsMoved.connect(lambda *_: self._emit())
        self.itemChanged.connect(lambda *_: self._emit())
        self.italic, self.bold = QToolButton(text="I", checkable=True), QToolButton(text="B", checkable=True)
        for b, tip, prop in ((self.italic, "Italic names (e.g. genes, species)", "setItalic"),
                             (self.bold, "Bold names", "setBold")):
            b.setToolTip(tip + " on the axis or in the legend. Aa or double-click formats one name, or part of it.")
            f = b.font()
            getattr(f, prop)(True)
            b.setFont(f)
            b.toggled.connect(lambda *_: self._emit())
            b.toggled.connect(lambda *_: self.viewport().update())
        self.fmt = QToolButton(text="Aa")
        self.fmt.setToolTip("Rename or format the selected name, also part of it: select the letters, then "
                            "italic, bold, superscript … Double-click a name does the same.")
        self.fmt.clicked.connect(lambda: self.format_item(self.currentItem() or self.item(0)))
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._menu)

    def _menu(self, pos):
        it = self.itemAt(pos)
        if it is None:
            return
        from PySide6.QtWidgets import QMenu
        m = QMenu(self)
        m.addAction("Rename or format…", lambda: self.format_item(it))
        m.addAction("Original name", lambda: it.setText(it.data(Qt.UserRole)))
        m.exec(self.mapToGlobal(pos))

    def format_item(self, it):
        """Italic, bold, sub- and superscript or Greek letters in one name (the label editor)."""
        if it is None:
            return
        from .label_editor import LabelEditor
        dlg = LabelEditor(it.text(), title=f"name of '{it.data(Qt.UserRole)}'", parent=self)
        if dlg.exec():
            it.setText(dlg.text() or it.data(Qt.UserRole))

    def _emit(self):
        if not self._filling:
            self._cfg = self.state()
            self.changed.emit()

    def set_levels(self, levels):
        levels = [str(v) for v in levels]
        self._original = levels
        current = [self.item(i).data(Qt.UserRole) for i in range(self.count())]
        if current == self._ordered(levels) and set(current) == set(levels):
            return
        cfg = self._cfg or {}
        self._filling = True
        self.clear()
        for lv in self._ordered(levels):
            it = QListWidgetItem(cfg.get("rename", {}).get(lv, lv))
            it.setData(Qt.UserRole, lv)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsEditable | Qt.ItemIsDragEnabled)
            it.setFlags(it.flags() & ~Qt.ItemIsDropEnabled)
            it.setCheckState(Qt.Unchecked if lv in cfg.get("hidden", []) else Qt.Checked)
            self.addItem(it)
        self._filling = False
        self.setFixedHeight(min(130, 6 + 22 * max(1, self.count())))

    def _ordered(self, levels):
        order = [o for o in (self._cfg or {}).get("order", []) if o in levels]
        return order + [lv for lv in levels if lv not in order]

    def state(self):
        if self._filling:
            return self._cfg
        order, hidden, rename = [], [], {}
        for i in range(self.count()):
            it = self.item(i)
            lv = it.data(Qt.UserRole)
            order.append(lv)
            if it.checkState() != Qt.Checked:
                hidden.append(lv)
            if it.text().strip() and it.text() != lv:
                rename[lv] = it.text()
        if not self.count():
            return self._cfg
        out = {"order": order, "hidden": hidden, "rename": rename}
        if self.italic.isChecked():
            out["italic"] = True
        if self.bold.isChecked():
            out["bold"] = True
        return out

    def set_state(self, cfg):
        self._cfg = dict(cfg or {})
        for b, key in ((self.italic, "italic"), (self.bold, "bold")):
            b.blockSignals(True)
            b.setChecked(bool(self._cfg.get(key)))
            b.blockSignals(False)
        if cfg is None:
            self.clear()
            return
        levels = [self.item(i).data(Qt.UserRole) for i in range(self.count())]
        self.clear()
        self.set_levels(sorted(levels, key=lambda lv: levels.index(lv)))

    SORTS = ["Sheet order", "A → Z", "Z → A", "Mean, low to high", "Mean, high to low", "Reverse"]

    def set_values(self, values):
        """Mean value of each level (for sorting by value)."""
        self._values = {str(k): v for k, v in (values or {}).items()}

    def sort(self, mode):
        """Reorder the items; names and hidden categories are kept."""
        import re
        items = [self.item(i) for i in range(self.count())]
        if not items:
            return
        rows = [(it.data(Qt.UserRole), it.text(), it.checkState()) for it in items]

        def natural(text):      # "HEK-2" before "HEK-10"
            return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", str(text))]
        vals = getattr(self, "_values", {})
        if mode == "Sheet order":
            orig = getattr(self, "_original", [])
            rows.sort(key=lambda r: orig.index(r[0]) if r[0] in orig else len(orig))
        elif mode in ("A → Z", "Z → A"):
            rows.sort(key=lambda r: natural(r[1]), reverse=mode == "Z → A")
        elif mode.startswith("Mean"):
            nan = float("inf")
            rows.sort(key=lambda r: vals.get(r[0], nan) if vals.get(r[0]) == vals.get(r[0]) else nan,
                      reverse=mode.endswith("high to low"))
        elif mode == "Reverse":
            rows.reverse()
        self._filling = True
        self.clear()
        for lv, text, check in rows:
            it = QListWidgetItem(text)
            it.setData(Qt.UserRole, lv)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsEditable | Qt.ItemIsDragEnabled)
            it.setFlags(it.flags() & ~Qt.ItemIsDropEnabled)
            it.setCheckState(check)
            self.addItem(it)
        self._filling = False
        self._emit()

    def restore_original(self):
        levels = sorted((self.item(i).data(Qt.UserRole) for i in range(self.count())),
                        key=lambda lv: self._original.index(lv) if lv in getattr(self, "_original", []) else 0)
        self._cfg = {}
        self.clear()
        self.set_levels(levels)
        self.changed.emit()
