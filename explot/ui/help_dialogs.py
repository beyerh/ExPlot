"""Help: a guide to choosing statistical tests, and the methods / citation text for the current graph."""

import math
import textwrap

import numpy as np

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QPlainTextEdit,
    QFrame, QPushButton, QRadioButton, QStackedWidget, QTabWidget, QTextBrowser, QVBoxLayout, QWidget,
)

from .. import advice
from .wizard_sketch import Cell, GraphSketch
from ..core import stats as st

GUIDE = {
    "Graph types": """
<h3>What each graph type offers</h3>
<p>Choose the type in <b>Format › Graph › Type</b>. Options that do not apply to the current type are
greyed out with the reason in their tooltip; the Statistics and Curve fit tabs say where to look instead.</p>
<table cellpadding="4" border="0">
<tr><th align="left">Graph type</th><th align="left">Statistics</th><th align="left">Curve fit</th><th align="left">Second Y axis</th><th align="left">Y-axis break</th><th align="left">Shaded ranges</th><th align="left">Horizontal</th><th align="left">Error bars</th></tr>
<tr><td>Bar</td><td>t-tests, ANOVA, comparisons, brackets</td><td>–</td><td>–</td><td>✓</td><td>Y, X, tolerance</td><td>✓</td><td>SD / SEM / 95% CI</td></tr>
<tr><td>Box</td><td>as bar</td><td>–</td><td>–</td><td>✓</td><td>Y, X, tolerance</td><td>✓</td><td>box = quartiles</td></tr>
<tr><td>Violin</td><td>as bar</td><td>–</td><td>–</td><td>✓</td><td>Y, X, tolerance</td><td>✓</td><td>quartile lines</td></tr>
<tr><td>Scatter dot</td><td>as bar; SuperPlot with a replicate column</td><td>–</td><td>–</td><td>✓</td><td>Y, X, tolerance</td><td>✓</td><td>SD / SEM / 95% CI</td></tr>
<tr><td>XY</td><td>via Curve fit: model comparison; straight lines: slope, correlation</td><td>✓</td><td>–</td><td>✓</td><td>Y, X, tolerance</td><td>–</td><td>SD / SEM / CI or your own column</td></tr>
<tr><td>XY two Y axes</td><td>–</td><td>–</td><td>✓ (right axis)</td><td>–</td><td>Y, X</td><td>–</td><td>SD / SEM / CI</td></tr>
<tr><td>Histogram</td><td>normality tests</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td></tr>
<tr><td>Heatmap</td><td>correlations with p values</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td></tr>
<tr><td>Contingency</td><td>Fisher, chi-square, goodness of fit</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td></tr>
<tr><td>Survival</td><td>log-rank, Gehan-Breslow-Wilcoxon, hazard ratios</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>95% CI band</td></tr>
<tr><td>Estimation</td><td>CI of the difference (t, or bootstrap for medians), matching p</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>CI of the difference</td></tr>
</table>
<p>Every type has the plot size, fonts, colours, legend, axis labels and figures. Log scales: Y on
bar, box, violin, scatter dot, XY and histogram graphs; X on XY graphs.</p>""",
    "Choosing a test": """
<h3>Which test?</h3>
<table cellpadding="4">
<tr><th align="left">Your data</th><th align="left">Normal-ish values</th><th align="left">Ranks (no normality)</th></tr>
<tr><td>2 independent groups</td><td>Welch's t-test</td><td>Mann-Whitney U</td></tr>
<tr><td>2 paired measurements (same animal, donor, experiment)</td><td>Paired t-test</td><td>Wilcoxon signed-rank</td></tr>
<tr><td>3+ independent groups</td><td>Welch's ANOVA + Dunnett's T3<br>(or one-way ANOVA + Tukey;<br>vs a control: Dunnett)</td><td>Kruskal-Wallis + Dunn</td></tr>
<tr><td>3+ repeated measurements</td><td>Repeated measures ANOVA<br>+ paired tests (Šídák)</td><td>Friedman + Conover / Nemenyi</td></tr>
<tr><td>Two factors (category × group)</td><td colspan="2">Two-way ANOVA + Tukey (all pairs) / Dunnett (vs control), or separate tests per category</td></tr>
<tr><td>Counts of outcomes (yes / no)</td><td colspan="2">Graph type <i>Contingency</i>: Fisher's exact test, chi-square</td></tr>
<tr><td>Time until an event</td><td colspan="2">Graph type <i>Survival</i>: Kaplan–Meier, log-rank</td></tr>
<tr><td>Relation between two measurements</td><td colspan="2">XY graph + Linear Regression fit: slope, Pearson / Spearman</td></tr>
</table>
<h3>Rules of thumb</h3>
<ul>
<li><b>Replicates:</b> n is the number of independent experiments (animals, donors, cultures), not the number
of cells or wells. Choose the replicate column: ExPlot then tests replicate means (SuperPlot).</li>
<li><b>Welch by default:</b> Welch's t-test and Welch's ANOVA do not assume equal variances and lose almost
nothing when the variances are equal.</li>
<li><b>Mean ± SD and Welch's tests are the default</b>, also for luciferase, ELISA or expression values
whose SD grows with the mean: Welch's tests allow unequal SDs, and the results are differences in the unit of
the measurement.</li>
<li><b>When to compare fold changes (log scale):</b> when the question is "by how many fold?" rather than "by
how much?": induction relative to a control (reporter assays, gene expression), concentrations or titers over
several orders of magnitude, or results you will report as "3.2-fold (95 % CI 2.1–4.8)". It also helps a
two-way ANOVA, which pools one variance for all cells, when the SD grows with the mean. <i>Compare on a log
scale</i> (Format › Statistics › Scale, or the test wizard) tests the logarithms; results are ratios of
geometric means with their CIs (1 = no change). The graph still shows mean ± SD; for fold changes on the graph
as well, normalise to the control (Data › fold change) and use a log Y axis. Decide it from the question, not
by trying both scales. Values must be above 0. Rank tests give the same result on either scale.</li>
<li><b>Non-parametric tests</b> suit skewed data or outliers, but have little power with very small n
(with n = 3 per group Mann-Whitney can never reach p &lt; 0.05, nor Wilcoxon signed-rank with 5 or fewer
pairs).</li>
<li><b>Normality tests</b> (Histogram) have little power with small n and flag trivial deviations with large n:
look at the data as well.</li>
<li><b>Show the size of the effect</b>, not only stars: the Estimation graph type shows the difference with
its confidence interval.</li>
</ul>""",
    "t-tests": """
<h3>Two groups</h3>
<p><b>Student's t-test</b> compares two means assuming equal variances in both groups.</p>
<p><b>Welch's t-test</b> does not need equal variances (recommended default).</p>
<p><b>Paired t-test</b>: the same subjects measured twice (before / after, left / right). Tests whether
the mean of the differences is zero; much more powerful than an unpaired test when subjects vary.</p>
<p><b>Mann-Whitney U</b> compares ranks of two independent groups; <b>Wilcoxon signed-rank</b> the ranks
of paired differences.</p>
<p><b>Alternative:</b> two-sided unless the direction was fixed before the experiment.</p>""",
    "ANOVA": """
<h3>Three or more groups</h3>
<p><b>One-way ANOVA</b> asks whether any group mean differs (equal variances assumed).</p>
<p><b>Welch's ANOVA</b>: the same without equal variances.</p>
<p><b>Repeated measures ANOVA</b>: the same subjects in every group. The classic test assumes sphericity
(equal variances of all differences between conditions), which cannot be checked reliably with few subjects.
ExPlot therefore always applies the Greenhouse-Geisser correction (as GraphPad Prism does by default): the
p value and df it reports are corrected. The epsilon and the uncorrected p are listed below the table;
epsilon = 1 means no correction was needed.</p>
<p>After a repeated measures ANOVA use <b>Paired tests, Šídák</b> (chosen for you when you select the
repeated measures ANOVA): paired t-tests between the conditions, corrected for the number of comparisons.
Tukey, Games-Howell and the other all-pairs tests treat the groups as independent and ignore the pairing
(ExPlot warns about this).</p>
<p><b>Kruskal-Wallis</b> (independent) and <b>Friedman</b> (repeated) compare ranks.</p>
<p>A significant ANOVA says <i>some</i> groups differ: the multiple comparisons say which.</p>
<h3>Grouped data (two factors)</h3>
<p><b>Two-way ANOVA</b> tests both factors and their interaction, then compares groups within each
category (Tukey, Dunnett or Šídák). It pools one variance over all cells, so the SDs should be similar; on a
log scale the interaction asks whether the fold change differs between categories. <b>Separate tests per
category</b> run a test in each category with its own variance: each category on its own (the default), or
corrected across the categories.</p>
<p><b>Which tests to correct together?</b> A family is the set of tests behind one claim. If you claim
"the treatment works in HEK cells" and, separately, "in CHO cells", each test stands alone: no correction
across the categories. If you claim "it works in at least one cell line", the tests support that one claim
together: correct across them for the family-wise error (<b>Holm-Šídák</b>: the chance of any false positive
on the graph stays at α). If the result is a list of hits, as in "these 3 of 20 genes respond", control the
<b>false discovery rate</b> instead (Benjamini-Hochberg q-values: among the hits, the expected share of
false ones stays at most α). It has more power than Holm-Šídák and is what GraphPad Prism recommends for
many t tests, one per row.</p>""",
    "Multiple comparisons": """
<h3>After the ANOVA</h3>
<ul>
<li><b>Tukey's HSD</b>: all pairs, equal variances.</li>
<li><b>Dunnett</b>: each group vs a control, after a one-way ANOVA (chosen with <i>Compare: each vs control</i>).</li>
<li><b>Dunnett's T3</b> (default after Welch's ANOVA): all pairs, or the chosen pairs, with unequal
variances. Welch t-tests judged against the studentized maximum modulus; holds its false-positive rate
with the small groups usual in biology (n = 3–6). GraphPad Prism recommends it for groups below about 50.</li>
<li><b>Tamhane's T2</b>: the same Welch t-tests with a Šídák correction. Valid, but never more sensitive
than Dunnett's T3 (its critical values are always a little larger); kept for comparison with older
analyses.</li>
<li><b>Games-Howell</b>: all pairs, unequal variances. With small groups (fewer than about 6 values) and
very different variances it gives more false positives than promised; suits groups of about 50 or
more.</li>
<li><b>Scheffé</b>: any contrast; very conservative for pairs.</li>
<li><b>Paired tests, Šídák</b>: after a repeated measures ANOVA (paired t-tests) or a Friedman test
(Wilcoxon signed-rank tests).</li>
<li><b>Dunn</b> (Bonferroni-adjusted): after Kruskal-Wallis. <b>Conover</b>, <b>Nemenyi</b>: after Friedman
(the blocked versions, which respect the pairing).</li>
</ul>
<p><b>Compare:</b> all pairs, each group vs a control (fewer tests, more power), or only the pairs you
choose. The fewer comparisons, the smaller the correction.</p>
<h3>Why correct?</h3>
<p>With 10 independent comparisons at α = 0.05 the chance of at least one false positive is 40 %.
Corrections keep it at 5 % for the whole family. Holm-Šídák is more powerful than Bonferroni; it assumes the
tests are independent or positively related, which holds for the usual comparisons of groups.</p>""",
    "Other analyses": """
<h3>Contingency tables</h3>
<p>Counts of subjects per condition and outcome. 2 × 2: Fisher's exact test with odds ratio and relative
risk (relative risk only when the groups were set by the experiment, not chosen by outcome as in a
case-control study). Larger: chi-square (exact Monte Carlo p when expected counts are small) with Cramér's V. An expected
ratio (e.g. 3:1) gives a goodness-of-fit test.</p>
<h3>Survival</h3>
<p>Kaplan–Meier curves with censoring (subjects alive at the end or lost). Log-rank weighs all times equally;
Gehan-Breslow-Wilcoxon weighs early differences more. The hazard ratio (Cox model) says how many times higher the event rate is in one group; it assumes the
ratio stays the same over time (curves that cross break this).</p>
<h3>Estimation plots</h3>
<p>The difference to the control with its confidence interval (Ho et al. 2019): shows how large an
effect is, not only whether p &lt; 0.05. Mean differences use the t distribution (exact for normal data at any
n), Hedges' g the noncentral t; median differences use the bootstrap, which is too narrow with fewer than about
10 values per group.</p>
<h3>Curve fitting</h3>
<p>Least-squares fit of a model; confidence bands show where the curve lies, prediction bands where new
points would fall. Shared parameters and the F test ask whether e.g. EC50 differs between groups. Straight
lines also get the slope test, Pearson and Spearman correlation and a comparison of slopes and elevations.</p>""",
}


class GuideDialog(QDialog):
    def __init__(self, parent=None, tab=None):
        super().__init__(parent)
        self.setWindowTitle("Statistics guide")
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        tabs.setDocumentMode(True)
        for name, html in GUIDE.items():
            b = QTextBrowser()
            b.setOpenExternalLinks(True)
            b.setHtml(html)
            tabs.addTab(b, name)
        if tab in GUIDE:
            tabs.setCurrentIndex(list(GUIDE).index(tab))
        else:
            tabs.setCurrentIndex(1)       # "Choosing a test"
        lay.addWidget(tabs)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.resize(860, 580)


class TestWizard(QDialog):
    """A few questions about the experiment; the answers choose the tests (explot.advice.recommend).
    The answers start from what the data suggest (marked "suggested by your data"); the facts behind
    each suggestion are shown with the question. Nothing is applied before Apply."""
    guide_requested = Signal()
    SUGGESTED = "\n← suggested by your data"
    USUAL = "\n← the usual choice"

    def __init__(self, parent, stats, settings, groups, data=None):
        """data: {"df", "x", "value", "hue", "replicate"} of the graph, to look at the other columns."""
        super().__init__(parent)
        self.setWindowTitle("Test wizard")
        self.result_settings = None
        self.groups = [str(g) for g in groups]
        self.k = len(self.groups)
        s = {**st.DEFAULT_SETTINGS, **(settings or {})}
        self.alpha = float(s.get("alpha_level", 0.05))
        ok = stats is not None and stats.descriptives and not stats.error
        self.fams = advice.families(stats) if ok else []
        self.grouped = bool(ok and stats.structure == "grouped" and len(self.fams) > 1)
        self.superplot_now = advice.is_superplot(stats)
        data = data or {}
        self.design = advice.design(data.get("df"), data.get("x"), data.get("value"), data.get("hue"),
                                    data.get("replicate")) if data.get("df") is not None else None
        if self.design is not None and not self.design.in_every_group:
            self.design = None
        self.can_superplot = (self.design is not None and self.design.kind == "replicate" and not data.get("hue"))
        self.desc = list(stats.descriptives) if ok else []
        self.ratio = self._ratio(False)[0] if self.grouped else 1.0
        self.spread = advice.spread(stats) if ok else None
        self.positive = bool(self.fams) and all(f.positive for f in self.fams)
        self._log_now = bool(s.get("log_scale"))

        lay = QVBoxLayout(self)
        self.step = QLabel(objectName="muted")
        lay.addWidget(self.step)
        body = QHBoxLayout()
        self.stack = QStackedWidget()
        self.stack.setMinimumWidth(380)
        body.addWidget(self.stack, 5)
        side = QVBoxLayout()
        self.sketch = GraphSketch()
        self.sketch.set_data(self._cells(stats), self.design.units if self.design else 0)
        side.addWidget(self.sketch, 1)
        self.sketch_note = QLabel(objectName="muted", wordWrap=True)
        self.sketch_note.setMinimumHeight(48)
        self.sketch_note.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        side.addWidget(self.sketch_note)
        body.addLayout(side, 6)
        lay.addLayout(body, 1)
        self.pages = []
        self.replicates = self.compare = self.two_way = None
        self.n_cat = len(self.fams) if self.grouped else 1
        self.cat_names = list(dict.fromkeys(str(d.category) for d in stats.descriptives)) if self.grouped else []

        if 0 < self.k < 2:
            page = QWidget()
            v = QVBoxLayout(page)
            v.addWidget(QLabel("<b>There is only one group, so there is nothing to compare.</b>", wordWrap=True))
            v.addWidget(QLabel("Statistics compare two or more groups (Format › Data: the X column holds the "
                               "groups, or Group by splits them). A test of one group against a fixed value "
                               "(one-sample t-test) is not available yet.", objectName="muted", wordWrap=True))
            v.addStretch(1)
            self.stack.addWidget(page)
            self.pages.append(page)
            self.sketch.hide()
            self.sketch_note.hide()
            self._buttons(lay, only_close=True)
            self._show(0)
            self.resize(620, 300)
            return

        # 0. experiments with many values each (pseudo-replication)
        if self.design is not None and self.design.kind == "replicate" and not self.superplot_now:
            dz = self.design
            n_max = max((max(f.n) for f in self.fams), default=0)
            if self.can_superplot:
                self.replicates = self._choice(
                    f"Your values come from {dz.units} experiments ('{dz.column}'). What is n?",
                    [(f"The experiments: test their means (SuperPlot, n = {dz.units} per group)", True),
                     (f"Every value is independent (n = up to {n_max} per group)", False)],
                    dz.describe() + " Cells or wells of one experiment share its day, culture and handling; "
                    "testing them as replicates makes p-values far too small. A SuperPlot shows every value, "
                    "coloured by experiment, and tests the experiment means.",
                    suggested=0)
                self.pages[-1].focus = "replicates"
            else:
                self._message(f"Your values come from {dz.units} experiments ('{dz.column}')",
                              dz.describe() + " The tests below treat every value as independent, which makes "
                              "p-values far too small. Average the values of each experiment first (one value "
                              "per experiment and group) and test those.", "warning")
                self.pages[-1].focus = "replicates"

        # 1. design
        paired_now = (s["test_type"] in st.PAIRED_TWO_SAMPLE) if self.k == 2 else (
            s["anova_type"] in st.REPEATED_OMNIBUS)
        sugg_paired = None
        if self.design is not None and self.design.kind == "subject":
            sugg_paired = 1
        subj = stats.settings.get("subject_col") if ok else None
        how = (f"Values are matched by the column '{subj}'." if subj else
               f"Choosing paired matches the values by '{self.design.column}'."
               if sugg_paired else
               "ExPlot matches paired values by the Replicate column (Format › Data) when you choose one, "
               "otherwise by their order: the 1st value of each group belongs to the same subject, and so on.")
        facts = (self.design.describe() + " " if sugg_paired else "")
        self.paired = self._choice(
            "Are the groups independent, or measured on the same subjects?",
            [("Independent: different animals, donors, cultures or wells in each group",
              not (paired_now or sugg_paired)),
             ("The same subjects in every group: before / after, left / right, or one experiment (donor, "
              "animal) with every condition", bool(paired_now or sugg_paired))],
            facts + "Pairing removes the differences between subjects, which often gives much more power. " + how,
            suggested=sugg_paired)
        self.paired_page = self.pages[-1]
        self.paired_page.focus = "paired"

        # 2. comparisons
        if self.k > 2:
            m = self.k * (self.k - 1) // 2
            mode = s.get("comparisons", st.COMPARE_ALL)
            page, self.compare = self._choice_page(
                "Which groups do you want to compare?",
                [(f"All pairs ({m} comparisons)", mode == st.COMPARE_ALL),
                 (f"Each group with a control ({self.k - 1} comparisons)", mode == st.COMPARE_CONTROL),
                 ("Only some pairs: tick them in Format › Statistics afterwards", mode == st.COMPARE_SELECTED)],
                "Fewer comparisons need less correction, so each has more power. Decide this from the question "
                "of the experiment, before looking at the results."
                + (f" With {self.k} groups, all pairs means {m} comparisons." if self.k >= 5 else ""))
            self.control = QComboBox()
            self.control.addItems(self.groups)
            if s.get("control") in self.groups:
                self.control.setCurrentText(str(s["control"]))
            row = QHBoxLayout()
            row.addSpacing(24)
            row.addWidget(QLabel("Control:"))
            row.addWidget(self.control, 1)
            page.layout().insertLayout(page.layout().count() - 3, row)
            self.compare.buttonToggled.connect(lambda *_: self.control.setEnabled(self.compare.checkedId() == 1))
            self.control.setEnabled(self.compare.checkedId() == 1)
            self.control.currentTextChanged.connect(lambda *_: self._refresh())
            page.focus = "compare"
            self.compare_page = page

        # 3. values (before grouped data: the scale decides whether a pooled variance fits)
        ranks_now = (s["test_type"] in (advice.MANN_WHITNEY, advice.WILCOXON)) if self.k == 2 else (
            s["anova_type"] in st.NONPARAMETRIC_OMNIBUS)
        self.ranks_page, self.ranks = self._choice_page(
            "How should the values be compared?",
            [("By their means (t-test, ANOVA): differences in the unit of the measurement", True),
             ("By ranks (non-parametric): skewed values, outliers, or scores and ranks", False),
             ("As fold changes (log scale): the question is \u201cby how many fold?\u201d (induction, expression, "
              "titers)", False)],
            "")
        log_button = self.ranks.button(2)
        self.ranks_page.layout().insertWidget(2, log_button)          # shown second, after means
        if self.fams and not self.positive:
            log_button.setEnabled(False)
            log_button.setToolTip("Needs values above 0: some values are 0 or below (for example after "
                                  "subtracting a background).")
        self._ranks_now = ranks_now
        self.ranks_page.focus = "values"

        # 4. grouped data: what is tested, and which comparisons are corrected together
        if self.grouped:
            now = s["grouped_analysis"]
            current = {st.GROUPED_SEPARATE_HOLM: 1, st.GROUPED_TWO_WAY: 2, st.GROUPED_SEPARATE_FDR: 3}.get(now, 0)
            self._build_grouped_page(current)

        # 5. summary
        page = QWidget()
        page.focus = "summary"
        v = QVBoxLayout(page)
        v.addWidget(QLabel("<b>ExPlot will use</b>"))
        self.summary = QLabel(wordWrap=True)
        self.summary.setTextFormat(Qt.RichText)
        v.addWidget(self.summary)
        v.addStretch(1)
        self.stack.addWidget(page)
        self.pages.append(page)
        self._buttons(lay)
        for g in (self.replicates, self.paired, self.compare, self.two_way, self.ranks):
            if g is not None:
                g.buttonToggled.connect(lambda *_: self._refresh())
        self._show(0)
        self.resize(1000, 600)

    # ---------------------------------------------------------------- building blocks
    def _buttons(self, lay, only_close=False):
        row = QHBoxLayout()
        guide = QPushButton("Statistics guide…")
        guide.setToolTip("The explanations of every test")
        guide.clicked.connect(self.guide_requested)
        row.addWidget(guide)
        row.addStretch(1)
        self.back, self.next = QPushButton("Back"), QPushButton("Next", objectName="primary")
        cancel = QPushButton("Close" if only_close else "Cancel")
        cancel.clicked.connect(self.reject)
        self.back.clicked.connect(lambda: self._go(-1))
        self.next.clicked.connect(lambda: self._go(1))
        self.skip = QPushButton("Skip to summary")
        self.skip.setToolTip("Keep the answers suggested so far and see what ExPlot would use")
        self.skip.clicked.connect(self._skip)
        row.addWidget(cancel)
        if not only_close:
            row.addWidget(self.skip)
            row.addWidget(self.back)
            row.addWidget(self.next)
            self.next.setDefault(True)
        else:
            self.back.hide()
            self.next.hide()
            self.skip.hide()
        lay.addLayout(row)

    def _choice_page(self, question, options, note, suggested=None):
        page = QWidget()
        v = QVBoxLayout(page)
        v.addWidget(QLabel(f"<b>{question}</b>", wordWrap=True))
        group = QButtonGroup(page)
        for i, (text, checked) in enumerate(options):
            b = QRadioButton(textwrap.fill(text, 60) + (self.SUGGESTED if i == suggested else ""))
            b.setChecked(checked)
            group.addButton(b, i)
            v.addWidget(b)
        if group.checkedId() < 0:
            group.button(0).setChecked(True)
        v.addSpacing(6)
        page.note = QLabel(note, objectName="muted", wordWrap=True)
        v.addWidget(page.note)
        v.addStretch(1)
        self.stack.addWidget(page)
        self.pages.append(page)
        return page, group

    def _examples(self):
        """A pair of categories and the groups compared, from the user's own graph, for the examples."""
        cats = self.cat_names or ["A", "B"]
        a, b = cats[0], cats[1] if len(cats) > 1 else cats[0]
        what = (f"{self.groups[1]} differs from {self.groups[0]}" if self.k == 2 else
                f"the {self.k} groups differ" if self.k > 2 else "the groups differ")
        return a, b, what

    def _build_grouped_page(self, current):
        """Grouped data: a separate test per category, then which correction across the categories (none, the
        family-wise error or the false discovery rate), or one two-way ANOVA. The choice depends on the
        conclusion drawn from the graph, so no answer is suggested from the data; the data only warn when a
        two-way ANOVA's pooled variance would mislead."""
        nc, pct = self.n_cat, f"{self.alpha:.0%}"
        a, b, what = self._examples()
        within = " The post-hoc test still corrects the comparisons inside each category." if self.k > 2 else ""
        page = QWidget()
        v = QVBoxLayout(page)
        v.addWidget(QLabel(f"<b>A separate test runs in each of the {nc} categories. Which correction across the "
                           "categories fits your conclusion?</b>", wordWrap=True))
        v.addWidget(QLabel("Choose by the conclusion you draw, not by the data: the tests behind one conclusion "
                           "are corrected together.", objectName="muted", wordWrap=True))
        group = QButtonGroup(page)
        self.grouped_desc, cards = {}, {}

        def option(i, title, desc):
            card = QFrame(objectName="optionCard")
            cl = QVBoxLayout(card)
            cl.setContentsMargins(8, 5, 8, 6)
            cl.setSpacing(1)
            b_ = QRadioButton(title)
            f = b_.font()
            f.setBold(True)
            b_.setFont(f)
            b_.setChecked(i == current)
            group.addButton(b_, i)
            cl.addWidget(b_)
            d = QLabel(desc, objectName="muted", wordWrap=True)
            d.setTextFormat(Qt.RichText)
            d.setContentsMargins(22, 0, 0, 0)
            card.mousePressEvent = d.mousePressEvent = lambda _e, btn=b_: btn.setChecked(True)
            cl.addWidget(d)
            v.addWidget(card)
            self.grouped_desc[i], cards[i] = d, card

        def mark(*_):
            for i, card in cards.items():
                card.setProperty("selected", group.checkedId() == i)
                card.style().unpolish(card)
                card.style().polish(card)

        option(0, "No correction across categories",
               f"Each category is its own conclusion: <i>in {a}, {what}</i>; separately, <i>in {b}, …</i> "
               f"Each test keeps its error rate of {pct}.{within}")
        option(1, "Family-wise error rate (Holm-Šídák)",
               f"One conclusion from all categories: <i>{what} in at least one category</i>. The chance of any "
               f"false positive on the graph stays at {pct}. Strictest.")
        option(3, "False discovery rate (Benjamini-Hochberg)",
               f"A list of hits to follow up: <i>the categories in which {what}</i>. On average at most {pct} of "
               "the hits are false. Finds more than Holm-Šídák.")
        v.addSpacing(4)
        v.addWidget(QLabel("<b>Or one model for the whole graph</b>", wordWrap=True))
        option(2, "Two-way ANOVA",
               "One variance pooled over all cells; tests categories, groups and their interaction, then compares "
               "the groups inside each category (as GraphPad Prism does). Needs similar SDs in all cells.")
        group.idToggled.connect(mark)
        if group.checkedId() < 0:
            group.button(0).setChecked(True)
        mark()
        v.addSpacing(6)
        page.note = QLabel(objectName="pipeline", wordWrap=True)
        page.note.setTextFormat(Qt.RichText)
        v.addWidget(page.note)
        v.addStretch(1)
        self.stack.addWidget(page)
        self.pages.append(page)
        page.focus = "grouped"
        self.grouped_page, self.two_way = page, group

    def _choice(self, question, options, note, suggested=None):
        return self._choice_page(question, options, note, suggested)[1]

    def _message(self, title, text, kind="info"):
        page = QWidget()
        v = QVBoxLayout(page)
        v.addWidget(QLabel(f"<b>{'⚠  ' if kind == 'warning' else ''}{title}</b>", wordWrap=True))
        v.addWidget(QLabel(text, wordWrap=True))
        v.addStretch(1)
        self.stack.addWidget(page)
        self.pages.append(page)

    # ---------------------------------------------------------------- the sketch of the graph
    @staticmethod
    def _cells(stats):
        if stats is None or not stats.descriptives or stats.error:
            return []
        grouped = stats.structure == "grouped"
        return [Cell(d.category if grouped else None, str(d.group), d.mean, d.n, d.sd) for d in stats.descriptives]

    def _within(self, s):
        """How the comparisons within one category (or the whole graph) are corrected, from the settings."""
        if self.k <= 2:
            return ""
        if s.get("grouped_analysis") == st.GROUPED_TWO_WAY:
            return st.two_way_method(st.GROUPED_TWO_WAY, s["comparisons"], self.k)
        if s["comparisons"] == st.COMPARE_ALL:
            if s["posthoc_type"] == st.PAIRED_POSTHOC:
                return "paired tests, Šídák"
            return s["posthoc_type"].replace(" (non-parametric)", "")
        return {advice.RM_ANOVA: "Šídák", advice.FRIEDMAN: "Šídák", advice.KRUSKAL: "Dunn"}.get(
            s["anova_type"], "Dunnett's T3")

    def _pairs(self):
        if self.compare is None:
            return self.k * (self.k - 1) // 2 if self.k else 1
        mode = self.compare.checkedId()
        return [self.k * (self.k - 1) // 2, self.k - 1, None][mode]

    def _refresh(self):
        """Redraw the sketch for the page shown and the answers so far, with a caption saying what it shows."""
        if not hasattr(self, "sketch") or not hasattr(self, "ranks"):
            return
        page = self.stack.currentWidget()
        focus = getattr(page, "focus", "summary")
        a = self.answers()
        s, _ = advice.recommend(**a)
        mode = {st.COMPARE_ALL: "all", st.COMPARE_CONTROL: "control"}.get(a["compare"], "selected")
        analysis = "two_way" if a.get("two_way") else ("graph" if a.get("across") else "own")
        fdr = a.get("across") == "fdr"
        superplot = self._superplot() or self.superplot_now
        within = self._within(s)
        warn = {}
        ratio, worst = self._ratio(a["log"])
        if a.get("two_way") and ratio >= advice.SD_RATIO and worst is not None and focus in ("grouped", "summary"):
            warn[worst] = "largest SD"
        if a.get("two_way") and (a["paired"] or a["ranks"]):
            analysis = "own"            # recommend() falls back to separate tests
        self.sketch.show(focus=focus, paired=a["paired"], compare=mode, control=a.get("control"),
                         analysis=analysis, superplot=superplot if focus != "replicates" else a.get("superplot"),
                         ranks=a["ranks"], log=a["log"], warn=warn, family_method=within, fdr=fdr)
        self.sketch_note.setText(self._caption(focus, a, s, analysis, within))
        if page is getattr(self, "grouped_page", None):
            page.note.setText(self._grouped_note(analysis, a))
        if page is getattr(self, "compare_page", None):
            page.note.setText(self._compare_note(mode, within))

    def _false_hit(self, n):
        """Chance of at least one false positive among n independent families, each at alpha."""
        return 1 - (1 - self.alpha) ** n

    def _caption(self, focus, a, s, analysis, within):
        nc = self.n_cat
        m = self._pairs()
        if focus == "replicates":
            u = self.design.units if self.design else 0
            if a.get("superplot"):
                return (f"Colours are experiments. The large dots, the experiment means, are what the test "
                        f"compares: n = {u} per group.")
            return ("Colours are experiments. Treated as independent, every small dot counts as a replicate, "
                    "although dots of one experiment share its day, culture and handling.")
        if focus == "paired":
            return ("Lines link the values of one subject across the groups: the test looks at the changes "
                    "within each subject, so differences between subjects drop out." if a["paired"] else
                    "No links: every value is its own subject, and the groups are compared as independent "
                    "samples.")
        if focus == "values" and a["log"]:
            return ("Fold changes: the axis is logarithmic, so equal ratios are equal distances. Spreads that "
                    "grow with the mean become similar, and the tests compare ratios of geometric means.")
        if focus == "values":
            return ("Ranks: the test compares the order of the values (the lines mark the medians), so a "
                    "single extreme value has little pull." if a["ranks"] else
                    "Means: the bars are the group means; the test compares them relative to the scatter of "
                    "the values.")
        if focus in ("compare", "grouped") or (focus == "summary" and (self.grouped or self.k > 2)):
            if analysis == "two_way":
                return ("The shaded band is the one variance the two-way ANOVA estimates from all cells. "
                        f"Comparisons are made within each category ({within or 'Šídák'}).")
            per = ("the pairs you tick" if m is None else "1 test per category" if m == 1 else
                   f"{m} comparisons per category")
            if self.grouped and analysis == "graph" and a.get("across") == "fdr":
                return (f"The orange box: all comparisons of the {nc} categories"
                        + ("" if m == 1 else ", each first corrected within its category,")
                        + " get Benjamini-Hochberg q-values. Among the hits, the expected share of false ones "
                        f"stays at most {self.alpha:g}.")
            if self.grouped and analysis == "graph" and m == 1:
                return (f"One test per category; the orange box corrects the {nc} tests together (Holm-Šídák): "
                        f"the chance of any false positive on the graph stays at {self.alpha:g}.")
            if self.grouped and analysis == "graph":
                return (f"Each purple box is corrected within ({per}); the orange box then corrects across "
                        f"all {nc} categories (Šídák): the chance of any false positive on the graph stays at "
                        f"{self.alpha:g}.")
            if self.grouped and m == 1:
                return (f"One test per category, each on its own (uncorrected across categories). With {nc} "
                        "categories, a graph without any real effect still shows a false positive somewhere "
                        f"with a chance of up to {self._false_hit(nc):.0%}.")
            if self.grouped:
                return (f"Each dashed box is one family ({per}{', ' + within if within else ''}): corrected "
                        f"within the category only. With {nc} categories, a graph without any real effect still "
                        f"shows a false positive somewhere with a chance of up to "
                        f"{self._false_hit(nc):.0%}.")
            if m is None:
                return "Only the pairs you tick are tested, and corrected for that number."
            return (f"One family: the {m} comparisons are corrected together"
                    + (f" ({within})" if within else "") + f", so the chance of any false positive stays at "
                    f"{self.alpha:g}.")
        return ("The sketch shows your groups and what is compared. Bar heights follow your means; the dots "
                "are only illustrative." if self.fams else
                "Draw a graph with statistics on to see your own groups here.")

    def _compare_note(self, mode, within):
        k = self.k
        m_all, m_ctrl = k * (k - 1) // 2, k - 1
        out = ["Decide this from the question of the experiment, before looking at the results: each extra "
               "comparison makes the correction stricter."]
        if mode == "all":
            out.append(f"All pairs: {m_all} comparisons, corrected together ({within or 'post-hoc test'}). The "
                       "post-hoc test already controls the false positives among them; no further correction "
                       "is needed.")
        elif mode == "control":
            out.append(f"Each vs control: {m_ctrl} comparisons instead of {m_all}, so each has more power. "
                       "Suits a screen of treatments against one reference.")
        else:
            out.append("Only the pairs you planned: fewest comparisons, most power, but only honest if they "
                       "were chosen before seeing the data.")
        if k >= 5 and mode == "all":
            out.append(f"<b>Pay attention:</b> with {k} groups that is many comparisons: consider comparing with "
                       "a control.")
        return "".join(f"<p>{x}</p>" for x in out)

    def _grouped_note(self, analysis, a):
        """What ExPlot will run for the answer chosen, in plain words, and one fact from the data."""
        nc = self.n_cat
        s, _ = advice.recommend(**a)
        if self.k <= 2:
            test = st.TTEST_LABELS.get(s["test_type"], s["test_type"])
        else:
            test = (f"{st.ANOVA_LABELS.get(s['anova_type'], s['anova_type'])} with "
                    + (s["posthoc_type"] if s["comparisons"] == st.COMPARE_ALL else
                       "comparisons with the control" if s["comparisons"] == st.COMPARE_CONTROL else
                       "the pairs you tick"))
        across = a.get("across")
        if analysis == "two_way":
            run = ("One two-way ANOVA for all categories and groups, then the groups are compared inside each "
                   f"category ({self._within(s) or 'Šídák'}).")
            ratio, worst = self._ratio(a["log"])
            fact = (f"Your SDs differ {ratio:.1f}-fold between the cells{' on the log scale' if a['log'] else ''} "
                    f"(largest in '{worst}'): the pooled variance misleads here; separate tests are safer."
                    if ratio >= advice.SD_RATIO else
                    f"Your SDs differ at most {ratio:.1f}-fold between the cells: a pooled variance is reasonable.")
        elif analysis == "graph" and across == "fdr":
            run = (f"{test} in each category; then all p-values of the graph are adjusted by Benjamini-Hochberg "
                   "(shown as q-values" + (", after the correction inside each category" if self.k > 2 else "")
                   + ").")
            fact = "It limits the share of false hits, not the chance of any single one."
        elif analysis == "graph":
            run = (f"{test} in each category; then the p-values are adjusted across the {nc} categories by "
                   + ("Holm-Šídák." if self.k <= 2 else "Šídák, after the correction inside each category."))
            fact = "A real effect in one category needs a smaller p to count."
        else:
            run = f"{test} in each category; no correction across the categories."
            fact = (f"With {nc} categories and no real effect anywhere, {self._false_hit(nc):.0%} of such graphs "
                    "still show at least one significant category by chance.")
        return f"<b>ExPlot will run:</b> {run}<br><span style='font-size:11px'>{fact}</span>"

    def _superplot(self):
        return self.replicates is not None and self.replicates.checkedId() == 0

    def _n(self):
        """Values per group the tests will use: (smallest, largest)."""
        if self._superplot() or self.superplot_now:
            u = self.design.units if self.design else min((min(f.n) for f in self.fams), default=0)
            return u, u
        ns = [n for f in self.fams for n in f.n]
        return (min(ns), max(ns)) if ns else (0, 0)

    def _skewed(self):
        lo, _ = self._n()
        return bool(self.fams) and not self._superplot() and lo >= advice.SHAPE_N and \
            sum(f.skewed for f in self.fams) * 2 > len(self.fams)

    def _prepare_values(self):
        """The values page depends on the answers before it (a SuperPlot tests a few means)."""
        lo, hi = self._n()
        skewed = self._skewed()
        mult = self.spread is not None and self.spread.multiplicative
        # the data's suggestion: means (Welch allows an SD that grows with the mean), ranks for clearly
        # skewed groups; fold changes depend on the question, so they are explained, never suggested
        judged = bool(self.fams) and (mult or skewed or lo >= advice.SHAPE_N)
        suggest = 1 if skewed and not mult else 0
        if not getattr(self, "_values_set", False):     # first visit: start from the data
            if self._log_now and self.ranks.button(2).isEnabled():
                want = 2
            elif judged:
                want = suggest
            else:
                want = 1 if self._ranks_now and lo >= advice.SHAPE_N else 0
            self.ranks.button(want).setChecked(True)
            self._values_set = True
        # the data only decide here when the groups are clearly skewed (ranks); otherwise means are marked
        # as what they are, the usual choice, not as something the data asked for
        for i in (0, 1, 2):
            b = self.ranks.button(i)
            mark = (self.SUGGESTED if judged and i == suggest == 1 else
                    self.USUAL if i == 0 and not (judged and suggest == 1) else "")
            b.setText(b.text().replace(self.SUGGESTED, "").replace(self.USUAL, "") + mark)
        out = ["<b>Means</b> (mean ± SD on the graph, Welch's tests) are the usual choice and fit most data, "
               "including values whose SD grows with the mean: Welch's tests allow unequal SDs. Results are "
               "differences in the unit of the measurement.",
               "<b>Fold changes</b> when the question is \u201cby how many fold?\u201d: induction relative to a "
               "control (reporter assays, expression), concentrations or titers over several orders of "
               "magnitude, or when you report the result as \u201c3.2-fold (95 % CI 2.1–4.8)\u201d. The tests "
               "then compare logarithms; results are ratios of geometric means (1 = no change). Decide it "
               "from the question before you look at the p-values. Values must be above 0.",
               "<b>Ranks</b> make the fewest assumptions but have little power with small groups."]
        if not self.fams:
            out.append("Draw a bar, box, violin or scatter dot graph with statistics on to see what ExPlot finds "
                       "in your data.")
        else:
            what = "experiment means" if (self._superplot() or self.superplot_now) else "values"
            facts = [f"Your data: {lo}–{hi} {what} per group." if lo != hi else f"Your data: {lo} {what} per group."]
            sp = self.spread
            if mult:
                facts.append(f"{sp.describe()[0].upper() + sp.describe()[1:]}. Means with Welch's tests are "
                             "fine; if you report fold changes, compare them as fold changes.")
            elif sp is not None and sp.additive:
                facts.append(f"The SD stays about the same while the means span {sp.span:.1f}-fold: differences "
                             "(means) suit them.")
            if not self.positive:
                facts.append("Some values are 0 or below, so a log scale is not possible.")
            if skewed:
                facts.append("Most groups look clearly skewed (mean and median far apart): ranks suit them "
                             "better" + (", or fold changes if effects multiply." if self.positive else "."))
            elif lo >= advice.SHAPE_N and not mult:
                facts.append("The groups look roughly symmetric: means are a good choice.")
            elif not mult and (sp is None or not sp.additive):
                facts.append("Too few values per group to judge their shape; choose by what you measured.")
            out.append(" ".join(facts))
        self.ranks_page.note.setText("".join(f"<p>{x}</p>" for x in out))

    def _warnings(self, a):
        """What speaks against the chosen combination, from the data."""
        out = []
        lo, _ = self._n()
        paired, ranks = a["paired"], a["ranks"]
        if self.design is not None and self.design.kind == "replicate" and not self.superplot_now \
                and not a.get("superplot"):
            out.append(f"Every value is tested as an independent replicate although they come from "
                       f"{self.design.units} experiments: p-values will be far too small.")
        if ranks and self.k == 2 and lo and not paired:
            ns = [f.n for f in self.fams if len(f.n) == 2]
            worst = max((advice.min_p_mann_whitney(*n) for n in ns), default=0)
            if worst > self.alpha:
                out.append(f"With {lo} values per group, the Mann-Whitney test cannot give p ≤ {self.alpha:g} "
                           f"(smallest possible p = {worst:.3g}). Choose means.")
        if ranks and paired and self.k == 2 and lo and advice.min_p_wilcoxon(lo) > self.alpha:
            out.append(f"With {lo} pairs, the Wilcoxon signed-rank test cannot give p ≤ {self.alpha:g} "
                       f"(smallest possible p = {advice.min_p_wilcoxon(lo):.3g}). Choose means.")
        if ranks and self.k > 2 and lo and lo < 5:
            out.append(f"With {lo} values per group, rank tests have very little power.")
        if paired and self.fams and not (self.design and self.design.kind == "subject") and not a.get("superplot"):
            if any(len(set(f.n)) > 1 for f in self.fams):
                out.append("The groups have different numbers of values, so they cannot be paired by order: "
                           "choose the column that names the subjects as Replicate (Format › Data).")
            else:
                out.append("No column names the subjects, so the values are paired by their order (the 1st value "
                           "of each group with the 1st of the others). If a column names them, choose it as "
                           "Replicate (Format › Data).")
        if not ranks and not a.get("log") and self._skewed():
            out.append("Most groups look clearly skewed: rank-based tests may suit them better.")
        sp = self.spread
        if a.get("log") and sp is not None and sp.additive:
            out.append(f"The SD does not grow with the mean (CV {sp.cv_low:.0f}–{sp.cv_high:.0f} %): on a log scale "
                       "the groups with low values get the larger spread. Use fold changes only if effects "
                       "multiply by nature.")
        if not a.get("log") and not ranks and sp is not None and sp.multiplicative:
            if a.get("two_way"):
                out.append(f"In your data {sp.describe()}: the two-way ANOVA pools one variance for all cells. "
                           "Separate tests per category, or fold changes (log scale) if you report fold "
                           "changes, avoid that.")
        if a.get("two_way") and self._ratio(a.get("log"))[0] >= advice.SD_RATIO:
            out.append(f"The SDs differ {self._ratio(a.get('log'))[0]:.1f}-fold between the cells"
                       f"{' on the log scale' if a.get('log') else ''}: the two-way ANOVA pools them "
                       "into one variance.")
        if a.get("two_way") and (paired or ranks):
            out.append("A two-way ANOVA here needs independent values compared by means, so separate tests "
                       "per category are used instead.")
        return out

    # ---------------------------------------------------------------- navigation
    def _show(self, i):
        self.stack.setCurrentIndex(i)
        page = self.pages[i]
        last = i == len(self.pages) - 1
        self.step.setText(f"Step {i + 1} of {len(self.pages)}" if not last or len(self.pages) == 1 else "Summary")
        self.back.setEnabled(i > 0)
        self.next.setText("Apply" if last else "Next")
        self.skip.setVisible(not last and len(self.pages) > 1)
        self._prepare(page)
        if last and hasattr(self, "summary"):
            self._summarise()
        self._refresh()

    def _skip(self):
        for page in self.pages[self.stack.currentIndex() + 1:]:
            self._prepare(page)
        self._show(len(self.pages) - 1)

    def _ratio(self, log):
        """Largest / smallest SD over all cells on the original or the log scale, and the category of the
        largest. Log SDs come from the geometric SD when the tests ran on logs, else from the CV
        (sqrt(log(1 + CV²)), exact for log-normal values)."""
        sds = []
        for d in self.desc:
            if log:
                if np.isfinite(d.geo_sd) and d.geo_sd > 1:
                    v = math.log(d.geo_sd)
                elif d.mean and d.mean > 0 and np.isfinite(d.sd):
                    v = math.sqrt(math.log1p((d.sd / d.mean) ** 2))
                else:
                    continue
            else:
                v = d.sd
            if v is not None and np.isfinite(v) and v > 0:
                sds.append((v, d.category if self.grouped else d.group))
        if len(sds) < 2:
            return 1.0, None
        hi, lo = max(sds), min(sds)
        return hi[0] / lo[0], hi[1]

    def _prepare(self, page):
        """Set a page's suggested answer from the answers before it, once (the first time it is reached)."""
        if page is getattr(self, "grouped_page", None) and not getattr(self, "_grouped_set", False):
            log = self.ranks.checkedId() == 2
            unequal = self._ratio(log)[0] >= advice.SD_RATIO
            if self.two_way.checkedId() == 2 and unequal:
                self.two_way.button(0).setChecked(True)
            if unequal:
                ratio, worst = self._ratio(log)
                self.grouped_desc[2].setText(
                    self.grouped_desc[2].text() + f" <span style='color:#d9653b'>Your SDs differ "
                    f"{ratio:.0f}-fold between the cells (largest in {worst}): not advisable here.</span>")
            self._grouped_set = True
        if page is getattr(self, "paired_page", None) and self._superplot() and self.design.in_every_group \
                and not getattr(self, "_paired_set", False):
            self.paired.button(1).setChecked(True)      # each experiment has every condition: pair by it
            b = self.paired.button(1)
            if self.SUGGESTED not in b.text():
                b.setText(b.text() + self.SUGGESTED)
            self._paired_set = True
            page.note.setText(f"Each of the {self.design.units} experiments has every condition, so their means "
                              f"can be paired by '{self.design.column}' (recommended for SuperPlots: it removes "
                              "the day-to-day differences between experiments).")
        if page is getattr(self, "ranks_page", None):
            self._prepare_values()

    def _go(self, d):
        i = self.stack.currentIndex()
        if d > 0 and i == len(self.pages) - 1:
            self.accept()
            return
        self._show(max(0, min(len(self.pages) - 1, i + d)))

    def answers(self):
        compare = st.COMPARE_ALL
        control = None
        if self.compare is not None:
            compare = st.COMPARE_OPTIONS[self.compare.checkedId()]
            if compare == st.COMPARE_CONTROL:
                control = self.control.currentText()
        return dict(paired=self.paired.checkedId() == 1, ranks=self.ranks.checkedId() == 1,
                    log=self.ranks.checkedId() == 2, k=max(self.k, 2),
                    compare=compare, control=control,
                    two_way=None if self.two_way is None else self.two_way.checkedId() == 2,
                    across=False if self.two_way is None else {1: True, 3: "fdr"}.get(self.two_way.checkedId(),
                                                                                       False),
                    design=self.design, superplot=self._superplot())

    def _summarise(self):
        a = self.answers()
        s, why = advice.recommend(**a)
        self.result_settings = s
        tests = []
        if self.k == 0:                     # groups not known yet (no graph drawn)
            tests = [f"2 groups: {st.TTEST_LABELS.get(s['test_type'], s['test_type'])}",
                     f"3 or more: {st.ANOVA_LABELS.get(s['anova_type'], s['anova_type'])} then "
                     + s["posthoc_type"]]
        elif self.k <= 2:
            tests.append(st.TTEST_LABELS.get(s["test_type"], s["test_type"]))
        else:
            tests.append(st.ANOVA_LABELS.get(s["anova_type"], s["anova_type"]))
            if s["comparisons"] == st.COMPARE_ALL:
                tests.append("then " + s["posthoc_type"].replace("Scheffe's", "Scheffé's"))
            elif s["comparisons"] == st.COMPARE_CONTROL:
                tests.append(f"then each group vs '{s.get('control')}'")
            else:
                tests.append("then the pairs you tick")
        if s.get("grouped_analysis") == st.GROUPED_TWO_WAY:
            tests = ["Two-way ANOVA, then Šídák comparisons within each category"]
        elif s.get("grouped_analysis") == st.GROUPED_SEPARATE_HOLM:
            tests.append("in each category; family-wise error rate across the categories (Holm-Šídák)")
        elif s.get("grouped_analysis") == st.GROUPED_SEPARATE_FDR:
            tests.append("in each category; false discovery rate across the categories (Benjamini-Hochberg)")
        elif s.get("grouped_analysis"):
            tests.append("in each category; no correction across the categories")
        if s.get("log_scale"):
            tests.append("on a log scale (fold changes)")
        if s.get("kind"):
            tests.insert(0, "SuperPlot of the experiment means:")
        warn = self._warnings(a)
        changes = []
        if s.get("kind"):
            changes.append(f"graph type {s['kind']}")
        if s.get("replicate"):
            changes.append(f"Replicate column '{s['replicate']}'")
        self.summary.setText(
            f"<p style='font-size:14px'><b>{' '.join(tests) if s.get('kind') else ', '.join(tests)}</b></p>"
            + "".join(f"<p>{w}</p>" for w in why)
            + "".join(f"<p style='color:#B26B00'>⚠ {w}</p>" for w in warn)
            + (f"<p>Also sets: {', '.join(changes)} (Format › Data).</p>" if changes else "")
            + "<p style='color:gray'>The choice is shown in Format › Statistics, where you can still change "
              "it. The Results panel then says if anything in the data speaks against it.</p>")


class MethodsDialog(QDialog):
    def __init__(self, text, versions, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Methods and citation")
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Methods text for the current graph (edit as you like before pasting):",
                             wordWrap=True))
        self.edit = QPlainTextEdit(text)
        lay.addWidget(self.edit, 1)
        lay.addWidget(QLabel("Software versions: " + ", ".join(f"{k} {v}" for k, v in versions.items()),
                             objectName="muted", wordWrap=True))
        row = QHBoxLayout()
        copy = QPushButton("Copy text")
        copy.clicked.connect(lambda: QApplication.clipboard().setText(self.edit.toPlainText()))
        row.addWidget(copy)
        row.addStretch(1)
        close = QPushButton("Close")
        close.clicked.connect(self.reject)
        row.addWidget(close)
        lay.addLayout(row)
        self.resize(640, 380)
