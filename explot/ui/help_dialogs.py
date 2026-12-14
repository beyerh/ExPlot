"""Help: a guide to choosing statistical tests, and the methods / citation text for the current graph."""

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QApplication, QButtonGroup, QComboBox, QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QPlainTextEdit,
    QPushButton, QRadioButton, QStackedWidget, QTabWidget, QTextBrowser, QVBoxLayout, QWidget,
)

from .. import advice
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
category (Šídák). <b>Separate tests per category</b> run a test in each category and correct across
categories (Holm-Šídák).</p>""",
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
    SUGGESTED = "   ← suggested by your data"

    def __init__(self, parent, stats, settings, groups, data=None):
        """data: {"df", "x", "value", "hue", "replicate"} of the graph, to look at the other columns."""
        super().__init__(parent)
        self.setWindowTitle("Which test?")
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
        self.ratio = advice.all_cells(stats).sd_ratio if self.grouped else 1.0

        lay = QVBoxLayout(self)
        self.step = QLabel(objectName="muted")
        lay.addWidget(self.step)
        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)
        self.pages = []
        self.replicates = self.compare = self.two_way = None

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
            else:
                self._message(f"Your values come from {dz.units} experiments ('{dz.column}')",
                              dz.describe() + " The tests below treat every value as independent, which makes "
                              "p-values far too small. Average the values of each experiment first (one value "
                              "per experiment and group) and test those.", "warning")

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

        # 3. grouped data
        if self.grouped:
            two_now = s["grouped_analysis"] == st.GROUPED_TWO_WAY
            unequal = self.ratio >= advice.SD_RATIO
            facts = (f"In your data the SDs differ {self.ratio:.1f}-fold between the cells: the two-way ANOVA "
                     "would pool very different variances, so separate tests are safer here." if unequal else
                     f"In your data the SDs differ at most {self.ratio:.1f}-fold between the cells: both choices "
                     "are fair. The two-way ANOVA gives more power and also tests the interaction.")
            self.two_way = self._choice(
                "Your data have categories (X) and groups within them. How should they be analysed?",
                [("Separately in each category",
                  unequal or not two_now),
                 ("One two-way ANOVA with Šídák comparisons within each category (as GraphPad Prism does)",
                  two_now and not unequal)],
                "Separate tests use each category's own variance. The two-way ANOVA pools the variance of all "
                "cells, assumes it is the same everywhere, and needs independent values (no repeated "
                "measures). " + facts, suggested=0 if unequal else None)

        # 4. values
        ranks_now = (s["test_type"] in (advice.MANN_WHITNEY, advice.WILCOXON)) if self.k == 2 else (
            s["anova_type"] in st.NONPARAMETRIC_OMNIBUS)
        self.ranks_page, self.ranks = self._choice_page(
            "How should the values be compared?",
            [("By their means (t-test, ANOVA): values roughly symmetric, without extreme outliers", True),
             ("By ranks (non-parametric): skewed values, outliers, or scores and ranks", False)],
            "")
        self._ranks_now = ranks_now

        # 5. summary
        page = QWidget()
        v = QVBoxLayout(page)
        v.addWidget(QLabel("<b>ExPlot will use</b>"))
        self.summary = QLabel(wordWrap=True)
        self.summary.setTextFormat(Qt.RichText)
        v.addWidget(self.summary)
        v.addStretch(1)
        self.stack.addWidget(page)
        self.pages.append(page)
        self._buttons(lay)
        self._show(0)
        self.resize(640, 460)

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
        row.addWidget(cancel)
        if not only_close:
            row.addWidget(self.back)
            row.addWidget(self.next)
            self.next.setDefault(True)
        else:
            self.back.hide()
            self.next.hide()
        lay.addLayout(row)

    def _choice_page(self, question, options, note, suggested=None):
        page = QWidget()
        v = QVBoxLayout(page)
        v.addWidget(QLabel(f"<b>{question}</b>", wordWrap=True))
        group = QButtonGroup(page)
        for i, (text, checked) in enumerate(options):
            b = QRadioButton(text + (self.SUGGESTED if i == suggested else ""))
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

    # ---------------------------------------------------------------- what the data say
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
        if not getattr(self, "_values_set", False):     # first visit: start from the data
            want = 1 if skewed else (1 if self._ranks_now and lo >= advice.SHAPE_N else 0)
            self.ranks.button(want).setChecked(True)
            self._values_set = True
        for i in (0, 1):
            b = self.ranks.button(i)
            # mark only what the data can judge: too few values say nothing about the shape
            judged = bool(self.fams) and (skewed or lo >= advice.SHAPE_N)
            b.setText(b.text().replace(self.SUGGESTED, "") + (self.SUGGESTED if judged and i == int(skewed)
                                                               else ""))
        out = ["Tests of means are robust to moderate departures from normality, especially with similar "
               "group sizes. Rank tests make fewer assumptions but have little power with small groups."]
        if not self.fams:
            out.append("Draw a bar, box, violin or scatter dot graph with statistics on to see what ExPlot finds "
                       "in your data.")
        else:
            what = "experiment means" if (self._superplot() or self.superplot_now) else "values"
            out.append(f"Your data: {lo}–{hi} {what} per group." if lo != hi else f"Your data: {lo} {what} per group.")
            if skewed:
                out.append("Most groups look clearly skewed (mean and median far apart): ranks suit them better.")
            elif lo >= advice.SHAPE_N:
                out.append("The groups look roughly symmetric: means are a good choice.")
            else:
                out.append("Too few values per group to judge their shape; means are the usual choice.")
        self.ranks_page.note.setText(" ".join(out))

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
        if not ranks and self._skewed():
            out.append("Most groups look clearly skewed: rank-based tests or a log scale may suit them better.")
        if a.get("two_way") and self.ratio >= advice.SD_RATIO:
            out.append(f"The SDs differ {self.ratio:.1f}-fold between the cells: the two-way ANOVA pools them "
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
        if last and hasattr(self, "summary"):
            self._summarise()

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
        return dict(paired=self.paired.checkedId() == 1, ranks=self.ranks.checkedId() == 1, k=max(self.k, 2),
                    compare=compare, control=control,
                    two_way=None if self.two_way is None else self.two_way.checkedId() == 1,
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
            tests.append("in each category, corrected across categories")
        elif s.get("grouped_analysis"):
            tests.append("in each category, each category on its own")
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
