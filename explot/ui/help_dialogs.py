"""Help: a guide to choosing statistical tests, and the methods / citation text for the current graph."""

from PySide6.QtWidgets import (
    QApplication, QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QPlainTextEdit, QPushButton, QTabWidget,
    QTextBrowser, QVBoxLayout,
)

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
<tr><td>Estimation</td><td>bootstrap CI of the difference, permutation p</td><td>–</td><td>–</td><td>–</td><td>–</td><td>–</td><td>bootstrap CI</td></tr>
</table>
<p>Every type has the plot size, fonts, colours, legend, axis labels and figures. Log scales: Y on
bar, box, violin, scatter dot, XY and histogram graphs; X on XY graphs.</p>""",
    "Choosing a test": """
<h3>Which test?</h3>
<table cellpadding="4">
<tr><th align="left">Your data</th><th align="left">Normal-ish values</th><th align="left">Ranks (no normality)</th></tr>
<tr><td>2 independent groups</td><td>Welch's t-test</td><td>Mann-Whitney U</td></tr>
<tr><td>2 paired measurements (same animal, donor, experiment)</td><td>Paired t-test</td><td>Wilcoxon signed-rank</td></tr>
<tr><td>3+ independent groups</td><td>Welch's ANOVA + Games-Howell<br>(or one-way ANOVA + Tukey;<br>vs a control: Dunnett)</td><td>Kruskal-Wallis + Dunn</td></tr>
<tr><td>3+ repeated measurements</td><td>Repeated measures ANOVA<br>+ paired tests (Šídák)</td><td>Friedman + Conover / Nemenyi</td></tr>
<tr><td>Two factors (category × group)</td><td colspan="2">Two-way ANOVA + Šídák, or separate tests per category</td></tr>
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
<li><b>Games-Howell</b>: all pairs, unequal variances (goes with Welch's ANOVA).</li>
<li><b>Tamhane's T2</b>: conservative, unequal variances.</li>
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
Gehan-Breslow-Wilcoxon weighs early differences more. The hazard ratio (Mantel–Haenszel) says how many times higher the event rate is in one group; it assumes the
ratio stays the same over time (curves that cross break this).</p>
<h3>Estimation plots</h3>
<p>The difference to the control with its bootstrap confidence interval (Ho et al. 2019): shows how large an
effect is, not only whether p &lt; 0.05.</p>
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
