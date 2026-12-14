"""
Statistical analysis module for ExPlot.

Single source of truth for all statistics: ``calculate_statistics()`` runs every
test exactly once and returns a :class:`StatsResult`.  The plot annotations and
the Statistical Details window both read from that object, so the symbols on
the graph and the numbers in the details window can never disagree.

No GUI code lives here.
"""

import functools
import itertools
import math
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
import scipy.stats as stats
import scikit_posthocs as sp


# ----------------------------------------------------------------------------
# Test options (the strings are stored in preferences / project files)
# ----------------------------------------------------------------------------

RATIO_PAIRED = "Ratio paired t-test (log scale)"
TTEST_OPTIONS = [
    "Student's t-test (unpaired, equal variances)",
    "Welch's t-test (unpaired, unequal variances)",
    "Paired t-test",
    RATIO_PAIRED,
    "Mann-Whitney U test (non-parametric)",
    "Wilcoxon signed-rank test (non-parametric)",
]
ALTERNATIVE_OPTIONS = ["two-sided", "less", "greater"]
ANOVA_OPTIONS = [
    "One-way ANOVA",
    "Welch's ANOVA",
    "Repeated measures ANOVA",
    "Kruskal-Wallis H test (non-parametric)",
    "Friedman test (non-parametric)",
]
POSTHOC_OPTIONS = [
    "Tukey's HSD",
    "Dunnett's T3",
    "Games-Howell",
    "Tamhane's T2",
    "Scheffe's test",
    "Dunn's test",
    "Conover's test (non-parametric)",
    "Nemenyi test (non-parametric)",
    "Paired tests, Šídák (repeated measures)",
]
PAIRED_POSTHOC = "Paired tests, Šídák (repeated measures)"

GROUPED_TWO_WAY = "Two-way ANOVA + multiple comparisons (chosen by Compare)"
LEGACY_OPTIONS = {"Two-way ANOVA + Šídák multiple comparisons": GROUPED_TWO_WAY,      # names in older projects
                  "Two-way ANOVA + multiple comparisons (Tukey, Dunnett or Šídák)": GROUPED_TWO_WAY}


def two_way_method(grouped_analysis, compare, n_groups):
    """The multiple-comparison method that follows a two-way ANOVA, as calculate_statistics picks it."""
    if grouped_analysis == GROUPED_TWO_WAY_RM:
        return "Šídák"
    if n_groups >= 3 and compare == COMPARE_ALL:
        return "Tukey"
    if n_groups >= 3 and compare == COMPARE_CONTROL:
        return "Dunnett"
    return "Šídák"
GROUPED_TWO_WAY_RM = "Two-way repeated measures ANOVA (subjects = Replicate) + Šídák"
# two groups: Holm-Šídák over the categories; 3+ groups: post-hoc within, then Šídák over the categories
GROUPED_SEPARATE_HOLM = "Separate tests per category, corrected across categories"
LEGACY_OPTIONS["Separate tests per category (Holm-Šídák across categories)"] = GROUPED_SEPARATE_HOLM   # until 1.0b3
# the default: each category is its own family (post-hoc tests still correct within it), as Prism's
# recommended "one family per row"; correcting across categories suits screens of many categories
GROUPED_SEPARATE_RAW = "Separate tests per category, each category on its own"
LEGACY_OPTIONS["Separate tests per category (uncorrected)"] = GROUPED_SEPARATE_RAW   # until 1.0b3
# a screen of many categories: the false discovery rate (Benjamini-Hochberg) over all comparisons of the graph,
# as Prism recommends for multiple t tests; fewer false positives than uncorrected, more power than Holm-Šídák
GROUPED_SEPARATE_FDR = "Separate tests per category, false discovery rate across categories"
GROUPED_ACROSS = (GROUPED_SEPARATE_HOLM, GROUPED_SEPARATE_FDR)
GROUPED_OPTIONS = [GROUPED_SEPARATE_RAW, GROUPED_SEPARATE_HOLM, GROUPED_SEPARATE_FDR, GROUPED_TWO_WAY,
                   GROUPED_TWO_WAY_RM]
NO_SUBJECT = "None (match by row order)"

# Which comparisons follow an ANOVA (as in GraphPad Prism's "Multiple comparisons" tab)
COMPARE_ALL = "All pairs"
COMPARE_CONTROL = "Each vs control"
COMPARE_SELECTED = "Selected pairs"
COMPARE_VALUE = "Each vs a fixed value"          # one-sample tests, e.g. against 100 % after "% of control"
COMPARE_OPTIONS = [COMPARE_ALL, COMPARE_CONTROL, COMPARE_SELECTED, COMPARE_VALUE]
ONE_SAMPLE_AUTO = "Automatic: ratio t-test for % of control and fold change, else one-sample t-test"
RATIO_ONE_SAMPLE = "Ratio t-test (log scale, for fold changes)"
ONE_SAMPLE_TESTS = [ONE_SAMPLE_AUTO, "One-sample t-test", RATIO_ONE_SAMPLE,
                    "Wilcoxon signed-rank test (non-parametric)"]

PAIRED_TWO_SAMPLE = {"Paired t-test", RATIO_PAIRED, "Wilcoxon signed-rank test (non-parametric)"}
REPEATED_OMNIBUS = {"Repeated measures ANOVA", "Friedman test (non-parametric)"}
NONPARAMETRIC_OMNIBUS = {"Kruskal-Wallis H test (non-parametric)", "Friedman test (non-parametric)"}
NONPARAMETRIC_POSTHOC = {"Dunn's test", "Conover's test (non-parametric)", "Nemenyi test (non-parametric)"}
# after a Friedman test these use the ranks within each subject (Dunn: the Friedman rank sums, as Prism)
BLOCKED_POSTHOC = {"Conover's test (non-parametric)", "Nemenyi test (non-parametric)", "Dunn's test"}

TTEST_LABELS = {
    "Student's t-test (unpaired, equal variances)": "Student's t-test (unpaired, equal variances)",
    "Welch's t-test (unpaired, unequal variances)": "Welch's t-test (unpaired, unequal variances)",
    "Paired t-test": "Paired t-test",
    RATIO_PAIRED: "Ratio paired t-test",
    "Mann-Whitney U test (non-parametric)": "Mann-Whitney U test",
    "Wilcoxon signed-rank test (non-parametric)": "Wilcoxon signed-rank test",
}
ANOVA_LABELS = {
    "One-way ANOVA": "Ordinary one-way ANOVA",
    "Welch's ANOVA": "Welch's ANOVA",
    "Repeated measures ANOVA": "Repeated measures one-way ANOVA (Greenhouse-Geisser corrected)",
    "Kruskal-Wallis H test (non-parametric)": "Kruskal-Wallis test",
    "Friedman test (non-parametric)": "Friedman test",
}

FAMILY_GRAPH = "One family for the graph"
FAMILY_CATEGORY = "One family per category (Prism's recommendation)"
FAMILY_OPTIONS = [FAMILY_GRAPH, FAMILY_CATEGORY]      # two-way ANOVA: which comparisons are corrected together

ZEROS_WILCOXON = "Ignore them (Wilcoxon)"
ZEROS_PRATT = "Include them in the ranking (Pratt)"
ZERO_OPTIONS = [ZEROS_WILCOXON, ZEROS_PRATT]


DEFAULT_SETTINGS = {
    'alpha_level': 0.05,
    'test_type': "Welch's t-test (unpaired, unequal variances)",
    'alternative': "two-sided",
    'anova_type': "Welch's ANOVA",
    'posthoc_type': "Dunnett's T3",
    'grouped_analysis': GROUPED_SEPARATE_RAW,
    'subject_col': None,
    'comparisons': COMPARE_ALL,
    'control': None,          # group (label) for COMPARE_CONTROL
    'pairs': [],              # [[label1, label2], ...] for COMPARE_SELECTED
    'wilcoxon_zeros': ZEROS_WILCOXON,   # zero differences in Wilcoxon signed-rank tests
    'two_way_family': FAMILY_GRAPH,     # two-way ANOVA comparisons: corrected over the graph or per category
    'log_scale': False,       # test the logarithms: effects are ratios (fold changes) of geometric means
}

# location differences that become ratios on a log scale (rank differences do not change)
LOG_RATIO_NAMES = {
    "Mean diff": "Ratio of geometric means",
    "Mean of differences": "Geometric mean of ratios",
    "Hodges-Lehmann difference": "Hodges-Lehmann ratio",
    "Hodges-Lehmann median of differences": "Hodges-Lehmann median of ratios",
    "Median diff": "Median of ratios",
}


def ci_label(alpha):
    """'95% CI' for alpha 0.05; the CIs follow the significance level so that they agree with the p-values."""
    lev = 100 * (1 - alpha)
    return f"{lev:.0f}% CI" if abs(lev - round(lev)) < 1e-9 else f"{lev:g}% CI"


def _per_category(res):
    return res.settings.get('two_way_family') == FAMILY_CATEGORY


class StatsError(Exception):
    """A test could not be run on the given data (reported, never hidden)."""


# ----------------------------------------------------------------------------
# Significance symbols (one canonical definition)
# ----------------------------------------------------------------------------

STAR_LEVELS = [(0.0001, '****'), (0.001, '***'), (0.01, '**'), (0.05, '*')]


def get_significance_thresholds(alpha=0.05):
    """(threshold, symbol) pairs from most to least significant.

    The GraphPad Prism levels, whatever alpha is: **** p <= 0.0001, *** p <= 0.001, ** p <= 0.01,
    * p <= 0.05; anything above alpha is "ns". A smaller alpha ends the list there (alpha = 0.01: ** is the
    weakest symbol); a larger one widens * up to alpha.
    """
    rows = [r for r in STAR_LEVELS if r[0] < alpha]
    if alpha > STAR_LEVELS[-1][0]:
        rows[-1] = (alpha, '*')
    else:
        rows.append((alpha, STAR_LEVELS[len(rows)][1]))
    return rows


def pval_to_annotation(p_val, alpha=0.05):
    """Convert a p-value to its significance symbol (ns, *, **, ***, ****)."""
    if p_val is None or not np.isfinite(p_val):
        return "n/a"
    for threshold, symbol in get_significance_thresholds(alpha):
        if p_val <= threshold:
            return symbol
    return "ns"


def get_statannotations_format(alpha=0.05):
    """``pvalue_format`` for statannotations' ``Annotator.configure()``."""
    return {
        'text_format': 'star',
        'pvalue_thresholds': list(get_significance_thresholds(alpha)) + [(1, 'ns')],
    }


def significance_table(alpha=0.05):
    """Rows (symbol, rule) of the asterisk lookup table."""
    rows = [(symbol, f"p ≤ {threshold:.5g}") for threshold, symbol in get_significance_thresholds(alpha)]
    rows.append(("ns", f"p > {alpha:.5g}"))
    return rows


def format_significance_legend(alpha=0.05):
    lines = ["Significance levels:"]
    lines += [f"  {symbol:<5} {rule}" for symbol, rule in significance_table(alpha)]
    return "\n".join(lines) + "\n"


def make_stat_key(*args):
    """Order-independent key for a comparison: (g1, g2) or (category, g1, g2)."""
    if len(args) == 2:
        return tuple(sorted(str(a) for a in args))
    if len(args) == 3:
        return (args[0],) + tuple(sorted(str(a) for a in args[1:]))
    return args


def format_p(p):
    """Format a p-value for display (exact value, scientific notation when small)."""
    if p is None or not np.isfinite(p):
        return "n/a"
    if p == 0:
        return "<1e-300"
    if p < 1e-4:
        return f"{p:.2e}"
    return f"{p:.4f}"


def _fmt(x, digits=4):
    if x is None:
        return "—"
    try:
        if np.isnan(x):
            return "—"
        if np.isinf(x):
            return "∞" if x > 0 else "−∞"
    except TypeError:
        return str(x)
    if float(x).is_integer() and abs(x) < 1e6:
        return str(int(x))
    return f"{x:.{digits}g}"


# ----------------------------------------------------------------------------
# Result objects
# ----------------------------------------------------------------------------

NAN = float('nan')


@dataclass
class Comparison:
    category: object
    group1: object
    group2: object
    test: str
    p_value: float = NAN
    significance: str = "n/a"
    adjustment: str = "none"
    p_unadjusted: float = NAN
    statistic_name: str = ""
    statistic: float = NAN
    df: float = NAN
    difference_name: str = ""
    difference: float = NAN
    ci_low: float = NAN
    ci_high: float = NAN
    effect_size_name: str = ""
    effect_size: float = NAN
    n1: int = 0
    n2: int = 0
    error: str = ""
    note: str = ""          # shown once among the result's notes (e.g. a CI that cannot be computed)


@dataclass
class OmnibusTest:
    category: object
    test: str
    statistic_name: str = ""
    statistic: float = NAN
    df1: float = NAN
    df2: float = NAN
    p_value: float = NAN
    significance: str = "n/a"
    n_groups: int = 0
    n_total: int = 0
    extra: dict = field(default_factory=dict)
    error: str = ""


@dataclass
class Descriptive:
    category: object
    group: object
    n: int
    mean: float
    sd: float
    sem: float
    median: float
    minimum: float
    maximum: float
    geo_mean: float = NAN       # log scale only: geometric mean and geometric SD (a factor)
    geo_sd: float = NAN


def _provenance():
    from .. import provenance
    return provenance


@dataclass
class StatsResult:
    x_col: str
    value_col: str
    hue_col: object
    alpha: float
    settings: dict
    value_label: str = ""
    x_label: str = ""
    hue_label: str = ""
    labels: dict = field(default_factory=dict)
    structure: str = ""  # 'ungrouped' | 'grouped'
    comparisons: list = field(default_factory=list)
    omnibus: list = field(default_factory=list)
    descriptives: list = field(default_factory=list)
    notes: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    error: str = ""
    family_question: bool = False   # 3+ groups tested per category: the app asks how to define the family
    log_scale: bool = False         # the tests compared logarithms; differences are ratios

    # --- lookup -----------------------------------------------------------
    def label(self, value):
        if value is None:
            return ""
        try:
            return str(self.labels.get(value, value))
        except TypeError:
            return str(value)

    @property
    def has_results(self):
        return bool(self.comparisons or self.omnibus)

    @property
    def tests_run(self):
        seen = []
        for t in [o.test for o in self.omnibus] + [c.test for c in self.comparisons]:
            if t not in seen:
                seen.append(t)
        return seen

    def get_comparison(self, group1, group2, category=None):
        for c in self.comparisons:
            if self.structure == 'grouped' and not _same(c.category, category):
                continue
            if (_same(c.group1, group1) and _same(c.group2, group2)) or \
               (_same(c.group1, group2) and _same(c.group2, group1)):
                return c
        return None

    def get_p(self, group1, group2, category=None):
        c = self.get_comparison(group1, group2, category)
        return c.p_value if c is not None else None

    # --- tables -----------------------------------------------------------
    def to_tables(self):
        """All results as labelled DataFrames (full precision), for export."""
        grouped = self.structure == 'grouped'
        cat_col = f"Category ({self.x_label or self.x_col})"
        summary = pd.DataFrame([
            ("Values", self.value_label or self.value_col),
            ("Compared", self._compared_text()),
            ("Tests run", "; ".join(self.tests_run) or "none"),
            ("Alpha", self.alpha),
            ("Alternative hypothesis", self.settings.get('alternative')),
            ("Selected t-test", self.settings.get('test_type')),
            ("Selected ANOVA", self.settings.get('anova_type')),
            ("Selected post-hoc", self.settings.get('posthoc_type')),
            ("Grouped data analysis", self.settings.get('grouped_analysis') if grouped else "not applicable"),
            ("Subject column", self.settings.get('subject_col') or NO_SUBJECT),
        ] + [("Computed with", h) for h in _provenance().methods_lines(self)]
          + [("Software", _provenance().versions_line())]
          + [("Note", n) for n in self.notes] + [("Warning", w) for w in self.warnings]
          + ([("Error", self.error)] if self.error else []),
            columns=["Item", "Value"])

        omni = pd.DataFrame([{
            **({cat_col: self._cat(o.category)} if grouped else {}),
            "Test": o.test, "Statistic": o.statistic_name, "Value": o.statistic,
            "df1": o.df1, "df2": o.df2, "p": o.p_value, "Summary": o.significance,
            "Groups": o.n_groups, "N": o.n_total,
            **o.extra,
            "Error": o.error,
        } for o in self.omnibus])

        comps = pd.DataFrame([{
            **({cat_col: self.label(c.category)} if grouped else {}),
            "Group 1": self.label(c.group1), "Group 2": self.label(c.group2),
            "Test": c.test, "n1": c.n1, "n2": c.n2,
            "Statistic": c.statistic_name, "Value": c.statistic, "df": c.df,
            "Difference": c.difference_name, "Difference value": c.difference,
            f"{ci_label(self.alpha)} low": c.ci_low, f"{ci_label(self.alpha)} high": c.ci_high,
            "Effect size": c.effect_size_name, "Effect size value": c.effect_size,
            "p": c.p_value, "p (unadjusted)": c.p_unadjusted, "Multiplicity adjustment": c.adjustment,
            "Summary (on graph)": c.significance, "Error": c.error,
        } for c in self.comparisons])

        desc = pd.DataFrame([{
            **({cat_col: self.label(d.category)} if grouped else {}),
            "Group": self.label(d.group), "n": d.n, "Mean": d.mean, "SD": d.sd,
            "SEM": d.sem, "Median": d.median, "Min": d.minimum, "Max": d.maximum,
            **({"Geometric mean": d.geo_mean, "Geometric SD (factor)": d.geo_sd} if self.log_scale else {}),
        } for d in self.descriptives])

        levels = pd.DataFrame(significance_table(self.alpha), columns=["Symbol", "Meaning"])
        return {
            "Summary": summary,
            "Overall tests (omnibus)": omni,
            "Pairwise comparisons": comps,
            "Descriptive statistics": desc,
            "Significance levels": levels,
        }

    def _cat(self, value):
        return "(all)" if value is None else self.label(value)

    def _compared_text(self):
        x = self.x_label or self.x_col
        if self.structure == 'grouped':
            return f"groups of '{self.hue_label or self.hue_col}' within each category of '{x}'"
        return f"categories of '{x}'"

    # --- text report ------------------------------------------------------
    def report(self):
        """Plain-text report, rendered by the Statistical Details window."""
        grouped = self.structure == 'grouped'
        out = ["STATISTICAL DETAILS", "=" * 19, ""]

        out += ["Data",
                f"  Values:       {self.value_label or self.value_col}",
                f"  Compared:     {self._compared_text()}",
                f"  Alpha:        {self.alpha:g}",
                f"  Alternative:  {self.settings.get('alternative')}"
                + ("  (applies to two-group tests; ANOVA and post-hoc tests are two-sided)"
                   if self.settings.get('alternative') != 'two-sided' else ""),
                ""]

        out.append("Tests actually run")
        out += [f"  - {t}" for t in self.tests_run] or ["  (none)"]
        out += ["", "Selected in settings",
                f"  t-test:   {self.settings.get('test_type')}",
                f"  ANOVA:    {self.settings.get('anova_type')}",
                f"  Post-hoc: {self.settings.get('posthoc_type')}"]
        if grouped:
            out.append(f"  Grouped:  {self.settings.get('grouped_analysis')}")
        out += [f"  Subject:  {self.settings.get('subject_col') or NO_SUBJECT}", ""]

        if self.error:
            out += ["ERROR", f"  {self.error}", ""]

        out.append("Significance levels (asterisk lookup, used on the graph)")
        out += [f"  {s:<5} {rule}" for s, rule in significance_table(self.alpha)]
        out.append("")

        if self.omnibus:
            out.append("Overall tests (omnibus: is there any difference among the groups at all?)")
            headers = (["Category"] if grouped else []) + ["Test", "Statistic", "df", "p", "Summary", "Groups", "N"]
            rows = []
            for o in self.omnibus:
                df_txt = _fmt(o.df1) if not np.isfinite(o.df2) else f"{_fmt(o.df1)}, {_fmt(o.df2)}"
                stat_txt = f"{o.statistic_name} = {_fmt(o.statistic)}" if o.statistic_name and np.isfinite(o.statistic) else "—"
                row = ([self._cat(o.category)] if grouped else []) + [
                    o.test, stat_txt, df_txt if np.isfinite(o.df1) else "—",
                    format_p(o.p_value), o.significance, str(o.n_groups), str(o.n_total)]
                rows.append(row)
            out += _table(headers, rows)
            for o in self.omnibus:
                where = f" [{self._cat(o.category)}]" if grouped else ""
                if o.extra:
                    out.append("  " + where.strip() + (" " if where else "") + ", ".join(
                        f"{k}: {format_p(v) if k.startswith('p') else _fmt(v)}" for k, v in o.extra.items()))
                if o.error:
                    out.append(f"  Not computed{where}: {o.error}")
            out.append("")

        if self.comparisons:
            out.append("Pairwise comparisons (these p-values and symbols are drawn on the graph)")
            show_raw = any(np.isfinite(c.p_unadjusted) for c in self.comparisons)
            headers = (["Category"] if grouped else []) + [
                "Comparison", "Test", "n", "Statistic", "df", "Difference", ci_label(self.alpha),
                "Effect size"] + (["p (unadj.)"] if show_raw else []) + ["p", "Adjusted by", "Summary"]
            rows = []
            for c in self.comparisons:
                ci = f"{_fmt(c.ci_low)} to {_fmt(c.ci_high)}" if not np.isnan(c.ci_low) else "—"
                rows.append(([self.label(c.category)] if grouped else []) + [
                    f"{self.label(c.group1)} vs {self.label(c.group2)}", c.test,
                    f"{c.n1}, {c.n2}",
                    f"{c.statistic_name} = {_fmt(c.statistic)}" if c.statistic_name and np.isfinite(c.statistic) else "—",
                    _fmt(c.df),
                    f"{c.difference_name} = {_fmt(c.difference)}" if c.difference_name and np.isfinite(c.difference) else "—",
                    ci,
                    f"{c.effect_size_name} = {_fmt(c.effect_size, 3)}" if c.effect_size_name and np.isfinite(c.effect_size) else "—"]
                    + ([format_p(c.p_unadjusted)] if show_raw else [])
                    + [format_p(c.p_value), c.adjustment, c.significance])
            out += _table(headers, rows)
            errors = [c for c in self.comparisons if c.error]
            for c in errors:
                where = f"{self.label(c.category)}: " if grouped else ""
                out.append(f"  Not computed – {where}{self.label(c.group1)} vs {self.label(c.group2)}: {c.error}")
            if any(c.difference_name for c in self.comparisons):
                out.append("  Difference = Group 1 − Group 2.")
            out.append("")

        if self.descriptives:
            out.append("Descriptive statistics")
            headers = (["Category"] if grouped else []) + ["Group", "n", "Mean", "SD", "SEM", "Median", "Min", "Max"]
            rows = [([self.label(d.category)] if grouped else []) + [
                self.label(d.group), str(d.n), _fmt(d.mean), _fmt(d.sd), _fmt(d.sem),
                _fmt(d.median), _fmt(d.minimum), _fmt(d.maximum)] for d in self.descriptives]
            out += _table(headers, rows)
            out.append("")

        if self.warnings:
            out.append("Warnings")
            out += [f"  ! {w}" for w in self.warnings]
            out.append("")
        if self.notes:
            out.append("Notes")
            out += [f"  - {n}" for n in self.notes]
            out.append("")
        from .. import provenance
        how = provenance.methods_lines(self)
        if how:
            out.append("How each test was computed")
            out += [f"  - {h}" for h in how]
            out.append("")
        out += ["Software", f"  {provenance.versions_line()}", ""]
        return "\n".join(out)


def _table(headers, rows, indent="  "):
    widths = [max(len(str(h)), *(len(str(r[i])) for r in rows)) if rows else len(str(h))
              for i, h in enumerate(headers)]
    line = lambda cells: indent + " | ".join(f"{str(c):<{w}}" for c, w in zip(cells, widths))
    return [line(headers), indent + "-+-".join("-" * w for w in widths)] + [line(r) for r in rows]


def _same(a, b):
    if a is None or b is None:
        return a is None and b is None
    try:
        if a == b:
            return True
    except Exception:
        pass
    return str(a) == str(b)


# ----------------------------------------------------------------------------
# Data helpers
# ----------------------------------------------------------------------------

def _level_order(series, order=None):
    """Order of levels as drawn by seaborn (explicit order > categorical > sorted numeric > appearance)."""
    s = series.dropna()
    if isinstance(s.dtype, pd.CategoricalDtype):
        present = set(s.unique().tolist())
        levels = [c for c in s.cat.categories if c in present]
    else:
        levels = list(pd.unique(s))
        if pd.api.types.is_numeric_dtype(s):
            levels = sorted(levels)
    if order:
        ordered = [v for v in order if any(_same(v, lv) for lv in levels)]
        ordered = [next(lv for lv in levels if _same(v, lv)) for v in ordered]
        levels = ordered + [lv for lv in levels if not any(_same(lv, o) for o in ordered)]
    return levels


def _clean(a):
    a = np.asarray(a, dtype=float)
    return a[np.isfinite(a)]


def _paired_matrix(raw, names, subjects=None, keep_incomplete=False):
    """Values of all groups as a (subjects x groups) matrix for paired / repeated-measures tests, and the
    number of subjects with a missing value in some group.

    With ``subjects`` (one array of IDs per group) values are matched by subject ID;
    otherwise by their position within each group (row order in the data).
    Subjects (rows) with a missing value in any group are dropped, or with ``keep_incomplete`` kept with NaN
    (rows without any value are always dropped).
    """
    if subjects is not None:
        cols = []
        for a, ids, name in zip(raw, subjects, names):
            ser = pd.Series(np.asarray(a, dtype=float), index=pd.Index(ids)).dropna()
            ser = ser[ser.index.notna()]
            dup = ser.index[ser.index.duplicated()]
            if len(dup):
                raise StatsError(f"subject '{dup[0]}' has more than one value in group '{name}'")
            cols.append(ser)
        if keep_incomplete:
            m = pd.concat(cols, axis=1, join='outer')
            m = m.to_numpy(dtype=float)
            return m, int((~np.isfinite(m)).any(axis=1).sum())
        m = pd.concat(cols, axis=1, join='inner')
        if m.empty:
            raise StatsError("no subject has a value in every group")
        n_all = len(set().union(*(set(c.index) for c in cols)))
        return m.to_numpy(dtype=float), n_all - len(m)
    lengths = [len(a) for a in raw]
    if len(set(lengths)) != 1:
        detail = ", ".join(f"{n}: {l}" for n, l in zip(names, lengths))
        raise StatsError(f"paired/repeated-measures tests need the same number of rows in every group ({detail}); "
                         "set a subject column to match values by ID")
    m = np.column_stack([np.asarray(a, dtype=float) for a in raw])
    if keep_incomplete:
        m = m[np.isfinite(m).any(axis=1)]
        return m, int((~np.isfinite(m)).any(axis=1).sum())
    keep = np.isfinite(m).all(axis=1)
    return m[keep], int((~keep).sum())


def _poly_div_1mq(c, i):
    """c / (1 - q^i) for a polynomial known to be divisible (running sum with stride i)."""
    out = c.copy()
    for k in range(i, len(out)):
        out[k] += out[k - i]
    return out


def _mwu_null_cdf(n1, n2):
    """Exact null distribution of the Mann-Whitney U (no ties): cumulative probabilities of U = 0 … n1·n2,
    from the Gaussian binomial coefficient [n1+n2 choose n1]_q."""
    size = n1 * n2 + 1
    c = np.zeros(size + n1 + n2 + 1)
    c[0] = 1.0
    for i in range(1, n1 + 1):
        c[n2 + i:] = c[n2 + i:] - c[:len(c) - (n2 + i)].copy()        # × (1 − q^(n2+i))
        c = _poly_div_1mq(c, i)
    pmf = c[:size]
    return np.cumsum(pmf) / pmf.sum()


def _signed_rank_null_cdf(n):
    """Exact null distribution of the Wilcoxon signed-rank W+ (no ties): cumulative probabilities of 0 … n(n+1)/2."""
    c = np.zeros(n * (n + 1) // 2 + 1)
    c[0] = 1.0
    for i in range(1, n + 1):
        c[i:] = c[i:] + c[:len(c) - i].copy()
    return np.cumsum(c) / c.sum()


def _order_index(cdf, total, level, mean, var):
    """k (1-based) so that the k-th smallest and k-th largest of ``total`` values bound a ``level`` CI."""
    tail = (1 - level) / 2
    if cdf is not None:
        below = np.nonzero(cdf <= tail)[0]          # coverage = 1 − 2·P(U ≤ k − 1)
        return int(below[-1]) + 1 if len(below) else 0      # 0: no interval reaches ``level``
    z = stats.norm.ppf(1 - tail)
    return max(1, int(math.floor(mean - z * math.sqrt(var))) + 1)


class _RankResult:
    def __init__(self, statistic, pvalue):
        self.statistic, self.pvalue = statistic, pvalue


def _exact_tail(dist, obs, alternative, centre):
    """P value from an exact null distribution ``dist`` over integer scores 0..len-1 (probabilities).
    Two-sided: the probability of a score at least as far from the expected score ``centre`` as the one
    observed (the permutation-test definition; GraphPad Prism and StatXact). For a symmetric distribution
    (no ties) this equals twice the smaller tail; with ties the distribution can be lopsided, and doubling
    the smaller tail (R's choice) then overstates P."""
    lower = float(dist[:obs + 1].sum())
    upper = float(dist[obs:].sum())
    if alternative == "less":
        return lower
    if alternative == "greater":
        return upper
    far = np.abs(2 * np.arange(len(dist)) - 2 * centre) >= abs(2 * obs - 2 * centre) - 1e-9
    return min(1.0, float(dist[far].sum()))


def _subset_counts(scores, k):
    """Share of the ways to pick ``k`` of ``scores`` (whole numbers) that reach each total (the exact null
    distribution of a rank sum with ties). Cached: a redraw of the same data costs nothing."""
    scores = np.sort(np.asarray(scores, dtype=np.int64))
    return _subset_counts_cached(scores.tobytes(), int(k)).copy()


@functools.lru_cache(maxsize=64)
def _subset_counts_cached(key, k):
    scores = np.frombuffer(key, dtype=np.int64)
    N, total = len(scores), int(scores.sum())
    g = int(np.gcd.reduce(scores)) or 1           # all midranks share a factor: smaller table
    sc = scores // g
    top = int(sc.sum())
    dp = np.zeros((k + 1, top + 1))
    dp[0, 0] = 1.0
    reach = 0
    for i, r in enumerate(sc):
        r = int(r)
        reach += r
        lo, hi = max(1, k - (N - 1 - i)), min(i + 1, k)    # rows that can still end at k
        if lo <= hi:
            dp[lo:hi + 1, r:reach + 1] += dp[lo - 1:hi, :reach + 1 - r]
        if i % 16 == 15:
            m = dp.max()
            if m > 1e250:
                dp /= m
    out = np.zeros(total + 1)
    out[::g] = dp[k][:total // g + 1]
    return out / out.sum()


EXACT_RANK_WORK = 4e9      # tied exact Mann-Whitney: most work (smaller n × score total × N), ~1-2 s, cached


def mann_whitney(a, b, alternative="two-sided"):
    """Mann-Whitney U test with an exact P value whenever the smaller group has <= 100 values (as GraphPad
    Prism): without ties by scipy.stats.mannwhitneyu (method 'exact'); with ties from the exact distribution
    of the tied midranks (ExPlot's own code; two-sided P as Prism and StatXact), as long as that is quick (both
    groups 100: yes; larger groups use the normal approximation, which is then accurate to about 1e-3).
    Otherwise the normal approximation with tie and continuity correction (scipy)."""
    a, b = np.asarray(a, float), np.asarray(b, float)
    n1, n2 = len(a), len(b)
    ties = len(np.unique(np.r_[a, b])) < n1 + n2
    small = min(n1, n2) <= 100
    r = stats.mannwhitneyu(a, b, alternative=alternative, method="exact" if small and not ties else "asymptotic",
                           use_continuity=True)
    N, k = n1 + n2, min(n1, n2)
    if not (small and ties) or k * N * N * (N + 1) > EXACT_RANK_WORK:
        return r
    scores = np.rint(2 * stats.rankdata(np.r_[a, b])).astype(int)      # midranks doubled: whole numbers
    if n1 <= n2:
        dist, obs, k = _subset_counts(scores, n1), int(scores[:n1].sum()), n1
    else:                       # count the smaller group b: a's rank sum is large exactly when b's is small
        dist, obs, k = _subset_counts(scores, n2), int(scores[n1:].sum()), n2
        alternative = {"less": "greater", "greater": "less"}.get(alternative, alternative)
    return _RankResult(r.statistic, _exact_tail(dist, obs, alternative, k * (N + 1)))   # mean of 2 × rank sum


_PERMS = {}


def _all_permutations(n):
    if n not in _PERMS:
        _PERMS[n] = np.array(list(itertools.permutations(range(n))), dtype=np.int8)
    return _PERMS[n]


def spearman(x, y):
    """Spearman's ρ and its two-sided p. Up to 9 pairs the p is exact (all n! orderings of the ranks, ties
    included); the usual t approximation gives too many false positives there (about 8 % at n = 4–5).
    From 10 pairs on, the t approximation (as scipy.stats.spearmanr)."""
    x, y = np.asarray(x, float), np.asarray(y, float)
    r = stats.spearmanr(x, y)
    rho, n = float(r.statistic), len(x)
    if n > 9 or not np.isfinite(rho):
        return rho, float(r.pvalue)
    rx, ry = stats.rankdata(x), stats.rankdata(y)
    rx, ry = rx - rx.mean(), ry - ry.mean()
    perms = _all_permutations(n)
    num = ry[perms] @ rx                       # ρ of every ordering, up to the common denominator
    obs = float(rx @ ry)
    p = float(np.mean(np.abs(num) >= abs(obs) - 1e-9 * max(1.0, abs(obs))))
    return rho, p


def paired_differences(a, b=None):
    """a − b (b may be a number), snapped to 12 significant digits of the data's scale. Floating-point
    subtraction otherwise splits equal differences (10.3 − 10.1 ≠ 5.2 − 5.0) and leaves tiny non-zero
    ones, which changes the ranks, ties and zeros of a signed-rank test."""
    a = np.asarray(a, float)
    b = np.zeros(1) if b is None else np.asarray(b, float)
    d = a - b
    vals = np.abs(np.r_[a.ravel(), b.ravel()])
    vals = vals[np.isfinite(vals)]
    scale = float(vals.max()) if len(vals) else 0.0
    if scale > 0:          # round to decimal places, so the result is the double nearest a short decimal
        d = np.round(d, 11 - int(math.floor(math.log10(scale))))
    return d


def wilcoxon_signed_rank(a, b=None, alternative="two-sided", zeros=ZEROS_WILCOXON):
    """Wilcoxon signed-rank test on a − b (or a), with an exact P value for fewer than 200 differences (as
    GraphPad Prism): without ties or zeros by scipy.stats.wilcoxon (method 'exact'), otherwise from the
    exact distribution of the tied ranks (ExPlot's own code). 200 or more: normal approximation with tie
    and continuity correction (scipy). Zero differences: dropped before ranking (Wilcoxon's method, the
    default here and in Prism) or, with ``zeros=ZEROS_PRATT``, ranked with the others and then dropped
    (Pratt 1959; also what R 4.6 does)."""
    d = paired_differences(a, b)
    d = d[np.isfinite(d)]
    pratt = zeros == ZEROS_PRATT and bool(np.any(d == 0))
    nz = d[d != 0]
    absd = np.abs(nz)
    no_ties = len(nz) == len(d) and len(np.unique(absd)) == len(absd)
    if no_ties and len(d) < 200:
        return stats.wilcoxon(d, alternative=alternative, method="exact")
    r = stats.wilcoxon(d, alternative=alternative, method="approx", correction=True,
                       zero_method="pratt" if pratt else "wilcox")
    if len(nz) == 0 or len(d if pratt else nz) >= 200:
        return r
    if pratt:                       # ranks among all |d|, zeros included; the zeros' ranks then drop out
        scores = np.rint(2 * stats.rankdata(np.abs(d))[d != 0]).astype(int)
    else:
        scores = np.rint(2 * stats.rankdata(absd)).astype(int)
    total = int(scores.sum())
    dist = np.zeros(total + 1)
    dist[0] = 1.0
    for sc in scores:                                  # each score positive or negative with probability 1/2
        dist[sc:] = dist[sc:] + dist[:total + 1 - sc]
        dist /= 2
    obs = int(scores[nz > 0].sum())
    return _RankResult(r.statistic, _exact_tail(dist, obs, alternative, total / 2))


def hodges_lehmann_two(a, b, level=0.95, with_level=False):
    """Hodges-Lehmann estimate of the shift a − b (median of all pairwise differences) and its CI
    (exact from the Mann-Whitney distribution for up to 10 000 pairs, normal approximation above).
    Ranks allow only some confidence levels: the CI is the narrowest whose exact level is at least
    ``level``; ``with_level`` also returns that exact level (Prism reports it too)."""
    d = np.sort(np.subtract.outer(np.asarray(a, float), np.asarray(b, float)).ravel())
    n1, n2 = len(a), len(b)
    N = len(d)
    cdf = _mwu_null_cdf(n1, n2) if min(n1, n2) <= 100 else None    # exact as Prism
    k = _order_index(cdf, N, level, N / 2, n1 * n2 * (n1 + n2 + 1) / 12)
    return _hl_out(d, k, cdf, level, with_level)


def _hl_out(w, k, cdf, level, with_level):
    N = len(w)
    k = max(1, min(k, (N + 1) // 2))   # k = 0: no interval reaches ``level``; the widest one (min to max) is
    out = (float(np.median(w)), float(w[k - 1]), float(w[N - k]))      # given with its own level, as Prism
    exact = float(1 - 2 * cdf[k - 1]) if cdf is not None else level
    return out + (exact,) if with_level else out


def hodges_lehmann_one(d, level=0.95, with_level=False):
    """Hodges-Lehmann estimate of the centre of ``d`` (median of the Walsh averages) and its CI
    (exact from the signed-rank distribution for n <= 200, normal approximation above)."""
    d = np.asarray(d, float)
    n = len(d)
    i, j = np.triu_indices(n)
    w = np.sort((d[i] + d[j]) / 2)
    N = len(w)
    cdf = _signed_rank_null_cdf(n) if n <= 200 else None
    k = _order_index(cdf, N, level, N / 2, n * (n + 1) * (2 * n + 1) / 24)
    return _hl_out(w, k, cdf, level, with_level)


def hl_max_coverage(n1, n2=None):
    """Highest confidence level a Hodges-Lehmann interval can have: n1 and n2 values (two samples),
    or n1 paired differences (n2 None)."""
    cdf = _signed_rank_null_cdf(n1) if n2 is None else _mwu_null_cdf(n1, n2)
    return float(1 - 2 * cdf[0])


def _describe(category, group, values):
    v = _clean(values)
    n = len(v)
    sd = float(np.std(v, ddof=1)) if n > 1 else NAN
    return Descriptive(
        category=category, group=group, n=n,
        mean=float(np.mean(v)) if n else NAN, sd=sd,
        sem=sd / math.sqrt(n) if n > 1 else NAN,
        median=float(np.median(v)) if n else NAN,
        minimum=float(np.min(v)) if n else NAN,
        maximum=float(np.max(v)) if n else NAN,
    )


# ----------------------------------------------------------------------------
# Two-group tests
# ----------------------------------------------------------------------------

def _hl_level_note(category, g1, g2, names, level, target=0.95):
    """Rank-based CIs come only at some levels: say which exact level the reported CI has."""
    if not np.isfinite(level) or abs(level - target) < 5e-5:
        return ""
    want = f"{target:.0%}" if abs(target * 100 - round(target * 100)) < 1e-9 else f"{target:.1%}"
    n1, n2 = (names[0], names[1]) if isinstance(names, (list, tuple)) and len(names) == 2 else (g1, g2)
    where = f"{n1} vs {n2}" + (f" ({category})" if category is not None else "")
    if level < target:
        return (f"{where}: the groups are too small for a {want} Hodges-Lehmann CI. The CI shown is the widest "
                f"possible (smallest to largest difference), a {level:.1%} CI, as GraphPad Prism reports it.")
    return (f"{where}: ranks allow only certain confidence levels; the Hodges-Lehmann CI shown is the narrowest "
            f"with at least {want}, and its exact level is {level:.2%}.")


def _two_sample(a_raw, b_raw, test_type, alternative, category, g1, g2, names, subjects=None,
                zeros=ZEROS_WILCOXON, level=0.95):
    """One two-group test; the CI is at ``level`` (1 − alpha), so it agrees with the p-value."""
    if test_type not in TTEST_LABELS:
        return Comparison(category, g1, g2, test=str(test_type), error=f"unknown test '{test_type}'")
    c = Comparison(category, g1, g2, test=TTEST_LABELS[test_type])
    try:
        if test_type in PAIRED_TWO_SAMPLE:
            m, _ = _paired_matrix([a_raw, b_raw], names, subjects)
            a, b = m[:, 0], m[:, 1]
        else:
            a, b = _clean(a_raw), _clean(b_raw)
        c.n1, c.n2 = len(a), len(b)
        if min(c.n1, c.n2) < 2:
            raise StatsError(f"needs at least 2 values per group (n = {c.n1}, {c.n2})")

        if test_type in ("Student's t-test (unpaired, equal variances)", "Welch's t-test (unpaired, unequal variances)"):
            r = stats.ttest_ind(a, b, equal_var=test_type.startswith("Student"), alternative=alternative)
            ci = r.confidence_interval(level)
            c.statistic_name, c.df = "t", float(r.df)
            c.difference_name, c.difference = "Mean diff", float(np.mean(a) - np.mean(b))
            c.ci_low, c.ci_high = float(ci.low), float(ci.high)
            pooled = math.sqrt(((c.n1 - 1) * np.var(a, ddof=1) + (c.n2 - 1) * np.var(b, ddof=1)) / (c.n1 + c.n2 - 2))
            c.effect_size_name, c.effect_size = "Cohen's d", c.difference / pooled if pooled > 0 else NAN
        elif test_type == "Paired t-test":
            r = stats.ttest_rel(a, b, alternative=alternative)
            ci = r.confidence_interval(level)
            d = a - b
            c.statistic_name, c.df = "t", float(r.df)
            c.difference_name, c.difference = "Mean of differences", float(np.mean(d))
            c.ci_low, c.ci_high = float(ci.low), float(ci.high)
            sd = np.std(d, ddof=1)
            c.effect_size_name, c.effect_size = "Cohen's dz", float(np.mean(d) / sd) if sd > 0 else NAN
        elif test_type == RATIO_PAIRED:
            if np.any(a <= 0) or np.any(b <= 0):
                raise StatsError("the ratio paired t-test needs values above 0 (it compares logarithms)")
            la, lb = np.log(a), np.log(b)
            r = stats.ttest_rel(la, lb, alternative=alternative)
            ci = r.confidence_interval(level)
            c.statistic_name, c.df = "t", float(r.df)
            c.difference_name = "Ratio (geometric mean of group 1 / group 2)"
            c.difference = float(np.exp(np.mean(la - lb)))
            c.ci_low, c.ci_high = float(np.exp(ci.low)), float(np.exp(ci.high))
        elif test_type == "Mann-Whitney U test (non-parametric)":
            r = mann_whitney(a, b, alternative)
            c.statistic_name = "U"
            c.difference_name = "Hodges-Lehmann difference"
            c.difference, c.ci_low, c.ci_high, lev = hodges_lehmann_two(a, b, level, with_level=True)
            c.note = _hl_level_note(category, g1, g2, names, lev, level)
            c.effect_size_name, c.effect_size = "Rank-biserial r", float(2 * r.statistic / (c.n1 * c.n2) - 1)
        else:  # Wilcoxon signed-rank
            r = wilcoxon_signed_rank(a, b, alternative, zeros)
            c.statistic_name = "W"
            c.difference_name = "Hodges-Lehmann median of differences"
            c.difference, c.ci_low, c.ci_high, lev = hodges_lehmann_one(paired_differences(a, b), level, with_level=True)
            nzero = int(np.sum(paired_differences(a, b) == 0))
            c.note = _hl_level_note(category, g1, g2, names, lev, level)
            if nzero:
                c.note = (c.note + " " if c.note else "") + (
                    f"{nzero} pair{'s have' if nzero > 1 else ' has'} a difference of zero: "
                    + ("ranked with the others, then left out of the signed ranks (Pratt's method)."
                       if zeros == ZEROS_PRATT else "left out before ranking (Wilcoxon's method)."))

        c.statistic, c.p_value = float(r.statistic), float(r.pvalue)
        if not np.isfinite(c.p_value):
            raise StatsError("the test returned no p-value (e.g. zero variance or all differences zero)")
    except Exception as e:
        c.p_value = NAN
        c.error = str(e)
    return c


# ----------------------------------------------------------------------------
# Omnibus tests (k > 2 groups)
# ----------------------------------------------------------------------------

def _welch_anova(samples):
    var = np.array([np.var(s, ddof=1) for s in samples])
    if np.any(var <= 0):
        raise StatsError("Welch's ANOVA needs non-zero variance in every group")
    from statsmodels.stats.oneway import anova_oneway
    r = anova_oneway([np.asarray(v, float) for v in samples], use_var="unequal", welch_correction=True)
    return float(r.statistic), float(r.df[0]), float(r.df[1]), float(r.pvalue)


def _rm_anova(m):
    n, k = m.shape
    gm = m.mean()
    ss_cond = n * np.sum((m.mean(axis=0) - gm) ** 2)
    ss_subj = k * np.sum((m.mean(axis=1) - gm) ** 2)
    ss_err = np.sum((m - gm) ** 2) - ss_cond - ss_subj
    df1, df2 = k - 1, (k - 1) * (n - 1)
    if ss_err <= 0:
        raise StatsError("repeated measures ANOVA: no residual variance")
    f = (ss_cond / df1) / (ss_err / df2)
    # Greenhouse-Geisser epsilon from the double-centred covariance matrix
    s = np.cov(m, rowvar=False)
    sc = s - s.mean(axis=0, keepdims=True) - s.mean(axis=1, keepdims=True) + s.mean()
    denom = (k - 1) * np.trace(sc @ sc)
    eps = float(np.trace(sc) ** 2 / denom) if denom > 0 else 1.0
    eps = min(max(eps, 1.0 / (k - 1)), 1.0)
    return f, df1, df2, stats.f.sf(f, df1, df2), eps, stats.f.sf(f, eps * df1, eps * df2)


def _omnibus(anova_type, samples, matrix, category):
    o = OmnibusTest(category, test=ANOVA_LABELS.get(anova_type, str(anova_type)),
                    n_groups=len(samples), n_total=int(sum(len(s) for s in samples)))
    try:
        k = len(samples)
        if anova_type == "One-way ANOVA":
            r = stats.f_oneway(*samples)
            o.statistic_name, o.statistic, o.p_value = "F", float(r.statistic), float(r.pvalue)
            o.df1, o.df2 = k - 1, o.n_total - k
        elif anova_type == "Welch's ANOVA":
            o.statistic_name = "F"
            o.statistic, o.df1, o.df2, o.p_value = map(float, _welch_anova(samples))
        elif anova_type == "Kruskal-Wallis H test (non-parametric)":
            r = stats.kruskal(*samples)
            o.statistic_name, o.statistic, o.p_value, o.df1 = "H", float(r.statistic), float(r.pvalue), k - 1
        elif anova_type == "Repeated measures ANOVA":
            f, df1, df2, p, eps, p_gg = _rm_anova(matrix)
            # Sphericity is rarely testable with few subjects: the Greenhouse-Geisser corrected p is the result
            # (as GraphPad Prism's default); the uncorrected p is reported alongside
            o.statistic_name, o.statistic, o.p_value = "F", float(f), float(p_gg)
            o.df1, o.df2 = eps * df1, eps * df2          # Greenhouse-Geisser corrected df
            o.extra = {"Subjects": matrix.shape[0], "Greenhouse-Geisser epsilon": eps,
                       "p (Greenhouse-Geisser)": float(p_gg), "df1 (sphericity assumed)": df1,
                       "df2 (sphericity assumed)": df2, "p (sphericity assumed)": float(p)}
        elif anova_type == "Friedman test (non-parametric)":
            r = stats.friedmanchisquare(*[matrix[:, i] for i in range(k)])
            o.statistic_name, o.statistic, o.p_value, o.df1 = "Chi²", float(r.statistic), float(r.pvalue), k - 1
            o.extra = {"Subjects": matrix.shape[0]}
        else:
            raise StatsError(f"unknown ANOVA type '{anova_type}'")
        if not np.isfinite(o.p_value):
            raise StatsError("the test returned no p-value (e.g. all values identical)")
    except Exception as e:
        o.p_value, o.error = NAN, str(e)
    return o


# ----------------------------------------------------------------------------
# Post-hoc tests (k > 2 groups)
# ----------------------------------------------------------------------------

def _games_howell(samples, level=0.95):
    k = len(samples)
    out = {}
    for i, j in itertools.combinations(range(k), 2):
        a, b = samples[i], samples[j]
        va, vb = np.var(a, ddof=1) / len(a), np.var(b, ddof=1) / len(b)
        se = math.sqrt(va + vb)
        if se <= 0:
            raise StatsError("Games-Howell needs non-zero variance in the groups")
        diff = float(np.mean(a) - np.mean(b))
        df = (va + vb) ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
        t = diff / se
        qcrit = stats.studentized_range.ppf(level, k, df)
        out[(i, j)] = dict(p_value=float(stats.studentized_range.sf(abs(t) * math.sqrt(2), k, df)),
                           statistic_name="t", statistic=float(t), df=float(df),
                           difference_name="Mean diff", difference=diff,
                           ci_low=diff - qcrit / math.sqrt(2) * se, ci_high=diff + qcrit / math.sqrt(2) * se)
    return out


def smm_cdf(c, m, df):
    """Studentized maximum modulus: P(max of m independent |Z| / sqrt(chi²_df / df) <= c)."""
    if not c > 0:
        return 0.0
    if not np.isfinite(df) or df > 1e6:
        return float((2 * stats.norm.cdf(c) - 1) ** m)
    from scipy import integrate

    def f(u):
        return (2 * stats.norm.cdf(c * u) - 1) ** m * stats.chi2.pdf(df * u * u, df) * 2 * df * u
    lo, hi = np.sqrt(stats.chi2.ppf([1e-12, 1 - 1e-12], df) / df)
    v, _ = integrate.quad(f, lo, hi, limit=200, points=[1.0])
    return float(min(max(v, 0.0), 1.0))


_GL = np.polynomial.legendre.leggauss(96)


def _smm_cdf_fast(c, m, df):
    """smm_cdf on a fixed 96-point grid over the chi-square probabilities (error < 2e-5): for critical values."""
    if not np.isfinite(df) or df > 1e6:
        return float((2 * stats.norm.cdf(c) - 1) ** m)
    x, w = _GL
    u = np.sqrt(stats.chi2.ppf((x + 1) / 2, df) / df)
    return float(np.sum(w / 2 * (2 * stats.norm.cdf(c * u) - 1) ** m))


def smm_ppf(p, m, df):
    from scipy import optimize
    return float(optimize.brentq(lambda c: _smm_cdf_fast(c, m, df) - p, 1e-6, 1e4, xtol=1e-7))


def _dunnett_t3(samples, pairs=None, level=0.95):
    """Dunnett's T3 (Dunnett 1980): Welch t for each pair (Welch–Satterthwaite df), judged against the
    studentized maximum modulus for the number of comparisons. Never less powerful than Tamhane's T2
    (Šídák) and, unlike Games-Howell, holds its error rate with small groups."""
    pairs = list(pairs) if pairs is not None else list(itertools.combinations(range(len(samples)), 2))
    m = len(pairs)
    out = {}
    for i, j in pairs:
        a, b = np.asarray(samples[i], float), np.asarray(samples[j], float)
        va, vb = a.var(ddof=1) / len(a), b.var(ddof=1) / len(b)
        se = math.sqrt(va + vb)
        if se <= 0:
            raise StatsError("Dunnett's T3 needs non-zero variance in the groups")
        diff = float(a.mean() - b.mean())
        df = (va + vb) ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
        t = diff / se
        crit = smm_ppf(level, m, df)
        out[(i, j)] = dict(p_value=1 - smm_cdf(abs(t), m, df), p_unadjusted=float(2 * stats.t.sf(abs(t), df)),
                           statistic_name="t", statistic=float(t), df=float(df), difference_name="Mean diff",
                           difference=diff, ci_low=diff - crit * se, ci_high=diff + crit * se)
    return out


def _tamhane(samples, level=0.95):
    """Tamhane's T2 (Tamhane 1979): Welch t-test (Welch–Satterthwaite df) for every pair, Šídák-adjusted
    for the number of pairs, k(k-1)/2; CIs at the Šídák-adjusted level. (scikit-posthocs 0.11 raises
    the p-values to the power of the number of groups, not of comparisons: too small for 4+ groups.)"""
    k = len(samples)
    pairs = list(itertools.combinations(range(k), 2))
    m = len(pairs)
    tail = (1 - level ** (1 / m)) / 2
    out = {}
    for i, j in pairs:
        a, b = np.asarray(samples[i], float), np.asarray(samples[j], float)
        va, vb = a.var(ddof=1) / len(a), b.var(ddof=1) / len(b)
        diff = float(a.mean() - b.mean())
        se = math.sqrt(va + vb)
        if se <= 0:
            raise StatsError("Tamhane's T2 needs non-zero variance in the groups")
        df = (va + vb) ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
        t = diff / se
        tc = stats.t.ppf(1 - tail, df)
        out[(i, j)] = dict(p_value=_sidak(float(2 * stats.t.sf(abs(t), df)), m), statistic_name="t",
                           statistic=float(t), df=float(df), difference_name="Mean diff", difference=diff,
                           ci_low=diff - tc * se, ci_high=diff + tc * se)
    return out


def _dunn_friedman(matrix, pairs=None, m=None):
    """Dunn's comparisons after a Friedman test: ranks within each subject, z = (R_i - R_j) / sqrt(n k (k+1) / 6)
    with the rank sums R; Bonferroni-adjusted for ``m`` comparisons (default: the pairs compared)."""
    matrix = np.asarray(matrix, float)
    n, k = matrix.shape
    ranks = np.apply_along_axis(stats.rankdata, 1, matrix)
    rsum = ranks.sum(axis=0)
    se = math.sqrt(n * k * (k + 1) / 6.0)
    pairs = list(itertools.combinations(range(k), 2)) if pairs is None else pairs
    m = len(pairs) if m is None else m
    out = {}
    for i, j in pairs:
        z = float((rsum[i] - rsum[j]) / se)
        p_raw = float(2 * stats.norm.sf(abs(z)))
        out[(i, j)] = dict(p_value=min(1.0, p_raw * m), p_unadjusted=p_raw, statistic_name="z", statistic=z,
                           difference_name="Rank sum diff", difference=float(rsum[i] - rsum[j]))
    return out


def _posthoc(posthoc_type, samples, matrix, level=0.95):
    """Return (label, adjustment, {(i, j): Comparison field values}) for all i < j; CIs at ``level``."""
    k = len(samples)
    pairs = list(itertools.combinations(range(k), 2))
    if posthoc_type == "Tukey's HSD":
        r = stats.tukey_hsd(*samples)
        ci = r.confidence_interval(level)
        return "Tukey's HSD", "Tukey", {
            (i, j): dict(p_value=float(r.pvalue[i, j]), difference_name="Mean diff",
                         difference=float(r.statistic[i, j]),
                         ci_low=float(ci.low[i, j]), ci_high=float(ci.high[i, j]))
            for i, j in pairs}
    if posthoc_type == "Games-Howell":
        return "Games-Howell", "Games-Howell", _games_howell(samples, level)

    long = pd.DataFrame({'v': np.concatenate(samples),
                         'g': np.repeat(np.arange(k), [len(s) for s in samples])})
    if posthoc_type == "Tamhane's T2":
        return "Tamhane's T2", "Tamhane", _tamhane(samples, level)
    if posthoc_type == "Dunnett's T3":
        return "Dunnett's T3", "Dunnett T3", _dunnett_t3(samples, level=level)
    if posthoc_type == "Scheffe's test":
        label, adj, P = "Scheffé's test", "Scheffé", sp.posthoc_scheffe(long, val_col='v', group_col='g')
    elif posthoc_type == "Dunn's test" and matrix is not None:
        return "Dunn's test for Friedman (blocked)", "Bonferroni", _dunn_friedman(matrix)
    elif posthoc_type == "Dunn's test":
        label, adj = "Dunn's test", "Bonferroni"
        P = sp.posthoc_dunn(long, val_col='v', group_col='g', p_adjust='bonferroni')
    elif posthoc_type == "Conover's test (non-parametric)":
        if matrix is not None:
            label, adj, P = "Conover's test for Friedman (blocked)", "Holm", sp.posthoc_conover_friedman(matrix, p_adjust='holm')
        else:
            label, adj, P = "Conover's test", "Holm", sp.posthoc_conover(long, val_col='v', group_col='g', p_adjust='holm')
    elif posthoc_type == "Nemenyi test (non-parametric)":
        if matrix is not None:
            label, adj, P = "Nemenyi test for Friedman (blocked)", "Nemenyi", sp.posthoc_nemenyi_friedman(matrix)
        else:
            # dist='tukey': the studentized-range Nemenyi test (the library's default is a more conservative
            # chi-square approximation, with p-values up to several times larger)
            label, adj, P = "Nemenyi test", "Nemenyi", sp.posthoc_nemenyi(long, val_col='v', group_col='g',
                                                                         dist='tukey')
    else:
        raise StatsError(f"unknown post-hoc test '{posthoc_type}'")

    P.index, P.columns = range(k), range(k)
    nonpar = posthoc_type in NONPARAMETRIC_POSTHOC
    out = {}
    ranks = _mean_ranks(samples) if posthoc_type == "Dunn's test" else None
    for i, j in pairs:
        if ranks is not None:
            diff_name, diff = "Mean rank diff", float(ranks[i] - ranks[j])
        elif nonpar:
            diff_name, diff = "Median diff", float(np.median(samples[i]) - np.median(samples[j]))
        else:
            diff_name, diff = "Mean diff", float(np.mean(samples[i]) - np.mean(samples[j]))
        out[(i, j)] = dict(p_value=float(P.loc[i, j]), difference_name=diff_name, difference=diff)
    return label, adj, out


def wanted_pairs(names, s):
    """Index pairs (i, j) to compare, or None for all pairs.

    ``names`` are the display labels of the groups in plot order. The control (or the
    first group of a selected pair) becomes group 1.
    """
    mode = s.get('comparisons', COMPARE_ALL)
    if mode == COMPARE_CONTROL:
        ctrl = str(s.get('control')) if s.get('control') not in (None, "") else names[0]
        if ctrl not in names:
            ctrl = names[0]
        c = names.index(ctrl)
        return [(c, j) for j in range(len(names)) if j != c]
    if mode == COMPARE_SELECTED:
        out = []
        for pair in s.get('pairs') or []:
            a, b = (str(v) for v in pair)
            if a in names and b in names and a != b:
                key = (names.index(a), names.index(b))
                if key not in out and key[::-1] not in out:
                    out.append(key)
        return out
    return None


def _mean_ranks(samples):
    """Mean rank of each group when all values are ranked together (as Dunn's test and Prism report)."""
    r = stats.rankdata(np.concatenate(samples))
    edges = np.cumsum([0] + [len(x) for x in samples])
    return [float(r[edges[i]:edges[i + 1]].mean()) for i in range(len(samples))]


def _sidak(p, m):
    """Šídák-adjusted p for m comparisons; a missing p stays missing (it is not 'p = 1')."""
    if not np.isfinite(p):
        return NAN
    return float(-math.expm1(m * math.log1p(-p))) if p < 1 else 1.0


def _planned(anova_type, samples, matrix, pairs, control_mode, alpha=0.05, zeros=ZEROS_WILCOXON):
    """Comparisons for a subset of pairs, corrected for that number of comparisons only.

    Returns (label, adjustment, {(i, j): Comparison fields}).
    One-way ANOVA: Dunnett (vs control) or Šídák with the pooled ANOVA variance;
    Welch's ANOVA: Dunnett's T3; repeated measures: paired t-tests, Šídák;
    Kruskal-Wallis: Dunn's test, Bonferroni; Friedman: Wilcoxon signed-rank, Šídák.
    """
    m = len(pairs)
    out = {}
    if anova_type == "One-way ANOVA" and control_mode:
        c = pairs[0][0]
        others = [j for _, j in pairs]
        # exact multivariate t integral: scipy.stats.dunnett integrates by quasi-Monte Carlo, and for small
        # p-values its result changes by a factor of two with the seed (which can change the stars)
        arr = [np.asarray(v, float) for v in samples]
        ns = [len(v) for v in arr]
        df = sum(ns) - len(arr)
        mse = sum(((v - v.mean()) ** 2).sum() for v in arr) / df       # the ANOVA's pooled error, as Prism
        out = dunnett_pooled([v.mean() for v in arr], ns, mse, df, c, others, 1 - alpha)
        return "Dunnett's multiple comparisons", f"Dunnett (m={m})", out
    if anova_type == "One-way ANOVA":
        n_total, k = sum(len(v) for v in samples), len(samples)
        dfr = n_total - k
        mse = sum(((v - v.mean()) ** 2).sum() for v in samples) / dfr
        tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-alpha) / m)) / 2, dfr)
        for i, j in pairs:
            a, b = samples[i], samples[j]
            diff = float(a.mean() - b.mean())
            se = math.sqrt(mse * (1 / len(a) + 1 / len(b)))
            p_raw = float(2 * stats.t.sf(abs(diff / se), dfr))
            out[(i, j)] = dict(p_value=_sidak(p_raw, m), p_unadjusted=p_raw, statistic_name="t",
                               statistic=diff / se, df=float(dfr), difference_name="Mean diff", difference=diff,
                               ci_low=diff - tcrit * se, ci_high=diff + tcrit * se)
        return "Šídák's multiple comparisons (pooled ANOVA variance)", f"Šídák (m={m})", out
    if anova_type == "Kruskal-Wallis H test (non-parametric)":
        long = pd.DataFrame({'v': np.concatenate(samples),
                             'g': np.repeat(np.arange(len(samples)), [len(v) for v in samples])})
        P = sp.posthoc_dunn(long, val_col='v', group_col='g', p_adjust=None)
        P.index, P.columns = range(len(samples)), range(len(samples))
        ranks = _mean_ranks(samples)
        for i, j in pairs:
            p_raw = float(P.loc[i, j])
            out[(i, j)] = dict(p_value=min(1.0, p_raw * m), p_unadjusted=p_raw, difference_name="Mean rank diff",
                               difference=float(ranks[i] - ranks[j]))
        return "Dunn's multiple comparisons", f"Bonferroni (m={m})", out
    if anova_type == "Welch's ANOVA":
        return "Dunnett's T3", f"Dunnett T3 (m={m})", _dunnett_t3(samples, pairs, 1 - alpha)
    for i, j in pairs:
        a, b = samples[i], samples[j]
        if anova_type == "Repeated measures ANOVA":
            r = stats.ttest_rel(a, b)
            d = a - b
            diff, se, df = float(d.mean()), float(d.std(ddof=1) / math.sqrt(len(d))), len(d) - 1
            name, stat = "t", float(r.statistic)
        elif anova_type == "Friedman test (non-parametric)":
            r = wilcoxon_signed_rank(a, b, zeros=zeros)
            out[(i, j)] = dict(p_value=_sidak(float(r.pvalue), m), p_unadjusted=float(r.pvalue),
                               statistic_name="W", statistic=float(r.statistic), difference_name="Median diff",
                               difference=float(np.median(a - b)))
            continue
        else:
            raise StatsError(f"no planned comparisons for '{anova_type}'")
        tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-alpha) / m)) / 2, df)
        out[(i, j)] = dict(p_value=_sidak(float(r.pvalue), m), p_unadjusted=float(r.pvalue), statistic_name=name,
                           statistic=stat, df=float(df), difference_name="Mean diff", difference=diff,
                           ci_low=diff - tcrit * se, ci_high=diff + tcrit * se)
    label = {"Repeated measures ANOVA": "Paired t-tests, Šídák-adjusted",
             "Friedman test (non-parametric)": "Wilcoxon signed-rank tests, Šídák-adjusted"}.get(
        anova_type, anova_type)
    return label, f"Šídák (m={m})", out


def tukey_pooled(means, ns, mse, df, pairs, level=0.95):
    """Tukey-Kramer comparisons of ``pairs`` with a given pooled error (MS, df), e.g. from a two-way ANOVA.
    The studentized range uses the number of means compared (len(means))."""
    k = len(means)
    qcrit = stats.studentized_range.ppf(level, k, df)
    out = {}
    for i, j in pairs:
        se = math.sqrt(mse * (1 / ns[i] + 1 / ns[j]))
        diff = float(means[i] - means[j])
        out[(i, j)] = dict(p_value=float(stats.studentized_range.sf(abs(diff) / se * math.sqrt(2), k, df)),
                           statistic_name="q", statistic=abs(diff) / se * math.sqrt(2), df=float(df),
                           difference_name="Mean diff", difference=diff,
                           ci_low=diff - qcrit / math.sqrt(2) * se, ci_high=diff + qcrit / math.sqrt(2) * se)
    return out


_GH = np.polynomial.hermite_e.hermegauss(80)          # ∫ φ(y) g(y) dy ≈ Σ w g(x) / √(2π)


def dunnett_coverage(c, lam, df, fast=False):
    """P(|T_i| ≤ c for all i) for Dunnett's multivariate t with correlations λ_i·λ_j (λ_i = √(n_i/(n_i+n_0))).

    Exact up to quadrature (no simulation): with T_i = (√(1−λ_i²)·Y_i + λ_i·Y_0)/S the probability is a
    double integral over Y_0 (Gauss-Hermite) and S = √(χ²_df/df), integrated adaptively (or on the
    96-point grid when ``fast``, for critical values)."""
    lam = np.asarray(lam, float)
    y, wy = _GH
    wy = wy / math.sqrt(2 * math.pi)
    sq = np.sqrt(1 - lam ** 2)[:, None]

    def inner(s):                                       # given S = s: average over Y_0
        hi = stats.norm.cdf((c * s - lam[:, None] * y) / sq)
        lo = stats.norm.cdf((-c * s - lam[:, None] * y) / sq)
        return float(np.sum(wy * np.prod(hi - lo, axis=0)))
    if not np.isfinite(df) or df > 1e6:
        return inner(1.0)
    if fast:
        x, w = _GL
        return float(sum(wi / 2 * inner(math.sqrt(stats.chi2.ppf((xi + 1) / 2, df) / df)) for xi, wi in zip(x, w)))
    from scipy import integrate
    dens = lambda s: 2 * s * df * stats.chi2.pdf(s * s * df, df)        # noqa: E731  density of S
    hi = math.sqrt(stats.chi2.ppf(1 - 1e-13, df) / df)
    val, _ = integrate.quad(lambda s: inner(s) * dens(s), 0, hi, epsabs=1e-12, epsrel=1e-10, limit=200)
    return float(val)


def dunnett_pooled(means, ns, mse, df, control, others, level=0.95):
    """Dunnett's comparisons of each group in ``others`` with ``control`` using a given pooled error.
    Two-sided p-values from the exact multivariate t integral (see dunnett_coverage)."""
    m = len(others)
    n0 = ns[control]
    lam = [math.sqrt(ns[j] / (ns[j] + n0)) for j in others]

    def coverage(c, fast=False):
        if m == 1:
            return float(1 - 2 * stats.t.sf(c, df))
        return dunnett_coverage(c, lam, df, fast)
    from scipy import optimize
    crit = optimize.brentq(lambda c: coverage(c, True) - level, 0.1, 50, xtol=1e-7)
    if m > 1:            # polish on the exact integral (the grid is off by ~1e-5): two secant steps
        c0, c1 = crit, crit * (1 + 1e-4)
        f0, f1 = coverage(c0) - level, coverage(c1) - level
        for _ in range(2):
            if f1 == f0:
                break
            c0, c1 = c1, c1 - f1 * (c1 - c0) / (f1 - f0)
            f0, f1 = f1, coverage(c1) - level
        crit = c1
    out = {}
    for j in others:
        se = math.sqrt(mse * (1 / ns[j] + 1 / n0))
        diff = float(means[control] - means[j])          # Prism: control − treatment
        t = diff / se
        out[(control, j)] = dict(p_value=min(1.0, max(0.0, 1 - coverage(abs(t)))), statistic_name="t",
                                 statistic=float(t), df=float(df), difference_name="Mean diff", difference=diff,
                                 ci_low=diff - crit * se, ci_high=diff + crit * se)
    return out


def _holm_sidak(p_values):
    """Holm-Šídák step-down adjusted p-values (same order as the input)."""
    from statsmodels.stats.multitest import multipletests
    p = np.asarray(p_values, dtype=float)
    adj = np.full(len(p), np.nan)
    ok = np.isfinite(p)
    if ok.any():
        adj[ok] = multipletests(p[ok], method="holm-sidak")[1]
    return adj


def _bh(p_values):
    """Benjamini-Hochberg adjusted p-values (q-values; same order as the input). A comparison is a discovery at a
    false discovery rate Q when its q-value is at most Q."""
    from statsmodels.stats.multitest import multipletests
    p = np.asarray(p_values, dtype=float)
    adj = np.full(len(p), np.nan)
    ok = np.isfinite(p)
    if ok.any():
        adj[ok] = multipletests(p[ok], method="fdr_bh")[1]
    return adj


# ----------------------------------------------------------------------------
# Analysis of one set of groups
# ----------------------------------------------------------------------------

def _mixed_one_way(res, full, groups, names, category, s, where, gaps):
    """Repeated measures with missing values: REML mixed model (random subject intercept, Satterthwaite df)
    for the omnibus test, so subjects with gaps keep their values; paired t-tests (Šídák) on the subjects
    measured in both groups of each pair, as with complete data."""
    from . import mixed
    alpha, k = res.alpha, len(groups)
    rows, cols = np.nonzero(np.isfinite(full))
    label = "Mixed-effects model (REML), repeated measures"
    o = OmnibusTest(category, label, n_groups=k, n_total=len(rows))
    try:
        fit, (F, q, ddf, p) = mixed.one_way(full[rows, cols], cols, rows, k)
        o.statistic_name, o.statistic, o.df1, o.df2, o.p_value = "F", F, float(q), ddf, p
        o.extra = {"Subjects": full.shape[0], "Subjects with missing values": gaps,
                   "SD between subjects": math.sqrt(fit.s2_subject), "SD residual": math.sqrt(fit.s2_residual)}
        if not np.isfinite(p):
            raise StatsError("the model returned no p-value (e.g. all values identical)")
    except (mixed.MixedError, StatsError, np.linalg.LinAlgError) as e:
        o.p_value, o.error = NAN, str(e)
    o.significance = pval_to_annotation(o.p_value, alpha)
    res.omnibus.append(o)
    res.notes.append(
        f"{where}{gaps} subject{'s' if gaps != 1 else ''} {'have' if gaps != 1 else 'has'} missing values, so a "
        "mixed-effects model (REML, random intercept per subject; Satterthwaite df, as R's lmerTest) replaces "
        "the repeated measures ANOVA: every subject's available values are used. It assumes sphericity (no "
        "Greenhouse-Geisser correction is defined for incomplete data).")
    pairs = wanted_pairs(names, s)
    if pairs is not None and not pairs:
        res.notes.append(f"{where}no comparisons selected.")
        return
    pairs = list(itertools.combinations(range(k), 2)) if pairs is None else pairs
    m = len(pairs)
    if s['posthoc_type'] != PAIRED_POSTHOC and wanted_pairs(names, s) is None:
        res.notes.append(f"{where}with missing values the groups are compared by paired t-tests on the subjects "
                         f"measured in both (Šídák-adjusted); the post-hoc setting ({s['posthoc_type']}) is not used.")
    for i, j in pairs:
        ok = np.isfinite(full[:, i]) & np.isfinite(full[:, j])
        a, b = full[ok, i], full[ok, j]
        c = Comparison(category, groups[i], groups[j], test="Paired t-tests, Šídák-adjusted",
                       adjustment=f"Šídák (m={m})", n1=len(a), n2=len(b))
        if len(a) < 2:
            c.error = "fewer than 2 subjects measured in both groups"
        else:
            d = a - b
            diff, se, df = float(d.mean()), float(d.std(ddof=1) / math.sqrt(len(d))), len(d) - 1
            if se > 0:
                tv = diff / se
                p_raw = float(2 * stats.t.sf(abs(tv), df))
                tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-alpha) / m)) / 2, df)
                c.p_value, c.p_unadjusted, c.statistic_name, c.statistic, c.df = _sidak(p_raw, m), p_raw, "t", tv, float(df)
                c.difference_name, c.difference = "Mean diff", diff
                c.ci_low, c.ci_high = diff - tcrit * se, diff + tcrit * se
            else:
                c.error = "no variation in the paired differences: no test"
        c.significance = pval_to_annotation(c.p_value, alpha)
        res.comparisons.append(c)


def _analyze(res, raw, category, s, subj=None):
    """Compare the groups in ``raw`` ({group: values incl. NaN}) and append results to ``res``.

    ``subj`` ({group: subject IDs}) is used to match values for paired / repeated-measures tests.
    """
    groups = [g for g, v in raw.items() if len(_clean(v)) > 0]
    for g in groups:
        res.descriptives.append(_describe(category, g, raw[g]))
    where = f"Category '{res.label(category)}': " if category is not None else ""
    if len(groups) < 2:
        res.notes.append(f"{where}fewer than two groups with data – no test performed.")
        return
    names = [res.label(g) for g in groups]
    ids = [subj[g] for g in groups] if subj else None
    alpha = res.alpha

    if len(groups) == 2:
        c = _two_sample(raw[groups[0]], raw[groups[1]], s['test_type'], s['alternative'],
                        category, groups[0], groups[1], names, ids, s.get('wilcoxon_zeros', ZEROS_WILCOXON), 1 - alpha)
        c.significance = pval_to_annotation(c.p_value, alpha)
        res.comparisons.append(c)
        if s['test_type'] in PAIRED_TWO_SAMPLE and not c.error:
            try:
                _, gaps = _paired_matrix([raw[g] for g in groups], names, ids, keep_incomplete=True)
            except StatsError:
                gaps = 0
            if gaps:
                res.notes.append(f"{where}{gaps} subject{'s' if gaps != 1 else ''} with a value in only one group "
                                 f"{'were' if gaps != 1 else 'was'} left out of the paired test.")
        return

    anova_type, posthoc_type = s['anova_type'], s['posthoc_type']
    matrix = None
    try:
        if anova_type in REPEATED_OMNIBUS:
            full, gaps = _paired_matrix([raw[g] for g in groups], names, ids, keep_incomplete=True)
            if gaps and anova_type == "Repeated measures ANOVA":
                _mixed_one_way(res, full, groups, names, category, s, where, gaps)
                return
            matrix, _ = _paired_matrix([raw[g] for g in groups], names, ids)
            if gaps:
                res.notes.append(f"{where}{gaps} subject{'s' if gaps != 1 else ''} without a value in every group "
                                 f"{'were' if gaps != 1 else 'was'} left out: the "
                                 f"{ANOVA_LABELS.get(anova_type, anova_type)} needs complete subjects.")
            samples = [matrix[:, i] for i in range(len(groups))]
        else:
            samples = [_clean(raw[g]) for g in groups]
        too_small = [f"{n} (n={len(x)})" for n, x in zip(names, samples) if len(x) < 2]
        if too_small:
            raise StatsError("needs at least 2 values per group: " + ", ".join(too_small))
    except StatsError as e:
        res.omnibus.append(OmnibusTest(category, ANOVA_LABELS.get(anova_type, anova_type),
                                       n_groups=len(groups), error=str(e)))
        for g1, g2 in itertools.combinations(groups, 2):
            res.comparisons.append(Comparison(category, g1, g2, test=str(posthoc_type), error=str(e)))
        return

    o = _omnibus(anova_type, samples, matrix, category)
    o.significance = pval_to_annotation(o.p_value, alpha)
    res.omnibus.append(o)

    pairs = wanted_pairs(names, s)
    try:
        if pairs is None and posthoc_type == PAIRED_POSTHOC:
            if anova_type not in REPEATED_OMNIBUS:
                raise StatsError("paired tests need a repeated measures ANOVA or a Friedman test "
                                 "(the same subjects in every group)")
            label, adj, ph = _planned(anova_type, samples, matrix,
                                      list(itertools.combinations(range(len(groups)), 2)), False, alpha,
                                      s.get('wilcoxon_zeros', ZEROS_WILCOXON))
        elif pairs is None:
            label, adj, ph = _posthoc(posthoc_type, samples, matrix if posthoc_type in BLOCKED_POSTHOC else None,
                                      1 - alpha)
        elif not pairs:
            res.notes.append(f"{where}no comparisons selected.")
            label, adj, ph = "", "none", {}
        else:
            label, adj, ph = _planned(anova_type, samples, matrix, pairs,
                                      s.get('comparisons') == COMPARE_CONTROL, alpha,
                                      s.get('wilcoxon_zeros', ZEROS_WILCOXON))
        err = ""
    except Exception as e:
        label, adj, ph, err = str(posthoc_type), "none", {}, str(e)
    for i, j in (pairs if pairs is not None else itertools.combinations(range(len(groups)), 2)):
        fields = ph.get((i, j), {})
        c = Comparison(category, groups[i], groups[j], test=label, adjustment=adj,
                       n1=len(samples[i]), n2=len(samples[j]), **fields)
        if not err and not np.isfinite(c.p_value):
            err = "post-hoc test returned no p-value"
        c.error = err if not np.isfinite(c.p_value) else ""
        c.significance = pval_to_annotation(c.p_value, alpha)
        res.comparisons.append(c)
    hint = ""
    if label.startswith("Dunnett's T3") and min(len(x) for x in samples) >= 50:
        hint = ("All groups have 50 or more values: Games-Howell (Format › Statistics › Post-hoc test) has a "
                "little more power than Dunnett's T3 at this size.")
    elif label == "Tamhane's T2":
        hint = ("Dunnett's T3 compares the same pairs with the same Welch t-tests and is never less sensitive "
                "than Tamhane's T2; consider it (Format › Statistics › Post-hoc test).")
    if hint and hint not in res.notes:
        res.notes.append(hint)
    if np.isfinite(o.p_value) and o.p_value > alpha:
        res.notes.append(f"{where}the omnibus test is not significant (p = {format_p(o.p_value)}); "
                         "interpret the post-hoc comparisons with caution.")


def _two_way_anova(res, data, x_col, hue_col, value_col, x_levels, hue_levels):
    """Two-way ANOVA (Type III SS) + Šídák comparisons of groups within each category (pooled error)."""
    d = data[np.isfinite(data[value_col].to_numpy(dtype=float))]
    cells = {}
    for x in x_levels:
        for h in hue_levels:
            v = d.loc[(d[x_col] == x) & (d[hue_col] == h), value_col].to_numpy(dtype=float)
            cells[(x, h)] = v
            if len(v):
                res.descriptives.append(_describe(x, h, v))

    missing = [f"{res.label(x)} / {res.label(h)}" for (x, h), v in cells.items() if len(v) == 0]
    n_total = len(d)
    dfr = n_total - len(x_levels) * len(hue_levels)
    error = ""
    if missing:
        error = ("two-way ANOVA needs data in every category × group cell (empty: " + ", ".join(missing)
                 + "). Choose 'Separate tests per category' in the statistics settings.")
    elif dfr <= 0:
        error = "two-way ANOVA needs replicates (more than one value per cell)."
    if error:
        res.omnibus.append(OmnibusTest(None, "Two-way ANOVA", error=error))
        return

    import statsmodels.formula.api as smf
    from statsmodels.stats.anova import anova_lm

    xcode = {x: i for i, x in enumerate(x_levels)}
    hcode = {h: i for i, h in enumerate(hue_levels)}
    model_df = pd.DataFrame({'y': d[value_col].to_numpy(dtype=float),
                             'a': [xcode[v] for v in d[x_col]],
                             'b': [hcode[v] for v in d[hue_col]]})
    model = smf.ols('y ~ C(a, Sum) * C(b, Sum)', data=model_df).fit()
    table = anova_lm(model, typ=3)
    x_name, h_name = res.x_label or x_col, res.hue_label or hue_col
    for term, name, n_levels in [('C(a, Sum):C(b, Sum)', f"Interaction ({x_name} × {h_name})", 0),
                                 ('C(a, Sum)', f"{x_name} (categories)", len(x_levels)),
                                 ('C(b, Sum)', f"{h_name} (groups)", len(hue_levels))]:
        row = table.loc[term]
        o = OmnibusTest(None, f"Two-way ANOVA – {name}", statistic_name="F", statistic=float(row['F']),
                        df1=float(row['df']), df2=float(model.df_resid), p_value=float(row['PR(>F)']),
                        n_groups=n_levels or len(x_levels) * len(hue_levels), n_total=n_total)
        o.significance = pval_to_annotation(o.p_value, res.alpha)
        res.omnibus.append(o)

    mse, dfr = float(model.mse_resid), float(model.df_resid)
    hue_names = [res.label(h) for h in hue_levels]
    chosen = wanted_pairs(hue_names, res.settings)
    hue_pairs = ([(hue_levels[i], hue_levels[j]) for i, j in chosen] if chosen is not None
                 else list(itertools.combinations(hue_levels, 2)))
    pairs = [(x, h1, h2) for x in x_levels for h1, h2 in hue_pairs]
    if not pairs:
        res.notes.append("No comparisons selected.")
        return
    mode = res.settings.get('comparisons', COMPARE_ALL)
    k = len(hue_levels)
    if k >= 3 and mode in (COMPARE_ALL, COMPARE_CONTROL):
        # Prism: Tukey for all pairs, Dunnett vs the control, with the two-way ANOVA's pooled error; the
        # categories are one family by a Šídák step over them (CIs at the matching level)
        n_cat = 1 if _per_category(res) else len(x_levels)
        level = (1 - res.alpha) ** (1 / n_cat)
        idx = {h: i for i, h in enumerate(hue_levels)}
        for x in x_levels:
            means = [float(np.mean(cells[(x, h)])) for h in hue_levels]
            ns = [len(cells[(x, h)]) for h in hue_levels]
            if mode == COMPARE_ALL:
                got = tukey_pooled(means, ns, mse, dfr, [(idx[a], idx[b]) for a, b in hue_pairs], level)
                name, adj = "Tukey's multiple comparisons (two-way ANOVA)", "Tukey"
            else:
                c0 = idx[hue_pairs[0][0]]
                got = dunnett_pooled(means, ns, mse, dfr, c0, [idx[b] for _, b in hue_pairs], level)
                name, adj = "Dunnett's multiple comparisons (two-way ANOVA)", "Dunnett"
            for h1, h2 in hue_pairs:
                f = dict(got[(idx[h1], idx[h2])])
                p_within = f.pop("p_value")
                c = Comparison(x, h1, h2, test=name, p_value=_sidak(p_within, n_cat) if n_cat > 1 else p_within,
                               adjustment=(f"{adj} within the category, then Šídák across {n_cat} categories"
                                           if n_cat > 1 else adj),
                               n1=len(cells[(x, h1)]), n2=len(cells[(x, h2)]), **f)
                c.significance = pval_to_annotation(c.p_value, res.alpha)
                res.comparisons.append(c)
        how = "Tukey (all pairs)" if mode == COMPARE_ALL else "Dunnett (each vs the control)"
        res.notes.append(f"Groups are compared within each category by {how}, using the pooled residual variance "
                         f"of the two-way ANOVA (MS = {_fmt(mse)}, df = {_fmt(dfr)}), as GraphPad Prism does. "
                         + (f"All comparisons of the graph form one family: the p-values are also Šídák-adjusted "
                            f"across the {n_cat} categories, and the {1 - res.alpha:.0%} CIs hold for the whole graph. "
                            if n_cat > 1 else
                            "Each category is its own family (corrected within the category only). "
                            if len(x_levels) > 1 else "") + "All comparisons are two-sided.")
        _two_way_assumptions(res, cells, x_name, h_name)
        return
    m = len(hue_pairs) if _per_category(res) else len(pairs)
    tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-res.alpha) / m)) / 2, dfr)
    for x, h1, h2 in pairs:
        a, b = cells[(x, h1)], cells[(x, h2)]
        diff = float(np.mean(a) - np.mean(b))
        se = math.sqrt(mse * (1 / len(a) + 1 / len(b)))
        t = diff / se
        p_raw = float(2 * stats.t.sf(abs(t), dfr))
        c = Comparison(x, h1, h2, test="Šídák's multiple comparisons (two-way ANOVA)",
                       adjustment=f"Šídák (m={m})", p_unadjusted=p_raw,
                       p_value=float(-math.expm1(m * math.log1p(-p_raw))) if p_raw < 1 else 1.0,
                       statistic_name="t", statistic=float(t), df=dfr,
                       difference_name="Mean diff", difference=diff,
                       ci_low=diff - tcrit * se, ci_high=diff + tcrit * se, n1=len(a), n2=len(b))
        c.significance = pval_to_annotation(c.p_value, res.alpha)
        res.comparisons.append(c)
    res.notes.append(f"Groups are compared within each category using the pooled residual variance of the "
                     f"two-way ANOVA (MS = {_fmt(mse)}, df = {_fmt(dfr)}). p-values and {1 - res.alpha:.0%} CIs are "
                     + (f"Šídák-adjusted for the {m} comparison{'s' if m > 1 else ''} within each category (each "
                        "category is its own family)." if _per_category(res) and len(x_levels) > 1 else
                        f"Šídák-adjusted for all {m} comparisons in this graph (one family).")
                     + " All comparisons are two-sided.")
    _two_way_assumptions(res, cells, x_name, h_name)


def _two_way_assumptions(res, cells, x_name, h_name):
    bf = stats.levene(*[v for v in cells.values() if len(v) > 1], center='median')
    if np.isfinite(bf.pvalue) and bf.pvalue < 0.05:
        sds = [np.std(v, ddof=1) for v in cells.values() if len(v) > 1]
        res.warnings.append(f"The groups have clearly different variances (Brown-Forsythe test p = {format_p(bf.pvalue)}; "
                            f"SD ranges from {_fmt(min(sds))} to {_fmt(max(sds))}). The two-way ANOVA assumes equal "
                            "variances and its pooled error is unreliable here. Use 'Separate tests per category' "
                            "with Welch's t-test / Welch's ANOVA instead.")
    res.notes.insert(0, f"Two-way ANOVA with Type III sums of squares (factors: '{x_name}' and '{h_name}'). "
                        "It assumes independent values, normally distributed residuals and equal variances.")


def gg_epsilon(cov):
    """Greenhouse-Geisser epsilon of a covariance matrix of k repeated measures."""
    k = cov.shape[0]
    if k < 3:
        return 1.0
    c = np.linalg.qr(np.vstack([np.ones(k), np.eye(k)[:-1]]).T)[0][:, 1:]    # orthonormal contrasts
    m = c.T @ cov @ c
    tr = np.trace(m)
    den = (k - 1) * np.trace(m @ m)
    return float(min(1.0, max(1.0 / (k - 1), tr * tr / den))) if den > 0 else 1.0


def two_way_rm_table(y, levels_a, groups):
    """Split-plot ANOVA.  ``y``: {group: array (subjects × a)} complete; returns a dict of sums of squares,
    degrees of freedom, F, p (GG-corrected for the repeated factor) and the cell means / counts."""
    a = len(levels_a)
    allv = np.vstack([y[g] for g in groups])
    n_j = {g: y[g].shape[0] for g in groups}
    N = allv.shape[0]
    G = allv.mean()
    subj_mean = allv.mean(axis=1)
    group_of = np.concatenate([[j] * n_j[g] for j, g in enumerate(groups)])
    gm = np.array([y[g].mean() for g in groups])
    ss_b = float(sum(n_j[g] * a * (gm[j] - G) ** 2 for j, g in enumerate(groups)))
    ss_sb = float(a * np.sum((subj_mean - gm[group_of]) ** 2))
    cell = np.array([y[g].mean(axis=0) for g in groups])              # groups × a
    resid = allv - subj_mean[:, None] - cell[group_of] + gm[group_of][:, None]
    ss_asb = float(np.sum(resid ** 2))
    # repeated factor and interaction: type III (unweighted means over groups), from the within stratum
    import statsmodels.formula.api as smf
    from statsmodels.stats.anova import anova_lm
    dev = (allv - subj_mean[:, None]).ravel()
    df_m = pd.DataFrame({"d": dev, "a": np.tile(np.arange(a), N), "b": np.repeat(group_of, a)})
    model = smf.ols("d ~ C(a, Sum) + C(a, Sum):C(b, Sum)", data=df_m).fit()
    t3 = anova_lm(model, typ=3)
    ss_a = float(t3.loc["C(a, Sum)", "sum_sq"])
    ss_ab = float(t3.loc["C(a, Sum):C(b, Sum)", "sum_sq"])
    k = len(groups)
    df_b, df_sb = k - 1, N - k
    df_a, df_ab, df_asb = a - 1, (a - 1) * (k - 1), (a - 1) * (N - k)
    cov = sum((y[g] - y[g].mean(axis=0)).T @ (y[g] - y[g].mean(axis=0)) for g in groups) / df_sb
    eps = gg_epsilon(cov)
    ms = {"b": ss_b / df_b, "sb": ss_sb / df_sb, "a": ss_a / df_a, "ab": ss_ab / df_ab, "asb": ss_asb / df_asb}
    out = {"eps": eps, "ms": ms, "N": N, "cell": cell, "n": n_j,
           "ss": {"b": ss_b, "sb": ss_sb, "a": ss_a, "ab": ss_ab, "asb": ss_asb},
           "df": {"b": df_b, "sb": df_sb, "a": df_a, "ab": df_ab, "asb": df_asb}}
    out["F"] = {"b": ms["b"] / ms["sb"], "a": ms["a"] / ms["asb"], "ab": ms["ab"] / ms["asb"]}
    out["p"] = {"b": float(stats.f.sf(out["F"]["b"], df_b, df_sb)),
                "a": float(stats.f.sf(out["F"]["a"], df_a * eps, df_asb * eps)),
                "ab": float(stats.f.sf(out["F"]["ab"], df_ab * eps, df_asb * eps))}
    out["p_sphericity"] = {"a": float(stats.f.sf(out["F"]["a"], df_a, df_asb)),
                           "ab": float(stats.f.sf(out["F"]["ab"], df_ab, df_asb))}
    return out


def _two_way_rm_anova(res, data, x_col, hue_col, value_col, subject_col, x_levels, hue_levels):
    """Two-way ANOVA with repeated measures over the X categories (each subject measured at every X,
    and belonging to one group), Greenhouse-Geisser corrected; Šídák comparisons of the groups at each X
    with the error of that X alone (the groups' pooled variance there, df = subjects − groups). A within-cell
    error pooled over all X assumes the scatter is the same at every X; when it grows over X (common over
    time) that makes the comparisons at the noisy X too liberal (family-wise error 0.08–0.12 in simulation)."""
    x_name, h_name = res.x_label or x_col, res.hue_label or hue_col
    d = data[np.isfinite(data[value_col].to_numpy(dtype=float))]
    d = d[d[subject_col].notna()]
    shared = d.groupby(subject_col)[hue_col].nunique()
    y, wide_all, dropped, n_subj = {}, {}, [], 0
    for h in hue_levels:
        sub = d[d[hue_col] == h]
        wide = sub.pivot_table(index=subject_col, columns=x_col, values=value_col, aggfunc="mean")
        wide = wide.reindex(columns=[x for x in x_levels if x in wide.columns])
        full = wide.reindex(columns=x_levels).dropna()
        dropped += [str(s) for s in wide.index if s not in full.index]
        y[h] = full.to_numpy(dtype=float)
        wide_all[h] = wide.reindex(columns=x_levels)
        n_subj += len(full)
        for x in x_levels:
            v = sub.loc[sub[x_col] == x, value_col].to_numpy(dtype=float)
            if len(v):
                res.descriptives.append(_describe(x, h, v))
    error = ""
    if (shared > 1).any():
        error = ("each subject must belong to one group (the same subject ID appears in several groups: "
                 + ", ".join(map(str, list(shared[shared > 1].index)[:5])) + "). Give the subjects of each "
                 "group their own IDs; designs where every subject gets every treatment are not supported.")
    elif dropped:
        _two_way_rm_mixed(res, wide_all, x_levels, hue_levels, x_name, h_name, subject_col, dropped)
        return
    elif any(len(v) < 2 for v in y.values()):
        error = "every group needs at least 2 subjects measured at every X category."
    if error:
        res.omnibus.append(OmnibusTest(None, "Two-way repeated measures ANOVA", error=error))
        return
    t = two_way_rm_table(y, x_levels, hue_levels)
    eps = t["eps"]
    for key, name, n_levels in (("ab", f"Interaction ({x_name} × {h_name})", 0),
                                ("a", f"{x_name} (repeated)", len(x_levels)),
                                ("b", f"{h_name} (between subjects)", len(hue_levels))):
        within = key != "b"
        df1 = t["df"][key] * (eps if within else 1)
        df2 = t["df"]["asb" if within else "sb"] * (eps if within else 1)
        o = OmnibusTest(None, f"Two-way RM ANOVA – {name}", statistic_name="F", statistic=float(t["F"][key]),
                        df1=float(df1), df2=float(df2), p_value=t["p"][key],
                        n_groups=n_levels or len(x_levels) * len(hue_levels), n_total=n_subj)
        o.significance = pval_to_annotation(o.p_value, res.alpha)
        res.omnibus.append(o)
    dfwc = float(sum(len(v) - 1 for v in y.values()))               # subjects − groups
    mswc = [float(sum(((v[:, i] - v[:, i].mean()) ** 2).sum() for v in y.values()) / dfwc)
            for i in range(len(x_levels))]                          # error at each X alone
    hue_names = [res.label(h) for h in hue_levels]
    chosen = wanted_pairs(hue_names, res.settings)
    hue_pairs = ([(hue_levels[i], hue_levels[j]) for i, j in chosen] if chosen is not None
                 else list(itertools.combinations(hue_levels, 2)))
    pairs = [(i, x, h1, h2) for i, x in enumerate(x_levels) for h1, h2 in hue_pairs]
    m = len(hue_pairs) if _per_category(res) else len(pairs)
    tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-res.alpha) / m)) / 2, dfwc) if m else math.nan
    gi = {h: j for j, h in enumerate(hue_levels)}
    for i, x, h1, h2 in pairs:
        n1, n2 = t["n"][h1], t["n"][h2]
        diff = float(t["cell"][gi[h1], i] - t["cell"][gi[h2], i])
        se = math.sqrt(mswc[i] * (1 / n1 + 1 / n2))
        tv = diff / se if se > 0 else math.nan
        p_raw = float(2 * stats.t.sf(abs(tv), dfwc))
        c = Comparison(x, h1, h2, test="Šídák's multiple comparisons (two-way RM ANOVA)",
                       adjustment=f"Šídák (m={m})", p_unadjusted=p_raw,
                       p_value=_sidak(p_raw, m),
                       statistic_name="t", statistic=float(tv), df=float(dfwc), difference_name="Mean diff",
                       difference=diff, ci_low=diff - tcrit * se, ci_high=diff + tcrit * se, n1=n1, n2=n2)
        if not se > 0:
            c.p_value = c.p_unadjusted = c.ci_low = c.ci_high = NAN
            c.error = f"no variation within the groups at this '{x_name}' category: no test"
        c.significance = pval_to_annotation(c.p_value, res.alpha)
        res.comparisons.append(c)
    res.notes.append(
        f"Two-way ANOVA with repeated measures over '{x_name}': each subject ('{subject_col}') belongs to one "
        f"'{h_name}' group and is measured at every '{x_name}' category ({n_subj} subjects). The repeated factor "
        f"and the interaction are Greenhouse-Geisser corrected (ε = {eps:.3f}; assuming sphericity: p = "
        f"{format_p(t['p_sphericity']['a'])} and {format_p(t['p_sphericity']['ab'])}); '{h_name}' is tested "
        f"against the variation between subjects.")
    res.notes.append(
        f"Groups are compared at each '{x_name}' category with the error of that category alone (the groups' "
        f"pooled variance there, df = {_fmt(dfwc)}), so a scatter that changes over '{x_name}' does not make "
        f"them too liberal; p-values and {1 - res.alpha:.0%} CIs are Šídák-adjusted "
        + (f"for the {m} comparison{'s' if m > 1 else ''} at each category (each category is its own family)."
           if _per_category(res) and len(x_levels) > 1 else f"for all {m} comparisons (one family)."))


def _two_way_rm_mixed(res, wide_all, x_levels, hue_levels, x_name, h_name, subject_col, incomplete):
    """Two-way repeated measures with missing values: REML mixed model (random intercept per subject,
    Satterthwaite df, type III tests as R's lmerTest) using every available value; the groups are compared at
    each X with the error of that X alone, from the subjects measured there (as with complete data)."""
    from . import mixed
    vals, a_idx, b_idx, subj = [], [], [], []
    for gi, h in enumerate(hue_levels):
        w = wide_all[h]
        for sid, row in w.iterrows():
            for xi, v in enumerate(row.to_numpy(dtype=float)):
                if np.isfinite(v):
                    vals.append(v), a_idx.append(gi), b_idx.append(xi), subj.append(f"{gi}\x00{sid}")
    n_subj = len(set(subj))
    error = ""
    try:
        fit, tests = mixed.two_way(np.array(vals), np.array(a_idx), np.array(b_idx), np.array(subj),
                                   len(hue_levels), len(x_levels))
    except (mixed.MixedError, np.linalg.LinAlgError) as e:
        error = f"mixed-effects model: {e}"
    if error:
        res.omnibus.append(OmnibusTest(None, "Two-way repeated measures (mixed-effects model)", error=error))
        return
    for key, name, n_levels in (("ab", f"Interaction ({x_name} × {h_name})", 0),
                                ("b", f"{x_name} (repeated)", len(x_levels)),
                                ("a", f"{h_name} (between subjects)", len(hue_levels))):
        F, q, ddf, p = tests[key]
        o = OmnibusTest(None, f"Mixed-effects model – {name}", statistic_name="F", statistic=float(F),
                        df1=float(q), df2=float(ddf), p_value=float(p),
                        n_groups=n_levels or len(x_levels) * len(hue_levels), n_total=len(vals))
        o.significance = pval_to_annotation(o.p_value, res.alpha)
        res.omnibus.append(o)
    hue_names = [res.label(h) for h in hue_levels]
    chosen = wanted_pairs(hue_names, res.settings)
    hue_pairs = ([(hue_levels[i], hue_levels[j]) for i, j in chosen] if chosen is not None
                 else list(itertools.combinations(hue_levels, 2)))
    pairs = [(i, x, h1, h2) for i, x in enumerate(x_levels) for h1, h2 in hue_pairs]
    m = len(hue_pairs) if _per_category(res) else len(pairs)
    for i, x, h1, h2 in pairs:
        at_x = {h: wide_all[h].iloc[:, i].dropna().to_numpy(dtype=float) for h in hue_levels}
        dfx = float(sum(len(v) - 1 for v in at_x.values() if len(v)))
        a, b = at_x[h1], at_x[h2]
        c = Comparison(x, h1, h2, test="Šídák's multiple comparisons (two-way RM, mixed-effects model)",
                       adjustment=f"Šídák (m={m})", n1=len(a), n2=len(b))
        if len(a) == 0 or len(b) == 0 or dfx < 1:
            c.error = f"too few subjects measured at this '{x_name}' category: no test"
        else:
            msx = sum(((v - v.mean()) ** 2).sum() for v in at_x.values() if len(v)) / dfx
            diff = float(a.mean() - b.mean())
            se = math.sqrt(msx * (1 / len(a) + 1 / len(b)))
            if se > 0:
                tv = diff / se
                p_raw = float(2 * stats.t.sf(abs(tv), dfx))
                tcrit = stats.t.ppf(1 - (-math.expm1(math.log1p(-res.alpha) / m)) / 2, dfx)
                c.p_value, c.p_unadjusted = _sidak(p_raw, m), p_raw
                c.statistic_name, c.statistic, c.df = "t", float(tv), dfx
                c.difference_name, c.difference = "Mean diff", diff
                c.ci_low, c.ci_high = diff - tcrit * se, diff + tcrit * se
            else:
                c.error = f"no variation within the groups at this '{x_name}' category: no test"
        c.significance = pval_to_annotation(c.p_value, res.alpha)
        res.comparisons.append(c)
    k = len(incomplete)
    res.notes.append(
        f"Two-way repeated measures over '{x_name}' with missing values: {k} subject{'s' if k != 1 else ''} "
        f"{'are' if k != 1 else 'is'} not measured at every '{x_name}' category ({', '.join(incomplete[:6])}"
        f"{' …' if k > 6 else ''}), so a mixed-effects model (REML, random intercept per subject; type III F "
        f"tests with Satterthwaite df, as R's lmerTest) replaces the RM ANOVA and uses all {len(vals)} values of "
        f"the {n_subj} subjects. It assumes sphericity (no Greenhouse-Geisser correction is defined for "
        f"incomplete data); SD between subjects {math.sqrt(fit.s2_subject):.4g}, residual "
        f"{math.sqrt(fit.s2_residual):.4g}.")
    res.notes.append(
        f"Groups are compared at each '{x_name}' category with the error of that category alone, from the "
        f"subjects measured there, so a scatter that changes over '{x_name}' does not make them too liberal; "
        f"p-values and {1 - res.alpha:.0%} CIs are Šídák-adjusted "
        + (f"for the {m} comparison{'s' if m > 1 else ''} at each category (each category is its own family)."
           if _per_category(res) and len(x_levels) > 1 else f"for all {m} comparisons (one family)."))


def _add_design_notes(res, s, n_blocks):
    anova_type, posthoc_type, test_type = s['anova_type'], s['posthoc_type'], s['test_type']
    uses_two = any(c.test in TTEST_LABELS.values() for c in res.comparisons)
    uses_multi = bool(res.omnibus)
    subject = s.get('subject_col')

    if (uses_two and test_type in PAIRED_TWO_SAMPLE) or (uses_multi and anova_type in REPEATED_OMNIBUS):
        if subject:
            res.notes.append(f"Paired / repeated-measures design: values with the same '{subject}' are matched "
                             f"(the same subject or experiment in every group). Those without a value in every "
                             f"group are excluded.")
        else:
            res.notes.append("Paired / repeated-measures design: no subject column is set, so values are matched "
                             "by their order within each group (the n-th value of one group is paired with the "
                             "n-th value of the other groups). Rows with a missing value in any group are "
                             "excluded. To match by ID, choose the column that names the subject as Replicate "
                             "(Format › Data).")
    planned = s.get('comparisons', COMPARE_ALL) != COMPARE_ALL
    if uses_multi and planned:
        what = "each group with the control" if s.get('comparisons') == COMPARE_CONTROL else "the selected pairs"
        res.notes.append(f"After the ANOVA only {what} {'is' if 'control' in what else 'are'} compared, so the multiple-comparison correction "
                         "covers fewer comparisons than all pairs (more power). The test follows from the "
                         "ANOVA type: Dunnett (one-way ANOVA vs control), Šídák (pooled variance, "
                         "paired or Wilcoxon tests), Dunnett's T3 (Welch's ANOVA) or Dunn (Kruskal-Wallis). The post-hoc setting is not used.")
    elif uses_multi:
        if anova_type in REPEATED_OMNIBUS and posthoc_type not in BLOCKED_POSTHOC | {PAIRED_POSTHOC}:
            res.warnings.append(f"{posthoc_type} treats the groups as independent and ignores the pairing "
                                f"used by the {ANOVA_LABELS[anova_type]}.")
        if anova_type in NONPARAMETRIC_OMNIBUS and posthoc_type not in NONPARAMETRIC_POSTHOC | {PAIRED_POSTHOC}:
            res.warnings.append(f"A parametric post-hoc test ({posthoc_type}) follows a non-parametric omnibus "
                                f"test ({ANOVA_LABELS[anova_type]}).")
        if anova_type not in NONPARAMETRIC_OMNIBUS and posthoc_type in NONPARAMETRIC_POSTHOC:
            res.warnings.append(f"A non-parametric post-hoc test ({posthoc_type}) follows a parametric omnibus "
                                f"test ({ANOVA_LABELS[anova_type]}).")
        res.notes.append("Post-hoc p-values are adjusted for multiple comparisons by the post-hoc method "
                         "(see 'Adjusted by').")
    if uses_two and s['alternative'] != 'two-sided':
        res.notes.append(f"One-sided test ('{s['alternative']}'): the alternative hypothesis is "
                         f"Group 1 {'<' if s['alternative'] == 'less' else '>'} Group 2.")


def _correct_across_categories(res, n_blocks):
    """Separate-tests mode: apply the selected correction across the per-category two-group tests."""
    if n_blocks < 2:
        return
    two_group = [c for c in res.comparisons if c.test in TTEST_LABELS.values() and np.isfinite(c.p_value)]
    has_multi = bool(res.omnibus)
    if res.settings['grouped_analysis'] == GROUPED_SEPARATE_FDR:
        # Benjamini-Hochberg over every comparison of the graph. With 3+ groups each p-value is first adjusted
        # within its category by the post-hoc test (the family-wise error inside a category stays controlled),
        # so the FDR step over them is conservative.
        tested = [c for c in res.comparisons if np.isfinite(c.p_value)]
        cats = {c.category for c in tested}
        if len(tested) > 1 and len(cats) > 1:
            m = len(tested)
            for c, q in zip(tested, _bh([c.p_value for c in tested])):
                within = c.adjustment not in ("none", "") and has_multi
                if not np.isfinite(c.p_unadjusted) and c.test in TTEST_LABELS.values():
                    c.p_unadjusted = c.p_value
                c.p_value = float(q)
                c.adjustment = (f"{c.adjustment} within the category, then FDR (Benjamini-Hochberg, m={m})"
                                if within else f"FDR (Benjamini-Hochberg, m={m})")
                c.significance = pval_to_annotation(c.p_value, res.alpha)
            res.notes.append(
                f"A separate test is run within each of the {n_blocks} categories. The p-values"
                + (" (adjusted within each category by the post-hoc test)" if has_multi else "")
                + f" are adjusted across all {m} comparisons of the graph for the false discovery rate "
                f"(Benjamini-Hochberg): they are q-values, and among the comparisons with q ≤ {res.alpha:g} the "
                f"expected share of false discoveries is at most {res.alpha:.0%}. Suited to a screen of many "
                f"categories; the {ci_label(res.alpha)}s are for each category on its own.")
    elif res.settings['grouped_analysis'] == GROUPED_SEPARATE_HOLM and has_multi:
        # 3+ groups: each category's post-hoc p-values are already adjusted within the category; a Šídák
        # step over the categories (independent data) makes the whole graph one family, as for 2 groups
        cats = {c.category for c in res.comparisons if np.isfinite(c.p_value)}
        n_cat = len(cats)
        if n_cat > 1:
            for c in res.comparisons:
                if np.isfinite(c.p_value):
                    if not np.isfinite(c.p_unadjusted) and c.test in TTEST_LABELS.values():
                        c.p_unadjusted = c.p_value
                    c.p_value = _sidak(c.p_value, n_cat)
                    c.adjustment = (f"{c.adjustment} within the category, then Šídák across {n_cat} categories"
                                    if c.adjustment not in ("none", "") else f"Šídák across {n_cat} categories")
                    c.significance = pval_to_annotation(c.p_value, res.alpha)
        res.notes.append(f"A separate test is run within each of the {n_blocks} categories. The p-values are adjusted "
                         f"within each category and then across the {n_cat} categories (Šídák), so all comparisons "
                         "of the graph form one family. Confidence intervals are adjusted within each category only.")
    elif res.settings['grouped_analysis'] == GROUPED_SEPARATE_HOLM and len(two_group) > 1:
        m = len(two_group)
        for c, p_adj in zip(two_group, _holm_sidak([c.p_value for c in two_group])):
            c.p_unadjusted, c.p_value = c.p_value, float(p_adj)
            c.adjustment = f"Holm-Šídák (m={m})"
            c.significance = pval_to_annotation(c.p_value, res.alpha)
        res.notes.append(f"A separate test is run within each of the {n_blocks} categories. The two-group "
                         f"p-values are Holm-Šídák adjusted across the {m} categories (one family per graph). The "
                         f"{ci_label(res.alpha)}s are for each category on its own (Holm-Šídák has no matching "
                         "simultaneous intervals).")
    elif has_multi:
        res.family_question = True
        res.notes.append(f"A separate ANOVA + post-hoc test is run within each of the {n_blocks} categories. "
                         "Post-hoc p-values are adjusted for the comparisons within each category, not across "
                         "categories (each category is its own family).")
    else:
        res.notes.append(f"A separate test is run within each of the {n_blocks} categories; p-values are "
                         "not adjusted across categories.")


# ----------------------------------------------------------------------------
# Public entry point
# ----------------------------------------------------------------------------

def calculate_statistics(df, x_col, value_col, hue_col=None, settings=None,
                         x_order=None, hue_order=None, labels=None, value_label=None,
                         x_label=None, hue_label=None):
    """Run all statistics for one plot.

    Ungrouped data (no ``hue_col`` or a single group): compares the x categories.
    Two groups -> the selected two-group test; more -> selected ANOVA + post-hoc.

    Grouped data (two or more groups), depending on ``settings['grouped_analysis']``:
    the ungrouped logic applied separately within each category, Holm-Šídák
    corrected across categories (default) or uncorrected, or a two-way ANOVA +
    Šídák comparisons within each category.

    Args:
        df: data exactly as plotted.
        x_col, value_col, hue_col: column names.
        settings: dict with alpha_level, test_type, alternative, anova_type, posthoc_type,
            grouped_analysis and subject_col (column with subject IDs for paired tests).
        x_order, hue_order: optional level order (defaults to seaborn's order).
        labels: optional {raw value: display label} for x categories / groups.
        value_label, x_label, hue_label: display names of the columns.

    Returns:
        StatsResult
    """
    s = {**DEFAULT_SETTINGS, **{k: v for k, v in (settings or {}).items() if v not in (None, "")}}
    s['grouped_analysis'] = LEGACY_OPTIONS.get(s['grouped_analysis'], s['grouped_analysis'])
    if s.get('subject_col') in (NO_SUBJECT, "None"):
        s['subject_col'] = None
    if s['grouped_analysis'] not in GROUPED_OPTIONS:
        s['grouped_analysis'] = GROUPED_SEPARATE_RAW
    try:
        alpha = float(s['alpha_level'])
    except (TypeError, ValueError):
        alpha = 0.05
    res = StatsResult(x_col=x_col, value_col=value_col, hue_col=hue_col, alpha=alpha, settings=s,
                      value_label=value_label or str(value_col), x_label=x_label or str(x_col),
                      hue_label=hue_label or (str(hue_col) if hue_col else ""), labels=dict(labels or {}))

    if df is None or x_col not in df.columns or value_col not in df.columns:
        res.error = "The data needed for statistics is not available."
        return res
    if hue_col is not None and hue_col not in df.columns:
        hue_col = res.hue_col = None
    subject_col = s['subject_col']
    if subject_col and subject_col not in df.columns:
        res.error = f"The subject column '{subject_col}' is not in the plotted data."
        return res
    if subject_col and subject_col in (x_col, hue_col, value_col):
        res.error = f"The subject column '{subject_col}' must differ from the X, group and value columns."
        return res

    cols = [x_col, value_col] + ([hue_col] if hue_col else []) + ([subject_col] if subject_col else [])
    data = df.loc[:, list(dict.fromkeys(cols))].copy()
    data[value_col] = pd.to_numeric(data[value_col], errors='coerce')
    data = data[data[x_col].notna()]
    if hue_col:
        data = data[data[hue_col].notna()]

    x_levels = _level_order(data[x_col], x_order)
    hue_levels = _level_order(data[hue_col], hue_order) if hue_col else []

    raw_data = None
    if s.get('log_scale') in (True, "True", "true", 1):
        v = data[value_col]
        bad = int(((v <= 0) & v.notna()).sum())
        if bad:
            res.error = (f"A log scale needs values above 0, but {bad} value{'s are' if bad > 1 else ' is'} 0 or "
                         "below (for example after subtracting a background). Turn off 'Compare on a log scale' "
                         "in Format › Statistics, or analyse the values before the subtraction.")
            return res
        raw_data = data.copy()
        data[value_col] = np.log(v)
        res.log_scale = True
        if s['test_type'] == RATIO_PAIRED:          # already on a log scale: the paired t-test of the logs
            s['test_type'] = "Paired t-test"

    def split(sub, col, levels):
        raw = {g: sub.loc[sub[col] == g, value_col].to_numpy(dtype=float) for g in levels}
        subj = {g: sub.loc[sub[col] == g, subject_col].to_numpy() for g in levels} if subject_col else None
        return raw, subj

    if len(hue_levels) > 1:
        res.structure = 'grouped'
        if s['grouped_analysis'] == GROUPED_TWO_WAY_RM and len(x_levels) > 1:
            if not subject_col:
                res.omnibus.append(OmnibusTest(None, "Two-way repeated measures ANOVA", error=(
                    "choose the column that names each subject (animal, donor, culture) as Replicate in "
                    "Format › Data: its values are measured at every X category.")))
            else:
                _two_way_rm_anova(res, data, x_col, hue_col, value_col, subject_col, x_levels, hue_levels)
        elif s['grouped_analysis'] == GROUPED_TWO_WAY and len(x_levels) > 1:
            _two_way_anova(res, data, x_col, hue_col, value_col, x_levels, hue_levels)
            chosen = [t for t in (s['test_type'], s['anova_type'])
                      if t in PAIRED_TWO_SAMPLE | REPEATED_OMNIBUS or "non-parametric" in t]
            if chosen or subject_col:
                res.warnings.append("Grouped data is analysed with an ordinary two-way ANOVA, which treats all "
                                    "values as independent and is parametric. The selected "
                                    + (" / ".join(chosen) if chosen else "subject column")
                                    + " is not used for grouped data. Choose 'Separate tests per category' "
                                    "to use it (repeated-measures two-way ANOVA is not available).")
        else:
            if s['grouped_analysis'] in (GROUPED_TWO_WAY, GROUPED_TWO_WAY_RM):
                res.notes.append("Only one category: the groups are compared with the selected t-test / ANOVA "
                                 "instead of a two-way ANOVA.")
            for x in x_levels:
                raw, subj = split(data[data[x_col] == x], hue_col, hue_levels)
                _analyze(res, raw, x, s, subj)
            _add_design_notes(res, s, len(x_levels))
            _correct_across_categories(res, len(x_levels))
    else:
        res.structure = 'ungrouped'
        raw, subj = split(data, x_col, x_levels)
        _analyze(res, raw, None, s, subj)
        _add_design_notes(res, s, 1)

    if raw_data is not None:
        _back_from_log(res, raw_data, x_col, hue_col, value_col)
    if not res.has_results and not res.error:
        res.error = "No statistical test could be performed (need at least two groups with data)."
    for n in dict.fromkeys(c.note for c in res.comparisons if c.note):
        res.notes.append(n)
    return res


def _back_from_log(res, raw, x_col, hue_col, value_col):
    """The tests ran on log values: descriptives of the original values (plus geometric mean and SD), and
    differences and their CIs back-transformed to ratios (group 1 / group 2)."""
    grouped = res.structure == 'grouped'
    for i, d in enumerate(res.descriptives):
        sel = (raw[x_col] == d.category) & (raw[hue_col] == d.group) if grouped else (raw[x_col] == d.group)
        v = _clean(raw.loc[sel, value_col].to_numpy(dtype=float))
        if not len(v):
            continue
        nd = _describe(d.category, d.group, v)
        lv = np.log(v)
        nd.geo_mean = float(np.exp(lv.mean()))
        nd.geo_sd = float(np.exp(lv.std(ddof=1))) if len(v) > 1 else NAN
        res.descriptives[i] = nd
    for c in res.comparisons:
        if c.difference_name in LOG_RATIO_NAMES:
            c.difference_name = LOG_RATIO_NAMES[c.difference_name]
            c.difference, c.ci_low, c.ci_high = (float(np.exp(x)) if np.isfinite(x) else x
                                                 for x in (c.difference, c.ci_low, c.ci_high))
        if c.effect_size_name in ("Cohen's d", "Cohen's dz", "Hedges' g"):
            c.effect_size_name += " (log scale)"
    res.notes.insert(0, "Log scale: the tests compare the logarithms of the values, so effects are fold changes. "
                        "Differences are given as ratios (group 1 / group 2) of geometric means with their "
                        f"{ci_label(res.alpha)}; a ratio of 1 means no difference.")


def export_statistics(result, path):
    """Write all result tables to an .xlsx workbook (one sheet per table) or a .csv file."""
    tables = result.to_tables()
    if str(path).lower().endswith(".csv"):
        with open(path, "w", newline="", encoding="utf-8") as f:
            for name, table in tables.items():
                f.write(f"# {name}\n")
                table.to_csv(f, index=False)
                f.write("\n")
    else:
        with pd.ExcelWriter(path) as writer:
            for name, table in tables.items():
                table.to_excel(writer, sheet_name=name[:31], index=False)


def one_sample_vs_reference(df, x_col, value_col, control, mu, x_order=None, alpha=0.05, value_label=None,
                            x_label=None, alternative="two-sided", hue_col=None, hue_order=None,
                            test="One-sample t-test", normalised=True, zeros=ZEROS_WILCOXON):
    """Each condition (each category, or each category × group) against a fixed value ``mu``: one-sample
    t-tests or Wilcoxon signed-rank tests, Holm-Šídák corrected across the conditions.

    ``control``: a category left out (it was normalised to exactly ``mu`` per replicate, so it has no
    variance and cannot be tested); ``normalised`` says so in the report."""
    s = {**DEFAULT_SETTINGS, "alpha_level": alpha, "alternative": alternative, "comparisons": COMPARE_VALUE}
    grouped = bool(hue_col) and hue_col in df.columns
    res = StatsResult(x_col=x_col, value_col=value_col, hue_col=hue_col if grouped else None, alpha=alpha,
                      settings=s, value_label=value_label or str(value_col), x_label=x_label or str(x_col),
                      structure="grouped" if grouped else "ungrouped")
    levels = _level_order(df[x_col], x_order)
    groups = _level_order(df[hue_col], hue_order) if grouped else [None]
    if test == ONE_SAMPLE_AUTO:
        test = RATIO_ONE_SAMPLE if normalised and mu > 0 else "One-sample t-test"
    wilcoxon = test.startswith("Wilcoxon")
    ratio = test == RATIO_ONE_SAMPLE
    if ratio and not mu > 0:
        res.error = f"The ratio t-test compares logarithms: the reference value must be above 0 (it is {mu:g})."
        return res
    name = (f"Wilcoxon signed-rank test vs {mu:g}" if wilcoxon else
            f"Ratio t-test vs {mu:g} (log scale)" if ratio else f"One-sample t-test vs {mu:g}")
    ctrl = next((lv for lv in levels if control is not None and str(lv) == str(control)), control)
    ref = ctrl if control is not None else f"{mu:g}"       # brackets from the control, or stars above
    tests = []
    for lv in levels:
        for g in groups:
            mask = df[x_col] == lv
            if grouped:
                mask &= df[hue_col] == g
            v = _clean(df.loc[mask, value_col].to_numpy(dtype=float))
            if not len(v):
                continue
            res.descriptives.append(_describe(lv if grouped else None, g if grouped else lv, v))
            if control is not None and str(lv) == str(control):
                continue
            c = Comparison(lv if grouped else None, ref, g if grouped else lv, test=name, n1=0, n2=len(v),
                           difference_name=("Median − reference" if wilcoxon else
                                            "Geometric mean / reference" if ratio else "Mean − reference"))
            if len(v) < 2 or np.std(v) == 0:
                c.error = "needs at least 2 values that are not all identical"
            elif ratio and np.any(v <= 0):
                c.error = "the ratio t-test needs values above 0 (it compares logarithms)"
            elif ratio:
                lv_ = np.log(v / mu)
                r = stats.ttest_1samp(lv_, 0.0, alternative=alternative)
                ci = r.confidence_interval(1 - alpha)          # one-sided test: one-sided bound, as the p
                c.statistic_name, c.statistic, c.df = "t", float(r.statistic), float(len(v) - 1)
                c.p_value = float(r.pvalue)
                c.difference = float(np.exp(lv_.mean()))
                c.ci_low, c.ci_high = float(np.exp(ci.low)), float(np.exp(ci.high))
            elif wilcoxon:
                d = paired_differences(v, mu)
                if np.all(d == 0):
                    c.error = "all values equal the reference"
                else:
                    r = wilcoxon_signed_rank(v, mu, alternative=alternative, zeros=zeros)
                    c.statistic_name, c.statistic = "W", float(r.statistic)
                    c.p_value, c.difference = float(r.pvalue), float(np.median(v) - mu)
            else:
                r = stats.ttest_1samp(v, mu, alternative=alternative)
                ci = r.confidence_interval(1 - alpha)          # one-sided test: one-sided bound, as the p
                diff = float(v.mean() - mu)
                c.statistic_name, c.statistic, c.df = "t", float(r.statistic), float(len(v) - 1)
                c.p_value, c.difference = float(r.pvalue), diff
                c.ci_low, c.ci_high = float(ci.low) - mu, float(ci.high) - mu
                c.effect_size_name, c.effect_size = "Cohen's d", float((v.mean() - mu) / v.std(ddof=1))
            tests.append(c)
    ok = [c for c in tests if not c.error]
    if ok:
        m = len(ok)
        for c, p in zip(ok, _holm_sidak([c.p_value for c in ok])):
            c.p_unadjusted, c.p_value = c.p_value, float(p)
            c.adjustment = f"Holm-Šídák (m={m})" if m > 1 else "none"
    for c in tests:
        c.significance = pval_to_annotation(c.p_value, alpha)
        res.comparisons.append(c)
    how = ("Wilcoxon signed-rank test" if wilcoxon else
           "ratio t-test (one-sample t-test of log(value / reference) against 0; with values normalised to each "
           "replicate's own control this is Prism's ratio paired t-test)" if ratio else "one-sample t-test")
    if normalised and control is not None:
        res.notes.append(f"Every replicate was normalised to its own control, so the control is exactly {mu:g} with "
                         f"no variance. Each condition is therefore compared with {mu:g} by a {how} on the "
                         "replicate values; p-values are Holm-Šídák adjusted across the conditions. The test "
                         "settings for two or more groups are not used.")
    else:
        res.notes.append(f"Each {'category and group' if grouped else 'group'} is compared with the fixed value "
                         f"{mu:g} by a {how}; p-values are Holm-Šídák adjusted across the "
                         f"{len(ok)} test{'s' if len(ok) != 1 else ''}.")
    if len(ok) > 1 and not wilcoxon:
        res.notes.append(f"The {ci_label(alpha)}s are for each test on its own: Holm-Šídák adjusts the p-values "
                         "but has no matching simultaneous intervals, so an interval can exclude the reference "
                         "while the adjusted p is above the threshold. Together the intervals hold less often "
                         f"than {1 - alpha:.0%}.")
    if normalised and not ratio and not wilcoxon:
        res.notes.append("The values are ratios (% of control or fold change): a one-sample t-test on them treats "
                         "2-fold up (+100 %) and 2-fold down (−50 %) as different sizes. The ratio t-test (log "
                         "scale) is the usual choice for ratios (Format › Statistics › Test).")
    if not res.comparisons:
        res.error = "No condition besides the control." if control is not None else "No values to test."
    return res
