"""Advice on the choice of statistical test, from the data and the settings. GUI-free.

``hints`` looks at a finished analysis (a core.stats.StatsResult) and says where another, equally
reasonable choice would suit the data better or change the conclusion. ``recommend`` turns the
answers of the test wizard into settings. Neither ever changes a setting itself: a hint carries the
settings it suggests, and the user applies them.
"""
import math
from dataclasses import dataclass, field

import numpy as np

from .core import stats as st
from .guess import EXPERIMENT_WORDS, REPLICATE_WORDS

WELCH_T = "Welch's t-test (unpaired, unequal variances)"
STUDENT_T = "Student's t-test (unpaired, equal variances)"
MANN_WHITNEY = "Mann-Whitney U test (non-parametric)"
WILCOXON = "Wilcoxon signed-rank test (non-parametric)"
PAIRED_T = "Paired t-test"
ONE_WAY = "One-way ANOVA"
WELCH_ANOVA = "Welch's ANOVA"
RM_ANOVA = "Repeated measures ANOVA"
KRUSKAL = "Kruskal-Wallis H test (non-parametric)"
FRIEDMAN = "Friedman test (non-parametric)"
EQUAL_VARIANCE_POSTHOC = {"Tukey's HSD", "Scheffe's test"}
SHAPE_N = 10            # values per group needed to judge skew (fewer: too noisy)
SCREEN_CATEGORIES = 5   # categories tested on their own from which a correction across them is suggested
SD_RATIO = 3.0          # largest / smallest SD from which equal-variance tests mislead (variance ratio 9)
LOG_RANGE = 3.0         # means must span this factor before the SD-mean relation says anything
LOG_SLOPE = (0.6, 1.4)  # slope of log SD on log mean for multiplicative scatter (1: constant CV)
LOG_SLOPE_ADDITIVE = 0.3  # below this the SD does not grow with the mean
LOG_R = 0.7             # correlation of log SD with log mean needed to call the relation


@dataclass
class Hint:
    text: str
    kind: str = "info"              # info | warning
    action: dict = field(default_factory=dict)      # settings to apply (Statistics panel keys)
    button: str = ""                # label of the button that applies them


# ----------------------------------------------------------------------------
# Facts about the data
# ----------------------------------------------------------------------------

@dataclass
class Family:
    """The groups compared together: all groups, or the groups within one category."""
    category: object
    names: list
    n: list
    sd: list
    skew: list                      # Pearson's second skewness 3 (mean - median) / SD (None for n < 5)
    positive: bool                  # all values > 0

    @property
    def sd_ratio(self):
        sds = [s for s in self.sd if s is not None and np.isfinite(s) and s > 0]
        return max(sds) / min(sds) if len(sds) > 1 else 1.0

    @property
    def skewed(self):
        """Most groups clearly skewed the same way (|skew| > 0.6 in at least two thirds)."""
        sk = [s for s in self.skew if s is not None]
        if len(sk) < 2:
            return False
        pos, neg = sum(s > 0.6 for s in sk), sum(s < -0.6 for s in sk)
        return max(pos, neg) >= math.ceil(len(sk) * 2 / 3)


def families(res):
    """Families of groups from the descriptives of a StatsResult. On a log scale the spread and shape are
    those of the logarithms, which the tests compared."""
    by = {}
    for d in res.descriptives:
        key = d.category if res.structure == "grouped" else None
        by.setdefault(key, []).append(d)
    log = getattr(res, "log_scale", False)
    out = []
    for cat, ds in by.items():
        if log:
            sds = [math.log(d.geo_sd) if np.isfinite(d.geo_sd) and d.geo_sd > 1 else None for d in ds]
            skew = [3 * (math.log(d.geo_mean) - math.log(d.median)) / sd if d.n >= SHAPE_N and sd else None
                    for d, sd in zip(ds, sds)]
        else:
            sds = [float(d.sd) if d.sd is not None else None for d in ds]
            skew = [3 * (d.mean - d.median) / d.sd if d.n >= SHAPE_N and d.sd and np.isfinite(d.sd) and d.sd > 0
                    else None for d in ds]
        out.append(Family(cat, [str(d.group) for d in ds], [int(d.n) for d in ds], sds, skew,
                          all(np.isfinite(d.minimum) and d.minimum > 0 for d in ds)))
    return out


@dataclass
class Spread:
    """How the SD relates to the mean over all groups (cells) of a graph, on the original scale."""
    slope: float                # of log SD on log mean: 1 = constant CV (multiplicative), 0 = constant SD
    r: float                    # correlation of log SD with log mean
    span: float                 # largest / smallest mean
    cv_low: float               # smallest and largest CV (%)
    cv_high: float
    positive: bool              # every value above 0 (a log scale is possible)

    @property
    def multiplicative(self):
        return (self.positive and self.span >= LOG_RANGE and LOG_SLOPE[0] <= self.slope <= LOG_SLOPE[1]
                and self.r >= LOG_R)

    @property
    def additive(self):
        return self.span >= LOG_RANGE and self.slope < LOG_SLOPE_ADDITIVE

    def describe(self):
        return (f"the SD grows with the mean (CV {self.cv_low:.0f}–{self.cv_high:.0f} % while the means span "
                f"{_fmt_ratio(self.span)}-fold)")


def spread(res):
    """The Spread of a StatsResult's groups (None with fewer than 3 groups that have an SD)."""
    if res is None or not res.descriptives:
        return None
    ds = [d for d in res.descriptives if d.n >= 2 and np.isfinite(d.mean) and np.isfinite(d.sd)
          and d.mean > 0 and d.sd > 0]
    if len(ds) < 3:
        return None
    lm = np.log([d.mean for d in ds])
    ls = np.log([d.sd for d in ds])
    if np.ptp(lm) == 0:
        return None
    slope = float(np.polyfit(lm, ls, 1)[0])
    r = float(np.corrcoef(lm, ls)[0, 1]) if np.ptp(ls) > 0 else 0.0
    cv = [100 * d.sd / d.mean for d in ds]
    positive = all(np.isfinite(d.minimum) and d.minimum > 0 for d in res.descriptives)
    return Spread(slope, r, float(np.exp(np.ptp(lm))), min(cv), max(cv), positive)


def all_cells(res):
    """Every category × group cell as one family (the two-way ANOVA pools their variance)."""
    fams = families(res)
    return Family(None, [f"{f.category} / {n}" for f in fams for n in f.names], [n for f in fams for n in f.n],
                  [s for f in fams for s in f.sd], [s for f in fams for s in f.skew], all(f.positive for f in fams))


@dataclass
class Design:
    """How the values relate to a column of subjects or experiments, as far as the data show it.

    kind 'subject': every subject has one value in each group (the same animals, donors, …: paired);
    kind 'replicate': every experiment has several values in each group (cells, wells: the values of one
    experiment are not independent, n is the number of experiments)."""
    column: str
    kind: str
    units: int                      # subjects or experiments
    per_cell: float                 # values per unit and group (median)
    in_every_group: bool            # each unit has values in every group
    chosen: bool                    # it is the Replicate column already

    def describe(self, groups="group"):
        if self.kind == "subject":
            return (f"Column '{self.column}' has one value for each of its {self.units} subjects in every "
                    f"{groups}: the groups look like the same subjects measured repeatedly.")
        return (f"Column '{self.column}' names {self.units} experiments with about {self.per_cell:g} values each "
                f"per {groups}: values of one experiment are not independent replicates.")


def design(df, x, value, hue=None, replicate=None):
    """The Design suggested by the columns of ``df`` (None if no column looks like subjects or
    experiments). The Replicate column, if set, is examined first."""
    import pandas as pd
    if df is None or x not in df.columns or value not in df.columns:
        return None
    d = df[df[value].notna() & df[x].notna()]
    if hue and hue in d.columns:
        d = d[d[hue].notna()]
    cell = d[x].astype(str) if not hue or hue not in d.columns else d[x].astype(str) + "\x1f" + d[hue].astype(str)
    n_cells = cell.nunique()
    if n_cells < 2 or len(d) < 4:
        return None
    cands = [c for c in d.columns if c not in (x, value, hue)]
    cands.sort(key=lambda c: c != replicate)
    for c in cands:
        u = d[c]
        if u.isna().mean() > 0.2:
            continue
        levels = u.nunique()
        if levels < 2 or levels > len(d) / 2:
            continue
        if pd.api.types.is_numeric_dtype(u) and c != replicate and not REPLICATE_WORDS.search(str(c)):
            continue                       # numbers are measurements unless the name says ID
        counts = pd.crosstab(u, cell)
        present = (counts > 0).mean(axis=1)            # share of groups each unit has values in
        if present.mean() < 0.8:
            continue                       # units nested in groups (e.g. different animals per group)
        per = float(np.median(counts.values[counts.values > 0]))
        every = bool((present == 1).all())
        if per <= 1 and (counts.values <= 1).all():
            return Design(c, "subject", int(levels), 1.0, every, c == replicate)
        if per >= 2:
            return Design(c, "replicate", int(levels), per, every, c == replicate)
    return None


def _fmt_ratio(r):
    return f"{r:.0f}" if r >= 10 else f"{r:.1f}"


def min_p_mann_whitney(n1, n2):
    """Smallest two-sided p the exact Mann-Whitney test can give."""
    return min(1.0, 2 / math.comb(n1 + n2, n1))


def min_p_wilcoxon(n):
    """Smallest two-sided p the exact Wilcoxon signed-rank test can give with n pairs."""
    return min(1.0, 2 / 2 ** n)


# ----------------------------------------------------------------------------
# Hints on a finished analysis
# ----------------------------------------------------------------------------

def is_superplot(res):
    return res is not None and any(str(n).startswith("SuperPlot:") for n in res.notes)


def hints(res, rerun=None, design=None):
    """Hints for a StatsResult. ``rerun(changes)`` (optional) runs the same analysis with changed
    settings; it lets a hint say when another choice changes the conclusion. ``design`` (from
    ``design()``) tells what the other columns say about subjects and experiments."""
    if res is None or not res.descriptives or res.error:
        return []
    s = {**st.DEFAULT_SETTINGS, **(res.settings or {})}
    out = []
    fams = families(res)
    grouped = res.structure == "grouped"
    two_way = grouped and s["grouped_analysis"] == st.GROUPED_TWO_WAY and any(
        o.test.startswith("Two-way") for o in res.omnibus)
    k = max(len(f.names) for f in fams)
    paired = (s["test_type"] in st.PAIRED_TWO_SAMPLE if k == 2 else s["anova_type"] in st.REPEATED_OMNIBUS)
    n_min = min(min(f.n) for f in fams)

    # 0. what the columns say about subjects and experiments
    if design is not None and design.in_every_group:
        if design.kind == "replicate" and not design.chosen and not is_superplot(res):
            n_max = max(max(f.n) for f in fams)
            out.append(Hint(f"Up to {n_max} values per group come from only {design.units} experiments "
                            f"('{design.column}'). The test treats every value as an independent replicate, so its "
                            "n is far too large and its p-values far too small. With this column as Replicate the "
                            "statistics test one mean per experiment (the graph still shows every value).",
                            "warning", {"replicate": design.column}, f"Use '{design.column}' as Replicate"))
        elif (design.kind == "subject" or (design.kind == "replicate" and design.chosen)) and not paired \
                and k >= 2:
            separate = (st.GROUPED_SEPARATE_RAW, st.GROUPED_SEPARATE_HOLM, st.GROUPED_SEPARATE_FDR)
            action = {"replicate": design.column, "test_type": PAIRED_T, "anova_type": RM_ANOVA,
                      "posthoc_type": st.PAIRED_POSTHOC,
                      "grouped_analysis": s["grouped_analysis"] if s["grouped_analysis"] in separate
                      else st.GROUPED_SEPARATE_RAW}
            if EXPERIMENT_WORDS.search(str(design.column)):
                text = (f"Each of the {design.units} experiments in '{design.column}' has values in every group. "
                        "If the groups of one experiment were done together (the same day, culture or "
                        "transfection, e.g. induced and uninduced wells of one seeding), a paired test compares "
                        "them within each experiment and removes the differences between experiments: usually "
                        "much more power. If the numbers only label wells or cultures that were treated "
                        "independently, keep the tests for independent groups.")
            else:
                text = (design.describe() + " If so, a paired test removes the differences between subjects and "
                        "usually has much more power.")
            out.append(Hint(text, "info", action, "Use paired tests"))

    # 1a. multiplicative values (SD grows with the mean): means stay the default (Welch allows unequal
    # SDs); fold changes are pointed out as an option that depends on the question, not on the data
    sp = spread(res)
    means = (s["test_type"] not in (MANN_WHITNEY, WILCOXON)) if k == 2 and not two_way else \
        (two_way or s["anova_type"] not in st.NONPARAMETRIC_OMNIBUS)
    log_helps = False       # a log scale would make the cells' SDs similar (matters for pooled variances)
    if sp is not None and not res.log_scale and means and sp.multiplicative:
        log_helps = sp.cv_high / sp.cv_low < SD_RATIO
        out.append(Hint(sp.describe()[0].upper() + sp.describe()[1:] + ", as is usual for concentrations, "
                        "activities, expression levels and counts. Means ± SD with Welch's tests are fine for "
                        "this: they allow unequal SDs. Compare fold changes instead (Statistics › Scale: "
                        "Compare on a log scale) if your question is \u201cby how many fold?\u201d, e.g. "
                        "induction relative to a control, or values over several orders of magnitude. The "
                        "results are then ratios of geometric means (1 = no change).", "info"))
    if sp is not None and res.log_scale and sp.additive:
        out.append(Hint(f"The SD does not grow with the mean (CV {sp.cv_low:.0f}–{sp.cv_high:.0f} %): on a log "
                        "scale the groups with low values get the larger spread. Keep the log scale only if "
                        "effects are fold changes by nature.", "info", {"log_scale": False},
                        "Use the original scale"))

    # 1. the choice for grouped data changes the conclusion
    if grouped and rerun is not None and len(fams) > 1:
        out += _grouped_choice(res, s, rerun, two_way)

    # 2. unequal spread with a test that assumes equal variances
    if two_way and not any(h.action == {"grouped_analysis": st.GROUPED_SEPARATE_RAW}
                                            for h in out):
        cells = all_cells(res)
        ratio = cells.sd_ratio
        if ratio >= SD_RATIO:
            sds = [(x if x is not None and np.isfinite(x) else -1, n) for x, n in zip(cells.sd, cells.names)]
            where = max(sds)[1]
            scale = "On the log scale the" if res.log_scale else "The"
            out.append(Hint(f"{scale} SDs differ {_fmt_ratio(ratio)}-fold between the cells (largest in "
                            f"'{where}'): separate tests per category use each category's own variance instead "
                            "of a pooled one." + (" A category at the background level of the assay often has "
                                                  "the largest spread on a log scale; it can also be tested on "
                                                  "its own." if res.log_scale else "")
                            + (" Because the SD grows with the mean, comparing fold changes (log scale) "
                               "would also make the SDs similar." if log_helps else ""),
                            "warning", {"grouped_analysis": st.GROUPED_SEPARATE_RAW}, "Use separate tests"))
    if not two_way and not paired:
        bad = [f for f in fams if f.sd_ratio >= SD_RATIO]
        if bad:
            f = max(bad, key=lambda f: f.sd_ratio)
            where = f" in '{f.category}'" if grouped else ""
            if k == 2 and s["test_type"] == STUDENT_T:
                out.append(Hint(f"The SDs differ {_fmt_ratio(f.sd_ratio)}-fold{where}. Student's t-test assumes "
                                "equal variances; Welch's t-test does not and loses almost nothing when they "
                                "are equal.", "warning", {"test_type": WELCH_T}, "Use Welch's t-test"))
            elif k > 2 and s["anova_type"] not in st.NONPARAMETRIC_OMNIBUS:
                names = (["the ordinary one-way ANOVA"] if s["anova_type"] == ONE_WAY else []) + (
                    [s["posthoc_type"].replace("Scheffe's", "Scheffé's")]
                    if s["comparisons"] == st.COMPARE_ALL and s["posthoc_type"] in EQUAL_VARIANCE_POSTHOC else [])
                if names:
                    out.append(Hint(f"The SDs differ {_fmt_ratio(f.sd_ratio)}-fold{where}. "
                                    + (lambda t: t[0].upper() + t[1:])(" and ".join(names))
                                    + " assume" + ("s" if len(names) == 1 else "") + " equal variances; "
                                    "Welch's ANOVA with Dunnett's T3 does not.", "warning",
                                    {"anova_type": WELCH_ANOVA, "posthoc_type": "Dunnett's T3"},
                                    "Use Welch's ANOVA"))

    # 2b. many categories tested on their own: a screen needs a correction across them
    n_cat = len({c.category for c in res.comparisons if np.isfinite(c.p_value)})
    if (grouped and s["grouped_analysis"] == st.GROUPED_SEPARATE_RAW and n_cat >= SCREEN_CATEGORIES
            and any(c.p_value <= res.alpha for c in res.comparisons if np.isfinite(c.p_value))):
        out.append(Hint(f"{n_cat} categories are tested without a correction across them: with no effect anywhere, "
                        f"{1 - (1 - res.alpha) ** n_cat:.0%} of such graphs still show at least one significant "
                        "category. Right when each category is a conclusion of its own. If the conclusion rests on "
                        "the categories together, correct across them: the false discovery rate for a list of hits, "
                        "the family-wise error (Holm-Šídák) when any single hit is the claim (Test wizard or "
                        "Format › Statistics › Grouped data).", "info"))

    # 3. too few values
    if n_min < 2:
        out.append(Hint("A group has fewer than 2 values: it cannot be tested.", "warning"))
    elif n_min == 2:
        out.append(Hint("A group has only 2 values: any test has very little power, and the SD is "
                        "barely estimated. Read the result with care.", "warning"))
    # rank tests that can never reach significance
    alpha = float(s["alpha_level"])
    if k == 2 and s["test_type"] == MANN_WHITNEY:
        worst = min((f for f in fams if len(f.n) == 2), key=lambda f: -min_p_mann_whitney(*f.n), default=None)
        if worst and min_p_mann_whitney(*worst.n) > alpha:
            out.append(Hint(f"With n = {worst.n[0]} and {worst.n[1]}, the Mann-Whitney test cannot give "
                            f"p ≤ {alpha:g}, whatever the data (smallest possible p = "
                            f"{min_p_mann_whitney(*worst.n):.3g}). Welch's t-test can.", "warning",
                            {"test_type": WELCH_T}, "Use Welch's t-test"))
    if k == 2 and s["test_type"] == WILCOXON and min_p_wilcoxon(n_min) > alpha:
        out.append(Hint(f"With {n_min} pairs, the Wilcoxon signed-rank test cannot give p ≤ {alpha:g}, whatever "
                        f"the data (smallest possible p = {min_p_wilcoxon(n_min):.3g}). The paired t-test can.",
                        "warning", {"test_type": PAIRED_T}, "Use the paired t-test"))

    # 4. many groups, all pairs
    if k >= 5 and s["comparisons"] == st.COMPARE_ALL and not two_way:
        m = k * (k - 1) // 2
        out.append(Hint(f"{k} groups give {m} pairwise comparisons, and the correction for so many costs "
                        "power. If one group is a control, comparing each group with it needs only "
                        f"{k - 1} comparisons.", "info",
                        {"comparisons": st.COMPARE_CONTROL}, "Compare each with a control"))

    # 5. skewed data with a test of means
    parametric = (s["test_type"] not in (MANN_WHITNEY, WILCOXON)) if k == 2 else \
        (s["anova_type"] not in st.NONPARAMETRIC_OMNIBUS)
    if parametric and n_min >= SHAPE_N and sum(f.skewed for f in fams) * 2 > len(fams):
        rank = ({"test_type": WILCOXON if paired else MANN_WHITNEY} if k == 2 else
                {"anova_type": FRIEDMAN, "posthoc_type": "Conover's test (non-parametric)"} if paired else
                {"anova_type": KRUSKAL, "posthoc_type": "Dunn's test"})
        extra = (" Values that are all positive and skewed (concentrations, intensities, counts) are often "
                 "closer to normal on a log scale." if all(f.positive for f in fams) else "")
        out.append(Hint("Most groups are clearly skewed (mean and median far apart). Tests of means assume "
                        "roughly symmetric values; rank-based tests do not." + extra, "info", rank,
                        "Use rank-based tests"))
    return out


def _significant(res):
    return {(str(c.category), str(c.group1), str(c.group2)): c.p_value <= res.alpha
            for c in res.comparisons if not c.error and np.isfinite(c.p_value)}


def _grouped_choice(res, s, rerun, two_way):
    """Run the other analysis of grouped data; say so if it reaches other conclusions."""
    other = st.GROUPED_SEPARATE_RAW if two_way else st.GROUPED_TWO_WAY
    try:
        alt = rerun({"grouped_analysis": other})
    except Exception:          # noqa: BLE001 - advice must never break the analysis
        return []
    if alt is None or alt.error or (not two_way and not any(o.test.startswith("Two-way") for o in alt.omnibus)):
        return []
    now, then = _significant(res), _significant(alt)
    common = [key for key in now if key in then]
    flips = [key for key in common if now[key] != then[key]]
    if not flips:
        return []
    ratio = all_cells(res).sd_ratio
    name = "a two-way ANOVA (as GraphPad Prism does)" if not two_way else "separate tests per category"
    head = (f"With {name}, {sum(then[k] for k in common)} of {len(common)} comparisons would be significant "
            f"instead of {sum(now[k] for k in common)} (different: "
            + ", ".join(f"{c}: {a} vs {b}" if c not in ("None", "") else f"{a} vs {b}" for c, a, b in flips[:3])
            + (" …" if len(flips) > 3 else "") + "). ")
    if ratio >= SD_RATIO:
        why = (f"The SDs differ {_fmt_ratio(ratio)}-fold between the cells. The two-way ANOVA pools them into "
               "one variance, which makes low-variance categories look more significant and high-variance "
               "ones less; separate tests per category are more reliable here.")
        if two_way:
            return [Hint(head + why, "warning", {"grouped_analysis": other}, "Use separate tests")]
        return [Hint(head + why, "info")]
    why = ("The SDs are similar across the cells, so the two-way ANOVA is a fair choice: it pools them, which "
           "gives more power, and it also tests the interaction. Separate tests use each category's own data "
           "only.")
    return [Hint(head + why, "info", {"grouped_analysis": other},
                 "Use two-way ANOVA" if not two_way else "Use separate tests")]


# ----------------------------------------------------------------------------
# The test wizard
# ----------------------------------------------------------------------------

def recommend(paired, ranks, k, compare=st.COMPARE_ALL, control=None, two_way=None, design=None,
              superplot=False, across=False, log=False):
    """Settings and reasons from the wizard's answers.

    paired: the same subjects in every group; ranks: rank-based (non-parametric) tests;
    k: groups compared together; two_way: grouped data analysed with one two-way ANOVA (None: not
    grouped data). A two-way ANOVA here is ordinary (independent values, means): paired or rank-based
    answers keep separate tests per category. design / superplot: a subjects or experiments column
    (``design()``) and whether to test the experiment means (SuperPlot); they add 'replicate' and
    'kind' (graph settings) to the result. across: separate tests per category, corrected across the
    categories as well: True for the family-wise error (Holm-Šídák / Šídák: any hit on the graph is the
    claim), "fdr" for the false discovery rate (Benjamini-Hochberg: a list of hits is the claim). log: compare the logarithms (fold changes; not with
    ranks, which a log does not change)."""
    if two_way and (paired or ranks):
        two_way = False
    log = bool(log) and not ranks
    s, why = {"comparisons": compare, "log_scale": log}, []
    if control is not None:
        s["control"] = control
    two = k <= 2
    if superplot and design is not None:
        s.update(kind="Scatter dot", replicate=design.column)
        why.append(f"The {design.units} experiments in '{design.column}' are the replicates: a SuperPlot shows "
                   "every value, coloured by experiment, and tests the experiment means (n = number of "
                   "experiments; Lord et al. 2020).")
    elif paired and design is not None and design.kind == "subject":
        s["replicate"] = design.column
    units = "experiments" if superplot and design is not None else "subjects"
    if paired and ranks:
        s.update(test_type=WILCOXON, anova_type=FRIEDMAN, posthoc_type="Conover's test (non-parametric)")
        why.append(("Wilcoxon signed-rank test: " if two else "Friedman test with Conover's comparisons: ")
                   + f"the same {units} in every group, compared by ranks.")
    elif paired:
        s.update(test_type=PAIRED_T, anova_type=RM_ANOVA, posthoc_type=st.PAIRED_POSTHOC)
        why.append(("Paired t-test: " if two else "Repeated measures ANOVA with paired comparisons (Šídák): ")
                   + f"the same {units} in every group. Pairing removes the differences between {units}, "
                   "which usually gives much more power.")
    elif ranks:
        s.update(test_type=MANN_WHITNEY, anova_type=KRUSKAL, posthoc_type="Dunn's test")
        why.append(("Mann-Whitney test: " if two else "Kruskal-Wallis test with Dunn's comparisons: ")
                   + "independent groups compared by ranks, with no assumption about the shape of the data.")
    else:
        s.update(test_type=WELCH_T, anova_type=WELCH_ANOVA, posthoc_type="Dunnett's T3")
        why.append(("Welch's t-test: " if two else "Welch's ANOVA with Dunnett's T3: ")
                   + "independent groups compared by their means, without assuming equal variances (it "
                   "loses almost nothing when they are equal)."
                   + ("" if two else " Dunnett's T3 holds its false-positive rate with small groups (n = 3–6) "
                      "and is always at least as sensitive as Tamhane's T2; Games-Howell suits groups of "
                      "about 50 or more."))
    if log:
        why.append("On a log scale: the tests compare the logarithms of the values, so effects are fold changes "
                   "(ratios of geometric means with their confidence intervals). This suits values whose SD "
                   "grows with the mean, such as concentrations, activities, expression levels and counts.")
    if paired and "replicate" in s:
        why.append(f"Values are matched by '{s['replicate']}'.")
    if k > 2 or compare != st.COMPARE_ALL:
        if compare == st.COMPARE_CONTROL:
            why.append(f"Each group is compared with '{control}': fewer comparisons than all pairs, "
                       "so more power.")
        elif compare == st.COMPARE_SELECTED:
            why.append("Only the pairs you tick are compared (Statistics › Multiple comparisons › Pairs), "
                       "corrected for that number.")
        else:
            why.append(f"All {k * (k - 1) // 2} pairs are compared, corrected for that number.")
    if two_way is not None:
        s["grouped_analysis"] = (st.GROUPED_TWO_WAY if two_way else
                                 st.GROUPED_SEPARATE_FDR if across == "fdr" else
                                 st.GROUPED_SEPARATE_HOLM if across else st.GROUPED_SEPARATE_RAW)
        if two_way:
            why = why[1:]           # the tests for one category do not apply
            why.append("Grouped data: one two-way ANOVA tests both factors and their interaction, then compares "
                       "the groups within each category (Šídák), with the variance pooled over all cells.")
        elif across == "fdr":
            why.append("Grouped data: a separate test in each category (its own variance), then the false "
                       "discovery rate is controlled over all comparisons of the graph (Benjamini-Hochberg q-values): "
                       "among the hits, the expected share of false ones stays at most α. Suits a screen whose "
                       "result is a list of hits to follow up.")
        elif across:
            why.append("Grouped data: a separate test in each category (its own variance), then corrected "
                       "across the categories (Šídák; Holm-Šídák for two groups), so all comparisons of the "
                       "graph form one family: the chance of any false positive on the graph stays at α.")
        else:
            why.append("Grouped data: a separate test in each category, each category on its own (its own "
                       "variance; the post-hoc test corrects within the category). For a screen of many "
                       "categories, correct across them as well (Statistics › Grouped data).")
    return s, why
