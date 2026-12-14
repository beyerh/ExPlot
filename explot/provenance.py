"""Which Python package function computed each result, and the versions of those packages.

Most tests come straight from SciPy, statsmodels or scikit-posthocs. A few have no maintained Python
implementation (Dunnett's T3, Games-Howell, Tamhane's T2, repeated-measures ANOVA with the Greenhouse-Geisser
correction, the comparisons after a two-way ANOVA, Hodges-Lehmann intervals, ROUT, Gehan-Breslow ...):
those are ExPlot's own code built on SciPy's distributions, and are checked against R in tests/test_reference_r.py.
"""

import re

OWN = "ExPlot's own code"

# (pattern on the test name, how it was computed); first match wins
RULES = [
    (r"^Ratio paired t-test", "scipy.stats.ttest_rel on the logarithms"),
    (r"^Ratio t-test", "scipy.stats.ttest_1samp on the logarithms of the ratios"),
    (r"^Paired t-tests?, Šídák", "scipy.stats.ttest_rel, Šídák adjustment"),
    (r"^Paired tests, Šídák", "scipy.stats.ttest_rel, Šídák adjustment"),
    (r"^Paired t-test", "scipy.stats.ttest_rel"),
    (r"^Student's t-test", "scipy.stats.ttest_ind"),
    (r"^Welch's t-test", "scipy.stats.ttest_ind (equal_var=False)"),
    (r"^One-sample t-test", "scipy.stats.ttest_1samp"),
    (r"^Mann-Whitney", "scipy.stats.mannwhitneyu (exact P without ties when the smaller group has <= 100 "
                       "values, as Prism; else normal approximation); with ties the exact P of the tied ranks (two-sided: "
                       "rank sums at least as far from the mean, as Prism and StatXact), and "
                       "the Hodges-Lehmann estimate and CI (exact level reported): " + OWN),
    (r"^Wilcoxon signed-rank tests?, Šídák", "scipy.stats.wilcoxon (exact P below 200 pairs, as Prism), Šídák "
                                             "adjustment"),
    (r"^Wilcoxon", "scipy.stats.wilcoxon (exact P without ties or zeros below 200 differences, as Prism); with "
                   "ties or zeros the exact P of the tied ranks (zeros: Wilcoxon's or Pratt's method, as chosen), "
                   "and the Hodges-Lehmann estimate and CI (exact level reported): " + OWN),
    (r"^Ordinary one-way ANOVA", "scipy.stats.f_oneway"),
    (r"^Welch's ANOVA", "statsmodels.stats.oneway.anova_oneway (use_var='unequal')"),
    (r"^Kruskal-Wallis", "scipy.stats.kruskal"),
    (r"^Friedman", "scipy.stats.friedmanchisquare"),
    (r"^Mixed-effects model", OWN + " (REML, random intercept per subject; Satterthwaite df and type III "
                                "contrasts as R lmerTest anova(), checked against lmerTest)"),
    (r"^Repeated measures one-way ANOVA", OWN + " (Greenhouse-Geisser), with scipy.stats.f"),
    (r"^Two-way (RM|repeated)", OWN + " (split-plot, Greenhouse-Geisser) with statsmodels OLS"),
    (r"^Two-way ANOVA", "statsmodels OLS and anova_lm (type III sums of squares)"),
    (r"^Tukey's HSD", "scipy.stats.tukey_hsd"),
    (r"^Tukey's multiple comparisons \(two-way", OWN + " (pooled two-way error) with scipy.stats.studentized_range"),
    (r"^Dunnett's multiple comparisons \(two-way", OWN + " (pooled two-way error, exact multivariate t integral)"),
    (r"^Dunnett's multiple comparisons", OWN + " (exact multivariate t integral; scipy.stats.dunnett simulates "
                                          "and is imprecise for small P values)"),
    (r"^Dunnett's T3", OWN + " (studentized maximum modulus at the Welch df, integrated with SciPy; GraphPad Prism rounds the df)"),
    (r"^Games-Howell", OWN + " with scipy.stats.studentized_range"),
    (r"^Tamhane", OWN + " (Welch t-tests, Šídák); scikit-posthocs 0.11 gives too small P values for 4+ groups"),
    (r"^Scheff", "scikit_posthocs.posthoc_scheffe"),
    (r"^Dunn's test for Friedman", OWN + " (Friedman rank sums, Bonferroni; checked against Prism)"),
    (r"^Dunn's", "scikit_posthocs.posthoc_dunn"),
    (r"^Conover's test for Friedman", "scikit_posthocs.posthoc_conover_friedman"),
    (r"^Conover", "scikit_posthocs.posthoc_conover"),
    (r"^Nemenyi test for Friedman", "scikit_posthocs.posthoc_nemenyi_friedman"),
    (r"^Nemenyi", "scikit_posthocs.posthoc_nemenyi"),
    (r"^Šídák's multiple comparisons \(two-way RM, mixed", OWN + " (error of each X category from the subjects "
                                                              "measured there, Šídák) with scipy.stats.t"),
    (r"^Šídák's multiple comparisons", OWN + " (pooled error of the ANOVA, Šídák) with scipy.stats.t"),
    (r"^Fisher's exact", "scipy.stats.fisher_exact; odds ratio and relative risk: scipy.stats.contingency"),
    (r"^Chi-square test, Monte Carlo", "scipy.stats.chi2_contingency; Monte Carlo P value: " + OWN),
    (r"^Chi-square", "scipy.stats.chi2_contingency"),
    (r"^Log-rank", "scipy.stats.logrank (two groups); 3 or more groups: " + OWN),
    (r"^Gehan", OWN + " (weighted log-rank test)"),
    (r"^Kaplan", OWN + " (Greenwood standard errors, log-log intervals)"),
    (r"^Pearson", "scipy.stats.pearsonr"),
    (r"^Spearman", "exact permutation p up to 9 pairs, scipy.stats.spearmanr above"),
    (r"^Shapiro", "scipy.stats.shapiro"),
    (r"^Levene|^Brown-Forsythe", "scipy.stats.levene"),
]

ADJUSTMENTS = [     # (pattern, name in a methods text, how it is computed)
    (r"Holm-Šídák", "Holm-Šídák", "statsmodels.stats.multitest.multipletests (holm-sidak)"),
    (r"two-stage", "two-stage step-up FDR (Benjamini, Krieger & Yekutieli)",
     "statsmodels.stats.multitest.multipletests (fdr_tsbky)"),
    (r"Benjamini|FDR", "Benjamini-Hochberg FDR", "statsmodels.stats.multitest.multipletests (fdr_bh)"),
]

# for graph types that write their own analysis text: (pattern anywhere in the text, method, how)
TEXT_RULES = [
    (r"Fisher's exact", "Fisher's exact test", "scipy.stats.fisher_exact"),
    (r"Monte Carlo", "Monte Carlo chi-square P value", OWN + " (random tables with the same totals)"),
    (r"Chi-square test", "Chi-square test", "scipy.stats.chi2_contingency"),
    (r"(?i)goodness of fit", "Goodness of fit", "scipy.stats.chisquare"),
    (r"(?i)odds ratio", "Odds ratio and relative risk", "scipy.stats.contingency.odds_ratio, relative_risk"),
    (r"Holm-Šídák", "Holm-Šídák", "statsmodels.stats.multitest.multipletests (holm-sidak)"),
    (r"(?i)survival|Kaplan", "Kaplan-Meier estimate", OWN + " (Greenwood standard errors, log-log intervals)"),
    (r"(?m)^\s*Log-rank", "Log-rank test", "scipy.stats.logrank (two groups); 3 or more groups: " + OWN),
    (r"(?m)^\s*Gehan", "Gehan-Breslow-Wilcoxon test", OWN + " (weighted log-rank test)"),
    (r"Hazard ratio", "Hazard ratio", OWN + " (Cox proportional hazards, Efron ties, Wald CI; checked against R coxph)"),
    (r"(?i)bootstrap|BCa", "Bootstrap confidence interval and permutation test", OWN + " (NumPy, fixed seed)"),
    (r"noncentral t", "Hedges' g interval", "scipy.stats.nct (inverted noncentral t; exact for normal data)"),
    (r"Pearson", "Pearson correlation", "scipy.stats.pearsonr"),
    (r"Spearman", "Spearman correlation", "exact permutation p up to 9 pairs, scipy.stats.spearmanr above"),
    (r"Shapiro", "Shapiro-Wilk test", "scipy.stats.shapiro"),
]


def with_footer(text):
    """``text`` (a plain string or a summary.Report) with text_footer added; a Report keeps its Summary."""
    footer = text_footer(text)
    if not footer:
        return text
    summary = getattr(text, "summary", None)
    if summary is None:
        return (text or "") + footer
    from .summary import Report
    return Report(str(text) + footer, summary)


def text_footer(text):
    """Lines naming how the tests in an analysis text were computed, and the package versions."""
    found = []
    for pattern, name, how in TEXT_RULES:
        if re.search(pattern, text or "") and (name, how) not in found:
            found.append((name, how))
    if not found:
        return ""
    return "\n".join(["", "How each test was computed"] + [f"  - {n}: {h}" for n, h in found]
                     + ["", "Software", f"  {versions_line()}"])


PACKAGES = (("NumPy", "numpy"), ("SciPy", "scipy"), ("statsmodels", "statsmodels"),
            ("scikit-posthocs", "scikit-posthocs"), ("pandas", "pandas"))
MODULES = {"scikit-posthocs": "scikit_posthocs"}       # import name where it differs


def source(test):
    """How the test named ``test`` was computed: a package function, or ExPlot's own code."""
    for pattern, how in RULES:
        if re.search(pattern, str(test)):
            return how
    return ""


def adjustment_source(adjustment):
    for pattern, _name, how in ADJUSTMENTS:
        if re.search(pattern, str(adjustment)):
            return how
    return ""


def adjustment_name(adjustment):
    for pattern, name, _how in ADJUSTMENTS:
        if re.search(pattern, str(adjustment)):
            return name
    return re.sub(r"\s*\(m=\d+\)", "", str(adjustment))


def versions():
    """{name: version} of ExPlot, Python and the packages that compute the statistics."""
    import platform
    from . import __version__
    out = {"ExPlot": __version__, "Python": platform.python_version()}
    for name, dist in PACKAGES:
        out[name] = package_version(dist)
        if not out[name]:
            del out[name]
    return out


def package_version(dist):
    """Version of an installed package: its metadata, or the module's __version__ in a frozen app
    (PyInstaller bundles do not always carry the metadata)."""
    from importlib.metadata import PackageNotFoundError, version
    try:
        return version(dist)
    except PackageNotFoundError:
        pass
    try:
        import importlib
        return str(importlib.import_module(MODULES.get(dist, dist)).__version__)
    except Exception:
        return ""


def versions_line(v=None):
    v = v or versions()
    return ", ".join(f"{k} {val}" for k, val in v.items())


def methods_pairs(stats_result):
    """[(test or adjustment, how it was computed), ...] for a StatsResult."""
    out = []
    for t in stats_result.tests_run:
        how = source(t)
        if how and (t, how) not in out:
            out.append((t, how))
    for a in dict.fromkeys(c.adjustment for c in stats_result.comparisons):
        how = adjustment_source(a)
        if how and not any(h == how for _, h in out):
            out.append((adjustment_name(a), how))
    return out


def methods_lines(stats_result):
    """['test: how it was computed', ...] for every test and adjustment in a StatsResult."""
    return [f"{t}: {how}" for t, how in methods_pairs(stats_result)]


def methods_sentence(stats_result):
    """'X was computed with ...; Y with ...' for a methods section."""
    pairs = []
    for name, how in methods_pairs(stats_result):
        if str(name).startswith("Two-way") and " – " in str(name):
            name = str(name).split(" – ")[0]          # the main effects and interaction of one ANOVA
        if any(n == name and h == how for n, h in pairs):
            continue
        pairs.append((name, how))
    if not pairs:
        return ""
    parts = [f"{t} {'was computed ' if i == 0 else ''}with {how}" for i, (t, how) in enumerate(pairs)]
    return "; ".join(parts) + "."
