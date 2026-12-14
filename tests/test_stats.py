"""
Validation tests for explot_stats.

Reference values were produced with base R 4.6.1 (script at the bottom of this
file).  Post-hoc tests that base R lacks are checked against their textbook
definitions.

Run:  python -m pytest tests/   or   python tests/test_explot_stats.py
"""

import itertools
import math
import os
import sys
import tempfile

import numpy as np
import pandas as pd
import scipy.stats as st

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.core import stats as es  # noqa: E402

A = [9.1, 10.2, 11.5, 8.7, 12.0, 10.8, 9.9, 11.1]
B = [12.3, 13.1, 11.8, 14.2, 12.9, 13.5, 12.05, 14.8]
C = [10.5, 16.2, 9.0, 18.4, 12.25, 15.1, 11.0, 17.3]


def long_df(**groups):
    return pd.DataFrame([(g, v) for g, vals in groups.items() for v in vals], columns=["cat", "val"])


def run(df, hue=None, **settings):
    return es.calculate_statistics(df, "cat", "val", hue, settings=settings)


def close(a, b, rel=1e-6, abs_=1e-10):
    assert math.isclose(a, b, rel_tol=rel, abs_tol=abs_), f"{a} != {b}"


# ---------------------------------------------------------------------------
# Two-group tests vs R
# ---------------------------------------------------------------------------

def test_student_t_matches_r():
    c = run(long_df(A=A, B=B), test_type="Student's t-test (unpaired, equal variances)").comparisons[0]
    close(c.statistic, -4.84107781883); close(c.df, 14); close(c.p_value, 0.000261598696974)
    close(c.ci_low, -3.85111055845); close(c.ci_high, -1.48638944155)


def test_welch_t_matches_r_including_df():
    c = run(long_df(A=A, B=B), test_type="Welch's t-test (unpaired, unequal variances)").comparisons[0]
    close(c.statistic, -4.84107781883); close(c.df, 13.8834838456); close(c.p_value, 0.000267799740857)
    close(c.ci_low, -3.85204216484); close(c.ci_high, -1.48545783516)


def test_one_sided_matches_r():
    c = run(long_df(A=A, B=B), alternative="less").comparisons[0]
    close(c.p_value, 0.000133899870428)


def test_paired_t_matches_r():
    c = run(long_df(A=A, B=B), test_type="Paired t-test").comparisons[0]
    close(c.statistic, -4.65266560956); close(c.df, 7); close(c.p_value, 0.00233454424476)
    close(c.ci_low, -4.02508881757); close(c.ci_high, -1.31241118243)


def test_mann_whitney_matches_r():
    c = run(long_df(A=A, B=B), test_type="Mann-Whitney U test (non-parametric)").comparisons[0]
    close(c.statistic, 1); close(c.p_value, 0.0003108003108)
    c = run(long_df(A=A, C=C), test_type="Mann-Whitney U test (non-parametric)").comparisons[0]
    close(c.statistic, 14); close(c.p_value, 0.0649572649573)


def test_wilcoxon_matches_r():
    c = run(long_df(A=A, C=C), test_type="Wilcoxon signed-rank test (non-parametric)").comparisons[0]
    close(c.p_value, 0.0546875)


# ---------------------------------------------------------------------------
# Omnibus tests vs R
# ---------------------------------------------------------------------------

def test_one_way_anova_matches_r():
    o = run(long_df(A=A, B=B, C=C), anova_type="One-way ANOVA", posthoc_type="Tukey's HSD").omnibus[0]
    close(o.statistic, 5.0675226873); assert (o.df1, o.df2) == (2, 21); close(o.p_value, 0.0160023149397)


def test_welch_anova_matches_r():
    o = run(long_df(A=A, B=B, C=C), anova_type="Welch's ANOVA").omnibus[0]
    close(o.statistic, 12.1580380805); close(o.df2, 12.7865579655); close(o.p_value, 0.00110190079743)


def test_kruskal_matches_r():
    o = run(long_df(A=A, B=B, C=C), anova_type="Kruskal-Wallis H test (non-parametric)",
            posthoc_type="Dunn's test").omnibus[0]
    close(o.statistic, 9.105); close(o.p_value, 0.0105408193679)


def test_friedman_matches_r():
    o = run(long_df(A=A, B=B, C=C), anova_type="Friedman test (non-parametric)",
            posthoc_type="Nemenyi test (non-parametric)").omnibus[0]
    close(o.statistic, 9.25); close(o.p_value, 0.00980365503582)


def test_rm_anova_matches_r():
    o = run(long_df(A=A, B=B, C=C), anova_type="Repeated measures ANOVA").omnibus[0]
    close(o.statistic, 5.97924627203); close(o.extra["p (sphericity assumed)"], 0.0132721099089)
    assert (o.extra["df1 (sphericity assumed)"], o.extra["df2 (sphericity assumed)"]) == (2, 14)
    eps = o.extra["Greenhouse-Geisser epsilon"]      # the result is the Greenhouse-Geisser corrected test
    close(o.df1, 2 * eps); close(o.df2, 14 * eps); close(o.p_value, o.extra["p (Greenhouse-Geisser)"])


def test_rm_anova_greenhouse_geisser_matches_pingouin():
    try:
        import pingouin as pg
    except ImportError:
        return
    df = pd.DataFrame({"val": A + B + C, "cat": np.repeat(list("ABC"), 8), "s": np.tile(range(8), 3)})
    ref = pg.rm_anova(df, dv="val", within="cat", subject="s", correction=True)
    o = run(long_df(A=A, B=B, C=C), anova_type="Repeated measures ANOVA").omnibus[0]
    close(o.extra["Greenhouse-Geisser epsilon"], float(ref["eps"].iloc[0]), rel=1e-6)
    gg_col = [c for c in ref.columns if "GG" in c and c.startswith("p")][0]
    close(o.extra["p (Greenhouse-Geisser)"], float(ref[gg_col].iloc[0]), rel=1e-6)


# ---------------------------------------------------------------------------
# Post-hoc tests
# ---------------------------------------------------------------------------

def test_tukey_matches_r():
    res = run(long_df(A=A, B=B, C=C), anova_type="One-way ANOVA", posthoc_type="Tukey's HSD")
    # R reports B-A, C-A, C-B; ExPlot reports Group1 - Group2 (A-B, A-C, B-C)
    ref = {("A", "B"): (2.66875, -0.108757601906, 5.44625760191, 0.0611099580619),
           ("A", "C"): (3.30625, 0.528742398094, 6.08375760191, 0.0179363313579),
           ("B", "C"): (0.6375, -2.14000760191, 3.41500760191, 0.8329462055)}
    for (g1, g2), (diff, lwr, upr, p) in ref.items():
        c = res.get_comparison(g1, g2)
        # studentized-range quantiles differ between R and scipy at ~1e-6
        close(c.difference, -diff); close(c.ci_low, -upr, rel=1e-4); close(c.ci_high, -lwr, rel=1e-4)
        close(c.p_value, p, rel=1e-4)


def test_tamhane_is_sidak_adjusted_welch():
    res = run(long_df(A=A, B=B, C=C), anova_type="Welch's ANOVA", posthoc_type="Tamhane's T2")
    m = 3
    for (g1, a), (g2, b) in itertools.combinations({"A": A, "B": B, "C": C}.items(), 2):
        p = st.ttest_ind(a, b, equal_var=False).pvalue
        close(res.get_p(g1, g2), min(1.0, 1 - (1 - p) ** m), rel=1e-6)


def test_scheffe_matches_definition():
    groups = {"A": A, "B": B, "C": C}
    res = run(long_df(**groups), anova_type="One-way ANOVA", posthoc_type="Scheffe's test")
    k, n_tot = 3, 24
    mse = sum(np.sum((np.array(v) - np.mean(v)) ** 2) for v in groups.values()) / (n_tot - k)
    for (g1, a), (g2, b) in itertools.combinations(groups.items(), 2):
        f = (np.mean(a) - np.mean(b)) ** 2 / (mse * (1 / len(a) + 1 / len(b)) * (k - 1))
        close(res.get_p(g1, g2), st.f.sf(f, k - 1, n_tot - k), rel=1e-6)


def test_dunn_is_bonferroni_adjusted():
    groups = {"A": A, "B": B, "C": C}
    res = run(long_df(**groups), anova_type="Kruskal-Wallis H test (non-parametric)", posthoc_type="Dunn's test")
    v = np.concatenate(list(groups.values()))
    ranks = st.rankdata(v)
    n_tot = len(v)
    idx = {g: slice(i * 8, (i + 1) * 8) for i, g in enumerate(groups)}
    for g1, g2 in itertools.combinations(groups, 2):
        z = (ranks[idx[g1]].mean() - ranks[idx[g2]].mean()) / math.sqrt(n_tot * (n_tot + 1) / 12 * (2 / 8))
        close(res.get_p(g1, g2), min(1.0, 2 * st.norm.sf(abs(z)) * 3), rel=1e-6)
        assert res.get_comparison(g1, g2).adjustment == "Bonferroni"


def test_blocked_posthoc_used_after_friedman():
    res = run(long_df(A=A, B=B, C=C), anova_type="Friedman test (non-parametric)",
              posthoc_type="Nemenyi test (non-parametric)")
    assert all("Friedman" in c.test for c in res.comparisons)
    res = run(long_df(A=A, B=B, C=C), anova_type="Kruskal-Wallis H test (non-parametric)",
              posthoc_type="Nemenyi test (non-parametric)")
    assert all("Friedman" not in c.test for c in res.comparisons)


# ---------------------------------------------------------------------------
# Consistency, errors and ordering
# ---------------------------------------------------------------------------

def test_prism_significance_levels():
    f = es.pval_to_annotation
    assert [f(p) for p in (0.0001, 0.00011, 0.001, 0.0011, 0.01, 0.011, 0.05, 0.0501)] == \
        ["****", "***", "***", "**", "**", "*", "*", "ns"]
    assert f(float("nan")) == "n/a"


def test_annotation_symbol_equals_details_symbol():
    res = run(long_df(A=A, B=B, C=C), anova_type="One-way ANOVA", posthoc_type="Tukey's HSD")
    text = res.report()
    for c in res.comparisons:
        assert c.significance == es.pval_to_annotation(c.p_value, res.alpha)
        assert es.format_p(c.p_value) in text
        assert res.get_p(c.group2, c.group1) == c.p_value  # order-independent lookup
    table = res.to_tables()["Pairwise comparisons"]
    assert list(table["Summary (on graph)"]) == [c.significance for c in res.comparisons]


def test_no_silent_fallback_for_unpaired_sizes():
    res = run(long_df(A=A, B=B[:6]), test_type="Paired t-test")
    c = res.comparisons[0]
    assert math.isnan(c.p_value) and "same number" in c.error and c.significance == "n/a"
    assert c.test == "Paired t-test"


def test_pairing_drops_incomplete_pairs_only():
    b = list(B)
    b[2] = float("nan")
    c = run(long_df(A=A, B=b), test_type="Paired t-test").comparisons[0]
    keep = [i for i in range(8) if i != 2]
    ref = st.ttest_rel([A[i] for i in keep], [B[i] for i in keep])
    assert (c.n1, c.n2) == (7, 7)
    close(c.p_value, ref.pvalue)


def test_unknown_test_is_an_error_not_a_fallback():
    c = run(long_df(A=A, B=B), test_type="Something else").comparisons[0]
    assert math.isnan(c.p_value) and c.error


def test_grouped_data_per_category_in_hue_order():
    df = pd.DataFrame({
        "cat": ["X"] * 16 + ["Y"] * 16,
        "grp": (["Treated"] * 8 + ["Control"] * 8) * 2,
        "val": A + B + B + C,
    })
    res = es.calculate_statistics(df, "cat", "val", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_RAW})
    assert res.structure == "grouped"
    assert [(c.category, c.group1, c.group2) for c in res.comparisons] == \
        [("X", "Treated", "Control"), ("Y", "Treated", "Control")]
    close(res.get_p("Control", "Treated", "X"), st.ttest_ind(A, B, equal_var=False).pvalue)
    assert res.get_p("Control", "Treated", "Z") is None


# ---------------------------------------------------------------------------
def test_nemenyi_uses_the_studentized_range():
    rng = np.random.default_rng(4)
    groups = {f"G{i}": rng.normal(10 + i * 0.8, 1.5, 5) for i in range(6)}
    df = pd.DataFrame([(g, v) for g, vs in groups.items() for v in vs], columns=["g", "v"])
    res = es.calculate_statistics(df, "g", "v", settings={"anova_type": "Kruskal-Wallis H test (non-parametric)",
                                                         "posthoc_type": "Nemenyi test (non-parametric)"})
    ranks = st.rankdata(df["v"])
    N, k = len(df), len(groups)
    mean_rank = {g: ranks[(df["g"] == g).to_numpy()].mean() for g in groups}
    for c in res.comparisons:
        q = abs(mean_rank[c.group1] - mean_rank[c.group2]) / math.sqrt(N * (N + 1) / 12 * (2 / 5))
        assert abs(c.p_value - st.studentized_range.sf(q * math.sqrt(2), k, np.inf)) < 1e-6, c


def test_odds_ratio_is_the_sample_odds_ratio_second_row_vs_first():
    from explot.kinds import contingency as ct
    eff = ct.test(np.array([[10, 5], [3, 12]]))["effect"]
    # (3·5)/(12·10) = 0.125; Woolf CI exp(ln 0.125 ± 1.96·sqrt(1/10 + 1/5 + 1/3 + 1/12))
    se = math.sqrt(1 / 10 + 1 / 5 + 1 / 3 + 1 / 12)
    assert eff.startswith("odds ratio 0.125 ")
    assert f"{0.125 * math.exp(-1.959964 * se):.3g} to {0.125 * math.exp(1.959964 * se):.3g}" in eff
    assert "relative risk 0.3 " in eff                      # (3/15)/(10/15), same direction
    assert "conditional" in ct.test(np.array([[7, 0], [2, 9]]))["effect"]


def test_tamhane_corrects_for_number_of_pairs():
    """Tamhane's T2 = Welch t-tests, Šídák over k(k-1)/2 pairs (scikit-posthocs used k, the number of groups)."""
    import itertools
    rs = np.random.default_rng(3)
    groups = [rs.normal(10 + i, 1 + i * 0.4, 6 + i) for i in range(6)]
    df = pd.DataFrame({"g": np.repeat([f"G{i}" for i in range(6)], [len(x) for x in groups]),
                       "v": np.concatenate(groups)})
    res = es.calculate_statistics(df, "g", "v", None, settings={"posthoc_type": "Tamhane's T2",
                                                                 "anova_type": "Welch's ANOVA"})
    assert len(res.comparisons) == 15
    for c in res.comparisons:
        a, b = (groups[int(str(n)[1])] for n in (c.group1, c.group2))
        p = st.ttest_ind(a, b, equal_var=False).pvalue
        close(c.p_value, 1 - (1 - p) ** 15)


# Grouped data: two-way ANOVA, correction across categories
# ---------------------------------------------------------------------------

TWO_WAY = pd.DataFrame({
    "cat": ["X"] * 9 + ["Y"] * 10 + ["Z"] * 8,
    "grp": ["Ctrl"] * 4 + ["Trt"] * 5 + ["Ctrl"] * 5 + ["Trt"] * 5 + ["Ctrl"] * 4 + ["Trt"] * 4,
    "val": [5.1, 6.2, 5.8, 4.9, 7.4, 8.1, 6.9, 7.7, 8.4, 6.0, 5.5, 6.8, 7.1, 6.3, 9.2, 10.1, 8.7, 9.9, 10.4,
            4.2, 5.0, 4.8, 5.5, 5.1, 4.6, 5.9, 5.3],
})


TW = {"grouped_analysis": es.GROUPED_TWO_WAY}


def test_default_grouped_is_welch_per_category_each_on_its_own():
    from statsmodels.stats.multitest import multipletests
    own = es.calculate_statistics(TWO_WAY, "cat", "val", "grp")
    for c in own.comparisons:                      # default: each category its own family, no correction across
        close(c.p_value, st.ttest_ind(TWO_WAY.val[(TWO_WAY.cat == c.category) & (TWO_WAY.grp == "Ctrl")],
                                      TWO_WAY.val[(TWO_WAY.cat == c.category) & (TWO_WAY.grp == "Trt")],
                                      equal_var=False).pvalue)
    res = es.calculate_statistics(TWO_WAY, "cat", "val", "grp",
                                  settings={"grouped_analysis": es.GROUPED_SEPARATE_HOLM})
    raw = [st.ttest_ind(TWO_WAY.val[(TWO_WAY.cat == c) & (TWO_WAY.grp == "Ctrl")],
                        TWO_WAY.val[(TWO_WAY.cat == c) & (TWO_WAY.grp == "Trt")], equal_var=False).pvalue
           for c in "XYZ"]
    assert all(c.test.startswith("Welch") for c in res.comparisons) and not res.omnibus
    for c, p, padj in zip(res.comparisons, raw, multipletests(raw, method="holm-sidak")[1]):
        close(c.p_unadjusted, p); close(c.p_value, padj)


def test_two_way_warns_on_unequal_variances():
    df = TWO_WAY.copy()
    trt = df.grp == "Trt"
    df.loc[trt, "val"] = df.loc[trt, "val"] * 40
    res = es.calculate_statistics(df, "cat", "val", "grp", settings=TW)
    assert any("Brown-Forsythe" in w for w in res.warnings)
    assert not any("Brown-Forsythe" in w for w in es.calculate_statistics(TWO_WAY, "cat", "val", "grp", settings=TW).warnings)


def test_two_way_anova_type3_matches_r():
    res = es.calculate_statistics(TWO_WAY, "cat", "val", "grp", settings=TW)
    inter, cat, grp = res.omnibus
    close(inter.statistic, 13.3438965573); close(inter.p_value, 0.000181981288304); assert inter.df1 == 2
    close(cat.statistic, 52.4049916972); close(cat.p_value, 6.85952418896e-09)
    close(grp.statistic, 69.0805802581); close(grp.p_value, 4.44015042147e-08)
    assert inter.df2 == 21


def test_two_way_sidak_comparisons_match_r():
    res = es.calculate_statistics(TWO_WAY, "cat", "val", "grp", settings=TW)
    ref = {"X": (-5.39539438173, 2.37088416502e-05, 7.11248386366e-05, -3.25754754137, -1.14245245863),
           "Y": (-8.63604426064, 2.36453518914e-08, 7.09360540307e-08, -4.3170653839, -2.3229346161),
           "Z": (-0.814310085328, 0.424605676346, 0.809499236942, -1.46475298821, 0.764752988211)}
    for cat, (t, p, padj, lo, hi) in ref.items():
        c = res.get_comparison("Ctrl", "Trt", cat)
        close(c.statistic, t); close(c.p_unadjusted, p); close(c.p_value, padj)
        close(c.ci_low, lo); close(c.ci_high, hi); assert c.df == 21
        assert c.significance == es.pval_to_annotation(padj)


def test_two_way_requires_every_cell():
    df = TWO_WAY[~((TWO_WAY.cat == "Z") & (TWO_WAY.grp == "Trt"))]
    res = es.calculate_statistics(df, "cat", "val", "grp", settings=TW)
    assert not res.comparisons and "every category" in res.omnibus[0].error


def test_two_way_warns_when_paired_test_selected():
    res = es.calculate_statistics(TWO_WAY, "cat", "val", "grp", settings={**TW, "test_type": "Paired t-test"})
    assert any("Paired t-test" in w for w in res.warnings)


def test_holm_sidak_across_categories_matches_statsmodels():
    from statsmodels.stats.multitest import multipletests
    res = es.calculate_statistics(TWO_WAY, "cat", "val", "grp",
                                  settings={"grouped_analysis": es.GROUPED_SEPARATE_HOLM})
    raw = [c.p_unadjusted for c in res.comparisons]
    ref = multipletests(raw, method="holm-sidak")[1]
    for c, r in zip(res.comparisons, ref):
        close(c.p_value, r)
        assert c.adjustment.startswith("Holm-Šídák")


# ---------------------------------------------------------------------------
# Games-Howell and subject matching
# ---------------------------------------------------------------------------

def test_games_howell_matches_pingouin():
    try:
        import pingouin as pg
    except ImportError:
        return
    df = long_df(A=A, B=B, C=C)
    ref = pg.pairwise_gameshowell(data=df, dv="val", between="cat")
    res = run(df, anova_type="Welch's ANOVA", posthoc_type="Games-Howell")
    pcol = "pval" if "pval" in ref.columns else "p-val"
    for _, row in ref.iterrows():
        c = res.get_comparison(row["A"], row["B"])
        close(c.p_value, float(row[pcol]), rel=1e-4)
        close(abs(c.statistic), abs(float(row["T"])), rel=1e-6)
        close(c.df, float(row["df"]), rel=1e-6)


def test_subject_column_matches_by_id_not_row_order():
    ids = list(range(8))
    df = pd.DataFrame({"cat": ["A"] * 8 + ["B"] * 8, "val": A + B, "subj": ids + ids})
    shuffled = pd.concat([df.iloc[:8], df.iloc[8:].sample(frac=1, random_state=1)])
    ref = st.ttest_rel(A, B).pvalue
    c = es.calculate_statistics(shuffled, "cat", "val", settings={"test_type": "Paired t-test",
                                                                   "subject_col": "subj"}).comparisons[0]
    close(c.p_value, ref)
    c = es.calculate_statistics(shuffled, "cat", "val", settings={"test_type": "Paired t-test"}).comparisons[0]
    assert not math.isclose(c.p_value, ref)  # row order gives a different (wrong) pairing


def test_subject_column_rm_anova_and_errors():
    ids = list(range(8))
    df = pd.DataFrame({"cat": list("A" * 8 + "B" * 8 + "C" * 8), "val": A + B + C, "subj": ids * 3})
    df = df.sample(frac=1, random_state=2)
    o = es.calculate_statistics(df, "cat", "val", settings={"anova_type": "Repeated measures ANOVA",
                                                            "subject_col": "subj"}).omnibus[0]
    close(o.statistic, 5.97924627203)
    df2 = pd.DataFrame({"cat": ["A"] * 3 + ["B"] * 3, "val": [1, 2, 3, 2, 3, 5.0], "subj": [1, 1, 2, 1, 2, 3]})
    c = es.calculate_statistics(df2, "cat", "val", settings={"test_type": "Paired t-test",
                                                             "subject_col": "subj"}).comparisons[0]
    assert "more than one value" in c.error
    res = es.calculate_statistics(df2, "cat", "val", settings={"subject_col": "missing"})
    assert "not in the plotted data" in res.error


def test_labels_and_x_order():
    df = long_df(**{"0": A, "1": B}).assign(cat=lambda d: d["cat"].astype(int))
    res = es.calculate_statistics(df, "cat", "val", labels={0: "Ctrl", 1: "Drug"})
    assert "Ctrl vs Drug" in res.report()


def test_export_roundtrip():
    res = run(long_df(A=A, B=B, C=C), anova_type="One-way ANOVA", posthoc_type="Tukey's HSD")
    with tempfile.TemporaryDirectory() as d:
        es.export_statistics(res, os.path.join(d, "s.xlsx"))
        sheets = pd.read_excel(os.path.join(d, "s.xlsx"), sheet_name=None)
        assert set(sheets) == set(res.to_tables())
        es.export_statistics(res, os.path.join(d, "s.csv"))
        assert "Pairwise comparisons" in open(os.path.join(d, "s.csv"), encoding="utf-8").read()



def test_paired_posthoc_after_rm_anova():
    df = long_df(A=A, B=B, C=C)
    r = run(df, anova_type="Repeated measures ANOVA", posthoc_type=es.PAIRED_POSTHOC)
    assert not r.warnings
    from scipy import stats as ss
    a, b = np.array(A, float), np.array(B, float)
    p = ss.ttest_rel(a, b).pvalue
    c = next(c for c in r.comparisons if {c.group1, c.group2} == {"A", "B"})
    close(c.p_unadjusted, p); close(c.p_value, 1 - (1 - p) ** 3)
    fr = run(df, anova_type="Friedman test (non-parametric)", posthoc_type=es.PAIRED_POSTHOC)
    assert "Wilcoxon" in fr.comparisons[0].test and not fr.warnings
    one = run(long_df(A=A, B=B, C=C), anova_type="One-way ANOVA", posthoc_type=es.PAIRED_POSTHOC)
    assert "repeated measures" in one.comparisons[0].error


def test_outliers_grubbs_and_rout():
    import numpy as np
    from explot.core import outliers as O
    # published two-sided critical values (alpha 0.05)
    for n, g in ((3, 1.153), (10, 2.290), (20, 2.709), (50, 3.128)):
        assert abs(O.grubbs_critical(n) - g) < 0.002, n
    assert abs(O.grubbs_p(O.grubbs_critical(10), 10) - 0.05) < 1e-6
    v = [10, 11, 9.5, 10.4, 10.1, 30]
    assert [i for i, *_ in O.grubbs(v)] == [5] and [i for i, *_ in O.rout(v)] == [5]
    assert [i for i, *_ in O.rout([10, 11, 9.5, float("nan"), 10.4, 10.1, 30])] == [6]   # positions kept
    two = [10, 10.5, 9.8, 10.2, 9.9, 10.1, 10.3, 9.7, 25, 26]
    assert {i for i, *_ in O.rout(two)} == {8, 9}           # ROUT is not masked by a second outlier
    rng = np.random.default_rng(5)
    false = np.mean([bool(O.rout(rng.normal(size=12))) for _ in range(1500)])
    assert false < 0.04, false                               # Gaussian data: rarely any outlier at Q = 1 %


def test_two_way_repeated_measures_anova():
    rng = np.random.default_rng(2)
    rows = []
    times = ["d0", "d3", "d7", "d14"]
    for g, eff in (("WT", 0), ("KO", 3)):
        for k in range(5):
            u = rng.normal(0, 2)
            for i, t in enumerate(times):
                rows.append((g, f"{g}{k}", t, 10 + i * eff * 0.5 + i + u + rng.normal(0, 1.0 + 0.5 * i)))
    df = pd.DataFrame(rows, columns=["g", "s", "t", "y"])
    # textbook split-plot sums of squares
    Y = {g: df[df.g == g].pivot(index="s", columns="t", values="y")[times].to_numpy() for g in ("WT", "KO")}
    a, n, k = 4, 5, 2
    G = np.mean([Y[g] for g in Y])
    gm = {g: Y[g].mean() for g in Y}
    tm = np.vstack(list(Y.values())).mean(axis=0)
    ss_b = n * a * sum((gm[g] - G) ** 2 for g in Y)
    ss_sb = a * sum(((Y[g].mean(axis=1) - gm[g]) ** 2).sum() for g in Y)
    ss_t = n * k * ((tm - G) ** 2).sum()
    ss_tg = n * sum(((Y[g].mean(axis=0) - gm[g] - tm + G) ** 2).sum() for g in Y)
    ss_e = sum(((Y[g] - G) ** 2).sum() for g in Y) - ss_b - ss_sb - ss_t - ss_tg
    want = [(ss_tg / 3) / (ss_e / 24), (ss_t / 3) / (ss_e / 24), ss_b / (ss_sb / 8)]
    r = es.calculate_statistics(df, "t", "y", "g", settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM,
                                                              "subject_col": "s"})
    got = [o.statistic for o in r.omnibus]
    assert np.allclose(got, want), (got, want)
    assert 1 / 3 <= r.omnibus[0].df1 / 3 <= 1 and len(r.comparisons) == 4
    # a subject missing a time point keeps its other values: mixed-effects model
    r2 = es.calculate_statistics(df.drop(index=[1]), "t", "y", "g",
                                 settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM, "subject_col": "s"})
    assert r2.omnibus[0].test.startswith("Mixed-effects model") and r2.omnibus[0].n_total == len(df) - 1
    assert any("mixed-effects model" in n for n in r2.notes)
    # no subject column: a clear message
    r3 = es.calculate_statistics(df, "t", "y", "g", settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM})
    assert "Replicate" in r3.omnibus[0].error


def test_tests_from_mean_sd_n_equal_raw_data_tests():
    from explot.core import summary_stats as S
    rng = np.random.default_rng(4)
    raw = {"A": rng.normal(10, 2, 6), "B": rng.normal(13, 3, 8), "C": rng.normal(10.5, 1, 5)}

    def summ(sem=False):
        return [(k, v.mean(), v.std(ddof=1) / (np.sqrt(len(v)) if sem else 1), len(v), sem) for k, v in raw.items()]
    o, rows = S.compare(summ())
    assert np.isclose(o["F"], st.f_oneway(*raw.values()).statistic)
    tk = st.tukey_hsd(*raw.values())
    assert np.allclose([r["P"] for r in rows], [tk.pvalue[i, j] for i, j in ((0, 1), (0, 2), (1, 2))])
    assert np.isclose(rows[0]["CI low"], tk.confidence_interval().low[0, 1])
    assert np.isclose(S.compare(summ(True))[0]["F"], o["F"])
    _, r2 = S.compare(summ()[:2])
    assert np.isclose(r2[0]["P"], st.ttest_ind(raw["A"], raw["B"]).pvalue)
    _, r3 = S.compare(summ()[:2], welch=True)
    assert np.isclose(r3[0]["P"], st.ttest_ind(raw["A"], raw["B"], equal_var=False).pvalue)
    ow, rw = S.compare(summ(), welch=True)
    gh = es._games_howell(list(raw.values()))
    assert np.allclose([r["P"] for r in rw], [gh[k]["p_value"] for k in ((0, 1), (0, 2), (1, 2))])
    from statsmodels.stats.oneway import anova_oneway
    assert np.isclose(ow["P"], anova_oneway(list(raw.values()), use_var="unequal").pvalue)


def test_one_sample_vs_fixed_value_and_wilcoxon():
    rng = np.random.default_rng(3)
    df = pd.DataFrame({"c": np.repeat(["Ctrl", "A", "B"], 6),
                       "v": np.r_[rng.normal(100, 5, 6), rng.normal(130, 8, 6), rng.normal(101, 6, 6)]})
    r = es.one_sample_vs_reference(df, "c", "v", None, 100.0)
    raw = [st.ttest_1samp(df.v[df.c == c], 100).pvalue for c in ("Ctrl", "A", "B")]
    assert np.allclose([c.p_unadjusted for c in r.comparisons], raw)
    p_sorted = sorted(raw)
    assert np.isclose(min(c.p_value for c in r.comparisons), 1 - (1 - p_sorted[0]) ** 3)     # Holm-Šídák
    w = es.one_sample_vs_reference(df, "c", "v", None, 100.0, test="Wilcoxon signed-rank test (non-parametric)")
    assert np.isclose(w.comparisons[1].p_unadjusted, st.wilcoxon(df.v[df.c == "A"] - 100).pvalue)


def test_every_test_names_how_it_was_computed():
    """Each test name the statistics can produce maps to a package function or to ExPlot's own code."""
    from explot import provenance
    rng = np.random.default_rng(0)
    one = pd.DataFrame({"s": np.tile(range(6), 4), "g": np.repeat(list("ABCD"), 6), "v": rng.lognormal(2, .3, 24)})
    two = one[one.g.isin(["A", "B"])]
    grp = pd.DataFrame({"s": np.tile(range(5), 9), "x": np.repeat(["X", "Y", "Z"], 15),
                        "h": np.tile(np.repeat(["C", "T1", "T2"], 5), 3), "v": rng.lognormal(2, .3, 45)})
    results = [es.calculate_statistics(two, "g", "v", settings={"test_type": t, "subject_col": "s"})
               for t in es.TTEST_OPTIONS]
    for a in es.ANOVA_OPTIONS:
        for ph in es.POSTHOC_OPTIONS + [es.PAIRED_POSTHOC]:
            for cm in (es.COMPARE_ALL, es.COMPARE_CONTROL):
                results.append(es.calculate_statistics(one, "g", "v", settings={
                    "anova_type": a, "posthoc_type": ph, "subject_col": "s", "comparisons": cm, "control": "A"}))
    for ga in es.GROUPED_OPTIONS:
        for cm in (es.COMPARE_ALL, es.COMPARE_CONTROL):
            results.append(es.calculate_statistics(grp, "x", "v", "h", settings={
                "grouped_analysis": ga, "subject_col": "s", "comparisons": cm, "control": "C"}))
    results += [es.one_sample_vs_reference(one, "g", "v", None, 7.0, test=t) for t in es.ONE_SAMPLE_TESTS]
    names = {t for r in results for t in r.tests_run}
    missing = sorted(t for t in names if not provenance.source(t))
    assert not missing, missing
    assert len(names) >= 25, names
    v = provenance.versions()
    assert {"ExPlot", "Python", "SciPy", "statsmodels", "scikit-posthocs", "NumPy"} <= set(v), v
    assert "statsmodels" in results[0].report() or "scipy.stats" in results[0].report()


def test_rank_tests_with_ties_and_tiny_samples():
    """Exact P values with ties as GraphPad Prism 9.5 computes them (two-sided: at least as far from the
    expected rank sum; R doubles the smaller tail instead), and the widest Hodges-Lehmann CI with its own
    level where no 95% CI exists (as Prism)."""
    a, b = [21, 24, 21, 21, 20, 19, 19, 16], [21, 23, 21, 24, 25, 20, 22, 21]
    assert abs(es.mann_whitney(a, b).pvalue - 0.06495726495726496) < 1e-12      # symmetric here: R agrees
    a, b = [1, 2.5, 3.1, 4.2, 5.0, 2.5], [4.2, 5.0, 6.3, 7.1, 5.0, 8.8, 9.0]
    assert abs(es.mann_whitney(a, b).pvalue - 0.0058275058) < 1e-10              # Prism 9.5 (R: 0.0081585)
    v = np.array([94, 155, 118, 82, 148, 91, 106, 91, 145, 121, 89, 125, 114, 118, 128.]) - 100
    assert abs(es.wilcoxon_signed_rank(v).pvalue - 0.02655029) < 1e-8           # R 4.6: wilcox.test(v, mu=100)
    d = pd.DataFrame({"g": ["A"] * 3 + ["B"] * 3, "v": [1.0, 2.5, 3.1, 4.2, 5.0, 6.3]})
    r = es.calculate_statistics(d, "g", "v", settings={"test_type": "Mann-Whitney U test (non-parametric)"})
    c = r.comparisons[0]
    assert (c.ci_low, c.ci_high) == (-5.3, -1.1)                              # Prism: 90.00% CI, min to max
    assert any("a 90.0% CI" in n for n in r.notes), r.notes


def test_wilcoxon_zero_differences_and_reported_ci_level():
    """Zeros dropped (Wilcoxon, default) or ranked then dropped (Pratt; R 4.6 values); the exact level of the
    Hodges-Lehmann CI is reported, as Prism does."""
    d = np.array([0, 0, 1.5, -0.5, 2, 2, 3.1, 0.7, 1.5, -1.2, 2.4, 0.9])
    assert abs(es.wilcoxon_signed_rank(d, zeros=es.ZEROS_PRATT).pvalue - 0.02148438) < 1e-8      # R 4.6
    assert abs(es.wilcoxon_signed_rank(d).pvalue - es.wilcoxon_signed_rank(d[d != 0]).pvalue) < 1e-15
    est, lo, hi, lev = es.hodges_lehmann_two(np.arange(6.0), np.arange(5.0) + 2.5, with_level=True)
    assert lo <= est <= hi and 0.95 <= lev < 0.99
    df = pd.DataFrame({"g": ["A"] * 6 + ["B"] * 6, "v": [1, 2.2, 3.1, 4.5, 5.2, 6.9, 3.3, 4.1, 5.7, 6.2, 7.4, 8.8]})
    r = es.calculate_statistics(df, "g", "v", settings={"test_type": "Mann-Whitney U test (non-parametric)"})
    assert any("exact level is" in n for n in r.notes), r.notes


def test_wilcoxon_paired_decimals_keep_their_ties():
    """Paired decimals: b − a must not split equal differences by floating-point noise (10.3 − 10.1 vs
    5.2 − 5.0). P values from GraphPad Prism 9.5 (exact, zeros ignored / Pratt)."""
    a = [8.3, 10.1, 9.6, 9.0, 10.3, 9.3, 11.7, 10.5, 9.2, 12.5, 10.2, 13.8]
    b = [10.3, 10.1, 11.6, 8.0, 10.3, 7.3, 13.7, 10.0, 9.2, 11.5, 10.7, 12.8]
    assert abs(es.wilcoxon_signed_rank(b, a).pvalue - 0.9140625) < 1e-9
    assert abs(es.wilcoxon_signed_rank(b, a, zeros=es.ZEROS_PRATT).pvalue - 1.0) < 1e-9
    a = [10.7, 6.8, 9.2, 9.1, 13.8, 11.2, 10.4, 8.5, 7.0, 9.4, 9.4, 10.9, 5.4, 12.1, 9.4, 10.2, 14.1, 7.7, 12.0,
         12.6, 9.8, 9.0, 8.7, 14.0, 9.1, 12.9, 14.7, 8.2, 7.0, 11.7]
    b = [12.2, 6.8, 9.2, 9.1, 13.8, 11.2, 8.9, 8.0, 4.5, 12.4, 10.9, 10.9, 4.9, 11.1, 9.4, 10.2, 12.1, 8.2, 14.0,
         12.6, 10.3, 10.5, 8.7, 15.0, 9.1, 12.9, 14.7, 9.2, 8.5, 11.2]
    assert abs(es.wilcoxon_signed_rank(b, a).pvalue - 0.3814544678) < 1e-9
    assert abs(es.wilcoxon_signed_rank(b, a, zeros=es.ZEROS_PRATT).pvalue - 0.4159698486) < 1e-9
    # one-sample against a reference value goes through the same differences
    v = np.array([10.3, 10.1, 9.9, 10.2, 10.1, 9.7])
    assert np.array_equal(es.paired_differences(v, 10.1) == 0, np.isclose(v, 10.1))


def test_two_way_comparisons_agree_with_prism():
    """Grouped data, two-way ANOVA, comparisons within each category (unequal n). Tukey and Šídák P from GraphPad
    Prism 9.5; Dunnett from R mvtnorm's exact integral (Prism's own Dunnett P is up to 4 % off with unequal n)."""
    df = pd.read_csv(os.path.join(os.path.dirname(__file__), "reference_r", "round2", "data", "tw05.csv"))
    cats, grps = sorted(df.cat.unique()), sorted(df.grp.unique())

    def run(**s):
        s["grouped_analysis"] = es.GROUPED_TWO_WAY
        res = es.calculate_statistics(df, "cat", "v", hue_col="grp", settings=s, x_order=cats, hue_order=grps)
        return {(c.category, c.group1, c.group2): c for c in res.comparisons}
    c1 = cats[0]
    tuk = run(two_way_family=es.FAMILY_CATEGORY)
    assert np.isclose(tuk[(c1, "G1", "G2")].p_value, 0.0003769818, rtol=1e-4)
    assert np.isclose(tuk[(c1, "G1", "G3")].p_value, 0.7872209820, rtol=1e-4)
    assert np.isclose(tuk[(c1, "G1", "G2")].ci_low, 1.548085710, atol=1e-6)
    sid = run(two_way_family=es.FAMILY_GRAPH, comparisons=es.COMPARE_SELECTED,
              pairs=[["G1", "G2"], ["G1", "G3"], ["G2", "G3"]])
    assert np.isclose(sid[(c1, "G1", "G2")].p_value, 0.0011680005, rtol=1e-5)
    assert np.isclose(sid[(c1, "G1", "G2")].ci_high, 6.339523462, atol=1e-6)
    dun = run(two_way_family=es.FAMILY_CATEGORY, comparisons=es.COMPARE_CONTROL, control="G1")
    assert np.isclose(dun[(c1, "G1", "G2")].p_value, 0.0002490446, rtol=1e-6)


def test_simulation_round_fixes():
    """Fixes from the simulation round (thousands of data sets with known truth, n = 3-6)."""
    # CIs follow the significance level, so they agree with the p-values
    rng = np.random.default_rng(5)
    df = pd.DataFrame({"g": np.repeat(list("AB"), 5), "v": rng.normal(0, 1, 10)})
    c = es.calculate_statistics(df, "g", "v", settings={"alpha_level": 0.01}).comparisons[0]
    a, b = df.v[:5].to_numpy(), df.v[5:].to_numpy()
    ci = st.ttest_ind(a, b, equal_var=False).confidence_interval(0.99)
    assert np.isclose(c.ci_low, ci.low) and np.isclose(c.ci_high, ci.high)
    assert es.ci_label(0.01) == "99% CI" and es.ci_label(0.05) == "95% CI"
    # a missing p stays missing
    assert np.isnan(es._sidak(float("nan"), 3))
    # Spearman: exact p up to 9 pairs (R cor.test, exact = TRUE)
    assert np.isclose(es.spearman([1, 3, 2, 5, 4, 6], [2, 1, 4, 3, 6, 5])[1], 0.3555556, atol=1e-7)
    assert np.isclose(es.spearman([1, 2, 3, 4, 5], [2, 1, 4, 5, 3])[1], 0.35, atol=1e-9)
    assert np.isclose(es.spearman(range(9), [3, 1, 2, 5, 4, 9, 8, 6, 7])[1], 0.01722332, atol=1e-8)
    # Cox hazard ratio (R coxph, Efron ties)
    from explot.kinds import survival as S
    ref = (np.array([5, 8, 8, 12, 15, 20, 22, 22, 30, 31.]), np.array([1, 1, 0, 1, 1, 0, 1, 1, 0, 1]))
    oth = (np.array([3, 4, 6, 6, 9, 10, 11, 14, 16, 18.]), np.array([1, 1, 1, 1, 0, 1, 1, 1, 1, 1]))
    assert np.allclose(S.hazard_ratio(ref, oth), [4.03805469, 1.20960326, 13.48035865], rtol=1e-6)
    # estimation plot: exact t interval for the mean difference, noncentral t for Hedges' g
    from explot.kinds import estimation as E
    a, b = np.array([5.1, 6.3, 4.8]), np.array([7.2, 8.9, 6.1])
    eff, lo, hi, _, p, how = E.estimate("Mean difference", a, b)
    w = st.ttest_ind(b, a, equal_var=False)
    assert how == "Welch t" and np.isclose(lo, w.confidence_interval().low) and np.isclose(p, w.pvalue)
    g, lo, hi, _, p, how = E.estimate("Hedges' g", a, b)
    k = (1 - 3 / (4 * 6 - 9)) * np.sqrt(2 / 3)
    assert how == "noncentral t" and np.isclose(st.nct.cdf(st.ttest_ind(b, a).statistic, 4, lo / k), 0.975)


def test_dunnett_agrees_with_r():
    """Dunnett's p-values (exact integral) agree with R's mvtnorm at high precision."""
    d = pd.DataFrame({"g": np.repeat(["C", "A", "B", "D"], [4, 5, 3, 6]),
                      "v": [10.1, 11.3, 9.8, 10.6, 12.9, 13.4, 11.8, 14.1, 12.2, 10.4, 11.9, 12.6,
                            9.7, 10.9, 11.5, 10.2, 12.8, 11.1]})
    r = es.calculate_statistics(d, "g", "v", settings={"anova_type": "One-way ANOVA", "comparisons": es.COMPARE_CONTROL,
                                                       "control": "C"})
    p = {c.group2: c.p_value for c in r.comparisons}
    assert np.allclose([p["A"], p["B"], p["D"]], [0.00567525, 0.28720196, 0.67162086], rtol=1e-5), p


def test_dunnett_t3():
    # the studentized maximum modulus: m = 1 is the t distribution, infinite df is Šídák on the normal
    assert np.isclose(es.smm_ppf(0.95, 1, 10), st.t.ppf(0.975, 10), atol=1e-4)
    assert np.isclose(es.smm_ppf(0.95, 3, 1e7), st.norm.ppf(1 - (1 - 0.95 ** (1 / 3)) / 2), atol=1e-4)
    assert abs(es.smm_ppf(0.95, 3, 10) - 2.8289) < 2e-3                     # Monte Carlo: 2.8255 ± 0.004
    rng = np.random.default_rng(2)
    samples = [rng.normal(10, 1, 4), rng.normal(13, 3, 5), rng.normal(9, 0.5, 3), rng.normal(12, 2, 6)]
    t3, t2 = es._dunnett_t3(samples), es._tamhane(samples)
    for k in t3:                                    # never less sensitive than T2, same Welch t
        assert t3[k]["p_value"] <= t2[k]["p_value"] + 1e-9 and np.isclose(t3[k]["statistic"], t2[k]["statistic"])
    assert es.DEFAULT_SETTINGS["posthoc_type"] == "Dunnett's T3"


def test_ratio_t_tests():
    rng = np.random.default_rng(3)
    ctrl = rng.lognormal(3, 0.4, 5)
    treat = ctrl * rng.lognormal(np.log(1.8), 0.15, 5)
    df = pd.DataFrame({"g": ["C"] * 5 + ["T"] * 5, "v": np.r_[ctrl, treat], "s": list(range(5)) * 2})
    c = es.calculate_statistics(df, "g", "v", settings={"test_type": es.RATIO_PAIRED, "subject_col": "s"}).comparisons[0]
    assert np.isclose(c.p_value, st.ttest_rel(np.log(ctrl), np.log(treat)).pvalue)
    assert np.isclose(c.difference, np.exp(np.mean(np.log(ctrl / treat))))
    fold = pd.DataFrame({"g": ["T"] * 5, "v": treat / ctrl})
    r = es.one_sample_vs_reference(fold, "g", "v", None, 1.0, test=es.ONE_SAMPLE_AUTO, normalised=True)
    assert r.comparisons[0].test.startswith("Ratio") and np.isclose(r.comparisons[0].p_value, c.p_value)
    plain = es.one_sample_vs_reference(fold, "g", "v", None, 0.0, test=es.ONE_SAMPLE_AUTO, normalised=False)
    assert plain.comparisons[0].test.startswith("One-sample")


def test_star_levels_stay_fixed():
    assert es.pval_to_annotation(0.03, 0.05) == "*" and es.pval_to_annotation(0.005, 0.05) == "**"
    assert es.pval_to_annotation(0.03, 0.01) == "ns" and es.pval_to_annotation(0.005, 0.01) == "**"
    assert es.pval_to_annotation(0.00005, 0.01) == "****" and es.pval_to_annotation(0.08, 0.1) == "*"


def test_hodges_lehmann():
    rng = np.random.default_rng(1)
    for n1, n2 in ((3, 4), (6, 9)):
        a, b = rng.normal(0, 1, n1), rng.normal(0.5, 1, n2)
        u = st.mannwhitneyu(a, b, method="exact", alternative="less")
        assert np.isclose(es._mwu_null_cdf(n1, n2)[int(u.statistic)], u.pvalue)
    d = rng.normal(0.3, 1, 12)
    w = st.wilcoxon(d, method="exact", alternative="greater")
    assert np.isclose(1 - es._signed_rank_null_cdf(12)[int(w.statistic) - 1], w.pvalue)
    a, b = np.array([1.0, 2, 3, 4]), np.array([0.0, 0.5, 1.5])
    est, lo, hi, lev = es.hodges_lehmann_two(a, b, with_level=True)   # 4 vs 3: at most 94.3%, so min to max
    assert est == np.median(np.subtract.outer(a, b)) and (lo, hi) == (-0.5, 4.0) and abs(lev - 0.9429) < 1e-4
    assert abs(es.hl_max_coverage(4, 3) - (1 - 2 / 35)) < 1e-12
    b = np.array([0.0, 0.5, 1.5, 2.2])
    est, lo, hi = es.hodges_lehmann_two(a, b)           # 4 vs 4: 97.1%
    assert est == np.median(np.subtract.outer(a, b)) and lo <= est <= hi
    cover = 0
    for _ in range(600):
        _, lo, hi = es.hodges_lehmann_two(rng.standard_t(3, 6) + 1, rng.standard_t(3, 7))
        cover += lo <= 1 <= hi
    assert cover / 600 > 0.93                       # exact coverage for 6 × 7 is 96.5 %


def test_pooled_tukey_and_dunnett_and_grouped_families():
    rng = np.random.default_rng(4)
    samples = [rng.normal(m, 1, n) for m, n in zip([0, 1, 0.4, 1.6], [5, 4, 6, 5])]
    means, ns = [x.mean() for x in samples], [len(x) for x in samples]
    df_ = sum(ns) - 4
    mse = sum(((x - x.mean()) ** 2).sum() for x in samples) / df_
    pairs = list(itertools.combinations(range(4), 2))
    tk, ref = es.tukey_pooled(means, ns, mse, df_, pairs), st.tukey_hsd(*samples)
    assert all(np.isclose(tk[p]["p_value"], ref.pvalue[p]) for p in pairs)
    dn = es.dunnett_pooled(means, ns, mse, df_, 0, [1, 2, 3])
    r = st.dunnett(*samples[1:], control=samples[0], rng=0)
    assert np.allclose([dn[(0, j)]["p_value"] for j in (1, 2, 3)], r.pvalue, atol=2e-3)
    d = pd.DataFrame({"cat": np.repeat(["D1", "D2"], 15), "grp": np.tile(np.repeat(["C", "A", "B"], 5), 2),
                      "v": rng.normal(0, 1, 30) + np.tile(np.repeat([0, 1.5, 0.5], 5), 2)})
    base = dict(anova_type="One-way ANOVA", posthoc_type="Tukey's HSD")
    one = es.calculate_statistics(d, "cat", "v", "grp", settings={**base, "grouped_analysis": es.GROUPED_SEPARATE_HOLM})
    own = es.calculate_statistics(d, "cat", "v", "grp", settings={**base, "grouped_analysis": es.GROUPED_SEPARATE_RAW})
    assert own.family_question and not one.family_question      # asked once while each category is its own
    assert all(np.isclose(a.p_value, 1 - (1 - b.p_value) ** 2) for a, b in zip(one.comparisons, own.comparisons))
    two = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY})
    assert all(c.test.startswith("Tukey") for c in two.comparisons)
    ctl = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY,
                                                                  "comparisons": es.COMPARE_CONTROL, "control": "C"})
    assert len(ctl.comparisons) == 4 and all(c.test.startswith("Dunnett") for c in ctl.comparisons)


def test_replicate_means_are_tested():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    rng = np.random.default_rng(5)
    rows = [(c, f"{c}{m}", 10 + s + e + rng.normal(0, 0.3)) for c, s in (("Ctrl", 0), ("KO", 0.8))
            for m, e in enumerate(rng.normal(0, 1, 3)) for _ in range(4)]
    df = pd.DataFrame(rows, columns=["Cond", "Mouse", "Val"])
    mm = df.groupby(["Cond", "Mouse"]).Val.mean()
    for kind in ("Bar", "Box", "Violin"):
        r = render(df, PlotSpec(kind=kind, x="Cond", y=["Val"], replicate="Mouse", stats=True), Figure()).stats
        c = r.comparisons[0]
        assert (c.n1, c.n2) == (3, 3) and np.isclose(c.p_value, st.ttest_ind(mm["Ctrl"], mm["KO"], equal_var=False).pvalue)
        assert "pseudoreplication" in r.notes[0]



RM04M = """50.1320050922762,50.1231151914595,48.72317805985677
49.25100282241003,51.025981751922274,49.97571501799353
47.860489879632595,50.190151783901946,49.96233699107866
45.39479101351243,,49.22154832125734
"""
SP03M = """subj,grp,time,v
G1S0,G1,T1,20.951522157961342
G1S0,G1,T2,22.443198154278868
G1S0,G1,T3,23.930081440681235
G1S1,G1,T1,19.021819363097354
G1S1,G1,T2,22.89130443585639
G1S1,G1,T3,22.364129117687487
G1S2,G1,T1,19.07571179631745
G1S2,G1,T2,19.88335105198856
G1S2,G1,T3,17.744247782231557
G2S0,G2,T1,21.73597795602669
G2S0,G2,T2,23.035601903141323
G2S0,G2,T3,23.72910818290019
G2S1,G2,T1,17.888235501681095
G2S1,G2,T2,18.951787047423792
G2S1,G2,T3,18.06358174471353
G2S2,G2,T1,22.077849339227683
G2S2,G2,T2,22.74427477243147
"""


def test_mixed_model_with_gaps_matches_lmertest():
    """Repeated measures with a missing value: REML mixed model with Satterthwaite df, as R lmerTest anova()."""
    import io
    w = pd.read_csv(io.StringIO(RM04M), header=None)
    rows = [(f"S{i}", f"G{j + 1}", w.iat[i, j]) for i in range(4) for j in range(3) if np.isfinite(w.iat[i, j])]
    df = pd.DataFrame(rows, columns=["s", "g", "v"])
    res = es.calculate_statistics(df, "g", "v", settings={"anova_type": "Repeated measures ANOVA",
                                  "posthoc_type": es.PAIRED_POSTHOC, "subject_col": "s"}, x_order=["G1", "G2", "G3"])
    o = res.omnibus[0]
    assert o.test.startswith("Mixed-effects model"), o
    assert abs(o.statistic - 2.5683796423) < 1e-6 and abs(o.df2 - 3.404757) < 1e-4 and abs(o.p_value - 0.2089232968) < 1e-6
    assert abs(o.extra["SD between subjects"] - 0.20094594) < 1e-5 and abs(o.extra["SD residual"] - 1.32852725) < 1e-6
    ab = res.comparisons[0]                       # paired t on the 3 subjects measured in both (as Prism's df)
    assert ab.n1 == 3 and ab.df == 2
    d = pd.read_csv(io.StringIO(SP03M))
    res = es.calculate_statistics(d, "time", "v", hue_col="grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM,
                                  "subject_col": "subj"}, x_order=["T1", "T2", "T3"], hue_order=["G1", "G2"])
    om = {o.test.split("– ")[1].split(" (")[0]: o for o in res.omnibus}
    for key, F, ddf, p in (("grp", 0.02452052, 4.037237, 0.8830867988), ("time", 2.93011449, 7.101788, 0.1180685016),
                           ("Interaction", 0.31943903, 7.101788, 0.7364763821)):
        assert abs(om[key].statistic / F - 1) < 1e-6 and abs(om[key].df2 / ddf - 1) < 1e-5, (key, om[key])
        assert abs(om[key].p_value - p) < 1e-6
    assert all(not c.error for c in res.comparisons)


def test_dunn_after_friedman_uses_rank_sums():
    """Dunn's test after a Friedman test: Friedman rank sums, Bonferroni (as Prism)."""
    rng = np.random.default_rng(3)
    m = rng.normal(0, 1, (8, 4)) + np.array([0, 0.5, 1, 2])
    rows = [(f"S{i}", f"G{j}", m[i, j]) for i in range(8) for j in range(4)]
    df = pd.DataFrame(rows, columns=["s", "g", "v"])
    res = es.calculate_statistics(df, "g", "v", settings={"anova_type": "Friedman test (non-parametric)",
                                  "posthoc_type": "Dunn's test", "subject_col": "s"}, x_order=["G0", "G1", "G2", "G3"])
    ranks = np.apply_along_axis(lambda r: r.argsort().argsort() + 1, 1, m).sum(axis=0)
    c = res.comparisons[2]                         # G0 vs G3
    z = (ranks[0] - ranks[3]) / np.sqrt(8 * 4 * 5 / 6)
    assert c.test.startswith("Dunn's test for Friedman")
    assert abs(c.p_value - min(1, 6 * 2 * st.norm.sf(abs(z)))) < 1e-12
    assert not any("ignores the pairing" in w for w in res.warnings)


def test_old_grouped_option_name_still_loads():
    """Projects up to 1.0b3 stored 'Separate tests per category (Holm-Šídák across categories)'."""
    old = "Separate tests per category (Holm-Šídák across categories)"
    assert es.LEGACY_OPTIONS[old] == es.GROUPED_SEPARATE_HOLM
    d = pd.DataFrame({"cat": ["a"] * 6 + ["b"] * 6, "grp": (["x"] * 3 + ["y"] * 3) * 2,
                      "v": [1, 2, 3, 4, 5, 6, 2, 3, 4, 5, 6, 8.]})
    r = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": old})
    assert r.settings["grouped_analysis"] == es.GROUPED_SEPARATE_HOLM
    assert all(c.adjustment.startswith("Holm-Šídák") for c in r.comparisons)
    r = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": "Separate tests per category (uncorrected)"})
    assert r.settings["grouped_analysis"] == es.GROUPED_SEPARATE_RAW
    from explot import legacy
    assert legacy.__name__ and es.DEFAULT_SETTINGS["grouped_analysis"] == es.GROUPED_SEPARATE_RAW

SEAP = """AtPIF1 660 43.3582949308756|AtPIF1 660 51.879840589518|AtPIF1 660 52.3338220918866|AtPIF1 740 32.7500106251859
AtPIF1 740 37.9374868226861|AtPIF1 740 34.9864273666456|AtPIF1 Dark 16.5504992319509|AtPIF1 Dark 18.0210918114144
AtPIF1 Dark 21.2938942777652|AtPIF3 660 62.5582437275986|AtPIF3 660 73.4062980030722|AtPIF3 660 75.6142065819485
AtPIF3 740 37.6267281105991|AtPIF3 740 41.7493796526055|AtPIF3 740 41.7877821103628|AtPIF3 Dark 13.0913978494624
AtPIF3 Dark 12.9224270353303|AtPIF3 Dark 16.6129032258065|AtPIF6 660 0.335359394035701|AtPIF6 660 0.212990763895278
AtPIF6 660 0.357609819877837|AtPIF6 740 0.314311222996312|AtPIF6 740 0.394513815127362|AtPIF6 740 0.308212829069336
AtPIF6 Dark 0.329504935865805|AtPIF6 Dark 0.271291409837162|AtPIF6 Dark 0.206979489881545|MpPIF 660 30.7583474816072
MpPIF 660 35.4983660130719|MpPIF 660 35.2343897377853|MpPIF 740 27.0204550008197|MpPIF 740 33.2157084678806
MpPIF 740 27.5486785304457|MpPIF Dark 7.24155819656669|MpPIF Dark 7.01428420830698|MpPIF Dark 8.14610450858329"""


def _seap():
    rows = [r.split() for r in SEAP.replace("\n", "|").split("|")]
    return pd.DataFrame([(c, g, float(v)) for c, g, v in rows], columns=["c", "g", "v"])


def test_log_scale_matches_r():
    # SEAP reporter activities (U/L), constructs x light; R: lm(log(v) ~ c*g), car::Anova type III,
    # emmeans pairs(~ g | c, adjust="tukey", type="response"); t.test(log(v) ~ g) for Welch
    df = _seap()
    r = es.calculate_statistics(df, "c", "v", "g", {"grouped_analysis": es.GROUPED_TWO_WAY, "log_scale": True,
                                                   "two_way_family": es.FAMILY_CATEGORY})
    assert r.log_scale and not r.error
    F = {o.test.split("–")[-1].strip()[:3]: o.statistic for o in r.omnibus}
    assert abs(F["Int"] - 19.39053984) < 1e-6 and abs(F["c ("] - 2281.66787656) < 1e-5
    assert abs(F["g ("] - 178.5955048) < 1e-6
    c = next(c for c in r.comparisons if c.category == "AtPIF1" and (c.group1, c.group2) == ("660", "740"))
    assert c.difference_name == "Ratio of geometric means"
    for got, want in ((c.difference, 1.393877349), (c.ci_low, 1.040939242), (c.ci_high, 1.866481717),
                      (c.p_value, 2.366733058e-02)):
        assert abs(got / want - 1) < 1e-6, (got, want)
    w = es.calculate_statistics(df[(df.c == "MpPIF") & (df.g != "660")], "g", "v", None, {"log_scale": True})
    c = w.comparisons[0]
    for got, want in ((c.difference, 3.9095238109284), (c.ci_low, 3.0952927553181), (c.ci_high, 4.9379421064312),
                      (c.p_value, 0.0001546351876)):
        assert abs(got / want - 1) < 1e-8, (got, want)
    d = next(d for d in w.descriptives if d.group == "Dark")
    vals = df[(df.c == "MpPIF") & (df.g == "Dark")].v
    assert abs(d.mean - vals.mean()) < 1e-12                         # descriptives stay on the original scale
    assert abs(d.geo_mean - math.exp(np.log(vals).mean())) < 1e-12


def test_log_scale_consistency():
    df = long_df(A=A, B=B, C=C)
    for settings in ({}, {"test_type": "Paired t-test"}, {"anova_type": "One-way ANOVA", "posthoc_type": "Tukey's HSD"},
                     {"anova_type": "Repeated measures ANOVA", "posthoc_type": es.PAIRED_POSTHOC}):
        sub = df if "anova_type" in settings else df[df.cat != "C"]
        on = es.calculate_statistics(sub, "cat", "val", None, {**settings, "log_scale": True})
        logged = es.calculate_statistics(sub.assign(val=np.log(sub.val)), "cat", "val", None, settings)
        for a, b in zip(on.comparisons, logged.comparisons):
            assert abs(a.p_value - b.p_value) < 1e-12
            assert abs(math.log(a.difference) - b.difference) < 1e-12
            assert abs(math.log(a.ci_low) - b.ci_low) < 1e-12 and abs(math.log(a.ci_high) - b.ci_high) < 1e-12
    # the ratio paired t-test on a log scale is the paired t-test of the logs (not logged twice)
    sub = df[df.cat != "C"]
    ratio = es.calculate_statistics(sub, "cat", "val", None, {"test_type": es.RATIO_PAIRED})
    both = es.calculate_statistics(sub, "cat", "val", None, {"test_type": es.RATIO_PAIRED, "log_scale": True})
    assert abs(ratio.comparisons[0].p_value - both.comparisons[0].p_value) < 1e-12
    assert abs(ratio.comparisons[0].difference - both.comparisons[0].difference) < 1e-12
    # ranks do not change on a log scale
    mw = [es.calculate_statistics(sub, "cat", "val", None, {"test_type": "Mann-Whitney U test (non-parametric)",
                                                           "log_scale": log}).comparisons[0].p_value
          for log in (False, True)]
    assert mw[0] == mw[1]
    # values of 0 or below: a clear error, no test
    bad = es.calculate_statistics(sub.assign(val=sub.val - 10), "cat", "val", None, {"log_scale": True})
    assert "above 0" in bad.error and not bad.comparisons
    assert not es.calculate_statistics(sub, "cat", "val", None, {}).log_scale

def test_fdr_across_categories_matches_benjamini_hochberg():
    from statsmodels.stats.multitest import multipletests
    rng = np.random.default_rng(21)
    rows = [(f"gene{c}", g, rng.normal(10 + (c * 0.6 if g == "KO" else 0), 1))
            for c in range(8) for g in ("WT", "KO") for _ in range(5)]
    d = pd.DataFrame(rows, columns=["cat", "grp", "v"])
    raw = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_RAW})
    fdr = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_FDR})
    holm = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_HOLM})
    p = np.array([c.p_value for c in raw.comparisons])
    q = np.array([c.p_value for c in fdr.comparisons])
    assert np.allclose(q, multipletests(p, method="fdr_bh")[1])
    assert np.allclose([c.p_unadjusted for c in fdr.comparisons], p)
    assert all("Benjamini-Hochberg, m=8" in c.adjustment for c in fdr.comparisons)
    assert all(c.significance == es.pval_to_annotation(c.p_value, 0.05) for c in fdr.comparisons)
    # more power than the family-wise correction, never more than uncorrected
    assert np.all(q <= np.array([c.p_value for c in holm.comparisons]) + 1e-12) and np.all(q >= p - 1e-12)
    assert any("false discovery rate" in n for n in fdr.notes)
    # 3+ groups: BH over the post-hoc p-values adjusted within each category
    rows = [(f"c{c}", g, rng.normal(10 + gi * c * 0.4, 1)) for c in range(4)
            for gi, g in enumerate(("A", "B", "C")) for _ in range(5)]
    d = pd.DataFrame(rows, columns=["cat", "grp", "v"])
    own = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_RAW})
    fdr = es.calculate_statistics(d, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_SEPARATE_FDR})
    p = np.array([c.p_value for c in own.comparisons])
    assert len(p) == 12 and np.allclose([c.p_value for c in fdr.comparisons], multipletests(p, method="fdr_bh")[1])
    assert all("within the category, then FDR" in c.adjustment for c in fdr.comparisons)
    assert not fdr.family_question


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_") and callable(f)]
    failed = 0
    for name, fn in tests:
        try:
            fn()
            print(f"PASS {name}")
        except Exception as e:  # noqa: BLE001
            failed += 1
            print(f"FAIL {name}: {e!r}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)


# R reference script (base R 4.6.1):
#   A <- c(9.1, 10.2, 11.5, 8.7, 12.0, 10.8, 9.9, 11.1)
#   B <- c(12.3, 13.1, 11.8, 14.2, 12.9, 13.5, 12.05, 14.8)
#   C <- c(10.5, 16.2, 9.0, 18.4, 12.25, 15.1, 11.0, 17.3)
#   t.test(A, B, var.equal=TRUE); t.test(A, B); t.test(A, B, alternative="less")
#   t.test(A, B, paired=TRUE); wilcox.test(A, B); wilcox.test(A, C)
#   wilcox.test(A, C, paired=TRUE)
#   v <- c(A, B, C); g <- factor(rep(c("A","B","C"), each=8)); s <- factor(rep(1:8, 3))
#   summary(aov(v ~ g)); oneway.test(v ~ g, var.equal=FALSE); TukeyHSD(aov(v ~ g))
#   kruskal.test(v ~ g); friedman.test(cbind(A, B, C)); summary(aov(v ~ g + Error(s/g)))
