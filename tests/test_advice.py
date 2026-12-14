"""Hints on the choice of test, and the test wizard's recommendations (explot.advice)."""
import os
import sys
import traceback

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot import advice  # noqa: E402
from explot.core import stats as st  # noqa: E402

rng = np.random.default_rng(7)


def run(df, x, v, hue=None, **settings):
    def rerun(changes=None):
        return st.calculate_statistics(df, x, v, hue, settings={**settings, **(changes or {})})
    return rerun(), rerun


def long(**groups):
    return pd.DataFrame({"g": np.repeat(list(groups), [len(a) for a in groups.values()]),
                         "v": np.concatenate([np.asarray(a, float) for a in groups.values()])})


def buttons(hs):
    return [h.button for h in hs]


def test_mann_whitney_that_cannot_reach_significance():
    res, rerun = run(long(A=[1, 2, 3], B=[7, 8, 9]), "g", "v", test_type=advice.MANN_WHITNEY)
    hs = advice.hints(res, rerun)
    assert "Use Welch's t-test" in buttons(hs)
    h = hs[buttons(hs).index("Use Welch's t-test")]
    assert h.kind == "warning" and h.action == {"test_type": advice.WELCH_T} and "0.1" in h.text
    res, rerun = run(long(A=range(8), B=range(5, 13)), "g", "v", test_type=advice.MANN_WHITNEY)
    assert "Use Welch's t-test" not in buttons(advice.hints(res, rerun))


def test_unequal_spread_with_equal_variance_tests():
    df = long(A=rng.normal(10, 1, 8), B=rng.normal(12, 1, 8), C=rng.normal(14, 6, 8))
    res, rerun = run(df, "g", "v", anova_type=advice.ONE_WAY, posthoc_type="Tukey's HSD")
    hs = advice.hints(res, rerun)
    assert "Use Welch's ANOVA" in buttons(hs), [h.text for h in hs]
    assert "The ordinary one-way ANOVA and Tukey's HSD assume equal variances" in hs[0].text
    res, rerun = run(df, "g", "v")          # default Welch's ANOVA: nothing to say
    assert "Use Welch's ANOVA" not in buttons(advice.hints(res, rerun))
    res, rerun = run(df.query("g != 'B'"), "g", "v", test_type=advice.STUDENT_T)
    assert "Use Welch's t-test" in buttons(advice.hints(res, rerun))


def test_many_groups_all_pairs():
    df = long(**{f"G{i}": rng.normal(10 + i, 1, 6) for i in range(6)})
    res, rerun = run(df, "g", "v")
    hs = advice.hints(res, rerun)
    assert "Compare each with a control" in buttons(hs) and "15 pairwise" in hs[-1].text
    res, rerun = run(df, "g", "v", comparisons=st.COMPARE_CONTROL)
    assert "Compare each with a control" not in buttons(advice.hints(res, rerun))


def test_skewed_data_suggest_ranks():
    df = long(A=rng.lognormal(0, 1.2, 30), B=rng.lognormal(0.5, 1.2, 30), C=rng.lognormal(1, 1.2, 30))
    res, rerun = run(df, "g", "v")
    hs = advice.hints(res, rerun)
    assert "Use rank-based tests" in buttons(hs)
    h = hs[buttons(hs).index("Use rank-based tests")]
    assert h.action["anova_type"] == advice.KRUSKAL and "log scale" in h.text


def test_grouped_choice_that_changes_the_result():
    # category Lo: small spread, a real difference; category Hi: huge spread. The pooled variance of
    # the two-way ANOVA hides the difference in Lo.
    rows = []
    for cat, sd, shift in (("Lo", 0.3, 0.6), ("Hi", 30, 0)):
        for grp, d in (("Ctrl", 0), ("Trt", shift)):
            for v in rng.normal(10 + d, sd, 6):
                rows.append((cat, grp, v))
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    res, rerun = run(df, "c", "v", "g")
    alt = rerun({"grouped_analysis": st.GROUPED_TWO_WAY})
    lo = res.get_comparison("Ctrl", "Trt", "Lo").p_value, alt.get_comparison("Ctrl", "Trt", "Lo").p_value
    assert lo[0] <= 0.05 < lo[1], lo
    hs = advice.hints(res, rerun)
    assert hs and "two-way ANOVA" in hs[0].text and "Lo" in hs[0].text and not hs[0].action  # separate is right
    res2, rerun2 = run(df, "c", "v", "g", grouped_analysis=st.GROUPED_TWO_WAY)
    hs = advice.hints(res2, rerun2)
    assert hs[0].kind == "warning" and hs[0].button == "Use separate tests"
    assert hs[0].action == {"grouped_analysis": st.GROUPED_SEPARATE_RAW}


def test_no_hints_without_results():
    assert advice.hints(None) == []
    res, _ = run(long(A=[1.0, 2, 3, 4], B=[2.0, 3, 4, 5]), "g", "v")
    assert advice.hints(res) == []


def test_recommend():
    s, why = advice.recommend(paired=False, ranks=False, k=3)
    assert s["anova_type"] == advice.WELCH_ANOVA and s["test_type"] == advice.WELCH_T
    assert s["posthoc_type"] == "Dunnett's T3" and "grouped_analysis" not in s and len(why) == 2
    s, _ = advice.recommend(paired=True, ranks=False, k=4, compare=st.COMPARE_CONTROL, control="Veh")
    assert s["anova_type"] == advice.RM_ANOVA and s["posthoc_type"] == st.PAIRED_POSTHOC and s["control"] == "Veh"
    s, _ = advice.recommend(paired=True, ranks=True, k=2)
    assert s["test_type"] == advice.WILCOXON and s["anova_type"] == advice.FRIEDMAN
    s, why = advice.recommend(paired=False, ranks=False, k=2, two_way=True)
    assert s["grouped_analysis"] == st.GROUPED_TWO_WAY
    s, _ = advice.recommend(paired=True, ranks=False, k=2, two_way=True)     # no repeated-measures two-way
    assert s["grouped_analysis"] == st.GROUPED_SEPARATE_RAW
    for paired in (False, True):
        for ranks in (False, True):
            s, _ = advice.recommend(paired, ranks, 3)
            assert s["test_type"] in st.TTEST_OPTIONS and s["anova_type"] in st.ANOVA_OPTIONS
            assert s["posthoc_type"] in st.POSTHOC_OPTIONS


def test_minimum_p_of_rank_tests():
    from scipy import stats
    assert abs(advice.min_p_mann_whitney(3, 3) - stats.mannwhitneyu([1, 2, 3], [4, 5, 6]).pvalue) < 1e-12
    assert abs(advice.min_p_wilcoxon(5) - stats.wilcoxon([1, 2, 3, 4, 5]).pvalue) < 1e-12


def _mice():
    mice = rng.normal(50, 15, 6)
    return pd.DataFrame({"Mouse": np.tile([f"M{i}" for i in range(6)], 3), "g": np.repeat(["Base", "Drug", "Wash"], 6),
                         "v": np.concatenate([mice, mice + 4 + rng.normal(0, 1, 6), mice + 1 + rng.normal(0, 1, 6)])})


def _cells():
    rows = [(f"E{e}", c, rng.normal(10 + i + e, 2)) for e in range(3) for i, c in enumerate("ABC") for _ in range(25)]
    return pd.DataFrame(rows, columns=["Experiment", "g", "v"])


def test_design_detects_subjects_and_experiments():
    d = advice.design(_mice(), "g", "v")
    assert d.kind == "subject" and d.column == "Mouse" and d.units == 6 and d.in_every_group
    d = advice.design(_cells(), "g", "v")
    assert d.kind == "replicate" and d.column == "Experiment" and d.units == 3 and d.per_cell == 25
    # different animals in each group: nested, no pairing
    nested = _mice().assign(Mouse=[f"M{i}" for i in range(18)])
    assert advice.design(nested, "g", "v") is None
    # a numeric measurement column is not an ID; a numeric column named like one is
    m = _mice().assign(Weight=np.tile(np.arange(6), 3), Mouse=None)
    assert advice.design(m.drop(columns="Mouse"), "g", "v") is None
    assert advice.design(m.drop(columns="Mouse").rename(columns={"Weight": "Animal"}), "g", "v").kind == "subject"


def test_hints_from_the_design():
    df = _cells()
    res, rerun = run(df, "g", "v")
    hs = advice.hints(res, rerun, advice.design(df, "g", "v"))
    h = hs[0]
    assert h.kind == "warning" and h.button == "Use 'Experiment' as Replicate"
    assert h.action == {"replicate": "Experiment"}
    df = _mice()
    res, rerun = run(df, "g", "v")
    hs = advice.hints(res, rerun, advice.design(df, "g", "v"))
    assert hs[0].button == "Use paired tests" and hs[0].action["replicate"] == "Mouse"
    res, rerun = run(df, "g", "v", anova_type=advice.RM_ANOVA, posthoc_type=st.PAIRED_POSTHOC, subject_col="Mouse")
    assert "Use paired tests" not in buttons(advice.hints(res, rerun, advice.design(df, "g", "v")))


def test_wizard_starts_from_the_data():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])          # noqa: F841
    from explot.ui.help_dialogs import TestWizard

    def wizard(df, **settings):
        res, _ = run(df, "g", "v", **settings)
        groups = list(dict.fromkeys(df["g"]))
        d = TestWizard(None, res, settings, groups, {"df": df, "x": "g", "value": "v", "hue": None, "replicate": None})
        for _ in range(len(d.pages) - 1):
            d._go(1)
        return d, d.result_settings

    d, s = wizard(_mice())
    assert s["anova_type"] == advice.RM_ANOVA and s["replicate"] == "Mouse"
    d, s = wizard(_cells())
    assert s["kind"] == "Scatter dot" and s["replicate"] == "Experiment" and s["anova_type"] == advice.RM_ANOVA
    skewed = long(A=rng.lognormal(0, 1.2, 30), B=rng.lognormal(0.5, 1.2, 30), C=rng.lognormal(1, 1.2, 30))
    d, s = wizard(skewed)
    assert not s["log_scale"] and s["anova_type"] == advice.KRUSKAL    # skewed: ranks; fold changes never preset
    d, s = wizard(skewed.assign(v=skewed["v"] - 2))                       # values below 0: no log scale
    assert not s["log_scale"] and s["anova_type"] == advice.KRUSKAL and not d.ranks.button(2).isEnabled()
    d, s = wizard(long(A=[1, 1.2, 0.9], B=[2.1, 2.5, 1.9]), test_type=advice.MANN_WHITNEY)
    assert s["test_type"] == advice.WELCH_T            # too few values to start from ranks
    d.ranks.button(1).setChecked(True)
    d._show(len(d.pages) - 1)
    assert "cannot give p" in d.summary.text()
    d = TestWizard(None, None, {}, ["Only"])
    assert len(d.pages) == 1 and d.result_settings is None


def test_wizard_grouped_choices_and_sketch():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])          # noqa: F841
    from explot.ui.help_dialogs import TestWizard
    rows = [(c, g, v) for c in [f"G{i}" for i in range(6)] for gi, g in enumerate(("Ctrl", "KO"))
            for v in rng.normal(10 + gi, 1, 5)]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    res = st.calculate_statistics(df, "c", "v", "g", {})
    d = TestWizard(None, res, {}, ["Ctrl", "KO"], {"df": df, "x": "c", "value": "v", "hue": None, "replicate": None})
    assert d.two_way.checkedId() == 0                         # the default: each category on its own
    d._show(d.pages.index(d.grouped_page))
    assert all(d.SUGGESTED not in d.two_way.button(i).text() for i in range(4))   # the conclusion is the user's
    lay = d.grouped_page.layout()
    order = [lay.indexOf(d.two_way.button(i)) for i in (0, 1, 3, 2)]
    assert order == sorted(order)                             # none, Holm-Šídák, FDR, then the two-way ANOVA
    assert "G0" in d.grouped_desc[0].text() and "KO differs from Ctrl" in d.grouped_desc[0].text()
    assert "no correction across the categories" in d.grouped_page.note.text()
    d.two_way.button(3).setChecked(True)
    assert d.sketch.state["fdr"] and "Benjamini-Hochberg" in d.sketch_note.text()
    assert "Benjamini-Hochberg" in d.grouped_page.note.text() and "q-values" in d.grouped_page.note.text()
    d.two_way.button(0).setChecked(True)
    assert "26%" in d.sketch_note.text()                      # 1 - 0.95 ** 6
    d.two_way.button(1).setChecked(True)
    assert d.sketch.state["analysis"] == "graph" and "Holm-Šídák" in d.sketch_note.text()
    d._skip()
    assert d.result_settings["grouped_analysis"] == st.GROUPED_SEPARATE_HOLM
    assert "Holm-Šídák" in d.summary.text()
    d.two_way.button(3).setChecked(True)
    d._show(len(d.pages) - 1)
    assert d.result_settings["grouped_analysis"] == st.GROUPED_SEPARATE_FDR
    assert "false discovery rate" in d.summary.text()
    d.two_way.button(2).setChecked(True)
    d._show(len(d.pages) - 1)
    assert d.result_settings["grouped_analysis"] == st.GROUPED_TWO_WAY
    d.sketch.grab()                                           # paints without errors
    for focus in ("replicates", "paired", "compare", "grouped", "values", "summary"):
        d.sketch.show(focus=focus, paired=True, superplot=focus == "replicates", ranks=focus == "values",
                      analysis="own", warn={"G0": "x"})
        d.sketch.grab()


def test_multiplicative_values_suggest_a_log_scale():
    # SD proportional to the mean (constant CV) over a 30-fold range: multiplicative
    rows = [(c, g, v) for c, base in (("X", 1), ("Y", 5), ("Z", 30)) for g, f in (("Ctrl", 1), ("Drug", 2.5))
            for v in base * f * np.exp(rng.normal(0, 0.12, 6))]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    res = st.calculate_statistics(df, "c", "v", "g", {"grouped_analysis": st.GROUPED_TWO_WAY})
    sp = advice.spread(res)
    assert sp.multiplicative and 0.6 < sp.slope < 1.4
    hs = advice.hints(res)
    assert "Use a log scale" not in buttons(hs)            # pointed out, never switched on
    assert any("by how many fold" in h.text for h in hs)
    sep = [h for h in hs if h.button == "Use separate tests"]
    assert sep and "fold changes (log scale)" in sep[0].text  # pooled variance: both ways out are named
    on = st.calculate_statistics(df, "c", "v", "g", {"grouped_analysis": st.GROUPED_TWO_WAY, "log_scale": True})
    assert not {"Use a log scale", "Use separate tests"} & set(buttons(advice.hints(on)))
    # constant SD over the same range: additive; a log scale is questioned
    rows = [(c, g, v) for c, base in (("X", 10), ("Y", 50), ("Z", 300)) for g, f in (("Ctrl", 0), ("Drug", 5))
            for v in base + f + rng.normal(0, 2, 6)]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    on = st.calculate_statistics(df, "c", "v", "g", {"log_scale": True})
    assert advice.spread(on).additive and "Use the original scale" in buttons(advice.hints(on))
    assert "Use a log scale" not in buttons(advice.hints(st.calculate_statistics(df, "c", "v", "g", {})))


def test_recommend_log_scale():
    s, why = advice.recommend(paired=False, ranks=False, k=3, log=True)
    assert s["log_scale"] and any("fold changes" in w for w in why)
    s, _ = advice.recommend(paired=False, ranks=True, k=3, log=True)
    assert not s["log_scale"]                              # ranks: a log changes nothing


def test_two_way_with_unequal_sds_offers_separate_tests():
    rows = [(c, g, v) for c, sd in (("X", 0.2), ("Y", 30)) for g, mu in (("A", 10), ("B", 60))
            for v in rng.normal(mu, sd, 5)]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    res = st.calculate_statistics(df, "c", "v", "g", {"grouped_analysis": st.GROUPED_TWO_WAY})
    hs = advice.hints(res)
    assert "Use separate tests" in buttons(hs)



def test_screen_of_many_categories_suggests_correction():
    rng = np.random.default_rng(7)
    rows = [(f"gene{c}", g, rng.normal(10 + (3 if c == 0 and g == "KO" else 0), 1))
            for c in range(6) for g in ("WT", "KO") for _ in range(4)]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    res, rerun = run(df, "c", "v", "g")
    hs = [h for h in advice.hints(res, rerun) if "without a correction across them" in h.text]
    assert hs and "6 categories" in hs[0].text and not hs[0].action and "false discovery rate" in hs[0].text
    res, rerun = run(df[df.c.isin(["gene0", "gene1", "gene2"])], "c", "v", "g")     # few categories: no hint
    assert not [h for h in advice.hints(res, rerun) if "without a correction across them" in h.text]

if __name__ == "__main__":
    tests = [(k, f) for k, f in sorted(globals().items()) if k.startswith("test_")]
    ok = 0
    for name, fn in tests:
        try:
            fn()
            ok += 1
            print("PASS", name)
        except Exception:                    # noqa: BLE001
            print("FAIL", name)
            traceback.print_exc()
    print(f"\n{ok}/{len(tests)} passed")
    sys.exit(0 if ok == len(tests) else 1)
