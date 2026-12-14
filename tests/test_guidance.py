"""The guidance agrees with what runs: the methods text names the tests and corrections that were computed,
and every one-click hint changes the analysis and does not come back (or flip back) once applied."""
import os
import sys
import warnings

import matplotlib
matplotlib.use("Agg")
import numpy as np
import pandas as pd
from matplotlib.figure import Figure

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot import advice, methods  # noqa: E402
from explot.core import stats as st  # noqa: E402
from explot.plotting import PlotSpec, render  # noqa: E402

warnings.simplefilter("ignore")


def grouped(ncat, k, n=5, seed=3, spread=0.3, skew=False):
    rng = np.random.default_rng(seed)
    rows = []
    for i in range(ncat):
        for j in range(k):
            sd = spread * (1 + 3 * (j == k - 1 and i == 0))
            for r in range(n):
                v = rng.lognormal(np.log(5 + i + 2 * j), sd) if skew else rng.normal(5 + i + 2 * j, sd * 5)
                rows.append((f"C{i}", f"G{j}", f"e{r % 3}", float(v)))
    return pd.DataFrame(rows, columns=["c", "g", "rep", "v"])


def text_for(df, settings, **kw):
    spec = PlotSpec(kind="Bar", y=["v"], stats=True, stats_settings=settings, **{"x": "c", "group": "", **kw})
    r = render(df, spec, Figure())
    return r.stats, methods.methods(spec, r)


def test_methods_text_names_what_ran():
    cases = [
        (grouped(2, 2), {}, dict(group="g"), ["separate test", "without adjustment across"]),
        (grouped(5, 2), {"grouped_analysis": st.GROUPED_SEPARATE_HOLM}, dict(group="g"), ["Holm-Šídák"]),
        (grouped(5, 2), {"grouped_analysis": st.GROUPED_SEPARATE_FDR}, dict(group="g"), ["false discovery rate"]),
        (grouped(3, 3), {"grouped_analysis": st.GROUPED_SEPARATE_FDR}, dict(group="g"),
         ["false discovery rate", "post-hoc correction within each category"]),
        (grouped(3, 3), {"grouped_analysis": st.GROUPED_SEPARATE_HOLM}, dict(group="g"), ["Šídák"]),
        (grouped(3, 2), {"grouped_analysis": st.GROUPED_TWO_WAY}, dict(group="g"),
         ["a two-way ANOVA ('c' × 'g'"]),
        (grouped(2, 1, n=9), {}, dict(replicate="rep", error="SEM"), ["averaged", "n is the number of replicates"]),
        (grouped(2, 1, n=3), {"test_type": "Paired t-test"}, dict(replicate="rep"), ["a paired t-test",
                                                                                     "matched by 'rep'"]),
        (grouped(2, 1, skew=True), {"log_scale": True}, {}, ["log-transformed"]),
    ]
    for df, settings, kw, want in cases:
        res, text = text_for(df, settings, **kw)
        for w in want:
            assert w in text, (settings, kw, w, text)
        assert "(m=" not in text and "((" not in text, text
        assert "SuperPlot" not in text, "a bar graph is not a SuperPlot: " + text
        for c in res.comparisons:               # every test that ran is named
            assert c.test.split(" ")[0].lower() in text.lower() or "two-way" in text, (c.test, text)



def test_publication_draft():
    df = grouped(3, 1, n=6)
    spec = PlotSpec(kind="Bar", x="c", y=["v"], group="", stats=True, error="SEM")
    r = render(df, spec, Figure())
    d = methods.draft(spec, r)
    for part in ("STATISTICAL ANALYSIS", "SOFTWARE", "WHAT THE GRAPH SHOWS", "mean ± standard error of the mean",
                 "n = 6 per group", "[independent experiments", "Welch's ANOVA, followed by Dunnett's T3",
                 "**** P ≤ 0.0001", "* P ≤ 0.05", "without a bracket are not significant", "two-sided",
                 "ExPlot", "statsmodels"):
        assert part in d, (part, d)
    assert d.count("n = 6") == 1, d
    # replicates: n is named, and stars follow alpha and the ns setting
    spec = PlotSpec(kind="Bar", x="c", y=["v"], group="", stats=True, replicate="rep", show_ns=True,
                    stats_settings={"alpha_level": 0.01})
    d = methods.draft(spec, render(grouped(2, 1, n=9), spec, Figure()))
    assert "biological replicates ('rep')" in d and "[independent" not in d, d
    assert "* P ≤ 0.05" not in d and "** P ≤ 0.01" in d and "ns, not significant" in d, d
    # box plots and two-way ANOVA
    spec = PlotSpec(kind="Box", x="c", y=["v"], group="g", stats=True,
                    stats_settings={"grouped_analysis": st.GROUPED_TWO_WAY})
    d = methods.draft(spec, render(grouped(3, 2), spec, Figure()))
    assert "most extreme values within 1.5" in d and "two-way ANOVA" in d, d
    assert d.count("anova_lm") == 1, d
    # no statistics: still a legend, no stars
    spec = PlotSpec(kind="Bar", x="c", y=["v"], group="", stats=False)
    d = methods.draft(spec, render(grouped(2, 1), spec, Figure()))
    assert "WHAT THE GRAPH SHOWS" in d and "P ≤" not in d, d

def test_hints_change_the_analysis_and_stay_applied():
    datasets = [
        ("2 groups", grouped(2, 1), None),
        ("2 groups skewed", grouped(2, 1, n=12, skew=True, spread=0.9), None),
        ("4 groups", grouped(4, 1), None),
        ("4 groups unequal SD", grouped(4, 1, spread=0.6), None),
        ("grouped 6x2", grouped(6, 2, spread=0.15), "g"),
        ("grouped 3x3", grouped(3, 3), "g"),
        ("grouped 3x2 unequal", grouped(3, 2, spread=0.6), "g"),
        ("multiplicative", grouped(3, 2, n=6, skew=True, spread=0.5), "g"),
    ]
    start = [{}, {"test_type": "Student's t-test (unpaired, equal variances)", "anova_type": "Ordinary one-way ANOVA",
                  "posthoc_type": "Tukey's HSD"}, {"grouped_analysis": st.GROUPED_TWO_WAY}]
    checked = 0
    for name, df, hue in datasets:
        for base in start:
            def rerun(changes=None, base=base, df=df, hue=hue):
                return st.calculate_statistics(df, "c", "v", hue, settings={**base, **(changes or {})})
            res = rerun()
            for h in advice.hints(res, rerun):
                if not h.action:
                    continue
                s0 = {**st.DEFAULT_SETTINGS, **res.settings}
                assert any(str(s0.get(k)) != str(v) for k, v in h.action.items()), \
                    f"{name}: hint '{h.button}' changes nothing ({h.action})"
                after = rerun(h.action)
                again = [g for g in advice.hints(after, lambda c=None: rerun({**h.action, **(c or {})}))
                         if g.button == h.button and g.action == h.action]
                assert not again, f"{name}: hint '{h.button}' comes back after it was applied"
                # and no hint then offers to undo it
                s1 = {**st.DEFAULT_SETTINGS, **after.settings}
                for g in advice.hints(after, lambda c=None: rerun({**h.action, **(c or {})})):
                    back = {k: v for k, v in (g.action or {}).items() if k in h.action and str(s0.get(k)) == str(v)}
                    assert not back or len(back) < len(h.action), \
                        f"{name}: after '{h.button}', hint '{g.button}' undoes it ({back}; was {s1})"
                checked += 1
    assert checked >= 5, checked


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_") and callable(f)]
    failed = 0
    for name, fn in tests:
        try:
            fn()
            print(f"PASS {name}")
        except Exception as e:      # noqa: BLE001
            failed += 1
            import traceback
            traceback.print_exc()
            print(f"FAIL {name}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
