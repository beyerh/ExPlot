"""Messy data never crashes and never draws something wrong silently: every graph type and the statistics, on
sheets with empty cells, text in number columns, single values, constant groups, zeros and negatives on log
axes, infinities, odd names and many categories, either draw (with a correct summary) or explain why not."""
import math
import os
import sys
import time
import warnings

import matplotlib
matplotlib.use("Agg")
import numpy as np
import pandas as pd
from matplotlib.figure import Figure

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.core import stats as st  # noqa: E402
from explot.plotting import PLOT_KINDS, OWN_DATA, PlotSpec, render  # noqa: E402

warnings.simplefilter("ignore")
KINDS = [k for k in PLOT_KINDS if k not in OWN_DATA]


def base(n=6, seed=0):
    rng = np.random.default_rng(seed)
    return pd.DataFrame({"c": np.repeat(["a", "b", "c"], 2 * n), "g": np.tile(np.repeat(["x", "y"], n), 3),
                         "v": rng.normal(10, 2, 6 * n).round(3)})


def messy():
    out = {}
    d = base()
    d.loc[[0, 5, 17], "v"] = np.nan
    out["empty cells"] = d
    d = base().astype({"v": object})
    d.loc[[1, 2], "v"] = "n.d."
    d.loc[3, "v"] = "<0.1"
    out["text in values"] = d
    d = base()
    d = d.groupby(["c", "g"]).head(1)
    out["one value per group"] = d
    d = base()
    d.loc[d.c == "a", "v"] = 4.0
    out["a constant group"] = d
    d = base()
    d["v"] = 4.0
    out["all values equal"] = d
    d = base()
    d.loc[[0, 1], "v"] = 0.0
    d.loc[[2], "v"] = -3.0
    out["zeros and negatives"] = d
    d = base()
    d.loc[[4], "v"] = np.inf
    d.loc[[7], "v"] = -np.inf
    out["infinities"] = d
    d = base()
    d.loc[d.index[:3], "g"] = np.nan
    d.loc[d.index[3:5], "c"] = np.nan
    out["missing labels"] = d
    d = base()
    d["c"] = d["c"].map({"a": 1, "b": "1", "c": 2.5})
    out["mixed label types"] = d
    d = base()
    d["c"] = d["c"].map({"a": "$x_1$ ^{2} 50%", "b": "a_b {c} \\alpha", "c": "Ünïcödé – µM"})
    out["odd names"] = d
    d = base()
    d["c"] = d["c"] + " a very long category name that keeps going and going " * 2
    out["long names"] = d
    d = base()
    d["v"] = d["v"] * 1e-300
    out["tiny values"] = d
    d = base()
    d["v"] = d["v"] * 1e250
    out["huge values"] = d
    rng = np.random.default_rng(1)
    out["50 categories"] = pd.DataFrame({"c": np.repeat([f"gene{i}" for i in range(50)], 4),
                                         "g": np.tile(["x", "y"], 100), "v": rng.normal(5, 1, 200)})
    out["one category"] = base()[lambda d: d.c == "a"]
    out["booleans"] = base().assign(g=lambda d: d.g == "x")
    out["numbers as X"] = base().assign(c=lambda d: d.c.map({"a": 0.1, "b": 1.0, "c": 10.0}))
    return out


def test_every_graph_type_on_messy_sheets():
    problems = []
    for name, df in messy().items():
        for kind in KINDS:
            for grouped, log_y, stats in ((False, False, True), (True, False, True), (True, True, True)):
                spec = PlotSpec(kind=kind, x="c", y=["v"], group="g" if grouped else "", log_y=log_y,
                                stats=stats)
                fig = Figure(figsize=(4, 3))
                try:
                    res = render(df, spec, fig)
                    fig.canvas.draw()                      # text layout and tick formatting happen here
                except ValueError as e:
                    if not str(e).strip():
                        problems.append((name, kind, grouped, log_y, "empty message"))
                    continue
                except Exception as e:                   # noqa: BLE001
                    problems.append((name, kind, grouped, log_y, f"{type(e).__name__}: {e}"))
                    continue
                s = getattr(res, "stats", None)
                if s is not None and not s.error:
                    for c in s.comparisons:
                        if c.significance not in ("", "ns", "n/a") and not (np.isfinite(c.p_value) and c.p_value <= 0.05):
                            problems.append((name, kind, grouped, log_y, f"stars {c.significance} with p={c.p_value}"))
    assert not problems, "\n".join(map(str, problems[:40])) + f"\n({len(problems)} problems)"


def test_left_out_values_are_explained():
    m = messy()
    want = {"text in values": ["3 cells", "'n.d.'", "not a number"], "infinities": ["2 infinite values"],
            "zeros and negatives": ["3 values ≤ 0", "logarithmic"], "missing labels": ["5 values have no"],
            "empty cells": []}
    for name, words in want.items():
        r = render(m[name], PlotSpec(kind="Bar", x="c", y=["v"], group="g", log_y=True, stats=True), Figure())
        text = " ".join(r.notes)
        for w in words:
            assert w in text, (name, w, r.notes)
        if not words:
            assert not r.notes, (name, r.notes)
        if name == "infinities":
            assert "≤ 0" not in text, "an infinity counted as a value below zero"

def test_statistics_options_on_degenerate_groups():
    problems = []
    cases = {
        "constant groups": pd.DataFrame({"c": ["a"] * 4 + ["b"] * 4, "v": [3.0] * 4 + [3.0] * 4}),
        "one constant": pd.DataFrame({"c": ["a"] * 4 + ["b"] * 4, "v": [3.0] * 4 + [1, 2, 3, 4.0]}),
        "n = 1 and n = 5": pd.DataFrame({"c": ["a"] + ["b"] * 5, "v": [3.0, 1, 2, 3, 4, 5]}),
        "two values each": pd.DataFrame({"c": ["a"] * 2 + ["b"] * 2 + ["c"] * 2, "v": [1, 2, 3, 5, 8, 13.0]}),
        "ties everywhere": pd.DataFrame({"c": ["a"] * 5 + ["b"] * 5 + ["c"] * 5, "v": [1, 1, 1, 2, 2] * 3}),
    }
    for name, df in cases.items():
        for tt in st.TTEST_OPTIONS:
            for an in st.ANOVA_OPTIONS:
                for ph in st.POSTHOC_OPTIONS:
                    try:
                        r = st.calculate_statistics(df, "c", "v", None, settings={"test_type": tt, "anova_type": an,
                                                                                  "posthoc_type": ph})
                    except Exception as e:           # noqa: BLE001
                        problems.append((name, tt, an, ph, f"{type(e).__name__}: {e}"))
                        continue
                    for c in r.comparisons:
                        if c.significance not in ("", "ns", "n/a") and not (np.isfinite(c.p_value) and c.p_value <= 0.05):
                            problems.append((name, tt, an, ph, f"stars with p={c.p_value}"))
                        if np.isfinite(c.p_value) and not 0 <= c.p_value <= 1:
                            problems.append((name, tt, an, ph, f"p={c.p_value}"))
    assert not problems, "\n".join(map(str, problems[:30])) + f"\n({len(problems)} problems)"


def test_large_sheet_draws_in_reasonable_time():
    rng = np.random.default_rng(2)
    n = 20000
    df = pd.DataFrame({"c": rng.choice([f"c{i}" for i in range(8)], n), "g": rng.choice(["x", "y", "z"], n),
                       "v": rng.lognormal(1, 0.5, n)})
    for kind in ("Bar", "Box", "Violin", "Scatter dot"):
        t0 = time.perf_counter()
        render(df, PlotSpec(kind=kind, x="c", y=["v"], group="g", stats=True), Figure())
        dt = time.perf_counter() - t0
        assert dt < 30, f"{kind} with {n} values took {dt:.1f} s"


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_") and callable(f)]
    failed = 0
    for name, fn in tests:
        try:
            t0 = time.perf_counter()
            fn()
            print(f"PASS {name} ({time.perf_counter() - t0:.0f} s)")
        except Exception as e:      # noqa: BLE001
            failed += 1
            print(f"FAIL {name}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
