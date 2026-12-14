"""Tests of the app: planned comparisons, global fits, interpolation, models, projects."""
import json
import os
import sys
import tempfile

import numpy as np
import pandas as pd
from scipy import stats

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot import curvefit, models as lib, plotting  # noqa: E402
from explot.core import stats as st  # noqa: E402

rng = np.random.default_rng(1)
FOUR_PL = lib.builtin_models()["Four-Parameter Logistic"]


def _three_groups():
    return pd.DataFrame({"g": np.repeat(["Ctrl", "A", "B"], 8),
                         "v": np.concatenate([rng.normal(10, 2, 8), rng.normal(13, 2, 8), rng.normal(10.5, 2, 8)])})


def test_dunnett_vs_control_matches_scipy():
    df = _three_groups()
    r = st.calculate_statistics(df, "g", "v", settings={"anova_type": "One-way ANOVA",
                                                        "comparisons": st.COMPARE_CONTROL, "control": "Ctrl"})
    ref = stats.dunnett(df.v[df.g == "A"], df.v[df.g == "B"], control=df.v[df.g == "Ctrl"])
    got = {c.group2: c.p_value for c in r.comparisons}
    assert all(c.group1 == "Ctrl" for c in r.comparisons) and len(r.comparisons) == 2
    assert np.allclose([got["A"], got["B"]], ref.pvalue, rtol=0.03, atol=1e-4)   # numerical integration


def test_single_selected_pair_is_pooled_t_test():
    df = _three_groups()
    r = st.calculate_statistics(df, "g", "v", settings={"anova_type": "One-way ANOVA",
                                                        "comparisons": st.COMPARE_SELECTED, "pairs": [["A", "B"]]})
    (c,) = r.comparisons
    samples = [df.v[df.g == k].to_numpy() for k in ("Ctrl", "A", "B")]
    mse = sum(((s - s.mean()) ** 2).sum() for s in samples) / (24 - 3)
    t = (samples[1].mean() - samples[2].mean()) / np.sqrt(mse * 2 / 8)
    assert np.isclose(c.p_value, 2 * stats.t.sf(abs(t), 21))   # m = 1: no correction


def test_dunn_vs_control_is_bonferroni_over_k_minus_1():
    df = _three_groups()
    r = st.calculate_statistics(df, "g", "v", settings={"anova_type": "Kruskal-Wallis H test (non-parametric)",
                                                        "comparisons": st.COMPARE_CONTROL, "control": "Ctrl"})
    assert all(np.isclose(c.p_value, min(1, 2 * c.p_unadjusted)) for c in r.comparisons)


def test_grouped_vs_control_only_control_pairs():
    df = pd.DataFrame({"cat": np.tile(np.repeat(["X", "Y"], 6), 3), "grp": np.repeat(["C", "T1", "T2"], 12),
                       "v": rng.normal(5, 1, 36)})
    df["subj"] = [f"{g}{i % 6}" for i, g in enumerate(df["grp"])]   # each subject measured at X and Y
    for mode in st.GROUPED_OPTIONS:
        r = st.calculate_statistics(df, "cat", "v", "grp", settings={
            "grouped_analysis": mode, "comparisons": st.COMPARE_CONTROL, "control": "C", "subject_col": "subj"})
        assert {(c.group1, c.group2) for c in r.comparisons} == {("C", "T1"), ("C", "T2")}, mode


def _curve(x, c):
    return 0.05 + (1.0 - 0.05) / (1 + (x / c) ** 1.5)


def _datasets(c2):
    x = np.repeat([0.1, 0.3, 1, 3, 10, 30, 100], 3).astype(float)
    return [("a", x, _curve(x, 2.0) + rng.normal(0, 0.03, len(x))),
            ("b", x, _curve(x, c2) + rng.normal(0, 0.03, len(x)))]


def test_f_test_detects_shifted_ec50():
    opts = curvefit.FitOptions(model="4PL", params={"C": {"shared": True}})
    same = curvefit.fit_datasets(_datasets(2.0), "Four-Parameter Logistic", FOUR_PL, opts)
    diff = curvefit.fit_datasets(_datasets(8.0), "Four-Parameter Logistic", FOUR_PL, opts)
    assert same.f_test["p"] > 0.01, same.f_test
    assert diff.f_test["p"] < 1e-6, diff.f_test
    # shared parameter has one value in all groups
    cs = {round(g.result.popt[2], 10) for g in diff.groups}
    assert len(cs) == 1


def test_fixed_parameter_is_kept():
    opts = curvefit.FitOptions(params={"B": {"start": 1.5, "fixed": True}})
    rep = curvefit.fit_datasets(_datasets(2.0)[:1], "Four-Parameter Logistic", FOUR_PL, opts)
    r = rep.groups[0].result
    assert r.popt[1] == 1.5 and r.fixed[1] and abs(r.popt[2] - 2.0) < 0.3


def test_interpolation_recovers_x():
    model = {"parameters": [["m", 1], ["b", 0]], "formula": "y = m * x + b"}
    x = np.linspace(0, 10, 11)
    rep = curvefit.fit_datasets([(None, x, 2 * x + 1)], "line", model,
                                curvefit.FitOptions(interpolate="5, 100"))
    (g1, y1, x1, _), (g2, y2, x2, note) = rep.interpolated
    assert np.isclose(x1, 2.0) and x2 is None and "outside" in note


def test_model_validation_and_import():
    assert lib.validate({"parameters": [["A", 1]], "formula": "y = A * x"}) == ""
    assert lib.validate({"parameters": [["A", 1]], "formula": "y = A * foo(x)"}) != ""
    assert lib.validate({"parameters": [], "formula": "y = x"}) != ""
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "m.json")
        builtin = lib.builtin_models()
        data = {"Four-Parameter Logistic": builtin["Four-Parameter Logistic"],     # identical: skipped silently
                "Mine": {"parameters": [["k", 0.1]], "formula": "y = exp(-k*x)", "description": ""},
                "Broken": {"parameters": [["k", 1]], "formula": "y = import os"}}
        json.dump(data, open(p, "w"))
        new, skipped = lib.import_models(p, builtin)
        assert list(new) == ["Mine"] and skipped == ["Broken"]
        lib.save_user_models(new, os.path.join(d, "u.json"))
        allm, names = lib.load_all(os.path.join(d, "u.json"))
        assert "Mine" in allm and "Mine" not in names


def test_error_bounds():
    from explot.plotting import bounds
    v = np.array([1.0, 2, 3, 4, 10])
    c, lo, hi = bounds(v, "95% CI")
    half = stats.t.ppf(0.975, 4) * v.std(ddof=1) / np.sqrt(5)
    assert np.isclose(c, 4) and np.isclose(hi - c, half)
    assert bounds(v, "IQR", "Median") == (3.0, 2.0, 4.0)
    assert bounds(v, "Range") == (4.0, 1.0, 10.0)
    assert bounds([5.0], "SD")[1:] == (5.0, 5.0)


def test_every_graph_type_renders_sample_sheets():
    import matplotlib
    matplotlib.use("Agg")
    from matplotlib.figure import Figure
    from explot.plotting import PLOT_KINDS, PlotSpec, render
    path = os.path.join(os.path.dirname(__file__), "..", "sample_data", "example_data.xlsx")
    book = pd.read_excel(path, sheet_name=None)
    cases = {"Three groups × categories": ("Category", ["Value"], "Group"),
             "Several measurements": ("Category", ["Measurement1", "Measurement2", "Measurement3"], ""),
             "Dose response": ("Dose (uM)", ["Response"], "Condition"),
             "Two Y axes, cell lines": ("Dose (uM)", ["Response"], "Cell Line"),
             "Histogram by group": ("Category", ["Value"], "Group"),
             "Drug screen": ("Category", ["Value"], "Group")}
    ok = 0
    for sheet, (x, y, g) in cases.items():
        for kind in PLOT_KINDS:
            spec = PlotSpec(kind=kind, x=x, y=y, group=g, stats=True, log_x=sheet.startswith("Dose"))
            try:
                render(book[sheet], spec, Figure())
                ok += 1
            except ValueError:
                pass   # e.g. XY with a text X column: a message for the user, not a crash
    assert ok >= 30, ok


def test_superplot_tests_replicate_means():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"c": np.repeat(["A", "B"], 60), "r": np.tile(np.repeat(["1", "2", "3"], 20), 2),
                       "v": rng.normal(0, 1, 120)})
    res = render(df, PlotSpec(kind="Scatter dot", x="c", y=["v"], replicate="r", stats=True), Figure())
    c = res.stats.comparisons[0]
    assert c.n1 == 3 and c.n2 == 3 and "SuperPlot" in res.stats.notes[0]


def test_project_round_trip():
    from explot import project
    book = {"A": pd.DataFrame({"x": [1, 2], "name": ["a", "b"]}), "B (µM)": pd.DataFrame({"v": [0.5, np.nan]})}
    state = {"current": "B (µM)", "sheets": {"A": {"graph": {"kind": "Bar"}}}}
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "t.explot")
        project.save(p, book, state, "src.xlsx")
        b2, s2, src = project.load(p)
    assert src == "src.xlsx" and list(b2) == list(book) and s2["current"] == "B (µM)"
    # a version-1 state (one graph per sheet) opens as a sheet with one graph
    a = s2["sheets"]["A"]
    assert a["current"] == 0 and len(a["graphs"]) == 1 and a["graphs"][0]["state"] == {"graph": {"kind": "Bar"}}
    assert a["graphs"][0]["name"] == "Bar" and a["graphs"][0]["id"]
    assert project.upgrade_state(s2) == s2              # upgrading twice changes nothing
    assert s2["order"] == [a["graphs"][0]["id"]]       # the navigator's list of graphs
    pd.testing.assert_frame_equal(b2["A"], book["A"])
    assert np.isnan(b2["B (µM)"]["v"][1])


def test_percent_of_control_per_replicate():
    from explot import transform as tf
    d = pd.DataFrame({"c": ["Ctrl", "Ctrl", "Drug", "Drug"] * 2, "r": ["1"] * 4 + ["2"] * 4,
                      "v": [10, 10, 5, 5, 20, 20, 30, 30.0]})
    out, label, notes = tf.apply(d, "c", "v", None, "r", normalize="% of control", reference=("c", "Ctrl"))
    assert out["v"].tolist() == [100, 100, 50, 50, 100, 100, 150, 150]
    assert label.format("v") == "v (% of control)" and any("one-sample" in n for n in notes)
    out, _, _ = tf.apply(d, "c", "v", None, "r", normalize="% of control", reference=("c", "Ctrl"),
                         per_replicate=False)       # pooled control mean = 15
    assert np.allclose(out["v"], [200 / 3, 200 / 3, 100 / 3, 100 / 3, 400 / 3, 400 / 3, 200, 200])


def test_control_is_a_group_within_each_category():
    from explot import transform as tf
    d = pd.DataFrame({"x": ["A", "A", "B", "B"], "g": ["WT", "KO", "WT", "KO"], "v": [2, 4, 10, 5.0]})
    out, _, _ = tf.apply(d, "x", "v", "g", None, normalize="Fold change vs control", reference=("g", "WT"))
    assert out["v"].tolist() == [1, 2, 1, 0.5]


def test_min_max_per_series_and_log_transform():
    from explot import transform as tf
    d = pd.DataFrame({"dose": [1, 1, 10, 10, 1, 10], "s": ["a"] * 4 + ["b"] * 2, "v": [2, 4, 12, 8, 5, 6.0]})
    out, _, _ = tf.apply(d, "dose", "v", "s", None, normalize="0–100% (smallest to largest mean)")
    assert np.allclose(out["v"], [-100 / 7, 100 / 7, 900 / 7, 500 / 7, 0, 100])
    out, label, notes = tf.apply(pd.DataFrame({"x": [1, 2, 3], "v": [100, 0, 10.0]}), "x", "v", None, None,
                                 y_transform="log10(Y)")
    assert np.isclose(out["v"][0], 2) and np.isnan(out["v"][1]) and "left out" in notes[0]
    assert label.format("v") == "log10(v)"


def test_state_spec_matches_and_layout_panel_renders():
    from matplotlib.figure import Figure
    from explot import state as stt
    from explot.plotting import render
    df = pd.DataFrame({"c": np.repeat(["Ctrl", "Drug"], 6), "v": rng.normal(10, 1, 12)})
    st_ = {"columns": {"x": "c", "y": ["v"], "group": "(none)"}, "graph": {"kind": "Bar", "width": 8.5},
           "stats": {"enabled": True}, "process": {"normalize": "% of control", "reference": ["c", "Ctrl"]}}
    spec = stt.spec_from_state(st_, df)
    assert spec.kind == "Bar" and abs(spec.width - 8.5 / 2.54) < 1e-9 and spec.normalize == "% of control"
    fig = Figure(layout="constrained")
    sub = fig.subfigures(1, 2)
    res = render(df, spec, sub[0])
    assert res.stats is not None and fig.get_size_inches()[0] > 0


def test_superplot_normalised_per_replicate_uses_one_sample_tests():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"c": np.repeat(["Ctrl", "Drug"], 40), "r": np.tile(np.repeat(list("1234"), 10), 2),
                       "v": np.r_[rng.normal(10, 1, 40), rng.normal(13, 1, 40)]})
    spec = PlotSpec(kind="Scatter dot", x="c", y=["v"], replicate="r", stats=True, normalize="% of control",
                    norm_ref=["c", "Ctrl"])
    c = render(df, spec, Figure()).stats.comparisons[0]
    means = df.groupby(["r", "c"])["v"].mean().unstack()
    pct = 100 * means["Drug"] / means["Ctrl"]
    assert c.test.startswith("Ratio t-test") and c.n2 == 4          # automatic: ratios on the log scale
    assert np.isclose(c.p_value, stats.ttest_1samp(np.log(pct / 100), 0).pvalue)
    assert np.isclose(c.difference, np.exp(np.log(pct / 100).mean()))     # geometric mean ratio
    spec.stats_settings = {"one_sample_test": "One-sample t-test"}
    c = render(df, spec, Figure()).stats.comparisons[0]
    assert c.test.startswith("One-sample") and np.isclose(c.p_value, stats.ttest_1samp(pct, 100).pvalue)


def test_layout_keeps_plot_areas_and_aligns_them():
    from matplotlib.figure import Figure
    from explot import layout as L
    df = pd.DataFrame({"c": np.repeat(["A", "B"], 5), "v": rng.normal(0, 1, 10),
                       "a much longer value name": rng.normal(0, 1, 10)})
    st_ = {"columns": {"x": "c", "y": ["v"]}, "graph": {"kind": "Bar", "width": 3.81, "height": 3.81}}
    st2 = {"columns": {"x": "c", "y": ["a much longer value name"]},
           "graph": {"kind": "Bar", "width": 5.08, "height": 2.54}}
    lay = L.new_layout()
    lay.update(columns=2, letters="(a)")
    lay["panels"] = [{"sheet": "S", "state": st_}, {"sheet": "S", "state": st2}, {"sheet": "missing", "state": st_}]
    fig = Figure()
    problems = L.render_layout({"S": df}, lay, fig)
    assert [i for i, _ in problems] == [2]
    W, H = fig.get_size_inches()
    axes = [a for sub in fig.subfigs[:2] for a in sub.axes]
    boxes = [a.get_window_extent().transformed(fig.dpi_scale_trans.inverted()) for a in axes]
    assert np.allclose([boxes[0].width, boxes[0].height], [1.5, 1.5], atol=1e-5)
    assert np.allclose([boxes[1].width, boxes[1].height], [2.0, 1.0], atol=1e-5)
    assert np.isclose(boxes[0].y0, boxes[1].y0)            # one baseline per row
    assert [L.letter(i, s) for i, s in ((0, "A"), (1, "a"), (2, "(A)"), (27, "(a)"))] == ["A", "b", "(C)", "(b)"]
    assert L.letter(0, "None") == ""


def test_plot_area_size_is_fixed_whatever_the_legend():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"c": np.tile(["A", "B"], 10), "g": np.repeat(["a group with a long name", "b"], 10),
                       "v": rng.normal(5, 1, 20)})
    sizes = []
    for legend in ("Top", "Right", "None"):
        fig = Figure()
        res = render(df, PlotSpec(kind="Bar", x="c", y=["v"], group="g", legend=legend, width=1.5, height=1.5), fig)
        bb = fig.axes[0].get_position()
        assert np.allclose([bb.width * res.size[0], bb.height * res.size[1]], [1.5, 1.5])
        sizes.append(tuple(np.round(res.size, 3)))
    assert sizes[1][0] > sizes[2][0] and sizes[0][1] > sizes[2][1]   # the legend only adds space


def _grouped_df():
    return pd.DataFrame({"c": np.tile(list("ABCD"), 12), "g": np.repeat(["x", "y", "z"], 16),
                         "v": rng.normal(10, 1, 48) + np.tile([0, 1, 2, 3], 12)})


def test_categories_hide_rename_order_reach_the_statistics():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    cats = {"x": {"order": ["D", "C", "B", "A"], "hidden": ["B"], "rename": {"A": "Alpha"}},
            "group": {"order": ["z", "x", "y"]}}
    fig = Figure()
    res = render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], group="g", stats=True, categories=cats), fig)
    labels = [t.get_text() for t in fig.axes[0].get_xticklabels()]
    assert labels == ["D", "C", "Alpha"] and res.groups == ["z", "x", "y"]
    assert sorted({c.category for c in res.stats.comparisons}) == ["Alpha", "C", "D"]


def test_horizontal_graphs_put_categories_on_y():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    for kind in ("Bar", "Box", "Violin", "Scatter dot"):
        fig = Figure()
        render(_grouped_df(), PlotSpec(kind=kind, x="c", y=["v"], stats=True, horizontal=True), fig)
        ax = fig.axes[0]
        assert [t.get_text() for t in ax.get_yticklabels()] == list("ABCD"), kind
        assert ax.get_xlim()[1] > 12          # values (and brackets) along X


def test_y_break_squeezes_the_range_and_keeps_limits():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"c": np.repeat(["a", "b"], 5), "v": np.r_[rng.normal(10, 1, 5), rng.normal(100, 3, 5)]})
    fig = Figure()
    res = render(df, PlotSpec(kind="Bar", x="c", y=["v"], y_break=True, break_from=20, break_to=80), fig)
    ax = fig.axes[0]
    assert ax.get_yscale() == "function" and "left out" in res.notes[0]
    ticks = ax.yaxis.get_major_locator()()
    assert not any(20 < t < 80 for t in ticks)
    res = render(df, PlotSpec(kind="Bar", x="c", y=["v"], y_break=True, break_from=500, break_to=600), Figure())
    assert "not inside" in res.notes[0]


def test_tolerance_band_and_error_column():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"t": np.arange(6.0), "v": [10, 10.5, 9, 12, 10, 8.0], "sd": [1, 1, 2, 1, 1, 3.0]})
    fig = Figure()
    res = render(df, PlotSpec(kind="XY", x="t", y=["v"], error_col="sd", tol_band=True, tol_value=10), fig)
    note = res.notes[0]
    assert "9.917" in note and "2 of 6 values outside" in note
    caps = [c for c in fig.axes[0].containers]
    assert np.allclose(np.diff(caps[0].lines[2][0].get_segments()[3][:, 1]), 2.0)   # ± 1 SD → length 2


def test_bottom_and_inside_legends_keep_the_plot_area():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    for legend in ("Bottom", "Upper left", "Lower right"):
        fig = Figure()
        res = render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], group="g", legend=legend), fig)
        bb = fig.axes[0].get_position()
        assert np.allclose([bb.width * res.size[0], bb.height * res.size[1]], [1.5, 1.5])


def test_old_explot_project_keeps_its_statistics_and_order():
    """0.8 corrected only two-group tests across categories, versions before never; 0.8 sorted bar categories."""
    from explot import legacy
    from explot.core import stats as core_stats

    def project(groups, grouped=None, xs=("b", "a", "c"), **extra):
        rows = [(x, g, float(i)) for x in xs for g in groups for i in range(4)]
        d = {"plot_kind": "bar", "columns": {"x_axis": "c", "group": "g", "y_axis": ["v"]},
             "embedded_data": {"raw_dataframe": {k: {str(i): r[j] for i, r in enumerate(rows)}
                                                 for j, k in enumerate("cgv")}},
             "statistics": {"use_stats": True, **({"grouped_analysis": grouped} if grouped else {}), **extra}}
        with tempfile.TemporaryDirectory() as dd:
            p = os.path.join(dd, "old.explt")
            with open(p, "w") as f:
                json.dump(d, f)
            _, state, _, notes = legacy.load(p)
        sh = next(iter(state["sheets"].values()))
        return sh, notes

    holm = "Separate tests per category (Holm-Šídák across categories)"
    sh, _ = project(["x", "y"], holm)
    assert sh["stats"]["grouped_analysis"] == core_stats.GROUPED_SEPARATE_HOLM
    assert sh["graph"]["categories"]["x"]["order"] == ["a", "b", "c"]
    sh, notes = project(["x", "y", "z"], holm)
    assert sh["stats"]["grouped_analysis"] == core_stats.GROUPED_SEPARATE_RAW and any("0.8" in n for n in notes)
    sh, _ = project(["x", "y"])            # before 0.8: no setting, never corrected
    assert sh["stats"]["grouped_analysis"] == core_stats.GROUPED_SEPARATE_RAW
    sh, _ = project(["x", "y"], "Two-way ANOVA + Šídák multiple comparisons")
    assert sh["stats"]["grouped_analysis"] == core_stats.GROUPED_TWO_WAY
    sh, _ = project(["x", "y"], "Separate tests per category (uncorrected)", xs=(10, 5, 20))
    assert sh["stats"]["grouped_analysis"] == core_stats.GROUPED_SEPARATE_RAW
    assert sh["graph"]["categories"]["x"]["order"] == ["5", "10", "20"]
    sh, _ = project(["x", "y"], holm, xs=("a", "b"))
    assert "categories" not in sh["graph"]          # already in order: nothing stored
    sh, notes = project(["x", "y", "z"], posthoc_type="Bonferroni's test", ttest_type="Paired t-test")
    assert "posthoc_type" not in sh["stats"] and any("not offered" in n for n in notes)
    assert sh["stats"]["test_type"] == "Paired t-test"


def test_old_explot_project_opens():
    from explot import legacy
    old = {"version": "0.8.2", "sheet": "S", "plot_kind": "box",
           "columns": {"x_axis": "c", "group": "None", "y_axis": ["v"]},
           "embedded_data": {"raw_dataframe": {"c": {"0": "A", "1": "B", "2": "A"}, "v": {"0": 1.0, "1": 2.0, "2": 3.0}},
                             "excluded_x_values": ["B"]},
           "appearance": {"plot_width": 2.0, "plot_height": 1.5, "font_size": "8", "swap_axes": True},
           "axis": {"x_orientation": "angled", "y_min": "0"},
           "statistics": {"use_stats": True, "ttest_type": "Paired t-test", "alpha_level": "0.01"},
           "legend": {"visible": True, "position": "outside right", "ncol": 2},
           "error_bars": {"errorbar_type": "SEM", "errorbar_black": False},
           "xy_fitting": {"use_fitting": False, "fitting_model": "Four-Parameter Logistic",
                          "parameters": [["A", "1.5"]], "fixed": [True]}}
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "old.explt")
        with open(p, "w") as f:
            json.dump(old, f)
        book, state, _, notes = legacy.load(p)
    sh = state["sheets"]["S"]
    g = sh["graph"]
    assert book["S"]["v"].tolist() == [1, 2, 3] and sh["columns"]["group"] == "(none)"
    assert g["kind"] == "Box" and g["horizontal"] and g["width"] == 5.08 and g["label_angle"] == "Angled"
    assert g["legend"] == "Right" and g["legend_cols"] == 2 and g["error"] == "SEM"
    assert g["error_colour"] == "Group colour" and g["categories"]["x"]["hidden"] == ["B"]
    assert sh["stats"]["test_type"] == "Paired t-test" and sh["stats"]["alpha_level"] == 0.01
    assert sh["fit"]["params"]["A"] == {"start": 1.5, "fixed": True, "shared": False}


def test_old_explot_colours_are_the_default():
    from matplotlib.colors import to_hex
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    from explot import palettes
    fig = Figure()
    r = render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], group="g"), fig)
    got = sorted({to_hex(p.get_facecolor()) for p in fig.axes[0].patches if p.get_height() > 0})
    import seaborn as sns    # bars at seaborn's saturation 0.75, as in ExPlot 0.8
    assert r.grouped and got == sorted(to_hex(sns.desaturate(c, 0.75)) for c in palettes.BUILTIN_PALETTES["Viridis"][:3])
    fig = Figure()
    r = render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], colors={"B": "#ff0000"}), fig)
    got = [to_hex(p.get_facecolor()) for p in fig.axes[0].patches[:4]]
    assert not r.grouped and got[0] == got[2] == got[3] == "#000000" and got[1] == to_hex(sns.desaturate("#ff0000", 0.75))
    fig = Figure()
    render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], single_color=palettes.PER_CATEGORY,
                                   palette="Okabe-Ito"), fig)
    assert to_hex(fig.axes[0].patches[1].get_facecolor()) == to_hex(sns.desaturate("#e69f00", 0.75))


def test_labels_letters_and_stars():
    from matplotlib.figure import Figure
    from explot.labels import safe
    from explot import layout as L
    from explot.plotting import PlotSpec, render
    assert safe("Rate (s$^{-1}$)") == "Rate (s$^{-1}$)" and safe("Cost ($)") == "Cost (\\$)"
    assert [L.letter(0, s) for s in ("a)", "A)", "(a)", "A.")] == ["a)", "A)", "(a)", "A."]
    fig = Figure()
    render(_grouped_df(), PlotSpec(kind="Bar", x="c", y=["v"], stats=True, y_label="IC$_{50}$ (µM)",
                                   title="Cost ($)"), fig)
    fig.canvas.draw() if hasattr(fig.canvas, "draw") else None
    stars = [t for t in fig.axes[0].texts if "*" in t.get_text()]
    assert stars and all(t.get_fontsize() == 12 for t in stars)     # ExPlot 0.8: 12 pt with 10 pt text


def test_contingency_fisher_chi2_and_ratio():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    from explot.kinds import contingency as K
    df = pd.DataFrame({"t": ["C"] * 20 + ["D"] * 20, "o": ["N"] * 18 + ["A"] * 2 + ["N"] * 8 + ["A"] * 12})
    r = render(df, PlotSpec(kind="Contingency", x="t", y=[], group="o"), Figure())
    assert "Fisher's exact test" in r.analysis and "p = 0.0022" in r.analysis
    assert abs(K.test(np.array([[18, 2], [8, 12]]))["p"] - stats.fisher_exact([[18, 2], [8, 12]])[1]) < 1e-12
    big = np.array([[30, 10, 5], [20, 20, 10], [10, 25, 20]])
    assert abs(K.test(big)["p"] - stats.chi2_contingency(big, correction=False)[1]) < 1e-12
    cnt = pd.DataFrame({"x": ["F2", "F2"], "o": ["WT", "Mut"], "n": [152, 48]})
    r = render(cnt, PlotSpec(kind="Contingency", x="x", y=["n"], group="o", cont_expected="3:1"), Figure())
    assert "0.107" in r.analysis and "0.7440" in r.analysis


def test_survival_matches_gehan_leukaemia():
    from explot.kinds import survival as S
    mp = "6,6,6,6+,7,9+,10,10+,11+,13,16,17+,19+,20+,22,23,25+,32+,32+,34+,35+".split(",")
    g1 = (np.array([float(v.strip("+")) for v in mp]), np.array([0 if v.endswith("+") else 1 for v in mp]))
    g2 = (np.array([1, 1, 2, 2, 3, 4, 4, 5, 5, 8, 8, 8, 8, 11, 11, 12, 12, 15, 17, 22, 23.0]), np.ones(21, int))
    chi2, df_, p, *_ = S.compare([g1, g2])
    assert abs(chi2 - 16.79) < 0.01 and df_ == 1 and abs(p - 4.17e-5) < 1e-6
    assert S.km("a", *g1).median()[0] == 23 and S.km("b", *g2).median()[0] == 8


def test_estimation_bca_and_permutation():
    from explot.kinds import estimation as E
    r = np.random.default_rng(5)
    a, b = r.normal(10, 2, 15), r.normal(13, 2, 15)
    eff, lo, hi, boots, p = E.bootstrap("Mean difference", a, b, n=4000)
    ref = stats.bootstrap((a, b), lambda x, y, axis=-1: y.mean(axis) - x.mean(axis), n_resamples=20000,
                          method="BCa", random_state=1, vectorized=True).confidence_interval
    assert abs(eff - (b.mean() - a.mean())) < 1e-12 and abs(lo - ref.low) < 0.25 and abs(hi - ref.high) < 0.25
    assert p < 0.01 and lo > 0


def test_linear_regression_tests_match_ancova():
    from explot import curvefit
    r = np.random.default_rng(2)
    x = np.arange(10.0)
    y1, y2 = 2 + 0.5 * x + r.normal(0, .5, 10), 3 + 0.5 * x + r.normal(0, .5, 10)
    out = "\n".join(curvefit.linear_summary([("WT", x, y1), ("KO", x, y2)]))
    assert "F(1, 16) = 0.8166" in out and "F(1, 17) = 20.13" in out
    assert f"{stats.linregress(x, y1).pvalue:.2e}" in out


def test_break_settings_minor_ticks_and_marks():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"g": list("AABBCC"), "v": [5, 6, 8, 9, 95, 98]})
    for marks in ("Connected", "Diagonal", "None"):
        fig = Figure()
        r = render(df, PlotSpec(kind="Bar", x="g", y=["v"], y_break=True, break_from=12, break_to=80,
                                break_gap=10, break_upper=30, break_marks=marks), fig)
        assert any("left out" in n for n in r.notes)
        ax = fig.axes[0]
        to_axes = ax.transScale + ax.transLimits
        y0, y1 = (to_axes.transform((0.5, y))[1] for y in (12, 80))
        assert abs((y1 - y0) - 0.10) < 1e-6                    # gap: 10 % of the axis
        assert abs((1 - y1) - 0.9 * 0.30) < 1e-6               # upper part: 30 % of the rest
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="g", y=["v"], y_minor=4, y_marks=[["50", "LOD", True]]), fig)
    ax = fig.axes[0]
    fig.canvas.draw()
    labels = {round(t, 6): l.get_text() for t, l in zip(ax.get_yticks(), ax.get_yticklabels())}
    assert labels.get(50.0) == "LOD"
    assert len(ax.yaxis.get_minorticklocs()) > 4 * (len(ax.get_yticks()) - 2)


def test_xy_options_and_second_axis():
    from matplotlib.collections import PolyCollection
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    t = np.repeat(np.arange(6.0), 3)
    df = pd.DataFrame({"t": t, "a": t * 2 + 1, "b": 100 + t * 10, "c": 7 - t * 0.1})
    fig = Figure()
    render(df, PlotSpec(kind="XY", x="t", y=["a"], xy_error_style="Shaded band", xy_hollow=True,
                        xy_markers="Squares", connect_means=True, xy_line="Dashed"), fig)
    ax = fig.axes[0]
    assert any(isinstance(c, PolyCollection) for c in ax.collections)
    assert any(l.get_marker() == "s" and l.get_markerfacecolor() == "white" for l in ax.lines)
    assert any(l.get_linestyle() == "--" for l in ax.lines)
    fig = Figure()
    r = render(df, PlotSpec(kind="XY two Y axes", x="t", y=["a", "b", "c"], y2_series=["b", "c"], y2_min=0,
                            y2_max=200, y2_label="right"), fig)
    ax, ax2 = fig.axes[:2]
    assert ax2.get_ylim() == (0, 200) and ax2.get_ylabel() == "right" and ax.get_ylabel() == "a"
    assert "Right axis: b, c" in r.analysis


def test_audit_options_render():
    from matplotlib.figure import Figure
    from explot import methods
    from explot.plotting import PlotSpec, render
    r = np.random.default_rng(4)
    df = pd.DataFrame({"g": np.repeat(["A", "B"], 30), "v": np.r_[r.normal(5, 1, 30), r.normal(8, 1, 30)],
                       "c": np.tile(list("xyz"), 20)})
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="g", y=["v"], log_y=True, y_log_base="2", frame="Box",
                        grid="Horizontal lines", outline="Grey", point_marker="Diamonds", point_colour="Custom",
                        point_custom="#ff0000"), fig)
    ax = fig.axes[0]
    assert ax.yaxis.get_transform().base == 2 and ax.spines["top"].get_visible()
    assert any(l.get_visible() for l in ax.get_ygridlines())
    fig = Figure()
    render(df, PlotSpec(kind="Histogram", x="g", y=["v"], group="g", hist_stacked=True), fig)
    assert [t.get_text() for t in fig.axes[0].get_legend().get_texts()] == ["A", "B"]
    fig = Figure()
    render(df, PlotSpec(kind="Heatmap", x="c", y=["v"], group="g", heat_agg="Count"), fig)
    assert {t.get_text() for t in fig.axes[0].texts} == {"10"}
    xy = pd.DataFrame({"t": np.arange(6.0), "a": np.arange(6.0), "ea": 0.5, "b": np.arange(6.0) * 2, "eb": 1.0})
    fig = Figure()
    res = render(xy, PlotSpec(kind="XY", x="t", y=["a", "b"], error_cols={"a": "ea", "b": "eb"}, tol_band=True,
                              tol_x_min=1, tol_x_max=3, tol_mean_text=True), fig)
    from matplotlib.container import ErrorbarContainer
    caps = [c for c in fig.axes[0].containers if isinstance(c, ErrorbarContainer)]
    seg = [c.lines[2][0].get_segments()[0] for c in caps]
    assert [round(s_[1][1] - s_[0][1], 6) for s_ in seg] == [1.0, 2.0]       # ± 0.5 and ± 1
    assert any("X from 1 to 3" in n and "mean of all values 3 " in n for n in res.notes), res.notes
    text = methods.methods(PlotSpec(kind="Bar", x="g", y=["v"], error="SEM"), render(df, PlotSpec(
        kind="Bar", x="g", y=["v"], error="SEM", stats=None), Figure()))
    assert "standard error of the mean" in text and "SciPy" in text


from matplotlib.figure import Figure  # noqa: E402
from explot.plotting import OUTLINES, PlotSpec, render  # noqa: E402


def test_brackets_clear_points_and_bar_spacing():
    """Brackets sit above the marker edge (in points, whatever the axis range); grouped bars keep
    ExPlot 0.8's gap; legend swatches are drawn like the bars."""
    rng = np.random.default_rng(3)
    df = pd.DataFrame({"x": np.repeat(["a", "b"], 8), "g": np.tile(np.repeat(["u", "v"], 4), 2),
                       "y": np.r_[rng.normal(100, 30, 4), rng.normal(5, 1, 4), rng.normal(80, 30, 4),
                                  rng.normal(4, 1, 4)]})
    fig = Figure()
    spec = PlotSpec(kind="Bar", x="x", y=["y"], group="g", stats=True, show_points=True)
    render(df, spec, fig)
    ax = fig.axes[0]
    pts = np.vstack([c.get_offsets() for c in ax.collections if len(c.get_offsets())])
    pt_per_unit = 72 * spec.height / (ax.get_ylim()[1] - ax.get_ylim()[0])
    for line in ax.lines:
        xd, yd = line.get_xdata(), line.get_ydata()
        if len(xd) == 4:
            near = pts[(pts[:, 0] >= min(xd) - 0.2) & (pts[:, 0] <= max(xd) + 0.2), 1].max()
            assert (min(yd) - near) * pt_per_unit >= spec.point_size / 2 + 1.5
    widths = {round(p.get_width(), 3) for p in ax.patches if p.get_height() > 0}
    assert widths == {round(0.8 / 2 * 0.85, 3)}, widths
    leg = ax.get_legend()
    assert all(h.get_linewidth() == 0 for h in leg.legend_handles)       # no outline -> no border
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="x", y=["y"], group="g", outline="Black"), fig)
    assert all(h.get_linewidth() > 0 for h in fig.axes[0].get_legend().legend_handles)


def test_bar_outlines_drawn_inside():
    # Prism 9.5 draws bar borders inside the bar: the outer edge stays at the value whatever the line
    # width. A centred edge made a bar look half a line width too tall and wide.
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    df = pd.DataFrame({"x": list("AB"), "y": [50.0, 50.0]})

    def top(outline, style="Filled", kind="Bar"):
        fig = plt.figure(dpi=600)
        spec = PlotSpec(kind="Bar", x="x", y=["y"], show_points=False, error="None", outline=outline,
                        bar_style=style, line_width=4.0)
        render(df, spec, fig)
        ax = fig.axes[0]
        ax.set_ylim(0, 60)
        fig.canvas.draw()
        img = np.asarray(fig.canvas.buffer_rgba())[..., :3].mean(2)
        bar = max(ax.patches, key=lambda p: p.get_height())
        xc, y0 = ax.transData.transform((bar.get_x() + bar.get_width() / 2, 0))
        y50 = ax.transData.transform((0, 50))[1]
        H = img.shape[0]
        rows = np.where(img[: int(H - y0) - 5, int(xc)] < 250)[0]
        plt.close(fig)
        return (H - rows.min() - y0) / (y50 - y0) * 50

    for outline, style in (("None", "Filled"), ("Black", "Filled"), ("Grey", "Filled"),
                           ("Group colour", "Filled"), ("Black", "Light"), ("Black", "Hollow")):
        assert abs(top(outline, style) - 50) < 0.1, (outline, style, top(outline, style))
    assert "White" not in OUTLINES       # gaps come from the bar width, not from a white edge
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="x", y=["y"], outline="White"), fig)    # projects from before 1.0
    assert all(p.get_linewidth() == 0 for p in fig.axes[0].patches)


def test_number_formats_and_wrapped_axis_titles():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from explot.plotting import number_formatter
    f = number_formatter("Scientific")
    f.set_locs([0, 100000, 200000])
    assert f(200000) == "$2\\times10^{5}$" and f(0) == "0"
    f = number_formatter("Thousands separator")
    f.set_locs([0, 50000, 100000])
    assert f(100000) == "100,000"
    f = number_formatter("Power of 10")
    f.set_locs([1e3, 1e4])
    assert f(1e4) == "$10^{4}$"
    f = number_formatter("Plain", decimals=2)
    f.set_locs([0, 1])
    assert f(1) == "1.00"
    df = pd.DataFrame({"g": list("AABB"), "v": [100000.0, 120000, 250000, 230000]})
    fig = plt.figure()
    render(df, PlotSpec(kind="Bar", x="g", y=["v"], y_numbers="Common factor",
                        y_label="Relative luciferase activity normalised to Renilla (a.u.)",
                        x_label="First line\\nsecond line"), fig)
    ax = fig.axes[0]
    fig.canvas.draw()
    assert "10^{5}" in ax.yaxis.offsetText.get_text()            # ×10⁵ once, at the end of the axis
    assert "\n" in ax.yaxis.label.get_text()                     # wrapped at the axis length
    assert ax.xaxis.label.get_text() == "First line\nsecond line"  # typed \n
    r = fig.canvas.get_renderer()
    fb = fig.bbox
    for lab in (ax.xaxis.label, ax.yaxis.label):                  # nothing cut at the figure edge
        e = lab.get_window_extent(r)
        assert e.x0 >= fb.x0 - 0.5 and e.y0 >= fb.y0 - 0.5 and e.x1 <= fb.x1 + 0.5 and e.y1 <= fb.y1 + 0.5
    plt.close(fig)


def test_tick_settings_and_auto_labels():
    df = pd.DataFrame({"x": ["Control", "Treatment long name", "Other condition"] * 3, "y": np.arange(9.0)})
    fig = Figure()
    render(df, PlotSpec(kind="Box", x="x", y=["y"], tick_dir="In", tick_len=6, minor_len=3, cat_ticks="Hide"), fig)
    ax = fig.axes[0]
    yt = ax.yaxis.get_major_ticks()[0].tick1line
    assert yt.get_markersize() == 6
    assert ax.xaxis.get_major_ticks()[0].tick1line.get_markersize() == 0
    assert PlotSpec().label_angle == "Auto"
    assert ax.get_xticklabels()[0].get_rotation() == 90          # long labels: vertical


def test_figure_layout_blank_same_size_and_gaps():
    from explot import layout as L
    df = pd.DataFrame({"x": list("aabb"), "y": [1.0, 2, 3, 4]})
    state = {"graph": {"kind": "Bar", "width": 3.81, "height": 3.81}, "columns": {"x": "x", "y": ["y"]}}
    lay = L.new_layout()
    lay["panels"] = [{"sheet": "s", "state": state}, L.blank_panel(5, 4)]
    lay.update(same_size=True, plot_w=2.54, plot_h=2.54, gap_v=1.0, columns=1)
    sizes = L.measure({"s": df}, lay)
    assert abs(sizes[1][0] - 5 / 2.54) < 1e-9 and sizes[1][2:] == (0.0, 0.0)
    fig = Figure()
    assert L.render_layout({"s": df}, lay, fig) == []
    W, H, slots = fig.explot_slots
    assert abs((slots[0][1] - (slots[1][1] + slots[1][3])) - 1.0 / 2.54) < 1e-6      # vertical gap
    assert L.panel_title(lay["panels"][1]) == "Empty 5 × 4 cm"



def test_figure_shares_axis_ranges_labels_and_colours():
    from explot import layout as L
    df = pd.DataFrame({"c": np.tile(["Vehicle", "Drug"], 10), "small": rng.normal(5, 1, 20),
                       "big": rng.normal(50, 5, 20), "t": np.repeat(np.arange(10.0), 2), "g": ["Drug", "Vehicle"] * 10,
                       "day": np.repeat(["d1", "d2"], 10)})
    bar = lambda y: {"columns": {"x": "day", "y": [y], "group": "c"}, "graph": {"kind": "Bar"}}
    xy = {"columns": {"x": "t", "y": ["big"], "group": "g"}, "graph": {"kind": "XY"}}
    lay = L.new_layout()
    lay.update(columns=2, same_y="Each row", same_x="All panels")
    lay["panels"] = [{"sheet": "s", "state": bar("small")}, {"sheet": "s", "state": bar("big")},
                     {"sheet": "s", "state": xy}, {"sheet": "s", "state": xy}]
    book = {"s": df}
    sizes, extras = L.plan(book, lay)
    # row 1 shows two different quantities ('small', 'big'): not matched; row 2 shares one axis
    assert "y_max" not in extras.get(1, {}) and extras[3]["hide_y"] and not extras[2].get("hide_y")
    assert extras[2]["x_min"] == extras[3]["x_min"] and "x_min" not in extras.get(0, {})   # categories: not shared
    assert sizes[3][0] < sizes[2][0]                 # no Y tick labels: narrower
    fig = Figure()
    assert L.render_layout(book, lay, fig) == []
    ylims = [sub.axes[0].get_ylim() for sub in fig.subfigs]
    assert not np.allclose(ylims[0], ylims[1]) and np.allclose(ylims[2], ylims[3])
    for p in lay["panels"][:2]:                       # the same title: the same quantity
        p["state"]["graph"]["y_label"] = "Signal"
    ex2 = L.plan(book, lay)[1]
    assert ex2[0]["y_max"] == ex2[1]["y_max"] >= 50 and ex2[1]["hide_y"]
    # 'Vehicle' is first in the bars but second in the XY graph: it keeps one colour
    c0 = plotting.group_colors(L._panel_spec(lay, lay["panels"][0], book, extras.get(0))[1], ["Vehicle", "Drug"])
    c2 = plotting.group_colors(L._panel_spec(lay, lay["panels"][2], book, extras.get(2))[1], ["Drug", "Vehicle"])
    assert c0[0] == c2[1] and c0[1] == c2[0]
    import io
    import re
    buf = io.StringIO()
    fig.savefig(buf, format="svg")                     # one named group per panel, letter inside it
    assert re.findall(r'<g id="(Panel_[^"]+)"', buf.getvalue()) == [f"Panel_{c}_s" for c in "ABCD"]
    lay.update(same_y="Off", same_x="Off", same_colours=False)
    assert L.plan(book, lay)[1] == {}


def test_xy_all_points_opacity_and_spread():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    doses = np.repeat([0.1, 1.0, 10.0, 100.0], 4)
    df = pd.DataFrame({"x": doses, "y": rng.normal(1, 0.1, len(doses))})

    def offsets(**kw):
        fig = Figure()
        render(df, PlotSpec(kind="XY", x="x", y=["y"], xy_display="All points", **kw), fig)
        pts = [c for c in fig.axes[0].collections if len(c.get_offsets()) == len(df)][0]
        return pts.get_offsets()[:, 0], pts.get_alpha()

    xs, alpha = offsets()
    assert np.allclose(xs, doses) and alpha == 0.9                   # defaults: as before
    xs, alpha = offsets(xy_jitter=0.3, xy_alpha=0.5)
    assert alpha == 0.5 and not np.allclose(xs, doses)
    assert np.all(np.abs(xs - doses) <= 0.15 * 0.9 + 1e-12)          # within 15 % of the smallest gap
    assert np.array_equal(xs, offsets(xy_jitter=0.3)[0])            # the same on every redraw
    xs, _ = offsets(xy_jitter=0.3, log_x=True)                      # log axis: a factor, 15 % of a decade
    assert np.all(np.abs(np.log10(xs / doses)) <= 0.15 + 1e-12) and not np.allclose(xs, doses)


def test_xy_and_histogram_groups_can_be_hidden_renamed_and_ordered():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"x": np.tile([1.0, 2, 3], 3), "y": rng.normal(5, 1, 9), "g": np.repeat(["a", "b", "c"], 3)})
    cats = {"group": {"order": ["c", "a", "b"], "hidden": ["b"], "rename": {"a": "Alpha"}}}
    for kind in ("XY", "XY two Y axes", "Histogram"):
        fig = Figure()
        res = render(df, PlotSpec(kind=kind, x="x", y=["y"], group="g",
                                  categories=cats), fig)
        assert [str(g) for g in res.groups] == ["c", "Alpha"], (kind, res.groups)
    try:
        render(df, PlotSpec(kind="XY", x="x", y=["y"], group="g",
                            categories={"group": {"hidden": ["a", "b", "c"]}}), Figure())
        raise AssertionError("all groups hidden: no error")
    except ValueError as e:
        assert "All groups are hidden" in str(e)


def test_points_stay_put_between_redraws():
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    df = pd.DataFrame({"c": np.repeat(["A", "B"], 8), "v": rng.normal(0, 1, 16)})

    def points(kind):
        fig = Figure()
        render(df, PlotSpec(kind=kind, x="c", y=["v"]), fig)
        return np.concatenate([c.get_offsets() for c in fig.axes[0].collections if len(c.get_offsets())])

    for kind in ("Bar", "Violin", "Scatter dot"):
        np.random.random(3)                          # whatever else used the generator in between
        assert np.array_equal(points(kind), points(kind)), kind


def test_hidden_groups_keep_colours_and_palette_start():
    from explot import palettes
    from explot.plotting import PlotSpec, group_colors
    pal = palettes.palette("Viridis")
    cats = {"group": {"order": ["a", "b", "c"], "hidden": ["b"], "rename": {"c": "C"}}}
    assert group_colors(PlotSpec(categories=cats), ["a", "C"]) == [pal[0], pal[2]]
    assert group_colors(PlotSpec(), ["a", "b"]) == [pal[0], pal[1]]
    assert group_colors(PlotSpec(palette_start=3), ["a", "b"]) == [pal[2], pal[3]]
    n = len(pal)
    assert group_colors(PlotSpec(palette_start=n), ["a", "b"]) == [pal[n - 1], pal[0]]     # wraps round
    assert group_colors(PlotSpec(colors={"b": "#123456"}, palette_start=2), ["a", "b"]) == [pal[1], "#123456"]


def test_bar_gap_ticks_and_category_bands():
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    df = pd.DataFrame({"x": np.repeat(list("abcdefgh"), 6), "g": np.tile(list("uvw"), 16),
                       "y": np.linspace(10, 190, 48)})
    fig = Figure()        # small plot, many bars: they still keep a 1.5 pt gap
    spec = PlotSpec(kind="Bar", x="x", y=["y"], group="g", width=1.2)
    render(df, spec, fig)
    w = min(p.get_width() for p in fig.axes[0].patches if p.get_height() > 0)
    slot = 0.8 / 3
    assert (slot - w) * (72 * spec.width / 8) >= 1.49
    fig = Figure()        # tick step chosen for the data, not for the room above it for brackets
    render(pd.DataFrame({"x": list("aaaabbbb"), "y": [150, 160, 170, 180, 10, 20, 30, 40.0]}),
           PlotSpec(kind="Bar", x="x", y=["y"], stats=True, show_points=True), fig)
    FigureCanvasAgg(fig).draw()
    ticks = fig.axes[0].get_yticks()
    assert ticks[1] - ticks[0] == 50, ticks
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="x", y=["y"], x_band=True, x_band_min="b", x_band_max="3",
                        x_band_colour="#ff0000", band_alpha=30, tol_band=True), fig)
    band = [p for p in fig.axes[0].patches if p.get_zorder() == 0][0]
    assert (round(band.get_x(), 6), round(band.get_x() + band.get_width(), 6)) == (0.5, 2.5)
    assert band.get_alpha() == 0.3




def test_project_several_graphs_and_newer_version():
    import json, zipfile
    from explot import project
    book = {"A": pd.DataFrame({"x": [1, 2]})}
    g1, g2 = project.new_graph({"graph": {"kind": "Bar"}}), project.new_graph({"graph": {"kind": "XY"}}, "Curve")
    state = {"current": "A", "sheets": {"A": {"graphs": [g1, g2], "current": 1}}, "order": [g2["id"], g1["id"]],
             "layouts": [{"name": "Figure 1", "panels": [{"sheet": "A", "graph": g2["id"], "state": g2["state"]}]}],
             "previews": {"A": {"kind": "Violin"}}}       # a sheet's preview with unkept changes
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "t.explot")
        project.save(p, book, state)
        _, s2, _ = project.load(p)
        assert s2 == {**state, "excluded": {}}          # opening adds what newer versions keep
        with zipfile.ZipFile(p) as z:
            m = json.loads(z.read("project.json"))
        assert m["version"] == project.VERSION == 2 and m["app_version"]
        m["version"] = 99
        with zipfile.ZipFile(p, "a") as z:
            z.writestr("project.json", json.dumps(m))
        try:
            project.load(p)
            raise AssertionError("a newer project must not open silently")
        except ValueError as e:
            assert "newer version" in str(e)


def test_dragged_legend_position():
    df = pd.DataFrame({"x": list("aabb"), "g": list("uvuv"), "y": [1, 2, 3, 4.0]})
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="x", y=["y"], group="g", legend="Where dragged", legend_pos=(0.6, 0.7)), fig)
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    FigureCanvasAgg(fig).draw()
    ax = fig.axes[0]
    bb = ax.get_legend().get_window_extent()
    assert np.allclose(ax.transAxes.inverted().transform((bb.x0, bb.y0)), (0.6, 0.7), atol=1e-3)
    fig = Figure()             # no position yet: like "Inside (best)"
    render(df, PlotSpec(kind="Bar", x="x", y=["y"], group="g", legend="Where dragged"), fig)
    assert fig.axes[0].get_legend() is not None



def test_auto_label_angle_uses_the_real_label_widths():
    """Wide capitals (GAPDH, ACTB ...) turn vertical; short labels stay horizontal."""
    from matplotlib.figure import Figure
    from explot.plotting import PlotSpec, render
    rot = {}
    for labels in (["GAPDH", "ACTB", "IL6", "TNF"], ["A", "B", "C"]):
        df = pd.DataFrame({"t": np.repeat(labels, 3), "v": np.arange(3 * len(labels), dtype=float)})
        fig = Figure()
        render(df, PlotSpec(kind="Bar", x="t", y=["v"], width=1.5, height=1.5), fig)
        rot[labels[0]] = fig.axes[0].get_xticklabels()[0].get_rotation()
    assert rot == {"GAPDH": 90.0, "A": 0.0}, rot


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
            print("ok  ", t.__name__)
        except Exception as e:
            failed += 1
            import traceback
            traceback.print_exc()
            print("FAIL", t.__name__, e)
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
