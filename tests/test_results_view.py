"""The Results panel (explot/ui/results_view.py), run off-screen."""

import os
import sys

import numpy as np
import pandas as pd

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from matplotlib.figure import Figure  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

from explot import curvefit, models  # noqa: E402
from explot.plotting import PlotSpec, render  # noqa: E402
from explot.ui import results_view as rv  # noqa: E402

app = QApplication.instance() or QApplication([])
rng = np.random.default_rng(3)


def _three():
    return pd.DataFrame({"g": np.repeat(["A", "B", "C"], 10),
                         "v": np.r_[rng.normal(10, 1, 10), rng.normal(13, 1, 10), rng.normal(10.3, 1, 10)]})


def test_number_formatting():
    assert rv.pval(0.00001) == "< 0.0001" and rv.pval(0.01234) == "0.0123" and rv.pval(0.4) == "0.400"
    assert rv.num(float("nan")) == "" and rv.num(1234.5678) == "1235" and rv.num(0.0001234) == "1.234e-4"
    assert rv.df_text(2, 17.69) == "2, 17.7" and rv.df_text(float("nan")) == ""


def test_empty_at_start_and_paired_chip_only_when_paired():
    from explot.core import stats as st
    v = rv.ResultsView()
    assert not v.head_card.isVisibleTo(v) and not v.export_btn.isEnabled()
    subj = np.tile(np.arange(10), 3)
    df = _three().assign(s=subj)
    from PySide6.QtWidgets import QLabel
    chips = lambda: [w.text() for w in v.chips.findChildren(QLabel) if w.isVisibleTo(v)]  # noqa: E731
    for anova, want in (("Welch's ANOVA", False), (st.REPEATED_OMNIBUS and "Repeated measures ANOVA", True)):
        res = st.calculate_statistics(df, "g", "v", settings={"anova_type": anova, "subject_col": "s",
                                                              "posthoc_type": st.PAIRED_POSTHOC
                                                              if want else "Tamhane's T2"})
        v.set_results(stats=res, stats_text=res.report())
        assert any(t.startswith("Paired by") for t in chips()) is want, (anova, chips())
    assert v.export_btn.isEnabled()


def test_summary_tables_and_copy():
    df = _three()
    res = render(df, PlotSpec(kind="Bar", x="g", y=["v"], stats=True), Figure())
    v = rv.ResultsView()
    v.set_results(stats=res.stats, stats_text=res.stats.report())
    assert v.view() == "Summary"
    assert "groups" in v.head_kicker.text() and v.sum_table.rowCount() == len(res.stats.comparisons)
    assert v.buttons.button(rv.VIEWS.index("Curve fit")).isEnabled() is False
    v.show_view("Comparisons")
    text = v.copy_text()
    lines = text.splitlines()
    assert lines[0].startswith("Comparison") and len(lines) == 1 + len(res.stats.comparisons)
    assert "\t" in lines[1]
    v.show_view("Descriptives")
    assert v.desc_table.rowCount() == 3
    # the chosen view stays when the graph changes, as long as it has something to show
    v.set_results(stats=res.stats, stats_text="x")
    assert v.view() == "Descriptives"


def test_row_selects_comparison():
    df = _three()
    res = render(df, PlotSpec(kind="Bar", x="g", y=["v"], stats=True), Figure())
    v = rv.ResultsView()
    got = []
    v.comparison_selected.connect(got.append)
    v.set_results(stats=res.stats, stats_text="")
    v.sum_table.sortItems(1)                # sorting must not lose which comparison a row is
    row = next(i for i in range(v.sum_table.rowCount()) if v.sum_table.item(i, 0).data(256) == 2)
    v.sum_table.selectRow(row)
    assert got[-1] == 2


def test_text_only_and_fit():
    v = rv.ResultsView()
    v.set_results(stats_text="SURVIVAL ANALYSIS\n  ...")
    assert v.view() == "Summary" and v.sum_text.toPlainText().startswith("SURVIVAL")
    assert not v.buttons.button(rv.VIEWS.index("Comparisons")).isEnabled()
    x = np.repeat([0.1, 0.3, 1, 3, 10, 30, 100.0], 3)
    y = 0.05 + 0.95 / (1 + (x / 2.0) ** 1.5) + rng.normal(0, 0.02, len(x))
    model = models.builtin_models()["Four-Parameter Logistic"]
    rep = curvefit.fit_datasets([("a", x, y)], "Four-Parameter Logistic", model, curvefit.FitOptions())
    v.set_results(fit=rep, fit_text=rep.text())
    assert v.view() == "Summary" or v.view() == "Curve fit"
    v.show_view("Curve fit")
    assert v.param_table.rowCount() == 4 and v.good_table.rowCount() == 1
    assert "Parameter" in v.copy_text()


def test_own_analysis_summaries_of_every_graph_type():
    """Contingency, survival, estimation, histogram, heatmap and two Y axes show cards and tables, not text."""
    from explot import plotting
    book = pd.read_excel(os.path.join(os.path.dirname(__file__), "..", "sample_data", "example_data.xlsx"),
                         sheet_name=None)
    cases = {
        "Contingency_Embryos": dict(kind="Contingency", x="Treatment", group="Phenotype"),
        "Survival_Lifespan": dict(kind="Survival", x="Days", y=["Death"], group="Genotype"),
        "Estimation_Paired": dict(kind="Estimation", x="Treatment", y=["Cell area (um2)"]),
        "Histogram_Grouped": None, "Heatmap_Corr": None, "DualAxis_Columns": None,
    }
    from explot.guess import guess
    v = rv.ResultsView()
    for sheet, kw in cases.items():
        df = book[sheet]
        if kw is None:
            g = guess(df)
            kw = dict(kind=g["kind"], x=g["x"], y=g["y"], group=g["group"] or "", heat_mode=g["heat_mode"] or
                      "Mean per X and group", y2_series=g["y2"])
        kw = {k: v_ for k, v_ in kw.items() if v_ is not None}
        spec = PlotSpec(**kw)
        r = render(df, spec, Figure())
        sm = getattr(r.analysis, "summary", None)
        assert sm is not None and str(r.analysis), sheet
        v.set_results(stats=None, stats_text=r.analysis, summary=sm)
        assert v.view() == "Summary" and not v.sum_text.isVisibleTo(v), sheet
        assert sm.tables or sm.notes, sheet
        assert v.copy_text().strip(), sheet
    sm = render(book["Survival_Lifespan"], PlotSpec(kind="Survival", x="Days", y=["Death"], group="Genotype"),
                Figure()).analysis.summary
    assert sm.p is not None and sm.badge and [t.title for t in sm.tables][0] == "Median survival"


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
        except Exception as e:
            failed += 1
            import traceback
            traceback.print_exc()
            print("FAIL", t.__name__, e)
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
