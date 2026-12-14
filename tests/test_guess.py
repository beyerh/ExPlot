"""The first guess of graph type and columns (explot/guess.py)."""

import os
import sys

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.guess import guess  # noqa: E402

SAMPLE = os.path.join(os.path.dirname(__file__), "..", "sample_data", "example_data.xlsx")
rng = np.random.default_rng(1)


def test_example_sheets():
    expected = {"Reporter assay": "Bar", "Several measurements": "Bar", "XY data": "XY", "Dose response": "XY",
                "Histogram": "Histogram", "Histogram by group": "Histogram", "Heatmap": "Heatmap",
                "Gene correlation": "Heatmap", "Drug screen": "Heatmap", "Two Y axes": "XY two Y axes",
                "Two Y axes, cell lines": "XY two Y axes",
                "Cells from 4 experiments": "Scatter dot", "Embryo phenotypes": "Contingency",
                "Genetic cross (counts)": "Contingency", "Fly lifespan": "Survival",
                "Paired animals": "Scatter dot"}
    book = pd.read_excel(SAMPLE, sheet_name=None)
    for sheet, kind in expected.items():
        assert guess(book[sheet])["kind"] == kind, (sheet, guess(book[sheet]))
    g = guess(book["Fly lifespan"])
    assert (g["x"], g["y"], g["group"]) == ("Days", ["Death"], "Genotype")
    g = guess(book["Paired animals"])
    assert (g["x"], g["replicate"]) == ("Treatment", "Animal")


def test_new_example_sheets():
    """Each sheet added for 1.0 opens with the analysis it was made for."""
    book = pd.read_excel(SAMPLE, sheet_name=None)
    g = guess(book["Body weight over time"])           # the same mice every week: two-way repeated measures
    assert (g["x"], g["group"], g["replicate"], g["design"]) == ("Week", "Genotype", "Mouse",
                                                               "two-way repeated measures")
    g = guess(book["Western blot"])                    # one value per experiment: not a table of counts
    assert (g["kind"], g["x"], g["replicate"]) == ("Bar", "Condition", "Experiment")
    assert guess(book["Paired donors (ratio)"])["kind"] == "Scatter dot"        # donors: joined by lines
    assert guess(book["Cells from 4 experiments"])["kind"] == "Scatter dot"     # many cells: a SuperPlot
    g = guess(book["Published means (SD, n)"])
    assert (g["kind"], g["y"], g["error"]) == ("Bar", ["Mean"], "SD") and "mean, SD and n" in g["tip"]
    g = guess(book["qPCR Ct values"])
    assert g["y"] == ["Ct"] and "ΔΔCt" in g["tip"]
    assert "volcano" in guess(book["Proteomics KO vs WT"])["tip"]
    g = guess(book["Glucose tolerance"])
    assert (g["kind"], g["group"], g["replicate"]) == ("XY", "Diet", "Mouse")
    assert guess(book["Gene correlation"])["heat_mode"].startswith("Correlation")
    g = guess(book["Two Y axes, cell lines"])                  # groups on different scales: one on the right
    assert g["group"] == "Cell Line" and g["y2"] == ["CHO"]
    assert guess(book["Dose response"])["kind"] == "XY"   # groups on one scale stay on one axis


def test_survival_by_name_and_shape():
    d = pd.DataFrame({"Mouse": range(1, 21), "Arm": ["A", "B"] * 10, "Weeks": rng.integers(1, 30, 20),
                      "Status": [1, 0] * 10})
    g = guess(d)
    assert (g["kind"], g["x"], g["y"], g["group"]) == ("Survival", "Weeks", ["Status"], "Arm")
    # a 0/1 column that is not an event (no time, no event name): not survival
    d = pd.DataFrame({"Cond": list("ab") * 10, "Knockout": [0, 1] * 10, "Signal": rng.normal(size=20)})
    assert guess(d)["kind"] != "Survival"


def test_contingency_raw_and_counts():
    d = pd.DataFrame({"Treatment": list("xxyyzz") * 5, "Outcome": ["ok", "bad"] * 15})
    g = guess(d)
    assert (g["kind"], g["x"], g["group"], g["y"]) == ("Contingency", "Treatment", "Outcome", [])
    d = pd.DataFrame({"Genotype": ["wt", "wt", "ko", "ko"], "Phase": ["G1", "S", "G1", "S"], "n": [30, 12, 18, 25]})
    assert guess(d)["kind"] == "Contingency" and guess(d)["y"] == ["n"]
    # two factors and a measurement: a grouped bar graph, not a table of counts
    d = pd.DataFrame({"Drug": list("ab") * 12, "Diet": list("xyz") * 8, "Weight": rng.normal(20, 2, 24)})
    assert guess(d)["kind"] == "Bar"


def test_histogram_only_without_categories():
    assert guess(pd.DataFrame({"Length": rng.normal(10, 2, 60)}))["kind"] == "Histogram"
    assert guess(pd.DataFrame({"Length": rng.normal(10, 2, 12)}))["kind"] != "Histogram"   # too few values
    d = pd.DataFrame({"Strain": ["a", "b"] * 30, "Length": rng.normal(10, 2, 60)})
    assert guess(d)["kind"] == "Bar"           # categories along X: compare them


def test_xy_and_two_axes():
    d = pd.DataFrame({"Time (min)": np.arange(10.0), "OD": rng.random(10), "Glucose (mM)": 50 + rng.random(10)})
    g = guess(d)
    assert g["kind"] == "XY two Y axes" and g["y2"] == ["Glucose (mM)"]
    d = pd.DataFrame({"Conc": np.repeat([0, 1, 10, 100, 1000.0], 3), "Resp": rng.random(15)})
    assert guess(d)["kind"] == "XY" and guess(d)["y"] == ["Resp"]


def test_heatmap_needs_many_levels():
    rows = [(r, c, rng.random()) for r in "ABCDEFGH" for c in range(1, 13) for _ in range(2)]
    d = pd.DataFrame(rows, columns=["Row", "Column", "Signal"])
    g = guess(d)
    assert (g["kind"], g["x"], g["group"]) == ("Heatmap", "Row", "Column")


def test_odd_sheets_do_not_fail():
    for d in (pd.DataFrame({"a": ["x", "y"]}), pd.DataFrame({"a": [1.0]}), pd.DataFrame({"a": [np.nan, np.nan]}),
              pd.DataFrame({"t": list("abc"), "u": list("abc")})):
        assert guess(d)["kind"]


def test_log_x_for_doses_and_dilutions():
    import pandas as pd
    from explot.guess import guess
    def g(x):
        out = guess(pd.DataFrame({"Dose": x, "Response": [0.1 + 0.37 * k for k in range(len(x))]}))
        assert out["kind"] == "XY", out
        return out.get("log_x", False)
    assert g([0.01, 0.03, 0.1, 0.3, 1, 3, 10, 30, 100])
    assert g([1, 2, 4, 8, 16, 32, 64, 128])                  # 2-fold dilutions
    assert not g([0, 0.1, 0.3, 1, 3, 10, 30, 100])          # a zero dose cannot sit on a log axis
    assert not g([0, 10, 20, 30, 40, 50, 60])               # evenly spaced
    assert not g([1, 2, 3, 4, 5, 6, 7, 8])
    assert not g([1, 2, 4, 8])                              # less than two decades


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
