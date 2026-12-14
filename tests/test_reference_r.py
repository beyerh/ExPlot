"""ExPlot's statistics against R 4.6 on the same data (tests/reference_r, and the 73 data sets of round2).

Each result was computed in R by reference_r/r_side.R (stats, PMCMRplus, car, afex, emmeans, multcomp,
outliers, survival, coin, mvtnorm) and stored in r_results.json, so this test needs no R. Tolerances are
tight where both sides are exact, and looser where one side integrates by (quasi-)Monte Carlo.
"""

import json
import os
import runpy
import sys
import warnings

import numpy as np
import pandas as pd

HERE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reference_r")
sys.path.insert(0, os.path.join(HERE, "..", ".."))

# key: relative tolerance (default 1e-6)
LOOSE = {
    "dunnett.p": 1e-5,
    "t3.p": 1e-3,                   # R's PMCMRplus rounds the df and simulates; t3_exact.p is the exact check
    "t3.ci": 1e-4, "gh.ci": 1e-6,   # T3 critical value from a 96-point grid (error < 2e-5)
    "fit.est": 1e-5, "fit.se": 1e-4,
    "tw_dunnett.p_within": 1e-4,
    "gehan": 1e-2,                  # coin's permutation form of the Gehan-Breslow test
    "spearman.p": 5e-3,             # R: exact/Edgeworth distribution; SciPy: t approximation
}
SKIP = {"fit.names", "twrm.omnibus", "twrm.afex", "twrm.tests", "multi.bky", "multi.bky_reject"}


def _explot():
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        return runpy.run_path(os.path.join(HERE, "explot_side.py"))["out"]


def test_all_results_agree_with_r():
    e = _explot()
    r = json.load(open(os.path.join(HERE, "r_results.json"), encoding="utf-8"))
    e["t3_exact.p"] = e["t3.p"]
    bad, compared = [], 0
    for k in sorted(set(e) & set(r) - SKIP):
        a, b = np.atleast_1d(np.array(e[k], float)), np.atleast_1d(np.array(r[k], float))
        assert a.shape == b.shape, (k, a, b)
        compared += 1
        if not np.allclose(a, b, rtol=LOOSE.get(k, 1e-6), atol=1e-12):
            bad.append(f"{k}: ExPlot {a} R {b}")
    assert not bad, "\n".join(bad)
    assert compared >= 60, compared


def test_two_way_repeated_measures_agrees_with_afex():
    e = _explot()["twrm.omnibus"]
    r = json.load(open(os.path.join(HERE, "r_results.json"), encoding="utf-8"))["twrm.afex"]
    mine = {("Interaction" if "Interaction" in k else "between" if "between" in k else "within"): v for k, v in e.items()}
    for term, key in (("geno", "between"), ("week", "within"), ("geno:week", "Interaction")):
        i = r["terms"].index(term)
        assert np.allclose(mine[key], [r["F"][i], r["df1"][i], r["df2"][i], r["p"][i]], rtol=1e-6), (term, mine[key])


def test_bky_discoveries_agree_with_r():
    e, r = _explot(), json.load(open(os.path.join(HERE, "r_results.json"), encoding="utf-8"))
    assert ((np.array(e["multi.bky"]) <= 0.05) == np.array(r["multi.bky_reject"], bool)).all()


# round 2: every difference left is explained (see reference_r/round2/r_side.R and NOTES.md)
ROUND2_LOOSE = {
    r"^ow08\.(gh|tukey)\.": 5e-2,      # R's ptukey is imprecise at df < 3; SciPy agrees with an exact integral
    r"\.(gh|tukey)\.(p|ci|p_within)$": 1e-4,    # ptukey's precision elsewhere
    r"\.dunnett\.(p|p_within)$": 1e-4,         # R side: pmvt by simulation (ExPlot integrates exactly;
                                                # at 5e7 points R moves onto ExPlot's values)
    r"\.dunnett\.ci$": 2e-3,                    # R's qmvt: its critical value covers 95.003% (checked with pmvt)
    r"\.t3\.ci$": 1e-4,                # T3 critical value from a 96-point grid
    r"^fi\d+\.(est|se)$": 1e-4,         # least-squares convergence
    r"^ct0[4-6]\.p$": 5e-2,             # Monte Carlo chi-square P (both sides simulate)
}
ROUND2_SKIP = {
    "gr03.grubbs",          # no outlier: R reflects the Bonferroni bound 1.27 to 0.73, ExPlot caps it at 1
}


def test_round2_many_designs_agree_with_r():
    import re
    here = os.path.join(HERE, "round2")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        e = runpy.run_path(os.path.join(here, "explot_side.py"))["out"]
    r = json.load(open(os.path.join(here, "r_results.json"), encoding="utf-8"))
    bad, compared = [], 0
    for k in sorted(set(r) - ROUND2_SKIP):
        assert k in e, k
        a = np.atleast_1d(np.array([np.nan if v is None else v for v in np.atleast_1d(e[k]).tolist()], float))
        b = np.atleast_1d(np.array([np.nan if v in (None, "NA") else v for v in np.atleast_1d(r[k]).tolist()], float))
        assert a.shape == b.shape, (k, a, b)
        tol = next((t for p, t in ROUND2_LOOSE.items() if re.search(p, k)), 1e-6)
        # where no 95% Hodges-Lehmann CI exists R gives -inf to inf; ExPlot gives the widest one with its own
        # level, as GraphPad Prism does
        ok = ~np.isfinite(b) | np.isclose(a, b, rtol=tol, atol=1e-4 if tol > 1e-6 else 1e-12)
        compared += 1
        if not ok.all():
            bad.append(f"{k}: ExPlot {a} R {b}")
    assert not bad, "\n".join(bad)
    assert compared >= 430, compared


def test_two_way_one_family_per_category_agrees_with_r():
    """emmeans(fit, ~ grp | cat) with Tukey / Dunnett / Šídák within each category (r_family.R)."""
    from explot.core import stats as es
    here = os.path.join(HERE, "round2")
    r = json.load(open(os.path.join(here, "r_family.json"), encoding="utf-8"))
    for key, rv in r.items():
        sid, kind = key.split(".")
        df = pd.read_csv(os.path.join(here, "data", f"{sid}.csv"))
        s = {"two_way_family": es.FAMILY_CATEGORY}
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            if sid.startswith("tw"):
                s["grouped_analysis"] = es.GROUPED_TWO_WAY
                if kind == "dunnett":
                    s.update(comparisons=es.COMPARE_CONTROL, control="G1")
                res = es.calculate_statistics(df, "cat", "v", "grp", settings=s)
            else:
                s.update(grouped_analysis=es.GROUPED_TWO_WAY_RM, subject_col="subj")
                res = es.calculate_statistics(df, "time", "v", "grp", settings=s)
        p = np.sort([c.p_value for c in res.comparisons])
        assert np.allclose(p, np.sort(rv), rtol=1e-6 if kind == "sidak" else 1e-4, atol=1e-12), (key, p, rv)   # ptukey, pmvt precision


if __name__ == "__main__":
    fns = [v for k, v in list(globals().items()) if k.startswith("test_") and callable(v)]
    ok = 0
    for fn in fns:
        try:
            fn()
            ok += 1
        except Exception as exc:
            print(f"FAIL {fn.__name__}: {exc!r}")
    print(f"{ok}/{len(fns)} passed")
    sys.exit(0 if ok == len(fns) else 1)
