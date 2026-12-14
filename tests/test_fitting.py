"""
Validation tests for explot_fitting.

For a straight line the delta-method band is exact, so it must equal the OLS
confidence / prediction intervals from statsmodels.

Run:  python -m pytest tests/   or   python tests/test_explot_fitting.py
"""

import os
import sys

import numpy as np
import statsmodels.api as sm

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.core import fitting as ef  # noqa: E402


def line(x, A0, A1):
    return A0 + A1 * x


def hill(x, A0, A1, KD, n):
    return A0 + A1 * x ** n / (x ** n + KD ** n)


XL = np.array([1, 2, 3, 4, 5, 6, 7, 8], dtype=float)
YL = np.array([2.1, 3.9, 6.2, 7.8, 10.1, 12.2, 13.8, 16.3])

# Light-dose response (FL/OD), 4 replicates + 6 dark controls
XH = np.array([0.5] * 4 + [0.35397289219206896] * 4 + [0.2505936168136361] * 4 + [0.125594321575479] * 4
              + [0.06294627058970834] * 4 + [0.03154786722400966] * 4 + [0.0] * 6)
YH = np.array([328921.35, 329619.57, 312854.61, 324688.89, 280183.10, 301968.09, 290496.38, 281020.83,
               239553.51, 293770.07, 243849.82, 232196.61, 118577.69, 102962.69, 138334.60, 106136.69,
               82944.64, 76422.31, 89185.19, 98621.21, 67314.41, 90169.29, 81262.75, 75626.92,
               6014.44, 10346.43, 5127.78, 7068.26, 10951.56, 8764.12])
HILL_NAMES = ["A0", "A1", "KD", "n"]


def _ols(x, y):
    return sm.OLS(y, sm.add_constant(x)).fit()


def test_line_matches_ols_parameters():
    res = ef.fit_model(line, XL, YL, [[1.0, 1.0]], [False, False])
    ols = _ols(XL, YL)
    assert np.allclose(res.popt, ols.params, rtol=1e-6)
    assert np.allclose(res.perr, ols.bse, rtol=1e-4)
    assert res.dof == 6


def test_confidence_band_matches_ols():
    res = ef.fit_model(line, XL, YL, [[1.0, 1.0]], [False, False])
    xs = np.linspace(0, 10, 11)
    _, lo, hi = ef.curve_band(line, xs, res, ef.BAND_CONFIDENCE, 0.95)
    pred = _ols(XL, YL).get_prediction(sm.add_constant(xs)).summary_frame(alpha=0.05)
    assert np.allclose(lo, pred["mean_ci_lower"], rtol=1e-4)
    assert np.allclose(hi, pred["mean_ci_upper"], rtol=1e-4)


def test_prediction_band_matches_ols():
    res = ef.fit_model(line, XL, YL, [[1.0, 1.0]], [False, False])
    xs = np.linspace(0, 10, 11)
    _, lo, hi = ef.curve_band(line, xs, res, ef.BAND_PREDICTION, 0.68)
    pred = _ols(XL, YL).get_prediction(sm.add_constant(xs)).summary_frame(alpha=0.32)
    assert np.allclose(lo, pred["obs_ci_lower"], rtol=1e-4)
    assert np.allclose(hi, pred["obs_ci_upper"], rtol=1e-4)


def test_fixed_parameter_matches_regression_through_origin():
    res = ef.fit_model(line, XL, YL, [[0.0, 1.0]], [True, False])
    slope = np.sum(XL * YL) / np.sum(XL ** 2)
    assert res.popt[0] == 0.0 and abs(res.popt[1] - slope) < 1e-8
    assert res.perr[0] == 0.0 and res.dof == 7
    ols = sm.OLS(YL, XL).fit()
    assert np.isclose(res.perr[1], ols.bse[0], rtol=1e-4)


def test_full_covariance_band_is_narrow_for_correlated_parameters():
    starts = ef.start_candidates("Hill Binding", HILL_NAMES, XH, YH, [1, 1, 1, 1], [False] * 4, hill)
    res = ef.fit_model(hill, XH, YH, starts, [False] * 4, HILL_NAMES)
    assert abs(res.r_squared - 0.9683) < 1e-3
    xs = np.array([0.5])
    _, lo, hi = ef.curve_band(hill, xs, res, ef.BAND_CONFIDENCE, 0.68)
    diag_only = np.sqrt(np.sum((ef._gradient(hill, xs, res.popt, res.fixed) * res.perr) ** 2))
    assert (hi - lo)[0] / 2 < diag_only / 10   # covariance terms cancel most of the diagonal
    assert any("strongly correlated" in note for note in res.notes)


def test_fixing_baseline_and_slope_identifies_ec50():
    entries = [YH[XH == 0].mean(), 1.0, 1.0, 1.0]
    fixed = [True, False, False, True]
    starts = ef.start_candidates("Hill Binding", HILL_NAMES, XH, YH, entries, fixed, hill)
    res = ef.fit_model(hill, XH, YH, starts, fixed, HILL_NAMES)
    assert abs(res.popt[2] - 0.393) < 0.005 and res.perr[2] < 0.1
    assert res.popt[0] == entries[0] and res.popt[3] == 1.0
    assert not any("SE larger than the value" in note for note in res.notes)


def test_rules_rescue_fit_from_bad_default_start():
    x = np.array([0, 3, 7, 15, 21.5, 30] * 4, dtype=float)
    rng = np.random.default_rng(1)
    y = 6 + 2000 * x / (x + 35) + rng.normal(0, 40, len(x))
    names = ["A0", "A1", "KD"]
    iso = lambda xx, A0, A1, KD: A0 + A1 * xx / (xx + KD)  # noqa: E731
    est, source = ef.estimate_initial_values("Binding Isotherm", names, x, y, [1, 1, 1])
    assert source == "rules" and est[2] > 0
    res = ef.fit_model(iso, x, y, ef.start_candidates("Binding Isotherm", names, x, y, [1, 1, 1],
                                                      [False] * 3, iso), [False] * 3, names)
    assert 1000 < res.popt[1] < 4000 and res.popt[2] > 0


def test_custom_model_uses_search():
    x = np.linspace(0, 10, 30)
    y = 50 * np.exp(-0.3 * x)
    f = lambda xx, a, b: a * np.exp(-b * xx)  # noqa: E731
    est, source = ef.estimate_initial_values("My model", ["a", "b"], x, y, [1, 1], f)
    assert source == "search"
    res = ef.fit_model(f, x, y, ef.start_candidates("My model", ["a", "b"], x, y, [1, 1], [False] * 2, f),
                       [False] * 2)
    assert np.allclose(res.popt, [50, 0.3], rtol=1e-4)


def test_ambiguous_fit_has_no_band():
    x = np.array([1, 2, 3, 4, 5], dtype=float)
    f = lambda xx, a, b: (a * b) * xx  # noqa: E731  (only the product is identifiable)
    res = ef.fit_model(f, x, 2 * x + 0.01 * np.array([1, -1, 1, -1, 1]), [[1.0, 1.0]], [False, False])
    if not res.cov_ok:
        assert ef.curve_band(f, x, res) is None
    assert res.notes


def test_too_few_points_raises():
    try:
        ef.fit_model(line, [1, 2], [1, 2], [[0, 1]], [False, False])
    except ValueError:
        return
    raise AssertionError("expected ValueError")


def test_migrate_old_band_settings():
    assert ef.migrate_band_setting("68% (1σ)") == (ef.BAND_CONFIDENCE, "68%")
    assert ef.migrate_band_setting("95% (2σ)") == (ef.BAND_CONFIDENCE, "95%")
    assert ef.migrate_band_setting("None") == (ef.BAND_NONE, None)
    assert ef.migrate_band_setting(ef.BAND_PREDICTION) == (ef.BAND_PREDICTION, None)


def test_rules_cover_all_builtin_models():
    import ast
    import re
    import json
    models = json.load(open(os.path.join(os.path.dirname(__file__), "..", "explot", "core", "models.json"), encoding="utf-8"))
    x = np.linspace(0.1, 10, 25)
    y = 1 + 5 * x / (x + 2) + 0.05 * np.sin(x)
    missing = []
    for name, info in models.items():
        names = [p[0] for p in info["parameters"]]
        cur = [p[1] for p in info["parameters"]]
        _, source = ef.estimate_initial_values(name, names, x, np.clip(y / 7, 0.01, 0.99)
                                               if "Survival" in name else y, cur)
        if source != "rules" and not re.search("Drug Interaction|Makeham", name):
            missing.append(name)
    assert not missing, missing



def _builtin_models():
    import json
    return json.load(open(os.path.join(os.path.dirname(__file__), "..", "explot", "core", "models.json"), encoding="utf-8"))


def test_every_builtin_model_compiles():
    broken = []
    for name, info in _builtin_models().items():
        try:
            f = ef.build_model_function(info["formula"], [p[0] for p in info["parameters"]])
            with np.errstate(all="ignore"):
                f(np.array([1.0, 2.0]), *[p[1] for p in info["parameters"]])
        except Exception as e:  # noqa: BLE001
            broken.append(f"{name}: {e}")
    assert not broken, broken


def test_reserved_word_parameter_fits():
    # 'lambda' is a Python keyword; it must still work as a parameter name
    f = ef.build_model_function("# survival\ny = exp(-lambda * x)", ["lambda"])
    x = np.linspace(0, 20, 15)
    y = np.exp(-0.15 * x)
    res = ef.fit_model(f, x, y, [[0.05]], [False], ["lambda"])
    assert abs(res.popt[0] - 0.15) < 1e-6


def test_formula_line_spacing_and_errors():
    assert ef.formula_rhs("# c\ny=A*x+B") == "A*x+B"
    assert ef.formula_rhs("  y   =  A * x") == "A * x"
    assert ef.formula_rhs("# y = commented out\ny = 2*x") == "2*x"
    assert ef.formula_rhs("y == x") == ""
    f = ef.build_model_function("y=A*x+B", ["A", "B"])
    assert f(2.0, 3.0, 1.0) == 7.0
    for bad in ("A * x", "y = A *"):
        try:
            ef.build_model_function(bad, ["A"])
        except ValueError:
            continue
        raise AssertionError(f"accepted bad formula {bad!r}")



def test_current_builtin_models_are_fingerprinted():
    # Needed so later corrections reach users whose copy is unedited: add the
    # printed fingerprint to LEGACY_DEFAULT_FINGERPRINTS when a built-in changes.
    missing = {name: ef.model_fingerprint(info) for name, info in _builtin_models().items()
               if ef.model_fingerprint(info) not in ef.LEGACY_DEFAULT_FINGERPRINTS.get(name, ())}
    assert not missing, missing


def test_upgrade_models_keeps_user_edits():
    defaults = _builtin_models()
    old_iso = {"parameters": [["EC50_A", 10.0], ["EC50_B", 20.0], ["alpha", 1.0], ["effect_level", 0.5]],
               "formula": "# Isobologram equation for drug combinations\ny = EC50_B * (1 - x/EC50_A) / (1 - alpha * x/EC50_A)",
               "description": "Represents the concentrations of two drugs needed to achieve a specific effect level (e.g., 50% inhibition). The curve shape indicates synergy (concave), additivity (linear), or antagonism (convex). Used to design optimal drug combination strategies in pharmacology."}
    assert ef.model_fingerprint(old_iso) in ef.LEGACY_DEFAULT_FINGERPRINTS["Isobologram"]
    edited = dict(old_iso, description="my notes")
    mine = {"parameters": [["A", 1.0]], "formula": "y = A * x", "description": ""}
    user = {"Isobologram": old_iso, "Mine": mine, "Linear Regression": defaults["Linear Regression"]}
    models, changes = ef.upgrade_models(user, defaults, seen_defaults=set(defaults) - {"Gaussian"})
    assert models["Isobologram"] == defaults["Isobologram"]
    assert models["Mine"] == mine
    assert "Gaussian" in models and "Lorentzian" not in models   # only unseen built-ins are added
    models, _ = ef.upgrade_models({"Isobologram": edited}, defaults, seen_defaults=set(defaults))
    assert models["Isobologram"] == edited                          # user's edit is kept



def test_base10_decay_recovers_parameters():
    info = _builtin_models()["Base-10 Exponential Decay"]
    names = [p[0] for p in info["parameters"]]
    f = ef.build_model_function(info["formula"], names)
    x = np.repeat(np.linspace(0, 3, 7), 3)
    y = 2.0 + 50.0 * 10.0 ** (-x) + np.tile([0.3, -0.2, -0.1], 7)
    est, source = ef.estimate_initial_values("Base-10 Exponential Decay", names, x, y, [1.0, 1.0])
    assert source == "rules"
    res = ef.fit_model(f, x, y, ef.start_candidates("Base-10 Exponential Decay", names, x, y, [1.0, 1.0],
                                                    [False, False], f), [False, False], names)
    assert np.allclose(res.popt, est, rtol=1e-6)        # linear model: the rule is already the solution
    assert abs(res.popt[0] - 2.0) < 0.3 and abs(res.popt[1] - 50.0) < 0.5


def test_limits_weighting_comparison_and_residuals():
    import math as _m
    import numpy as _np
    from explot import curvefit as cf, models as M
    lib, _ = M.load_all()
    c = _np.repeat(10 ** _np.linspace(-9, -4, 11), 3)
    rng = _np.random.default_rng(0)
    y = (2 + 98 / (1 + (6e-7 / c) ** 1.0)) * (1 + rng.normal(0, 0.08, len(c)))
    m4 = lib["Four-Parameter Logistic"]
    plain = cf.fit_datasets([(None, c, y)], "Four-Parameter Logistic", m4, cf.FitOptions(model="x"))
    weighted = cf.fit_datasets([(None, c, y)], "Four-Parameter Logistic", m4,
                               cf.FitOptions(model="x", weighting=cf.WEIGHTINGS[1]))
    pw = dict(zip(weighted.groups[0].result.param_names, weighted.groups[0].result.popt))
    pp = dict(zip(plain.groups[0].result.param_names, plain.groups[0].result.popt))
    assert abs(pw["A"] - 2) < abs(pp["A"] - 2)              # relative scatter: weighting finds the bottom
    assert abs(pw["B"] - 1) < 0.1 and abs(_m.log10(pw["C"] / 6e-7)) < 0.1
    limited = cf.fit_datasets([(None, c, y)], "Four-Parameter Logistic", m4,
                              cf.FitOptions(model="x", params={"A": {"min": 5.0}}))
    r = limited.groups[0].result
    assert abs(r.popt[0] - 5.0) < 1e-6 and any("limit" in n for n in r.notes)
    cmpd = cf.fit_datasets([(None, c, y)], "Four-Parameter Logistic", m4,
                           cf.FitOptions(model="x", compare="Five-Parameter Logistic"))
    row = cmpd.comparison[0]
    assert row["simple"] == "Four-Parameter Logistic" and 0 <= row["p"] <= 1 and 0.5 <= row["aic_prob"] <= 1
    assert "Which model fits better" in cmpd.text()
    # runs test: exact probabilities (Swed & Eisenhart): 4 +, 4 -, 2 runs -> 2 / C(8, 4)
    p, runs = cf.runs_test([1, 1, 1, 1, -1, -1, -1, -1])
    assert runs == 2 and abs(p - 2 / 70) < 1e-12
    p_all, _ = cf.runs_test([1, -1] * 4)
    assert abs(p_all - 1.0) < 1e-12
    res = cf.residuals_frame(plain)
    assert len(res) == len(c) and _np.allclose(res["Y"] - res["Curve"], res["Residual"])



def test_positive_parameters_get_log_scale_ci():
    """EC50, Km, KD …: the CI is computed on the log scale, so it is asymmetric and stays above 0."""
    import numpy as np
    from explot.core.fitting import FitResult
    r = FitResult(["bottom", "top", "EC50", "hillSlope"], np.array([0.0, 100.0, 2.0, 1.0]),
                  np.diag([1.0, 1.0, 1.5 ** 2, 0.04]), [False] * 4, 12, 8, 10.0, 0.99, True)
    lo, hi = r.param_ci()
    assert 0 < lo[2] < 2.0 < hi[2] and np.isclose(lo[2] * hi[2], 4.0)
    assert np.isclose(hi[0] + lo[0], 0.0)                      # others stay symmetric

if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
            print(f"PASS {t.__name__}")
        except Exception as e:  # noqa: BLE001
            failed += 1
            print(f"FAIL {t.__name__}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
