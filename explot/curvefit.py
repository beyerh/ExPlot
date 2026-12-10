"""
Curve fitting of one or more data sets (no GUI code).

Adds to core.fitting what GraphPad Prism users expect from nonlinear regression:

- per-parameter starting values and fixed (constant) values,
- global fitting with parameters shared between data sets,
- the extra sum-of-squares F test "do the shared parameters differ between data
  sets?" (separate fits vs. one global fit),
- interpolation of unknowns from a standard curve (Y -> X, e.g. ELISA),
- results as a table for export.
"""

import math
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
from scipy import optimize, stats

from .core import fitting

CURVE_COLOURS = ["Group colours", "Black"]
BAND_COLOURS = ["Same as curve", "Grey", "Black"]
CURVE_RANGES = ["Data range", "Whole X axis"]


@dataclass
class FitOptions:
    model: str = ""
    params: dict = field(default_factory=dict)   # name -> {"start": float|None, "fixed": bool, "shared": bool}
    band: str = fitting.BAND_CONFIDENCE
    level: str = fitting.DEFAULT_LEVEL
    curve_colour: str = "Group colours"
    band_colour: str = "Same as curve"
    curve_range: str = "Data range"
    line_width: float = 1.6
    interpolate: str = ""                        # Y values, comma/space separated


@dataclass
class GroupFit:
    name: object
    x: np.ndarray
    y: np.ndarray
    result: object = None        # fitting.FitResult (separate fit, or view of the global fit)
    error: str = ""
    band_hidden: bool = False


@dataclass
class FitReport:
    model_name: str
    model: dict
    func: object
    groups: list = field(default_factory=list)
    shared: list = field(default_factory=list)
    global_result: object = None      # FitResult of the global fit (all data)
    f_test: dict = field(default_factory=dict)
    interpolated: list = field(default_factory=list)   # (group, y, x or None, note)
    linear: list = field(default_factory=list)         # lines of the linear-regression summary
    notes: list = field(default_factory=list)
    error: str = ""

    # ------------------------------------------------------------------ text
    def text(self, level=0.95):
        out = [f"{self.model_name}", f"  y = {fitting.formula_rhs(self.model.get('formula', ''))}", ""]
        if self.error:
            return "\n".join(out + [f"Fit failed: {self.error}"])
        if self.shared:
            out.append(f"Global fit: {', '.join(self.shared)} shared by all data sets.")
            out.append("")
        for g in self.groups:
            if g.name is not None:
                out.append(str(g.name))
            if g.error:
                out += [f"  fit failed: {g.error}", ""]
                continue
            out.append(format_result(g.result, self.model, self.shared, level))
            if g.band_hidden:
                out.append("  ! No band drawn: it would be far wider than the data because the parameters are "
                           "poorly determined. Consider fixing a parameter or a simpler model.")
            out.append("")
        if self.f_test:
            t = self.f_test
            out.append("Do the shared parameters differ between data sets?  (extra sum-of-squares F test)")
            if "error" in t:
                out.append(f"  {t['error']}")
            else:
                out.append(f"  Null hypothesis: {', '.join(self.shared)} the same for all data sets")
                out.append(f"  F({t['df_num']}, {t['df_den']}) = {t['F']:.4g}   p = {_p(t['p'])}")
                out.append(f"  Conclusion: {t['conclusion']}")
            out.append("")
        if self.interpolated:
            out.append("Interpolated X values (from the fitted curve)")
            for g, yv, xv, note in self.interpolated:
                who = f"{g}: " if g is not None else ""
                out.append(f"  {who}Y = {yv:.6g}  ->  X = " + (f"{xv:.6g}" if xv is not None else "–")
                           + (f"   ({note})" if note else ""))
            out.append("")
        if self.linear:
            out += self.linear + [""]
        out += [f"Note: {n}" for n in self.notes]
        return "\n".join(out).rstrip() + "\n"

    def table(self, level=0.95):
        """One row per group and parameter (for Excel/CSV export)."""
        rows = []
        for g in self.groups:
            r = g.result
            if r is None:
                rows.append({"Data set": g.name, "Parameter": "", "Error": g.error})
                continue
            lo, hi = r.param_ci(level)
            for i, name in enumerate(r.param_names):
                rows.append({"Data set": g.name, "Parameter": name, "Value": r.popt[i],
                             "SE": np.nan if r.fixed[i] else r.perr[i],
                             f"{level:.0%} CI low": np.nan if r.fixed[i] else lo[i],
                             f"{level:.0%} CI high": np.nan if r.fixed[i] else hi[i],
                             "Status": "fixed" if r.fixed[i] else ("shared" if name in self.shared else "fitted"),
                             "R²": r.r_squared, "Sy.x": r.sy_x, "DF": r.dof, "n": r.n})
        return pd.DataFrame(rows)


def _p(p):
    return "< 0.0001" if p < 1e-4 else f"{p:.4f}"


def format_result(res, model, shared=(), level=0.95):
    lo, hi = res.param_ci(level)
    width = max(len(n) for n in res.param_names)
    lines = []
    for i, name in enumerate(res.param_names):
        tag = "  (shared)" if name in shared else ""
        if res.fixed[i]:
            lines.append(f"  {name:<{width}} = {res.popt[i]:.6g}  (fixed)")
        elif res.cov_ok:
            lines.append(f"  {name:<{width}} = {res.popt[i]:.6g} ± {res.perr[i]:.3g}   "
                         f"{level:.0%} CI [{lo[i]:.4g}, {hi[i]:.4g}]{tag}")
        else:
            lines.append(f"  {name:<{width}} = {res.popt[i]:.6g}  (SE not determined){tag}")
    lines.append(f"  R² = {res.r_squared:.4f}   Sy.x = {res.sy_x:.4g}   DF = {res.dof}   n = {res.n}")
    lines += [f"  ! {n}" for n in res.notes]
    return "\n".join(lines)


# ----------------------------------------------------------------------------
# Fitting
# ----------------------------------------------------------------------------

def _settings(model, opts):
    names = [p[0] for p in model["parameters"]]
    defaults = [float(p[1]) for p in model["parameters"]]
    starts, fixed, shared = [], [], []
    for n, d in zip(names, defaults):
        p = opts.params.get(n, {})
        v = p.get("start")
        starts.append(float(v) if v not in (None, "") and math.isfinite(float(v)) else d)
        fixed.append(bool(p.get("fixed")))
        shared.append(bool(p.get("shared")) and not p.get("fixed"))
    return names, starts, fixed, shared


def fit_datasets(datasets, model_name, model, opts):
    """Fit ``datasets`` ([(name, x, y)]) with one model. Returns a FitReport."""
    names = [p[0] for p in model["parameters"]]
    report = FitReport(model_name, model, None)
    try:
        report.func = fitting.build_model_function(model["formula"], names)
    except Exception as e:
        report.error = f"the model formula is invalid: {e}"
        return report
    names, entries, fixed, shared = _settings(model, opts)
    func = report.func

    # 1. separate fits (always: they are the alternative model of the F test)
    for name, x, y in datasets:
        g = GroupFit(name, np.asarray(x, float), np.asarray(y, float))
        try:
            starts = fitting.start_candidates(model_name, names, g.x, g.y, entries, fixed, func)
            # entered start values win for parameters the user typed; estimates fill the rest
            g.result = fitting.fit_model(func, g.x, g.y, starts, fixed, names)
        except Exception as e:
            g.error = str(e)
        report.groups.append(g)

    shared_names = [n for n, s in zip(names, shared) if s]
    if shared_names and len(datasets) > 1:
        report.shared = shared_names
        sep = report.groups
        try:
            glob, views = _global_fit(func, names, entries, fixed, shared, sep)
            report.global_result = glob
            report.groups = [GroupFit(g.name, g.x, g.y, v) for g, v in zip(sep, views)]
            report.f_test = _f_test(sep, glob)
        except Exception as e:
            report.notes.append(f"Global fit failed ({e}); separate fits are shown.")
            report.shared = []
    elif shared_names:
        report.notes.append("Shared parameters need two or more data sets (choose a group column).")

    _interpolate(report, opts)
    if is_linear(model):
        report.linear = linear_summary(datasets, intercept_fixed=bool(fixed[0]) if fixed else False)
    return report


def is_linear(model):
    """A straight line y = A0 + A1·x (the Linear Regression model or one written the same way)."""
    rhs = fitting.formula_rhs(model.get("formula", "")).replace(" ", "")
    names = [p[0] for p in model.get("parameters", [])]
    if len(names) != 2:
        return False
    a, b = names
    return rhs in (f"{a}+{b}*x", f"{b}*x+{a}", f"{a}+x*{b}", f"x*{b}+{a}")


def linear_summary(datasets, intercept_fixed=False, alpha=0.05):
    """Prism-style tests for straight lines: is the slope different from zero (with Pearson and
    Spearman correlation), and with several data sets, do slopes and elevations differ (ANCOVA)."""
    from scipy import stats as sstats
    from .core.stats import format_p
    out = ["Linear regression tests"]
    rows, fits = [], []
    for name, x, y in datasets:
        x, y = np.asarray(x, float), np.asarray(y, float)
        ok = np.isfinite(x) & np.isfinite(y)
        x, y = x[ok], y[ok]
        if len(x) < 3 or np.ptp(x) == 0:
            continue
        lr = sstats.linregress(x, y)
        rho, p_rho = sstats.spearmanr(x, y)
        rows.append((name, len(x), lr.slope, lr.stderr, lr.pvalue, lr.rvalue, rho, p_rho))
        fits.append((x, y))
    if not rows:
        return []
    out.append(f"  {'Data set':<16}{'n':>4}{'Slope':>11}{'SE':>10}{'p (slope ≠ 0)':>15}{'Pearson r':>11}"
               f"{'r²':>8}{'Spearman ρ':>12}{'p (ρ)':>10}")
    for name, n, b, se, p, r, rho, p_rho in rows:
        label = str(name) if name is not None else "All data"
        out.append(f"  {label[:15]:<16}{n:>4}{b:>11.4g}{se:>10.4g}{format_p(p):>15}{r:>11.3f}{r * r:>8.3f}"
                   f"{rho:>12.3f}{format_p(p_rho):>10}")
    out.append("  The slope test is the same as the test of Pearson r (normal residuals); Spearman ρ uses ranks.")
    if intercept_fixed:
        out.append("  Note: the fitted line has a fixed intercept; the table refers to ordinary lines.")
    k = len(fits)
    if k >= 2:
        N = sum(len(x) for x, _ in fits)
        sxx = [np.sum((x - x.mean()) ** 2) for x, _ in fits]
        sxy = [np.sum((x - x.mean()) * (y - y.mean())) for x, y in fits]
        syy = [np.sum((y - y.mean()) ** 2) for _, y in fits]
        ss_sep = sum(yy - xy ** 2 / xx for xx, xy, yy in zip(sxx, sxy, syy))          # own slopes
        b_common = sum(sxy) / sum(sxx)
        ss_par = sum(syy) - b_common * sum(sxy)                                        # common slope
        df_sep, df_par = N - 2 * k, N - k - 1
        out += ["", "Comparison of the lines (analysis of covariance)"]
        if df_sep > 0 and ss_sep > 0:
            f1 = ((ss_par - ss_sep) / (k - 1)) / (ss_sep / df_sep)
            p1 = float(sstats.f.sf(f1, k - 1, df_sep))
            out.append(f"  Are the slopes equal?  F({k - 1}, {df_sep}) = {f1:.4g}, p = {format_p(p1)}")
            if p1 < alpha:
                out.append("  The slopes differ, so the elevations (intercepts) are not compared.")
            else:
                xa = np.concatenate([x for x, _ in fits])
                ya = np.concatenate([y for _, y in fits])
                lr = sstats.linregress(xa, ya)
                ss_one = np.sum((ya - (lr.intercept + lr.slope * xa)) ** 2)
                f2 = ((ss_one - ss_par) / (k - 1)) / (ss_par / df_par)
                p2 = float(sstats.f.sf(f2, k - 1, df_par))
                out.append(f"  Slopes not different: common slope {b_common:.4g}.")
                out.append(f"  Are the elevations (intercepts) equal?  F({k - 1}, {df_par}) = {f2:.4g}, "
                           f"p = {format_p(p2)}")
        else:
            out.append("  Not enough points to compare the lines.")
    return out


def _global_fit(func, names, entries, fixed, shared, sep):
    """One fit of all data sets with shared parameters; returns (FitResult, per-group views)."""
    ok = [g for g in sep if g.result is not None]
    if len(ok) < len(sep):
        raise RuntimeError("every data set must fit on its own first")
    G, P = len(sep), len(names)
    # global parameter vector: one entry per shared/fixed parameter, one per group otherwise
    layout, gnames, start = [], [], []
    for p in range(P):
        if shared[p] or fixed[p]:
            layout.append([len(gnames)] * G)
            gnames.append(names[p])
            vals = [g.result.popt[p] for g in sep]
            start.append(entries[p] if fixed[p] else float(np.median(vals)))
        else:
            idx = []
            for gi, g in enumerate(sep):
                idx.append(len(gnames))
                gnames.append(f"{names[p]}[{gi}]")
                start.append(float(g.result.popt[p]))
            layout.append(idx)
    gfixed = [False] * len(gnames)
    for p in range(P):
        if fixed[p]:
            gfixed[layout[p][0]] = True
    layout = np.array(layout)            # P x G
    x_all = np.concatenate([g.x for g in sep])
    y_all = np.concatenate([g.y for g in sep])
    gid = np.concatenate([np.full(len(g.x), gi) for gi, g in enumerate(sep)])
    pos = np.arange(len(x_all), dtype=float)

    def gfunc(i, *theta):
        theta = np.asarray(theta, float)
        i = np.asarray(i).astype(int)
        out = np.empty(len(i))
        for gi in range(G):
            m = gid[i] == gi
            if m.any():
                out[m] = func(x_all[i[m]], *theta[layout[:, gi]])
        return out

    alt = list(start)
    for p in range(P):   # second start: shared values from the first data set
        if shared[p]:
            alt[layout[p][0]] = float(sep[0].result.popt[p])
    res = fitting.fit_model(gfunc, pos, y_all, [start, alt], gfixed, gnames)
    views = []
    for gi, g in enumerate(sep):
        idx = layout[:, gi]
        popt = res.popt[idx]
        cov = res.pcov[np.ix_(idx, idx)]
        resid = g.y - func(g.x, *popt)
        ss = float(np.sum(resid ** 2))
        ss_tot = float(np.sum((g.y - g.y.mean()) ** 2))
        v = fitting.FitResult(names, popt, cov, list(fixed), len(g.x), res.dof, res.ss,
                              1 - ss / ss_tot if ss_tot > 0 else float("nan"), res.cov_ok)
        v.notes = [n for n in res.notes if "[" not in n]  # per-group-name notes are confusing here
        views.append(v)
    return res, views


def _f_test(sep, glob):
    ss1 = sum(g.result.ss for g in sep)
    df1 = sum(g.result.dof for g in sep)
    ss0, df0 = glob.ss, glob.dof
    if df0 <= df1 or df1 <= 0:
        return {"error": "Not enough degrees of freedom for the F test."}
    F = ((ss0 - ss1) / (df0 - df1)) / (ss1 / df1)
    p = float(stats.f.sf(max(F, 0.0), df0 - df1, df1))
    concl = ("the parameters differ between data sets (separate fits are better, p < 0.05)" if p < 0.05 else
             "no evidence that they differ; one set of shared values describes all data sets")
    return {"F": float(F), "df_num": int(df0 - df1), "df_den": int(df1), "p": p, "conclusion": concl}


def parse_values(text):
    vals = []
    for tok in str(text).replace(";", " ").replace(",", " ").split():
        try:
            vals.append(float(tok))
        except ValueError:
            pass
    return vals


def _interpolate(report, opts):
    ys = parse_values(opts.interpolate)
    if not ys:
        return
    for g in report.groups:
        if g.result is None:
            continue
        lo, hi = float(np.min(g.x)), float(np.max(g.x))
        pos = g.x[g.x > 0]
        grid = (np.geomspace(pos.min(), hi, 2000) if len(pos) and lo <= 0 or (lo > 0 and hi / lo > 100)
                else np.linspace(lo, hi, 2000))
        with np.errstate(all="ignore"):
            f = np.asarray(report.func(grid, *g.result.popt), float)
        for yv in ys:
            d = f - yv
            idx = np.where(np.isfinite(d[:-1]) & np.isfinite(d[1:]) & (np.sign(d[:-1]) != np.sign(d[1:])))[0]
            if not len(idx):
                report.interpolated.append((g.name, yv, None, "outside the fitted curve's range"))
                continue
            i = idx[0]
            try:
                xv = optimize.brentq(lambda t: float(report.func(np.array([t]), *g.result.popt)[0]) - yv,
                                     grid[i], grid[i + 1])
            except Exception:
                xv = float(grid[i])
            note = "several solutions; the lowest X is given" if len(idx) > 1 else ""
            report.interpolated.append((g.name, yv, float(xv), note))


def curve_x(x, log_x, axis_limits=None, n=600):
    """X values at which to draw a curve: the data range or the whole axis, log-spaced on a log axis."""
    lo, hi = float(np.min(x)), float(np.max(x))
    if axis_limits is not None:
        lo, hi = axis_limits
    if log_x:
        pos = x[x > 0]
        lo = max(lo, float(pos.min()) if axis_limits is None and len(pos) else lo)
        if lo <= 0 or hi <= lo:
            return np.linspace(float(np.min(x)), hi, n)
        return np.geomspace(lo, hi, n)
    return np.linspace(lo, hi, n)
