"""
Curve-fitting module for ExPlot (no GUI code).

Follows GraphPad Prism's approach to nonlinear regression:

* Parameters can be held at a constant value ("fixed"); only the free
  parameters are fitted.
* Initial values for the built-in models are computed from the data
  (Prism's "rules for initial values"); several starting points are tried and
  the best fit is kept.
* Confidence and prediction bands use the full covariance matrix and a
  t-distribution multiplier:  half-width = t(level, DF) * sqrt(G Cov G')
  for the confidence band and t * sqrt(G Cov G' + SS/DF) for the prediction
  band, where G is the gradient of the curve with respect to the parameters.
* Bands are not drawn when the fit is ambiguous (covariance not finite), and
  poorly determined or strongly correlated parameters are reported.
"""

import math
import warnings
from dataclasses import dataclass, field

import numpy as np
from scipy import stats
from scipy.optimize import curve_fit

BAND_NONE = "None"
BAND_CONFIDENCE = "Confidence band"
BAND_PREDICTION = "Prediction band"
BAND_OPTIONS = [BAND_NONE, BAND_CONFIDENCE, BAND_PREDICTION]
BAND_HINTS = {
    BAND_CONFIDENCE: "Where the true curve lies. Usual for figures.",
    BAND_PREDICTION: "Where new single values would fall (wider).",
}
LEVEL_OPTIONS = ["68%", "90%", "95%", "99%"]
DEFAULT_LEVEL = "95%"

CORRELATION_LIMIT = 0.99


def parse_level(level):
    """'95%' -> 0.95"""
    try:
        return float(str(level).strip().rstrip('%')) / 100.0
    except ValueError:
        return 0.95


def migrate_band_setting(value):
    """Map band settings of ExPlot <= 0.8.0 ('68% (1σ)', '95% (2σ)') to (band, level)."""
    if value in BAND_OPTIONS:
        return value, None
    text = str(value or "")
    if text.startswith("68"):
        return BAND_CONFIDENCE, "68%"
    if text.startswith("95"):
        return BAND_CONFIDENCE, "95%"
    return BAND_NONE, None


# ----------------------------------------------------------------------------
# Fitting
# ----------------------------------------------------------------------------

@dataclass
class FitResult:
    param_names: list
    popt: np.ndarray            # all parameters (fixed ones at their constant value)
    pcov: np.ndarray            # full covariance; rows/cols of fixed parameters are zero
    fixed: list
    n: int
    dof: int
    ss: float
    r_squared: float
    cov_ok: bool
    notes: list = field(default_factory=list)

    @property
    def perr(self):
        return np.sqrt(np.clip(np.diag(self.pcov), 0, None))

    @property
    def sy_x(self):
        return math.sqrt(self.ss / self.dof) if self.dof > 0 else float('nan')

    def param_ci(self, level=0.95):
        t = stats.t.ppf((1 + level) / 2, self.dof)
        return self.popt - t * self.perr, self.popt + t * self.perr


def _expand(free_vals, p_template, free_idx):
    p = p_template.copy()
    p[free_idx] = free_vals
    return p


def _safe_eval(model_func, x, params):
    with np.errstate(all='ignore'):
        y = model_func(x, *params)
    return np.broadcast_to(np.asarray(y, dtype=float), np.shape(x))


def fit_model(model_func, x, y, starts, fixed, param_names=None):
    """Fit ``model_func(x, *params)`` to data.

    ``starts`` is a list of full parameter vectors to try as initial values
    (fixed parameters take their value from the first start).  The fit with
    a finite covariance and the smallest sum of squares wins.
    """
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    fixed = [bool(f) for f in fixed]
    k = len(fixed)
    param_names = list(param_names) if param_names else [f"p{i}" for i in range(k)]
    free_idx = np.array([i for i in range(k) if not fixed[i]], dtype=int)
    template = np.asarray(starts[0], dtype=float).copy()
    n = len(x)
    dof = n - len(free_idx)
    if dof <= 0:
        raise ValueError(f"Need more data points ({n}) than free parameters ({len(free_idx)}).")

    def wrapped(xx, *free_vals):
        return _safe_eval(model_func, xx, _expand(np.asarray(free_vals), template, free_idx))

    candidates = []
    if len(free_idx) == 0:
        popt_full = template.copy()
        candidates.append((popt_full, np.zeros((k, k)), True))
    else:
        seen = set()
        for start in starts:
            p0 = np.asarray(start, dtype=float)[free_idx]
            if not np.all(np.isfinite(p0)):
                continue
            key = tuple(np.round(p0, 12))
            if key in seen:
                continue
            seen.add(key)
            try:
                with warnings.catch_warnings(), np.errstate(all='ignore'):
                    warnings.simplefilter("ignore")
                    popt, pcov = curve_fit(wrapped, x, y, p0=p0, maxfev=20000)
            except Exception:
                continue
            if not np.all(np.isfinite(popt)):
                continue
            full_cov = np.zeros((k, k))
            pcov = np.atleast_2d(pcov)
            cov_ok = bool(np.all(np.isfinite(pcov)))
            full_cov[np.ix_(free_idx, free_idx)] = pcov if cov_ok else np.inf
            candidates.append((_expand(popt, template, free_idx), full_cov, cov_ok))

    best = None
    for popt_full, full_cov, cov_ok in candidates:
        resid = y - _safe_eval(model_func, x, popt_full)
        ss = float(np.sum(resid ** 2))
        if not math.isfinite(ss):
            continue
        rank = (not cov_ok, ss)
        if best is None or rank < best[0]:
            best = (rank, popt_full, full_cov, cov_ok, ss)
    if best is None:
        raise RuntimeError("The fit did not converge. Try other starting values or fix a parameter.")

    _, popt_full, full_cov, cov_ok, ss = best
    ss_tot = float(np.sum((y - y.mean()) ** 2))
    r2 = 1 - ss / ss_tot if ss_tot > 0 else float('nan')
    if not cov_ok:
        full_cov = np.where(np.isfinite(full_cov), full_cov, 0.0)
    result = FitResult(param_names, popt_full, full_cov, fixed, n, dof, ss, r2, cov_ok)
    result.notes = _diagnose(result, free_idx)
    return result


def _diagnose(res, free_idx):
    notes = []
    if not res.cov_ok:
        notes.append("Ambiguous fit: the parameter uncertainties cannot be computed, so no band is "
                     "drawn. Fix a parameter or use a simpler model.")
        return notes
    perr = res.perr
    poor = [res.param_names[i] for i in free_idx
            if res.popt[i] != 0 and perr[i] > abs(res.popt[i])]
    if poor:
        notes.append(f"Poorly determined: {', '.join(poor)} (SE larger than the value). "
                     "The data do not define this parameter well.")
    worst = None
    for a_pos, i in enumerate(free_idx):
        for j in free_idx[a_pos + 1:]:
            denom = math.sqrt(res.pcov[i, i] * res.pcov[j, j])
            if denom > 0:
                r = res.pcov[i, j] / denom
                if abs(r) > CORRELATION_LIMIT and (worst is None or abs(r) > abs(worst[2])):
                    worst = (res.param_names[i], res.param_names[j], r)
    if worst:
        notes.append(f"{worst[0]} and {worst[1]} are strongly correlated (r = {worst[2]:.3f}): the "
                     "data cannot separate them. Consider fixing one, e.g. the baseline to your "
                     "control value or a Hill slope to 1.")
    return notes


def _gradient(model_func, xs, popt, fixed):
    """Central-difference gradient dY/dP for every free parameter."""
    J = np.zeros((len(xs), len(popt)))
    for i, p in enumerate(popt):
        if fixed[i]:
            continue
        h = 1e-6 * max(abs(p), 1e-8) if p != 0 else 1e-6
        up, down = popt.copy(), popt.copy()
        up[i] += h
        down[i] -= h
        J[:, i] = (_safe_eval(model_func, xs, up) - _safe_eval(model_func, xs, down)) / (2 * h)
    return J


def curve_band(model_func, xs, res, kind=BAND_CONFIDENCE, level=0.95):
    """Return (xs, lower, upper) of the confidence or prediction band, or None."""
    if kind == BAND_NONE or not res.cov_ok or res.dof <= 0:
        return None
    xs = np.asarray(xs, dtype=float)
    y = _safe_eval(model_func, xs, res.popt)
    J = _gradient(model_func, xs, res.popt, res.fixed)
    c = np.einsum('ij,jk,ik->i', J, res.pcov, J)
    if kind == BAND_PREDICTION:
        c = c + res.ss / res.dof
    half = stats.t.ppf((1 + level) / 2, res.dof) * np.sqrt(np.clip(c, 0, None))
    ok = np.isfinite(y) & np.isfinite(half)
    if not ok.any():
        return None
    return xs[ok], (y - half)[ok], (y + half)[ok]


# ----------------------------------------------------------------------------
# Initial values ("rules for initial values")
# ----------------------------------------------------------------------------

def _summary(x, y):
    ux = np.unique(x)
    means = np.array([y[x == v].mean() for v in ux])
    ylow, yhigh = means[0], means[-1]
    target = (ylow + yhigh) / 2
    xhalf = float('nan')
    for a in range(len(ux) - 1):
        m1, m2 = means[a] - target, means[a + 1] - target
        if m1 == 0:
            xhalf = ux[a]
            break
        if m1 * m2 < 0:
            xhalf = ux[a] + (ux[a + 1] - ux[a]) * m1 / (m1 - m2)
            break
    pos = ux[ux > 0]
    if not (math.isfinite(xhalf) and xhalf > 0):
        xhalf_pos = float(np.median(pos)) if len(pos) else 1.0
    else:
        xhalf_pos = float(xhalf)
    if not math.isfinite(xhalf):
        xhalf = float(np.median(ux))
    xrange_ = float(ux[-1] - ux[0]) or 1.0
    return dict(ux=ux, means=means, xmin=float(ux[0]), xmax=float(ux[-1]), xrange=xrange_,
                ylow=float(ylow), yhigh=float(yhigh), ymin=float(means.min()), ymax=float(means.max()),
                xhalf=float(xhalf), xhalf_pos=xhalf_pos, minpos=float(pos[0]) if len(pos) else 1.0)


def _loglinear(xv, yv):
    if len(xv) < 2 or len(np.unique(xv)) < 2:
        return None
    return np.polyfit(xv, yv, 1)


def _saturation(s):
    """Baseline, amplitude and half-max x for saturating curves through both ends."""
    kd = s['xhalf_pos']
    rise = s['yhigh'] - s['ylow']
    amp = rise * (s['xmax'] + kd) / s['xmax'] if s['xmax'] > 0 else rise
    return s['ylow'], amp, kd


def _peak(s, width_factor):
    ux, means = s['ux'], s['means']
    med = float(np.median(means))
    up = (s['ymax'] - med) >= (med - s['ymin'])
    y0 = s['ymin'] if up else s['ymax']
    idx = int(np.argmax(means) if up else np.argmin(means))
    amp = means[idx] - y0
    above = ux[np.abs(means - y0) >= abs(amp) / 2]
    width = float(above[-1] - above[0]) if len(above) > 1 else s['xrange'] / 3
    return y0, amp, float(ux[idx]), max(width * width_factor, s['xrange'] / 50)


def _oscillation(x, y, s):
    from scipy.signal import lombscargle
    y0 = float(np.mean(y))
    nu = max(len(s['ux']), 4)
    freqs = np.linspace(0.5 / s['xrange'], 0.5 * nu / s['xrange'], 400)
    power = lombscargle(x, y - y0, 2 * np.pi * freqs)
    f = float(freqs[int(np.argmax(power))])
    design = np.column_stack([np.sin(2 * np.pi * f * x), np.cos(2 * np.pi * f * x), np.ones_like(x)])
    (a, b, c), *_ = np.linalg.lstsq(design, y, rcond=None)
    return float(c), float(math.hypot(a, b)), f, float(math.atan2(b, a))


def _rules(model_name, x, y, cur):
    s = _summary(x, y)
    lo, hi, xr = s['ylow'], s['yhigh'], s['xrange']

    def poly(deg):
        coeffs = np.polyfit(x, y, deg)[::-1]
        return {f"A{i}": float(c) for i, c in enumerate(coeffs)}

    if model_name == "Linear Regression":
        return poly(1)
    if model_name == "Quadratic":
        return poly(2)
    if model_name == "Cubic":
        return poly(3)
    if model_name == "Power Law":
        m = (x > 0) & (y > 0)
        fit = _loglinear(np.log(x[m]), np.log(y[m]))
        return {"A": math.exp(fit[1]), "b": fit[0]} if fit is not None else {}
    if model_name == "Exponential":
        sign = 1 if np.all(y > 0) else -1 if np.all(y < 0) else 0
        fit = _loglinear(x, np.log(sign * y)) if sign else None
        return {"A": sign * math.exp(fit[1]), "k": fit[0]} if fit is not None else {"A": float(np.mean(y)), "k": 0.0}
    if model_name == "Michaelis-Menten":
        _, amp, kd = _saturation(s)
        return {"Vmax": lo + amp, "Km": kd}
    if model_name == "Substrate Inhibition":
        return {"Vmax": 1.5 * s['ymax'], "Km": s['xhalf_pos'], "Ki": 2 * s['xmax'] if s['xmax'] > 0 else cur.get("Ki")}
    if model_name == "Sigmoidal Growth":
        rising = hi >= lo
        return {"A": hi if rising else lo, "k": (8 if rising else -8) / xr, "x0": s['xhalf']}
    if model_name == "Gompertz Growth":
        b = math.log(hi / lo) if lo > 0 and hi > lo else 2.0
        return {"A": hi, "b": b, "k": 3 / xr}
    if model_name == "Four-Parameter Logistic":
        return {"A": lo, "B": 1.0, "C": s['xhalf_pos'], "D": hi}
    if model_name == "Five-Parameter Logistic":
        return {"A": lo, "B": 1.0, "C": s['xhalf_pos'], "D": hi, "E": 1.0}
    if model_name == "Biphasic Dose Response":
        lx = math.log10(s['xhalf_pos'])
        return {"ymin": lo, "ymax1": lo + (hi - lo) / 2, "ymax2": hi, "logEC50_1": lx - 0.5,
                "logEC50_2": lx + 0.5, "nH1": 1.0, "nH2": 1.0}
    if model_name in ("Binding Isotherm", "Hill Binding"):
        base, amp, kd = _saturation(s)
        return {"A0": base, "A1": amp, "KD": kd, "n": 1.0}
    if model_name == "Competitive Inhibition":
        _, amp, kd = _saturation(s)
        factor = 1 + cur.get("I", 0) / cur["Ki"] if cur.get("Ki") else 1
        return {"Vmax": lo + amp, "Km": kd / factor}
    if model_name == "Non-competitive Inhibition":
        _, amp, kd = _saturation(s)
        factor = 1 + cur.get("I", 0) / cur["Ki"] if cur.get("Ki") else 1
        return {"Vmax": (lo + amp) * factor, "Km": kd}
    if model_name == "Hormesis (U-shaped)":
        return {"ymin": lo, "ymax": hi, "EC50": s['xhalf_pos'], "slope": 1.0,
                "stim": 0.3 * abs(hi - lo), "stimEC50": s['minpos']}
    if model_name == "EC50 with Variable Slope":
        return {"bottom": lo, "top": hi, "EC50": s['xhalf_pos'], "hillSlope": 1.0}
    if model_name == "Weibull Survival":
        m = (x > 0) & (y > 0) & (y < 1)
        fit = _loglinear(np.log(x[m]), np.log(-np.log(y[m])))
        if fit is not None and fit[0] > 0:
            return {"shape": fit[0], "scale": math.exp(-fit[1] / fit[0])}
        return {"shape": 1.0, "scale": s['xhalf_pos']}
    if model_name == "Exponential Survival":
        m = (x > 0) & (y > 0)
        return {"lambda": float(-np.sum(x[m] * np.log(y[m])) / np.sum(x[m] ** 2))} if m.any() else {}
    if model_name == "Log-logistic Survival":
        m = (x > 0) & (y > 0) & (y < 1)
        fit = _loglinear(np.log(x[m]), np.log(1 / y[m] - 1))
        if fit is not None and fit[0] > 0:
            return {"beta": fit[0], "alpha": math.exp(-fit[1] / fit[0])}
        return {"beta": 1.0, "alpha": s['xhalf_pos']}
    if model_name == "Gaussian":
        y0, amp, mu, w = _peak(s, 1 / 2.355)
        return {"y0": y0, "A": amp, "mu": mu, "sigma": w}
    if model_name == "Lorentzian":
        y0, amp, mu, w = _peak(s, 0.5)
        return {"y0": y0, "A": amp, "x0": mu, "gamma": w}
    if model_name == "Boltzmann Sigmoid":
        return {"A1": lo, "A2": hi, "x0": s['xhalf'], "dx": xr / 10}
    if model_name in ("Sine Wave", "Damped Oscillation"):
        y0, amp, f, phi = _oscillation(x, y, s)
        return {"y0": y0, "A": amp, "f": f, "phi": phi, "lambda": 1 / xr}
    if model_name in ("Single Exponential", "Double Exponential", "Triple Exponential"):
        k = math.log(2) / (s['xhalf'] - s['xmin']) if s['xhalf'] > s['xmin'] else 3 / xr
        parts = {"Single Exponential": [1.0], "Double Exponential": [1.0, 5.0],
                 "Triple Exponential": [1.0, 5.0, 0.2]}[model_name]
        out = {"A0": hi}
        for i, mult in enumerate(parts, start=1):
            out[f"k{i}"] = k * mult
            out[f"A{i}"] = (lo - hi) / len(parts) * math.exp(min(k * mult * s['xmin'], 50))
        return out
    return None


def _search(model_func, x, y, current, fixed, n_random=80, seed=0):
    """Generic initial values for user-defined models: screen random starts on a log scale."""
    rng = np.random.default_rng(seed)
    base = np.array([c if c != 0 else 1.0 for c in current], dtype=float)
    cands = [np.asarray(current, dtype=float)]
    for _ in range(n_random):
        c = base * 10 ** rng.uniform(-2, 2, len(base))
        c[np.asarray(fixed, dtype=bool)] = np.asarray(current, dtype=float)[np.asarray(fixed, dtype=bool)]
        cands.append(c)
    scored = []
    for c in cands:
        ss = float(np.sum((y - _safe_eval(model_func, x, c)) ** 2))
        if math.isfinite(ss):
            scored.append((ss, c))
    scored.sort(key=lambda t: t[0])
    return [c for _, c in scored[:3]] or [np.asarray(current, dtype=float)]


def estimate_initial_values(model_name, param_names, x, y, current, model_func=None, fixed=None):
    """Return (values, source) with data-derived starting values.

    ``source`` is 'rules' for built-in models and 'search' for user-defined
    models (random-start screening).  Fixed parameters keep their current value.
    """
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    fixed = list(fixed) if fixed is not None else [False] * len(param_names)
    cur = dict(zip(param_names, current))
    rules = None
    if len(x) >= 2:
        try:
            with np.errstate(all='ignore'):
                rules = _rules(model_name, x, y, cur)
        except Exception:
            rules = None
    if rules is not None and any(p in rules for p in param_names):
        values = []
        for name, c, f in zip(param_names, current, fixed):
            v = rules.get(name, c)
            values.append(float(c) if f or v is None or not math.isfinite(v) else float(v))
        return values, 'rules'
    if model_func is not None and len(x) >= 2:
        best = _search(model_func, x, y, current, fixed)[0]
        return [float(v) for v in best], 'search'
    return [float(c) for c in current], 'none'


def start_candidates(model_name, param_names, x, y, entries, fixed, model_func):
    """Starting vectors to try in fit_model: the user's entries and the data-derived
    estimate (fixed parameters always keep the entered value)."""
    est, source = estimate_initial_values(model_name, param_names, x, y, entries, model_func, fixed)
    starts = [list(entries), est]
    if source != 'rules':
        starts += _search(model_func, x, y, entries, fixed)
    return starts
