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

import keyword
import math
import re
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
# Model formulas
# ----------------------------------------------------------------------------

_FORMULA_LINE = re.compile(r'^\s*y\s*=(?!=)\s*(.+?)\s*$')


def formula_rhs(formula):
    """Right-hand side of the first ``y = ...`` line of a model formula, or ''.

    Accepts any spacing around ``=`` (``y=A*x``, ``y = A*x``); comment lines are skipped.
    """
    for line in str(formula or "").split('\n'):
        if line.lstrip().startswith('#'):
            continue
        m = _FORMULA_LINE.match(line)
        if m:
            return m.group(1)
    return ""


def _safe_identifier(name, taken):
    """A valid Python argument name for parameter ``name`` (e.g. 'lambda' -> 'lambda_')."""
    if name.isidentifier() and not keyword.iskeyword(name) and name != 'x':
        return name
    base = re.sub(r'\W', '_', name) or 'p'
    if base[0].isdigit():
        base = '_' + base
    cand = base + '_'
    while keyword.iskeyword(cand) or cand in taken:
        cand += '_'
    return cand


def _formula_functions():
    """Functions and constants a model formula may use (all vectorised over x)."""
    from scipy import special
    funcs = {name: getattr(np, name) for name in (
        'exp', 'expm1', 'log', 'log10', 'log2', 'log1p', 'sqrt', 'cbrt', 'abs', 'sign',
        'sin', 'cos', 'tan', 'arcsin', 'arccos', 'arctan', 'arctan2', 'sinh', 'cosh', 'tanh',
        'arcsinh', 'arccosh', 'arctanh', 'power', 'maximum', 'minimum', 'where', 'heaviside',
        'floor', 'ceil', 'clip', 'hypot', 'deg2rad', 'rad2deg')}
    funcs.update(asin=np.arcsin, acos=np.arccos, atan=np.arctan, atan2=np.arctan2,
                 asinh=np.arcsinh, acosh=np.arccosh, atanh=np.arctanh, fabs=np.abs, pow=np.power,
                 radians=np.deg2rad, degrees=np.rad2deg, max=np.maximum, min=np.minimum,
                 erf=special.erf, erfc=special.erfc, gamma=special.gamma, gammaln=special.gammaln,
                 ndtr=special.ndtr)
    consts = {'pi': math.pi, 'e': math.e, 'inf': math.inf}
    return funcs, consts


_ALLOWED_NODES = (
    'Expression', 'BinOp', 'UnaryOp', 'Compare', 'IfExp', 'Call', 'Name', 'Load', 'Constant',
    'Attribute', 'Add', 'Sub', 'Mult', 'Div', 'FloorDiv', 'Mod', 'Pow', 'USub', 'UAdd',
    'BitAnd', 'BitOr', 'Invert', 'Lt', 'LtE', 'Gt', 'GtE', 'Eq', 'NotEq',
)


def _check_formula(tree, names, funcs, consts):
    """Allow only arithmetic on numbers, x, parameters and whitelisted math functions."""
    import ast
    for node in ast.walk(tree):
        kind = type(node).__name__
        if kind not in _ALLOWED_NODES:
            raise ValueError(f"'{kind}' is not allowed in a formula (use arithmetic and math functions only)")
        if isinstance(node, ast.Constant) and not isinstance(node.value, (int, float)):
            raise ValueError("only numbers are allowed as constants in a formula")
        if isinstance(node, ast.Attribute):
            # np.exp / numpy.exp / math.exp are accepted as plain exp
            if not (isinstance(node.value, ast.Name) and node.value.id in ('np', 'numpy', 'math')
                    and node.attr in funcs):
                raise ValueError(f"unknown function '{ast.unparse(node)}'")
        if isinstance(node, ast.Call):
            fn = node.func
            fname = fn.attr if isinstance(fn, ast.Attribute) else fn.id if isinstance(fn, ast.Name) else None
            if fname not in funcs or node.keywords:
                raise ValueError(f"unknown function '{ast.unparse(fn)}'")
            if isinstance(fn, ast.Name) and fn.id in names:
                raise ValueError(f"'{fn.id}' is a parameter, so it cannot also be used as a function")
        if isinstance(node, ast.Name) and node.id not in ('np', 'numpy', 'math'):
            if node.id not in names and node.id not in funcs and node.id not in consts:
                raise ValueError(f"unknown name '{node.id}' (not a parameter, x or a math function)")


def build_model_function(formula, param_names):
    """Compile ``model_func(x, *params)`` from a formula's ``y = ...`` line.

    Only arithmetic, ``x``, the parameters, numbers and common math functions
    (exp, log, log10, sqrt, sin, erf, ...) are accepted, so a formula from a
    shared project file cannot run arbitrary code.  Parameter names that are not
    valid Python names (reserved words such as ``lambda``) are renamed
    internally; callers still pass values positionally in ``param_names`` order.
    Raises ValueError for an unusable formula.
    """
    import ast
    import types
    rhs = formula_rhs(formula)
    if not rhs:
        raise ValueError("the formula needs a line of the form 'y = ...'")
    names = list(param_names)
    taken = set(names)
    args = []
    for name in names:
        safe = _safe_identifier(name, taken)
        taken.add(safe)
        if safe != name:
            rhs = re.sub(rf'(?<![\w.]){re.escape(name)}(?!\w)', safe, rhs)
        args.append(safe)
    if len(set(args)) != len(args):
        raise ValueError("parameter names must be unique")
    funcs, consts = _formula_functions()
    # A parameter may share a name with a function or constant (e.g. 'gamma', 'e'): the parameter wins
    try:
        tree = ast.parse(rhs, mode='eval')
    except SyntaxError as e:
        raise ValueError(f"invalid formula: {e.msg}") from None
    _check_formula(tree, set(args) | {'x'}, funcs, consts)
    module = types.SimpleNamespace(**funcs)
    env = {'__builtins__': {}, **funcs, **consts, 'np': module, 'numpy': module, 'math': module}
    code = compile(tree, "<model formula>", "eval")

    def model_func(x, *params):
        if len(params) != len(args):
            raise TypeError(f"model expects {len(args)} parameters, got {len(params)}")
        local = dict(zip(args, params))
        local['x'] = x
        return eval(code, env, local)  # noqa: S307 - the expression was validated above

    return model_func


# ----------------------------------------------------------------------------
# Built-in model library updates
# ----------------------------------------------------------------------------

# Fingerprints of every built-in model definition ever shipped, including the
# current ones (tests/test_explot_fitting.py checks this; add new ones when a
# built-in model changes).  A user's copy that matches one of these
# was never edited, so it can be replaced when the built-in model is corrected.
LEGACY_DEFAULT_FINGERPRINTS = {
    'Base-10 Exponential Decay': {'3f90794c84a9f85c'},
    'Binding Isotherm': {'ba598563f9a54aad'},
    'Biphasic Dose Response': {'4e34103e3eb15e9d', '9f6c18dc4f5b29ed'},
    'Boltzmann Sigmoid': {'c8de6a336465aff1'},
    'Combination Index': {'0c5b388fddfdd094'},
    'Competitive Inhibition': {'25baafb4e4d100f4', 'ec0bc528b4663fc4'},
    'Cubic': {'25a2eba7b8a1d136'},
    'Damped Oscillation': {'d5237db7c51eb627'},
    'Double Exponential': {'e0224ca932ac2b30'},
    'Drug Interaction (Greco)': {'cdfe7078333060b3'},
    'EC50 with Variable Slope': {'064d814fab9cdc45'},
    'Exponential': {'9b5fae70e09aeba5'},
    'Exponential Survival': {'9732c2ffda50cbd1'},
    'Five-Parameter Logistic': {'5e7e26c43b819384'},
    'Four-Parameter Logistic': {'99ad03e8322ead85', 'b6d81f4d2ddff00f'},
    'Gaussian': {'c2372d85679d82b9'},
    'Gompertz Growth': {'562ff98d8bfb459f', 'f8ee414ad2d1369f'},
    'Gompertz-Makeham': {'c4f3cb7ab129907e'},
    'Hill Binding': {'64d705dcc38b532b'},
    'Hormesis (Brain-Cousens)': {'75a4bc99396a767c'},
    'Hormesis (U-shaped)': {'278f6b047595068e'},
    'Isobologram': {'2add87e45fec8fba', 'ad5fe0e35a8fc04c'},
    'Linear Regression': {'87e9f5056d8e6a51'},
    'Log-logistic Survival': {'2cfe7e55aa869736', 'b83c8b5f8a56005e'},
    'Lorentzian': {'dac63505f7d4f225'},
    'Michaelis-Menten': {'c38c217c8a68a412'},
    'Non-competitive Inhibition': {'63ba41baf245cf4e', 'afb02fe1ee36cf15'},
    'Power Law': {'0bb1c01350e1f33b'},
    'Quadratic': {'1830818652e8c3ce'},
    'Sigmoidal Growth': {'0c9b78a2582180b1'},
    'Sine Wave': {'785b3e3367c696d1'},
    'Single Exponential': {'8c0fae1f3a113fe1'},
    'Substrate Inhibition': {'a2593acc4ce72920'},
    'Triple Exponential': {'3d2a588c65c76f56'},
    'Weibull Survival': {'ae327f4b62c53233'},
}


def model_fingerprint(info):
    """Short hash of a model definition (tuples and JSON lists hash the same)."""
    import hashlib
    import json
    canon = json.dumps(json.loads(json.dumps(info)), sort_keys=True, ensure_ascii=False)
    return hashlib.sha256(canon.encode("utf-8")).hexdigest()[:16]


def upgrade_models(user_models, defaults, seen_defaults=None):
    """Bring a user's saved model library up to date with the built-in models.

    * An unedited copy of an old built-in model is replaced by the current one,
      or removed if that built-in model no longer exists (it was replaced under
      a new name).  Edited copies and the user's own models are never touched.
    * Built-in models the user has not seen yet are added.  ``seen_defaults`` is
      the set of built-in names known at the last start; a built-in the user
      deleted on purpose is therefore not added back.  ``None`` (no record yet)
      adds every missing built-in model.

    Returns (models, changes) where changes is a list of short descriptions.
    """
    models = dict(user_models)
    changes = []
    current = {name: model_fingerprint(info) for name, info in defaults.items()}
    for name in list(models):
        fp = model_fingerprint(models[name])
        if fp not in LEGACY_DEFAULT_FINGERPRINTS.get(name, ()):
            continue
        if name in defaults:
            if fp != current[name]:
                models[name] = defaults[name]
                changes.append(f"updated '{name}'")
        else:
            del models[name]
            changes.append(f"removed outdated '{name}'")
    for name, info in defaults.items():
        if name not in models and (seen_defaults is None or name not in seen_defaults):
            models[name] = info
            changes.append(f"added '{name}'")
    return models, changes


# ----------------------------------------------------------------------------
# Fitting
# ----------------------------------------------------------------------------

# parameters that are positive by nature: their CI is computed on the log scale (see FitResult.param_ci)
POSITIVE_PARAMS = {"EC50", "EC50_A", "EC50_B", "IC50", "ED", "ED50", "Km", "Ki", "KD", "Kd"}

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
    weighting: str = ""          # "", "1/Y²…" or "1/Y …": the scatter grows with the curve (prediction band)

    @property
    def perr(self):
        return np.sqrt(np.clip(np.diag(self.pcov), 0, None))

    @property
    def sy_x(self):
        return math.sqrt(self.ss / self.dof) if self.dof > 0 else float('nan')

    def positive_params(self):
        """Indices of parameters that can only be positive (concentrations, constants): their CI is computed
        on the log scale and back-transformed, so it is asymmetric and never reaches 0 (as Prism's EC50)."""
        names = list(self.param_names)
        out = [i for i, n in enumerate(names) if n in POSITIVE_PARAMS]
        if names[:4] == ["A", "B", "C", "D"] and len(names) in (4, 5):      # 4PL / 5PL: C is the EC50
            out.append(2)
        return out

    def param_ci(self, level=0.95):
        t = stats.t.ppf((1 + level) / 2, self.dof)
        lo, hi = self.popt - t * self.perr, self.popt + t * self.perr
        for i in self.positive_params():
            v, se = self.popt[i], self.perr[i]
            if v > 0 and np.isfinite(se) and not self.fixed[i]:
                z = t * se / v                      # delta method: SE(ln v) = SE(v) / v
                if z > 700:                         # unbounded: the data do not determine the parameter
                    lo[i], hi[i] = 0.0, float("inf")
                else:
                    f = math.exp(z)
                    lo[i], hi[i] = v / f, v * f
        return lo, hi


def _expand(free_vals, p_template, free_idx):
    p = p_template.copy()
    p[free_idx] = free_vals
    return p


def _safe_eval(model_func, x, params):
    with np.errstate(all='ignore'):
        y = model_func(x, *params)
    return np.broadcast_to(np.asarray(y, dtype=float), np.shape(x))


def fit_model(model_func, x, y, starts, fixed, param_names=None, lower=None, upper=None, sigma=None):
    """Fit ``model_func(x, *params)`` to data.

    ``starts`` is a list of full parameter vectors to try as initial values
    (fixed parameters take their value from the first start).  The fit with
    a finite covariance and the smallest sum of squares wins.
    ``lower`` / ``upper``: limits of each parameter (None or ±inf: none).
    ``sigma``: relative scatter of each point (weighting 1/sigma²); sums of squares and R² are then weighted.
    """
    x = np.asarray(x, dtype=float)
    y = np.asarray(y, dtype=float)
    fixed = [bool(f) for f in fixed]
    k = len(fixed)
    param_names = list(param_names) if param_names else [f"p{i}" for i in range(k)]
    free_idx = np.array([i for i in range(k) if not fixed[i]], dtype=int)
    template = np.asarray(starts[0], dtype=float).copy()
    lo_all = np.array([-np.inf if v is None else float(v) for v in (lower or [None] * k)])
    hi_all = np.array([np.inf if v is None else float(v) for v in (upper or [None] * k)])
    lo_free, hi_free = lo_all[free_idx] if k else lo_all, hi_all[free_idx] if k else hi_all
    limited = bool(np.any(np.isfinite(lo_free)) or np.any(np.isfinite(hi_free)))
    if np.any(lo_free >= hi_free):
        raise ValueError("A parameter's minimum must be below its maximum.")
    sig = None if sigma is None else np.asarray(sigma, dtype=float)
    if sig is not None and (sig.shape != x.shape or not np.all(np.isfinite(sig)) or np.any(sig <= 0)):
        raise ValueError("Weighting needs Y values that are not zero (1/Y² or 1/Y).")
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
            if limited:      # a start inside the limits (a little away from them)
                span = np.where(np.isfinite(hi_free - lo_free), (hi_free - lo_free) * 1e-6, 1e-6)
                p0 = np.clip(p0, lo_free + np.where(np.isfinite(lo_free), span, 0),
                             hi_free - np.where(np.isfinite(hi_free), span, 0))
            key = tuple(np.round(p0, 12))
            if key in seen:
                continue
            seen.add(key)
            try:
                with warnings.catch_warnings(), np.errstate(all='ignore'):
                    warnings.simplefilter("ignore")
                    kw = {"sigma": sig, "absolute_sigma": False} if sig is not None else {}
                    if limited:
                        popt, pcov = curve_fit(wrapped, x, y, p0=p0, bounds=(lo_free, hi_free), max_nfev=20000,
                                               **kw)
                    else:
                        popt, pcov = curve_fit(wrapped, x, y, p0=p0, maxfev=20000, **kw)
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
    wts = np.ones_like(y) if sig is None else 1.0 / sig ** 2
    for popt_full, full_cov, cov_ok in candidates:
        resid = y - _safe_eval(model_func, x, popt_full)
        ss = float(np.sum(wts * resid ** 2))
        if not math.isfinite(ss):
            continue
        rank = (not cov_ok, ss)
        if best is None or rank < best[0]:
            best = (rank, popt_full, full_cov, cov_ok, ss)
    if best is None:
        raise RuntimeError("The fit did not converge. Try other starting values or fix a parameter.")

    _, popt_full, full_cov, cov_ok, ss = best
    ym = float(np.sum(wts * y) / np.sum(wts))
    ss_tot = float(np.sum(wts * (y - ym) ** 2))
    r2 = 1 - ss / ss_tot if ss_tot > 0 else float('nan')
    if not cov_ok:
        full_cov = np.where(np.isfinite(full_cov), full_cov, 0.0)
    result = FitResult(param_names, popt_full, full_cov, fixed, n, dof, ss, r2, cov_ok)
    result.notes = _diagnose(result, free_idx)
    if limited:
        at = [param_names[i] for j, i in enumerate(free_idx)
              if np.isclose(popt_full[i], lo_free[j]) or np.isclose(popt_full[i], hi_free[j])]
        if at:
            result.notes.append(f"{', '.join(at)} ended at {'its' if len(at) == 1 else 'their'} limit: the data "
                                "would rather go beyond it; its standard error and CI are not reliable.")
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
        notes.append(f"SE larger than the value: {', '.join(poor)}. Expected when a parameter is close to "
                     "zero (e.g. a baseline near 0); otherwise the data do not define it well.")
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
        scale = 1.0
        if res.weighting.startswith("1/Y²"):
            scale = y ** 2
        elif res.weighting.startswith("1/Y "):
            scale = np.abs(y)
        c = c + res.ss / res.dof * scale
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
        return {"bottom": lo, "top": hi, "frac": 0.5, "logEC50_1": lx - 1.0,
                "logEC50_2": lx + 1.0, "nH1": 1.0, "nH2": 1.0}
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
    if model_name == "Hormesis (Brain-Cousens)":
        # top = control level (lowest doses), bottom = high-dose level, f from the low-dose bump
        bump = max(s['ymax'] - lo, 0.0) if hi < lo else max(lo - s['ymin'], 0.0)
        return {"slope": 1.0 if hi < lo else -1.0, "bottom": hi, "top": lo, "ED": s['xhalf_pos'],
                "f": (bump if hi < lo else -bump) / s['xhalf_pos']}
    if model_name == "Isobologram":
        return {"EC50_A": 1.05 * s['xmax'] if s['xmax'] > 0 else cur.get("EC50_A"),
                "EC50_B": 1.05 * s['ymax'] if s['ymax'] > 0 else cur.get("EC50_B"), "alpha": 0.0}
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
    if model_name == "Base-10 Exponential Decay":
        # linear in A0, A1: ordinary least squares gives the exact solution
        design = np.column_stack([np.ones_like(x), 10.0 ** (-x)])
        ok = np.all(np.isfinite(design), axis=1)
        if ok.sum() >= 2:
            (a0, a1), *_ = np.linalg.lstsq(design[ok], y[ok], rcond=None)
            return {"A0": float(a0), "A1": float(a1)}
        return {}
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
