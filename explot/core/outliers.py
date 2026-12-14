"""Finding outliers in a set of replicate values: Grubbs' test and the ROUT method.

Both only *suggest* values; the user looks at them and excludes them (they stay in the data table).

Grubbs' test (two-sided): G = max |x - mean| / SD (mean and SD of all values, the suspect included);
the critical value is  (N - 1)/sqrt(N) * sqrt(t² / (N - 2 + t²))  with t the upper α/(2N) point of
Student's t with N - 2 degrees of freedom.  Iterative: after an outlier is found it is removed and
the rest is tested again (prone to masking: a second outlier can hide the first).

ROUT (Motulsky & Brown, BMC Bioinformatics 2006; GraphPad Prism's default): a robust fit that assumes
Lorentzian (t with df = 1) scatter, here of the model Y = M (a robust mean); the robust standard
deviation of the residuals (RSDR, the 68.27th percentile of |residual|, corrected for the one fitted
parameter); |residual| / RSDR compared with a t distribution (df = N - 1); the false discovery rate
procedure of Benjamini & Hochberg with Q decides which of the largest residuals (at most 30 % of the
values) are outliers.  ExPlot follows the published description; it was not compared value by
value with Prism.
"""

import math

import numpy as np
from scipy import optimize
from scipy import stats as sstats

METHODS = ["ROUT", "Grubbs (iterative)", "Grubbs (most extreme only)"]


def _clean(values):
    v = np.asarray(values, dtype=float)
    idx = np.flatnonzero(np.isfinite(v))
    return v[idx], idx


def grubbs_critical(n, alpha=0.05):
    """Two-sided critical G for n values."""
    if n < 3:
        return math.inf
    t = sstats.t.ppf(1 - alpha / (2 * n), n - 2)
    return (n - 1) / math.sqrt(n) * math.sqrt(t * t / (n - 2 + t * t))


def grubbs_p(g, n):
    """Two-sided P value of the largest G among n values (Bonferroni bound, as the critical value)."""
    if n < 3 or not np.isfinite(g):
        return 1.0
    u = g * g * n * (n - 2) / ((n - 1) ** 2 - n * g * g) if (n - 1) ** 2 > n * g * g else math.inf
    if not np.isfinite(u) or u < 0:
        return 0.0
    t = math.sqrt(u)
    return min(1.0, 2 * n * sstats.t.sf(t, n - 2))


def grubbs(values, alpha=0.05, iterative=True):
    """[(position in values, G, P)] of the outliers, most extreme first."""
    v, idx = _clean(values)
    out = []
    while len(v) >= 3:
        sd = v.std(ddof=1)
        if not sd > 0:
            break
        dev = np.abs(v - v.mean())
        i = int(np.argmax(dev))
        g = dev[i] / sd
        if g <= grubbs_critical(len(v), alpha):
            break
        out.append((int(idx[i]), float(g), float(grubbs_p(g, len(v)))))
        v, idx = np.delete(v, i), np.delete(idx, i)
        if not iterative:
            break
    return out


def _rsdr(res, k=1):
    n = len(res)
    if n <= k:
        return math.nan
    return float(np.percentile(np.abs(res), 68.27) * n / (n - k))


def robust_mean(v):
    """The robust fit of Y = M with Lorentzian scatter: (M, RSDR)."""
    m = float(np.median(v))
    s = _rsdr(v - m)
    if not s > 0:
        return m, s
    for _ in range(50):
        f = lambda mm, s=s: float(np.sum(np.log1p(((v - mm) / s) ** 2)))     # noqa: E731
        lo, hi = float(v.min()), float(v.max())
        r = optimize.minimize_scalar(f, bounds=(lo, hi), method="bounded", options={"xatol": 1e-12 * (hi - lo + 1)})
        new_m = float(r.x)
        new_s = _rsdr(v - new_m)
        done = abs(new_m - m) <= 1e-10 * (abs(m) + s) and abs(new_s - s) <= 1e-10 * s
        m, s = new_m, new_s
        if done or not s > 0:
            break
    return m, s


def rout(values, q=0.01):
    """[(position in values, |residual| / RSDR, P)] of the outliers, most extreme first."""
    v, idx = _clean(values)
    n = len(v)
    if n < 3:
        return []
    m, s = robust_mean(v)
    if not s > 0:
        return []
    t = np.abs(v - m) / s
    p = 2 * sstats.t.sf(t, n - 1)
    order = np.argsort(p, kind="stable")          # largest residual first
    most = max(1, int(math.floor(0.3 * n)))       # at most 30 % of the values
    k = 0
    for rank in range(1, most + 1):              # Benjamini-Hochberg step-up among the candidates
        if p[order[rank - 1]] <= q * rank / n:
            k = rank
    return [(int(idx[order[j]]), float(t[order[j]]), float(p[order[j]])) for j in range(k)]


def find(values, method="ROUT", level=None):
    """Outliers of one set of replicates by ``method`` (``level``: Q for ROUT, alpha for Grubbs)."""
    if method == "ROUT":
        return rout(values, 0.01 if level is None else level)
    return grubbs(values, 0.05 if level is None else level, iterative=method.startswith("Grubbs (iter"))
