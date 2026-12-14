"""Area under the curve (trapezoid rule) of XY data: of each group's mean curve and of each subject.

Typical uses: glucose or insulin tolerance tests, drug levels over time, growth curves.  The AUC of each
subject (animal, donor) is one value per subject, so groups can then be compared with the usual tests
(a new sheet with the values is made for that).

Baseline: Y = 0, a fixed Y, or the first Y of each curve (the incremental AUC of tolerance tests).
Areas below the baseline count negative in the net area and are also given apart.
Standard error of a mean curve's AUC: the trapezoid weights applied to the SEM at each X, the values at
different X taken as independent (Gagnon & Peterson 1998, J Pharmacokinet Biopharm 26:87); this does
not hold for repeated measures of the same subjects, where the AUC per subject is the right analysis.
"""

import math

import numpy as np
import pandas as pd
from scipy import stats as sstats

BASELINES = ["Y = 0", "First Y of each curve", "Fixed Y value"]


def trapezoid_weights(x):
    """w such that sum(w * y) is the trapezoid area over sorted x."""
    x = np.asarray(x, float)
    n = len(x)
    w = np.zeros(n)
    if n < 2:
        return w
    d = np.diff(x)
    w[:-1] += d / 2
    w[1:] += d / 2
    return w


def areas(x, y, base=0.0):
    """(net area, area above, area below the baseline) of the curve through (x, y), x sorted."""
    x, y = np.asarray(x, float), np.asarray(y, float) - base
    pos = neg = 0.0
    for x0, x1, y0, y1 in zip(x[:-1], x[1:], y[:-1], y[1:]):
        dx = x1 - x0
        if y0 >= 0 and y1 >= 0:
            pos += dx * (y0 + y1) / 2
        elif y0 <= 0 and y1 <= 0:
            neg += dx * (y0 + y1) / 2
        else:                                   # crosses the baseline: split at the crossing
            xc = dx * abs(y0) / (abs(y0) + abs(y1))
            a0, a1 = xc * y0 / 2, (dx - xc) * y1 / 2
            pos += max(a0, 0) + max(a1, 0)
            neg += min(a0, 0) + min(a1, 0)
    return pos + neg, pos, neg


def _base(y, mode, value):
    if mode == "First Y of each curve":
        return float(y[0])
    if mode == "Fixed Y value":
        return float(value)
    return 0.0


def curve_auc(xv, yv, mode="Y = 0", value=0.0):
    order = np.argsort(xv, kind="stable")
    xv, yv = np.asarray(xv, float)[order], np.asarray(yv, float)[order]
    b = _base(yv, mode, value)
    return areas(xv, yv, b) + (b,)


def mean_curves(data, x, value, hue, mode="Y = 0", base_value=0.0, level=0.95):
    """One row per group: the AUC of the mean curve, its SE and CI, area above / below, n points."""
    rows = []
    groups = list(pd.unique(data[hue].dropna())) if hue else [None]
    for g in groups:
        d = data if g is None else data[data[hue] == g]
        d = d[[x, value]].apply(pd.to_numeric, errors="coerce").dropna()
        if d.empty:
            continue
        s = d.groupby(x)[value].agg(["mean", "std", "count"]).sort_index()
        if len(s) < 2:
            continue
        net, pos, neg, b = curve_auc(s.index.to_numpy(), s["mean"].to_numpy(), mode, base_value)
        w = trapezoid_weights(s.index.to_numpy())
        sem = (s["std"] / np.sqrt(s["count"])).to_numpy()
        se = math.sqrt(float(np.nansum((w * sem) ** 2))) if np.all(s["count"] > 1) else math.nan
        # Welch–Satterthwaite df of the weighted sum of means (Prism adds up the df, Σ(n − 1), which is too
        # many when the points' variances differ: the CI then covers only about 93.5 % at n = 3–5)
        c = (w * sem) ** 2
        ok = (s["count"] > 1).to_numpy()
        den = float(np.sum(c[ok] ** 2 / (s["count"].to_numpy()[ok] - 1)))
        dof = float(np.sum(c[ok]) ** 2 / den) if den > 0 else float((s["count"] - 1).sum())
        if np.isfinite(se) and dof > 0:
            tq = sstats.t.ppf(1 - (1 - level) / 2, dof)
            lo, hi = net - tq * se, net + tq * se
        else:
            lo = hi = math.nan
        if mode == "First Y of each curve":       # the baseline is itself an estimate: no simple SE
            se = lo = hi = math.nan
        rows.append({"Group": "All" if g is None else g, "AUC": net, "SE": se, "CI low": lo, "CI high": hi,
                     "Above baseline": pos, "Below baseline": neg, "Baseline": b,
                     "X points": len(s), "X from": float(s.index.min()), "X to": float(s.index.max())})
    return pd.DataFrame(rows)


def per_subject(data, x, value, hue, subject, mode="Y = 0", base_value=0.0):
    """One row per subject (and group): its own AUC.  Subjects missing an X take the area over the X they have."""
    keys = ([hue] if hue else []) + [subject]
    rows = []
    for key, d in data.groupby(keys, sort=False, dropna=True):
        key = key if isinstance(key, tuple) else (key,)
        d = d[[x, value]].apply(pd.to_numeric, errors="coerce").dropna().groupby(x)[value].mean().sort_index()
        if len(d) < 2:
            continue
        net, pos, neg, b = curve_auc(d.index.to_numpy(), d.to_numpy(), mode, base_value)
        row = dict(zip(["Group", "Subject"] if hue else ["Subject"], key))
        row.update({"AUC": net, "Above baseline": pos, "Below baseline": neg, "Baseline": b, "X points": len(d)})
        rows.append(row)
    return pd.DataFrame(rows)
