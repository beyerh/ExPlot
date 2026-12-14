"""Kaplan–Meier survival curves: time until an event (death, onset, relapse, germination ...).

Data: one row per subject with the time, the event (1 = event happened, 0 = censored: still alive at
the end, lost or withdrawn) and optionally a group.  Without an event column every time is an event.
Statistics: Kaplan–Meier estimate with Greenwood standard errors and log-log confidence intervals,
median survival (Brookmeyer–Crowley interval), log-rank (Mantel–Cox) or Gehan–Breslow–Wilcoxon test,
Cox hazard ratio (Efron ties) for two groups, pairwise tests with Holm-Šídák correction.
"""

from dataclasses import dataclass

import numpy as np
import pandas as pd
from scipy import stats as sstats

from .common import holm, levels, stars, table

TESTS = ["Log-rank (Mantel-Cox)", "Gehan-Breslow-Wilcoxon"]


@dataclass
class Curve:
    name: str
    times: np.ndarray        # event times (steps)
    surv: np.ndarray         # S(t) after each step
    lo: np.ndarray
    hi: np.ndarray
    at_risk: np.ndarray      # n at risk just before each step
    events: np.ndarray
    censored_t: np.ndarray   # censoring times
    censored_s: np.ndarray   # S at the censoring times
    n: int
    n_events: int
    data_t: np.ndarray
    data_e: np.ndarray

    def s_at(self, t):
        i = int(np.searchsorted(self.times, t, side="right")) - 1
        return float(self.surv[i]) if i >= 0 else 1.0

    def n_at(self, t):
        return int((self.data_t >= t).sum())

    def median(self):
        """(median, lower, upper); None where not reached."""
        def first(arr):
            idx = np.nonzero(arr <= 0.5 + 1e-12)[0]
            return float(self.times[idx[0]]) if len(idx) else None
        return first(self.surv), first(self.lo), first(self.hi)


def km(name, t, e, level=0.95):
    t, e = np.asarray(t, float), np.asarray(e, int)
    order = np.argsort(t, kind="stable")
    t, e = t[order], e[order]
    ts = np.unique(t[e == 1])
    s, var_sum = 1.0, 0.0
    surv, lo, hi, nr, ev = [], [], [], [], []
    z = sstats.norm.ppf(0.5 + level / 2)
    for ti in ts:
        n = (t >= ti).sum()
        d = ((t == ti) & (e == 1)).sum()
        s *= 1 - d / n
        if n > d:
            var_sum += d / (n * (n - d))
        surv.append(s)
        nr.append(n)
        ev.append(d)
        if 0 < s < 1:
            se = np.sqrt(var_sum) / abs(np.log(s))          # log(-log S) scale
            a, b = np.log(-np.log(s)) + z * se, np.log(-np.log(s)) - z * se
            lo.append(np.exp(-np.exp(a)))
            hi.append(np.exp(-np.exp(b)))
        else:
            lo.append(s)
            hi.append(s)
    curve = Curve(name, ts, np.array(surv), np.array(lo), np.array(hi), np.array(nr), np.array(ev),
                  t[e == 0], np.array([]), len(t), int(e.sum()), t, e)
    curve.censored_s = np.array([curve.s_at(c) for c in curve.censored_t])
    return curve


def compare(groups, test=TESTS[0]):
    """Log-rank-type test for k groups: (chi2, df, p, O, E, V)."""
    allt = np.concatenate([g[0] for g in groups])
    alle = np.concatenate([g[1] for g in groups])
    ts = np.unique(allt[alle == 1])
    k = len(groups)
    O, E = np.zeros(k), np.zeros(k)
    V = np.zeros((k, k))
    for ti in ts:
        n_g = np.array([(g[0] >= ti).sum() for g in groups], float)
        d_g = np.array([((g[0] == ti) & (g[1] == 1)).sum() for g in groups], float)
        n, d = n_g.sum(), d_g.sum()
        if n < 2:
            continue
        w = n if test.startswith("Gehan") else 1.0
        O += w * d_g
        E += w * d * n_g / n
        f = w * w * d * (n - d) / (n * n * (n - 1))
        V += f * (np.diag(n_g * n) - np.outer(n_g, n_g))
    df = k - 1
    if k == 2 and not test.startswith("Gehan"):        # two groups: SciPy's log-rank test
        r = sstats.logrank(*[sstats.CensoredData.right_censored(np.asarray(g[0], float), np.asarray(g[1]) == 0)
                             for g in groups])
        return float(r.statistic) ** 2, df, float(r.pvalue), O, E, V
    diff = (O - E)[:-1]
    Vr = V[:-1, :-1]
    try:
        chi2 = float(diff @ np.linalg.solve(Vr, diff))
    except np.linalg.LinAlgError:
        chi2 = np.nan
    return chi2, df, float(sstats.chi2.sf(chi2, df)) if np.isfinite(chi2) else np.nan, O, E, V


def hazard_ratio(g_ref, g_other, level=0.95):
    """Hazard ratio of g_other vs g_ref with its Wald CI, from a Cox proportional-hazards model with the group
    as the only covariate (Efron's method for tied times, as R's coxph). The log-rank one-step estimate
    exp((O − E)/V) is biased away from HR = 1 (at HR 4 its CI covers only about 89 %); the Cox estimate is
    not. Returns NaN when one group has no events (the ratio is then 0 or infinite)."""
    t = np.r_[np.asarray(g_other[0], float), np.asarray(g_ref[0], float)]
    e = np.r_[np.asarray(g_other[1], float), np.asarray(g_ref[1], float)] == 1
    x = np.r_[np.ones(len(g_other[0])), np.zeros(len(g_ref[0]))]
    if not e[x == 1].any() or not e[x == 0].any():
        return np.nan, np.nan, np.nan
    times = np.unique(t[e])
    risk = [t >= ti for ti in times]
    died = [(t == ti) & e for ti in times]

    def score_info(b):
        w = np.exp(b * x)
        u, info = 0.0, 0.0
        for r, dd in zip(risk, died):
            d = dd.sum()
            s0, s1 = w[r].sum(), (w * x)[r].sum()
            s0d, s1d = w[dd].sum(), (w * x)[dd].sum()
            u += x[dd].sum()
            for l in range(d):
                a = l / d
                den, num = s0 - a * s0d, s1 - a * s1d
                u -= num / den
                info += num / den - (num / den) ** 2          # x² = x for a 0/1 covariate
        return u, info

    b = 0.0
    for _ in range(50):
        u, info = score_info(b)
        if info <= 0:
            return np.nan, np.nan, np.nan
        step = float(np.clip(u / info, -2, 2))
        b += step
        if abs(step) < 1e-10:
            break
    _, info = score_info(b)
    se = 1 / np.sqrt(info)
    z = sstats.norm.ppf(0.5 + level / 2)
    return float(np.exp(b)), float(np.exp(b - z * se)), float(np.exp(b + z * se))


def prepare(df, spec):
    from ..plotting import apply_categories
    if not spec.x or spec.x not in df.columns:
        raise ValueError("Choose the time column (X / time).")
    ev_col = next((c for c in spec.y if c in df.columns and c != spec.x), None)
    grp = spec.group if spec.group and spec.group in df.columns and spec.group not in (spec.x, ev_col) else None
    cols = [spec.x] + ([ev_col] if ev_col else []) + ([grp] if grp else [])
    d = df[cols].copy()
    d["_t"] = pd.to_numeric(d[spec.x], errors="coerce")
    if ev_col:
        raw = pd.to_numeric(d[ev_col], errors="coerce")
        bad = raw.notna() & ~raw.isin([0, 1])
        if bad.any():
            raise ValueError(f"The event column '{ev_col}' must hold 1 (event) or 0 (censored); found "
                             f"{sorted(raw[bad].unique().tolist())[:4]}.")
        d["_e"] = raw
    else:
        d["_e"] = 1
    d = d.dropna(subset=["_t", "_e"] + ([grp] if grp else []))
    if (d["_t"] < 0).any():
        raise ValueError("Times must not be negative.")
    if grp:
        d = apply_categories(d, grp, spec.categories.get("group"))
        names = levels(d[grp], spec.categories.get("group"))
    else:
        names = [None]
    if d.empty:
        raise ValueError("No subjects with a time and an event value.")
    groups = [(d.loc[d[grp] == g, "_t"].to_numpy(float) if grp else d["_t"].to_numpy(float),
               (d.loc[d[grp] == g, "_e"] if grp else d["_e"]).to_numpy(int)) for g in names]
    return groups, names, ev_col, grp


def draw(ax, df, spec):
    """Returns (group names, analysis text)."""
    from ..plotting import _legend, group_colors
    groups, names, ev_col, grp = prepare(df, spec)
    labels = [str(n) if n is not None else "All subjects" for n in names]
    colors = group_colors(spec, labels, grouped=len(labels) > 1)
    curves = [km(lab, t, e) for lab, (t, e) in zip(labels, groups)]
    scale = 100.0 if spec.surv_percent else 1.0
    tmax = max(float(c.data_t.max()) for c in curves if c.n)
    handles = []
    for c, col in zip(curves, colors):
        last = c.surv[-1] if len(c.surv) else 1.0
        xs = np.r_[0.0, c.times, tmax]
        ys = np.r_[1.0, c.surv, last] * scale
        h, = ax.step(xs, ys, where="post", color=col, linewidth=spec.line_width * 1.5, zorder=3)
        handles.append(h)
        if spec.surv_ci and len(c.times):
            lo = np.r_[1.0, c.lo, c.lo[-1]] * scale
            hi = np.r_[1.0, c.hi, c.hi[-1]] * scale
            ax.fill_between(xs, lo, hi, step="post", color=col, alpha=0.15, linewidth=0, zorder=1)
        if spec.surv_censor and len(c.censored_t):
            ax.plot(c.censored_t, c.censored_s * scale, linestyle="none", marker="|", color=col,
                    markersize=spec.point_size * 1.4, markeredgewidth=spec.line_width * 1.2, zorder=4)
        if spec.surv_median:
            m = c.median()[0]
            if m is not None:
                ax.plot([0, m, m], [0.5 * scale, 0.5 * scale, 0], color=col, linestyle=":",
                        linewidth=spec.line_width, zorder=2)
    ax.set_xlim(0, tmax * 1.02)
    # fixed time ticks, so the number-at-risk table matches the axis
    if spec.x_step and spec.x_step > 0:
        ticks = list(np.arange(0, tmax * 1.02 + 1e-9, spec.x_step))
    else:
        from matplotlib.ticker import MaxNLocator
        ticks = [t for t in MaxNLocator(nbins=5, steps=[1, 2, 2.5, 5, 10]).tick_values(0, tmax)
                 if 0 <= t <= tmax * 1.02 + 1e-9]
    ax.set_xticks(ticks)
    ax.set_ylim(0, 1.05 * scale)
    ax.spines["left"].set_bounds(0, scale)
    if spec.surv_percent:
        ax.set_yticks([0, 25, 50, 75, 100])
    ax.set_xlabel(spec.x_label or str(spec.x))
    ax.set_ylabel(spec.y_label or ("Percent survival" if spec.surv_percent else "Fraction survival"))
    if len(curves) > 1:
        _legend(ax, spec, handles, labels, str(grp))

    # ---- statistics
    lines = [f"SURVIVAL ANALYSIS (Kaplan–Meier): time '{spec.x}'" +
             (f", event '{ev_col}' (1 = event, 0 = censored)" if ev_col else ", every time is an event"), ""]
    from ..summary import Report, Summary, Table, verdict
    alpha = float(spec.stats_settings.get("alpha_level", 0.05))
    n_all = sum(c.n for c in curves)
    sm = Summary(kicker=f"Kaplan–Meier · {len(curves)} group{'s' if len(curves) != 1 else ''} · N = {n_all}",
                 title="Survival curve" + ("s" if len(curves) != 1 else ""))
    sm.chips.append((f"Event: '{ev_col}' (1 = event, 0 = censored)" if ev_col else "Every time is an event",
                     "Which rows are events and which are censored"))
    med_rows = []
    rows = []
    for c in curves:
        m, mlo, mhi = c.median()
        ms = f"{m:g}" if m is not None else "not reached"
        ci = f"{mlo:g} to {mhi:g}" if mlo is not None and mhi is not None else \
            (f"{mlo:g} to not reached" if mlo is not None else "n/a")
        rows.append([c.name, c.n, c.n_events, c.n - c.n_events, ms, ci])
        med_rows.append([c.name, c.n, c.n_events, c.n - c.n_events, (ms, m if m is not None else float("inf")),
                         (ci if ci != "n/a" else "", mlo)])
    lines += table(["Group", "n", "Events", "Censored", "Median survival", "95% CI"], rows) + [""]
    sm.tables.append(Table("Median survival", [("Group", "text"), ("n", "num"), ("Events", "num"),
                                               ("Censored", "num"), ("Median", "num"), ("95% CI", "text")], med_rows))
    test_note = ""
    if len(groups) > 1:
        chi2, df_, p, O, E, _ = compare(groups, spec.surv_test)
        sm.kicker = f"{spec.surv_test} · {len(curves)} groups · N = {n_all}"
        sm.title = verdict(p, alpha, "The survival curves differ")
        sm.badge = stars(p, spec) if np.isfinite(p) else ""
        sm.p = p if np.isfinite(p) else None
        sm.stat = f"χ²({df_}) = {chi2:.3f}"
        if spec.surv_test.startswith("Log"):
            sm.tables.append(Table("Observed and expected events", [("Group", "text"), ("Observed", "num"),
                                                                    ("Expected", "num")],
                                   [[lab, float(o), float(e)] for lab, o, e in zip(labels, O, E)]))
        lines.append(f"{spec.surv_test}: χ² = {chi2:.3f}, df = {df_}, p = {_p(p)}  {stars(p, spec)}")
        if spec.surv_test.startswith("Log"):
            lines += table(["Group", "Observed events", "Expected events"],
                           [[lab, f"{o:.4g}", f"{e:.4g}"] for lab, o, e in zip(labels, O, E)])
        test_note = f"{'Log-rank' if spec.surv_test.startswith('Log') else 'Gehan-Breslow-Wilcoxon'} p {_p_short(p)}"
        if len(groups) == 2:
            hr, lo, hi = hazard_ratio(groups[0], groups[1])
            lines.append(f"Hazard ratio (Cox) {labels[1]} vs {labels[0]}: {hr:.3g} "
                         f"(95% CI {lo:.3g} to {hi:.3g})")
            lines.append(f"  > 1: events happen faster in '{labels[1]}'.")
            if np.isfinite(hr):
                sm.stat += f"  ·  hazard ratio {hr:.3g} ({lo:.3g} to {hi:.3g})"
                sm.notes.append((f"Hazard ratio (Cox) of '{labels[1]}' vs '{labels[0]}': above 1, "
                                 f"events happen faster in '{labels[1]}'.", "info"))
        else:
            pairs = [(i, j) for i in range(len(groups)) for j in range(i + 1, len(groups))]
            ps = [compare([groups[i], groups[j]], spec.surv_test)[2] for i, j in pairs]
            adj = holm([p if np.isfinite(p) else 1.0 for p in ps])
            lines += ["", "Pairwise comparisons (Holm-Šídák corrected)"]
            rows = []
            for (i, j), p_, q in zip(pairs, ps, adj):
                hr, lo, hi = hazard_ratio(groups[i], groups[j])
                rows.append([f"{labels[j]} vs {labels[i]}", _p(p_), _p(q), stars(q, spec),
                             f"{hr:.3g} ({lo:.3g} to {hi:.3g})"])
            lines += table(["Comparison", "p", "p adjusted", "", "Hazard ratio (95% CI)"], rows)
            sm.tables.insert(1, Table("Pairwise comparisons", [("Comparison", "text"), ("p", "p"),
                                                                ("p (adjusted)", "p"), ("", "badge"),
                                                                ("Hazard ratio (95% CI)", "text")],
                                      [[r_[0], p_, q, r_[3], r_[4]] for r_, p_, q in zip(rows, ps, adj)],
                                      "p adjusted with Holm-Šídák; the asterisks use the adjusted p."))
            sm.chips.append(("Pairwise: Holm-Šídák", "p-values of the pairwise tests are adjusted for their number"))
        lines += ["", "The log-rank test weights all times equally; Gehan-Breslow-Wilcoxon gives more weight to",
                  "early events. Both assume censoring is unrelated to the outcome."]
        sm.notes.append(("The log-rank test weights all times equally; Gehan-Breslow-Wilcoxon gives more weight "
                         "to early events. Both assume censoring is unrelated to the outcome.", "info"))
    lines += ["", "Number at risk"]
    lines += table(["Group"] + [f"{t:g}" for t in ticks], [[c.name] + [c.n_at(t) for t in ticks] for c in curves])
    sm.tables.append(Table(f"Number at risk ({spec.x})", [("Group", "text")] + [(f"{t:g}", "num") for t in ticks],
                           [[c.name] + [c.n_at(t) for t in ticks] for c in curves]))
    if spec.surv_show_p and test_note:
        ax.text(0.04, 0.04, test_note, transform=ax.transAxes, ha="left", va="bottom",   # curves start high
                fontsize=spec.font_size * 0.85, zorder=25)
    if spec.surv_risk:
        _risk_table(ax, spec, curves, colors, ticks)
    return labels, Report("\n".join(lines) + "\n", sm)


def _risk_table(ax, spec, curves, colors, ticks):
    """Number at risk below the X axis title, one row per group (in the group's colour)."""
    from matplotlib.transforms import blended_transform_factory
    trans = blended_transform_factory(ax.transData, ax.transAxes)
    fs = spec.font_size * 0.8
    start = spec.font_size * 3.4          # below tick labels and axis title (points)
    row = fs * 1.35
    ax.annotate("Number at risk", xy=(0, 0), xycoords=ax.transAxes, xytext=(0, -start),
                textcoords="offset points", ha="left", va="top", fontsize=fs, fontweight="bold",
                annotation_clip=False)
    for k, (c, col) in enumerate(zip(curves, colors)):
        y = -(start + row * (k + 1))
        if len(curves) > 1:
            ax.annotate(c.name, xy=(0, 0), xycoords=ax.transAxes, xytext=(-fs * 1.2, y),
                        textcoords="offset points", ha="right", va="top", fontsize=fs, color=col,
                        annotation_clip=False)
        for t in ticks:
            ax.annotate(str(c.n_at(t)), xy=(t, 0), xycoords=trans, xytext=(0, y), textcoords="offset points",
                        ha="center", va="top", fontsize=fs, annotation_clip=False)


def _p(p):
    from ..core import stats as st
    return st.format_p(p)


def _p_short(p):
    if not np.isfinite(p):
        return "n/a"
    return "< 0.0001" if p < 1e-4 else (f"= {p:.4f}" if p < 0.01 else f"= {p:.3f}")
