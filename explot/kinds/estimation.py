"""Estimation plots: the size of the difference with its confidence interval, next to the data.

Each group is compared with the first (the control, set by the category order).  The effect is the
mean difference, the median difference or Hedges' g.  Intervals: the mean difference uses the t
distribution (Welch, or paired t), Hedges' g of two independent groups the noncentral t distribution;
both are exact for normal data at any n and come with the matching t-test p.  The median difference
(and paired Hedges' g) uses bootstrap resampling (bias-corrected and accelerated, BCa) with a
permutation-test p; bootstrap intervals are too narrow with few values (a 95% BCa interval covers
about 82-88% at n = 3-6), which the analysis says.  Layouts:
Cumming (differences in a panel below; any number of groups) and Gardner–Altman (two groups, the
difference on a second axis to the right, aligned to the control).  Paired data (before / after, the
same animal or donor in each group) are matched by the Replicate column.

Ho, Tumkaya, Aryal, Choi & Claridge-Chang (2019) Moving beyond P values: data analysis with
estimation graphics. Nat Methods 16:565–566.
"""

import numpy as np
from scipy import stats as sstats

from .common import levels, table

EFFECTS = ["Mean difference", "Median difference", "Hedges' g"]
STYLES = ["Cumming (differences below)", "Gardner–Altman (two groups)"]
SEED = 12345          # fixed: the graph and the intervals do not change between redraws


# ----------------------------------------------------------------------------
# Effect sizes, bootstrap and permutation test
# ----------------------------------------------------------------------------

def _hedges(a, b):
    na, nb = len(a), len(b)
    if na < 2 or nb < 2:
        return np.nan
    sp = np.sqrt(((na - 1) * np.var(a, ddof=1) + (nb - 1) * np.var(b, ddof=1)) / (na + nb - 2))
    if sp == 0:
        return np.nan
    j = 1 - 3 / (4 * (na + nb) - 9)
    return (np.mean(b) - np.mean(a)) / sp * j


def statistic(effect, a, b):
    if effect == "Mean difference":
        return float(np.mean(b) - np.mean(a))
    if effect == "Median difference":
        return float(np.median(b) - np.median(a))
    return float(_hedges(a, b))


def _boot_stat(effect, A, B):
    """Statistic for every row of resampled arrays (rows = resamples)."""
    if effect == "Mean difference":
        return B.mean(1) - A.mean(1)
    if effect == "Median difference":
        return np.median(B, 1) - np.median(A, 1)
    na, nb = A.shape[1], B.shape[1]
    sp = np.sqrt(((na - 1) * A.var(1, ddof=1) + (nb - 1) * B.var(1, ddof=1)) / (na + nb - 2))
    j = 1 - 3 / (4 * (na + nb) - 9)
    with np.errstate(divide="ignore", invalid="ignore"):
        return (B.mean(1) - A.mean(1)) / sp * j


def bootstrap(effect, a, b, paired=False, n=5000, level=0.95, seed=SEED):
    """(effect, low, high, bootstrap distribution, permutation p).  BCa interval."""
    rng = np.random.default_rng(seed)
    a, b = np.asarray(a, float), np.asarray(b, float)
    obs = statistic(effect, a, b)
    if paired:
        idx = rng.integers(0, len(a), (n, len(a)))
        boots = _boot_stat(effect, a[idx], b[idx])
    else:
        boots = _boot_stat(effect, a[rng.integers(0, len(a), (n, len(a)))], b[rng.integers(0, len(b), (n, len(b)))])
    boots = boots[np.isfinite(boots)]
    if not len(boots) or not np.isfinite(obs):
        return obs, np.nan, np.nan, boots, np.nan
    # BCa (Efron 1987): bias from the bootstrap, acceleration from the jackknife
    prop = (boots < obs).mean() + 0.5 * (boots == obs).mean()
    z0 = sstats.norm.ppf(np.clip(prop, 1e-6, 1 - 1e-6))
    if paired:
        jk = np.array([statistic(effect, np.delete(a, i), np.delete(b, i)) for i in range(len(a))])
    else:
        jk = np.r_[[statistic(effect, np.delete(a, i), b) for i in range(len(a))],
                   [statistic(effect, a, np.delete(b, i)) for i in range(len(b))]]
    jk = jk[np.isfinite(jk)]
    d = jk.mean() - jk
    den = 6 * (np.sum(d ** 2) ** 1.5)
    acc = np.sum(d ** 3) / den if den > 0 else 0.0
    lo_hi = []
    for q in ((1 - level) / 2, (1 + level) / 2):
        z = sstats.norm.ppf(q)
        adj = sstats.norm.cdf(z0 + (z0 + z) / (1 - acc * (z0 + z)))
        lo_hi.append(float(np.quantile(boots, np.clip(adj, 0, 1))))
    # permutation test (labels shuffled; paired: signs of the pairs flipped)
    perm = np.empty(n)
    if paired:
        for k in range(n):
            flip = rng.random(len(a)) < 0.5
            pa, pb = np.where(flip, b, a), np.where(flip, a, b)
            perm[k] = statistic(effect, pa, pb)
    else:
        pooled = np.r_[a, b]
        for k in range(n):
            s = rng.permutation(pooled)
            perm[k] = statistic(effect, s[:len(a)], s[len(a):])
    perm = perm[np.isfinite(perm)]
    p = (np.sum(np.abs(perm) >= abs(obs) - 1e-12) + 1) / (len(perm) + 1)
    return obs, lo_hi[0], lo_hi[1], boots, float(p)


SMALL_N = 10          # below this many values (pairs) per group bootstrap intervals cover clearly less


def _nct_ci(t, df, level):
    """Confidence interval for the noncentrality of a noncentral t distribution with observed t."""
    from scipy import optimize
    out = []
    for q in ((1 + level) / 2, (1 - level) / 2):
        def f(nc, q=q):
            v = sstats.nct.cdf(t, df, nc)          # falls from 1 to 0 as nc grows
            if not np.isfinite(v):                 # SciPy gives NaN far in the tails
                v = 1.0 if nc < t else 0.0
            return v - q
        lo, hi = t - 4, t + 4
        while f(lo) < 0:
            lo -= 4
        while f(hi) > 0:
            hi += 4
        out.append(optimize.brentq(f, lo, hi, xtol=1e-10))
    return out


def estimate(effect, a, b, paired=False, n=5000, level=0.95, seed=SEED):
    """(effect, low, high, distribution for the violin, p, method).

    Mean difference: Welch t interval and Welch t-test p (paired: paired t). Hedges' g of independent groups:
    noncentral t interval (Hedges & Olkin 1985; Steiger & Fouladi 1997) and Student's t-test p. Both are exact
    for normal data at any n, where bootstrap intervals are too narrow. Median difference and paired Hedges' g:
    BCa bootstrap interval and permutation p."""
    a, b = np.asarray(a, float), np.asarray(b, float)
    rng = np.random.default_rng(seed)
    if effect == "Mean difference":
        r = sstats.ttest_rel(b, a) if paired else sstats.ttest_ind(b, a, equal_var=False)
        ci = r.confidence_interval(level)
        eff = statistic(effect, a, b)
        se = (ci.high - ci.low) / 2 / sstats.t.ppf((1 + level) / 2, r.df) if np.isfinite(ci.high) else np.nan
        if np.isfinite(se) and se > 0:       # the curve shows the central 98 % (t tails are long at small n)
            tt = rng.standard_t(r.df, n)
            dist = eff + se * tt[np.abs(tt) <= sstats.t.ppf(0.99, r.df)]
        else:
            dist = np.array([])
        return eff, float(ci.low), float(ci.high), dist, float(r.pvalue), "paired t" if paired else "Welch t"
    if effect == "Hedges' g" and not paired:
        na, nb = len(a), len(b)
        g = statistic(effect, a, b)
        r = sstats.ttest_ind(b, a)
        df = na + nb - 2
        if not np.isfinite(g) or not np.isfinite(r.statistic):
            return g, np.nan, np.nan, np.array([]), np.nan, "noncentral t"
        k = (1 - 3 / (4 * (na + nb) - 9)) * np.sqrt(1 / na + 1 / nb)       # g = k · t
        lo, hi = _nct_ci(float(r.statistic), df, level)
        dist = sstats.nct.rvs(df, float(r.statistic), size=n, random_state=rng)
        dist = k * dist[(dist >= np.quantile(dist, 0.01)) & (dist <= np.quantile(dist, 0.99))]
        return g, float(k * lo), float(k * hi), dist, float(r.pvalue), "noncentral t"
    eff, lo, hi, boots, p = bootstrap(effect, a, b, paired, n, level, seed)
    return eff, lo, hi, boots, p, "BCa"


# ----------------------------------------------------------------------------
# Graph
# ----------------------------------------------------------------------------

def _data(df, spec):
    from ..plotting import apply_categories, long_data
    data, x, value, hue = long_data(df, spec)
    if hue and hue != spec.replicate:
        raise ValueError("Estimation plots compare the categories on X with the first one: remove 'Group by' "
                         "(or tick only one value column).")
    data = apply_categories(data, x, spec.categories.get("x"))
    data = data[np.isfinite(data[value].to_numpy(float))]
    order = levels(data[x], spec.categories.get("x"))
    if len(order) < 2:
        raise ValueError("An estimation plot needs at least two categories (the first is the control).")
    pair = spec.replicate if spec.est_paired and spec.replicate and spec.replicate in data.columns else None
    if spec.est_paired and not pair:
        raise ValueError("Paired: choose the column that identifies the pairs (animal, donor, experiment) "
                         "under Replicate in the Data panel.")
    return data, x, value, order, pair


def draw(ax, df, spec):
    """Returns (category names for the colour editor, analysis text)."""
    from dataclasses import replace
    from ..plotting import _label_angle, _style, group_colors
    data, x, value, order, pair = _data(df, spec)
    # names with n read best horizontally (as in DABEST); "Angled" keeps one-line labels at 45°
    angled = spec.label_angle == "Angled"
    spec = replace(spec, label_angle="Angled" if angled else "Horizontal")
    ctrl = order[0]
    colors = group_colors(spec, order, grouped=False)
    level = float(spec.est_level) / 100
    n_boot = int(spec.est_resamples)
    vals = {g: data.loc[data[x] == g, value].to_numpy(float) for g in order}
    results = []
    notes = []
    for g in order[1:]:
        if pair:
            m = data[data[x].isin([ctrl, g])].pivot_table(index=pair, columns=x, values=value, aggfunc="mean")
            m = m.dropna()
            if len(m) < 2:
                raise ValueError(f"Paired: fewer than two '{pair}' have values in both '{ctrl}' and '{g}'.")
            a, b = m[ctrl].to_numpy(float), m[g].to_numpy(float)
        else:
            a, b = vals[ctrl], vals[g]
        if len(a) < 2 or len(b) < 2:
            raise ValueError(f"'{ctrl}' and '{g}' need at least two values each.")
        eff, lo, hi, boots, p, how = estimate(spec.est_effect, a, b, bool(pair), n_boot, level)
        results.append(dict(group=g, a=a, b=b, effect=eff, lo=lo, hi=hi, boots=boots, p=p, how=how))
    how = results[0]["how"]
    boot = how == "BCa"
    if boot and min(min(len(r["a"]), len(r["b"])) for r in results) < SMALL_N:
        notes.append(f"With fewer than {SMALL_N} values {'(pairs) ' if pair else ''}per group, bootstrap "
                     f"intervals are too narrow: a {spec.est_level:g}% BCa interval then covers only about 82–88% "
                     "(3–6 values). Read them as rough; the mean difference uses exact t intervals.")

    # ---- observed values
    rng = np.random.default_rng(SEED)
    width = 0.32 * spec.jitter
    pos = {g: i for i, g in enumerate(order)}
    span = np.ptp(np.concatenate([v for v in vals.values() if len(v)])) or 1.0
    if pair:
        for r in results:
            for va, vb in zip(r["a"], r["b"]):
                ax.plot([pos[ctrl], pos[r["group"]]], [va, vb], color="#9a9a9a", linewidth=spec.line_width * 0.6,
                        zorder=1)
    for g, col in zip(order, colors):
        v = vals[g]
        xs = np.full(len(v), float(pos[g])) if pair else pos[g] + rng.uniform(-width / 2, width / 2, len(v))
        pc = {"Black": "black", "Grey": "#808080", "White": "white", "Custom": spec.point_custom,
              "Group colour": col}.get(spec.point_colour, col)
        ax.scatter(xs, v, s=spec.point_size ** 2, color=pc, marker={"Squares": "s", "Triangles": "^",
                                                                    "Diamonds": "D"}.get(spec.point_marker, "o"),
                   edgecolors="black" if spec.point_colour == "White" else "none",
                   alpha=spec.point_alpha, linewidths=0.5 if spec.point_colour == "White" else 0, zorder=3)
        if len(v) > 1:      # gapped line: mean ± SD, the gap is the mean
            m, sd = np.mean(v), np.std(v, ddof=1)
            gx = pos[g] + width / 2 + 0.12
            gap = 0.025 * span
            ax.plot([gx, gx], [m - sd, m - gap], color="black", linewidth=spec.line_width * 1.4, zorder=4,
                    solid_capstyle="butt")
            ax.plot([gx, gx], [m + gap, m + sd], color="black", linewidth=spec.line_width * 1.4, zorder=4,
                    solid_capstyle="butt")
    ax.set_xlim(-0.6, len(order) - 0.4)
    ax.set_xticks(range(len(order)), [f"{g} (n = {len(vals[g])})" if angled else f"{g}\nn = {len(vals[g])}"
                                      for g in order])
    ax.set_ylabel(spec.y_label or str(value))
    ax.set_xlabel(spec.x_label if spec.x_label else "")
    label = {"Mean difference": "Mean difference", "Median difference": "Median difference",
             "Hedges' g": "Hedges' g"}[spec.est_effect]
    gardner = spec.est_style.startswith("Gardner") and len(order) == 2
    if spec.est_style.startswith("Gardner") and len(order) > 2:
        notes.append("Gardner–Altman plots show two groups; with more groups the Cumming layout is used.")
    _style(ax, spec)
    _label_angle(ax, spec, [str(g) for g in order])
    if gardner:
        _gardner(ax, spec, results[0], vals[ctrl], label, colors[1])
    else:
        _cumming(ax, spec, results, order, pos, label, ctrl, colors)

    # ---- text
    lines = [f"ESTIMATION: {label} vs '{ctrl}' with {spec.est_level:g}% confidence intervals"
             + (f", paired by '{pair}'" if pair else ""), ""]
    desc = []
    for g in order:
        v = vals[g]
        desc.append([str(g), len(v), f"{np.mean(v):.4g}", f"{np.std(v, ddof=1):.4g}" if len(v) > 1 else "n/a",
                     f"{np.median(v):.4g}"])
    lines += table(["Group", "n", "Mean", "SD", "Median"], desc) + [""]
    rows = [[f"{r['group']} − {ctrl}", f"{r['effect']:.4g}", f"{r['lo']:.4g} to {r['hi']:.4g}",
             _p(r["p"])] + ([len(r["a"])] if pair else []) for r in results]
    ptitle = "Permutation p" if boot else f"p ({'paired' if pair else ('Welch' if how == 'Welch t' else 'Student')} t-test)"
    lines += table(["Comparison", label, f"{spec.est_level:g}% CI ({how})", ptitle] +
                   (["Pairs"] if pair else []), rows)
    if boot:
        lines += ["", f"Intervals: {n_boot} bootstrap resamples, bias-corrected and accelerated (BCa). p: two-sided",
                  f"permutation test ({n_boot} {'sign flips of the pairs' if pair else 'label shuffles'}). The interval "
                  "says how large the", "difference plausibly is; an interval that excludes 0 roughly agrees with p < "
                  f"{1 - level:.2g}. Random seed fixed, so results are reproducible."]
    elif how == "noncentral t":
        lines += ["", "Interval: noncentral t distribution (exact for normal data); p: Student's t-test. The interval "
                  f"excludes 0 exactly when p < {1 - level:.2g}."]
    else:
        lines += ["", f"Interval: {how} distribution (exact for normal data); p: the matching two-sided t-test. The "
                  f"interval excludes 0 exactly when p < {1 - level:.2g}. The shaded curve is the t distribution."]
    lines += [f"Note: {n}" for n in notes]

    from ..summary import Report, Summary, Table
    ci = f"{spec.est_level:g}% CI"
    chips = ([(f"{ci}: BCa bootstrap ({n_boot})", "Bias-corrected and accelerated bootstrap interval"),
              (f"p: permutation test ({n_boot})", "Two-sided; " + ("sign flips of the pairs" if pair
                                                                   else "label shuffles"))] if boot else
             [(f"{ci}: {how}", "Exact for normal data at any sample size"), (ptitle, "Two-sided")])
    sm = Summary(kicker=f"Estimation · {label} vs '{ctrl}'" + (f" · paired by '{pair}'" if pair else ""),
                 chips=chips)
    if len(results) == 1:
        r0 = results[0]
        excl = np.isfinite(r0["lo"]) and (r0["lo"] > 0 or r0["hi"] < 0)
        sm.title = f"{label} {r0['effect']:.4g}"
        sm.p = r0["p"] if np.isfinite(r0["p"]) else None
        sm.stat = f"{ci} {r0['lo']:.4g} to {r0['hi']:.4g}" + ("  ·  excludes 0" if excl else "  ·  includes 0")
    else:
        n_ex = sum(1 for r_ in results if np.isfinite(r_["lo"]) and (r_["lo"] > 0 or r_["hi"] < 0))
        sm.title = f"{n_ex} of {len(results)} intervals exclude 0"
    sm.tables.append(Table(f"{label} vs '{ctrl}'", [("Comparison", "text"), (label, "num"), (ci, "text"),
                                                    (ptitle, "p")] + ([("Pairs", "num")] if pair else []),
                           [[f"{r_['group']} − {ctrl}", r_["effect"], f"{r_['lo']:.4g} to {r_['hi']:.4g}", r_["p"]]
                            + ([len(r_["a"])] if pair else []) for r_ in results]))
    sm.tables.append(Table("Descriptives", [("Group", "text"), ("n", "num"), ("Mean", "num"), ("SD", "num"),
                                            ("Median", "num")],
                           [[str(g), len(vals[g]), float(np.mean(vals[g])),
                             float(np.std(vals[g], ddof=1)) if len(vals[g]) > 1 else None, float(np.median(vals[g]))]
                            for g in order]))
    sm.notes.append(("The interval says how large the difference plausibly is; an interval that excludes 0 "
                     + (f"roughly agrees with p < {1 - level:.2g}. Random seed fixed, so results are reproducible."
                        if boot else f"agrees with p < {1 - level:.2g}."), "info"))
    sm.notes += [(n, "warning" if "too narrow" in n else "info") for n in notes]
    return [str(g) for g in order], Report("\n".join(lines) + "\n", sm)


def _violin(ax, x, boots, color, scale=0.32, side=1):
    """Half violin of the bootstrap distribution, to the right of x."""
    if len(boots) < 10 or np.ptp(boots) == 0:
        return
    kde = sstats.gaussian_kde(boots)
    ys = np.linspace(np.quantile(boots, 0.001), np.quantile(boots, 0.999), 120)
    d = kde(ys)
    d = d / d.max() * scale
    ax.fill_betweenx(ys, x, x + side * d, color=color, alpha=0.45, linewidth=0, zorder=2)


def _effect_mark(ax, x, r, spec):
    ax.plot([x, x], [r["lo"], r["hi"]], color="black", linewidth=spec.line_width * 1.6, zorder=4,
            solid_capstyle="butt")
    ax.plot([x], [r["effect"]], marker="o", color="black", markersize=spec.point_size * 1.1, zorder=5)


def _cumming(ax, spec, results, order, pos, label, ctrl, colors):
    """Differences in a panel below the data, one column per compared group."""
    from ..plotting import _label_angle, _style
    fig = ax.figure
    renderer = fig.canvas.get_renderer() if hasattr(fig.canvas, "get_renderer") else None
    if renderer is None:
        from matplotlib.backends.backend_agg import FigureCanvasAgg
        renderer = FigureCanvasAgg(fig).get_renderer()
    fig_dpi = fig.dpi
    ax_bb = ax.get_window_extent(renderer)
    tight = ax.get_tightbbox(renderer)
    below_in = (ax_bb.y0 - tight.y0) / fig_dpi           # tick labels and title below the plot area
    gap = (below_in + 0.12) / spec.height
    h = 0.75
    d = ax.inset_axes([0, -gap - h, 1, h])
    allv = np.concatenate([np.r_[r["lo"], r["hi"], np.quantile(r["boots"], [0.001, 0.999])]
                           for r in results if len(r["boots"])] + [np.array([0.0])])
    allv = allv[np.isfinite(allv)]
    for r, col in zip(results, colors[1:]):
        xi = pos[r["group"]]
        _violin(d, xi, r["boots"], col)
        _effect_mark(d, xi, r, spec)
    d.axhline(0, color="black", linewidth=spec.line_width * 0.8, linestyle=(0, (3, 2)), zorder=1)
    lo, hi = allv.min(), allv.max()
    pad = 0.08 * (hi - lo or 1)
    d.set_ylim(lo - pad, hi + pad)
    d.set_xlim(ax.get_xlim())
    d.set_xticks([pos[r["group"]] for r in results],
                 [f"{r['group']} − {ctrl}" if spec.label_angle == "Angled" else f"{r['group']}\nminus\n{ctrl}"
                  for r in results])
    d.set_ylabel(label)
    _style(d, spec)
    d.set_title("")
    d.tick_params(axis="x", length=0)
    d.spines["bottom"].set_visible(False)
    _label_angle(d, spec, [str(r["group"]) for r in results])


def _gardner(ax, spec, r, ctrl_vals, label, color):
    """The difference on a second axis to the right, its zero aligned to the control."""
    from ..plotting import _style
    d = ax.inset_axes([1.08, 0, 0.5, 1])
    _violin(d, 0, r["boots"], color, scale=0.45)
    _effect_mark(d, 0, r, spec)
    if spec.est_effect in ("Mean difference", "Median difference"):
        ref = np.mean(ctrl_vals) if spec.est_effect == "Mean difference" else np.median(ctrl_vals)
        lo, hi = ax.get_ylim()
        d.set_ylim(lo - ref, hi - ref)
        tgt = ref + r["effect"]
        for y in (ref, tgt):    # lines from the group levels to the difference axis
            ax.plot([ax.get_xlim()[1] - 0.15, ax.get_xlim()[1]], [y, y], color="#9a9a9a",
                    linewidth=spec.line_width * 0.7, clip_on=False, zorder=1)
        d.axhline(0, color="black", linewidth=spec.line_width * 0.8, linestyle=(0, (3, 2)), zorder=1)
        d.axhline(r["effect"], color="#9a9a9a", linewidth=spec.line_width * 0.7, zorder=1)
    else:
        allv = np.r_[r["lo"], r["hi"], 0.0, np.quantile(r["boots"], [0.001, 0.999])]
        pad = 0.1 * np.ptp(allv)
        d.set_ylim(allv.min() - pad, allv.max() + pad)
        d.axhline(0, color="black", linewidth=spec.line_width * 0.8, linestyle=(0, (3, 2)), zorder=1)
    d.set_xlim(-0.3, 0.6)
    d.set_xticks([0], [f"{r['group']}\nminus\ncontrol"])
    _style(d, spec)
    d.set_title("")
    d.yaxis.tick_right()
    d.yaxis.set_label_position("right")
    d.set_ylabel(label)
    for side in ("left", "top"):
        d.spines[side].set_visible(False)
    d.spines["right"].set_visible(True)
    d.spines["right"].set_linewidth(spec.line_width)
    d.spines["bottom"].set_visible(False)
    d.tick_params(axis="x", length=0)
    d.tick_params(axis="y", left=False, right=True, labelleft=False, labelright=True)


def _p(p):
    from ..core import stats as st
    return st.format_p(p)
