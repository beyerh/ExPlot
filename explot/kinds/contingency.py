"""Contingency tables: counts of an outcome (normal / abnormal, phase, genotype ...) per condition.

Data: one row per subject (condition, outcome), or one row per cell with a count column (tick it as
the value column).  Tests: Fisher's exact test (2 × 2, with odds ratio and relative risk), chi-square
test of independence (larger tables; Monte Carlo p-value when expected counts are small), Cramér's V,
pairwise comparisons with Holm-Šídák correction, and a chi-square goodness-of-fit test against an
expected ratio (e.g. 3:1).
"""

import math
import re

import numpy as np
import pandas as pd
from scipy import stats as sstats
from scipy.stats import contingency as ctg

from .common import bracket, holm, levels, stars, table

DISPLAYS = ["Stacked %", "Stacked counts", "Grouped counts", "Grouped %"]
COMPARE = ["Overall test only", "Each vs first", "All pairs"]
MC_RESAMPLES = 10000


# ----------------------------------------------------------------------------
# Data and tests
# ----------------------------------------------------------------------------

def counts(df, spec):
    """(table as DataFrame rows = conditions, columns = outcomes, count column or None)."""
    from ..plotting import apply_categories
    if not spec.x or spec.x not in df.columns:
        raise ValueError("Choose the condition column (X / condition).")
    if not spec.group or spec.group not in df.columns or spec.group == spec.x:
        raise ValueError("Choose the outcome column under 'Outcome' (e.g. Normal / Abnormal).")
    count_col = next((c for c in spec.y if c in df.columns and c not in (spec.x, spec.group)), None)
    cols = [spec.x, spec.group] + ([count_col] if count_col else [])
    d = df[cols].dropna(subset=[spec.x, spec.group]).copy()
    d = apply_categories(d, spec.x, spec.categories.get("x"))
    d = apply_categories(d, spec.group, spec.categories.get("group"))
    if count_col:
        d[count_col] = pd.to_numeric(d[count_col], errors="coerce").fillna(0)
        if (d[count_col] < 0).any() or not np.allclose(d[count_col], np.round(d[count_col])):
            raise ValueError(f"'{count_col}' must hold whole, non-negative counts.")
    rows = levels(d[spec.x], spec.categories.get("x"))
    outs = levels(d[spec.group], spec.categories.get("group"))
    if len(rows) < 1 or len(outs) < 2:
        raise ValueError("A contingency table needs at least two outcomes (e.g. Normal and Abnormal).")
    if count_col:
        t = d.pivot_table(index=spec.x, columns=spec.group, values=count_col, aggfunc="sum", fill_value=0)
    else:
        t = pd.crosstab(d[spec.x], d[spec.group])
    t = t.reindex(index=rows, columns=outs, fill_value=0).astype(int)
    if t.to_numpy().sum() == 0:
        raise ValueError("All counts are zero.")
    return t, count_col


def _chi2_mc(obs, seed=0):
    """Monte Carlo p-value of the chi-square statistic with the margins fixed (Patefield-like by
    shuffling the outcome of every subject)."""
    obs = np.asarray(obs, int)
    r, c = obs.shape
    n = obs.sum()
    if n > 50000:
        return np.nan
    row_of = np.repeat(np.arange(r), obs.sum(axis=1))
    col_of = np.concatenate([np.repeat(np.arange(c), obs[i]) for i in range(r)])
    expected = np.outer(obs.sum(1), obs.sum(0)) / n
    with np.errstate(divide="ignore", invalid="ignore"):
        stat0 = np.nansum((obs - expected) ** 2 / expected)
    rng = np.random.default_rng(seed)
    hits = 0
    for _ in range(MC_RESAMPLES):
        perm = rng.permutation(col_of)
        t = np.zeros((r, c))
        np.add.at(t, (row_of, perm), 1)
        with np.errstate(divide="ignore", invalid="ignore"):
            if np.nansum((t - expected) ** 2 / expected) >= stat0 - 1e-9:
                hits += 1
    return (hits + 1) / (MC_RESAMPLES + 1)


def test(obs):
    """dict: name, p, statistic text, effect text, notes."""
    obs = np.asarray(obs, int)
    keep_r, keep_c = obs.sum(1) > 0, obs.sum(0) > 0
    obs = obs[keep_r][:, keep_c]
    out = {"notes": []}
    if obs.shape[0] < 2 or obs.shape[1] < 2:
        return {"name": "no test", "p": np.nan, "stat": "a row or column has only zeros", "effect": "",
                "notes": []}
    n = obs.sum()
    if obs.shape == (2, 2):
        _, p = sstats.fisher_exact(obs)
        out.update(name="Fisher's exact test", p=p, stat="two-sided")
        try:
            # second row vs first (as the relative risk below): the sample odds ratio (c·b)/(d·a) with
            # Woolf's CI, as GraphPad Prism and most papers report it; with an empty cell it is 0 or
            # infinite, so the conditional (exact) estimate and its CI are used instead
            swapped = obs[::-1]
            if (obs > 0).all():
                orr = ctg.odds_ratio(swapped, kind="sample")
                what = "odds ratio"
            else:
                orr = ctg.odds_ratio(swapped, kind="conditional")
                what = "odds ratio (conditional estimate, a cell is 0)"
            lo, hi = orr.confidence_interval(0.95)
            out["effect"] = f"{what} {orr.statistic:.3g} (95% CI {lo:.3g} to {hi:.3g})"
        except Exception:
            out["effect"] = ""
        try:
            a, b = obs[0]
            c, d = obs[1]
            rr = ctg.relative_risk(int(c), int(c + d), int(a), int(a + b))
            lo, hi = rr.confidence_interval(0.95)
            out["effect"] += (f"; relative risk {rr.relative_risk:.3g} (95% CI {lo:.3g} to {hi:.3g})"
                              if np.isfinite(rr.relative_risk) else "")
        except Exception:
            pass
        return out
    chi2, p, dof, expected = sstats.chi2_contingency(obs, correction=False)
    v = math.sqrt(chi2 / (n * (min(obs.shape) - 1))) if n else np.nan
    out.update(name="Chi-square test", p=p, stat=f"χ² = {chi2:.3f}, df = {dof}", effect=f"Cramér's V = {v:.3f}")
    small = (expected < 5).mean()
    if small > 0.2 or (expected < 1).any():
        p_mc = _chi2_mc(obs)
        if np.isfinite(p_mc):
            out["p"] = p_mc
            out["name"] = "Chi-square test, Monte Carlo p-value"
            out["notes"].append(f"{small:.0%} of the expected counts are below 5, where the chi-square "
                                f"approximation is unreliable: the p-value is from {MC_RESAMPLES} random tables "
                                f"with the same totals (exact-like, as Fisher's test for larger tables).")
    return out


def goodness_of_fit(row, ratio):
    exp = np.array(ratio, float)
    exp = exp / exp.sum() * row.sum()
    chi2, p = sstats.chisquare(row, exp)
    return chi2, p, exp


def parse_ratio(text, n_out):
    if not text or not str(text).strip():
        return None
    parts = [float(x) for x in re.split(r"[:/,; ]+", str(text).strip()) if x]
    if len(parts) != n_out or any(p <= 0 for p in parts):
        raise ValueError(f"Expected ratio '{text}' needs {n_out} positive numbers, one per outcome "
                         f"(e.g. {':'.join(['1'] * n_out)}).")
    return parts


# ----------------------------------------------------------------------------
# Graph
# ----------------------------------------------------------------------------

def draw(ax, df, spec):
    """Returns (outcome names for the colour editor, analysis text)."""
    from ..plotting import _legend, _hue_offsets, group_colors, inside_edges
    t, count_col = counts(df, spec)
    rows, outs = list(t.index), list(t.columns)
    obs = t.to_numpy()
    totals = obs.sum(1)
    pct = np.divide(obs * 100.0, totals[:, None], out=np.zeros_like(obs, float), where=totals[:, None] > 0)
    colors = group_colors(spec, outs, grouped=True)
    percent = spec.cont_display.endswith("%")
    stacked = spec.cont_display.startswith("Stacked")
    vals = pct if percent else obs
    w = 0.8 * spec.bar_width
    edge = {"Black": "black", "Grey": "#808080"}.get(spec.outline)
    pos = np.arange(len(rows), dtype=float)
    handles = []
    if stacked:
        bottom = np.zeros(len(rows))
        for j, (o, col) in enumerate(zip(outs, colors)):
            h = ax.bar(pos, vals[:, j], w, bottom=bottom, color=col, linewidth=spec.line_width if edge or
                       spec.outline == "Group colour" else 0, edgecolor=edge or col, label=str(o), zorder=2)
            handles.append(h)
            if spec.cont_values:
                for i in range(len(rows)):
                    seg = vals[i, j]
                    if seg > (0.06 * (100 if percent else max(totals.max(), 1))):
                        txt = f"{pct[i, j]:.0f}%" if percent else f"{obs[i, j]}"
                        lum = np.dot(_rgb(col), [0.299, 0.587, 0.114])
                        ax.text(pos[i], bottom[i] + seg / 2, txt, ha="center", va="center", zorder=3,
                                fontsize=spec.font_size * 0.75, color="white" if lum < 0.55 else "black")
            bottom += vals[:, j]
        top = 100.0 if percent else float(totals.max())
    else:
        offs = _hue_offsets(len(outs), w)
        bw = w / len(outs)
        for j, (o, col) in enumerate(zip(outs, colors)):
            h = ax.bar(pos + offs[j], vals[:, j], bw, color=col, edgecolor=edge or col,
                       linewidth=spec.line_width if edge else 0, label=str(o), zorder=2)
            handles.append(h)
            if spec.cont_values:
                for i in range(len(rows)):
                    ax.text(pos[i] + offs[j], vals[i, j], f"{pct[i, j]:.0f}%" if percent else f"{obs[i, j]}",
                            ha="center", va="bottom", fontsize=spec.font_size * 0.7, zorder=3)
        top = float(vals.max()) if vals.size else 1.0
        if spec.cont_values:
            top *= 1.08            # room for the numbers above the bars
    inside_edges([p for h in handles for p in h])     # outer edges stay at the counts
    ax.set_xticks(pos, [str(r) for r in rows])
    ax.set_xlim(-0.6, len(rows) - 0.4)
    ax.set_xlabel(spec.x_label or str(spec.x))
    ax.set_ylabel(spec.y_label or ("% of total" if percent else "Count"))
    labels = [str(o) for o in outs]
    hs = handles[::-1] if stacked else handles
    _legend(ax, spec, hs, labels[::-1] if stacked else labels, str(spec.group))

    # ---- tests
    lines = [f"CONTINGENCY TABLE: {spec.group} by {spec.x}" + (f" (counts from '{count_col}')" if count_col else
                                                                " (rows counted)"), ""]
    head = [str(spec.x)] + [str(o) for o in outs] + ["Total"]
    body = [[str(r)] + [f"{obs[i, j]} ({pct[i, j]:.1f}%)" for j in range(len(outs))] + [str(totals[i])]
            for i, r in enumerate(rows)]
    body.append(["Total"] + [str(obs[:, j].sum()) for j in range(len(outs))] + [str(obs.sum())])
    lines += table(head, body) + [""]
    from ..summary import Report, Summary, Table, verdict
    alpha = float(spec.stats_settings.get("alpha_level", 0.05))
    n_total = int(obs.sum())
    sm = Summary(kicker=f"{len(rows)} × {len(outs)} table · N = {n_total}", title="Counts")
    sm.chips.append((f"Counts from '{count_col}'" if count_col else "Rows counted (one per subject)",
                     "How the counts were made"))
    sm.tables.append(Table("Counts (% of row)", [(str(spec.x), "text")] + [(str(o), "num") for o in outs]
                           + [("Total", "num")],
                           [[str(r_)] + [(f"{obs[i, j]} ({pct[i, j]:.1f}%)", int(obs[i, j])) for j in range(len(outs))]
                            + [int(totals[i])] for i, r_ in enumerate(rows)]
                           + [["Total"] + [int(obs[:, j].sum()) for j in range(len(outs))] + [n_total]]))
    overall = test(obs) if len(rows) > 1 else None
    if overall:
        sm.kicker = f"{overall['name']} · {len(rows)} × {len(outs)} table · N = {n_total}"
        sm.title = verdict(overall["p"], alpha, "The proportions differ")
        sm.badge = stars(overall["p"], spec) if np.isfinite(overall["p"]) else ""
        sm.p = overall["p"] if np.isfinite(overall["p"]) else None
        sm.stat = overall["stat"] + (f"  ·  {overall['effect']}" if overall["effect"] else "")
        if obs.shape == (2, 2) and overall.get("effect"):
            sm.notes.append((f"Odds ratio and relative risk: '{outs[0]}' in '{rows[1]}' vs '{rows[0]}'.", "info"))
        sm.notes += [(n, "warning") for n in overall["notes"]]
    if overall:
        lines += ["Overall test", f"  {overall['name']}: {overall['stat']}, p = {_p(overall['p'])}  "
                  f"{stars(overall['p'], spec) if np.isfinite(overall['p']) else ''}"]
        if overall["effect"]:
            lines.append(f"  Effect size: {overall['effect']}")
        if obs.shape == (2, 2) and overall.get("effect"):
            lines.append(f"  Odds ratio and relative risk: '{outs[0]}' in '{rows[1]}' vs '{rows[0]}'.")
        lines += [f"  Note: {n}" for n in overall["notes"]] + [""]
    pairs = []
    if spec.cont_compare != "Overall test only" and len(rows) > 2:
        if spec.cont_compare == "Each vs first":
            pairs = [(0, i) for i in range(1, len(rows))]
        else:
            pairs = [(i, j) for i in range(len(rows)) for j in range(i + 1, len(rows))]
        res = [test(obs[[a, b]]) for a, b in pairs]
        adj = holm([r["p"] if np.isfinite(r["p"]) else 1.0 for r in res])
        lines.append("Pairwise comparisons (Holm-Šídák corrected)")
        lines += table(["Comparison", "Test", "p", "p adjusted", ""],
                       [[f"{rows[a]} vs {rows[b]}", r["name"], _p(r["p"]), _p(q), stars(q, spec)]
                        for (a, b), r, q in zip(pairs, res, adj)])
        sm.tables.append(Table("Pairwise comparisons", [("Comparison", "text"), ("Test", "same"), ("p", "p"),
                                                        ("p (adjusted)", "p"), ("", "badge")],
                               [[f"{rows[a]} vs {rows[b]}", r["name"], r["p"], q, stars(q, spec)]
                                for (a, b), r, q in zip(pairs, res, adj)],
                               "p adjusted with Holm-Šídák; the asterisks use the adjusted p."))
        sm.chips.append(("Pairwise: Holm-Šídák", "p-values of the pairwise tests are adjusted for their number"))
        lines.append("")
        pairs = list(zip(pairs, adj))
    elif overall and len(rows) == 2 and spec.cont_compare != "Overall test only":
        pairs = [((0, 1), overall["p"])]
    ratio = parse_ratio(spec.cont_expected, len(outs))
    if ratio:
        lines.append(f"Goodness of fit to the expected ratio {':'.join(f'{r:g}' for r in ratio)} "
                     f"({':'.join(map(str, outs))})")
        rows_gof, gof_p = [], []
        for i, r in enumerate(rows):
            if totals[i] == 0:
                continue
            chi2, p, exp = goodness_of_fit(obs[i], ratio)
            rows_gof.append([str(r), " / ".join(str(v) for v in obs[i]), " / ".join(f"{v:.1f}" for v in exp),
                             f"{chi2:.3f}", _p(p), stars(p, spec)])
            gof_p.append((chi2, p))
        lines += table([str(spec.x), "Observed", "Expected", "χ²", "p", ""], rows_gof)
        sm.tables.append(Table(f"Goodness of fit to {':'.join(f'{r:g}' for r in ratio)}",
                               [(str(spec.x), "text"), ("Observed", "text"), ("Expected", "text"), ("χ²", "num"),
                                ("p", "p"), ("", "badge")],
                               [[g[0], g[1], g[2], float(c2), float(pv), g[5]] for g, (c2, pv) in zip(rows_gof, gof_p)],
                               "p < 0.05: the counts differ from the expected ratio."))
        lines += ["  p < 0.05: the counts differ from the expected ratio.", ""]
    lines += ["Counts are per subject (each subject counted once). Do not use bar graphs with t-tests for",
              "proportions; report the counts with the percentages."]
    sm.notes.append(("Counts are per subject (each subject counted once). Report the counts with the "
                     "percentages, not bar graphs with t-tests.", "info"))

    # ---- on the graph
    span = top
    ymax = top
    if spec.cont_show_p and pairs:
        level = top * 1.04
        step = 0.09 * span
        for (a, b), q in sorted(pairs, key=lambda t: (t[0][1] - t[0][0], t[0][0])):
            xa, xb = pos[a], pos[b]
            ax.set_ylim(0, max(ax.get_ylim()[1], level + step))
            bracket(ax, xa, xb, level, stars(q, spec), spec, tick=0.02 * span)
            level += step
        ymax = level
    elif spec.cont_show_p and overall and np.isfinite(overall["p"]):
        ax.text(np.mean(pos), top * 1.04, f"{'Fisher' if 'Fisher' in overall['name'] else 'χ²'} "
                f"p {_p_short(overall['p'])}", ha="center", va="bottom", fontsize=spec.font_size * 0.85,
                zorder=25)
        ymax = top * 1.14
    ax.set_ylim(0, ymax if ymax > top else top * 1.02)
    if percent:
        ax.set_yticks([0, 25, 50, 75, 100])
    ax.spines["left"].set_bounds(0, top)
    return labels, Report("\n".join(lines) + "\n", sm)


def _rgb(c):
    from matplotlib.colors import to_rgb
    return np.array(to_rgb(c))


def _p(p):
    from ..core import stats as st
    return st.format_p(p)


def _p_short(p):
    if not np.isfinite(p):
        return "n/a"
    return "< 0.0001" if p < 1e-4 else (f"= {p:.4f}" if p < 0.01 else f"= {p:.3f}")
