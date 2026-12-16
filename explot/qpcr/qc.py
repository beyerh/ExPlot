"""Quality checks of a qPCR run: each flag names its wells, so the page can show and select them.

Technical replicates that disagree, late or missing Ct, controls that amplify, melt temperatures off
their gene's product and reference genes that change with the condition.  Flags are advice: nothing is
excluded automatically (the user excludes wells on the plate, and the reason goes with them).
"""

import numpy as np

from .analysis import KEYS, group_column, spec
from .model import CONTROL_TYPES


def flags(table, s=None):
    """[{"level": "warn"|"info", "text", "wells": [...]}], most important first."""
    s = spec(s)
    out = []
    t = table[~table["Excluded"].astype(bool) & (table["Gene"].astype(str) != "")]
    samples = t[t["Type"].isin(s["types"])]
    # technical replicates
    for key, g in samples[samples["Sample"].astype(str) != ""].groupby(KEYS + ["Gene"], sort=False):
        ct = g["Ct"].dropna()
        sample, cond = str(key[0]), str(key[1])
        name = (sample if not cond or cond in sample else f"{sample} ({cond})") + f" · {key[3]}"
        if len(ct) >= 2 and ct.std(ddof=1) > s["max_sd"]:
            med = ct.median()
            worst = g.loc[(g["Ct"] - med).abs().idxmax(), "Well"]
            out.append({"level": "warn", "wells": list(g["Well"]),
                        "text": f"{name}: technical replicates differ (SD {ct.std(ddof=1):.2f} cycles); "
                                f"{worst} is furthest from the others."})
        if g["No Ct"].any() and len(ct):
            out.append({"level": "warn", "wells": list(g.loc[g["No Ct"], "Well"]),
                        "text": f"{name}: {int(g['No Ct'].sum())} of {len(g)} wells without a Ct."})
    late = samples[samples["Ct"] > s["max_ct"]]
    if len(late):
        out.append({"level": "info", "wells": list(late["Well"]),
                    "text": f"{len(late)} sample well{'s' if len(late) > 1 else ''} with Ct above {s['max_ct']:g} "
                            "(near the detection limit: imprecise)."})
    none = samples[samples["No Ct"] & samples.groupby(KEYS + ["Gene"])["Ct"].transform("count").eq(0)]
    if len(none):
        out.append({"level": "info", "wells": list(none["Well"]),
                    "text": f"{len(none)} sample well{'s' if len(none) > 1 else ''} without amplification "
                            "(No Ct) in all replicates."})
    # controls (NTC, no-RT): amplification near the samples' Ct is contamination; very late, primer dimers
    ctrl = t[t["Type"].isin(CONTROL_TYPES) & t["Ct"].notna()]
    for gene, g in ctrl.groupby("Gene", sort=False):
        ref_ct = samples.loc[samples["Gene"] == gene, "Ct"].median()
        gap = g["Ct"] - ref_ct if np.isfinite(ref_ct) else g["Ct"] * np.inf
        near, late = g[gap < s["ntc_gap"]], g[~(gap < s["ntc_gap"])]
        def wells(d):
            return ", ".join(f"{w} ({c:.1f})" for w, c in zip(d["Well"][:6], d["Ct"][:6])) + (" …" if len(d) > 6
                                                                                            else "")
        if len(near):
            out.insert(0, {"level": "warn", "wells": list(near["Well"]),
                           "text": f"{gene}: control well{'s' if len(near) > 1 else ''} {wells(near)} amplif"
                                   f"{'y' if len(near) > 1 else 'ies'} within {s['ntc_gap']:g} cycles of the samples "
                                   f"(median Ct {ref_ct:.1f}): contamination?"})
        if len(late):
            out.append({"level": "info", "wells": list(late["Well"]),
                        "text": f"{gene}: late signal in control well{'s' if len(late) > 1 else ''} {wells(late)}, "
                                "likely primer dimers (check the melt curve)."})
    # melt temperatures: one product per gene
    tm = samples[samples["Tm"].notna()]
    for gene, g in tm.groupby("Gene", sort=False):
        med = g["Tm"].median()
        off = g[(g["Tm"] - med).abs() > s["tm_tol"]]
        if len(off):
            out.append({"level": "warn", "wells": list(off["Well"]),
                        "text": f"{gene}: {len(off)} well{'s' if len(off) > 1 else ''} melt more than "
                                f"{s['tm_tol']:g} °C from the gene's {med:.1f} °C (another product?)."})
    # reference genes should not change with the condition
    gcol = group_column(samples) if len(samples) else "Sample"
    for gene in [g for g in s["references"] if g]:
        g = samples[samples["Gene"] == gene]
        per = g.groupby(g[gcol].astype(str))["Ct"].mean().dropna()
        if gcol == "Condition" and len(per) > 1 and per.max() - per.min() > 1.0:
            out.append({"level": "warn", "wells": list(g["Well"]),
                        "text": f"Reference gene {gene} differs by {per.max() - per.min():.1f} cycles between "
                                f"conditions ({per.idxmin()} {per.min():.1f}, {per.idxmax()} {per.max():.1f}): is it "
                                "stable here?"})
    return out


# ------------------------------------------------------------------------------------------ names
def _close(a, b):
    """True for names that are probably the same: case only, or one typo (a letter changed, added,
    left out or two swapped: GADPH / GAPDH)."""
    x, y = a.lower().strip(), b.lower().strip()
    if x == y:
        return a != b
    if min(len(x), len(y)) < 4 or abs(len(x) - len(y)) > 1:
        return False
    if len(x) == len(y):
        diff = [i for i in range(len(x)) if x[i] != y[i]]
        if len(diff) == 1:
            return not (x[diff[0]].isdigit() or y[diff[0]].isdigit())     # Gene1 / Gene2 are different
        return len(diff) == 2 and diff[1] == diff[0] + 1 and x[diff[0]] == y[diff[1]] and x[diff[1]] == y[diff[0]]
    short, long_ = (x, y) if len(x) < len(y) else (y, x)
    return any(long_[:i] + long_[i + 1:] == short for i in range(len(long_))) and not long_[-1].isdigit()


def similar_names(names):
    """[(a, b)] pairs of names that look like one name written two ways."""
    names = [n for n in dict.fromkeys(str(n) for n in names) if n]
    return [(a, b) for i, a in enumerate(names) for b in names[i + 1:] if _close(a, b)]
