"""Relative quantification of qPCR runs: ΔΔCt with an amplification efficiency per gene.

For each biological sample (Sample, Condition, Replicate) and gene, the technical replicate wells are
averaged (mean Ct).  With efficiency E (2 = 100 %: the product doubles each cycle), a gene's relative
quantity is E^−Ct; it is normalised to the geometric mean of the reference genes' quantities
(Vandesompele et al. 2002) and expressed relative to the control group (Pfaffl 2001; Hellemans et al.
2007).  In log2 units:

    log2 NRQ         = −Ct·log2 E_gene + mean over references (Ct_ref·log2 E_ref)
    log2 fold change = log2 NRQ − mean log2 NRQ of the control group's samples (per gene)

With E = 2 for every gene this is the ΔΔCt method (Livak & Schmittgen 2001): log2 fold change = −ΔΔCt.
Statistics belong on ΔCt or the log2 fold change (or on the fold change compared on a log scale), not on
the fold change itself, which is skewed.
"""

import math

import numpy as np
import pandas as pd

DEFAULTS = {
    "references": [],        # reference (housekeeping) genes
    "control": "",           # the control condition (or sample, when no conditions are named)
    "efficiency": {},        # gene -> E (2.0 = 100 %); missing: 2.0
    "types": ["Sample"],     # well types quantified (Positive control, Calibrator can be added)
    "max_sd": 0.5,           # technical replicates: SD above this (cycles) is flagged
    "max_ct": 35.0,          # Ct above this is flagged (near the detection limit)
    "ntc_gap": 5.0,          # a control within this many cycles of the samples: contamination?
    "tm_tol": 1.0,           # a melt temperature this far (°C) from the gene's median: another product?
    "sheet": "",             # the linked data sheet
}
KEYS = ["Sample", "Condition", "Replicate"]


def spec(s=None):
    out = {k: (list(v) if isinstance(v, list) else dict(v) if isinstance(v, dict) else v)
           for k, v in DEFAULTS.items()}
    out.update({k: v for k, v in (s or {}).items() if k in DEFAULTS})
    return out


def efficiency(s, gene):
    try:
        e = float((s.get("efficiency") or {}).get(gene, 2.0))
    except (TypeError, ValueError):
        e = 2.0
    return e if 1.0 < e <= 2.5 else 2.0


def usable(table, s):
    """The wells that are quantified: their type, not excluded, with a gene and a sample name."""
    t = table
    keep = t["Type"].isin(s["types"]) & ~t["Excluded"].astype(bool) & (t["Gene"].astype(str) != "") & \
        (t["Sample"].astype(str) != "")
    return t[keep].copy()


def group_column(table):
    """'Condition' when conditions are named, else 'Sample' (each sample is its own group)."""
    return "Condition" if (table["Condition"].astype(str) != "").any() else "Sample"


def groups(table):
    col = group_column(table)
    return list(dict.fromkeys(str(v) for v in table[col] if str(v) != ""))


def means(t):
    """Mean Ct per biological sample and gene: Ct, Ct SD, Wells, No Ct (wells without amplification)."""
    rows = []
    for key, g in t.groupby(KEYS + ["Gene"], sort=False):
        ct = g["Ct"].dropna().to_numpy(float)
        rows.append(dict(zip(KEYS + ["Gene"], key), **{
            "Ct": float(ct.mean()) if len(ct) else np.nan,
            "Ct SD": float(ct.std(ddof=1)) if len(ct) > 1 else np.nan,
            "Wells": int(len(ct)), "No Ct": int(g["No Ct"].sum())}))
    return pd.DataFrame(rows, columns=KEYS + ["Gene", "Ct", "Ct SD", "Wells", "No Ct"])


def relative(table, s):
    """(results, notes): one row per biological sample and gene of interest."""
    s = spec(s)
    notes = []
    t = usable(table, s)
    if t.empty:
        raise ValueError("No wells to quantify: name the samples and genes of the wells (Layout).")
    refs = [g for g in s["references"] if g]
    if not refs:
        raise ValueError("Choose the reference gene(s) (Analysis › Reference genes).")
    genes = list(dict.fromkeys(t["Gene"].astype(str)))
    missing = [g for g in refs if g not in genes]
    if missing:
        raise ValueError(f"Reference gene not on the plate (in a named sample well): {', '.join(missing)}.")
    goi = [g for g in genes if g not in refs]
    if not goi:
        raise ValueError("Every gene is a reference gene: there is no gene of interest.")
    m = means(t)
    none = m[m["Wells"] == 0]
    if len(none):
        ex = none.iloc[0]
        notes.append(f"{len(none)} sample × gene without any Ct (no amplification), left out: e.g. "
                     f"{ex['Sample']} · {ex['Gene']}. If the gene is not expressed there, a fold change "
                     "cannot be given.")
    m = m[m["Wells"] > 0]
    gcol = group_column(t)
    if m.empty:
        raise ValueError("No well has a Ct value (no amplification), so nothing can be quantified.")
    m["_unit"] = ["\x1f".join(str(v) for v in row) for row in m[KEYS].itertuples(index=False)]
    lg = {g: math.log2(efficiency(s, g)) for g in genes}
    ref = m[m["Gene"].isin(refs)]
    per = ref.groupby("_unit").agg(n=("Gene", "nunique"))
    complete = set(per.index[per["n"] == len(refs)])
    term = ref[ref["_unit"].isin(complete)].assign(w=lambda d: d["Ct"] * d["Gene"].map(lg)) \
        .groupby("_unit").agg(R=("w", "mean"), RefCt=("Ct", "mean"))
    out = m[m["Gene"].isin(goi)].copy()
    lost = sorted({u for u in out["_unit"] if u not in complete})
    if lost:
        notes.append(f"{len(lost)} sample{'s' if len(lost) > 1 else ''} without a Ct for every reference gene, "
                     f"left out: {', '.join(' '.join(x for x in u.split(chr(31)) if x) for u in lost[:4])}"
                     f"{' …' if len(lost) > 4 else ''}.")
    out = out[out["_unit"].isin(complete)]
    if out.empty:
        raise ValueError("No sample has Ct values for both its genes of interest and the reference genes.")
    out["Reference Ct"] = out["_unit"].map(term["RefCt"])
    out["ΔCt"] = out["Ct"] - out["Reference Ct"]
    out["log2 NRQ"] = -out["Ct"] * out["Gene"].map(lg) + out["_unit"].map(term["R"])
    order = groups(t)
    control = s["control"] if s["control"] in order else (order[0] if order else "")
    if s["control"] and s["control"] not in order:
        notes.append(f"Control '{s['control']}' not found: '{control}' used.")
    ctrl = out[out[gcol].astype(str) == control]
    base = ctrl.groupby("Gene")["log2 NRQ"].mean()
    base_dct = ctrl.groupby("Gene")["ΔCt"].mean()
    absent = [g for g in goi if g not in base.index and g in set(out["Gene"])]
    if absent:
        notes.append(f"No control ({control}) value for {', '.join(absent)}: no fold change for it.")
    out["ΔΔCt"] = out["ΔCt"] - out["Gene"].map(base_dct)
    out["log2 fold change"] = out["log2 NRQ"] - out["Gene"].map(base)
    out["Fold change"] = np.power(2.0, out["log2 fold change"])
    assumed = [g for g in genes if g not in (s.get("efficiency") or {})]
    all_two = all(abs(efficiency(s, g) - 2.0) < 1e-9 for g in genes)
    if assumed and len(assumed) == len(genes):
        notes.append("Efficiency 2.0 (100 %) assumed for every gene (ΔΔCt method). Enter measured "
                     "efficiencies where you have them (from a standard curve or LinRegPCR).")
    elif assumed:
        notes.append(f"Efficiency 2.0 (100 %) assumed for {', '.join(assumed)}.")
    # columns: the sample's names, the gene, the Ct and the results
    used = [k for k in KEYS if (out[k].astype(str) != "").any()]
    cols = used + ["Gene", "Ct", "Ct SD", "Wells", "Reference Ct", "ΔCt"] + (["ΔΔCt"] if all_two else []) + \
        ["log2 fold change", "Fold change"]
    rank = {g: i for i, g in enumerate(order)}
    grank = {g: i for i, g in enumerate(goi)}
    out = out.assign(_g=out[gcol].astype(str).map(rank), _n=out["Gene"].map(grank))
    out = out.sort_values(["_n", "_g"], kind="stable")[cols].reset_index(drop=True)
    if "Replicate" in out:
        num = pd.to_numeric(out["Replicate"], errors="coerce")
        if num.notna().all():
            out["Replicate"] = num.astype(int)
    for c in ("Ct", "Ct SD", "Reference Ct", "ΔCt", "ΔΔCt", "log2 fold change"):
        if c in out:
            out[c] = out[c].astype(float).round(4)
    out["Fold change"] = out["Fold change"].astype(float).round(5)
    return out, notes


def methods(table, s):
    """A paragraph for the methods section."""
    s = spec(s)
    refs = [g for g in s["references"] if g]
    genes = list(dict.fromkeys(usable(table, s)["Gene"].astype(str))) if len(table) else []
    effs = {g: efficiency(s, g) for g in genes}
    two = all(abs(e - 2.0) < 1e-9 for e in effs.values())
    ref_txt = (f"the reference gene {refs[0]}" if len(refs) == 1 else
               f"the geometric mean of the reference genes {', '.join(refs[:-1])} and {refs[-1]} "
               "(Vandesompele et al. 2002)")
    if two:
        how = ("by the 2^−ΔΔCt method (Livak & Schmittgen 2001), assuming an amplification efficiency of "
               "100 % for every gene")
    else:
        given = ", ".join(f"{g} {100 * (e - 1):.0f} %" for g, e in effs.items())
        how = (f"with efficiency correction (Pfaffl 2001; Hellemans et al. 2007), efficiencies: {given}")
    ctrl = s["control"] or "the control group"
    return (f"Relative expression was calculated {how}, normalised to {ref_txt} and expressed relative to "
            f"the mean of {ctrl}. Technical replicate wells were averaged before normalisation.")
