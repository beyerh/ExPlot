"""Relative qPCR quantification by the ΔΔCt method (Livak & Schmittgen 2001).

From a long table of Ct values (one well per row):
1. technical replicates of a sample and gene are averaged (mean Ct);
2. ΔCt = Ct(gene) − Ct(reference); with several reference genes their mean Ct is used (the same as
   the geometric mean of their quantities, as geNorm recommends);
3. ΔΔCt = ΔCt − mean ΔCt of the control group's samples (per gene);
4. relative expression = E^−ΔΔCt, E = 2 for 100 % efficiency.
Statistics belong on ΔCt or −ΔΔCt (log scale), not on the fold change itself.
"""

import numpy as np
import pandas as pd

EACH_SAMPLE = "(each sample is its own group)"


def calculate(df, sample, target, ct, references, group=None, control=None, efficiency=2.0):
    """Returns (result DataFrame, list of notes).  One row per biological sample and gene of interest."""
    if not references:
        raise ValueError("Choose at least one reference (housekeeping) gene.")
    d = df[[c for c in {sample, target, ct, group} if c]].copy()
    d[ct] = pd.to_numeric(d[ct], errors="coerce")
    notes = []
    undetermined = int(d[ct].isna().sum())
    if undetermined:
        notes.append(f"{undetermined} wells without a Ct (Undetermined or empty) left out.")
    d = d.dropna(subset=[ct])
    d[target] = d[target].astype(str)
    d[sample] = d[sample].astype(str)
    refs = [str(r) for r in references]
    unknown = [r for r in refs if r not in set(d[target])]
    if unknown:
        raise ValueError(f"Reference gene not found: {', '.join(unknown)}")
    keys = [sample] + ([group] if group else [])
    mean = d.groupby(keys + [target], sort=False)[ct].agg(["mean", "std", "count"]).reset_index()
    spread = mean[(mean["count"] > 1) & (mean["std"] > 0.5)]
    if len(spread):
        notes.append(f"{len(spread)} technical replicate sets differ by SD > 0.5 cycles "
                     f"(e.g. {spread.iloc[0][sample]}, {spread.iloc[0][target]}): check the wells.")
    if group:
        g_per_s = mean.groupby(sample)[group].nunique()
        if (g_per_s > 1).any():
            raise ValueError(f"Sample '{g_per_s[g_per_s > 1].index[0]}' is in more than one group.")
    ref = mean[mean[target].isin(refs)]
    ref_ct = ref.groupby(sample)["mean"].agg(["mean", "count"])
    complete = ref_ct[ref_ct["count"] == len(refs)]["mean"]
    if len(complete) < len(ref_ct):
        notes.append(f"{len(ref_ct) - len(complete)} samples miss a reference gene and are left out.")
    goi = mean[~mean[target].isin(refs)].copy()
    if goi.empty:
        raise ValueError("No genes of interest: every gene is a reference gene.")
    goi["Reference Ct"] = goi[sample].map(complete)
    goi = goi.dropna(subset=["Reference Ct"])
    goi = goi.rename(columns={"mean": "Ct (mean)", "count": "Wells"})
    goi["ΔCt"] = goi["Ct (mean)"] - goi["Reference Ct"]
    gcol = group if group else sample
    if control is None:
        control = goi[gcol].iloc[0]
    ctrl = goi[goi[gcol].astype(str) == str(control)].groupby(target)["ΔCt"].mean()
    if ctrl.empty:
        raise ValueError(f"No samples of the control group '{control}'.")
    goi["Control ΔCt"] = goi[target].map(ctrl)
    lacking = goi[goi["Control ΔCt"].isna()][target].unique()
    if len(lacking):
        notes.append(f"No control value for {', '.join(map(str, lacking))}: left out.")
    goi = goi.dropna(subset=["Control ΔCt"])
    goi["ΔΔCt"] = goi["ΔCt"] - goi["Control ΔCt"]
    goi["Relative expression"] = float(efficiency) ** (-goi["ΔΔCt"])
    goi["log2 relative expression"] = -goi["ΔΔCt"] * np.log2(float(efficiency))
    cols = [sample] + ([group] if group else []) + [target, "Wells", "Ct (mean)", "Reference Ct", "ΔCt",
                                                    "ΔΔCt", "Relative expression", "log2 relative expression"]
    out = goi[cols].rename(columns={sample: "Sample", target: "Gene"} | ({group: "Group"} if group else {}))
    return out.reset_index(drop=True), notes
