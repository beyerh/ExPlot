"""Transform and normalise values before plotting, statistics and fitting (as Prism's
"Transform" and "Normalize" analyses).

Order: Y transform (e.g. log10), then normalisation.  Normalisation to a control uses
the mean of the control values within the same stratum: the same group (when the
control is an X category), the same X category (when the control is a group), and,
if chosen, the same replicate experiment (each experiment normalised to its own
control, the usual way to remove day-to-day variation).
"""

import numpy as np
import pandas as pd

Y_TRANSFORMS = ["None", "log10(Y)", "log2(Y)", "ln(Y)", "√Y", "1/Y"]
NORMALIZE = ["None", "% of control", "Fold change vs control", "Difference from control",
             "0–100% (smallest to largest mean)", "% of largest mean"]
NEEDS_REFERENCE = NORMALIZE[1:4]

_FUNCS = {"log10(Y)": np.log10, "log2(Y)": np.log2, "ln(Y)": np.log, "√Y": np.sqrt, "1/Y": lambda v: 1.0 / v}


def reference_options(data, x, hue):
    """[(column, level)] that can serve as the control: X categories and groups (at most 60 each)."""
    opts = []
    for col in (x, hue):
        if col and col in data.columns:
            levels = list(dict.fromkeys(data[col].dropna().tolist()))
            if len(levels) <= 60:
                opts += [(str(col), str(lv)) for lv in levels]
    return opts


def apply(data, x, value, hue, replicate, y_transform="None", normalize="None", reference=None,
          per_replicate=True):
    """Return (data, y-label suffix or prefix function, notes)."""
    notes = []
    d = data.copy()
    label = "{}"
    if y_transform in _FUNCS:
        v = d[value].to_numpy(float)
        bad = (v <= 0) if y_transform != "√Y" else (v < 0)
        if y_transform == "1/Y":
            bad = v == 0
        if bad.any():
            notes.append(f"{int(bad.sum())} value(s) cannot be transformed by {y_transform} "
                         f"({'≤ 0' if y_transform not in ('√Y', '1/Y') else ('< 0' if y_transform == '√Y' else '= 0')})"
                         " and are left out.")
        with np.errstate(all="ignore"):
            d[value] = np.where(bad, np.nan, _FUNCS[y_transform](np.where(bad, 1.0, v)))
        label = y_transform.replace("Y", "{}")
    if normalize == "None":
        return d, label, notes

    strata = [c for c in (x, hue) if c]
    rep = replicate if (per_replicate and replicate and replicate in d.columns) else None
    if normalize in NEEDS_REFERENCE:
        if not reference or reference[0] not in map(str, d.columns):
            raise ValueError("Choose the control for the normalisation (Data › Normalise › Control).")
        rcol = next(c for c in d.columns if str(c) == reference[0])
        level = reference[1]
        keys = [c for c in strata if c != rcol] + ([rep] if rep else [])
        is_ref = d[rcol].astype(str) == level
        if not is_ref.any():
            raise ValueError(f"The control '{level}' is not in '{rcol}'.")
        ref = d[is_ref].groupby(keys, dropna=False)[value].mean() if keys else d.loc[is_ref, value].mean()
        if keys:
            base = d.set_index(keys).index.map(lambda k: ref.get(k, np.nan))
            base = np.asarray(base, float)
        else:
            base = np.full(len(d), float(ref))
        missing = np.isnan(base) & d[value].notna().to_numpy()
        if missing.any():
            notes.append(f"{int(missing.sum())} value(s) have no control in the same "
                         f"{' / '.join(map(str, keys))} and are left out.")
        v = d[value].to_numpy(float)
        with np.errstate(all="ignore"):
            if normalize == "% of control":
                out = 100.0 * v / base
                label = "{} (% of control)"
            elif normalize == "Fold change vs control":
                out = v / base
                label = "{} (fold change)"
            else:
                out = v - base
                label = "Δ {} (vs control)"
        if normalize != "Difference from control" and np.any(np.abs(base[np.isfinite(base)]) < 1e-12):
            notes.append("A control mean is 0: division is not possible there.")
        d[value] = np.where(np.isfinite(out), out, np.nan)
        where = f"'{level}' ({rcol})"
        notes.append(f"Normalised: {normalize.lower()} {where}, using the control mean within each "
                     + (" × ".join(map(str, keys)) if keys else "data set") + ".")
        if normalize != "Difference from control" and rep:
            notes.append("The control mean is exactly 100% (or 1) in every replicate after this normalisation. "
                         "In a SuperPlot (Scatter dot + replicate) the replicate means of the control therefore "
                         "have no variance, and each condition is compared with 100% (or 1) by one-sample "
                         "t-tests instead.")
    else:
        # per series (group) and replicate: smallest / largest mean over X
        keys = [c for c in (hue,) if c] + ([rep] if rep else [])
        groups = d.groupby(keys, dropna=False) if keys else [(None, d)]
        out = pd.Series(np.nan, index=d.index)
        for _, sub in groups:
            means = sub.groupby(x)[value].mean()
            lo, hi = means.min(), means.max()
            if normalize.startswith("0–100"):
                out[sub.index] = 100.0 * (sub[value] - lo) / (hi - lo) if hi > lo else np.nan
            else:
                out[sub.index] = 100.0 * sub[value] / hi if hi else np.nan
        d[value] = out
        label = "{} (%)" if normalize.startswith("0–100") else "{} (% of max)"
        notes.append(f"Normalised: {normalize}, computed separately for each "
                     + (" × ".join(map(str, keys)) if keys else "data set") + ".")
    return d, label, notes
