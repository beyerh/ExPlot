"""A first guess of the graph type and its columns from the layout of a sheet.

Only the shape of the data is used (which columns are numbers, categories, 0/1, counts or IDs, and
how they combine), plus a few common column names (time, event, replicate).  The result is a draft:
the user changes whatever is wrong.  Kept free of Qt so it can be tested on its own.
"""

import re

import warnings

import numpy as np
import pandas as pd

REPLICATE_WORDS = re.compile(r"(?i)\b(rep|replicate|experiment|exp|animal|mouse|mice|rat|donor|patient|"
                             r"subject|batch|run|day|biological|culture|litter)\b|^(rep|exp|n)[ _]?\d*$")
TIME_WORDS = re.compile(r"(?i)\b(time|times|day|days|week|weeks|month|months|year|years|hour|hours|h|d|"
                        r"survival|follow[- ]?up|age|lifespan|duration)\b")
EVENT_WORDS = re.compile(r"(?i)\b(event|events|death|dead|died|status|censor|censored|outcome|relapse|"
                         r"failure|alive)\b")
COUNT_WORDS = re.compile(r"(?i)\b(n|count|counts|number|frequency|freq|total)\b")
ERROR_WORDS = re.compile(r"(?i)^\s*(sd|s\.d\.|sem|s\.e\.m\.|se|std|stdev|st\.? ?dev\.?|standard (deviation|error)"
                         r"|error|err)\b")
N_WORDS = re.compile(r"(?i)^\s*(n|count|replicates|wells|n \(.*\))\s*$")
CT_WORDS = re.compile(r"(?i)^\s*(ct|cq|c\(t\)|ct mean|cq mean|cт)\s*$")
TARGET_WORDS = re.compile(r"(?i)\b(target|gene|detector|primer|assay)\b")
# experiments, runs, plates (not subjects such as donors or animals, whose values are joined by lines)
EXPERIMENT_WORDS = re.compile(r"(?i)\b(rep|replicate|replicates|experiment|exp|batch|run|day|biological|"
                              r"culture|plate|independent)\b|^(rep|exp)[ _]?\d*$")
SAMPLE_WORDS = re.compile(r"(?i)\b(sample|sample name|well name)\b")


def _numeric(s):
    return pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s)


def _is_id(s, n):
    """A running number or label per row (embryo 1, 2, 3 …): never a value to plot."""
    v = s.dropna()
    if len(v) < max(8, 0.9 * n) or v.nunique() != len(v):
        return False
    if _numeric(v):                          # 1, 2, 3 … (a measurement is not a running number)
        return bool(np.allclose(np.diff(v.to_numpy(float)), 1))
    return True


def _is_binary(s):
    v = s.dropna()
    return _numeric(v) and len(v) > 0 and set(np.unique(v)) == {0, 1}


def _factor(s, n):
    """A column of categories: text, or a few whole numbers repeated (plate column 1 … 5)."""
    v = s.dropna()
    k = v.nunique()
    if not _numeric(v):
        return 1 <= k < max(2, len(v))
    return 2 <= k <= 12 and np.allclose(v, np.round(v)) and len(v) >= 3 * k


def _log_steps(x):
    """X values spaced by factors (1, 3, 10, 30 … or 2-fold dilutions) over at least two decades: a
    logarithmic axis shows them evenly (dose response, dilution series). Zero and negative values: no."""
    v = np.unique(pd.to_numeric(x, errors="coerce").dropna().to_numpy(float))
    if len(v) < 4 or v[0] <= 0 or v[-1] / v[0] < 100:
        return False
    ratios = v[1:] / v[:-1]
    steps = np.diff(v)
    # factor steps: the ratios stay similar while the steps themselves grow (not evenly spaced)
    return bool(np.median(ratios) >= 1.5 and steps[-1] / steps[0] >= 10)


def guess(df):
    """{"kind", "x", "y": [...], "group", "replicate", "heat_mode", "y2": [...], "why"} for ``df``."""
    n = len(df)
    cols = list(df.columns)
    ids = [c for c in cols if _is_id(df[c], n)]
    numeric = [c for c in cols if _numeric(df[c])]
    # replicates numbered 1, 2, 3 (a plate's 'Replicate', an 'Experiment' column) name replicates, not values
    for c in list(numeric):
        v = pd.to_numeric(df[c], errors="coerce").dropna()
        if (REPLICATE_WORDS.search(str(c)) and len(numeric) > 1 and len(v) and np.allclose(v, np.round(v))
                and v.nunique() <= max(2, n // 2)):          # one experiment (all 1) too
            numeric.remove(c)
    text = [c for c in cols if c not in numeric]
    binary = [c for c in numeric if _is_binary(df[c])]
    levels = {c: df[c].dropna().nunique() for c in cols}
    cats = [c for c in text if c not in ids and levels[c] >= 2]           # informative text factors
    const_text = [c for c in text if levels[c] == 1]
    values = [c for c in numeric if c not in binary and c not in ids]
    out = {"kind": None, "x": None, "y": [], "group": None, "replicate": None, "heat_mode": None, "y2": [],
           "why": "", "error": None, "tip": "", "design": ""}
    reps = [c for c in cats if REPLICATE_WORDS.search(str(c))]      # experiments, animals, donors …

    # --- summary values: a mean with its SD or SEM per row (from a paper or another program)
    errs = [c for c in values if ERROR_WORDS.search(str(c))]
    if errs and cats:
        means = [c for c in values if c not in errs and not N_WORDS.search(str(c))]
        if means:
            out.update(kind="Bar", x=cats[0], y=means[:1], error=errs[0],
                       why=f"means with their '{errs[0]}'",
                       tip="Only summary values: Analyze › t-test or ANOVA from mean, SD and n tests them.")
            return out

    # --- qPCR results (qPCR tab, ΔΔCt): fold change per gene and condition
    fold = next((c for c in values if str(c).strip().lower() == "fold change"), None)
    if fold is not None and "Gene" in cols:
        cond = next((c for c in ("Condition", "Sample") if c in cols and levels[c] >= 2), None)
        many = levels["Gene"] > 1
        out.update(kind="Bar", x="Gene" if many or cond is None else cond, y=[fold], group=cond if many else None,
                   why="qPCR fold changes",
                   tip="Fold changes: the statistics compare their logarithms (log2 fold change, ΔΔCt), as usual for qPCR")
        return out

    # --- qPCR: Ct values per sample and target gene
    ct = next((c for c in values if CT_WORDS.search(str(c))), None)
    target = next((c for c in cats if TARGET_WORDS.search(str(c))), None)
    if ct is not None and target is not None:
        sample = next((c for c in cats if c != target and SAMPLE_WORDS.search(str(c))), None)
        cond = next((c for c in cats if c not in (target, sample)), None)
        out.update(kind="Bar", x=target, y=[ct], group=cond, replicate=sample, why=f"Ct values per '{target}'",
                   tip="Ct values: Analyze › qPCR relative expression from Ct values turns them into fold changes (ΔΔCt).")
        return out

    # --- survival: a time column and a 0/1 event column
    if binary and values:
        ev = next((c for c in binary if EVENT_WORDS.search(str(c))), None)
        tm = next((c for c in values if TIME_WORDS.search(str(c))), None)
        if ev is not None or tm is not None:
            ev = ev or binary[0]
            tm = tm or values[0]
            if (df[tm].dropna() >= 0).all():
                grp = next((c for c in cats if 2 <= levels[c] <= 10), None)
                out.update(kind="Survival", x=tm, y=[ev], group=grp,
                           why=f"time '{tm}' and 0/1 event '{ev}'")
                return out

    # --- contingency: two category columns, and either a count per cell or one row per subject
    if len(cats) >= 2:
        a, b = cats[0], cats[1]
        cells = levels[a] * levels[b]
        counts = [c for c in values if (df[c].dropna() >= 0).all() and np.allclose(df[c].dropna(),
                                                                                   np.round(df[c].dropna()))]
        # a column of experiments or animals means measurements per replicate, not counts
        if counts and n == cells and not df.duplicated([a, b]).any() and not (reps and not any(
                COUNT_WORDS.search(str(c)) for c in counts)):
            cnt = next((c for c in counts if COUNT_WORDS.search(str(c))), counts[0])
            out.update(kind="Contingency", x=a, group=b, y=[cnt], why=f"counts of '{b}' per '{a}'")
            return out
        if not values and levels[b] <= 10:
            out.update(kind="Contingency", x=a, group=b, why=f"'{b}' counted per '{a}'")
            return out

    # --- correlation heatmap: many measurement columns, no categories and no X axis
    if len(values) >= 3 and not cats and not _numeric(df[cols[0]]):
        out.update(kind="Heatmap", heat_mode="Correlation (Pearson)", x=cols[0], y=list(values),
                   why=f"{len(values)} measurement columns")
        stems = {re.sub(r"[\s_\-.]*\d+$", "", str(c)) for c in values}
        if n >= 30 and 2 <= len(stems) <= len(values) / 2:       # replicate columns of a few conditions
            out["tip"] = ("Many rows with replicate columns (genes, proteins): Analyze › Many t-tests and volcano "
                          "plot tests every row.")
        return out

    # --- heatmap of means: two factors with many levels each (a plate, a drug screen)
    factors = cats + [c for c in numeric if c not in cats and c not in ids and _factor(df[c], n)
                      and c != (values[-1] if values else None)]
    value_cols = [c for c in values if c not in factors]
    if len(factors) >= 2 and value_cols:
        a, b = factors[0], factors[1]
        if min(levels[a], levels[b]) >= 5 and levels[a] * levels[b] >= 25:
            out.update(kind="Heatmap", heat_mode="Mean per X and group", x=a, group=b, y=[value_cols[0]],
                       why=f"'{value_cols[0]}' per '{a}' × '{b}'")
            return out

    # --- XY: a numeric first column (dose, time, concentration …)
    first = cols[0]
    if ((first in numeric and first not in binary and levels[first] >= 5 and not (first in ids and cats))
            or (not text and len(values) >= 2)) and [c for c in values if c != first]:   # X and some Y
        ys = [c for c in values if c != first]
        groups = [c for c in cats if c not in reps]
        grp = groups[0] if groups else (None if reps else (cats[0] if cats else None))
        if reps:                            # several animals per curve: their mean ± error, n = animals
            out["replicate"] = reps[0]
        ys = ys if len(ys) > 1 and not grp else ys[:1]
        out.update(kind="XY", x=first, y=ys, group=grp, why=f"numeric X '{first}'")
        if _log_steps(df[first]):           # doses, dilutions: X spaced by factors over decades
            out.update(log_x=True, why=f"numeric X '{first}' in steps by a factor: logarithmic X")
        if len(ys) >= 2:                    # very different scales: a second Y axis
            with np.errstate(all="ignore"), warnings.catch_warnings():
                warnings.simplefilter("ignore", RuntimeWarning)      # an empty column has no median
                med = {c: np.nanmedian(np.abs(df[c].to_numpy(float))) for c in ys}
            ref = med[ys[0]]
            far = [c for c in ys[1:] if ref > 0 and med[c] > 0 and max(med[c] / ref, ref / med[c]) >= 10]
            if far:
                out.update(kind="XY two Y axes", y2=far, why=f"'{', '.join(map(str, far))}' on another scale")
        elif grp and ys:                    # one value column, groups on very different scales
            with np.errstate(all="ignore"), warnings.catch_warnings():
                warnings.simplefilter("ignore", RuntimeWarning)
                med = df.assign(_v=df[ys[0]].abs()).groupby(grp, sort=False)["_v"].median().dropna()
            if 2 <= len(med) <= 6 and med.iloc[0] > 0:
                ref = med.iloc[0]
                far = [str(k) for k, v in med.items() if v > 0 and max(v / ref, ref / v) >= 10]
                if far:
                    out.update(kind="XY two Y axes", y2=far,
                               why=f"'{grp}' {', '.join(far)} on another scale")
        return out

    # --- histogram: one measurement and no categories along X
    if len(values) == 1 and n >= 30 and (not cats or (const_text and cols.index(const_text[0]) < cols.index(cats[0])
                                                     and len(cats) == 1)):
        out.update(kind="Histogram", x=const_text[0] if const_text else values[0], y=values,
                   group=cats[0] if cats else None, why=f"the distribution of '{values[0]}'")
        return out

    # --- categories: bar or scatter dot, with groups, replicates or paired subjects
    if not cats:
        x = const_text[0] if const_text else cols[0]
        out.update(kind="Bar", x=x, y=values[:1] or numeric[:1], why="one category")
        return out
    subject = None
    for c in cats:                          # one value per subject and condition: paired data
        others = [o for o in cats if o != c]
        if others and REPLICATE_WORDS.search(str(c)) or (others and levels[c] > levels[others[0]] and
                                                         levels[c] >= 4 and values and
                                                         not df.duplicated([c, others[0]]).any()):
            subject = c
            break
    rest = [c for c in cats if c != subject]
    x = rest[0] if rest else cats[0]
    group = rest[1] if len(rest) > 1 else None
    if subject and group:                   # subjects in one factor and measured at every level of the other
        d = df.dropna(subset=[subject, x, group])
        per_subject = {c: d.groupby(subject)[c].nunique() for c in (x, group)}
        for within, between in ((x, group), (group, x)):
            if (per_subject[between] == 1).all() and (per_subject[within] == levels[within]).all():
                x, group = within, between
                out["design"] = "two-way repeated measures"
                break
    if group and REPLICATE_WORDS.search(str(group)) and not subject:
        subject, group = group, None        # e.g. 'Experiment': replicates, not a comparison group
    if len(values) > 1:                     # a count of wells or animals beside the values is not one of them
        values = [c for c in values if not N_WORDS.search(str(c))] or values
    ys = values if not group else values[:1]   # several value columns without groups: side by side
    kind = "Scatter dot" if subject else "Bar"
    if subject and EXPERIMENT_WORDS.search(str(subject)) and not out["design"]:
        keys = [c for c in (x, group, subject) if c]
        if not df.dropna(subset=keys).duplicated(keys).any() or "Well" in df.columns:
            # one value per experiment and condition, or wells of a plate (technical replicates): bars of the
            # experiment means
            kind = "Bar"
    out.update(kind=kind, x=x, y=ys or numeric[:1], group=group,
               replicate=subject, why=(f"the same {subject} at every {x}, in groups of {group}"
                                       if out["design"] else f"replicates or subjects in '{subject}'" if subject
                                       else "categories"))
    return out
