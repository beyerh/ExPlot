"""Many two-group tests at once (one per gene, protein or feature), corrected for multiple testing, with the
fold change of each - the numbers behind a volcano plot.

Tests: Welch's t-test (default, as Prism), Student's t-test, Mann-Whitney.  Correction (statsmodels):
Benjamini-Hochberg FDR, the two-stage step-up of Benjamini, Krieger & Yekutieli (Prism's default), or
Holm-Šídák (controls the chance of any false positive).  Fold change: log2 of the ratio of the means
(values on a linear scale) or the difference of the means (values already log-transformed, e.g. Ct or
log2 intensities).
"""

import math

import numpy as np
import pandas as pd
from scipy import stats as sstats
from statsmodels.stats.multitest import multipletests

TESTS = ["Welch's t-test (unequal variances)", "Student's t-test (equal variances)", "Mann-Whitney (non-parametric)"]
CORRECTIONS = {"FDR: two-stage step-up (Benjamini, Krieger, Yekutieli)": "fdr_tsbky",
               "FDR: Benjamini-Hochberg": "fdr_bh",
               "Holm-Šídák (any false positive)": "holm-sidak"}
FOLDS = ["log2 ratio of means (linear values)", "Difference of means (values already logged)"]


def run(features, test=TESTS[0], correction=next(iter(CORRECTIONS)), q=0.05, fold=FOLDS[0], min_fold=0.0):
    """features: [(name, values of A, values of B)].  B is compared with A: fold change = B over A.
    Returns a DataFrame, one row per feature, in input order."""
    rows = []
    for name, a, b in features:
        a = np.asarray(pd.to_numeric(pd.Series(a), errors="coerce"), float)
        b = np.asarray(pd.to_numeric(pd.Series(b), errors="coerce"), float)
        a, b = a[np.isfinite(a)], b[np.isfinite(b)]
        row = {"Feature": name, "n A": len(a), "n B": len(b),
               "Mean A": a.mean() if len(a) else np.nan, "Mean B": b.mean() if len(b) else np.nan}
        p = np.nan
        if len(a) >= 2 and len(b) >= 2 and (np.ptp(a) > 0 or np.ptp(b) > 0):
            if test.startswith("Mann"):
                from .stats import mann_whitney
                p = float(mann_whitney(b, a).pvalue)
            else:
                p = float(sstats.ttest_ind(b, a, equal_var=test.startswith("Student")).pvalue)
        if fold.startswith("log2"):
            ma, mb = row["Mean A"], row["Mean B"]
            fc = math.log2(mb / ma) if ma > 0 and mb > 0 else np.nan
            row["log2 fold change"] = fc
        else:
            row["Difference"] = row["Mean B"] - row["Mean A"]
        row["P"] = p
        rows.append(row)
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    ok = df["P"].notna().to_numpy()
    df["q (adjusted P)"] = np.nan
    reject_all = np.zeros(len(df), bool)
    if ok.any():
        method = CORRECTIONS.get(correction, correction)
        reject, padj, _, _ = multipletests(df.loc[ok, "P"].to_numpy(), alpha=q, method=method)
        df.loc[ok, "q (adjusted P)"] = padj
        reject_all[ok] = reject
    effect = "log2 fold change" if "log2 fold change" in df.columns else "Difference"
    df["-log10 P"] = -np.log10(df["P"])
    sig = reject_all & (df[effect].abs() >= min_fold).to_numpy()
    df["Result"] = np.where(sig & (df[effect] > 0), "Up", np.where(sig & (df[effect] < 0), "Down", "Not significant"))
    return df


def features_long(df, feature, group, value, a, b):
    """From a long table (one value per row): [(feature, values of a, values of b)]."""
    out = []
    for name, part in df.groupby(feature, sort=False, dropna=True):
        out.append((name, part.loc[part[group] == a, value].to_numpy(), part.loc[part[group] == b, value].to_numpy()))
    return out


def features_wide(df, feature, cols_a, cols_b):
    """From a wide table (one row per feature, replicates in columns)."""
    names = df[feature] if feature in df.columns else pd.Series(range(1, len(df) + 1))
    return [(n, df.loc[i, cols_a].to_numpy(), df.loc[i, cols_b].to_numpy()) for i, n in zip(df.index, names)]
