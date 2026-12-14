"""Tests from summary data (mean, SD or SEM, n of each group), e.g. values from a paper or a plate reader.

Two groups: Student's or Welch's t-test.  Three or more: one-way ANOVA with Tukey-Kramer comparisons,
or Welch's ANOVA with Games-Howell comparisons.  The results equal those from the raw values.
"""

import itertools
import math

import numpy as np
from scipy import stats as sstats

TESTS = ["Equal variances (Student's t / ANOVA + Tukey)", "Unequal variances (Welch's t / Welch's ANOVA + Games-Howell)"]


def _check(groups):
    out = []
    for name, mean, err, n, is_sem in groups:
        n = int(n)
        if n < 2 or not np.isfinite(mean) or not np.isfinite(err) or err < 0:
            raise ValueError(f"'{name}': needs a mean, an SD or SEM ≥ 0 and n ≥ 2.")
        sd = err * math.sqrt(n) if is_sem else err
        out.append((str(name), float(mean), float(sd), n))
    if len(out) < 2:
        raise ValueError("Enter at least two groups.")
    return out


def compare(groups, welch=False, alpha=0.05):
    """groups: [(name, mean, SD or SEM, n, is_sem)].  Returns (omnibus dict or None, [comparison dicts])."""
    g = _check(groups)
    k = len(g)
    if k == 2:
        (a, ma, sa, na), (b, mb, sb, nb) = g
        r = sstats.ttest_ind_from_stats(ma, sa, na, mb, sb, nb, equal_var=not welch)
        if welch:
            va, vb = sa * sa / na, sb * sb / nb
            df = (va + vb) ** 2 / (va * va / (na - 1) + vb * vb / (nb - 1))
            se = math.sqrt(va + vb)
        else:
            df = na + nb - 2
            sp = ((na - 1) * sa * sa + (nb - 1) * sb * sb) / df
            se = math.sqrt(sp * (1 / na + 1 / nb))
        diff = ma - mb
        tq = sstats.t.ppf(1 - alpha / 2, df)
        return None, [{"A": a, "B": b, "Difference": diff, "CI low": diff - tq * se, "CI high": diff + tq * se,
                       "t": float(r.statistic), "df": df, "P": float(r.pvalue),
                       "Test": "Welch's t-test" if welch else "Student's t-test"}]
    names = [x[0] for x in g]
    m = np.array([x[1] for x in g])
    sd = np.array([x[2] for x in g])
    n = np.array([x[3] for x in g], dtype=float)
    N = n.sum()
    if not welch:
        grand = float((n * m).sum() / N)
        ssb = float((n * (m - grand) ** 2).sum())
        ssw = float(((n - 1) * sd ** 2).sum())
        dfb, dfw = k - 1, N - k
        msw = ssw / dfw
        F = (ssb / dfb) / msw
        omni = {"Test": "One-way ANOVA", "F": F, "df1": dfb, "df2": dfw, "P": float(sstats.f.sf(F, dfb, dfw))}
        rows = []
        for i, j in itertools.combinations(range(k), 2):
            se = math.sqrt(msw / 2 * (1 / n[i] + 1 / n[j]))
            q = abs(m[i] - m[j]) / se
            p = float(sstats.studentized_range.sf(q, k, dfw))
            qc = float(sstats.studentized_range.ppf(1 - alpha, k, dfw))
            d = float(m[i] - m[j])
            rows.append({"A": names[i], "B": names[j], "Difference": d, "CI low": d - qc * se, "CI high": d + qc * se,
                         "q": q, "df": dfw, "P": min(p, 1.0), "Test": "Tukey-Kramer"})
        return omni, rows
    w = n / sd ** 2
    mw = float((w * m).sum() / w.sum())
    a_num = float((w * (m - mw) ** 2).sum()) / (k - 1)
    lam = float((((1 - w / w.sum()) ** 2) / (n - 1)).sum())
    F = a_num / (1 + 2 * (k - 2) / (k * k - 1) * lam)
    df2 = (k * k - 1) / (3 * lam)
    omni = {"Test": "Welch's ANOVA", "F": F, "df1": k - 1, "df2": df2, "P": float(sstats.f.sf(F, k - 1, df2))}
    rows = []
    v = sd ** 2 / n
    for i, j in itertools.combinations(range(k), 2):
        se2 = v[i] + v[j]
        df = se2 ** 2 / (v[i] ** 2 / (n[i] - 1) + v[j] ** 2 / (n[j] - 1))
        q = abs(m[i] - m[j]) / math.sqrt(se2 / 2)
        p = float(sstats.studentized_range.sf(q, k, df))
        qc = float(sstats.studentized_range.ppf(1 - alpha, k, df))
        d = float(m[i] - m[j])
        half = qc * math.sqrt(se2 / 2)
        rows.append({"A": names[i], "B": names[j], "Difference": d, "CI low": d - half, "CI high": d + half,
                     "q": q, "df": df, "P": min(p, 1.0), "Test": "Games-Howell"})
    return omni, rows
