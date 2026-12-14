"""Round 2 of the comparison with R (tests/test_reference_r.py): 73 data sets simulated once (seed 7777) in many
designs: 2-6 groups, n 3-30, equal and unequal sizes and spreads, normal, skewed and tied values; paired and
repeated measures (3-20 subjects, sphericity violated or not); two-way designs from 2x2 to 5x2, balanced or
not; split-plot designs; one-sample tests; tables; survival; correlation; Grubbs; 4PL fits; many t-tests.

Importing it computes ExPlot's results from data/ into ``out``. REGENERATE=1 python explot_side.py makes new
data (then run r_side.R here to get R's results).
"""
import itertools
import json
import os
import sys
import warnings

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
warnings.filterwarnings("ignore")
from explot.core import stats as es              # noqa: E402
from explot.core import outliers, multi_t        # noqa: E402
from explot import curvefit, models               # noqa: E402
from explot.kinds import survival, contingency    # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
D = os.path.join(HERE, "data")
REGEN = bool(os.environ.get("REGENERATE"))
if REGEN:
    os.makedirs(D, exist_ok=True)
rng = np.random.default_rng(7777)
out, manifest = {}, []


def put(k, v):
    if v is None:
        out[k] = None
    elif np.isscalar(v):
        out[k] = float(v)
    else:
        out[k] = [float(x) if x is not None else float("nan") for x in v]


def save(sid, kind, df, **meta):
    if REGEN:
        df.to_csv(os.path.join(D, f"{sid}.csv"), index=False)
    manifest.append({"id": sid, "kind": kind, **meta})
    return pd.read_csv(os.path.join(D, f"{sid}.csv"))


def draw(n, mu, sd, shape):
    if shape == "lognormal":
        return np.exp(rng.normal(np.log(mu), sd / mu, n))
    v = rng.normal(mu, sd, n)
    return np.round(v) if shape == "ties" else v


def comps(res):
    return {(f"{c.category}|" if c.category is not None else "") + f"{c.group1}-{c.group2}": c for c in res.comparisons}


G = [f"G{i + 1}" for i in range(9)]

# ------------------------------------------------------------------ one-way, independent groups
ONEWAY = [  # (k, ns, sds, shape, effect)
    (2, [3, 3], [1, 1], "normal", 1.5), (2, [5, 9], [1, 3], "normal", 2.0), (2, [12, 15], [2, 2], "lognormal", 1.0),
    (2, [8, 8], [2, 2], "ties", 2.0), (2, [20, 25], [1, 4], "normal", 1.0), (2, [4, 10], [1, 3], "lognormal", 3.0),
    (2, [30, 30], [3, 3], "ties", 1.0), (2, [6, 7], [1, 1], "normal", 0.0),
    (3, [3, 3, 3], [1, 1, 1], "normal", 2.0), (3, [4, 6, 9], [0.5, 2, 4], "normal", 1.5),
    (4, [3, 3, 4, 3], [1, 2, 0.5, 3], "normal", 2.0), (4, [10, 10, 10, 10], [2, 2, 2, 2], "lognormal", 1.0),
    (5, [6, 4, 8, 5, 7], [1, 3, 1, 2, 4], "normal", 1.5), (5, [5, 5, 5, 5, 5], [2, 2, 2, 2, 2], "ties", 2.0),
    (6, [3, 4, 3, 5, 4, 3], [1, 2, 1, 3, 1, 2], "normal", 2.0), (6, [15] * 6, [1] * 6, "normal", 0.4),
    (3, [20, 25, 30], [2, 3, 5], "lognormal", 1.0), (4, [6, 6, 6, 6], [3, 3, 3, 3], "ties", 1.0),
    (3, [5, 5, 5], [1, 1, 1], "normal", 0.0),
]
for i, (k, ns, sds, shape, eff) in enumerate(ONEWAY):
    sid = f"ow{i:02d}"
    mus = 20 + eff * rng.normal(0, 1, k)
    df = pd.DataFrame({"g": np.repeat(G[:k], ns),
                       "v": np.concatenate([draw(n, m, s, shape) for n, m, s in zip(ns, mus, sds)])})
    df = save(sid, "oneway", df, k=k)
    pairs = [f"{a}-{b}" for a, b in itertools.combinations(G[:k], 2)]
    if k == 2:
        for t, key in (("Student's t-test (unpaired, equal variances)", "student"),
                       ("Welch's t-test (unpaired, unequal variances)", "welch"),
                       ("Mann-Whitney U test (non-parametric)", "mwu")):
            for alt in ("two-sided", "greater"):
                c = es.calculate_statistics(df, "g", "v", settings={"test_type": t, "alternative": alt}).comparisons[0]
                suffix = "" if alt == "two-sided" else "_greater"
                put(f"{sid}.{key}{suffix}.p", c.p_value)
                if alt == "two-sided":
                    put(f"{sid}.{key}.est", [c.difference, c.ci_low, c.ci_high])
        continue
    for an, key in (("One-way ANOVA", "anova"), ("Welch's ANOVA", "welch_anova"),
                    ("Kruskal-Wallis H test (non-parametric)", "kw")):
        o = es.calculate_statistics(df, "g", "v", settings={"anova_type": an, "posthoc_type": "Tukey's HSD"}).omnibus[0]
        put(f"{sid}.{key}", [o.statistic, o.p_value])
    for ph, an, key in (("Tukey's HSD", "One-way ANOVA", "tukey"), ("Games-Howell", "Welch's ANOVA", "gh"),
                        ("Tamhane's T2", "Welch's ANOVA", "t2"), ("Dunnett's T3", "Welch's ANOVA", "t3"),
                        ("Scheffe's test", "One-way ANOVA", "scheffe"),
                        ("Dunn's test", "Kruskal-Wallis H test (non-parametric)", "dunn"),
                        ("Conover's test (non-parametric)", "Kruskal-Wallis H test (non-parametric)", "conover"),
                        ("Nemenyi test (non-parametric)", "Kruskal-Wallis H test (non-parametric)", "nemenyi")):
        r = comps(es.calculate_statistics(df, "g", "v", settings={"anova_type": an, "posthoc_type": ph}))
        put(f"{sid}.{key}.p", [r[p].p_value for p in pairs])
        if key in ("tukey", "gh", "t3", "t2"):
            put(f"{sid}.{key}.ci", [r[p].ci_low for p in pairs] + [r[p].ci_high for p in pairs])
    ctl = {"comparisons": es.COMPARE_CONTROL, "control": "G1"}
    for an, key in (("One-way ANOVA", "dunnett"), ("Kruskal-Wallis H test (non-parametric)", "dunn_ctl"),
                    ("Welch's ANOVA", "t3_ctl")):
        r = comps(es.calculate_statistics(df, "g", "v", settings={"anova_type": an, **ctl}))
        put(f"{sid}.{key}.p", [r[f"G1-{g}"].p_value for g in G[1:k]])
        if key == "dunnett":
            put(f"{sid}.dunnett.ci", [r[f"G1-{g}"].ci_low for g in G[1:k]] + [r[f"G1-{g}"].ci_high for g in G[1:k]])

# ------------------------------------------------------------------ paired / repeated measures
PAIRED = [  # (k, subjects, shape, sphericity violated)
    (2, 3, "normal", False), (2, 6, "normal", False), (2, 12, "ties", False), (2, 20, "lognormal", False),
    (3, 4, "normal", False), (3, 8, "normal", True), (4, 6, "normal", True), (4, 15, "ties", False),
    (5, 5, "normal", False), (5, 10, "lognormal", True), (3, 20, "normal", True),
]
for i, (k, n, shape, viol) in enumerate(PAIRED):
    sid = f"rm{i:02d}"
    subj = rng.normal(0, 4, n)
    eff = rng.normal(0, 1.5, k)
    rows = []
    for s in range(n):
        for j in range(k):
            sd = 0.5 + (1.5 * j if viol else 0.6)
            v = 50 + subj[s] + eff[j] + rng.normal(0, sd)
            if shape == "lognormal":
                v = np.exp(v / 15)
            elif shape == "ties":
                v = np.round(v)
            rows.append((f"S{s + 1:02d}", G[j], v))
    df = save(sid, "paired", pd.DataFrame(rows, columns=["s", "g", "v"]), k=k)
    pairs = [f"{a}-{b}" for a, b in itertools.combinations(G[:k], 2)]
    if k == 2:
        for t, key in (("Paired t-test", "paired"), (es.RATIO_PAIRED, "ratio"),
                       ("Wilcoxon signed-rank test (non-parametric)", "wsr")):
            c = es.calculate_statistics(df, "g", "v", settings={"test_type": t, "subject_col": "s"}).comparisons[0]
            put(f"{sid}.{key}.p", c.p_value)
            put(f"{sid}.{key}.est", [c.difference, c.ci_low, c.ci_high])
        continue
    r = es.calculate_statistics(df, "g", "v", settings={"anova_type": "Repeated measures ANOVA",
                                                         "posthoc_type": es.PAIRED_POSTHOC, "subject_col": "s"})
    o = r.omnibus[0]
    put(f"{sid}.rm", [o.statistic, o.extra["Greenhouse-Geisser epsilon"], o.extra["p (Greenhouse-Geisser)"],
                      o.extra["p (sphericity assumed)"]])
    rc = comps(r)
    put(f"{sid}.rm_pairs.p_raw", [rc[p].p_unadjusted for p in pairs])
    put(f"{sid}.rm_pairs.p", [rc[p].p_value for p in pairs])
    for ph, key in (("Conover's test (non-parametric)", "fr_conover"), ("Nemenyi test (non-parametric)", "fr_nemenyi")):
        r = es.calculate_statistics(df, "g", "v", settings={"anova_type": "Friedman test (non-parametric)",
                                                             "posthoc_type": ph, "subject_col": "s"})
        put(f"{sid}.friedman", [r.omnibus[0].statistic, r.omnibus[0].p_value])
        put(f"{sid}.{key}.p", [comps(r)[p].p_value for p in pairs])

# ------------------------------------------------------------------ two-way, independent
TWOWAY = [  # (categories, groups, n per cell (int or range), interaction)
    (2, 2, 4, False), (3, 2, (3, 6), True), (4, 3, 5, True), (2, 4, (3, 8), False), (5, 2, 3, True),
    (3, 3, (4, 9), False), (2, 3, 10, True),
]
for i, (a, b, n, inter) in enumerate(TWOWAY):
    sid = f"tw{i:02d}"
    cats, grps = [f"C{j + 1}" for j in range(a)], G[:b]
    ce, ge = rng.normal(0, 2, a), rng.normal(0, 1.5, b)
    rows = []
    for ci, c in enumerate(cats):
        for gi, g in enumerate(grps):
            m = n if isinstance(n, int) else int(rng.integers(n[0], n[1] + 1))
            for _ in range(m):
                rows.append((c, g, 30 + ce[ci] + ge[gi] + (rng.normal(0, 1.5) if inter else 0) * (gi > 0)
                             + rng.normal(0, 1.5)))
    df = save(sid, "twoway", pd.DataFrame(rows, columns=["cat", "grp", "v"]), a=a, b=b)
    r = es.calculate_statistics(df, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY})
    put(f"{sid}.anova", [x for o in r.omnibus for x in (o.statistic, o.p_value)])     # interaction, cat, grp
    rc = comps(r)
    n_cat = a
    undo = (lambda p: 1 - (1 - p) ** (1 / n_cat)) if n_cat > 1 else (lambda p: p)
    if b == 2:
        put(f"{sid}.sidak.p_raw", [rc[f"{c}|G1-G2"].p_unadjusted for c in cats])
    else:
        gp = list(itertools.combinations(grps, 2))
        put(f"{sid}.tukey.p_within", [undo(rc[f"{c}|{x}-{y}"].p_value) for c in cats for x, y in gp])
        r2 = comps(es.calculate_statistics(df, "cat", "v", "grp", settings={
            "grouped_analysis": es.GROUPED_TWO_WAY, "comparisons": es.COMPARE_CONTROL, "control": "G1"}))
        put(f"{sid}.dunnett.p_within", [undo(r2[f"{c}|G1-{g}"].p_value) for c in cats for g in grps[1:]])
    if b == 2:
        r3 = comps(es.calculate_statistics(df, "cat", "v", "grp", settings={
            "grouped_analysis": es.GROUPED_SEPARATE_HOLM, "test_type": "Welch's t-test (unpaired, unequal variances)"}))
        put(f"{sid}.sep_holm.p", [r3[f"{c}|G1-G2"].p_value for c in cats])
        put(f"{sid}.sep_holm.p_raw", [r3[f"{c}|G1-G2"].p_unadjusted for c in cats])

# ------------------------------------------------------------------ two-way repeated measures (split plot)
SPLIT = [((5, 5), 3), ((4, 6, 5), 4), ((8, 6), 5), ((3, 3), 3), ((6, 6, 6), 2)]
for i, (sizes, w) in enumerate(SPLIT):
    sid = f"sp{i:02d}"
    rows = []
    slopes = rng.normal(1, 0.6, len(sizes))
    for gi, m in enumerate(sizes):
        for s in range(m):
            base = rng.normal(20, 2)
            for t in range(w):
                rows.append((f"{G[gi]}S{s}", G[gi], f"T{t + 1}", base + slopes[gi] * t + rng.normal(0, 0.5 + 0.3 * t)))
    df = save(sid, "split", pd.DataFrame(rows, columns=["subj", "grp", "time", "v"]), groups=len(sizes), w=w)
    r = es.calculate_statistics(df, "time", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM,
                                                                   "subject_col": "subj"})
    o = {("int" if "Interaction" in x.test else "between" if "between" in x.test else "within"): x for x in r.omnibus}
    put(f"{sid}.anova", [v for k in ("between", "within", "int") for v in (o[k].statistic, o[k].df1, o[k].df2,
                                                                           o[k].p_value)])
    gp = list(itertools.combinations(G[:len(sizes)], 2))
    rc = comps(r)
    put(f"{sid}.sidak.p_raw", [rc[f"T{t + 1}|{x}-{y}"].p_unadjusted for t in range(w) for x, y in gp])

# ------------------------------------------------------------------ one sample
for i, (n, mu, shape, t) in enumerate([(3, 100, "normal", "One-sample t-test"), (6, 100, "normal", "One-sample t-test"),
                                       (12, 100, "lognormal", es.RATIO_ONE_SAMPLE), (8, 1, "lognormal", es.RATIO_ONE_SAMPLE),
                                       (5, 100, "normal", "Wilcoxon signed-rank test (non-parametric)"),
                                       (15, 100, "ties", "Wilcoxon signed-rank test (non-parametric)"),
                                       (25, 0, "normal", "One-sample t-test")]):
    sid = f"os{i:02d}"
    v = draw(n, mu * 1.2 if mu else 0.5, (mu or 1) * 0.25, shape)
    df = save(sid, "onesample", pd.DataFrame({"g": ["T"] * n, "v": v}), mu=mu, test=t)
    c = es.one_sample_vs_reference(df, "g", "v", None, float(mu), test=t, normalised=False).comparisons[0]
    put(f"{sid}.p", c.p_unadjusted if np.isfinite(c.p_unadjusted) else c.p_value)
    if "Wilcoxon" not in t:
        put(f"{sid}.ci", [c.ci_low, c.ci_high])

# ------------------------------------------------------------------ contingency
TABLES = [[[3, 9], [8, 2]], [[0, 5], [6, 1]], [[25, 30], [40, 12]], [[1, 7], [2, 9]],
          [[30, 22, 18], [12, 25, 31]], [[8, 3, 5, 2], [4, 9, 2, 6], [3, 4, 8, 7]], [[15, 18], [9, 14], [20, 6], [11, 12]]]
for i, tab in enumerate(TABLES):
    sid = f"ct{i:02d}"
    t = np.array(tab)
    save(sid, "table", pd.DataFrame(t))
    r = contingency.test(t)
    put(f"{sid}.p", r["p"])
    out[f"{sid}.mc"] = "Monte Carlo" in r["name"]

# ------------------------------------------------------------------ survival
for i, (ns, scales, cens) in enumerate([((15, 15), (20, 35), 0.4), ((20, 20, 20), (30, 30, 60), 0.2),
                                        ((40, 35), (25, 40), 0.1), ((8, 10), (10, 12), 0.3)]):
    sid = f"sv{i:02d}"
    rows = []
    for gi, (n, sc) in enumerate(zip(ns, scales)):
        t = np.ceil(rng.exponential(sc, n))          # whole days: tied times
        e = (rng.random(n) > cens).astype(int)
        rows += [(G[gi], ti, ei) for ti, ei in zip(t, e)]
    df = save(sid, "survival", pd.DataFrame(rows, columns=["g", "t", "e"]), k=len(ns))
    groups = [(df.t[df.g == g].to_numpy(), df.e[df.g == g].to_numpy()) for g in G[:len(ns)]]
    chi2, _, p, *_ = survival.compare(groups)
    put(f"{sid}.logrank", [chi2, p])
    chi2, _, p, *_ = survival.compare(groups, survival.TESTS[1])
    put(f"{sid}.gehan", [chi2, p])
    cv = survival.km("G1", *groups[0])
    put(f"{sid}.km", list(cv.surv) + list(cv.lo) + list(cv.hi))
    if len(ns) == 2:
        put(f"{sid}.hr", survival.hazard_ratio(groups[0], groups[1]))

# ------------------------------------------------------------------ correlation, Grubbs
from scipy import stats as ss  # noqa: E402
for i, (n, rho) in enumerate([(5, 0.8), (12, 0.3), (40, -0.5), (8, 0.0)]):
    sid = f"co{i:02d}"
    x = rng.normal(0, 1, n)
    y = rho * x + np.sqrt(1 - rho ** 2) * rng.normal(0, 1, n)
    df = save(sid, "cor", pd.DataFrame({"x": x, "y": y}))
    put(f"{sid}.pearson", [*ss.pearsonr(df.x, df.y)])
    put(f"{sid}.spearman", [*ss.spearmanr(df.x, df.y)])
for i, (n, shift) in enumerate([(5, 4), (10, 3.5), (30, 4.5), (8, 0)]):
    sid = f"gr{i:02d}"
    v = np.r_[rng.normal(10, 1, n - 1), 10 + shift]
    df = save(sid, "grubbs", pd.DataFrame({"v": v}))
    vv = df.v.to_numpy()
    g = np.max(np.abs(vv - vv.mean())) / vv.std(ddof=1)
    put(f"{sid}.grubbs", [g, outliers.grubbs_p(g, len(vv))])

# ------------------------------------------------------------------ curve fits
lib, _ = models.load_all()
for i, (bottom, top, ec, hill, noise, reps) in enumerate([(0, 100, 3e-7, 1.0, 4, 2), (100, 5, 1e-6, 1.6, 3, 3),
                                                           (10, 60, 5e-8, 0.7, 6, 4)]):
    sid = f"fi{i:02d}"
    c = np.repeat(10 ** np.linspace(-10, -4, 8), reps)
    y = bottom + (top - bottom) / (1 + (ec / c) ** hill) + rng.normal(0, noise, len(c))
    df = save(sid, "fit", pd.DataFrame({"x": c, "y": y}))
    rep = curvefit.fit_datasets([(None, df.x.to_numpy(), df.y.to_numpy())], "Four-Parameter Logistic",
                                lib["Four-Parameter Logistic"], curvefit.FitOptions(model="x"))
    g = rep.groups[0].result
    put(f"{sid}.est", g.popt)
    put(f"{sid}.se", g.perr)
    put(f"{sid}.ss", g.ss)

# ------------------------------------------------------------------ many t-tests
for i, (rows_, n, hits) in enumerate([(50, 3, 10), (200, 4, 30)]):
    sid = f"mt{i:02d}"
    a = rng.lognormal(5, 0.25, (rows_, n))
    b = rng.lognormal(5, 0.25, (rows_, n))
    b[:hits] *= rng.uniform(1.5, 3, (hits, 1))
    df = save(sid, "multi", pd.DataFrame(np.c_[a, b], columns=[f"A{j}" for j in range(n)] + [f"B{j}" for j in range(n)]), n=n)
    feats = multi_t.features_wide(df.assign(F=range(rows_)), "F", [f"A{j}" for j in range(n)], [f"B{j}" for j in range(n)])
    put(f"{sid}.p", multi_t.run(feats)["P"])
    for corr, key in (("FDR: Benjamini-Hochberg", "bh"), ("Holm-Šídák (any false positive)", "hs")):
        put(f"{sid}.{key}", multi_t.run(feats, correction=corr)["q (adjusted P)"])
    res = multi_t.run(feats, correction="FDR: two-stage step-up (Benjamini, Krieger, Yekutieli)")
    put(f"{sid}.bky_reject", (res["Result"] != "Not significant").astype(float))

if REGEN:
    json.dump(manifest, open(os.path.join(HERE, "manifest.json"), "w"), indent=1)
if __name__ == "__main__":
    print(len(manifest), "data sets,", len(out), "results")
