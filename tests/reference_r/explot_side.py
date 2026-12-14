"""ExPlot's side of the comparison with R (tests/test_reference_r.py).

The data sets in data/ were simulated once (seed 2024) and analysed in R 4.6 by r_side.R; its results are
r_results.json. Running this file computes ExPlot's results from the same CSV files (``results()``).
To make new data: REGENERATE=1 python explot_side.py, then Rscript r_side.R in this folder.
"""
import itertools
import json
import os
import sys
import warnings

import numpy as np
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
warnings.filterwarnings("ignore")
from explot.core import stats as es           # noqa: E402
from explot.core import outliers, multi_t     # noqa: E402
from explot import curvefit, models           # noqa: E402
from explot.kinds import survival, contingency  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
D = os.path.join(HERE, "data")
if os.environ.get("REGENERATE"):
    os.makedirs(D, exist_ok=True)
rng = np.random.default_rng(2024)
out = {}


def save(name, df):
    if os.environ.get("REGENERATE"):
        df.to_csv(os.path.join(D, name + ".csv"), index=False)


def comps(res, key=lambda c: f"{c.group1}-{c.group2}"):
    return {(f"{c.category}|" if c.category is not None else "") + key(c): c for c in res.comparisons}


def put(name, value):
    out[name] = None if value is None else (float(value) if np.isscalar(value) else [float(v) for v in value])


# ---------------------------------------------------------------- two groups
a, b = rng.normal(10, 1.5, 7), rng.normal(12, 3, 9)
save("two", pd.DataFrame({"g": ["A"] * 7 + ["B"] * 9, "v": np.r_[a, b]}))
two = pd.read_csv(os.path.join(D, "two.csv"))
for t, key in (("Student's t-test (unpaired, equal variances)", "student"),
               ("Welch's t-test (unpaired, unequal variances)", "welch"),
               ("Mann-Whitney U test (non-parametric)", "mwu")):
    c = es.calculate_statistics(two, "g", "v", settings={"test_type": t}).comparisons[0]
    put(f"{key}.p", c.p_value)
    if key != "mwu":
        put(f"{key}.ci", [c.ci_low, c.ci_high])
    else:
        put("mwu.hl", [c.difference, c.ci_low, c.ci_high])
p1, p2 = rng.lognormal(3, 0.5, 8), None
p2 = p1 * rng.lognormal(0.3, 0.3, 8)
save("paired", pd.DataFrame({"s": list(range(8)) * 2, "g": ["A"] * 8 + ["B"] * 8, "v": np.r_[p1, p2]}))
pr = pd.read_csv(os.path.join(D, "paired.csv"))
for t, key in (("Paired t-test", "paired"), (es.RATIO_PAIRED, "ratio"),
               ("Wilcoxon signed-rank test (non-parametric)", "wsr")):
    c = es.calculate_statistics(pr, "g", "v", settings={"test_type": t, "subject_col": "s"}).comparisons[0]
    put(f"{key}.p", c.p_value)
    put(f"{key}.est", [c.difference, c.ci_low, c.ci_high])
save("one", pd.DataFrame({"g": ["T"] * 8, "v": p2 / p1 * 100}))
one = pd.read_csv(os.path.join(D, "one.csv"))
for t, key in (("One-sample t-test", "one_t"), (es.RATIO_ONE_SAMPLE, "one_ratio"),
               ("Wilcoxon signed-rank test (non-parametric)", "one_w")):
    c = es.one_sample_vs_reference(one, "g", "v", None, 100.0, test=t, normalised=False).comparisons[0]
    put(f"{key}.p", c.p_unadjusted if np.isfinite(c.p_unadjusted) else c.p_value)
    if key != "one_w":
        put(f"{key}.ci", [c.ci_low, c.ci_high])

# ---------------------------------------------------------------- k groups
ns, sds, mus = [5, 6, 4, 7], [1.0, 2.5, 0.6, 1.8], [10, 12.5, 9.5, 11.5]
k4 = pd.DataFrame({"g": np.repeat(list("ABCD"), ns),
                   "v": np.concatenate([rng.normal(m, s, n) for m, s, n in zip(mus, sds, ns)])})
save("k4", k4)
k4 = pd.read_csv(os.path.join(D, "k4.csv"))
for an, key in (("One-way ANOVA", "anova"), ("Welch's ANOVA", "welch_anova"),
                ("Kruskal-Wallis H test (non-parametric)", "kw")):
    r = es.calculate_statistics(k4, "g", "v", settings={"anova_type": an, "posthoc_type": "Tukey's HSD"})
    put(f"{key}.p", r.omnibus[0].p_value)
    put(f"{key}.stat", r.omnibus[0].statistic)
pairs = [f"{x}-{y}" for x, y in itertools.combinations("ABCD", 2)]
for ph, an, key in (("Tukey's HSD", "One-way ANOVA", "tukey"), ("Games-Howell", "Welch's ANOVA", "gh"),
                    ("Tamhane's T2", "Welch's ANOVA", "t2"), ("Dunnett's T3", "Welch's ANOVA", "t3"),
                    ("Scheffe's test", "One-way ANOVA", "scheffe"),
                    ("Dunn's test", "Kruskal-Wallis H test (non-parametric)", "dunn"),
                    ("Conover's test (non-parametric)", "Kruskal-Wallis H test (non-parametric)", "conover"),
                    ("Nemenyi test (non-parametric)", "Kruskal-Wallis H test (non-parametric)", "nemenyi")):
    r = comps(es.calculate_statistics(k4, "g", "v", settings={"anova_type": an, "posthoc_type": ph}))
    put(f"{key}.p", [r[p].p_value for p in pairs])
    if key in ("tukey", "t3", "gh"):
        put(f"{key}.ci", [r[p].ci_low for p in pairs] + [r[p].ci_high for p in pairs])
ctl = {"comparisons": es.COMPARE_CONTROL, "control": "A"}
r = comps(es.calculate_statistics(k4, "g", "v", settings={"anova_type": "One-way ANOVA", **ctl}))
put("dunnett.p", [r[f"A-{g}"].p_value for g in "BCD"])
r = comps(es.calculate_statistics(k4, "g", "v", settings={"anova_type": "Kruskal-Wallis H test (non-parametric)", **ctl}))
put("dunn_ctl.p", [r[f"A-{g}"].p_value for g in "BCD"])
r = comps(es.calculate_statistics(k4, "g", "v", settings={"anova_type": "Welch's ANOVA", **ctl}))
put("t3_ctl.p", [r[f"A-{g}"].p_value for g in "BCD"])
sel = {"comparisons": es.COMPARE_SELECTED, "pairs": [["A", "B"], ["C", "D"]]}
r = comps(es.calculate_statistics(k4, "g", "v", settings={"anova_type": "One-way ANOVA", **sel}))
put("sidak_sel.p_raw", [r["A-B"].p_unadjusted, r["C-D"].p_unadjusted])
put("sidak_sel.p", [r["A-B"].p_value, r["C-D"].p_value])

# ---------------------------------------------------------------- repeated measures, 8 subjects × 4
subj = rng.normal(0, 2, 8)
rm = pd.DataFrame([(s, c, 20 + subj[s] + [0, 1.2, 2.0, 0.6][j] + rng.normal(0, 0.8 + 0.4 * j))
                   for s in range(8) for j, c in enumerate("ABCD")], columns=["s", "g", "v"])
save("rm", rm)
rm = pd.read_csv(os.path.join(D, "rm.csv"))
r = es.calculate_statistics(rm, "g", "v", settings={"anova_type": "Repeated measures ANOVA",
                                                     "posthoc_type": es.PAIRED_POSTHOC, "subject_col": "s"})
o = r.omnibus[0]
put("rm.F", o.statistic)
put("rm.eps", o.extra["Greenhouse-Geisser epsilon"])
put("rm.p_gg", o.extra["p (Greenhouse-Geisser)"])
put("rm.p", o.extra["p (sphericity assumed)"])
rc = comps(r)
put("rm_paired.p_raw", [rc[p].p_unadjusted for p in pairs])
r = es.calculate_statistics(rm, "g", "v", settings={"anova_type": "Friedman test (non-parametric)",
                                                     "posthoc_type": "Conover's test (non-parametric)",
                                                     "subject_col": "s"})
put("friedman.p", r.omnibus[0].p_value)
put("friedman_conover.p", [comps(r)[p].p_value for p in pairs])
r = es.calculate_statistics(rm, "g", "v", settings={"anova_type": "Friedman test (non-parametric)",
                                                     "posthoc_type": "Nemenyi test (non-parametric)",
                                                     "subject_col": "s"})
put("friedman_nemenyi.p", [comps(r)[p].p_value for p in pairs])

# ---------------------------------------------------------------- two-way (3 categories × 3 groups)
rows = []
for i, cat in enumerate(["X", "Y", "Z"]):
    for j, grp in enumerate(["C", "T1", "T2"]):
        n = 5 - (1 if (i, j) in ((0, 1), (2, 2)) else 0)
        for _ in range(n):
            rows.append((cat, grp, 10 + i + [0, 1.5, 0.7][j] * (1 + 0.5 * i) + rng.normal(0, 1)))
tw = pd.DataFrame(rows, columns=["cat", "grp", "v"])
save("tw", tw)
tw = pd.read_csv(os.path.join(D, "tw.csv"))
r = es.calculate_statistics(tw, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY})
put("tw.F", [o.statistic for o in r.omnibus])            # interaction, cat, grp
put("tw.p", [o.p_value for o in r.omnibus])
rc = comps(r)
tw_pairs = [(c, g1, g2) for c in "XYZ" for g1, g2 in (("C", "T1"), ("C", "T2"), ("T1", "T2"))]
# Tukey within each category, then Šídák over 3 categories: undo the Šídák step to compare with emmeans
put("tw_tukey.p_within", [1 - (1 - rc[f"{c}|{a}-{b}"].p_value) ** (1 / 3) for c, a, b in tw_pairs])
r = es.calculate_statistics(tw, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY,
                                                             "comparisons": es.COMPARE_CONTROL, "control": "C"})
rc = comps(r)
put("tw_dunnett.p_within", [1 - (1 - rc[f"{c}|C-{g}"].p_value) ** (1 / 3) for c in "XYZ" for g in ("T1", "T2")])
tw2 = tw[tw.grp != "T2"]
r = es.calculate_statistics(tw2, "cat", "v", "grp", settings={"grouped_analysis": es.GROUPED_TWO_WAY})
put("tw2_sidak.p_raw", [c.p_unadjusted for c in r.comparisons])

# ---------------------------------------------------------------- two-way repeated measures (split plot)
rows = []
for gi, g in enumerate(["WT", "KO"]):
    for m in range(6):
        base = rng.normal(20, 1.5)
        for w in range(4):
            rows.append((f"{g}{m}", g, f"W{w}", base + (0.8 + 0.6 * gi) * w + rng.normal(0, 0.6 + 0.2 * w)))
twrm = pd.DataFrame(rows, columns=["mouse", "geno", "week", "v"])
save("twrm", twrm)
twrm = pd.read_csv(os.path.join(D, "twrm.csv"))
r = es.calculate_statistics(twrm, "week", "v", "geno", settings={"grouped_analysis": es.GROUPED_TWO_WAY_RM,
                                                                 "subject_col": "mouse"})
names = {o.test: o for o in r.omnibus}
put("twrm.tests", [0])
out["twrm.omnibus"] = {k: [o.statistic, o.df1, o.df2, o.p_value] for k, o in names.items()}
put("twrm_sidak.p_raw", [c.p_unadjusted for c in r.comparisons])
put("twrm_sidak.df", [c.df for c in r.comparisons])

# ---------------------------------------------------------------- Holm-Šídák
pv = [0.01, 0.04, 0.03, 0.2, 0.005]
put("holm_sidak", es._holm_sidak(pv))

# ---------------------------------------------------------------- Grubbs
gx = np.r_[rng.normal(10, 1, 14), 14.5]
save("grubbs", pd.DataFrame({"v": gx}))
gx = pd.read_csv(os.path.join(D, "grubbs.csv"))["v"].to_numpy()
G = np.max(np.abs(gx - gx.mean())) / gx.std(ddof=1)
put("grubbs", [G, outliers.grubbs_p(G, len(gx))])

# ---------------------------------------------------------------- contingency
put("fisher.p", contingency.test([[12, 5], [3, 14]])["p"])
put("chi2.p", contingency.test([[20, 15, 10], [10, 18, 22], [15, 15, 15]])["p"])

# ---------------------------------------------------------------- survival
t1, t2 = rng.exponential(30, 25).round(1), rng.exponential(50, 25).round(1)
e1, e2 = (rng.random(25) < 0.8).astype(int), (rng.random(25) < 0.8).astype(int)
save("surv", pd.DataFrame({"t": np.r_[t1, t2], "e": np.r_[e1, e2], "g": ["A"] * 25 + ["B"] * 25}))
sv = pd.read_csv(os.path.join(D, "surv.csv"))
ga = (sv.t[sv.g == "A"].to_numpy(), sv.e[sv.g == "A"].to_numpy())
gb = (sv.t[sv.g == "B"].to_numpy(), sv.e[sv.g == "B"].to_numpy())
chi2, _, p, *_ = survival.compare([ga, gb])
put("logrank", [chi2, p])
chi2, _, p, *_ = survival.compare([ga, gb], survival.TESTS[1])
put("gehan", [chi2, p])
cv = survival.km("A", *ga)
put("km.surv", cv.surv)
put("km.lo", cv.lo)
put("km.hi", cv.hi)
put("hr", survival.hazard_ratio(ga, gb))

# ---------------------------------------------------------------- correlation
cx = rng.normal(0, 1, 20)
cy = 0.5 * cx + rng.normal(0, 1, 20)
save("cor", pd.DataFrame({"x": cx, "y": cy}))
from scipy import stats as ss  # noqa: E402
cd = pd.read_csv(os.path.join(D, "cor.csv"))
put("pearson.p", ss.pearsonr(cd.x, cd.y)[1])
put("spearman.p", ss.spearmanr(cd.x, cd.y)[1])

# ---------------------------------------------------------------- 4PL fit
lib, _ = models.load_all()
c = np.repeat(10 ** np.linspace(-9, -4, 9), 3)
y = 2 + 98 / (1 + (6e-7 / c) ** 1.1) + rng.normal(0, 3, len(c))
save("fit", pd.DataFrame({"x": c, "y": y}))
fd = pd.read_csv(os.path.join(D, "fit.csv"))
rep = curvefit.fit_datasets([(None, fd.x.to_numpy(), fd.y.to_numpy())], "Four-Parameter Logistic",
                            lib["Four-Parameter Logistic"], curvefit.FitOptions(model="x"))
g = rep.groups[0].result
out["fit.names"] = list(g.param_names)
put("fit.est", g.popt)
put("fit.se", g.perr)
put("fit.ss", g.ss)

# ---------------------------------------------------------------- many t-tests
wt = rng.lognormal(5, 0.3, (40, 3))
ko = rng.lognormal(5, 0.3, (40, 3))
ko[:6] *= 3
mt = pd.DataFrame(np.c_[wt, ko], columns=["A1", "A2", "A3", "B1", "B2", "B3"])
save("multi", mt)
mt = pd.read_csv(os.path.join(D, "multi.csv"))
feats = multi_t.features_wide(mt.assign(F=range(40)), "F", ["A1", "A2", "A3"], ["B1", "B2", "B3"])
for corr, key in (("FDR: Benjamini-Hochberg", "bh"), ("FDR: two-stage step-up (Benjamini, Krieger, Yekutieli)", "bky"),
                  ("Holm-Šídák (any false positive)", "hs")):
    res = multi_t.run(feats, correction=corr)
    put(f"multi.{key}", res["q (adjusted P)"])
put("multi.p", multi_t.run(feats)["P"])

if __name__ == "__main__":
    with open(os.path.join(HERE, "explot.json"), "w") as f:
        json.dump(out, f, indent=1)
    print(len(out), "results")
