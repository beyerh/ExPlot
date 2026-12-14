"""Rebuild sample_data/example_data.xlsx: the original sheets under readable names, plus sheets for the
newer analyses.  Run from the repository root:  .venv/bin/python sample_data/make_example_data.py
The original sheets are read from the existing workbook (their data are kept exactly); the new ones are
simulated with fixed seeds, so the file is the same on every run."""

from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
OUT = HERE / "example_data.xlsx"

# old sheet name -> new name (Excel allows 31 characters)
RENAME = {
    "SEAP_TwoGroups": "Reporter assay",
    "Two_Categories": "Two conditions",
    "Three_Categories": "Three conditions",
    "Three_Categories_less": "Three conditions, small n",
    "One_Category": "One condition",
    "Many_Categories": "Many conditions",
    "Multiple_Y_Columns": "Several measurements",
    "Two_Groups_Multiple_Cat": "Two groups × categories",
    "Three_Groups_Multiple_Cat": "Three groups × categories",
    "Groups_Multiple_Metrics": "Groups × several metrics",
    "SuperPlot_Replicates": "Cells from 4 experiments",
    "Estimation_Paired": "Paired animals",
    "xy": "XY data",
    "xy_log": "XY on a log scale",
    "xy_tripple": "XY in triplicate",
    "DoseResponseGrouped": "Dose response",
    "DoseResponseColumns": "Dose response, two columns",
    "DualAxis_Columns": "Two Y axes",
    "DualAxis_Grouped": "Two Y axes, cell lines",
    "Histogram_Single": "Histogram",
    "Histogram_Grouped": "Histogram by group",
    "Heatmap_Pivot": "Heatmap",
    "Heatmap_Corr": "Gene correlation",
    "Heatmap_DrugScreen": "Drug screen",
    "Contingency_Embryos": "Embryo phenotypes",
    "Contingency_Cross": "Genetic cross (counts)",
    "Survival_Lifespan": "Fly lifespan",
}


def new_sheets():
    out = {}
    rng = np.random.default_rng(11)
    # paired donors, a multiplicative effect: the ratio paired t-test
    base = rng.lognormal(np.log(40), 0.6, 8)
    out["Paired donors (ratio)"] = pd.DataFrame({
        "Donor": [f"Donor {i + 1}" for i in range(8)] * 2,
        "Treatment": ["Untreated"] * 8 + ["LPS"] * 8,
        "IL-6 (pg/mL)": np.round(np.r_[base, base * rng.lognormal(np.log(2.2), 0.25, 8)], 1)})
    # body weight of the same mice over weeks: two-way repeated measures
    rows = []
    for g, slope in (("WT", 0.9), ("KO", 1.6)):
        for m in range(6):
            start = rng.normal(21, 1.2)
            for w in (0, 2, 4, 6, 8):
                rows.append((f"{g} mouse {m + 1}", g, f"Week {w}", round(start + slope * w / 2 + rng.normal(0, 0.5), 2)))
    out["Body weight over time"] = pd.DataFrame(rows, columns=["Mouse", "Genotype", "Week", "Body weight (g)"])
    # western blot quantification: normalise per experiment to the control
    rows = []
    for e in range(4):
        scale = rng.lognormal(0, 0.5)
        for cond, f in (("Control", 1.0), ("Drug A", 0.55), ("Drug B", 0.95), ("Drug A + B", 0.3)):
            rows.append((f"Blot {e + 1}", cond, round(12000 * scale * f * rng.lognormal(0, 0.12))))
    out["Western blot"] = pd.DataFrame(rows, columns=["Experiment", "Condition", "Band intensity"])
    # only means, SD and n (from a paper)
    out["Published means (SD, n)"] = pd.DataFrame({
        "Group": ["Vehicle", "Low dose", "High dose"], "Mean": [52.1, 61.4, 74.8], "SD": [8.2, 9.5, 11.3],
        "n": [8, 8, 7]})
    # qPCR: Ct values, triplicate wells
    rows = []
    for cond, shift in (("Control", {"IL6": 0, "TNF": 0}), ("LPS", {"IL6": -3.2, "TNF": -1.4})):
        for s in range(3):
            sample = f"{cond} {s + 1}"
            load = rng.normal(0, 0.4)
            for gene, ct in (("GAPDH", 18.2), ("ACTB", 17.1), ("IL6", 29.5), ("TNF", 27.0)):
                bio = rng.normal(0, 0.3) if gene in ("IL6", "TNF") else 0.0
                for _ in range(3):
                    rows.append((sample, cond, gene, round(ct + load + bio + shift.get(gene, 0)
                                                           + rng.normal(0, 0.12), 2)))
    out["qPCR Ct values"] = pd.DataFrame(rows, columns=["Sample", "Condition", "Target", "Ct"])
    # proteomics: many proteins, 4 replicates each
    n = 600
    wt = rng.lognormal(10, 0.2, (n, 4)) * rng.lognormal(0, 1.0, (n, 1))
    ko = wt.mean(axis=1, keepdims=True) * rng.lognormal(0, 0.2, (n, 4))
    ko[:25] *= 3.5
    ko[25:40] /= 3
    df = pd.DataFrame(np.round(np.c_[wt, ko]), columns=[f"WT {i}" for i in range(1, 5)] + [f"KO {i}" for i in range(1, 5)])
    df.insert(0, "Protein", [f"P{i:04d}" for i in rng.permutation(n)])
    out["Proteomics KO vs WT"] = df
    # glucose tolerance test: area under the curve per mouse
    rows = []
    for diet, peak, decay in (("Chow", 120, 0.035), ("High-fat", 190, 0.02)):
        for m in range(6):
            p = peak * rng.lognormal(0, 0.12)
            fasting = rng.normal(95 if diet == "Chow" else 115, 8)
            for t in (0, 15, 30, 60, 90, 120):
                g = fasting + p * (t / 20) * np.exp(1 - t / 20) * np.exp(-decay * max(0, t - 20)) if t else fasting
                rows.append((t, f"{diet} {m + 1}", diet, round(g + rng.normal(0, 6))))
    out["Glucose tolerance"] = pd.DataFrame(rows, columns=["Time (min)", "Mouse", "Diet", "Glucose (mg/dL)"])
    # an obvious outlier among normal values
    v = np.r_[rng.normal(5.0, 0.4, 10), rng.normal(6.2, 0.5, 10), rng.normal(5.4, 0.4, 10)]
    v[13] = 11.8
    out["Outlier check"] = pd.DataFrame({"Condition": np.repeat(["Control", "Treated", "Rescue"], 10),
                                         "Expression": np.round(v, 2)})
    # ELISA standard curve (4PL), duplicates
    conc = np.repeat([0, 7.8, 15.6, 31.3, 62.5, 125, 250, 500, 1000], 2)
    od = 0.06 + (2.9 - 0.06) / (1 + (np.maximum(conc, 1e-9) / 180) ** -1.15)
    out["ELISA standard curve"] = pd.DataFrame({"Standard (pg/mL)": conc,
                                                "OD450": np.round(od * rng.lognormal(0, 0.03, len(conc)), 3)})
    # dose response: half-log doses in triplicate, one curve per condition (own seed: the sheets above keep
    # their values). Control EC50 1 µM; Drug1 shifts the curve 5-fold to the right; Drug2 lowers the top
    r2 = np.random.default_rng(31)
    doses = np.array([0.01, 0.03, 0.1, 0.3, 1, 3, 10, 30, 100])
    rows = []
    for cond, ec50, top in (("Control", 1.0, 1.0), ("Drug1", 5.0, 1.0), ("Drug2", 1.0, 0.6)):
        for d in doses:
            for _ in range(3):
                y = 0.02 + (top - 0.02) / (1 + (ec50 / d) ** 1.0)
                rows.append((d, cond, round(float(y + r2.normal(0, 0.035)), 3)))
    out["Dose response"] = pd.DataFrame(rows, columns=["Dose (uM)", "Condition", "Response"])
    return out


ORDER = ["Reporter assay", "Two conditions", "Three conditions", "Three conditions, small n", "One condition",
         "Many conditions", "Several measurements", "Outlier check", "Paired donors (ratio)", "Paired animals",
         "Cells from 4 experiments", "Western blot", "Published means (SD, n)", "Two groups × categories",
         "Three groups × categories", "Groups × several metrics", "Body weight over time", "qPCR Ct values",
         "Proteomics KO vs WT", "XY data", "XY on a log scale", "XY in triplicate", "Dose response",
         "Dose response, two columns", "ELISA standard curve", "Glucose tolerance", "Two Y axes",
         "Two Y axes, cell lines", "Histogram", "Histogram by group", "Heatmap", "Gene correlation", "Drug screen",
         "Embryo phenotypes", "Genetic cross (counts)", "Fly lifespan"]


def main(source=OUT):
    xls = pd.ExcelFile(source)
    book = {}
    for name in xls.sheet_names:
        new = RENAME.get(name, name)
        book[new] = xls.parse(name)
    book.update(new_sheets())
    missing = [n for n in ORDER if n not in book] + [n for n in book if n not in ORDER]
    assert not missing, missing
    assert all(len(n) <= 31 for n in book)
    with pd.ExcelWriter(OUT, engine="openpyxl") as w:
        for name in ORDER:
            book[name].to_excel(w, sheet_name=name, index=False)
    print(f"{OUT.name}: {len(book)} sheets")


if __name__ == "__main__":
    import sys
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else OUT)
