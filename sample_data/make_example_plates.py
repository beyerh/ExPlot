"""Rebuild the example plate-reader exports in sample_data/plates/ (simulated with fixed seeds, so every run
gives the same files).  Run from the repository root:  .venv/bin/python sample_data/make_example_plates.py

* SEAP kinetic (Tecan).xlsx: secreted alkaline phosphatase, A405 every 2 min for 60 min, wells as columns
  (Tecan i-control). Four reporters × control / induced × 3 experiments, in technical triplicates; medium
  blanks. The strongest wells level off when the substrate runs low, so the linear range matters.
* Dual luciferase (MARS).xlsx: firefly and Renilla luciferase, one endpoint reading each, as a BMG MARS
  table with a Content column (Blank B / Sample X1 …). Renilla varies with the transfection, so the
  firefly / Renilla ratio is the result.
* NanoLuc kinetic (Tecan).csv: luminescence every 3 min for 45 min, wells as rows, with a few readings
  above the detector range written as OVER.
* Light-induced SEAP (CLARIOstar).xlsx: the plate behind the 'Reporter assay' sheet of the example data:
  five cell lines and constructs kept in the dark or under 455 nm light, 4 experiments, technical duplicates,
  A405 every minute for 30 min as a BMG MARS kinetic table. The supernatants were diluted 1:5 and 20 µL used,
  as the SEAP settings say.
layouts.json: the plate layout (sample, treatment, replicate, blanks) and the analysis of each file, which
ExPlot applies when it opens the example data.
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent / "plates"
ROWS, COLS = "ABCDEFGH", range(1, 13)
WELLS = [f"{r}{c}" for r in ROWS for c in COLS]


def layout(samples, treatments=("Control", "Induced"), blanks=("H1", "H2", "H3")):
    """Columns 1-3, 4-6, 7-9, 10-12: the samples; rows A/B, C/D, E/F: experiments 1-3, the first row of each
    pair the first treatment. Three wells of a sample, treatment and experiment are technical replicates."""
    out = {}
    for r, row in enumerate("ABCDEF"):
        for c in COLS:
            out[f"{row}{c}"] = {"type": "Sample", "sample": samples[(c - 1) // 3],
                                "treatment": treatments[r % 2], "replicate": r // 2 + 1}
    for w in blanks:
        out[w] = {"type": "Blank"}
    return out


def seap(rng):
    samples = ["Empty vector", "Promoter WT", "Promoter Δ1", "Promoter Δ2"]
    lay = layout(samples)
    rate = {("Empty vector", "Control"): 0.002, ("Empty vector", "Induced"): 0.0024,
            ("Promoter WT", "Control"): 0.010, ("Promoter WT", "Induced"): 0.062,
            ("Promoter Δ1", "Control"): 0.009, ("Promoter Δ1", "Induced"): 0.031,
            ("Promoter Δ2", "Control"): 0.004, ("Promoter Δ2", "Induced"): 0.006}
    t = np.arange(0, 62, 2.0)                                  # minutes
    exp_factor = {1: 1.0, 2: 0.8, 3: 1.25}
    data = {}
    for w in WELLS:
        i = lay.get(w, {})
        if i.get("type") == "Sample":
            k = rate[(i["sample"], i["treatment"])] * exp_factor[i["replicate"]] * rng.lognormal(0, 0.06)
            top = 3.2                                           # the substrate runs out: the curve levels off
            y = 0.06 + top * (1 - np.exp(-k * t / top))
        elif i.get("type") == "Blank":
            y = 0.06 + 0.0004 * t
        else:
            y = 0.045 + 0 * t
        data[w] = y + rng.normal(0, 0.003, t.size)
    rows = [["Application: Tecan i-control"], ["Device: infinite 200Pro"], ["Mode: Absorbance"],
            ["Label: A405"], [], ["Cycle Nr.", "Time [s]", "Temp. [°C]"] + WELLS]
    for k, tt in enumerate(t):
        rows.append([k + 1, int(tt * 60), round(37 + rng.normal(0, 0.05), 1)]
                    + [round(float(data[w][k]), 4) for w in WELLS])
    pd.DataFrame(rows).to_excel(HERE / "SEAP kinetic (Tecan).xlsx", header=False, index=False)
    return lay, {"metric": "Slope of the linear range", "blank": True, "average": False, "seap": {},
                 "sheet": "SEAP example"}


def dual_luciferase(rng):
    samples = ["siControl", "siGene A", "siGene B", "Positive control"]
    lay = layout(samples, ("Vehicle", "Stimulus"))
    fold = {("siControl", "Vehicle"): 1, ("siControl", "Stimulus"): 6, ("siGene A", "Vehicle"): 1,
            ("siGene A", "Stimulus"): 1.6, ("siGene B", "Vehicle"): 0.9, ("siGene B", "Stimulus"): 5.2,
            ("Positive control", "Vehicle"): 14, ("Positive control", "Stimulus"): 15}
    rows = [["User: example"], ["Path: C:\\Program Data\\BMG\\Data"], ["Test ID: 1042"],
            ["Test Name: Dual luciferase"], ["Date: 2026-11-03"], [],
            ["Well Row", "Well Col", "Content", "Raw Data (Firefly)", "Raw Data (Renilla)"]]
    sample_no = {s: k + 1 for k, s in enumerate(samples)}
    for w in WELLS:
        i = lay.get(w, {})
        if i.get("type") == "Sample":
            transfection = rng.lognormal(0, 0.35)            # varies from well to well: Renilla corrects for it
            ren = 52000 * transfection * rng.lognormal(0, 0.05)
            fl = 9000 * fold[(i["sample"], i["treatment"])] * transfection * rng.lognormal(0, 0.12)
            content = f"Sample X{sample_no[i['sample']]}"
        elif i.get("type") == "Blank":
            fl, ren, content = rng.normal(140, 15), rng.normal(210, 20), "Blank B"
        else:
            continue
        rows.append([w[0], int(w[1:]), content, int(round(fl)), int(round(ren))])
    pd.DataFrame(rows).to_excel(HERE / "Dual luciferase (MARS).xlsx", header=False, index=False)
    return lay, {"read": "Raw Data (Firefly)", "blank": True, "average": False,
                 "ratio": {"read": "Raw Data (Renilla)", "match": "Same well"}, "sheet": "Dual luciferase example"}


def nanoluc(rng):
    samples = ["Vector", "Sensor", "Sensor mutant", "Constitutive"]
    lay = layout(samples, ("Dark", "Light"))
    t = np.arange(0, 46, 3.0)
    peak = {("Vector", "Dark"): 2e3, ("Vector", "Light"): 2.2e3, ("Sensor", "Dark"): 6e4,
            ("Sensor", "Light"): 4.2e5, ("Sensor mutant", "Dark"): 5.5e4, ("Sensor mutant", "Light"): 7e4,
            ("Constitutive", "Dark"): 1.6e6, ("Constitutive", "Light"): 1.7e6}
    limit = 1.5e6
    rows = [["Application: Tecan i-control"], ["Mode: Luminescence"], ["Integration Time: 1000 ms"],
            ["Label: Lum"], [],
            ["Cycle Nr."] + [k + 1 for k in range(t.size)], ["Time [s]"] + [int(x * 60) for x in t],
            ["Temp. [°C]"] + [25.0] * t.size]
    for w in WELLS:
        i = lay.get(w, {})
        if i.get("type") == "Sample":
            p = peak[(i["sample"], i["treatment"])] * rng.lognormal(0, 0.15)
            y = p * (1 - np.exp(-t / 6.0)) * np.exp(-t / 90.0) + 300
            y = y * rng.lognormal(0, 0.03, t.size)
        elif i.get("type") == "Blank":
            y = rng.normal(300, 25, t.size)
        else:
            y = rng.normal(120, 15, t.size)
        cells = ["OVER" if v > limit else int(round(v)) for v in y]
        rows.append([w] + cells)
    pd.DataFrame(rows).to_csv(HERE / "NanoLuc kinetic (Tecan).csv", header=False, index=False)
    return lay, {"metric": "Area under the curve", "blank": True, "average": False, "sheet": "NanoLuc example"}


def light_seap(rng):
    """Like the 'Reporter assay' sheet: columns 1-2, 3-4 … 9-10 the cell lines (technical duplicates), rows
    A-D experiments 1-4 in the dark, E-H the same experiments under 455 nm light; medium blanks in 11-12."""
    samples = ["CHO-287", "HEKT-287", "HEKT-288", "HEK-287", "HEK-288"]
    lay = {}
    for r, row in enumerate(ROWS):
        for c in range(1, 11):
            lay[f"{row}{c}"] = {"type": "Sample", "sample": samples[(c - 1) // 2],
                                "treatment": "Dark" if r < 4 else "455 nm", "replicate": r % 4 + 1}
    for w in ("A11", "A12", "B11", "B12"):
        lay[w] = {"type": "Blank"}
    units = {"CHO-287": (1.6, 81), "HEKT-287": (25, 170), "HEKT-288": (10, 133), "HEK-287": (11, 134),
             "HEK-288": (9, 131)}                                 # SEAP (U/L) dark, light
    per_unit = 1 / (18600 * 0.5) * 1e6 * 200 / 20 * 5             # U/L per (A405/min): 20 µL of a 1:5 dilution
    day = {1: 1.0, 2: 0.85, 3: 1.15, 4: 0.95}                      # experiment to experiment
    t = np.arange(0, 31, 1.0)
    data = {}
    for w in WELLS:
        i = lay.get(w, {})
        if i.get("type") == "Sample":
            u = units[i["sample"]][i["treatment"] == "455 nm"] * day[i["replicate"]] * rng.lognormal(0, 0.12)
            k = u / per_unit * rng.lognormal(0, 0.03)                 # A405 per minute; duplicates close
            top = 3.0
            y = 0.05 + top * (1 - np.exp(-k * t / top))
        elif i.get("type") == "Blank":
            y = 0.05 + 0 * t                                      # medium: no SEAP, no rise
        else:
            y = 0.04 + 0 * t
        data[w] = y + rng.normal(0, 0.002, t.size)
    contents = {}
    for w in WELLS:
        i = lay.get(w, {})
        contents[w] = ("Blank B" if i.get("type") == "Blank" else
                       f"Sample X{(int(w[1:]) - 1) // 2 + 1}" if i.get("type") == "Sample" else "")
    rows = [["User: example"], ["Path: C:\\Program Data\\BMG\\Data"], ["Test ID: 1187"],
            ["Test Name: SEAP light induction"], ["Date: 2026-11-21"], ["Absorbance"], [],
            ["Well", "Content"] + [f"Raw Data (405) {k + 1}" for k in range(t.size)],
            ["", "Time [s]"] + [int(60 * x) for x in t]]
    for w in WELLS:
        if contents[w]:
            rows.append([f"{w[0]}{int(w[1:]):02d}", contents[w]] + [round(float(v), 4) for v in data[w]])
    pd.DataFrame(rows).to_excel(HERE / "Light-induced SEAP (CLARIOstar).xlsx", header=False, index=False)
    return lay, {"metric": "Slope of the linear range", "blank": True, "average": False,
                 "seap": {"sample_ul": 20.0, "dilution": 5.0}, "sheet": "Light-induced SEAP example"}


def main():
    HERE.mkdir(exist_ok=True)
    rng = np.random.default_rng(2026)
    out = {}
    for name, fn in (("SEAP kinetic (Tecan).xlsx", seap), ("Dual luciferase (MARS).xlsx", dual_luciferase),
                     ("NanoLuc kinetic (Tecan).csv", nanoluc),
                     ("Light-induced SEAP (CLARIOstar).xlsx", light_seap)):
        lay, analysis = fn(np.random.default_rng(287) if fn is light_seap else rng)
        out[name] = {"layout": lay, "analysis": analysis}
    (HERE / "layouts.json").write_text(json.dumps(out, indent=1, ensure_ascii=False), encoding="utf-8")
    print("written:", ", ".join(out))


if __name__ == "__main__":
    main()
