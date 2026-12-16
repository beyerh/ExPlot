"""Write the example qPCR run (sample_data/qpcr): simulated qPCRsoft (qTOWER) exports.

    .venv/bin/python sample_data/make_example_qpcr.py

A 96-well SYBR Green run: Control and Treated, three biological replicates each (their own cDNA),
reference genes GAPDH and ACTB, genes of interest IL6 (8-fold up) and SOX2 (2-fold down), each in
triplicate, with NTC and no-RT wells.  Each cDNA has its own loading (more or less RNA), which the
reference genes correct.  A few things for the checks to find: one IL6 well off its replicates, an NTC
with a late primer-dimer signal.  The results table and the melt temperatures are two exports of the
same run, as qPCRsoft writes them (old Excel).  All values are simulated.
"""
import json
import sys
from pathlib import Path

import numpy as np

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from explot.core import oldexcel  # noqa: E402

OUT = ROOT / "sample_data" / "qpcr"
GENES = {"GAPDH": (18.2, 0.0, 83.6), "ACTB": (19.6, 0.0, 85.2), "IL6": (27.4, -3.0, 81.3),
         "SOX2": (23.9, 1.0, 84.1)}            # Ct in Control, change of Ct in Treated, Tm
TITLE, DATE, END = "ExPlot example run", "14/10/2026 10:12:31", "14/10/2026 11:46:05"


def header():
    return [
        ["Title:", TITLE], ["Date/Time:", DATE, END], ["Device:", "qTOWER³/G", "EXAMPLE"], ["Operator:", "ExPlot"],
        ["Comments:", "Simulated data"],
        ["Colors+Dyes:", "Pos", "Color Module", "Dye", "Gain", "Meas", "Refr"],
        [None, 1.0, "Blue.470.520.11.3", "SybrGreen", 5.0, "*", None],
        ["Heated Lid:", "95°C"],
        ["TC Protocol:", "steps", "scan", "°C", "m:s", "goto", "loops"],
        [None, 1.0, None, 95.0, "02:00", 0.0, 0.0], [None, 2.0, None, 95.0, "00:15", 0.0, 0.0],
        [None, 3.0, "*", 60.0, "01:00", 2.0, 39.0], [None, 4.0, "*", 60.0, "00:15", 4.0, 35.0],
        ["Melt active:", "Yes"], ["Meas. Repeats:", 3.0], ["Color Comp.:", None], [],
    ]


def simulate():
    rng = np.random.default_rng(20261014)
    loading = {f"{c} {i}": rng.normal(0, 0.35) for c in ("Control", "Treated") for i in (1, 2, 3)}
    wells = []          # (well, sample, type, gene, ct or "No Ct", tm)
    for g_i, (gene, (base, shift, tm)) in enumerate(GENES.items()):
        for half, cond in enumerate(("Control", "Treated")):
            row = "ABCDEFGH"[2 * g_i + half]
            for k in range(3):
                sample = f"{cond} {k + 1}"
                bio = rng.normal(0, 0.22)
                for t in range(3):
                    ct = base + (shift if cond == "Treated" else 0) + loading[sample] + bio + rng.normal(0, 0.08)
                    if gene == "IL6" and sample == "Treated 2" and t == 2:
                        ct += 1.3                                   # a pipetting outlier
                    wells.append((f"{row}{3 * k + t + 1}", sample, "Unknown", gene, round(ct, 2),
                                  round(tm + rng.normal(0, 0.08), 1)))
            for t in range(3):                                      # controls in columns 10-12
                kind = "NTC" if half == 0 else "Negative control"
                name = "NTC" if half == 0 else "no RT"
                ct, mtm = "No Ct", None
                if gene == "IL6" and kind == "NTC" and t == 0:
                    ct, mtm = 36.84, 74.6                           # primer dimers: late, low Tm
                wells.append((f"{row}{10 + t}", name, kind, gene, ct, mtm))
    return wells


def results_table(wells):
    rows = header() + [["Well", "Sample name", "Dye", "Gene", "Ct", "Mean Ct", "Sample type", "Std.Dev. Ct"]]
    by = {}
    for w, s, k, g, ct, _ in wells:
        if isinstance(ct, float):
            by.setdefault((s, g), []).append(ct)
    for w, s, k, g, ct, _ in wells:
        v = by.get((s, g), [])
        mean = round(float(np.mean(v)), 2) if v and isinstance(ct, float) else None
        sd = round(float(np.std(v, ddof=1)), 2) if len(v) > 1 and isinstance(ct, float) else None
        rows.append([w, s, "SybrGreen", g, ct, mean, k, sd])
    return rows


def tm_table(wells):
    rows = header() + [["Well", "Sample name", "Sample type", "Gene", "Tm", "Mean Tm", "Std.Dev. Mean Tm"]]
    for w, s, k, g, _, tm in wells:
        rows.append([w, s, k, g, tm, tm, 0.0 if tm is not None else None])
    return rows


def main():
    OUT.mkdir(exist_ok=True)
    wells = simulate()
    oldexcel.write(OUT / "qTOWER_example_run.xls", results_table(wells))
    oldexcel.write(OUT / "qTOWER_example_run_Tm.xls", tm_table(wells))
    # the conditions and biological replicates (qPCRsoft has no column for them; named on the qPCR tab)
    layout = {}
    for w, s, k, g, _, _ in wells:
        if k == "Unknown":
            cond, rep = s.split()
            layout[w] = {"condition": cond, "replicate": int(rep)}
    spec = {"qTOWER_example_run.xls": {"add": ["qTOWER_example_run_Tm.xls"], "layout": layout,
                                        "analysis": {"references": ["GAPDH", "ACTB"], "control": "Control"}}}
    (OUT / "layouts.json").write_text(json.dumps(spec, indent=1), encoding="utf-8")
    print(f"wrote {len(wells)} wells to {OUT}")


if __name__ == "__main__":
    main()
