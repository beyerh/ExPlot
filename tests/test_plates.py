"""Plate reader mode: reading exports, layouts, kinetic ranges, ratios and SEAP."""
import json
import os
import sys
import tempfile

import numpy as np
from PySide6.QtCore import Qt
import pandas as pd

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.plates import analysis as A  # noqa: E402
from explot.plates import readers  # noqa: E402
from explot.plates.model import Plate, Read, plate_wells, well_name  # noqa: E402

W = plate_wells()
rng = np.random.default_rng(7)


def _kinetic(values, minutes):
    return Read("A405", pd.DataFrame(values, index=pd.Index(minutes, name="time")), "kinetic")


def test_well_names():
    assert well_name("A01") == "A1" and well_name(" h 12 ") == "H12" and well_name("P24") == "P24"
    assert well_name("A") is None and well_name("Z1") is None and well_name("A25") is None and well_name(3.0) is None


def test_mars_table_with_contents_and_times():
    rows = [["User: x"], ["Test name: SEAP"], [], ["Well Row", "Well Col", "Content", "Raw Data (485/520)"]]
    for i, w in enumerate(W):
        rows.append([w[0], int(w[1:]), "Blank B" if w in ("A1", "A2") else f"Sample X{(i % 12) // 3 + 1}", 1000 + i])
    p = readers.parse(rows)
    r = p.reads[0]
    assert r.name == "Raw Data (485/520)" and not r.kinetic and r.data["H12"].iloc[0] == 1095
    assert p.info("A1")["type"] == "Blank" and p.info("B4") == {"type": "Sample", "sample": "X2", "treatment": "",
                                                                 "replicate": ""}
    rows = [["Absorbance"], [], ["Well", "Content"] + [f"Raw Data (405) {k + 1}" for k in range(10)],
            ["", "Time [s]"] + [60 * k for k in range(10)]]
    for w in W:
        rows.append([f"{w[0]}{int(w[1:]):02d}", "Sample X1"] + [0.1 + 0.01 * k for k in range(10)])
    r = readers.parse(rows).reads[0]
    assert r.kinetic and r.time_unit == "min" and list(r.data.index[:3]) == [0.0, 1.0, 2.0] and r.data.shape == (10, 96)


def test_tecan_kinetic_rows_columns_and_overflow():
    rows = [["Application: Tecan i-control"], ["Label: Lum"], [], ["Cycle Nr.", 1, 2, 3, 4],
            ["Time [s]", 0, 120, 240, 360], ["Temp. [°C]", 37, 37, 37, 37]]
    for w in W:
        rows.append([w, 5, 6, "OVER" if w == "H12" else 7, 8])
    r = readers.parse(rows).reads[0]
    assert r.name == "Lum" and r.kinetic and list(r.data.index) == [0, 2, 4, 6] and np.isnan(r.data["H12"].iloc[2])
    assert any("OVER" in n for n in r.notes)
    rows = [["Label: Abs"], ["Cycle Nr.", "Time [s]", "Temp. [°C]"] + W]
    for k in range(6):
        rows.append([k + 1, 30 * k, 37.0] + [0.05 * k + 0.001 * j for j in range(96)])
    r = readers.parse(rows).reads[0]
    assert r.kinetic and r.data.shape == (6, 96) and r.data.index[1] == 0.5 and abs(r.data["A2"].iloc[1] - 0.051) < 1e-12


def test_grids_reads_and_kinetic_cycles():
    rows = [["Label: Firefly"], ["<>"] + list(range(1, 13))]
    rows += [[r] + [100.0] * 12 for r in "ABCDEFGH"]
    rows += [[], ["Label: Renilla"], ["<>"] + list(range(1, 13))]
    rows += [[r] + [50.0] * 12 for r in "ABCDEFGH"]
    p = readers.parse(rows)
    assert [r.name for r in p.reads] == ["Firefly", "Renilla"] and p.reads[1].data["H12"].iloc[0] == 50
    rows = []
    for k in range(3):
        rows += [[f"Raw Data (405) Cycle {k + 1} - Time {k * 60} s"], [""] + list(range(1, 13))]
        rows += [[r] + [0.1 + 0.1 * k] * 12 for r in "ABCDEFGH"] + [[]]
    r = readers.parse(rows).reads[0]
    assert r.name == "Raw Data (405)" and r.kinetic and list(r.data.index) == [0, 1, 2]
    # ExPlot 0.8 SEAP template: readings down, wells across
    rows = [["", "reading"] + [f"{w[0]}{int(w[1:]):02d}" for w in W]] + [["", k] + [0.1 * k] * 96 for k in range(1, 8)]
    r = readers.parse(rows).reads[0]
    assert r.kinetic and r.time_unit == "cycle" and r.data.shape == (7, 96)
    assert readers.parse([["just", "text"], [1, 2]]) is None


def test_files_and_json_round_trip():
    rows = [["Label: Abs"], ["Cycle Nr.", "Time [s]"] + W] + [[k + 1, 60 * k] + [0.01 * k] * 96 for k in range(5)]
    with tempfile.TemporaryDirectory() as d:
        xl = os.path.join(d, "spark.xlsx")
        pd.DataFrame(rows).to_excel(xl, header=False, index=False)
        csvp = os.path.join(d, "spark.csv")
        pd.DataFrame(rows).to_csv(csvp, header=False, index=False, sep=";", decimal=",")
        for path in (xl, csvp):
            plates = readers.load(path)
            assert len(plates) == 1 and plates[0].reads[0].kinetic and plates[0].reads[0].data.shape == (5, 96), path
    p = plates[0]
    p.set_info(["A1", "A2"], sample="Ctrl", treatment="DMSO", replicate=1)
    p.set_info(["H12"], type="Blank")
    back = Plate.from_json(json.loads(json.dumps(p.to_json())))
    assert back.info("A2") == {"type": "Sample", "sample": "Ctrl", "treatment": "DMSO", "replicate": 1}
    assert back.wells_of("Blank") == ["H12"] and back.reads[0].data.equals(p.reads[0].data)
    p.set_info(["A1"], type="Empty")
    assert "A1" not in p.layout


def test_linear_range_leaves_out_lag_and_slowing():
    t = np.arange(0, 60, 1.0)
    for V in (0.002, 0.01, 0.03, 0.08):
        tt = np.clip(t - 4, 0, None)
        y = 0.08 + 2.5 * (1 - np.exp(-V * tt / 2.5)) + rng.normal(0, 0.002, len(t))
        f = A.linear_range(t, y)
        assert 0.85 < f["slope"] / V < 1.05 and f["ok"], (V, f)
        if V >= 0.03:
            assert f["t0"] >= 3 and f["t1"] <= 25, (V, f)       # not the lag, not the slow end
    line = 0.1 + 0.02 * t
    f = A.linear_range(t, line)
    assert abs(f["slope"] - 0.02) < 1e-12 and f["t0"] == 0 and f["t1"] == 59


def _seap_plate():
    t = np.arange(0, 30, 1.0)
    slopes = {}
    vals = {}
    for i, w in enumerate(W):
        s = 0.0005 if w in ("H11", "H12") else 0.002 * (1 + i % 4)
        slopes[w] = s
        vals[w] = 0.05 + s * t + rng.normal(0, 0.0003, len(t))
    p = Plate("SEAP", [_kinetic(vals, t)])
    for i, w in enumerate(W[:88]):
        p.set_info([w], sample=f"S{i % 4 + 1}", treatment=["DMSO", "Drug"][(i // 4) % 2], replicate=i // 8 % 3 + 1)
    p.set_info(["H11", "H12"], type="Blank")
    return p, slopes


def test_seap_units_match_lambert_beer_and_the_template():
    p, slopes = _seap_plate()
    s = {"plate": p.id, "read": "A405", "seap": {}, "blank": True, "average": False}     # one row per well
    sheet, details, notes = A.compute({p.id: p}, s)
    assert list(sheet.columns) == ["Sample", "Treatment", "Replicate", "Well", A.SEAP_LABEL] and len(sheet) == 88
    row = sheet[sheet.Well == "A2"].iloc[0]
    expected = (slopes["A2"] - 0.0005) / 18600 / 0.5 * 1e6 * 200 / 80      # the formula of SEAP_template.xlsx
    assert abs(row[A.SEAP_LABEL] / expected - 1) < 0.02, (row[A.SEAP_LABEL], expected)
    assert sheet["Replicate"].dtype.kind == "i"
    custom = A.compute({p.id: p}, {**s, "seap": {"epsilon": 18450, "path_cm": 0.6, "total_ul": 150, "sample_ul": 20,
                                                   "dilution": 2}})[0]
    exp2 = (slopes["A2"] - 0.0005) / 18450 / 0.6 * 1e6 * 150 / 20 * 2
    assert abs(custom[custom.Well == "A2"].iloc[0][A.SEAP_LABEL] / exp2 - 1) < 0.02
    avg = A.compute({p.id: p}, {**s, "average": True})[0]
    assert len(avg) == len(sheet.groupby(["Sample", "Treatment", "Replicate"])) and "Wells" in avg


def test_endpoint_blank_ratio_and_cycles():
    ff = pd.DataFrame({w: [1000.0 + 10 * i] for i, w in enumerate(W)}, index=pd.Index([0.0], name="time"))
    rl = pd.DataFrame({w: [500.0] for w in W}, index=pd.Index([0.0], name="time"))
    p = Plate("Dual", [Read("Firefly", ff), Read("Renilla", rl)])
    p.set_info(W[:4], sample="A", replicate=1)
    p.set_info(W[4:8], sample="B", replicate=1)
    p.set_info(["H12"], type="Blank")
    s = {"plate": p.id, "read": "Firefly", "blank": False, "ratio": {"plate": p.id, "read": "Renilla"},
         "average": False}
    sheet = A.compute({p.id: p}, s)[0]
    assert list(sheet["Firefly / Renilla"]) == [(1000 + 10 * i) / 500 for i in range(8)]
    blanked = A.compute({p.id: p}, {**s, "ratio": None, "blank": True})[0]
    assert blanked["Firefly"].iloc[0] == 1000 - (1000 + 10 * 95)
    # the denominator on another plate, matched by sample (its own layout differs)
    q = Plate("Renilla plate", [Read("Renilla", rl * 2)])
    q.set_info(W[90:94], sample="A", replicate=1)
    q.set_info(W[94:95], sample="B", replicate=1)
    r = A.compute({p.id: p, q.id: q}, {**s, "ratio": {"plate": q.id, "read": "Renilla", "match": "Same sample"}})[0]
    assert abs(r.iloc[0, -1] - 1000 / 1000) < 1e-12 and r.columns[-1] == "Firefly / Renilla (Renilla plate)"
    # cycle numbers: minutes per cycle make the slope per minute
    k = Read("Abs", pd.DataFrame({w: 0.1 + 0.05 * np.arange(10) for w in W}, index=pd.Index(np.arange(1.0, 11))),
             "kinetic", "cycle")
    c = Plate("Cycles", [k])
    c.set_info(W, sample="x")
    out = A.compute({c.id: c}, {"plate": c.id, "read": "Abs", "minutes_per_cycle": 2.5, "blank": False,
                                      "average": False})[0]
    assert np.allclose(out.iloc[:, -1], 0.02)
    fixed = A.compute({c.id: c}, {"plate": c.id, "read": "Abs", "range": [2.5, 10], "blank": False})[1]
    assert fixed.loc["A1", "t0"] == 3 and fixed.loc["A1", "t1"] == 10



def test_linear_range_low_wells_whole_and_initial_rate_preferred():
    g = np.random.default_rng(7)
    t = np.arange(0, 60, 1.0)
    rnd = lambda y: np.round(y / 0.001) * 0.001                       # noqa: E731  (readers give 3 decimals)
    # a low well with a little drift: its readings are no lag nor slowing, all of them give its slope
    for _ in range(20):
        y = rnd(0.08 + 4e-4 * t + g.normal(0, 0.004) * (t / 60) ** 2 + g.normal(0, 0.0015, 60))
        r = A.linear_range(t, y, whole_below=0.15)
        assert (r["t0"], r["t1"]) == (0.0, 59.0), r
    # a flat well (within the noise) uses all readings even without the plate's scale
    for _ in range(20):
        r = A.linear_range(t, rnd(0.08 + g.normal(0, 0.0015, 60)))
        assert (r["t0"], r["t1"]) == (0.0, 59.0), r
    # straight for long, the last readings a little steeper: the range is the long run at the start
    for _ in range(30):
        v = g.uniform(5e-3, 2e-2)
        y = 0.08 + v * t + g.normal(0, 0.0015, 60)
        tail = int(g.integers(6, 16))
        y[-tail:] += v * g.uniform(0.1, 0.3) * np.arange(1, tail + 1)
        r = A.linear_range(t, rnd(y))
        assert r["t0"] <= 10 and r["t1"] - r["t0"] >= 30 and abs(r["slope"] / v - 1) < 0.05, (r, v)
    # on a plate: wells rising by less than 5 % of the largest rise use all their readings
    from explot.plates.model import Plate, Read
    wells = ["A1", "A2", "A3"]
    data = pd.DataFrame({"A1": 0.08 + 0.04 * t, "A2": rnd(0.08 + 3e-4 * t + 0.003 * (t / 60) ** 2),
                         "A3": rnd(0.08 + g.normal(0, 0.0015, 60))}, index=t)
    p = Plate("P", [Read("A405", data, "kinetic")], {w: {"sample": w} for w in wells})
    d = A.well_values(p, p.reads[0], {"read": "A405"})
    assert (d.loc["A2", "t0"], d.loc["A2", "t1"]) == (0.0, 59.0)


def test_review_fixes_flags_ratio_steepest_and_replicates():
    from explot.plates.model import Plate, Read
    t = np.arange(0, 30, 1.0)
    # a curve without a straight part (curved throughout): reported and flagged, whatever pandas makes of the flag
    data = pd.DataFrame({"A1": 0.1 + 0.02 * t, "A2": 0.1 + 0.6 * (1 - np.exp(-t / 3)), "A3": 0.1 + 0.02 * t},
                        index=t)
    lay = {"A1": {"sample": "x", "replicate": 1}, "A2": {"sample": "x", "replicate": "1"},
           "A3": {"sample": "x", "replicate": 2}}
    p = Plate("P", [Read("A405", data, "kinetic")], lay)
    sheet, det, notes = A.compute({p.id: p}, {"plate": p.id, "read": "A405", "average": True, "low_signal": 0})
    assert A.failed(det.loc["A2", "ok"]) and not A.failed(det.loc["A1", "ok"]), det
    assert det.loc["A2", "t0"] == 0.0 and det.loc["A2", "slope"] > 0.05      # its start, not its plateau
    assert any("No linear range" in n and "A2" in n for n in notes), notes
    assert len(sheet) == 2 and sorted(sheet["Wells"]) == [1, 2]          # 1 and "1": one replicate
    assert not A.failed(None) and not A.failed(np.nan)
    # steepest slope of a falling curve (luminescence decay) is its steepest fall
    y = 100 * np.exp(-t / 10)
    assert A.steepest(t, y, 5)["t0"] == 0.0
    # ratio: a zero or negative denominator leaves the well empty, with a note
    ep = pd.DataFrame({"A1": [2.0], "A2": [3.0], "A3": [4.0]}, index=[0.0])
    den = pd.DataFrame({"A1": [1.0], "A2": [0.0], "A3": [-1.0]}, index=[0.0])
    q = Plate("Q", [Read("F", ep, "endpoint"), Read("R", den, "endpoint")],
              {w: {"sample": w} for w in ("A1", "A2", "A3")})
    sh, _, notes = A.compute({q.id: q}, {"plate": q.id, "read": "F", "ratio": {"plate": q.id, "read": "R"},
                                        "average": False})
    assert sh.set_index("Well")["F / R"].fillna(-9).tolist() == [2.0, -9, -9] and any("Divided" in n for n in notes)
    # no replicates and several wells per sample: the note says what n is
    r = Plate("R", [Read("F", ep, "endpoint")], {w: {"sample": "s"} for w in ("A1", "A2", "A3")})
    _, _, notes = A.compute({r.id: r}, {"plate": r.id, "read": "F", "average": False})
    assert any("No replicates set" in n for n in notes), notes


def test_jumps_and_detector_limit():
    from explot.plates import readers
    g = np.random.default_rng(11)
    t = np.arange(0, 60, 1.0)
    # one reading jumps (a bubble): no range spans it, the longer straight part is used
    y = 0.3 + 0.0025 * t + g.normal(0, 0.0012, 60)
    y[27:] += 0.017
    r = A.linear_range(t, np.round(y, 3))
    assert (r["t0"] >= 27 or r["t1"] <= 26) and r["t1"] - r["t0"] >= 25 and abs(r["slope"] / 0.0025 - 1) < 0.1, r
    # readings at the detector's ceiling (9.999) are left out, the rest kept
    data = pd.DataFrame({"A1": [0.9, 3.0, 9.999, 9.999], "A2": [0.5, 9.999, 9.999, 9.999],
                         **{f"A{k}": [0.1 * k, 0.2 * k, 0.3 * k, 0.4 * k] for k in range(3, 9)}}, index=[0.0, 1, 2, 3])
    rows = [["Time [min]"] + list(data.index)] + [[w] + list(data[w]) for w in data]
    q = readers.parse(rows).reads[0]
    assert q.data["A1"].notna().sum() == 2 and q.data["A3"].notna().all() and any("limit" in n for n in q.notes)


def _biff2(path, rows):
    """A minimal Excel 2.x worksheet (BIFF2), as Berthold MikroWin writes them."""
    import struct
    out = [struct.pack("<HHHH", 0x0009, 4, 0x0002, 0x0010)]
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if v is None:
                continue
            if isinstance(v, str):
                b = v.encode("cp1252")
                out.append(struct.pack("<HHHH3sB", 0x0004, 8 + len(b), r, c, b"\0\0\0", len(b)) + b)
            else:
                out.append(struct.pack("<HHHH3sd", 0x0003, 15, r, c, b"\0\0\0", float(v)))
    out.append(struct.pack("<HH", 0x000A, 0))
    with open(path, "wb") as f:
        f.write(b"".join(out))


def test_real_world_exports_berthold_mars_partial_and_pairs():
    from explot.plates import readers
    from explot.plates.model import Plate, Read
    with tempfile.TemporaryDirectory() as d:
        # Berthold CENTRO / MikroWin: old .xls, header text, wells across a row, times in seconds
        head = [["----- General Data -----"], ["Measurement", "Type: Nonequidistance Kinetic"],
                ["Reader", "BertholdTech CENTRO"], [], ["Default [ RLU ]"], ["Pos/Time [sec]"] + W]
        body = [[s] + [1000.0 + 10 * k + s for k in range(96)] for s in (0.0, 43.0, 86.0, 130.0)]
        paths = {}
        for word in ("FLuc1", "RLuc1"):
            paths[word] = os.path.join(d, f"20261029FK_{word}.xls")
            _biff2(paths[word], head + body)
        (p,) = readers.load(paths["FLuc1"])
        r = p.reads[0]
        assert r.name == "Luminescence (RLU)" and r.kinetic and r.time_unit == "min"
        assert np.allclose(r.data.index, [0, 43 / 60, 86 / 60, 130 / 60]) and r.data.loc[0.0, "B1"] == 1120.0
        assert not readers.doubts(p)
        # two files of one plate, two reporters: offered as a pair, combined into one plate with two reads
        a, b = readers.load(paths["FLuc1"])[0], readers.load(paths["RLuc1"])[0]
        other = readers.load(paths["FLuc1"])[0]
        other.name, other.source = "20261029FK_FLuc2", "x.xls"
        assert readers.pairs([a, b, other], [10.0, 70.0, 5000.0]) == [(0, 1, "FLuc1", "RLuc1")]
        c = readers.combine(a, b, "FLuc1", "RLuc1")
        assert [q.name for q in c.reads] == ["FLuc1", "RLuc1"] and c.name == "20261029FK_FLuc1+RLuc1"
        sheet, _, _ = A.compute({c.id: c}, {"plate": c.id, "read": "FLuc1", "metric": A.METRICS[3],
                                           "ratio": {"plate": c.id, "read": "RLuc1"}})
        assert np.allclose(sheet.iloc[:, -1], 1.0)
        # MARS: a partly filled plate grid with the reader's blank correction, and a sheet repeating it
        grid = lambda title, vals: [[None, title], [None] + list(range(1, 13))] + \
            [[row] + ([vals.get((row, c)) for c in range(1, 13)]) for row in "ABCDEFGH"]   # noqa: E731
        raw = {(row, c): 100.0 * c + i for i, row in enumerate("ABCD") for c in range(1, 8)}
        corr = {k: v - 50 for k, v in raw.items() if k[1] != 7}
        rows = [["Test Name: Betalain Endpoint"], ["Fluorescence (FI)"], []] + \
            grid("1. Blank corrected based on Raw Data (560-10/605-20)", corr) + [[]] + \
            grid("2. Raw Data (560-10/605-20)", raw)
        table = [["Well"] + [f"{r}{c:02d}" for (r, c) in raw], ["Raw Data (560-10/605-20)"] + list(raw.values())]
        x = os.path.join(d, "mars.xlsx")
        with pd.ExcelWriter(x) as xw:
            pd.DataFrame(rows).to_excel(xw, sheet_name="End point", header=False, index=False)
            pd.DataFrame(table).to_excel(xw, sheet_name="Row 1 - Row 28", header=False, index=False)
        plates = readers.load(x)
        assert len(plates) == 1, [q.name for q in plates]                  # the repeated sheet is left out
        q = plates[0]
        assert [r.name for r in q.reads] == ["Blank corrected (560-10/605-20)", "Raw Data (560-10/605-20)"]
        assert len(q.reads[1].wells) == 28 and len(q.reads[0].wells) == 24
        assert q.wells_of("Blank") == ["A7", "B7", "C7", "D7"]             # left out of the blank correction
        # a file with nothing measured is no plate
        empty = os.path.join(d, "empty.xls")
        _biff2(empty, [["----- General Data -----"], [0.0] * 12])
        assert readers.load(empty) == []
        # doubts: no name, cycle numbers only
        z = Plate("Z", [Read("Read 1", pd.DataFrame({"A1": [1.0, 2, 3]}, index=[1.0, 2, 3]), "kinetic", "cycle")])
        assert len(readers.doubts(z)) == 3


def test_import_check_and_copy_paste_wells():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.plates.model import Plate, Read
    from explot.ui.main_window import MainWindow
    from explot.ui.plates_page import ImportCheck
    data = pd.DataFrame({w: [1.0, 2.0, 3.0] for w in W}, index=[1.0, 2.0, 3.0])
    p = Plate("P", [Read("Read 1", data, "kinetic", "cycle"), Read("B", data.iloc[:1], "endpoint")])
    dlg = ImportCheck([p])
    _, _, item, spin = dlg.rows[0]
    item.setText("Absorbance 405")
    spin.setValue(2.0)
    dlg.rows[1][2].setCheckState(Qt.Unchecked)
    (q,) = dlg.result_plates()
    assert [r.name for r in q.reads] == ["Absorbance 405"] and list(q.reads[0].data.index) == [2.0, 4.0, 6.0]
    assert q.reads[0].time_unit == "min"
    w = MainWindow()
    pg = w.plates_page
    pg.plates = [Plate("L", [Read("F", data.iloc[:1], "endpoint")])]
    pg._refresh_all()
    pl = pg.current
    pl.set_info(["A1", "A2", "B1"], sample="ctrl", treatment="DMSO", replicate=1)
    pl.set_info(["B2"], type="Blank", sample="Blank")
    pg.view.selected = {"A1", "A2", "B1", "B2"}
    pg.copy_wells()
    assert QApplication.clipboard().text() == "ctrl\tctrl\nctrl\tBlank"
    pg.view.selected = {"E5"}
    pg.paste_names(QApplication.clipboard().text())
    assert pl.info("E6") == {**pl.info("A2")} and pl.info("F6")["type"] == "Blank"
    assert pg.view.selected == {"E5", "E6", "F5", "F6"}
    # renaming the pasted wells keeps the rest
    pg.f_sample.setEditText("drug")
    pg.apply_layout()
    assert pl.info("E5")["sample"] == "drug" and pl.info("E5")["treatment"] == "DMSO" and pl.info("A1")["sample"] == "ctrl"
    # names copied from Excel still paste as names
    QApplication.clipboard().setText("x\ty")
    pg.view.selected = {"H1"}
    pg.paste_names(QApplication.clipboard().text())
    assert pl.info("H2")["sample"] == "y"
    w._dirty = False
    pg.plates = []                       # (plates without a data sheet: closing would ask about them)
    w.close()
    del app


def _seap_file(path):
    """A Tecan-like kinetic export (wells as columns) of a SEAP assay: 4 samples × 2 treatments × 3 replicates."""
    t = np.arange(0, 40, 2.0)
    rows = [["Application: Tecan i-control"], ["Label: A405"], [], ["Cycle Nr.", "Time [s]", "Temp. [°C]"] + W]
    true = {}
    for i, w in enumerate(W):
        v = 0.0005 if w in ("H11", "H12") else 0.003 * (1 + (i % 12) // 3) * (2 if (i // 12) % 2 else 1)
        true[w] = v
    for k, tt in enumerate(t):
        rows.append([k + 1, tt * 60, 37.0] + [0.05 + true[w] * tt + rng.normal(0, 0.0005) for w in W])
    pd.DataFrame(rows).to_excel(path, header=False, index=False)
    return true


def test_plates_tab_end_to_end():
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    with tempfile.TemporaryDirectory() as d:
        path = os.path.join(d, "seap.xlsx")
        _seap_file(path)
        w = MainWindow()
        pg = w.plates_page
        assert pg.import_file(path)
        p = pg.current
        assert p.reads[0].kinetic and pg.read_combo.currentText() == "A405"
        # columns 1-3: sample 1, 4-6: sample 2 …; rows A, C, E: DMSO; B, D, F: drug; replicate by row pair
        for r, row in enumerate("ABCDEF"):
            for c in range(12):
                p.set_info([f"{row}{c + 1}"], sample=f"S{c // 3 + 1}", treatment="Drug" if r % 2 else "DMSO",
                           replicate=r // 2 + 1)
        pg.view.selected = {"H11", "H12"}
        pg.f_type.setCurrentText("Blank")
        pg.apply_layout()
        assert p.wells_of("Blank") == ["H11", "H12"]
        pg.a_seap.setChecked(True)
        pg.a_avg.setChecked(True)
        pg._recompute()
        sheet = pg.result[0]
        assert list(sheet.columns[:3]) == ["Sample", "Treatment", "Replicate"] and len(sheet) == 4 * 2 * 3
        assert pg.b_go.text().startswith("Create data sheet")
        pg.make_sheet()
        name = pg.a_sheet.text()
        assert pg.b_go.text().startswith("Show graph") and w.tabs.currentIndex() == 0
        assert name in w.book and w.book[name].equals(sheet)
        from explot.guess import guess
        gu = guess(sheet)                 # Sample along X, Treatment as groups, Replicate as the replicates
        assert (gu["x"], gu["group"], gu["replicate"], gu["y"]) == ("Sample", "Treatment", "Replicate",
                                                                    [A.SEAP_LABEL]), gu
        # a layout change updates the linked sheet
        p.set_info(["A1", "A2", "A3"], sample="Renamed")
        pg._edited()
        pg._recompute()
        assert "Renamed" in set(w.book[name]["Sample"])
        # a range dragged on the curves of selected wells
        pg.view.selected = {"A4"}
        pg._range_dragged(4.0, 20.0)
        pg._recompute()
        assert pg.result[1].loc["A4", "t0"] == 4.0 and pg.result[1].loc["A4", "t1"] == 20.0
        proj = os.path.join(d, "p.explot")
        w.project_path = proj
        assert w.save_project()
        w._dirty = False
        w.close()
        w2 = MainWindow()
        assert w2.load_file(proj)
        q = w2.plates_page.current
        assert q is not None and q.info("A1")["sample"] == "Renamed" and w2.plates_page.a_seap.isChecked()
        assert w2.plates_page.spec()["ranges"]["A4"] == [4.0, 20.0]
        # files dropped on the Plates tab become plates; a file without plate data is reported, not added
        junk = os.path.join(d, "junk.csv")
        pd.DataFrame({"a": [1, 2], "b": [3, 4]}).to_csv(junk, index=False)
        from PySide6.QtWidgets import QMessageBox
        QMessageBox.information = staticmethod(lambda *a, **k: QMessageBox.Ok)
        n = len(w2.plates_page.plates)
        assert len(w2.plates_page.import_files([path, junk])) == 1 and len(w2.plates_page.plates) == n + 1
        w2._dirty = False
        w2.close()
        del app


def test_example_plates_open_with_layouts_and_results():
    """Example data brings four simulated plates, labelled and analysed (sample_data/plates)."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    assert w.open_example() and not w._dirty
    pg = w.plates_page
    assert [p.name for p in pg.plates] == ["SEAP kinetic (Tecan)", "Dual luciferase (MARS)", "NanoLuc kinetic (Tecan)",
                                           "Light-induced SEAP (CLARIOstar)"]
    assert not pg.b_examples.isVisibleTo(pg)
    means = {}
    for i, p in enumerate(pg.plates):
        pg.list.setCurrentRow(i)
        pg._recompute()
        app.processEvents()
        sheet = pg.result[0]
        v = sheet.columns[-1]
        assert len(sheet) == (80 if i == 3 else 72) and sheet[v].notna().all(), (p.name, sheet)   # every well
        means[p.name] = sheet.pivot_table(index="Sample", columns="Treatment", values=v, aggfunc="mean")
    seap = means["SEAP kinetic (Tecan)"]
    assert pg.plates[0].wells_of("Blank") == ["H1", "H2", "H3"]
    assert 4 < seap.loc["Promoter WT", "Induced"] / seap.loc["Promoter WT", "Control"] < 8
    luc = means["Dual luciferase (MARS)"]
    assert 4 < luc.loc["siControl", "Stimulus"] / luc.loc["siControl", "Vehicle"] < 9
    assert luc.loc["siGene A", "Stimulus"] / luc.loc["siGene A", "Vehicle"] < 2.5
    assert any("OVER" in n for r in pg.plates[2].reads for n in r.notes)
    light = means["Light-induced SEAP (CLARIOstar)"]        # as the 'Reporter assay' sheet (U/L)
    assert 140 < light.loc["HEKT-287", "455 nm"] < 200 and 0.5 < light.loc["CHO-287", "Dark"] < 3
    assert (light["455 nm"] / light["Dark"] > 4).all()
    w._dirty = False
    pg.plates = []
    w.close()


def test_wells_kept_by_default_and_short_read_names():
    """One row per well unless the technical replicates are averaged (the same sample, treatment and replicate
    then give one row); MARS's
    'Raw Data (Firefly)' is 'Firefly' in the sheet; a blank divided by ~0 is not reported."""
    ff = pd.DataFrame({w: [v] for w, v in zip(W[:6] + ["H12"], [10, 12, 11, 20, 22, 21, 1])}, index=[0.0])
    rl = pd.DataFrame({w: [v] for w, v in zip(W[:6] + ["H12"], [2, 2, 2, 2, 2, 2, 1])}, index=[0.0])
    p = Plate("Dual", [Read("Raw Data (Firefly)", ff, "endpoint"), Read("Raw Data (Renilla)", rl, "endpoint")])
    p.set_info(W[:3], sample="A", replicate=1)
    p.set_info(W[3:6], sample="B", replicate=1)
    p.set_info(["H12"], type="Blank")
    sheet, _, notes = A.compute({p.id: p}, {"plate": p.id, "read": "Raw Data (Firefly)", "blank": True,
                                            "ratio": {"plate": p.id, "read": "Raw Data (Renilla)"}})
    assert len(sheet) == 6 and "Firefly / Renilla" in sheet.columns, sheet
    avg = A.compute({p.id: p}, {"plate": p.id, "read": "Raw Data (Firefly)", "average": True})[0]
    assert len(avg) == 2 and avg["Wells"].tolist() == [3, 3]
    assert not any("Divided" in n for n in notes), notes


def test_plate_sheet_graph_and_tests_follow_the_replicates():
    """A plate sheet (one value per experiment and condition) opens as bars, compared within each experiment;
    removing the replicate numbers never leaves a paired test without its column, and Results warns that
    wells are not n."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.core import stats as st
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    assert w.open_example()
    pg = w.plates_page
    w._go_view(4)
    pg.list.setCurrentRow(0)
    app.processEvents()
    p = pg.current
    pg.a_avg.setChecked(True)                   # the technical replicates averaged first
    app.processEvents()
    pg.make_sheet()
    app.processEvents()
    w.render()
    assert w.kind.currentText() == "Bar" and w.rep_col.currentText() == "Replicate"
    # experiments are not paired by default (the numbers do not say the groups were done together) …
    assert w.stats_panel.settings()["test_type"] not in st.PAIRED_TWO_SAMPLE
    from explot import advice
    offer = [h for h in advice.hints(w.last_result.stats, None, w._design(w.spec())) if h.button == "Use paired tests"]
    assert offer and "done together" in offer[0].text
    w.stats_panel.apply(offer[0].action)        # … Results offers it
    w.render()
    assert w.stats_panel.settings()["test_type"] in st.PAIRED_TWO_SAMPLE
    p_avg = [c.p_value for c in w.last_result.stats.comparisons]
    pg.a_avg.setChecked(False)                  # every well in the sheet: the same bars and tests
    pg.make_sheet()
    app.processEvents()
    w.render()
    assert len(w.book[w.current_sheet]) == 72 and w.kind.currentText() == "Bar"
    assert np.allclose([c.p_value for c in w.last_result.stats.comparisons], p_avg)
    for info in p.layout.values():
        info["replicate"] = ""
    pg.a_avg.setChecked(False)
    pg.make_sheet()
    app.processEvents()
    w.render()
    assert w.stats_panel.settings()["test_type"] not in st.PAIRED_TWO_SAMPLE
    assert any("technical replicates" in h.text for h in w._plate_hints(w.spec(), w.last_result))
    for info in p.layout.values():              # every well replicate 1: one experiment; SEAP is still the value
        if info.get("type") == "Sample":
            info["replicate"] = 1
    pg.make_sheet()
    app.processEvents()
    w.render()
    assert w.spec().y == ["SEAP (U/L)"] and np.isfinite(w.last_result.stats.comparisons[0].p_value)
    assert any("one experiment" in h.text for h in w._plate_hints(w.spec(), w.last_result))
    w._dirty = False
    w.close()


def test_peak_mean_time_to_peak_and_time_window():
    """Kinetic luminescence: maximum, mean, time to peak and the area, over the whole read or a time window."""
    tt = np.arange(0, 31, 1.0)
    curve = 100 * np.exp(-((tt - 10) / 4) ** 2) + 10             # a peak of 110 at 10 min
    p = Plate("Lum", [Read("Lum", pd.DataFrame({"A1": curve, "A2": curve * 2}, index=tt), "kinetic")])
    p.set_info(["A1", "A2"], sample="s")
    def val(metric, window=None, well="A1"):
        out = A.well_values(p, p.reads[0], {"metric": metric, "window": window, "blank": False})
        return out.at[well, "value"], out.loc[well]
    assert np.isclose(val("Maximum (peak)")[0], 110) and np.isclose(val("Maximum (peak)", well="A2")[0], 220)
    assert np.isclose(val("Time to peak")[0], 10)
    assert np.isclose(val("Mean of the readings")[0], curve.mean())
    assert np.isclose(val("Mean of the readings", [20, 30])[0], curve[20:].mean())
    v, row = val("Area under the curve", [5, 15])
    assert np.isclose(v, np.trapezoid(curve[5:16], tt[5:16])) and (row["t0"], row["t1"]) == (5, 15)
    assert np.isclose(val("Last value", [0, 12])[0], curve[12])
    assert np.isnan(val("Maximum (peak)", [40, 50])[0])            # no readings in the window
    sheet = A.compute({p.id: p}, {"plate": p.id, "read": "Lum", "metric": "Time to peak", "blank": False})[0]
    assert "Lum time to peak (min)" in sheet.columns


def test_example_sheets_guess_alone_and_pair_only_subjects():
    """A sheet's first guess does not take the graph type of the sheet seen before; experiments are tested as
    independent groups (paired offered), donors and animals paired and drawn as lines, not as a SuperPlot."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.core import stats as st
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    assert w.load_file(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "sample_data",
                                    "example_data.xlsx"))
    def show(name):
        w.open_sheet(name)
        app.processEvents()
        w.render()
        return w.kind.currentText(), w.stats_panel.settings()["test_type"]
    first = show("Western blot")
    show("Cells from 4 experiments")                       # a scatter dot (SuperPlot) …
    assert show("Western blot") == first and first[0] == "Bar" and first[1] not in st.PAIRED_TWO_SAMPLE
    kind, test = show("Paired animals")
    assert kind == "Scatter dot" and test in st.PAIRED_TWO_SAMPLE
    notes = w.last_result.stats.notes
    assert not any(n.startswith("SuperPlot:") for n in notes)
    assert "Lines join the values of each animal" in w._methods_draft(w.spec(), w.last_result)
    w._dirty = False
    w.close()


def test_remove_one_field_of_selected_wells():
    """Clear › Remove the replicate takes only the replicate off the selected wells; the rest stays."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    assert w.open_example()
    pg = w.plates_page
    pg.list.setCurrentRow(3)
    app.processEvents()
    p = pg.current
    before = dict(p.info("A1"))
    pg.view.selected = ["A1", "A2", "E1", "B11"]               # B11 is a blank: it keeps no replicate anyway
    pg.clear_field("replicate")
    assert p.info("A1")["replicate"] in ("", None) and p.info("E1")["replicate"] in ("", None)
    assert (p.info("A1")["sample"], p.info("A1")["treatment"], p.info("A1")["type"]) == \
        (before["sample"], before["treatment"], before["type"])
    assert p.info("A3")["replicate"] == 1 and p.info("B11")["type"] == "Blank"
    pg.clear_field("treatment")
    assert p.info("A2")["treatment"] in ("", None) and p.info("A2")["sample"] == before["sample"]
    w._dirty = False
    pg.plates = []
    w.close()


def test_combine_plates_of_experiments_and_seap_per_other_plate():
    """The plates of several experiments in one sheet (each plate one experiment, or the wells' numbers kept),
    with the first plate's layout; SEAP (U/L) divided by a read on another plate."""
    import copy
    rows = [["Absorbance"], [], ["Well", "Content"] + [f"Raw Data (405) {k + 1}" for k in range(10)],
            ["", "Time [s]"] + [60 * k for k in range(10)]]
    for j, w in enumerate(W):
        rows.append([f"{w[0]}{int(w[1:]):02d}", "Sample X1"] + [0.05 + (0.01 + 0.001 * (j % 12)) * k for k in range(10)])
    p = readers.parse(rows)
    p.name = "Day 1"
    p.layout = {}
    for j, w in enumerate(W[:24]):
        p.layout[w] = {"type": "Sample", "sample": "A" if j % 12 < 6 else "B",
                       "treatment": "on" if j < 12 else "off", "replicate": 1}
    q = copy.deepcopy(p)
    q.id, q.name = "day2", "Day 2"
    q.layout = {w: {"type": "Sample", "sample": "X1"} for w in W}        # a reader's names: replaced
    s = {"plate": p.id, "read": p.reads[0].name, "metric": "Slope of the linear range", "blank": False,
         "combine": {"plates": ["day2"], "replicate": "plate"}}
    sheet, _, notes = A.compute({p.id: p, q.id: q}, s)
    assert len(sheet) == 48 and list(sheet.columns[:5]) == ["Sample", "Treatment", "Replicate", "Plate", "Well"]
    assert sorted(sheet["Replicate"].unique()) == [1, 2] and set(sheet["Sample"]) == {"A", "B"}
    avg = A.compute({p.id: p, q.id: q}, {**s, "average": True})[0]
    assert len(avg) == 8 and (avg["Wells"] == 6).all()
    _, _, notes = A.compute({p.id: p, q.id: q}, {**s, "combine": {"plates": ["day2"], "replicate": "wells"}})
    assert any("on several plates" in n for n in notes)
    own = A.compute({p.id: p, q.id: q}, {**s, "combine": {"plates": ["day2"], "same_layout": False}})[0]
    assert "X1" in set(own["Sample"])                                      # each plate's own layout
    # SEAP (U/L) per luciferase on another plate, matched by well
    luc = pd.DataFrame({w: [2.0] for w in W}, index=[0.0])
    lp = Plate("Luc", [Read("Raw Data (Firefly)", luc, "endpoint")])
    one = A.compute({p.id: p, lp.id: lp}, {**s, "combine": None, "seap": {},
                                          "ratio": {"plate": lp.id, "read": "Raw Data (Firefly)"}})[0]
    seap = A.compute({p.id: p}, {**s, "combine": None, "seap": {}})[0]
    assert one.columns[-1] == "SEAP (U/L) / Firefly (Luc)"
    assert np.allclose(one.iloc[:, -1].to_numpy(), seap["SEAP (U/L)"].to_numpy() / 2)


def test_divide_by_another_plates_own_result():
    """mCherry / SEAP: the SEAP plate's read as its own analysis gives it (slope in U/L), not with the
    mCherry plate's settings; the Plates tab passes that analysis on."""
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import QStandardPaths
    from PySide6.QtWidgets import QApplication
    QStandardPaths.setTestModeEnabled(True)
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    assert w.open_example()
    pg = w.plates_page
    seap = pg.plates[3]                                             # light-induced SEAP, U/L
    mch = Plate("mCherry", [Read("mCherry", pd.DataFrame({x: [5000.0] for x in seap.reads[0].data.columns},
                                                        index=[0.0]), "endpoint")])
    mch.layout = {k: dict(v) for k, v in seap.layout.items()}
    pg.plates.append(mch)
    pg.analyses[mch.id] = {"read": "mCherry", "blank": False, "ratio": {"plate": seap.id, "read": seap.reads[0].name,
                                                                        "match": "Same well"}}
    s = pg.spec(mch)
    assert s["ratio"]["spec"]["seap"]                                 # the SEAP plate's own analysis
    sheet = A.compute({q.id: q for q in pg.plates}, s)[0]
    units = A.compute({q.id: q for q in pg.plates}, pg.spec(seap))[0].set_index("Well")["SEAP (U/L)"]
    col = sheet.columns[-1]
    assert col.startswith("mCherry / SEAP (U/L)"), col
    got = sheet.set_index("Well")[col]
    assert np.allclose(got.to_numpy(), (5000.0 / units.reindex(got.index)).to_numpy(), equal_nan=True)
    w._dirty = False
    pg.plates = []
    w.close()


def test_formula_over_reads_and_other_plates():
    """Calculate: any formula over this plate's reads (short or full names), SEAP, and other plates' reads as
    their own analysis gives them; unsafe or unknown names are refused."""
    import json
    from pathlib import Path
    ROOT = Path(__file__).resolve().parent.parent
    lay = json.loads((ROOT / "sample_data" / "plates" / "layouts.json").read_text())
    d = readers.load(str(ROOT / "sample_data" / "plates" / "Dual luciferase (MARS).xlsx"))[0]
    d.layout = lay["Dual luciferase (MARS).xlsx"]["layout"]
    s = {**lay["Dual luciferase (MARS).xlsx"]["analysis"], "plate": d.id}
    base = A.compute({d.id: d}, s)[0]                                    # Firefly / Renilla (the ratio)
    f = A.compute({d.id: d}, {**s, "formula": {"expr": "Firefly / [Raw Data (Renilla)] * 100", "name": "F/R (%)"}})[0]
    assert f.columns[-1] == "F/R (%)" and np.allclose(f["F/R (%)"], base.iloc[:, -1] * 100)
    off = A.compute({d.id: d}, {**s, "formula": {"expr": "Firefly * 2", "on": False}})[0]
    assert off.columns[-1] == base.columns[-1]                           # switched off: the ratio again
    sp = readers.load(str(ROOT / "sample_data" / "plates" / "Light-induced SEAP (CLARIOstar).xlsx"))[0]
    sp.layout = lay["Light-induced SEAP (CLARIOstar).xlsx"]["layout"]
    own = {**lay["Light-induced SEAP (CLARIOstar).xlsx"]["analysis"]}
    units = A.compute({sp.id: sp}, {**own, "plate": sp.id, "read": sp.reads[0].name})[0].set_index("Well")["SEAP (U/L)"]
    x = A.compute({d.id: d, sp.id: sp}, {**s, "formula": {"expr": f"Firefly / [{sp.name}: SEAP]",
                                                          "specs": {sp.id: own}}})[0].set_index("Well")
    fire = A.compute({d.id: d}, {**s, "ratio": None})[0].set_index("Well").iloc[:, -1]
    w = [k for k in x.index if k in units.index and units[k] > 0]
    assert np.allclose(x.loc[w].iloc[:, -1], fire[w] / units[w])
    for bad in ("__import__('os')", "Firefly.__class__", "Luc / 2"):
        try:
            A.compute({d.id: d}, {**s, "formula": {"expr": bad}})
            raise AssertionError(bad)
        except ValueError:
            pass


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
            print(f"PASS {t.__name__}")
        except Exception as e:  # noqa: BLE001
            failed += 1
            import traceback
            traceback.print_exc()
            print(f"FAIL {t.__name__}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
