"""qPCR: reading instrument exports (old Excel, CSV with decimal commas), the run model, quality checks and
relative expression (ΔΔCt, efficiency-corrected, several reference genes).  All data here are made up."""
import json
import math
import os
import sys
import tempfile

import numpy as np

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.core import oldexcel  # noqa: E402
from explot.qpcr import analysis as A  # noqa: E402
from explot.qpcr import qc, readers  # noqa: E402
from explot.qpcr.model import Run, size_for, well_type  # noqa: E402

HEAD = [["Title:", "test run"], ["Date/Time:", "01/02/2026 09:00:00", "01/02/2026 10:30:00"],
        ["Device:", "qTOWER³/G", "TEST-1"], ["Operator:", "someone"],
        ["Colors+Dyes:", "Pos", "Color Module", "Dye", "Gain", "Meas", "Refr"],
        [None, 1.0, "Blue.470.520", "SybrGreen", 5.0, "*", None], ["Melt active:", "Yes"], []]


def _run(cts, genes=("REF", "GOI"), reps=2, spread=0.05):
    """cts: {(sample, condition): {gene: Ct}} → a Run with ``reps`` wells per sample and gene."""
    r = Run("t")
    i = 0
    for (smp, cond), per in cts.items():
        for gene in genes:
            for k in range(reps):
                well = f"{'ABCDEFGH'[i // 12]}{i % 12 + 1}"
                i += 1
                ct = per.get(gene)
                ct = None if ct is None else ct + (spread if k % 2 else -spread)
                r.records.append({"well": well, "dye": "", "gene": gene, "ct": ct, "no_ct": ct is None, "tm": None,
                                  "quantity": None})
                r.set_well(well, sample=smp, condition=cond, type="Sample")
    return r


def _tmp(name, data):
    d = tempfile.mkdtemp()
    p = os.path.join(d, name)
    with open(p, "wb") as f:
        f.write(data)
    return p


# ------------------------------------------------------------------------------------------ files
def test_biff2_round_trip_and_reader():
    rows = HEAD + [["Well", "Sample name", "Dye", "Gene", "Ct", "Mean Ct", "Sample type", "Std.Dev. Ct"],
                   ["A1", "WT 1", "SybrGreen", "GAPDH", 18.25, 18.3, "Unknown", 0.07],
                   ["A2", "WT 1", "SybrGreen", "GAPDH", 18.35, 18.3, "Unknown", 0.07],
                   ["A3", "NTC", "SybrGreen", "GAPDH", "No Ct", None, "NTC", None],
                   ["A4", "", "", "", None, None, "Empty", None]]
    d = tempfile.mkdtemp()
    p = os.path.join(d, "run.xls")
    oldexcel.write(p, rows)
    with open(p, "rb") as f:
        assert oldexcel.is_biff(f.read(8))
    back = oldexcel.read(p)[0][1]
    assert back[len(HEAD)][0] == "Well" and back[len(HEAD) + 1][4] == 18.25
    runs, notes = readers.load(p)
    assert len(runs) == 1, notes
    r = runs[0]
    assert r.name == "run" and r.meta["device"].startswith("qTOWER") and r.meta["date"].startswith("01/02/2026")
    assert r.genes() == ["GAPDH"] and r.info("A3")["type"] == "NTC" and r.info("A1")["sample"] == "WT 1"
    a3 = r.records_of("A3")[0]
    assert a3["ct"] is None and a3["no_ct"]
    assert r.info("A4")["type"] == "Empty" and not r.records_of("A4")


def test_csv_with_semicolons_and_decimal_commas():
    text = ("Title:;x\nDevice:;qTOWER³/G;TEST-1\n\nWell;Sample name;Dye;Gene;Ct;Mean Ct;Sample type\n"
            "B1;KO 1;SybrGreen;Actb;21,48;21,5;Unknown\nB2;KO 1;SybrGreen;Actb;21,52;21,5;Unknown\n"
            "B3;neg;SybrGreen;Actb;No Ct;;Negative control\n")
    runs, notes = readers.load(_tmp("ko.csv", text.encode("cp1252")))
    assert len(runs) == 1, notes
    r = runs[0]
    cts = sorted(x["ct"] for x in r.records if x["ct"] is not None)
    assert cts == [21.48, 21.52]
    assert r.info("B3")["type"] == "Negative control"


def test_old_seven_column_export_and_type_words():
    rows = [["Well", "Type", "Sample", "Gene", "Ct", "Quantity", "Exclusion"],
            ["C1", "UNKN", "s1", "g", 25.1, None, ""], ["C2", "NTC", "", "g", "No Ct", None, ""],
            ["C3", "STD", "std 1", "g", 15.0, 1000.0, ""]]
    r, note = readers.parse(rows, "old", "old.xls")
    assert r is not None, note
    assert r.info("C1")["type"] == "Sample" and r.info("C2")["type"] == "NTC" and r.info("C3")["type"] == "Standard"
    assert r.records_of("C3")[0]["quantity"] == 1000.0
    assert well_type("unknown") == "Sample" and well_type("Neg. control") in ("Negative control", "Sample")


def test_melt_export_joins_its_run():
    res = HEAD + [["Well", "Sample name", "Dye", "Gene", "Ct", "Sample type"], ["A1", "s", "SybrGreen", "g", 20.0,
                                                                                   "Unknown"]]
    tm = HEAD + [["Well", "Sample name", "Sample type", "Gene", "Tm"], ["A1", "s", "Unknown", "g", 82.4]]
    r1, _ = readers.parse(res, "run", "run.xls")
    r2, _ = readers.parse(tm, "run_Tm", "run_Tm.xls")
    assert r1.same_run(r2)
    r1.merge(r2)
    assert r1.records_of("A1")[0]["tm"] == 82.4 and r1.records_of("A1")[0]["ct"] == 20.0


def test_rtpx_is_refused_with_advice():
    runs, notes = readers.load(_tmp("x.rtpx", b"\x00\x01binary"))
    assert not runs and "export" in " ".join(notes).lower()


def test_run_json_and_plate_size():
    r = _run({("a", "C"): {"REF": 18, "GOI": 25}})
    r.set_well("A1", excluded=True, note="bubble")
    back = Run.from_json(json.loads(json.dumps(r.to_json())))
    assert back.table().equals(r.table()) and back.info("A1")["excluded"] and back.info("A1")["note"] == "bubble"
    assert size_for(["A1", "H12"]) == (8, 12) and size_for(["P24"]) == (16, 24)


# ------------------------------------------------------------------------------------------ analysis
def test_ddct_matches_hand_calculation():
    r = _run({("C1", "Ctrl"): {"REF": 20.0, "GOI": 25.0}, ("C2", "Ctrl"): {"REF": 20.2, "GOI": 25.4},
              ("T1", "Treat"): {"REF": 20.1, "GOI": 23.0}, ("T2", "Treat"): {"REF": 19.9, "GOI": 22.6}})
    res, notes = A.relative(r.table(), {"references": ["REF"], "control": "Ctrl"})
    row = res.set_index("Sample").loc["T1"]
    # ΔCt 2.9, control mean ΔCt 5.1: ΔΔCt −2.2, fold change 2^2.2
    assert math.isclose(row["ΔCt"], 2.9, abs_tol=1e-9) and math.isclose(row["ΔΔCt"], -2.2, abs_tol=1e-9)
    assert math.isclose(row["Fold change"], 2 ** 2.2, rel_tol=1e-4)
    assert math.isclose(res[res["Condition"] == "Ctrl"]["log2 fold change"].mean(), 0, abs_tol=1e-9)
    assert any("2.0" in n for n in notes)
    assert "Livak" in A.methods(r.table(), {"references": ["REF"], "control": "Ctrl"})


def test_efficiency_correction_is_pfaffl():
    r = _run({("C1", "Ctrl"): {"REF": 20.0, "GOI": 25.0}, ("T1", "Treat"): {"REF": 20.5, "GOI": 23.0}})
    res, _ = A.relative(r.table(), {"references": ["REF"], "control": "Ctrl", "efficiency": {"GOI": 1.9, "REF": 2.0}})
    want = 1.9 ** (25.0 - 23.0) / 2.0 ** (20.0 - 20.5)
    assert math.isclose(res.set_index("Sample").loc["T1", "Fold change"], want, rel_tol=1e-4)
    assert "ΔΔCt" not in res.columns                      # ΔΔCt is only shown when it equals −log2 fold change
    assert "Pfaffl" in A.methods(r.table(), {"references": ["REF"], "efficiency": {"GOI": 1.9}})


def test_two_reference_genes_use_their_geometric_mean():
    r = _run({("C1", "Ctrl"): {"R1": 18.0, "R2": 22.0, "GOI": 26.0},
              ("T1", "Treat"): {"R1": 19.0, "R2": 22.0, "GOI": 25.0}}, genes=("R1", "R2", "GOI"))
    res, _ = A.relative(r.table(), {"references": ["R1", "R2"], "control": "Ctrl"})
    # reference Ct: mean of R1 and R2 (geometric mean of their quantities): 20 → 20.5; GOI 26 → 25
    assert math.isclose(res.set_index("Sample").loc["T1", "log2 fold change"], 1.5, abs_tol=1e-9)
    assert list(res["Gene"].unique()) == ["GOI"]


def test_no_ct_samples_and_errors_are_explained():
    r = _run({("C1", "Ctrl"): {"REF": 20.0, "GOI": 25.0}, ("C2", "Ctrl"): {"REF": 20.0, "GOI": None},
              ("T1", "Treat"): {"REF": None, "GOI": 23.0}})
    res, notes = A.relative(r.table(), {"references": ["REF"], "control": "Ctrl"})
    assert list(res["Sample"]) == ["C1"]
    text = " ".join(notes)
    assert "without any Ct" in text and "reference gene" in text
    for bad, msg in (({"references": []}, "reference"), ({"references": ["XYZ"]}, "not on the plate"),
                     ({"references": ["REF", "GOI"]}, "gene of interest")):
        try:
            A.relative(r.table(), bad)
            raise AssertionError("no error")
        except ValueError as e:
            assert msg in str(e), e


def test_excluded_wells_and_types_are_left_out():
    r = _run({("C1", "Ctrl"): {"REF": 20.0, "GOI": 25.0}, ("T1", "Treat"): {"REF": 20.0, "GOI": 23.0}})
    bad = [x["well"] for x in r.records if x["gene"] == "GOI" and r.info(x["well"])["sample"] == "T1"][0]
    for x in r.records:
        if x["well"] == bad:
            x["ct"] = 30.0
    r.set_well(bad, excluded=True)
    res, _ = A.relative(r.table(), {"references": ["REF"], "control": "Ctrl"})
    t1 = res.set_index("Sample").loc["T1"]
    assert t1["Wells"] == 1 and math.isclose(t1["Ct"], 23.05, abs_tol=1e-9)


# ------------------------------------------------------------------------------------------ checks
def test_quality_checks():
    r = _run({("C1", "Ctrl"): {"REF": 20.0, "GOI": 25.0}, ("C2", "Ctrl"): {"REF": 20.2, "GOI": 36.5},
              ("T1", "Treat"): {"REF": 21.8, "GOI": 23.0}}, spread=0.05)
    # an outlier replicate, an NTC near the samples and one with primer dimers, a second melt product
    for x in r.records:
        if r.info(x["well"])["sample"] == "C1" and x["gene"] == "GOI" and x["well"] == "A3":
            x["ct"] = 26.5
        x["tm"] = 82.0 if x["gene"] == "GOI" else 85.0
    r.records[-1]["tm"] = 78.0
    for w, gene, ct in (("H1", "GOI", 27.0), ("H2", "REF", 38.0)):
        r.records.append({"well": w, "dye": "", "gene": gene, "ct": ct, "no_ct": False, "tm": None, "quantity": None})
        r.set_well(w, type="NTC", sample="NTC")
    flags = qc.flags(r.table(), {"references": ["REF"]})
    text = "\n".join(f["text"] for f in flags)
    assert flags[0]["wells"] == ["H1"] and "contamination" in flags[0]["text"] and "H1 (27.0)" in flags[0]["text"]
    assert "primer dimers" in text and "technical replicates differ" in text and "A3" in text
    assert "above 35" in text and "melt more than" in text
    assert "Reference gene REF differs by 1.7" in text


def test_similar_names():
    pairs = qc.similar_names(["GAPDH", "GADPH", "Fluc", "fluc", "Gene1", "Gene2", "ACTB", "IL6", "IL8", "SOX2"])
    assert ("GAPDH", "GADPH") in pairs and ("Fluc", "fluc") in pairs
    assert not any("Gene1" in p or "IL6" in p for p in pairs)


# ------------------------------------------------------------------------------------------ the page
def test_384_wells_and_the_group_column_on_the_page():
    from unittest import mock
    from PySide6.QtWidgets import QApplication, QInputDialog
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    rows = HEAD + [["Well", "Sample name", "Gene", "Ct", "Sample type", "Group"]]
    for i, (well, grp) in enumerate((("A1", "dark"), ("A2", "dark"), ("P23", "light"), ("P24", "light"))):
        for gene, ct in (("GAPDH", 18 + 0.1 * i), ("IL6", 25 - (2 if grp == "light" else 0))):
            rows.append([well if gene == "GAPDH" else well[0] + str(int(well[1:]) + 2 if well[0] == "A" else
                                                                    int(well[1:]) - 20), f"s{i}", gene, ct,
                         "Unknown", grp])
    d = tempfile.mkdtemp()
    path = os.path.join(d, "big.xls")
    oldexcel.write(path, rows)
    w = MainWindow()
    p = w.qpcr_page
    with mock.patch.object(QInputDialog, "getItem", return_value=("The condition", True)) as ask:
        run = p.import_files([path])[0]
    assert ask.called and (run.rows, run.cols) == (16, 24)
    assert run.info("P24")["condition"] == "light" and run.info("A1")["condition"] == "dark"
    p.analyses[run.id] = {"references": ["GAPDH"], "control": "dark"}
    p._show_spec()
    p._recompute()
    res = p.result[0]
    assert set(res["Condition"]) == {"dark", "light"} and res[res["Condition"] == "light"]["log2 fold change"].mean() > 1.5
    p.view.resize(800, 500)
    assert not p.view.grab().isNull()
    w.setWindowModified(False)
    w.deleteLater()
    app.processEvents()


def test_example_run_on_the_qpcr_page():
    from PySide6.QtWidgets import QApplication
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    app = QApplication.instance() or QApplication([])
    from explot.ui.main_window import MainWindow
    w = MainWindow()
    w._go_view(5)
    p = w.qpcr_page
    runs = p.load_examples()
    assert len(runs) == 1
    r = runs[0]
    assert sorted(r.genes()) == ["ACTB", "GAPDH", "IL6", "SOX2"] and any(x["tm"] for x in r.records)
    p._recompute()
    sheet, notes = p.result
    assert len(sheet) == 12 and set(sheet["Gene"]) == {"IL6", "SOX2"}
    fc = sheet.groupby(["Gene", "Condition"])["log2 fold change"].mean()
    assert 2.0 < fc["IL6", "Treated"] < 3.5 and -2.0 < fc["SOX2", "Treated"] < -0.3
    assert any("technical replicates differ" in f["text"] for f in p._flags)
    # exclude the outlier well the check names: the warning goes and IL6 in Treated 2 rises
    well = next(f for f in p._flags if "technical replicates differ" in f["text"])["text"].split("; ")[1].split()[0]
    before = sheet.set_index(["Sample", "Gene"]).loc[("Treated 2", "IL6"), "Fold change"]
    p.view.selected = {well}
    from unittest import mock
    with mock.patch("explot.ui.qpcr_page.QInputDialog.getText", return_value=("pipetting", True)):
        p.exclude(True)
    p._recompute()
    after = p.result[0].set_index(["Sample", "Gene"]).loc[("Treated 2", "IL6"), "Fold change"]
    assert after > before and r.info(well)["excluded"] and r.info(well)["note"] == "pipetting"
    assert not any("technical replicates differ" in f["text"] for f in p._flags)
    # the data sheet, statistics on the log scale, and the run saved with the project
    p.make_sheet()
    name = p.analyses[r.id]["sheet"]
    assert name in w.book and w.stats_panel.log.isChecked()
    state = json.loads(json.dumps(p.state()))
    p.set_state(state)
    assert p.runs[0].info(well)["excluded"] and p.spec()["references"] == ["GAPDH", "ACTB"]
    # a layout change updates the linked sheet
    p.view.selected = {well}
    p.exclude(False)
    p._recompute()
    assert np.isclose(w.book[name].set_index(["Sample", "Gene"]).loc[("Treated 2", "IL6"), "Fold change"], before)
    # the guide opens with its four parts
    from explot.ui.qpcr_guide import GUIDE, QpcrGuideDialog
    g = QpcrGuideDialog(w, "What to assign")
    assert g.tabs.count() == len(GUIDE) == 4 and g.tabs.tabText(g.tabs.currentIndex()) == "What to assign"
    assert any(a.text() == "qPCR guide" for m in w.menuBar().actions() if m.menu() for a in m.menu().actions())
    g.deleteLater()
    app.processEvents()
    w.setWindowModified(False)
    w.deleteLater()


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
