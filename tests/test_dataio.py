"""
Tests for explot_io.read_delimited (CSV dialects from instruments and spreadsheets).

Run:  python -m pytest tests/   or   python tests/test_explot_io.py
"""

import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.core.dataio import read_delimited  # noqa: E402


def _write(data, suffix=".csv"):
    fd, path = tempfile.mkstemp(suffix=suffix)
    with os.fdopen(fd, "wb") as f:
        f.write(data)
    return path


def test_european_semicolon_decimal_comma_cp1252():
    path = _write("Dosis (µM);Wert;Gruppe\n0,1;1,5;Kontrolle\n10;-0,5;Behandelt\n".encode("cp1252"))
    df, info = read_delimited(path)
    assert info["separator"] == "semicolon" and info["encoding"] == "cp1252"
    assert list(df.columns) == ["Dosis (µM)", "Wert", "Gruppe"]
    assert df["Wert"].tolist() == [1.5, -0.5] and df["Dosis (µM)"].tolist() == [0.1, 10.0]
    assert df["Gruppe"].tolist() == ["Kontrolle", "Behandelt"]


def test_plain_comma_csv_unchanged():
    df, info = read_delimited(_write(b"x,y,label\n1,2.5,a\n2,3.5,b\n"))
    assert info["separator"] == "comma" and df["y"].tolist() == [2.5, 3.5]


def test_tab_separated_txt_with_bom_and_missing_value():
    df, info = read_delimited(_write("﻿x\ty\n1\t2,5\n2\t\n".encode("utf-8"), ".txt"))
    assert info["separator"] == "tab" and list(df.columns) == ["x", "y"]
    assert df["y"].iloc[0] == 2.5 and df["y"].isna().iloc[1]


def test_text_labels_with_commas_are_kept():
    # '1,5' is a label here because other values are not numbers
    df, _ = read_delimited(_write(b"cond;y\n1,5;1\nctrl;2\n"))
    assert df["cond"].tolist() == ["1,5", "ctrl"]


def test_mixed_dot_and_comma_column_left_as_text():
    df, info = read_delimited(_write(b"a;b\n1.000,5;1\n2,5;2\n"))
    assert "a" not in info["decimal_comma_columns"]


def test_project_keeps_data_exactly():
    import tempfile
    import numpy as np
    import pandas as pd
    from explot import project
    df = pd.DataFrame({"Sample": ["001", "002", "010"], "Code": ["1e3", "2", "3"], "date": ["2024-01-05", "x", "y"],
                       "Treated": [True, False, True], "Count": [1, 2, 3], "Value": [82.9435483870968, np.nan, 1 / 3],
                       10: [1.0, 2.0, np.inf], "Big": [123456789012345678, 2, 3], "Mixed": ["a", 1, 2.5],
                       "When": pd.to_datetime(["2024-01-01", None, "2024-03-01"]), "Neg": [-np.inf, 0.1 + 0.2, 1e-300]})
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "t.explot")
        project.save(p, {"S": df, "Empty": pd.DataFrame({"a": pd.Series([], dtype=float)})}, {"sheets": {}})
        book = project.load(p)[0]
    pd.testing.assert_frame_equal(df, book["S"], check_dtype=True, check_exact=True)
    assert list(book["Empty"].columns) == ["a"] and book["Empty"].empty


def test_project_stores_package_versions():
    import pandas as pd
    from explot import project, provenance
    path = os.path.join(tempfile.mkdtemp(), "v.explot")
    project.save(path, {"S": pd.DataFrame({"a": [1, 2]})}, {})
    saved = project.software(path)
    assert saved == provenance.versions() and project.software_changes(saved) == []
    assert project.software_changes({**saved, "SciPy": "0.1"}) == [f"SciPy 0.1 → {saved['SciPy']}"]



def test_messy_lab_files():
    """UTF-16 (Excel 'Unicode text'), 'n.d.' / 'Undetermined' in columns of numbers, pasted semicolon tables."""
    import tempfile
    import pandas as pd
    from explot.core import dataio
    text = "Gene\tCt\nIL6\t29.1\nIL6\tUndetermined\nTNF\tn.d.\nTNF\t31.4\n"
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "ct.txt")
        open(p, "wb").write(text.encode("utf-16"))
        df, info = dataio.read_delimited(p)
    assert list(df.columns) == ["Gene", "Ct"] and info["encoding"] == "utf-16", (df.columns, info)
    assert df["Ct"].dtype == float and df["Ct"].isna().sum() == 2 and info["missing_marker_columns"] == ["Ct"]
    df = dataio.frame_from_text("Gene;Ct\nIL6;29,1\nIL6;NA\nTNF;31,4")
    assert list(df.columns) == ["Gene", "Ct"] and df["Ct"].dtype == float and df["Ct"].isna().sum() == 1
    df = dataio.frame_from_text("Region\tn\nNA\t3\nEU\t4")          # a text 'NA' stays text
    assert df["Region"].tolist() == ["NA", "EU"]
    x = pd.DataFrame({"Ct": [21.3, "Undetermined", 22.0]})
    assert dataio.numbers_with_missing_markers(x) == ["Ct"] and x["Ct"].dtype == float


def test_instrument_exports():
    """Metadata above the table, '[Results]' sections, summary rows, row-number columns, plate grids."""
    import tempfile
    import pandas as pd
    from explot.core import dataio
    qs = ("* Block Type = 96-Well Block (0.2mL)\n* Experiment Name = run 1\n* Passive Reference = ROX\n\n"
          "[Sample Setup]\nWell\tWell Position\tSample Name\tTarget Name\n1\tA1\tCtrl\tIL6\n2\tA2\tLPS\tIL6\n\n"
          "[Results]\nWell\tWell Position\tSample Name\tTarget Name\tCT\n1\tA1\tCtrl\tIL6\t28.1\n"
          "2\tA2\tLPS\tIL6\tUndetermined\n3\tA3\tLPS\tIL6\t25.2\n")
    gen5 = ("Software Version\t3.11\n\nPlate Number\tPlate 1\nDate\t11/02/2026\nRead\tAbsorbance Endpoint\n\nResults\n"
            "\t1\t2\t3\t4\t5\t6\t7\t8\t9\t10\t11\t12\n"
            + "".join(r + "\t" + "\t".join(str(0.1 * (j + 1)) for j in range(12)) + "\t570\n" for r in "ABCDEFGH"))
    flowjo = ",CD4+ | Freq. of Parent,CD8+ | Freq. of Parent,\nWT_1.fcs,60.1,30.2,\nKO_1.fcs,55.0,35.5,\nMean,57.6,32.9,\nSD,3.6,3.7,\n"
    imagej = " ,Label,Area\n1,a.tif,10.5\n2,b.tif,12.0\n3,c.tif,11.1\n"
    blank = "g,v\nA,1\nA,2\n\nB,3\nB,4\n"
    with tempfile.TemporaryDirectory() as d:
        def read(name, text):
            p = os.path.join(d, name)
            open(p, "w", encoding="utf-8").write(text)
            return dataio.read_delimited(p)
        df, info = read("qs.txt", qs)
        assert list(df.columns) == ["Well", "Well Position", "Sample Name", "Target Name", "CT"] and len(df) == 3
        assert df["CT"].isna().sum() == 1 and df["CT"].dtype == float
        df, info = read("gen5.txt", gen5)
        assert list(df.columns) == ["Row", "Column", "Well", "Value"] and len(df) == 96
        assert df.loc[df.Well == "B3", "Value"].iloc[0] == 0.3
        df, info = read("fj.csv", flowjo)
        assert df["Sample"].tolist() == ["WT_1.fcs", "KO_1.fcs"] and df.shape == (2, 3), df
        assert "summary rows left out (Mean, SD)" in info["notes"]
        df, info = read("ij.csv", imagej)
        assert list(df.columns) == ["Label", "Area"]
        df, info = read("blank.csv", blank)
        assert df["v"].tolist() == [1, 2, 3, 4] and not info["notes"]
        p = os.path.join(d, "hand.xlsx")
        pd.DataFrame([["Western blot, exp. 12"], [], ["Condition", "Ratio"], ["Veh", 1.0], ["EGF", 2.5],
                      ["EGF", "n.d."]]).to_excel(p, header=False, index=False)
        with pd.ExcelFile(p) as x:          # closed before the folder is removed (Windows locks open files)
            df, notes = dataio.read_excel_sheet(x, x.sheet_names[0])
        assert list(df.columns) == ["Condition", "Ratio"] and len(df) == 3 and df["Ratio"].dtype == float, df

if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
            print(f"PASS {t.__name__}")
        except Exception as e:  # noqa: BLE001
            failed += 1
            print(f"FAIL {t.__name__}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
