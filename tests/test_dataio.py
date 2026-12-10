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
