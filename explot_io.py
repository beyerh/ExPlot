"""
Reading delimited text data for ExPlot (no GUI code).

Lab instruments and spreadsheet programs write "CSV" in many dialects:
comma, semicolon or tab separated, UTF-8 or Windows code page 1252, and with
a decimal comma in many European locales (e.g. ``1,5`` for 1.5).
``read_delimited`` detects these so the numbers load as numbers.
"""

import csv
import io
import re

import pandas as pd

ENCODINGS = ("utf-8-sig", "cp1252", "latin-1")
SEPARATORS = (",", ";", "\t")

# A number written with a decimal comma: 1,5  -0,25  ,5  1,5E-3  (or a plain integer)
_DECIMAL_COMMA = re.compile(r"^[+-]?(\d+,\d*|\d*,\d+|\d+)([eE][+-]?\d+)?$")


def _decode(raw):
    for enc in ENCODINGS:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", errors="replace"), "latin-1"


def _guess_separator(text, path=""):
    lines = [ln for ln in text.splitlines()[:50] if ln.strip()]
    if not lines:
        return ","
    try:
        sep = csv.Sniffer().sniff("\n".join(lines), delimiters="".join(SEPARATORS)).delimiter
        if sep in SEPARATORS:
            return sep
    except csv.Error:
        pass
    # Fallback: the separator that appears equally often (and at least once) in every line
    best, best_count = None, 0
    for sep in SEPARATORS:
        counts = {ln.count(sep) for ln in lines}
        if len(counts) == 1 and (n := counts.pop()) > best_count:
            best, best_count = sep, n
    if best:
        return best
    return "\t" if path.lower().endswith((".tsv", ".txt")) else ","


def _convert_decimal_commas(df):
    """Turn text columns written with a decimal comma (1,5) into numbers."""
    converted = []
    for col in df.columns:
        s = df[col]
        if s.dtype != object:
            continue
        values = s.dropna().astype(str).str.strip()
        values = values[values != ""]
        if values.empty or not values.str.contains(",").any():
            continue
        if values.str.contains(r"\.").any() or not values.map(lambda v: bool(_DECIMAL_COMMA.match(v))).all():
            continue  # mixed '.' and ',' or non-numbers: leave unchanged
        df[col] = pd.to_numeric(s.astype(str).str.strip().str.replace(",", ".", regex=False)
                                .replace({"": None, "nan": None, "None": None}), errors="coerce")
        converted.append(col)
    return converted


def read_delimited(path):
    """Read a CSV/TSV/TXT data file, detecting encoding, separator and decimal comma.

    Returns (DataFrame, info) where info describes what was detected.
    """
    with open(path, "rb") as f:
        raw = f.read()
    text, encoding = _decode(raw)
    sep = _guess_separator(text, str(path))
    df = pd.read_csv(io.StringIO(text), sep=sep)
    df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]
    # A decimal comma is only plausible when the comma is not the separator
    converted = _convert_decimal_commas(df) if sep != "," else []
    info = {"encoding": encoding, "separator": {",": "comma", ";": "semicolon", "\t": "tab"}[sep],
            "decimal_comma_columns": converted}
    return df, info
