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


def _number(text):
    """A cell's text as a number (decimal point or comma), or None."""
    t = str(text).strip().replace("−", "-")
    if not t:
        return None
    for cand in (t, t.replace(",", ".") if t.count(",") == 1 and "." not in t else None):
        if cand is None:
            continue
        try:
            return float(cand)
        except ValueError:
            pass
    return None


def cells_from_text(text):
    """Tab-separated text (as Excel, Prism or Numbers copy it) -> rows of cell strings."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    sep = "\t" if any("\t" in ln for ln in lines) else ("," if all("," in ln for ln in lines if ln) and
                                                        len(lines) > 1 else "\t")
    return [ln.split(sep) for ln in lines]


def frame_from_text(text):
    """A pasted table as a DataFrame: the first row is used as column names when it holds text over
    columns of numbers; columns of numbers (decimal point or comma) become numeric."""
    rows = cells_from_text(text)
    if not rows:
        raise ValueError("The clipboard holds no table.")
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    first, rest = rows[0], rows[1:]
    header = bool(rest) and all(c.strip() for c in first) and any(
        _number(first[j]) is None and any(_number(r[j]) is not None for r in rest) for j in range(width)) and \
        all(_number(c) is None for c in first)
    if not header and rest and all(c.strip() and _number(c) is None for c in first) and \
            any(any(_number(c) is None and c.strip() for c in r) for r in rest):
        header = len(set(first)) == len(first)          # text everywhere: a header row of distinct names
    names = [c.strip() for c in first] if header else [f"Column {chr(65 + j) if j < 26 else j + 1}"
                                                         for j in range(width)]
    seen = {}
    for j, n in enumerate(names):                        # unique, non-empty column names
        n = n or f"Column {j + 1}"
        if n in seen:
            seen[n] += 1
            n = f"{n} ({seen[n]})"
        seen.setdefault(n, 1)
        names[j] = n
    body = rest if header else rows
    df = pd.DataFrame(body, columns=names)
    for c in df.columns:
        vals = [_number(v) for v in df[c]]
        filled = [v for v, raw in zip(vals, df[c]) if str(raw).strip()]
        if filled and all(v is not None for v in filled):
            df[c] = pd.to_numeric(pd.Series(vals, index=df.index, dtype="float64"))
        else:
            df[c] = df[c].map(lambda v: v.strip() if str(v).strip() else None)
    return df
