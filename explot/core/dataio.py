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

import numpy as np
import pandas as pd

ENCODINGS = ("utf-8-sig", "cp1252", "latin-1")
SEPARATORS = (",", ";", "\t")

# A number written with a decimal comma: 1,5  -0,25  ,5  1,5E-3  (or a plain integer)
_DECIMAL_COMMA = re.compile(r"^[+-]?(\d+,\d*|\d*,\d+|\d+)([eE][+-]?\d+)?$")


# Words that labs and instruments write for "no value": a column of numbers with these stays numeric
MISSING_MARKERS = {"na", "n/a", "#n/a", "nan", "n.a.", "n.d.", "nd", "n.d", "-", "–", "—", "?", "null", "none",
                   "undetermined", "undet", "undet.", "no ct", "noct", "no cq", "#div/0!", "#value!", "#num!",
                   "inf", "-inf"}


def is_missing_marker(text):
    t = str(text).strip().lower()
    return t == "" or t in MISSING_MARKERS


def _decode(raw):
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):          # UTF-16 with a byte-order mark (Excel "Unicode text")
        return raw.decode("utf-16"), "utf-16"
    if len(raw) >= 4 and raw[1:2] == b"\x00" and raw[3:4] == b"\x00":
        try:
            return raw.decode("utf-16-le"), "utf-16-le"
        except UnicodeDecodeError:
            pass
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
    # European exports (qPCRsoft, many plate readers): ";" between fields and a decimal comma inside
    # numbers, which the sniffer takes for the separator
    if sum(";" in ln for ln in lines) >= 0.6 * len(lines) and not any(
            re.search(r"(?<!\d),|,(?!\d)", ln) for ln in lines):
        return ";"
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


def numbers_with_missing_markers(df):
    """Columns of numbers in which some cells say 'n.d.', 'NA', 'Undetermined' …: numeric, those cells empty."""
    out = []
    for col in df.columns:
        s = df[col]
        if s.dtype != object:
            continue
        txt = s.dropna().astype(str).str.strip()
        marker = txt.map(is_missing_marker)
        nums = txt[~marker].map(_number)
        if marker.any() and len(nums) and nums.notna().all():
            df[col] = s.map(lambda v: None if v is None or (isinstance(v, float) and v != v) or is_missing_marker(v)
                            else _number(v)).astype("float64")
            out.append(col)
    return out


def _convert_decimal_commas(df):
    """Turn text columns written with a decimal comma (1,5) into numbers."""
    converted = []
    for col in df.columns:
        s = df[col]
        if s.dtype != object:
            continue
        values = s.dropna().astype(str).str.strip()
        values = values[~values.map(is_missing_marker)]
        if values.empty or not values.str.contains(",").any():
            continue
        if values.str.contains(r"\.").any() or not values.map(lambda v: bool(_DECIMAL_COMMA.match(v))).all():
            continue  # mixed '.' and ',' or non-numbers: leave unchanged
        df[col] = pd.to_numeric(s.map(lambda v: None if v is None or is_missing_marker(v) else
                                      str(v).strip().replace(",", ".")), errors="coerce")
        converted.append(col)
    return converted


# ---------------------------------------------------------------- instrument exports
# qPCR cyclers, plate readers, cytometry and imaging software write metadata above the table (run date,
# instrument, file paths), sometimes several "[Section]" blocks, and summary rows (Mean, SD) below it.

SUMMARY_LABELS = {"mean", "average", "avg", "sd", "stdev", "std", "std dev", "std. dev.", "sem", "se", "median",
                  "cv", "%cv", "cv%", "rsd", "%rsd"}
_SECTION = re.compile(r"^\s*\[(.+)\]\s*$")


def _filled(row):
    return [c for c in row if str(c).strip() not in ("", "nan", "None")]


def _is_number_text(c):
    return _number(c) is not None


def locate_table(rows):
    """(header index, end index exclusive, note) of the data table in rows of cells.

    The table is the block of consecutive rows with the most cells that starts with a row of two or more
    filled cells; it ends at a blank row or a row with a single text cell (an "End Time:" line). With a
    "[Results]" section (QuantStudio, 7500), the table is looked for in that section. Summary rows at its end
    (Mean, SD, …) are left out."""
    lo, hi = 0, len(rows)
    for i, r in enumerate(rows):
        f = _filled(r)
        m = _SECTION.match(str(f[0])) if len(f) == 1 else None
        if m and m.group(1).strip().lower() in ("results", "result", "data"):
            lo = i + 1
            hi = next((j for j in range(i + 1, len(rows)) if len(_filled(rows[j])) == 1
                       and _SECTION.match(str(_filled(rows[j])[0]))), len(rows))
            break
    best, start, cells = (lo, lo, 0), None, 0
    for i in range(lo, hi + 1):
        f = _filled(rows[i]) if i < hi else []
        cont = start is not None and (len(f) >= 2 or (len(f) == 1 and _is_number_text(f[0])))
        if cont:
            cells += len(f)
            continue
        if start is not None and cells > best[2]:
            best = (start, i, cells)
        start, cells = (i, len(f)) if len(f) >= 2 else (None, 0)
    head, end, _ = best
    if end <= head:
        return lo, hi, ""

    def cont(f):
        return len(f) >= 2 or (len(f) == 1 and _is_number_text(f[0]))
    # blank rows inside a table (between groups): the table goes on when the next rows look like its data rows
    width = len(_filled(rows[head]))
    while end < hi:
        k = end
        while k < hi and not _filled(rows[k]):
            k += 1
        if k == end or k >= hi:
            break
        f = _filled(rows[k])
        if not (len(f) >= max(2, width / 2) and any(_is_number_text(c) for c in f)):
            break
        end = k
        while end < hi and cont(_filled(rows[end])):
            end += 1
    dropped = []
    while end - head > 2:
        f = _filled(rows[end - 1])
        if f and str(f[0]).strip().lower().rstrip(":") in SUMMARY_LABELS and not _is_number_text(f[0]):
            dropped.append(str(f[0]).strip())
            end -= 1
        else:
            break
    note = f"summary rows left out ({', '.join(reversed(dropped))})" if dropped else ""
    return head, end, note


def _tidy(df):
    """Drop columns without a name and without values, and a nameless column of row numbers (1, 2, 3 …)."""
    notes = []
    for c in list(df.columns):
        name = str(c).strip()
        unnamed = name == "" or name.startswith("Unnamed:")
        if not unnamed:
            continue
        v = df[c]
        if v.isna().all() or (v.astype(str).str.strip() == "").all():
            df.drop(columns=c, inplace=True)
            continue
        num = pd.to_numeric(v, errors="coerce")
        if num.notna().all() and len(num) > 1 and (np.diff(num.to_numpy()) == 1).all() and num.iloc[0] in (0, 1):
            df.drop(columns=c, inplace=True)
            notes.append("row-number column left out")
    def nameless(c):
        return str(c).strip() == "" or str(c).startswith("Unnamed:")
    rename = {c: (f"Column {i + 1}" if nameless(c) else str(c).strip()) for i, c in enumerate(df.columns)}
    first = df.columns[0] if len(df.columns) else None
    if first is not None and nameless(first) and df[first].dtype == object and "Sample" not in df.columns:
        rename[first] = "Sample"                    # FlowJo and plate tables: the sample names, without a title
    df.rename(columns=rename, inplace=True)
    return notes


def plate_to_long(df):
    """A plate-reader grid (rows A–H or A–P, columns 1–12 or 1–24) as one row per well (Row, Column, Well,
    Value), or None when the table is not such a grid."""
    if df.shape[1] < 2:
        return None
    first = df.iloc[:, 0].astype(str).str.strip()
    nums = [c for c in df.columns[1:] if str(c).strip().isdigit()]
    want_rows = [list("ABCDEFGH"), list("ABCDEFGHIJKLMNOP"), list("ABCD"), list("ABCDEF")]
    if not any(first.tolist() == w for w in want_rows) or [int(str(c)) for c in nums] != list(range(1, len(nums) + 1)) \
            or len(nums) not in (4, 6, 12, 24):
        return None
    out = []
    for r, (_, row) in zip(first, df.iterrows()):
        for c in nums:
            out.append((r, int(str(c)), f"{r}{int(str(c))}", pd.to_numeric(row[c], errors="coerce")))
    return pd.DataFrame(out, columns=["Row", "Column", "Well", "Value"])


def read_delimited(path):
    """Read a CSV/TSV/TXT data file, detecting encoding, separator and decimal comma, and the table in
    instrument exports (metadata above it, summary rows below it, plate grids).

    Returns (DataFrame, info) where info describes what was detected.
    """
    with open(path, "rb") as f:
        raw = f.read()
    text, encoding = _decode(raw)
    lines = text.splitlines()
    guess = _guess_separator(text, str(path))

    def table(cand):
        rows = list(csv.reader(lines, delimiter=cand))
        head, end, note = locate_table(rows)
        width = max((len(_filled(r)) for r in rows[head:end]), default=0)
        return width, sum(len(_filled(r)) for r in rows[head:end]), cand, head, end, note, rows
    best = table(guess)
    if best[0] < 2:                          # the usual guess finds no table: the separator of the largest one
        best = max([best] + [table(c) for c in SEPARATORS if c != guess], key=lambda t: t[1])
    _, _, sep, head, end, note, rows = best
    if head == 0 and end >= len([ln for ln in lines if ln.strip()]) and not note:
        df = pd.read_csv(io.StringIO(text), sep=sep)
    else:
        keep = [r for r in rows[head:end] if _filled(r)]
        width = max(len(r) for r in keep)
        body = [r + [""] * (width - len(r)) for r in keep]
        buf = io.StringIO()
        csv.writer(buf, delimiter=sep).writerows(body)
        df = pd.read_csv(io.StringIO(buf.getvalue()), sep=sep)
    df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]
    notes = ([f"table found below {head} line{'s' if head != 1 else ''} of run information"] if head else []) + \
        ([note] if note else []) + _tidy(df)
    # A decimal comma is only plausible when the comma is not the separator
    converted = _convert_decimal_commas(df) if sep != "," else []
    marked = numbers_with_missing_markers(df)
    long = plate_to_long(df)
    if long is not None:
        df = long
        notes.append("plate grid turned into one row per well")
    info = {"encoding": encoding, "separator": {",": "comma", ";": "semicolon", "\t": "tab"}[sep],
            "decimal_comma_columns": converted, "missing_marker_columns": marked, "notes": notes}
    return df, info


def read_excel_sheet(xls, sheet):
    """One Excel sheet as a table, found as in ``read_delimited`` (title rows above it, summary rows below
    it, plate grids); returns (DataFrame, notes)."""
    raw = xls.parse(sheet, header=None)
    rows = [["" if (isinstance(v, float) and v != v) else str(v) for v in r] for r in raw.itertuples(index=False)]
    head, end, note = locate_table(rows) if rows else (0, 0, "")
    if not rows:
        return xls.parse(sheet), []
    if head == 0 and end >= len([r for r in rows if _filled(r)]) and not note:
        df = xls.parse(sheet)
    else:
        df = xls.parse(sheet, header=head, nrows=end - head - 1).dropna(how="all")
    notes = ([f"table found below {head} row{'s' if head != 1 else ''} of other text"] if head else []) + \
        ([note] if note else []) + _tidy(df)
    numbers_with_missing_markers(df)
    long = plate_to_long(df)
    if long is not None:
        df = long
        notes.append("plate grid turned into one row per well")
    return df, notes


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
    filled = [ln for ln in lines if ln.strip()]
    semis = {ln.count(";") for ln in filled}
    if any("\t" in ln for ln in lines):
        sep = "\t"
    elif len(filled) > 1 and len(semis) == 1 and semis.pop() > 0:     # semicolons (decimal-comma locales)
        sep = ";"
    else:
        sep = "," if all("," in ln for ln in filled) and len(lines) > 1 else "\t"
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
        vals = [None if is_missing_marker(v) else _number(v) for v in df[c]]
        filled = [v for v, raw in zip(vals, df[c]) if not is_missing_marker(raw)]
        if filled and all(v is not None for v in filled):
            df[c] = pd.to_numeric(pd.Series(vals, index=df.index, dtype="float64"))
        else:
            df[c] = df[c].map(lambda v: v.strip() if str(v).strip() else None)
    return df
