"""Plate-reader exports (BMG CLARIOstar/MARS, Tecan Spark/Magellan, …) as plates with their reads.

Instead of one parser per instrument, the layouts these programs write are recognised wherever they
are in a sheet:

* plate grids: row letters A–H (A–P) down a column, column numbers 1–12 (1–24) across the row above;
  several grids are several reads (or the cycles of one kinetic read when their titles give times);
* wells listed down a column (A1 / A01, or MARS' 'Well Row' + 'Well Col'), with one column per read or
  per time point and the times in a row above ('Time [s]', 'Cycle Nr.');
* wells across a row with one row per time point (the same, transposed).

A MARS 'Content' column or grid (Blank B, Standard S1, Sample X1, …) becomes the plate layout.
Values a reader cannot give ('OVER', 'Overflow', 'invalid') are left empty, with a note.
"""
import csv
import datetime as dt
import io
import os
import re

import numpy as np
import pandas as pd

from .model import ROW_LETTERS, Plate, Read, plate_size, well_name

_TIME = re.compile(r"\btime\b|zeit|^t\s*[\[(]", re.I)
_CYCLE = re.compile(r"cycle|kinetic|reading|^#$|^nr\.?$|zyklus", re.I)
_SKIP_LABEL = re.compile(r"temp|°c|wavelength|bandwidth|gain|flashes|settle|mean|stdev|sd\b|cv", re.I)
_OVER = re.compile(r"^(over|overflow|invalid|sat|saturated|>.*|<.*|error|n/?a)$", re.I)


# ---------------------------------------------------------------------------------------------- cells
def _num(v):
    """A cell as a number (decimal point or comma), else None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v) if np.isfinite(v) else None
    if isinstance(v, str):
        t = v.strip().replace("−", "-").replace(" ", "")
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


def _text(v):
    if v is None or (isinstance(v, float) and not np.isfinite(v)):
        return ""
    return str(v).strip()


def _unit_factor(label):
    """Minutes per unit named in a label ('Time [s]' -> 1/60), or None when it names none."""
    t = label.lower()
    if re.search(r"[\[(]\s*(s|sec|seconds?)\s*[\])]|\bsec(onds?)?\b", t):
        return 1 / 60
    if re.search(r"[\[(]\s*(min|minutes?)\s*[\])]|\bmin(utes?)?\b", t):
        return 1.0
    if re.search(r"[\[(]\s*(h|hours?)\s*[\])]|\bhours?\b", t):
        return 60.0
    return None


def _minutes(v, factor=None):
    """A time cell in minutes: a number (in the label's unit; seconds when it names none), a clock time
    or duration (Excel), or text such as '1 min 30 s', '00:01:30', '90 s'. None when it is no time."""
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 60
    if isinstance(v, pd.Timedelta):
        return v.total_seconds() / 60
    if isinstance(v, dt.time):
        return v.hour * 60 + v.minute + v.second / 60 + v.microsecond / 6e7
    n = _num(v)
    if n is not None:
        return n * (factor if factor is not None else 1 / 60)
    t = _text(v).lower()
    if not t:
        return None
    m = re.fullmatch(r"(\d+):(\d{1,2})(?::(\d{1,2}(?:[.,]\d+)?))?", t)
    if m:
        a, b, c = m.groups()
        return int(a) * 60 + int(b) + float(c.replace(",", ".")) / 60 if c is not None else int(a) + int(b) / 60
    parts = re.findall(r"(\d+(?:[.,]\d+)?)\s*(h|hours?|min|minutes?|m|s|sec|seconds?)\b", t)
    if parts and re.fullmatch(r"(\s*\d+(?:[.,]\d+)?\s*(h|hours?|min|minutes?|m|s|sec|seconds?)\b\s*)+", t):
        f = {"h": 60, "m": 1, "s": 1 / 60}
        return sum(float(x.replace(",", ".")) * f[u[0]] for x, u in parts)
    return None


def _cell(rows, r, c):
    return rows[r][c] if 0 <= r < len(rows) and 0 <= c < len(rows[r]) else None


# ------------------------------------------------------------------------------------- the layouts
def _content(text):
    """A MARS content label as a layout entry: 'Blank B' -> Blank, 'Sample X1' -> sample 'X1'."""
    t = _text(text)
    if not t or _num(t) is not None:
        return None
    low = t.lower()
    if low.startswith("blank"):
        return {"type": "Blank", "sample": "Blank"}
    if low.startswith("standard") or re.fullmatch(r"s\d+", low):
        return {"type": "Standard", "sample": t}
    if "control" in low:
        return {"type": "Control", "sample": t}
    if low.startswith("sample"):
        rest = t[6:].strip(" :-_") or t
        return {"type": "Sample", "sample": rest}
    if low in ("empty", "-", "none"):
        return None
    return {"type": "Sample", "sample": t}


def _wells_down(rows):
    """{row index: well} of the column that lists the most wells, and the first column after the wells."""
    width = max((len(r) for r in rows), default=0)
    best = ({}, 0)
    for c in range(width):
        found = {i: well_name(_cell(rows, i, c)) for i in range(len(rows))}
        found = {i: w for i, w in found.items() if w}
        if len(found) > len(best[0]):
            best = (found, c + 1)
        # MARS 'Well Row' (A) and 'Well Col' (1) in two columns
        split = {}
        for i in range(len(rows)):
            a, b = _text(_cell(rows, i, c)), _num(_cell(rows, i, c + 1))
            if len(a) == 1 and a.upper() in ROW_LETTERS and b is not None and b == int(b) and 1 <= b <= 24:
                split[i] = f"{a.upper()}{int(b)}"
        letters = {}
        for w in split.values():
            letters.setdefault(w[0], set()).add(w[1:])
        if len(split) > len(best[0]) and any(len(v) > 1 for v in letters.values()):   # not a grid's row letters
            best = (split, c + 2)
    return best if len(best[0]) >= 4 else ({}, 0)


def _sections(well_rows):
    """The row indices of each block of wells (a block ends where a well repeats or after a gap)."""
    out, cur, seen, last = [], [], set(), None
    for i in sorted(well_rows):
        w = well_rows[i]
        if cur and (w in seen or i - last > 3):
            out.append(cur)
            cur, seen = [], set()
        cur.append(i)
        seen.add(w)
        last = i
    if cur:
        out.append(cur)
    return [s for s in out if len(s) >= 4]


def _label_above(rows, top, stop, cols, timed=False):
    """A read's title in the rows above ``top`` (not the time, cycle or temperature rows, unless
    ``timed``: a grid's title may give its cycle and time)."""
    for r in range(top - 1, max(stop, top - 8) - 1, -1):
        cells = [_text(v) for v in (rows[r] if r < len(rows) else [])]
        texts = [t for t in cells if t]
        if not texts or _num(texts[0]) is not None:
            continue
        first = texts[0]
        if not timed and (_TIME.search(first) or _CYCLE.search(first)) or _SKIP_LABEL.search(first):
            continue
        if re.fullmatch(r"(label|name|measurement|read|channel|filter|mode)\s*:?", first, re.I) and len(texts) > 1:
            return texts[1]
        m = re.match(r"(label|name|measurement)\s*:\s*(.+)", first, re.I)
        if m:
            return m.group(2).strip()
        if len(texts) <= 3:
            return first
    return ""


def _common_name(names):
    """'Raw Data (405) 1', 'Raw Data (405) 2' -> 'Raw Data (405)'."""
    base = {re.sub(r"[\s_-]*\d+(\.\d+)?\s*$", "", n).strip() for n in names if n}
    return base.pop() if len(base) == 1 else ""


def _reads_down(rows, notes):
    """Reads from wells listed down a column (each further column: a read or a time point)."""
    well_rows, start = _wells_down(rows)
    reads, contents, prev_end = [], {}, 0
    for sec in _sections(well_rows):
        width = max(len(rows[i]) for i in sec)
        value_cols, content_col = [], None
        for c in range(start, width):
            cells = [_cell(rows, i, c) for i in sec]
            nums = sum(_num(v) is not None for v in cells)
            over = sum(bool(_OVER.match(_text(v))) for v in cells if _num(v) is None and _text(v))
            texts = sum(bool(_text(v)) and _num(v) is None for v in cells)
            if nums + over >= 0.6 * len(sec) and nums:
                value_cols.append(c)
            elif texts >= 0.6 * len(sec) and not value_cols and content_col is None:
                content_col = c
        if not value_cols:
            continue
        if content_col is not None:
            for i in sec:
                e = _content(_cell(rows, i, content_col))
                if e:
                    contents[well_rows[i]] = e
        # the rows above the wells: names of the columns, times or cycles
        times, cycles, names, factor = None, None, None, None
        for r in range(sec[0] - 1, max(prev_end, sec[0] - 12) - 1, -1):
            row = rows[r] if r < len(rows) else []
            # the label of this row: a time or cycle label nearest the values (with wells across a row the
            # transposed rows also hold the file's header text further left), else the first text
            texts = [_text(v) for v in row[:value_cols[0]] if _text(v)]
            label = next((x for x in reversed(texts) if _TIME.search(x) or _CYCLE.search(x)),
                         texts[0] if texts else "")
            cells = [_cell(rows, r, c) for c in value_cols]
            if not any(_text(v) for v in cells):
                continue
            if _TIME.search(label) and times is None:
                factor = _unit_factor(label)
                t = [_minutes(v, factor) for v in cells]
                if sum(x is not None for x in t) >= 0.8 * len(cells):
                    times = t
                    if factor is None and all(_num(v) is not None for v in cells if _text(v)):
                        notes.append("Times read as seconds (the export names no unit).")
                    continue
            if _CYCLE.search(label) and cycles is None:
                n = [_num(v) for v in cells]
                if all(x is not None for x in n):
                    cycles = n
                    continue
            if names is None and sum(bool(_text(v)) for v in cells) >= 0.6 * len(cells):
                names = [_text(v) for v in cells]
        if times is None and names and len(value_cols) > 1:   # column titles that are times ('0 s', '1 min')
            t = [_minutes(n, _unit_factor(n)) if re.search(r"[a-z:]", n, re.I) else None for n in names]
            if all(x is not None for x in t):
                times = t
            elif cycles is None and all(_num(n) is not None for n in names):
                cycles = [_num(n) for n in names]
        title = _label_above(rows, sec[0] - (2 if names else 1), prev_end, value_cols)
        data = {}
        n_over = 0
        for i in sec:
            vals = []
            for c in value_cols:
                v = _num(_cell(rows, i, c))
                if v is None and _text(_cell(rows, i, c)):
                    n_over += 1
                vals.append(np.nan if v is None else v)
            data.setdefault(well_rows[i], vals)
        if n_over:
            notes.append(f"{n_over} value{'s' if n_over != 1 else ''} the reader could not measure (e.g. 'OVER') "
                         "left empty.")
        if len(value_cols) > 1 and (times is not None or cycles is not None):
            index = times if times is not None else cycles
            unit = "min" if times is not None else "cycle"
            name = title or _common_name(names or []) or f"Read {len(reads) + 1}"
            df = pd.DataFrame(data, index=pd.Index([float(x) for x in index], name="time"))
            reads.append(Read(name, df, "kinetic", unit))
        else:
            for k, c in enumerate(value_cols):
                name = (names[k] if names and names[k] else "") or (title if len(value_cols) == 1 else "") \
                    or f"Read {len(reads) + 1}"
                df = pd.DataFrame({w: [v[k]] for w, v in data.items()}, index=pd.Index([0.0], name="time"))
                reads.append(Read(name, df, "endpoint"))
        prev_end = sec[-1] + 1
    return reads, contents


def _blocks(rows, notes):
    """Plate grids: (title, {well: cell}) for each, in the order they appear."""
    out = []
    for r in range(len(rows) - 2):
        for c in range(len(rows[r]) + 1):
            if _text(_cell(rows, r + 1, c)) != "A" or _text(_cell(rows, r + 2, c)) != "B":
                continue
            k = 0
            while _num(_cell(rows, r, c + 1 + k)) == k + 1:
                k += 1
            n = 0
            while n < 16 and _text(_cell(rows, r + 1 + n, c)) == ROW_LETTERS[n]:
                n += 1
            if k < 3 or n < 2:
                continue
            cells = {f"{ROW_LETTERS[i]}{j + 1}": _cell(rows, r + 1 + i, c + 1 + j) for i in range(n) for j in range(k)}
            corner = _text(_cell(rows, r, c))
            title = corner if corner and corner not in ("<>", "#") and not corner.isdigit() else \
                _label_above(rows, r, max(0, r - 6), range(c, c + k), timed=True)
            out.append((title, cells))
    return out


def _reads_from_blocks(rows, notes):
    reads, contents = [], {}
    timed = []
    for title, cells in _blocks(rows, notes):
        nums = {w: _num(v) for w, v in cells.items()}
        filled = [v for v in cells.values() if _text(v)]
        if filled and sum(_num(v) is not None for v in filled) < 0.5 * len(filled):
            for w, v in cells.items():           # a grid of contents (layout), not of values
                e = _content(v)
                if e:
                    contents[w] = e
            continue
        n_over = sum(1 for w, v in cells.items() if nums[w] is None and _text(v))
        if n_over:
            notes.append(f"{n_over} value{'s' if n_over != 1 else ''} the reader could not measure (e.g. 'OVER') "
                         "left empty.")
        series = pd.Series({w: np.nan if v is None else v for w, v in nums.items()}, dtype=float)
        m = re.search(r"time[^0-9-]*(-?\d+(?:[.,]\d+)?)\s*(s|sec|min|h)?", title, re.I)
        cyc = re.search(r"(?:cycle|reading|kinetic)\D*(\d+)", title, re.I)
        base = re.sub(r"(time|cycle|reading)[^A-Za-z]*\d+(?:[.,]\d+)?\s*(s|sec|min|h)?", "", title, flags=re.I)
        base = base.strip(" -:;,/")
        while base.count("(") < base.count(")") and base.endswith(")"):
            base = base[:-1].rstrip()
        while base.count("(") > base.count(")") and base.startswith("("):
            base = base[1:].lstrip()
        base = base or "Read"
        if m:
            f = _unit_factor(m.group(2) or "") or (1 / 60)
            timed.append((base, float(m.group(1).replace(",", ".")) * f, "min", series))
        elif cyc:
            timed.append((base, float(cyc.group(1)), "cycle", series))
        else:
            reads.append(Read(title or f"Read {len(reads) + 1}",
                              pd.DataFrame([series.to_numpy()], columns=list(series.index),
                                           index=pd.Index([0.0], name="time"))))
    for base in dict.fromkeys(b for b, *_ in timed):
        group = [(t, u, s) for b, t, u, s in timed if b == base]
        if len(group) == 1:
            reads.append(Read(base, pd.DataFrame([group[0][2].to_numpy()], columns=list(group[0][2].index),
                                                 index=pd.Index([0.0], name="time"))))
            continue
        df = pd.DataFrame([s for _, _, s in group], index=pd.Index([t for t, _, _ in group], name="time"))
        reads.append(Read(base, df.sort_index(), "kinetic", group[0][1]))
    return reads, contents


def _detector_limit(read):
    """Readings at the detector's limit (the largest value of the read, exactly, in several wells: 9.999,
    3.5, 4.0 …) are no measurement: they are left out with a note."""
    d = read.data
    v = d.to_numpy(float)
    if not np.isfinite(v).any():
        return
    top = np.nanmax(v)
    at = np.isclose(v, top, rtol=0, atol=1e-9)
    wells_at = int(at.any(axis=0).sum())
    finite = int(np.isfinite(v).sum())
    # a ceiling: a minority of the readings, below which the values vary (not one value everywhere)
    below = np.isfinite(v) & ~at
    if at.sum() >= 3 and wells_at >= 2 and (read.kinetic or wells_at >= 3) and at.sum() < 0.5 * finite \
            and below.any() and np.nanstd(v[below]) > 0:
        read.data = d.mask(at)
        read.notes.append(f"{int(at.sum())} reading{'s' if at.sum() != 1 else ''} at the detector's limit "
                          f"({top:g}) in {wells_at} wells left out.")


_UNIT_NAMES = {"rlu": "Luminescence", "od": "Absorbance", "rfu": "Fluorescence", "cps": "Luminescence",
               "abs": "Absorbance"}


def clean_name(name):
    """A read's name without the export's numbering and boilerplate: '1. Blank corrected based on Raw Data
    (600)' -> 'Blank corrected (600)'; 'Default, [ RLU ]' -> 'Luminescence (RLU)'."""
    n = re.sub(r"^\s*\d+\.\s+", "", str(name)).strip()
    n = re.sub(r"\s+based on\s+.*?(\([^()]*\))?\s*$", lambda m: f" {m.group(1)}" if m.group(1) else "", n)
    m = re.fullmatch(r"(?:default)?[\s,]*\[\s*([^\]]+?)\s*\]", n, re.I)
    if m:
        unit = m.group(1)
        kind = _UNIT_NAMES.get(unit.lower())
        n = f"{kind} ({unit})" if kind else unit
    return re.sub(r"\s{2,}", " ", n).strip() or str(name)


def parse(rows, name="Plate", source=""):
    """A Plate from the cells of one sheet (rows of values), or None when it holds no plate data."""
    rows = [list(r) for r in rows]
    notes = []
    down, contents = _reads_down(rows, notes)
    width = max((len(r) for r in rows), default=0)
    across_rows = [[_cell(rows, r, c) for r in range(len(rows))] for c in range(width)]
    across_notes = []
    across, contents2 = _reads_down(across_rows, across_notes)
    wells = lambda rs: sum(len(r.wells) for r in rs)       # noqa: E731
    if wells(across) > wells(down):
        down, contents, notes = across, contents2, across_notes
        # wells across a row: the title is above that row (the transposed search looked left of it)
        head = next((i for i, r in enumerate(rows) if sum(bool(well_name(v)) for v in r) >= 4), None)
        title = _label_above(rows, head, 0, None) if head is not None else ""
        generic = [r for r in down if re.fullmatch(r"Read \d+", r.name)]
        if title and generic:
            for k, r in enumerate(generic):
                r.name = title if len(generic) == 1 else f"{title} {k + 1}"
    # plate grids (A-H × 1-12) too: whichever way finds more measured wells wins, so that a grid with a
    # few filled wells is not misread as a short table
    grid_notes = []
    grids, grid_contents = _reads_from_blocks(rows, grid_notes)
    for r in down + grids:                                 # wells without any value were not measured
        r.data = r.data.loc[:, r.data.notna().any(axis=0)]
    down = [r for r in down if r.data.shape[1]]
    grids = [r for r in grids if r.data.shape[1]]
    measured = lambda rs: sum(r.data.shape[1] for r in rs)    # noqa: E731
    if measured(grids) > measured(down):
        reads, contents, notes = grids, grid_contents, grid_notes
    else:
        reads, contents = down, contents or grid_contents
    if not reads:
        return None
    for r in reads:
        r.notes = list(dict.fromkeys(notes))
        if r.time_unit == "cycle" and r.kinetic:
            r.notes.append("The export gives cycle numbers, not times: set the minutes per cycle.")
    for r in reads:
        r.name = clean_name(r.name)
        _detector_limit(r)
    # the reader's own blank correction leaves its blank wells out: those wells are the blanks
    if not contents:
        corrected = [r for r in reads if re.search(r"blank.?corr", r.name, re.I)]
        raw = [r for r in reads if not re.search(r"blank.?corr|average", r.name, re.I)]
        if corrected and raw:
            left = [w for w in raw[0].wells if w not in set(corrected[0].wells)]
            if 0 < len(left) <= len(raw[0].wells) // 2:
                contents = {w: {"type": "Blank", "sample": "Blank"} for w in left}
                for r in reads:
                    r.notes.append(f"Wells left out of the reader's blank correction marked as blanks: "
                                   f"{', '.join(left[:8])}{' …' if len(left) > 8 else ''}.")
    names = [r.name for r in reads]
    for r in reads:                                        # distinct read names
        if names.count(r.name) > 1:
            k = sum(1 for x in reads[:reads.index(r)] if x.name == r.name)
            r.name = f"{r.name} ({k + 1})"
    all_wells = sorted({w for r in reads for w in r.wells} | set(contents))
    nr, nc = plate_size(all_wells)
    return Plate(name, reads, contents, nr, nc, source)


# ------------------------------------------------------------------------------------------ files
def sheets(path):
    """[(sheet name, rows)] of an Excel workbook, or one entry for a text file."""
    if str(path).lower().endswith((".xlsx", ".xlsm", ".xls")):
        out = []
        with open(path, "rb") as f:
            head = f.read(8)
        if not head.startswith((b"PK", b"\xd0\xcf\x11\xe0")) and head[:2] in (b"\x09\x00", b"\x09\x02",
                                                                              b"\x09\x04", b"\x09\x08"):
            return _old_excel(path)               # Excel 2.x-5.0 (BIFF2-5), e.g. Berthold MikroWin exports
        if not head.startswith((b"PK", b"\xd0\xcf\x11\xe0")):
            return _text_sheet(path)              # a text export with an Excel name (common with readers)
        with pd.ExcelFile(path) as x:
            for s in x.sheet_names:
                raw = x.parse(s, header=None)
                out.append((str(s), [[None if (isinstance(v, float) and v != v) else v for v in row]
                                     for row in raw.itertuples(index=False)]))
        return out
    return _text_sheet(path)


def _text_sheet(path):
    from ..core.dataio import _decode, _guess_separator
    with open(path, "rb") as f:
        text, _ = _decode(f.read())
    sep = _guess_separator(text, str(path))
    return [(os.path.splitext(os.path.basename(path))[0], list(csv.reader(io.StringIO(text), delimiter=sep)))]


def _old_excel(path):
    """The sheets of an old .xls (BIFF2-5) that pandas does not recognise, read with xlrd directly."""
    import xlrd
    try:
        book = xlrd.open_workbook(path, logfile=io.StringIO(), encoding_override="cp1252")
    except xlrd.XLRDError:                 # e.g. qPCRsoft (qTOWER) files: a BOF xlrd does not accept
        from ..core import oldexcel
        return oldexcel.read(path)
    out = []
    try:
        for sh in book.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c, v in zip(sh.row_types(r), sh.row_values(r)):
                    row.append(None if c in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK) or v == "" else v)
                rows.append(row)
            out.append((sh.name, rows))
    finally:
        book.release_resources()
    return out


def load(path):
    """The plates in a plate-reader export: one per sheet that holds plate data."""
    base = os.path.splitext(os.path.basename(path))[0]
    found = []
    shs = sheets(path)
    for s, rows in shs:
        p = parse(rows, base if len(shs) == 1 else f"{base} – {s}", os.path.basename(path))
        if p is None:
            continue
        # a sheet that repeats the values of an earlier one (MARS writes the plate view and a table)
        if any(all(any(_same(r, q) for q in o.reads) for r in p.reads) for o in found):
            continue
        found.append(p)
    if len(found) == 1:
        found[0].name = base
    return found


def _same(a, b):
    """The same measurement: the same wells and values (times may be written differently)."""
    if a.data.shape != b.data.shape or set(a.data.columns) != set(b.data.columns):
        return False
    x, y = a.data.to_numpy(float), b.data[list(a.data.columns)].to_numpy(float)
    return bool(np.allclose(x, y, equal_nan=True))


def from_frame(df, name):
    """A Plate from a data sheet already in the project (its column names are the first row)."""
    rows = [list(df.columns)] + [list(r) for r in df.itertuples(index=False)]
    rows = [[None if (isinstance(v, float) and v != v) else v for v in r] for r in rows]
    return parse(rows, name, name)


# ---------------------------------------------------------------------------- checks and pairs
def doubts(plate):
    """What looks uncertain about an import (shown with a preview before it is added), or []."""
    out = []
    for r in plate.reads:
        if re.fullmatch(r"Read \d+", r.name):
            out.append(f"'{r.name}' has no name in the file.")
        if r.kinetic and r.time_unit == "cycle":
            out.append(f"'{r.name}' gives cycle numbers, not times.")
        if r.kinetic and len(r.data) < 3:
            out.append(f"'{r.name}' has only {len(r.data)} readings.")
    if max((len(r.wells) for r in plate.reads), default=0) < 6:
        out.append("Very few wells.")
    return out


_REPORTER = re.compile(r"luc|seap|gfp|rfp|yfp|cfp|mcherry|ruby|venus|od\d*$|abs|fluo|lumi|gal|gus|bca|bradford",
                       re.I)


def _tokens(name):
    return [t for t in re.split(r"[_\s-]+", name) if t]


def pairs(plates, times=None):
    """Plates from different files that are the same plate measured for two reporters (e.g. '…_FLuc1' and
    '…_RLuc1'): the same wells, names that differ in one word that names a reporter or measurement, with the
    same number. Of several candidates, the files written closest in time (``times``: one per plate).
    [(i, j, word_i, word_j)], each plate at most once."""
    cand = []
    for i, a in enumerate(plates):
        for j in range(i + 1, len(plates)):
            b = plates[j]
            if a.source == b.source:
                continue
            ta, tb = _tokens(a.name), _tokens(b.name)
            if len(ta) != len(tb) or set(a.wells()) != set(b.wells()):
                continue
            diff = [k for k in range(len(ta)) if ta[k] != tb[k]]
            if len(diff) != 1:
                continue
            wa, wb = ta[diff[0]], tb[diff[0]]
            if (re.sub(r"\d", "", wa).lower() != re.sub(r"\d", "", wb).lower()
                    and re.sub(r"\D", "", wa) == re.sub(r"\D", "", wb)
                    and _REPORTER.search(wa) and _REPORTER.search(wb)):
                gap = abs(times[i] - times[j]) if times else 0.0
                cand.append((gap, i, j, wa, wb))
    out, used = [], set()
    for _, i, j, wa, wb in sorted(cand):
        if i not in used and j not in used:
            out.append((i, j, wa, wb))
            used |= {i, j}
    return sorted(out)


def combine(a, b, word_a, word_b):
    """One plate with the reads of a and b (named by the word that told their files apart)."""
    def named(p, word):
        for r in p.reads:
            r.name = word if len(p.reads) == 1 else f"{word} {r.name}"
        return p.reads
    ta = _tokens(a.name)
    k = ta.index(word_a)
    ta[k] = f"{word_a}+{word_b}"
    layout = a.layout or b.layout
    return Plate("_".join(ta), named(a, word_a) + named(b, word_b), layout, a.rows, a.cols,
                 f"{a.source}, {b.source}")
