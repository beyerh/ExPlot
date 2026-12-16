"""qPCR instrument exports -> Run.

One table parser covers any export with a row of column names that has a Well column and a Ct (or Tm)
column: the names are matched by meaning (Ct / Cq / C(t); Gene / Target / Detector …), so other
instruments' tables read too.  Instrument-specific parts are small: here the header block of Analytik
Jena qPCRsoft (qTOWER), which gives the run's title, date, device, dyes and cycling protocol.

qPCRsoft writes its exports as old Excel (BIFF2: core.oldexcel), as CSV (";", decimal comma, Windows
encoding) or, re-saved by the user, as .xlsx; older versions write a 7-column table (Well, Type, Sample,
Gene, Ct, Quantity, Exclusion).  Its setup templates (Well, Sample name, Sample type, "<dye> - Gene" …)
read as a run without Ct values: a layout.  Projects (.rtpx) are not readable (a closed format): export
the run from qPCRsoft.
"""

import math
import os
import re

from ..plates.model import well_name
from .model import Run, size_for, well_type

HEADERS = {
    "well": ("well", "pos", "position", "well position"),
    "sample": ("sample name", "sample", "name", "sample id"),
    "gene": ("gene", "target", "target name", "detector", "detector name", "assay", "gene name", "primer"),
    "dye": ("dye", "reporter", "fluor", "channel", "color", "colour"),
    "type": ("sample type", "type", "task", "content", "well type"),
    "ct": ("ct", "cq", "c(t)", "cp", "ct value", "cq value", "crt"),
    "tm": ("tm", "tm1", "melt temperature", "melting temperature", "tm (°c)"),
    "quantity": ("conc. std.", "quantity", "standard concentration", "starting quantity", "concentration",
                 "quantity mean", "sq"),
    "excluded": ("exclusion", "excluded", "omit", "omitted"),
    "group": ("group", "biological group", "biogroup"),
    "comment": ("comment", "comments"),
}
NO_CT = re.compile(r"(?i)^\s*(no ct|no cq|undetermined|undet\.?|n/?a|-+|not detected|nd|negative|>\s*\d+)\s*$")
_DYE_COL = re.compile(r"(?i)^\s*(.+?)\s*-\s*(gene|target|standard concentration|quantity)\s*$")
META = {"title:": "title", "date/time:": "date", "device:": "device", "operator:": "operator",
        "comments:": "comments", "heated lid:": "heated_lid", "melt active:": "melt",
        "meas. repeats:": "repeats", "color comp.:": "color_comp"}


def number(v):
    """A float from a cell: numbers, '23,45' (decimal comma), '23.45'; None otherwise."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(v) else None
    t = str(v).strip().replace(" ", "")
    if not t:
        return None
    if "," in t and "." not in t:
        t = t.replace(",", ".")
    try:
        x = float(t)
    except ValueError:
        return None
    return x if math.isfinite(x) else None


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _field(name):
    n = _text(name).lower().strip(" :")
    for key, words in HEADERS.items():
        if n in words:
            return key
    m = _DYE_COL.match(_text(name))
    if m:
        return ("gene" if m.group(2).lower() in ("gene", "target") else "quantity", m.group(1).strip())
    return None


def _header_row(rows):
    """Index of the row of column names: a Well column and one with values (Ct, Tm) or the layout."""
    for i, row in enumerate(rows[:400]):
        fields = [_field(c) for c in row]
        keys = {f if isinstance(f, str) else f[0] for f in fields if f}
        if "well" in keys and keys & {"ct", "tm", "gene", "sample", "type", "quantity"}:
            return i
    return None


def _meta(rows, stop):
    """The qPCRsoft header block: title, date, device, operator, dyes, cycling protocol."""
    meta, section = {}, None
    for row in rows[:stop]:
        cells = [_text(c) for c in row]
        if not any(cells):
            continue
        first = cells[0].lower()
        if first in META:
            key = META[first]
            rest = [c for c in cells[1:] if c]
            if key == "date":
                meta["date"] = rest[0] if rest else ""
                meta["end"] = rest[1] if len(rest) > 1 else ""
            elif key == "device":
                meta["device"] = rest[0] if rest else ""
                meta["serial"] = rest[1] if len(rest) > 1 else ""
            else:
                meta[key] = " ".join(rest)
            section = None
        elif first == "colors+dyes:":
            section, meta["dyes"] = "dyes", []
        elif first == "tc protocol:":
            section, meta["protocol"] = "protocol", [[c for c in cells[1:]]]
        elif section == "dyes" and not first and len(cells) > 3:
            meta["dyes"].append({"module": cells[2], "dye": cells[3], "gain": cells[4] if len(cells) > 4 else "",
                                 "measured": "*" in cells[5:6]})
        elif section == "protocol" and not first:
            meta["protocol"].append(cells[1:])
    if "melt" in meta:
        meta["melt"] = meta["melt"].strip().lower() in ("yes", "ja", "true", "1")
    return meta


def curve_export(rows):
    """'amplification' or 'melt' for an export of curves (a well per row, a cycle or temperature per
    column), else None."""
    for row in rows[:60]:
        cells = [c for c in row if c not in (None, "")]
        if len(cells) < 6:
            continue
        nums = [number(c) for c in cells[1:]]
        if all(n is not None for n in nums[:20]) and well_name(_text(cells[0])) is None:
            steps = [b - a for a, b in zip(nums, nums[1:])]
            if steps and all(abs(s - steps[0]) < 1e-6 for s in steps[:20]) and steps[0] > 0:
                return "amplification" if nums[0] in (0.0, 1.0) and steps[0] == 1 else "melt"
    return None


def parse(rows, name="Run", source=""):
    """(Run or None, note) from the rows of one sheet."""
    h = _header_row(rows)
    if h is None:
        kind = curve_export(rows)
        if kind:
            return None, (f"{name}: {kind} curves (one row per well). ExPlot reads the results table of a run "
                          "(Ct, Tm); export it from qPCRsoft as well (curves come in a later version).")
        return None, f"{name}: no table with a Well column and Ct values found."
    fields = [_field(c) for c in rows[h]]
    meta = _meta(rows, h)
    run = Run(name=name, source=source, meta=meta)
    groups, seen = {}, set()
    plain_dye = next((d["dye"] for d in meta.get("dyes", []) if d.get("measured")), "")
    n_values = 0
    for row in rows[h + 1:]:
        cells = list(row) + [None] * (len(fields) - len(row))
        w = well_name(_text(cells[0])) if fields and fields[0] == "well" else None
        if w is None:
            w = next((well_name(_text(c)) for f, c in zip(fields, cells) if f == "well"), None)
        if w is None:
            if any(_text(c) for c in cells):
                continue
            break                                   # the end of the table
        rec = {"well": w, "dye": "", "gene": "", "ct": None, "no_ct": False, "tm": None, "quantity": None}
        per_dye = {}
        lay = {}
        for f, c in zip(fields, cells):
            if not f:
                continue
            if isinstance(f, tuple):                # "<dye> - Gene" columns of a template
                key, dye = f
                d = per_dye.setdefault(dye, {})
                d["gene" if key == "gene" else "quantity"] = _text(c) if key == "gene" else number(c)
                continue
            if f == "ct":
                x = number(c)
                if x is not None:
                    rec["ct"] = x
                    n_values += 1
                elif NO_CT.match(_text(c)):
                    rec["no_ct"] = True
                    n_values += 1
            elif f == "tm":
                rec["tm"] = number(c)
                n_values += rec["tm"] is not None
            elif f == "quantity":
                rec["quantity"] = number(c) or None
            elif f in ("gene", "dye"):
                rec[f] = _text(c)
            elif f == "sample":
                lay["sample"] = _text(c)
            elif f == "type":
                lay["type"] = well_type(c)
            elif f == "excluded":
                lay["excluded"] = _text(c).lower() not in ("", "no", "false", "0", "nein")
            elif f == "group":
                if _text(c):
                    groups[w] = _text(c)
        if not rec["dye"] and plain_dye and not per_dye:
            rec["dye"] = plain_dye
        if lay:
            old = run.layout.setdefault(w, {})
            for k, v in lay.items():
                if v not in ("", None) or k not in old:
                    old[k] = v
        if lay.get("type") == "Empty":
            continue
        recs = [dict(rec, dye=dye, gene=d.get("gene", ""), quantity=d.get("quantity") or None)
                for dye, d in per_dye.items() if d.get("gene") or d.get("quantity")] if per_dye else [rec]
        for r in recs:
            key = (r["well"], r["dye"], r["gene"])
            if key in seen:
                continue
            seen.add(key)
            run.records.append(r)
    if not run.records and not run.layout:
        return None, f"{name}: the table has no wells."
    if groups and len(set(groups.values())) > 1:
        run.meta["groups"] = groups
    run.rows, run.cols = size_for(list(run.layout) + [r["well"] for r in run.records])
    if not n_values:
        run.meta["layout_only"] = True
    return run, ""


def load(path):
    """([Run], [notes]) of an export file: one run per sheet with a results table."""
    from ..plates.readers import sheets
    base = os.path.splitext(os.path.basename(path))[0]
    low = str(path).lower()
    if low.endswith((".rtpx", ".rtsx")):
        return [], [f"{os.path.basename(path)}: a qPCRsoft project or template, which other programs cannot "
                    "read. In qPCRsoft, export the run (Export › Excel or CSV) and import that file."]
    runs, notes = [], []
    try:
        found = sheets(path)
    except Exception as e:          # noqa: BLE001
        return [], [f"{os.path.basename(path)}: could not be read ({e})."]
    for sheet, rows in found:
        name = base if len(found) == 1 else f"{base} – {sheet}"
        run, note = parse(rows, name, str(path))
        if run is not None:
            runs.append(run)
        elif note and len(found) == 1:
            notes.append(note)
    if not runs and not notes:
        notes.append(f"{os.path.basename(path)}: no qPCR results table found.")
    return runs, notes
