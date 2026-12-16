"""A qPCR run: one plate of an instrument, its wells and what they hold (saved in the project as JSON).

A well can hold several targets (one per dye in a multiplex run); each measurement is a record
{well, dye, gene, ct, no_ct, tm, quantity}.  What the well holds (sample, condition, replicate, type,
excluded) belongs to the well and is the same for all its dyes.  Instrument readers fill both from the
export; the user corrects or completes the layout on the qPCR page.
"""

import math
import uuid
from dataclasses import dataclass, field

from ..plates.model import ROW_LETTERS, plate_size, well_name

# what a well holds; Sample wells are quantified, the controls are checked
WELL_TYPES = ["Sample", "NTC", "Negative control", "Positive control", "Standard", "Calibrator", "Empty"]
CONTROL_TYPES = ("NTC", "Negative control")
TYPE_WORDS = {           # instrument words -> WELL_TYPES (lower case)
    "unknown": "Sample", "unkn": "Sample", "sample": "Sample", "unk": "Sample", "": "Sample",
    "ntc": "NTC", "no template control": "NTC", "negative control": "Negative control", "neg": "Negative control",
    "negative": "Negative control", "nrt": "Negative control", "no rt": "Negative control",
    "-rt": "Negative control", "positive control": "Positive control", "pos": "Positive control",
    "positive": "Positive control", "standard": "Standard", "std": "Standard", "calibrator": "Calibrator",
    "cal": "Calibrator", "empty": "Empty", "none": "Empty",
}
LAYOUT_KEYS = ("type", "sample", "condition", "replicate", "excluded", "note")


def well_type(word):
    return TYPE_WORDS.get(str(word or "").strip().lower(), "Sample")


def _num(v):
    try:
        x = float(v)
        return x if math.isfinite(x) else None
    except (TypeError, ValueError):
        return None


@dataclass
class Run:
    name: str
    records: list = field(default_factory=list)      # [{well, dye, gene, ct, no_ct, tm, quantity}]
    layout: dict = field(default_factory=dict)       # well -> {type, sample, condition, replicate, excluded, note}
    meta: dict = field(default_factory=dict)         # title, date, device, operator, dyes, protocol …
    source: str = ""
    rows: int = 8
    cols: int = 12
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:10])

    # --- wells
    def wells(self):
        return [f"{ROW_LETTERS[r]}{c + 1}" for r in range(self.rows) for c in range(self.cols)]

    def used_wells(self):
        return list(dict.fromkeys(r["well"] for r in self.records))

    def well(self, w):
        """What well ``w`` holds (defaults filled in)."""
        d = self.layout.get(w, {})
        recorded = any(r["well"] == w for r in self.records)
        return {"type": d.get("type") or ("Sample" if recorded else "Empty"), "sample": d.get("sample", ""),
                "condition": d.get("condition", ""), "replicate": d.get("replicate", ""),
                "excluded": bool(d.get("excluded", False)), "note": d.get("note", "")}

    def set_well(self, w, **values):
        d = dict(self.layout.get(w, {}))
        for k, v in values.items():
            if k in LAYOUT_KEYS:
                d[k] = v
        self.layout[w] = d

    def dyes(self):
        return list(dict.fromkeys(r["dye"] for r in self.records if r.get("dye")))

    def genes(self):
        return sorted({r["gene"] for r in self.records if r.get("gene")}, key=str.lower)

    def records_of(self, w):
        return [r for r in self.records if r["well"] == w]

    def info(self, w):
        """For the plate view: sample (colour), second line (the genes), replicate, type."""
        d = self.well(w)
        genes = " + ".join(dict.fromkeys(r["gene"] for r in self.records_of(w) if r.get("gene")))
        return {"type": d["type"], "sample": d["sample"], "treatment": genes, "replicate": d["replicate"],
                "condition": d["condition"], "excluded": d["excluded"], "note": d["note"]}

    def values(self, key, dye=None):
        """{well: value} of 'ct' or 'tm' (the first dye, or ``dye``)."""
        out = {}
        for r in self.records:
            if (dye is None or r.get("dye") == dye) and r["well"] not in out:
                out[r["well"]] = r.get(key)
        return out

    def table(self):
        """One row per record with its well's layout: the input of qc and analysis."""
        import pandas as pd
        rows = []
        for r in self.records:
            d = self.well(r["well"])
            rows.append({"Run": self.name, "Well": r["well"], "Dye": r.get("dye", ""), "Gene": r.get("gene", ""),
                         "Sample": d["sample"], "Condition": d["condition"], "Replicate": d["replicate"],
                         "Type": d["type"], "Excluded": d["excluded"], "Ct": _num(r.get("ct")),
                         "No Ct": bool(r.get("no_ct")), "Tm": _num(r.get("tm")),
                         "Quantity": _num(r.get("quantity"))})
        cols = ["Run", "Well", "Dye", "Gene", "Sample", "Condition", "Replicate", "Type", "Excluded", "Ct",
                "No Ct", "Tm", "Quantity"]
        return pd.DataFrame(rows, columns=cols)

    # --- merging a second export of the same run (e.g. its melt temperatures)
    def same_run(self, other):
        a, b = self.meta, other.meta
        return bool(a.get("date") and a.get("date") == b.get("date") and a.get("device") == b.get("device"))

    def merge(self, other):
        """Values of ``other`` (the same run) added to this run's records: Tm, Ct or gene where missing."""
        index = {(r["well"], r.get("dye", "")): r for r in self.records}
        added = 0
        for r in other.records:
            mine = index.get((r["well"], r.get("dye", ""))) or next(
                (x for x in self.records if x["well"] == r["well"] and (not r.get("dye") or not x.get("dye"))), None)
            if mine is None:
                self.records.append(dict(r))
                added += 1
                continue
            for k in ("tm", "ct", "quantity", "gene", "dye"):
                if mine.get(k) in (None, "") and r.get(k) not in (None, ""):
                    mine[k] = r[k]
                    added += 1
            if r.get("no_ct") and mine.get("ct") is None:
                mine["no_ct"] = True
        for w, d in other.layout.items():
            mine = self.layout.setdefault(w, {})
            for k, v in d.items():
                if mine.get(k) in (None, "") and v not in (None, ""):
                    mine[k] = v
        return added

    # --- saving
    def to_json(self):
        return {"id": self.id, "name": self.name, "source": self.source, "rows": self.rows, "cols": self.cols,
                "meta": self.meta, "records": self.records, "layout": self.layout}

    @classmethod
    def from_json(cls, j):
        return cls(name=j.get("name", "Run"), records=[dict(r) for r in j.get("records", [])],
                   layout={w: dict(v) for w, v in (j.get("layout") or {}).items()}, meta=dict(j.get("meta") or {}),
                   source=j.get("source", ""), rows=int(j.get("rows", 8)), cols=int(j.get("cols", 12)),
                   id=j.get("id") or uuid.uuid4().hex[:10])


def size_for(wells):
    """(rows, cols) of the plate holding ``wells``: 96 or 384 (exports of part of a plate list only the
    wells used)."""
    return plate_size([w for w in wells if well_name(w)] or ["A1"])
