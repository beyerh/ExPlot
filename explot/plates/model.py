"""Plates, reads and plate layouts (saved in the project as plain JSON)."""
import re
import uuid
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

ROW_LETTERS = "ABCDEFGHIJKLMNOP"
WELL_TYPES = ["Sample", "Blank", "Standard", "Control", "Empty"]   # Empty: not used
_WELL = re.compile(r"^\s*([A-Pa-p])\s*0*(\d{1,2})\s*$")


def well_name(text):
    """'A01', 'a1', 'A 1' -> 'A1'; None when the text is not a well."""
    if text is None or isinstance(text, float):
        return None
    m = _WELL.match(str(text))
    if not m or not 1 <= int(m.group(2)) <= 24:
        return None
    return f"{m.group(1).upper()}{int(m.group(2))}"


def well_rc(well):
    """'B3' -> (1, 2): zero-based row and column."""
    return ROW_LETTERS.index(well[0]), int(well[1:]) - 1


def plate_wells(rows=8, cols=12):
    """Wells row by row: A1, A2, …, H12."""
    return [f"{ROW_LETTERS[r]}{c + 1}" for r in range(rows) for c in range(cols)]


def plate_size(wells):
    """(rows, cols) of the smallest standard plate holding ``wells`` (96 or 384)."""
    rc = [well_rc(w) for w in wells]
    if any(r >= 8 or c >= 12 for r, c in rc):
        return 16, 24
    return 8, 12


@dataclass
class Read:
    """One measurement of a plate. ``data``: rows are the time points (minutes; one row for an endpoint
    read), columns the wells. time_unit 'cycle': the times are cycle numbers (the reader gave no times)."""
    name: str
    data: pd.DataFrame
    kind: str = "endpoint"               # endpoint | kinetic
    time_unit: str = "min"               # min | cycle
    notes: list = field(default_factory=list)

    @property
    def kinetic(self):
        return self.kind == "kinetic"

    @property
    def wells(self):
        return [str(c) for c in self.data.columns]

    def values(self):
        """Endpoint values per well (for a kinetic read: the last reading)."""
        return self.data.iloc[-1] if len(self.data) else pd.Series(dtype=float)

    def to_json(self):
        d = self.data
        return {"name": self.name, "kind": self.kind, "time_unit": self.time_unit, "notes": list(self.notes),
                "times": [float(t) for t in d.index], "wells": self.wells,
                "values": [[None if not np.isfinite(v) else float(v) for v in row] for row in d.to_numpy(float)]}

    @classmethod
    def from_json(cls, j):
        data = pd.DataFrame(np.array([[np.nan if v is None else v for v in row] for row in j["values"]], float)
                            .reshape(len(j["times"]), len(j["wells"])),
                            index=pd.Index([float(t) for t in j["times"]], name="time"), columns=list(j["wells"]))
        return cls(j["name"], data, j.get("kind", "endpoint"), j.get("time_unit", "min"), list(j.get("notes", [])))


@dataclass
class Plate:
    """A plate: its reads and its layout (well -> {'type', 'sample', 'treatment', 'replicate'})."""
    name: str
    reads: list = field(default_factory=list)
    layout: dict = field(default_factory=dict)
    rows: int = 8
    cols: int = 12
    source: str = ""
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:10])

    def wells(self):
        return plate_wells(self.rows, self.cols)

    def read(self, name):
        return next((r for r in self.reads if r.name == name), None)

    def info(self, well):
        """The layout of a well, with every key present (a well never labelled is an empty sample)."""
        i = self.layout.get(well) or {}
        return {"type": i.get("type") or ("Sample" if i.get("sample") else "Empty"),
                "sample": i.get("sample", ""), "treatment": i.get("treatment", ""),
                "replicate": i.get("replicate", "")}

    def set_info(self, wells, **values):
        """Set some layout fields of ``wells`` (others are kept); type 'Empty' clears the wells."""
        for w in wells:
            if values.get("type") == "Empty":
                self.layout.pop(w, None)
                continue
            cur = dict(self.layout.get(w) or {})
            cur.update({k: v for k, v in values.items() if v is not None})
            if cur.get("type") in (None, "") and cur.get("sample"):
                cur["type"] = "Sample"
            self.layout[w] = cur

    def wells_of(self, kind):
        return [w for w in self.wells() if self.info(w)["type"] == kind]

    def to_json(self):
        return {"id": self.id, "name": self.name, "rows": self.rows, "cols": self.cols, "source": self.source,
                "layout": {w: dict(v) for w, v in self.layout.items()},
                "reads": [r.to_json() for r in self.reads]}

    @classmethod
    def from_json(cls, j):
        return cls(j["name"], [Read.from_json(r) for r in j.get("reads", [])],
                   {str(w): dict(v) for w, v in (j.get("layout") or {}).items()},
                   int(j.get("rows", 8)), int(j.get("cols", 12)), j.get("source", ""), j.get("id") or uuid.uuid4().hex[:10])
