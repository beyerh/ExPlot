"""ExPlot project files (.explot): the data, every sheet's graph settings and the source name.

A project is a zip archive with ``project.json`` (settings) and one JSON table per
sheet, so it is self-contained (the original Excel/CSV file is not needed) and
readable without ExPlot.  Nothing in it is executed when it is opened.
"""

import json
import zipfile

import numpy as np
import pandas as pd

FORMAT = "explot-next-project"
VERSION = 2          # 1: one graph per sheet; 2: several named graphs per sheet, linked figure panels
SUFFIX = ".explot"


def new_id():
    import uuid
    return uuid.uuid4().hex[:10]


def new_graph(state, name="Graph 1"):
    return {"id": new_id(), "name": name, "state": state}


def upgrade_state(state):
    """A project state of any version in the current form (version 2). Changes nothing that is already so.

    Version 1 kept one graph per sheet: ``sheets[name]`` was the graph's settings themselves.
    """
    state = dict(state or {})
    sheets = {}
    for name, entry in (state.get("sheets") or {}).items():
        if isinstance(entry, dict) and "graphs" in entry:
            graphs = [g for g in entry.get("graphs") or [] if isinstance(g, dict) and "state" in g]
            for i, g in enumerate(graphs):
                g.setdefault("id", new_id())
                g.setdefault("name", f"Graph {i + 1}")
            cur = entry.get("current", 0)
            sheets[name] = {"graphs": graphs, "current": cur if isinstance(cur, int) and 0 <= cur < len(graphs) else 0}
        elif isinstance(entry, dict):        # version 1: named like new graphs (after their type)
            kind = (entry.get("graph") or {}).get("kind", "")
            g = new_graph(entry, kind or "Graph")
            g["auto"] = True
            sheets[name] = {"graphs": [g], "current": 0}
    state["sheets"] = {k: v for k, v in sheets.items() if v["graphs"]}
    ids = [g["id"] for v in state["sheets"].values() for g in v["graphs"]]
    order = [i for i in (state.get("order") or []) if i in ids]
    state["order"] = order + [i for i in ids if i not in order]     # the navigator's list of graphs
    state.setdefault("layouts", None)
    if "plates" in state and not isinstance(state["plates"], dict):      # plate reader data (Plates tab)
        state.pop("plates")
    ex = state.get("excluded")
    state["excluded"] = {str(k): [[int(r), str(c)] for r, c in v] for k, v in ex.items()} \
        if isinstance(ex, dict) else {}       # values kept in the table but left out (sheet -> cells)
    if not isinstance(state.get("previews"), dict):     # each sheet's preview, as the user left it
        state["previews"] = {}
    return state


def masked(df, cells):
    """``df`` with the excluded ``cells`` [(row, column name)] empty: what graphs, statistics and fits use."""
    if not cells or df is None:
        return df
    by_col = {}
    names = {str(c): c for c in df.columns}
    for r, c in cells:
        if str(c) in names and 0 <= int(r) < len(df):
            by_col.setdefault(names[str(c)], []).append(int(r))
    if not by_col:
        return df
    out = df.copy()
    for col, rows in by_col.items():
        s = out[col]
        if pd.api.types.is_integer_dtype(s) or pd.api.types.is_bool_dtype(s):
            s = s.astype(float if pd.api.types.is_integer_dtype(s) else object)
        else:
            s = s.copy()
        s.iloc[rows] = np.nan
        out[col] = s
    return out


def save(path, book, state, source=""):
    sheets = list(book)
    from . import __version__
    from .provenance import versions
    manifest = {"format": FORMAT, "version": VERSION, "app_version": __version__, "source": source,
                "software": versions(),          # what computed the statistics when it was saved
                "sheets": sheets, "dtypes": [[str(t) for t in book[n].dtypes] for n in sheets], "state": state}
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("project.json", json.dumps(manifest, indent=1, ensure_ascii=False, default=str))
        for i, name in enumerate(sheets):
            z.writestr(f"data/{i}.json", _table_json(book[name]))
    import os
    os.replace(tmp, path)


def _table_json(df):
    """A sheet as JSON ({"columns", "data"}, as pandas' "split" form): numbers exactly (Python writes the
    shortest text that reads back to the same number; pandas keeps only 10 digits), NaN as null, dates
    as ISO text."""
    import math

    def cell(v):
        if v is None or v is pd.NaT:
            return None
        if isinstance(v, float) and not math.isfinite(v):
            return None if math.isnan(v) else ("Infinity" if v > 0 else "-Infinity")
        if isinstance(v, pd.Timestamp):
            return v.isoformat()
        if hasattr(v, "item"):                 # numpy scalars
            return cell(v.item())
        return v

    cols = [c.item() if hasattr(c, "item") else c for c in df.columns]
    rows = [[cell(v) for v in row] for row in df.itertuples(index=False, name=None)]
    return json.dumps({"columns": cols, "data": rows}, ensure_ascii=False, default=str, allow_nan=False)


_INF = {"Infinity": np.inf, "-Infinity": -np.inf}


def _restore_types(df, types):
    """Give the columns the types they had when saved (projects of older versions: numbers stay numbers)."""
    if not types or len(types) != len(df.columns):
        return df.infer_objects()
    for pos, t in enumerate(types):
        col = df.iloc[:, pos]
        try:
            if t.startswith("float"):
                new = pd.to_numeric(col.map(lambda v: _INF.get(v, v) if isinstance(v, str) else v), errors="coerce").astype(t)
            elif t.startswith(("int", "uint")) and col.notna().all():
                new = pd.to_numeric(col).astype(t)
            elif t == "bool" and col.notna().all():
                new = col.astype(bool)
            elif t.startswith("datetime64"):
                new = pd.to_datetime(col, errors="coerce")
            else:
                continue
        except (TypeError, ValueError, OverflowError):
            continue
        df.isetitem(pos, new)
    return df


def software(path):
    """{package: version} stored when the project was saved ({} for projects saved before 1.0)."""
    try:
        with zipfile.ZipFile(path) as z:
            return dict(json.loads(z.read("project.json").decode("utf-8")).get("software") or {})
    except Exception:
        return {}


def software_changes(saved, now=None):
    """['SciPy 1.14.1 → 1.15.2', ...] for the statistics packages that differ from ``saved``."""
    from .provenance import PACKAGES, versions
    now = now or versions()
    names = [n for n, _ in PACKAGES] + ["Python"]
    return [f"{n} {saved[n]} → {now.get(n, '?')}" for n in names if n in saved and saved[n] != now.get(n)]


def load(path):
    """Returns (book, state, source)."""
    with zipfile.ZipFile(path) as z:
        manifest = json.loads(z.read("project.json").decode("utf-8"))
        if manifest.get("format") != FORMAT:
            raise ValueError("This is not an ExPlot project.")
        if manifest.get("version", 1) > VERSION:
            by = manifest.get("app_version")
            raise ValueError("This project was saved by a newer version of ExPlot"
                             + (f" ({by})" if by else "") + ". Please update ExPlot to open it.")
        book = {}
        types = manifest.get("dtypes") or []
        for i, name in enumerate(manifest["sheets"]):
            # no guessing: text such as '001' or '1e3' stays text, and every column gets its saved type back
            t = json.loads(z.read(f"data/{i}.json").decode("utf-8"))
            df = pd.DataFrame(t["data"], columns=pd.Index(t["columns"], dtype=object))
            if not t["data"]:
                df = pd.DataFrame({c: [] for c in t["columns"]})
            book[name] = _restore_types(df, types[i] if i < len(types) else None)
    return book, upgrade_state(manifest.get("state", {})), manifest.get("source", "")
