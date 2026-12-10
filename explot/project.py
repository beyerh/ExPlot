"""ExPlot project files (.explot): the data, every sheet's graph settings and the source name.

A project is a zip archive with ``project.json`` (settings) and one JSON table per
sheet, so it is self-contained (the original Excel/CSV file is not needed) and
readable without ExPlot.  Nothing in it is executed when it is opened.
"""

import json
import zipfile
from io import StringIO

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
    if not isinstance(state.get("previews"), dict):     # each sheet's preview, as the user left it
        state["previews"] = {}
    return state


def save(path, book, state, source=""):
    sheets = list(book)
    from . import __version__
    manifest = {"format": FORMAT, "version": VERSION, "app_version": __version__, "source": source,
                "sheets": sheets, "state": state}
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("project.json", json.dumps(manifest, indent=1, ensure_ascii=False, default=str))
        for i, name in enumerate(sheets):
            z.writestr(f"data/{i}.json", book[name].to_json(orient="split", date_format="iso", index=False))
    import os
    os.replace(tmp, path)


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
        for i, name in enumerate(manifest["sheets"]):
            df = pd.read_json(StringIO(z.read(f"data/{i}.json").decode("utf-8")), orient="split")
            book[name] = df
    return book, upgrade_state(manifest.get("state", {})), manifest.get("source", "")
