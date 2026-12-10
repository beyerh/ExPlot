"""Figure layouts: several saved graphs on one page, with panel letters (A, B, C ...).

A layout is plain data (stored in the project):

    {"name": "Figure 1", "columns": 2, "width": 17.8, "letters": "A", "letter_size": 12,
     "font": "Arial", "font_size": 8, "gap": 0.3, "panels": [{"sheet": ..., "state": {...}}, ...]}

Every panel keeps the plot-area size of its own graph (as in the Graph tab); nothing is
scaled, so text stays at its point size.  Panels are placed in a grid and their plot areas
are aligned: the axes of a row share one baseline and the axes of a column one left edge.
``width`` is the journal width the figure should fit; it is checked, not enforced.
All panels use the layout's font and size, as journals ask; optionally also one plot-area size
(``same_size``, ``plot_w`` × ``plot_h`` cm) and one line width (``line_width`` pt, 0: as each graph).
``gap`` is the space between columns, ``gap_v`` between rows (cm).

Panels can be made consistent: ``same_y`` ("Each row" / "All panels") and ``same_x`` ("Each column" /
"All panels") give their numeric axes one range and tick step, among panels whose axis has the same
title and scale (the same quantity); with ``share_labels`` a panel whose
neighbour (left for Y, below for X) shows the same axis leaves out its own axis title and tick labels.
``same_colours`` gives a group the same colour in every panel.

A panel is either a graph, ``{"sheet": ..., "state": {...}}``, or an empty space for an image
(e.g. a micrograph added later in Illustrator), ``{"blank": True, "w": cm, "h": cm}``.
"""

import copy
import string
from dataclasses import replace

from matplotlib.figure import Figure
from matplotlib.gridspec import GridSpec

from . import plotting
from .state import CM, spec_from_state

SAME_Y = ["Off", "Each row", "All panels"]
SAME_X = ["Off", "Each column", "All panels"]
LETTER_STYLES = ["A", "a", "A)", "a)", "(A)", "(a)", "A.", "a.", "None"]
WIDTHS = {"1 column (8.5 cm)": 8.5, "1.5 columns (11.4 cm)": 11.4, "2 columns (17.8 cm)": 17.8,
          "A4 width (18 cm)": 18.0}

DEFAULT = {"name": "Figure 1", "columns": 2, "width": 17.8, "letters": "A", "letter_size": 12, "letter_bold": False,
           "font": "Arial", "font_size": 8.0, "gap": 0.3, "gap_v": 0.3, "same_size": False, "plot_w": 3.81,
           "plot_h": 3.81, "line_width": 0.0, "same_y": "Off", "same_x": "Off", "share_labels": True,
           "same_colours": True, "panels": []}


def blank_panel(w_cm=5.0, h_cm=4.0):
    return {"blank": True, "w": float(w_cm), "h": float(h_cm)}


def panel_title(panel):
    if panel.get("blank"):
        return f"Empty {panel['w']:g} × {panel['h']:g} cm"
    kind = panel["state"].get("graph", {}).get("kind", "")
    if panel.get("graph"):
        name = panel.get("name", "graph")
        return f"{panel['sheet']} › {name}" + ("" if name.startswith(kind) else f" ({kind})")
    return f"{kind} · {panel['sheet']} (copy)"


def new_layout(name="Figure 1"):
    lay = copy.deepcopy(DEFAULT)
    lay["name"] = name
    return lay


def letter(i, style):
    if style == "None":
        return ""
    s = string.ascii_uppercase[i % 26] if "A" in style else string.ascii_lowercase[i % 26]
    return style.replace("A", s).replace("a", s)


def group_id(i, panel, style="A"):
    """Name of panel i's group in an SVG export, e.g. 'Panel_A_SEAP_TwoGroups' (a valid XML id)."""
    import re
    lab = re.sub(r"[^A-Za-z0-9]", "", letter(i, style)) or str(i + 1)
    what = "empty" if panel.get("blank") else str(panel.get("sheet", ""))
    what = re.sub(r"[^A-Za-z0-9_.-]+", "_", what).strip("_") or "graph"
    return f"Panel_{lab}_{what}"


def _panel_spec(layout, panel, book, extra=None):
    df = book.get(panel["sheet"])
    if df is None:
        raise ValueError(f"sheet '{panel['sheet']}' is not in this project")
    st = copy.deepcopy(panel["state"])
    g = st.setdefault("graph", {})
    g.update(font=layout.get("font", "Arial"), font_size=float(layout.get("font_size", 8)))
    if layout.get("same_size"):
        g.update(width=float(layout.get("plot_w", 3.81)), height=float(layout.get("plot_h", 3.81)),
                 size_preset="Custom")
    if float(layout.get("line_width", 0) or 0) > 0:
        g["line_width"] = float(layout["line_width"])
    spec = spec_from_state(st, df)
    return df, (replace(spec, **extra) if extra else spec)


def _measure(book, layout, models, extras):
    sizes, infos = [], []
    tmp = Figure()
    for i, p in enumerate(layout.get("panels", [])):
        if p.get("blank"):
            sizes.append((p["w"] / CM, p["h"] / CM, 0.0, 0.0))
            infos.append(None)
            continue
        try:
            df, spec = _panel_spec(layout, p, book, extras.get(i))
            res = plotting.render(df, spec, tmp, models)
            sizes.append((*res.size, *res.anchor))
            infos.append((spec, res))
        except Exception as e:
            sizes.append(str(e))
            infos.append(None)
    return sizes, infos


def plan(book, layout, models=None):
    """Sizes of the panels (as ``measure``) and the changes to each panel's graph that make the panels
    consistent ({panel index: {spec field: value}})."""
    models = models if models is not None else plotting.load_models()
    sizes, infos = _measure(book, layout, models, {})
    extras = consistency(layout, infos)
    if extras:
        sizes, _ = _measure(book, layout, models, extras)
    return sizes, extras


def measure(book, layout, models=None):
    """For every panel: (width, height, plot-area x, plot-area y) in inches, or an error message."""
    return plan(book, layout, models)[0]


def consistency(layout, infos):
    """Changes that give the panels one axis range, shared axis labels and one colour per group.
    ``infos[i]`` = (spec, RenderResult) of panel i as drawn on its own, or None."""
    extras = {}
    cols = max(1, int(layout.get("columns", 2)))
    pos = [divmod(i, cols) for i in range(len(infos))]
    for axis, key, mode in (("y", "same_y", 0), ("x", "same_x", 1)):
        how = layout.get(key, "Off")
        if how in ("Off", "", None):
            continue
        groups = {}
        for i, inf in enumerate(infos):
            a = inf and inf[1].axes.get(axis)
            if a:
                where = "all" if how == "All panels" else pos[i][mode]
                # only the same quantity: same axis title and scale
                groups.setdefault((where, a["log"], a["label"]), []).append((i, a))
        for members in groups.values():
            if len(members) < 2:
                continue
            lo = min(a["lim"][0] for _, a in members)
            hi = max(a["lim"][1] for _, a in members)
            steps = [a["step"] for _, a in members if a["step"]]
            for i, _ in members:
                e = extras.setdefault(i, {})
                e[f"{axis}_min"], e[f"{axis}_max"] = lo, hi
                if steps:
                    e[f"{axis}_step"] = max(steps)
            if not layout.get("share_labels", True):
                continue
            at = {pos[i]: i for i, _ in members}
            for i, a in members:
                r, c = pos[i]
                if at.get((r, c - 1) if axis == "y" else (r + 1, c)) is not None:   # the neighbour shows it
                    extras[i][f"hide_{axis}"] = True
    if layout.get("same_colours", False):
        used = {}
        for i, inf in enumerate(infos):
            if not inf:
                continue
            spec, res = inf
            if not res.grouped or not res.groups or spec.kind in ("Heatmap", "Estimation"):
                continue
            own = plotting.group_colors(spec, res.groups, res.grouped)
            free = [c for c in plotting.palettes_lib.palette(spec.palette)]
            colours = dict(spec.colors)
            for n, c in zip(res.groups, own):
                k = str(n)
                if k in used:
                    c = used[k]
                elif k not in spec.colors and c.lower() in {u.lower() for u in used.values()}:
                    taken = {u.lower() for u in used.values()}
                    c = next((f for f in free if f.lower() not in taken), c)   # one colour, one meaning
                used[k] = colours[k] = c
            if any(colours[str(n)] != c for n, c in zip(res.groups, own)):
                extras.setdefault(i, {})["colors"] = colours
    return extras


def geometry(layout, sizes):
    """Grid of panels.  Returns (figure width, figure height, slots) in inches; slots[i] =
    (x, y, w, h, plot x, plot y) of panel i, y from the bottom."""
    cols = max(1, int(layout.get("columns", 2)))
    gap = float(layout.get("gap", 0.3)) / CM
    gap_v = float(layout.get("gap_v", layout.get("gap", 0.3))) / CM
    letter_h = 0.0 if layout.get("letters") == "None" else float(layout.get("letter_size", 12)) * 1.1 / 72
    fallback = (2.0, 1.5, 0.5, 0.4)
    sz = [s if isinstance(s, tuple) else fallback for s in sizes]
    n = len(sz)
    nrows = (n + cols - 1) // cols
    left = [0.0] * cols      # space left of the plot areas in each column
    right = [0.0] * cols
    below = [0.0] * nrows
    above = [0.0] * nrows
    for i, (w, h, ax, ay) in enumerate(sz):
        r, c = divmod(i, cols)
        left[c] = max(left[c], ax)
        right[c] = max(right[c], w - ax)
        below[r] = max(below[r], ay)
        above[r] = max(above[r], h - ay)
    col_w = [left[c] + right[c] for c in range(cols)]
    row_h = [below[r] + above[r] + letter_h for r in range(nrows)]
    used = [c for c in range(cols) if col_w[c] > 0]
    W = sum(col_w) + gap * max(0, len(used) - 1)
    H = sum(row_h) + gap_v * max(0, nrows - 1)
    col_x, x = [], 0.0
    for c in range(cols):
        col_x.append(x)
        x += col_w[c] + (gap if col_w[c] > 0 else 0)
    row_y, y = [], H
    for r in range(nrows):
        y -= row_h[r]
        row_y.append(y)
        y -= gap_v
    slots = []
    for i, (w, h, ax, ay) in enumerate(sz):
        r, c = divmod(i, cols)
        slots.append((col_x[c], row_y[r], col_w[c], row_h[r], left[c], below[r]))
    return W, H, slots


def render_layout(book, layout, fig, models=None, preview=False):
    """Draw the layout into ``fig``.  Returns a list of (panel index, message) for panels that failed.
    Empty panels are outlined only in the preview.  ``fig.explot_slots`` = (W, H, slots) for hit tests."""
    models = models if models is not None else plotting.load_models()
    fig.clear()
    fig.set_layout_engine("none")
    panels = layout.get("panels", [])
    problems = []
    if not panels:
        fig.set_size_inches(float(layout.get("width", 17.8)) / CM, 2.0)
        fig.text(0.5, 0.5, "Add graphs to this figure: open a sheet, set up its graph,\n"
                 "then use  Add panel.", ha="center", va="center", color="0.45")
        return problems
    sizes, extras = plan(book, layout, models)
    W, H, slots = geometry(layout, sizes)
    fig.set_size_inches(W, H)
    fig.explot_slots = (W, H, slots)
    style = layout.get("letters", "A")
    for i, (p, size, (x, y, w, h, px, py)) in enumerate(zip(panels, sizes, slots)):
        # sub-figures are placed by grid ratios only (margins are ignored): a 3 × 3 grid, panel in the middle
        e = 1e-9
        gs = GridSpec(3, 3, figure=fig, width_ratios=[x + e, w, max(W - x - w, 0) + e],
                      height_ratios=[max(H - y - h, 0) + e, h, y + e])
        sub = fig.add_subfigure(gs[1, 1])
        sub.set_gid(group_id(i, p, style))      # one named group per panel in SVG exports (Inkscape)
        if p.get("blank"):
            if preview:
                from matplotlib.patches import Rectangle
                bw, bh = p["w"] / CM, p["h"] / CM
                sub.add_artist(Rectangle((px / w, py / h), bw / w, bh / h, transform=sub.transSubfigure,
                                         fill=False, edgecolor="0.6", linestyle=(0, (4, 3)), linewidth=0.8))
                sub.text((px + bw / 2) / w, (py + bh / 2) / h, f"Empty\n{p['w']:g} × {p['h']:g} cm",
                         ha="center", va="center", color="0.55", fontsize=8)
        else:
            try:
                if isinstance(size, str):
                    raise ValueError(size)
                df, spec = _panel_spec(layout, p, book, extras.get(i))
                plotting.render(df, spec, sub, models, placement=(w, h, px, py))
            except Exception as e:
                sub.clear()
                sub.text(0.5, 0.5, f"Panel {letter(i, style) or i + 1}:\n{e}", ha="center", va="center",
                         wrap=True, color="#b00020", fontsize=8)
                problems.append((i, str(e)))
        lab = letter(i, style)
        if lab:                       # in the panel's group, so it moves with the panel
            sub.text(0, 1, lab, ha="left", va="top", transform=sub.transSubfigure,
                     fontweight="bold" if layout.get("letter_bold", True) else "normal",
                     fontsize=float(layout.get("letter_size", 12)), family=layout.get("font", "Arial"))
    return problems


def width_note(layout, fig):
    """A warning when the figure is wider than the journal width chosen for it."""
    if not layout.get("panels"):
        return ""
    w = fig.get_size_inches()[0] * CM
    target = float(layout.get("width", 17.8))
    if w > target + 0.05:
        return (f"The figure is {w:.1f} cm wide, more than {target:g} cm: use fewer columns or smaller "
                "plot areas (the graphs are not scaled, so the text keeps its size).")
    return f"Figure size: {w:.1f} × {fig.get_size_inches()[1] * CM:.1f} cm."
