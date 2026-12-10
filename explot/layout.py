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

A panel is either a graph, ``{"sheet": ..., "state": {...}}``, or an empty space for an image
(e.g. a micrograph added later in Illustrator), ``{"blank": True, "w": cm, "h": cm}``.
"""

import copy
import string

from matplotlib.figure import Figure
from matplotlib.gridspec import GridSpec

from . import plotting
from .state import CM, spec_from_state

LETTER_STYLES = ["A", "a", "A)", "a)", "(A)", "(a)", "A.", "a.", "None"]
WIDTHS = {"1 column (8.5 cm)": 8.5, "1.5 columns (11.4 cm)": 11.4, "2 columns (17.8 cm)": 17.8,
          "A4 width (18 cm)": 18.0}

DEFAULT = {"name": "Figure 1", "columns": 2, "width": 17.8, "letters": "A", "letter_size": 12, "letter_bold": True,
           "font": "Arial", "font_size": 8.0, "gap": 0.3, "gap_v": 0.3, "same_size": False, "plot_w": 3.81,
           "plot_h": 3.81, "line_width": 0.0, "panels": []}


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


def _panel_spec(layout, panel, book):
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
    return df, spec_from_state(st, df)


def measure(book, layout, models=None):
    """For every panel: (width, height, plot-area x, plot-area y) in inches, or an error message."""
    models = models if models is not None else plotting.load_models()
    out = []
    tmp = Figure()
    for p in layout.get("panels", []):
        if p.get("blank"):
            out.append((p["w"] / CM, p["h"] / CM, 0.0, 0.0))
            continue
        try:
            df, spec = _panel_spec(layout, p, book)
            res = plotting.render(df, spec, tmp, models)
            out.append((*res.size, *res.anchor))
        except Exception as e:
            out.append(str(e))
    return out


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
    sizes = measure(book, layout, models)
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
                df, spec = _panel_spec(layout, p, book)
                plotting.render(df, spec, sub, models, placement=(w, h, px, py))
            except Exception as e:
                sub.clear()
                sub.text(0.5, 0.5, f"Panel {letter(i, style) or i + 1}:\n{e}", ha="center", va="center",
                         wrap=True, color="#b00020", fontsize=8)
                problems.append((i, str(e)))
        lab = letter(i, style)
        if lab:
            fig.text(x / W, (y + h) / H, lab, ha="left", va="top",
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
