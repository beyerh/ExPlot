"""
Plotting engine for ExPlot (no GUI code).

``render(df, spec, fig)`` draws one publication-style graph into a matplotlib
Figure from a :class:`PlotSpec` and returns the statistics and fit results that
belong to it.  The GUI only edits a PlotSpec and shows the figure, so the same
engine can be tested, scripted and reused by any interface.
"""

import json
import math
from dataclasses import dataclass, field, replace
from pathlib import Path

import matplotlib as mpl
import numpy as np
import pandas as pd
import seaborn as sns

from . import palettes as palettes_lib
from .labels import newlines, plain, safe
from matplotlib.ticker import AutoMinorLocator, MultipleLocator
from scipy import stats as sstats

from . import curvefit, transform
from .core import fitting
from .core import stats as st

PLOT_KINDS = ["Bar", "Box", "Violin", "Scatter dot", "XY", "XY two Y axes", "Histogram", "Heatmap",
              "Contingency", "Survival", "Estimation"]
OWN_DATA = ("Contingency", "Survival", "Estimation")    # graph types with their own data layout (kinds/)
CATEGORICAL = ("Bar", "Box", "Violin", "Scatter dot")
HIST_NORMS = ["Count", "Percent", "Density"]
HIST_STYLES = ["Bars", "Outline", "Bars + density curve"]
TOL_MODES = ["± % of mean", "± fixed value", "± SD of all values"]
HEAT_FORMATS = ["Auto", "0", "0.0", "0.00", "0.000"]
HEAT_MODES = ["Mean per X and group", "Correlation (Pearson)", "Correlation (Spearman)"]
HEAT_CMAPS = ["viridis", "magma", "Blues", "RdBu_r (diverging)", "coolwarm (diverging)", "Greys"]
HEAT_AGGS = ["Mean", "Median", "Sum", "Count"]
HEAT_SCALES = ["None", "Z-score rows", "Z-score columns"]
ERROR_KINDS = ["SD", "SEM", "95% CI", "Range", "IQR", "None"]
CENTERS = ["Mean", "Median"]
XY_DISPLAY = ["Mean ± error", "All points"]
BAR_STYLES = ["Filled", "Light", "Hollow"]
LEGEND_DRAGGED = "Where dragged"
LEGEND_POSITIONS = ["Top", "Right", "Bottom", "Inside (best)", "Upper left", "Upper right", "Lower left",
                    "Lower right", LEGEND_DRAGGED, "None"]
BREAK_MARKS = ["Connected", "Diagonal", "None"]
CAP_SIZES = {"Default": 0.5, "Narrow": 0.2, "Wide": 0.7, "Wider": 1.0, "None": 0.0}
OUTLINES = ["None", "Black", "Grey", "Group colour"]    # no white: the bar width sets the gaps
POINT_COLOURS = ["Black", "Group colour", "Grey", "White", "Custom"]
POINT_MARKERS = {"Circles": "o", "Squares": "s", "Triangles": "^", "Diamonds": "D", "Triangles down": "v",
                 "Hexagons": "h", "Pentagons": "p", "Plus": "P", "Crosses": "X", "Stars": "*"}
VIOLIN_INNER = ["Quartile lines", "Box", "None"]
_OUTLINE_RGB = {"Black": "black", "Grey": "#808080"}  # "White" (before 1.0): drawn as no outline
ERROR_COLOURS = ["Black", "Group colour"]
XY_MARKERS = list(POINT_MARKERS) + ["Different shapes"]
XY_LINES = ["Solid", "Dashed", "Dotted", "Dash-dot", "Different styles"]
XY_ERROR_STYLES = ["Error bars", "Shaded band", "Bars and band"]
Y2_MARKERS = ["Same as left"] + list(POINT_MARKERS)
Y2_COLORS = ["Spine, ticks and label", "Label only", "Black"]
_LINESTYLES = {"Solid": "-", "Dashed": (0, (5, 2.5)), "Dotted": (0, (1, 1.8)), "Dash-dot": (0, (5, 2, 1, 2))}
LABEL_ANGLES = ["Auto", "Horizontal", "Angled", "Vertical"]
CM = 2.54
DEFAULT_SIZE_CM = 3.81          # ExPlot's 1.5 in plot area

# Palettes and single colours live in palettes.py (built-in, ExPlot 0.8 and your own)
PALETTES = palettes_lib.BUILTIN_PALETTES

FONT_FAMILIES = ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans"]   # fallbacks, in this order
# Usual journal fonts, offered first when installed; every other installed font follows.
COMMON_FONTS = ["Arial", "Helvetica", "Helvetica Neue", "Calibri", "Verdana", "Tahoma", "Segoe UI", "Avenir",
                "Avenir Next", "Gill Sans", "Futura", "Optima", "Lucida Grande", "Trebuchet MS", "Myriad Pro",
                "Source Sans Pro", "Open Sans", "Roboto", "Lato", "Liberation Sans", "DejaVu Sans",
                "Times New Roman", "Georgia", "Palatino", "Cambria", "Garamond", "Liberation Serif",
                "Courier New", "Menlo"]


def available_fonts():
    """(common installed fonts, all other installed fonts), names as matplotlib knows them."""
    from matplotlib import font_manager
    names = {f.name for f in font_manager.fontManager.ttflist if not f.name.startswith(".")}
    common = [f for f in COMMON_FONTS if f in names]
    return common, sorted(names - set(common), key=str.lower)

# Graph styles: axis frame, tick direction, grid
# "ExPlot" is the look of ExPlot 0.8: inward ticks, no minor ticks on linear axes, text at full size.
STYLES = {
    "ExPlot": dict(spines=("left", "bottom"), direction="in", grid=False, offset=0, minor=False, text=1.0),
    "Classic": dict(spines=("left", "bottom"), direction="out", grid=False, offset=0, minor=True, text=0.9),
    "Offset axes": dict(spines=("left", "bottom"), direction="out", grid=False, offset=5, minor=True, text=0.9),
    "Boxed": dict(spines=("left", "bottom", "top", "right"), direction="in", grid=False, offset=0, minor=True,
                  text=0.9),
    "Grid": dict(spines=("left", "bottom"), direction="out", grid=True, offset=0, minor=False, text=0.9),
    "Minimal": dict(spines=("bottom",), direction="out", grid=True, offset=0, minor=False, text=0.9),
}

# Size of the plot area (the axes), in cm.  Labels, legend and colour bar add space around it,
# so graphs of the same size line up in a figure and the axes keep their length.
SIZE_PRESETS = {
    "ExPlot default (3.8 × 3.8 cm)": (3.81, 3.81),
    "Small (3 × 3 cm)": (3.0, 3.0),
    "Medium (5 × 5 cm)": (5.0, 5.0),
    "Wide (7.6 × 3.8 cm)": (7.62, 3.81),
    "Large (8 × 6 cm)": (8.0, 6.0),
    "Slide (12 × 8 cm)": (12.0, 8.0),
}

MARKERS = ["o", "s", "^", "D", "v", "P", "X", "*"]


def load_models():
    """Built-in curve-fitting models ({name: {parameters, formula, description}})."""
    path = Path(__file__).parent / "core" / "models.json"
    with open(path, encoding="utf-8") as f:
        return json.load(f)


@dataclass
class PlotSpec:
    kind: str = "Bar"
    x: str = ""
    y: list = field(default_factory=list)        # one value column, or several (wide data)
    group: str = ""                              # optional grouping column
    replicate: str = ""                          # biological replicate column (SuperPlot)
    error: str = "SD"
    center: str = "Mean"                         # Scatter dot / XY means: mean or median line
    show_points: bool = True
    xy_display: str = "Mean ± error"
    connect_means: bool = False
    log_x: bool = False
    log_y: bool = False
    title: str = ""
    x_label: str = ""
    y_label: str = ""
    # axes
    x_min: float = None
    x_max: float = None
    y_min: float = None
    y_max: float = None
    x_step: float = None
    y_step: float = None
    # appearance
    style: str = "ExPlot"
    palette: str = "Viridis"                     # groups (ExPlot 0.8 default)
    palette_start: int = 1                       # the palette colour of the first group
    single_color: str = "Black"                  # no groups: one colour, or palettes_lib.PER_CATEGORY
    colors: dict = field(default_factory=dict)   # {group: "#rrggbb"} overrides
    bar_style: str = "Filled"
    point_size: float = 5.0
    line_width: float = 1.0
    font: str = "Arial"
    font_size: float = 10.0
    legend: str = "Top"
    label_angle: str = "Auto"                    # category labels on the X axis
    horizontal: bool = False                     # bar / box / violin / scatter dot lying on their side
    y_break: bool = False                        # leave out the Y range break_from … break_to
    break_gap: float = 5.0                       # height of the gap, % of the axis
    break_upper: float = 0.0                     # share of the axis above the break, % (0: in proportion)
    break_marks: str = "Connected"               # marks on the axis line at the gap (BREAK_MARKS)
    x_log_base: str = "10"                       # LOG_BASES
    y_log_base: str = "10"
    grid: str = "As style"                       # GRIDS
    frame: str = "As style"                      # FRAMES
    tick_dir: str = "As style"                   # TICK_DIRS
    tick_len: float = 4.0                        # major tick length, pt
    minor_len: float = 2.0                       # minor tick length, pt
    cat_ticks: str = "As graph type"             # ticks on the category axis (CAT_TICKS)
    x_minor: int = -1                            # minor ticks between major ticks (-1: as the style)
    y_minor: int = -1
    x_numbers: str = "Auto"                      # tick label format (NUMBER_FORMATS)
    y_numbers: str = "Auto"
    x_decimals: int = -1                         # decimals of the tick labels (-1: as needed)
    y_decimals: int = -1
    x_marks: list = field(default_factory=list)  # custom marks [[position, label, line], ...]
    y_marks: list = field(default_factory=list)
    break_from: float = None
    break_to: float = None
    categories: dict = field(default_factory=dict)   # {"x"|"group": {"order", "hidden", "rename"}}
    error_up: bool = True                        # bar graphs: error bars upward only (ExPlot default)
    error_colour: str = "Black"
    cap_size: str = "Default"
    bar_width: float = 1.0                       # × the default width (1.0: ExPlot spacing)
    outline: str = "None"                        # bar outline
    point_colour: str = "Black"                  # points on bar / box / violin graphs
    point_custom: str = "#000000"                # colour when point_colour is "Custom"
    point_marker: str = "Circles"                # POINT_MARKERS
    violin_inner: str = "Quartile lines"         # VIOLIN_INNER
    point_alpha: float = 0.55
    jitter: float = 1.0                          # × the default spread of the points
    xy_markers: str = "Circles"
    xy_hollow: bool = False                      # open symbols (white inside, coloured edge)
    xy_alpha: float = 0.9                        # XY "All points": opacity of the points
    xy_jitter: float = 0.0                       # XY "All points": sideways spread, share of the gap between X values
    xy_line: str = "Solid"                       # style of connecting lines (XY_LINES)
    xy_line_black: bool = False
    xy_error_style: str = "Error bars"           # XY mean ± error: bars, a shaded band, or both
    y2_series: list = field(default_factory=list)  # series on the right axis (empty: the last one)
    y2_label: str = ""
    y2_min: float = None
    y2_max: float = None
    y2_step: float = None
    y2_minor: int = -1
    y2_log: bool = False
    y2_marker: str = "Squares"                   # Y2_MARKERS
    y2_color: str = "Spine, ticks and label"     # Y2_COLORS: axis coloured like its series
    star_scale: float = 1.2                      # stars / ns relative to the font size (ExPlot 0.8: 12 pt at 10 pt)
    bracket_spacing: str = "Compact"             # BRACKET_SPACING: how close to the data and to each other
    error_col: str = ""                          # XY: column with precomputed SD / SEM per row
    hide_x: bool = False                         # figure panels: X axis title and tick labels left out
    hide_y: bool = False                         # (a neighbour in the figure shows the same axis)
    error_cols: dict = field(default_factory=dict)  # several Y columns: {Y column: its error column}
    tol_x_min: float = None                      # tolerance band only over this X range (and its mean)
    tol_x_max: float = None
    tol_mean_text: bool = False                  # write the mean next to the mean line
    # shaded ranges and tolerance band
    y_band: bool = False
    y_band_min: float = None
    y_band_max: float = None
    x_band: bool = False
    x_band_min: float = None
    x_band_max: float = None
    y_band_colour: str = "#808080"
    x_band_colour: str = "#808080"
    band_alpha: float = 15.0                     # opacity of the shaded ranges, %
    tol_band: bool = False                       # band around the mean of all Y values
    tol_mode: str = "± % of mean"
    tol_value: float = 10.0
    tol_mean_line: bool = True
    # heatmap extras
    heat_min: float = None
    heat_max: float = None
    heat_fmt: str = "Auto"
    heat_invert: bool = False
    heat_agg: str = "Mean"                       # HEAT_AGGS: summary of each cell (Mean per X and group)
    heat_annot_size: float = 0.0                 # pt for the numbers in the cells (0: automatic)
    heat_cbar_width: int = 5                     # colour bar width, % of the plot width
    # contingency tables
    cont_display: str = "Stacked %"
    cont_values: bool = True
    cont_compare: str = "Overall test only"
    cont_expected: str = ""
    cont_show_p: bool = True
    # survival
    surv_percent: bool = True
    surv_censor: bool = True
    surv_ci: bool = False
    surv_risk: bool = True
    surv_median: bool = False
    surv_test: str = "Log-rank (Mantel-Cox)"
    surv_show_p: bool = True
    # estimation
    est_effect: str = "Mean difference"
    est_style: str = "Cumming (differences below)"
    est_level: float = 95.0
    est_paired: bool = False
    est_resamples: int = 5000
    legend_cols: int = 0                         # 0 = automatic
    legend_pos: tuple = None                     # LEGEND_DRAGGED: lower-left corner, in plot-area fractions
    width: float = 1.5                           # plot area (axes), inches
    height: float = 1.5
    # histogram
    bins: int = 0                                # 0 = automatic (Freedman-Diaconis)
    hist_norm: str = "Count"
    hist_style: str = "Bars"
    cumulative: bool = False
    hist_stacked: bool = False                   # several groups stacked on top of each other
    hist_alpha: int = 0                          # opacity of filled bars, % (0: automatic)
    # heatmap
    heat_mode: str = "Mean per X and group"
    heat_cmap: str = "viridis"
    heat_scale: str = "None"
    heat_annotate: bool = True
    heat_cluster: bool = False
    # data processing (before plotting, statistics and fitting)
    y_transform: str = "None"
    normalize: str = "None"
    norm_ref: object = None                      # [column, level] of the control
    norm_per_replicate: bool = True
    # statistics (categorical plots)
    stats: bool = False
    show_ns: bool = False
    stars_above: bool = False                    # vs-control results as stars above each group
    stats_settings: dict = field(default_factory=dict)
    # curve fitting (XY plots): None or curvefit.FitOptions
    fit: object = None


@dataclass
class RenderResult:
    size: tuple = (0.0, 0.0)      # figure size in inches
    anchor: tuple = (0.0, 0.0)    # lower-left corner of the plot area in the figure, inches
    stats: object = None          # core.stats.StatsResult
    fit_text: str = ""
    fit_report: object = None     # curvefit.FitReport
    groups: list = field(default_factory=list)   # names that get a colour (for the colour editor)
    grouped: bool = True          # False: graph without groups (single colour)
    analysis: str = ""            # text results of histogram / heatmap / dual-axis graphs
    rerun: object = None          # rerun(changes) -> StatsResult: the same analysis with changed settings
    notes: list = field(default_factory=list)
    axes: dict = field(default_factory=dict)      # {"x"|"y": {"lim", "log", "label", "step"}}: numeric axes


# ----------------------------------------------------------------------------
# Data
# ----------------------------------------------------------------------------

ERR = "__error__"     # long-data column with the precomputed error of each point


def long_data(df, spec):
    """Data in long form: (frame, x column, value column, hue column or None)."""
    errs = {spec.error_col, *spec.error_cols.values()} - {""}
    ys = [c for c in spec.y if c in df.columns and (c not in errs or len(spec.y) == 1)]   # errors are not values
    if not spec.x or spec.x not in df.columns or not ys:
        raise ValueError("Choose an X column and at least one Y column.")
    if len(ys) > 1:
        keep = [spec.x] + ([spec.group] if spec.group and spec.group in df.columns else [])
        value, hue = "Value", "Series"
        while value in df.columns:   # avoid clashing with existing column names
            value += " "
        while hue in df.columns:
            hue += " "
        data = df[keep + ys].melt(id_vars=keep, value_vars=ys, var_name=hue, value_name=value)
        errs = {y: spec.error_cols.get(y) for y in ys if spec.error_cols.get(y) in df.columns}
        if errs:     # each Y column with its own error column, in the same (melted) row order
            data[ERR] = np.concatenate([pd.to_numeric(df[errs[y]], errors="coerce").to_numpy(float)
                                        if y in errs else np.full(len(df), np.nan) for y in ys])
    else:
        value = ys[0]
        hue = spec.group if spec.group and spec.group in df.columns and spec.group not in (spec.x, value) else None
        extra = [c for c in (spec.replicate, spec.error_col) if c and c in df.columns and c not in (spec.x, value, hue)]
        data = df[[c for c in dict.fromkeys([spec.x, value] + ([hue] if hue else []) + extra)]].copy()
        if spec.error_col and spec.error_col in df.columns:
            data[ERR] = pd.to_numeric(df[spec.error_col], errors="coerce")
    data[value] = pd.to_numeric(data[value], errors="coerce")
    data = data[data[spec.x].notna()]
    if hue:
        data = data[data[hue].notna()]
    return data, spec.x, value, hue


def left_out(df, spec, data, value, hue):
    """Notes on values the graph and the statistics leave out: text in a number column, infinities, rows
    without a category or group, and values a log axis cannot show."""
    notes = []
    errs = {spec.error_col, *spec.error_cols.values()} - {""}
    ys = [c for c in spec.y if c in df.columns and (c not in errs or len(spec.y) == 1)]
    texts, n_text, n_inf = [], 0, 0
    for c in ys:
        raw = df[c]
        num = pd.to_numeric(raw, errors="coerce")
        bad = num.isna() & raw.notna() & (raw.astype(str).str.strip() != "")
        n_text += int(bad.sum())
        texts += [str(x) for x in raw[bad].unique()[:4]]
        n_inf += int(np.isinf(num.to_numpy(float)).sum())
    if n_text:
        shown = ", ".join(f"'{x}'" for x in list(dict.fromkeys(texts))[:4])
        notes.append(f"{n_text} cell{'s' if n_text != 1 else ''} in the value column{'s' if len(ys) > 1 else ''} "
                     f"{'are' if n_text != 1 else 'is'} not a number ({shown}) and {'are' if n_text != 1 else 'is'} "
                     "left out of the graph and the statistics.")
    if n_inf:
        notes.append(f"{n_inf} infinite value{'s are' if n_inf != 1 else ' is'} left out of the graph and the "
                     "statistics.")
    keys = [k for k in (spec.x, hue if hue and hue in df.columns else None) if k and k in df.columns]
    if keys and len(ys) == 1:
        has_value = pd.to_numeric(df[ys[0]], errors="coerce").notna()
        no_label = df[keys].isna().any(axis=1) & has_value
        if no_label.any():
            k = int(no_label.sum())
            notes.append(f"{k} value{'s have' if k != 1 else ' has'} no {' or '.join(repr(c) for c in keys)} "
                         "and " + ("are" if k != 1 else "is") + " left out.")
    if spec.log_y and spec.kind in CATEGORICAL + ("XY", "XY two Y axes"):
        v = pd.to_numeric(data[value], errors="coerce").to_numpy(float)
        k = int((v[np.isfinite(v)] <= 0).sum())
        if k:
            notes.append(f"{k} value{'s' if k != 1 else ''} ≤ 0 cannot be shown on the logarithmic Y axis; "
                         "means, error bars and statistics still include "
                         + ("them." if k != 1 else "it."))
    return notes


def bounds(v, kind, center="Mean"):
    """(centre, low, high) of values ``v`` for the error kind; low = high = centre without error."""
    v = np.asarray(v, float)
    v = v[np.isfinite(v)]
    if not len(v):
        return np.nan, np.nan, np.nan
    c = float(np.median(v) if center == "Median" else np.mean(v))
    if kind == "None" or len(v) < 2:
        return c, c, c
    if kind == "Range":
        return c, float(v.min()), float(v.max())
    if kind == "IQR":
        q1, q3 = np.percentile(v, [25, 75])
        return c, float(q1), float(q3)
    sd = float(np.std(v, ddof=1))
    half = {"SD": sd, "SEM": sd / math.sqrt(len(v)),
            "95% CI": sstats.t.ppf(0.975, len(v) - 1) * sd / math.sqrt(len(v))}.get(kind, 0.0)
    return c, c - half, c + half


def error_label(spec):
    """Text for the figure legend / methods: what the bars and error bars show."""
    center = "median" if spec.center == "Median" and spec.kind in ("Scatter dot", "XY") else "mean"
    if spec.kind in ("Box", "Violin"):
        return ""
    return f"{center} ± {spec.error}" if spec.error != "None" else center


# ----------------------------------------------------------------------------
# Style
# ----------------------------------------------------------------------------

GRIDS = ["As style", "None", "Horizontal lines", "Vertical lines", "Both"]
FRAMES = ["As style", "Left and bottom", "Box"]
TICK_DIRS = ["As style", "Out", "In", "Across"]
# tick labels: "Common factor" writes 1, 2, 3 at the ticks and ×10⁵ once at the end of the axis
NUMBER_FORMATS = ["Auto", "Plain", "Thousands separator", "Scientific", "Power of 10", "Common factor"]
CAT_TICKS = ["As graph type", "Show", "Hide"]
LOG_BASES = ["10", "2", "e"]


def style_of(spec):
    """The style preset with the user's frame and grid choices applied."""
    s = dict(STYLES.get(spec.style, STYLES["Classic"]))
    if spec.frame == "Box":
        s["spines"] = ("left", "bottom", "top", "right")
    elif spec.frame == "Left and bottom":
        s["spines"] = ("left", "bottom")
    if spec.tick_dir in ("Out", "In", "Across"):
        s["direction"] = {"Out": "out", "In": "in", "Across": "inout"}[spec.tick_dir]
    return s


def _log_base(spec, axis_name):
    b = spec.y_log_base if axis_name == ("x" if _value_axis_is_x(spec) else "y") else spec.x_log_base
    return np.e if b == "e" else float(b or 10)


def _style(ax, spec):
    s = style_of(spec)
    lw = spec.line_width
    for side in ("left", "bottom", "top", "right"):
        ax.spines[side].set_visible(side in s["spines"])
        ax.spines[side].set_linewidth(lw)
        if s["offset"] and side in ("left", "bottom"):
            ax.spines[side].set_position(("outward", s["offset"]))
    ax.tick_params(direction=s["direction"], width=lw, length=spec.tick_len, labelsize=spec.font_size * s["text"],
                   color="black", top=s["direction"] == "in" and "top" in s["spines"],
                   right=s["direction"] == "in" and "right" in s["spines"])
    ax.tick_params(which="minor", direction=s["direction"], width=lw * (1.0 if spec.style == "ExPlot" else 0.8),
                   length=spec.minor_len)
    from matplotlib.ticker import LogFormatterSciNotation, LogLocator, NullLocator
    for axis, name in ((ax.xaxis, "x"), (ax.yaxis, "y")):
        if axis.get_scale() == "log":       # a label at every power of the base
            base = _log_base(spec, name)
            if base != 10:
                lim = (ax.get_xlim if name == "x" else ax.get_ylim)()
                (ax.set_xscale if name == "x" else ax.set_yscale)("log", base=base)
                (ax.set_xlim if name == "x" else ax.set_ylim)(lim)
                axis.set_major_locator(LogLocator(base=base, numticks=99))
                axis.set_major_formatter(LogFormatterSciNotation(base=base))
                if base == 2:
                    axis.set_minor_locator(NullLocator())
                else:
                    axis.set_minor_locator(LogLocator(base=base, subs=(2.0,), numticks=99))
            else:
                axis.set_major_locator(LogLocator(base=10, numticks=99))
                axis.set_minor_locator(LogLocator(base=10, subs=np.arange(2, 10), numticks=99))
    if not s["minor"]:
        from matplotlib.ticker import NullLocator
        for axis, log in ((ax.xaxis, spec.log_x), (ax.yaxis, spec.log_y)):
            if not log and axis.get_scale() == "linear":
                axis.set_minor_locator(NullLocator())
    _minor_ticks(ax, spec)
    _number_format(ax, spec)
    cat_axis = "y" if spec.horizontal else "x"
    if spec.cat_ticks == "Hide" or (spec.cat_ticks == "As graph type" and spec.kind in ("Bar", "Contingency")):
        if spec.kind in CATEGORICAL + ("Contingency",):    # ExPlot: no ticks under the bars
            ax.tick_params(axis=cat_axis, which="both", length=0)
    if "left" not in s["spines"]:
        ax.tick_params(axis="y", length=0)
    grid = {"Horizontal lines": "y", "Vertical lines": "x", "Both": "both", "None": None}.get(
        spec.grid, ("both" if spec.kind == "XY" else ("x" if spec.horizontal else "y")) if s["grid"] else None)
    if grid:
        ax.grid(True, axis=grid, color="#d9d9d9", linewidth=0.6, zorder=0)
        ax.set_axisbelow(True)
    ax.xaxis.label.set_size(spec.font_size)
    ax.yaxis.label.set_size(spec.font_size)
    if spec.title:
        ax.set_title(spec.title, fontsize=spec.font_size * 1.1, fontweight="bold", pad=10)


def _value_axis_is_x(spec):
    return spec.horizontal and spec.kind in CATEGORICAL


def _name_fonts(ax, spec):
    """Italic / bold names of the categories (on their axis) and of the groups (in the legend)."""
    ax = _real(ax)
    cats = spec.categories or {}
    x_cfg, g_cfg = cats.get("x") or {}, cats.get("group") or {}

    def apply(texts, cfg):
        for t in texts:
            if cfg.get("italic"):
                t.set_fontstyle("italic")
            if cfg.get("bold"):
                t.set_fontweight("bold")
    if spec.kind in CATEGORICAL + ("Contingency", "Estimation"):
        apply(ax.get_yticklabels() if spec.horizontal else ax.get_xticklabels(), x_cfg)
    for a in ax.figure.axes:
        leg = a.get_legend()
        if leg is not None:
            apply(leg.get_texts(), g_cfg)


def _decimals_needed(locs):
    """Fewest decimals that write every tick differently (0.5, 1.0, 1.5 -> 1)."""
    locs = [v for v in locs if np.isfinite(v)]
    for d in range(0, 7):
        if len({round(v, d) for v in locs}) == len(locs) and all(abs(round(v, d) - v) < 1e-9 * max(1, abs(v))
                                                                 for v in locs):
            return d
    return 6


def _sci(v, d=None, short=True):
    """1.5×10⁵ (and 10⁵ for a power of ten) in mathtext; d decimals of the mantissa (None: as needed)."""
    if v == 0:
        return "0"
    e = int(np.floor(np.log10(abs(v)) + 1e-12))
    m = v / 10 ** e
    if short and abs(abs(m) - 1) < 1e-9:
        return f"${'-' if m < 0 else ''}10^{{{e}}}$"
    mant = f"{m:.{d}f}" if d is not None else f"{m:.6g}"
    return f"${mant}\\times10^{{{e}}}$"


def number_formatter(fmt, decimals=-1, log=False):
    """A matplotlib formatter for one of NUMBER_FORMATS (None: leave matplotlib's own)."""
    from matplotlib.ticker import Formatter, ScalarFormatter
    if fmt in (None, "", "Auto") and decimals < 0:
        return None
    if fmt == "Common factor" and not log:
        class _Factor(ScalarFormatter):
            def _set_format(self):
                super()._set_format()
                if decimals >= 0:
                    self.format = f"$\\mathdefault{{%1.{decimals}f}}$"
        f = _Factor(useMathText=True)
        f.set_powerlimits((0, 0))
        f.set_useOffset(False)
        return f

    class _Fmt(Formatter):
        def set_locs(self, locs):
            self.locs = list(locs)

        def __call__(self, v, pos=None):
            locs = getattr(self, "locs", None) or [v]
            if fmt in ("Scientific", "Power of 10"):
                if fmt == "Power of 10" and v > 0 and abs(np.log10(v) - round(np.log10(v))) < 1e-9:
                    return _sci(v)
                d = decimals if decimals >= 0 else _decimals_needed(
                    [x / 10 ** np.floor(np.log10(abs(x))) for x in locs if x])
                return _sci(v, d, short=fmt == "Power of 10")
            d = decimals if decimals >= 0 else _decimals_needed(locs)
            if fmt == "Thousands separator":
                return f"{v:,.{d}f}"
            if log and fmt in ("Auto", "Common factor") and decimals < 0:
                return f"{v:g}"
            return f"{v:.{d}f}"
    return _Fmt()


def _number_format(ax, spec):
    """User number format of the tick labels of the value and X axes (not of category axes)."""
    vx = _value_axis_is_x(spec)
    numeric_x = spec.kind in ("XY", "XY two Y axes", "Histogram", "Survival") or vx
    for axis, fmt, dec, use in ((ax.xaxis, spec.y_numbers if vx else spec.x_numbers,
                                 spec.y_decimals if vx else spec.x_decimals, numeric_x),
                                (ax.yaxis, spec.x_numbers if vx else spec.y_numbers,
                                 spec.x_decimals if vx else spec.y_decimals, not vx and spec.kind != "Heatmap")):
        if not use:
            continue
        f = number_formatter(fmt, dec if dec is not None else -1, axis.get_scale() == "log")
        if f is not None:
            axis.set_major_formatter(f)
            axis.offsetText.set_fontsize(spec.font_size * style_of(spec)["text"])


def _minor_ticks(ax, spec):
    """User number of minor ticks between the major ticks (linear axes that show numbers)."""
    from matplotlib.ticker import AutoMinorLocator, NullLocator
    numeric_x = spec.kind in ("XY", "XY two Y axes", "Histogram", "Survival") or _value_axis_is_x(spec)
    vx = _value_axis_is_x(spec)
    for axis, n, use in ((ax.xaxis, spec.y_minor if vx else spec.x_minor, numeric_x),
                         (ax.yaxis, spec.x_minor if vx else spec.y_minor, not vx and spec.kind != "Heatmap")):
        if n is None or n < 0 or not use or axis.get_scale() != "linear":
            continue
        if axis is ax.yaxis and spec.y_break:
            continue
        axis.set_minor_locator(NullLocator() if n == 0 else AutoMinorLocator(int(n) + 1))


MARK_LINES = ["Dashed", "Solid", "Dotted", "Dash-dot"]
_MARK_DASH = {"Dashed": (0, (4, 3)), "Solid": "-", "Dotted": (0, (1, 2)), "Dash-dot": (0, (4, 2, 1, 2))}


@dataclass
class Mark:
    pos: float
    label: str = ""
    line: bool = False
    style: str = "Dashed"        # MARK_LINES
    width: float = 0.0           # pt; 0: as the axis lines (Style › Line width)
    colour: str = "#000000"      # as the ticks


def parse_marks(rows):
    """[[position, label, line, style, width, colour], ...] -> Marks; rows without a valid position are
    left out. Rows of older projects have only the first three entries."""
    out = []
    for r in rows or []:
        try:
            pos = float(str(r[0]).replace(",", "."))
        except (TypeError, ValueError, IndexError):
            continue
        m = Mark(pos, str(r[1]) if len(r) > 1 and r[1] is not None else "", bool(r[2]) if len(r) > 2 else False)
        if len(r) > 3 and r[3] in _MARK_DASH:
            m.style = r[3]
        if len(r) > 4:
            try:
                m.width = max(0.0, float(r[4]))
            except (TypeError, ValueError):
                pass
        if len(r) > 5 and r[5]:
            m.colour = str(r[5])
        out.append(m)
    return out


def _custom_marks(ax, spec):
    """Extra ticks at chosen values, labelled with their own text (blank: the number), optionally with a
    dashed line across the plot.  They join the normal ticks, so the axis title keeps clear of them."""
    from matplotlib.ticker import FixedLocator, FuncFormatter
    vx = _value_axis_is_x(spec)
    for which, rows in (("x", spec.x_marks), ("y", spec.y_marks)):
        marks = parse_marks(rows)
        if not marks:
            continue
        on_x = (which == "x") != vx          # the screen axis the marks go on
        if on_x and spec.kind in CATEGORICAL and not vx:
            continue                         # categories: no numeric X axis
        axis = ax.xaxis if on_x else ax.yaxis
        lo, hi = sorted(ax.get_xlim() if on_x else ax.get_ylim())
        eps = 1e-9 * ((hi - lo) or 1)
        locs = [t for t in axis.get_majorticklocs() if lo - eps <= t <= hi + eps]
        old = axis.get_major_formatter()
        old.set_locs(locs)
        labels = {t: old(t, i) for i, t in enumerate(locs)}
        own = set()
        for k, m in enumerate(marks):
            p, lab, line = m.pos, m.label, m.line
            if not lo - eps <= p <= hi + eps:
                continue
            near = (0.12 if on_x else 0.07) * (hi - lo)       # automatic labels that would collide
            for t in [t for t in labels if abs(t - p) < near and t not in own]:
                del labels[t]
            labels[p] = safe(lab) if lab else f"{p:g}"
            own.add(p)
            if line:                 # as the ticks: their width and colour, dashed unless chosen otherwise
                ln = (ax.axvline if on_x else ax.axhline)(p, color=m.colour, linewidth=m.width or spec.line_width,
                                                          linestyle=_MARK_DASH[m.style], zorder=1)
                ln.set_gid(f"explot:mark_{which}_{k}")     # a click opens this mark
        pos = sorted(labels)
        axis.set_major_locator(FixedLocator(pos))
        axis.set_major_formatter(FuncFormatter(
            lambda v, i=None, labels=labels, eps=eps: next((l for t, l in labels.items() if abs(t - v) <= eps), "")))


def _axes(ax, spec, xy):
    """User axis range and tick spacing (blank fields = automatic)."""
    lo, hi = ax.get_ylim()
    ax.set_ylim(spec.y_min if spec.y_min is not None else lo, spec.y_max if spec.y_max is not None else hi)
    if spec.y_step and not spec.log_y:
        ax.yaxis.set_major_locator(MultipleLocator(spec.y_step))
    if xy:
        lo, hi = ax.get_xlim()
        ax.set_xlim(spec.x_min if spec.x_min is not None else lo, spec.x_max if spec.x_max is not None else hi)
        if spec.x_step and not spec.log_x:
            ax.xaxis.set_major_locator(MultipleLocator(spec.x_step))


def _colour_slots(spec, names):
    """Palette position of each name.  A hidden category or group keeps its position (GraphPad does the
    same), so hiding one does not change the colours of the others; names the saved order does not know
    (or no saved order): one after the other."""
    names = [str(n) for n in names]
    for key in ("group", "x"):
        cfg = spec.categories.get(key) or {}
        order = cfg.get("order") or []
        if not cfg.get("hidden") or not order:
            continue
        rename = renames(cfg)
        slot = {rename.get(str(o), str(o)): i for i, o in enumerate(order)}
        if all(n in slot for n in names):
            return [slot[n] for n in names]
    return list(range(len(names)))


def group_colors(spec, names, grouped=True):
    """Colour of every name: its own colour if set, else the palette (groups) or the single colour.
    ``palette_start``: the palette colour the first group gets (the ◀ ▶ buttons)."""
    if grouped or spec.single_color == palettes_lib.PER_CATEGORY:
        base = palettes_lib.palette(spec.palette)
        shift = max(int(spec.palette_start or 1) - 1, 0)
        slots = _colour_slots(spec, names)
    else:
        base, shift, slots = [palettes_lib.color(spec.single_color)], 0, [0] * len(names)
    return [spec.colors.get(str(n), base[(i + shift) % len(base)]) for i, n in zip(slots, names)]


def _text_scale(spec):
    return STYLES.get(spec.style, STYLES["ExPlot"])["text"]


def _legend(ax, spec, handles, labels, title, **kw):
    """Legends sit outside the plot area (except "Inside"): they add space, the plot keeps its size."""
    if spec.legend == "None" or not handles:
        return
    ax = _real(ax)
    size = spec.font_size * (1.0 if spec.style == "ExPlot" else 0.85)
    common = dict(frameon=False, fontsize=size, title=title, title_fontsize=size)
    pos = spec.legend
    cols = int(spec.legend_cols) if spec.legend_cols else None
    if pos in ("Top", "Bottom"):       # ExPlot: one row above the plot, no title
        common["title"] = None
        kw.setdefault("handlelength", 2.0)
        if pos == "Top":
            anchor, loc = (0.5, 1.04), "lower center"
        else:   # below the axis title: placed after the layout is known, see fit_plot_area
            anchor, loc = (0.5, -0.35), "upper center"
        leg = ax.legend(handles, labels, loc=loc, bbox_to_anchor=anchor, ncol=cols or min(len(labels), 4),
                        borderaxespad=0, columnspacing=1.2, **common, **kw)
        leg._explot_bottom = pos == "Bottom"
        leg._explot_top = pos == "Top"
    elif pos == LEGEND_DRAGGED and spec.legend_pos:      # dragged with the mouse: looks like "Top"
        common["title"] = None
        kw.setdefault("handlelength", 2.0)
        ax.legend(handles, labels, loc="lower left", bbox_to_anchor=tuple(spec.legend_pos), ncol=cols or 1,
                  borderaxespad=0, **common, **kw)
    elif pos == "Right":
        ax.legend(handles, labels, loc="upper left", bbox_to_anchor=(1.0, 1.0), ncol=cols or 1, **common, **kw)
    else:
        loc = {"Inside": "best", "Inside (best)": "best", LEGEND_DRAGGED: "best"}.get(pos, pos.lower())
        ax.legend(handles, labels, loc=loc, ncol=cols or 1, **common, **kw)


def _hue_offsets(n, width=0.8):
    """x offsets of the hue groups within a category, as seaborn dodges them."""
    if n <= 1:
        return [0.0]
    return [-width / 2 + width * (j + 0.5) / n for j in range(n)]


def _cells(data, x, value, hue, order, hue_order):
    """(x position, category, group, values) for every bar / box."""
    offsets = _hue_offsets(len(hue_order)) if hue else [0.0]
    for i, cat in enumerate(order):
        for j, h in enumerate(hue_order if hue else [None]):
            sel = data[data[x] == cat] if h is None else data[(data[x] == cat) & (data[hue] == h)]
            yield round(i + offsets[j], 6), cat, h, sel[value].dropna().to_numpy(float)


# ----------------------------------------------------------------------------
# Category order, hiding and renaming
# ----------------------------------------------------------------------------

def _shown_groups(data, value, hue, spec):
    """Groups (series) of XY, two-axis and histogram graphs: hidden ones left out, renamed, in the user's
    order (a categorical column, which the drawing follows)."""
    cfg = spec.categories.get("group")
    if not cfg:
        return data
    data = apply_categories(data, hue, cfg)
    if data[value].notna().sum() == 0:
        raise ValueError("All groups are hidden (Format › Data › Categories).")
    levels = ordered(st._level_order(data[hue]), cfg)
    data = data.copy()
    data[hue] = pd.Categorical(data[hue], categories=levels)
    return data


def renames(cfg):
    """{original: new name} of the renamed categories; \\n typed in a name starts a new line."""
    return {str(k): newlines(str(v)) for k, v in ((cfg or {}).get("rename") or {}).items()
            if str(v).strip()}


def apply_categories(data, col, cfg):
    """Leave out hidden categories and rename the others (keys are str(original value))."""
    if not cfg or not col or col not in data.columns:
        return data
    hidden = set(map(str, cfg.get("hidden", [])))
    rename = renames(cfg)
    if hidden:
        data = data[~data[col].map(str).isin(hidden)]
    if rename:
        data = data.copy()
        data[col] = data[col].map(lambda v: rename.get(str(v), v))
    return data


def ordered(levels, cfg):
    """Levels in the user's order (unknown levels keep their place at the end)."""
    if not cfg or not cfg.get("order"):
        return levels
    rename = renames(cfg)
    pos = {rename.get(str(o), str(o)): i for i, o in enumerate(cfg["order"])}
    return sorted(levels, key=lambda lv: pos.get(str(lv), len(pos)))


# ----------------------------------------------------------------------------
# Horizontal graphs: my own drawing code is written for vertical graphs; this adapter swaps
# X and Y so the same code draws error bars, means, brackets and stars on horizontal graphs.
# ----------------------------------------------------------------------------

class Swapped:
    _AXIS = {"x": "y", "y": "x", "both": "both"}

    def __init__(self, ax):
        self._ax = ax

    def __getattr__(self, name):
        return getattr(self._ax, name)

    @property
    def xaxis(self):
        return self._ax.yaxis

    @property
    def yaxis(self):
        return self._ax.xaxis

    def plot(self, xs, ys, *a, **kw):
        return self._ax.plot(ys, xs, *a, **kw)

    def scatter(self, xs, ys, *a, **kw):
        return self._ax.scatter(ys, xs, *a, **kw)

    def hlines(self, y, xmin, xmax, **kw):
        return self._ax.vlines(y, xmin, xmax, **kw)

    def vlines(self, x, ymin, ymax, **kw):
        return self._ax.hlines(x, ymin, ymax, **kw)

    def errorbar(self, x, y, yerr=None, **kw):
        return self._ax.errorbar(y, x, xerr=yerr, **kw)

    def text(self, x, y, s, ha="center", va="bottom", **kw):
        return self._ax.text(y, x, s, ha={"bottom": "left", "top": "right"}.get(va, "center"), va="center",
                             rotation=270 if s.strip("*") == "" else 0, **kw)

    def get_ylim(self):
        return self._ax.get_xlim()

    def set_ylim(self, bottom=None, top=None):
        if isinstance(bottom, (tuple, list)):
            bottom, top = bottom
        return self._ax.set_xlim(left=bottom, right=top)

    def get_xlim(self):
        hi, lo = self._ax.get_ylim()     # categories run from the top down
        return lo, hi

    def set_xlim(self, left=None, right=None):
        return self._ax.set_ylim(right, left)

    def set_xticks(self, *a, **kw):
        return self._ax.set_yticks(*a, **kw)

    def set_yscale(self, *a, **kw):
        return self._ax.set_xscale(*a, **kw)

    def set_xlabel(self, *a, **kw):
        return self._ax.set_ylabel(*a, **kw)

    def set_ylabel(self, *a, **kw):
        return self._ax.set_xlabel(*a, **kw)

    def get_xticklabels(self):
        return self._ax.get_yticklabels()

    def tick_params(self, axis="both", **kw):
        return self._ax.tick_params(axis=self._AXIS[axis], **kw)


def _real(ax):
    return ax._ax if isinstance(ax, Swapped) else ax


# ----------------------------------------------------------------------------
# Categorical plots
# ----------------------------------------------------------------------------

GROUP_BAR_FILL = 0.85      # grouped bars fill 85 % of their share: ExPlot 0.8's look (0.75 + an edge
MIN_BAR_GAP_PT = 1.5       # in the bar colour), and never closer than 1.5 pt, so they never touch


def inside_edges(patches):
    """Draw the edges of bars inside them, as Prism does: the outer edge of a bar stays exactly at its
    value and width whatever the line width (a centred edge adds half a line width on every side).
    The edge is clipped to the bar and drawn twice as wide, so it keeps its visible thickness."""
    for p in patches:
        lw = p.get_linewidth()
        if lw and p.get_edgecolor()[3] > 0:
            p.set_linewidth(2 * lw)
            p.set_clip_path(p)


def _legend_patch(spec, colour):
    """Legend swatch drawn like the bars / boxes / violins themselves."""
    from matplotlib.patches import Patch
    from matplotlib.colors import to_rgb
    c = to_rgb(colour)
    lw = spec.line_width
    if spec.kind == "Bar":
        if spec.bar_style == "Hollow":
            return Patch(facecolor="white", edgecolor=c, linewidth=lw * 1.6)
        if spec.bar_style != "Filled":
            return Patch(facecolor=(*c, 0.35), edgecolor=c, linewidth=lw * 1.4)
        edge = c if spec.outline == "Group colour" else _OUTLINE_RGB.get(spec.outline)
        return Patch(facecolor=c, edgecolor=edge or "none", linewidth=lw if edge else 0)
    if spec.bar_style == "Hollow":           # box / violin drawn as lines
        return Patch(facecolor="none", edgecolor=c, linewidth=lw * 1.4)
    return Patch(facecolor=c, edgecolor="black", linewidth=lw)


def _categorical(ax, data, x, value, hue, spec, order, hue_order):
    n_hue = len(hue_order) if hue else 1
    names = hue_order if hue else order
    colors = group_colors(spec, names, grouped=bool(hue))
    pal = dict(zip(names, colors))
    common = dict(data=data, x=x, y=value, hue=hue if hue else x, order=order, hue_order=names,
                  palette=pal, ax=_real(ax), legend=False)
    if spec.horizontal:
        common.update(x=value, y=x, orient="h")
    kind, lw = spec.kind, spec.line_width
    width = 0.7 if not hue else 0.8

    if kind == "Bar":
        # ExPlot 0.8 spacing: single bars fill 80 % of a category; grouped bars share 80 % and each
        # fills 75 % of its share, so the bars of a group have a small gap (100 % = this spacing)
        fill = spec.bar_width * (GROUP_BAR_FILL if hue else 1.0)
        if hue and n_hue > 1:     # keep a visible gap however small the plot or many the groups
            slot_pt = _value_length_pt(replace(spec, horizontal=not spec.horizontal)) / max(len(order), 1) \
                * 0.8 / n_hue
            fill = min(fill, max(0.3, 1 - MIN_BAR_GAP_PT / max(slot_pt, 1e-6)))
        bar_w = (0.8 if not hue else 0.8 / n_hue) * fill     # one bar, in category units
        # with technical replicates the bar is the mean of the replicate means, as the test compares
        sns.barplot(**{**common, "data": _summary(data)}, errorbar=None, edgecolor=_OUTLINE_RGB.get(spec.outline, "none"),
                    linewidth=lw if spec.outline in _OUTLINE_RGB else 0, width=0.8,
                    estimator="median" if spec.center == "Median" else "mean")
        for patch in _real(ax).patches:
            if spec.outline == "Group colour":
                patch.set_edgecolor(patch.get_facecolor()[:3])
                patch.set_linewidth(lw)
            if fill != 1.0:                       # narrower / wider around the same centre
                if spec.horizontal:
                    c, h = patch.get_y() + patch.get_height() / 2, patch.get_height() * fill
                    patch.set_y(c - h / 2)
                    patch.set_height(h)
                else:
                    c, w_ = patch.get_x() + patch.get_width() / 2, patch.get_width() * fill
                    patch.set_x(c - w_ / 2)
                    patch.set_width(w_)
        if spec.bar_style != "Filled":
            for patch in ax.patches:
                fc = patch.get_facecolor()
                if spec.bar_style == "Hollow":
                    patch.set_facecolor("white")
                    patch.set_edgecolor(fc)
                    patch.set_linewidth(lw * 1.6)
                else:
                    patch.set_alpha(None)
                    patch.set_facecolor((*fc[:3], 0.35))
                    patch.set_edgecolor(fc[:3])
                    patch.set_linewidth(lw * 1.4)
        inside_edges(_real(ax).patches)
        _error_bars(ax, data, x, value, hue, order, hue_order, spec, cap=CAP_SIZES.get(spec.cap_size, 0.5) * bar_w / 2,
                    colours=pal)
    elif kind == "Box":
        sns.boxplot(**common, width=0.6 if not hue else 0.75, linewidth=lw, showfliers=not spec.show_points,
                    boxprops={"edgecolor": "black"}, medianprops={"color": "black"},
                    whiskerprops={"color": "black"}, capprops={"color": "black"}, fill=spec.bar_style != "Hollow")
    elif kind == "Violin":
        inner = {"Quartile lines": "quart", "Box": "box", "None": None}.get(spec.violin_inner, "quart")
        sns.violinplot(**common, inner=inner, cut=0, linewidth=lw, density_norm="width",
                       inner_kws={"color": "black"} if inner == "quart" else ({} if inner is None else
                                                                              {"box_width": 4 * lw,
                                                                               "whis_width": lw,
                                                                               "color": "black"}),
                       width=0.8, fill=spec.bar_style != "Hollow")
    if kind == "Scatter dot" or spec.show_points:
        point_kw = dict(common)
        if kind != "Scatter dot" and spec.point_colour != "Group colour":
            one = {"Black": "black", "Grey": "#808080", "White": "white"}.get(spec.point_colour,
                                                                          spec.point_custom or "black")
            point_kw["palette"] = {k: one for k in pal}
        group_dots = kind != "Scatter dot" and spec.point_colour == "Group colour"
        saved = np.random.get_state()      # seaborn spreads the points with NumPy's global generator:
        np.random.seed(0)                  # a fixed seed, so the points stay put between redraws
        try:
            sns.stripplot(**point_kw, dodge=bool(hue), jitter=(0.12 if not hue else 0.08) * spec.jitter,
                          size=spec.point_size * (1.0 if kind == "Scatter dot" else 0.9),
                          alpha=0.85 if kind == "Scatter dot" else spec.point_alpha,
                          linewidth=0.4 if kind == "Scatter dot" or group_dots or spec.point_colour == "White" else 0,
                          edgecolor="black", zorder=3, marker=POINT_MARKERS.get(spec.point_marker, "o"))
        finally:
            np.random.set_state(saved)
    if kind == "Scatter dot":
        w = 0.25 / max(n_hue, 1) * (2 if not hue else 1.6)
        for xc, cat, h, v in _cells(data, x, value, hue, order, hue_order):
            if not len(v):
                continue
            c, lo, hi = _cell_bounds(data, x, hue, cat, h, v, spec)
            ax.hlines(c, xc - w, xc + w, color="black", linewidth=lw * 1.6, zorder=4)
            if hi > lo:
                ax.vlines(xc, lo, hi, color="black", linewidth=lw, zorder=4)
                ax.hlines([lo, hi], xc - w / 2, xc + w / 2, color="black", linewidth=lw, zorder=4)
    if hue:
        from matplotlib.lines import Line2D
        from matplotlib.patches import Patch
        if kind == "Scatter dot":
            handles = [Line2D([], [], marker=POINT_MARKERS.get(spec.point_marker, "o"), linestyle="", markerfacecolor=c, markeredgecolor="black",
                              markeredgewidth=0.4, markersize=spec.point_size * 1.2) for c in colors]
        else:
            handles = [_legend_patch(spec, c) for c in colors]
        _legend(ax, spec, handles, [str(h) for h in hue_order], hue)
    ax.set_xlabel(spec.x_label or x)
    ax.set_ylabel(spec.y_label or value)
    if spec.log_y:
        ax.set_yscale("log")
    else:
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
        if kind == "Bar" and data[value].min() >= 0:
            ax.set_ylim(bottom=0)
    if spec.horizontal and kind != "Bar":
        ax.set_xlim(-0.5, len(order) - 0.5)
    _label_angle(ax, spec, order)
    return names


def _labels_fit(ax, spec, order):
    """Whether the X labels fit side by side: their rendered widths against the space between the ticks
    (the plot is spec.width inches wide), with a small gap between neighbours."""
    labels = [lab for lab in ax.get_xticklabels() if lab.get_text()]
    n = max(len(order), len(labels), 1)
    try:
        renderer = ax.figure.canvas.get_renderer()
        widths = [lab.get_window_extent(renderer).width / ax.figure.dpi for lab in labels]
        ticks = sorted(ax.get_xticks())
        lo, hi = ax.get_xlim()
        span = abs(hi - lo) or 1.0
        gaps = [abs(b - a) / span * spec.width for a, b in zip(ticks, ticks[1:])] or [spec.width / n]
    except Exception:                       # no renderer: about 0.09 in per character at 10 pt
        widths = [len(plain(str(c))) * 0.09 * spec.font_size / 10 for c in order]
        gaps = [spec.width / n] * max(n - 1, 1)
    if not widths:
        return True
    gap = 0.06 * spec.font_size / 10
    if len(widths) == 1:
        return widths[0] <= spec.width
    step = min(gaps)
    return all((wa + wb) / 2 + gap <= step for wa, wb in zip(widths, widths[1:]))


def _label_angle(ax, spec, order):
    if isinstance(ax, Swapped):        # categories on the Y axis: labels stay horizontal
        return
    angle = spec.label_angle
    if angle == "Auto":
        angle = "Horizontal" if _labels_fit(ax, spec, order) else "Vertical"      # Angled only when chosen
    for lab in ax.get_xticklabels():
        if angle == "Vertical":
            lab.set_rotation(90)
            lab.set_ha("center")
        elif angle == "Angled":
            lab.set_rotation(45)
            lab.set_ha("right")
            lab.set_rotation_mode("anchor")


def replicate_means(data, x, value, hue, replicate):
    """One value per replicate in each condition (their mean) when a replicate has several values there
    (technical replicates, cells of one animal); None when every replicate already has one value."""
    if not replicate or replicate not in data.columns or replicate in (x, value, hue):
        return None
    keys = [x] + ([hue] if hue else []) + [replicate]
    d = data.dropna(subset=[value])
    counts = d.groupby(keys, observed=True, sort=False)[value].size()
    if counts.empty or counts.max() <= 1:
        return None
    means = d.groupby(keys, observed=True, sort=False)[value].mean().reset_index()
    for k in (x, hue):
        if k and isinstance(data[k].dtype, pd.CategoricalDtype):
            means[k] = pd.Categorical(means[k], categories=data[k].cat.categories)
    return means, int(counts.max()), int(d[replicate].nunique())


def reference_value(spec):
    """The fixed value of "Each vs a fixed value": typed, or 100 after % of control, 1 after a fold change, else 0."""
    try:
        return float(str(spec.stats_settings.get("ref_value", "")).replace(",", "."))
    except ValueError:
        return {"% of control": 100.0, "Fold change vs control": 1.0}.get(spec.normalize, 0.0)


def _reference_test(spec, data, x, hue, superplot):
    """(control, reference value) when the data were normalised per replicate to a control X category:
    the control is then a constant and the conditions are tested against it."""
    if (not superplot or spec.normalize not in ("% of control", "Fold change vs control")
            or not spec.norm_per_replicate
            or not spec.norm_ref or hue or not spec.replicate or spec.replicate not in data.columns
            or str(spec.norm_ref[0]) != str(x)):
        return None
    return spec.norm_ref[1], 100.0 if spec.normalize == "% of control" else 1.0


def _subject_lines(ax, data, x, value, rep, spec, order):
    """One value per subject (donor, animal) and condition: each subject's values joined by a thin line
    across the conditions, the values as points in the colours of the conditions, and mean ± error per
    condition. Returns the condition names."""
    colors = dict(zip(order, group_colors(spec, order)))
    pos = {c: i for i, c in enumerate(order)}
    d = data.dropna(subset=[value])
    d = d[d[x].isin(order)]
    for _, sub in d.groupby(rep, sort=False):
        sub = sub.sort_values(x, key=lambda s: s.map(pos))
        if len(sub) > 1:
            ax.plot(sub[x].map(pos), sub[value], "-", color="0.55", linewidth=spec.line_width * 0.8,
                    alpha=0.7, zorder=2)
    for i, cat in enumerate(order):
        v = d.loc[d[x] == cat, value].to_numpy(float)
        if len(v):
            ax.scatter(np.full(len(v), i), v, s=spec.point_size ** 2, color=colors[cat], edgecolor="black",
                       linewidth=0.6, zorder=3)
        c, lo, hi = bounds(v, spec.error, spec.center)
        if np.isfinite(c):
            ax.hlines(c, i - 0.25, i + 0.25, color="black", linewidth=spec.line_width * 1.8, zorder=5)
            if hi > lo:
                ax.vlines(i + 0.3, lo, hi, color="black", linewidth=spec.line_width * 1.2, zorder=5)
                ax.hlines([lo, hi], i + 0.24, i + 0.36, color="black", linewidth=spec.line_width * 1.2, zorder=5)
    ax.set_xticks(range(len(order)), [str(o) for o in order])
    ax.set_xlim(-0.6, len(order) - 0.4)
    ax.set_xlabel(spec.x_label or x)
    ax.set_ylabel(spec.y_label or value)
    if spec.log_y:
        ax.set_yscale("log")
    else:
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    _label_angle(ax, spec, order)
    return list(order)


def _superplot(ax, data, x, value, rep, spec, order):
    """SuperPlot: all values coloured by replicate (small), replicate means as symbols of the point size, mean ± error of the
    replicate means. Returns (replicate names, replicate means as a frame for the statistics)."""
    reps = st._level_order(data[rep])
    colors = dict(zip(reps, group_colors(spec, reps)))
    rng = np.random.default_rng(0)            # fixed jitter: the graph does not change between redraws
    means = data.groupby([x, rep], sort=False)[value].mean().reset_index()
    n = len(reps)
    for i, cat in enumerate(order):
        for j, r in enumerate(reps):
            v = data.loc[(data[x] == cat) & (data[rep] == r), value].dropna().to_numpy(float)
            if len(v):
                ax.scatter(i + rng.uniform(-0.28, 0.28, len(v)), v, s=(spec.point_size * 0.6) ** 2,
                           color=colors[r], alpha=0.45, linewidth=0, zorder=2)
        m = means[means[x] == cat]
        for j, r in enumerate(reps):
            mv = m.loc[m[rep] == r, value]
            if len(mv):
                off = (-0.15 + 0.3 * j / (n - 1)) if n > 1 else 0.0
                ax.scatter([i + off], [float(mv.iloc[0])], s=spec.point_size ** 2, color=colors[r],
                           edgecolor="black", linewidth=0.8, zorder=4, marker=MARKERS[j % len(MARKERS)])
        c, lo, hi = bounds(m[value].to_numpy(float), spec.error, spec.center)
        if np.isfinite(c):
            ax.hlines(c, i - 0.3, i + 0.3, color="black", linewidth=spec.line_width * 1.8, zorder=5)
            if hi > lo:
                ax.vlines(i, lo, hi, color="black", linewidth=spec.line_width * 1.2, zorder=5)
                ax.hlines([lo, hi], i - 0.12, i + 0.12, color="black", linewidth=spec.line_width * 1.2, zorder=5)
    ax.set_xticks(range(len(order)), [str(o) for o in order])
    ax.set_xlim(-0.6, len(order) - 0.4)
    from matplotlib.lines import Line2D
    handles = [Line2D([], [], marker=MARKERS[j % len(MARKERS)], linestyle="", markerfacecolor=colors[r],
                      markeredgecolor="black", markersize=spec.point_size) for j, r in enumerate(reps)]
    _legend(ax, spec, handles, [str(r) for r in reps], rep)
    ax.set_xlabel(spec.x_label or x)
    ax.set_ylabel(spec.y_label or value)
    if spec.log_y:
        ax.set_yscale("log")
    else:
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    _label_angle(ax, spec, order)
    return reps, means


def _given_error(data, x, hue, cat, h, v):
    """The error from the Error column when a bar has one value (a mean typed with its SD or SEM)."""
    if ERR not in data.columns or len(v) != 1:
        return None
    sel = data[data[x] == cat] if h is None else data[(data[x] == cat) & (data[hue] == h)]
    e = pd.to_numeric(sel[ERR], errors="coerce").dropna()
    return float(abs(e.iloc[0])) if len(e) else None


REPLICATE_MEANS = "explot_replicate_means"     # data.attrs: one value per replicate and condition


def _summary(data):
    """The values the bars and error bars summarise: the replicate means when a replicate has several values
    in a condition (technical replicates: the test compares these means), else the values themselves."""
    return data.attrs.get(REPLICATE_MEANS, data)


def _cell_bounds(data, x, hue, cat, h, v, spec):
    e = _given_error(data, x, hue, cat, h, v)
    if e is not None:
        return float(v[0]), float(v[0]) - e, float(v[0]) + e
    s = _summary(data)
    if s is not data:
        sel = (s[x] == cat) if h is None else (s[x] == cat) & (s[hue] == h)
        v = s.loc[sel, [c for c in s.columns if c not in (x, hue)][-1]].to_numpy(float)
    return bounds(v, spec.error, spec.center)


def _error_bars(ax, data, x, value, hue, order, hue_order, spec, cap, colours=None):
    if spec.error == "None":
        return
    for xc, cat, h, v in _cells(data, x, value, hue, order, hue_order):
        given = _given_error(data, x, hue, cat, h, v)
        if len(v) < 2 and given is None:
            continue
        c, lo, hi = _cell_bounds(data, x, hue, cat, h, v, spec)
        if hi <= lo and given is None:          # one replicate: no error to show
            continue
        col = (colours or {}).get(h if hue else cat, "black") if spec.error_colour == "Group colour" else "black"
        if spec.kind == "Bar" and spec.error_up:     # ExPlot: upward only, the bar shows the rest
            lo = c
        ax.errorbar([xc], [c], yerr=[[c - lo], [hi - c]], fmt="none", ecolor=col, elinewidth=spec.line_width,
                    capsize=0, zorder=4)
        if cap > 0:
            ax.hlines([lo, hi] if lo < c else [hi], xc - cap, xc + cap, color=col, linewidth=spec.line_width,
                      zorder=4)


def _position_tops(data, x, value, hue, order, hue_order, spec):
    """Highest drawn point (value, or the top of the error bar) at every x position."""
    tops = {}
    for xc, cat, h, v in _cells(data, x, value, hue, order, hue_order):
        if not len(v):
            continue
        top = v.max() if (spec.show_points or spec.kind in ("Box", "Violin", "Scatter dot")) else -np.inf
        tops[xc] = max(top, _cell_bounds(data, x, hue, cat, h, v, spec)[2])
    return tops


class _Tag:
    """Marks the artists drawn inside the block (gid), so a click on the graph knows what it hit."""
    def __init__(self, ax, gid):
        self.ax, self.gid = _real(ax), gid

    def __enter__(self):
        self.before = {id(a) for a in self.ax.get_children()}
        return self

    def __exit__(self, *exc):
        for a in self.ax.get_children():
            if id(a) not in self.before and a.get_gid() is None:
                a.set_gid(self.gid)
        return False


def _draw_brackets(ax, result, data, x, value, hue, order, hue_order, spec):
    with _Tag(ax, "explot:stats"):
        _draw_brackets_(ax, result, data, x, value, hue, order, hue_order, spec)


def _draw_brackets_(ax, result, data, x, value, hue, order, hue_order, spec):
    """Significance brackets from the StatsResult (the same numbers as the report)."""
    if result is None or not result.comparisons:
        return
    offsets = dict(zip(hue_order, _hue_offsets(len(hue_order)))) if hue else {}
    index = {str(c): i for i, c in enumerate(order)}

    def pos(category, group):
        if result.structure == "grouped":
            i = index.get(str(category))
            off = next((o for h, o in offsets.items() if st._same(h, group)), None)
            return None if i is None or off is None else round(i + off, 6)
        i = index.get(str(group))
        return None if i is None else round(float(i), 6)

    _keep_tick_step(ax, spec)
    if spec.stars_above:
        _draw_stars(ax, result, data, x, value, hue, order, hue_order, spec, pos)
        return
    items = []
    for k, c in enumerate(result.comparisons):
        if c.error or not np.isfinite(c.p_value):
            continue
        if c.significance == "ns" and not spec.show_ns:
            continue
        a, b = pos(c.category, c.group1), pos(c.category, c.group2)
        if a is None or b is None:
            continue
        items.append((min(a, b), max(a, b), c.significance, k))
    if not items:
        return

    log = spec.log_y
    fwd = (lambda v: math.log10(v)) if log else (lambda v: v)
    inv = (lambda v: 10 ** v) if log else (lambda v: v)
    tops0 = {p: fwd(t) for p, t in _position_tops(data, x, value, hue, order, hue_order, spec).items()
             if np.isfinite(t) and (t > 0 or not log)}
    if not tops0:
        return
    ylo = fwd(ax.get_ylim()[0]) if not log or ax.get_ylim()[0] > 0 else min(tops0.values())
    length = _value_length_pt(spec)
    r = _marker_radius_pt(spec)
    text_h = spec.font_size * spec.star_scale
    sp = BRACKET_SPACING.get(spec.bracket_spacing, BRACKET_SPACING["Compact"])
    compact = sp["glyph"]
    glyph = {sym: _glyph_extent(sym, text_h, spec.font) for _, _, sym, _ in items}

    def layout(upp, f=1.0):
        """Bracket heights; sizes are in points (upp = data units per point), so the gaps
        are the same on paper whatever the axis range. f < 1 packs them tighter.  The narrowest
        brackets first, and of those the one that can sit lowest, so a bracket over a short bar is not
        stacked on top of its neighbour's.  Compact: the stars sit just above the line (their drawn
        height, not the height of a line of text) and the brackets close above the data."""
        gap, tick = (r + sp["gap"]) * f * upp, sp["tick"] * f * upp
        tops, out, highest = dict(tops0), [], max(tops0.values())

        def base(item):
            return max(h for p, h in tops.items() if item[0] - 1e-6 <= p <= item[1] + 1e-6)
        rest = list(items)
        while rest:
            width = min(b - a for a, b, _, _ in rest)
            a, b, sym, k = min((t for t in rest if t[1] - t[0] <= width + 1e-6), key=lambda t: (base(t), t[0]))
            rest.remove((a, b, sym, k))
            y = base((a, b)) + gap
            if compact:
                lo, hi = glyph[sym]
                text_y, step = y + (sp["above"] - lo) * f * upp, (hi - lo + sp["above"] + sp["space"]) * f * upp
            else:
                text_y, step = y + (1 if sym != "ns" else 2) * f * upp, (text_h + 4) * f * upp
            out.append((a, b, sym, y, tick, text_y, k))
            for p in tops:
                if a - 1e-6 <= p <= b + 1e-6:
                    tops[p] = y + step
            highest = max(highest, y + step)
        return out, highest

    top0 = fwd(ax.get_ylim()[1])
    upp = (top0 - ylo) / length or 1.0
    f = 1.0
    if spec.y_max is not None and (spec.y_max > 0 or not log):
        # the user's top: the axis keeps it, the brackets go above it as needed (drawn unclipped)
        upp = (fwd(spec.y_max) - ylo) / length or 1.0
        out, highest = layout(upp)
        _bracket_artists(ax, out, f, text_h, spec, inv, compact)
        return
    for _ in range(8):      # the brackets raise the top of the axis, which changes units per point
        out, highest = layout(upp)
        upp = (max(highest, top0) - ylo) / length or 1.0
    out, highest = layout(upp)
    # The data keep at least a third of the axis. Brackets that need more room than that would
    # squeeze the data to a line (the stack grows with the axis it raises): pack them tighter.
    data_top = max(max(tops0.values()), ylo + 1e-12)
    upp_cap = max(top0 - ylo, (data_top - ylo) * 5) / length
    if upp > upp_cap * 1.001:
        upp = upp_cap
        full_pt = (layout(upp)[1] - data_top) / upp           # room the brackets need, in points
        room_pt = length - (data_top - ylo) / upp
        f = max(0.05, room_pt / full_pt)
        for _ in range(20):
            out, highest = layout(upp, f)
            if highest <= ylo + length * upp * 1.001:
                break
            f *= 0.93
        if f < 0.65:                                          # the stars shrink: say so
            need_in = math.ceil(1.5 * full_pt / 72 * 4) / 4   # brackets in the upper two thirds
            result.notes.append(
                f"{len(items)} significance brackets do not fit on a graph {length / 72:g} in tall, so they "
                f"are drawn smaller. Make the graph about {need_in:g} in tall (Graph › Size), compare each "
                f"group with a control, or show fewer comparisons.")
    _bracket_artists(ax, out, f, text_h, spec, inv, compact)
    ylo_, yhi = ax.get_ylim()
    ax.set_ylim(ylo_, max(yhi, inv(highest)))
    _thin_ticks(ax, spec)


# Significance brackets (points): gap = clearance above the marker edge + leg length; tick = leg length;
# above = stars over the line; space = between the stars and the next bracket.  "glyph": measure the drawn
# stars (they sit high in a line of text) instead of reserving a whole line.  Relaxed is ExPlot 0.8's.
BRACKET_SPACING = {
    "Compact": dict(gap=4, tick=2, above=1.5, space=1.5, glyph=True),
    "Medium": dict(gap=5, tick=3, above=3, space=3, glyph=True),
    "Relaxed": dict(gap=5, tick=3, glyph=False),
}


def _glyph_extent(sym, size, font):
    """Bottom and top of the drawn symbol above its baseline, in points (a star sits high in its line)."""
    from matplotlib.font_manager import FontProperties
    from matplotlib.textpath import TextPath
    try:
        e = TextPath((0, 0), sym, size=size, prop=FontProperties(family=font)).get_extents()
        if e.height > 0:
            return float(e.y0), float(e.y1)
    except Exception:
        pass
    return 0.0, size * 0.75


def _bracket_artists(ax, out, f, text_h, spec, inv, compact):
    size = text_h * min(1.0, max(f / 0.65, 0.45))   # first the spacing tightens, then the stars shrink
    for a, b, sym, y, tick, text_y, k in out:
        line, = ax.plot([a, a, b, b], [inv(y - tick), inv(y), inv(y), inv(y - tick)], color="black",
                        linewidth=spec.line_width * min(1.0, max(f / 0.65, 0.5)), clip_on=False, zorder=25)
        label = ax.text((a + b) / 2, inv(text_y), sym, ha="center", va="baseline" if compact else "bottom",
                        fontsize=size, zorder=25, clip_on=False)
        for artist in (line, label):
            artist.explot_comparison = k        # which comparison (Results table row) it shows


def _keep_tick_step(ax, spec):
    """Fix the tick interval chosen for the data, before the room for brackets raises the axis top:
    otherwise e.g. 0-200 in steps of 50 becomes steps of 100 once the axis reaches 251."""
    from matplotlib.ticker import AutoLocator, MultipleLocator
    axis = _real(ax).xaxis if spec.horizontal else _real(ax).yaxis
    if spec.y_step or spec.log_y or spec.y_break or axis.get_scale() != "linear":
        return
    loc = axis.get_major_locator()
    if not isinstance(loc, AutoLocator):
        return
    from matplotlib.ticker import MaxNLocator
    lo, hi = axis.get_view_interval()
    # as matplotlib's AutoLocator would on the final plot: one tick per two label heights
    label = spec.font_size * style_of(spec)["text"]
    nbins = int(np.clip(np.floor(_value_length_pt(spec) / (label * 2)), 1, 9))
    ticks = MaxNLocator(nbins=nbins, steps=[1, 2, 2.5, 5, 10]).tick_values(min(lo, hi), max(lo, hi))
    if len(ticks) > 1:
        axis.set_major_locator(MultipleLocator(float(ticks[1] - ticks[0])))


def _thin_ticks(ax, spec):
    """After the brackets raised the axis: if the kept tick interval now gives more labels than
    fit, let matplotlib choose again."""
    from matplotlib.ticker import MaxNLocator, MultipleLocator
    axis = _real(ax).xaxis if spec.horizontal else _real(ax).yaxis
    loc = axis.get_major_locator()
    if spec.y_step or not isinstance(loc, MultipleLocator):
        return
    lo, hi = sorted(axis.get_view_interval())
    label = spec.font_size * style_of(spec)["text"]
    fit = max(2, int(_value_length_pt(spec) / (label * 1.6)))
    if len(loc.tick_values(lo, hi)) > fit:
        axis.set_major_locator(MaxNLocator(nbins=max(1, fit - 1), steps=[1, 2, 2.5, 5, 10]))


def _value_length_pt(spec):
    """Length of the value axis on paper, in points."""
    return 72.0 * max(0.3, spec.width if spec.horizontal else spec.height)


def _marker_radius_pt(spec):
    """Radius of the largest data marker drawn above a bar or box."""
    if spec.kind == "Scatter dot" and spec.replicate:
        return spec.point_size / 2
    if spec.show_points or spec.kind in ("Box", "Violin", "Scatter dot"):
        return spec.point_size / 2
    return 1.0


def _draw_stars(ax, result, data, x, value, hue, order, hue_order, spec, pos):
    """Each-vs-control results as a symbol above the compared group (no brackets), as Prism offers."""
    tops = _position_tops(data, x, value, hue, order, hue_order, spec)
    lo, hi = ax.get_ylim()
    span = (hi - lo) or 1.0
    highest = hi
    for k, c in enumerate(result.comparisons):
        if c.error or not np.isfinite(c.p_value) or (c.significance == "ns" and not spec.show_ns):
            continue
        p = pos(c.category, c.group2)
        if p is None or p not in tops:
            continue
        pad = (_marker_radius_pt(spec) + 2) / _value_length_pt(spec)    # fraction of the axis
        th = (spec.font_size * spec.star_scale + 3) / _value_length_pt(spec)
        if spec.log_y:
            dec = math.log10(hi / lo) if lo > 0 else 1.0
            y = tops[p] * 10 ** (pad * dec)
            highest = max(highest, y * 10 ** (th * dec * 1.3))
        else:
            y = tops[p] + pad * span
            highest = max(highest, y + th * span * 1.3)
        ax.text(p, y, c.significance, ha="center", va="bottom",
                fontsize=spec.font_size * spec.star_scale).explot_comparison = k
    ax.set_ylim(lo, highest)


# ----------------------------------------------------------------------------
# XY plots and curve fitting
# ----------------------------------------------------------------------------

def xy_marker(spec, i):
    m = POINT_MARKERS.get(spec.xy_markers)
    return m or MARKERS[i % len(MARKERS)]


def xy_linestyle(spec, i):
    if spec.xy_line == "Different styles":
        return list(_LINESTYLES.values())[i % len(_LINESTYLES)]
    return _LINESTYLES.get(spec.xy_line, "-")


def _xy_spread(xv, all_x, spec, seed):
    """X positions for XY "All points" with a small sideways spread, so replicates at one X level do not
    hide each other.  The spread is ``spec.xy_jitter`` of the smallest gap between X levels (a factor on
    a log axis); only the drawing moves, fits and statistics keep the true X.  Fixed seed: every redraw
    is the same."""
    if not spec.xy_jitter or len(xv) == 0:
        return xv
    log = spec.log_x
    levels = np.unique(all_x[np.isfinite(all_x) & ((all_x > 0) if log else True)])
    if log:
        levels = np.log10(levels)
    gaps = np.diff(levels)
    gaps = gaps[gaps > 0]
    if len(gaps) == 0:
        return xv
    width = min(spec.xy_jitter, 0.5) * gaps.min()
    off = (np.random.default_rng(1000 + seed).random(len(xv)) - 0.5) * width
    with np.errstate(invalid="ignore", divide="ignore"):
        return xv * 10 ** off if log else xv + off


def _xy_symbols(artist, spec, color, classic):
    """Filled or open symbols on a Line2D (errorbar / plot)."""
    if spec.xy_hollow:
        artist.set_markerfacecolor("white")
        artist.set_markeredgecolor(color)
        artist.set_markeredgewidth(max(0.8, spec.line_width))
    else:
        artist.set_markeredgecolor("none" if classic else "black")
        artist.set_markeredgewidth(0 if classic else 0.5)


def _xy(ax, data, x, value, hue, spec, models):
    """Points (or mean ± error) per group, optionally a fitted curve. Returns (FitReport or None, groups)."""
    d = data.copy()
    d[x] = pd.to_numeric(d[x], errors="coerce")
    d = d[np.isfinite(d[x].to_numpy(float)) & np.isfinite(d[value].to_numpy(float))]
    if d.empty:
        raise ValueError(f"'{x}' has no numeric values: choose a numeric X column for XY plots.")
    groups = st._level_order(d[hue]) if hue else [None]
    colors = group_colors(spec, [g if g is not None else value for g in groups], grouped=bool(hue))
    classic = spec.style == "ExPlot"     # ExPlot 0.8: filled circles without edge, black error bars
    ms = spec.point_size * (1.0 if classic else 1.25)
    for gi, g in enumerate(groups):
        sub = d if g is None else d[d[hue] == g]
        color = colors[gi]
        marker = xy_marker(spec, gi)
        label = str(g) if g is not None else None
        line_kw = dict(color="black" if spec.xy_line_black else color, linewidth=spec.line_width * 1.2,
                       linestyle=xy_linestyle(spec, gi), zorder=2)
        bars = spec.xy_error_style != "Shaded band"
        band = spec.xy_error_style != "Error bars"
        if ERR in sub.columns and np.isfinite(sub[ERR].to_numpy(float)).any():
            # the error of every point comes from a column (e.g. SD from another program)
            e = sub[ERR].to_numpy(float)
            e = np.where(np.isfinite(e), e, 0)
            if band:
                o = np.argsort(sub[x].to_numpy(float))
                xv, yv = sub[x].to_numpy(float)[o], sub[value].to_numpy(float)[o]
                ax.fill_between(xv, yv - e[o], yv + e[o], color=color, alpha=0.2, linewidth=0, zorder=1)
            eb = ax.errorbar(sub[x].to_numpy(float), sub[value].to_numpy(float), yerr=e if bars else None,
                             fmt=marker, color=color, ecolor="black" if spec.error_colour == "Black" else color,
                             markersize=ms, capsize=6 * CAP_SIZES.get(spec.cap_size, 0.5),
                             elinewidth=spec.line_width, capthick=spec.line_width, label=label, zorder=3)
            _xy_symbols(eb.lines[0], spec, color, classic)
            if spec.connect_means:
                o = np.argsort(sub[x].to_numpy(float))
                ax.plot(sub[x].to_numpy(float)[o], sub[value].to_numpy(float)[o], **line_kw)
        elif spec.xy_display == "Mean ± error":
            rows = [(xv, *bounds(v[value].to_numpy(float), spec.error, spec.center))
                    for xv, v in sub.groupby(x)]
            xs, c, lo, hi = (np.array(t) for t in zip(*rows))
            if band and spec.error != "None":
                ok = np.isfinite(lo) & np.isfinite(hi)
                ax.fill_between(xs[ok], lo[ok], hi[ok], color=color, alpha=0.2, linewidth=0, zorder=1)
            eb = ax.errorbar(xs, c, yerr=None if spec.error == "None" or not bars else [c - lo, hi - c], fmt=marker,
                             color=color, ecolor="black" if spec.error_colour == "Black" else color,
                             markersize=ms, capsize=6 * CAP_SIZES.get(spec.cap_size, 0.5),
                             elinewidth=spec.line_width, capthick=spec.line_width, label=label, zorder=3)
            _xy_symbols(eb.lines[0], spec, color, classic)              # the points only, not the caps
            if spec.connect_means:
                ax.plot(xs, c, **line_kw)
        else:
            px = _xy_spread(sub[x].to_numpy(float), data[x].to_numpy(float), spec, gi)
            if spec.xy_hollow:
                ax.scatter(px, sub[value], s=ms ** 2, marker=marker, facecolor="white", edgecolor=color,
                           linewidth=max(0.8, spec.line_width), alpha=spec.xy_alpha, label=label, zorder=3)
            else:
                ax.scatter(px, sub[value], s=ms ** 2, marker=marker, color=color,
                           edgecolor="none" if classic else "black", linewidth=0 if classic else 0.5,
                           alpha=spec.xy_alpha, label=label, zorder=3)
            if spec.connect_means:
                m = sub.groupby(x)[value].agg("median" if spec.center == "Median" else "mean").sort_index()
                ax.plot(m.index, m.to_numpy(), **line_kw)
    ax.set_xlabel(spec.x_label or x)
    ax.set_ylabel(spec.y_label or value)
    if spec.log_x:
        ax.set_xscale("log")
    else:
        ax.xaxis.set_minor_locator(AutoMinorLocator(2))
    if spec.log_y:
        ax.set_yscale("log")
    else:
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    _axes(ax, spec, xy=True)   # before the fit, so "Whole X axis" curves use the user's range

    report, curve_lines = None, {}
    opts = spec.fit
    if opts is not None and opts.model:
        model = models.get(opts.model)
        if model is None:
            raise ValueError(f"Unknown fit model '{opts.model}'.")
        datasets = [(g, (d if g is None else d[d[hue] == g])[x].to_numpy(float),
                     (d if g is None else d[d[hue] == g])[value].to_numpy(float)) for g in groups]
        # a failing fit never hides the data: the graph is drawn and the error goes to the fit results
        try:
            report = curvefit.fit_datasets(datasets, opts.model, model, opts)
            with _Tag(ax, "explot:fit"):
                curve_lines = _draw_fits(ax, report, spec, colors)
        except Exception as e:
            report = curvefit.FitReport(opts.model, model, None)
            report.error = f"{type(e).__name__}: {e}" if not str(e) else str(e)
            curve_lines = {}
        if spec.log_x and (d[x] <= 0).any():
            report.notes.append(f"{int((d[x] <= 0).sum())} values with {x} ≤ 0 cannot be shown on the log "
                                "axis; they are still used in the fit.")
    if hue:
        from matplotlib.container import ErrorbarContainer
        handles, labels = ax.get_legend_handles_labels()
        handles = [h.lines[0] if isinstance(h, ErrorbarContainer) else h for h in handles]   # a dot, as ExPlot
        kw = {}
        if report is not None and opts.curve_colour == "Black":
            # black curves differ by line style: show point and line together in the legend
            from matplotlib.legend_handler import HandlerTuple
            handles = [(h, curve_lines[i]) if i in curve_lines else h for i, h in enumerate(handles)]
            kw = dict(handler_map={tuple: HandlerTuple(ndivide=None, pad=0.3)}, handlelength=3.2)
        _legend(ax, spec, handles, labels, hue, **kw)
    return report, [g if g is not None else value for g in groups]


def _draw_fits(ax, report, spec, colors):
    """Fitted curves and bands. Bands never set the axis range (an ambiguous fit can have a huge band)."""
    opts = spec.fit
    level = fitting.parse_level(opts.level)
    whole = opts.curve_range == "Whole X axis"
    xlim = ax.get_xlim()
    bands, lines = [], {}
    for gi, g in enumerate(report.groups):
        if g.result is None:
            continue
        color = "black" if opts.curve_colour == "Black" else colors[gi % len(colors)]
        xs = curvefit.curve_x(g.x, spec.log_x, xlim if whole else None)
        with np.errstate(all="ignore"):
            ys = np.broadcast_to(np.asarray(report.func(xs, *g.result.popt), dtype=float), xs.shape)
        ok = np.isfinite(ys)
        (line,) = ax.plot(xs[ok], ys[ok], color=color, linewidth=opts.line_width, zorder=4,
                          linestyle="-" if opts.curve_colour != "Black" else ["-", "--", ":", "-."][gi % 4])
        lines[gi] = line
        band = fitting.curve_band(report.func, xs, g.result, opts.band, level)
        if band is not None and float(np.nanmax(band[2] - band[1])) > 10 * (float(np.ptp(g.y)) or 1.0):
            band, g.band_hidden = None, True
        if band is not None:
            bands.append((band, {"Grey": "#808080", "Black": "black"}.get(opts.band_colour, color)))
    ax.set_xlim(xlim)
    ylim = ax.get_ylim()   # data and curves, not bands
    for band, color in bands:
        ax.fill_between(*band, color=color, alpha=0.12 if color in ("black", "#808080") else 0.15,
                        linewidth=0, zorder=1)
    ax.set_ylim(ylim)
    return lines


# ----------------------------------------------------------------------------
# Histogram (frequency distribution + normality tests)
# ----------------------------------------------------------------------------

def _hist_groups(data, x, value, hue):
    """Groups for a histogram: the group column, else the X column if it holds several categories."""
    if hue:
        col = hue
    elif not pd.api.types.is_numeric_dtype(data[x]) and data[x].nunique() > 1:
        col = x
    else:
        return [(None, data[value].dropna().to_numpy(float))]
    return [(g, data.loc[data[col] == g, value].dropna().to_numpy(float)) for g in st._level_order(data[col])]


def _histogram(ax, data, x, value, hue, spec):
    groups = _hist_groups(data, x, value, hue)
    allv = np.concatenate([v for _, v in groups if len(v)]) if groups else np.array([])
    if len(allv) < 2:
        raise ValueError("A histogram needs at least two values.")
    edges = np.histogram_bin_edges(allv, bins=spec.bins if spec.bins and spec.bins > 0 else "fd")
    if len(edges) > 80:
        edges = np.histogram_bin_edges(allv, bins=40)
    names = [g if g is not None else value for g, _ in groups]
    colors = group_colors(spec, names, grouped=len(groups) > 1)
    multi = len(groups) > 1
    lines = [f"Frequency distribution of {value}", f"  Bins: {len(edges) - 1}, width {edges[1] - edges[0]:.4g}", ""]
    rows = []
    filled = spec.hist_style != "Outline"
    alpha = spec.hist_alpha / 100 if spec.hist_alpha else None
    stacked = multi and spec.hist_stacked
    if stacked:     # one call: the bars of each group sit on those of the groups before it
        vals = [v for _, v in groups]
        total = sum(len(v) for v in vals)
        ax.hist(vals, bins=edges, weights=[np.full(len(v), 100.0 / total) for v in vals]
                if spec.hist_norm == "Percent" else None, density=spec.hist_norm == "Density",
                cumulative=spec.cumulative, stacked=True, histtype="stepfilled" if filled else "step",
                color=colors[:len(vals)], alpha=alpha if alpha else (0.9 if filled else 1),
                edgecolor="black" if filled else None, linewidth=spec.line_width * (0.6 if filled else 1.6),
                label=[str(g) for g, _ in groups], zorder=2)
        rows = [_normality(g, v) for g, v in groups if len(v)]
    for (g, v), color in zip(groups if not stacked else [], colors):
        if not len(v):
            continue
        weights = None
        density = spec.hist_norm == "Density"
        if spec.hist_norm == "Percent":
            weights = np.full(len(v), 100.0 / len(v))
        ax.hist(v, bins=edges, weights=weights, density=density, cumulative=spec.cumulative,
                histtype="stepfilled" if filled else "step",
                alpha=(alpha or (0.55 if multi else 0.85)) if filled else 1,
                facecolor=color, edgecolor="black" if filled and not multi else color,
                linewidth=spec.line_width if filled else spec.line_width * 1.6,
                label=str(g) if g is not None else None, zorder=2)
        if spec.hist_style == "Bars + density curve" and len(v) > 2 and np.std(v) > 0 and not spec.cumulative:
            kde = sstats.gaussian_kde(v)
            xs = np.linspace(edges[0], edges[-1], 300)
            scale = 1.0 if density else (len(v) * (edges[1] - edges[0]) * (100.0 / len(v) if weights is not None else 1))
            ax.plot(xs, kde(xs) * scale, color=color if multi else "black", linewidth=spec.line_width * 1.4, zorder=3)
        rows.append(_normality(g, v))
    ax.set_xlabel(spec.x_label or value)
    ax.set_ylabel(spec.y_label or ({"Count": "Count", "Percent": "Percent (%)", "Density": "Density"}
                                   [spec.hist_norm] + (" (cumulative)" if spec.cumulative else "")))
    ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    ax.xaxis.set_minor_locator(AutoMinorLocator(2))
    if spec.log_y:
        ax.set_yscale("log")
    if multi:
        handles, labels = ax.get_legend_handles_labels()
        order = [str(g) for g, _ in groups]
        pairs = sorted(zip(handles, labels), key=lambda p: order.index(p[1]) if p[1] in order else 99)
        _legend(ax, spec, [h for h, _ in pairs], [l for _, l in pairs], hue or x)
    lines.append("Descriptive statistics and normality tests")
    head = f"  {'Group':<16}{'n':>5}{'Mean':>11}{'SD':>10}{'Median':>11}{'Skew':>8}   Shapiro-Wilk             D'Agostino-Pearson (n ≥ 20)"
    lines.append(head)
    for r in rows:
        lines.append(r)
    lines += ["", "  Normality tests: p < 0.05 suggests the data are not normally distributed. With small n they",
              "  have little power, with large n they flag trivial deviations: also look at the histogram."]
    from .summary import Report, Summary, Table
    nrows = [_normality_data(g, v) for g, v in groups if len(v)]
    sm = Summary(kicker=f"Frequency distribution · {len(edges) - 1} bins of {edges[1] - edges[0]:.4g}",
                 title=f"Distribution of {value}")
    alpha = float(spec.stats_settings.get("alpha_level", 0.05))
    flagged = [r_[0] for r_ in nrows if r_[7] is not None and r_[7] <= alpha]
    sm.stat = ("Shapiro-Wilk p ≤ %g: " % alpha + ", ".join(flagged)) if flagged else \
        "No group departs from a normal distribution (Shapiro-Wilk)" if nrows else ""
    sm.tables.append(Table("Descriptives and normality", [
        ("Group", "text"), ("n", "num"), ("Mean", "num"), ("SD", "num"), ("Median", "num"), ("Skew", "num"),
        ("Shapiro-Wilk W", "num"), ("p", "p"), ("D'Agostino K²", "num"), ("p ", "p")], nrows,
        "D'Agostino-Pearson needs n ≥ 20; Shapiro-Wilk n ≥ 3."))
    sm.notes.append(("Normality tests: p < 0.05 suggests the data are not normally distributed. With small n "
                     "they have little power, with large n they flag trivial deviations: also look at the "
                     "histogram.", "info"))
    return names, Report("\n".join(lines) + "\n", sm)


def _normality_data(g, v):
    """[group, n, mean, SD, median, skew, W, p, K², p] (None where n is too small)."""
    n = len(v)
    w = pw = k2 = pk = None
    if n >= 3:
        w, pw = (float(x) for x in sstats.shapiro(v))
    if n >= 20:
        k2, pk = (float(x) for x in sstats.normaltest(v))
    return [str(g) if g is not None else "All values", n, float(np.mean(v)),
            float(np.std(v, ddof=1)) if n > 1 else None, float(np.median(v)),
            float(sstats.skew(v)) if n > 2 else None, w, pw, k2, pk]


def _normality(g, v):
    name = str(g) if g is not None else "All values"
    n = len(v)
    sw = dp = "n too small"
    if n >= 3:
        w, p = sstats.shapiro(v)
        sw = f"W = {w:.4f}, p = {st.format_p(p)}"
    if n >= 20:   # the kurtosis part of the test is unreliable below n = 20
        k2, p = sstats.normaltest(v)
        dp = f"K² = {k2:.3f}, p = {st.format_p(p)}"
    skew = sstats.skew(v) if n > 2 else np.nan
    return (f"  {name[:15]:<16}{n:>5}{np.mean(v):>11.4g}{np.std(v, ddof=1) if n > 1 else np.nan:>10.4g}"
            f"{np.median(v):>11.4g}{skew:>8.2f}   {sw:<25}{dp}")


# ----------------------------------------------------------------------------
# Heatmap (mean per X and group, or a correlation matrix)
# ----------------------------------------------------------------------------

def _heatmap(fig, ax, df, data, x, value, hue, spec):
    lines = []
    if spec.heat_mode.startswith("Correlation"):
        cols = [c for c in spec.y if c in df.columns and pd.api.types.is_numeric_dtype(df[c])]
        if len(cols) < 2:
            raise ValueError("A correlation heatmap needs two or more value columns (tick them under Values).")
        method = "spearman" if "Spearman" in spec.heat_mode else "pearson"
        num = df[cols].apply(pd.to_numeric, errors="coerce")
        mat = num.corr(method=method)
        vmin, vmax, center = -1, 1, 0
        label = "Spearman ρ" if method == "spearman" else "Pearson r"
        lines += [f"{label} correlation matrix (pairwise complete observations)", ""]
        test = st.spearman if method == "spearman" else sstats.pearsonr
        corr_rows = []
        lines.append(f"  {'Pair':<34}{'n':>5}{label.split()[1]:>9}{'p':>12}")
        for a_i, a in enumerate(cols):
            for b in cols[a_i + 1:]:
                pair = num[[a, b]].dropna()
                if len(pair) > 2:
                    r, p = test(pair[a], pair[b])
                    lines.append(f"  {(str(a) + ' – ' + str(b))[:33]:<34}{len(pair):>5}{r:>9.3f}{st.format_p(p):>12}")
                    corr_rows.append([f"{a} – {b}", len(pair), float(r), float(p)])
        lines += ["", "  p-values are not corrected for the number of pairs."]
        fmt = ".2f"
        from .summary import Summary, Table
        sym = label.split()[1]
        strongest = max(corr_rows, key=lambda t: abs(t[2])) if corr_rows else None
        heat_sm = Summary(kicker=f"{label} · {len(cols)} columns · {len(corr_rows)} pairs",
                          title=f"Strongest: {strongest[0]}, {sym} = {strongest[2]:.3f}" if strongest
                          else "Correlation matrix", p=strongest[3] if strongest else None,
                          notes=[("p-values are not corrected for the number of pairs; with many pairs some "
                                  "are small by chance.", "warning")])
        heat_sm.tables.append(Table("Pairs", [("Pair", "text"), ("n", "num"), (sym, "num"), ("p", "p")],
                                    sorted(corr_rows, key=lambda t: -abs(t[2])),
                                    "p-values are not corrected for the number of pairs."))
    else:
        cols_key = hue if hue else None
        agg = {"Mean": "mean", "Median": "median", "Sum": "sum", "Count": "count"}.get(spec.heat_agg, "mean")
        if cols_key is None:
            mat = data.groupby(x, sort=False)[value].agg(agg).to_frame(value)
        else:
            mat = data.pivot_table(index=x, columns=hue, values=value, aggfunc=agg, sort=False)
            mat = mat.reindex(index=st._level_order(data[x]), columns=st._level_order(data[hue]))
        label = f"{spec.heat_agg} {value}" if spec.heat_agg != "Count" else f"Number of values ({value})"
        vmin = vmax = center = None
        if spec.heat_scale != "None":
            axis = 1 if spec.heat_scale == "Z-score rows" else 0
            mat = mat.sub(mat.mean(axis=axis), axis=1 - axis).div(mat.std(axis=axis, ddof=1).replace(0, np.nan),
                                                                    axis=1 - axis)
            label, center = f"Z-score of {spec.heat_agg.lower()} {value} ({'rows' if axis == 1 else 'columns'})", 0
        lines += [f"Heatmap of {label.lower()}", f"  rows: {x}" + (f", columns: {hue}" if hue else ""),
                  f"  {mat.shape[0]} × {mat.shape[1]} cells, {int(mat.isna().sum().sum())} empty"]
        from .summary import Summary
        empty = int(mat.isna().sum().sum())
        heat_sm = Summary(kicker="Heatmap", title=f"{label}",
                          stat=f"{mat.shape[0]} × {mat.shape[1]} cells · rows: {x}" + (f", columns: {hue}" if hue
                                                                                      else "")
                          + (f" · {empty} empty" if empty else ""),
                          notes=[("A heatmap shows values; it runs no statistical test. Compare groups with a "
                                  "bar, box or scatter dot graph.", "info")])
        fmt = ".3g"
    if spec.heat_cluster and min(mat.shape) > 2 and not mat.isna().any().any():
        from scipy.cluster.hierarchy import leaves_list, linkage
        rows = leaves_list(linkage(mat.to_numpy(float), "average"))
        cols_o = leaves_list(linkage(mat.to_numpy(float).T, "average"))
        mat = mat.iloc[rows, cols_o]
        lines.append("  Rows and columns ordered by hierarchical clustering (average linkage, Euclidean).")
        heat_sm.chips.append(("Clustered rows and columns", "Hierarchical clustering, average linkage, Euclidean"))
    cmap = spec.heat_cmap.split(" ")[0]
    if center is not None and "diverging" not in spec.heat_cmap:
        cmap = "RdBu_r"
    if spec.heat_invert:
        cmap = cmap[:-2] if cmap.endswith("_r") else cmap + "_r"
    if center is not None and not spec.heat_mode.startswith("Correlation"):
        fmt = ".1f"
    if spec.heat_fmt != "Auto":
        fmt = f".{len(spec.heat_fmt.split('.')[1]) if '.' in spec.heat_fmt else 0}f"
    if spec.heat_min is not None:
        vmin = spec.heat_min
    if spec.heat_max is not None:
        vmax = spec.heat_max
    if (spec.heat_min is not None or spec.heat_max is not None) and center is not None and \
            not spec.heat_mode.startswith("Correlation"):
        center = None   # the user's range wins over centring at 0
    # values in the cells only if they fit: cell width vs. the widest number
    cell_w = spec.width / max(mat.shape[1], 1) * 72                # points (plot area / columns)
    sample = [format(v, fmt) for v in np.ravel(mat.to_numpy(float)) if np.isfinite(v)] or ["0"]
    chars = max(len(t) for t in sample)
    annot_size = min(spec.font_size * 0.75, cell_w / (chars * 0.62))
    annotate = spec.heat_annotate and annot_size >= 4.5
    if spec.heat_annot_size and spec.heat_annotate:      # the user's size: always shown
        annot_size, annotate = float(spec.heat_annot_size), True
    if spec.heat_annotate and not annotate:
        lines.append("  Values are not shown in the cells: they do not fit (make the graph wider or show "
                     "fewer columns).")
        heat_sm.notes.append(("Values are not shown in the cells: they do not fit (make the graph wider or show "
                              "fewer columns).", "warning"))
    sns.heatmap(mat, ax=ax, cmap=cmap, vmin=vmin, vmax=vmax, center=center,
                annot=annotate, fmt=fmt,
                annot_kws={"fontsize": annot_size}, linewidths=0.5, linecolor="white",
                square=mat.shape[0] < 12 and mat.shape[1] < 12,
                cbar_kws={"label": label, "shrink": 0.8,
                          "fraction": max(0.01, min(0.3, (spec.heat_cbar_width or 5) / 100))})
    ax.set_xlabel(spec.x_label or ("" if spec.heat_mode.startswith("Correlation") else (hue or "")))
    ax.set_ylabel(spec.y_label or ("" if spec.heat_mode.startswith("Correlation") else x))
    ax.tick_params(labelsize=spec.font_size * 0.85, length=0)
    for lab in ax.get_xticklabels():
        lab.set_rotation(45)
        lab.set_ha("right")
    ax.collections[0].colorbar.ax.tick_params(labelsize=spec.font_size * 0.8)
    ax.collections[0].colorbar.ax.yaxis.label.set_size(spec.font_size * 0.85)
    from .summary import Report
    return Report("\n".join(lines) + "\n", heat_sm)


# ----------------------------------------------------------------------------
# XY with two Y axes
# ----------------------------------------------------------------------------

def dual_series(data, hue):
    return [str(g) for g in st._level_order(data[hue])] if hue and hue in data.columns else []


def _dual(fig, ax, data, x, value, hue, spec):
    """Series on two Y axes: value columns or groups; the chosen ones (default: the last) on the right."""
    from matplotlib.ticker import AutoMinorLocator, MultipleLocator, NullLocator
    d = data.copy()
    d[x] = pd.to_numeric(d[x], errors="coerce")
    d = d[np.isfinite(d[x].to_numpy(float)) & np.isfinite(d[value].to_numpy(float))]
    if d.empty:
        raise ValueError(f"'{x}' has no numeric values: choose a numeric X column.")
    if not hue:
        raise ValueError("Two Y axes: tick two or more value columns, or choose a group column.")
    levels = st._level_order(d[hue])
    if len(levels) < 2:
        raise ValueError(f"Two Y axes need at least two series; '{hue}' has {len(levels)}.")
    notes = []
    wanted = {str(v) for v in spec.y2_series}
    right = [g for g in levels if str(g) in wanted] or [levels[-1]]
    if len(right) == len(levels):
        right = [levels[-1]]
        notes.append("All series were set for the right axis; the last one is drawn there.")
    left = [g for g in levels if g not in right]
    colors = group_colors(spec, levels)
    col = dict(zip(levels, colors))
    classic = spec.style == "ExPlot"
    ms = spec.point_size * (1.0 if classic else 1.25)
    ax2 = ax.twinx()
    handles = []
    bars = spec.xy_error_style != "Shaded band"
    band = spec.xy_error_style != "Error bars"
    for i, g in enumerate(levels):
        a, color = (ax2 if g in right else ax), col[g]
        marker = xy_marker(spec, i)
        if g in right and spec.y2_marker != "Same as left":
            marker = POINT_MARKERS.get(spec.y2_marker, "s")
        sub = d[d[hue] == g]
        rows = [(xv, *bounds(v[value].to_numpy(float), spec.error, spec.center)) for xv, v in sub.groupby(x)]
        xs, c, lo, hi = (np.array(t) for t in zip(*rows))
        if spec.xy_display == "All points":
            px = _xy_spread(sub[x].to_numpy(float), d[x].to_numpy(float), spec, i)
            if spec.xy_hollow:
                h = a.scatter(px, sub[value], s=ms ** 2, marker=marker, facecolor="white", edgecolor=color,
                              linewidth=max(0.8, spec.line_width), zorder=3, label=str(g), alpha=spec.xy_alpha)
            else:
                h = a.scatter(px, sub[value], s=ms ** 2, marker=marker, color=color,
                              edgecolor="none" if classic else "black", linewidth=0 if classic else 0.5, zorder=3,
                              label=str(g), alpha=spec.xy_alpha)
        else:
            if band and spec.error != "None":
                ok = np.isfinite(lo) & np.isfinite(hi)
                a.fill_between(xs[ok], lo[ok], hi[ok], color=color, alpha=0.2, linewidth=0, zorder=1)
            h = a.errorbar(xs, c, yerr=None if spec.error == "None" or not bars else [c - lo, hi - c], fmt=marker,
                           color=color, ecolor="black" if spec.error_colour == "Black" else color, markersize=ms,
                           capsize=6 * CAP_SIZES.get(spec.cap_size, 0.5), elinewidth=spec.line_width,
                           capthick=spec.line_width, zorder=3, label=str(g))
            _xy_symbols(h.lines[0], spec, color, classic)
        if spec.connect_means:
            a.plot(xs, c, color="black" if spec.xy_line_black else color, linewidth=spec.line_width * 1.2,
                   linestyle=xy_linestyle(spec, i), zorder=2)
        handles.append(h)

    series_cols = str(hue).startswith("Series")       # several value columns: series = column names

    def name(g):
        return str(g) if series_cols else f"{value} ({g})"
    ax.set_ylabel(spec.y_label or (name(left[0]) if len(left) == 1 else str(value)))
    ax2.set_ylabel(safe(spec.y2_label) if spec.y2_label else (name(right[0]) if len(right) == 1 else str(value)))
    ax.set_xlabel(spec.x_label or x)
    if spec.log_x:
        ax.set_xscale("log")
    else:
        ax.xaxis.set_minor_locator(AutoMinorLocator(2))
    if spec.log_y:
        ax.set_yscale("log")
    else:
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
    if spec.y2_log:
        ax2.set_yscale("log")
    else:
        ax2.yaxis.set_minor_locator(AutoMinorLocator(2))
    _axes(ax, spec, xy=True)
    lo2, hi2 = ax2.get_ylim()
    ax2.set_ylim(spec.y2_min if spec.y2_min is not None else lo2, spec.y2_max if spec.y2_max is not None else hi2)
    if spec.y2_step and not spec.y2_log:
        ax2.yaxis.set_major_locator(MultipleLocator(spec.y2_step))
    # the right axis: drawn like the left one
    sty = STYLES.get(spec.style, STYLES["ExPlot"])
    for side in ("left", "top", "bottom"):
        ax2.spines[side].set_visible(False)
    ax2.spines["right"].set_visible(True)
    ax2.spines["right"].set_linewidth(spec.line_width)
    ax2.tick_params(axis="y", direction=sty["direction"], width=spec.line_width, length=spec.tick_len,
                    labelsize=spec.font_size * sty["text"])
    ax2.tick_params(axis="y", which="minor", direction=sty["direction"], width=spec.line_width * 0.8,
                    length=spec.minor_len)
    if spec.y2_minor is not None and spec.y2_minor >= 0 and not spec.y2_log:
        ax2.yaxis.set_minor_locator(NullLocator() if spec.y2_minor == 0 else AutoMinorLocator(spec.y2_minor + 1))
    elif not sty["minor"] and not spec.y2_log:
        ax2.yaxis.set_minor_locator(NullLocator())
    ax2.yaxis.label.set_size(spec.font_size)
    def recolor():      # each axis in the colour of its series (when it carries one); after the style
        ax.tick_params(axis="y", which="both", right=False)      # the right side belongs to the second axis
        ax2.tick_params(axis="y", which="both", left=False)
        for a, side, gs in ((ax, "left", left), (ax2, "right", right)):
            if len(gs) != 1 or spec.y2_color == "Black":
                continue
            c = col[gs[0]]
            a.yaxis.label.set_color(c)
            if spec.y2_color.startswith("Spine"):
                a.spines[side].set_color(c)
                a.tick_params(axis="y", which="both", colors=c)
    recolor()
    ax._after_style = recolor
    from dataclasses import replace
    _legend(ax, replace(spec, legend="Top") if spec.legend == "Right" else spec, handles,
            [str(g) for g in levels], None)
    note = ("Two Y axes: each series has its own scale, so heights cannot be compared between the axes. "
            f"Right axis: {', '.join(map(str, right))}.\n")
    from .summary import Report, Summary
    left_names = [str(g) for g in levels if g not in right]
    sm = Summary(chips=[(f"Left axis: {', '.join(left_names)}", "Series on the left Y axis"),
                        (f"Right axis: {', '.join(map(str, right))}", "Series on the right Y axis")],
                 notes=[("Two Y axes: each series has its own scale, so heights cannot be compared between the "
                         "axes. A graph with two Y axes runs no statistical test.", "info")]
                 + [(n, "warning") for n in notes])
    return list(levels), Report(note + "".join(f"Note: {n}\n" for n in notes), sm)


# ----------------------------------------------------------------------------
# Entry point
# ----------------------------------------------------------------------------

def render(df, spec, fig, models=None, placement=None):
    """Draw ``spec`` into ``fig`` (cleared first).  Returns a RenderResult."""
    models = models if models is not None else load_models()
    fig.clear()
    result = RenderResult()
    # Set globally: tick labels are created at draw time, after this function returns.
    # Editable text in SVG/PDF exports (Illustrator, Inkscape).
    mpl.rcParams.update({"font.family": "sans-serif",
                         "font.sans-serif": [spec.font] + [f for f in FONT_FAMILIES if f != spec.font],
                         "font.size": spec.font_size, "axes.linewidth": spec.line_width,
                         "svg.fonttype": "none", "pdf.fonttype": 42, "ps.fonttype": 42})
    from .labels import math_rc, safe
    mpl.rcParams.update(math_rc(spec.font))
    from dataclasses import replace as _replace
    spec = _replace(spec, title=safe(spec.title), x_label=safe(spec.x_label), y_label=safe(spec.y_label))
    ax = fig.add_subplot(111)
    if spec.kind in OWN_DATA:
        return _own_kind(fig, ax, df, spec, result, placement)
    data, x, value, hue = long_data(df, spec)
    result.notes += left_out(df, spec, data, value, hue)
    result.grouped = bool(hue) or spec.kind in ("XY two Y axes", "Heatmap")
    if spec.y_transform != "None" or spec.normalize != "None":
        data, label, result.notes = transform.apply(
            data, x, value, hue, spec.replicate if spec.replicate in data.columns else None, spec.y_transform,
            spec.normalize, spec.norm_ref, spec.norm_per_replicate)
        if not spec.y_label and spec.kind not in ("Heatmap",):
            from dataclasses import replace
            spec = replace(spec, y_label=label.format(value) if spec.kind != "Histogram" else spec.y_label,
                           x_label=spec.x_label or (label.format(value) if spec.kind == "Histogram" else ""))
    if data[value].notna().sum() == 0:
        raise ValueError(f"'{value}' contains no numbers.")
    if hue and spec.kind in ("Histogram", "XY", "XY two Y axes"):
        data = _shown_groups(data, value, hue, spec)
    if spec.kind == "Histogram":
        result.groups, result.analysis = _histogram(ax, data, x, value, hue, spec)
        _axes(ax, spec, xy=True)
        from .provenance import with_footer
        result.analysis = with_footer(result.analysis)
    elif spec.kind == "Heatmap":
        result.analysis = _heatmap(fig, ax, df, data, x, value, hue, spec)
        from .provenance import with_footer
        result.analysis = with_footer(result.analysis)
    elif spec.kind == "XY two Y axes":
        result.groups, result.analysis = _dual(fig, ax, data, x, value, hue, spec)
    elif spec.kind == "XY":
        result.fit_report, result.groups = _xy(ax, data, x, value, hue, spec, models)
        if result.fit_report is not None:
            try:
                result.fit_text = result.fit_report.text(fitting.parse_level(spec.fit.level))
            except Exception as e:
                result.fit_report.error = result.fit_report.error or str(e)
                result.fit_text = f"Fit failed: {e}"
    else:
        data = apply_categories(data, x, spec.categories.get("x"))
        if hue:
            data = apply_categories(data, hue, spec.categories.get("group"))
        if data[value].notna().sum() == 0:
            raise ValueError("All categories are hidden (Format › Data › Categories).")
        order = ordered(st._level_order(data[x]), spec.categories.get("x"))
        hue_order = ordered(st._level_order(data[hue]), spec.categories.get("group")) if hue else []
        real_ax = ax
        if spec.horizontal:
            ax = Swapped(ax)
        superplot = (spec.kind == "Scatter dot" and not hue and spec.replicate and spec.replicate in data.columns)
        # one value per subject and condition (donors, animals): their values joined by lines, not a SuperPlot
        subjects = bool(superplot) and not data.dropna(subset=[value]).duplicated([x, spec.replicate]).any()
        if subjects:
            superplot = False
        stats_data, settings = data, spec.stats_settings
        pooled = None
        if subjects:
            result.groups = _subject_lines(ax, data, x, value, spec.replicate, spec, order)
            if (settings.get("test_type") in st.PAIRED_TWO_SAMPLE
                    or settings.get("anova_type") in st.REPEATED_OMNIBUS):
                settings = {**settings, "subject_col": spec.replicate}     # match paired values by ID
        elif superplot:
            result.groups, stats_data = _superplot(ax, data, x, value, spec.replicate, spec, order)
            result.grouped = True
            settings = {**settings, "subject_col": spec.replicate}
        else:
            pooled = replicate_means(data, x, value, hue, spec.replicate)
            if pooled is not None:
                stats_data = pooled[0]
                data = data.copy()
                data.attrs[REPLICATE_MEANS] = pooled[0][[c for c in pooled[0].columns if c != spec.replicate]]
            result.groups = _categorical(ax, data, x, value, hue, spec, order, hue_order)
            if spec.replicate and spec.replicate in data.columns and spec.replicate not in (x, value, hue) and (
                    settings.get("test_type") in st.PAIRED_TWO_SAMPLE
                    or settings.get("anova_type") in st.REPEATED_OMNIBUS
                    or (hue and settings.get("grouped_analysis") == st.GROUPED_TWO_WAY_RM)):
                settings = {**settings, "subject_col": spec.replicate}     # match paired values by ID
        _axes(ax, spec, xy=False)
        ref_test = _reference_test(spec, data, x, hue, superplot)
        vs_value = spec.stats_settings.get("comparisons") == st.COMPARE_VALUE
        keys = [x] + ([hue] if hue else [])
        summary_only = (ERR in data.columns and data[ERR].notna().any()
                        and data.dropna(subset=[value]).groupby(keys, observed=True).size().max() == 1)
        if spec.stats and summary_only:
            result.stats = st.StatsResult(x_col=x, value_col=value, hue_col=hue, alpha=0.05, settings={})
            result.stats.error = ("Each bar is one summary value (a mean with its SD or SEM), so the graph has no "
                                  "individual values to test. Analyze › t-test or ANOVA from mean, SD and n tests "
                                  "them from the means, SDs and n.")
        elif spec.stats and (ref_test is not None or vs_value):
            control, mu = ref_test if ref_test is not None else (None, None)
            if vs_value:
                mu = reference_value(spec)
            result.stats = st.one_sample_vs_reference(
                stats_data, x, value, control, mu, x_order=order,
                alpha=float(spec.stats_settings.get("alpha_level", 0.05)),
                value_label=plain(spec.y_label) or value, x_label=plain(spec.x_label) or x,
                alternative=spec.stats_settings.get("alternative", "two-sided"),
                hue_col=hue, hue_order=hue_order,
                test=spec.stats_settings.get("one_sample_test", st.ONE_SAMPLE_TESTS[0]),
                normalised=ref_test is not None or spec.normalize in ("% of control", "Fold change vs control"),
                zeros=spec.stats_settings.get("wilcoxon_zeros", st.ZEROS_WILCOXON))
            _draw_brackets(ax, result.stats, data, x, value, hue, order, hue_order, spec)
        elif spec.stats:
            def run_stats(changes=None, _d=stats_data, _s=settings):
                return st.calculate_statistics(
                    _d, x, value, hue, settings={**_s, **(changes or {})}, x_order=order, hue_order=hue_order,
                    value_label=plain(spec.y_label) or value, x_label=plain(spec.x_label) or x, hue_label=hue)
            result.stats = run_stats()
            result.rerun = run_stats
            if superplot:
                per = stats_data.groupby(x, observed=True)[spec.replicate].nunique()
                n_rep = f"{per.min()}" if per.min() == per.max() else f"{per.min()}–{per.max()}"
                result.stats.notes.insert(0, (
                    f"SuperPlot: the statistics compare the {n_rep} replicate means per condition (one value per "
                    f"'{spec.replicate}'), not the individual values, so n = number of replicates. Paired tests "
                    f"match the conditions by replicate (Lord et al. 2020, J Cell Biol 219:e202001064)."))
            _draw_brackets(ax, result.stats, data, x, value, hue, order, hue_order, spec)
        if pooled is not None and result.stats is not None:
            result.stats.notes.insert(0, (
                f"Replicates: '{spec.replicate}' has up to {pooled[1]} values per condition, so the statistics "
                f"use the mean of each replicate (one value per '{spec.replicate}' and condition; n = number of "
                f"replicates, {pooled[2]} in all). Testing every value would treat repeated measurements of "
                "one replicate as independent and make p values too small (pseudoreplication; Lord et al. "
                "2020). "
                + ("The bars and error bars show these replicate means too, so they match the test; the points "
                   "are all values." if spec.kind in ("Bar", "Scatter dot") else "The graph shows all values.")))
        if spec.y_max is not None:     # the user's limit wins over room for brackets
            ax.set_ylim(top=spec.y_max)
        ax = real_ax
    if spec.kind in CATEGORICAL + ("XY", "XY two Y axes"):
        with _Tag(ax, "explot:band"):
            result.notes += _bands(ax, data, x, value, spec)
    if spec.y_break and spec.kind in CATEGORICAL + ("XY",):
        note = _y_break(ax, spec)
        if note:
            result.notes.append(note)
    if spec.kind != "Heatmap":
        _style(ax, spec)
        _custom_marks(ax, spec)
        getattr(ax, "_after_style", lambda: None)()
    elif spec.title:
        ax.set_title(spec.title, fontsize=spec.font_size * 1.1, fontweight="bold", pad=10)
    _name_fonts(ax, spec)
    result.axes = axis_info(ax, spec)
    result.size, result.anchor = fit_plot_area(fig, ax, spec, placement)
    return result


def _own_kind(fig, ax, df, spec, result, placement):
    """Contingency tables, survival curves and estimation plots (modules in kinds/)."""
    from .kinds import contingency, estimation, survival
    if spec.kind == "Contingency":
        result.groups, result.analysis = contingency.draw(ax, df, spec)
        result.grouped = True
        _label_angle(ax, spec, result.groups and [t.get_text() for t in ax.get_xticklabels()])
    elif spec.kind == "Survival":
        result.groups, result.analysis = survival.draw(ax, df, spec)
        result.grouped = len(result.groups) > 1
    else:
        result.groups, result.analysis = estimation.draw(ax, df, spec)
        result.grouped = False
    from .provenance import with_footer
    result.analysis = with_footer(result.analysis)
    _style(ax, spec)            # estimation styles its difference axes itself
    _name_fonts(ax, spec)
    result.axes = axis_info(ax, spec)
    result.size, result.anchor = fit_plot_area(fig, ax, spec, placement)
    return result


# ----------------------------------------------------------------------------
# Shaded ranges and tolerance band
# ----------------------------------------------------------------------------

def _num(v):
    """A number from a number or text ('1,5' too), or None."""
    if v is None:
        return None
    try:
        return float(str(v).strip().replace(",", ".")) if str(v).strip() not in ("", "None") else None
    except ValueError:
        return None


def _bands(ax, data, x, value, spec):
    """Grey ranges behind the data (normal range, treatment period ...) and, on XY graphs, a band of
    ± tolerance around the mean of all values.  Returns notes for the results."""
    notes = []
    horiz = spec.horizontal and spec.kind in CATEGORICAL
    alpha = max(0.0, min(1.0, float(spec.band_alpha) / 100))

    def shade(colour):
        return dict(color=colour or "#808080", alpha=alpha, linewidth=0, zorder=0)

    def cat_pos(v, end):
        """A category name or number (1 = first) on a category axis -> its edge in axis units."""
        if v is None:
            return None
        labels = [t.get_text() for t in ((ax.get_yticklabels() if horiz else ax.get_xticklabels()))]
        if str(v).strip() in labels:
            return labels.index(str(v).strip()) + (0.5 if end else -0.5)
        f = _num(v)
        if f is None:
            raise ValueError(f"shaded X range: '{v}' is not a category of this graph")
        return f - 1 + ((0.5 if end else -0.5) if float(f).is_integer() else 0.0)

    def rng(lo, hi, axis):
        a, b = (ax.get_xlim() if axis == "x" else ax.get_ylim())
        return (lo if lo is not None else min(a, b)), (hi if hi is not None else max(a, b))

    if spec.y_band and (spec.y_band_min is not None or spec.y_band_max is not None):
        lo, hi = _num(spec.y_band_min), _num(spec.y_band_max)
        if horiz:
            lim = ax.get_xlim()
            ax.axvspan(*rng(lo, hi, "x"), **shade(spec.y_band_colour))
            ax.set_xlim(lim)
        else:
            lim = ax.get_ylim()
            ax.axhspan(*rng(lo, hi, "y"), **shade(spec.y_band_colour))
            ax.set_ylim(lim)
    if spec.x_band and (spec.x_band_min is not None or spec.x_band_max is not None):
        if spec.kind in CATEGORICAL:         # categories: names or numbers, whole categories shaded
            a, b = cat_pos(spec.x_band_min, False), cat_pos(spec.x_band_max, True)
            if horiz:
                lim = ax.get_ylim()
                ax.axhspan(*rng(a, b, "y"), **shade(spec.x_band_colour))
                ax.set_ylim(lim)
            else:
                lim = ax.get_xlim()
                ax.axvspan(*rng(a, b, "x"), **shade(spec.x_band_colour))
                ax.set_xlim(lim)
        else:
            lim = ax.get_xlim()
            ax.axvspan(*rng(_num(spec.x_band_min), _num(spec.x_band_max), "x"), **shade(spec.x_band_colour))
            ax.set_xlim(lim)
    if spec.tol_band and spec.kind in ("XY",) + CATEGORICAL and not horiz:
        categorical = spec.kind in CATEGORICAL
        xv = (np.zeros(len(data)) if categorical else pd.to_numeric(data[x], errors="coerce").to_numpy(float))
        v = pd.to_numeric(data[value], errors="coerce").to_numpy(float)
        x0 = spec.tol_x_min if spec.tol_x_min is not None and not categorical else -np.inf
        x1 = spec.tol_x_max if spec.tol_x_max is not None and not categorical else np.inf
        v = v[np.isfinite(v) & (xv >= x0) & (xv <= x1)]
        if len(v):
            m = float(v.mean())
            if spec.tol_mode == "± % of mean":
                d, how = abs(m) * spec.tol_value / 100, f"± {spec.tol_value:g} % of the mean"
            elif spec.tol_mode == "± SD of all values":
                d, how = spec.tol_value * float(v.std(ddof=1)) if len(v) > 1 else 0.0, f"± {spec.tol_value:g} SD"
            else:
                d, how = spec.tol_value, f"± {spec.tol_value:g}"
            lim, xlim = ax.get_ylim(), ax.get_xlim()
            a, b = max(x0, min(xlim)), min(x1, max(xlim))
            ax.fill_between([a, b], m - d, m + d, color="#808080", alpha=0.18, linewidth=0, zorder=0)
            if spec.tol_mean_line:
                ax.plot([a, b], [m, m], color="#606060", linewidth=spec.line_width * 0.8, linestyle="--", zorder=1)
            if spec.tol_mean_text:
                ax.annotate(f"mean {m:.3g}", (b, m), xytext=(-2, 2), textcoords="offset points", ha="right",
                            va="bottom", fontsize=spec.font_size * 0.8, color="#404040")
            ax.set_xlim(xlim)
            ax.set_ylim(min(lim[0], m - d), max(lim[1], m + d))
            out = int(((v < m - d) | (v > m + d)).sum())
            where = "" if categorical or (spec.tol_x_min is None and spec.tol_x_max is None) else \
                f" (X from {spec.tol_x_min if spec.tol_x_min is not None else 'start'} to " \
                f"{spec.tol_x_max if spec.tol_x_max is not None else 'end'})"
            notes.append(f"Tolerance band{where}: mean of all values {m:.4g} {how} → {m - d:.4g} to {m + d:.4g}; "
                         f"{out} of {len(v)} values outside.")
    return notes


# ----------------------------------------------------------------------------
# Y-axis break
# ----------------------------------------------------------------------------

def _y_break(ax, spec):
    """Leave out the Y range break_from … break_to: it is squeezed into a small white gap with break marks
    on the axis.  One axis, so brackets, statistics and fits are not affected.  Returns a note or ''."""
    from matplotlib.patches import Rectangle
    from matplotlib.ticker import FixedLocator, MaxNLocator
    from matplotlib.transforms import blended_transform_factory
    if spec.break_from is None or spec.break_to is None:
        return "Y-axis break: enter the range to leave out (from / to)."
    if spec.log_y or spec.horizontal:
        return "Y-axis break is not available with a log Y axis or horizontal graphs."
    b0, b1 = sorted((float(spec.break_from), float(spec.break_to)))
    lo, hi = ax.get_ylim()
    if not lo < b0 < b1 < hi:
        return (f"Y-axis break {b0:g}–{b1:g} is not inside the Y axis range ({lo:.3g}–{hi:.3g}); "
                "no break drawn.")
    G = min(max(float(spec.break_gap or 5.0), 0.5), 40.0) / 100      # gap, as a share of the axis
    up = float(spec.break_upper or 0.0) / 100
    if not 0.05 <= up <= 0.95:                                     # automatic: in proportion to the values
        up = (hi - b1) / ((b0 - lo) + (hi - b1))
    L = (1 - G) * (1 - up)                                         # axis share below the break
    s_lo, s_gap, s_up = L / (b0 - lo), G / (b1 - b0), (1 - L - G) / (hi - b1)

    def fwd(y):
        y = np.asarray(y, float)
        return np.where(y <= b0, (y - lo) * s_lo,
                        np.where(y >= b1, L + G + (y - b1) * s_up, L + (y - b0) * s_gap))

    def inv(t):
        t = np.asarray(t, float)
        return np.where(t <= L, lo + t / s_lo, np.where(t >= L + G, b1 + (t - L - G) / s_up, b0 + (t - L) / s_gap))

    ax.set_yscale("function", functions=(fwd, inv))
    ax.set_ylim(lo, hi)
    frac = 1 - up                                   # share of the axis below the break
    n_lo = max(1, round(5 * frac))
    if frac < 0.2:     # little room below the break: only its lowest value
        ticks = [t for t in MaxNLocator(2).tick_values(lo, b0) if lo - 1e-9 <= t <= b0][:1]
    else:
        ticks = [t for t in MaxNLocator(n_lo).tick_values(lo, b0) if lo - 1e-9 <= t <= b0]
    up = [t for t in MaxNLocator(max(2, 6 - n_lo)).tick_values(b1, hi) if b1 <= t <= hi + 1e-9]
    if frac > 0.8:
        up = up[-1:]
    ticks += up
    ax.yaxis.set_major_locator(FixedLocator(ticks))
    ax.yaxis.set_minor_locator(FixedLocator([]))
    trans = blended_transform_factory(ax.transAxes, ax.transData)
    x0 = -(spec.line_width / 72) / spec.width        # just covers the axis line, not the tick labels
    ax.add_patch(Rectangle((x0, b0), 1 - 2 * x0, b1 - b0, transform=trans, facecolor="white", edgecolor="none",
                           zorder=20, clip_on=False))
    # marks on the axis line(s); the plot area has a fixed size, so points are a fixed fraction
    dx, dy = (3 / 72) / spec.width, (2 / 72) / spec.height
    to_axes = ax.transScale + ax.transLimits
    y0, y1 = (to_axes.transform((1.0, y))[1] for y in (b0, b1))
    sides = [0.0] + ([1.0] if "right" in style_of(spec)["spines"] else [])
    kw = dict(transform=ax.transAxes, color="black", linewidth=spec.line_width, zorder=22, clip_on=False,
              solid_capstyle="projecting")
    for xs in sides:
        if spec.break_marks == "Diagonal":          # two short slashes across the axis line
            for ya in (y0, y1):
                ax.plot([xs - dx, xs + dx], [ya - dy, ya + dy], **kw)
        elif spec.break_marks == "Connected":       # the two ends of the axis line joined by a '>'
            out = 2 * dx if xs == 0 else -2 * dx
            ax.plot([xs, xs + out, xs], [y1, (y0 + y1) / 2, y0], **kw)
    return f"Y-axis break: values from {b0:g} to {b1:g} are left out of the axis."


# ----------------------------------------------------------------------------
# Plot-area sizing
# ----------------------------------------------------------------------------

PAD = 0.04   # inches of white space around everything


def _place(fig, main, box_w, box_h, x, y, w, h):
    """Put the plot area at (x, y, w, h) inches in a container of box_w × box_h inches; twin axes on the
    same rectangle, colour bars to the right."""
    twins = [a for a in fig.axes if a is not main and (main.get_shared_x_axes().joined(main, a)
                                                        or main.get_shared_y_axes().joined(main, a))]
    for a in fig.axes:
        if a is main or a in twins:
            r = (x, y, w, h)
        else:                     # colour bar
            cw = max(0.08, 0.06 * w)
            r = (x + w + 0.12, y, cw, h)
        a.set_position([r[0] / box_w, r[1] / box_h, r[2] / box_w, r[3] / box_h])


def _renderer(fig):
    canvas = fig.canvas
    if not hasattr(canvas, "get_renderer"):
        from matplotlib.backends.backend_agg import FigureCanvasAgg
        canvas = FigureCanvasAgg(fig.figure if hasattr(fig, "figure") and fig.figure is not None else fig)
    return canvas.get_renderer()


def _bottom_legend(main):
    """Put a "Bottom" legend just below the tick labels and the X axis title."""
    leg = main.get_legend()
    if leg is None or not getattr(leg, "_explot_bottom", False):
        return
    leg.set_visible(False)
    bb = main.get_tightbbox(_renderer(main.figure))
    leg.set_visible(True)
    ax_bb = main.get_window_extent()
    y = (bb.y0 - ax_bb.y0) / ax_bb.height - 0.04
    leg.set_bbox_to_anchor((0.5, y), transform=main.transAxes)


def _top_legend(main):
    """A "Top" legend goes above significance brackets that stand above the axis (a Y maximum below
    them), and a graph title above the legend."""
    leg = main.get_legend()
    if leg is None or not getattr(leg, "_explot_top", False):
        return
    r = _renderer(main.figure)
    ax_bb = main.get_window_extent(r)
    if ax_bb.height <= 0:
        return
    tops = [a.get_window_extent(r).y1 for a in main.get_children()
            if a.get_gid() == "explot:stats" and a.get_visible() and a is not leg]
    if tops:
        y = (max(tops) - ax_bb.y0) / ax_bb.height + 0.04
        if y > 1.04:
            leg.set_bbox_to_anchor((0.5, y), transform=main.transAxes)
    title = main.title
    if title.get_text() and title.get_visible():
        top = leg.get_window_extent(r).y1          # the legend box has its own padding
        main._autotitlepos = False          # matplotlib would put it back just above the axes
        title.set_y((top - ax_bb.y0) / ax_bb.height)


def axis_info(ax, spec):
    """The numeric axes of a graph, for a figure that gives several panels one range: limits, log scale,
    title and tick step.  Graphs whose axes cannot be shared (heatmaps, two Y axes, broken or lying axes,
    estimation plots) give none; category axes are left out."""
    if spec.kind in ("Heatmap", "XY two Y axes", "Estimation") or spec.y_break or spec.horizontal:
        return {}

    def one(lim, scale, label, ticks):
        lo, hi = sorted(float(v) for v in lim)
        log = scale == "log"
        t = [v for v in ticks if lo - 1e-9 * abs(hi - lo) <= v <= hi + 1e-9 * abs(hi - lo)]
        step = float(np.median(np.diff(t))) if len(t) > 1 and not log else None
        return {"lim": (lo, hi), "log": log, "label": label, "step": step}

    out = {"y": one(ax.get_ylim(), ax.get_yscale(), ax.get_ylabel(), ax.get_yticks())}
    if spec.kind not in CATEGORICAL + ("Contingency",):
        out["x"] = one(ax.get_xlim(), ax.get_xscale(), ax.get_xlabel(), ax.get_xticks())
    return out


def _hide_shared(main, spec):
    if spec.hide_y:
        main.set_ylabel("")
        main.tick_params(axis="y", which="both", labelleft=False)
    if spec.hide_x:
        main.set_xlabel("")
        main.tick_params(axis="x", which="both", labelbottom=False)


def _words(text):
    """Split at spaces, but never inside $math$."""
    out, cur, math = [], "", False
    for ch in text:
        if ch == "$":
            math = not math
        if ch == " " and not math:
            out.append(cur)
            cur = ""
        else:
            cur += ch
    return out + [cur]


def _wrap_titles(fig, main):
    """Axis titles: '\\n' typed in a title starts a new line, and a title longer than its axis is wrapped
    at the axis length (never inside $math$)."""
    r = _renderer(fig)
    for a in [main] + [o for o in fig.axes if o is not main]:
        for label, vertical in ((a.xaxis.label, False), (a.yaxis.label, True)):
            text = label.get_text()
            if not text or not label.get_visible():
                continue
            text = newlines(text)
            label.set_text(text)
            box = a.get_window_extent(r)
            room = (box.height if vertical else box.width) * 1.15

            def long(s):
                label.set_text(s)
                e = label.get_window_extent(r)
                return (e.height if vertical else e.width) > room
            lines = []
            for para in text.split("\n"):
                cur = ""
                for word in _words(para):
                    trial = f"{cur} {word}".strip()
                    if cur and long(trial):
                        lines.append(cur)
                        cur = word
                    else:
                        cur = trial
                lines.append(cur)
            label.set_text("\n".join(lines))


def _content_bbox(fig, renderer):
    """Everything drawn, in inches. Matplotlib leaves out the long direction of axis titles (for its own
    layouts), so a title longer than its axis was cut: add their full extent."""
    from matplotlib.transforms import Bbox
    boxes = [fig.get_tightbbox(renderer)]
    for a in fig.axes:
        for label in (a.xaxis.label, a.yaxis.label, a.title):
            if label.get_visible() and label.get_text():
                boxes.append(label.get_window_extent(renderer).transformed(fig.dpi_scale_trans.inverted()))
    return Bbox.union(boxes)


def fit_plot_area(fig, main, spec, placement=None):
    """The plot area is exactly spec.width × spec.height inches; the figure grows around it for tick
    labels, axis titles, legend, brackets and colour bar.  For a panel of a figure layout,
    ``placement`` = (box_w, box_h, x, y) gives the panel's box and where the plot area goes in it."""
    from matplotlib.figure import Figure
    _hide_shared(main, spec)
    w, h = spec.width, spec.height
    if placement is not None:
        bw, bh, x, y = placement
        _place(fig, main, bw, bh, x, y, w, h)
        _wrap_titles(fig, main)
        _bottom_legend(main)
        _top_legend(main)
        return (bw, bh), (x, y)
    if not isinstance(fig, Figure):
        # a sub-figure without a layout: centre the plot area
        bb = fig.bbox
        bw, bh = bb.width / fig.dpi, bb.height / fig.dpi
        x, y = max(0.0, (bw - w) / 2), max(0.0, (bh - h) / 2)
        _place(fig, main, bw, bh, x, y, min(w, bw), min(h, bh))
        return (bw, bh), (x, y)
    fig.set_layout_engine("none")
    margin = 6.0                       # measure on a big canvas, then crop to the content
    bw, bh = w + 2 * margin, h + 2 * margin
    fig.set_size_inches(bw, bh)
    _place(fig, main, bw, bh, margin, margin, w, h)
    renderer = _renderer(fig)
    _wrap_titles(fig, main)
    _bottom_legend(main)
    _top_legend(main)
    bbox = _content_bbox(fig, renderer)         # inches
    x0, y0 = bbox.x0 - PAD, bbox.y0 - PAD
    nw, nh = bbox.width + 2 * PAD, bbox.height + 2 * PAD
    fig.set_size_inches(nw, nh)
    x, y = margin - x0, margin - y0
    _place(fig, main, nw, nh, x, y, w, h)
    return (nw, nh), (x, y)
