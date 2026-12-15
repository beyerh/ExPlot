"""Every graph setting, described once: its name, default, widget and how it reaches the drawing.

The Format panels, the project files, the saved default style and the drawing code all read this
table, so a setting cannot be added in one place and forgotten in another.  ``tests/test_settings.py``
checks the panels and the drawing code against it.

Columns of ``GRAPH``:
  key      name in the saved graph state (project files, default style)
  default  value of a new graph
  widget   combo, check, text, spin, colour or data (set by the panel's own code)
  conv     how the saved value becomes the PlotSpec value (see ``CONVERT``)
  field    PlotSpec field, when it is not called like the key ("" = not drawn: window only)
  style    True if it belongs to the look, kept by Edit › Save current style as default
"""

from dataclasses import dataclass

CM = 2.54


def _float(v):
    try:
        return float(str(v).replace(",", ".")) if str(v).strip() not in ("", "None") else None
    except ValueError:
        return None


def _text(v):
    """X range limits: a number or (on a category axis) a category name; None when blank."""
    t = "" if v is None else str(v).strip()
    return None if t in ("", "None") else t


def _number(v, default):
    try:
        return float(v)
    except (TypeError, ValueError):
        return float(default)


CONVERT = {
    "same": lambda v, d: v,
    "str": lambda v, d: str(v),
    "bool": lambda v, d: bool(v),
    "float": lambda v, d: _number(v, d),
    "int": lambda v, d: int(_number(v or 0, d)),
    "opt_float": lambda v, d: _float(v),
    "opt_text": lambda v, d: _text(v),
    "percent": lambda v, d: _number(v, d) / 100,          # widget in %, drawing as a fraction
    "cm": lambda v, d: _number(v, d) / CM,                # widget in cm, drawing in inches
    "list": lambda v, d: list(v or []),
    "dict": lambda v, d: dict(v or {}),
    "point_pair": lambda v, d: (tuple(float(x) for x in v) if v and len(v) == 2 else None),
}


@dataclass(frozen=True)
class Setting:
    key: str
    default: object
    widget: str
    conv: str = "same"
    field: str = None          # None: same as key; "": not drawn
    style: bool = False

    @property
    def spec_field(self):
        return self.key if self.field is None else self.field


def _s(key, default, widget, conv=None, field=None, style=False):
    if conv is None:
        conv = {"check": "bool", "text": "str", "spin": "float", "combo": "str", "colour": "str"}.get(widget, "same")
    return Setting(key, default, widget, conv, field, style)


C, K, T, N, O, D = "combo", "check", "text", "spin", "colour", "data"
GRAPH = (
    # type and what is shown
    _s("kind", "Bar", C),
    _s("xy_display", "Mean ± error", C, style=True),
    _s("center", "Mean", C, style=True),
    _s("error", "SD", C, style=True),
    _s("show_points", True, K, style=True),
    _s("connect", False, K, field="connect_means"),
    _s("horizontal", False, K),
    _s("error_up", True, K, style=True),
    # look
    _s("style", "ExPlot", C, style=True),
    _s("palette", "Viridis", C, style=True),
    _s("palette_start", 1, N, "int", style=True),
    _s("single_color", "Black", C, style=True),
    _s("colors", {}, D, "dict"),
    _s("bar_style", "Filled", C, style=True),
    _s("point_size", 5.0, N, style=True),
    _s("line_width", 1.0, N, style=True),
    _s("legend", "Top", C, style=True),
    _s("legend_cols", 0, N, "int", style=True),
    _s("legend_pos", [], D, "point_pair"),
    _s("font", "Arial", C, style=True),
    _s("font_size", 10.0, N, style=True),
    _s("star_scale", 120, N, "percent", style=True),
    _s("bracket_spacing", "Compact", C, style=True),
    _s("size_preset", "ExPlot default (3.8 × 3.8 cm)", C, field="", style=True),
    _s("width", 3.81, N, "cm", style=True),
    _s("height", 3.81, N, "cm", style=True),
    _s("label_angle", "Auto", C, style=True),
    _s("grid", "As style", C, style=True),
    _s("frame", "As style", C, style=True),
    _s("tick_dir", "As style", C, style=True),
    _s("tick_len", 4.0, N, style=True),
    _s("minor_len", 2.0, N, style=True),
    _s("cat_ticks", "As graph type", C, style=True),
    # bars, points, error bars
    _s("bar_width", 100, N, "percent", style=True),
    _s("outline", "None", C, style=True),
    _s("cap_size", "Default", C, style=True),
    _s("error_colour", "Black", C, style=True),
    _s("point_colour", "Black", C, style=True),
    _s("point_custom", "#000000", O, style=True),
    _s("point_alpha", 55, N, "percent", style=True),
    _s("point_marker", "Circles", C, style=True),
    _s("jitter", 100, N, "percent", style=True),
    _s("violin_inner", "Quartile lines", C, style=True),
    _s("xy_markers", "Circles", C, style=True),
    _s("xy_hollow", False, K, style=True),
    _s("xy_alpha", 90, N, "percent", style=True),
    _s("xy_jitter", 0, N, "percent", style=True),
    _s("xy_line", "Solid", C, style=True),
    _s("xy_line_black", False, K, style=True),
    _s("xy_error_style", "Error bars", C, style=True),
    # labels and axes
    _s("title", "", T),
    _s("x_label", "", T),
    _s("y_label", "", T),
    _s("log_x", False, K),
    _s("log_y", False, K),
    _s("x_log_base", "10", C),
    _s("y_log_base", "10", C),
    _s("x_min", "", T, "opt_float"),
    _s("x_max", "", T, "opt_float"),
    _s("y_min", "", T, "opt_float"),
    _s("y_max", "", T, "opt_float"),
    _s("x_step", "", T, "opt_float"),
    _s("y_step", "", T, "opt_float"),
    _s("x_numbers", "Auto", C, style=True),
    _s("y_numbers", "Auto", C, style=True),
    _s("x_decimals", -1, N, "int", style=True),
    _s("y_decimals", -1, N, "int", style=True),
    _s("x_minor", -1, N, "int", style=True),
    _s("y_minor", -1, N, "int", style=True),
    _s("x_marks", [], D, "list"),
    _s("y_marks", [], D, "list"),
    _s("categories", {}, D, "dict"),
    # Y-axis break
    _s("y_break", False, K),
    _s("break_from", "", T, "opt_float"),
    _s("break_to", "", T, "opt_float"),
    _s("break_gap", 5.0, N, style=True),
    _s("break_upper", 0, N, style=True),
    _s("break_marks", "Connected", C, style=True),
    # second Y axis
    _s("y2_series", [], D, "list"),
    _s("y2_label", "", T),
    _s("y2_min", "", T, "opt_float"),
    _s("y2_max", "", T, "opt_float"),
    _s("y2_step", "", T, "opt_float"),
    _s("y2_minor", -1, N, "int"),
    _s("y2_log", False, K),
    _s("y2_marker", "Squares", C),
    _s("y2_color", "Spine, ticks and label", C),
    # shaded ranges and tolerance band
    _s("y_band", False, K),
    _s("y_band_min", "", T, "opt_float"),
    _s("y_band_max", "", T, "opt_float"),
    _s("x_band", False, K),
    _s("x_band_min", "", T, "opt_text"),
    _s("x_band_max", "", T, "opt_text"),
    _s("y_band_colour", "#808080", O, style=True),
    _s("x_band_colour", "#808080", O, style=True),
    _s("band_alpha", 15, N, style=True),
    _s("tol_band", False, K),
    _s("tol_mode", "± % of mean", C),
    _s("tol_value", 10.0, N),
    _s("tol_mean_line", True, K),
    _s("tol_mean_text", False, K),
    _s("tol_x_min", "", T, "opt_float"),
    _s("tol_x_max", "", T, "opt_float"),
    # histogram
    _s("bins", 0, N, "int"),
    _s("hist_norm", "Count", C),
    _s("hist_style", "Bars", C),
    _s("cumulative", False, K),
    _s("hist_stacked", False, K),
    _s("hist_alpha", 0, N, "int"),
    # heatmap
    _s("heat_mode", "Mean per X and group", C),
    _s("heat_cmap", "viridis", C, style=True),
    _s("heat_scale", "None", C),
    _s("heat_agg", "Mean", C),
    _s("heat_annotate", True, K),
    _s("heat_annot_size", 0.0, N),
    _s("heat_cluster", False, K),
    _s("heat_min", "", T, "opt_float"),
    _s("heat_max", "", T, "opt_float"),
    _s("heat_fmt", "Auto", C, style=True),
    _s("heat_invert", False, K),
    _s("heat_cbar_width", 5, N, "int"),
    # contingency
    _s("cont_display", "Stacked %", C),
    _s("cont_values", True, K),
    _s("cont_compare", "Overall test only", C),
    _s("cont_expected", "", T),
    _s("cont_show_p", True, K),
    # survival
    _s("surv_test", "Log-rank (Mantel-Cox)", C),
    _s("surv_percent", True, K),
    _s("surv_censor", True, K),
    _s("surv_ci", False, K),
    _s("surv_median", False, K),
    _s("surv_risk", True, K),
    _s("surv_show_p", True, K),
    # estimation
    _s("est_effect", "Mean difference", C),
    _s("est_style", "Cumming (differences below)", C),
    _s("est_level", 95.0, N),
    _s("est_resamples", 5000, N, "int"),
    _s("est_paired", False, K),
)
BY_KEY = {s.key: s for s in GRAPH}
STYLE_KEYS = tuple(s.key for s in GRAPH if s.style)


def keys(widget):
    """The keys of one widget type, in table order (the panels build their state from these)."""
    return tuple(s.key for s in GRAPH if s.widget == widget)


# settings that describe one data set, never carried over to newly opened data (the look is): axis
# titles, ranges, steps, marks, breaks and shaded ranges start automatic again
DATA_KEYS = ("title", "x_label", "y_label", "y2_label", "x_min", "x_max", "y_min", "y_max", "x_step", "y_step",
             "x_marks", "y_marks", "y_break", "break_from", "break_to", "y2_min", "y2_max", "y2_step",
             "y_band", "y_band_min", "y_band_max", "x_band", "x_band_min", "x_band_max", "tol_band",
             "tol_x_min", "tol_x_max", "heat_min", "heat_max")


def defaults():
    import copy
    return {s.key: copy.deepcopy(s.default) for s in GRAPH}


def spec_values(graph_state):
    """PlotSpec keyword arguments from a saved graph state; missing keys take their default."""
    out = {}
    for s in GRAPH:
        if s.spec_field == "":
            continue
        v = graph_state.get(s.key, s.default)
        try:
            out[s.spec_field] = CONVERT[s.conv](v, s.default)
        except (TypeError, ValueError):
            out[s.spec_field] = CONVERT[s.conv](s.default, s.default)
    return out
