"""Open ExPlot 0.8 project files (.explt): JSON with the settings and the embedded data.

The data become one sheet, the settings that ExPlot knows are translated, and a
list of notes says what could not be carried over.  The file is only read (no code runs).
"""

import json
import math

import pandas as pd

from .state import CM

SUFFIX = ".explt"

_KINDS = {"bar": "Bar", "box": "Box", "violin": "Violin", "xy": "XY", "histogram": "Histogram",
          "heatmap": "Heatmap"}
_LEGEND = {"outside top": "Top", "outside right": "Right", "best": "Inside (best)", "upper left": "Upper left",
           "upper right": "Upper right", "lower left": "Lower left", "lower right": "Lower right"}
_ANGLE = {"vertical": "Vertical", "horizontal": "Horizontal", "angled": "Angled"}


def _num(v, default=None):
    try:
        f = float(str(v).replace(",", "."))
        return f if math.isfinite(f) else default
    except (TypeError, ValueError):
        return default


def _hex(v):
    """A matplotlib colour name of ExPlot 0.8 ('gray') as #rrggbb."""
    from matplotlib.colors import to_hex
    try:
        return to_hex(str(v).strip() or "gray")
    except ValueError:
        return "#808080"


def _xband(v, kind):
    """ExPlot 0.8 put category k at x = k - 1 (0-based); ExPlot counts categories from 1."""
    t = _text(v)
    if t and kind in ("Bar", "Box", "Violin", "Scatter dot"):
        f = _num(t)
        if f is not None:
            return f"{f + 1:g}"
    return t


def _text(v):
    return "" if v is None else str(v)


def _base(v):
    v = str(v or "10").strip()
    return "e" if v in ("e", "ln", "2.718") else ("2" if v in ("2", "2.0") else "10")


def _minor(v):
    try:
        return max(0, min(9, int(float(v))))
    except (TypeError, ValueError):
        return -1


def _marks(text):
    """ExPlot 0.8 custom marks 'pos|label|flags, ...' (flags: l = line, c = own label) -> [[pos, label, line]]."""
    out = []
    for raw in str(text or "").split(","):
        parts = [p.strip() for p in raw.split("|")] + ["", ""]
        if not parts[0]:
            continue
        flags = parts[2]
        out.append([parts[0], parts[1] if "c" in flags else "", "l" in flags])
    return out


def _frame(d):
    """DataFrame.to_dict() ({column: {index: value}}) back to a frame in the original row order."""
    df = pd.DataFrame(d)
    try:
        df.index = df.index.astype(int)
        df = df.sort_index()
    except (TypeError, ValueError):
        pass
    return df.reset_index(drop=True)


def _grouped_analysis(old, df, columns, notes):
    """The correction across categories that reproduces what the old version computed. ExPlot 0.8's
    "corrected across categories" adjusted only the two-group t-tests across categories (post-hoc tests of 3 or
    more groups stayed within their category); versions before 0.8 never corrected across categories."""
    from .core import stats as core_stats
    old = str(old or "")
    if old.startswith("Two-way"):                      # 0.8: "Two-way ANOVA + Šídák multiple comparisons"
        return core_stats.GROUPED_TWO_WAY
    if "Holm" not in old and "corrected across" not in old:
        return core_stats.GROUPED_SEPARATE_RAW          # "(uncorrected)", or before 0.8: never corrected
    x, hue = columns.get("x"), columns.get("group")
    sizes = []
    if x in df.columns and hue in df.columns:
        sizes = df.dropna(subset=[x, hue]).groupby(x)[hue].nunique().tolist()
    if sizes and min(sizes) >= 3:
        notes.append("Statistics: ExPlot 0.8 corrected only two-group tests across categories, so the post-hoc "
                     "tests here are corrected within each category, as before (Statistics › Grouped data).")
        return core_stats.GROUPED_SEPARATE_RAW
    if sizes and max(sizes) >= 3:
        notes.append("Statistics: ExPlot 0.8 corrected only the two-group tests across categories; now all "
                     "comparisons are corrected across categories (Holm-Šídák), so some p-values of the "
                     "categories with 3 or more groups are larger than before (Statistics › Grouped data).")
    return core_stats.GROUPED_SEPARATE_HOLM


def load(path):
    """Returns (book, state, source, notes)."""
    with open(path, encoding="utf-8") as f:
        s = json.load(f)
    if not isinstance(s, dict) or "plot_kind" not in s:
        raise ValueError("This is not an ExPlot project file.")
    emb = s.get("embedded_data") or {}
    raw = emb.get("raw_dataframe") or emb.get("modified_dataframe")
    if not raw:
        raise ValueError("This ExPlot project has no embedded data (saved by an old version). Open the data "
                         f"file {s.get('excel_file') or ''} instead.")
    df = _frame(raw)
    sheet = _text(s.get("sheet")) or "Data"
    notes = []
    cols = s.get("columns", {})
    group = _text(cols.get("group"))
    columns = {"x": _text(cols.get("x_axis")), "y": [str(c) for c in cols.get("y_axis", []) if str(c) in df.columns],
               "group": group if group and group != "None" and group in df.columns else "(none)",
               "replicate": "(none)", "error": "(none)"}

    ap, ax, eb = s.get("appearance", {}), s.get("axis", {}), s.get("error_bars", {})
    col, lg, xy = s.get("colors", {}), s.get("legend", {}), s.get("xy_plot", {})
    ticks, brk = s.get("axis_ticks", {}), s.get("yaxis_break", {})
    kind = _KINDS.get(_text(s.get("plot_kind")).lower(), "Bar")
    y2 = {}
    if kind == "XY" and ax.get("use_secondary_y") and ax.get("secondary_y_cols"):
        kind = "XY two Y axes"
        y2 = {"y2_series": [c.strip() for c in str(ax["secondary_y_cols"]).split(",") if c.strip()],
              "y2_label": _text(ax.get("secondary_y_label"))}
        notes.append("Secondary Y axis: opened as the graph type 'XY two Y axes' (Axes tab › Second Y axis).")
    style = "ExPlot"
    hg, vg = bool(ap.get("show_hgrid")), bool(ap.get("show_vgrid"))
    look = {"frame": "Box" if ap.get("show_frame") else "Left and bottom",
            "grid": "Both" if hg and vg else ("Horizontal lines" if hg else ("Vertical lines" if vg else "None")),
            "x_log_base": _base(ax.get("x_log_base")), "y_log_base": _base(ax.get("y_log_base"))}
    w_in, h_in = _num(ap.get("plot_width"), 1.5), _num(ap.get("plot_height"), 1.5)
    graph = {
        "kind": kind, "style": style, "font_size": _num(ap.get("font_size"), 10), "line_width": _num(ap.get("line_width"), 1.0),
        "width": round(w_in * CM, 2), "height": round(h_in * CM, 2), "size_preset": "Custom",
        "horizontal": bool(ap.get("swap_axes")) and kind in ("Bar", "Box", "Violin"),
        "point_size": _num(ap.get("strip_size"), 5.0), "point_alpha": round(100 * _num(ap.get("strip_alpha"), 0.55)),
        "bar_width": round(100 * _num(ap.get("bar_gap_multiplier"), 0.75) / 0.75),
        "x_label": _text(ax.get("x_label")), "y_label": _text(ax.get("y_label")),
        "label_angle": _ANGLE.get(_text(ax.get("x_orientation")).lower(), "Vertical"),
        "x_min": _text(ax.get("x_min")), "x_max": _text(ax.get("x_max")),
        "y_min": _text(ax.get("y_min")), "y_max": _text(ax.get("y_max")),
        "x_step": _text(ticks.get("x_interval")), "y_step": _text(ticks.get("y_interval")),
        "log_x": bool(ax.get("x_log")), "log_y": bool(ax.get("y_log")),
        "y_band": bool(ax.get("yband_enable")), "y_band_min": _text(ax.get("yband_min")),
        "y_band_max": _text(ax.get("yband_max")),
        "x_band": bool(ax.get("xband_enable")), "x_band_min": _xband(ax.get("xband_min"), kind),
        "x_band_max": _xband(ax.get("xband_max"), kind),
        "y_band_colour": _hex(ax.get("yband_color")), "x_band_colour": _hex(ax.get("xband_color")),
        "band_alpha": round(100 * _num(ax.get("yband_alpha") if ax.get("yband_enable") or not ax.get("xband_enable")
                                       else ax.get("xband_alpha"), 0.15)),
        "error": eb.get("errorbar_type", "SD") if eb.get("errorbar_type") in ("SD", "SEM", "95% CI") else "SD",
        "error_colour": "Black" if eb.get("errorbar_black", True) else "Group colour",
        "cap_size": {"Narrow": "Narrow", "Wide": "Wide", "Wider": "Wider", "None": "None"}.get(
            eb.get("errorbar_capsize"), "Default"),
        "error_up": bool(eb.get("upward_errorbar", True)), "show_points": bool(eb.get("show_stripplot", True)),
        "outline": ({"black": "Black", "gray": "Grey", "grey": "Grey", "white": "None"}
                    .get(_text(col.get("outline_color")).lower(), "Black") if col.get("bar_outline") else "None"),
        "point_colour": ("Custom" if col.get("strip_color_mode") == "Custom" else
                         "Black" if col.get("strip_black", True) or col.get("strip_color_mode") == "Black"
                         else "Group colour"),
        "point_custom": _text(ap.get("strip_custom_color")) or "#000000",
        "legend": "None" if not lg.get("visible", True) else _LEGEND.get(_text(lg.get("position")), "Top"),
        "legend_cols": int(_num(lg.get("ncol"), 0) or 0),
        "xy_markers": ({"o": "Circles", "s": "Squares", "^": "Triangles", "D": "Diamonds"}
                       .get(_text(xy.get("marker_symbol")) or "o", "Circles")
                       if xy.get("marker_mode", "Single") == "Single" else "Different shapes"),
        "xy_hollow": not xy.get("filled", True),
        **look,
        "point_marker": {"s": "Squares", "^": "Triangles", "D": "Diamonds"}.get(_text(ap.get("strip_marker")),
                                                                               "Circles"),
        "violin_inner": "Box" if ax.get("violin_inner_box", True) else "None",
        **y2,
        "xy_line": {"dashed": "Dashed", "dotted": "Dotted", "dashdot": "Dash-dot"}.get(_text(xy.get("line_style")),
                                                                                        "Solid"),
        "xy_line_black": bool(xy.get("line_black")),
        "xy_error_style": "Shaded band" if xy.get("draw_band") else "Error bars",
        "xy_display": "Mean ± error" if xy.get("show_mean", True) else "All points",
        "connect": bool(xy.get("connect")),
        "tol_band": bool(xy.get("tolerance_band")),
        "tol_mode": "± fixed value" if xy.get("tolerance_mode") == "fixed" else "± % of mean",
        "tol_value": _num(xy.get("tolerance_fixed_value") if xy.get("tolerance_mode") == "fixed"
                          else xy.get("tolerance_value"), 10.0),
        "tol_mean_line": bool(xy.get("tolerance_show_mean_line")),
        "tol_mean_text": bool(xy.get("tolerance_show_mean_text")),
        "tol_x_min": _text(xy.get("tolerance_xmin")), "tol_x_max": _text(xy.get("tolerance_xmax")),
        "y_break": bool(brk.get("enabled")), "break_from": _text(brk.get("break_min")),
        "break_to": _text(brk.get("break_max")),
        "break_gap": min(30, max(1, round(_num(brk.get("gap"), 0.07) * 100 * 0.6))),   # their gap was between two axes
        "break_upper": round(_num(brk.get("ratio"), 0.5) * 100),
        "break_marks": "Diagonal" if _text(brk.get("marker_style")) == "Diagonal" else "Connected",
        "x_minor": _minor(ticks.get("x_minor")), "y_minor": _minor(ticks.get("y_minor")),
        "x_marks": _marks(ax.get("custom_x_marks")), "y_marks": _marks(ax.get("custom_y_marks")),
    }
    if xy.get("precomputed_error") and xy.get("error_col") in df.columns:
        columns["error"] = xy["error_col"]
    if xy.get("precomputed_error") and xy.get("error_col_map"):
        try:
            m = xy["error_col_map"]
            m = json.loads(m) if isinstance(m, str) else dict(m)
            columns["errors"] = {str(k): str(v) for k, v in m.items() if k in df.columns and v in df.columns}
        except (ValueError, TypeError):
            pass
    hist = s.get("histogram", {})
    if kind == "Histogram":
        graph.update(bins=int(_num(hist.get("bins"), 0) or 0),
                     hist_norm="Density" if hist.get("density") else "Count",
                     hist_style="Bars + density curve" if hist.get("kde") else "Bars",
                     hist_stacked=bool(hist.get("stacked")),
                     hist_alpha=int(round(_num(hist.get("alpha"), 0.7) * 100)))
    hm = s.get("heatmap", {})
    if kind == "Heatmap":
        graph.update(heat_mode="Correlation (Pearson)" if hm.get("mode", "correlation") == "correlation"
                     else "Mean per X and group",
                     heat_annotate=bool(hm.get("annot", True)), heat_min=_text(hm.get("vmin")),
                     heat_max=_text(hm.get("vmax")), heat_invert=bool(hm.get("cmap_invert")),
                     heat_agg={"median": "Median", "sum": "Sum", "count": "Count"}.get(
                         _text(hm.get("aggfunc")).lower(), "Mean"),
                     heat_annot_size=_num(hm.get("annot_fontsize"), 0),
                     heat_cbar_width=int(round(_num(hm.get("cbar_width"), 5))))
        cmap = _text(hm.get("cmap"))
        graph["heat_cmap"] = {"coolwarm": "coolwarm (diverging)", "RdBu_r": "RdBu_r (diverging)"}.get(cmap, cmap) \
            if cmap else "viridis"
    # categories: renames, order, excluded values
    renames = s.get("x_axis_renames") or emb.get("xaxis_renames") or {}
    order = s.get("x_axis_order") or emb.get("xaxis_order") or []
    hidden = emb.get("excluded_x_values") or []
    xc = columns.get("x")
    if not order and kind in ("Bar", "Box", "Violin") and not graph.get("horizontal") and xc in df.columns:
        # ExPlot 0.8 drew these categories sorted as text unless an order was set (ExPlot 1.0 keeps the sheet's
        # order): keep the old graph's look
        levels = [v for v in pd.unique(df[xc]) if not pd.isna(v)]
        nums = pd.to_numeric(pd.Series(levels, dtype=object), errors="coerce")
        order = ([v for _, v in sorted(zip(nums.tolist(), levels), key=lambda p: p[0])] if nums.notna().all()
                 else sorted(levels, key=str))
        if [str(v) for v in order] == [str(v) for v in levels]:
            order = []                  # already in that order: nothing to store
    if renames or order or hidden:
        graph["categories"] = {"x": {"order": [str(o) for o in order], "hidden": [str(h) for h in hidden],
                                     "rename": {str(k): str(v) for k, v in renames.items()}}}
    graph = {k: v for k, v in graph.items() if v is not None}

    st = s.get("statistics", {})
    stats = {"enabled": bool(st.get("use_stats")), "show_ns": True}
    from .core import stats as core_stats
    current = {"test_type": core_stats.TTEST_OPTIONS, "anova_type": core_stats.ANOVA_OPTIONS,
               "posthoc_type": core_stats.POSTHOC_OPTIONS}
    for old, new in (("ttest_type", "test_type"), ("anova_type", "anova_type"), ("posthoc_type", "posthoc_type")):
        if not st.get(old):
            continue
        if st[old] in current[new]:
            stats[new] = st[old]
        else:       # only analyses this version offers: an option it no longer has falls back to the default
            notes.append(f"Statistics: '{st[old]}' is not offered any more; the default "
                         f"'{core_stats.DEFAULT_SETTINGS.get(new, '')}' is used (Format › Statistics).")
    stats["grouped_analysis"] = _grouped_analysis(st.get("grouped_analysis"), df, columns, notes)
    if st.get("ttest_alternative") in ("two-sided", "less", "greater"):
        stats["alternative"] = st["ttest_alternative"]
    if _num(st.get("alpha_level")):
        stats["alpha_level"] = _num(st.get("alpha_level"))

    ft = s.get("xy_fitting", {})
    fit = {"enabled": bool(ft.get("use_fitting")) and kind == "XY"}
    if ft.get("fitting_model"):
        fit["model"] = ft["fitting_model"]
        fixed = list(ft.get("fixed") or [])
        fit["params"] = {str(n): {"start": _num(v), "fixed": bool(fixed[i]) if i < len(fixed) else False,
                                  "shared": False} for i, (n, v) in enumerate(ft.get("parameters") or [])}
    if ft.get("use_black_lines"):
        fit["colour"] = "Black"
    if ft.get("use_black_bands"):
        fit["band_colour"] = "Black"
    for old, new in (("fitting_ci", "band"), ("fitting_level", "level")):
        if ft.get(old):
            fit[new] = ft[old]
    if ft.get("fitting_model") and ft.get("fitting_models", {}).get(ft["fitting_model"]) and \
            ft["fitting_model"] not in _builtin_names():
        notes.append(f"The fit model '{ft['fitting_model']}' is a model of your own: import it under Curve fit › "
                     "Models… › Import (from ExPlot's fitting_models.json) to use it.")
    from . import palettes as pal_lib
    for key, name, known in (("palette", col.get("palette"), pal_lib.palettes()),
                             ("single_color", col.get("single_color"), pal_lib.colors())):
        if name and name in known:
            graph[key] = name
        elif name:
            notes.append(f"Colours: '{name}' is not among your palettes and colours, so the default is used. "
                         "Add it under Format › Graph › Colours › Manage.")
    if isinstance(emb.get("modified_dataframe"), dict) and emb.get("raw_dataframe") and \
            emb["modified_dataframe"] != emb["raw_dataframe"]:
        notes.append("The data were edited in ExPlot; the original data were opened.")
    state = {"current": sheet, "sheets": {sheet: {"columns": columns, "graph": graph, "stats": stats, "fit": fit,
                                                  "process": {}}}}
    source = _text(s.get("excel_file"))
    return {sheet: df}, state, source, notes


def _builtin_names():
    from . import models
    try:
        return set(models.builtin_models())
    except Exception:
        return set()
