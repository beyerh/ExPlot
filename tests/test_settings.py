"""The settings table (explot/settings.py) against the panels, the drawing code and the default style."""

import dataclasses
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from explot import defaults, legacy, plotting, settings  # noqa: E402

_app = None


def _panel():
    global _app
    from PySide6.QtWidgets import QApplication
    _app = QApplication.instance() or QApplication([])
    from explot.ui.panels import GraphPanel
    return GraphPanel(plotting)


def test_every_plotspec_field_is_filled():
    import pandas as pd
    from explot import state
    fields = {f.name for f in dataclasses.fields(plotting.PlotSpec)}
    from_table = {s.spec_field for s in settings.GRAPH if s.spec_field}
    assert from_table <= fields, from_table - fields
    spec = state.spec_from_state({"graph": {}}, pd.DataFrame({"a": [1]}))
    assert spec == plotting.PlotSpec(**{**dataclasses.asdict(spec)})      # it builds without errors


def test_table_defaults_draw_like_plotspec_defaults():
    """A new graph (all settings at their default) is drawn with the PlotSpec defaults."""
    values = settings.spec_values({})
    for f in dataclasses.fields(plotting.PlotSpec):
        if f.name in values and f.default is not dataclasses.MISSING:
            assert values[f.name] == f.default or (f.default is None and values[f.name] in (None, ())), \
                (f.name, values[f.name], f.default)


def test_panel_saves_exactly_the_table():
    st = _panel().state()
    assert set(st) == {s.key for s in settings.GRAPH}, set(st) ^ {s.key for s in settings.GRAPH}


def test_panel_starts_at_the_table_defaults():
    st = _panel().state()
    for s in settings.GRAPH:
        if s.key == "categories":
            continue
        assert st[s.key] == s.default, (s.key, st[s.key], s.default)


def test_panel_round_trip_of_every_setting():
    """Each setting the panel shows comes back as it was set (catches a widget missing from the table)."""
    p = _panel()
    st = p.state()
    st.update(title="T", y_min="2", tol_band=True, bar_width=80, legend_cols=2, point_custom="#123456",
              y_band_colour="#ff0000", legend_pos=[0.2, 0.3], x_band_min="b", heat_invert=True)
    p.set_state(st)
    back = p.state()
    for k in ("title", "y_min", "tol_band", "bar_width", "legend_cols", "point_custom", "y_band_colour",
              "legend_pos", "x_band_min", "heat_invert"):
        assert back[k] == st[k], (k, back[k], st[k])


def test_default_style_and_import_use_known_keys():
    keys = {s.key for s in settings.GRAPH}
    assert set(defaults.GRAPH_KEYS) <= keys
    assert {"title", "x_min", "kind", "categories"}.isdisjoint(defaults.GRAPH_KEYS)
    import inspect
    import re
    src = inspect.getsource(legacy)
    written = set(re.findall(r'^\s+"(\w+)":', src, re.M))
    unknown = {k for k in written if k not in keys and k not in (
        "x", "y", "group", "replicate", "error", "errors", "enabled", "test_type", "alternative", "anova_type",
        "posthoc_type", "grouped_analysis", "alpha_level", "comparisons", "control", "pairs", "show_ns",
        "bracket_style", "model", "params", "band", "level", "colour", "band_colour", "range", "width",
        "interpolate", "columns", "graph", "stats", "fit", "process", "y_transform", "normalize", "reference",
        "per_replicate", "sheets", "current", "layouts", "order", "names", "hidden", "value", "fixed", "shared",
        "heatmap", "rename")}     # "heatmap": a 0.8 graph type name; "rename": category names
    assert not unknown, f"the 0.8 import writes settings the table does not know: {sorted(unknown)}"


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
        except Exception as e:
            failed += 1
            import traceback
            traceback.print_exc()
            print("FAIL", t.__name__, e)
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
