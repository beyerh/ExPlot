"""Saved graph settings (as stored in projects and layouts) -> PlotSpec.

The window, project files and figure layouts all use this one function, so a
graph looks the same wherever it is drawn.  ``state`` has the sections
``columns``, ``graph``, ``stats``, ``fit`` and ``process`` written by the panels.
"""

from . import curvefit, plotting
from . import settings as settings_lib
from .core import stats as st

CM = settings_lib.CM
STARS_STYLE = "Stars above groups (vs control)"


_float, _text = settings_lib._float, settings_lib._text


def spec_from_state(state, df):
    c = state.get("columns", {})
    g = state.get("graph", {})
    s = state.get("stats", {})
    f = state.get("fit", {})
    p = state.get("process", {})
    cols = {str(k): k for k in df.columns}
    kind = g.get("kind", "Bar")

    def col(name):
        return cols.get(str(name), "") if name not in (None, "", "(none)") else ""

    settings = {k: s[k] for k in ("test_type", "alternative", "anova_type", "posthoc_type", "grouped_analysis",
                                  "alpha_level", "comparisons", "control", "pairs", "ref_value",
                                  "one_sample_test", "wilcoxon_zeros", "two_way_family", "log_scale") if k in s}
    fit = None
    if kind == "XY" and f.get("enabled"):
        fit = curvefit.FitOptions(model=f.get("model", ""), params=f.get("params", {}),
                                  band=f.get("band", "Confidence band"), level=f.get("level", "95%"),
                                  curve_colour=f.get("colour", "Group colours"),
                                  band_colour=f.get("band_colour", "Same as curve"),
                                  curve_range=f.get("range", "Data range"), line_width=float(f.get("width", 1.6)),
                                  interpolate=f.get("interpolate", ""),
                                  weighting=f.get("weighting", curvefit.WEIGHTINGS[0]),
                                  compare=f.get("compare", ""))
    return plotting.PlotSpec(
        **settings_lib.spec_values(g),
        x=col(c.get("x")), y=[cols[y] for y in c.get("y", []) if y in cols],
        group=col(c.get("group")), replicate=col(c.get("replicate")), error_col=col(c.get("error")),
        error_cols={y: e for y, e in (c.get("errors") or {}).items() if y in cols and e in cols},
        stats=bool(s.get("enabled", True)) and kind in plotting.CATEGORICAL, show_ns=s.get("show_ns", False),
        stars_above=(s.get("comparisons") == st.COMPARE_CONTROL and s.get("bracket_style") == STARS_STYLE)
        or s.get("comparisons") == st.COMPARE_VALUE,
        stats_settings=settings, fit=fit,
        y_transform=p.get("y_transform", "None"), normalize=p.get("normalize", "None"),
        norm_ref=p.get("reference", ""), norm_per_replicate=p.get("per_replicate", True),
    )
