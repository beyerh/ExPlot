"""Small helpers shared by the graph types in this package."""

import numpy as np

from ..core import stats as st


def stars(p, spec):
    return st.pval_to_annotation(p, float(spec.stats_settings.get("alpha_level", 0.05)))


def bracket(ax, x1, x2, y, text, spec, tick=None):
    """A significance bracket from x1 to x2 at height y (data units) with its label above."""
    lo, hi = ax.get_ylim()
    tick = tick if tick is not None else 0.02 * (hi - lo)
    ax.plot([x1, x1, x2, x2], [y - tick, y, y, y - tick], color="black", linewidth=spec.line_width,
            clip_on=False, zorder=25)
    ax.text((x1 + x2) / 2, y + 0.004 * (hi - lo), text, ha="center", va="bottom", clip_on=False, zorder=25,
            fontsize=spec.font_size * (spec.star_scale if text.strip("*") == "" or text == "ns" else 0.9))


def holm(p):
    p = [x for x in p]
    return list(st._holm_sidak(p)) if p else []


def levels(series, cfg=None):
    """Levels in the drawn order, honouring the category settings (order, hidden, renamed)."""
    from ..plotting import ordered
    return ordered(st._level_order(series), cfg)


def table(headers, rows, indent="  "):
    widths = [max(len(str(h)), *(len(str(r[i])) for r in rows)) for i, h in enumerate(headers)] if rows else \
        [len(h) for h in headers]
    fmt = indent + "  ".join(f"{{:<{w}}}" if i == 0 else f"{{:>{w}}}" for i, w in enumerate(widths))
    return [fmt.format(*headers)] + [fmt.format(*[str(c) for c in r]) for r in rows]


def finite(v):
    v = np.asarray(v, dtype=float)
    return v[np.isfinite(v)]
