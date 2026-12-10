"""Your own default style: saved once, used for every new graph (as ExPlot's preferences).

Only the look and the test choices are saved, never columns, labels, axis ranges or categories.
"""

import json

from . import settings
from .models import config_dir

GRAPH_KEYS = settings.STYLE_KEYS
STATS_KEYS = ("enabled", "test_type", "alternative", "anova_type", "posthoc_type", "grouped_analysis",
              "alpha_level", "show_ns", "bracket_style")


def path():
    return config_dir() / "default_style.json"


def load():
    try:
        with open(path(), encoding="utf-8") as f:
            d = json.load(f)
        return {"graph": dict(d.get("graph", {})), "stats": dict(d.get("stats", {}))}
    except (OSError, ValueError):
        return {"graph": {}, "stats": {}}


def save(graph_state, stats_state):
    d = {"graph": {k: graph_state[k] for k in GRAPH_KEYS if k in graph_state},
         "stats": {k: stats_state[k] for k in STATS_KEYS if k in stats_state}}
    p = path()
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(d, f, indent=1, ensure_ascii=False)
    return d


def clear():
    try:
        path().unlink()
    except FileNotFoundError:
        pass
