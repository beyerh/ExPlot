"""Colours: named single colours (graphs without groups) and palettes (groups), built-in and your own.

As in ExPlot 0.8 the default is one colour (Black) for graphs without groups and the Viridis palette
for groups; any item can still get its own colour in the graph.  Your palettes and colours are kept
in palettes.json in the settings folder, so every graph and every project can use them.  The first
time, ExPlot 0.8's custom_colors.json and custom_palettes.json are taken over if present.
"""

import json

import seaborn as sns

from .models import config_dir

# ExPlot 0.8 defaults, in its order (the first entry is the default)
BUILTIN_COLORS = {
    "Black": "#000000", "Red": "#E74C3C", "Blue": "#3498DB", "Blueish": "#2B2FFF", "Green": "#27AE60",
    "Orange": "#E67E22", "Purple": "#8E44AD", "Gray": "#7F8C8D", "Cyan": "#00838F",
}
BUILTIN_PALETTES = {
    "Viridis": sns.color_palette("viridis").as_hex(),
    "Okabe-Ito": ["#0072B2", "#E69F00", "#009E73", "#D55E00", "#CC79A7", "#56B4E9", "#F0E442", "#000000"],
    "Tol bright": ["#4477AA", "#EE6677", "#228833", "#CCBB44", "#66CCEE", "#AA3377", "#BBBBBB"],
    "Tol muted": ["#332288", "#88CCEE", "#44AA99", "#117733", "#999933", "#DDCC77", "#CC6677", "#882255"],
    "Grayscale": sns.color_palette("gray").as_hex(),
    "Greys": ["#4d4d4d", "#969696", "#cccccc", "#252525", "#737373", "#bdbdbd", "#000000", "#e0e0e0"],
    "Black & white": ["#ffffff", "#bfbfbf", "#7f7f7f", "#3f3f3f", "#000000"],
    "Set2": sns.color_palette("Set2").as_hex(),
    "Spring Pastels": sns.color_palette("pastel").as_hex(),
    "Blue-Black": ["#2b2fff", "#000000"],
    "Black-Blue": ["#000000", "#2b2fff"],
    "Ocean": sns.color_palette("deep").as_hex(),
    "Colorblind": sns.color_palette("colorblind").as_hex(),
    "Muted": sns.color_palette("muted").as_hex(),
    "Bright": sns.color_palette("bright").as_hex(),
    "Dark": sns.color_palette("dark").as_hex(),
    "Plasma": sns.color_palette("plasma").as_hex(),
    "Inferno": sns.color_palette("inferno").as_hex(),
    "Paired": sns.color_palette("Paired").as_hex(),
    "Publication": ["#4878D0", "#EE854A", "#6ACC64", "#D65F5F", "#956CB4", "#8C613C", "#DC7EC0", "#797979"],
    "Nature": ["#1F77B4", "#FF7F0E", "#2CA02C", "#D62728", "#9467BD", "#8C564B", "#E377C2", "#7F7F7F"],
    "Scientific": ["#3182bd", "#e6550d", "#31a354", "#756bb1", "#636363", "#6baed6", "#fd8d3c", "#74c476"],
    "Earth Tones": ["#5A8F29", "#8F5F2A", "#0F728F", "#8F2F0F", "#474A51", "#8F8F8F", "#291F19", "#598F8F"],
    "High Contrast": ["#E69F00", "#56B4E9", "#009E73", "#F0E442", "#0072B2", "#D55E00", "#CC79A7", "#000000"],
    "Blues": sns.color_palette("Blues_r", 8).as_hex(),
    "Reds": sns.color_palette("Reds_r", 8).as_hex(),
}
DEFAULT_COLOR = "Black"
DEFAULT_PALETTE = "Viridis"
PER_CATEGORY = "Palette (one per category)"   # graphs without groups: colour each category from the palette


def path():
    return config_dir() / "palettes.json"


def _old_explot_dir():
    from pathlib import Path
    import os
    import sys
    if sys.platform == "darwin":
        return Path.home() / "Library" / "Application Support" / "ExPlot"
    if os.name == "nt":
        return Path(os.environ.get("APPDATA", Path.home())) / "ExPlot"
    return Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config")) / "ExPlot"


def _read(p):
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def _hex(c):
    from matplotlib.colors import to_hex
    try:
        return to_hex(c)
    except (ValueError, TypeError):
        return None


def load_user():
    """{"colors": {name: hex}, "palettes": {name: [hex, ...]}}: your own (and ExPlot 0.8's) entries."""
    d = _read(path())
    if d is None:
        d = {"colors": {}, "palettes": {}}
        old = _old_explot_dir()
        for key, fname in (("colors", "custom_colors.json"), ("palettes", "custom_palettes.json")):
            o = _read(old / fname)
            if isinstance(o, dict):
                for name, v in o.items():
                    if key == "colors":
                        h = _hex(v)
                        if h and BUILTIN_COLORS.get(name, "").lower() != h:
                            d["colors"][name] = h
                    elif isinstance(v, list):
                        cols = [h for h in (_hex(c) for c in v) if h]
                        if cols and [c.lower() for c in BUILTIN_PALETTES.get(name, [])] != cols:
                            d["palettes"][name] = cols
        if d["colors"] or d["palettes"]:
            save_user(d)
    return {"colors": dict(d.get("colors", {})), "palettes": dict(d.get("palettes", {}))}


def save_user(d):
    p = path()
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump({"colors": d.get("colors", {}), "palettes": d.get("palettes", {})}, f, indent=1)


def colors():
    """All single colours: your own override built-ins of the same name."""
    return {**BUILTIN_COLORS, **load_user()["colors"]}


def palettes():
    return {**BUILTIN_PALETTES, **load_user()["palettes"]}


def palette(name):
    return palettes().get(name) or BUILTIN_PALETTES[DEFAULT_PALETTE]


def color(name):
    """A colour by name, or the value itself if it is already a colour (#rrggbb)."""
    c = colors().get(name)
    return c or _hex(name) or BUILTIN_COLORS[DEFAULT_COLOR]
