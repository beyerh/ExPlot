"""Curve-fitting model library: built-in models plus the user's own models.

Built-in models ship with the app and are read-only (so they can be updated);
user models live in a JSON file in the user's config folder, in the same format
as ExPlot's fitting_models.json, so ExPlot model files can be imported.
"""

import json
import os
import sys
from pathlib import Path

from .core import fitting


def config_dir():
    if sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    elif os.name == "nt":
        base = Path(os.environ.get("APPDATA", Path.home()))
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config"))
    new = base / "ExPlot1"               # apart from ExPlot 0.8's "ExPlot" folder: both can be installed
    old = base / "ExPlotNext"            # the folder of the 1.0 prototype
    if old.is_dir() and not new.exists():
        try:
            import shutil
            shutil.copytree(old, new)
        except OSError:
            pass
    return new


def user_models_path():
    return config_dir() / "user_models.json"


def builtin_models():
    with open(Path(__file__).parent / "core" / "models.json", encoding="utf-8") as f:
        return json.load(f)


def load_user_models(path=None):
    path = Path(path or user_models_path())
    if not path.exists():
        return {}
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return {k: v for k, v in data.items() if validate(v) == ""}
    except Exception:
        return {}


def save_user_models(models, path=None):
    path = Path(path or user_models_path())
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(models, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)


def load_all(path=None):
    """(all models, names of built-in models). A user model never replaces a built-in one."""
    builtin = builtin_models()
    user = {k: v for k, v in load_user_models(path).items() if k not in builtin}
    return {**builtin, **user}, set(builtin)


def validate(model):
    """'' if the model is usable, otherwise the reason."""
    try:
        params = model.get("parameters") or []
        names = [str(p[0]).strip() for p in params]
        if not names:
            return "Add at least one parameter."
        if len(set(names)) != len(names):
            return "Parameter names must be unique."
        for p in params:
            float(p[1])
        if not fitting.formula_rhs(model.get("formula", "")):
            return "The formula must have the form  y = …"
        fitting.build_model_function(model["formula"], names)
        return ""
    except Exception as e:
        return str(e)


def parse_parameters(text):
    """'A, 1' per line -> [["A", 1.0], ...]; raises ValueError with a readable message."""
    params = []
    for n, line in enumerate(str(text).splitlines(), 1):
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in line.replace(";", ",").split(",")]
        name = parts[0]
        if not name.isidentifier():
            raise ValueError(f"Line {n}: '{name}' is not a valid parameter name.")
        try:
            value = float(parts[1]) if len(parts) > 1 and parts[1] else 1.0
        except ValueError:
            raise ValueError(f"Line {n}: '{parts[1]}' is not a number.") from None
        params.append([name, value])
    return params


def import_models(path, existing):
    """Read a model file (ExPlot 0.8 or ExPlot 1 format). Returns ({name: model}, skipped names)."""
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("Not a model file.")
    new, skipped = {}, []
    for name, model in data.items():
        if not isinstance(model, dict) or validate(model):
            skipped.append(name)
            continue
        if name in existing and existing[name].get("formula") == model.get("formula") \
                and existing[name].get("parameters") == model.get("parameters"):
            continue   # identical (e.g. a built-in model)
        final = name
        while final in existing or final in new:
            final += " (imported)"
        new[final] = {"description": model.get("description", ""), "formula": model["formula"],
                      "parameters": [[str(p[0]), float(p[1])] for p in model["parameters"]]}
    return new, skipped
