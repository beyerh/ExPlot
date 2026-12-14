"""Calculated values: a short formula over named values (the reads of a plate, the columns of a sheet), e.g.
``Firefly / Renilla * 100`` or ``([Raw Data (405)] - [Blank]) / [mCherry]``.

Names that are valid Python names can be written as they are; any name can be written in square brackets
or backticks (case is ignored). Only arithmetic, comparisons, numbers and the math functions of model
formulas (log, log10, sqrt, exp, abs, min, max, where …) are allowed, so a formula in a shared project
cannot run code."""
import ast
import re

import numpy as np

from explot.core.fitting import _check_formula, _formula_functions

_QUOTED = re.compile(r"\[([^\[\]]+)\]|`([^`]+)`")


def _norm(name):
    return re.sub(r"\s+", " ", str(name)).strip().lower()


def prepare(expr, names):
    """(python expression, {identifier: name}) for ``expr`` over ``names``; ValueError if it is not usable."""
    expr = (expr or "").strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    if not expr:
        raise ValueError("Write a formula, e.g. Firefly / Renilla * 100.")
    lookup = {}
    for n in names:
        lookup.setdefault(_norm(n), n)
    used = {}

    def ident(name):
        for k, v in used.items():
            if v == name:
                return k
        k = f"_v{len(used)}"
        used[k] = name
        return k

    def quoted(m):
        key = _norm(m.group(1) or m.group(2))
        if key not in lookup:
            raise ValueError(f"unknown name '{(m.group(1) or m.group(2)).strip()}'. Available: "
                             + ", ".join(f"[{n}]" for n in names[:12]) + (" …" if len(names) > 12 else ""))
        return ident(lookup[key])
    py = _QUOTED.sub(quoted, expr)
    funcs, consts = _formula_functions()
    try:
        tree = ast.parse(py, mode="eval")
    except SyntaxError as e:
        raise ValueError(f"invalid formula: {e.msg}") from None
    # bare names: a value if one is called so (case ignored), else a function or constant
    for node in ast.walk(tree):
        if isinstance(node, ast.Name) and node.id not in used and node.id not in ("np", "numpy", "math"):
            key = _norm(node.id)
            if key in lookup and node.id not in funcs:
                node.id = ident(lookup[key])
            elif node.id not in funcs and node.id not in consts:
                raise ValueError(f"unknown name '{node.id}'. Available: "
                                 + ", ".join(f"[{n}]" for n in names[:12]) + (" …" if len(names) > 12 else "")
                                 + ". Write names with spaces or brackets in [ ].")
    _check_formula(tree, set(used), funcs, consts)
    return tree, used


def evaluate(expr, values):
    """The formula ``expr`` over ``values`` ({name: number, array or Series of equal length}): a float array
    (or Series, with the index of the first Series used); inf (division by zero) becomes NaN."""
    import types
    tree, used = prepare(expr, list(values))
    funcs, consts = _formula_functions()
    module = types.SimpleNamespace(**funcs)
    env = {"__builtins__": {}, **funcs, **consts, "np": module, "numpy": module, "math": module}
    local = {k: values[v] for k, v in used.items()}
    with np.errstate(all="ignore"):
        out = eval(compile(ast.fix_missing_locations(tree), "<formula>", "eval"), env, local)  # noqa: S307
    import pandas as pd
    index = next((v.index for v in local.values() if isinstance(v, pd.Series)), None)
    arr = np.asarray(out, dtype=float)
    if arr.ndim == 0 and index is not None:
        arr = np.full(len(index), float(arr))
    arr = np.where(np.isfinite(arr), arr, np.nan)
    return pd.Series(arr, index=index) if index is not None and arr.ndim == 1 else arr


def names_used(expr, names):
    """The names of ``names`` that ``expr`` uses (in order of first use)."""
    return list(prepare(expr, list(names))[1].values())


def apply_columns(df, formulas):
    """``df`` with its calculated columns (``formulas`` {column: formula}, in order) computed from the other
    columns (text counts as empty). A missing column is added at the end. Returns (frame, {column: error})."""
    import pandas as pd
    out = df.copy()
    errors = {}
    for col, expr in (formulas or {}).items():
        values = {str(c): pd.to_numeric(out[c], errors="coerce") for c in out.columns if str(c) != str(col)}
        try:
            res = evaluate(expr, values) if values else None
            if res is None:
                raise ValueError("no columns to calculate from")
            res = pd.Series(np.asarray(res, dtype=float), index=out.index)
        except (ValueError, TypeError, ZeroDivisionError) as e:
            errors[col] = str(e)
            res = pd.Series(np.nan, index=out.index)
        out[col] = res
    return out, errors


def rename_in(expr, old, new):
    """``expr`` with the column ``old`` renamed ``new`` (written as [new] where it is not a plain name)."""
    rep = new if str(new).isidentifier() else f"[{new}]"
    expr = re.sub(r"\[\s*" + re.escape(str(old)) + r"\s*\]|`" + re.escape(str(old)) + "`", lambda m: rep, expr,
                  flags=re.I)
    if str(old).isidentifier():
        expr = re.sub(r"(?<![\w\[])" + re.escape(str(old)) + r"(?![\w(])", lambda m: rep, expr)
    return expr
