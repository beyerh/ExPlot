"""From plate reads to one value per well and an ordinary data sheet.

Per well: an endpoint value, or from a kinetic read the slope over the linear range (found per well, or
a range you set), the steepest slope, the area under the curve or the last value. Blank wells are
subtracted (for kinetic reads at every time point, so the slope of the blank is removed). Two reads give
a ratio, on the same plate or on another one (matched by well or by sample). SEAP activity follows from
the slope of the absorbance of p-nitrophenol (Lambert-Beer).

The sheet has a row per well (or per sample with its technical replicates averaged): Sample, Treatment,
Replicate, Well and the value, ready for any graph and test of ExPlot.
"""
import re

import numpy as np
import pandas as pd

METRICS = ["Slope of the linear range", "Steepest slope", "Area under the curve", "Last value",
           "Maximum (peak)", "Mean of the readings", "Time to peak"]
SLOPES = METRICS[:2]
WINDOWED = METRICS[2:]               # use the readings within the time window (the whole read without one)
ENDPOINT = "Value"
MATCH = ["Same well", "Same sample"]
SEAP_LABEL = "SEAP (U/L)"

DEFAULTS = {
    "plate": None, "read": None, "metric": METRICS[0],
    "minutes_per_cycle": 1.0,        # when the reader gave cycle numbers only
    "range": "auto",                 # 'auto' (per well) or [from, to] in minutes, for all wells
    "window": None,                  # [from, to] in minutes: the readings for AUC, last, maximum, mean, time to peak
    "ranges": {},                    # well -> [from, to]: set for one well (dragged on its curve)
    "max_change": 0.10, "min_points": 5,   # linear: slope changes by at most 10 %
    "low_signal": 0.05,              # wells that rise by less than this part of the plate's largest rise: all readings
    "ignore_above": None,            # readings above this are left out (detector saturated)
    "blank": True,
    "ratio": None,                   # {"plate", "read", "match"}: the value divided by this read's value
    "seap": None,                    # {"epsilon", "path_cm", "total_ul", "sample_ul", "dilution"}
    "average": False,                # technical replicates (same sample, treatment, replicate) averaged
    "include": ["Sample", "Standard", "Control"],
    "formula": None,                 # {"expr", "name", "match", "specs": {plate id: its own analysis}}
    "combine": None,                 # {"plates": [ids], "replicate": "plate" | "wells", "same_layout": bool}
    "sheet": "",
}
SEAP_DEFAULTS = {"epsilon": 18600.0, "path_cm": 0.5, "total_ul": 200.0, "sample_ul": 80.0, "dilution": 1.0}


def spec(s=None):
    out = dict(DEFAULTS)
    out.update({k: v for k, v in (s or {}).items() if k in DEFAULTS})
    if out["seap"] is not None:
        out["seap"] = {**SEAP_DEFAULTS, **out["seap"]}
    return out


# --------------------------------------------------------------------------------------------- curves
def times(read, s):
    """The read's times in minutes (cycle numbers times the minutes per cycle)."""
    t = np.asarray(read.data.index, float)
    return t * float(s.get("minutes_per_cycle") or 1.0) if read.time_unit == "cycle" else t


def linear_range(t, y, max_change=0.10, min_points=5, whole_below=None):
    """The longest run of consecutive readings (at least min_points) over which the slope stays the
    same: a parabola through the run changes its slope by at most ``max_change`` (0.10: 10 %) from the
    first to the last reading, or by less than its noise. This leaves out a lag at the start and the
    slowing when the substrate runs out, which R² alone hardly notices. Of such runs: the longest that
    keeps the initial rate, the earliest when several are about as long. All readings when they lie on
    one line within the noise, or when the well rises by less than ``whole_below``. When no run
    qualifies (or only a plateau, below 30 % of the steepest rate), the steepest eighth of the readings
    with ok False. Returns a dict with i0, i1 (indices into t, i1 included),
    t0, t1, slope, intercept, r2 (of the straight line), change (of the slope) and ok, or None."""
    t, y = np.asarray(t, float), np.asarray(y, float)
    idx = np.flatnonzero(np.isfinite(t) & np.isfinite(y))
    n = len(idx)
    if n < 2:
        return None
    tt, yy = t[idx], y[idx]
    m = int(min(max(3, min_points), n))
    if n < 4 or m < 4:
        f = fit_range(tt, yy, tt[0], tt[-1])
        return {**f, "i0": int(idx[0]), "i1": int(idx[-1]), "change": 0.0, "ok": True}
    # the reader's noise, from the scatter of neighbouring readings around their local trend
    d2 = np.diff(yy, 2)
    sigma = 1.4826 * float(np.median(np.abs(d2 - np.median(d2)))) / np.sqrt(6) if len(d2) >= 3 else 0.0
    # readers round (A405 to 0.001): with smooth curves most second differences are then 0, and the noise
    # is at least that of the rounding
    steps = np.diff(np.unique(np.round(yy, 12)))
    q = float(steps[steps > 0].min()) if (steps > 0).any() else 0.0
    if q > 0 and np.allclose(yy / q, np.round(yy / q), atol=1e-6):
        sigma = max(sigma, q / np.sqrt(12))
    sigma = max(sigma, 1e-6 * max(1e-12, float(np.nanmax(np.abs(yy)))))
    # all readings on one straight line (within the noise): a flat or slow well, or a run that stays
    # linear throughout. Use them all: the most precise slope, and nothing to leave out
    whole = fit_range(tt, yy, tt[0], tt[-1])
    resid = yy - (whole["intercept"] + whole["slope"] * tt)
    k0 = max(1, min(3, n // 5))
    rise = abs(float(np.median(yy[-k0:]) - np.median(yy[:k0])))
    if (n >= m and float(np.sum(resid ** 2)) / max(n - 2, 1) <= (1.5 * sigma) ** 2) or \
            (whole_below is not None and rise <= whole_below):
        # (a well whose signal rises by little uses up little substrate: its slow drift is no lag nor
        # slowing, and only the whole run gives its small slope precisely)
        return {**whole, "i0": int(idx[0]), "i1": int(idx[-1]), "change": 0.0, "ok": True}
    span = (tt[-1] - tt[0]) or 1.0
    x = (tt - tt[0]) / span                                    # 0..1: well-conditioned sums
    pre = lambda a: np.concatenate([[0.0], np.cumsum(a)])      # noqa: E731
    P = [pre(x ** p) for p in range(5)]
    Q = [pre(x ** p * yy) for p in range(3)]
    Syy = pre(yy * yy)
    ii, jj = np.nonzero(np.arange(1, n + 1)[None, :] - np.arange(n)[:, None] >= m)
    jj = jj + 1                                                # window: readings ii .. jj-1
    S = lambda a: a[jj] - a[ii]                                 # noqa: E731
    p0, p1, p2, p3, p4 = (S(a) for a in P)
    q0, q1, q2 = (S(a) for a in Q)
    k = jj - ii
    # quadratic y = a + b x + c x²
    A = np.stack([np.stack([p0, p1, p2], -1), np.stack([p1, p2, p3], -1), np.stack([p2, p3, p4], -1)], -2)
    rhs = np.stack([q0, q1, q2], -1)
    with np.errstate(divide="ignore", invalid="ignore"):
        try:
            inv = np.linalg.inv(A)
        except np.linalg.LinAlgError:
            inv = np.linalg.pinv(A)
        beta = np.einsum("nij,nj->ni", inv, rhs)
        rss = S(Syy) - np.einsum("ni,ni->n", beta, rhs)
        s2 = np.maximum(rss, 0) / np.maximum(k - 3, 1)
        # real plates also wander slowly (condensation, temperature), more than neighbouring readings show:
        # the noise is at least the typical scatter around a parabola over a third of the readings
        third = k == max(m, n // 3)
        if third.any():
            sigma = max(sigma, float(np.median(np.sqrt(s2[third]))))
        se_c = sigma * np.sqrt(np.abs(inv[:, 2, 2]))
        b, c = beta[:, 1], beta[:, 2]
        x0, x1 = x[ii], x[jj - 1]
        mid = b + c * (x0 + x1)                                 # slope in the middle of the run
        change = np.abs(2 * c * (x1 - x0)) / np.abs(mid)
        # a curvature within its noise is no change
        change = np.where(np.abs(c) <= 2 * se_c, 0.0, change)
        change = np.where(np.isfinite(change), change, np.inf)
        # readings off even the parabola (a lag, a kink) are no straight line either
        fits = s2 <= (2.5 * sigma) ** 2
    # a jump of one reading (a bubble, condensation, a bumped plate): an increment far from those around it.
    # No range spans one.
    dy = np.diff(yy)
    if len(dy) >= 7:
        pad = np.pad(dy, 2, mode="edge")
        runmed = np.median(np.lib.stride_tricks.sliding_window_view(pad, 5), axis=1)
        res = dy - runmed
        scale = max(1.4826 * float(np.median(np.abs(res - np.median(res)))), q, 1e-12)
        jump = np.abs(res) > 6 * scale
        cj = np.concatenate([[0], np.cumsum(jump)])
        spans = cj[np.maximum(jj - 1, ii)] - cj[ii] > 0          # increments ii .. jj-2 inside the run
        fits = fits & ~spans
    good = (change <= max_change) & fits
    ok = bool(good.any())
    if ok:
        # the initial rate, estimated cautiously (the best slope less three standard errors, so that one
        # short run steep by chance does not set it), then the longest straight run that keeps that rate
        # (within half the allowed change): not the lag before it, nor the slowing after it
        sxx = p2 - p1 * p1 / k
        with np.errstate(divide="ignore", invalid="ignore"):
            lin = (q1 - p1 * q0 / k) / sxx
            se = sigma / np.sqrt(sxx)
        trend = np.sign(np.polyfit(x, yy, 1)[0]) or 1.0
        rate = trend * lin
        # the reference: runs that end before the last quarter of the readings, the initial rate (after
        # any lag). A stretch at the end that is a little steeper (warming, condensation) then cannot push
        # aside the long straight run before it; only when no straight run ends early, all count.
        early = good & (jj - 1 < (3 * n) // 4)
        ref = np.nanmax(np.where(early if early.any() else good, rate - 3 * se, -np.inf))
        # runs whose rate is not clearly below it (within the allowed change, or within their noise)
        keep = good & (rate + 2 * se >= ref * (1 - max_change)) if ref > 0 else good
        # the longest such run; of runs almost as long (90 %), the earliest: the initial rate, not a
        # short stretch at the end that happens to be a little steeper
        length = np.where(keep, k, -1)
        cand = np.flatnonzero(length >= 0.9 * length.max())
        first = ii[cand].min()
        cand = cand[ii[cand] == first]
        best = int(cand[np.argmax(k[cand])])
        # a run less than half as steep as the steepest stretch of the curve is no initial rate: the
        # plateau of a well that ran out of substrate within the first readings (a very active sample)
        # (the steepest stretch over an eighth of the readings: one jump of a reading, from a bubble or
        # condensation, does not make it)
        short = k == max(m, n // 8)
        steep = np.nanmax(np.where(short, rate - 3 * se, -np.inf))
        if steep > 0 and rate[best] < 0.3 * steep:
            ok = False
    if not ok:
        # no straight run: the steepest few readings (the best estimate of the initial rate), flagged
        trend = np.sign(np.polyfit(x, yy, 1)[0]) or 1.0
        sxx = p2 - p1 * p1 / k
        with np.errstate(divide="ignore", invalid="ignore"):
            lin = trend * (q1 - p1 * q0 / k) / sxx
        cand = np.flatnonzero(k == max(m, n // 8))
        best = int(cand[np.nanargmax(lin[cand])])
    i0, i1 = int(ii[best]), int(jj[best] - 1)
    f = fit_range(tt, yy, tt[i0], tt[i1])
    return {**f, "i0": int(idx[i0]), "i1": int(idx[i1]), "change": float(change[best]), "ok": ok}


def fit_range(t, y, t0, t1):
    """Straight line through the readings between t0 and t1 (minutes)."""
    t, y = np.asarray(t, float), np.asarray(y, float)
    sel = np.isfinite(t) & np.isfinite(y) & (t >= t0 - 1e-9) & (t <= t1 + 1e-9)
    if sel.sum() < 2:
        return {"t0": t0, "t1": t1, "slope": np.nan, "intercept": np.nan, "r2": np.nan, "ok": False}
    slope, icpt = np.polyfit(t[sel], y[sel], 1)
    r = np.corrcoef(t[sel], y[sel])[0, 1] if np.std(y[sel]) > 0 else 1.0
    return {"t0": float(t[sel].min()), "t1": float(t[sel].max()), "slope": float(slope), "intercept": float(icpt),
            "r2": float(r * r), "ok": True}


def steepest(t, y, points=5):
    """The largest slope over ``points`` consecutive readings."""
    best = None
    t, y = np.asarray(t, float), np.asarray(y, float)
    ok = np.isfinite(t) & np.isfinite(y)
    t, y = t[ok], y[ok]
    p = min(max(2, points), len(t))
    if len(t) < 2:
        return None
    trend = np.sign(np.polyfit(t, y, 1)[0]) or 1.0            # falling curves (luminescence decay) too
    for a in range(0, len(t) - p + 1):
        f = fit_range(t, y, t[a], t[a + p - 1])
        if best is None or trend * f["slope"] > trend * best["slope"]:
            best = f
    return best


def well_values(plate, read, s):
    """One row per well with data: value, and for kinetic reads the range (t0, t1), slope, intercept,
    R² and whether the range is linear. Blank wells (if any and if s['blank']) are subtracted."""
    s = spec(s)
    df = read.data.astype(float).copy()
    cap = s.get("ignore_above")
    if cap not in (None, ""):
        df = df.where(df <= float(cap))
    blanks = [w for w in plate.wells_of("Blank") if w in df.columns]
    blank_curve = df[blanks].mean(axis=1) if (s["blank"] and blanks) else None
    rows = {}
    t = times(read, s)
    whole_below = None
    if read.kinetic and s.get("low_signal"):
        # the largest rise of a sample well on the plate (from the first to the last readings)
        sub = df.sub(blank_curve, axis=0) if blank_curve is not None else df
        used = [w for w in df.columns if plate.info(w)["type"] in ("Sample", "Standard", "Control")] or list(df.columns)
        k0 = max(1, min(3, len(sub) // 5))
        rises = (sub[used].iloc[-k0:].median() - sub[used].iloc[:k0].median()).abs()
        if rises.notna().any():
            whole_below = float(s["low_signal"]) * float(rises.max())
    for w in df.columns:
        y = df[w].to_numpy(float)
        if not np.isfinite(y).any():
            continue
        if blank_curve is not None:
            y = y - blank_curve.to_numpy(float)
        if not read.kinetic:
            rows[w] = {"value": float(y[-1])}
            continue
        metric = s["metric"]
        info = {}
        if metric == METRICS[0]:
            fixed = (s.get("ranges") or {}).get(w) or (s["range"] if s["range"] not in (None, "auto") else None)
            info = fit_range(t, y, *fixed) if fixed else (linear_range(t, y, s["max_change"], s["min_points"], whole_below) or {})
            value = info.get("slope", np.nan)
        elif metric == METRICS[1]:
            info = steepest(t, y, s["min_points"]) or {}
            value = info.get("slope", np.nan)
        else:
            ok = np.isfinite(y)
            win = s.get("window")
            if win:
                ok &= (t >= float(win[0]) - 1e-9) & (t <= float(win[1]) + 1e-9)
            tt, yy = t[ok], y[ok]
            if not len(yy):
                value = np.nan
            elif metric == METRICS[2]:
                value = float(np.trapezoid(yy, tt)) if len(yy) > 1 else np.nan
            elif metric == METRICS[4]:
                value = float(yy.max())
            elif metric == METRICS[5]:
                value = float(yy.mean())
            elif metric == METRICS[6]:
                value = float(tt[int(np.argmax(yy))])
            else:
                value = float(yy[-1])
            if len(tt):
                info = {"t0": float(tt[0]), "t1": float(tt[-1])}       # the readings used (shown on the curves)
        rows[w] = {"value": value, **{k: info.get(k) for k in ("t0", "t1", "slope", "intercept", "r2", "ok")}}
    out = pd.DataFrame.from_dict(rows, orient="index")
    out.index.name = "Well"
    return out


def seap_units(slope, p):
    """SEAP activity in U/L (1 U = 1 µmol p-nitrophenol per minute) from the slope of A405 per minute:
    slope / (ε · path) is mol/L per minute in the well; × 10⁶ µmol/mol; × well volume / sample volume ×
    pre-dilution gives the activity of the undiluted sample."""
    p = {**SEAP_DEFAULTS, **(p or {})}
    return np.asarray(slope, float) / (p["epsilon"] * p["path_cm"]) * 1e6 * p["total_ul"] / p["sample_ul"] \
        * p["dilution"]


# ----------------------------------------------------------------------------------------- the sheet
def value_name(read, s):
    if s.get("seap"):
        return SEAP_LABEL
    n = short(read.name)
    if not read.kinetic:
        return n
    return {METRICS[0]: f"{n} slope (per min)", METRICS[1]: f"{n} steepest slope (per min)",
            METRICS[2]: f"{n} AUC", METRICS[3]: n, METRICS[4]: f"{n} maximum", METRICS[5]: f"{n} mean",
            METRICS[6]: f"{n} time to peak (min)"}[s["metric"]]


def short(name):
    """A read's name for a column and an axis: 'Raw Data (Firefly)' (BMG MARS) is 'Firefly'."""
    import re
    m = re.fullmatch(r"\s*raw data\s*\((.+)\)\s*", str(name), flags=re.I)
    return m.group(1).strip() if m else name


def _key(info):
    return info["sample"], info["treatment"], str(info["replicate"])


def failed(ok):
    """True when a well's range is known not to be linear (ok may be a numpy bool, None or NaN)."""
    return ok is not None and not (isinstance(ok, float) and np.isnan(ok)) and not bool(ok)


COMBINE_REPLICATE = {"plate": "Each plate is one experiment", "wells": "The replicate numbers of the wells"}


def compute(plates, s):
    """(sheet, per-well details, notes) for the analysis ``s`` of ``plates`` ({id: Plate}). With
    s['combine'] the same analysis runs on the plates of other experiments too, and their rows join the
    sheet (see combined())."""
    s = spec(s)
    c = s.get("combine") or {}
    others = [i for i in (c.get("plates") or []) if i in plates and i != s["plate"]]
    if others:
        return combined(plates, s, others, c.get("replicate", "plate"), c.get("same_layout", True))
    return _compute_one(plates, s)


def combined(plates, s, others, replicate="plate", same_layout=True):
    """The analysis ``s`` of its plate and of the plates ``others`` (other experiments, usually with the same
    layout and reads), in one sheet with a Plate column. replicate 'plate': each plate is one experiment
    (Replicate 1, 2, 3 … in the order of the plates; the wells' own numbers are ignored, so all wells of a
    sample are its technical replicates); 'wells': the wells' replicate numbers are kept (they must differ
    between the plates). same_layout: every plate has the layout of the first (the usual case; names a
    reader found, such as MARS's 'X1', are replaced); otherwise each plate's own, and one without a layout
    uses the first's. Details are those of the first plate."""
    import copy
    main = plates[s["plate"]]
    if not s.get("read") and main.reads:
        s = {**s, "read": main.reads[0].name}
    order = [s["plate"]] + [i for i in plates if i in others]          # the first, then the plates' own order
    frames, notes, details = [], [], None
    value = None
    rp = (s.get("ratio") or {}).get("plate")
    if rp and rp != s["plate"] and rp in plates:
        notes.append(f"Every plate is divided by the read of '{plates[rp].name}'. To divide each experiment by "
                     "its own plate, make a sheet for each experiment instead.")
    for k, pid in enumerate(order, start=1):
        q = plates[pid]
        if pid != s["plate"] and main.layout and (same_layout or not q.layout):
            q = copy.copy(q)
            q.layout = {w: dict(v) for w, v in main.layout.items()}
            if not same_layout:
                notes.append(f"'{plates[pid].name}' has no layout: the layout of '{main.name}' is used.")
        if q.read(s["read"]) is None:
            notes.append(f"'{q.name}' has no read '{s['read']}': left out.")
            continue
        qs = {**s, "plate": pid, "combine": None, "average": False,
              "ranges": s.get("ranges") if pid == s["plate"] else {}}
        if s.get("ratio") and s["ratio"].get("plate") == s["plate"]:
            qs["ratio"] = {**s["ratio"], "plate": pid}               # 'this plate': each plate's own read
        try:
            sheet, det, n = _compute_one({**plates, pid: q}, qs)
        except ValueError as e:
            notes.append(f"'{q.name}': {e}")
            continue
        if details is None:
            details = det
        n = [x for x in n if not (replicate == "plate" and x.startswith("No replicates set"))]
        notes += [f"{q.name}: {x}" for x in n]
        if not len(sheet):
            continue
        name = sheet.columns[-1]
        if value is None:
            value = name
        elif name != value:
            notes.append(f"'{q.name}' gives '{name}', not '{value}': left out (another read or result?).")
            continue
        sheet = sheet.copy()
        for col in ("Treatment", "Replicate"):
            if col not in sheet:
                sheet[col] = ""
        if replicate == "plate":
            sheet["Replicate"] = k
        sheet["Plate"] = plates[pid].name
        frames.append(sheet[["Sample", "Treatment", "Replicate", "Plate", "Well", value]])
    if details is None:
        details = pd.DataFrame()
    if not frames:
        return pd.DataFrame(columns=["Sample", "Treatment", "Replicate", "Plate", "Well"]), details, notes
    sheet = pd.concat(frames, ignore_index=True)
    sheet["Replicate"] = sheet["Replicate"].map(lambda v: "" if v is None else str(v).strip())
    if replicate == "wells":
        shared = sheet[sheet["Replicate"] != ""].groupby("Replicate")["Plate"].nunique()
        shared = [r for r, n in shared.items() if n > 1]
        if shared:
            notes.append(f"Replicate {', '.join(shared[:5])} is on several plates: if those are different "
                         "experiments, give them different numbers, or choose 'Each plate is one experiment'.")
    if s["average"]:
        g = sheet.groupby(["Sample", "Treatment", "Replicate", "Plate"], sort=False, dropna=False)
        sheet = g.agg(**{"Well": ("Well", ", ".join), value: (value, "mean"),
                         "Wells": (value, "count")}).reset_index()
    if not sheet["Treatment"].astype(str).str.strip().any():
        sheet = sheet.drop(columns="Treatment")
    if not sheet["Replicate"].astype(str).str.strip().any():
        sheet = sheet.drop(columns="Replicate")
        notes.append("No replicates set: a test counts every well as independent; choose 'Each plate is one "
                     "experiment' or give the wells their replicate numbers.")
    else:
        rep = pd.to_numeric(sheet["Replicate"], errors="coerce")
        if rep.notna().all():
            sheet["Replicate"] = rep.astype(int) if (rep == rep.round()).all() else rep
    return sheet.reset_index(drop=True), details, notes


def formula_names(plates, plate):
    """{name a formula may use: (plate id, read name or SEAP_LABEL)}: the reads of ``plate`` by their short and
    full names, SEAP for its SEAP activity, and the reads of the other plates as 'Plate: read'."""
    out = {}
    for r in plate.reads:
        out.setdefault(short(r.name), (plate.id, r.name))
        out.setdefault(r.name, (plate.id, r.name))
    out.setdefault("SEAP", (plate.id, SEAP_LABEL))
    out.setdefault(SEAP_LABEL, (plate.id, SEAP_LABEL))
    for q in plates.values():
        if q.id == plate.id:
            continue
        for r in q.reads:
            out.setdefault(f"{q.name}: {short(r.name)}", (q.id, r.name))
            out.setdefault(f"{q.name}: {r.name}", (q.id, r.name))
        out.setdefault(f"{q.name}: SEAP", (q.id, SEAP_LABEL))
    return out


def _calculated(plates, plate, read, s, value, notes):
    """(values, name) of s['formula'] for the wells of ``plate``. Each read is taken with the analysis of this
    plate (metric, range, blank; the hand-set ranges only for the chosen read), or, on another plate, with
    that plate's own analysis (s['formula']['specs']), matched by the same well or the same sample."""
    from explot.core import formula as F
    f = s["formula"]
    names = formula_names(plates, plate)
    used = F.names_used(f["expr"], list(names))
    values = {}
    for n in used:
        pid, rname = names[n]
        q = plates[pid]
        qs = s if pid == plate.id else spec({**((f.get("specs") or {}).get(pid) or s), "plate": pid,
                                              "ratio": None, "combine": None, "formula": None})
        if rname == SEAP_LABEL:
            src = (q.read(qs["read"]) or (q.reads[0] if q.reads else None)) if pid != plate.id else read
            if not (qs.get("seap") and src is not None and src.kinetic and qs["metric"] in SLOPES):
                raise ValueError(f"'{n}' needs SEAP activity switched on for a kinetic read"
                                 + (f" on '{q.name}'." if pid != plate.id else "."))
            v = well_values(q, src, {**qs, "ranges": qs["ranges"] if src is read or pid != plate.id else {}})
            v = pd.Series(seap_units(v["value"].to_numpy(), qs["seap"]), index=v.index)
        else:
            r = q.read(rname)
            v = well_values(q, r, {**qs, "ranges": qs["ranges"] if (r is read or (pid != plate.id and r.name ==
                                                                                 qs.get("read"))) else {}})["value"]
        if pid != plate.id and f.get("match", MATCH[0]) == MATCH[1]:
            lay = q if q.layout else plate
            by = {}
            for w, x in v.items():
                by.setdefault(_key(lay.info(w)), []).append(x)
            v = pd.Series({w: np.nanmean(by.get(_key(plate.info(w)), [np.nan])) for w in plate.wells()})
        values[n] = v.reindex(value.index if len(value) else v.index).astype(float)
    if not values:
        raise ValueError("The formula uses no read: write a read's name, e.g. Firefly / Renilla.")
    out = F.evaluate(f["expr"], values)
    bad = [w for w in out.index[out.isna()] if plate.info(w)["type"] in s["include"]
           and all(not np.isnan(values[n].get(w, np.nan)) for n in values)]
    if bad:
        notes.append(f"The formula gives no number (e.g. division by zero, log of a negative) in {len(bad)} well"
                     f"{'s' if len(bad) != 1 else ''}: {', '.join(map(str, bad[:8]))}"
                     f"{' …' if len(bad) > 8 else ''}; left empty.")
    name = (f.get("name") or "").strip() or re.sub(r"\s+", " ", f["expr"].strip().lstrip("=").strip())
    return out, name


def _compute_one(plates, s):
    """(sheet, per-well details, notes) for the analysis ``s`` of one plate."""
    s = spec(s)
    notes = []
    plate = plates.get(s["plate"])
    read = plate.read(s["read"]) if plate else None
    if read is None:
        raise ValueError("Choose a plate and a read.")
    vals = well_values(plate, read, s)
    if s["blank"] and not plate.wells_of("Blank"):
        notes.append("No blank wells: nothing subtracted.")
    if read.kinetic and s["metric"] == METRICS[0] and "ok" in vals:
        bad = [w for w, ok in vals["ok"].items() if failed(ok) and plate.info(w)["type"] in s["include"]]
        if bad:
            notes.append(f"No linear range (slope changing by more than {s['max_change']:.0%}) in {len(bad)} "
                         f"well{'s' if len(bad) != 1 else ''}: "
                         f"{', '.join(bad[:8])}{' …' if len(bad) > 8 else ''}. Check their curves.")
    value = vals["value"].copy() if len(vals) else pd.Series(dtype=float)
    name = value_name(read, s)
    if s["seap"] and read.kinetic and s["metric"] in METRICS[:2]:
        value = pd.Series(seap_units(value.to_numpy(), s["seap"]), index=value.index)
    elif s["seap"]:
        notes.append("SEAP needs a slope of a kinetic read.")
        name = value_name(read, {**s, "seap": None})
    f = s.get("formula") or {}
    calc = f.get("on", True) is not False and bool((f.get("expr") or "").strip())
    ratio = s.get("ratio") if not calc else None
    if calc:
        value, name = _calculated(plates, plate, read, s, value, notes)
    if ratio:                       # also SEAP (U/L) per luciferase, fluorescence or cell number
        dp = plates.get(ratio.get("plate")) or plate
        dr = dp.read(ratio.get("read"))
        if dr is None:
            raise ValueError("Choose the read to divide by.")
        own = ratio.get("spec") if dp is not plate else None     # the other plate's own analysis
        if own:
            ds = spec({**own, "plate": dp.id, "read": dr.name, "ratio": None, "combine": None})
            den = well_values(dp, dr, ds)["value"]
            if ds.get("seap") and dr.kinetic and ds["metric"] in SLOPES:
                den = pd.Series(seap_units(den.to_numpy(), ds["seap"]), index=den.index)
                bottom = "SEAP (U/L)"
            else:
                bottom = short(value_name(dr, {**ds, "seap": None}))
        else:
            den = well_values(dp, dr, {**s, "ranges": {} if dp is not plate or dr is not read else s["ranges"]})["value"]
            bottom = short(dr.name)
        if ratio.get("match", MATCH[0]) == MATCH[1]:
            lay = dp if dp.layout else plate
            by = {}
            for w, v in den.items():
                by.setdefault(_key(lay.info(w)), []).append(v)
            den = pd.Series({w: np.nanmean(by.get(_key(plate.info(w)), [np.nan])) for w in value.index})
        den = den.reindex(value.index)
        bad = [w for w in den.index[~(den > 0)]            # zero, negative (after the blank) or missing,
               if plate.info(w)["type"] in s["include"]]     # in the wells of the sheet (not the blanks)
        if len(bad):
            notes.append(f"Divided by zero, a negative value (after the blank) or nothing in {len(bad)} well"
                         f"{'s' if len(bad) != 1 else ''}: {', '.join(map(str, bad[:8]))}"
                         f"{' …' if len(bad) > 8 else ''}; left empty.")
        value = value / den.where(den > 0)
        top = "SEAP (U/L)" if name == SEAP_LABEL else short(read.name)
        name = f"{top} / {bottom}" + (f" ({dp.name})" if dp is not plate else "")
    rows = []
    for w in plate.wells():
        info = plate.info(w)
        if info["type"] not in s["include"] or w not in value.index:
            continue
        rows.append({"Sample": info["sample"] or w, "Treatment": info["treatment"], "Replicate": info["replicate"],
                     "Well": w, name: value[w]})
    sheet = pd.DataFrame(rows, columns=["Sample", "Treatment", "Replicate", "Well", name])
    # one spelling per replicate (1 and "1" are the same experiment)
    sheet["Replicate"] = sheet["Replicate"].map(lambda v: "" if v is None else str(v).strip())
    sheet["Treatment"] = sheet["Treatment"].map(lambda v: "" if v is None else str(v))
    if not len(sheet):
        notes.append("No wells to report: label the wells (sample names) on the plate.")
    if s["average"] and len(sheet):
        g = sheet.groupby(["Sample", "Treatment", "Replicate"], sort=False, dropna=False)
        sheet = g.agg(**{"Well": ("Well", ", ".join), name: (name, "mean"), "Wells": (name, "count")}).reset_index()
    if len(sheet) and not sheet["Replicate"].str.len().any():
        per = sheet.groupby(["Sample", "Treatment"], sort=False).size()
        if (per > 1).any():
            notes.append("No replicates set: a test counts every " + ("sample" if s["average"] else "well") +
                         " as independent. Wells of one sample on one plate are technical replicates, not n; "
                         "for n, give each independent experiment (or culture, or transfection) its replicate "
                         "number in Layout.")
    for col in ("Treatment", "Replicate"):
        if col in sheet and not sheet[col].astype(str).str.strip().any():
            sheet = sheet.drop(columns=col)
    if "Replicate" in sheet:
        rep = pd.to_numeric(sheet["Replicate"], errors="coerce")
        if rep.notna().all():
            sheet["Replicate"] = rep.astype(int) if (rep == rep.round()).all() else rep
    vals = vals.assign(result=value.reindex(vals.index))
    return sheet.reset_index(drop=True), vals, notes
