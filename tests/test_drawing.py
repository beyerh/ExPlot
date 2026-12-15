"""What is drawn equals the data: every bar, error bar, point, box, violin line, XY mean and band, histogram
bin and heatmap cell is read back from the figure and compared with values computed here, independently of
ExPlot's own functions, from the raw data (means, SD, SEM, t-based 95% CI, range, quartiles)."""
import itertools
import math
import os
import sys

import matplotlib
matplotlib.use("Agg")
import numpy as np
import pandas as pd
from matplotlib.collections import LineCollection, PathCollection, PolyCollection
from matplotlib.container import BarContainer, ErrorbarContainer
from matplotlib.figure import Figure
from scipy import stats

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from explot.plotting import PlotSpec, render  # noqa: E402

TOL = 1e-9


# ---------------------------------------------------------------------------- the oracle

def quartiles(v):
    """Quartiles as ExPlot defines them (linear interpolation, numpy's default; R type 7)."""
    v = np.sort(np.asarray(v, float))
    out = []
    for p in (0.25, 0.5, 0.75):
        h = (len(v) - 1) * p
        lo = math.floor(h)
        out.append(v[lo] + (h - lo) * (v[min(lo + 1, len(v) - 1)] - v[lo]))
    return out


def expect(v, error, center="Mean"):
    """(centre, low, high) from first principles."""
    v = np.asarray(v, float)
    v = v[np.isfinite(v)]
    n = len(v)
    mean = sum(v) / n
    c = quartiles(v)[1] if center == "Median" else mean
    if error == "None" or n < 2:
        return c, c, c
    if error == "Range":
        return c, min(v), max(v)
    if error == "IQR":
        q1, _, q3 = quartiles(v)
        return c, q1, q3
    sd = math.sqrt(sum((x - mean) ** 2 for x in v) / (n - 1))
    half = {"SD": sd, "SEM": sd / math.sqrt(n), "95% CI": stats.t.ppf(0.975, n - 1) * sd / math.sqrt(n)}[error]
    return c, c - half, c + half


def data_grouped(seed=1, log=False):
    """Two categories × two groups, unequal n, a skewed cell; positive values (for log axes)."""
    rng = np.random.default_rng(seed)
    rows = []
    for i, c in enumerate(["ctrl", "drug"]):
        for j, g in enumerate(["WT", "KO"]):
            n = 3 + i + 2 * j
            v = rng.lognormal(math.log(5 + 3 * i + 4 * j), 0.4, n) if log else rng.normal(5 + 3 * i + 4 * j, 1.5, n)
            rows += [(c, g, float(x)) for x in v]
    return pd.DataFrame(rows, columns=["c", "g", "v"])


def cells(df, grouped=True):
    cats = list(dict.fromkeys(df["c"]))
    if not grouped:
        return [((c, None), df.loc[df.c == c, "v"].to_numpy()) for c in cats]
    hues = list(dict.fromkeys(df["g"]))
    return [((c, h), df.loc[(df.c == c) & (df.g == h), "v"].to_numpy()) for c in cats for h in hues]


def draw(df, **kw):
    fig = Figure(figsize=(4, 3))
    spec = PlotSpec(**{"x": "c", "y": ["v"], "group": "g", **kw})
    res = render(df, spec, fig)
    return fig, fig.axes[0], res


def pos_val(xy, horizontal):
    """(position on the category axis, value) of a point."""
    return (xy[1], xy[0]) if horizontal else (xy[0], xy[1])


def close(a, b, what, tol=1e-7):
    assert abs(a - b) <= tol * max(1.0, abs(b)), f"{what}: drawn {a!r}, expected {b!r}"


# ---------------------------------------------------------------------------- drawn elements

def drawn_bars(ax, horizontal):
    out = []
    for cont in ax.containers:
        if isinstance(cont, BarContainer):
            for p in cont.patches:
                x, y, w, h = p.get_x(), p.get_y(), p.get_width(), p.get_height()
                out.append((y + h / 2, x + w) if horizontal else (x + w / 2, y + h))
    return sorted(out)


def drawn_error_bars(ax, horizontal):
    """(position, low, high) of every error bar line."""
    out = []
    for cont in ax.containers:
        if isinstance(cont, ErrorbarContainer):
            for col in cont.lines[2]:
                for seg in col.get_segments():
                    (p0, v0), (p1, v1) = (pos_val(pt, horizontal) for pt in seg)
                    out.append((p0, min(v0, v1), max(v0, v1)))
    return sorted(out)


def drawn_points(ax, horizontal):
    """[(mean position, sorted values)] of every point cloud."""
    out = []
    for col in ax.collections:
        if isinstance(col, PathCollection) and len(col.get_offsets()):
            off = np.asarray(col.get_offsets(), float)
            pv = off[:, ::-1] if horizontal else off
            out.append((float(pv[:, 0].mean()), sorted(pv[:, 1].tolist())))
    return sorted(out, key=lambda t: t[0])


# ---------------------------------------------------------------------------- tests

def check_bars(df, grouped, error, horizontal=False, log_y=False, error_up=True):
    fig, ax, _ = draw(df, kind="Bar", error=error, horizontal=horizontal, log_y=log_y, error_up=error_up,
                      group="g" if grouped else "")
    want = cells(df, grouped)
    bars = drawn_bars(ax, horizontal)
    assert len(bars) == len(want), (len(bars), len(want))
    # positions in order: category by category, groups in their order inside
    for (pos, top), ((c, h), v) in zip(bars, want):
        close(top, expect(v, error)[0], f"bar {c}/{h} {error}")
    errs = drawn_error_bars(ax, horizontal)
    if error == "None":
        assert not errs, errs
    else:
        assert len(errs) == len(want), (error, len(errs), len(want))
        for (pos, lo, hi), (bpos, top), ((c, h), v) in zip(errs, bars, want):
            m, elo, ehi = expect(v, error)
            assert abs(pos - bpos) < 1e-9, f"error bar of {c}/{h} not on its bar"
            close(hi, ehi, f"upper error {c}/{h} {error}")
            close(lo, m if error_up else elo, f"lower error {c}/{h} {error}")
    pts = drawn_points(ax, horizontal)
    assert len(pts) == len(want)
    for (pos, vals), (bpos, _), ((c, h), v) in zip(pts, bars, want):
        assert np.allclose(vals, sorted(v)), f"points of {c}/{h}"
        assert abs(pos - bpos) < 0.2, f"points of {c}/{h} off their bar"
    if log_y:
        assert (ax.get_xscale() if horizontal else ax.get_yscale()) == "log"


def test_bar_heights_error_bars_and_points():
    for grouped, error, horizontal in itertools.product((True, False), ("SD", "SEM", "95% CI", "Range", "IQR", "None"),
                                                        (False, True)):
        check_bars(data_grouped(), grouped, error, horizontal)
    for error in ("SD", "SEM", "95% CI"):
        check_bars(data_grouped(), True, error, error_up=False)
    check_bars(data_grouped(log=True), True, "SD", log_y=True)


def test_scatter_dot_centre_lines_and_error_bars():
    for grouped, error, center, horizontal in itertools.product(
            (True, False), ("SD", "SEM", "95% CI", "Range", "IQR"), ("Mean", "Median"), (False, True)):
        df = data_grouped(3)
        fig, ax, _ = draw(df, kind="Scatter dot", error=error, center=center, horizontal=horizontal,
                          group="g" if grouped else "")
        want = cells(df, grouped)
        pts = drawn_points(ax, horizontal)
        assert len(pts) == len(want)
        segs = []
        for col in ax.collections:
            if isinstance(col, LineCollection):
                for seg in col.get_segments():
                    (p0, v0), (p1, v1) = (pos_val(pt, horizontal) for pt in seg)
                    segs.append((p0, p1, v0, v1))
        centres = sorted([s for s in segs if abs(s[2] - s[3]) < 1e-12 and abs(s[0] - s[1]) > 1e-9])
        bars = sorted([s for s in segs if abs(s[0] - s[1]) < 1e-12 and abs(s[2] - s[3]) > 1e-12])
        for (pos, vals), ((c, h), v) in zip(pts, want):
            m, lo, hi = expect(v, error, center)
            assert np.allclose(vals, sorted(v)), f"points {c}/{h}"
            line = [s for s in centres if min(s[0], s[1]) - 1e-9 <= pos <= max(s[0], s[1]) + 1e-9
                    and abs(s[2] - m) < 1e-7 * max(1, abs(m))]
            assert line, f"no {center.lower()} line at {m} for {c}/{h} ({error}, horizontal={horizontal})"
            mid = (line[0][0] + line[0][1]) / 2
            err = [s for s in bars if abs(s[0] - mid) < 1e-6]
            assert err, f"no error bar for {c}/{h}"
            close(min(err[0][2:]), lo, f"lower {error} {c}/{h} {center}")
            close(max(err[0][2:]), hi, f"upper {error} {c}/{h} {center}")


def test_box_plot_quartiles_whiskers_and_outliers():
    rng = np.random.default_rng(5)
    for n in (3, 4, 5, 6, 7, 10, 25):
        v = np.round(rng.normal(10, 2, n), 3)
        if n >= 10:
            v[0] = 30.0                                   # an outlier
        df = pd.DataFrame({"c": ["a"] * n, "g": ["x"] * n, "v": v})
        for horizontal, points in itertools.product((False, True), (True, False)):
            fig, ax, _ = draw(df, kind="Box", group="", horizontal=horizontal, show_points=points)
            q1, med, q3 = quartiles(v)
            iqr = q3 - q1
            lo_w = min(x for x in v if x >= q1 - 1.5 * iqr)
            hi_w = max(x for x in v if x <= q3 + 1.5 * iqr)
            lines = [ln for ln in ax.lines if ln.get_marker() in ("None", None, "")]
            vals = {round(float(x), 9) for ln in lines for x in ln.get_xydata()[:, 0 if horizontal else 1]}
            ext = ax.patches[0].get_path().get_extents(ax.patches[0].get_transform() - ax.transData)
            blo, bhi = (ext.x0, ext.x1) if horizontal else (ext.y0, ext.y1)
            close(blo, q1, f"box bottom n={n}")
            close(bhi, q3, f"box top n={n}")
            for want, what in ((med, "median"), (lo_w, "lower whisker"), (hi_w, "upper whisker")):
                assert any(abs(x - want) < 1e-7 for x in vals), f"{what} {want} not drawn (n={n})"
            assert max(vals) <= hi_w + 1e-9 and min(vals) >= lo_w - 1e-9, "a whisker reaches an outlier"
            # every value is shown: as a point, or (without points) the outliers as markers
            shown = [x for ln in ax.lines if ln.get_marker() not in ("None", None, "")
                     for x in ln.get_xydata()[:, 0 if horizontal else 1]]
            shown += [x for p in drawn_points(ax, horizontal) for x in p[1]]
            outliers = [x for x in v if x < lo_w or x > hi_w]
            for o in (v if points else outliers):
                assert any(abs(s - o) < 1e-9 for s in shown), f"value {o} not shown (points={points})"


def test_violin_quartile_lines_and_extent():
    rng = np.random.default_rng(8)
    for n in (4, 6, 9, 20):
        v = np.round(rng.normal(10, 2, n), 3)
        df = pd.DataFrame({"c": ["a"] * n, "g": ["x"] * n, "v": v})
        fig, ax, _ = draw(df, kind="Violin", group="", show_points=False)
        got = sorted({round(float(ln.get_xydata()[0, 1]), 9) for ln in ax.lines
                      if len(ln.get_xydata()) == 2 and abs(ln.get_xydata()[0, 1] - ln.get_xydata()[1, 1]) < 1e-12})
        want = quartiles(v)
        assert len(got) == 3 and np.allclose(got, want), (n, got, want)
        body = [c for c in ax.collections if isinstance(c, PolyCollection)][0]
        ys = np.concatenate([p.vertices[:, 1] for p in body.get_paths()])
        assert ys.min() <= v.min() + 1e-9 and ys.max() >= v.max() - 1e-9, "violin shorter than the data"


def test_xy_means_error_bars_bands_and_points():
    rng = np.random.default_rng(4)
    rows = [(x, g, float(rng.normal(x + 3 * j, 1))) for x in (0.5, 1, 2, 4) for j, g in enumerate(["G1", "G2"])
            for _ in range(3 + (x > 1))]
    df = pd.DataFrame(rows, columns=["x", "g", "v"])
    for error in ("SD", "SEM", "95% CI", "Range", "IQR"):
        for style in ("Error bars", "Shaded band"):
            for log_x in (False, True):
                fig = Figure()
                render(df, PlotSpec(kind="XY", x="x", y=["v"], group="g", error=error, xy_error_style=style,
                                    log_x=log_x), fig)
                ax = fig.axes[0]
                for g in ("G1", "G2"):
                    sub = df[df.g == g]
                    xs = sorted(sub.x.unique())
                    want = [expect(sub.loc[sub.x == x, "v"], error) for x in xs]
                    means = [ln for ln in ax.lines if len(ln.get_xydata()) == len(xs)
                             and np.allclose(ln.get_xydata()[:, 0], xs)
                             and np.allclose(ln.get_xydata()[:, 1], [w[0] for w in want])]
                    assert means, f"XY means of {g} ({error}, {style})"
                    if style == "Error bars":
                        segs = [s for c in ax.containers if isinstance(c, ErrorbarContainer)
                                for col in c.lines[2] for s in col.get_segments()]
                        for x, (m, lo, hi) in zip(xs, want):
                            assert any(abs(s[0][0] - x) < 1e-9 and abs(min(s[:, 1]) - lo) < 1e-7
                                       and abs(max(s[:, 1]) - hi) < 1e-7 for s in segs), (g, x, error)
                    else:
                        bands = [c for c in ax.collections if isinstance(c, PolyCollection)]
                        verts = np.concatenate([p.vertices for b in bands for p in b.get_paths()])
                        for x, (m, lo, hi) in zip(xs, want):
                            at = verts[np.abs(verts[:, 0] - x) < 1e-9, 1]
                            assert np.any(np.abs(at - lo) < 1e-7) and np.any(np.abs(at - hi) < 1e-7), \
                                (g, x, error, "band")
    fig = Figure()
    render(df, PlotSpec(kind="XY", x="x", y=["v"], group="g", xy_display="All points"), fig)
    pts = sorted(np.concatenate([c.get_offsets() for c in fig.axes[0].collections
                                 if isinstance(c, PathCollection)])[:, 1].tolist())
    assert np.allclose(pts, sorted(df.v)), "XY all points"


def test_histogram_bins_and_heatmap_cells():
    rng = np.random.default_rng(6)
    v = rng.normal(10, 2, 57)
    df = pd.DataFrame({"c": ["a"] * 57, "v": v})
    for norm in ("Count", "Percent", "Density"):
        fig = Figure()
        render(df, PlotSpec(kind="Histogram", x="c", y=["v"], hist_norm=norm), fig)
        ax = fig.axes[0]
        rects = sorted([(p.get_x(), p.get_width(), p.get_height()) for p in ax.patches
                        if hasattr(p, "get_width") and p.get_height() > 0])
        if not rects:          # an outline: one polygon
            continue
        edges = [r[0] for r in rects] + [rects[-1][0] + rects[-1][1]]
        counts, _ = np.histogram(v, bins=edges)
        heights = np.array([r[2] for r in rects])
        want = {"Count": counts, "Percent": 100 * counts / counts.sum(),
                "Density": counts / counts.sum() / np.diff(edges)}[norm]
        assert np.allclose(heights, want[counts > 0] if len(heights) < len(want) else want), (norm, heights, want)
        assert edges[0] <= v.min() and edges[-1] >= v.max(), "histogram leaves values out"
    # heatmap: mean per X and group, written in the cells
    rows = [(c, g, float(rng.normal(i + 2 * j, 1))) for i, c in enumerate("abc") for j, g in enumerate(["G1", "G2"])
            for _ in range(4)]
    df = pd.DataFrame(rows, columns=["c", "g", "v"])
    fig = Figure()
    render(df, PlotSpec(kind="Heatmap", x="c", y=["v"], group="g", heat_fmt="0.000"), fig)
    ax = fig.axes[0]
    texts = sorted(float(t.get_text()) for t in ax.texts if t.get_text().replace(".", "").replace("-", "").isdigit())
    want = sorted(round(df[(df.c == c) & (df.g == g)].v.mean(), 3) for c in "abc" for g in ("G1", "G2"))
    assert np.allclose(texts, want, atol=6e-4), (texts, want)
    mesh = [c for c in ax.collections if c.get_array() is not None][0]
    assert np.allclose(sorted(np.asarray(mesh.get_array(), float).ravel()),
                       sorted(df.groupby(["c", "g"]).v.mean()), atol=1e-9)


def test_results_median_matches_the_drawn_box():
    """The Results table's median is the box plot's median."""
    from explot.core import stats as st
    v = np.array([1.0, 2.0, 4.0, 7.0, 11.0])
    df = pd.DataFrame({"c": ["a"] * 5 + ["b"] * 5, "v": np.concatenate([v, v + 1])})
    res = st.calculate_statistics(df, "c", "v")
    d = [x for x in res.descriptives if str(x.category) == "a" or str(getattr(x, "group", "")) == "a"][0]
    q1, med, q3 = quartiles(v)
    for name, want in (("q1", q1), ("median", med), ("q3", q3)):
        got = getattr(d, name, None)
        if got is not None:
            close(float(got), want, f"Results {name}")


def test_superplot_wide_data_and_normalised_bars():
    rng = np.random.default_rng(12)
    # SuperPlot: bars are the mean of the experiment means; big points are the experiment means
    rows = [(c, f"exp{r}", float(rng.normal(5 + 2 * i + r, 1))) for i, c in enumerate(["ctrl", "drug"])
            for r in range(3) for _ in range(4 + r)]
    df = pd.DataFrame(rows, columns=["c", "rep", "v"])
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="c", y=["v"], replicate="rep", error="SEM"), fig)
    ax = fig.axes[0]
    for (pos, top), c in zip(drawn_bars(ax, False), ["ctrl", "drug"]):
        means = df[df.c == c].groupby("rep").v.mean().to_numpy()
        close(top, means.mean(), f"SuperPlot bar {c}")
        errs = [e for e in drawn_error_bars(ax, False) if abs(e[0] - pos) < 1e-9]
        close(errs[0][2], expect(means, "SEM")[2], f"SuperPlot SEM over experiment means {c}")
    drawn = sorted(x for _, vals in drawn_points(ax, False) for x in vals)
    assert np.allclose(drawn, sorted(df.v)), "a bar graph with replicates shows every value"
    # the SuperPlot (scatter dot): experiment means as big symbols, mean ± error of them
    fig = Figure()
    render(df, PlotSpec(kind="Scatter dot", x="c", y=["v"], replicate="rep", error="SEM"), fig)
    ax = fig.axes[0]
    drawn = [x for _, vals in drawn_points(ax, False) for x in vals]
    segs = [s for col in ax.collections if isinstance(col, LineCollection) for s in col.get_segments()]
    for c in ("ctrl", "drug"):
        means = df[df.c == c].groupby("rep").v.mean().to_numpy()
        for m in means:
            assert any(abs(d - m) < 1e-9 for d in drawn), f"experiment mean {m} of {c} not drawn"
        m, lo, hi = expect(means, "SEM")
        ys = {round(float(y), 9) for s in segs for y in s[:, 1]}
        for want in (m, lo, hi):
            assert any(abs(y - want) < 1e-7 for y in ys), f"SuperPlot line {want} of {c}"
    # several Y columns (wide data): one bar per column and category
    wide = pd.DataFrame({"c": ["a"] * 4 + ["b"] * 4, "m1": rng.normal(3, 1, 8), "m2": rng.normal(6, 1, 8)})
    fig = Figure()
    render(wide, PlotSpec(kind="Bar", x="c", y=["m1", "m2"], error="SD"), fig)
    want = [wide.loc[wide.c == c, m].mean() for c in "ab" for m in ("m1", "m2")]
    assert np.allclose([b[1] for b in drawn_bars(fig.axes[0], False)], want), "wide data bars"
    # % of control: each value divided by the control mean (per experiment when there are experiments)
    rows = [(c, float(v)) for c, mu in (("ctrl", 4.0), ("drug", 6.0)) for v in rng.normal(mu, 0.5, 5)]
    df = pd.DataFrame(rows, columns=["c", "v"])
    fig = Figure()
    render(df, PlotSpec(kind="Bar", x="c", y=["v"], normalize="% of control", norm_ref=["c", "ctrl"],
                        error="SD"), fig)
    base = df[df.c == "ctrl"].v.mean()
    for (pos, top), c in zip(drawn_bars(fig.axes[0], False), ["ctrl", "drug"]):
        v = 100 * df[df.c == c].v.to_numpy() / base
        close(top, v.mean(), f"% of control {c}")
        err = [e for e in drawn_error_bars(fig.axes[0], False) if abs(e[0] - pos) < 1e-9][0]
        close(err[2], expect(v, "SD")[2], f"% of control SD {c}")


def test_two_y_axes_put_each_series_on_its_axis():
    rng = np.random.default_rng(13)
    rows = [(x, s, float(rng.normal(x * (1 if s == "small" else 100), 0.3 * (1 if s == "small" else 100))))
            for x in (1, 2, 3) for s in ("small", "big") for _ in range(3)]
    df = pd.DataFrame(rows, columns=["x", "s", "v"])
    fig = Figure()
    render(df, PlotSpec(kind="XY two Y axes", x="x", y=["v"], group="s", y2_series=["big"]), fig)
    assert len(fig.axes) == 2
    for ax, s in zip(fig.axes, ("small", "big")):
        want = df[df.s == s].groupby("x").v.mean().to_numpy()
        assert any(len(ln.get_xydata()) == 3 and np.allclose(ln.get_xydata()[:, 1], want) for ln in ax.lines), \
            f"means of '{s}' not on its axis"


def test_survival_curve_steps_and_censor_marks():
    t = np.array([2, 3, 3, 5, 6, 8, 8, 9, 12, 15, 4, 7, 7, 10, 11, 14, 16, 18, 20, 22], float)
    e = np.array([1, 1, 0, 1, 1, 1, 0, 1, 1, 0, 1, 1, 1, 0, 1, 1, 0, 1, 1, 0])
    g = ["A"] * 10 + ["B"] * 10
    df = pd.DataFrame({"t": t, "e": e, "g": g})
    fig = Figure()
    render(df, PlotSpec(kind="Survival", x="t", y=["e"], group="g"), fig)
    ax = fig.axes[0]
    for name in ("A", "B"):
        tt, ee = t[np.array(g) == name], e[np.array(g) == name]
        s, steps = 1.0, []
        for ti in sorted(set(tt[ee == 1])):
            n_at = (tt >= ti).sum()
            d = ((tt == ti) & (ee == 1)).sum()
            s *= 1 - d / n_at
            steps.append((ti, s))
        found = False
        for ln in ax.lines:
            xy = ln.get_xydata()
            if len(xy) < 3:
                continue
            ok = True
            for ti, si in steps:          # just after each event time the curve is at S(ti)
                after = xy[xy[:, 0] >= ti - 1e-12]
                if not len(after):
                    ok = False
                    break
                last = xy[np.abs(xy[:, 0] - ti) < 1e-12]
                if not len(last) or not np.any(np.abs(last[:, 1] - si) < 1e-9 * (1 + 100 * (xy[:, 1].max() > 1.5))
                                               ) and not np.any(np.abs(last[:, 1] - 100 * si) < 1e-7):
                    ok = False
                    break
            found = found or ok
        assert found, f"Kaplan-Meier steps of {name}"


def test_estimation_difference_and_ci():
    rng = np.random.default_rng(2)
    a, b = rng.normal(10, 2, 6), rng.normal(13, 3, 8)
    df = pd.DataFrame({"g": ["ctrl"] * 6 + ["drug"] * 8, "v": np.r_[a, b]})
    fig = Figure()
    render(df, PlotSpec(kind="Estimation", x="g", y=["v"]), fig)
    diff = b.mean() - a.mean()
    va, vb = a.var(ddof=1) / 6, b.var(ddof=1) / 8
    dfw = (va + vb) ** 2 / (va ** 2 / 5 + vb ** 2 / 7)
    half = stats.t.ppf(0.975, dfw) * math.sqrt(va + vb)
    lines = [ln.get_xydata() for ax in fig.axes[0].child_axes for ln in ax.lines]
    assert any(len(xy) == 1 and abs(xy[0, 1] - diff) < 1e-9 for xy in lines), "mean difference"
    assert any(len(xy) == 2 and abs(xy[0, 1] - (diff - half)) < 1e-9 and abs(xy[1, 1] - (diff + half)) < 1e-9
               for xy in lines), "Welch 95% CI of the difference"
    # the groups' own mean ± SD beside the points
    main = [ln.get_xydata() for ln in fig.axes[0].lines]
    for v in (a, b):
        m, lo, hi = expect(v, "SD")
        assert any(abs(xy[0, 1] - lo) < 1e-7 for xy in main) and any(abs(xy[-1, 1] - hi) < 1e-7 for xy in main)



def test_new_line_in_a_renamed_name():
    from explot.labels import newlines
    assert newlines("$\\nu$ A\\nB") == "$\\nu$ A\nB"           # never inside math
    df = pd.DataFrame({"C": ["a", "b"] * 3, "G": ["x"] * 3 + ["y"] * 3, "V": range(6)})
    spec = PlotSpec(kind="Bar", x="C", y=["V"], group="G",
                    categories={"x": {"order": ["a", "b"], "rename": {"b": "$\\mathit{Mp}$PIF\\n(1-423)"}},
                                "group": {"order": ["x", "y"], "rename": {"y": "y\\nz"}}})
    fig = Figure()
    render(df, spec, fig)
    ax = fig.axes[0]
    assert [t.get_text() for t in ax.get_xticklabels()][1] == "$\\mathit{Mp}$PIF\n(1-423)"
    assert "y\nz" in [t.get_text() for t in ax.get_legend().get_texts()]



def test_compact_brackets_and_a_y_maximum_below_them():
    rng = np.random.default_rng(3)
    means = {"a": (50, 35, 18), "b": (70, 40, 14), "c": (34, 29, 7)}
    rows = [(c, g, m + rng.normal(0, m * 0.05)) for c, ms in means.items() for g, m in zip("xyz", ms)
            for _ in range(3)]
    df = pd.DataFrame(rows, columns=["C", "G", "V"])

    def draw(**kw):
        spec = PlotSpec(kind="Bar", x="C", y=["V"], group="G", stats=True, **kw)
        fig = Figure()
        render(df, spec, fig)
        return fig, fig.axes[0]
    tops = [draw(bracket_spacing=m)[1].get_ylim()[1] for m in ("Compact", "Medium", "Relaxed")]
    assert tops[0] < tops[1] < tops[2] and tops[0] < tops[2] * 0.85  # less room for the brackets
    assert PlotSpec().bracket_spacing == "Compact"
    fig, ax = draw(bracket_spacing="Compact", y_max=60.0)
    assert ax.get_ylim()[1] == 60.0                                   # the user's top is kept
    r = fig.canvas.get_renderer()
    stats = [a for a in ax.get_children() if a.get_gid() == "explot:stats"]
    top = max(a.get_window_extent(r).y1 for a in stats)
    assert top > ax.get_window_extent(r).y1                           # brackets above the axis
    assert ax.get_legend().get_window_extent(r).y0 >= top             # the legend above them
    fig, ax = draw(title="T")
    r = fig.canvas.get_renderer()
    assert ax.title.get_window_extent(r).y0 >= ax.get_legend().get_window_extent(r).y1 - 1  # title above


if __name__ == "__main__":
    tests = [(n, f) for n, f in sorted(globals().items()) if n.startswith("test_") and callable(f)]
    failed = 0
    for name, fn in tests:
        try:
            fn()
            print(f"PASS {name}")
        except Exception as e:      # noqa: BLE001
            failed += 1
            import traceback
            traceback.print_exc()
            print(f"FAIL {name}: {type(e).__name__}: {e}")
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
