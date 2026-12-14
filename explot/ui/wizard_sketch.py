"""A schematic of the user's graph for the test wizard: which values are compared, which comparisons are
corrected together (families), what is paired or pooled, and where the data need attention.

It is drawn from the real categories, groups, means, n and SDs, but simplified (a few dots per bar), so the
annotations stay readable; it is not the plot itself."""

import math

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetricsF, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QSizePolicy, QWidget

MAX_CATS = 5          # categories drawn; more are summarised as "+N more"
MAX_GROUPS = 6
GROUP_COLORS = ["#7f7f7f", "#3b6fb6", "#2a9d8f", "#e9a23b", "#b5487a", "#6a51a3"]
EXPERIMENT_COLORS = ["#d1495b", "#00798c", "#edae49", "#66a182", "#8d6a9f", "#2e4057"]
FAMILY = QColor("#6a51a3")      # one family (corrected together)
ACROSS = QColor("#c0502e")      # the correction across categories
WARN = QColor("#b26b00")
POOL = QColor(106, 81, 163, 38)


class Cell:
    def __init__(self, category, group, mean, n, sd):
        self.category, self.group, self.mean, self.n, self.sd = category, group, mean, n, sd


class GraphSketch(QWidget):
    """Set the data with ``set_data`` and what to show with ``show``; both repaint."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(380, 300)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.cats, self.groups, self.cells = [None], ["A", "B", "C"], {}
        self.state = {}

    # ------------------------------------------------------------------ input
    def set_data(self, cells, units=0):
        """cells: Cell objects of the graph (category None for ungrouped data); units: experiments."""
        cats, groups = [], []
        for c in cells:
            if c.category not in cats:
                cats.append(c.category)
            if c.group not in groups:
                groups.append(c.group)
        self.cats = cats or [None]
        self.groups = groups or ["A", "B", "C"]
        self.cells = {(c.category, c.group): c for c in cells}
        self.units = units
        self.update()

    def show(self, **state):          # noqa: A003 - not QWidget.show: the widget is shown by its layout
        """focus: replicates | paired | compare | grouped | family | values | summary; paired, compare
        ('all' | 'control' | 'selected'), control (group name), analysis ('own' | 'graph' | 'two_way'),
        superplot, ranks, log (fold changes: a log axis), warn ({category or None: text}), family_method (the
        correction within a family), fdr (the correction across the categories is the false discovery rate)."""
        self.state = state
        self.update()
        super().show()

    # ------------------------------------------------------------------ helpers
    def _heights(self):
        means = [c.mean for c in self.cells.values() if c.mean is not None and math.isfinite(c.mean)]
        if not means:
            return lambda c: 0.6 + 0.1 * (self.groups.index(c[1]) % 3)
        lo, hi = min(means), max(means)
        if lo >= 0 and hi > 0:
            return lambda key: max(0.02, (self.cells[key].mean / hi) if key in self.cells else 0.5)
        span = (hi - lo) or 1.0
        return lambda key: 0.25 + 0.75 * ((self.cells[key].mean - lo) / span if key in self.cells else 0.5)

    def _dots_shown(self):
        """Illustrative dots on the pages about the values themselves; elsewhere bars with SD whiskers."""
        if self._log_wanted():
            return False
        focus = self.state.get("focus")
        return focus in ("replicates", "paired") or (focus == "values" and bool(self.state.get("ranks")))

    def _log_wanted(self):
        return bool(self.state.get("log")) and self.state.get("focus") in ("values", "grouped", "compare", "summary")

    def _log_map(self, base, bar_top):
        """value → y on a log axis (None unless fold changes are shown and every mean and SD is known)."""
        cells = list(self.cells.values())
        if not self._log_wanted() or not cells or any(
                c.mean is None or not math.isfinite(c.mean) or c.mean <= 0 or not c.sd or not math.isfinite(c.sd)
                for c in cells):
            return None
        lows = [max(c.mean - c.sd, c.mean * 0.2) for c in cells]
        highs = [c.mean + c.sd for c in cells]
        l0, l1 = math.log(min(lows)) - 0.15, math.log(max(highs))
        span = (l1 - l0) or 1.0
        return lambda v: base - (base - bar_top) * (0.06 + 0.94 * (math.log(v) - l0) / span)

    def _log_cells(self, p, cats, groups, cell_x, bw, tops, ymap, fg, muted, area):
        """On a log axis: each mean as a point with its SD (no bars: a log axis has no zero to start from)."""
        for ci, cat in enumerate(cats):
            for gi, g in enumerate(groups):
                c = self.cells.get((cat, g))
                if c is None:
                    continue
                cx = cell_x(ci, gi) + bw / 2
                y, y_hi, y_lo = ymap(c.mean), ymap(c.mean + c.sd), ymap(max(c.mean - c.sd, c.mean * 0.2))
                p.setPen(QPen(fg, 1))
                p.drawLine(QPointF(cx, y_hi), QPointF(cx, y_lo))
                for yy in (y_hi, y_lo):
                    p.drawLine(QPointF(cx - bw * 0.18, yy), QPointF(cx + bw * 0.18, yy))
                col = QColor(GROUP_COLORS[gi % len(GROUP_COLORS)])
                p.setBrush(col)
                p.setPen(QPen(QColor("white"), 1))
                p.drawEllipse(QPointF(cx, y), 5.5, 5.5)
                tops[(ci, gi)] = y_hi
        self._text(p, QRectF(area.right() - 320, self.height() - 20, 320, 14),
                   "log axis: equal ratios, equal distances", muted, Qt.AlignRight | Qt.AlignVCenter, 8)

    def _sd_scale(self):
        """Pixels per unit (as a fraction of the bar area) for SD whiskers, matching _heights."""
        means = [c.mean for c in self.cells.values() if c.mean is not None and math.isfinite(c.mean)]
        if not means:
            return 0
        lo, hi = min(means), max(means)
        if lo >= 0 and hi > 0:
            return 1 / hi
        return 0.75 / ((hi - lo) or 1.0)

    def _text(self, p, rect, text, color, flags=Qt.AlignCenter, size=9, bold=False):
        f = QFont(self.font())
        f.setPointSizeF(size)
        f.setBold(bold)
        p.setFont(f)
        p.setPen(color)
        p.drawText(rect, flags | Qt.TextWordWrap, text)

    def _dashed_box(self, p, rect, color, width=1.2):
        pen = QPen(color, width, Qt.DashLine)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(rect, 6, 6)

    # ------------------------------------------------------------------ paint
    def paintEvent(self, _):          # noqa: N802 - Qt name
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        pal = self.palette()
        fg = pal.color(pal.ColorRole.WindowText)
        muted = QColor(fg)
        muted.setAlpha(150)
        dark = pal.color(pal.ColorRole.Window).lightness() < 128
        self._family = QColor("#b3a6e6") if dark else FAMILY
        self._across = QColor("#f08a62") if dark else ACROSS
        s = self.state
        focus = s.get("focus", "summary")
        analysis = s.get("analysis", "own")
        grouped = len(self.cats) > 1 or self.cats[0] is not None
        cats = self.cats[:MAX_CATS]
        groups = self.groups[:MAX_GROUPS]
        k = len(groups)

        W, H = self.width(), self.height()
        top, bottom, left, right = 46, 58, 14, 14
        area = QRectF(left, top, W - left - right, H - top - bottom)
        # bars take the lower part; brackets the space above them
        bar_top = area.top() + area.height() * 0.38
        base = area.bottom()
        n_slots = len(cats) * k + (len(cats) - 1) * 1.2
        slot = min(area.width() / max(n_slots, 1), 90.0)
        bw = slot * 0.72
        x_start = area.left() + (area.width() - n_slots * slot) / 2
        height = self._heights()
        scale = self._sd_scale()

        def cell_x(ci, gi):
            return x_start + (ci * (k + 1.2) + gi) * slot + (slot - bw) / 2

        def cat_rect(ci):
            x0 = cell_x(ci, 0) - slot * 0.3
            x1 = cell_x(ci, k - 1) + bw + slot * 0.3
            return QRectF(x0, area.top() - 4, x1 - x0, base - area.top() + 22)

        # pooled variance of the two-way ANOVA: one band behind every cell
        if grouped and analysis == "two_way" and focus in ("grouped", "family", "summary"):
            band = QRectF(area.left() - 4, bar_top - 6, area.width() + 8, base - bar_top + 10)
            p.setPen(Qt.NoPen)
            p.setBrush(POOL)
            p.drawRoundedRect(band, 6, 6)

        # bars and dots
        tops = {}
        ymap = self._log_map(base, bar_top)
        if ymap is not None:
            self._log_cells(p, cats, groups, cell_x, bw, tops, ymap, fg, muted, area)
        for ci, cat in enumerate(cats if ymap is None else []):
            for gi, g in enumerate(groups):
                key = (cat, g)
                h = height(key) if key in self.cells or not self.cells else 0.0
                x = cell_x(ci, gi)
                y = base - (base - bar_top) * h
                tops[(ci, gi)] = y
                color = QColor(GROUP_COLORS[gi % len(GROUP_COLORS)])
                if s.get("ranks") and focus in ("values", "summary"):
                    pass                    # ranks: no bar, only the dots and their median
                else:
                    color.setAlpha(170)
                    p.setPen(Qt.NoPen)
                    p.setBrush(color)
                    p.drawRect(QRectF(x, y, bw, base - y))
                cell = self.cells.get(key)
                if cell is not None and scale and cell.sd and math.isfinite(cell.sd) and not self._dots_shown() \
                        and not (s.get("ranks") and focus in ("values", "summary")):
                    e = min((base - bar_top) * cell.sd * scale, base - bar_top + 20)
                    cx = x + bw / 2
                    p.setPen(QPen(fg, 1))
                    p.drawLine(QPointF(cx, y - e), QPointF(cx, min(base, y + e)))
                    p.drawLine(QPointF(cx - bw * 0.18, y - e), QPointF(cx + bw * 0.18, y - e))
                    tops[(ci, gi)] = y - e
        self._dots(p, cats, groups, cell_x, bw, tops, base, fg)

        # axis line and category / group labels
        p.setPen(QPen(muted, 1))
        p.drawLine(QPointF(area.left() - 4, base), QPointF(area.right() + 4, base))
        for ci, cat in enumerate(cats):
            r = cat_rect(ci)
            if grouped:
                self._text(p, QRectF(r.left(), base + 3, r.width(), 16), str(cat), fg, size=9, bold=True)
            else:
                for gi, g in enumerate(groups):
                    self._text(p, QRectF(cell_x(ci, gi) - slot * 0.4, base + 3, bw + slot * 0.8, 16),
                               str(g), fg, size=8)
        if len(self.cats) > MAX_CATS:
            self._text(p, QRectF(area.right() - 160, H - 20, 160, 14),
                       f"+{len(self.cats) - MAX_CATS} more categories", muted, Qt.AlignRight | Qt.AlignVCenter, 8)
        if grouped:                         # legend of the groups
            x = area.left()
            for gi, g in enumerate(groups):
                c = QColor(GROUP_COLORS[gi % len(GROUP_COLORS)])
                p.setPen(Qt.NoPen)
                p.setBrush(c)
                p.drawRect(QRectF(x, H - 16, 8, 8))
                self._text(p, QRectF(x + 11, H - 20, 80, 14), str(g), muted, Qt.AlignLeft | Qt.AlignVCenter, 8)
                x += 16 + min(80, 6 * len(str(g)) + 8)

        # comparisons, families, corrections
        if focus in ("compare", "family", "grouped", "summary"):
            self._comparisons(p, cats, groups, cell_x, bw, tops, area, fg, muted)
        if focus in ("compare", "family", "grouped", "summary"):
            self._families(p, cats, groups, cat_rect, area, grouped, analysis, fg)

        # warnings at the cells they concern
        for cat, text in (s.get("warn") or {}).items():
            ci = cats.index(cat) if cat in cats else None
            r = cat_rect(ci) if ci is not None else QRectF(area.right() - 20, area.top(), 20, 20)
            c = QPointF(r.right() - 8, bar_top - 14) if ci is not None else QPointF(area.right() - 8, area.top() + 8)
            path = QPainterPath()
            path.moveTo(c.x(), c.y() - 8)
            path.lineTo(c.x() + 8, c.y() + 6)
            path.lineTo(c.x() - 8, c.y() + 6)
            path.closeSubpath()
            p.setPen(Qt.NoPen)
            p.setBrush(WARN)
            p.drawPath(path)
            self._text(p, QRectF(c.x() - 8, c.y() - 6, 16, 12), "!", QColor("white"), size=8, bold=True)

        p.end()

    def _dots(self, p, cats, groups, cell_x, bw, tops, base, fg):
        """A few dots per cell; paired designs link the same subject; SuperPlots colour the experiments."""
        s = self.state
        focus = s.get("focus")
        superplot = s.get("superplot")
        paired = s.get("paired")
        show = self._dots_shown()
        if not show:
            return
        clusters = superplot or (focus == "replicates")
        n_dots = 3 if clusters else 4
        for ci, cat in enumerate(cats):
            prev = None
            for gi, g in enumerate(groups):
                y0 = tops[(ci, gi)]
                x0 = cell_x(ci, gi)
                spread = max(16.0, (base - y0) * 0.3)
                pts = []
                for j in range(n_dots):
                    # each subject keeps its level in every group (what pairing removes), plus a little noise
                    off = (j - (n_dots - 1) / 2) / max(n_dots - 1, 1) * 2 + ((gi * 7 + j * 3 + ci) % 5 - 2) * 0.08
                    pts.append(QPointF(x0 + bw * (0.2 + 0.6 * j / max(n_dots - 1, 1)), y0 + off * spread * 0.5))
                if clusters:            # many cells per experiment (and, for a SuperPlot, their means)
                    h = max(24.0, (base - y0) * 0.45)
                    for j, pt in enumerate(pts):
                        col = QColor(EXPERIMENT_COLORS[j % len(EXPERIMENT_COLORS)])
                        col.setAlpha(120 if superplot else 200)
                        p.setPen(Qt.NoPen)
                        p.setBrush(col)
                        for t in range(9):
                            dy = (((t * 7 + j * 3 + gi) % 9) - 4) / 4.0 * h * 0.5
                            dx = (((t * 5 + j) % 5) - 2) * bw * 0.04
                            p.drawEllipse(QPointF(pt.x() + dx, pt.y() + dy), 2.0, 2.0)
                        if superplot:
                            col.setAlpha(255)
                            p.setBrush(col)
                            p.setPen(QPen(QColor("white"), 1.2))
                            p.drawEllipse(pt, 5.0, 5.0)
                else:
                    p.setPen(QPen(fg, 0.8))
                    p.setBrush(QColor(255, 255, 255, 230))
                    for pt in pts:
                        p.drawEllipse(pt, 2.8, 2.8)
                if s.get("ranks") and focus in ("values", "summary"):
                    ys = sorted(pt.y() for pt in pts)
                    med = ys[len(ys) // 2]
                    p.setPen(QPen(QColor(GROUP_COLORS[gi % len(GROUP_COLORS)]), 2))
                    p.drawLine(QPointF(x0, med), QPointF(x0 + bw, med))
                if paired and prev is not None:
                    for j, (a, b) in enumerate(zip(prev, pts)):
                        c = QColor(EXPERIMENT_COLORS[j % len(EXPERIMENT_COLORS)]) if superplot else QColor(fg)
                        c.setAlpha(170 if superplot else 120)
                        p.setPen(QPen(c, 1.2 if superplot else 0.8))
                        p.drawLine(a, b)
                prev = pts

    def _pairs(self, groups):
        s = self.state
        k = len(groups)
        mode = s.get("compare", "all")
        if mode == "control":
            c = groups.index(s["control"]) if s.get("control") in groups else 0
            return [(c, j) for j in range(k) if j != c]
        if mode == "selected":
            return []
        return [(i, j) for i in range(k) for j in range(i + 1, k)]

    def _comparisons(self, p, cats, groups, cell_x, bw, tops, area, fg, muted):
        pairs = self._pairs(groups)
        k = len(groups)
        mode = self.state.get("compare", "all")
        for ci in range(len(cats)):
            hi = min(tops[(ci, gi)] for gi in range(k))
            if mode == "selected":
                self._text(p, QRectF(cell_x(ci, 0) - 6, hi - 30, cell_x(ci, k - 1) + bw - cell_x(ci, 0) + 12, 26),
                           "pairs you tick", muted, size=8)
                continue
            if len(pairs) > 6:      # too many brackets to draw: say how many
                self._text(p, QRectF(cell_x(ci, 0) - 6, hi - 30, cell_x(ci, k - 1) + bw - cell_x(ci, 0) + 12, 26),
                           f"{len(pairs)} pairs", fg, size=8)
                continue
            step = min(11.0, max(6.0, (hi - area.top() - 18) / max(len(pairs), 1)))
            for level, (i, j) in enumerate(sorted(pairs, key=lambda q: q[1] - q[0])):
                y = hi - 8 - level * step
                xa, xb = cell_x(ci, i) + bw / 2, cell_x(ci, j) + bw / 2
                p.setPen(QPen(fg, 0.9))
                p.drawLine(QPointF(xa, y + 3), QPointF(xa, y))
                p.drawLine(QPointF(xa, y), QPointF(xb, y))
                p.drawLine(QPointF(xb, y), QPointF(xb, y + 3))

    def _families(self, p, cats, groups, cat_rect, area, grouped, analysis, fg):
        m = len(self._pairs(groups))
        method = self.state.get("family_method", "")
        if grouped and analysis == "two_way":
            self._text(p, QRectF(area.left(), area.top() - 40, area.width(), 16),
                       "one model, one pooled variance for all cells", self._family, size=9)
            self._text(p, QRectF(area.left(), area.top() - 24, area.width(), 16),
                       "groups compared within each category", fg, size=8)
            return
        if m == 1 and not grouped:
            return                  # one comparison: nothing to correct
        label = ("1 test" if m == 1 else f"m = {m}" + (f", {method}" if method else "")) if m else "pairs you tick"
        f = QFont(self.font())
        f.setPointSizeF(8)
        fits = QFontMetricsF(f).horizontalAdvance(label) + 8 <= cat_rect(0).width()
        short = label if fits else label.split(",")[0]
        for ci in range(len(cats)):
            r = cat_rect(ci)
            self._dashed_box(p, r, self._family)
            self._text(p, QRectF(r.left(), r.top() + 2, r.width(), 14), short, self._family, size=8)
        if grouped and analysis == "graph":
            n = len(self.cats)
            outer = QRectF(cat_rect(0).left() - 6, area.top() - 22, cat_rect(len(cats) - 1).right()
                           - cat_rect(0).left() + 12, cat_rect(0).bottom() - area.top() + 28)
            self._dashed_box(p, outer, self._across, 1.6)
            if self.state.get("fdr"):
                label = f"then the false discovery rate across the {n} categories (Benjamini-Hochberg)"
            else:
                label = f"then corrected across the {n} categories ({'Holm-Šídák' if m == 1 else 'Šídák'})"
            self._text(p, QRectF(outer.left(), outer.top() + 2, outer.width(), 14), label, self._across,
                       size=9, bold=True)
        elif grouped:
            self._text(p, QRectF(area.left(), area.top() - 40, area.width(), 16),
                       "each category's test stands on its own" if m == 1 else
                       "each box is one family: corrected within the category only", self._family, size=9)
        else:
            self._text(p, QRectF(area.left(), area.top() - 40, area.width(), 16),
                       f"one family: the {m} comparisons are corrected together" if m else
                       "only the pairs you tick are corrected together", self._family, size=9)
