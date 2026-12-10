"""The graph as the user sees it: an image of the figure that knows what is under the mouse.

Hovering outlines the element under the mouse (title, axis, legend, bars, brackets, fitted curve …),
a click asks the window to open its settings, and the legend can be dragged to a new place.
The figure is drawn by matplotlib (Agg); this widget only maps mouse positions to its artists.
"""

from matplotlib.backend_bases import MouseEvent
from matplotlib.colors import to_hex
from matplotlib.patches import Rectangle
from matplotlib.text import Text
from PySide6.QtCore import QRectF, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QLabel, QToolTip

HINTS = {
    "title": "Title: click to edit",
    "x_label": "X-axis title: click to edit",
    "y_label": "Y-axis title: click to edit",
    "y2_label": "Right Y-axis title: click to edit",
    "x_axis": "X axis: click for range, ticks and scale",
    "categories": "Categories: click to reorder, rename or hide them",
    "y_axis": "Y axis: click for range, ticks and scale",
    "y2_axis": "Right Y axis: click for its range and scale",
    "legend": "Legend: drag to move it, click for its settings",
    "stats": "Statistics: click for tests and comparisons",
    "fit": "Fitted curve: click for the model and its options",
    "band": "Shaded range: click to change it",
    "colorbar": "Colour scale: click for the heatmap options",
    "plot": "Plot area: click for its size",
}


class GraphCanvas(QLabel):
    picked = Signal(dict)            # {"kind": ..., "colour": "#rrggbb" (data only)}
    legend_moved = Signal(tuple)     # new lower-left corner of the legend, in plot-area fractions

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self.fig = None
        self.categorical = False
        self.groups = {}             # "#rrggbb" -> group name (to find the group of a clicked bar)
        self._hover = None           # (target, QRectF)
        self._drag = None            # {"start": QPointF, "rect": QRectF, "legend": Legend, "pos": QPointF}
        self._mark = None            # QRectF of the comparison chosen in the Results table

    # -------------------------------------------------------------- figure
    def set_figure(self, fig, categorical=False, groups=None):
        """Call after each render (the image and the artists must belong to the same drawing)."""
        self.fig = fig if fig is not None and fig.axes else None
        self.categorical = categorical
        self.groups = {}
        for name, col in (groups or {}).items():
            try:
                self.groups.setdefault(to_hex(col, keep_alpha=False), name)
            except ValueError:
                pass
        self._hover, self._drag, self._mark = None, None, None
        self.update()

    def mark_comparison(self, index):
        """Outline the bracket (or stars) of comparison ``index`` of the statistics; None clears it.
        Returns True if that comparison is drawn on the graph."""
        self._mark = None
        if self.fig is not None and index is not None and index >= 0:
            try:
                r = self._renderer()
                boxes = [a.get_window_extent(r) for ax in self.fig.axes for a in ax.get_children()
                         if getattr(a, "explot_comparison", None) == index and a.get_visible()]
            except Exception:
                boxes = []
            if boxes:
                from matplotlib.transforms import Bbox
                self._mark = self._to_widget(Bbox.union(boxes)).adjusted(-4, -3, 4, 3)
        self.update()
        return self._mark is not None

    def _group_of(self, colour):
        """The group drawn in ``colour``: the nearest group colour (bars are drawn a little desaturated)."""
        from matplotlib.colors import to_rgb
        if not colour or not self.groups:
            return None
        c = to_rgb(colour)
        best = min(self.groups, key=lambda g: sum((a - b) ** 2 for a, b in zip(to_rgb(g), c)))
        dist = sum((a - b) ** 2 for a, b in zip(to_rgb(best), c)) ** 0.5
        return self.groups[best] if dist < 0.12 else None

    def _renderer(self):
        canvas = self.fig.canvas
        return canvas.get_renderer()

    def _to_display(self, p):
        """Widget point -> matplotlib display coordinates (pixels at the figure dpi, y up)."""
        w, h = max(self.width(), 1), max(self.height(), 1)
        bb = self.fig.bbox
        return p.x() / w * bb.width, (1 - p.y() / h) * bb.height

    def _to_widget(self, bbox):
        fb = self.fig.bbox
        w, h = self.width(), self.height()
        return QRectF(bbox.x0 / fb.width * w, (1 - bbox.y1 / fb.height) * h,
                      bbox.width / fb.width * w, bbox.height / fb.height * h)

    # -------------------------------------------------------------- hit test
    def hit(self, p):
        """(target, bbox in display coordinates) of what is under widget point ``p``, or (None, None)."""
        if self.fig is None:
            return None, None
        try:
            target, bb = self._hit(*self._to_display(p))
        except Exception:            # a half-drawn figure must never break the window
            return None, None
        if target is not None and target["kind"] == "data":
            name = self._group_of(target.get("colour"))
            if name is not None:
                target["group"] = name
                target["hint"] = f"{name}: click to change its colour"
            else:
                target["hint"] = "Click for bars, points and error bars"
        return target, bb

    def _hit(self, x, y):
        r = self._renderer()
        ev = MouseEvent("motion_notify_event", self.fig.canvas, x, y)
        inside = lambda a: a.get_visible() and a.get_window_extent(r).contains(x, y)   # noqa: E731

        def text_hit(t):
            return isinstance(t, Text) and t.get_text().strip() and inside(t)

        legends = list(self.fig.legends) + [a.get_legend() for a in self.fig.axes if a.get_legend()]
        for leg in legends:
            if leg is not None and inside(leg):
                return {"kind": "legend", "legend": leg}, leg.get_window_extent(r)
        axes = [a for a in self.fig.axes if a.get_visible()]
        for ax in axes:
            right = ax.yaxis.get_label_position() == "right"
            for t, kind in ((ax.title, "title"), (ax._left_title, "title"), (ax._right_title, "title"),
                            (ax.xaxis.label, "x_label"), (ax.yaxis.label, "y2_label" if right else "y_label")):
                if text_hit(t):
                    return {"kind": kind}, t.get_window_extent(r)
            for t in self.fig.texts:
                if text_hit(t):
                    return {"kind": "title"}, t.get_window_extent(r)
        for ax in axes:                                   # tagged elements first: they sit on top
            for a in ax.get_children():
                gid = a.get_gid() or ""
                if not gid.startswith("explot:") or not a.get_visible():
                    continue
                kind = gid.split(":", 1)[1]
                if isinstance(a, Text):
                    if text_hit(a):
                        return {"kind": kind}, a.get_window_extent(r)
                elif kind != "band" and a.contains(ev)[0]:
                    return {"kind": kind}, a.get_window_extent(r)
        for ax in axes:
            if getattr(ax, "_colorbar", None) is not None and inside(ax):
                return {"kind": "colorbar"}, ax.get_window_extent(r)
            hit = self._data_hit(ax, ev, x, y, r)
            if hit:
                return hit
        for ax in axes:
            right = ax.yaxis.get_label_position() == "right"
            for axis, kind in ((ax.xaxis, "categories" if self.categorical else "x_axis"),
                               (ax.yaxis, "y2_axis" if right else "y_axis")):
                bb = axis.get_tightbbox(r)
                if bb is not None and axis.get_visible() and bb.contains(x, y):
                    return {"kind": kind}, bb
        for ax in axes:                                   # bands lie under the data: checked late
            for a in ax.get_children():
                if (a.get_gid() or "") == "explot:band" and a.get_visible() and a.contains(ev)[0]:
                    return {"kind": "band"}, a.get_window_extent(r)
        for ax in axes:
            if getattr(ax, "_colorbar", None) is None and ax.get_window_extent(r).contains(x, y) \
                    and ax.patch.get_visible():
                return {"kind": "plot"}, ax.get_window_extent(r)
        return None, None

    def _data_hit(self, ax, ev, x, y, r):
        """Bars, boxes, points and lines: the target carries their colour (to find the group)."""
        from matplotlib.collections import Collection
        from matplotlib.lines import Line2D
        from matplotlib.transforms import Bbox
        for a in reversed(ax.get_children()):            # topmost first
            if a.get_gid() or not a.get_visible() or a is ax.patch:
                continue
            if isinstance(a, Rectangle):
                if a.get_width() == 0 or a.get_height() == 0 or not a.contains(ev)[0]:
                    continue
                fc = a.get_facecolor()
                colour = fc if fc[3] > 0 else a.get_edgecolor()
                return {"kind": "data", "colour": to_hex(colour, keep_alpha=False)}, a.get_window_extent(r)
            if isinstance(a, Collection):
                ok, info = a.contains(ev)
                if not ok:
                    continue
                ind = list(info.get("ind", []))[:1]
                fcs, ecs = a.get_facecolors(), a.get_edgecolors()
                cols = fcs if len(fcs) else ecs
                if not len(cols):
                    continue
                colour = cols[ind[0] % len(cols)] if ind else cols[0]
                offs = a.get_offsets()
                if ind and len(offs):
                    px, py = a.get_offset_transform().transform(offs[ind[0]])
                    rad = max(5.0, (a.get_sizes()[0] if len(a.get_sizes()) else 25) ** 0.5 * self.fig.dpi / 72)
                    bb = Bbox([[px - rad, py - rad], [px + rad, py + rad]])
                else:
                    bb = a.get_window_extent(r)
                return {"kind": "data", "colour": to_hex(colour, keep_alpha=False)}, bb
            if isinstance(a, Line2D) and len(a.get_xdata()) > 1 and a.contains(ev)[0]:
                bb = a.get_window_extent(r)
                return {"kind": "data", "colour": to_hex(a.get_color(), keep_alpha=False)}, bb
        return None

    # -------------------------------------------------------------- mouse
    def mouseMoveEvent(self, e):
        p = e.position()
        if self._drag is not None:
            self._drag["pos"] = p
            self.update()
            return
        target, bb = self.hit(p)
        if target is None:
            if self._hover is not None:
                self._hover = None
                self.unsetCursor()
                QToolTip.hideText()
                self.update()
            return
        rect = self._to_widget(bb).adjusted(-3, -3, 3, 3)
        if self._hover is None or self._hover[1] != rect:
            self._hover = (target, rect)
            self.setCursor(Qt.OpenHandCursor if target["kind"] == "legend" else Qt.PointingHandCursor)
            hint = HINTS.get(target["kind"], "")
            if target["kind"] == "data" and target.get("hint"):
                hint = target["hint"]
            QToolTip.showText(e.globalPosition().toPoint(), hint, self)
            self.update()

    def leaveEvent(self, e):
        if self._drag is None:
            self._hover = None
            self.unsetCursor()
            self.update()
        super().leaveEvent(e)

    def mousePressEvent(self, e):
        if e.button() != Qt.LeftButton:
            return super().mousePressEvent(e)
        target, bb = self.hit(e.position())
        if target is not None and target["kind"] == "legend" and target["legend"] in \
                [a.get_legend() for a in self.fig.axes]:
            self._drag = {"start": e.position(), "pos": e.position(), "rect": self._to_widget(bb),
                          "legend": target["legend"], "target": target}
            self.setCursor(Qt.ClosedHandCursor)
            return
        self._press = (target, e.position())

    def mouseReleaseEvent(self, e):
        if e.button() != Qt.LeftButton:
            return super().mouseReleaseEvent(e)
        drag, self._drag = self._drag, None
        if drag is not None:
            d = e.position() - drag["start"]
            self.setCursor(Qt.OpenHandCursor)
            self.update()
            if abs(d.x()) + abs(d.y()) < 4:              # a click, not a drag
                self.picked.emit({"kind": "legend"})
                return
            leg = drag["legend"]
            bb = leg.get_window_extent(self._renderer())
            w, h, fb = self.width(), self.height(), self.fig.bbox
            x0 = bb.x0 + d.x() / w * fb.width
            y0 = bb.y0 - d.y() / h * fb.height
            fx, fy = leg.axes.transAxes.inverted().transform((x0, y0))
            self.legend_moved.emit((round(float(fx), 4), round(float(fy), 4)))
            return
        press = getattr(self, "_press", None)
        self._press = None
        if press is None or press[0] is None:
            return
        target, p0 = press
        moved = e.position() - p0
        if abs(moved.x()) + abs(moved.y()) < 6:
            self.picked.emit({k: v for k, v in target.items() if k != "legend"})

    # -------------------------------------------------------------- painting
    def paintEvent(self, e):
        super().paintEvent(e)
        if self.fig is None or (self._hover is None and self._drag is None and self._mark is None):
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        accent = QColor("#2f7ef6")
        if self._mark is not None:
            fill = QColor("#f5a623")
            fill.setAlpha(45)
            p.setPen(QPen(QColor("#e08a00"), 1.6))
            p.setBrush(fill)
            p.drawRoundedRect(self._mark, 4, 4)
            if self._hover is None and self._drag is None:
                p.end()
                return
        if self._drag is not None:
            r = self._drag["rect"]
            d = self._drag["pos"] - self._drag["start"]
            moved = r.translated(d)
            pm = self.pixmap()
            if pm is not None and not pm.isNull():
                ratio = pm.devicePixelRatio()
                src = QRectF(r.x() * ratio, r.y() * ratio, r.width() * ratio, r.height() * ratio)
                p.fillRect(r, QColor(255, 255, 255, 200))          # the legend leaves its old place
                p.setOpacity(0.85)
                p.drawPixmap(moved, pm, src)
                p.setOpacity(1.0)
            pen = QPen(accent, 1.2, Qt.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.NoBrush)
            p.drawRoundedRect(moved.adjusted(-3, -3, 3, 3), 3, 3)
        else:
            fill = QColor(accent)
            fill.setAlpha(22)
            p.setPen(QPen(accent, 1.4))
            p.setBrush(fill)
            p.drawRoundedRect(self._hover[1], 3, 3)
        p.end()

    def hover_rect(self):
        return None if self._hover is None else self._hover[1]

