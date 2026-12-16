"""The Plates tab: plate-reader data, the plate layout (samples, treatments, replicates, blanks) and the
analysis that makes an ordinary, linked data sheet of them (endpoint, kinetic slope, ratio, SEAP)."""
import html
import json

import numpy as np
import pandas as pd
from PySide6.QtCore import QPointF, QRectF, QSettings, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QKeySequence, QPainter, QPainterPath, QPen, QShortcut
from PySide6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFileDialog, QHBoxLayout, QInputDialog,
    QLabel, QLineEdit, QListWidget, QListWidgetItem, QMenu, QMessageBox, QPushButton, QScrollArea, QSizePolicy,
    QSpinBox, QSplitter, QTableWidget, QTableWidgetItem, QTabWidget, QToolButton, QVBoxLayout, QWidget,
)

from pathlib import Path

from ..plates import analysis as A
from ..plates import readers
from ..plates.model import ROW_LETTERS, WELL_TYPES, Plate, well_rc

EXAMPLES = Path(__file__).resolve().parents[2] / "sample_data" / "plates"
from .panels import combo, form_box, muted

# light colours for the sample names on the plate (and darker ones for the type marks)
NAME_COLOURS = ["#cfe3f6", "#fbd9b4", "#cdebd0", "#f6c9cf", "#e1d6f2", "#f8efb0", "#c8ece9", "#f3d1ea",
                "#dcdcdc", "#e6d3bf", "#bfe0f0", "#dff0c0"]
TYPE_MARK = {"Blank": "#8a8a8a", "Standard": "#d79b00", "Control": "#7a4fb5"}
FILE_FILTER = "Plate reader exports (*.xlsx *.xls *.csv *.tsv *.txt);;All files (*)"


def _viridis(f):
    """A colour of the viridis map for 0 ≤ f ≤ 1."""
    stops = [(0.267, 0.005, 0.329), (0.229, 0.322, 0.546), (0.128, 0.567, 0.551), (0.369, 0.789, 0.383),
             (0.993, 0.906, 0.144)]
    f = min(max(f, 0.0), 1.0) * (len(stops) - 1)
    i = min(int(f), len(stops) - 2)
    a, b = stops[i], stops[i + 1]
    t = f - i
    return QColor.fromRgbF(*(a[k] + (b[k] - a[k]) * t for k in range(3)))


def _fmt(v):
    if v is None or not np.isfinite(v):
        return ""
    a = abs(v)
    return f"{v:.3g}" if a < 1e4 else f"{v:.2e}"


# --------------------------------------------------------------------------------------- plate view
class PlateView(QWidget):
    """The plate: wells with their layout or values. Click, drag, Ctrl/⌘-click; a row letter or column
    number selects the row or column, the corner all wells. Ctrl+V pastes names copied from Excel."""
    selectionChanged = Signal()
    pasted = Signal(str)
    copied = Signal()
    menuWanted = Signal(object)

    LEFT, TOP = 22, 20
    # what the view shows of a well's info(); the qPCR page uses its own
    type_marks = TYPE_MARK
    type_fill = {"Blank": "#ececec"}
    tip_keys = (("sample", "Sample"), ("treatment", "Treatment"), ("replicate", "Replicate"))
    value_label = "Result"
    empty_text = "Import a plate reader export (Import…)\nor choose a data sheet with plate data."

    def __init__(self, parent=None):
        super().__init__(parent)
        self.plate = None
        self.read = None
        self.mode = "Layout"
        self.values = None          # well -> value shown in Values mode
        self.details = None         # per-well analysis (range of kinetic reads)
        self.selected = set()
        self._anchor = None
        self._base = set()
        self.setMinimumSize(420, 260)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setMouseTracking(True)

    def event(self, e):
        if e.type() == e.Type.ShortcutOverride and any(e.matches(k) for k in (
                QKeySequence.Copy, QKeySequence.Paste, QKeySequence.SelectAll)):
            e.accept()                     # the plate's own copy and paste, not the window's (copy graph)
            return True
        if e.type() == e.Type.ToolTip:
            hit = self._hit(e.position() if hasattr(e, "position") else e.pos())
            if self.plate is not None and hit and hit[0] == "well":
                from PySide6.QtWidgets import QToolTip
                w = f"{ROW_LETTERS[hit[1]]}{hit[2] + 1}"
                i = self.plate.info(w)
                lines = [f"<b>{w}</b> · {i['type']}"]
                for k, label in self.tip_keys:
                    if i.get(k) not in ("", None):
                        lines.append(f"{label}: {html.escape(str(i[k]))}")
                if i.get("excluded"):
                    lines.append("<i>excluded</i>" + (f": {html.escape(i['note'])}" if i.get("note") else ""))
                if self.values is not None and w in self.values.index:
                    lines.append(f"{self.value_label}: {_fmt(self.values[w])}")
                QToolTip.showText(e.globalPos(), "<br>".join(lines), self)
            else:
                from PySide6.QtWidgets import QToolTip
                QToolTip.hideText()
            return True
        return super().event(e)

    # geometry
    def _cell(self):
        p = self.plate
        rows, cols = (p.rows, p.cols) if p else (8, 12)
        w = (self.width() - self.LEFT - 4) / cols
        h = (self.height() - self.TOP - 4) / rows
        return w, h, rows, cols

    def _rect(self, r, c):
        w, h, *_ = self._cell()
        return QRectF(self.LEFT + c * w + 1.5, self.TOP + r * h + 1.5, w - 3, h - 3)

    def _hit(self, pos):
        """('well', r, c) / ('row', r) / ('col', c) / ('all',) / None."""
        w, h, rows, cols = self._cell()
        x, y = pos.x() - self.LEFT, pos.y() - self.TOP
        if x < 0 and y < 0:
            return ("all",)
        if x < 0 and 0 <= y < rows * h:
            return ("row", int(y // h))
        if y < 0 and 0 <= x < cols * w:
            return ("col", int(x // w))
        if 0 <= x < cols * w and 0 <= y < rows * h:
            return ("well", int(y // h), int(x // w))
        return None

    def _wells(self, hit, anchor=None):
        p = self.plate
        if p is None or hit is None:
            return set()
        if hit[0] == "all":
            return set(p.wells())
        if hit[0] == "row":
            return {f"{ROW_LETTERS[hit[1]]}{c + 1}" for c in range(p.cols)}
        if hit[0] == "col":
            return {f"{ROW_LETTERS[r]}{hit[1] + 1}" for r in range(p.rows)}
        r, c = hit[1], hit[2]
        if anchor is None:
            return {f"{ROW_LETTERS[r]}{c + 1}"}
        r0, c0 = anchor
        return {f"{ROW_LETTERS[i]}{j + 1}" for i in range(min(r, r0), max(r, r0) + 1)
                for j in range(min(c, c0), max(c, c0) + 1)}

    # mouse and keys
    def contextMenuEvent(self, e):
        hit = self._hit(e.pos())
        if hit and hit[0] == "well":
            w = f"{ROW_LETTERS[hit[1]]}{hit[2] + 1}"
            if w not in self.selected:
                self.selected = {w}
                self._anchor = (hit[1], hit[2])
                self.update()
                self.selectionChanged.emit()
        self.menuWanted.emit(e.globalPos())

    def mousePressEvent(self, e):
        if e.button() == Qt.RightButton:
            return
        hit = self._hit(e.position())
        add = bool(e.modifiers() & (Qt.ControlModifier | Qt.MetaModifier))
        self._base = set(self.selected) if add else set()
        if hit and hit[0] == "well":
            if e.modifiers() & Qt.ShiftModifier and self._anchor:
                self.selected = self._base | self._wells(hit, self._anchor)
            else:
                self._anchor = (hit[1], hit[2])
                self.selected = self._base | self._wells(hit)
        else:
            self._anchor = None
            self.selected = self._base | self._wells(hit)
        self.update()
        self.selectionChanged.emit()

    def mouseMoveEvent(self, e):
        if not (e.buttons() & Qt.LeftButton) or self._anchor is None:
            return
        hit = self._hit(e.position())
        if hit and hit[0] == "well":
            sel = self._base | self._wells(hit, self._anchor)
            if sel != self.selected:
                self.selected = sel
                self.update()
                self.selectionChanged.emit()

    def keyPressEvent(self, e):
        if e.matches(QKeySequence.SelectAll) and self.plate:
            self.selected = set(self.plate.wells())
            self.update()
            self.selectionChanged.emit()
        elif e.matches(QKeySequence.Paste):
            self.pasted.emit(QApplication.clipboard().text())
        elif e.matches(QKeySequence.Copy):
            self.copied.emit()
        else:
            super().keyPressEvent(e)

    def top_left(self):
        """(row, col) of the first selected well (where pasted names start)."""
        if not self.selected:
            return 0, 0
        return min(well_rc(w) for w in self.selected)

    # drawing
    def paintEvent(self, _e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        pal = self.palette()
        text = pal.color(pal.ColorRole.Text)
        muted_c = QColor(text)
        muted_c.setAlpha(140)
        plate = self.plate
        w, h, rows, cols = self._cell()
        small = QFont(self.font())
        small.setPointSizeF(max(6.5, min(10.0, h / 4.2)))
        tiny = QFont(small)
        tiny.setPointSizeF(max(6.0, small.pointSizeF() - 1.5))
        p.setFont(tiny)
        p.setPen(muted_c)
        for r in range(rows):
            p.drawText(QRectF(0, self.TOP + r * h, self.LEFT - 4, h), Qt.AlignRight | Qt.AlignVCenter, ROW_LETTERS[r])
        for c in range(cols):
            p.drawText(QRectF(self.LEFT + c * w, 0, w, self.TOP - 2), Qt.AlignCenter | Qt.AlignBottom, str(c + 1))
        if plate is None:
            p.setPen(muted_c)
            p.setFont(self.font())
            p.drawText(self.rect().adjusted(self.LEFT, self.TOP, 0, 0), Qt.AlignCenter, self.empty_text)
            return
        names = list(dict.fromkeys(plate.info(wl)["sample"] for wl in plate.wells()
                                   if plate.info(wl)["type"] != "Empty" and plate.info(wl)["sample"]))
        colour_of = {n: QColor(NAME_COLOURS[i % len(NAME_COLOURS)]) for i, n in enumerate(names)}
        vals = self.values if (self.mode == "Values" and self.values is not None) else None
        if vals is not None:
            fin = np.asarray([v for v in vals.values if v is not None and np.isfinite(v)], float)
            # the 2nd to 98th percentile: one saturated well or a blank does not wash out the others
            lo, hi = (float(np.percentile(fin, 2)), float(np.percentile(fin, 98))) if len(fin) else (0.0, 1.0)
        kin = self.read is not None and self.read.kinetic and self.mode == "Values"
        if kin:
            d = self.read.data.to_numpy(float)
            ylo, yhi = np.nanmin(d), np.nanmax(d)
            t = np.asarray(self.read.data.index, float)
            tlo, thi = (t.min(), t.max()) if len(t) else (0, 1)
        for well in plate.wells():
            r, c = well_rc(well)
            rect = self._rect(r, c)
            info = plate.info(well)
            empty = info["type"] == "Empty"
            path = QPainterPath()
            path.addRoundedRect(rect, 4, 4)
            if vals is not None and well in vals.index and np.isfinite(vals[well]):
                fill = _viridis((vals[well] - lo) / (hi - lo) if hi > lo else 0.5)
                fill.setAlpha(110 if kin else 255)
            elif empty:
                fill = QColor(pal.color(pal.ColorRole.Base))
            elif info["type"] in self.type_fill:
                fill = QColor(self.type_fill[info["type"]])
            else:
                fill = colour_of.get(info["sample"], QColor("#eeeeee"))
            p.fillPath(path, fill)
            # text and curve in a colour that reads on this well's fill (pastel wells in dark mode too)
            base = pal.color(pal.ColorRole.Base)
            a_ = fill.alphaF()
            eff = QColor.fromRgbF(*(a_ * getattr(fill, ch)() + (1 - a_) * getattr(base, ch)()
                                    for ch in ("redF", "greenF", "blueF")))
            light = 0.299 * eff.redF() + 0.587 * eff.greenF() + 0.114 * eff.blueF() > 0.5
            ink = QColor(25, 25, 25) if light else QColor(240, 240, 240)
            ink_muted = QColor(ink)
            ink_muted.setAlpha(150)
            p.setPen(QPen(QColor(0, 0, 0, 40), 1))
            p.drawPath(path)
            if info.get("excluded"):            # left out of the analysis: crossed
                p.setPen(QPen(QColor(192, 57, 43, 170), 1.6))
                p.drawLine(rect.topLeft() + QPointF(4, 4), rect.bottomRight() - QPointF(4, 4))
                p.drawLine(rect.topRight() + QPointF(-4, 4), rect.bottomLeft() + QPointF(4, -4))
            if kin and well in self.read.data:
                y = self.read.data[well].to_numpy(float)
                ok = np.isfinite(y)
                if ok.sum() > 1:
                    # each well on its own scale: the shape of its curve (the number gives its size)
                    ylo, yhi = float(np.nanmin(y)), float(np.nanmax(y))
                    if yhi - ylo < 1e-12:
                        yhi = ylo + 1.0
                    pts = [(rect.left() + 3 + (tt - tlo) / (thi - tlo or 1) * (rect.width() - 6),
                            rect.bottom() - 3 - (yy - ylo) / (yhi - ylo) * (rect.height() - 6))
                           for tt, yy in zip(t[ok], y[ok])]
                    line = QPainterPath()
                    line.moveTo(*pts[0])
                    for q in pts[1:]:
                        line.lineTo(*q)
                    line_c = QColor(ink)
                    line_c.setAlpha(170)
                    p.setPen(QPen(line_c, 1.0))
                    p.drawPath(line)
                    det = self.details
                    if det is not None and well in det.index and "t0" in det and np.isfinite(det.at[well, "t0"] or np.nan):
                        x0 = rect.left() + 3 + (det.at[well, "t0"] - tlo) / (thi - tlo or 1) * (rect.width() - 6)
                        x1 = rect.left() + 3 + (det.at[well, "t1"] - tlo) / (thi - tlo or 1) * (rect.width() - 6)
                        bad = A.failed(det.at[well, "ok"])
                        p.setPen(QPen(QColor("#c0392b" if bad else "#1f77b4"), 2.0))
                        p.drawLine(int(x0), int(rect.bottom() - 2), int(x1), int(rect.bottom() - 2))
            mark = self.type_marks.get(info["type"])
            if mark:
                p.fillRect(QRectF(rect.left() + 1, rect.top() + 1, 4, rect.height() - 2), QColor(mark))
            p.setPen(ink)
            inner = rect.adjusted(6, 2, -3, -2)
            fm = QFontMetrics(small)
            if vals is not None:
                v = vals.get(well, np.nan) if hasattr(vals, "get") else np.nan
                if kin:                  # the value above its curve
                    p.setFont(tiny)
                    p.setPen(ink)
                    p.drawText(inner, Qt.AlignLeft | Qt.AlignTop, _fmt(v))
                    continue
                p.setFont(small)
                p.setPen(ink)
                p.drawText(inner, Qt.AlignCenter, _fmt(v))
                continue
            if empty:
                continue
            lines = [info["sample"] or (info["type"] if info["type"] in self.type_fill else "")]
            if info["treatment"]:
                lines.append(str(info["treatment"]))
            p.setFont(small)
            y0 = inner.top()
            for k, ln in enumerate(lines[: max(1, int(inner.height() // fm.height()))]):
                p.setFont(small if k == 0 else tiny)
                f2 = QFontMetrics(p.font())
                p.drawText(QRectF(inner.left(), y0, inner.width(), f2.height()), Qt.AlignLeft | Qt.AlignTop,
                           f2.elidedText(ln, Qt.ElideRight, int(inner.width())))
                y0 += f2.height()
            if info["replicate"] not in ("", None):
                p.setFont(tiny)
                p.setPen(ink_muted)
                p.drawText(inner, Qt.AlignRight | Qt.AlignBottom, f"r{info['replicate']}")
        accent = pal.color(pal.ColorRole.Highlight)
        p.setPen(QPen(accent, 2.4))
        p.setBrush(Qt.NoBrush)
        for well in self.selected:
            r, c = well_rc(well)
            if r < rows and c < cols:
                p.drawRoundedRect(self._rect(r, c).adjusted(-0.5, -0.5, 0.5, 0.5), 4, 4)


# ------------------------------------------------------------------------------------------ curves
class CurveView(QWidget):
    """Kinetic curves of the selected wells with their range; drag across to set the range."""
    rangeSet = Signal(float, float)

    def __init__(self, parent=None):
        super().__init__(parent)
        from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
        from matplotlib.figure import Figure
        self.fig = Figure(figsize=(5, 2.2), dpi=100)
        self.canvas = FigureCanvasQTAgg(self.fig)
        self.ax = self.fig.add_subplot(111)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.hint = muted("")
        lay.addWidget(self.hint)
        lay.addWidget(self.canvas, 1)
        self._span = None
        self.setMinimumHeight(170)

    def show_curves(self, read, wells, s, details, blank_curve=None):
        from matplotlib.widgets import SpanSelector
        ax = self.ax
        ax.clear()
        pal = self.palette()
        bg, fg = pal.color(pal.ColorRole.Base).name(), pal.color(pal.ColorRole.Text).name()
        self.fig.set_facecolor(bg)
        ax.set_facecolor(bg)
        for sp in ax.spines.values():
            sp.set_color(fg)
        ax.tick_params(colors=fg)
        ax.xaxis.label.set_color(fg)
        ax.yaxis.label.set_color(fg)
        self.fig.subplots_adjust(left=0.1, right=0.98, top=0.95, bottom=0.26)
        if read is None or not read.kinetic:
            self.hint.setText("Endpoint read: the values are on the plate (Show › Values).")
            ax.set_axis_off()
            self.canvas.draw_idle()
            return
        ax.set_axis_on()
        t = A.times(read, s)
        shown = [w for w in read.wells if w in wells][:12]
        if not shown:
            self.hint.setText("Select wells on the plate to see their curves.")
        else:
            self.hint.setText("Drag across the curves to set the time window of all wells (the line joins the "
                              "readings used)." if s.get("metric") in A.WINDOWED else
                              "Drag across the curves to set the range of the selected wells (the blue part is "
                              "the range used; red: no linear range found).")
        import matplotlib as mpl
        cols = mpl.colormaps["viridis"](np.linspace(0, 0.9, max(1, len(shown))))
        for col, w in zip(cols, shown):
            y = read.data[w].to_numpy(float)
            if blank_curve is not None:
                y = y - blank_curve
            ax.plot(t, y, ".", ms=3, color=col, alpha=0.7)
            if details is not None and w in details.index and "t0" in details and \
                    np.isfinite(details.at[w, "t0"] if details.at[w, "t0"] is not None else np.nan):
                t0, t1 = details.at[w, "t0"], details.at[w, "t1"]
                sl, ic = details.at[w, "slope"], details.at[w, "intercept"]
                if sl is None or not np.isfinite(sl):        # area, maximum, mean …: the readings used
                    used = (t >= t0 - 1e-9) & (t <= t1 + 1e-9)
                    ax.plot(t[used], y[used], "-", lw=1.5, color=col)
                    continue
                bad = A.failed(details.at[w, "ok"])
                ax.plot([t0, t1], [ic + sl * t0, ic + sl * t1], "-", lw=2, color="#c0392b" if bad else "#1f77b4")
        ax.set_xlabel("Time (min)" if read.time_unit == "min" or s.get("minutes_per_cycle") else "Cycle", fontsize=8)
        ax.set_ylabel(read.name + (" − blank" if blank_curve is not None else ""), fontsize=8)
        ax.tick_params(labelsize=7)
        self._span = SpanSelector(ax, lambda a, b: self.rangeSet.emit(float(a), float(b)), "horizontal",
                                  useblit=False, props=dict(alpha=0.15, facecolor="#1f77b4"), interactive=False,
                                  minspan=1e-9)
        self.canvas.draw_idle()


# --------------------------------------------------------------------------------- import check
class ImportCheck(QDialog):
    """What was found in the files, to check before it is added: the reads to keep, their names, and the
    minutes per cycle when the file gives cycle numbers only."""

    def __init__(self, plates, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Check the import")
        self.plates = plates
        lay = QVBoxLayout(self)
        doubts = [f"{p.name}: {d}" for p in plates for d in readers.doubts(p)]
        head = QLabel("Found in the file" + ("s" if len({p.source for p in plates}) > 1 else "") +
                      ". Untick what you do not need, rename reads, and check the times." +
                      ("<br><b>Please check:</b> " + "<br>".join(html.escape(d) for d in doubts[:8])
                       if doubts else ""))
        head.setTextFormat(Qt.RichText)
        head.setWordWrap(True)
        lay.addWidget(head)
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(["Read", "Plate", "Kind", "Wells", "Readings", "Minutes per cycle"])
        self.table.verticalHeader().hide()
        self.rows = []
        for p in plates:
            for r in p.reads:
                k = self.table.rowCount()
                self.table.insertRow(k)
                it = QTableWidgetItem(r.name)
                it.setFlags(it.flags() | Qt.ItemIsUserCheckable | Qt.ItemIsEditable)
                it.setCheckState(Qt.Checked)
                self.table.setItem(k, 0, it)
                for c, text in ((1, p.name), (2, "Kinetic" if r.kinetic else "Endpoint"), (3, str(len(r.wells))),
                                (4, str(len(r.data)) if r.kinetic else "1")):
                    cell = QTableWidgetItem(text)
                    cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
                    self.table.setItem(k, c, cell)
                spin = None
                if r.kinetic and r.time_unit == "cycle":
                    spin = QDoubleSpinBox(minimum=0.001, maximum=1440, decimals=3, value=1.0, suffix=" min")
                    spin.setToolTip("The minutes from one reading to the next (the file gives cycle numbers).")
                    self.table.setCellWidget(k, 5, spin)
                else:
                    t = np.asarray(r.data.index, float)
                    cell = QTableWidgetItem(f"times {t.min():g}–{t.max():g} min" if r.kinetic else "")
                    cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
                    self.table.setItem(k, 5, cell)
                self.rows.append((p, r, it, spin))
        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.currentCellChanged.connect(lambda row, *_: self._preview(row))
        lay.addWidget(self.table, 1)
        self.preview = QLabel()
        self.preview.setTextFormat(Qt.PlainText)
        f = QFont("Menlo")
        f.setStyleHint(QFont.Monospace)
        f.setPointSizeF(max(8.0, self.font().pointSizeF() - 1))
        self.preview.setFont(f)
        self.preview.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.preview)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Import")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.resize(860, 460)
        if self.rows:
            self.table.setCurrentCell(0, 0)
            self._preview(0)

    def _preview(self, row):
        if not 0 <= row < len(self.rows):
            return
        r = self.rows[row][1]
        d = r.data.iloc[:5, :8]
        lines = ["time".rjust(8) + "".join(str(c).rjust(10) for c in d.columns)]
        for t, vals in d.iterrows():
            lines.append(f"{t:8.4g}" + "".join(_fmt(v).rjust(10) for v in vals))
        more = r.data.shape[0] > 5 or r.data.shape[1] > 8
        self.preview.setText("\n".join(lines) + ("\n…" if more else ""))

    def result_plates(self):
        keep = {}
        for p, r, it, spin in self.rows:
            if it.checkState() != Qt.Checked:
                continue
            r.name = it.text().strip() or r.name
            if spin is not None:
                r.data = r.data.copy()
                r.data.index = pd.Index(np.asarray(r.data.index, float) * spin.value(), name="time")
                r.time_unit = "min"
                r.notes = [n for n in r.notes if "cycle" not in n]
            keep.setdefault(id(p), (p, []))[1].append(r)
        out = []
        for p, reads in keep.values():
            p.reads = reads
            out.append(p)
        return out


# ------------------------------------------------------------------------------------------- page
class PlatesPage(QWidget):
    """Plates, their layout and their analysis; host: the main window."""
    changed = Signal()

    def __init__(self, host):
        super().__init__(host)
        self.host = host
        self.plates = []
        self.analyses = {}            # plate id -> analysis settings (explot.plates.analysis.DEFAULTS)
        self._filling = False
        self.result = None            # (sheet, details, notes) of the current plate
        self._timer = QTimer(self, singleShot=True, interval=120)
        self._timer.timeout.connect(self._recompute)

        split = QSplitter(Qt.Horizontal)
        # left: the plates
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(8, 8, 4, 8)
        ll.addWidget(QLabel("<b>Plates</b>"))
        self.list = QListWidget()
        self.list.setEditTriggers(QListWidget.DoubleClicked | QListWidget.EditKeyPressed)
        self.list.currentRowChanged.connect(self._plate_chosen)
        self.list.itemChanged.connect(self._renamed)
        ll.addWidget(self.list, 1)
        b_imp = QPushButton("Import…")
        b_imp.setToolTip("Read a plate reader export (BMG CLARIOstar / MARS, Tecan Spark / Magellan, … as Excel, "
                         "CSV or text): one plate per sheet with plate data.")
        b_imp.clicked.connect(lambda: self.import_file())
        b_more = QToolButton(text="More ▾")
        b_more.setPopupMode(QToolButton.InstantPopup)
        m = QMenu(b_more)
        m.addAction("Import with preview…", lambda: self.import_file(preview=True))
        m.addAction("Plate from a data sheet…", self.from_sheet)
        m.addAction("Add reads from a file to this plate…", lambda: self.import_file(add=True))
        m.addAction("Rename plate", lambda: self.list.editItem(self.list.currentItem()) if self.list.currentItem()
                    else None)
        m.addAction("Example plates", self.load_examples)
        m.addSeparator()
        m.addAction("Remove plate", self.remove_plate)
        b_more.setMenu(m)
        row = QHBoxLayout()
        row.addWidget(b_imp)
        row.addWidget(b_more)
        ll.addLayout(row)
        self.b_examples = QPushButton("Open example plates")
        self.b_examples.setToolTip("Four simulated plates with their layouts: SEAP (kinetic absorbance), dual "
                                   "luciferase (firefly / Renilla), NanoLuc (kinetic luminescence) and light-induced "
                                   "SEAP (the plate of the 'Reporter assay' sheet)")
        self.b_examples.clicked.connect(self.load_examples)
        ll.addWidget(self.b_examples)
        split.addWidget(left)

        # centre: read, plate, curves
        centre = QWidget()
        cl = QVBoxLayout(centre)
        cl.setContentsMargins(4, 8, 4, 8)
        top = QHBoxLayout()
        top.addWidget(QLabel("Read"))
        self.read_combo = QComboBox()
        self.read_combo.setMinimumContentsLength(16)
        self.read_combo.currentTextChanged.connect(self._read_chosen)
        top.addWidget(self.read_combo, 1)
        top.addWidget(QLabel("Show"))
        self.mode = combo(["Layout", "Values"])
        self.mode.setToolTip("Layout: the samples, treatments and replicates of the wells. Values: the result of "
                             "each well (kinetic reads: the curve, with the range used underlined).")
        self.mode.currentTextChanged.connect(self._mode)
        top.addWidget(self.mode)
        top.addSpacing(12)
        self.b_go = QPushButton("Create data sheet  ›", objectName="primary")
        self.b_go.setToolTip("The values of the wells as a data sheet (Sample, Treatment, Replicate, value) with a "
                             "graph and its statistics. It stays linked to the plate: change the layout or the "
                             "analysis, and it follows.")
        self.b_go.clicked.connect(self.make_sheet)
        top.addWidget(self.b_go)
        cl.addLayout(top)
        self.read_info = muted("")
        cl.addWidget(self.read_info)
        vsplit = QSplitter(Qt.Vertical)
        self.view = PlateView()
        self.view.selectionChanged.connect(self._selection)
        self.view.pasted.connect(self.paste_names)
        self.view.copied.connect(self.copy_wells)
        self.view.menuWanted.connect(self._plate_menu)
        self._clip = None             # (text put on the clipboard, {(row offset, col offset): well info})
        vsplit.addWidget(self.view)
        self.curves = CurveView()
        self.curves.rangeSet.connect(self._range_dragged)
        vsplit.addWidget(self.curves)
        vsplit.setStretchFactor(0, 3)
        vsplit.setStretchFactor(1, 2)
        cl.addWidget(vsplit, 1)
        split.addWidget(centre)

        # right: layout and analysis
        self.side = QTabWidget()
        self.side.addTab(self._layout_tab(), "Layout")
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sc.setWidget(self._analysis_tab())
        self.side.addTab(sc, "Analysis")
        split.addWidget(self.side)
        self.side.setMinimumWidth(330)
        split.setSizes([170, 900, 360])
        split.setStretchFactor(1, 1)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.addWidget(split)
        QShortcut(QKeySequence.Delete, self.view, activated=lambda: self.apply_layout(clear=True))
        self._refresh_all()

    # ------------------------------------------------------------------------------ side: layout
    def _layout_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        v.addWidget(muted("Select wells on the plate (drag; a row letter or column number for the whole row or "
                          "column; Ctrl/⌘ adds), then say what they hold. Replicate is the independent experiment "
                          "(biological replicate), shown as r1, r2 … on the wells; n counts it. Wells with the same "
                          "sample, treatment and replicate are technical replicates and are averaged."))
        box, form = form_box("Selected wells")
        self.sel_label = muted("")
        form.addRow(self.sel_label)
        self.f_type = combo(WELL_TYPES)
        self.f_type.setToolTip("Sample: reported. Blank: subtracted from all wells (their mean). Standard and "
                               "Control: reported too, unless left out in Analysis. Empty: not used.")
        self.f_sample, self.f_treat, self.f_rep = (QComboBox(editable=True) for _ in range(3))
        for f, tip in ((self.f_sample, "e.g. a construct, cell line or condition"),
                       (self.f_treat, "e.g. DMSO, drug, light (optional: the groups of a grouped graph)"),
                       (self.f_rep, "1, 2, 3 … the independent experiment (optional)")):
            f.setInsertPolicy(QComboBox.NoInsert)
            f.lineEdit().setPlaceholderText(tip)
            f.lineEdit().returnPressed.connect(self.apply_layout)
            f.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        form.addRow("Type", self.f_type)
        form.addRow("Sample", self.f_sample)
        form.addRow("Treatment", self.f_treat)
        self.f_rep.setToolTip("The independent experiment (biological replicate: its own culture, transfection or "
                              "day), not the wells. Wells with the same sample, treatment and replicate number "
                              "are technical replicates: they are averaged, and n counts the replicate numbers. "
                              "E.g. triplicate wells of 3 transfections: wells 1–3 replicate 1, wells 4–6 "
                              "replicate 2, wells 7–9 replicate 3.")
        form.addRow("Replicate", self.f_rep)
        btns = QHBoxLayout()
        b_apply = QPushButton("Apply")
        b_apply.setDefault(True)
        b_apply.setToolTip("Give the selected wells this type and the names typed (empty fields are kept). Enter "
                           "in a field does the same.")
        b_apply.clicked.connect(lambda: self.apply_layout())
        b_clear = QToolButton(text="Clear ▾")
        b_clear.setPopupMode(QToolButton.InstantPopup)
        cm = QMenu(b_clear)
        cm.addAction("Remove the replicate", lambda: self.clear_field("replicate"))
        cm.addAction("Remove the treatment", lambda: self.clear_field("treatment"))
        cm.addAction("Remove the sample name", lambda: self.clear_field("sample"))
        cm.addSeparator()
        cm.addAction("Empty the wells (not used)", lambda: self.apply_layout(clear=True))
        b_clear.setMenu(cm)
        b_clear.setToolTip("Remove the replicate, treatment or sample name of the selected wells (the rest stays), "
                           "or empty them completely (not used; the Delete key on the plate does the same).")
        b_num = QToolButton(text="Number ▾")
        b_num.setPopupMode(QToolButton.InstantPopup)
        nm = QMenu(b_num)
        nm.addAction("Samples 1, 2, 3 … across (by column)", lambda: self.number("sample", "across"))
        nm.addAction("Samples 1, 2, 3 … down (by row)", lambda: self.number("sample", "down"))
        nm.addSeparator()
        nm.addAction("Replicates 1, 2, 3 … down (by row)", lambda: self.number("replicate", "down"))
        nm.addAction("Replicates 1, 2, 3 … across (by column)", lambda: self.number("replicate", "across"))
        b_num.setMenu(nm)
        b_num.setToolTip("Number the selected wells: the sample name typed (e.g. 'Clone ') followed by 1, 2, 3 …, or "
                         "replicates 1, 2, 3 … by row or column.")
        for b in (b_apply, b_clear, b_num):
            btns.addWidget(b)
        form.addRow(btns)
        v.addWidget(box)
        box2, f2 = form_box("Layout of the plate")
        b_tpl = QToolButton(text="Layouts ▾")
        b_tpl.setPopupMode(QToolButton.InstantPopup)
        self.tpl_menu = QMenu(b_tpl)
        self.tpl_menu.aboutToShow.connect(self._fill_templates)
        b_tpl.setMenu(self.tpl_menu)
        b_tpl.setToolTip("Save this layout to use it on the next plate, use a saved one, or copy the layout of "
                         "another plate.")
        f2.addRow(b_tpl)
        f2.addRow(muted("Copy wells (Ctrl+C / ⌘C, or right-click) and paste them elsewhere (Ctrl+V / ⌘V at the "
                        "first well): their type, sample, treatment and replicate come along, and the pasted wells "
                        "are selected to rename. Names copied from Excel (a block of cells) paste as sample names."))
        v.addWidget(box2)
        v.addStretch(1)
        return w

    # ------------------------------------------------------------------------------ side: analysis
    def _analysis_tab(self):
        w = QWidget()
        v = QVBoxLayout(w)
        v.setContentsMargins(8, 8, 8, 8)
        box, f = form_box("Value of each well")
        self.a_read = QComboBox()
        self.a_read.setToolTip("The read to analyse (the one shown is chosen above the plate).")
        self.a_read.currentTextChanged.connect(lambda t: self.read_combo.setCurrentText(t))
        f.addRow("Read", self.a_read)
        self.a_metric = combo(A.METRICS)
        self.a_metric.setToolTip("Kinetic reads. Slope of the linear range: a rate (SEAP and other enzymes). "
                                 "Steepest slope: over a few readings. Area under the curve, maximum (peak), mean "
                                 "of the readings, last value or time to peak: for signals that change over time, "
                                 "such as kinetic luminescence (NanoLuc live cells, sensors), within the time "
                                 "window.")
        f.addRow("Result", self.a_metric)
        self.a_cycle = QDoubleSpinBox(minimum=0.001, maximum=1440, decimals=3, value=1.0, suffix=" min")
        self.a_cycle.setToolTip("The reader gave cycle numbers only: the minutes from one cycle to the next.")
        f.addRow("Per cycle", self.a_cycle)
        self.a_range = combo(["Automatic, per well", "Same for all wells"])
        self.a_range.setToolTip("Automatic: in each well the longest run of readings after any lag over which the "
                                "rate stays the same (it leaves out the slowing when the substrate runs out). "
                                "Drag across the curves below to set the range of selected wells yourself.")
        f.addRow("Range", self.a_range)
        rr = QHBoxLayout()
        self.a_from = QDoubleSpinBox(minimum=0, maximum=1e5, decimals=1, suffix=" min")
        self.a_to = QDoubleSpinBox(minimum=0, maximum=1e5, decimals=1, value=30, suffix=" min")
        rr.addWidget(self.a_from)
        rr.addWidget(QLabel("to"))
        rr.addWidget(self.a_to)
        self.range_row = rr
        f.addRow("", rr)
        self.a_window = combo(["Whole read", "From … to …"])
        self.a_window.setToolTip("The readings that area, maximum, mean, last value and time to peak use: all, or "
                                 "those from one time to another (e.g. 5–20 min after the substrate or the "
                                 "stimulus). The curves below show the readings used.")
        f.addRow("Time window", self.a_window)
        wr = QHBoxLayout()
        self.a_wfrom = QDoubleSpinBox(minimum=0, maximum=1e5, decimals=1, suffix=" min")
        self.a_wto = QDoubleSpinBox(minimum=0, maximum=1e5, decimals=1, value=30, suffix=" min")
        wr.addWidget(self.a_wfrom)
        wr.addWidget(QLabel("to"))
        wr.addWidget(self.a_wto)
        f.addRow("", wr)
        self.a_change = QSpinBox(minimum=2, maximum=50, value=10, suffix=" %")
        self.a_change.setToolTip("Linear: the rate changes by at most this much from the start to the end of the "
                                 "range (or by less than the noise of the reader).")
        f.addRow("Linear within", self.a_change)
        self.a_points = QSpinBox(minimum=3, maximum=100, value=5)
        self.a_points.setToolTip("The fewest readings a range (or the steepest slope) uses.")
        f.addRow("At least", self.a_points)
        self.a_points.setSuffix(" readings")
        self.a_cap = QLineEdit()
        self.a_cap.setPlaceholderText("none")
        self.a_cap.setToolTip("Leave out readings above this value (the detector is saturated, e.g. absorbance > 3).")
        f.addRow("Ignore above", self.a_cap)
        self.a_low = QSpinBox(minimum=0, maximum=50, value=5, suffix=" %")
        self.a_low.setToolTip("Wells whose signal rises by less than this part of the largest rise on the plate "
                              "(background, low expression) use all readings: they use up hardly any substrate, "
                              "so there is no slowing to leave out, and all readings give their small slope most "
                              "precisely. 0: off.")
        f.addRow("All readings below", self.a_low)
        self.b_reset = QPushButton("Automatic range for all wells again")
        self.b_reset.clicked.connect(self._reset_ranges)
        f.addRow(self.b_reset)
        self.a_blank = QCheckBox("Subtract the blank wells (their mean)")
        self.a_blank.setChecked(True)
        f.addRow(self.a_blank)
        v.addWidget(box)

        box, f = form_box("Ratio")
        self.a_ratio = QCheckBox("Divide by another read")
        self.a_ratio.setToolTip("e.g. firefly / Renilla luciferase, or a signal / cell number. The other read can "
                                "be on this plate or on another one.")
        f.addRow(self.a_ratio)
        self.a_rplate = QComboBox()
        self.a_rplate.currentIndexChanged.connect(self._fill_ratio_reads)
        self.a_rread = QComboBox()
        self.a_match = combo(A.MATCH)
        self.a_match.setToolTip("Same well: the well at the same position. Same sample: the mean of the other "
                                "plate's wells with the same sample, treatment and replicate (their own layout).")
        f.addRow("Plate", self.a_rplate)
        f.addRow("Read", self.a_rread)
        f.addRow("Match by", self.a_match)
        v.addWidget(box)

        box, f = form_box("Calculate")
        self.a_calc = QCheckBox("Calculate the value with a formula")
        self.a_calc.setToolTip("Any calculation over the reads, e.g. Firefly / Renilla * 100, (Firefly - Renilla) "
                               "/ Renilla, log2(GFP / mCherry), SEAP / [Other plate: Firefly]. Each read is taken "
                               "with this analysis (result, range, blank); a read of another plate with that "
                               "plate's own analysis. Replaces the ratio above.")
        f.addRow(self.a_calc)
        self.a_expr = QLineEdit()
        self.a_expr.setPlaceholderText("e.g. Firefly / Renilla * 100")
        f.addRow("Formula", self.a_expr)
        self.a_ename = QLineEdit()
        self.a_ename.setPlaceholderText("the formula")
        self.a_ename.setToolTip("The name of the value in the data sheet (its axis title).")
        f.addRow("Name", self.a_ename)
        self.a_ematch = combo(A.MATCH)
        self.a_ematch.setToolTip("Reads of other plates: the well at the same position, or the mean of the wells "
                                 "with the same sample, treatment and replicate.")
        f.addRow("Other plates", self.a_ematch)
        self.a_enames = muted("")
        self.a_enames.setWordWrap(True)
        self.a_enames.setTextInteractionFlags(Qt.TextSelectableByMouse)
        f.addRow(self.a_enames)
        v.addWidget(box)

        box, f = form_box("SEAP activity")
        self.a_seap = QCheckBox("SEAP in U/L from the slope of A405")
        self.a_seap.setToolTip("1 U = 1 µmol p-nitrophenol per minute. U/L = slope (A/min) ÷ (ε · path length) × 10⁶ "
                               "× well volume ÷ sample volume × pre-dilution: the activity of the undiluted sample.")
        f.addRow(self.a_seap)
        self.a_eps = QDoubleSpinBox(minimum=1, maximum=1e6, decimals=0, value=18600, singleStep=100,
                                    suffix=" M⁻¹cm⁻¹")
        self.a_eps.setToolTip("Molar absorptivity of p-nitrophenol at 405 nm (18,600 M⁻¹cm⁻¹ at alkaline pH).")
        self.a_path = QDoubleSpinBox(minimum=0.01, maximum=5, decimals=3, value=0.5, singleStep=0.05, suffix=" cm")
        self.a_path.setToolTip("Light path through the liquid: its height in the well, not 1 cm. About 0.55–0.6 cm "
                               "for 200 µL in a standard 96-well plate; use your reader's path-length value if it "
                               "measured it.")
        self.a_total = QDoubleSpinBox(minimum=0.1, maximum=1e4, decimals=1, value=200, suffix=" µL")
        self.a_sample = QDoubleSpinBox(minimum=0.01, maximum=1e4, decimals=2, value=80, suffix=" µL")
        self.a_dil = QDoubleSpinBox(minimum=0.001, maximum=1e6, decimals=3, value=1, suffix=" ×")
        self.a_dil.setToolTip("How much the sample was diluted before it went into the well (1: not).")
        f.addRow("ε (A405)", self.a_eps)
        f.addRow("Path length", self.a_path)
        f.addRow("In the well", self.a_total)
        f.addRow("Of it sample", self.a_sample)
        f.addRow("Pre-diluted", self.a_dil)
        v.addWidget(box)

        box, f = form_box("Data sheet")
        self.a_avg = QCheckBox("Average technical replicates")
        self.a_avg.setToolTip("One row per sample, treatment and replicate (the mean of its wells) instead of one "
                              "row per well. The tests are the same either way: with replicate numbers set they use "
                              "the mean of each replicate, and n is the number of replicates. Off keeps every well "
                              "in the sheet, and the graph shows them as points.")
        f.addRow(self.a_avg)
        self.a_std = QCheckBox("Include standards and controls")
        self.a_std.setChecked(True)
        f.addRow(self.a_std)
        self.a_comb = QCheckBox("Combine with the plates of other experiments")
        self.a_comb.setToolTip("The same analysis on the plates ticked below (e.g. the same layout measured on "
                               "other days), all in one sheet with a Plate column: n is then the number of "
                               "experiments. A plate without a layout uses the layout of this one.")
        f.addRow(self.a_comb)
        self.a_cplates = QListWidget()
        self.a_cplates.setMaximumHeight(110)
        self.a_cplates.setToolTip("The plates of the other experiments: tick them. The order of the plates (left) "
                                  "numbers the experiments.")
        f.addRow(self.a_cplates)
        self.a_csame = QCheckBox("Same layout on every plate")
        self.a_csame.setChecked(True)
        self.a_csame.setToolTip("On: the ticked plates use the layout of this one (sample, treatment, blanks), the "
                                "usual case. Off: each plate its own layout (label it on that plate).")
        f.addRow(self.a_csame)
        self.a_crep = combo(list(A.COMBINE_REPLICATE.values()))
        self.a_crep.setToolTip("Each plate is one experiment: replicate 1, 2, 3 … for this plate and the ticked ones "
                               "(in their order); all wells of a sample on a plate are its technical replicates. "
                               "The replicate numbers of the wells: when each plate already holds several "
                               "experiments, numbered differently on each plate.")
        f.addRow("Replicate", self.a_crep)
        self.a_sheet = QLineEdit()
        self.a_sheet.setPlaceholderText("name of the sheet")
        f.addRow("Sheet", self.a_sheet)
        self.a_auto = QCheckBox("Keep the sheet up to date")
        self.a_auto.setChecked(True)
        self.a_auto.setToolTip("Changes of the layout or the analysis update the sheet and its graphs.")
        f.addRow(self.a_auto)
        self.b_sheet = QPushButton("Create data sheet")
        self.b_sheet.clicked.connect(self.make_sheet)
        f.addRow(self.b_sheet)
        self.notes = muted("")
        self.notes.setTextFormat(Qt.RichText)
        f.addRow(self.notes)
        v.addWidget(box)
        v.addStretch(1)
        for wdg in (self.a_metric, self.a_range, self.a_match, self.a_rread, self.a_window, self.a_crep):
            wdg.currentTextChanged.connect(self._spec_changed)
        self.a_cplates.itemChanged.connect(self._spec_changed)
        self.a_rplate.currentIndexChanged.connect(self._spec_changed)
        for wdg in (self.a_cycle, self.a_from, self.a_to, self.a_wfrom, self.a_wto, self.a_change, self.a_low, self.a_points, self.a_eps, self.a_path,
                    self.a_total, self.a_sample, self.a_dil):
            wdg.valueChanged.connect(self._spec_changed)
        for wdg in (self.a_blank, self.a_ratio, self.a_seap, self.a_avg, self.a_std, self.a_auto, self.a_comb,
                    self.a_csame, self.a_calc):
            wdg.toggled.connect(self._spec_changed)
        self.a_cap.editingFinished.connect(self._spec_changed)
        self.a_expr.editingFinished.connect(self._spec_changed)
        self.a_ename.editingFinished.connect(self._spec_changed)
        self.a_ematch.currentTextChanged.connect(self._spec_changed)
        self.a_sheet.editingFinished.connect(self._spec_changed)
        # every field as wide as the panel: the same right edge, and long read names (Raw Data (Firefly)) shown
        for wdg in (self.a_read, self.a_metric, self.a_range, self.a_rplate, self.a_rread, self.a_match,
                    self.a_window, self.a_ematch):
            wdg.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
            wdg.setMinimumContentsLength(8)
        for wdg in (self.a_read, self.a_metric, self.a_range, self.a_rplate, self.a_rread, self.a_match, self.a_cycle,
                    self.a_window, self.a_wfrom, self.a_wto,
                    self.a_from, self.a_to, self.a_change, self.a_low, self.a_points, self.a_eps, self.a_path,
                    self.a_total, self.a_sample, self.a_dil, self.a_cap, self.a_sheet, self.a_expr, self.a_ename,
                    self.a_ematch):
            wdg.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        # one label width for all sections, so that their fields start at the same place
        from PySide6.QtWidgets import QFormLayout
        labels = []
        for form in w.findChildren(QFormLayout):
            for row in range(form.rowCount()):
                item = form.itemAt(row, QFormLayout.LabelRole)
                if item is not None and isinstance(item.widget(), QLabel):
                    labels.append(item.widget())
        width = max((lab.sizeHint().width() for lab in labels), default=0)
        for lab in labels:
            lab.setMinimumWidth(width)
            lab.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        return w

    # ------------------------------------------------------------------------------------ state
    def state(self):
        return {"plates": [p.to_json() for p in self.plates], "analyses": json.loads(json.dumps(self.analyses)),
                "current": self.current.id if self.current else None}

    def set_state(self, s):
        s = s or {}
        self.plates = [Plate.from_json(j) for j in s.get("plates") or []]
        self.analyses = {k: dict(v) for k, v in (s.get("analyses") or {}).items()}
        self._refresh_all(s.get("current"))

    @property
    def current(self):
        i = self.list.currentRow()
        return self.plates[i] if 0 <= i < len(self.plates) else None

    def spec(self, plate=None):
        plate = plate or self.current
        if plate is None:
            return A.spec()
        s = self.analyses.setdefault(plate.id, {})
        if not s.get("read") or plate.read(s["read"]) is None:
            s["read"] = plate.reads[0].name if plate.reads else None
        s["plate"] = plate.id
        out = A.spec(s)
        r = out.get("ratio")
        other = next((q for q in self.plates if r and q.id == r.get("plate") and q.id != plate.id), None)
        if other is not None and other.id in self.analyses:
            # divided by a read of another plate: that read as the other plate's own analysis gives it (its
            # result, range, blank, SEAP units), not with this plate's settings
            own = {k: v for k, v in self.analyses[other.id].items() if k not in ("ratio", "combine", "sheet")}
            out["ratio"] = {**r, "spec": own}
        fo = out.get("formula")
        if fo and fo.get("expr"):
            specs = {q.id: {k: v for k, v in self.analyses[q.id].items()
                            if k not in ("ratio", "combine", "sheet", "formula")}
                     for q in self.plates if q.id != plate.id and q.id in self.analyses}
            out["formula"] = {**fo, "specs": specs}
        return out

    def _edited(self, recompute=True):
        self.changed.emit()
        if recompute:
            self._timer.start()

    # ---------------------------------------------------------------------------------- plates
    def load_examples(self):
        """The example plates (sample_data/plates): simulated exports, each with its layout and analysis."""
        folder = EXAMPLES
        try:
            spec = json.loads((folder / "layouts.json").read_text(encoding="utf-8"))
        except OSError:
            return []
        added = []
        for name, info in spec.items():
            try:
                found = readers.load(str(folder / name))
            except Exception:          # noqa: BLE001
                continue
            if not found:
                continue
            p = found[0]
            p.layout = {w: dict(v) for w, v in info.get("layout", {}).items()}
            s = dict(info.get("analysis", {}))
            if s.get("ratio"):
                s["ratio"] = {**s["ratio"], "plate": p.id}
            self.plates.append(p)
            self.analyses[p.id] = s
            added.append(p)
        if added:
            self._refresh_all(added[0].id)
            self._edited()
        return added

    def _refresh_all(self, current=None):
        if hasattr(self, "b_examples"):
            self.b_examples.setVisible(not self.plates)
        self._filling = True
        self.list.clear()
        for p in self.plates:
            it = QListWidgetItem(p.name)
            it.setFlags(it.flags() | Qt.ItemIsEditable)
            it.setToolTip(f"{p.name}\n{p.source}\n{len(p.reads)} read{'s' if len(p.reads) != 1 else ''}")
            self.list.addItem(it)
        self._filling = False
        idx = next((i for i, p in enumerate(self.plates) if p.id == current), 0 if self.plates else -1)
        self.list.setCurrentRow(idx)
        if idx < 0:
            self._plate_chosen(-1)

    def _plate_chosen(self, _row):
        if self._filling:
            return
        p = self.current
        self.view.plate = p
        self.view.selected = set()
        self._filling = True
        self.read_combo.clear()
        self.a_read.clear()
        if p:
            names = [r.name for r in p.reads]
            self.read_combo.addItems(names)
            self.a_read.addItems(names)
            s = self.spec(p)
            self.read_combo.setCurrentText(s["read"] or "")
            self._show_spec(s)
        self._filling = False
        self._read_chosen(self.read_combo.currentText())
        self._fill_name_lists()
        self._selection()
        self._recompute()

    def _renamed(self, it):
        if self._filling:
            return
        i = self.list.row(it)
        if 0 <= i < len(self.plates) and it.text().strip():
            self.plates[i].name = it.text().strip()
            self._edited(False)

    def import_files(self, paths, preview=False):
        """Files dropped on the Plates tab or chosen in Import…: each one's plates are added (two files of
        one plate for two reporters can be combined; an unusual file is shown for a check first)."""
        import os
        got, times, failed = [], [], []
        for path in paths:
            try:
                found = readers.load(path)
            except Exception:  # noqa: BLE001
                found = []
            if found:
                got.extend(found)
                times.extend([os.path.getmtime(path)] * len(found))
            else:
                failed.append(path)
        if failed:
            QMessageBox.information(self, "No plate data", "No plate data found in:\n" +
                                    "\n".join(os.path.basename(f) for f in failed) +
                                    "\n\nNeither a plate grid (rows A–H, columns 1–12) nor wells listed with "
                                    "their values (A1 / A01 …), or the file holds no measured values. Export the "
                                    "results as a table or plate view from the reader software, or paste them "
                                    "into a data sheet and use More › Plate from a data sheet.")
        if not got:
            return []
        got = self._offer_pairs(got, times)
        if preview or any(readers.doubts(p) for p in got):
            dlg = ImportCheck(got, self)
            if not dlg.exec():
                return []
            got = dlg.result_plates()
            if not got:
                return []
        self.plates.extend(got)
        self._refresh_all(got[0].id)
        self._edited()
        n = sum(len(p.reads) for p in got)
        self.host.statusBar().showMessage(f"{len(got)} plate{'s' if len(got) != 1 else ''} with {n} "
                                          f"read{'s' if n != 1 else ''} imported. Now select wells and name "
                                          "them (Layout).", 10000)
        return got

    def _offer_pairs(self, plates, times):
        found = readers.pairs(plates, times)
        if not found:
            return plates
        lines = "\n".join(f"•  {plates[i].name}  +  {b}" for i, j, a, b in found)
        box = QMessageBox(QMessageBox.Question, "One plate, two reporters?",
                          "These files look like one plate measured twice (e.g. firefly and Renilla "
                          "luciferase):\n\n" + lines + "\n\nCombine each pair into one plate with two reads? "
                          "Then one layout serves both, and Analysis › Ratio divides one by the other well by "
                          "well.", parent=self)
        yes = box.addButton("Combine", QMessageBox.AcceptRole)
        box.addButton("Keep apart", QMessageBox.RejectRole)
        box.setDefaultButton(yes)
        box.exec()
        if box.clickedButton() is not yes:
            return plates
        out, done = [], set()
        for k, p in enumerate(plates):
            pair = next(((i, j, a, b) for i, j, a, b in found if k == i), None)
            if pair:
                i, j, a, b = pair
                out.append(readers.combine(plates[i], plates[j], a, b))
                done |= {i, j}
            elif k not in done:
                out.append(p)
        return out

    def import_file(self, path=None, add=False, preview=False):
        if path is None:
            start = self.host._start_dir() if hasattr(self.host, "_start_dir") else ""
            paths, _ = QFileDialog.getOpenFileNames(self, "Import plate reader data", start, FILE_FILTER)
            if not paths:
                return None
        else:
            paths = [path]
        if not add or self.current is None:
            got = self.import_files(paths, preview)
            return got or None
        try:
            found = [q for pth in paths for q in readers.load(pth)]
        except Exception as e:  # noqa: BLE001
            QMessageBox.critical(self, "Could not read the file", str(e))
            return None
        if not found:
            QMessageBox.information(self, "No plate data", "No plate data found in this file.")
            return None
        p = self.current
        have = {r.name for r in p.reads}
        for q in found:
            for r in q.reads:
                base, n = r.name, 1
                while r.name in have:
                    n += 1
                    r.name = f"{base} ({n})"
                have.add(r.name)
                p.reads.append(r)
            if not p.layout and q.layout:
                p.layout = q.layout
        self._plate_chosen(self.list.currentRow())
        self._edited()
        return p

    def from_sheet(self):
        book = getattr(self.host, "book", None) or {}
        if not book:
            QMessageBox.information(self, "Plate from a data sheet", "The project has no data sheets.")
            return
        name, ok = QInputDialog.getItem(self, "Plate from a data sheet", "Sheet with plate data", list(book), 0, False)
        if not ok:
            return
        p = readers.from_frame(book[name], name)
        if p is None:
            QMessageBox.information(self, "No plate data", f"'{name}' holds no plate grid nor wells with values.")
            return
        self.plates.append(p)
        self._refresh_all(p.id)
        self._edited()

    def remove_plate(self):
        p = self.current
        if p is None:
            return
        if QMessageBox.question(self, "Remove plate", f"Remove '{p.name}' and its layout? Data sheets made from it "
                                "stay.") != QMessageBox.Yes:
            return
        self.plates.remove(p)
        self.analyses.pop(p.id, None)
        self._refresh_all()
        self._edited(False)

    # ---------------------------------------------------------------------------------- reads
    def _read_chosen(self, name):
        p = self.current
        r = p.read(name) if p else None
        self.view.read = r
        if self._filling:
            return
        if p and r:
            self.analyses.setdefault(p.id, {})["read"] = name
            if self.a_read.currentText() != name:
                self.a_read.blockSignals(True)
                self.a_read.setCurrentText(name)
                self.a_read.blockSignals(False)
            self._update_enabled()
            self._edited()
        self._show_read_info()

    def _show_read_info(self):
        r = self.view.read
        if r is None:
            self.read_info.setText("")
            return
        if r.kinetic:
            t = np.asarray(r.data.index, float)
            unit = "cycles" if r.time_unit == "cycle" else "min"
            txt = f"Kinetic: {len(t)} readings, {t.min():g}–{t.max():g} {unit}, {len(r.wells)} wells"
        else:
            txt = f"Endpoint: {len(r.wells)} wells"
        if r.notes:
            txt += " · " + " ".join(r.notes)
        self.read_info.setText(txt)

    def _mode(self, m):
        self.view.mode = m
        self.view.update()

    # --------------------------------------------------------------------------------- layout
    def _selection(self):
        p, sel = self.current, sorted(self.view.selected, key=well_rc)
        self.sel_label.setText(f"{len(sel)} well{'s' if len(sel) != 1 else ''}: " + (", ".join(sel[:10]) +
                               (" …" if len(sel) > 10 else "")) if sel else "No wells selected")
        if p and sel:
            infos = [p.info(w) for w in sel]
            self._filling = True
            for key, f in (("sample", self.f_sample), ("treatment", self.f_treat), ("replicate", self.f_rep)):
                vals = {str(i[key]) for i in infos}
                f.setEditText(vals.pop() if len(vals) == 1 else "")
            types = {i["type"] for i in infos}
            self.f_type.setCurrentText(types.pop() if len(types) == 1 else "Sample")
            self._filling = False
        self._show_curves()

    def _fill_name_lists(self):
        p = self.current
        for key, f in (("sample", self.f_sample), ("treatment", self.f_treat), ("replicate", self.f_rep)):
            text = f.currentText()
            f.blockSignals(True)
            f.clear()
            if p:
                f.addItems([str(v) for v in dict.fromkeys(p.info(w)[key] for w in p.wells()) if str(v)])
            f.setEditText(text)
            f.blockSignals(False)

    def apply_layout(self, clear=False):
        p, sel = self.current, list(self.view.selected)
        if p is None or not sel:
            return
        if clear:
            p.set_info(sel, type="Empty")
        else:
            kind = self.f_type.currentText()
            values = {"type": kind}
            for key, f in (("sample", self.f_sample), ("treatment", self.f_treat), ("replicate", self.f_rep)):
                t = f.currentText().strip()
                if t:
                    values[key] = int(t) if key == "replicate" and t.isdigit() else t
            if kind == "Blank" and "sample" not in values:
                values["sample"] = "Blank"
            p.set_info(sel, **values)
        self._fill_name_lists()
        self.view.update()
        self._edited()
        if not clear:
            self.host.statusBar().showMessage("Labelled. When all wells are named: check the Analysis tab, then "
                                              "Create data sheet › (above the plate) for the graph and tests.", 8000)

    def clear_field(self, key):
        """Remove one field (replicate, treatment, sample) of the selected wells; the rest of each well stays."""
        p, sel = self.current, list(self.view.selected)
        if p is None or not sel:
            return
        p.set_info([w for w in sel if p.layout.get(w)], **{key: ""})
        self._fill_name_lists()
        self.view.update()
        self._selection()
        self._edited()
        self.host.statusBar().showMessage(f"{key.capitalize()} removed from {len(sel)} well"
                                          f"{'s' if len(sel) != 1 else ''}.", 6000)

    def number(self, key, direction):
        p, sel = self.current, list(self.view.selected)
        if p is None or not sel:
            return
        rc = [well_rc(w) for w in sel]
        lines = sorted({c for _, c in rc}) if direction == "across" else sorted({r for r, _ in rc})
        prefix = self.f_sample.currentText() if key == "sample" else ""
        if key == "sample" and prefix and prefix[-1].isdigit():
            prefix += " "
        for w, (r, c) in zip(sel, rc):
            n = lines.index(c if direction == "across" else r) + 1
            p.set_info([w], **{key: f"{prefix}{n}" if key == "sample" else n})
        self._fill_name_lists()
        self.view.update()
        self._selection()
        self._edited()

    def copy_wells(self):
        """The selected wells with their type, sample, treatment and replicate, to paste elsewhere on this or
        another plate (Ctrl+V); their sample names also go to the clipboard as cells for Excel."""
        p, sel = self.current, self.view.selected
        if p is None or not sel:
            return
        rc = [well_rc(w) for w in sel]
        r0, c0 = min(r for r, _ in rc), min(c for _, c in rc)
        block = {(r - r0, c - c0): dict(p.info(f"{ROW_LETTERS[r]}{c + 1}")) for r, c in rc}
        nr, nc = max(r for r, _ in block) + 1, max(c for _, c in block) + 1
        text = "\n".join("\t".join(str(block[(i, j)]["sample"]) if (i, j) in block and block[(i, j)]["type"] != "Empty"
                                    else "" for j in range(nc)) for i in range(nr))
        QApplication.clipboard().setText(text)
        self._clip = (text, block)
        self.host.statusBar().showMessage(f"{len(block)} well{'s' if len(block) != 1 else ''} copied: select "
                                          "where they go (the first well is enough) and paste (Ctrl+V / ⌘V).", 6000)

    def paste_wells(self):
        """The copied wells, with their type, sample, treatment and replicate, from the first selected well on;
        the pasted wells are selected, ready to be renamed."""
        p = self.current
        if p is None or not self._clip:
            return False
        r0, c0 = self.view.top_left()
        done = set()
        for (dr, dc), info in self._clip[1].items():
            r, c = r0 + dr, c0 + dc
            if r >= p.rows or c >= p.cols:
                continue
            w = f"{ROW_LETTERS[r]}{c + 1}"
            p.set_info([w], **info)
            done.add(w)
        self.view.selected = done
        self._fill_name_lists()
        self.view.update()
        self._selection()
        self._edited()
        lost = len(self._clip[1]) - len(done)
        self.host.statusBar().showMessage(f"{len(done)} wells pasted" + (f" ({lost} beyond the plate left out)"
                                                                       if lost else "") +
                                          ": they are selected, so typing a new sample name and Apply renames "
                                          "them.", 8000)
        return True

    def _plate_menu(self, pos):
        m = QMenu(self)
        has = bool(self.view.selected)
        m.addAction("Copy wells", self.copy_wells).setEnabled(has)
        clip = QApplication.clipboard().text()
        m.addAction("Paste wells" if self._clip and clip == self._clip[0] else "Paste names",
                    lambda: self.paste_names(QApplication.clipboard().text())).setEnabled(bool(clip.strip()))
        m.addSeparator()
        rm = m.addMenu("Remove")
        rm.setEnabled(has)
        rm.addAction("The replicate", lambda: self.clear_field("replicate"))
        rm.addAction("The treatment", lambda: self.clear_field("treatment"))
        rm.addAction("The sample name", lambda: self.clear_field("sample"))
        m.addAction("Clear (make empty)", lambda: self.apply_layout(clear=True)).setEnabled(has)
        nm = m.addMenu("Number")
        nm.setEnabled(has)
        nm.addAction("Samples 1, 2, 3 … across", lambda: self.number("sample", "across"))
        nm.addAction("Samples 1, 2, 3 … down", lambda: self.number("sample", "down"))
        nm.addAction("Replicates 1, 2, 3 … down", lambda: self.number("replicate", "down"))
        nm.addAction("Replicates 1, 2, 3 … across", lambda: self.number("replicate", "across"))
        m.exec(pos)

    def paste_names(self, text):
        p = self.current
        if p is None or not text.strip():
            return
        if self._clip and text == self._clip[0]:          # wells copied here: with all they hold
            self.paste_wells()
            return
        from ..core.dataio import cells_from_text
        rows = cells_from_text(text)
        r0, c0 = self.view.top_left()
        n = 0
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                r, c = r0 + i, c0 + j
                if r >= p.rows or c >= p.cols:
                    continue
                w = f"{ROW_LETTERS[r]}{c + 1}"
                v = v.strip()
                if not v:
                    continue
                if v.lower() in ("blank", "blk", "b"):
                    p.set_info([w], type="Blank", sample="Blank")
                else:
                    p.set_info([w], sample=v, type=p.info(w)["type"] if p.info(w)["type"] != "Empty" else "Sample")
                n += 1
        self._fill_name_lists()
        self.view.update()
        self._edited()
        self.host.statusBar().showMessage(f"{n} names pasted onto the plate.", 5000)

    # templates
    def _templates(self):
        try:
            return json.loads(QSettings("ExPlot", "ExPlot1").value("plate_layouts", "{}") or "{}")
        except (TypeError, ValueError):
            return {}

    def _fill_templates(self):
        m = self.tpl_menu
        m.clear()
        p = self.current
        m.addAction("Save this layout…", self.save_template).setEnabled(bool(p and p.layout))
        t = self._templates()
        use = m.addMenu("Use a saved layout")
        use.setEnabled(bool(t) and p is not None)
        for name in sorted(t):
            use.addAction(name, lambda n=name: self._use_layout(t[n]))
        cp = m.addMenu("Copy the layout of")
        others = [q for q in self.plates if q is not p and q.layout]
        cp.setEnabled(bool(others) and p is not None)
        for q in others:
            cp.addAction(q.name, lambda q=q: self._use_layout(q.layout))
        if t:
            rm = m.addMenu("Delete a saved layout")
            for name in sorted(t):
                rm.addAction(name, lambda n=name: self._delete_template(n))

    def save_template(self):
        p = self.current
        if p is None:
            return
        name, ok = QInputDialog.getText(self, "Save layout", "Name of this layout", text=p.name)
        if ok and name.strip():
            t = self._templates()
            t[name.strip()] = p.layout
            QSettings("ExPlot", "ExPlot1").setValue("plate_layouts", json.dumps(t))

    def _delete_template(self, name):
        t = self._templates()
        t.pop(name, None)
        QSettings("ExPlot", "ExPlot1").setValue("plate_layouts", json.dumps(t))

    def _use_layout(self, layout):
        p = self.current
        if p is None:
            return
        p.layout = {w: dict(v) for w, v in layout.items()}
        self._fill_name_lists()
        self.view.update()
        self._selection()
        self._edited()

    # ------------------------------------------------------------------------------- analysis
    def _show_spec(self, s):
        self.a_read.setCurrentText(s["read"] or "")
        self.a_metric.setCurrentText(s["metric"])
        self.a_cycle.setValue(float(s["minutes_per_cycle"] or 1))
        fixed = s["range"] not in (None, "auto")
        self.a_range.setCurrentIndex(1 if fixed else 0)
        if fixed:
            self.a_from.setValue(float(s["range"][0]))
            self.a_to.setValue(float(s["range"][1]))
        win = s.get("window")
        self.a_window.setCurrentIndex(1 if win else 0)
        if win:
            self.a_wfrom.setValue(float(win[0]))
            self.a_wto.setValue(float(win[1]))
        self.a_change.setValue(int(round(100 * s["max_change"])))
        self.a_low.setValue(int(round(100 * (s.get("low_signal") or 0))))
        self.a_points.setValue(int(s["min_points"]))
        self.a_cap.setText("" if s["ignore_above"] in (None, "") else f"{s['ignore_above']:g}")
        self.a_blank.setChecked(bool(s["blank"]))
        r = s.get("ratio")
        self.a_ratio.setChecked(bool(r))
        self._fill_ratio_plates()
        if r:
            i = next((k for k, q in enumerate(self.plates) if q.id == r.get("plate")), -1)
            if i >= 0:
                self.a_rplate.setCurrentIndex(i)
            self._fill_ratio_reads()
            self.a_rread.setCurrentText(r.get("read") or "")
            self.a_match.setCurrentText(r.get("match", A.MATCH[0]))
        fo = s.get("formula") or {}
        self.a_calc.setChecked(bool(fo.get("on", bool(fo.get("expr")))))
        self.a_expr.setText(fo.get("expr") or "")
        self.a_ename.setText(fo.get("name") or "")
        self.a_ematch.setCurrentText(fo.get("match", A.MATCH[0]))
        sp = s.get("seap")
        self.a_seap.setChecked(bool(sp))
        sp = {**A.SEAP_DEFAULTS, **(sp or {})}
        self.a_eps.setValue(sp["epsilon"])
        self.a_path.setValue(sp["path_cm"])
        self.a_total.setValue(sp["total_ul"])
        self.a_sample.setValue(sp["sample_ul"])
        self.a_dil.setValue(sp["dilution"])
        self.a_avg.setChecked(bool(s["average"]))
        comb = s.get("combine") or {}
        self.a_comb.setChecked(bool(comb.get("plates")))
        self.a_cplates.blockSignals(True)
        self.a_cplates.clear()
        cur = self.current
        for q in self.plates:
            if cur is not None and q.id == cur.id:
                continue
            it = QListWidgetItem(q.name)
            it.setData(Qt.UserRole, q.id)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if q.id in (comb.get("plates") or []) else Qt.Unchecked)
            self.a_cplates.addItem(it)
        self.a_cplates.blockSignals(False)
        self.a_csame.setChecked(comb.get("same_layout", True) is not False)
        self.a_crep.setCurrentText(A.COMBINE_REPLICATE.get(comb.get("replicate", "plate"), A.COMBINE_REPLICATE["plate"]))
        self.a_std.setChecked("Standard" in s["include"])
        self.a_sheet.setText(s.get("sheet") or "")
        self.a_auto.setChecked(s.get("auto", True) is not False)
        self._update_enabled()

    def _fill_ratio_plates(self):
        self.a_rplate.blockSignals(True)
        cur = self.a_rplate.currentIndex()
        self.a_rplate.clear()
        for q in self.plates:
            self.a_rplate.addItem("This plate" if q is self.current else q.name)
        self.a_rplate.setCurrentIndex(cur if 0 <= cur < len(self.plates) else
                                      max(0, self.plates.index(self.current) if self.current in self.plates else 0))
        self.a_rplate.blockSignals(False)
        self._fill_ratio_reads()

    def _fill_ratio_reads(self, *_):
        i = self.a_rplate.currentIndex()
        q = self.plates[i] if 0 <= i < len(self.plates) else None
        cur = self.a_rread.currentText()
        self.a_rread.blockSignals(True)
        self.a_rread.clear()
        if q:
            names = [r.name for r in q.reads if not (q is self.current and r.name == self.a_read.currentText())]
            self.a_rread.addItems(names)
            if cur in names:
                self.a_rread.setCurrentText(cur)
        self.a_rread.blockSignals(False)

    def _collect(self):
        p = self.current
        if p is None:
            return None
        s = self.analyses.setdefault(p.id, {})
        s.update({"plate": p.id, "read": self.a_read.currentText() or s.get("read"),
                  "metric": self.a_metric.currentText(), "minutes_per_cycle": self.a_cycle.value(),
                  "range": "auto" if self.a_range.currentIndex() == 0 else [self.a_from.value(), self.a_to.value()],
                  "window": [self.a_wfrom.value(), self.a_wto.value()] if self.a_window.currentIndex() == 1 else None,
                  "max_change": self.a_change.value() / 100, "min_points": self.a_points.value(),
                  "low_signal": self.a_low.value() / 100,
                  "blank": self.a_blank.isChecked(), "average": self.a_avg.isChecked(),
                  "include": ["Sample"] + (["Standard", "Control"] if self.a_std.isChecked() else []),
                  "sheet": self.a_sheet.text().strip(), "auto": self.a_auto.isChecked()})
        try:
            s["ignore_above"] = float(self.a_cap.text().replace(",", ".")) if self.a_cap.text().strip() else None
        except ValueError:
            s["ignore_above"] = None
        i = self.a_rplate.currentIndex()
        if self.a_ratio.isChecked() and 0 <= i < len(self.plates) and self.a_rread.currentText():
            s["ratio"] = {"plate": self.plates[i].id, "read": self.a_rread.currentText(),
                          "match": self.a_match.currentText()}
        else:
            s["ratio"] = None
        expr = self.a_expr.text().strip()
        s["formula"] = ({"expr": expr, "on": self.a_calc.isChecked(),
                         "name": self.a_ename.text().strip(), "match": self.a_ematch.currentText()}
                        if (expr or self.a_calc.isChecked()) else None)
        ticked = [self.a_cplates.item(i).data(Qt.UserRole) for i in range(self.a_cplates.count())
                  if self.a_cplates.item(i).checkState() == Qt.Checked]
        s["combine"] = ({"plates": ticked, "replicate": next(k for k, v in A.COMBINE_REPLICATE.items()
                                                             if v == self.a_crep.currentText()),
                         "same_layout": self.a_csame.isChecked()}
                        if self.a_comb.isChecked() and ticked else
                        ({"plates": [], "replicate": "plate"} if self.a_comb.isChecked() else None))
        s["seap"] = {"epsilon": self.a_eps.value(), "path_cm": self.a_path.value(), "total_ul": self.a_total.value(),
                     "sample_ul": self.a_sample.value(), "dilution": self.a_dil.value()} \
            if self.a_seap.isChecked() else None
        return s

    def _update_enabled(self):
        p = self.current
        r = p.read(self.a_read.currentText()) if p else None
        kin = bool(r and r.kinetic)
        slope = kin and self.a_metric.currentIndex() in (0, 1)
        self.a_metric.setEnabled(kin)
        self.a_cycle.setEnabled(kin and r.time_unit == "cycle")
        for wdg in (self.a_range, self.a_change, self.a_low):
            wdg.setEnabled(kin and self.a_metric.currentIndex() == 0)
        fixed = kin and self.a_metric.currentIndex() == 0 and self.a_range.currentIndex() == 1
        self.a_from.setEnabled(fixed)
        self.a_to.setEnabled(fixed)
        self.a_points.setEnabled(slope)
        many = len(self.plates) > 1
        self.a_comb.setEnabled(many)
        self.a_cplates.setVisible(self.a_comb.isChecked())
        self.a_csame.setVisible(self.a_comb.isChecked())
        self.a_crep.setEnabled(self.a_comb.isChecked())
        lab = self.a_crep.parentWidget().layout().labelForField(self.a_crep) if self.a_crep.parentWidget() else None
        for wdg in [self.a_crep] + ([lab] if lab is not None else []):
            wdg.setVisible(self.a_comb.isChecked())
        windowed = kin and self.a_metric.currentText() in A.WINDOWED
        self.a_window.setEnabled(windowed)
        self.a_wfrom.setEnabled(windowed and self.a_window.currentIndex() == 1)
        self.a_wto.setEnabled(windowed and self.a_window.currentIndex() == 1)
        self.a_cap.setEnabled(kin)
        ranges = (self.analyses.get(p.id, {}) if p else {}).get("ranges") or {}
        self.b_reset.setEnabled(bool(ranges))
        self.b_reset.setText(f"Automatic range again ({len(ranges)} well{'s' if len(ranges) != 1 else ''} set by "
                             "hand)" if ranges else "Automatic range for all wells")
        self.a_seap.setEnabled(slope)
        seap = slope and self.a_seap.isChecked()
        for wdg in (self.a_eps, self.a_path, self.a_total, self.a_sample, self.a_dil):
            wdg.setEnabled(seap)
        calc = self.a_calc.isChecked()
        self.a_ratio.setEnabled(not calc)
        rat = self.a_ratio.isChecked() and not calc
        for wdg in (self.a_expr, self.a_ename, self.a_ematch):
            wdg.setEnabled(calc)
        if calc and p is not None:
            names = A.formula_names({q.id: q for q in self.plates}, p)
            mine = [n for n, (pid, r) in names.items() if pid == p.id and r != A.SEAP_LABEL and n == A.short(r)]
            if self.a_seap.isChecked() and self.a_seap.isEnabled():
                mine.append("SEAP")
            other = [n for n, (pid, r) in names.items() if pid != p.id and r != A.SEAP_LABEL
                     and n.endswith(": " + A.short(r))]
            other += [n for n, (pid, r) in names.items() if pid != p.id and r == A.SEAP_LABEL
                      and n.endswith(": SEAP") and (self.analyses.get(pid) or {}).get("seap")]
            txt = "Reads: " + ", ".join(n if n.isidentifier() else f"[{n}]" for n in mine)
            if other:
                txt += "<br>Other plates: " + ", ".join(f"[{html.escape(n)}]" for n in other[:12]) + \
                       (" …" if len(other) > 12 else "")
            txt += ("<br>Names with spaces or brackets in [ ]. + − * / ** ( ), log, log2, log10, sqrt, exp, abs, "
                    "min, max.")
            self.a_enames.setText(txt)
        self.a_enames.setVisible(calc)
        for wdg in (self.a_rplate, self.a_rread, self.a_match):
            wdg.setEnabled(rat)
        book = getattr(self.host, "book", None) or {}
        name = self.a_sheet.text().strip()
        linked = bool(name and name in book)
        self.b_sheet.setText("Show the data sheet's graph" if linked else "Create data sheet")
        self.b_go.setText("Show graph  ›" if linked else "Create data sheet  ›")
        self.b_go.setEnabled(bool(p and p.reads))

    def _spec_changed(self, *_):
        if self._filling or self.current is None:
            return
        self._collect()
        self._update_enabled()
        self._edited()

    def _reset_ranges(self):
        p = self.current
        if p is None:
            return
        self.analyses.get(p.id, {}).pop("ranges", None)
        self._update_enabled()
        self._edited()

    def _range_dragged(self, a, b):
        p, sel = self.current, self.view.selected
        if p is None or not sel or b - a <= 0:
            return
        if self.a_metric.currentText() in A.WINDOWED:     # area, maximum, mean …: the time window, all wells
            self.a_wfrom.setValue(round(a, 1))
            self.a_wto.setValue(round(b, 1))
            self.a_window.setCurrentIndex(1)
            self._spec_changed()
            return
        s = self.analyses.setdefault(p.id, {})
        ranges = s.setdefault("ranges", {})
        for w in sel:
            ranges[w] = [round(a, 4), round(b, 4)]
        if self.a_metric.currentIndex() != 0:
            self.a_metric.setCurrentIndex(0)
        self._update_enabled()
        self._edited()

    def _recompute(self):
        p = self.current
        self.result = None
        if p is None or not p.reads:
            self.view.values = self.view.details = None
            self.notes.setText("")
            self.view.update()
            self._show_curves()
            return
        s = self.spec(p)
        try:
            sheet, details, notes = A.compute({q.id: q for q in self.plates}, s)
            self.result = (sheet, details, notes)
            self.view.values = details["result"] if "result" in details else None
            self.view.details = details
            n = len(sheet)
            txt = f"{n} row{'s' if n != 1 else ''}: {html.escape(', '.join(str(c) for c in sheet.columns))}."
            if notes:
                txt += "<br>" + "<br>".join(html.escape(x) for x in notes)
            self.notes.setText(txt)
            if s.get("auto", True) is not False and s.get("sheet") and s["sheet"] in (getattr(self.host, "book", None)
                                                                                     or {}) and n:
                self.host.put_sheet(s["sheet"], sheet, quiet=True)
            self._update_combined(p.id)
        except Exception as e:  # noqa: BLE001
            self.view.values = self.view.details = None
            self.notes.setText(f"<span style='color:#c0392b'>{html.escape(str(e))}</span>")
        self.view.update()
        self._show_curves()
        self._update_enabled()

    def _update_combined(self, pid):
        """Sheets that combine this plate with others, or divide by one of its reads (made on another plate),
        follow its changes too."""
        book = getattr(self.host, "book", None) or {}
        plates = {q.id: q for q in self.plates}
        for qid, s in self.analyses.items():
            c = s.get("combine") or {}
            fo = s.get("formula") or {}
            uses = (pid in (c.get("plates") or []) or (s.get("ratio") or {}).get("plate") == pid
                    or (fo.get("on", True) is not False and fo.get("expr") and pid in plates
                        and f"{plates[pid].name}:".lower() in fo["expr"].lower()))
            if qid == pid or qid not in plates or not uses:
                continue
            if s.get("auto", True) is False or not s.get("sheet") or s["sheet"] not in book:
                continue
            try:
                sheet = A.compute(plates, self.spec(plates[qid]))[0]
            except Exception:          # noqa: BLE001  shown when that plate is opened
                continue
            if len(sheet):
                self.host.put_sheet(s["sheet"], sheet, quiet=True)

    def _show_curves(self):
        p = self.current
        r = self.view.read
        s = self.spec(p) if p else A.spec()
        blank = None
        if p and r is not None and r.kinetic and s["blank"]:
            bl = [w for w in p.wells_of("Blank") if w in r.data]
            if bl:
                blank = r.data[bl].mean(axis=1).to_numpy(float)
        details = self.result[1] if self.result else None
        self.curves.show_curves(r, self.view.selected, s, details, blank)

    def make_sheet(self):
        p = self.current
        if p is None:
            return
        self._collect()
        s = self.spec(p)
        self._recompute()
        if self.result is None or not len(self.result[0]):
            QMessageBox.information(self, "Data sheet", "Nothing to put in a sheet yet: name the wells of the "
                                    "plate (Layout) and check the analysis.")
            return
        name = s.get("sheet") or (p.name if not s.get("seap") else f"{p.name} SEAP")
        new = name not in (getattr(self.host, "book", None) or {})
        name = self.host.put_sheet(name, self.result[0])
        if name and not new:                        # linked already: show its graph
            self.host.open_sheet(name)
            self.host._go_view(0)
        if name:
            self.analyses[p.id]["sheet"] = name
            self.a_sheet.setText(name)
            self._update_enabled()
            self._edited(False)
