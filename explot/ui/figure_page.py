"""Figure tab: arrange saved graphs into a multi-panel figure with panel letters."""

import copy
import io

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PySide6.QtCore import QPoint, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QPainter, QPen, QPixmap
from PySide6.QtWidgets import (
    QCheckBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFormLayout, QHBoxLayout, QInputDialog, QLabel,
    QListWidget, QListWidgetItem, QMenu, QMessageBox, QPushButton, QScrollArea, QSpinBox, QToolButton,
    QVBoxLayout, QWidget,
)

from .. import layout as L
from .. import plotting
from .panels import combo, font_combo, form_box, muted


class PreviewCanvas(QLabel):
    """The figure preview: click selects a panel, double-click edits it, drag moves it."""
    clicked = Signal(QPoint)
    double = Signal(QPoint)
    dropped = Signal(QPoint, QPoint)

    def __init__(self):
        super().__init__()
        self._press = None
        self.setMouseTracking(False)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self._press = e.position().toPoint()
            self.clicked.emit(self._press)

    def mouseMoveEvent(self, e):
        if self._press is not None and (e.position().toPoint() - self._press).manhattanLength() > 8:
            self.setCursor(Qt.ClosedHandCursor)

    def mouseReleaseEvent(self, e):
        if self._press is not None and e.button() == Qt.LeftButton:
            end = e.position().toPoint()
            if (end - self._press).manhattanLength() > 8:
                self.dropped.emit(self._press, end)
        self._press = None
        self.unsetCursor()

    def mouseDoubleClickEvent(self, e):
        self.double.emit(e.position().toPoint())


def size_dialog(parent, title, w=5.0, h=4.0, note=""):
    """Width and height in cm, or None."""
    dlg = QDialog(parent)
    dlg.setWindowTitle(title)
    form = QFormLayout(dlg)
    ws = QDoubleSpinBox(minimum=0.5, maximum=40, singleStep=0.5, decimals=2, value=w, suffix=" cm")
    hs = QDoubleSpinBox(minimum=0.5, maximum=40, singleStep=0.5, decimals=2, value=h, suffix=" cm")
    form.addRow("Width", ws)
    form.addRow("Height", hs)
    if note:
        form.addRow(muted(note))
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    form.addRow(bb)
    return (ws.value(), hs.value()) if dlg.exec() == QDialog.Accepted else None


class FigurePage(QWidget):
    """``host`` is the main window: it provides book, current_sheet, full_state(), models, zoom and
    edit_panel(graph id, name), find_graph(id), all_graphs() and current_graph()."""

    changed = Signal()
    edited = Signal()            # page settings changed by the user (the project has unsaved changes)

    def __init__(self, host):
        super().__init__()
        self.host = host
        self.layouts = [L.new_layout()]
        self.index = 0
        self._loading = False
        self.fig = Figure(layout="constrained")
        FigureCanvasAgg(self.fig)
        self.problems = []

        side = QWidget()
        sl = QVBoxLayout(side)
        sl.setContentsMargins(12, 12, 12, 12)

        self.title = QLabel("", objectName="figureTitle")     # the figure's name
        self.title.setWordWrap(True)
        self.title.setToolTip("New, rename, duplicate and delete figures in the Project panel (right-click).")
        sl.addWidget(self.title)

        box, form = form_box("Page")
        self.width_preset = combo(["Custom"] + list(L.WIDTHS))
        self.width = QDoubleSpinBox(minimum=4, maximum=50, singleStep=0.5, value=17.8, suffix=" cm")
        self.columns = QSpinBox(minimum=1, maximum=6, value=2)
        self.gap = QDoubleSpinBox(minimum=0, maximum=3, singleStep=0.1, value=0.3, suffix=" cm")
        self.gap_v = QDoubleSpinBox(minimum=0, maximum=3, singleStep=0.1, value=0.3, suffix=" cm")
        self.gap.setToolTip("Space between the columns")
        self.gap_v.setToolTip("Space between the rows")
        self.same_size = QCheckBox("Same plot size for all")
        self.same_size.setToolTip("Give every graph the same plot area (the axes), so the panels line up exactly.")
        self.plot_w = QDoubleSpinBox(minimum=1, maximum=30, singleStep=0.25, decimals=2, value=3.81, suffix=" cm")
        self.plot_h = QDoubleSpinBox(minimum=1, maximum=30, singleStep=0.25, decimals=2, value=3.81, suffix=" cm")
        self.line_width = QDoubleSpinBox(minimum=0, maximum=3, singleStep=0.25, value=0, suffix=" pt",
                                         specialValueText="as each graph")
        self.line_width.setToolTip("One line width for axes, bars and error bars of every panel.")
        self.font = font_combo()
        self.font_size = QDoubleSpinBox(minimum=5, maximum=16, singleStep=0.5, value=8, suffix=" pt")
        self.letters = combo(L.LETTER_STYLES)
        self.letter_size = QDoubleSpinBox(minimum=6, maximum=24, singleStep=1, value=12, suffix=" pt")
        self.letter_bold = QCheckBox("Bold letters", checked=False)
        form.addRow("Fit within", self.width_preset)
        form.addRow("", self.width)
        form.addRow("Columns", self.columns)
        sp = QHBoxLayout()
        for w, t in ((self.gap, "↔"), (self.gap_v, "↕")):
            sp.addWidget(QLabel(t))
            sp.addWidget(w)
        form.addRow("Spacing", sp)
        form.addRow("", self.same_size)
        sz = QHBoxLayout()
        sz.addWidget(self.plot_w)
        sz.addWidget(QLabel("×"))
        sz.addWidget(self.plot_h)
        self.size_row = sz
        form.addRow("Plot area", sz)
        form.addRow("Line width", self.line_width)
        form.addRow("Font", self.font)
        form.addRow("Text size", self.font_size)
        form.addRow("Panel letters", self.letters)
        form.addRow("Letter size", self.letter_size)
        form.addRow("", self.letter_bold)
        form.addRow(muted("Every panel uses this font and size, as journals ask. Graphs keep their plot-area "
                          "size (or the one above) and are never scaled."))
        sl.addWidget(box)

        box, form = form_box("Consistent panels")
        self.same_y = combo(L.SAME_Y)
        self.same_y.setToolTip("Give the Y axes one range and tick step, so the panels can be compared by eye.")
        self.same_x = combo(L.SAME_X)
        self.same_x.setToolTip("Give the X axes one range and tick step (numeric X axes only, e.g. XY graphs "
                               "and survival curves; category axes keep theirs).")
        self.share_labels = QCheckBox("Label shared axes once", checked=True)
        self.share_labels.setToolTip("A panel whose neighbour on the left (Y) or below (X) shows the same axis "
                                     "leaves out its axis title and tick labels. This saves space.")
        self.same_colours = QCheckBox("Same colour for a group in every panel", checked=True)
        self.same_colours.setToolTip("A group (e.g. 'Vehicle') gets the colour it has in the first panel that "
                                     "shows it, in every panel; other groups get colours not used yet.")
        form.addRow("Same Y range", self.same_y)
        form.addRow("Same X range", self.same_x)
        form.addRow("", self.share_labels)
        form.addRow("", self.same_colours)
        form.addRow(muted("Only axes that show the same quantity are matched: the same axis title and scale "
                          "(linear or log). Your graphs themselves are not changed."))
        sl.addWidget(box)

        box, form = form_box("Panels")
        self.add_btn = QToolButton(text="Add panel")
        self.add_btn.setPopupMode(QToolButton.InstantPopup)
        self.add_btn.setToolButtonStyle(Qt.ToolButtonTextOnly)
        self.add_menu = QMenu(self.add_btn)
        self.add_menu.aboutToShow.connect(self._fill_add_menu)
        self.add_btn.setMenu(self.add_menu)
        form.addRow(self.add_btn)
        self.panels = QListWidget()
        self.panels.setMinimumHeight(150)
        self.panels.setDragDropMode(QListWidget.InternalMove)
        self.panels.setDefaultDropAction(Qt.MoveAction)
        self.panels.model().rowsMoved.connect(self._rows_moved)
        self.panels.currentRowChanged.connect(self._panel_selected)
        self.panels.itemDoubleClicked.connect(lambda *_: self.edit_panel())
        form.addRow(self.panels)
        row = QHBoxLayout()
        self.btns = {}
        for text, slot, tip in (("↑", lambda: self.move(-1), "Move up"), ("↓", lambda: self.move(1), "Move down"),
                                ("Edit", self.edit_panel, "Change this panel's graph (or the size of an empty panel)"),
                                ("Duplicate", self.duplicate_panel, "Add a copy of this panel"),
                                ("Remove", self.remove_panel, "Remove this panel")):
            b = QPushButton(text, toolTip=tip)
            b.clicked.connect(slot)
            row.addWidget(b)
            self.btns[text] = b
        form.addRow(row)
        form.addRow(muted("Drag panels in the list or in the preview to reorder them. Double-click a panel "
                          "to open its graph: changes to the graph show in the figure. Figures are saved in the project."))
        sl.addWidget(box)

        out = QHBoxLayout()
        self.export_btn = QPushButton("Export figure…")
        self.copy_btn = QPushButton("Copy figure")
        self.export_btn.clicked.connect(lambda: self.host.export_graph())
        self.copy_btn.clicked.connect(lambda: self.host.copy_graph())
        out.addWidget(self.export_btn)
        out.addWidget(self.copy_btn)
        sl.addLayout(out)
        self.message = muted()
        sl.addWidget(self.message)
        sl.addStretch(1)
        side_scroll = QScrollArea()
        side_scroll.setWidget(side)
        side_scroll.setWidgetResizable(True)
        side_scroll.setMinimumWidth(290)
        side.setObjectName("dockBody")
        side_scroll.setStyleSheet("QScrollArea { border-right: 1px solid palette(mid); }")
        side_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        self.zoom = combo(["Fit width", "50%", "75%", "100%", "125%", "150%"])
        self.zoom.currentTextChanged.connect(lambda *_: self.apply_zoom())
        zoom_row = QHBoxLayout()
        zoom_row.setContentsMargins(16, 8, 16, 0)
        zoom_row.addStretch(1)
        zoom_row.addWidget(QLabel("Preview"))
        self.zoom.setFixedWidth(110)
        zoom_row.addWidget(self.zoom)
        self.canvas = PreviewCanvas()
        self.canvas.setStyleSheet("background: white;")
        self.canvas.clicked.connect(lambda p: self._select_at(p))
        self.canvas.double.connect(lambda p: (self._select_at(p), self.edit_panel()))
        self.canvas.dropped.connect(self._drag_drop)
        self._base_pix = None
        self._scale = 96.0
        from . import theme
        theme.sheet_shadow(self.canvas)
        page = QWidget(objectName="pageBody")
        pl = QVBoxLayout(page)
        pl.setContentsMargins(40, 40, 40, 40)
        pl.addWidget(self.canvas, 0, Qt.AlignHCenter)
        pl.addStretch(1)
        scroll = QScrollArea(objectName="page")
        scroll.setWidget(page)
        scroll.setWidgetResizable(True)
        self.scroll = scroll
        right = QWidget(objectName="pageBody")
        rl = QVBoxLayout(right)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.addLayout(zoom_row)
        rl.addWidget(scroll, 1)

        from PySide6.QtWidgets import QSplitter
        split = QSplitter(Qt.Horizontal)
        split.setChildrenCollapsible(False)
        split.addWidget(side_scroll)
        split.addWidget(right)
        split.setStretchFactor(1, 1)
        split.setSizes([380, 800])
        right.setMinimumWidth(200)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        lay.addWidget(split)

        self.timer = QTimer(self, singleShot=True, interval=150, timeout=self.render)
        self.width_preset.currentTextChanged.connect(self._preset)
        for w in (self.width, self.gap, self.gap_v, self.font_size, self.letter_size, self.plot_w, self.plot_h,
                  self.line_width):
            w.valueChanged.connect(self._settings_changed)
        self.columns.valueChanged.connect(self._settings_changed)
        for w in (self.font, self.letters):
            w.currentTextChanged.connect(self._settings_changed)
        self.letter_bold.toggled.connect(self._settings_changed)
        self.same_size.toggled.connect(self._settings_changed)
        for w in (self.same_y, self.same_x):
            w.currentTextChanged.connect(self._settings_changed)
        for w in (self.share_labels, self.same_colours):
            w.toggled.connect(self._settings_changed)
        self._fill()

    # ------------------------------------------------------------ data
    @property
    def layout(self):
        return self.layouts[self.index]

    def state(self):
        self.sync_links()
        return copy.deepcopy(self.layouts)

    # ------------------------------------------------------------ panels linked to graphs
    def sync_links(self):
        """Linked panels take their graph's current settings (the saved copy is used if it is gone)."""
        for lay in self.layouts:
            for p in lay["panels"]:
                if p.get("graph"):
                    sheet, g = self.host.find_graph(p["graph"])
                    if g is not None:
                        p.update(sheet=sheet, state=copy.deepcopy(g["state"]), name=g["name"])

    def graphs_changed(self):
        """A graph was added, renamed or deleted, or the current one changed."""
        if self.isVisible():
            self._fill_panels(self.panels.currentRow())
            self.schedule()

    def panels_using(self, gid):
        return sum(p.get("graph") == gid for lay in self.layouts for p in lay["panels"])

    def remove_sheet(self, sheet):
        """Take the panels made from ``sheet`` out of every figure (the sheet is being deleted)."""
        self.sync_links()
        for lay in self.layouts:
            lay["panels"] = [p for p in lay["panels"] if p.get("sheet") != sheet]
        self._fill()
        self.schedule()
        self.changed.emit()

    def unlink(self, gid):
        self.sync_links()
        for lay in self.layouts:
            for p in lay["panels"]:
                if p.get("graph") == gid:
                    p.pop("graph")

    def set_state(self, layouts):
        self.layouts = copy.deepcopy(layouts) if layouts else [L.new_layout()]
        self.index = 0
        self._fill()

    # ------------------------------------------------------------ widgets <-> layout
    def _fill(self):
        self._loading = True
        try:
            self.title.setText(self.layout["name"])
            lay = self.layout
            self.width.setValue(lay["width"])
            preset = next((k for k, v in L.WIDTHS.items() if abs(v - lay["width"]) < 1e-6), "Custom")
            self.width_preset.setCurrentText(preset)
            self.columns.setValue(lay["columns"])
            self.gap.setValue(lay["gap"])
            self.gap_v.setValue(lay.get("gap_v", lay["gap"]))
            self.same_size.setChecked(bool(lay.get("same_size")))
            self.plot_w.setValue(float(lay.get("plot_w", 3.81)))
            self.plot_h.setValue(float(lay.get("plot_h", 3.81)))
            self.line_width.setValue(float(lay.get("line_width", 0) or 0))
            for w in (self.plot_w, self.plot_h):
                w.setEnabled(self.same_size.isChecked())
            self.font.setCurrentText(lay["font"])
            self.font_size.setValue(lay["font_size"])
            self.letters.setCurrentText(lay["letters"])
            self.letter_size.setValue(lay["letter_size"])
            self.letter_bold.setChecked(bool(lay.get("letter_bold", True)))
            self.same_y.setCurrentText(lay.get("same_y", "Off"))
            self.same_x.setCurrentText(lay.get("same_x", "Off"))
            self.share_labels.setChecked(bool(lay.get("share_labels", True)))
            self.same_colours.setChecked(bool(lay.get("same_colours", False)))
            self.share_labels.setEnabled(lay.get("same_y", "Off") != "Off" or lay.get("same_x", "Off") != "Off")
            self._fill_panels()
        finally:
            self._loading = False
        self.schedule()

    def _fill_panels(self, select=None):
        self.sync_links()
        lay = self.layout
        self.panels.blockSignals(True)
        self.panels.clear()
        for i, p in enumerate(lay["panels"]):
            lab = L.letter(i, lay["letters"]) or str(i + 1)
            item = QListWidgetItem(f"{lab}   {L.panel_title(p)}")
            item.setData(Qt.UserRole, i)
            item.setFlags(item.flags() & ~Qt.ItemIsDropEnabled)
            if not p.get("blank"):
                g = p["state"].get("graph", {})
                ys = ", ".join(p["state"].get("columns", {}).get("y", []))
                item.setToolTip(f"Sheet {p['sheet']}, {g.get('kind', '')}, values: {ys}" + (
                    "\nFollows changes to its graph." if p.get("graph") else
                    "\nA copy of a graph (older project): Edit makes it a graph of its sheet."))
            else:
                item.setToolTip("Space for an image you add later (it is left empty in the export).")
            self.panels.addItem(item)
        self.panels.blockSignals(False)
        if select is not None and 0 <= select < self.panels.count():
            self.panels.setCurrentRow(select)
        self._panel_selected(self.panels.currentRow())

    def _panel_selected(self, row):
        ok = 0 <= row < len(self.layout["panels"])
        for b in self.btns.values():
            b.setEnabled(ok)
        self._paint_selection()

    def _rows_moved(self, *_):
        """The list was reordered by dragging: apply the new order to the panels."""
        order = [self.panels.item(i).data(Qt.UserRole) for i in range(self.panels.count())]
        old = self.layout["panels"]
        if sorted(order) != list(range(len(old))):
            return
        self.layout["panels"] = [old[i] for i in order]
        QTimer.singleShot(0, lambda: self._fill_panels(self.panels.currentRow()))
        self.schedule()
        self.changed.emit()

    def _fill_add_menu(self):
        m = self.add_menu
        m.clear()
        cur = m.addAction("Current graph", self.add_current)
        cur.setEnabled(self.host.df is not None)
        if self.host.df is not None:
            cur.setText(f"Current graph ({self.host.current_sheet})")
        g = self.host.current_graph() if self.host.df is not None else None
        if g is not None:
            cur.setText(f"Current graph ({self.host.current_sheet} › {g['name']})")
        sub = m.addMenu("Another graph")
        graphs = self.host.all_graphs()
        for sheet, gr in graphs:
            sub.addAction(f"{sheet} › {gr['name']}", lambda gid=gr["id"]: self.add_graph(gid))
        if not graphs:
            sub.addAction("(open a sheet and set up its graph first)").setEnabled(False)
        sub.setToolTip("Every graph of this project. Panels follow later changes to their graph.")
        m.addSeparator()
        m.addAction("Empty panel for an image…", self.add_blank)

    def _preset(self, name):
        if name in L.WIDTHS and not self._loading:
            self.width.setValue(L.WIDTHS[name])

    def _settings_changed(self, *_):
        if self._loading:
            return
        self.edited.emit()
        lay = self.layout
        for w in (self.plot_w, self.plot_h):
            w.setEnabled(self.same_size.isChecked())
        lay.update(same_size=self.same_size.isChecked(), plot_w=self.plot_w.value(), plot_h=self.plot_h.value(),
                   line_width=self.line_width.value(), gap_v=self.gap_v.value())
        lay.update(width=self.width.value(), columns=self.columns.value(), gap=self.gap.value(),
                   font=self.font.currentText(), font_size=self.font_size.value(),
                   letters=self.letters.currentText(), letter_size=self.letter_size.value(),
                   letter_bold=self.letter_bold.isChecked())
        lay.update(same_y=self.same_y.currentText(), same_x=self.same_x.currentText(),
                   share_labels=self.share_labels.isChecked(), same_colours=self.same_colours.isChecked())
        self.share_labels.setEnabled(lay["same_y"] != "Off" or lay["same_x"] != "Off")
        preset = next((k for k, v in L.WIDTHS.items() if abs(v - lay["width"]) < 1e-6), "Custom")
        self.width_preset.blockSignals(True)
        self.width_preset.setCurrentText(preset)
        self.width_preset.blockSignals(False)
        self._fill_panels(self.panels.currentRow())
        self.schedule()

    # ------------------------------------------------------------ actions
    def new_layout(self):
        self.layouts.append(L.new_layout(f"Figure {len(self.layouts) + 1}"))
        self.index = len(self.layouts) - 1
        self._fill()
        self.changed.emit()

    def rename_layout(self):
        name, ok = QInputDialog.getText(self, "Rename figure", "Name", text=self.layout["name"])
        if ok and name.strip():
            self.layout["name"] = name.strip()
            self._fill()
            self.changed.emit()

    def delete_layout(self):
        if self.layout["panels"] and QMessageBox.question(
                self, "Delete figure", f"Delete '{self.layout['name']}' and its panels? The graphs on the "
                "sheets are kept.") != QMessageBox.Yes:
            return
        del self.layouts[self.index]
        if not self.layouts:
            self.layouts = [L.new_layout()]
        self.index = max(0, self.index - 1)
        self._fill()
        self.changed.emit()

    def duplicate_layout(self):
        lay = copy.deepcopy(self.layout)
        lay["name"] = f"{lay['name']} (copy)"
        self.layouts.append(lay)
        self.index = len(self.layouts) - 1
        self._fill()
        self.changed.emit()

    def add_graph(self, gid):
        sheet, g = self.host.find_graph(gid)
        if g is None:
            return
        self.layout["panels"].append({"sheet": sheet, "state": copy.deepcopy(g["state"]), "graph": gid,
                                      "name": g["name"]})
        self._fill_panels(len(self.layout["panels"]) - 1)
        self.schedule()
        self.changed.emit()

    def add_blank(self):
        size = size_dialog(self, "Empty panel", note="Space for an image (e.g. a micrograph) that you add later "
                                                     "in Illustrator or Inkscape. It is outlined in the preview "
                                                     "and left empty in the export.")
        if size:
            self.layout["panels"].append(L.blank_panel(*size))
            self._fill_panels(len(self.layout["panels"]) - 1)
            self.schedule()
            self.changed.emit()

    def duplicate_panel(self):
        row = self.panels.currentRow()
        if 0 <= row < len(self.layout["panels"]):
            self.layout["panels"].insert(row + 1, copy.deepcopy(self.layout["panels"][row]))
            self._fill_panels(row + 1)
            self.schedule()
            self.changed.emit()

    def add_current(self):
        g = self.host.current_graph() if self.host.df is not None else None
        if g is not None:
            self.add_graph(g["id"])

    def edit_panel(self):
        row = self.panels.currentRow()
        if not 0 <= row < len(self.layout["panels"]):
            return
        p = self.layout["panels"][row]
        if p.get("blank"):
            size = size_dialog(self, "Empty panel", p["w"], p["h"])
            if size:
                p.update(w=size[0], h=size[1])
                self._fill_panels(row)
                self.schedule()
                self.changed.emit()
            return
        lay = self.layout
        letter = L.letter(row, lay["letters"]) or str(row + 1)
        name = f"panel {letter} of '{lay['name']}'"
        if not p.get("graph") or self.host.find_graph(p["graph"])[1] is None:
            # a panel of an older project (a copy of a graph): it becomes a graph of its sheet
            gid = self.host.graph_from_panel(p["sheet"], copy.deepcopy(p["state"]),
                                             f"{lay['name']} {letter}")
            if gid is None:
                QMessageBox.warning(self, "Edit panel", f"The sheet '{p['sheet']}' is not in this file.")
                return
            p["graph"] = gid
            self.changed.emit()
        self.host.edit_panel(p["graph"], name)

    def remove_panel(self):
        row = self.panels.currentRow()
        if 0 <= row < len(self.layout["panels"]):
            del self.layout["panels"][row]
            self._fill_panels(min(row, len(self.layout["panels"]) - 1))
            self.schedule()
            self.changed.emit()

    def move(self, step):
        row = self.panels.currentRow()
        panels = self.layout["panels"]
        new = row + step
        if 0 <= row < len(panels) and 0 <= new < len(panels):
            panels[row], panels[new] = panels[new], panels[row]
            self._fill_panels(new)
            self.schedule()
            self.changed.emit()

    # ------------------------------------------------------------ drawing
    def schedule(self):
        self.timer.start()

    def has_panels(self):
        return bool(self.layout["panels"])

    def render(self):
        if not self.isVisible() and not getattr(self, "_force", False):
            return
        self.sync_links()
        self.problems = L.render_layout(self.host.plot_book(), self.layout, self.fig, self.host.models, preview=True)
        lines = [L.width_note(self.layout, self.fig)]
        lines += [f"Panel {L.letter(i, self.layout['letters']) or i + 1}: {m}" for i, m in self.problems]
        self.message.setText("\n".join(x for x in lines if x))
        self.apply_zoom()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.zoom.currentText() == "Fit width" and self.isVisible():
            self.timer.start()

    def showEvent(self, e):
        super().showEvent(e)
        self.render()

    def apply_zoom(self):
        if self.zoom.currentText() == "Fit width":
            avail = max(200, self.scroll.width() - 84 - self.scroll.verticalScrollBar().sizeHint().width())
            z = min(1.5, avail / (self.fig.get_size_inches()[0] * 96))
        else:
            z = float(self.zoom.currentText().rstrip("%")) / 100
        ratio = self.devicePixelRatioF()
        buf = io.BytesIO()
        self.fig.savefig(buf, format="png", dpi=96 * z * ratio, facecolor="white")
        pix = QPixmap()
        pix.loadFromData(buf.getvalue(), "PNG")
        pix.setDevicePixelRatio(ratio)
        self._base_pix = pix
        self._scale = 96 * z
        self.canvas.setFixedSize(pix.deviceIndependentSize().toSize())
        self._paint_selection()

    # ------------------------------------------------------------ preview: selection and dragging
    def _slot_rects(self):
        """Panel rectangles in preview pixels (x, y from the top, w, h)."""
        geo = getattr(self.fig, "explot_slots", None)
        if not geo or not self.layout["panels"]:
            return []
        W, H, slots = geo
        k = self._scale
        return [(x * k, (H - y - h) * k, w * k, h * k) for x, y, w, h, *_ in slots]

    def _panel_at(self, pos):
        for i, (x, y, w, h) in enumerate(self._slot_rects()):
            if x <= pos.x() <= x + w and y <= pos.y() <= y + h:
                return i
        return None

    def _select_at(self, pos):
        i = self._panel_at(pos)
        if i is not None:
            self.panels.setCurrentRow(i)

    def _drag_drop(self, start, end):
        a, b = self._panel_at(start), self._panel_at(end)
        panels = self.layout["panels"]
        if a is None or b is None or a == b:
            return
        panels.insert(b, panels.pop(a))
        self._fill_panels(b)
        self.schedule()
        self.changed.emit()

    def _paint_selection(self):
        if self._base_pix is None:
            return
        pix = QPixmap(self._base_pix)
        row = self.panels.currentRow()
        rects = self._slot_rects()
        if 0 <= row < len(rects):
            p = QPainter(pix)
            pen = QPen(QColor(self.palette().highlight().color()))
            pen.setWidthF(1.5)
            pen.setStyle(Qt.DashLine)
            p.setPen(pen)
            x, y, w, h = rects[row]
            p.drawRect(int(x) + 1, int(y) + 1, int(w) - 2, int(h) - 2)
            p.end()
        self.canvas.setPixmap(pix)
