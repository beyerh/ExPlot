"""All graphs of the project as thumbnails (click "Graphs" in the Project panel).

Thumbnails are drawn one at a time in the background (each is a full render of the graph) and kept
until the graph changes, so opening the gallery again is instant.
"""

import io
import json

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PySide6.QtCore import QSize, Qt, QTimer
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import QHBoxLayout, QLabel, QListView, QListWidget, QListWidgetItem, QVBoxLayout, QWidget

THUMB = QSize(220, 170)


def _key(sheet, state):
    return sheet + "\n" + json.dumps(state, sort_keys=True, default=str)


class Gallery(QWidget):
    def __init__(self, host):
        super().__init__()
        self.host = host
        self.cache = {}            # graph id -> (key, QPixmap)
        self.queue = []
        lay = QVBoxLayout(self)
        lay.setContentsMargins(16, 12, 16, 12)
        top = QHBoxLayout()
        self.title = QLabel("", objectName="figureTitle")
        self.title.hide()                  # the view bar above says "All graphs (n)"
        lay.addLayout(top)
        self.list = QListWidget(objectName="gallery")
        self.list.setViewMode(QListView.IconMode)
        self.list.setIconSize(THUMB)
        self.list.setGridSize(QSize(THUMB.width() + 24, THUMB.height() + 52))
        self.list.setResizeMode(QListView.Adjust)
        self.list.setMovement(QListView.Static)
        self.list.setWordWrap(True)
        self.list.setUniformItemSizes(True)
        self.list.setSpacing(6)
        self.list.itemClicked.connect(lambda it: self.host.open_graph(it.data(Qt.UserRole)))
        self.list.itemActivated.connect(lambda it: self.host.open_graph(it.data(Qt.UserRole)))
        lay.addWidget(self.list, 1)
        self.timer = QTimer(self, singleShot=True, interval=0)
        self.timer.timeout.connect(self._next)
        self.fig = Figure()
        FigureCanvasAgg(self.fig)

    def _placeholder(self, text):
        pm = QPixmap(THUMB)
        pm.fill(QColor("white"))
        p = QPainter(pm)
        p.setPen(QColor("#9aa0a8"))
        p.drawText(pm.rect(), Qt.AlignCenter | Qt.TextWordWrap, text)
        p.end()
        return pm

    def refresh(self):
        """Fill the grid; missing or outdated thumbnails are drawn afterwards, one per event-loop turn."""
        graphs = self.host.all_graphs()
        self.title.setText(f"All graphs ({len(graphs)})")
        self.list.clear()
        self.queue = []
        for sheet, g in graphs:
            key = _key(str(sheet), g["state"]) + f"\n{self.host.data_revs.get(sheet, 0)}"   # data edits redraw
            cached = self.cache.get(g["id"])
            it = QListWidgetItem(f"{g['name']}\n{sheet}")
            it.setData(Qt.UserRole, g["id"])
            it.setToolTip(f"{g['name']}  ({sheet})")
            it.setTextAlignment(Qt.AlignHCenter | Qt.AlignTop)
            if cached and cached[0] == key:
                it.setIcon(QIcon(cached[1]))
            else:
                it.setIcon(QIcon(self._placeholder("Drawing…")))
                self.queue.append((g["id"], sheet, g["state"], key, it))
            self.list.addItem(it)
        if not graphs:
            it = QListWidgetItem("No graphs yet: pick a data sheet in the Project panel.")
            it.setFlags(Qt.NoItemFlags)
            self.list.addItem(it)
        self.timer.start()

    def _next(self):
        if not self.queue or not self.isVisible():
            return
        gid, sheet, state, key, item = self.queue.pop(0)
        pm = self._draw(sheet, state)
        self.cache[gid] = (key, pm)
        try:
            item.setIcon(QIcon(pm))
        except RuntimeError:            # the list was refilled meanwhile
            pass
        self.timer.start()

    def _draw(self, sheet, state):
        from .. import plotting
        from .. import state as state_lib
        try:
            df = self.host.book[sheet]
            spec = state_lib.spec_from_state(state, df)
            self.fig.clear()
            res = plotting.render(df, spec, self.fig, self.host.models)
            w, h = res.size if res.size[0] else self.fig.get_size_inches()
            ratio = self.devicePixelRatioF()
            dpi = min(THUMB.width() / w, THUMB.height() / h) * ratio
            buf = io.BytesIO()
            self.fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
            img = QPixmap()
            img.loadFromData(buf.getvalue(), "PNG")
            img.setDevicePixelRatio(ratio)
        except Exception:
            return self._placeholder("Cannot draw this graph")
        pm = QPixmap(THUMB * ratio)          # centred on a white card of the thumbnail size
        pm.setDevicePixelRatio(ratio)
        pm.fill(QColor("white"))
        p = QPainter(pm)
        size = img.deviceIndependentSize()
        p.drawPixmap(int((THUMB.width() - size.width()) / 2), int((THUMB.height() - size.height()) / 2), img)
        p.end()
        return pm
