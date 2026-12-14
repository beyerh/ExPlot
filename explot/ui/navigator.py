"""The project navigator (left panel): data sheets, every graph of the project, and the figures.

Like Prism's navigator: a sheet shows how many graphs were made from it, the graphs are one list
(each with its sheet underneath), and figures open the figure editor.  The navigator holds no data
of its own; ``host`` (the main window) owns the project and is asked to do everything.
"""

from PySide6.QtCore import QEvent, QRect, QSize, Qt
from PySide6.QtGui import QColor, QFont, QPalette, QPen
from PySide6.QtWidgets import (
    QAbstractItemView, QLabel, QLineEdit, QMenu, QStyle, QStyledItemDelegate, QToolTip, QTreeWidget,
    QTreeWidgetItem, QVBoxLayout, QWidget,
)

KIND_ROLE = Qt.UserRole          # "header", "sheet", "graph", "figure"
KEY_ROLE = Qt.UserRole + 1       # sheet name, graph id or figure index
SUB_ROLE = Qt.UserRole + 2       # second line (graphs: their sheet; figures: panels)
BADGE_ROLE = Qt.UserRole + 3     # count shown on the right
STATE_ROLE = Qt.UserRole + 4     # "shown" (open now), "related" (same sheet), "empty" (sheet without graphs)

GROUPS = (("graphs", "Graphs"), ("figures", "Figures"), ("sheets", "Data sheets"))
KIND_ICON = {"Bar": "▮", "Box": "▭", "Violin": "◊", "Scatter dot": "⁘", "XY": "⟋", "XY two Y axes": "⟋",
             "Histogram": "▙", "Heatmap": "▦", "Contingency": "▤", "Survival": "⌐", "Estimation": "↕"}


HEADER_TIPS = {"sheets": "Add data: from a file, from the clipboard or an empty sheet",
               "graphs": "New graph of the current sheet",
               "figures": "New figure"}


def plus_rect(row):
    """Where the small + button of a section header is drawn (row: the item's rectangle)."""
    size = min(18, row.height() - 4)
    return QRect(row.right() - 6 - size, row.center().y() - size // 2, size, size)


def _scaled(font, f):
    """A copy of ``font`` f times as large (the theme may give fonts in pixels, not points)."""
    out = QFont(font)
    if font.pointSizeF() > 0:
        out.setPointSizeF(font.pointSizeF() * f)
    elif font.pixelSize() > 0:
        out.setPixelSize(max(8, round(font.pixelSize() * f)))
    return out


class _Delegate(QStyledItemDelegate):
    """Name, an optional grey second line and a count badge; the open graph is marked."""

    def sizeHint(self, option, index):
        s = super().sizeHint(option, index)
        two = bool(index.data(SUB_ROLE))
        h = option.fontMetrics.height()
        return QSize(s.width(), int(h * (2.25 if two else 1.0)) + (8 if two else 9))

    def paint(self, p, option, index):
        kind = index.data(KIND_ROLE)
        state = index.data(STATE_ROLE) or ""
        opt = option
        self.initStyleOption(opt, index)
        text, opt.text = opt.text, ""
        style = opt.widget.style()
        pal = opt.palette
        if state == "related" and not opt.state & QStyle.State_Selected:
            tint = QColor(pal.color(QPalette.Highlight))
            tint.setAlpha(28)
            p.fillRect(opt.rect, tint)
        style.drawControl(QStyle.CE_ItemViewItem, opt, p, opt.widget)
        p.save()
        sel = bool(opt.state & QStyle.State_Selected)
        fg = pal.color(QPalette.HighlightedText if sel else QPalette.Text)
        muted = QColor(fg)
        muted.setAlpha(150)
        r = opt.rect.adjusted(4, 0, -6, 0)
        if state == "shown":                       # the graph or figure on screen
            p.fillRect(QRect(opt.rect.left(), r.top() + 3, 3, r.height() - 6), pal.color(QPalette.Highlight))
        font = QFont(opt.font)
        if kind == "header":
            font = _scaled(opt.font, 0.92)
            font.setBold(True)
            fg = muted
        elif state == "shown":
            font.setBold(True)
        p.setFont(font)
        badge = index.data(BADGE_ROLE)
        right = r.right()
        if kind == "header":                       # the small + button
            pr = plus_rect(opt.rect)
            hover = getattr(opt.widget, "hover_plus", None) == index.data(KEY_ROLE)
            bg = QColor(pal.color(QPalette.Highlight) if hover else fg)
            bg.setAlpha(60 if hover else 22)
            p.setPen(Qt.NoPen)
            p.setBrush(bg)
            p.drawRoundedRect(pr, 4, 4)
            pen = QPen(pal.color(QPalette.Text))
            pen.setWidthF(1.4)
            p.setPen(pen)
            c, a = pr.center(), pr.width() // 4
            p.drawLine(c.x() - a, c.y(), c.x() + a, c.y())
            p.drawLine(c.x(), c.y() - a, c.x(), c.y() + a)
            right = pr.left() - 4
            r = QRect(r.left(), r.top(), right - r.left() + 1, r.height())
        if badge not in (None, ""):
            fm = p.fontMetrics()
            bw = fm.horizontalAdvance(str(badge)) + 12
            br = QRect(r.right() - bw, r.center().y() - fm.height() // 2 - 1, bw, fm.height() + 2)
            bg = QColor(fg)
            bg.setAlpha(30)
            p.setPen(Qt.NoPen)
            p.setBrush(bg)
            p.drawRoundedRect(br, br.height() / 2, br.height() / 2)
            p.setPen(QPen(fg))
            p.drawText(br, Qt.AlignCenter, str(badge))
            right = br.left() - 6
        sub = index.data(SUB_ROLE)
        fm = p.fontMetrics()
        if (kind == "sheet" and state == "empty") or kind == "hint":
            fg = muted
        p.setPen(QPen(fg))
        if sub:
            top = QRect(r.left(), r.top() + 3, right - r.left(), fm.height())
            p.drawText(top, Qt.AlignLeft | Qt.AlignVCenter, fm.elidedText(text, Qt.ElideRight, top.width()))
            small = _scaled(opt.font, 0.86)
            p.setFont(small)
            p.setPen(QPen(muted))
            fs = p.fontMetrics()
            bot = QRect(r.left(), top.bottom() + 1, right - r.left(), fs.height())
            p.drawText(bot, Qt.AlignLeft | Qt.AlignVCenter, fs.elidedText(sub, Qt.ElideRight, bot.width()))
        else:
            box = QRect(r.left(), r.top(), right - r.left(), r.height())
            p.drawText(box, Qt.AlignLeft | Qt.AlignVCenter, fm.elidedText(text, Qt.ElideRight, box.width()))
        p.restore()


class _Tree(QTreeWidget):
    """Graphs can be dragged to reorder them, or onto a figure to add them as a panel."""

    def __init__(self, nav):
        super().__init__()
        self.nav = nav
        self.setHeaderHidden(True)
        self.setRootIsDecorated(True)
        self.setIndentation(12)
        self.setItemDelegate(_Delegate(self))
        self.setUniformRowHeights(False)
        self.setSelectionMode(QAbstractItemView.SingleSelection)
        self.setDragDropMode(QAbstractItemView.DragDrop)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setExpandsOnDoubleClick(False)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setMouseTracking(True)
        self.hover_plus = None

    def _plus_at(self, pos):
        """The section key whose + button is at ``pos`` (viewport coordinates), else None."""
        idx = self.indexAt(pos)
        if idx.isValid() and idx.data(KIND_ROLE) == "header" and plus_rect(self.visualRect(idx)).adjusted(
                -3, -3, 3, 3).contains(pos):
            return idx.data(KEY_ROLE)
        return None

    def mousePressEvent(self, e):
        key = self._plus_at(e.position().toPoint())
        if key and e.button() == Qt.LeftButton:
            self.nav.plus_menu(key, e.globalPosition().toPoint())
            return
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        key = self._plus_at(e.position().toPoint())
        if key != self.hover_plus:
            self.hover_plus = key
            self.viewport().update()
        super().mouseMoveEvent(e)

    def leaveEvent(self, e):
        if self.hover_plus:
            self.hover_plus = None
            self.viewport().update()
        super().leaveEvent(e)

    def viewportEvent(self, e):
        if e.type() == QEvent.ToolTip:
            key = self._plus_at(e.pos())
            if key:
                QToolTip.showText(e.globalPos(), HEADER_TIPS.get(key, ""), self)
                return True
        return super().viewportEvent(e)

    def _dragged(self):
        it = self.currentItem()
        return it if it is not None and it.data(0, KIND_ROLE) == "graph" else None

    def dragMoveEvent(self, e):
        target = self.itemAt(e.position().toPoint())
        ok = self._dragged() is not None and target is not None and \
            target.data(0, KIND_ROLE) in ("graph", "figure") or \
            (target is not None and target.data(0, KEY_ROLE) in ("graphs", "figures"))
        if ok:
            super().dragMoveEvent(e)
            e.acceptProposedAction()
        else:
            e.ignore()

    def dropEvent(self, e):
        src, target = self._dragged(), self.itemAt(e.position().toPoint())
        e.setDropAction(Qt.IgnoreAction)
        e.accept()                       # the tree never moves items itself: the host changes, then we refresh
        if src is None or target is None:
            return
        gid = src.data(0, KEY_ROLE)
        tk, key = target.data(0, KIND_ROLE), target.data(0, KEY_ROLE)
        if tk == "figure":
            self.nav.host.add_graph_to_figure(gid, key)
        elif tk == "graph" and key != gid:
            pos = self.dropIndicatorPosition()
            self.nav.host.move_graph(gid, key, after=pos == QAbstractItemView.BelowItem)
        elif tk == "header" and key == "graphs":
            self.nav.host.move_graph(gid, None)
        elif tk == "header" and key == "figures":
            self.nav.host.add_graph_to_figure(gid, None)


class Navigator(QWidget):
    def __init__(self, host):
        super().__init__()
        self.host = host
        self._filling = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 4, 6, 6)
        lay.setSpacing(4)
        self.file_label = QLabel("No file open", objectName="fileName", wordWrap=True)
        self.file_info = QLabel("", objectName="muted", wordWrap=True)
        self.filter = QLineEdit(placeholderText="Filter sheets and graphs")
        self.filter.setClearButtonEnabled(True)
        self.filter.textChanged.connect(lambda *_: self.refresh())
        self.tree = _Tree(self)
        self.tree.itemClicked.connect(self._clicked)
        self.tree.currentItemChanged.connect(self._current_changed)
        self.tree.itemDoubleClicked.connect(self._double_clicked)
        self.tree.setContextMenuPolicy(Qt.CustomContextMenu)
        self.tree.customContextMenuRequested.connect(self._menu)
        for w in (self.file_label, self.file_info, self.filter):
            lay.addWidget(w)
        lay.addWidget(self.tree, 1)
        self.groups = {}
        self._open = {"sheets": True, "graphs": True, "figures": True}
        self.tree.itemExpanded.connect(lambda it: self._fold(it, True))
        self.tree.itemCollapsed.connect(lambda it: self._fold(it, False))
        self.setMinimumWidth(190)

    # ------------------------------------------------------------ filling
    def _fold(self, item, open_):
        if not self._filling and item.data(0, KIND_ROLE) == "header":
            self._open[item.data(0, KEY_ROLE)] = open_

    def refresh(self):
        """Rebuild from the host's project (cheap: a few hundred rows at most)."""
        h = self.host
        self._filling = True
        try:
            want = self.filter.text().strip().lower()
            match = (lambda *texts: any(want in str(t).lower() for t in texts)) if want else (lambda *t: True)
            sel = self._selected_key()
            self.tree.clear()
            for key, title in GROUPS:
                it = QTreeWidgetItem([title])
                it.setData(0, KIND_ROLE, "header")
                it.setData(0, KEY_ROLE, key)
                if key == "graphs":
                    it.setToolTip(0, "Click to see all graphs side by side")
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsDropEnabled)
                self.tree.addTopLevelItem(it)
                self.groups[key] = it
            shown = h.shown()            # ("graph", id) / ("draft", sheet) / ("figure", i) / ("gallery", None)
            cur_sheet = h.current_sheet
            graphs = h.all_graphs() if h.book else []
            counts = {}
            for sheet, g in graphs:
                counts.setdefault(sheet, []).append(g["name"])
            n_sheets = 0
            for sheet in h.book:
                names = counts.get(sheet, [])
                if not match(sheet, *names):
                    continue
                n_sheets += 1
                it = QTreeWidgetItem([str(sheet)])
                it.setData(0, KIND_ROLE, "sheet")
                it.setData(0, KEY_ROLE, sheet)
                it.setData(0, BADGE_ROLE, len(names) or "")
                state = "shown" if shown == ("draft", sheet) else ("related" if sheet == cur_sheet else "")
                it.setData(0, STATE_ROLE, state or ("" if names else "empty"))
                changed = sheet in getattr(h, "previews", {})
                if changed:
                    it.setData(0, SUB_ROLE, "preview changed")
                it.setToolTip(0, f"{sheet}\n" + ("Graphs: " + ", ".join(names) if names else "No graph yet")
                              + ("\nIts preview has changes you have not kept as a graph" if changed else
                                 "\nClick for a preview you can try settings on and keep as a new graph"))
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.groups["sheets"].addChild(it)
            self.groups["sheets"].setData(0, BADGE_ROLE, n_sheets if h.book else "")
            n_graphs = 0
            for sheet, g in graphs:
                if not match(sheet, g["name"]):
                    continue
                n_graphs += 1
                kind = g["state"].get("graph", {}).get("kind", "")
                it = QTreeWidgetItem([f"{KIND_ICON.get(kind, '•')}  {g['name']}"])
                it.setData(0, KIND_ROLE, "graph")
                it.setData(0, KEY_ROLE, g["id"])
                it.setData(0, SUB_ROLE, str(sheet))
                state = "shown" if shown == ("graph", g["id"]) else ("related" if sheet == cur_sheet else "")
                it.setData(0, STATE_ROLE, state)
                it.setToolTip(0, f"{g['name']}\nSheet: {sheet}\nDrag onto a figure to add it as a panel.")
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsDragEnabled | Qt.ItemIsDropEnabled)
                self.groups["graphs"].addChild(it)
            self.groups["graphs"].setData(0, BADGE_ROLE, n_graphs if h.book else "")
            if h.book and not graphs:
                hint = QTreeWidgetItem(["No graphs yet: pick a data sheet"])
                hint.setData(0, KIND_ROLE, "hint")
                hint.setFlags(Qt.NoItemFlags)
                hint.setToolTip(0, hint.text(0))
                self.groups["graphs"].addChild(hint)
            figs = h.figure_page.layouts if h.book else []
            for i, lay in enumerate(figs):
                n = len(lay["panels"])
                it = QTreeWidgetItem([lay["name"]])
                it.setData(0, KIND_ROLE, "figure")
                it.setData(0, KEY_ROLE, i)
                it.setData(0, SUB_ROLE, f"{n} panel{'s' if n != 1 else ''}" if n else "empty")
                it.setData(0, STATE_ROLE, "shown" if shown == ("figure", i) else "")
                it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsDropEnabled)
                self.groups["figures"].addChild(it)
            self.groups["figures"].setData(0, BADGE_ROLE, len(figs) or "")
            for key, it in self.groups.items():
                it.setExpanded(self._open[key] or bool(want))
            self.groups["graphs"].setData(0, STATE_ROLE, "shown" if shown[0] == "gallery" else "")
            if shown[0] == "gallery":
                self.tree.setCurrentItem(None)
            else:
                self._select(sel or (shown[0] if shown[0] != "draft" else "sheet", shown[1]))
        finally:
            self._filling = False
        self.tree.viewport().update()

    def _selected_key(self):
        it = self.tree.currentItem()
        if it is None or it.data(0, KIND_ROLE) == "header":
            return None
        return it.data(0, KIND_ROLE), it.data(0, KEY_ROLE)

    def _item(self, kind, key):
        group = {"sheet": "sheets", "graph": "graphs", "figure": "figures"}.get(kind)
        if group is None or group not in self.groups:
            return None
        g = self.groups[group]
        for i in range(g.childCount()):
            if g.child(i).data(0, KEY_ROLE) == key:
                return g.child(i)
        return None

    def _select(self, key):
        if not key:
            return
        it = self._item(*key)
        if it is not None:
            self.tree.setCurrentItem(it)
            self.tree.scrollToItem(it)

    def show_current(self):
        """Select what is on screen (after the host switched graph, sheet or figure)."""
        shown = self.host.shown()
        self.refresh()
        self._filling = True
        try:
            if shown[0] == "gallery":
                self.tree.setCurrentItem(None)
                self.tree.scrollToItem(self.groups["graphs"], QAbstractItemView.PositionAtTop)
            else:
                self._select(("sheet", shown[1]) if shown[0] == "draft" else shown)
        finally:
            self._filling = False

    # ------------------------------------------------------------ choosing
    def _current_changed(self, item, _prev):
        if not self._filling and item is not None:
            self._open_item(item)

    def _clicked(self, item, _col):
        if item.data(0, KIND_ROLE) == "header" and item.data(0, KEY_ROLE) == "graphs":
            item.setExpanded(True)
            self.host.show_gallery()                 # "Graphs": all of them as thumbnails
        elif item.data(0, KIND_ROLE) == "header":
            item.setExpanded(not item.isExpanded())
        elif not self._filling:
            self._open_item(item)

    def _open_item(self, item):
        kind, key = item.data(0, KIND_ROLE), item.data(0, KEY_ROLE)
        if kind == "sheet":
            self.host.open_sheet(key)
        elif kind == "graph":
            self.host.open_graph(key)
        elif kind == "figure":
            self.host.open_figure(key)

    def _double_clicked(self, item, _col):
        if item.data(0, KIND_ROLE) == "graph":
            self.host.rename_graph(item.data(0, KEY_ROLE))
        elif item.data(0, KIND_ROLE) == "figure":
            self.host.open_figure(item.data(0, KEY_ROLE))
            self.host.figure_page.rename_layout()
        elif item.data(0, KIND_ROLE) == "sheet":
            self.host.show_table(item.data(0, KEY_ROLE))

    def _menu(self, pos):
        it = self.tree.itemAt(pos)
        if it is None:
            return
        h, kind, key = self.host, it.data(0, KIND_ROLE), it.data(0, KEY_ROLE)
        m = QMenu(self)
        if kind == "sheet":
            m.addAction("New graph of this sheet", lambda: h.new_graph(sheet=key))
            m.addAction("Show the data table", lambda: h.show_table(key))
            m.addSeparator()
            m.addAction("Rename sheet…", lambda: h.rename_sheet(key))
            m.addAction("Replace its data from a file…", lambda: (h.open_sheet(key), h.replace_data_dialog()))
            a = m.addAction("Delete sheet…", lambda: h.delete_sheet(key))
            a.setEnabled(len(h.book) > 1)
        elif kind == "graph":
            m.addAction("Open", lambda: h.open_graph(key))
            m.addAction("Rename…", lambda: h.rename_graph(key))
            m.addAction("Duplicate", lambda: h.duplicate_graph(key))
            other = m.addMenu("Make the same graph for another sheet")
            sheet = h.find_graph(key)[0]
            for s in h.book:
                if s != sheet:
                    other.addAction(str(s), lambda s=s: h.same_graph_for(key, s))
            fig = m.addMenu("Add to figure")
            for i, lay in enumerate(h.figure_page.layouts):
                fig.addAction(lay["name"], lambda i=i: h.add_graph_to_figure(key, i))
            fig.addAction("New figure", lambda: h.add_graph_to_figure(key, None))
            m.addSeparator()
            m.addAction("Delete…", lambda: h.delete_graph(key))
        elif kind == "figure":
            m.addAction("Open", lambda: h.open_figure(key))
            m.addAction("Rename…", lambda: (h.open_figure(key), h.figure_page.rename_layout()))
            m.addAction("Duplicate", lambda: (h.open_figure(key), h.figure_page.duplicate_layout()))
            m.addSeparator()
            m.addAction("Delete…", lambda: (h.open_figure(key), h.figure_page.delete_layout()))
        elif kind == "header":
            self._header_actions(m, key)
        else:
            return
        m.exec(self.tree.viewport().mapToGlobal(pos))

    def _header_actions(self, m, key):
        h = self.host
        if key == "graphs":
            m.addAction("New graph of the current sheet", lambda: h.new_graph())
            m.addAction("Show all as a gallery", h.show_gallery)
        elif key == "sheets":
            m.addAction("Add data from file…", h.add_data_dialog)
            m.addAction("New sheet from clipboard", h.paste_sheet)
            m.addAction("New empty sheet", lambda: h.new_sheet())
            if h.book:
                m.addSeparator()
                m.addAction("Replace data of the current sheet…", h.replace_data_dialog)
        elif key == "figures":
            m.addAction("New figure", lambda: (h.figure_page.new_layout(), h.open_figure(
                len(h.figure_page.layouts) - 1)))

    def plus_menu(self, key, global_pos):
        """The + of a section header: a direct action where there is one, else its menu."""
        h = self.host
        if key == "graphs" and h.book:
            h.new_graph()
            return
        if key == "figures" and h.book:
            h.figure_page.new_layout()
            h.open_figure(len(h.figure_page.layouts) - 1)
            return
        m = QMenu(self)
        self._header_actions(m, key)
        if not m.isEmpty():
            m.exec(global_pos)
