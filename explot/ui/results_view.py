"""The Results panel: statistics and curve-fit results as a headline, chips and real tables.

Views: Summary (the main result and the comparisons side by side, made for the short, wide bottom
panel), Comparisons, Descriptives, Curve fit, and Full report (the complete text, for methods
sections).  Graph types that only produce a text report (histogram, survival, contingency …) show
it in Summary and Full report.  Clicking a comparison outlines its bracket on the graph.
"""

import math

import numpy as np

from PySide6.QtCore import QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFontDatabase, QPainter
from PySide6.QtWidgets import (
    QAbstractItemView, QApplication, QButtonGroup, QFrame, QHBoxLayout, QLabel,
    QPlainTextEdit, QPushButton, QSizePolicy, QStackedWidget, QStyledItemDelegate, QTableWidget, QTableWidgetItem,
    QToolButton, QVBoxLayout, QWidget,
)

from explot.core.stats import ci_label

VIEWS = ["Summary", "Comparisons", "Descriptives", "Curve fit", "Methods draft", "Full report"]
RAW = Qt.UserRole + 10          # full-precision value of a cell (for sorting and copying)
BADGE = Qt.UserRole + 11        # cell drawn as a significance badge


# ------------------------------------------------------------------ formatting
def _finite(v):
    try:
        return v is not None and math.isfinite(float(v))
    except (TypeError, ValueError):
        return False


def num(v, digits=4):
    if not _finite(v):
        return ""
    v = float(v)
    if v != 0 and (abs(v) >= 1e5 or abs(v) < 1e-3):
        return f"{v:.{digits - 1}e}".replace("e-0", "e-").replace("e+0", "e")
    return f"{v:.{digits}g}"


def pval(p):
    if not _finite(p):
        return ""
    return "< 0.0001" if p < 1e-4 else f"{p:.4f}" if p < 0.1 else f"{p:.3f}"


def df_text(*dfs):
    vals = [d for d in dfs if _finite(d)]
    return ", ".join(f"{d:g}" if float(d).is_integer() else f"{d:.1f}" for d in vals)


def adjustments(s):
    """The multiple-comparison adjustments used by the comparisons of StatsResult ``s``."""
    out = []
    for c in s.comparisons:
        a = (c.adjustment or "").strip()
        if a and a.lower() != "none" and a not in out:
            out.append(a)
    return out


def p_title(s):
    return "p (adjusted)" if adjustments(s) else "p"


def p_explained(s):
    methods = adjustments(s)
    if methods:
        return (f"p-values adjusted for multiple comparisons ({', '.join(methods)}). The asterisks on the graph "
                "and in this table use these adjusted p-values; the unadjusted ones are under Comparisons.")
    return "No adjustment: each p-value is from a single comparison. The asterisks on the graph use these p-values."


def _p_tip(table, s):
    title = p_title(s)
    for j in range(table.columnCount()):
        item = table.horizontalHeaderItem(j)
        if item is not None and item.text() == title:
            item.setToolTip(p_explained(s))


def _dark(widget):
    return widget.palette().window().color().lightness() < 128


def badge_colours(sym, dark):
    """(background, text) of a significance badge."""
    if sym in ("", "n/a", None):
        return None
    if sym == "ns":
        return ("#3A3D42", "#B4BAC2") if dark else ("#EEF0F3", "#5A616B")
    return ("#1E3B2B", "#9FDBB2") if dark else ("#E2F4E8", "#1D6B3A")


class _BadgeDelegate(QStyledItemDelegate):
    """Draws ****, ns … as a small rounded badge."""
    def paint(self, p, opt, index):
        sym = index.data(BADGE)
        if sym is None:
            return super().paint(p, opt, index)
        super().paint(p, opt, index)
        cols = badge_colours(sym, opt.palette.window().color().lightness() < 128)
        if cols is None:
            return
        p.save()
        p.setRenderHint(QPainter.Antialiasing)
        fm = opt.fontMetrics
        w = fm.horizontalAdvance(sym) + 14
        h = fm.height() + 2
        r = QRectF(opt.rect.x() + 4, opt.rect.center().y() - h / 2 + 0.5, w, h)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(cols[0]))
        p.drawRoundedRect(r, 4, 4)
        p.setPen(QColor(cols[1]))
        p.drawText(r, Qt.AlignCenter, sym)
        p.restore()


class _Item(QTableWidgetItem):
    """Sorts numbers by value (not as text); empty cells last."""
    def __lt__(self, other):
        a, b = self.data(RAW), other.data(RAW)
        if _finite(a) and _finite(b) and not isinstance(a, str) and not isinstance(b, str):
            return float(a) < float(b)
        return (self.data(BADGE) or self.text()) < (other.data(BADGE) or other.text())


class Table(QTableWidget):
    """A quiet, read-only, sortable table; columns that are empty in every row are hidden."""
    def __init__(self):
        super().__init__(objectName="resultTable")
        self.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.setSelectionMode(QAbstractItemView.SingleSelection)
        self.setShowGrid(False)
        self.setWordWrap(False)
        self.setAlternatingRowColors(False)
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(self.fontMetrics().height() + 9)
        h = self.horizontalHeader()
        h.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        h.setHighlightSections(False)
        h.setMinimumSectionSize(12)
        h.setStretchLastSection(True)
        self.uniform = {}                # column title -> the value every row has (column hidden)
        self.setItemDelegate(_BadgeDelegate(self))
        self.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)

    def fill(self, columns, rows):
        """columns: [(title, kind)] with kind text | num | p | badge; rows: [[(shown, raw), …]] or values.
        Each row may carry a tag (user data of the first cell) as row.tag via a (row, tag) tuple."""
        self.setSortingEnabled(False)
        self.clear()
        columns = list(columns) + [("", "fill")]        # takes the spare width, so numbers stay together
        self.setColumnCount(len(columns))
        self.setRowCount(len(rows))
        self.setHorizontalHeaderLabels([c for c, _ in columns])
        empty = [True] * len(columns)
        for i, (cells, tag) in enumerate(rows):
            for j, ((_, kind), cell) in enumerate(zip(columns, cells)):
                shown, raw = cell if isinstance(cell, tuple) else (cell, cell)
                shown = "" if shown is None else str(shown)
                it = _Item("" if kind == "badge" else shown)
                if kind == "badge":
                    it.setData(BADGE, shown)
                if kind in ("num", "p"):
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                it.setData(RAW, raw)
                if j == 0:
                    it.setData(Qt.UserRole, tag)
                if shown not in ("", "—", "n/a"):
                    empty[j] = False
                self.setItem(i, j, it)
        self.horizontalHeader().setSortIndicator(-1, Qt.AscendingOrder)    # keep the order of the tests
        self.setSortingEnabled(True)
        self.uniform = {}
        for j, (title, kind) in enumerate(columns):
            vals = {self.item(i, j).text() for i in range(len(rows)) if self.item(i, j) is not None}
            same = kind == "same" and len(rows) > 1 and len(vals) == 1
            if same:
                self.uniform[title] = vals.pop()
            self.setColumnHidden(j, kind != "fill" and (same or (empty[j] and len(rows) > 0)))
        self.resizeColumnsToContents()
        for j in range(len(columns) - 1):           # (the last one stretches)
            self.setColumnWidth(j, min(self.columnWidth(j) + 14, 260))

    def tsv(self):
        cols = [j for j in range(self.columnCount() - 1)        # (columns hidden as all alike are kept)
                if not self.isColumnHidden(j) or self.horizontalHeaderItem(j).text() in self.uniform]
        out = ["\t".join(self.horizontalHeaderItem(j).text() for j in cols)]
        for i in range(self.rowCount()):
            cells = []
            for j in cols:
                it = self.item(i, j)
                raw = it.data(RAW) if it else ""
                cells.append(repr(float(raw)) if _finite(raw) and not isinstance(raw, bool)
                             else (it.data(BADGE) or it.text()) if it else "")
            out.append("\t".join(cells))
        return "\n".join(out)


def _scroll(layout):
    """A column that scrolls when the panel is short, instead of squeezing its cards together."""
    from PySide6.QtWidgets import QScrollArea

    class Column(QScrollArea):
        def resizeEvent(self, e):
            super().resizeEvent(e)
            self.fit()

        def fit(self):
            """Wrapped text is as tall as the column's width makes it: reserve that height, so the
            column scrolls instead of clipping the cards."""
            lay = self.widget().layout()
            w = self.viewport().width()
            h = lay.totalHeightForWidth(w) if lay.hasHeightForWidth() else lay.sizeHint().height()
            self.widget().setMinimumHeight(max(0, h))

    inner = QWidget(objectName="resultColumn")
    inner.setLayout(layout)
    layout.setContentsMargins(0, 0, 4, 0)
    area = Column(objectName="resultColumn")
    area.setWidget(inner)
    area.setWidgetResizable(True)
    area.setFrameShape(QFrame.NoFrame)
    area.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    area.setMinimumWidth(260)
    area.setMaximumWidth(460)
    return area


def _label(text="", name=None, wrap=True):
    lab = QLabel(text, objectName=name) if name else QLabel(text)
    lab.setWordWrap(wrap)
    lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
    return lab


class _Flow(QWidget):
    """Chips in rows that wrap."""
    def __init__(self):
        super().__init__()
        from .flow import FlowLayout
        self.lay = FlowLayout(self, spacing=5)

    def set(self, texts):
        while self.lay.count():
            w = self.lay.takeAt(0).widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        for t, tip in texts:
            c = QLabel(t, objectName="chip")
            c.setToolTip(tip)
            self.lay.addWidget(c)
        self.setVisible(bool(texts))


class ResultsView(QWidget):
    comparison_selected = Signal(int)       # index into StatsResult.comparisons, -1 for none
    export_requested = Signal(bool)         # True: the curve fit, False: the statistics
    hint_applied = Signal(dict)             # the settings a hint suggests (Statistics panel keys)

    def __init__(self):
        super().__init__()
        self.stats = None
        self.summary = None
        self.fit = None
        self.texts = {"stats": "", "fit": ""}
        self._chosen = None                 # the view the user picked (kept while it has content)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 2, 10, 8)
        lay.setSpacing(6)

        top = QHBoxLayout()
        top.setSpacing(0)
        self.buttons = QButtonGroup(self)
        self.buttons.setExclusive(True)
        for i, name in enumerate(VIEWS):
            b = QToolButton(text=name, checkable=True, objectName="segment")
            self.buttons.addButton(b, i)
            top.addWidget(b)
        self.buttons.idClicked.connect(self._picked)
        top.addStretch(1)
        self.copy_btn = QPushButton("Copy")
        self.copy_btn.setToolTip("Copy what this view shows: tables paste into Excel or Prism as cells")
        self.copy_btn.clicked.connect(self.copy)
        self.export_btn = QPushButton("Export…")
        self.export_btn.setToolTip("Save all results of this graph as an Excel workbook or CSV")
        self.export_btn.clicked.connect(lambda: self.export_requested.emit(self.view() == "Curve fit"))
        top.addSpacing(8)
        top.addWidget(self.copy_btn)
        top.addSpacing(6)
        top.addWidget(self.export_btn)
        lay.addLayout(top)

        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)
        self._build_summary()
        self.cmp_table = Table()
        self.cmp_table.itemSelectionChanged.connect(lambda: self._row_chosen(self.cmp_table))
        self.stack.addWidget(self.cmp_table)
        self.desc_table = Table()
        self.stack.addWidget(self.desc_table)
        self._build_fit()
        self._build_methods()
        self.report = QPlainTextEdit(readOnly=True)
        mono = QFontDatabase.systemFont(QFontDatabase.FixedFont)
        mono.setPointSizeF(max(mono.pointSizeF() - 0.5, 9))
        self.report.setFont(mono)
        self.report.setLineWrapMode(QPlainTextEdit.NoWrap)
        self.stack.addWidget(self.report)
        self.set_results()            # start empty ("Results appear here…"), not with blank cards

    # ---------------------------------------------------------------- layout
    def _card(self):
        f = QFrame(objectName="resultCard")
        v = QVBoxLayout(f)
        v.setContentsMargins(12, 8, 12, 9)
        v.setSpacing(2)
        f.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)     # never squeezed by the tables
        return f, v

    def _build_summary(self):
        page = QWidget()
        h = QHBoxLayout(page)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(12)
        left = QVBoxLayout()
        left.setSpacing(6)
        self.head_card, v = self._card()
        self.head_kicker = _label("", "resultKicker")
        self.head_title = _label("", "resultTitle")
        self.head_stat = _label("", "resultStat")
        for w in (self.head_kicker, self.head_title, self.head_stat):
            v.addWidget(w)
        left.addWidget(self.head_card)
        self.chips = _Flow()
        left.addWidget(self.chips)
        self.notes = QVBoxLayout()
        self.notes.setSpacing(4)
        left.addLayout(self.notes)
        left.addStretch(1)
        lw = _scroll(left)
        h.addWidget(lw, 2)
        self.sum_table = Table()
        self.sum_table.itemSelectionChanged.connect(lambda: self._row_chosen(self.sum_table))
        self.sum_text = QPlainTextEdit(readOnly=True)     # graph types with a text report only
        mono = QFontDatabase.systemFont(QFontDatabase.FixedFont)
        mono.setPointSizeF(max(mono.pointSizeF() - 0.5, 9))
        self.sum_text.setFont(mono)
        self.sum_text.setLineWrapMode(QPlainTextEdit.NoWrap)
        h.addWidget(self.sum_table, 3)
        h.addWidget(self.sum_text, 3)
        self.extra_lay = QVBoxLayout()           # tables of graph types with their own analysis
        self.extra_lay.setSpacing(4)
        self.extra = _scroll(self.extra_lay)
        self.extra.setMaximumWidth(16777215)
        h.addWidget(self.extra, 3)
        self.extra.hide()
        self.sum_space = QWidget()               # keeps the cards on the left when nothing is on the right
        h.addWidget(self.sum_space, 3)
        self.extra_tables = []
        self.sum_left = lw
        self.stack.addWidget(page)

    def _build_fit(self):
        page = QWidget()
        h = QHBoxLayout(page)
        h.setContentsMargins(0, 0, 0, 0)
        h.setSpacing(12)
        left = QVBoxLayout()
        left.setSpacing(6)
        self.fit_card, v = self._card()
        self.fit_kicker = _label("", "resultKicker")
        self.fit_title = _label("", "resultTitle")
        self.fit_formula = _label("", "resultStat")
        for w in (self.fit_kicker, self.fit_title, self.fit_formula):
            v.addWidget(w)
        left.addWidget(self.fit_card)
        self.good_table = Table()
        left.addWidget(self.good_table)
        self.fit_notes = QVBoxLayout()
        self.fit_notes.setSpacing(4)
        left.addLayout(self.fit_notes)
        left.addStretch(1)
        lw = _scroll(left)
        h.addWidget(lw, 2)
        right = QVBoxLayout()
        right.setSpacing(6)
        self.param_table = Table()
        right.addWidget(self.param_table, 3)
        self.interp_table = Table()
        right.addWidget(self.interp_table, 1)
        h.addLayout(right, 3)
        self.stack.addWidget(page)

    # ---------------------------------------------------------------- views
    def _build_methods(self):
        page = QWidget()
        v = QVBoxLayout(page)
        v.setContentsMargins(0, 4, 0, 0)
        v.setSpacing(6)
        v.addWidget(_label("A draft for your paper: the statistics paragraph of the methods section and a figure "
                           "legend, written from this graph and its analysis. Fill in the [brackets] and check it "
                           "against your experiment; edits here are kept until the graph changes.", "muted"))
        self.methods_edit = QPlainTextEdit()
        self.methods_edit.setLineWrapMode(QPlainTextEdit.WidgetWidth)
        v.addWidget(self.methods_edit, 1)
        self.stack.addWidget(page)

    def view(self):
        return VIEWS[self.stack.currentIndex()]

    def _show(self, i):
        self.stack.setCurrentIndex(i)
        self.buttons.button(i).setChecked(True)
        self.copy_btn.setEnabled(self._has(VIEWS[i]))
        self.export_btn.setEnabled(any(self._has(v) for v in VIEWS))

    def _picked(self, i):
        self._chosen = VIEWS[i]
        self._show(i)

    def show_view(self, name):
        self._picked(VIEWS.index(name))

    def _has(self, name):
        s = self.stats
        if name == "Summary":
            return bool(s is not None or self.texts["stats"] or self.summary is not None)
        if name == "Comparisons":
            return bool(s is not None and s.comparisons)
        if name == "Descriptives":
            return bool(s is not None and s.descriptives)
        if name == "Curve fit":
            return self.fit is not None
        if name == "Methods draft":
            return bool(self.methods_text)
        return bool(self.texts["stats"] or self.texts["fit"])

    WHY = {"Comparisons": "No pairwise comparisons for this graph.",
           "Descriptives": "No descriptive statistics for this graph type.",
           "Curve fit": "Switch on Format › Curve fit for an XY graph.",
           "Methods draft": "Draw a graph to get a methods text and figure legend for it."}

    # ---------------------------------------------------------------- content
    def set_results(self, stats=None, stats_text="", fit=None, fit_text="", notes=(), message="", level=0.95,
                    summary=None, hints=(), methods_text=""):
        """stats: core.stats.StatsResult or None; stats_text: its text report (or the report of a graph
        type without tables, or ``message``); fit: curvefit.FitReport or None; notes: data processing."""
        self.stats, self.fit = stats, fit
        self.methods_text = methods_text or ""
        if self.methods_text != getattr(self, "_methods_shown", None):     # keep the user's edits otherwise
            self.methods_edit.setPlainText(self.methods_text)
            self._methods_shown = self.methods_text
        self.summary = summary if stats is None else None
        self.hints = list(hints) if stats is not None else []
        if self.hints:
            stats_text = (stats_text or "") + "\nADVICE\n======\n" + "".join(
                f"  - {h.text}\n" for h in self.hints)
        head = ("DATA PROCESSING\n" + "\n".join(f"  {n}" for n in notes) + "\n\n") if notes else ""
        self.texts = {"stats": head + (stats_text or message) if (stats_text or message) else "",
                      "fit": head + fit_text if fit is not None else ""}
        self.notes_data = list(notes)
        self._fill_summary(stats, stats_text, message)
        self._fill_tables(stats)
        self._fill_fit(fit, level)
        parts = [t for t in (self.texts["stats"], self.texts["fit"] and
                             ("CURVE FIT\n=========\n\n" + fit_text)) if t]
        self.report.setPlainText("\n\n".join(parts))
        for i, name in enumerate(VIEWS):
            b = self.buttons.button(i)
            ok = self._has(name)
            b.setEnabled(ok)
            b.setToolTip("" if ok else self.WHY.get(name, "Nothing to show for this graph."))
        want = self._chosen if self._chosen and self._has(self._chosen) else None
        if want is None:
            want = "Curve fit" if fit is not None and stats is None else "Summary"
        self._show(VIEWS.index(want))

    # summary
    def _clear(self, lay):
        while lay.count():
            w = lay.takeAt(0).widget()
            if w:
                w.hide()
                w.setParent(None)
                w.deleteLater()

    def _note(self, lay, text, kind="info"):
        name = {"warning": "warnNote", "error": "errNote"}.get(kind, "infoNote")
        lab = _label(("⚠  " if kind == "warning" else "") + text, name)
        lay.addWidget(lab)

    def _hint(self, lay, h):
        """A piece of advice on the choice of test, with a button that applies it."""
        box = QFrame(objectName="hintWarn" if h.kind == "warning" else "hintNote")
        row = QHBoxLayout(box)
        row.setContentsMargins(8, 5, 6, 5)
        row.setSpacing(8)
        text = _label(("⚠  " if h.kind == "warning" else "") + h.text, "hintText")
        row.addWidget(text, 1)
        if h.action and h.button:
            b = QPushButton(h.button, objectName="hintButton")
            b.setToolTip("Changes Format › Statistics: " + ", ".join(
                f"{v}" for k, v in h.action.items() if isinstance(v, str)))
            b.clicked.connect(lambda _=False, a=dict(h.action): self.hint_applied.emit(a))
            row.addWidget(b, 0, Qt.AlignVCenter)
        lay.addWidget(box)

    def _fill_summary(self, s, text, message):
        self._fill_summary_parts(s, text, message)
        right = any(w.isVisibleTo(self) for w in (self.sum_table, self.sum_text, self.extra))
        self.sum_space.setVisible(not right)
        self.sum_left.fit()
        QTimer.singleShot(0, self.sum_left.fit)      # again once the new cards have their width

    def _fill_summary_parts(self, s, text, message):
        self._clear(self.notes)
        self._clear_extra()
        if s is None and self.summary is not None:
            return self._fill_own(self.summary)
        tables = s is not None and (s.comparisons or s.omnibus)
        self.sum_table.setVisible(bool(tables))
        self.sum_text.setVisible(not tables)
        self.head_card.setVisible(bool(tables) or bool(s is not None and s.error))
        self.chips.set([])
        if s is None and not text and not message:    # nothing drawn yet
            self.head_card.hide()
            self.sum_table.hide()
            self.sum_text.hide()
            self._note(self.notes, "Results appear here when the graph is drawn.")
            self.sum_left.show()
            return
        if s is None or not tables:
            if s is not None and s.error:
                self.head_kicker.setText("Statistics")
                self.head_title.setText("Not computed")
                self.head_stat.setText("")
                self._note(self.notes, s.error, "error")
                self.sum_text.hide()            # the full text is in Full report
            if not text and message:            # only a hint: show it as a note, not as a report
                self.sum_text.hide()
                self._note(self.notes, message)
            self.sum_text.setPlainText(text or "")
            for n in getattr(self, "notes_data", []):
                self._note(self.notes, n)
            self.sum_left.setVisible(self.notes.count() > 0 or self.head_card.isVisibleTo(self.sum_left))
            return
        self.sum_left.show()
        self._headline(s)
        chips = [(t, "Test run") for t in s.tests_run]
        alt = s.settings.get("alternative") or "two-sided"
        chips.append((f"α {s.alpha:g} · {alt}", "Significance level and alternative hypothesis"))
        subj = s.settings.get("subject_col")
        from ..core import stats as _st
        paired_used = (any(o.test.startswith(("Repeated", "Friedman")) for o in s.omnibus)
                       or any(c.test in (_st.TTEST_LABELS["Paired t-test"],
                                         _st.TTEST_LABELS["Wilcoxon signed-rank test (non-parametric)"])
                              or c.test.startswith(("Paired", "Wilcoxon signed-rank tests")) for c in s.comparisons))
        if subj and paired_used:          # only when a paired / repeated-measures test matched the values
            chips.append((f"Paired by {subj}", "Values are matched by this column"))
        if s.structure == "grouped":
            chips.append((f"Within each {s.x_label or s.x_col}", "Groups are compared within each category"))
        if s.log_scale:
            chips.append(("Log scale: ratios", "The tests compare the logarithms of the values; differences are "
                          "fold changes (group 1 / group 2) of geometric means"))
        methods = adjustments(s)
        if s.comparisons:
            chips.append((f"Asterisks: adjusted p ({', '.join(methods)})" if methods else "Asterisks: p (one comparison)",
                          p_explained(s)))
        self.chips.set(chips)
        for w in s.warnings:
            self._note(self.notes, w, "warning")
        for h in self.hints:
            self._hint(self.notes, h)
        for n in getattr(self, "notes_data", []):
            self._note(self.notes, n)
        for n in s.notes[:2]:
            self._note(self.notes, n)
        grouped = s.structure == "grouped"
        cols = ([("Category", "text")] if grouped else []) + [
            ("Comparison", "text"), ("Ratio" if s.log_scale else "Difference", "num"), (ci_label(s.alpha), "num"),
            (p_title(s), "p"), ("", "badge")]
        rows = []
        for k, c in enumerate(s.comparisons):
            ci = f"{num(c.ci_low, 3)}, {num(c.ci_high, 3)}" if _finite(c.ci_low) else ""
            rows.append(([(s.label(c.category), s.label(c.category))] if grouped else []) + [
                f"{s.label(c.group1)} vs {s.label(c.group2)}", (num(c.difference), c.difference), (ci, ci),
                (pval(c.p_value), c.p_value), (c.significance if not c.error else "", "")])
            rows[-1] = (rows[-1], k)
        self.sum_table.fill(cols, rows)
        _p_tip(self.sum_table, s)

    # summary of a graph type with its own analysis
    def _clear_extra(self):
        self._clear(self.extra_lay)
        self.extra_tables = []
        self.extra.hide()

    def _fill_own(self, sm):
        """Headline, chips, notes and tables of a summary.Summary."""
        self.sum_table.hide()
        self.sum_text.hide()
        self.sum_left.show()
        has_head = bool(sm.title or sm.kicker)
        self.head_card.setVisible(has_head)
        if has_head:
            self.head_kicker.setText(sm.kicker)
            title = sm.title
            if sm.badge:
                title += f"   {self._badge_html(sm.badge)}"
            if sm.p is not None and _finite(sm.p):
                title += f"   <span style='font-weight:400'>p {self._p_rel(sm.p, True)}</span>"
            self.head_title.setText(title)
            self.head_stat.setText(sm.stat)
            self.head_stat.setVisible(bool(sm.stat))
        self.chips.set(list(sm.chips))
        for text, kind in sm.notes:
            self._note(self.notes, text, kind)
        for n in getattr(self, "notes_data", []):
            self._note(self.notes, n)
        for t in sm.tables:
            if not t.rows:
                continue
            self.extra_lay.addWidget(_label(t.title, "resultKicker", False))
            tab = Table()
            rows = []
            for cells in t.rows:
                out = []
                for (_, kind), c in zip(t.columns, cells):
                    if isinstance(c, tuple):
                        out.append(c)
                    elif kind == "p" and isinstance(c, (int, float)):
                        out.append((pval(c), c))
                    elif kind == "num" and isinstance(c, (int, float)) and not isinstance(c, bool):
                        out.append((num(c), c))
                    else:
                        out.append(("" if c is None else str(c), c))
                rows.append((out, None))
            tab.fill(t.columns, rows)
            h = tab.horizontalHeader().height() + sum(tab.rowHeight(i) for i in range(tab.rowCount())) + 6
            tab.setFixedHeight(min(h, 320))
            self.extra_lay.addWidget(tab)
            self.extra_tables.append((t.title, tab))
            if t.note:
                self.extra_lay.addWidget(_label(t.note, "muted"))
        self.extra_lay.addStretch(1)
        self.extra.setVisible(bool(self.extra_tables))

    def _headline(self, s):
        alpha = s.alpha
        main = [o for o in s.omnibus if not o.error and _finite(o.p_value)]
        if len(main) == 1:
            o = main[0]
            self.head_kicker.setText(f"{o.test} · {o.n_groups} groups · N = {o.n_total}")
            verdict = "The groups differ" if o.p_value <= alpha else "No significant difference"
            self.head_title.setText(f"{verdict}   {self._badge_html(o.significance)}   "
                                    f"<span style='font-weight:400'>p {self._p_rel(o.p_value, True)}</span>")
            df = df_text(o.df1, o.df2)
            self.head_stat.setText(f"{o.statistic_name}({df}) = {num(o.statistic)}" if df
                                   else f"{o.statistic_name} = {num(o.statistic)}" if o.statistic_name else "")
            return
        comps = [c for c in s.comparisons if not c.error and _finite(c.p_value)]
        if len(main) > 1 or len(comps) > 1:
            sig = sum(1 for c in comps if c.p_value <= alpha)
            n_omni = sum(1 for o in main if o.p_value <= alpha)
            self.head_kicker.setText(f"{len(comps)} comparisons" + (f" · {len(main)} overall tests" if main else ""))
            self.head_title.setText(f"{sig} of {len(comps)} comparisons significant")
            two_way = any(o.test.startswith("Two-way ANOVA") for o in main)
            if not main:
                self.head_stat.setText("")
            elif two_way:          # the overall tests are the ANOVA terms, not categories
                terms = [o.test.split("–", 1)[-1].split("(")[0].strip() for o in main if o.p_value <= alpha]
                self.head_stat.setText("Two-way ANOVA: " + (", ".join(terms) + " significant" if terms
                                                            else "no term significant"))
            else:
                self.head_stat.setText(f"Overall tests significant in {n_omni} of {len(main)} categories")
            return
        if comps:
            c = comps[0]
            self.head_kicker.setText(f"{c.test} · n = {c.n1}, {c.n2}")
            verdict = (f"{s.label(c.group1)} and {s.label(c.group2)} differ" if c.p_value <= alpha
                       else "No significant difference")
            self.head_title.setText(f"{verdict}   {self._badge_html(c.significance)}   "
                                    f"<span style='font-weight:400'>p {self._p_rel(c.p_value, True)}</span>")
            df = df_text(c.df)
            stat = (f"{c.statistic_name}({df}) = {num(c.statistic)}" if df else
                    f"{c.statistic_name} = {num(c.statistic)}") if c.statistic_name and _finite(c.statistic) else ""
            diff = (f"{c.difference_name} = {num(c.difference)}" if c.difference_name and _finite(c.difference)
                    else "")
            self.head_stat.setText("   ·   ".join(t for t in (stat, diff) if t))
            return
        self.head_kicker.setText("Statistics")
        self.head_title.setText("No test could be run")
        self.head_stat.setText("")

    @staticmethod
    def _p_rel(p, html=False):
        return ("&lt; 0.0001" if html else "< 0.0001") if p < 1e-4 else f"= {pval(p)}"

    def _badge_html(self, sym):
        cols = badge_colours(sym, _dark(self))
        if cols is None:
            return ""
        return (f"<span style='background:{cols[0]}; color:{cols[1]}; font-size:11px;'>"
                f"&nbsp;{sym}&nbsp;</span>")

    # tables
    def _fill_tables(self, s):
        if s is None:
            self.cmp_table.fill([], [])
            self.desc_table.fill([], [])
            return
        grouped = s.structure == "grouped"
        cat = [("Category", "text")] if grouped else []
        cols = cat + [("Comparison", "text"), ("Test", "same"), ("n", "text"), ("Statistic", "num"),
                      ("df", "num"), ("Ratio" if s.log_scale else "Difference", "num"), (ci_label(s.alpha), "num"),
                      ("Effect size", "num"),
                      (p_title(s), "p"), ("p unadjusted", "p"), ("Adjusted by", "same"), ("", "badge"), ("Note", "text")]
        rows = []
        for k, c in enumerate(s.comparisons):
            stat = f"{c.statistic_name} = {num(c.statistic)}" if _finite(c.statistic) else ""
            diff = num(c.difference)
            eff = f"{c.effect_size_name} = {num(c.effect_size, 3)}" if _finite(c.effect_size) else ""
            ci = f"{num(c.ci_low, 3)}, {num(c.ci_high, 3)}" if _finite(c.ci_low) else ""
            unadj = c.p_unadjusted if _finite(c.p_unadjusted) and c.adjustment not in ("none", "") else None
            rows.append(([s.label(c.category)] if grouped else []) + [
                f"{s.label(c.group1)} vs {s.label(c.group2)}", c.test, f"{c.n1}, {c.n2}", (stat, c.statistic),
                (df_text(c.df), c.df), (diff, c.difference), (ci, ci), (eff, c.effect_size),
                (pval(c.p_value), c.p_value), (pval(unadj), unadj),
                c.adjustment if c.adjustment not in ("none", "") else "", c.significance if not c.error else "",
                c.error])
            rows[-1] = (rows[-1], k)
        self.cmp_table.fill(cols, rows)
        _p_tip(self.cmp_table, s)
        if s.comparisons and any(c.difference_name for c in s.comparisons):
            name = next(c.difference_name for c in s.comparisons if c.difference_name)
            self.cmp_table.horizontalHeaderItem(len(cat) + 5).setToolTip(
                f"{name} (group 1 / group 2)" if s.log_scale else f"{name} (group 1 − group 2)")
        self.cmp_table.setToolTip("\n".join(f"{k}: {v}" for k, v in self.cmp_table.uniform.items() if v))
        dcols = cat + [("Group", "text"), ("n", "num"), ("Mean", "num"), ("SD", "num"), ("SEM", "num"),
                       ("Median", "num"), ("Min", "num"), ("Max", "num")]
        drows = [(([s.label(d.category)] if grouped else []) + [
            s.label(d.group), (str(d.n), d.n), (num(d.mean), d.mean), (num(d.sd), d.sd), (num(d.sem), d.sem),
            (num(d.median), d.median), (num(d.minimum), d.minimum), (num(d.maximum), d.maximum)]
            + ([(num(d.geo_mean), d.geo_mean), (num(d.geo_sd, 3), d.geo_sd)] if s.log_scale else []), None)
            for d in s.descriptives]
        if s.log_scale:
            dcols += [("Geo. mean", "num"), ("Geo. SD ×", "num")]
        self.desc_table.fill(dcols, drows)

    # curve fit
    def _fill_fit(self, f, level=0.95):
        self._clear(self.fit_notes)
        if f is None:
            for t in (self.param_table, self.good_table, self.interp_table):
                t.fill([], [])
            return
        from ..core import fitting
        self.fit_kicker.setText("Curve fit" + (f" · global, {', '.join(f.shared)} shared" if f.shared else ""))
        self.fit_title.setText(f.model_name)
        self.fit_formula.setText("y = " + fitting.formula_rhs(f.model.get("formula", "")))
        if f.error:
            self._note(self.fit_notes, f"Fit failed: {f.error}", "error")
        prow, grow = [], []
        for g in f.groups:
            name = "" if g.name is None else str(g.name)
            r = g.result
            if r is None:
                self._note(self.fit_notes, f"{name + ': ' if name else ''}fit failed: {g.error}", "error")
                continue
            lo, hi = r.param_ci(level)
            loose = []
            for i, p in enumerate(r.param_names):
                fixed = r.fixed[i]
                ci = "" if fixed or not r.cov_ok else f"{num(lo[i])}, {num(hi[i]) or '∞'}"
                if not fixed and r.cov_ok and (not np.isfinite(hi[i]) or not np.isfinite(r.perr[i])):
                    loose.append(p)
                status = "fixed" if fixed else ("shared" if p in f.shared else "")
                prow.append(([name, p, (num(r.popt[i], 5), r.popt[i]),
                              ("" if fixed or not r.cov_ok else num(r.perr[i], 3), r.perr[i]), (ci, ci), status],
                             None))
            if loose or not r.cov_ok:
                what = ", ".join(loose) if loose else "the parameters"
                self._note(self.fit_notes, f"{name + ': ' if name else ''}the data do not determine {what}. Fix "
                           "it to a known value (e.g. a Hill slope of 1) or enter start values in Format › Curve "
                           "fit, or choose a simpler model.", "warning")
            grow.append(([name, (num(r.r_squared, 4), r.r_squared), (num(r.sy_x, 4), r.sy_x), (str(r.n), r.n),
                          (str(r.dof), r.dof)], None))
            if g.band_hidden:
                self._note(self.fit_notes, f"{name + ': ' if name else ''}no confidence band: the parameters "
                                           "are poorly determined", "warning")
        self.param_table.fill([("Data set", "text"), ("Parameter", "text"), ("Value", "num"), ("± SE", "num"),
                               (f"{level:.0%} CI", "num"), ("", "text")], prow)
        self.good_table.fill([("Data set", "text"), ("R²", "num"), ("Sy.x", "num"), ("n", "num"), ("DF", "num")],
                             grow)
        row_h = self.good_table.verticalHeader().defaultSectionSize()
        self.good_table.setFixedHeight(row_h * (min(len(grow), 4) + 1) + 12)
        irows = [([("" if g is None else str(g)), (num(y), y), (num(x) if x is not None else "–", x), note or ""],
                  None) for g, y, x, note in f.interpolated]
        self.interp_table.fill([("Data set", "text"), ("Y", "num"), ("X from the curve", "num"), ("Note", "text")],
                               irows)
        self.interp_table.setVisible(bool(irows))
        t = f.f_test
        if t:
            if "error" in t:
                self._note(self.fit_notes, t["error"], "warning")
            else:
                self._note(self.fit_notes, f"Shared parameters differ?  F({t['df_num']}, {t['df_den']}) = "
                                           f"{t['F']:.4g}, p {self._p_rel(t['p'])}: {t['conclusion']}")
        for n in f.notes:
            self._note(self.fit_notes, n)

    # ---------------------------------------------------------------- actions
    def _row_chosen(self, table):
        rows = sorted({i.row() for i in table.selectedIndexes()})     # (hidden columns are never selected)
        if not rows:
            self.comparison_selected.emit(-1)
            return
        it = table.item(rows[0], 0)
        tag = it.data(Qt.UserRole) if it else None
        self.comparison_selected.emit(tag if isinstance(tag, int) else -1)

    def clear_selection(self):
        for t in (self.sum_table, self.cmp_table):
            t.blockSignals(True)
            t.clearSelection()
            t.blockSignals(False)

    def copy_text(self):
        v = self.view()
        if v == "Summary" and self.summary is not None:
            sm = self.summary
            out = [x for x in (sm.kicker, " ".join(x for x in (sm.title, sm.badge, f"p {self._p_rel(sm.p)}"
                                                                if sm.p is not None and _finite(sm.p) else "") if x),
                               sm.stat) if x]
            if not out:                          # no headline: the notes say it all
                out = [t for t, _ in sm.chips] + [t for t, _ in sm.notes]
            for title, tab in self.extra_tables:
                out += ["", title, tab.tsv()]
            return "\n".join(out)
        if v == "Summary":
            if self.sum_table.isVisible() or (self.stats is not None and self.stats.comparisons):
                head = "\n".join(x for x in (self.head_kicker.text(), _plain(self.head_title.text()),
                                             self.head_stat.text()) if x)
                return head + "\n\n" + self.sum_table.tsv()
            return self.texts["stats"]
        if v == "Comparisons":
            return self.cmp_table.tsv()
        if v == "Methods draft":
            return self.methods_edit.toPlainText()
        if v == "Descriptives":
            return self.desc_table.tsv()
        if v == "Curve fit":
            out = [self.fit_title.text(), self.fit_formula.text(), "", self.param_table.tsv(), "",
                   self.good_table.tsv()]
            if self.interp_table.rowCount():
                out += ["", self.interp_table.tsv()]
            return "\n".join(out)
        return self.report.toPlainText()

    def copy(self):
        QApplication.clipboard().setText(self.copy_text())
        w = self.window()
        if hasattr(w, "statusBar"):
            w.statusBar().showMessage(f"{self.view()} copied to the clipboard", 4000)


def _plain(html):
    import re
    text = re.sub(r"<[^>]+>", "", html).replace("&nbsp;", " ").replace("&lt;", "<").replace("&gt;", ">")
    return re.sub(r" {2,}", "  ", text).strip()
