"""ExPlot main window.

Layout: data and column roles on the left, the graph (at its real print size) in
the centre, formatting on the right, statistics / fit results at the bottom.
Every change re-renders the graph through explot.plotting.
"""

import copy
import html
import io
import os
import re
from pathlib import Path

import pandas as pd

from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from PySide6.QtCore import QEvent, QObject, QSettings, QSize, Qt, QTimer
from PySide6.QtGui import QAction, QActionGroup, QFont, QKeySequence, QPixmap
from PySide6.QtWidgets import (
    QApplication, QComboBox, QDockWidget, QDoubleSpinBox, QFileDialog, QFormLayout, QFrame,
    QGroupBox, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QMainWindow, QMessageBox,
    QPushButton, QScrollArea, QSizePolicy, QStackedWidget, QStyle, QTabWidget,
    QMenu, QToolBar, QToolButton, QVBoxLayout, QWidget,
)

from .. import models as model_lib
from .. import plotting
from .. import advice, defaults, legacy, project
from .. import settings as settings_lib
from .. import state as state_lib
from .. import transform
from ..core import fitting
from ..core import formula as F
from ..core import stats as st
from ..core.dataio import read_delimited
from .table_model import DataFrameModel
from .model_editor import ModelEditor
from .figure_page import FigurePage
from .panels import FitPanel, GraphPanel, ProcessPanel, Section, StatsPanel
from . import theme
from .theme import apply_theme

APP_NAME = "ExPlot"
SAMPLE = Path(__file__).resolve().parents[2] / "sample_data" / "example_data.xlsx"
# the tutorial (docs/tutorial in the repository; GitHub shows it with its pictures)
TUTORIAL_URL = "https://github.com/beyerh/ExPlot/blob/next/docs/tutorial/README.md"


def in_examples(path):
    """True for a file in ExPlot's example data folder (part of the app: never written to)."""
    try:
        return Path(path).resolve().parent == SAMPLE.resolve().parent
    except (OSError, TypeError, ValueError):
        return False
DATA_FILTER = ("Data or project (*.xlsx *.xls *.csv *.tsv *.txt *.explot *.explt);;Projects (*.explot);;"
               "ExPlot 0.8 projects (*.explt);;"
               "Data files (*.xlsx *.xls *.csv *.tsv *.txt);;All files (*)")
DATA_SUFFIXES = (".xlsx", ".xls", ".csv", ".tsv", ".txt", ".explot", ".explt")
MAX_RECENT = 10
CM = 2.54


def _form_box(title, collapsed=False):
    from .panels import form_box
    return form_box(title, collapsed)


def compact_combos(root):
    """Combo boxes ask for the width of their longest item (long palette or font names), which makes
    the panels too wide for a laptop.  Let them shrink, and widen only the drop-down list instead."""
    from PySide6.QtWidgets import QComboBox as _C

    def widen(c):
        v = c.view()
        v.setMinimumWidth(min(480, v.sizeHintForColumn(0) + 36) if c.count() else 0)
    for c in root.findChildren(_C):
        if c.sizeAdjustPolicy() == _C.AdjustToContentsOnFirstShow:
            c.setSizeAdjustPolicy(_C.AdjustToMinimumContentsLengthWithIcon)
            c.setMinimumContentsLength(6)
        widen(c)
        c.model().rowsInserted.connect(lambda *_, c=c: widen(c))
        c.model().modelReset.connect(lambda *_, c=c: widen(c))
    from PySide6.QtWidgets import QAbstractSpinBox
    for sb in root.findChildren(QAbstractSpinBox):      # they ask for room for their largest value
        sb.setMinimumWidth(min(sb.minimumSizeHint().width(), 84))


def _combo(items, current=None):
    c = QComboBox()
    c.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
    c.addItems(items)
    if current is not None:
        c.setCurrentText(current)
    return c


class MainWindow(QMainWindow):
    ask_questions = True        # pop up questions about the analysis (off in the self-test)

    @property
    def _dirty(self):
        return getattr(self, "_dirty_flag", False)

    @_dirty.setter
    def _dirty(self, value):
        """Unsaved changes: shown as '*' before the file name in the title bar (as Inkscape does)."""
        self._dirty_flag = bool(value)
        if hasattr(self, "project_path"):
            self._update_title()

    def __init__(self):
        super().__init__()
        self.settings = app_settings()
        self.appearance = self.settings.value("appearance", None)
        if self.appearance not in theme.APPEARANCES:   # older settings: dark mode on / off
            self.appearance = "Dark" if self.settings.value("dark", False, type=bool) else "Light"
        self.models, self.builtin_models = model_lib.load_all()
        self.book = {}            # sheet name -> DataFrame
        self.excluded = {}        # sheet name -> {(row, column name)}: values left out (shown grey in the table)
        self.formulas = {}        # sheet name -> {column: formula}: calculated columns, kept up to date
        self.df = None            # the current sheet as graphs use it: excluded values empty
        self.file_path = None
        self.last_result = None
        self._loading = False
        self.project_path = None
        self.graphs = {}           # sheet -> {"graphs": [{"id", "name", "state"}], "current": index}
        self.graph_order = []      # ids of all graphs, in the navigator's order
        self.previews = {}         # sheet -> state of its preview with the user's changes (kept until reset)
        self.data_revs = {}        # sheet -> number of edits of its data (thumbnails redraw when it changes)
        self._held_y = {}          # (sheet, graph id) -> Y columns left out while they hold text
        self._dirty = False        # unsaved changes since the project was opened or saved
        self._changes = 0          # counts changes, so autosave writes only when something changed
        self._autosaved = 0
        self.autosave_timer = QTimer(self, interval=60_000)
        self.autosave_timer.timeout.connect(self.autosave)
        self.autosave_timer.start()
        self._preview_restored = False
        self.draft = False         # the sheet's preview is shown (not one of its graphs)
        self._show_graph = False   # the next sheet change shows the sheet's graph instead of its preview
        self._draft_base = None
        self._nav_sig = None
        self.current_sheet = None
        self.history, self.future = [], []   # undo / redo of settings
        self._restoring = False

        self.setWindowTitle(APP_NAME)
        self.setAcceptDrops(True)
        self.setDockOptions(QMainWindow.AnimatedDocks | QMainWindow.AllowTabbedDocks)

        self.setCorner(Qt.BottomLeftCorner, Qt.LeftDockWidgetArea)     # the navigator runs full height
        self._build_toolbar()
        self._build_center()
        self._build_data_dock()
        self._build_format_dock()
        self._build_results_dock()
        self.statusBar().showMessage("Open a data file to start (Excel, CSV, TSV or TXT).")
        self._fill_recent()
        self._update_undo()

        self.timer = QTimer(self, singleShot=True, interval=120)
        self.timer.timeout.connect(self.render)
        self._apply_default_style()
        from . import preferences as prefs
        self.graph_panel.kind.setCurrentText(prefs.get(self.settings, "start_kind"))
        self.zoom.setCurrentText(prefs.get(self.settings, "zoom"))
        self._update_visibility()
        self._show_welcome(True)
        compact_combos(self)
        geom = self.settings.value("geometry")
        if geom is not None:
            self.restoreGeometry(geom)
        else:
            self.resize(1440, 900)
        self._fit_to_screen()

    def _fit_to_screen(self):
        """Keep the window on a laptop screen (e.g. 1280 × 800) after restoring or resizing it."""
        from PySide6.QtGui import QGuiApplication
        screen = self.screen() or QGuiApplication.primaryScreen()
        if screen is None:
            return
        avail = screen.availableGeometry()
        w, h = min(self.width(), avail.width()), min(self.height(), avail.height())
        if (w, h) != (self.width(), self.height()):
            self.resize(w, h)
            self.move(avail.topLeft())

    # ------------------------------------------------------------------ build
    def _build_toolbar(self):
        tb = QToolBar("Main", self)
        tb.setMovable(False)
        tb.setIconSize(QSize(18, 18))
        tb.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.addToolBar(tb)
        s = self.style()
        self.act_open = QAction(s.standardIcon(QStyle.SP_DialogOpenButton), "Open…", self,
                                shortcut=QKeySequence.Open, triggered=self.open_dialog)
        self.act_example = QAction(s.standardIcon(QStyle.SP_FileDialogContentsView), "Example data", self,
                                   triggered=self.open_example)
        self.act_export = QAction(s.standardIcon(QStyle.SP_DialogSaveButton), "Export graph…", self,
                                  shortcut=QKeySequence("Ctrl+E"), triggered=self.export_graph)
        self.act_save = QAction("Save project", self, shortcut=QKeySequence.Save, triggered=self.save_project)
        self.act_save_as = QAction("Save project as…", self, shortcut=QKeySequence.SaveAs,
                                   triggered=lambda: self.save_project(ask=True))
        self.act_copy = QAction("Copy graph", self, shortcut=QKeySequence("Ctrl+Shift+C"), triggered=self.copy_graph)
        self.act_copy.setToolTip("Copy the graph as PDF, SVG or image, to paste into slides, documents or "
                                 "drawing programs (Ctrl+Shift+C: the format used last)")
        self.copy_menu = QMenu("Copy graph as", self)
        self.copy_menu.aboutToShow.connect(self._fill_copy_menu)
        self.act_copy.setMenu(self.copy_menu)
        self.act_undo = QAction("Undo", self, shortcut=QKeySequence.Undo, triggered=self.undo)
        self.act_redo = QAction("Redo", self, shortcut=QKeySequence.Redo, triggered=self.redo)
        for a in (self.act_open, self.act_example):
            tb.addAction(a)
        tb.addAction(self.act_save)
        tb.addSeparator()
        tb.addAction(self.act_export)
        tb.addAction(self.act_copy)
        copy_button = tb.widgetForAction(self.act_copy)
        if copy_button is not None:
            copy_button.setPopupMode(QToolButton.InstantPopup)      # a click shows the formats
        tb.addSeparator()
        tb.addAction(self.act_undo)
        tb.addAction(self.act_redo)
        for a in (self.act_undo, self.act_redo):
            tb.widgetForAction(a).setToolButtonStyle(Qt.ToolButtonIconOnly)
        self.toolbar = tb
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        tb.addWidget(spacer)
        tb.addWidget(QLabel("Zoom "))
        self.zoom = QComboBox()
        self.zoom.addItems(["75%", "100%", "125%", "150%", "200%"])
        self.zoom.setCurrentText("125%")
        self.zoom.currentTextChanged.connect(self._apply_zoom)
        tb.addWidget(self.zoom)
        tb.addSeparator()
        self.theme_menu = QMenu("Appearance", self)
        group = QActionGroup(self)
        for name in theme.APPEARANCES:
            a = QAction(name, self, checkable=True, checked=name == self.appearance)
            a.triggered.connect(lambda _=False, n=name: self.set_appearance(n))
            group.addAction(a)
            self.theme_menu.addAction(a)
        self.act_theme = QAction("Appearance", self)
        self.act_theme.setMenu(self.theme_menu)
        self.act_theme.setToolTip("Light, Dark, Graphite or as the system")
        tb.addAction(self.act_theme)
        tb.widgetForAction(self.act_theme).setPopupMode(QToolButton.InstantPopup)
        tb.widgetForAction(self.act_theme).setToolButtonStyle(Qt.ToolButtonIconOnly)

        menu = self.menuBar()
        m = menu.addMenu("&File")
        m.addActions([self.act_open])
        self.recent_menu = m.addMenu("Open recent")
        self.act_add_data = QAction("Add data from file…", self, triggered=self.add_data_dialog)
        self.act_add_data.setToolTip("Add the sheets of another Excel or CSV file to this project")
        m.addAction(self.act_add_data)
        self.act_replace_data = QAction("Replace data of this sheet…", self, triggered=self.replace_data_dialog)
        self.act_replace_data.setToolTip("Same experiment, new numbers: the sheet's graphs keep all their settings")
        m.addAction(self.act_replace_data)
        m.addAction(self.act_example)
        m.addAction(QAction("Import plate reader data…", self, triggered=self.import_plates,
                            toolTip="A plate reader export: label the wells, analyse endpoint or kinetic reads, "
                                    "ratios and SEAP, and get a data sheet"))
        m.addAction(QAction("Import qPCR results…", self, triggered=self.import_qpcr,
                            toolTip="The results export of a qPCR run (qTOWER / qPCRsoft …): label the wells, check "
                                    "them, and get the relative expression as a data sheet"))
        m.addSeparator()
        m.addAction(QAction("New sheet from clipboard", self, shortcut=QKeySequence("Ctrl+Shift+V"),
                            triggered=self.paste_sheet))
        m.addAction(QAction("New empty sheet", self, triggered=lambda: self.new_sheet()))
        m.addSeparator()
        m.addActions([self.act_save, self.act_save_as])
        m.addSeparator()
        m.addAction(self.act_export)
        m.addAction(self.act_copy)
        m.addAction(QAction("Export results…", self, triggered=self.export_stats))
        m.addSeparator()
        m.addAction(QAction("Save current style as default", self, triggered=self.save_default_style))
        m.addAction(QAction("Restore built-in default style", self, triggered=self.reset_default_style))
        m.addSeparator()
        m.addAction(QAction("Quit", self, shortcut=QKeySequence.Quit, triggered=self.close))
        e = menu.addMenu("&Edit")
        e.addActions([self.act_undo, self.act_redo])
        e.addSeparator()
        pref = QAction("Preferences…", self, shortcut=QKeySequence.Preferences, triggered=self.preferences)
        pref.setMenuRole(QAction.PreferencesRole)
        e.addAction(pref)
        an = menu.addMenu("&Analyze")
        self.analyze_menu = an
        an.addAction(QAction("Find outliers…", self, triggered=self.find_outliers,
                             toolTip="ROUT or Grubbs' test on each set of replicates of the graph"))
        an.addAction(QAction("Area under the curve…", self, triggered=self.area_under_curve,
                             toolTip="AUC of each curve of an XY graph, and of each subject"))
        an.addAction(QAction("Residuals of the curve fit to a new sheet", self, triggered=self.fit_residuals,
                             toolTip="X, Y, curve and residual of every point: graph them to check the fit"))
        an.addAction(QAction("qPCR relative expression from Ct values…", self, triggered=self.ddct,
                             toolTip="A sheet of Ct values (one well per row) to ΔCt, ΔΔCt and fold change, as a "
                                     "new sheet. A run's export with well positions: the qPCR tab."))
        an.addAction(QAction("Many t-tests and volcano plot…", self, triggered=self.many_t_tests,
                             toolTip="One test per gene or protein, with FDR correction"))
        an.addAction(QAction("t-test or ANOVA from mean, SD and n…", self, triggered=self.summary_tests,
                             toolTip="Tests for groups you only have summary values of"))
        an.addSeparator()
        an.addAction(QAction("Include all excluded values of this sheet", self, triggered=self.include_all))
        v = menu.addMenu("&View")
        for text, idx, key in (("Graph", 0, "Ctrl+1"), ("Data table", 1, "Ctrl+2"), ("Gallery of all graphs", 3, "Ctrl+3"),
                               ("Plates (plate reader data)", 4, "Ctrl+4"), ("qPCR runs", 5, "Ctrl+5")):
            v.addAction(QAction(text, self, shortcut=QKeySequence(key),
                                triggered=lambda _=False, i=idx: self._view_shortcut(i)))
        v.addSeparator()
        v.addMenu(self.theme_menu)
        h = menu.addMenu("&Help")
        h.addAction(QAction("Tutorial (online)", self, triggered=self.open_tutorial))
        h.addSeparator()
        h.addAction(QAction("What each graph type offers", self, triggered=lambda: self.show_guide("Graph types")))
        h.addAction(QAction("Statistics guide", self, triggered=self.show_guide))
        h.addAction(QAction("qPCR guide", self, triggered=self.show_qpcr_guide))
        h.addAction(QAction("Methods and citation text…", self, triggered=self.show_methods))
        h.addSeparator()
        h.addAction(QAction("Check for updates…", self, triggered=lambda: self.check_for_updates(manual=True)))
        h.addAction(QAction("About ExPlot", self, triggered=self.about))

    def find_outliers(self):
        if self.df is None:
            return
        spec = self.spec()
        from .outlier_dialog import OutlierDialog, replicate_sets
        if spec.kind in plotting.OWN_DATA or spec.kind == "Heatmap" or not replicate_sets(self.df, spec):
            QMessageBox.information(self, "Find outliers", "Outliers are found among replicate values: choose a "
                                    "graph with value (Y) columns, e.g. Bar, Box, Scatter dot or XY.")
            return
        OutlierDialog(self).exec()

    def area_under_curve(self):
        if self.df is None:
            return
        spec = self.spec()
        if spec.kind not in ("XY", "XY two Y axes"):
            QMessageBox.information(self, "Area under the curve", "The area under the curve is measured on XY "
                                    "graphs: choose XY as the graph type (numbers on the X axis).")
            return
        from .auc_dialog import AucDialog
        try:
            AucDialog(self).exec()
        except ValueError as e:
            QMessageBox.information(self, "Area under the curve", str(e))

    def fit_residuals(self):
        rep = self.last_result.fit_report if self.last_result else None
        if rep is None or rep.error or not any(g.result is not None for g in rep.groups):
            QMessageBox.information(self, "Residuals", "Fit a curve first (Format › Curve fit, on an XY graph).")
            return
        from .. import curvefit
        df = curvefit.residuals_frame(rep)
        name = self.new_sheet(df, name=f"Residuals of {self.current_sheet}")
        if name:
            self.statusBar().showMessage(f"New sheet '{name}': an XY graph of X against Residual shows whether the "
                                         "curve misses a trend (the residuals should scatter around 0).", 10000)

    def ddct(self):
        if self.df is None or self.df.empty:
            QMessageBox.information(self, "ΔΔCt", "Open or paste a sheet of Ct values first.")
            return
        from .ddct_dialog import DdctDialog
        DdctDialog(self).exec()

    def many_t_tests(self):
        if self.df is None or self.df.empty:
            QMessageBox.information(self, "Many t-tests", "Open or paste a data sheet first.")
            return
        from .multi_t_dialog import MultiTDialog
        MultiTDialog(self).exec()

    def summary_tests(self):
        from .summary_dialog import SummaryDialog
        SummaryDialog(self).exec()

    def include_all(self):
        m = self.table_model
        cells = [(r, [str(c) for c in m.frame().columns].index(c)) for r, c in m.excluded]
        if cells:
            m.set_excluded(cells, False, "All excluded values included again")

    def preferences(self):
        from .preferences import PreferencesDialog
        PreferencesDialog(self.settings, list(plotting.PLOT_KINDS), self).exec()

    def _build_center(self):
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.tabBar().hide()          # the navigator and the Graph / Table switch choose the page

        # Graph page: the figure at its real size on a neutral "desk"
        # The figure is rendered to an image at its exact print size times the zoom (sharp on
        # Retina/HiDPI); the figure's size in inches is never changed by the window.
        self.fig = Figure(layout="constrained")
        FigureCanvasAgg(self.fig)
        from .graph_canvas import GraphCanvas
        self.canvas = GraphCanvas()
        self.canvas.setStyleSheet("background: white;")
        self.canvas.picked.connect(self._edit_target)
        self.canvas.legend_moved.connect(self._legend_moved)
        theme.sheet_shadow(self.canvas)
        page = QWidget(objectName="pageBody")
        lay = QVBoxLayout(page)
        lay.setContentsMargins(40, 40, 40, 40)
        self.error_box = QFrame(objectName="errorBox")
        el = QHBoxLayout(self.error_box)
        el.setContentsMargins(12, 8, 12, 8)
        self.error_label = QLabel(wordWrap=True)
        self.error_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        # a wrapped label in a centred box gets its one-line width and is cut: give it a real width
        self.error_label.setMinimumWidth(420)
        self.error_label.setMaximumWidth(620)
        self.error_box.setSizePolicy(QSizePolicy.Maximum, QSizePolicy.Minimum)
        self.error_box.setAttribute(Qt.WA_StyledBackground, True)
        el.addWidget(self.error_label)
        self.error_box.hide()
        lay.addWidget(self.error_box, 0, Qt.AlignHCenter)
        lay.addWidget(self.canvas, 0, Qt.AlignCenter)
        lay.addStretch(1)
        scroll = QScrollArea(objectName="page")
        scroll.setWidget(page)
        scroll.setWidgetResizable(True)
        scroll.setAlignment(Qt.AlignCenter)

        self.welcome = self._build_welcome()
        self.graph_stack = QStackedWidget()
        self.graph_stack.addWidget(self.welcome)
        self.graph_stack.addWidget(scroll)
        graph_area = QWidget()
        ga = QVBoxLayout(graph_area)
        ga.setContentsMargins(0, 0, 0, 0)
        ga.setSpacing(0)
        self.edit_banner = QFrame(objectName="editBanner")
        bl = QHBoxLayout(self.edit_banner)
        bl.setContentsMargins(14, 6, 10, 6)
        self.edit_banner_label = QLabel()
        bl.addWidget(self.edit_banner_label, 1)
        done = QPushButton("Back to the figure", objectName="primary")
        done.clicked.connect(self._back_to_figure)
        close = QToolButton(text="✕")
        close.setToolTip("Hide this bar")
        close.clicked.connect(lambda: self.edit_banner.hide())
        bl.addWidget(done)
        bl.addWidget(close)
        self.edit_banner.hide()
        self.draft_banner = QFrame(objectName="editBanner")
        dl = QHBoxLayout(self.draft_banner)
        dl.setContentsMargins(14, 6, 10, 6)
        self.draft_label = QLabel("", wordWrap=True)
        dl.addWidget(self.draft_label, 1)
        self.reset_btn = QPushButton("Reset")
        self.reset_btn.setToolTip("Discard the changes of this preview and start again from the sheet's latest "
                                  "graph (or a first guess)")
        self.reset_btn.clicked.connect(self.reset_preview)
        self.reset_btn.hide()
        keep = QPushButton("Keep as graph")
        keep.clicked.connect(self.keep_draft)
        dl.addWidget(self.reset_btn)
        dl.addWidget(keep)
        self.draft_banner.hide()
        ga.addWidget(self.edit_banner)
        ga.addWidget(self.draft_banner)
        ga.addWidget(self.graph_stack, 1)
        self.tabs.addTab(graph_area, "Graph")

        self.table_model = DataFrameModel()
        self.table_model.edited.connect(self._data_edited)
        from .table_model import DataTable
        self.table = DataTable()
        self.table.setModel(self.table_model)
        self.table.calculate.connect(self.calculate_column)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setDefaultSectionSize(22)
        self.tabs.addTab(self.table, "Data table")
        self.figure_page = FigurePage(self)
        self.tabs.addTab(self.figure_page, "Figure")
        from .gallery import Gallery
        self.gallery = Gallery(self)
        self.tabs.addTab(self.gallery, "Gallery")
        from .plates_page import PlatesPage
        self.plates_page = PlatesPage(self)
        self.tabs.addTab(self.plates_page, "Plates")
        self.plates_page.changed.connect(self.mark_dirty)
        from .qpcr_page import QpcrPage
        self.qpcr_page = QpcrPage(self)
        self.tabs.addTab(self.qpcr_page, "qPCR")
        self.qpcr_page.changed.connect(self.mark_dirty)
        self.figure_page.changed.connect(lambda: QTimer.singleShot(0, self.navigator.refresh))
        self.figure_page.changed.connect(self.mark_dirty)
        self.figure_page.edited.connect(self.mark_dirty)
        # above the page: where we are, and the Graph / Table switch
        self.view_bar = QFrame(objectName="viewBar")
        vb = QHBoxLayout(self.view_bar)
        vb.setContentsMargins(14, 5, 10, 5)
        self.crumb = QLabel("", objectName="muted")
        self.crumb.setTextFormat(Qt.RichText)
        vb.addWidget(self.crumb, 1)
        self.view_buttons = {}
        for text, idx, tip in (("Graph", 0, "Edit the graph (Ctrl+1)"), ("Table", 1, "The data of this sheet (Ctrl+2)"),
                               ("Gallery", 3, "All graphs of the project side by side; click one to edit it (Ctrl+3)"),
                               ("Plates", 4, "Plate reader data: the plate layout and its analysis (Ctrl+4)"),
                               ("qPCR", 5, "qPCR runs: the plate layout, checks and relative expression (Ctrl+5)")):
            b = QToolButton(text=text, checkable=True, objectName="segment")
            b.setToolTip(tip)
            # toggled, not clicked: an accessibility press (VoiceOver) toggles the button without a click
            b.toggled.connect(lambda on, idx=idx: self._view_toggled(idx, on))
            vb.addWidget(b)
            self.view_buttons[idx] = b
        self.view_buttons[0].blockSignals(True)
        self.view_buttons[0].setChecked(True)
        self.view_buttons[0].blockSignals(False)
        self.copy_table_btn = QPushButton("Copy table")
        self.copy_table_btn.setToolTip("Copy the data (or the selected cells) to paste into Excel, Prism or "
                                       "Numbers. Type into cells to change them, Ctrl+V pastes, Delete clears; "
                                       "right-click for rows and columns.")
        self.copy_table_btn.clicked.connect(self.copy_table)
        self.copy_table_btn.hide()
        vb.addSpacing(10)
        vb.addWidget(self.copy_table_btn)
        central = QWidget()
        cl = QVBoxLayout(central)
        cl.setContentsMargins(0, 0, 0, 0)
        cl.setSpacing(0)
        self.update_banner = self._build_update_banner()
        cl.addWidget(self.update_banner)
        cl.addWidget(self.view_bar)
        cl.addWidget(self.tabs, 1)
        self.view_bar.hide()
        self.setCentralWidget(central)

    def _build_welcome(self):
        w = QWidget(objectName="welcome")
        lay = QVBoxLayout(w)
        lay.addStretch(2)
        title = QLabel("ExPlot", objectName="heading", alignment=Qt.AlignCenter)
        sub = QLabel("Graphs, statistics and curve fitting for experimental data.",
                     objectName="muted", alignment=Qt.AlignCenter)
        row = QHBoxLayout()
        row.addStretch(1)
        b_open = QPushButton("Open data file…", objectName="primary")
        b_open.clicked.connect(self.open_dialog)
        b_ex = QPushButton("Try the example data")
        b_ex.clicked.connect(self.open_example)
        b_empty = QPushButton("New table")
        b_empty.setToolTip("Type your data into a new table, or paste cells copied in Excel, Prism or Numbers "
                           "(Ctrl+V; the first row becomes the column names)")
        b_empty.clicked.connect(lambda: self.new_sheet())
        b_plate = QPushButton("Plate reader data…")
        b_plate.setToolTip("Import a plate reader export (CLARIOstar, Tecan, …), label the wells and analyse it")
        b_plate.clicked.connect(self.import_plates)
        b_qpcr = QPushButton("qPCR data…")
        b_qpcr.setToolTip("Import the results of a qPCR run (qTOWER / qPCRsoft …), label the wells and get the "
                          "relative expression")
        b_qpcr.clicked.connect(self.import_qpcr)
        row.addWidget(b_open)
        row.addWidget(b_empty)
        row.addWidget(b_plate)
        row.addWidget(b_qpcr)
        row.addWidget(b_ex)
        row.addStretch(1)
        hint = QLabel("or drop an Excel, CSV, TSV or TXT file onto this window", objectName="muted",
                      alignment=Qt.AlignCenter)
        tut = QLabel(f"New to ExPlot? The <a href='{TUTORIAL_URL}'>tutorial</a> walks through the example data, "
                     "from a first graph to statistics, curve fits, plates and figures.",
                     objectName="muted", alignment=Qt.AlignCenter, openExternalLinks=True)
        for wid in (title, sub):
            lay.addWidget(wid)
        lay.addSpacing(16)
        lay.addLayout(row)
        lay.addSpacing(8)
        lay.addWidget(hint)
        lay.addSpacing(18)
        lay.addWidget(tut)
        lay.addStretch(3)
        return w

    def open_tutorial(self):
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        QDesktopServices.openUrl(QUrl(TUTORIAL_URL))

    def _dock(self, title, widget, area, name):
        dock = QDockWidget(title, self)
        dock.setObjectName(name)
        dock.setFeatures(QDockWidget.DockWidgetMovable | QDockWidget.DockWidgetFloatable)
        widget.setObjectName("dockBody")
        dock.setWidget(widget)
        self.addDockWidget(area, dock)
        return dock

    def _build_data_dock(self):
        """The navigator (left) and the Data page (columns, transform) of the Format panel."""
        from .navigator import Navigator
        self.navigator = Navigator(self)
        self.file_label, self.file_info = self.navigator.file_label, self.navigator.file_info
        self.data_dock = self._dock("Project", self.navigator, Qt.LeftDockWidgetArea, "navigatorDock")
        self.sheet = QComboBox(self)          # not shown: the navigator chooses the sheet
        self.sheet.hide()
        self.sheet.currentTextChanged.connect(self._sheet_changed)
        body = QWidget()
        lay = QVBoxLayout(body)
        lay.setContentsMargins(10, 4, 10, 10)

        box, form = _form_box("Columns")
        self.x_col = _combo([])
        self.group_col = _combo([])
        self.rep_col = _combo([])
        self.rep_col.setToolTip("Biological replicate (experiment, animal, donor) of each value. With a Scatter dot "
                                "graph and no group, draws a SuperPlot and tests the replicate means.")
        self.y_cols = QListWidget()
        self.y_cols.setMinimumHeight(120)
        form.addRow("X / categories", self.x_col)
        form.addRow("Values (Y)", self.y_cols)
        form.addRow("Group by", self.group_col)
        form.addRow("Replicate", self.rep_col)
        self.err_col = _combo([])
        self.err_col.setToolTip("A column with the SD or SEM of each point (XY) or bar, e.g. means from a paper or "
                                "another program. Bars: one row per bar, its mean as the value.")
        self.err_each = QToolButton(text="Per Y column…")
        self.err_each.setToolTip("Several value columns: give each its own error column.")
        self.err_each.clicked.connect(self._assign_error_columns)
        self.error_cols = {}
        err_row = QHBoxLayout()
        err_row.addWidget(self.err_col, 1)
        err_row.addWidget(self.err_each)
        self.err_row = err_row
        form.addRow("Error column", err_row)
        self.columns_form = form
        tip = QLabel("Tick several value columns to compare them side by side.", objectName="muted",
                     wordWrap=True)
        form.addRow(tip)
        lay.addWidget(box)
        self.process_panel = ProcessPanel()
        self.process_panel.changed.connect(self.schedule)
        lay.addWidget(self.process_panel)
        lay.addStretch(1)
        self.x_col.currentTextChanged.connect(self.schedule)
        self.group_col.currentTextChanged.connect(self.schedule)
        self.rep_col.currentTextChanged.connect(self._replicate_changed)
        self.err_col.currentTextChanged.connect(self.schedule)
        self.y_cols.itemChanged.connect(self.schedule)
        self.y_cols.itemChanged.connect(self._update_visibility)
        self.data_page = body         # the first Format tab

    def _build_format_dock(self):
        self.graph_panel = gp = GraphPanel(plotting)
        gp.changed.connect(self.schedule)
        gp.kind.currentTextChanged.connect(self._update_visibility)
        self._kind_by_user = None           # a graph type picked by hand (not a guess): new sheets keep it
        gp.kind.textActivated.connect(lambda k: setattr(self, "_kind_by_user", k))
        # shortcuts used elsewhere in the window
        self.kind, self.log_x, self.log_y, self.xy_display = gp.kind, gp.log_x, gp.log_y, gp.xy_display
        inner = gp
        # which categories and groups are shown (and tested), their order and names: on the Data tab, under
        # the columns they come from.  The graph panel keeps them (state, visibility), only the place moves.
        self.data_page.layout().insertWidget(1, gp.cat_box)

        self.stats_panel = StatsPanel()
        self.stats_panel.changed.connect(self.schedule)
        # star size and bracket spacing belong to the graph's look (saved with it), shown with the statistics
        sf = self.stats_panel.graph_form
        sf.insertRow(1, "Spacing", gp.bracket_spacing)
        sf.insertRow(2, "Star size", gp.star_scale)
        self.stats_panel.guide_requested.connect(self.show_wizard)
        self.fit_panel = FitPanel(self.models)
        self.fit_panel.changed.connect(self.schedule)
        self.fit_panel.estimate_requested.connect(self.estimate_starts)
        self.fit_panel.edit_models_requested.connect(self.edit_models)

        def scrolled(widget):
            sc = QScrollArea()
            sc.setWidget(widget)
            sc.setWidgetResizable(True)
            sc.setFrameShape(QFrame.NoFrame)
            sc.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            return sc

        def with_reset(widget, name):
            """A 'Restore defaults' button at the end of a Format tab."""
            b = QPushButton("Restore defaults", objectName="resetTab")
            b.setToolTip(f"Put the settings of the {name} tab back to the defaults (your saved default style "
                         "where you have one). Edit › Undo brings them back.")
            b.clicked.connect(lambda: self.restore_tab(name))
            lay = widget.layout()
            row = QHBoxLayout()
            row.addStretch(1)
            row.addWidget(b)
            lay.addLayout(row)
            return widget

        self.format_tabs = QTabWidget()
        self.format_tabs.setDocumentMode(True)
        self.format_tabs.addTab(scrolled(self.data_page), "Data")
        self.format_tabs.setTabToolTip(0, "Columns of the graph, transform and normalise")
        for name, page in inner.pages.items():          # Graph, Axes, Style
            self.format_tabs.addTab(scrolled(with_reset(page, name)), name)
        with_reset(self.stats_panel, "Statistics")
        with_reset(self.fit_panel, "Curve fit")
        def with_note(widget):
            """A tab that stays visible on every graph type: a note says when it does not apply."""
            page = QWidget()
            pl = QVBoxLayout(page)
            pl.setContentsMargins(0, 0, 0, 0)
            pl.setSpacing(0)
            note = QLabel(wordWrap=True, objectName="tabNote")
            note.setTextFormat(Qt.RichText)
            note.hide()
            pl.addWidget(note)
            pl.addWidget(scrolled(widget), 1)
            page.note = note
            return page
        self.stats_page, self.fit_page = with_note(self.stats_panel), with_note(self.fit_panel)
        self.format_tabs.addTab(self.stats_page, "Statistics")
        self.format_tabs.addTab(self.fit_page, "Curve fit")
        self.format_tabs.setMinimumWidth(300)
        self.format_dock = self._dock("Format", self.format_tabs, Qt.RightDockWidgetArea, "formatDock")

    def _build_results_dock(self):
        from .results_view import ResultsView
        self.results = ResultsView()
        self.results.export_requested.connect(lambda _fit: self.export_stats())
        self.results.comparison_selected.connect(self._comparison_selected)
        self.results.hint_applied.connect(self.apply_stats_advice)
        body = self.results
        self.results_dock = self._dock("Results", body, Qt.BottomDockWidgetArea, "resultsDock")
        self._hidden_for_figure = None
        self.tabs.currentChanged.connect(self._tab_changed)
        self.resizeDocks([self.results_dock], [230], Qt.Vertical)

    # --------------------------------------------------------------- data
    def open_dialog(self):
        start = self._start_dir()
        path, _ = QFileDialog.getOpenFileName(self, "Open data file", start, DATA_FILTER)
        if path:
            self.open_path(path)

    _windows = []                    # windows opened with "Open in new window" (kept from garbage collection)

    def open_path(self, path):
        """Open a file chosen, dropped or double-clicked. With data already open, ask: add its sheets to
        this project, open it as a new project (replacing this one, after the offer to save) or in a
        new window."""
        if not self.book or self.ask_questions is False:
            return self.load_file(path, ask=True)
        is_project = path.lower().endswith((project.SUFFIX, legacy.SUFFIX))
        box = QMessageBox(QMessageBox.Question, "Open file",
                          f"<b>{html.escape(os.path.basename(path))}</b><br><br>"
                          + ("A project is open. Open this project here instead (you can save the open one "
                             "first), or in a new window?" if is_project else
                             "A project is open. Add the sheets of this file to it, open the file as a new "
                             "project instead (you can save the open one first), or open it in a new window?"),
                          parent=self)
        add = None if is_project else box.addButton("Add to this project", QMessageBox.AcceptRole)
        here = box.addButton("Open as new project" if not is_project else "Open here", QMessageBox.DestructiveRole)
        new = box.addButton("New window", QMessageBox.ActionRole)
        box.addButton(QMessageBox.Cancel)
        box.setDefaultButton(add or here)
        box.exec()
        clicked = box.clickedButton()
        if clicked is add and add is not None:
            return self.add_data_file(path, ask=True)
        if clicked is here:
            return self.load_file(path, ask=True)
        if clicked is new:
            w = MainWindow()
            MainWindow._windows.append(w)
            w.setAttribute(Qt.WA_DeleteOnClose)
            w.destroyed.connect(lambda *_, w=w: MainWindow._windows.remove(w) if w in MainWindow._windows else None)
            w.show()
            return w.load_file(path, ask=True)
        return False

    def _read_data(self, path, ask, action="Open", csv_name="Data"):
        """(sheets, detail) of an Excel or text file; ``ask``: let the user choose the sheets of an Excel
        file with several.  None if the user cancelled.  Raises on unreadable files."""
        if path.lower().endswith((".csv", ".tsv", ".txt")):
            df, info = read_delimited(path)
            detail = f"{info['separator']}-separated, {info['encoding']}"
            if info["decimal_comma_columns"]:
                detail += ", decimal commas converted"
            if info["missing_marker_columns"]:
                detail += ", 'n.d.' / 'NA' cells read as empty"
            if info.get("notes"):
                detail += "; " + "; ".join(info["notes"])
            return {csv_name: df}, detail
        from ..core.dataio import read_excel_sheet
        book, notes = {}, []
        with pd.ExcelFile(path) as xls:      # closed at once: Windows locks an open file (Excel cannot save)
            for s in xls.sheet_names:        # the table on each sheet, below titles; 'n.d.' cells empty
                if str(s).startswith("_"):
                    continue
                book[s], n = read_excel_sheet(xls, s)
                notes += [f"{s}: {x}" for x in n]
        if not book:
            raise ValueError("The file has no data sheets.")
        if ask and len(book) > 1:
            from .sheet_picker import choose_sheets
            chosen = choose_sheets(self, os.path.basename(path), list(book),
                                   {k: v.shape for k, v in book.items()}, action)
            if chosen is None:
                return None
            book = {k: book[k] for k in chosen}
        notes = [n for n in notes if n.split(":", 1)[0] in book]
        return book, f"{len(book)} sheet{'s' if len(book) != 1 else ''}" + ("; " + "; ".join(notes) if notes else "")

    def open_example(self):
        """The example workbook, with the example plates on the Plates tab and the example run on the qPCR tab."""
        if self.load_file(str(SAMPLE)):
            self.plates_page.load_examples()
            self.qpcr_page.load_examples()
            self._dirty = False
            return True
        return False

    def load_file(self, path, ask=False):
        """Open a project or a data file (replacing the open project).  ``ask``: for an Excel file with
        several sheets, let the user choose them (opened from the window; not from scripts and tests)."""
        self.leave_draft()
        if not self.maybe_save():
            return False
        state, legacy_notes = None, []
        try:
            if path.lower().endswith(legacy.SUFFIX):
                book, state, source, legacy_notes = legacy.load(path)
                detail = "ExPlot 0.8 project" + (f" (from {os.path.basename(source)})" if source else "")
            elif path.lower().endswith(project.SUFFIX):
                book, state, source = project.load(path)
                detail = f"project, {len(book)} sheet{'s' if len(book) != 1 else ''}" + (
                    f" (from {source})" if source else "")
            else:
                read = self._read_data(path, ask)
                if read is None:
                    return False
                book, detail = read
        except Exception as e:
            QMessageBox.critical(self, "Could not open file", f"{os.path.basename(path)}\n\n{e}")
            return False
        self._open_book(book, path, detail, state)
        if path.lower().endswith(project.SUFFIX):
            changes = project.software_changes(project.software(path))
            if changes:
                self.statusBar().showMessage(
                    "Saved with other package versions (" + "; ".join(changes) + "): the statistics were "
                    "recomputed with the installed ones. Statistical Details lists them.", 20000)
        if legacy_notes:
            box = QMessageBox(QMessageBox.Information, "ExPlot project opened",
                              "Opened with the settings ExPlot knows. Save it as a project of this version (.explot) "
                              "(File › Save project) to keep it.\n\n" + "\n\n".join(legacy_notes), parent=self)
            box.setModal(False)
            box.show()
            self._legacy_box = box
        return True

    def add_data_dialog(self):
        """File › Add data from file…: sheets of another Excel or text file join the open project."""
        start = self._start_dir()
        path, _ = QFileDialog.getOpenFileName(self, "Add data from file", start,
                                              "Data files (*.xlsx *.xls *.csv *.tsv *.txt)")
        if path:
            self.add_data_file(path, ask=True)

    def add_data_file(self, path, ask=False):
        """Add the sheets of ``path`` (Excel or text) to the project; a name already used gets a number.
        Returns the new sheet names (None: nothing added).  With no project open, the file is opened."""
        if not self.book:
            return list(self.book) if self.load_file(path, ask=ask) else None
        try:
            read = self._read_data(path, ask, action="Add", csv_name=Path(path).stem or "Data")
        except Exception as e:
            QMessageBox.critical(self, "Could not add data", f"{os.path.basename(path)}\n\n{e}")
            return None
        if read is None:
            return None
        self.leave_draft()
        added = []
        self._loading = True
        for base, df in read[0].items():
            name, n = str(base), 1
            while name in self.book:
                n += 1
                name = f"{base} {n}"
            self.book[name] = df
            self.sheet.addItem(name)
            added.append(name)
        self._loading = False
        self.mark_dirty()
        self.navigator.refresh()
        self.open_sheet(added[0])
        renamed = [a for a, b in zip(added, read[0]) if a != str(b)]
        self.statusBar().showMessage(
            f"Added {len(added)} sheet{'s' if len(added) != 1 else ''} from {os.path.basename(path)}"
            + (f" (renamed, the name was taken: {', '.join(renamed)})" if renamed else "") + ".", 10000)
        return added

    def replace_data_dialog(self):
        if not self.book or self.current_sheet not in self.book:
            QMessageBox.information(self, "Replace data", "Open a project or data sheet first.")
            return
        start = self._start_dir()
        path, _ = QFileDialog.getOpenFileName(self, f"Replace the data of '{self.current_sheet}'", start,
                                              "Data files (*.xlsx *.xls *.csv *.tsv *.txt)")
        if path:
            self.replace_sheet_data(path, ask=True)

    def replace_sheet_data(self, path, ask=False, sheet_name=None):
        """Put the data of ``path`` (one sheet) into the current sheet, as one undoable step: graphs,
        figures and analyses stay and show the new numbers.  Returns True if replaced."""
        sheet = self.current_sheet
        if sheet not in self.book:
            return False
        try:
            read = self._read_data(path, False, csv_name=sheet)
        except Exception as e:
            QMessageBox.critical(self, "Could not read the file", f"{os.path.basename(path)}\n\n{e}")
            return False
        book = read[0]
        if sheet_name is None and len(book) > 1:
            if sheet in book:                   # the sheet with the same name, as in Prism's templates
                sheet_name = sheet
            elif ask:
                from PySide6.QtWidgets import QInputDialog
                sheet_name, ok = QInputDialog.getItem(self, "Replace data", "Take the data of sheet",
                                                      [str(k) for k in book], 0, False)
                if not ok:
                    return False
            else:
                sheet_name = next(iter(book))
        new = book[sheet_name] if sheet_name is not None else next(iter(book.values()))
        old = self.book[sheet]
        missing = [str(c) for c in old.columns if str(c) not in {str(c2) for c2 in new.columns}]
        if ask:
            n_graphs = len((self.graphs.get(sheet) or {"graphs": []})["graphs"])
            text = (f"Replace the data of '{sheet}' ({len(old)} rows) with {os.path.basename(path)} "
                    f"({len(new)} rows × {len(new.columns)} columns)?\n\n"
                    f"Its {n_graphs} graph{'s' if n_graphs != 1 else ''} keep{'s' if n_graphs == 1 else ''} their "
                    "settings and show the new numbers. Excluded values of this sheet are included again. "
                    "Edit › Undo brings the old data back.")
            if missing:
                text += ("\n\nNot in the new data (graphs using them need other columns): " + ", ".join(missing[:8])
                         + (" …" if len(missing) > 8 else ""))
            box = QMessageBox(QMessageBox.Warning if missing else QMessageBox.Question, "Replace data", text,
                              parent=self)
            ok = box.addButton("Replace", QMessageBox.AcceptRole)
            box.addButton(QMessageBox.Cancel)
            box.exec()
            if box.clickedButton() is not ok:
                return False
        self.table_model.change(lambda _df: new.copy(), f"Data replaced from {os.path.basename(path)}",
                                moved=lambda _ex: set())
        self.table.resizeColumnsToContents()
        return True

    def _open_book(self, book, path, detail, state):
        """Show ``book`` (sheet -> DataFrame) with the project ``state``; ``path`` None: a new project."""
        self.book, self.file_path = book, path
        self.project_path = path if path and path.lower().endswith(project.SUFFIX) else None
        state = project.upgrade_state(state)
        self._adopt_library(state.get("library"))
        self.graphs = state["sheets"]
        self.excluded = {k: frozenset((r, c) for r, c in v) for k, v in state["excluded"].items() if k in book and v}
        fo = state.get("formulas")
        self.formulas = {str(k): {str(c): str(e) for c, e in v.items()} for k, v in fo.items()
                         if k in book and isinstance(v, dict) and v} if isinstance(fo, dict) else {}
        self.graph_order = list(state["order"])
        self.previews = {k: v for k, v in state["previews"].items() if k in book and isinstance(v, dict)}
        self.draft, self._draft_base = False, None
        self.figure_page.set_state((state or {}).get("layouts"))
        if not getattr(self, "_keep_plates", False):
            self.plates_page.set_state((state or {}).get("plates"))
            self.qpcr_page.set_state((state or {}).get("qpcr"))
        self.current_sheet = None
        self.history, self.future = [], []
        self.data_revs = {}
        self.file_label.setText(os.path.basename(path) if path else "Untitled project")
        self.file_info.setText(detail)
        self._loading = True
        self.sheet.clear()
        self.sheet.addItems(list(book))
        if state and state.get("current") in book:
            self.sheet.setCurrentText(state["current"])
        self._loading = False
        self._show_graph = True             # an opened project shows its graph, not a preview
        self._sheet_changed(self.sheet.currentText())
        self._go_view(0)
        self._show_welcome(False)
        if path:
            self._add_recent(path)
        self._discard_autosave()
        self._dirty, self._changes, self._autosaved = False, 0, 0
        self._update_title()

    # ------------------------------------------------------ graphs of the project
    def _excluded_note(self, spec):
        """For the report: how many values of the graph's columns are excluded, and which."""
        ex = self.excluded.get(self.current_sheet)
        if not ex:
            return ""
        used = {str(c) for c in [spec.x, spec.group, spec.replicate, *(spec.y or [])] if c}
        cells = sorted((r, c) for r, c in ex if c in used)
        if not cells:
            return ""
        where = ", ".join(f"{c} row {r + 1}" for r, c in cells[:8]) + (" …" if len(cells) > 8 else "")
        return (f"{len(cells)} excluded value{'s' if len(cells) != 1 else ''} left out of the graph, statistics "
                f"and fits ({where}); they are kept in the data table, grey.")

    def data(self, sheet):
        """A sheet as graphs, statistics and fits see it: its excluded values left out."""
        return project.masked(self.book.get(sheet), self.excluded.get(sheet))

    def plot_book(self):
        """Every sheet as graphs use it (excluded values left out)."""
        return {k: self.data(k) for k in self.book}

    def _entry(self, sheet=None):
        return self.graphs.get(sheet or self.current_sheet)

    def current_graph(self):
        """The graph on screen (None while a draft is shown)."""
        e = self._entry()
        return e["graphs"][e["current"]] if e and e["graphs"] and not self.draft else None

    def shown(self):
        """What the main area shows: ("graph", id), ("draft", sheet), ("figure", index) or (None, None)."""
        if self.tabs.currentWidget() is self.figure_page:
            return "figure", self.figure_page.index
        if self.tabs.currentWidget() is self.gallery:
            return "gallery", None
        if self.draft and self.current_sheet:
            return "draft", self.current_sheet
        g = self.current_graph()
        return ("graph", g["id"]) if g else (None, None)

    def _store_current(self):
        """The window's settings back into the current graph (before switching away or saving)."""
        g = self.current_graph()
        if g is not None and self.df is not None and self.current_sheet in self.book:
            g["state"] = self.full_state()
        elif self.draft and self.df is not None and self.current_sheet in self.book and not self._restoring:
            had = self.current_sheet in self.previews
            if self.draft_changed():          # the sheet remembers its preview as the user left it
                self.previews[self.current_sheet] = copy.deepcopy(self.full_state())
            else:
                self.previews.pop(self.current_sheet, None)
            if had != (self.current_sheet in self.previews):
                QTimer.singleShot(0, self.navigator.refresh)     # its "preview changed" note

    def all_graphs(self):
        """[(sheet, graph)] of the whole project in the navigator's order, the current one up to date."""
        self._store_current()
        by_id = {g["id"]: (sheet, g) for sheet in self.book if sheet in self.graphs
                 for g in self.graphs[sheet]["graphs"]}
        order = [i for i in self.graph_order if i in by_id]
        order += [i for i in by_id if i not in order]
        self.graph_order = order
        return [by_id[i] for i in order]

    def find_graph(self, gid):
        for sheet, g in self.all_graphs():
            if g["id"] == gid:
                return sheet, g
        return None, None

    def _auto_name(self, sheet, kind, gid=None):
        """A name that says what the graph is: its type, unique within its sheet ('Bar', 'Bar 2', …)."""
        e = self.graphs.get(sheet) or {"graphs": []}
        taken = {g["name"] for g in e["graphs"] if g["id"] != gid}
        base = kind or "Graph"
        name, n = base, 1
        while name in taken:
            n += 1
            name = f"{base} {n}"
        return name

    def _fresh_state(self, clean=False):
        """Settings of a new graph of the current sheet: columns guessed from the data.  ``clean``: the
        look starts from the default style (a new graph); otherwise it is kept (a newly opened sheet)."""
        if clean:
            from . import preferences as prefs
            self.graph_panel.set_state(settings_lib.defaults())
            for panel, fresh in ((self.stats_panel, StatsPanel()), (self.fit_panel, FitPanel(self.models))):
                panel.set_state(fresh.state())        # built-in choices, then the saved default style
                fresh.deleteLater()
            self._apply_default_style()
            self.graph_panel.kind.setCurrentText(prefs.get(self.settings, "start_kind"))
        if not clean:                        # which groups to compare belongs to one data set too
            self.stats_panel.apply({"comparisons": st.COMPARE_ALL})
            # so do axis titles, ranges, marks and the curve fit: new data start automatic
            d = settings_lib.defaults()
            self.graph_panel.set_state({k: d[k] for k in settings_lib.DATA_KEYS})
            fit = self.fit_panel.state()
            fresh = FitPanel(self.models)
            self.fit_panel.set_state({**fresh.state(), **{k: fit[k] for k in ("band", "level", "colour", "range",
                                                                               "band_colour", "width")},
                                      "enabled": False})
            fresh.deleteLater()
        self.process_panel.set_state({})     # normalisation belongs to one data set: never carried over
        self.graph_panel.x_order.set_state(None)     # so do category order and names
        self.graph_panel.group_order.set_state(None)
        self.graph_panel.legend_pos = []
        self._guess_columns()
        self._guess_tests()
        return self.full_state()

    def _guess_tests(self):
        """Paired or independent tests from what the data show: when every subject of a column (donors,
        animals, patients) has one value in each group, the groups are the same subjects measured repeatedly
        (paired). Experiments (Replicate, Experiment, Day …) in every group are not paired by default: the
        numbers alone do not say that the groups of one experiment were done together, so the tests are for
        independent groups and Results offers the paired tests (as Prism, where matching is declared). Never
        carried over from another sheet."""
        from ..guess import EXPERIMENT_WORDS
        if self.kind.currentText() not in plotting.CATEGORICAL:
            self.tests_guess = getattr(self, "guess_tip", "")
            return
        try:
            spec = self.spec()
            dz = self._design(spec)
        except Exception:
            return
        s = self.stats_panel.settings()
        paired_now = s["test_type"] in st.PAIRED_TWO_SAMPLE or s["anova_type"] in st.REPEATED_OMNIBUS
        if getattr(self, "guess_design", "") == "two-way repeated measures" and self.group_col.currentText() != "(none)":
            self.stats_panel.apply({"grouped_analysis": st.GROUPED_TWO_WAY_RM})
            self.tests_guess = (f"two-way repeated measures: the same {self.rep_col.currentText()} at every "
                                f"{self.x_col.currentText()}")
        elif dz is not None and dz.kind == "subject" and not EXPERIMENT_WORDS.search(str(dz.column)):
            # the same subjects (donors, animals) in every group: paired
            self._loading = True
            if self.rep_col.findText(dz.column) >= 0:
                self.rep_col.setCurrentText(dz.column)
            self._loading = False
            if not paired_now:
                self.stats_panel.apply({"test_type": advice.PAIRED_T, "anova_type": advice.RM_ANOVA,
                                        "posthoc_type": st.PAIRED_POSTHOC})
            self.tests_guess = (f"paired tests: each of the {dz.units} subjects in '{dz.column}' has one value in "
                                "every group, so the groups are compared within each of them")
        elif dz is not None and (dz.kind == "subject" or (dz.kind == "replicate" and dz.chosen)):
            # experiments: n is the number of experiments; independent tests unless the user declares matching
            self._loading = True
            if self.rep_col.findText(dz.column) >= 0:
                self.rep_col.setCurrentText(dz.column)
            self._loading = False
            if paired_now:
                self.stats_panel.apply({"test_type": advice.WELCH_T, "anova_type": advice.WELCH_ANOVA,
                                        "posthoc_type": "Dunnett's T3"})
            self.tests_guess = (f"tests for independent groups, n = the {dz.units} experiments in '{dz.column}'"
                                + ("; Results offers paired tests if the groups of one experiment were done "
                                   "together" if dz.in_every_group else ""))
        elif paired_now:
            self.stats_panel.apply({"test_type": advice.WELCH_T, "anova_type": advice.WELCH_ANOVA,
                                    "posthoc_type": "Dunnett's T3"})
            self.tests_guess = "tests for independent groups"
        else:
            self.tests_guess = ""
        if (self.stats_panel.settings()["grouped_analysis"] == st.GROUPED_TWO_WAY_RM
                and getattr(self, "guess_design", "") != "two-way repeated measures"):
            self.stats_panel.apply({"grouped_analysis": st.GROUPED_SEPARATE_RAW})    # not carried over
        if getattr(self, "guess_tip", ""):
            self.tests_guess = "; ".join(t for t in (self.tests_guess, self.guess_tip) if t)

    def _add_graph(self, sheet, state, name=None, after=None):
        """A new graph record of ``sheet`` (listed after graph ``after``, else at the end); returns it."""
        kind = state.get("graph", {}).get("kind", "")
        self.mark_dirty()
        g = project.new_graph(copy.deepcopy(state), name or self._auto_name(sheet, kind))
        if not name:
            g["auto"] = True            # the name follows the graph type until the user renames it
        e = self.graphs.setdefault(sheet, {"graphs": [], "current": 0})
        e["graphs"].append(g)
        self.all_graphs()
        self.graph_order.remove(g["id"])
        pos = self.graph_order.index(after) + 1 if after in self.graph_order else len(self.graph_order)
        self.graph_order.insert(pos, g["id"])
        return g

    def _changed_graphs(self):
        self._nav_sig = None
        if self.tabs.currentWidget() is self.gallery:
            self.gallery.refresh()
        self.navigator.show_current()
        self.figure_page.graphs_changed()
        self._update_crumb()
        self.draft_banner.setVisible(self.draft and self.df is not None)

    def open_sheet(self, name):
        """A sheet chosen in the navigator: its most recent graph, or a draft."""
        if name not in self.book:
            return
        if name != self.current_sheet and not self.leave_draft():
            return
        if self.tabs.currentIndex() >= 2:
            self._go_view(0)
        if name != self.current_sheet:
            self.sheet.setCurrentText(name)
        elif not self.draft:                # from one of its graphs to the sheet's preview
            self._store_current()
            self._enter_draft()
            self._changed_graphs()
            self.schedule()
        else:
            self._changed_graphs()

    def open_graph(self, gid):
        """Show a graph (of any sheet)."""
        sheet, g = self.find_graph(gid)
        if g is None:
            return False
        if self.draft and not self.leave_draft():
            return False
        e = self.graphs[sheet]
        if self.tabs.currentIndex() != 0:
            self._go_view(0)
        if sheet != self.current_sheet:
            e["current"] = e["graphs"].index(g)
            self._show_graph = True
            self.sheet.setCurrentText(sheet)
        elif self.draft or e["graphs"][e["current"]] is not g:
            self._store_current()
            e["current"] = e["graphs"].index(g)
            self.draft = False
            self.apply_state(g["state"])
            self._changed_graphs()
            self.schedule()
        return True

    def open_figure(self, index):
        fp = self.figure_page
        if 0 <= index < len(fp.layouts):
            self._store_current()
            fp.index = index
            fp._fill()
            self._go_view(2)

    def copy_table(self):
        """The whole sheet, or the selected cells, as tab-separated text."""
        if self.df is None:
            return
        rows, cols = self.table.copy_selection() if self.table.selectedIndexes() else self.table.copy_all()
        what = "selected cells" if self.table.selectedIndexes() else "table"
        self.statusBar().showMessage(f"Copied the {what} of '{self.current_sheet}' ({rows} rows × {cols} columns): "
                                     "paste it into Excel, Prism or Numbers.", 6000)

    def _view_shortcut(self, index):
        if self.df is None and index not in (4, 5):
            return
        if index == 3:
            self.show_gallery()
        else:
            self._go_view(index)

    # ------------------------------------------------------------ data editing
    def _data_edited(self, what):
        """The table changed the data of the current sheet: store it, follow renamed columns, redraw."""
        sheet = self.current_sheet
        if sheet not in self.book:
            return
        df = self.table_model.frame()
        fo = self.formulas.get(sheet)
        if fo:
            ren = self.table_model.pending_rename
            if ren:
                old, new = ren
                fo = {(new if c == old else c): F.rename_in(e, old, new) for c, e in fo.items()}
            fo = {c: e for c, e in fo.items() if c in [str(x) for x in df.columns]}   # deleted columns
            new_df, _ = F.apply_columns(df, fo)
            if not new_df.equals(df):
                self.table_model._replace(new_df, self.table_model.excluded)
                df = self.table_model.frame()
            self._set_formulas(sheet, fo)
        self.book[sheet] = df
        if self.table_model.excluded:
            self.excluded[sheet] = self.table_model.excluded
        else:
            self.excluded.pop(sheet, None)
        self.df = self.data(sheet)
        self.data_revs[sheet] = self.data_revs.get(sheet, 0) + 1
        ren = self.table_model.pending_rename
        state = self.full_state()
        if ren:
            old, new = ren
            for g in (self.graphs.get(sheet) or {"graphs": []})["graphs"]:
                _rename_column(g["state"], old, new)
            if sheet in self.previews:
                _rename_column(self.previews[sheet], old, new)
            for lay in self.figure_page.layouts:
                for p in lay["panels"]:
                    if p.get("sheet") == sheet and p.get("state"):
                        _rename_column(p["state"], old, new)
            _rename_column(state, old, new)
            if self._draft_base is not None:
                _rename_column(self._draft_base, old, new)
        key = (sheet, (self.current_graph() or {}).get("id"))
        cols = state.setdefault("columns", {})
        ys = list(cols.get("y") or [])
        ys += [y for y in self._held_y.pop(key, []) if y not in ys]
        if ren:
            ys = [ren[1] if y == ren[0] else y for y in ys]
        cols["y"] = ys
        self.apply_state(state)                 # column lists follow added, renamed and deleted columns
        held = [y for y in ys if y in df.columns and not pd.api.types.is_numeric_dtype(df[y])]
        if held:
            self._held_y[key] = held
        self._store_current()
        self.mark_dirty()
        self.schedule()
        msg = f"{what}. Graphs of '{sheet}' use the changed data."
        if held:
            msg = (f"{what}. " + ", ".join(f"'{y}'" for y in held) + " now hold" + ("s" if len(held) == 1 else "")
                   + " text, so the graph leaves it out until it holds only numbers.")
        self.statusBar().showMessage(msg, 6000)

    def _new_project(self, book, detail):
        """Start a project that has no file yet (a pasted or empty table)."""
        self._open_book(book, None, detail, None)

    def new_sheet(self, df=None, name=None):
        """Add a data sheet (empty: 3 columns × 20 rows to type into) and show its table."""
        import numpy as np
        empty = df is None
        if df is None:
            df = pd.DataFrame({f"Column {c}": [np.nan] * 20 for c in "ABC"})
        base = name or "Data"
        name, n = base, 1
        while name in (self.book or {}):
            n += 1
            name = f"{base} {n}"
        if not self.book:
            self.leave_draft()
            if not self.maybe_save():
                return None
            self._new_project({name: df}, "new project")
            self.mark_dirty()
        else:
            self.leave_draft()
            self.book[name] = df
            self._loading = True
            self.sheet.addItem(name)
            self._loading = False
            self.mark_dirty()
            self.navigator.refresh()
            self.open_sheet(name)
        self._go_view(1)
        self.table.setFocus()
        self.table.setCurrentIndex(self.table_model.index(0, 0))
        if empty:
            self.statusBar().showMessage("Type your data, or paste cells from Excel, Prism or Numbers (Ctrl+V): "
                                         "the first row becomes the column names.", 10000)
        return name

    def put_sheet(self, name, df, quiet=False):
        """Put ``df`` into sheet ``name`` (made from the Plates tab): new, or its data replaced so that its
        graphs show the new numbers. quiet: stay on the page that is shown. Returns the sheet name."""
        if self.formulas.get(name):              # its calculated columns follow the new data
            df = F.apply_columns(df, self.formulas[name])[0]
        if self.book and name in self.book:
            if name == self.current_sheet:
                had_reps = "Replicate" in self.book[name].columns
                self.table_model.change(lambda _df: df.copy(), "Data of the plate updated", moved=lambda _ex: set())
                # the layout changed (e.g. replicate numbers set or removed): paired or independent tests anew,
                # never paired by a column that is gone
                rep = self.rep_col.currentText()
                gone = rep in ("", "(none)") or rep not in df.columns
                if gone and rep not in ("", "(none)"):
                    self.rep_col.setCurrentText("(none)")
                s = self.stats_panel.settings()
                paired = s["test_type"] in st.PAIRED_TWO_SAMPLE or s["anova_type"] in st.REPEATED_OMNIBUS
                if (gone and paired) or (gone and "Replicate" in df.columns and not had_reps):
                    # paired by a column that is gone: independent tests; replicate numbers added: n = experiments
                    self._guess_tests()
                self.schedule()
            else:
                self.book[name] = df.copy()
                self.excluded.pop(name, None)
                self.data_revs[name] = self.data_revs.get(name, 0) + 1
                self.mark_dirty()
            return name
        self._keep_plates = True            # a new project keeps the plates it was made from
        try:
            made = self.new_sheet(df.copy(), name)
        finally:
            self._keep_plates = False
        if made:
            self.mark_dirty()
            if not quiet:
                self._go_view(0)
                self.statusBar().showMessage(f"Sheet '{made}' made from the plate: it follows changes of the layout "
                                             "and the analysis (Plates tab).", 10000)
        return made

    def _set_formulas(self, sheet, fo):
        if fo:
            self.formulas[sheet] = dict(fo)
        else:
            self.formulas.pop(sheet, None)
        if sheet == self.current_sheet:
            self.table_model.formulas = dict(fo or {})
            self.table_model.headerDataChanged.emit(Qt.Horizontal, 0, max(0, self.table_model.columnCount() - 1))

    def calculate_column(self, column=""):
        """Table › Calculate a column…: a new column (or the formula of ``column`` changed) from the others."""
        sheet = self.current_sheet
        if sheet not in (self.book or {}):
            return
        from .formula_dialog import FormulaDialog
        fo = dict(self.formulas.get(sheet) or {})
        df = self.table_model.frame()
        dlg = FormulaDialog(df.drop(columns=[c for c in df.columns if str(c) == column]) if column else df,
                            column, fo.get(column, ""), self)
        if not dlg.exec():
            return
        name, expr = dlg.result_value()
        if expr is None:
            fo.pop(column, None)
            self._set_formulas(sheet, fo)
            self.mark_dirty()
            self.statusBar().showMessage(f"'{column}' is no longer calculated; its values stay.", 6000)
            return
        if column and name != column:
            fo = {(name if c == column else c): e for c, e in fo.items()}
        fo[name] = expr
        renamed = bool(column and name != column)

        def fn(frame):
            if renamed:
                frame = frame.rename(columns={column: name})
            return F.apply_columns(frame, fo)[0]
        self._set_formulas(sheet, fo)
        self.table_model.pending_rename = (column, name) if renamed else None    # graphs follow the new name
        try:
            self.table_model.change(fn, f"Column '{name}' calculated: {expr}")
        finally:
            self.table_model.pending_rename = None

    def import_plates(self):
        self._go_view(4)
        self.plates_page.import_file()

    def show_qpcr_guide(self):
        from .qpcr_page import show_guide
        show_guide(self)

    def import_qpcr(self):
        self._go_view(5)
        self.qpcr_page.import_file()

    def paste_sheet(self):
        """A new sheet from the table on the clipboard (copied in Excel, Prism, Numbers or a text file)."""
        from ..core.dataio import frame_from_text
        text = QApplication.clipboard().text()
        try:
            df = frame_from_text(text)
        except ValueError as e:
            QMessageBox.information(self, "New sheet from clipboard", f"{e}\n\nCopy cells in Excel, Prism or "
                                    "Numbers first.")
            return None
        name = self.new_sheet(df, "Pasted data")
        if name:
            self.statusBar().showMessage(f"New sheet '{name}': {len(df)} rows × {len(df.columns)} columns "
                                         "from the clipboard.", 6000)
        return name

    def rename_sheet(self, old):
        from PySide6.QtWidgets import QInputDialog
        if old not in self.book:
            return
        new, ok = QInputDialog.getText(self, "Rename sheet", "Sheet name:", text=str(old))
        new = new.strip()
        if not ok or not new or new == old:
            return
        if new in self.book:
            QMessageBox.warning(self, "Rename sheet", f"There is already a sheet '{new}'.")
            return
        self.leave_draft()
        self.book = {(new if k == old else k): v for k, v in self.book.items()}
        for d in (self.graphs, self.previews, self.data_revs, self.excluded, self.formulas):
            if old in d:
                d[new] = d.pop(old)
        for lay in self.figure_page.layouts:
            for p in lay["panels"]:
                if p.get("sheet") == old:
                    p["sheet"] = new
        self._loading = True
        i = self.sheet.findText(old)
        self.sheet.setItemText(i, new)
        self._loading = False
        if self.current_sheet == old:
            self.current_sheet = new
        self.mark_dirty()
        self.navigator.refresh()
        self._update_crumb()

    def delete_sheet(self, name):
        if name not in self.book or len(self.book) < 2:
            return
        graphs = (self.graphs.get(name) or {"graphs": []})["graphs"]
        n = len(graphs)
        used = sum(p.get("sheet") == name for lay in self.figure_page.layouts for p in lay["panels"])
        box = QMessageBox(QMessageBox.Question, "Delete sheet", f"Delete the sheet '{name}' and its data?",
                          parent=self)
        if n or used:
            parts = [f"its {n} graph{'s' if n != 1 else ''}"] if n else []
            if used:
                parts.append(f"{used} figure panel{'s' if used != 1 else ''} made from it")
            box.setInformativeText("This also deletes " + " and ".join(parts) + ". "
                                   "Until you save, you can get them back by closing the project without saving.")
        delete = box.addButton("Delete", QMessageBox.DestructiveRole)
        box.addButton(QMessageBox.Cancel)
        box.setDefaultButton(QMessageBox.Cancel)
        box.exec()
        if box.clickedButton() is not delete:
            return
        self.leave_draft()
        if self.current_sheet == name:
            other = next(s for s in self.book if s != name)
            self.open_sheet(other)
        ids = {g["id"] for g in graphs}
        self.graph_order = [x for x in self.graph_order if x not in ids]
        if used:
            self.figure_page.remove_sheet(name)
        del self.book[name]
        for d in (self.graphs, self.previews, self.data_revs, self.excluded, self.formulas):
            d.pop(name, None)
        self._loading = True
        self.sheet.removeItem(self.sheet.findText(name))
        self._loading = False
        self.mark_dirty()
        self.navigator.refresh()
        self._changed_graphs()

    def show_gallery(self):
        if self.book:
            self._go_view(3)

    def show_table(self, sheet):
        self.open_sheet(sheet)
        self._go_view(1)

    def draft_changed(self):
        """True if the preview on screen holds changes of the user (made now, or remembered from before)."""
        if not (self.draft and self.df is not None):
            return False
        if self._preview_restored:
            return True
        return self._draft_base is not None and self.full_state() != self._draft_base

    def leave_draft(self):
        """Before going elsewhere: the sheet keeps its preview (see _store_current), so nothing is lost."""
        self._store_current()
        return True

    def reset_preview(self):
        """Throw away the changes of the preview on screen: start again from the latest graph or a guess."""
        if not self.draft or self.df is None:
            return
        self.previews.pop(self.current_sheet, None)
        self.mark_dirty()
        self._enter_draft()
        self._changed_graphs()
        self.schedule()
        self.statusBar().showMessage("Preview reset.", 3000)

    def keep_draft(self):
        """The draft on screen becomes a graph of the project."""
        if not self.draft or self.df is None:
            return None
        g = self._add_graph(self.current_sheet, self.full_state())
        self.graphs[self.current_sheet]["current"] = len(self.graphs[self.current_sheet]["graphs"]) - 1
        self.previews.pop(self.current_sheet, None)        # kept: the next preview starts from this graph
        self.draft, self._draft_base, self._preview_restored = False, None, False
        self._changed_graphs()
        self.statusBar().showMessage(f"Graph '{g['name']}' added to the project.", 4000)
        return g

    def new_graph(self, sheet=None, duplicate=False, state=None, name=None):
        """A new graph of ``sheet`` (default: the current one), shown at once."""
        if sheet is not None and sheet != self.current_sheet:
            self.open_sheet(sheet)
        if self.df is None:
            return None
        if not duplicate and state is None and not self.leave_draft():
            return None
        self._go_view(0)
        self._store_current()
        cur = self.current_graph()
        if state is None:
            state = copy.deepcopy(self.full_state()) if duplicate else self._fresh_state(clean=True)
        if duplicate and cur is not None and name is None:
            name = None if cur.get("auto") else self._unique(cur["name"] + " copy")
        g = self._add_graph(self.current_sheet, state, name, after=cur["id"] if cur else None)
        e = self.graphs[self.current_sheet]
        e["current"] = e["graphs"].index(g)
        self.draft, self._draft_base = False, None
        self.apply_state(g["state"])
        self._changed_graphs()
        self.schedule()
        self.statusBar().showMessage(f"New graph '{g['name']}'.", 4000)
        return g

    def _unique(self, name):
        taken = {g["name"] for g in (self._entry() or {"graphs": []})["graphs"]}
        out, n = name, 1
        while out in taken:
            n += 1
            out = f"{name} {n}"
        return out

    def duplicate_graph(self, gid=None):
        if gid is not None:
            self.open_graph(gid)
        return self.new_graph(duplicate=True)

    def rename_graph(self, gid=None):
        from PySide6.QtWidgets import QInputDialog
        g = self.find_graph(gid)[1] if gid else self.current_graph()
        if g is None:
            return
        name, ok = QInputDialog.getText(self, "Rename graph", "Name:", text=g["name"])
        if ok and name.strip():
            g["name"] = name.strip()
            g.pop("auto", None)
            self.mark_dirty()
            self._changed_graphs()

    def delete_graph(self, gid=None):
        gid = gid or (self.current_graph() or {}).get("id")
        if gid:
            self.mark_dirty()
        sheet, g = self.find_graph(gid) if gid else (None, None)
        if g is None:
            return
        used = self.figure_page.panels_using(g["id"])
        msg = f"Delete the graph '{g['name']}'?"
        if used:
            msg += (f"\n\nIt is used in {used} figure panel{'s' if used > 1 else ''}; they keep its last look "
                    "but no longer follow changes.")
        if QMessageBox.question(self, "Delete graph", msg) != QMessageBox.Yes:
            return
        showing = self.current_graph() is g
        self.figure_page.unlink(g["id"])
        e = self.graphs[sheet]
        i = e["graphs"].index(g)
        del e["graphs"][i]
        self.graph_order = [x for x in self.graph_order if x != g["id"]]
        if e["current"] >= i:
            e["current"] = max(0, e["current"] - 1)
        if showing:
            if e["graphs"]:
                self.apply_state(e["graphs"][e["current"]]["state"])
            else:                                 # the sheet's last graph: show a draft again
                self.draft, self._draft_base, self._preview_restored = True, None, False
                self._update_draft_label()
            self.schedule()
        self._changed_graphs()

    def move_graph(self, gid, target, after=False):
        """Reorder the graph list (drag in the navigator); target None = to the end."""
        self.all_graphs()
        if gid not in self.graph_order or gid == target:
            return
        self.mark_dirty()
        self.graph_order.remove(gid)
        if target in self.graph_order:
            pos = self.graph_order.index(target) + (1 if after else 0)
        else:
            pos = len(self.graph_order)
        self.graph_order.insert(pos, gid)
        self.navigator.refresh()

    def add_graph_to_figure(self, gid, index):
        """Add a graph as a panel of figure ``index`` (None: a new figure), then show the figure."""
        fp = self.figure_page
        if index is None:
            fp.new_layout()
            index = len(fp.layouts) - 1
        fp.index = index
        fp._fill()
        fp.add_graph(gid)
        self.open_figure(index)

    def same_graph_for(self, gid, sheet):
        """The same graph (all settings) for another sheet: columns matched by name, else by position."""
        src_sheet, g = self.find_graph(gid)
        if g is None or sheet not in self.book:
            return None
        old, new = self.book[src_sheet], self.book[sheet]
        old_cols, new_cols = [str(c) for c in old.columns], [str(c) for c in new.columns]

        def match(name, numeric=False):
            if name in (None, "", "(none)"):
                return name
            if name in new_cols:
                return name
            if name in old_cols and old_cols.index(name) < len(new_cols):
                return new_cols[old_cols.index(name)]
            return "(none)"
        st_ = copy.deepcopy(g["state"])
        c = st_.setdefault("columns", {})
        for k in ("x", "group", "replicate", "error"):
            if k in c:
                c[k] = match(c[k])
        c["y"] = [m for m in (match(y) for y in c.get("y", [])) if m not in (None, "", "(none)")]
        c["errors"] = {}
        st_.setdefault("graph", {})["categories"] = {}      # category names belong to the old data
        for k in ("control", "pairs"):
            st_.get("stats", {}).pop(k, None)
        st_.get("process", {}).pop("reference", None)
        self.open_sheet(sheet)
        out = self.new_graph(state=st_, name=None if g.get("auto") else self._unique(f"{g['name']} ({sheet})"))
        self.statusBar().showMessage(f"Made '{g['name']}' for {sheet}: check the columns in Format › Data.", 6000)
        return out

    def _view_toggled(self, index, on):
        if on and self.tabs.currentIndex() != index:
            self._go_view(index)
        elif not on and self.tabs.currentIndex() == index:
            b = self.view_buttons[index]                 # the active view stays checked
            b.blockSignals(True)
            b.setChecked(True)
            b.blockSignals(False)

    def _go_view(self, index):
        """0 graph, 1 data table, 2 figure, 3 gallery of all graphs."""
        if index != 2:
            self.edit_banner.setVisible(self.edit_banner.isVisible() and index == 0)
        was_plates = self.tabs.currentIndex() in (4, 5)
        self.tabs.setCurrentIndex(index)
        # the Plates and qPCR tabs need the width: the Format and Results panels make no sense there
        if index in (4, 5) and not was_plates:
            self._docks_before = {d: d.isVisible() for d in (self.format_dock, self.results_dock)}
            for d in self._docks_before:
                d.hide()
        elif index not in (4, 5) and was_plates:
            for d, vis in getattr(self, "_docks_before", {}).items():
                d.setVisible(vis)
        for i, b in self.view_buttons.items():
            b.setChecked(i == index)
        self.copy_table_btn.setVisible(index == 1)
        self.view_bar.setVisible(index in (4, 5) or (index != 2 and self.df is not None))
        if index == 3:
            self._store_current()
            self.gallery.refresh()
        self._update_crumb()
        self.navigator.show_current()

    def _update_crumb(self):
        if self.df is None and self.tabs.currentWidget() not in (self.plates_page, self.qpcr_page):
            self.crumb.setText("")
            return
        import html
        if self.tabs.currentWidget() is self.plates_page:
            self.crumb.setText("Project  ›  <b>Plates</b>  ·  plate layout and analysis; the data sheet it makes "
                               "is linked")
            return
        if self.tabs.currentWidget() is self.qpcr_page:
            self.crumb.setText("Project  ›  <b>qPCR</b>  ·  runs, their layout and relative expression; the data "
                               "sheet it makes is linked")
            return
        if self.tabs.currentWidget() is self.gallery:
            n = len(self.graph_order)
            self.crumb.setText(f"Project  ›  <b>All graphs</b> ({n})  ·  click one to edit it")
            return
        g = self.current_graph()
        name = html.escape(g["name"]) if g else "<i>preview</i>"
        self.crumb.setText(f"{html.escape(str(self.current_sheet))}  ›  <b>{name}</b>")

    def _enter_draft(self):
        """Show the preview of the current sheet: a copy of its latest graph (like Duplicate, but not in the
        list until kept), or a first guess. Its changes never touch the graphs already kept."""
        e = self._entry()
        self.draft, self._draft_base = True, None
        saved = self.previews.get(self.current_sheet)
        self._preview_restored = saved is not None
        if saved is not None:
            self.apply_state(copy.deepcopy(saved))
        elif e and e["graphs"]:
            self.apply_state(copy.deepcopy(e["graphs"][e["current"]]["state"]))
        else:
            self._fresh_state()
        self._update_draft_label()

    def _update_draft_label(self):
        import html
        e = self._entry()
        src = e["graphs"][e["current"]]["name"] if e and e["graphs"] else None
        start = (f"a copy of <b>{html.escape(src)}</b>" if src else "a first guess from the data"
                 + (f" ({html.escape(self.tests_guess)})" if getattr(self, "tests_guess", "") else ""))
        if self._preview_restored:
            start = "your changes from before"
        self.draft_label.setText(f"<b>Preview of this sheet</b>, with {start}. It never changes your graphs; "
                                 "<b>Keep as graph</b> adds it as a new one.")
        self.reset_btn.setVisible(self._preview_restored or self.draft_changed())

    def _sheet_changed(self, name):
        if self._loading or name not in self.book:
            return
        self._store_current()
        self.current_sheet = name
        self.df = self.data(name)
        self.table_model.set_frame(self.book[name], self.excluded.get(name, ()))
        self.table_model.formulas = dict(self.formulas.get(name) or {})
        self.table.resizeColumnsToContents()
        e = self.graphs.get(name)
        show_graph, self._show_graph = self._show_graph, False
        if show_graph and e and e["graphs"]:
            self.draft = False
            self.apply_state(e["graphs"][e["current"]]["state"])
        else:
            self._enter_draft()
        self._changed_graphs()
        self.view_bar.setVisible(self.tabs.currentIndex() != 2)
        if not self.draft:          # a draft's message says what was guessed
            self.statusBar().showMessage(f"{name}: {len(self.df)} rows × {len(self.df.columns)} columns")
        self.schedule()


    def _replicate_changed(self, name):
        """A replicate column cannot also be the group: picking it switches the group off."""
        if name != "(none)" and self.group_col.currentText() == name:
            self.group_col.setCurrentText("(none)")
        self.schedule()

    def _guess_columns(self):
        """A first choice of graph type and columns from the layout of the sheet (see guess.py)."""
        from .. import guess as guess_lib
        df = self.df
        cols = [str(c) for c in df.columns]
        numeric = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])]
        g = guess_lib.guess(df)
        name = lambda c: str(c) if c is not None else "(none)"   # noqa: E731
        self._loading = True
        self.x_col.clear()
        self.x_col.addItems(cols)
        self.x_col.setCurrentText(name(g["x"]) if g["x"] is not None else (cols[0] if cols else ""))
        self.group_col.clear()
        self.group_col.addItems(["(none)"] + cols)
        self.group_col.setCurrentText(name(g["group"]))
        self.rep_col.clear()
        self.rep_col.addItems(["(none)"] + cols)
        self.rep_col.setCurrentText(name(g["replicate"]))
        self.err_col.clear()
        self.err_col.addItems(["(none)"] + [str(c) for c in numeric])
        self.err_col.setCurrentText(name(g.get("error")))
        self.y_cols.clear()
        for c in numeric:   # only numeric columns can be plotted as values
            item = QListWidgetItem(str(c))
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(Qt.Checked if c in g["y"] else Qt.Unchecked)
            self.y_cols.addItem(item)
        kind, chosen = g["kind"], getattr(self, "_kind_by_user", None)
        if kind == "Bar" and chosen in plotting.CATEGORICAL and not g.get("error"):
            kind = chosen                   # box, violin or scatter dot picked by hand stays (not a guess)
        self.kind.setCurrentText(kind)
        if g["heat_mode"]:
            self.graph_panel.heat_mode.setCurrentText(g["heat_mode"])
        if kind in ("XY", "XY two Y axes"):
            self.log_x.setChecked(bool(g.get("log_x")))
        self.graph_panel._y2_wanted = [str(c) for c in g["y2"]]
        self._loading = False
        self._update_visibility()
        self.statusBar().showMessage(f"{self.current_sheet}: drawn as {kind.lower()} ({g['why']}). "
                                     + (g.get("tip") or "Change the type in Format › Graph if it is not right."),
                                     12000)
        self.tests_guess = ""
        self.guess_tip = g.get("tip", "")
        self.guess_design = g.get("design", "")

    # --------------------------------------------------------------- render
    def schedule(self, *_):
        if not self._loading:
            self.timer.start()

    def spec(self):
        return state_lib.spec_from_state(self.full_state(), self.df)

    def render(self):
        if self.df is None:
            return
        spec = self.spec()
        self._update_groups(spec)     # controls and groups first: they may complete the settings
        spec = self.spec()
        try:
            self.last_result = plotting.render(self.df, spec, self.fig, self.models)
            note = self._excluded_note(spec)
            if note:
                self.last_result.notes.insert(0, note)
            self.error_box.hide()
        except Exception as e:
            self.last_result = None
            self.fig.clear()
            self.error_label.setText(f"Cannot draw this graph: {e}")
            self.error_box.show()
        self._apply_zoom()
        self._show_results(spec)
        self._push_history()
        res = self.last_result.stats if self.last_result is not None else None
        self.stats_panel.set_situation(self._stats_situation(spec, res))
        if (res is not None and res.family_question and not self.stats_panel.family_asked and not self.draft
                and self.ask_questions and self.isVisible() and not getattr(self, "_asking_family", False)):
            self._asking_family = True
            QTimer.singleShot(0, self._ask_family)
        if self.last_result is not None:
            names = self.last_result.groups
            self.graph_panel.swatches.grouped = self.last_result.grouped
            self.graph_panel.swatches.set_groups(names, plotting.group_colors(spec, names,
                                                                               self.last_result.grouped))

    def _ask_family(self):
        """Grouped data with 3+ groups per category: which comparisons form one family?"""
        try:
            sp = self.stats_panel
            if sp.family_asked:
                return
            sp.family_asked = True
            box = QMessageBox(QMessageBox.Question, "Multiple comparisons", "How should the comparisons be "
                              "corrected for testing many at once?", parent=self)
            box.setInformativeText(
                "Each category has three or more groups, so a separate ANOVA with post-hoc tests runs in each "
                "category.\n\n"
                "• Each category on its own (current): corrected within each category only. Fits when every "
                "category answers its own question (e.g. gene A and gene B, day 3 and day 7), as Prism "
                "recommends.\n"
                "• One family for the graph: corrected within each category and then across the categories. "
                "Strictest; fits when any single hit is the claim (\"it works in at least one\").\n"
                "• False discovery rate: corrected within each category, then Benjamini-Hochberg q-values over "
                "all comparisons. Fits a screen whose result is a list of hits (\"these 3 of 20 genes\").\n"
                "• Two-way ANOVA: one model for all categories and groups, with the interaction, as GraphPad "
                "Prism does for grouped data. Assumes equal variances.\n\n"
                "You can change this later under Format › Statistics › Grouped data.")
            keep = box.addButton("Each category on its own", QMessageBox.AcceptRole)
            one = box.addButton("One family for the graph", QMessageBox.ActionRole)
            fdr = box.addButton("False discovery rate", QMessageBox.ActionRole)
            two = box.addButton("Two-way ANOVA", QMessageBox.ActionRole)
            box.setDefaultButton(keep)
            box.exec()
            choice = {one: st.GROUPED_SEPARATE_HOLM, fdr: st.GROUPED_SEPARATE_FDR,
                      two: st.GROUPED_TWO_WAY}.get(box.clickedButton())
            self.mark_dirty()
            if choice:
                sp.apply({"grouped_analysis": choice})
        finally:
            self._asking_family = False

    def _apply_zoom(self, *_):
        if self.df is None or not self.fig.axes:
            self.canvas.clear()
            return
        z = float(self.zoom.currentText().rstrip("%")) / 100
        ratio = self.devicePixelRatioF()
        buf = io.BytesIO()
        self.fig.savefig(buf, format="png", dpi=96 * z * ratio, facecolor="white")
        pix = QPixmap()
        pix.loadFromData(buf.getvalue(), "PNG")
        pix.setDevicePixelRatio(ratio)
        self.canvas.setPixmap(pix)
        self.canvas.setFixedSize(pix.size() / ratio)
        sw = self.graph_panel.swatches
        self.canvas.set_figure(self.fig if self.last_result is not None else None,
                               categorical=self.kind.currentText() in plotting.CATEGORICAL,
                               groups=dict(zip(sw.names, sw.colors)) if sw.grouped else {})

    # ------------------------------------------------- click on the graph
    def _show_section(self, section, focus=None):
        """Bring a Format section into view: its tab, unfolded, scrolled to and briefly highlighted."""
        from PySide6.QtWidgets import QScrollArea as _SA
        if not self.format_dock.isVisible():
            self.format_dock.show()
        for i in range(self.format_tabs.count()):
            page = self.format_tabs.widget(i)
            if page is section or page.isAncestorOf(section):
                self.format_tabs.setCurrentIndex(i)
                break
        if hasattr(section, "setChecked") and section.isCheckable():
            section.setChecked(True)
        area = section.parent()
        while area is not None and not isinstance(area, _SA):
            area = area.parent()
        if area is not None:
            QTimer.singleShot(0, lambda: area.ensureWidgetVisible(focus or section, 0, 40))
        section.setProperty("flash", True)
        section.style().unpolish(section)
        section.style().polish(section)

        def unflash():
            section.setProperty("flash", False)
            section.style().unpolish(section)
            section.style().polish(section)
        QTimer.singleShot(900, unflash)
        if focus is not None:
            focus.setFocus(Qt.MouseFocusReason)
            if hasattr(focus, "selectAll"):
                focus.selectAll()

    def _edit_target(self, t):
        """A click on the graph: open the settings of what was clicked."""
        gp, kind = self.graph_panel, t.get("kind")
        label_box = gp.title.parent()
        while label_box is not None and not isinstance(label_box, Section):
            label_box = label_box.parent()
        sections = {
            "title": (label_box, gp.title), "x_label": (label_box, gp.x_label), "y_label": (label_box, gp.y_label),
            "y2_label": (gp.y2_box, gp.y2_label), "x_axis": (gp.x_axis_box, None),
            "categories": (gp.cat_box, None), "y_axis": (gp.y_axis_box, None), "y2_axis": (gp.y2_box, None),
            "legend": (gp.legend_box, gp.legend), "band": (gp.band_box, None), "colorbar": (gp.heat_box, None),
            "plot": (gp.size_box, None),
        }
        if kind and kind.startswith("mark_"):           # a mark's line: its row in the Marks dialog
            _, axis, row = kind.split("_")
            self._show_section(gp.y_axis_box if axis == "y" else gp.x_axis_box)
            QTimer.singleShot(0, lambda: (gp.y_marks if axis == "y" else gp.x_marks).edit(int(row)))
        elif kind == "stats":
            self._show_section(self.stats_page)
        elif kind == "fit":
            self._show_section(self.fit_page)
        elif kind == "data":
            if t.get("group"):
                self._show_section(gp.colours_box)
                gp.swatches.pick(t["group"])
            else:
                self._show_section(gp.detail_box)
        elif kind in sections:
            box, focus = sections[kind]
            if box is not None:
                self._show_section(box, focus)

    def _legend_moved(self, pos):
        gp = self.graph_panel
        gp.legend_pos = list(pos)
        gp.legend.blockSignals(True)
        gp.legend.setCurrentText(plotting.LEGEND_DRAGGED)
        gp.legend.blockSignals(False)
        self.statusBar().showMessage("Legend moved. Choose a position in Style › Legend to put it back.", 5000)
        self.render()

    def _show_results(self, spec):
        r = self.last_result
        if r is None:
            self.results.set_results()
            return
        message = ""
        stats_text = ""
        if r.analysis:
            stats_text = r.analysis
        elif spec.kind not in plotting.CATEGORICAL:
            message = "Statistics are available for Bar, Box, Violin and Scatter dot graphs."
        elif r.stats is not None:
            stats_text = r.stats.report()
        else:
            message = "Statistics are switched off (Format › Statistics)."
        self.results.set_results(stats=r.stats, stats_text=stats_text,
                                 fit=r.fit_report, fit_text=r.fit_text if r.fit_report is not None else "",
                                 notes=r.notes, message=message,
                                 level=fitting.parse_level(self.fit_panel.level.currentText()),
                                 summary=getattr(r.analysis, "summary", None),
                                 hints=self._plate_hints(spec, r) + list(advice.hints(r.stats, r.rerun,
                                                                                      self._design(spec)))
                                 if r.stats is not None else (),
                                 methods_text=self._methods_draft(spec, r))

    def _plate_hints(self, spec, r):
        """A sheet made from a plate without replicate numbers: its wells are technical replicates of one
        plate, not independent experiments; a test that counts them as n gives p-values far too small."""
        sheets = {a.get("sheet") for a in getattr(self.plates_page, "analyses", {}).values()}
        res = r.stats
        if (self.current_sheet not in sheets or spec.replicate or res is None or res.error
                or not res.descriptives):
            return []
        fams = advice.families(res)
        if not fams or max(max(f.n) for f in fams) < 2:
            return []
        df = self.book.get(self.current_sheet)
        one = df is not None and "Replicate" in df.columns and df["Replicate"].dropna().nunique() == 1
        if df is not None and "Replicate" in df.columns and not one:
            return []           # experiments numbered: each row is one (averaged) or advice offers the column
        what = ("all wells have the same replicate number: one experiment" if one else
                "no replicate number marks independent experiments")
        return [advice.Hint(f"These values are wells of one plate (technical replicates), and {what}. The test "
                            "counts every well (or every sample) as n, so its p-values only say that these wells "
                            "differ, not that the effect repeats: far too small for a conclusion about the "
                            "experiment. Give each independent experiment (its own day, culture or transfection) "
                            "its replicate number in the plate layout (Plates › Layout › Replicate); then n is the "
                            "number of experiments.", "warning")]

    def _methods_draft(self, spec, r):
        from .. import methods
        try:
            return methods.draft(spec, r)
        except Exception:         # noqa: BLE001  a draft must never stop the graph from showing
            import traceback
            traceback.print_exc()
            return ""

    def _comparison_selected(self, index):
        if self.tabs.currentIndex() != 0:
            return
        shown = self.canvas.mark_comparison(index if index >= 0 else None)
        if index >= 0 and not shown:
            self.statusBar().showMessage("This comparison is not drawn on the graph (Format › Statistics › "
                                         "show ns, or the brackets are switched off).", 5000)

    @property
    def stats_text(self):           # the plain-text reports (scripts and tests read them)
        return _Plain(self.results.texts["stats"])

    @property
    def fit_text(self):
        return _Plain(self.results.texts["fit"])

    COLUMN_NAMES = {   # Data panel field names per graph type
        "Contingency": ("Condition (X)", "Count column", "Outcome"),
        "Survival": ("Time (X)", "Event (1 / 0)", "Group by"),
        "Estimation": ("Categories (X)", "Values (Y)", "Group by"),
    }

    def _update_visibility(self, *_):
        kind = self.kind.currentText()
        names = self.COLUMN_NAMES.get(kind, ("X / categories", "Values (Y)", "Group by"))
        for w, text in zip((self.x_col, self.y_cols, self.group_col), names):
            lab = self.columns_form.labelForField(w)
            if lab is not None:
                lab.setText(text)
        self.columns_form.setRowVisible(self.group_col, kind != "Estimation")
        self.columns_form.setRowVisible(self.rep_col, kind not in ("Contingency", "Survival"))
        self.columns_form.setRowVisible(self.err_row, kind in ("XY", "Bar"))
        ys = sum(self.y_cols.item(i).checkState() == Qt.Checked for i in range(self.y_cols.count()))
        self.err_each.setVisible(kind == "XY" and ys > 1)   # its row is hidden for other graph types
        self.err_col.setEnabled(ys <= 1)
        stats_why = "" if kind in plotting.CATEGORICAL else {
            "XY": "Statistics compare groups of values: use a bar, box, violin or scatter dot graph. For XY "
                  "data, the <b>Curve fit</b> tab fits models and, for straight lines, tests the slope, "
                  "the correlation and whether lines differ.",
            "XY two Y axes": "Statistics compare groups of values: use a bar, box, violin or scatter dot graph.",
            "Histogram": "A histogram reports normality tests for each group in <b>Results</b>.",
            "Heatmap": "A correlation heatmap reports the correlations and their p values in "
                       "<b>Results</b>.",
        }.get(kind, f"{kind} graphs have their own tests: set them in <b>Format › Graph › {kind}</b>; the "
                    "results are in <b>Results</b>.")
        fit_why = "" if kind == "XY" else (
            "Curve fitting works on XY graphs with one Y axis: choose <b>Format › Graph › Type › XY</b>."
            if kind == "XY two Y axes" else
            "Curve fitting (dose-response, binding, kinetics, straight lines …) works on XY graphs: choose "
            "<b>Format › Graph › Type › XY</b>.")
        for page, panel, why in ((self.stats_page, self.stats_panel, stats_why),
                                 (self.fit_page, self.fit_panel, fit_why)):
            page.note.setText(why)
            page.note.setVisible(bool(why))
            panel.setEnabled(not why)

    def _assign_error_columns(self):
        from PySide6.QtWidgets import QDialog, QDialogButtonBox, QFormLayout
        ys = [self.y_cols.item(i).text() for i in range(self.y_cols.count())
              if self.y_cols.item(i).checkState() == Qt.Checked]
        numeric = [str(c) for c in self.df.columns if pd.api.types.is_numeric_dtype(self.df[c])]
        dlg = QDialog(self)
        dlg.setWindowTitle("Error column of each Y column")
        form = QFormLayout(dlg)
        form.addRow(QLabel("The SD or SEM of each point, e.g. from another program.", wordWrap=True))
        boxes = {}
        for y in ys:
            cb = _combo(["(none)"] + [n for n in numeric if n != y])
            cb.setCurrentText(self.error_cols.get(y, "(none)"))
            boxes[y] = cb
            form.addRow(y, cb)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        form.addRow(bb)
        if dlg.exec() == QDialog.Accepted:
            self.error_cols = {y: cb.currentText() for y, cb in boxes.items() if cb.currentText() != "(none)"}
            self.schedule()

    def _update_groups(self, spec):
        """Tell the statistics and normalise panels which groups / controls exist."""
        if spec.kind in plotting.OWN_DATA:      # categories straight from the columns (text outcomes too)
            from ..core import stats as st
            df = self.df
            xs = st._level_order(df[spec.x].dropna()) if spec.kind != "Survival" and spec.x in df.columns else []
            gs = st._level_order(df[spec.group].dropna()) if spec.group and spec.group in df.columns and \
                spec.kind != "Estimation" else []
            self.graph_panel.set_categories(xs, gs)
            return
        try:
            data, x, value, hue = plotting.long_data(self.df, spec)
            if spec.kind == "XY two Y axes":
                self.graph_panel.set_y2_series(plotting.dual_series(data, hue))
            if spec.kind not in plotting.CATEGORICAL:
                # no category axis; the groups (series) can be hidden, renamed and ordered.  This also
                # replaces the lists of the sheet shown before, so they are not saved with this graph.
                from ..core import stats as st
                groups = st._level_order(data[hue]) if hue and spec.kind != "Heatmap" else []
                self.graph_panel.set_categories([], groups)
            if spec.kind in plotting.CATEGORICAL:
                from ..core import stats as st
                self.graph_panel.set_categories(st._level_order(data[x]),
                                                st._level_order(data[hue]) if hue else [])
                v = pd.to_numeric(data[value], errors="coerce")
                self.graph_panel.set_category_values(
                    v.groupby(data[x].astype(str)).mean().to_dict(),
                    v.groupby(data[hue].astype(str)).mean().to_dict() if hue else {})
            self.process_panel.set_references(transform.reference_options(data, x, hue),
                                              bool(spec.replicate))
        except Exception:
            pass
        if spec.kind not in plotting.CATEGORICAL:
            return
        try:
            data, x, value, hue = plotting.long_data(self.df, spec)
            self.stats_panel.set_groups(st._level_order(data[hue]) if hue else st._level_order(data[x]))
        except Exception:
            pass

    def _stats_situation(self, spec, res):
        """What the statistics panel should offer for the groups shown (see StatsPanel.set_situation)."""
        if res is None or spec.kind not in plotting.CATEGORICAL or not spec.stats:
            return None
        grouped = res.structure == "grouped"
        per_cat = {}
        for d in res.descriptives:
            if getattr(d, "n", 0):
                per_cat.setdefault(d.category if grouped else None, set()).add(str(d.group))
        sizes = {len(g) for g in per_cat.values()}
        n_cat = len(per_cat)
        if not sizes:
            why = f"<b>No test:</b> {html.escape(res.error)}" if res.error else ""
            return {"grouped": grouped, "sizes": set(), "n_cat": 0, "runs": why}
        lo, hi = min(sizes), max(sizes)
        what = f"{lo} groups" if lo == hi else f"{lo}–{hi} groups"
        if grouped:
            what += f" in each of {n_cat} categories" if n_cat > 1 else " in 1 category"
        if res.error or not res.has_results:
            runs = f"<b>This data:</b> {html.escape(what)}: no test ({html.escape(res.error or 'nothing to compare')})"
        else:
            adj = [a for a in dict.fromkeys(c.adjustment for c in res.comparisons)
                   if a and a != "none" and not any(str(a).split()[0] in t for t in res.tests_run)]
            if grouped and n_cat > 1:
                adj = [re.sub(rf"\s*\(m={n_cat}\)$", f" across the {n_cat} categories", a) for a in adj]
            tests = list(dict.fromkeys(t.split(" – ")[0] for t in res.tests_run))   # two-way: one entry
            chain = " → ".join(tests) + (f"; adjusted: {', '.join(adj)}" if adj else "")
            runs = f"<b>This data:</b> {html.escape(what)} → {html.escape(chain)}"
        return {"grouped": grouped, "sizes": sizes, "n_cat": n_cat, "runs": runs}

    def estimate_starts(self):
        """Fill the start values from the data (first group, or all data)."""
        spec = self.spec()
        model_name = self.fit_panel.model.currentText()
        model = self.models.get(model_name)
        if self.df is None or model is None:
            return
        try:
            data, x, value, hue = plotting.long_data(self.df, spec)
            d = data.copy()
            d[x] = pd.to_numeric(d[x], errors="coerce")
            d = d.dropna(subset=[x, value])
            if hue:
                d = d[d[hue] == st._level_order(d[hue])[0]]
            names = [p[0] for p in model["parameters"]]
            state = self.fit_panel.param_state()
            current = [state[n]["start"] if state[n]["start"] is not None else float(p[1])
                       for n, p in zip(names, model["parameters"])]
            fixed = [state[n]["fixed"] for n in names]
            func = fitting.build_model_function(model["formula"], names)
            values, source = fitting.estimate_initial_values(model_name, names, d[x].to_numpy(float),
                                                             d[value].to_numpy(float), current, func, fixed)
            self.fit_panel.set_starts(values)
            self.statusBar().showMessage("Start values estimated from the data"
                                         + (f" (group '{st._level_order(data[hue])[0]}')" if hue else ""), 5000)
        except Exception as e:
            QMessageBox.warning(self, "Estimate start values", str(e))

    def edit_models(self):
        dlg = ModelEditor(self, self.models, self.builtin_models, self.fit_panel.model.currentText())
        dlg.exec()
        if dlg.changed:
            self.models, self.builtin_models = model_lib.load_all()
            self.fit_panel.set_models(self.models)

    def _show_welcome(self, on):
        self.graph_stack.setCurrentIndex(0 if on else 1)
        for a in (self.act_export, self.act_copy, self.act_save, self.act_save_as):
            a.setEnabled(not on)

    # ----------------------------------------------------- state / projects
    def full_state(self):
        ys = [self.y_cols.item(i).text() for i in range(self.y_cols.count())
              if self.y_cols.item(i).checkState() == Qt.Checked]
        return {"columns": {"x": self.x_col.currentText(), "y": ys, "group": self.group_col.currentText(),
                            "replicate": self.rep_col.currentText(), "error": self.err_col.currentText(),
                            "errors": dict(self.error_cols)},
                "graph": self.graph_panel.state(), "stats": self.stats_panel.state(),
                "fit": self.fit_panel.state(), "process": self.process_panel.state()}

    def apply_state(self, state):
        self._loading = True
        try:
            cols = [str(c) for c in self.df.columns]
            numeric = [str(c) for c in self.df.columns if pd.api.types.is_numeric_dtype(self.df[c])]
            c = state.get("columns", {})
            self.x_col.clear()
            self.x_col.addItems(cols)
            self.x_col.setCurrentText(c.get("x", cols[0] if cols else ""))
            self.group_col.clear()
            self.group_col.addItems(["(none)"] + cols)
            self.group_col.setCurrentText(c.get("group", "(none)"))
            self.rep_col.clear()
            self.rep_col.addItems(["(none)"] + cols)
            self.rep_col.setCurrentText(c.get("replicate", "(none)"))
            self.err_col.clear()
            self.err_col.addItems(["(none)"] + numeric)
            self.err_col.setCurrentText(c.get("error", "(none)"))
            self.error_cols = dict(c.get("errors") or {})
            self.y_cols.clear()
            for name in numeric:
                item = QListWidgetItem(name)
                item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
                item.setCheckState(Qt.Checked if name in c.get("y", []) else Qt.Unchecked)
                self.y_cols.addItem(item)
            # missing settings (older projects) take their default, never the previous graph's value
            graph = settings_lib.defaults()
            graph.update(state.get("graph", {}))
            self.graph_panel.set_state(graph)
            self.stats_panel.set_state(state.get("stats", {}))
            self.fit_panel.set_state(state.get("fit", {}))
            self.process_panel.set_state(state.get("process", {}))
        finally:
            self._loading = False
        self._update_visibility()

    def _start_dir(self):
        """Folder for file dialogs: the open file's folder, but never ExPlot's example data folder."""
        if self.file_path and not in_examples(self.file_path):
            return os.path.dirname(self.file_path)
        docs = Path.home() / "Documents"
        return str(docs if docs.is_dir() else Path.home())

    def save_project(self, ask=False):
        """Save the project; True when it was saved."""
        if self.df is None:
            return False
        self.leave_draft()                # the preview on screen is saved with the project
        path = self.project_path
        if path and in_examples(path):
            path = None
        while ask or not path:
            name = Path(self.file_path).with_suffix(project.SUFFIX).name if self.file_path else "graph.explot"
            path, _ = QFileDialog.getSaveFileName(self, "Save project", str(Path(self._start_dir()) / name),
                                                  "ExPlot project (*.explot)")
            if not path:
                return False
            if not path.lower().endswith(project.SUFFIX):
                path += project.SUFFIX
            if not in_examples(path):
                break
            QMessageBox.information(self, "Save project", "This is ExPlot's folder of example data: choose "
                                    "another folder, e.g. Documents. The example data stay as they are.")
            path, ask = None, True
        self._store_current()
        try:
            source = os.path.basename(self.file_path) if self.file_path and self.file_path != path else ""
            project.save(path, self.book, self.project_state(), source)
        except Exception as e:
            QMessageBox.critical(self, "Save failed", str(e))
            return False
        self.project_path = self.file_path = path
        self._dirty = False
        self._discard_autosave()
        self.file_label.setText(os.path.basename(path))
        self._add_recent(path)
        self._update_title()
        self.statusBar().showMessage(f"Saved {path}", 5000)
        return True

    def project_state(self):
        """Everything of the project except the data, as saved in the project file."""
        self._store_current()
        self.all_graphs()
        state = {"current": self.current_sheet, "sheets": self.graphs, "order": self.graph_order,
                 "layouts": self.figure_page.state(), "previews": self.previews,
                 "plates": self.plates_page.state(), "qpcr": self.qpcr_page.state(),
                 "excluded": {k: sorted([r, c] for r, c in v) for k, v in self.excluded.items()
                              if v and k in self.book},
                 "formulas": {k: dict(v) for k, v in self.formulas.items() if v and k in self.book}}
        state["library"] = self._used_library(state)
        return state

    def _used_library(self, state):
        """Your own fit models, palettes and colours that this project uses, saved with it so it opens the
        same on another computer (they live in ExPlot's settings folder, not in the project otherwise)."""
        from .. import palettes as pal_lib
        names = set()

        def walk(v):
            if isinstance(v, dict):
                for k, x in v.items():
                    walk(x)
            elif isinstance(v, list):
                for x in v:
                    walk(x)
            elif isinstance(v, str):
                names.add(v)

        walk(state)
        user = pal_lib.load_user()
        return {"models": {k: m for k, m in self.models.items() if k in names and k not in self.builtin_models},
                "palettes": {k: p for k, p in user["palettes"].items() if k in names},
                "colors": {k: c for k, c in user["colors"].items() if k in names}}

    def _adopt_library(self, lib):
        """Add the project's own models, palettes and colours that this computer does not have yet."""
        if not isinstance(lib, dict):
            return
        from .. import palettes as pal_lib
        added = []
        models = {k: m for k, m in (lib.get("models") or {}).items()
                  if k not in self.models and isinstance(m, dict) and model_lib.validate(m) == ""}
        if models:
            mine = model_lib.load_user_models()
            mine.update(models)
            model_lib.save_user_models(mine)
            self.models, self.builtin_models = model_lib.load_all()
            self.fit_panel.set_models(self.models)
            added += [f"model '{k}'" for k in models]
        user = pal_lib.load_user()
        changed = False
        for key, have in (("palettes", pal_lib.palettes()), ("colors", pal_lib.colors())):
            for k, v in (lib.get(key) or {}).items():
                if k not in have:
                    user[key][k] = v
                    changed = True
                    added.append(f"{key[:-1]} '{k}'")
        if changed:
            pal_lib.save_user(user)
            self.graph_panel.reload_colours()
        if added:
            self.statusBar().showMessage("Added from the project to your library: " + ", ".join(added), 10000)

    # ------------------------------------------------- unsaved changes, autosave
    def mark_dirty(self, *_):
        if self._loading or not self.book:
            return
        self._changes += 1
        if not self._dirty:
            self._dirty = True
            self.setWindowModified(True)

    def maybe_save(self):
        """Before the project is closed: save, don't save, or stay (False)."""
        if not self.book and (self.plates_page.plates or self.qpcr_page.runs) and not getattr(
                self, "_keep_plates", False):
            box = QMessageBox(QMessageBox.Warning, "Plates not saved",
                              "Plates, qPCR runs and their layouts are saved with a project, which needs a data "
                              "sheet: make one (Create data sheet ›), then save.", parent=self)
            box.addButton("Close anyway", QMessageBox.DestructiveRole)
            stay = box.addButton(QMessageBox.Cancel)
            box.setDefaultButton(stay)
            box.exec()
            return box.clickedButton() is not stay
        if not self._dirty or not self.book:
            return True
        name = os.path.basename(self.project_path or self.file_path or "") or "this project"
        box = QMessageBox(QMessageBox.Warning, "Unsaved changes",
                          f"Do you want to save the changes to {name}?", parent=self)
        box.setInformativeText("Your graphs, previews and figures are lost if you don't save them.")
        save = box.addButton("Save…" if not self.project_path else "Save", QMessageBox.AcceptRole)
        dont = box.addButton("Don't save", QMessageBox.DestructiveRole)
        box.addButton(QMessageBox.Cancel)
        box.setDefaultButton(save)
        box.exec()
        clicked = box.clickedButton()
        if clicked is save:
            return self.save_project()
        if clicked is dont:
            self._discard_autosave()
            return True
        return False

    @staticmethod
    def recovery_dir():
        return model_lib.config_dir() / "recovery"

    def _autosave_path(self):
        return self.recovery_dir() / f"autosave-{os.getpid()}.explot"

    def autosave(self):
        """Write unsaved work to the recovery folder (every minute while there are changes)."""
        if not self._dirty or not self.book or self._changes == self._autosaved or self.df is None:
            return
        import json
        import time
        path = self._autosave_path()
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            project.save(str(path), self.book, copy.deepcopy(self.project_state()),
                         os.path.basename(self.file_path or ""))
            meta = {"pid": os.getpid(), "time": time.time(), "file": self.file_path or "",
                    "project": self.project_path or ""}
            path.with_suffix(".json").write_text(json.dumps(meta), encoding="utf-8")
            self._autosaved = self._changes
        except Exception as e:          # never interrupt the user for a failed backup
            self.statusBar().showMessage(f"Autosave failed: {e}", 5000)

    def _discard_autosave(self):
        p = self._autosave_path()
        for f in (p, p.with_suffix(".json")):
            try:
                f.unlink()
            except OSError:
                pass

    @classmethod
    def orphaned_autosaves(cls):
        """Autosaves left by ExPlot windows that are no longer running: [(project path, meta)]."""
        import json
        out = []
        d = cls.recovery_dir()
        for meta_path in sorted(d.glob("autosave-*.json")) if d.is_dir() else []:
            try:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                pid = int(meta.get("pid", 0))
            except (OSError, ValueError):
                continue
            if pid == os.getpid() or _alive(pid):
                continue
            proj = meta_path.with_suffix(".explot")
            if proj.exists():
                out.append((proj, meta))
        return out

    def offer_recovery(self):
        """At start: unsaved work of a session that ended without closing (crash, power loss)."""
        import time
        for proj, meta in self.orphaned_autosaves():
            name = os.path.basename(meta.get("project") or meta.get("file") or "") or "an unsaved project"
            when = time.strftime("%d %b %Y, %H:%M", time.localtime(meta.get("time", 0)))
            box = QMessageBox(QMessageBox.Question, "Recover unsaved work",
                              f"ExPlot did not close normally. Unsaved work on {name} from {when} "
                              "was kept.", parent=self)
            box.setInformativeText("Open it now? You can then save it where you like.")
            restore = box.addButton("Open recovered work", QMessageBox.AcceptRole)
            discard = box.addButton("Discard it", QMessageBox.DestructiveRole)
            box.addButton("Decide later", QMessageBox.RejectRole)
            box.exec()
            clicked = box.clickedButton()
            if clicked is restore:
                if self.load_file(str(proj)) is not False:
                    self.project_path = meta.get("project") or None
                    self.file_path = meta.get("project") or meta.get("file") or None
                    self.file_label.setText(name + " (recovered)")
                    self._dirty = True
                    self._changes += 1
                    self._update_title()
                    for f in (proj, proj.with_suffix(".json")):
                        f.unlink(missing_ok=True)
                    self.statusBar().showMessage("Recovered work opened: save it to keep it.", 8000)
                return
            if clicked is discard:
                for f in (proj, proj.with_suffix(".json")):
                    f.unlink(missing_ok=True)

    def _update_title(self):
        name = os.path.basename(getattr(self, "project_path", None) or getattr(self, "file_path", None) or "") \
            or ("Untitled" if getattr(self, "book", None) else "")
        star = "*" if self._dirty and name else ""
        self.setWindowTitle(f"{star}{name} – {APP_NAME}" if name else APP_NAME)
        self.setWindowModified(self._dirty)

    def _recent(self):
        return [p for p in (self.settings.value("recent", [], type=list) or []) if os.path.exists(p)]

    def _add_recent(self, path):
        if str(self.recovery_dir()) in str(Path(path).resolve()):
            return
        if Path(path).resolve() == SAMPLE.resolve():
            return
        paths = [path] + [p for p in self._recent() if p != path]
        self.settings.setValue("recent", paths[:MAX_RECENT])
        self._fill_recent()

    def _fill_recent(self):
        self.recent_menu.clear()
        paths = self._recent()
        for p in paths:
            self.recent_menu.addAction(os.path.basename(p), lambda p=p: self.load_file(p, ask=True)).setToolTip(p)
        self.recent_menu.setEnabled(bool(paths))

    def _push_history(self):
        if self._restoring or self.df is None:
            return
        if self.draft:
            st_ = self.full_state()
            if self._draft_base is None:
                self._draft_base = st_          # the draft as first drawn: also the first undo step
            else:
                self.reset_btn.setVisible(self.draft_changed())
                if st_ == self._draft_base and self.history and self.history[-1][:2] == (self.current_sheet, None):
                    pass                        # back to the preview as drawn: still recorded for redo/undo
                elif not self.history or self.history[-1][:2] != (self.current_sheet, None) or \
                        self.history[-1][2] != st_:
                    self.mark_dirty()           # the sheet's preview was edited (it is saved with the project)
        g = self.current_graph()
        if g is not None:
            kind = self.kind.currentText()
            if g.get("auto"):
                name = self._auto_name(self.current_sheet, kind, g["id"])
                if name != g["name"]:
                    g["name"] = name
            sig = (g["id"], g["name"], kind)
            if sig != self._nav_sig:
                self._nav_sig = sig
                g["state"] = self.full_state()
                self.navigator.refresh()
                self._update_crumb()
        snap = (self.current_sheet, g["id"] if g else None, self.full_state())
        if self.history and self.history[-1] == snap:
            return
        if self.history and self.history[-1][:2] == snap[:2]:
            self.mark_dirty()                   # the graph (or preview) on screen was edited
        self.history.append(snap)
        self.history = self.history[-100:]
        self.future = []
        self._update_undo()

    def _update_undo(self):
        self.act_undo.setEnabled(len(self.history) > 1)
        self.act_redo.setEnabled(bool(self.future))

    def _restore(self, snap):
        sheet, gid, state = snap
        self.mark_dirty()
        self._restoring = True
        try:
            cur = self.current_graph()
            if gid is None and sheet != self.current_sheet and sheet in self.book:
                self.sheet.setCurrentText(sheet)
            elif gid is None and not self.draft:     # back to the sheet's preview
                self._store_current()
                self.draft = True
                self._update_draft_label()
                self._changed_graphs()
            if gid is not None and (cur is None or cur["id"] != gid):
                _, g = self.find_graph(gid)
                if g is not None:
                    g["state"] = state
                    self.open_graph(gid)
            self.apply_state(state)
            self.render()
        finally:
            self._restoring = False
        self._update_undo()

    def undo(self):
        if self.tabs.currentIndex() == 1:            # in the table: undo the last data change
            if self.table_model.undo():
                return
        if len(self.history) > 1:
            self.future.append(self.history.pop())
            self._restore(self.history[-1])

    def redo(self):
        if self.tabs.currentIndex() == 1 and self.table_model.redo():
            return
        if self.future:
            self.history.append(self.future.pop())
            self._restore(self.history[-1])

    # ------------------------------------------------------------ default style
    def _apply_default_style(self):
        d = defaults.load()
        if d["graph"]:
            self.graph_panel.set_state(d["graph"])
        if d["stats"]:
            self.stats_panel.set_state(d["stats"])

    def save_default_style(self):
        d = defaults.save(self.graph_panel.state(), self.stats_panel.state())
        self.statusBar().showMessage(f"Default style saved ({len(d['graph']) + len(d['stats'])} settings): new "
                                     "graphs start with it.", 6000)

    def restore_tab(self, name):
        """Settings of one Format tab back to the defaults: the built-in ones, then the saved default style.
        The graph type, the columns and the curve fit model stay."""
        from .panels import FitPanel, StatsPanel
        saved = defaults.load()
        if name in ("Graph", "Axes", "Style"):
            gp = self.graph_panel
            page = gp.pages[name]
            d = {**settings_lib.defaults(), **(saved["graph"] or {})}
            keys = [k for k in d if k not in ("kind", "categories") and isinstance(getattr(gp, k, None), QWidget)
                    and page.isAncestorOf(getattr(gp, k))]
            if name == "Style":
                keys.append("colors")
                gp.swatches.overrides = {}
            gp.set_state({k: d[k] for k in keys if k in d})
        elif name == "Statistics":
            fresh = StatsPanel()
            self.stats_panel.set_state({**fresh.state(), **(saved["stats"] or {})})
            fresh.deleteLater()
            gp = self.graph_panel             # its star size and bracket spacing sit on this tab
            d = {**settings_lib.defaults(), **(saved["graph"] or {})}
            gp.set_state({k: d[k] for k in d if isinstance(getattr(gp, k, None), QWidget)
                          and self.stats_panel.isAncestorOf(getattr(gp, k))})
        else:
            fresh = FitPanel(self.models)
            keep = self.fit_panel.state()
            self.fit_panel.set_state({**fresh.state(), "model": keep["model"], "enabled": keep["enabled"]})
            fresh.deleteLater()
        self.mark_dirty()
        self.schedule()
        self.statusBar().showMessage(f"{name}: defaults restored. Edit › Undo brings your settings back.", 6000)

    def reset_default_style(self):
        defaults.clear()
        from .panels import GraphPanel, StatsPanel
        fresh_g, fresh_s = GraphPanel(plotting), StatsPanel()
        g, st = fresh_g.state(), fresh_s.state()
        fresh_g.deleteLater()
        fresh_s.deleteLater()
        self.graph_panel.set_state({k: g[k] for k in defaults.GRAPH_KEYS if k in g})
        self.stats_panel.set_state({k: st[k] for k in defaults.STATS_KEYS if k in st})
        self.schedule()
        self.statusBar().showMessage("Built-in default style restored.", 5000)

    def _active_figure(self):
        """(figure, name) of what the user is looking at: the figure layout or the single graph."""
        if self.tabs.currentWidget() is self.figure_page:
            if not self.figure_page.has_panels():
                return None, ""
            return self.figure_page.fig, self.figure_page.layout["name"].replace(" ", "_")
        if self.df is None or self.last_result is None:
            return None, ""
        e, g = self._entry(), self.current_graph()
        name = self.sheet.currentText()
        if e and g and len(e["graphs"]) > 1:
            name += "_" + g["name"]
        return self.fig, re.sub(r"[^\w.-]+", "_", name).strip("_")

    def _tab_changed(self, index):
        """The Figure tab has its own settings: Format and Results make room while it is shown."""
        on_figure = self.tabs.widget(index) in (self.figure_page, self.gallery)    # overviews: no Format
        self.view_bar.setVisible(self.tabs.widget(index) is not self.figure_page and self.df is not None)
        if on_figure:
            self.draft_banner.hide()
        else:
            self.draft_banner.setVisible(self.draft and self.df is not None)
        if on_figure and self._hidden_for_figure is None:
            self._hidden_for_figure = [d for d in (self.format_dock, self.results_dock) if d.isVisible()]
            for d in self._hidden_for_figure:
                d.hide()
        elif not on_figure and self._hidden_for_figure is not None:
            for d in self._hidden_for_figure:
                d.show()
            self._hidden_for_figure = None

    def edit_panel(self, gid, name="the panel"):
        """Open the graph of a figure panel; a banner leads back to the figure."""
        if not self.open_graph(gid):
            QMessageBox.warning(self, "Edit panel", "The graph of this panel is no longer in the project.")
            return
        self.edit_banner_label.setText(f"<b>Editing the graph of {name}.</b>  Changes show in the figure "
                                       "right away (Edit › Undo takes them back).")
        self.edit_banner.show()

    def graph_from_panel(self, sheet, state, name):
        """A graph made from a figure panel that is not linked to one (older projects): returns its id."""
        if sheet not in self.book:
            return None
        for sh, g in self.all_graphs():         # the same as a graph of the sheet: link to that one
            if sh == sheet and g["state"] == state:
                return g["id"]
        g = self.new_graph(sheet=sheet, state=state, name=name)
        return g["id"] if g else None

    def _back_to_figure(self):
        self.edit_banner.hide()
        self._go_view(2)

    def _fill_copy_menu(self):
        from . import clipboard
        m = self.copy_menu
        m.clear()
        last = self.settings.value("copy_format", clipboard.DEFAULT)
        group = QActionGroup(m)                 # one tick: the format Ctrl+Shift+C uses
        for key, (text, where) in clipboard.FORMATS.items():
            from . import preferences as prefs
            if key == "png":
                text = f"{text} ({prefs.dpi(self.settings)} dpi)"
            a = m.addAction(f"{text}\t{where}", lambda k=key: self.copy_graph(k))
            a.setCheckable(True)
            group.addAction(a)
            a.setChecked(key == last)
            a.setToolTip(f"Pastes well into {where}")
        m.addSeparator()
        note = m.addAction("Ctrl+Shift+C copies in the ticked format")
        note.setEnabled(False)

    def copy_graph(self, key=None):
        """Copy the graph shown (or the figure) in format ``key``; without one, in the format used last."""
        from . import clipboard
        if not isinstance(key, str) or key not in clipboard.FORMATS:
            key = self.settings.value("copy_format", clipboard.DEFAULT)
            key = key if key in clipboard.FORMATS else clipboard.DEFAULT
        fig, _ = self._active_figure()
        if fig is None:
            return
        try:
            from . import preferences as prefs
            clipboard.copy(fig, key, prefs.dpi(self.settings))
        except Exception as e:
            QMessageBox.warning(self, "Copy graph", f"The graph could not be copied as {key.upper()}.\n\n{e}\n\n"
                                "Export graph saves it as a file instead.")
            return
        self.settings.setValue("copy_format", key)
        text, where = clipboard.FORMATS[key]
        if key == "png":
            text = f"{text} ({prefs.dpi(self.settings)} dpi)"
        self.statusBar().showMessage(f"Graph copied as {text}: paste it into {where}.", 6000)

    # --------------------------------------------------------------- export
    def export_graph(self):
        fig, name = self._active_figure()
        if fig is None:
            return
        base = Path(self.file_path).stem if self.file_path else "graph"
        from . import preferences as prefs
        dpi = prefs.dpi(self.settings)
        path, chosen = QFileDialog.getSaveFileName(
            self, "Export", str(Path.home() / f"{base}_{name}.pdf"),
            f"PDF (*.pdf);;SVG (*.svg);;PNG, {dpi} dpi (*.png);;TIFF, {dpi} dpi (*.tif)")
        if not path:
            return
        try:
            fig.savefig(path, dpi=dpi, facecolor="white")
            self.statusBar().showMessage(f"Exported {path}", 6000)
        except Exception as e:
            QMessageBox.critical(self, "Export failed", str(e))

    def export_stats(self):
        """Export the statistics or the curve-fit results, whichever tab is shown."""
        r = self.last_result
        fit = self.results.view() == "Curve fit"
        if r is None or (fit and r.fit_report is None) or (not fit and r.stats is None):
            QMessageBox.information(self, "Export results", "No results for the current graph.")
            return
        name = "fit_results.xlsx" if fit else "statistics.xlsx"
        path, _ = QFileDialog.getSaveFileName(self, "Export results", str(Path.home() / name),
                                              "Excel workbook (*.xlsx);;CSV (*.csv)")
        if not path:
            return
        try:
            if fit:
                table = r.fit_report.table(fitting.parse_level(self.fit_panel.level.currentText()))
                table.to_csv(path, index=False) if path.lower().endswith(".csv") else table.to_excel(path, index=False)
            else:
                st.export_statistics(r.stats, path)
            self.statusBar().showMessage(f"Exported {path}", 6000)
        except Exception as e:
            QMessageBox.critical(self, "Export failed", str(e))

    def copy_results(self):
        self.results.copy()

    # --------------------------------------------------------------- misc
    def set_appearance(self, name):
        self.appearance = name
        self.settings.setValue("appearance", name)
        self.restyle()

    def restyle(self):
        """Apply the theme and re-tint what depends on it (icons, sheet shadow)."""
        apply_theme(QApplication.instance(), self.appearance)
        for a, n in ((self.act_open, "open"), (self.act_example, "example"), (self.act_save, "save"),
                     (self.act_export, "export"), (self.act_copy, "copy"), (self.act_undo, "undo"),
                     (self.act_redo, "redo"), (self.act_theme, "appearance")):
            a.setIcon(theme.icon(n))
        theme.sheet_shadow(self.canvas)
        theme.sheet_shadow(self.figure_page.canvas)
        QTimer.singleShot(0, self._fit_panels)     # once the new style has set fonts and padding

    def showEvent(self, e):
        super().showEvent(e)
        QTimer.singleShot(0, self._fit_panels)

    def _fit_panels(self):
        """Side panels at least as wide as their widest row (after the theme set fonts and padding),
        so nothing is cut off, however narrow the window."""
        bar = 12
        from PySide6.QtWidgets import QLayout
        for lay in self.findChildren(QLayout):     # forms cache their size from before compact_combos
            lay.invalidate()
        from .panels import Section
        sections = [s for i in range(self.format_tabs.count())
                    for s in self.format_tabs.widget(i).findChildren(Section)]
        need = max([s.minimumSizeHint().width() for s in sections] + [260]) + 16    # + page margins
        self.format_tabs.setMinimumWidth(need + bar)
        self.navigator.setMinimumWidth(200)

    def _graph_data(self, spec):
        """{"df", "x", "value", "hue", "replicate"} of a categorical graph with one Y column, else {}."""
        if self.df is None or spec.kind not in plotting.CATEGORICAL or len(spec.y or []) != 1:
            return {}
        return {"df": self.df, "x": spec.x, "value": spec.y[0], "hue": spec.group or None,
                "replicate": spec.replicate or None}

    def _design(self, spec):
        d = self._graph_data(spec)
        try:
            dz = advice.design(d["df"], d["x"], d["value"], d["hue"], d["replicate"]) if d else None
        except Exception:           # advice must never break drawing
            return None
        return dz if dz is not None and dz.in_every_group else None

    def apply_stats_advice(self, changes):
        """A hint's or the test wizard's settings: shown in Format › Statistics, then drawn. 'kind' and
        'replicate' are graph settings (Format › Graph / Data)."""
        changes = dict(changes)
        kind, rep = changes.pop("kind", None), changes.pop("replicate", None)
        if rep and self.rep_col.findText(rep) >= 0:
            self.rep_col.setCurrentText(rep)
        if kind and self.kind.findText(kind) >= 0:
            self.kind.setCurrentText(kind)
        self.stats_panel.apply(changes)
        self.format_tabs.setCurrentWidget(self.stats_page)
        self.statusBar().showMessage("Statistics settings changed (Edit › Undo to go back).", 6000)

    def show_wizard(self):
        from .help_dialogs import TestWizard
        r = self.last_result
        stats = r.stats if r is not None else None
        data = self._graph_data(self.spec()) if self.df is not None else {}
        dlg = TestWizard(self, stats, self.stats_panel.settings(), list(self.stats_panel._groups), data)
        dlg.guide_requested.connect(lambda: self.show_guide("Choosing a test"))
        if dlg.exec() and dlg.result_settings:
            self.apply_stats_advice(dlg.result_settings)

    def show_guide(self, tab=None):
        from .help_dialogs import GuideDialog
        GuideDialog(self, tab if isinstance(tab, str) else None).exec()

    def show_methods(self):
        from .. import methods
        from .help_dialogs import MethodsDialog
        text = ((self._methods_draft(self.spec(), self.last_result) if self.last_result is not None else "")
                or methods.citation()) if self.df is not None else methods.citation()
        MethodsDialog(text, methods.versions(), self).exec()

    # ------------------------------------------------------------ updates
    def _build_update_banner(self):
        bar = QFrame(objectName="editBanner")
        lay = QHBoxLayout(bar)
        lay.setContentsMargins(12, 5, 8, 5)
        self.update_label = QLabel(openExternalLinks=True, textFormat=Qt.RichText)
        lay.addWidget(self.update_label, 1)
        later = QPushButton("Not now")
        later.setToolTip("Hide this until ExPlot starts again")
        later.clicked.connect(bar.hide)
        skip = QPushButton("Skip this version")
        skip.setToolTip("Don't tell me about this version again (Help › Check for updates still shows it)")
        skip.clicked.connect(self._skip_update)
        lay.addWidget(later)
        lay.addWidget(skip)
        bar.hide()
        return bar

    def _skip_update(self):
        self.settings.setValue("prefs/skipped_version", getattr(self, "_offered_version", ""))
        self.update_banner.hide()

    def check_for_updates(self, manual=False):
        """Ask GitHub in the background whether a newer version is out; the start-up check is silent
        when it fails and respects the preference and a skipped version."""
        import threading
        from .. import __version__, updates
        from . import preferences as prefs
        if not manual and not prefs.get(self.settings, "check_updates"):
            return
        result = {}

        def work():
            try:
                result["found"] = updates.check(__version__)
            except Exception as e:      # offline, GitHub not reachable, rate limit
                result["error"] = e
        thread = threading.Thread(target=work, daemon=True)
        thread.start()

        def poll():
            if thread.is_alive():
                QTimer.singleShot(200, poll)
                return
            if "error" in result:
                if manual:
                    QMessageBox.warning(self, "Check for updates", "Could not check for updates. Check your "
                                        f"internet connection.\n\n{result['error']}")
                return
            found = result.get("found")
            if not found:
                if manual:
                    QMessageBox.information(self, "Check for updates", f"ExPlot {updates.pretty(__version__)} is up to date.")
                return
            version, url = found
            if not manual and version == prefs.get(self.settings, "skipped_version"):
                return
            self._offered_version = version
            kind = "test version" if updates.is_test_version(version) else "version"
            self.update_label.setText(f"A new {kind} of ExPlot is available: <b>{version}</b> (you have "
                                      f"{updates.pretty(__version__)}). <a href='{url}'>Download it</a>")
            self.update_banner.show()
        QTimer.singleShot(200, poll)

    def about(self):
        from .. import __version__
        from ..updates import pretty
        QMessageBox.about(self, "About ExPlot",
                          f"<b>ExPlot</b> {pretty(__version__)}<br><br>Graphs, statistics and curve "
                          "fitting for experimental data.<br><br>"
                          "<a href='https://github.com/beyerh/ExPlot'>github.com/beyerh/ExPlot</a>")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        if self.tabs.currentWidget() is self.plates_page:            # plate reader exports: new plates
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
            QTimer.singleShot(0, lambda: self.plates_page.import_files(paths))
            return
        if self.tabs.currentWidget() is self.qpcr_page:              # qPCR exports: new runs
            paths = [u.toLocalFile() for u in event.mimeData().urls() if u.toLocalFile()]
            QTimer.singleShot(0, lambda: self.qpcr_page.import_files(paths))
            return
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith(DATA_SUFFIXES):
                QTimer.singleShot(0, lambda p=path: self.open_path(p))   # after the drop has finished
                break

    def closeEvent(self, event):
        self.leave_draft()
        if not self.maybe_save():
            event.ignore()
            return
        self._discard_autosave()
        self.settings.setValue("geometry", self.saveGeometry())
        super().closeEvent(event)


class _FileOpen(QObject):
    def __init__(self, window):
        super().__init__(window)
        self.window = window

    def eventFilter(self, obj, event):
        if event.type() == QEvent.FileOpen and event.file():
            QTimer.singleShot(0, lambda f=event.file(): self.window.open_path(f))
            return True
        return False


def self_test(app):
    """``ExPlot --self-test``: open the example data, draw every sheet, save and reopen a project and
    export a PDF, then quit (0 = all fine). Used by the release workflow on each built app."""
    import tempfile
    import traceback
    from .. import __version__
    log = os.environ.get("EXPLOT_SELFTEST_LOG")      # a windowed app has no console: the result goes here too

    def say(text):
        print(text)
        if log:
            with open(log, "a", encoding="utf-8") as f:
                f.write(text + "\n")
    try:
        tmp = Path(tempfile.mkdtemp())
        MainWindow.recovery_dir = staticmethod(lambda: tmp / "recovery")
        w = MainWindow()
        w.ask_questions = False                       # nothing may wait for a click
        w.check_for_updates = lambda *a, **k: None
        w.resize(1280, 800)
        w.show()
        if not SAMPLE.exists():
            raise FileNotFoundError(SAMPLE)
        w.load_file(str(SAMPLE))
        for sheet in list(w.book):
            w.open_sheet(sheet)
            app.processEvents()
            w.render()
            app.processEvents()
        w.keep_draft()
        w.project_path = str(tmp / "test.explot")
        assert w.save_project(), "save failed"
        w._dirty = False
        assert w.load_file(str(tmp / "test.explot")), "reopen failed"
        fig, _name = w._active_figure()
        assert fig is not None, "no graph to export"
        for ext in ("pdf", "svg", "png", "tif"):
            fig.savefig(tmp / f"test.{ext}", dpi=150)
        w._dirty = False
        w.close()
        say(f"ExPlot {__version__} self-test ok: {len(w.book)} sheets drawn, project saved and reopened, "
            "PDF/SVG/PNG/TIFF exported")
        return 0
    except Exception:
        say(traceback.format_exc() + "ExPlot self-test FAILED")
        return 1


def app_settings():
    """The app's preferences (window, recent files, …), apart from ExPlot 0.8. The first start takes
    over the preferences of the 1.0 prototype ("ExPlotNext")."""
    s = QSettings("ExPlot", "ExPlot1")
    if not s.allKeys() and not s.value("migrated"):
        old = QSettings("ExPlot", "ExPlotNext")
        for k in old.allKeys():
            s.setValue(k, old.value(k))
        s.setValue("migrated", True)
    return s


def _alive(pid):
    """True if process ``pid`` still runs (its autosave is not orphaned)."""
    if pid <= 0:
        return False
    if os.name == "nt":
        import ctypes
        handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)     # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return False
        code = ctypes.c_ulong()
        ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(code))
        ctypes.windll.kernel32.CloseHandle(handle)
        return code.value == 259                                             # STILL_ACTIVE
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def _rename_column(state, old, new):
    """A graph's settings follow a renamed data column."""
    c = state.get("columns") if isinstance(state, dict) else None
    if not isinstance(c, dict):
        return
    for k in ("x", "group", "replicate", "error"):
        if c.get(k) == old:
            c[k] = new
    if isinstance(c.get("y"), list):
        c["y"] = [new if y == old else y for y in c["y"]]
    if isinstance(c.get("errors"), dict):
        c["errors"] = {(new if k == old else k): (new if v == old else v) for k, v in c["errors"].items()}


class _Plain(str):
    def toPlainText(self):
        return str(self)


def main(argv=None):
    import sys
    from . import preferences as prefs
    prefs.apply_ui_scale(app_settings())
    app = QApplication(argv if argv is not None else sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("ExPlot")
    app.setDesktopFileName("explot")
    if sys.platform == "darwin":
        app.setFont(QFont(".AppleSystemUIFont", 13))
    from .wheel import install
    app._wheel_guard = install(app)
    if "--self-test" in app.arguments():
        return self_test(app)
    w = MainWindow()
    w.restyle()
    app._file_open = _FileOpen(w)          # macOS: files opened from the Finder or dropped on the Dock icon
    app.installEventFilter(app._file_open)
    try:   # Follow system: switch with the system's light / dark setting
        app.styleHints().colorSchemeChanged.connect(
            lambda *_: w.restyle() if w.appearance == "Follow system" else None)
    except AttributeError:
        pass
    if prefs.get(w.settings, "start_maximized"):
        w.showMaximized()
    else:
        w.show()
    for arg in app.arguments()[1:]:
        if os.path.isfile(arg):
            w.load_file(arg, ask=True)
            break
    QTimer.singleShot(300, w.offer_recovery)
    QTimer.singleShot(2000, w.check_for_updates)
    return app.exec()
