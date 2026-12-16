"""Screenshots for the tutorial, taken from the real app with the built-in example data.

    .venv/bin/python docs/tutorial/make_screenshots.py            # all
    .venv/bin/python docs/tutorial/make_screenshots.py stats wizard  # only the shots whose name contains a word

Run it before a release so the pictures show the current version. It uses Qt's test settings, so your own
preferences are neither read nor changed. Pictures go to docs/tutorial/img/.
"""
import os
import sys
import tempfile
import time
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
os.environ.setdefault("QT_SCALE_FACTOR", "1.5")         # sharper text in the pictures
ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
OUT = Path(__file__).resolve().parent / "img"

from PySide6.QtCore import QStandardPaths  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

QStandardPaths.setTestModeEnabled(True)
app = QApplication.instance() or QApplication([])
from explot.ui.theme import apply_theme  # noqa: E402

apply_theme(app, "Light")
from explot.ui.main_window import MainWindow  # noqa: E402

QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.No)      # never wait for an answer
QMessageBox.information = staticmethod(lambda *a, **k: QMessageBox.Ok)
QMessageBox.warning = staticmethod(lambda *a, **k: QMessageBox.Ok)
MainWindow.recovery_dir = staticmethod(lambda: Path(tempfile.mkdtemp()) / "recovery")

SIZE = (1440, 900)
SHOTS = []


def shot(fn):
    SHOTS.append(fn)
    return fn


def settle(w=None, n=25):
    for _ in range(n):
        app.processEvents()
        time.sleep(0.02)
    if w is not None and getattr(w, "df", None) is not None:
        w.render()
        for _ in range(n):
            app.processEvents()
            time.sleep(0.02)


def save(widget, name, width=1800, height=None):
    """A picture of a widget (the whole window, a panel, a dialog), at most ``width`` pixels wide; ``height``
    (in widget pixels): only the top part."""
    from PySide6.QtCore import QRect, Qt
    OUT.mkdir(parents=True, exist_ok=True)
    settle(widget if isinstance(widget, MainWindow) else None, 5)
    pix = widget.grab(QRect(0, 0, widget.width(), height)) if height else widget.grab()
    if pix.width() > width:
        pix = pix.scaledToWidth(width, Qt.SmoothTransformation)
    pix.save(str(OUT / f"{name}.png"))
    print("  ", name)


def graph(w, name):
    """The graph alone, as exported (print size, 300 dpi)."""
    OUT.mkdir(parents=True, exist_ok=True)
    settle(w)
    w.fig.savefig(str(OUT / f"{name}.png"), dpi=300, facecolor="white")
    print("  ", name)


def window(example=True):
    w = MainWindow()
    w.check_for_updates = lambda *a, **k: None
    w.resize(*SIZE)
    w.show()
    settle()
    if example:
        w.open_example()
        settle(w)
    return w


def close(w):
    w._dirty = False
    w.plates_page.plates = []
    w.close()
    settle(None, 3)


def sheet(w, name):
    w.open_sheet(name)
    settle(w)


def fmt(w, tab):
    for i in range(w.format_tabs.count()):
        if w.format_tabs.tabText(i) == tab:
            w.format_tabs.setCurrentIndex(i)
    settle(w, 5)


def wizard(w):
    from explot.ui.help_dialogs import TestWizard
    r = w.last_result
    dlg = TestWizard(w, r.stats if r is not None else None, w.stats_panel.settings(),
                     list(w.stats_panel._groups), w._graph_data(w.spec()))
    dlg.resize(980, 760)
    dlg.show()
    settle(None, 10)
    return dlg


# ---------------------------------------------------------------- 1 first graph
@shot
def first_graph():
    w = window(example=False)
    save(w, "01_welcome")
    close(w)
    w = window()
    sheet(w, "Two conditions")
    save(w, "01_preview")
    fmt(w, "Data")
    save(w.format_dock, "01_data_panel")
    w._go_view(1)
    settle(w)
    save(w, "01_table")
    w._go_view(0)
    settle(w)
    w.keep_draft()
    settle(w)
    save(w.navigator, "01_kept", height=260)
    close(w)


# ---------------------------------------------------------------- 2 graph types and style
@shot
def graph_types():
    w = window()
    sheet(w, "Three conditions")
    for kind, name in (("Bar", "bar"), ("Box", "box"), ("Violin", "violin"), ("Scatter dot", "scatter")):
        w.graph_panel.kind.setCurrentText(kind)
        graph(w, f"02_{name}")
    w.graph_panel.kind.setCurrentText("Bar")
    fmt(w, "Graph")
    save(w.format_dock, "02_graph_panel")
    fmt(w, "Style")
    save(w.format_dock, "02_style_panel")
    fmt(w, "Axes")
    save(w.format_dock, "02_axes_panel")
    for name, file in (("XY data", "02_xy"), ("Fly lifespan", "02_survival"),
                       ("Genetic cross (counts)", "02_contingency"), ("Heatmap", "02_heatmap"),
                       ("Histogram by group", "02_histogram"), ("Paired animals", "02_estimation")):
        sheet(w, name)
        graph(w, file)
    for name in ("Three conditions", "Two groups × categories", "Dose response"):
        sheet(w, name)
        w.keep_draft()
        settle(w)
    w._go_view(3)
    settle(w, 60)
    save(w, "02_gallery")
    close(w)


# ---------------------------------------------------------------- 3 statistics
@shot
def statistics():
    w = window()
    sheet(w, "Three conditions")
    fmt(w, "Statistics")
    save(w.format_dock, "03_stats_panel")
    save(w.results_dock, "03_results_summary")
    w.results.show_view("Comparisons")
    save(w.results_dock, "03_results_comparisons")
    w.results.show_view("Methods")
    save(w.results_dock, "03_results_methods")
    w.results.show_view("Summary")
    dlg = wizard(w)
    for i in (0, len(dlg.pages) - 1):                 # the first question and the summary
        dlg._show(i)
        settle(None, 8)
        save(dlg, "03_wizard_1" if i == 0 else "03_wizard_4")
    dlg.close()
    sheet(w, "Paired donors (ratio)")
    graph(w, "03_paired")
    sheet(w, "Two groups × categories")
    graph(w, "03_grouped")
    dlg = wizard(w)
    for i, page in enumerate(dlg.pages):
        if page is getattr(dlg, "grouped_page", None):
            dlg._show(i)
            settle(None, 8)
            save(dlg, "03_wizard_grouped")
    dlg.close()
    close(w)


# ---------------------------------------------------------------- 4 replicates
@shot
def replicates():
    w = window()
    sheet(w, "Cells from 4 experiments")
    save(w, "04_superplot_window")
    graph(w, "04_superplot")
    w.graph_panel.kind.setCurrentText("Bar")
    graph(w, "04_bar_replicates")
    close(w)


# ---------------------------------------------------------------- 5 curve fitting
@shot
def curve_fit():
    w = window()
    sheet(w, "Dose response")
    w.fit_panel.enabled.setChecked(True)
    settle(w)
    fmt(w, "Curve fit")
    save(w.format_dock, "05_fit_panel")
    w.results.show_view("Curve fit")
    save(w.results_dock, "05_fit_results")
    save(w, "05_fit_window")
    close(w)


# ---------------------------------------------------------------- 6 plates
@shot
def plates():
    w = window()
    w._go_view(4)
    pg = w.plates_page
    for i, name in enumerate(("seap", "luciferase", "nanoluc")):
        pg.list.setCurrentRow(i)
        pg._recompute()
        settle(w)
        save(w, f"06_{name}")
    pg.list.setCurrentRow(0)
    pg.view.selected = {"B4", "B5", "B6", "A4", "A5", "A6"}
    pg._selection()
    pg._recompute()
    settle(w)
    save(w, "06_seap_curves")
    close(w)


# ---------------------------------------------------------------- 7 qPCR
@shot
def qpcr():
    w = window()
    w._go_view(5)
    pg = w.qpcr_page
    pg._recompute()
    pg.mode.setCurrentText("Ct")
    pg.view.selected = set(pg._flags[0]["wells"]) if pg._flags else set()
    pg._selection()
    settle(w)
    save(w, "07_qpcr")
    pg.side.setCurrentIndex(1)
    settle(w)
    save(pg.side, "07_qpcr_analysis")
    pg.make_sheet()
    settle(w, 60)
    save(w, "07_qpcr_graph")
    w.qpcr_page.runs = []
    close(w)


# ---------------------------------------------------------------- 8 figures and export
@shot
def figures():
    w = window()
    ids = []
    for name in ("Three conditions", "Dose response", "Fly lifespan", "Paired donors (ratio)"):
        sheet(w, name)
        g = w.keep_draft()
        ids.append(g["id"])
        settle(w)
    w.add_graph_to_figure(ids[0], None)
    for gid in ids[1:]:
        w.figure_page.add_graph(gid)
    settle(w, 60)
    save(w, "08_figure")
    close(w)


if __name__ == "__main__":
    words = sys.argv[1:]
    for fn in SHOTS:
        if words and not any(word in fn.__name__ for word in words):
            continue
        print(fn.__name__)
        fn()
