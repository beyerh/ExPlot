"""Editing data: pasted tables, the editable table, unsaved changes and autosave (run off-screen)."""

import os
import sys
import tempfile
from pathlib import Path

import numpy as np

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from PySide6.QtCore import QStandardPaths  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

QStandardPaths.setTestModeEnabled(True)
from explot.core.dataio import frame_from_text  # noqa: E402
from explot.ui.main_window import MainWindow, _rename_column  # noqa: E402
from explot.ui.table_model import DataFrameModel  # noqa: E402

app = QApplication.instance() or QApplication([])
MainWindow.recovery_dir = staticmethod(lambda: RECOVERY)
RECOVERY = Path(tempfile.mkdtemp()) / "recovery"


def _window(text="Genotype\tWeight\nWT\t1.5\nWT\t2.1\nKO\t3.2\nKO\t2.8\n"):
    w = MainWindow()
    app.clipboard().setText(text)
    w.paste_sheet()
    _settle(w)
    return w


def _settle(w):
    for _ in range(3):
        app.processEvents()
        w.render()
        app.processEvents()
        w._push_history()


def _close(w):
    w._dirty = False
    w.close()


def test_pasted_text_header_and_decimal_comma():
    df = frame_from_text("Group\tValue\nA\t1,5\nA\t2\nB\t3\n")
    assert list(df.columns) == ["Group", "Value"] and df["Value"].tolist() == [1.5, 2.0, 3.0]
    assert list(frame_from_text("1\t2\n3\t4").columns) == ["Column A", "Column B"]
    df = frame_from_text("Dose\tCtrl\tDrug\n0\t1.2\t\n1\t1.4\t2.0")
    assert np.isnan(df["Drug"][0]) and df["Drug"].dtype == float


def test_model_edits_paste_and_undo():
    m = DataFrameModel(frame_from_text("g\tv\nA\t1\nB\t2"))
    m.setData(m.index(0, 1), "5")
    assert m.frame().iat[0, 1] == 5
    m.setData(m.index(1, 1), "n.d.")
    assert m.frame()["v"].dtype == object          # text in a number column: a text column
    m.undo()
    assert m.frame()["v"].dtype == float and m.frame().iat[1, 1] == 2
    m.paste("C\t3\nD\t4\tx", 2, 0)                    # extends rows and columns
    assert m.frame().shape == (4, 3) and m.frame()["g"].tolist() == ["A", "B", "C", "D"]
    m.paste("9", 0, 1, fill=[(0, 1), (1, 1)])         # one value fills the selection
    assert m.frame()["v"].tolist()[:2] == [9, 9]
    m.insert_rows(0, 2)
    m.delete_rows([0, 1])
    m.delete_columns([2])
    assert m.frame().shape == (4, 2)
    m.undo()
    assert m.frame().shape == (4, 3)


def test_graphs_follow_data_edits_and_renamed_columns():
    w = _window()
    g = w.keep_draft()
    _settle(w)
    w.table_model.rename_column(1, "Body weight")
    _settle(w)
    assert w.find_graph(g["id"])[1]["state"]["columns"]["y"] == ["Body weight"]
    w.table_model.setData(w.table_model.index(0, 1), "n.d.")      # leaves the graph while it holds text
    _settle(w)
    assert w.full_state()["columns"]["y"] == []
    w.table_model.undo()
    _settle(w)
    assert w.full_state()["columns"]["y"] == ["Body weight"]
    assert w.book[w.current_sheet] is w.table_model.frame()
    _close(w)


def test_paste_into_new_empty_table_reads_names():
    w = MainWindow()
    w.new_sheet()
    w.table_model.paste("Genotype\tWeight\nWT\t1,5\nKO\t3", 0, 0)
    assert list(w.df.columns) == ["Genotype", "Weight"] and w.df["Weight"].tolist() == [1.5, 3.0]
    w.table_model.paste("x\ty", 0, 0)                 # a table with data: cells only
    assert list(w.df.columns) == ["Genotype", "Weight"] and w.df.iat[0, 0] == "x"
    _close(w)


def test_rename_column_in_state():
    s = {"columns": {"x": "a", "y": ["b", "c"], "errors": {"b": "sd"}, "group": "(none)"}}
    _rename_column(s, "b", "B")
    assert s["columns"]["y"] == ["B", "c"] and s["columns"]["errors"] == {"B": "sd"}


def test_sheets_unsaved_changes_and_autosave():
    w = _window()
    assert w._dirty and "Untitled" in w.windowTitle()
    name = w.new_sheet()
    assert len(w.book) == 2 and w.tabs.currentIndex() == 1
    path = os.path.join(tempfile.mkdtemp(), "p.explot")
    w.project_path = path
    assert w.save_project() and not w._dirty
    for s in list(w.book):                           # looking around changes nothing
        w.open_sheet(s)
        _settle(w)
    assert not w._dirty
    w.kind.setCurrentText("Box")
    _settle(w)
    assert w._dirty
    w.autosave()
    auto = w._autosave_path()
    assert auto.exists() and auto.with_suffix(".json").exists()
    assert MainWindow.orphaned_autosaves() == []      # this window still runs
    w.save_project()
    assert not auto.exists()
    _close(w)
def test_copied_svg_uses_a_pixel_grid_at_the_same_size():
    import re
    from matplotlib.figure import Figure
    from explot.ui import clipboard
    fig = Figure(figsize=(2, 1))
    fig.add_subplot().plot([1, 2])
    svg = clipboard.px_units(clipboard.render(fig, "svg")).decode()
    tag = re.search(r"<svg\b[^>]*>", svg).group(0)
    assert 'width="144pt"' in tag and 'height="72pt"' in tag and 'viewBox="0 0 192 96"' in tag
    assert svg.rstrip().endswith("</g>\n</svg>") and svg.count("<g transform=\"scale(1.33") == 1
    assert clipboard.px_units(b"<svg/>") == b"<svg/>"            # anything else: unchanged


if __name__ == "__main__":
    tests = [v for k, v in sorted(globals().items()) if k.startswith("test_") and callable(v)]
    failed = 0
    for t in tests:
        try:
            t()
        except Exception as e:
            failed += 1
            import traceback
            traceback.print_exc()
            print("FAIL", t.__name__, e)
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
