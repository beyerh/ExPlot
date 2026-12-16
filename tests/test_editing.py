"""Editing data: pasted tables, the editable table, unsaved changes and autosave (run off-screen)."""

import html
import os
import sys
import tempfile
from pathlib import Path

import numpy as np
from PySide6.QtCore import Qt

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from PySide6.QtCore import QStandardPaths  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

QStandardPaths.setTestModeEnabled(True)
from explot.core.dataio import frame_from_text  # noqa: E402
from explot.ui.main_window import SAMPLE, MainWindow, _rename_column  # noqa: E402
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
def test_title_star_new_data_restore_defaults_and_marks():
    w = _window()
    assert w.windowTitle().startswith("*Untitled")          # unsaved: '*' before the name, as Inkscape
    gp = w.graph_panel
    # axis range, title and curve fit belong to one data set: newly pasted data start automatic
    gp.set_state({"y_max": "50", "y_label": "Weight (g)", "y_numbers": "Scientific"})
    w.fit_panel.enabled.setChecked(True)
    _settle(w)
    app.clipboard().setText("Dose\tResponse\n1\t2\n2\t4\n3\t5\n")
    w.paste_sheet()
    _settle(w)
    s = gp.state()
    assert s["y_max"] == "" and s["y_label"] == "" and not w.fit_panel.enabled.isChecked()
    assert s["y_numbers"] == "Scientific"                    # the look stays
    # Restore defaults of one tab
    gp.set_state({"y_min": "1", "y_numbers": "Plain", "point_size": 9.0})
    w.restore_tab("Axes")
    s = gp.state()
    assert s["y_min"] == "" and s["y_numbers"] == "Auto" and s["point_size"] == 9.0
    w.restore_tab("Style")
    assert gp.state()["point_size"] == 5.0
    # mark lines carry their style; a click on one opens its row
    gp.y_marks.set_marks([["3", "LOD", True, "Dotted", 2.0, "#ff0000"]])
    gp._changed()
    _settle(w)
    line = next(a for a in w.fig.axes[0].get_children() if (a.get_gid() or "").startswith("explot:mark_y"))
    assert line.get_linewidth() == 2.0 and line.get_gid() == "explot:mark_y_0"
    _close(w)


def test_failing_fit_still_draws_the_graph():
    # a sigmoid fit to flat data cannot determine the EC50: before, its CI overflowed and no graph was drawn
    rows = "\n".join(f"{x}\t{5 + 0.1 * ((i * 7) % 3 - 1)}" for i, x in enumerate([0.1, 0.3, 1, 3, 10, 30, 100] * 3))
    w = _window("Dose\tResponse\n" + rows + "\n")
    w.kind.setCurrentText("XY")
    w.fit_panel.enabled.setChecked(True)
    w.fit_panel.model.setCurrentText("Hill Binding")
    _settle(w)
    assert w.last_result is not None and not w.error_box.isVisible()
    assert w.last_result.fit_report is not None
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


def test_sheets_chosen_added_and_deleted_with_their_graphs():
    import pandas as pd
    from PySide6.QtCore import Qt, QTimer
    from PySide6.QtWidgets import QMessageBox
    from explot.ui import sheet_picker
    d = Path(tempfile.mkdtemp())
    xl = d / "plate.xlsx"
    with pd.ExcelWriter(xl) as x:
        pd.DataFrame({"Category": list("AABB"), "Value": [1, 2, 3, 4]}).to_excel(x, sheet_name="Data", index=False)
        pd.DataFrame({"t": [0, 1, 2], "y": [1.0, 2, 4]}).to_excel(x, sheet_name="Growth", index=False)
        pd.DataFrame({"a": [1]}).to_excel(x, sheet_name="Notes", index=False)
        pd.DataFrame({"a": [1]}).to_excel(x, sheet_name="_hidden", index=False)
    csv = d / "extra run.csv"
    pd.DataFrame({"Dose": [1, 10], "Resp": [0.1, 0.9]}).to_csv(csv, index=False)

    def answer(untick=(), cancel=False):
        def go():
            dlg = next(x for x in app.topLevelWidgets() if isinstance(x, sheet_picker.SheetPicker) and x.isVisible())
            for i in range(dlg.list.count()):
                if dlg.list.item(i).data(Qt.UserRole) in untick:
                    dlg.list.item(i).setCheckState(Qt.Unchecked)
            dlg.reject() if cancel else dlg.accept()
        QTimer.singleShot(30, go)

    w = MainWindow()
    answer(untick=("Notes",))
    assert w.load_file(str(xl), ask=True) and list(w.book) == ["Data", "Growth"]
    answer(cancel=True)
    assert w.load_file(str(xl), ask=True) is False and list(w.book) == ["Data", "Growth"]
    answer(untick=("Data",))
    assert w.add_data_file(str(xl), ask=True) == ["Growth 2", "Notes"]      # a taken name gets a number
    assert w.add_data_file(str(csv)) == ["extra run"] and w.current_sheet == "extra run"
    assert w._dirty
    _settle(w)
    w.keep_draft()
    _settle(w)
    gid = w.graphs["extra run"]["graphs"][0]["id"]
    w.add_graph_to_figure(gid, None)
    orig_exec, orig_clicked = QMessageBox.exec, QMessageBox.clickedButton
    QMessageBox.exec = lambda self: setattr(self, "_c", next(b for b in self.buttons() if b.text() == "Delete"))
    QMessageBox.clickedButton = lambda self: getattr(self, "_c", None)
    try:
        w.delete_sheet("extra run")
    finally:
        QMessageBox.exec, QMessageBox.clickedButton = orig_exec, orig_clicked
    assert "extra run" not in w.book and "extra run" not in w.graphs and gid not in w.graph_order
    assert not any(p.get("sheet") == "extra run" for lay in w.figure_page.layouts for p in lay["panels"])
    assert w.load_file.__defaults__ == (False,)       # scripts and the self-test are never asked
    _close(w)


def test_excluded_values_are_kept_but_left_out():
    from PySide6.QtCore import Qt
    w = _window("Group\tValue\nA\t1\nA\t2\nA\t3\nA\t100\nB\t4\nB\t5\nB\t6\nB\t7\n")
    m = w.table_model
    col = list(m.frame().columns).index("Value")
    assert m.set_excluded([(3, col)]) == 1
    _settle(w)
    assert w.book[w.current_sheet]["Value"].iloc[3] == 100          # still in the table
    assert np.isnan(w.df["Value"].iloc[3])                          # left out of the graph
    assert m.data(m.index(3, col), Qt.FontRole).italic()
    assert any("1 excluded value" in n for n in w.last_result.notes)
    m.insert_rows(0, 1)                                            # rows move: the exclusion moves along
    assert m.excluded == {(4, "Value")}
    m.delete_rows([1])
    assert m.excluded == {(3, "Value")}
    m.rename_column(col, "Weight")
    assert m.excluded == {(3, "Weight")}
    m.undo()
    assert m.excluded == {(3, "Value")}
    m.set_cells([(3, col, "4")])                                    # a new value counts again
    assert not m.excluded
    m.undo()
    assert m.excluded == {(3, "Value")}
    _settle(w)
    p = Path(tempfile.mkdtemp()) / "ex.explot"
    w.project_path = str(p)
    assert w.save_project()
    w._dirty = False
    assert w.load_file(str(p))
    _settle(w)
    assert w.excluded[w.current_sheet] == {(3, "Value")} and np.isnan(w.df["Value"].iloc[3])
    assert w.table_model.is_excluded(3, col)
    _close(w)


def test_find_outliers_dialog_excludes_ticked_values():
    from explot.ui.outlier_dialog import OutlierDialog
    w = _window("Group\tValue\nA\t10\nA\t11\nA\t9.5\nA\t10.4\nA\t10.1\nA\t30\nB\t4\nB\t5\nB\t6\nB\t5.5\n")
    d = OutlierDialog(w)
    assert [(f[1], f[2]) for f in d.found] == [("Value", 5)]
    d._exclude()
    _settle(w)
    assert w.table_model.excluded == {(5, "Value")}
    assert not OutlierDialog(w).found                     # excluded values are not tested again
    w.table_model.undo()
    assert not w.table_model.excluded
    _close(w)


def test_area_under_curve_per_group_and_subject():
    from explot.ui.auc_dialog import AucDialog
    rows = ["Genotype\tMouse\tTime\tGlucose"]
    for g, top in (("WT", 10), ("KO", 20)):
        for m in range(3):
            for t, f in zip([0, 15, 30, 60], [0.5, 1, 0.8, 0.5]):
                rows.append(f"{g}\t{g}{m}\t{t}\t{top * f + m}")
    w = _window("\n".join(rows) + "\n")
    w.graph_panel.kind.setCurrentText("XY")
    w.x_col.setCurrentText("Time")
    for i in range(w.y_cols.count()):
        it = w.y_cols.item(i)
        it.setCheckState(Qt.Checked if it.text() == "Glucose" else Qt.Unchecked)
    w.group_col.setCurrentText("Genotype")
    w.rep_col.setCurrentText("Mouse")
    _settle(w)
    d = AucDialog(w)
    wt = d.curve_df.set_index("Group").loc["WT"]
    # mean WT curve: 6, 11, 9, 6 at 0, 15, 30, 60 -> 15*(6+11)/2 + 15*(11+9)/2 + 30*(9+6)/2
    assert abs(wt["AUC"] - (127.5 + 150 + 225)) < 1e-9
    assert len(d.subj_df) == 6
    d.base.setCurrentText("First Y of each curve")
    assert abs(d.subj_df.set_index("Subject").loc["WT0", "AUC"] - (37.5 + 60 + 45)) < 1e-9
    n = len(w.book)
    d.make_sheet()
    assert len(w.book) == n + 1 and list(w.book[w.current_sheet].columns)[:3] == ["Group", "Subject", "AUC"]
    _close(w)


def test_tests_from_summary_values_and_many_t_tests():
    import numpy as np
    import pandas as pd
    from scipy import stats
    from statsmodels.stats.multitest import multipletests
    from PySide6.QtWidgets import QTableWidgetItem
    from explot.ui.summary_dialog import SummaryDialog
    from explot.ui.multi_t_dialog import MultiTDialog
    w = _window("Cond\tMean\tSD\nCtrl\t10\t1\nDrug A\t14\t2.5\nDrug B\t7.5\t0.8\n")
    w.graph_panel.kind.setCurrentText("Bar")
    w.x_col.setCurrentText("Cond")
    w.err_col.setCurrentText("SD")
    _settle(w)
    assert w.last_result is not None and w.last_result.groups == ["Ctrl", "Drug A", "Drug B"]   # SD is no value
    d = SummaryDialog(w)
    assert [d.table.item(i, 1).text() for i in range(3)] == ["10", "14", "7.5"]     # taken from the graph
    for i in range(3):
        d.table.setItem(i, 3, QTableWidgetItem("5"))
    d.run()
    assert "One-way ANOVA: F(2, 12) = 20.44" in d.out.toPlainText()
    _close(w)

    rng = np.random.default_rng(1)
    A = rng.lognormal(5, 0.25, (60, 3))
    B = rng.lognormal(5, 0.25, (60, 3))
    B[:8] *= 5
    df = pd.DataFrame(np.c_[A, B], columns=["A1", "A2", "A3", "B1", "B2", "B3"])
    df.insert(0, "Gene", [f"G{i}" for i in range(60)])
    w = _window(df.to_csv(sep="\t", index=False))
    d = MultiTDialog(w)
    d.run()
    p = [stats.ttest_ind(B[i], A[i], equal_var=False).pvalue for i in range(60)]
    assert np.allclose(d.res["P"], p)
    assert np.allclose(d.res["q (adjusted P)"], multipletests(p, method="fdr_tsbky")[1])
    assert np.allclose(d.res["log2 fold change"], np.log2(B.mean(1) / A.mean(1)))
    assert set(d.res.loc[d.res["Result"] == "Up", "Feature"]) <= {f"G{i}" for i in range(8)}
    d.to_sheet()
    assert w.current_sheet.startswith("t-tests of") and len(w.df) == 60
    _close(w)
    long = df.melt(id_vars="Gene", var_name="Rep", value_name="Val")
    long["Grp"] = long["Rep"].str[0]
    w = _window(long[["Gene", "Grp", "Val"]].to_csv(sep="\t", index=False))
    d = MultiTDialog(w)
    assert d.layout_box.currentIndex() == 1 and (d.l_a.currentText(), d.l_b.currentText()) == ("A", "B")
    d.run()
    assert np.allclose(d.res["P"], p)
    _close(w)


def test_replace_data_and_ddct():
    import pandas as pd
    import tempfile
    w = _window("Cond\tVal\nA\t1\nA\t2\nB\t5\nB\t6\n")
    w.graph_panel.kind.setCurrentText("Bar")
    _settle(w)
    w.table_model.set_excluded({(0, 1)})
    path = os.path.join(tempfile.mkdtemp(), "new.csv")
    pd.DataFrame({"Cond": list("AABBCC"), "Val": [10, 20, 50, 60, 7, 8]}).to_csv(path, index=False)
    assert w.replace_sheet_data(path)
    _settle(w)
    assert w.last_result.groups == ["A", "B", "C"] and not w.excluded.get(w.current_sheet)
    w.table_model.undo()
    _settle(w)
    assert w.last_result.groups == ["A", "B"] and w.excluded[w.current_sheet] == {(0, "Val")}
    _close(w)

    from explot.ui.ddct_dialog import DdctDialog
    rows = []
    for g, s_, x in [("Ctrl", "C1", 25.0), ("Ctrl", "C2", 25.2), ("Treated", "T1", 23.0), ("Treated", "T2", 23.2)]:
        for _ in range(3):
            rows += [(s_, g, "Detector", "GAPDH", 20.0 + (0.1 if s_.endswith("2") else 0)), (s_, g, "Detector", "GeneX", x)]
    rows.append(("T2", "Treated", "Detector", "GeneX", "Undetermined"))
    df = pd.DataFrame(rows, columns=["Sample Name", "Condition", "Instrument", "Target Name", "CT"])
    w = _window(df.to_csv(sep="\t", index=False))
    d = DdctDialog(w)
    assert (d.sample.currentText(), d.target.currentText(), d.ct.currentText(), d.group.currentText(),
            d.references(), d.control.currentText()) == ("Sample Name", "Target Name", "CT", "Condition",
                                                         ["GAPDH"], "Ctrl")
    d.run()
    r = d.res.set_index("Sample")
    assert abs(r.loc["T1", "ΔΔCt"] + 2.05) < 1e-9 and abs(r.loc["T1", "Fold change"] - 2 ** 2.05) < 1e-4
    assert abs(r.loc[["C1", "C2"], "ΔΔCt"].mean()) < 1e-12              # the control averages to 0
    assert "Undetermined" in d.notes.text() and "Livak" in d.methods
    # the same numbers as the qPCR tab, efficiency corrected per gene (Pfaffl)
    d.eff.cellWidget([d.eff.item(i, 0).text() for i in range(2)].index("GeneX"), 1).setValue(90.0)
    d.run()
    assert "ΔΔCt" not in d.res.columns and "Pfaffl" in d.methods
    want = 1.9 ** (25.1 - 23.0) / 2.0 ** (20.05 - 20.0)
    assert abs(d.res.set_index("Sample").loc["T1", "Fold change"] - want) < 1e-4
    d.to_sheet()
    assert w.current_sheet.startswith("ΔΔCt of") and len(w.df) == 4 and w.stats_panel.log.isChecked()
    _close(w)


def test_statistics_panel_greys_out_what_does_not_apply():
    """Only the settings used for the groups shown now are active, and the panel names the pipeline."""
    from explot.ui.main_window import MainWindow, SAMPLE
    from explot.core import stats as st
    w = MainWindow()
    w.load_file(str(SAMPLE))
    P = w.stats_panel
    try:
        w.open_sheet("Three conditions")
        _settle(w)
        assert P.anova.isEnabled() and P.posthoc.isEnabled() and not P.ttest.isEnabled()
        assert not P.grouped.isEnabled() and "3 groups → Welch's ANOVA → Dunnett's T3" in html.unescape(P.pipeline.text())
        levels = [str(v) for v in w.last_result.stats.tests_run and
                  [d.group for d in w.last_result.stats.descriptives]]
        w.graph_panel.x_order.set_state({"hidden": [levels[-1]]})       # untick one group: 2 groups left
        w.render()
        assert P.ttest.isEnabled() and P.alternative.isEnabled() and not P.anova.isEnabled()
        assert "2 groups → Welch's t-test" in html.unescape(P.pipeline.text()), P.pipeline.text()
        assert "2 groups" in P.anova.toolTip()
        w.open_sheet("Three groups × categories")
        _settle(w)
        P.apply({"grouped_analysis": st.GROUPED_TWO_WAY})
        _settle(w)
        assert P.grouped.isEnabled() and not P.anova.isEnabled() and not P.posthoc.isEnabled()
        assert "Two-way ANOVA → Tukey" in html.unescape(P.pipeline.text())
        P.enabled.setChecked(False)
        _settle(w)
        assert P.pipeline.isHidden() and P.ttest.isEnabled() and P.anova.isEnabled()
    finally:
        _close(w)


def test_every_statistics_setting_reaches_the_calculation():
    """Each setting of the Statistics panel arrives in the calculation (none dropped on the way)."""
    from explot.core import stats as st
    w = MainWindow()
    w.show()
    try:
        w.load_file(str(SAMPLE))
        app.processEvents()
        w.open_sheet("Three groups × categories")
        _settle(w)
        sp = w.stats_panel
        sp.apply({"grouped_analysis": st.GROUPED_TWO_WAY, "two_way_family": st.FAMILY_CATEGORY})
        _settle(w)
        got = w.last_result.stats.settings
        for key, value in sp.settings().items():
            if key not in ("ref_value", "control", "pairs") and value not in (None, ""):
                assert got.get(key) == value, (key, got.get(key), value)
        assert all("Šídák across" not in c.adjustment for c in w.last_result.stats.comparisons)
        assert sp.method.text().startswith("<b>Tukey</b>") and not sp.cmp_form.isRowVisible(sp.posthoc)
        sp.apply({"comparisons": st.COMPARE_CONTROL})
        _settle(w)
        assert sp.method.text().startswith("<b>Dunnett</b>")
        assert w.last_result.stats.comparisons[0].test.startswith("Dunnett")
        # the log scale: from a hint's action to the results, the saved state and back
        sp.apply({"log_scale": True})
        _settle(w)
        assert sp.log.isChecked() and w.last_result.stats.log_scale
        assert all(c.difference_name.startswith("Ratio") for c in w.last_result.stats.comparisons)
        state = sp.state()
        sp.apply({"log_scale": False})
        sp.set_state(state)
        assert sp.log.isChecked() and sp.settings()["log_scale"] is True
    finally:
        _close(w)


def test_partly_formatted_names_and_example_folder_protected():
    from unittest import mock
    from explot.labels import html as label_html
    from explot.ui import main_window as mw
    from explot.ui import label_editor
    w = _window()
    lst = w.data_panel.x_order if hasattr(w, "data_panel") else None
    lst = lst or next(o for o in w.findChildren(type(w.graph_panel.x_order)) if o.count())
    it = lst.item(0)
    with mock.patch.object(label_editor.LabelEditor, "exec", return_value=True), \
            mock.patch.object(label_editor.LabelEditor, "text", return_value="$\\mathit{At}$Phy"):
        lst.itemDoubleClicked.emit(it)                     # double-click opens the editor
    assert it.text() == "$\\mathit{At}$Phy"
    assert lst.state()["rename"][it.data(Qt.UserRole)] == "$\\mathit{At}$Phy"
    assert label_html(it.text()) == "<i>At</i>Phy"
    lst.grab()                                              # the delegate draws the formatted name
    _close(w)
    # the example data folder is part of the app: Save never writes there
    w = MainWindow()
    w.load_file(str(SAMPLE))
    _settle(w)
    assert mw.in_examples(SAMPLE) and not mw.in_examples(Path.home() / "x.explot")
    assert not mw.in_examples(w._start_dir())
    with tempfile.TemporaryDirectory() as d:
        target = os.path.join(d, "mine.explot")
        answers = iter([(str(SAMPLE.with_suffix(".explot")), ""), (target, "")])
        with mock.patch.object(mw.QFileDialog, "getSaveFileName", side_effect=lambda *a, **k: next(answers)), \
                mock.patch.object(mw.QMessageBox, "information") as info:
            assert w.save_project()
        assert info.called and os.path.exists(target) and not SAMPLE.with_suffix(".explot").exists()
        _close(w)


def test_point_symbols_and_folded_second_axis():
    import matplotlib.pyplot as plt
    import pandas as pd
    from explot.plotting import POINT_MARKERS, XY_MARKERS, Y2_MARKERS, PlotSpec, render
    assert len(POINT_MARKERS) >= 10 and set(POINT_MARKERS) <= set(XY_MARKERS) and set(POINT_MARKERS) <= set(Y2_MARKERS)
    df = pd.DataFrame({"x": [1, 2, 3, 1, 2, 3], "g": list("aaabbb"), "v": [1, 2, 3, 2, 3, 4.0]})
    for name, code in POINT_MARKERS.items():
        fig = plt.figure()
        render(df, PlotSpec(kind="XY", x="x", y=["v"], group="g", xy_markers=name), fig)
        assert all(ln.get_marker() == code for ln in fig.axes[0].lines if ln.get_marker() not in ("None", "", "_"))
        plt.close(fig)
    w = _window("x\ta\tb\n1\t1\t10\n2\t2\t20\n3\t3\t30\n")
    gp = w.graph_panel
    gp.kind.setCurrentText("XY two Y axes")
    app.processEvents()
    assert gp.y2_box.isEnabled() and not gp.y2_box.isChecked()        # rarely used: folded
    gp.y2_box.setChecked(True)
    gp.kind.setCurrentText("Bar")
    app.processEvents()
    assert not gp.y2_box.isEnabled() and not gp.y2_box.isChecked()    # greyed: folded away
    gp.kind.setCurrentText("XY two Y axes")
    app.processEvents()
    assert gp.y2_box.isChecked()                                      # as the user left it
    _close(w)


def test_sizes_in_cm_or_inches():
    from explot.ui import lengths
    w = _window()
    gp = w.graph_panel
    try:
        lengths.set_unit("in", remember=False)
        assert gp.width.text() == "1.50" and gp.size_unit.currentText() == "in"      # the unit: beside it
        assert "cm" in gp.size_inch.text()                  # the other unit beside it
        gp.width.lineEdit().setText("2 in")
        gp.width.interpretText()
        assert abs(gp.width.value() - 5.08) < 1e-6          # stored in cm
        assert abs(gp.state()["width"] - 5.08) < 1e-6
        gp.width.stepBy(1)
        assert gp.width.text() == "2.05"
        gp.height.lineEdit().setText("1,25")               # decimal comma
        gp.height.interpretText()
        assert abs(gp.height.value() - 3.175) < 1e-6
        lengths.set_unit("cm", remember=False)
        assert gp.width.text() == "5.21" and gp.size_unit.currentText() == "cm"
        assert w.figure_page.gap.text() == "0.30 cm"          # no unit choice beside it: the unit inside
    finally:
        lengths.set_unit("cm", remember=False)
        _close(w)


def test_calculated_column_follows_edits_renames_and_plates():
    from explot.ui import formula_dialog as fd
    w = _window("Sample\tFirefly\tRenilla\na\t10\t2\nb\t20\t5\n")

    def answer(name, expr):
        def run(dlg):
            dlg.name.setText(name)
            dlg.expr.setText(expr)
            return dlg.buttons.button(dlg.buttons.StandardButton.Ok).isEnabled()
        return run
    old = fd.FormulaDialog.exec
    try:
        fd.FormulaDialog.exec = answer("Ratio", "Firefly / Renilla * 100")
        w.calculate_column()
        _settle(w)
        df = w.book[w.current_sheet]
        assert df["Ratio"].tolist() == [500.0, 400.0]
        w.table_model.setData(w.table_model.index(0, 1), "30")            # a value changed: Ratio follows
        _settle(w)
        assert w.book[w.current_sheet]["Ratio"].tolist() == [1500.0, 400.0]
        w.table_model.rename_column(2, "Renilla luc")                     # the formula follows the new name
        _settle(w)
        sheet = w.current_sheet
        assert w.formulas[sheet] == {"Ratio": "Firefly / [Renilla luc] * 100"}
        assert w.project_state()["formulas"][sheet] == {"Ratio": "Firefly / [Renilla luc] * 100"}
        # a plate sheet's new data (put_sheet) gets the calculated column too
        import pandas as pd
        w.put_sheet(sheet, pd.DataFrame({"Sample": ["a"], "Firefly": [8.0], "Renilla luc": [4.0]}), quiet=True)
        _settle(w)
        assert w.book[sheet]["Ratio"].tolist() == [200.0]
        fd.FormulaDialog.exec = answer("Bad", "Firefly / Nothing")         # unknown column: OK stays off
        w.calculate_column()
        assert "Bad" not in w.book[sheet].columns
    finally:
        fd.FormulaDialog.exec = old
    _close(w)


def test_untick_second_axis_gives_one_axis():
    """Unticking the series of the right axis (Format › Second Y axis) leaves one Y axis: an XY graph, and
    the next guess keeps it."""
    import pandas as pd
    from PySide6.QtCore import Qt
    w = MainWindow()
    x = [0, 1, 2, 3, 4, 5] * 2
    df = pd.DataFrame({"Time": x, "Series": ["OD"] * 6 + ["GFP"] * 6,
                       "Value": [0.1, 0.2, 0.4, 0.8, 1.2, 1.5, 100, 900, 4000, 9000, 20000, 30000]})
    w.new_sheet(df, "Two scales")
    app.processEvents()
    gp = w.graph_panel
    gp.kind.setCurrentText("XY two Y axes")
    gp.kind.textActivated.emit("XY two Y axes")
    w.render()
    app.processEvents()
    gp.set_y2_series(["OD", "GFP"])
    gp.y2_list.item(1).setCheckState(Qt.Checked)
    w.render()
    app.processEvents()
    assert gp._y2_wanted == ["GFP"] and len(w.fig.axes) >= 2
    gp.y2_list.item(1).setCheckState(Qt.Unchecked)
    w.render()
    app.processEvents()
    assert gp.kind.currentText() == "XY" and w._kind_by_user == "XY"
    assert len([a for a in w.fig.axes if a.get_visible() and a.has_data()]) == 1
    w._dirty = False
    w.close()



def test_label_editor_formats_the_selected_letters():
    from explot.ui.label_editor import LabelEditor
    d = LabelEditor("$\\mathit{Mp}$PIF\\n(1-423)")
    assert d.rich_mode and d.rich.toPlainText() == "MpPIF\n(1-423)"

    def select(word):
        d.rich.setTextCursor(d.rich.document().find(word))
    select("PIF")
    d.toggle("b")
    assert d.text() == "$\\mathit{Mp}\\mathbf{PIF}$\\n(1-423)"
    d.toggle("b")                                           # pressed again: off
    select("Mp")
    d.toggle("i")
    select("423")
    d.toggle("^")
    assert d.text() == "MpPIF\\n(1-$^{423}$)"
    d.close()
    d = LabelEditor("$\\frac{1}{2}$ x")                      # not shown as text: edited as code
    assert not d.rich_mode and d.show_code.isChecked() and d.text() == "$\\frac{1}{2}$ x"
    d.close()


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
