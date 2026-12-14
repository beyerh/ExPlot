"""The data of a sheet: an editable Qt table on a pandas DataFrame.

Every change (typing, paste, clear, rows and columns) goes through ``DataFrameModel.change``, which
keeps an undo step (a copy of the frame; sheets are small) and emits ``edited``: the window then
stores the frame in the book, redraws and marks the project as changed.  Columns hold numbers while
everything in them is a number; typing text into a number column makes it a text column.
"""

import numpy as np
import pandas as pd
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QKeySequence
from PySide6.QtWidgets import QAbstractItemDelegate, QApplication, QInputDialog, QMenu, QTableView

from ..core.dataio import _number, cells_from_text

UNDO_STEPS = 50


def _empty(v):
    return v is None or (isinstance(v, float) and np.isnan(v)) or (isinstance(v, str) and not v.strip())


def _value(text):
    """Typed or pasted text -> number, text or NaN."""
    if _empty(text):
        return np.nan
    n = _number(text)
    return n if n is not None else str(text).strip()


def _settle(df, cols):
    """Columns that now hold only numbers become numeric; others keep their text."""
    for c in cols:
        s = df[c]
        if pd.api.types.is_numeric_dtype(s):
            continue
        vals = [v for v in s if not _empty(v)]
        if all(isinstance(v, (int, float, np.number)) and not isinstance(v, bool) for v in vals):
            df[c] = pd.to_numeric(s.map(lambda v: np.nan if _empty(v) else v), errors="coerce")


class DataFrameModel(QAbstractTableModel):
    """``excluded``: cells (row, column name) whose values stay in the table but are left out of graphs,
    statistics and fits (shown grey and italic; Prism calls them excluded values).  Row and column
    changes move them along; a value typed into an excluded cell is included again."""
    edited = Signal(str)            # what changed (for the status bar); the frame is self.frame()

    def __init__(self, df=None, parent=None):
        super().__init__(parent)
        self._df = df if df is not None else pd.DataFrame()
        self.excluded = frozenset()
        self.undo_stack, self.redo_stack = [], []
        self.pending_rename = None
        self.formulas = {}          # column -> formula of the calculated columns (kept by the window)

    def set_frame(self, df, excluded=()):
        self.beginResetModel()
        self._df = df if df is not None else pd.DataFrame()
        self.excluded = frozenset((int(r), str(c)) for r, c in excluded)
        self.undo_stack, self.redo_stack = [], []
        self.endResetModel()

    def is_excluded(self, row, col):
        return (row, str(self._df.columns[col])) in self.excluded

    def frame(self):
        return self._df

    # ------------------------------------------------------------------ Qt model
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self._df.columns)

    def flags(self, index):
        f = super().flags(index)
        return f | Qt.ItemIsEditable if index.isValid() else f

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        value = self._df.iat[index.row(), index.column()]
        if role in (Qt.FontRole, Qt.ForegroundRole, Qt.ToolTipRole) and self.excluded \
                and self.is_excluded(index.row(), index.column()) and not _empty(value):
            if role == Qt.FontRole:
                from PySide6.QtGui import QFont
                f = QFont()
                f.setItalic(True)
                f.setStrikeOut(True)
                return f
            if role == Qt.ForegroundRole:
                from PySide6.QtGui import QColor
                return QColor(150, 150, 150)
            return "Excluded: kept here, left out of graphs, statistics and fits"
        if role in (Qt.DisplayRole, Qt.EditRole):
            if _empty(value):
                return ""
            if isinstance(value, (float, np.floating)):
                return f"{value:.6g}" if role == Qt.DisplayRole else format(float(value), ".15g")
            return str(value)
        if role == Qt.TextAlignmentRole:
            if isinstance(value, (int, float, np.number)) and not isinstance(value, bool):
                return int(Qt.AlignRight | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        old = self._df.iat[index.row(), index.column()]
        new = _value(value)
        if (_empty(old) and _empty(new)) or (not _empty(old) and str(old) == str(new)):
            return False
        self.set_cells([(index.row(), index.column(), value)], "Cell changed")
        return True

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if orientation == Qt.Horizontal and 0 <= section < len(self._df.columns):
            f = self.formulas.get(str(self._df.columns[section]))
            if f and role == Qt.ToolTipRole:
                return f"Calculated: {f}\n(right-click › Calculate a column… to change it)"
            if f and role == Qt.FontRole:
                from PySide6.QtGui import QFont
                font = QFont()
                font.setItalic(True)
                return font
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal:
            return str(self._df.columns[section])
        return str(section + 1)

    # ------------------------------------------------------------------ changes
    def _replace(self, df, excluded=None):
        """Show ``df``: cells refresh in place when the shape and columns stay (the cursor stays)."""
        if excluded is not None:
            self.excluded = frozenset(excluded)
        if df.shape == self._df.shape and list(df.columns) == list(self._df.columns):
            self._df = df
            if len(df) and len(df.columns):
                self.dataChanged.emit(self.index(0, 0), self.index(len(df) - 1, len(df.columns) - 1))
        else:
            self.beginResetModel()
            self._df = df
            self.endResetModel()

    def change(self, fn, what, moved=None):
        """Run ``fn(frame) -> frame`` as one undoable step; ``moved(excluded) -> excluded`` follows rows
        and columns that move (default: excluded cells stay where they are)."""
        before = (self._df.copy(), self.excluded)
        out = fn(self._df.copy())
        ex = frozenset(moved(set(self.excluded))) if moved else self.excluded
        df = out if out is not None else before[0]
        names = {str(c) for c in df.columns}
        ex = frozenset((r, c) for r, c in ex if c in names and 0 <= r < len(df))
        self._replace(df, ex)
        self.undo_stack.append(before)
        del self.undo_stack[:-UNDO_STEPS]
        self.redo_stack.clear()
        self.edited.emit(what)

    def undo(self):
        if not self.undo_stack:
            return False
        self.redo_stack.append((self._df, self.excluded))
        self._replace(*self.undo_stack.pop())
        self.edited.emit("Undone")
        return True

    def redo(self):
        if not self.redo_stack:
            return False
        self.undo_stack.append((self._df, self.excluded))
        self._replace(*self.redo_stack.pop())
        self.edited.emit("Redone")
        return True

    def set_excluded(self, cells, exclude=True, what=None):
        """Exclude (or include again) the values of ``cells`` [(row, column index)]; empty cells are skipped."""
        keys = {(r, str(self._df.columns[c])) for r, c in cells
                if 0 <= c < len(self._df.columns) and 0 <= r < len(self._df) and not _empty(self._df.iat[r, c])}
        if not keys:
            return 0
        new = (set(self.excluded) | keys) if exclude else (set(self.excluded) - keys)
        if new == set(self.excluded):
            return 0
        n = len(keys)
        self.change(lambda df: df, what or (f"{n} value{'s' if n != 1 else ''} "
                                            + ("excluded" if exclude else "included again")),
                    moved=lambda _ex: new)
        if len(self._df) and len(self._df.columns):
            self.dataChanged.emit(self.index(0, 0), self.index(len(self._df) - 1, len(self._df.columns) - 1))
        return n

    def set_cells(self, cells, what="Cells changed"):
        """cells: [(row, column, text)]; rows and columns past the end are added."""
        def fn(df):
            rows = max((r for r, _, _ in cells), default=-1) + 1
            cols = max((c for _, c, _ in cells), default=-1) + 1
            df = _grow(df, rows, cols)
            touched = set()
            for r, c, text in cells:
                col = df.columns[c]
                v = _value(text)
                numeric = pd.api.types.is_numeric_dtype(df[col])
                if numeric and isinstance(v, str):
                    df[col] = df[col].astype(object)           # text typed into numbers: a text column
                elif numeric and not pd.api.types.is_float_dtype(df[col]):
                    df[col] = df[col].astype(float)            # whole numbers that may get decimals or gaps
                df.iat[r, c] = v
                touched.add(col)
            _settle(df, touched)
            return df
        typed = {(r, str(self._df.columns[c])) for r, c, _ in cells if c < len(self._df.columns)}
        self.change(fn, what, moved=lambda ex: ex - typed)       # a new value counts again

    def paste(self, text, row, col, fill=None):
        """Paste tab-separated ``text`` with its top-left cell at (row, col). One value and a selection
        (``fill`` = [(row, col)]) fills every selected cell."""
        grid = cells_from_text(text)
        if not grid:
            return 0
        df = self._df
        if not fill and (row, col) == (0, 0) and df.map(_empty).all().all() and \
                all(str(c).startswith("Column ") for c in df.columns):
            from ..core.dataio import frame_from_text    # an empty new table: names and numbers as pasted
            new = frame_from_text(text)
            self.change(lambda _df: new, f"Pasted {len(new)} rows × {len(new.columns)} columns",
                        moved=lambda ex: set())
            return new.size
        if fill and len(grid) == 1 and len(grid[0]) == 1:
            cells = [(r, c, grid[0][0]) for r, c in fill]
        else:
            cells = [(row + i, col + j, v) for i, line in enumerate(grid) for j, v in enumerate(line)]
        self.set_cells(cells, f"Pasted {len(cells)} cell{'s' if len(cells) != 1 else ''}")
        return len(cells)

    def clear_cells(self, cells):
        self.set_cells([(r, c, "") for r, c in cells], "Cleared")

    def insert_rows(self, at, n=1):
        def fn(df):
            blank = pd.DataFrame({c: [np.nan] * n for c in df.columns}).astype(
                {c: (df[c].dtype if pd.api.types.is_numeric_dtype(df[c]) else object) for c in df.columns})
            return pd.concat([df.iloc[:at], blank, df.iloc[at:]], ignore_index=True)
        self.change(fn, f"{n} row{'s' if n != 1 else ''} added",
                    moved=lambda ex: {(r + n if r >= at else r, c) for r, c in ex})

    def delete_rows(self, rows):
        gone = sorted(set(rows))
        self.change(lambda df: df.drop(index=df.index[gone]).reset_index(drop=True),
                    f"{len(gone)} row{'s' if len(gone) != 1 else ''} deleted",
                    moved=lambda ex: {(r - sum(g < r for g in gone), c) for r, c in ex if r not in gone})

    def insert_column(self, at, name=None):
        def fn(df):
            df.insert(at, name or _free_name(df), np.nan)
            return df
        self.change(fn, "Column added")

    def delete_columns(self, cols):
        names = [self._df.columns[c] for c in sorted(set(cols))]
        self.change(lambda df: df.drop(columns=names), f"Column{'s' if len(names) != 1 else ''} deleted")

    def rename_column(self, c, name):
        old = self._df.columns[c]
        name = name.strip()
        if not name or name == str(old):
            return False
        if name in [str(x) for x in self._df.columns]:
            raise ValueError(f"There is already a column '{name}'.")
        self.pending_rename = (str(old), name)       # read by the window while it handles ``edited``
        try:
            self.change(lambda df: df.rename(columns={old: name}), f"Column '{old}' renamed to '{name}'",
                        moved=lambda ex: {(r, name if c == str(old) else c) for r, c in ex})
        finally:
            self.pending_rename = None
        return True


def _free_name(df):
    taken = {str(c) for c in df.columns}
    for j in range(26 * 27):
        name = f"Column {chr(65 + j)}" if j < 26 else f"Column {j + 1}"
        if name not in taken:
            return name
    return f"Column {len(taken) + 1}"


def _grow(df, rows, cols):
    """Add empty rows and columns so the frame has at least ``rows`` × ``cols``."""
    while len(df.columns) < cols:
        df[_free_name(df)] = np.nan
    if len(df) < rows:
        extra = pd.DataFrame({c: [np.nan] * (rows - len(df)) for c in df.columns})
        extra = extra.astype({c: (df[c].dtype if pd.api.types.is_numeric_dtype(df[c]) else object)
                              for c in df.columns})
        df = pd.concat([df, extra], ignore_index=True)
    return df


def _cell(value):
    """A value as text for the clipboard: numbers at full precision, empty cells empty."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    if isinstance(value, (float, np.floating)):
        return format(float(value), ".15g")
    return str(value).replace("\t", " ").replace("\r", " ").replace("\n", " ")


class DataTable(QTableView):
    calculate = Signal(str)         # 'Calculate a column…': the column chosen (a calculated one) or ""

    """The data of a sheet: type to change a cell, paste blocks from Excel or Prism, Delete clears.
    Copy (Ctrl+C or right-click) gives tab-separated text that pastes into Excel, Prism or Numbers."""

    KEYS = (QKeySequence.Copy, QKeySequence.Cut, QKeySequence.Paste, QKeySequence.Undo, QKeySequence.Redo,
            QKeySequence.Delete, QKeySequence.SelectAll)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._menu)
        self.setEditTriggers(QTableView.DoubleClicked | QTableView.EditKeyPressed | QTableView.AnyKeyPressed)
        self.horizontalHeader().sectionDoubleClicked.connect(self.rename_column)
        self.horizontalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.horizontalHeader().customContextMenuRequested.connect(
            lambda p: self._menu(p, column=self.horizontalHeader().logicalIndexAt(p),
                                 widget=self.horizontalHeader()))
        self.verticalHeader().setContextMenuPolicy(Qt.CustomContextMenu)
        self.verticalHeader().customContextMenuRequested.connect(
            lambda p: self._menu(p, row=self.verticalHeader().logicalIndexAt(p), widget=self.verticalHeader()))

    def frame(self):
        m = self.model()
        return m.frame() if m is not None and hasattr(m, "frame") else pd.DataFrame()

    # ------------------------------------------------------------------ copy
    def tsv(self, rows=None, cols=None, header=True):
        df = self.frame()
        rows = range(len(df)) if rows is None else rows
        cols = range(len(df.columns)) if cols is None else cols
        out = ["\t".join(_cell(df.columns[c]) for c in cols)] if header else []
        out += ["\t".join(_cell(df.iat[r, c]) for c in cols) for r in rows]
        return "\n".join(out)

    def _selected(self):
        idx = self.selectedIndexes()
        if not idx:
            return None, None
        return sorted({i.row() for i in idx}), sorted({i.column() for i in idx})

    def copy_selection(self, header=None):
        """The selected cells (the rectangle around them); with the column names if whole columns are
        selected or ``header`` is True. Nothing selected: the whole table."""
        rows, cols = self._selected()
        if rows is None:
            return self.copy_all()
        if header is None:
            header = len(rows) == len(self.frame())
        QApplication.clipboard().setText(self.tsv(rows, cols, header))
        return len(rows), len(cols)

    def copy_all(self):
        df = self.frame()
        QApplication.clipboard().setText(self.tsv())
        return len(df), len(df.columns)

    # ------------------------------------------------------------------ edit
    def _anchor(self):
        cur = self.currentIndex()
        rows, cols = self._selected()
        if rows:
            return rows[0], cols[0]
        return (cur.row(), cur.column()) if cur.isValid() else (0, 0)

    def paste(self):
        text = QApplication.clipboard().text()
        if not text.strip():
            return 0
        r, c = self._anchor()
        cells = [(i.row(), i.column()) for i in self.selectedIndexes()]
        return self.model().paste(text, r, c, fill=cells if len(cells) > 1 else None)

    def toggle_excluded(self):
        """Ctrl+Shift+X: exclude the selected values, or include them again if all are excluded."""
        m = self.model()
        cells = [(i.row(), i.column()) for i in self.selectedIndexes()]
        if not cells:
            return 0
        return m.set_excluded(cells, not all(m.is_excluded(r, c) for r, c in cells))

    def clear_selection_cells(self):
        cells = [(i.row(), i.column()) for i in self.selectedIndexes()]
        if cells:
            self.model().clear_cells(cells)

    def cut(self):
        self.copy_selection()
        self.clear_selection_cells()

    def selected_rows(self):
        return sorted({i.row() for i in self.selectedIndexes()}) or (
            [self.currentIndex().row()] if self.currentIndex().isValid() else [])

    def selected_columns(self):
        return sorted({i.column() for i in self.selectedIndexes()}) or (
            [self.currentIndex().column()] if self.currentIndex().isValid() else [])

    def rename_column(self, c):
        m = self.model()
        if not 0 <= c < m.columnCount():
            return
        old = str(m.frame().columns[c])
        name, ok = QInputDialog.getText(self, "Rename column", "Column name:", text=old)
        if ok:
            try:
                m.rename_column(c, name)
            except ValueError as e:
                from PySide6.QtWidgets import QMessageBox
                QMessageBox.warning(self, "Rename column", str(e))

    def closeEditor(self, editor, hint):
        # Enter after typing a value moves down a row, as in a spreadsheet (adding a row at the end)
        enter = hint == QAbstractItemDelegate.EndEditHint.SubmitModelCache
        super().closeEditor(editor, QAbstractItemDelegate.EndEditHint.NoHint if enter else hint)
        if enter:
            cur, m = self.currentIndex(), self.model()
            if cur.isValid():
                if cur.row() == m.rowCount() - 1:
                    m.insert_rows(m.rowCount(), 1)
                self.setCurrentIndex(m.index(cur.row() + 1, cur.column()))

    def event(self, e):
        # the table's own copy, paste and undo win over the window's shortcuts while it has the focus
        if e.type() == e.Type.ShortcutOverride and any(e.matches(k) for k in self.KEYS) \
                and self.state() != QTableView.EditingState:
            e.accept()
            return True
        return super().event(e)

    def keyPressEvent(self, e):
        if self.state() != QTableView.EditingState:
            m = self.model()
            if e.matches(QKeySequence.Copy):
                return self.copy_selection()
            if e.matches(QKeySequence.Cut):
                return self.cut()
            if e.matches(QKeySequence.Paste):
                return self.paste()
            if e.matches(QKeySequence.Undo):
                return m.undo()
            if e.matches(QKeySequence.Redo):
                return m.redo()
            if e.key() in (Qt.Key_Delete, Qt.Key_Backspace):
                return self.clear_selection_cells()
            if e.key() == Qt.Key_X and e.modifiers() & (Qt.ControlModifier | Qt.MetaModifier) \
                    and e.modifiers() & Qt.ShiftModifier:
                return self.toggle_excluded()
            if e.key() in (Qt.Key_Return, Qt.Key_Enter) and self.currentIndex().isValid():
                cur = self.currentIndex()                         # Enter: down a cell, adding a row at the end
                if cur.row() == m.rowCount() - 1:
                    m.insert_rows(m.rowCount(), 1)
                self.setCurrentIndex(m.index(cur.row() + 1, cur.column()))
                return
        super().keyPressEvent(e)

    def _menu(self, pos, row=None, column=None, widget=None):
        m = self.model()
        rows, cols = self.selected_rows(), self.selected_columns()
        if row is not None and row >= 0 and row not in rows:
            rows = [row]
        if column is not None and column >= 0 and column not in cols:
            cols = [column]
        menu = QMenu(self)
        has = bool(self.selectedIndexes())
        a = menu.addAction("Copy selection", self.copy_selection)
        a.setEnabled(has)
        a = menu.addAction("Copy selection with column names", lambda: self.copy_selection(True))
        a.setEnabled(has)
        menu.addAction("Copy whole table", self.copy_all)
        menu.addAction("Paste", self.paste).setEnabled(bool(QApplication.clipboard().text().strip()))
        a = menu.addAction("Clear cells", self.clear_selection_cells)
        a.setEnabled(has)
        menu.addSeparator()
        cells = [(i.row(), i.column()) for i in self.selectedIndexes()]
        if row is not None and row >= 0 and not has:
            cells = [(row, c) for c in range(m.columnCount())]
        if column is not None and column >= 0 and not has:
            cells = [(r, column) for r in range(m.rowCount())]
        some_in = any(not m.is_excluded(r, c) for r, c in cells)
        some_out = any(m.is_excluded(r, c) for r, c in cells)
        a = menu.addAction("Exclude values (keep them, but leave them out)", lambda: m.set_excluded(cells, True))
        a.setEnabled(bool(cells) and some_in)
        a = menu.addAction("Include values again", lambda: m.set_excluded(cells, False))
        a.setEnabled(bool(cells) and some_out)
        menu.addSeparator()
        first = rows[0] if rows else m.rowCount()
        menu.addAction("Insert row above", lambda: m.insert_rows(first, 1))
        menu.addAction("Insert row below", lambda: m.insert_rows((rows[-1] + 1) if rows else m.rowCount(), 1))
        menu.addAction("Add 10 rows at the end", lambda: m.insert_rows(m.rowCount(), 10))
        a = menu.addAction(f"Delete row{'s' if len(rows) > 1 else ''}", lambda: m.delete_rows(rows))
        a.setEnabled(bool(rows) and len(rows) < m.rowCount())
        menu.addSeparator()
        left = cols[0] if cols else m.columnCount()
        menu.addAction("Insert column left", lambda: m.insert_column(left))
        menu.addAction("Insert column right", lambda: m.insert_column((cols[-1] + 1) if cols else m.columnCount()))
        a = menu.addAction("Rename column…", lambda: self.rename_column(cols[0]))
        a.setEnabled(len(cols) == 1)
        a = menu.addAction(f"Delete column{'s' if len(cols) > 1 else ''}", lambda: m.delete_columns(cols))
        a.setEnabled(bool(cols) and len(cols) < m.columnCount())
        calc = [str(m.frame().columns[c]) for c in cols if str(m.frame().columns[c]) in m.formulas]
        menu.addAction("Change the formula…" if calc else "Calculate a column…",
                       lambda: self.calculate.emit(calc[0] if calc else ""))
        menu.addSeparator()
        menu.addAction("Undo", m.undo).setEnabled(bool(m.undo_stack))
        menu.addAction("Redo", m.redo).setEnabled(bool(m.redo_stack))
        menu.addAction("Select all", self.selectAll)
        menu.exec((widget or self.viewport()).mapToGlobal(pos))
