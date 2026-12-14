"""Choose which sheets of an Excel file to open or add: a list of checkboxes, all ticked at first."""

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QDialog, QDialogButtonBox, QHBoxLayout, QLabel, QListWidget, QListWidgetItem,
                               QPushButton, QVBoxLayout)


class SheetPicker(QDialog):
    def __init__(self, parent, file_name, sheets, sizes=None, action="Open"):
        super().__init__(parent)
        self.setWindowTitle(f"{action} sheets")
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"<b>{file_name}</b> has {len(sheets)} sheets. Which ones do you need?"))
        self.list = QListWidget()
        for s in sheets:
            text = str(s)
            if sizes and s in sizes:
                rows, cols = sizes[s]
                text += f"   ({rows} row{'s' if rows != 1 else ''} × {cols} column{'s' if cols != 1 else ''})"
            it = QListWidgetItem(text)
            it.setData(Qt.UserRole, s)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked)
            self.list.addItem(it)
        self.list.itemChanged.connect(self._update)
        self.list.itemDoubleClicked.connect(self._toggle)
        lay.addWidget(self.list)
        row = QHBoxLayout()
        for label, state in (("Select all", Qt.Checked), ("Select none", Qt.Unchecked)):
            b = QPushButton(label)
            b.setAutoDefault(False)
            b.clicked.connect(lambda _=False, st=state: self._set_all(st))
            row.addWidget(b)
        row.addStretch(1)
        lay.addLayout(row)
        self.buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        self.ok = self.buttons.button(QDialogButtonBox.Ok)
        self.action = action
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        lay.addWidget(self.buttons)
        self.resize(420, min(560, 170 + 24 * len(sheets)))
        self._update()

    def _toggle(self, it):
        it.setCheckState(Qt.Unchecked if it.checkState() == Qt.Checked else Qt.Checked)

    def _set_all(self, state):
        for i in range(self.list.count()):
            self.list.item(i).setCheckState(state)

    def chosen(self):
        return [self.list.item(i).data(Qt.UserRole) for i in range(self.list.count())
                if self.list.item(i).checkState() == Qt.Checked]

    def _update(self, *_):
        n = len(self.chosen())
        self.ok.setEnabled(n > 0)
        self.ok.setText(f"{self.action} {n} sheet{'s' if n != 1 else ''}" if n else self.action)


def choose_sheets(parent, file_name, sheets, sizes=None, action="Open"):
    """The sheets ticked, in file order; None if cancelled. One sheet: no question."""
    if len(sheets) <= 1:
        return list(sheets)
    dlg = SheetPicker(parent, file_name, sheets, sizes, action)
    return dlg.chosen() if dlg.exec() == QDialog.Accepted else None
