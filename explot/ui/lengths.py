"""Length fields in cm or inches. The value of a field is always in cm (settings, projects and drawing
stay in cm); the unit, one choice for the whole app, only changes what is shown and typed."""
import weakref

from PySide6.QtCore import QSettings
from PySide6.QtGui import QValidator
from PySide6.QtWidgets import QComboBox, QDoubleSpinBox, QSizePolicy

UNITS = ["cm", "in"]
CM_PER_INCH = 2.54
_boxes = weakref.WeakSet()
_combos = weakref.WeakSet()
_listeners = []                 # (weak reference to an owner, callback): run when the unit changes
_unit = None


def on_change(owner, callback):
    """Call ``callback()`` when the unit changes, as long as ``owner`` exists."""
    _listeners.append((weakref.ref(owner), callback))


def unit():
    global _unit
    if _unit is None:
        u = QSettings("ExPlot", "ExPlot1").value("length_unit", "cm")
        _unit = u if u in UNITS else "cm"
    return _unit


def set_unit(u, remember=True):
    """Show every length field (and unit choice) in ``u``; remember it for the next start."""
    global _unit
    if u not in UNITS:
        return
    _unit = u
    if remember:
        QSettings("ExPlot", "ExPlot1").setValue("length_unit", u)
    for b in list(_boxes):
        try:
            b.refresh()
        except RuntimeError:            # its window was closed
            _boxes.discard(b)
    for c in list(_combos):
        try:
            if c.currentText() != u:
                c.blockSignals(True)
                c.setCurrentText(u)
                c.blockSignals(False)
        except RuntimeError:
            _combos.discard(c)
    _listeners[:] = [(o, f) for o, f in _listeners if o() is not None]
    for o, f in list(_listeners):
        try:
            f()
        except RuntimeError:
            _listeners.remove((o, f))


def fmt(cm, digits=2):
    """'3.81 cm' or '1.50 in'."""
    return f"{cm / CM_PER_INCH:.{digits}f} in" if unit() == "in" else f"{cm:.{digits}f} cm"


def unit_combo():
    """cm / in choice; all of them and all length fields follow it."""
    c = QComboBox()
    c.addItems(UNITS)
    c.setSizeAdjustPolicy(QComboBox.AdjustToContents)
    c.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
    c.setCurrentText(unit())
    c.setToolTip("Enter sizes in centimetres or inches (for the whole app; projects keep cm).")
    c.currentTextChanged.connect(set_unit)
    _combos.add(c)
    return c


class LengthBox(QDoubleSpinBox):
    """A length in cm, shown and typed in the app's unit. step: in cm (inches step by about the same)."""

    def __init__(self, minimum, maximum, value, step=0.1, parent=None):
        super().__init__(parent)
        self.setDecimals(4)                       # 1.55 in = 3.937 cm is kept exactly
        self.setRange(minimum, maximum)
        self._step = step
        self.setValue(value)
        _boxes.add(self)
        self.refresh()

    def refresh(self):
        inch = unit() == "in"
        self.setSingleStep(round(self._step / CM_PER_INCH * 20) / 20 * CM_PER_INCH or 0.05 * CM_PER_INCH
                           if inch else self._step)
        self.setSuffix(" in" if inch else " cm")      # also redraws the text

    def textFromValue(self, v):
        return f"{v / CM_PER_INCH:.2f}" if unit() == "in" else f"{v:.2f}"

    def valueFromText(self, text):
        t = text.replace(self.suffix(), "").strip().replace(",", ".")
        x = float(t)
        return x * CM_PER_INCH if unit() == "in" else x

    def validate(self, text, pos):
        t = text.replace(self.suffix(), "").strip().replace(",", ".")
        if t in ("", ".", "-"):
            return QValidator.Intermediate, text, pos
        try:
            v = self.valueFromText(text)
        except ValueError:
            return QValidator.Invalid, text, pos
        return (QValidator.Acceptable if self.minimum() <= v <= self.maximum() else QValidator.Intermediate,
                text, pos)
