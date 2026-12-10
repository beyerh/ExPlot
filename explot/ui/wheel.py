"""Scrolling a panel must not change settings by accident.

Combo boxes, spin boxes and sliders react to the mouse wheel only after they were clicked
(have keyboard focus).  Otherwise the wheel event goes to the parent, so the panel scrolls.
"""

from PySide6.QtCore import QEvent, QObject, Qt
from PySide6.QtWidgets import QAbstractSpinBox, QComboBox, QSlider

_GUARDED = (QComboBox, QAbstractSpinBox, QSlider)


class WheelGuard(QObject):
    def eventFilter(self, obj, event):
        if event.type() == QEvent.Wheel and isinstance(obj, _GUARDED):
            if obj.focusPolicy() == Qt.WheelFocus:
                obj.setFocusPolicy(Qt.StrongFocus)     # the wheel must not give focus either
            if not obj.hasFocus():
                event.ignore()      # Qt then passes it on to the parent (the scroll area)
                return True
        return False


def install(app):
    guard = WheelGuard(app)
    app.installEventFilter(guard)
    return guard
