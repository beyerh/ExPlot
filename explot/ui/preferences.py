"""Preferences: settings of the app itself (not of a graph; those go in the saved default style)."""

from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QLabel, QVBoxLayout,
)

UI_SCALES = ["90%", "100%", "110%", "125%", "150%"]
ZOOMS = ["75%", "100%", "125%", "150%", "200%"]
DPIS = ["150 dpi", "300 dpi", "600 dpi", "1200 dpi"]

DEFAULTS = {"start_kind": "Bar", "start_maximized": False, "ui_scale": "100%", "zoom": "125%", "dpi": "300 dpi",
            "check_updates": True, "skipped_version": ""}


def get(settings, key):
    v = settings.value(f"prefs/{key}", DEFAULTS[key])
    if isinstance(DEFAULTS[key], bool):
        return v in (True, "true", "1", 1)
    return str(v)


def dpi(settings):
    """Resolution of exported and copied images (PNG, TIFF); PDF and SVG are vector and need none."""
    try:
        return int(get(settings, "dpi").split()[0])
    except (ValueError, IndexError):
        return 300


def apply_ui_scale(settings):
    """Before the QApplication exists: scale the whole interface (takes effect at start)."""
    import os
    scale = get(settings, "ui_scale")
    if scale != "100%" and "QT_SCALE_FACTOR" not in os.environ:
        os.environ["QT_SCALE_FACTOR"] = str(float(scale.rstrip("%")) / 100)


class PreferencesDialog(QDialog):
    def __init__(self, settings, kinds, parent=None):
        super().__init__(parent)
        self.settings = settings
        self.setWindowTitle("Preferences")
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.start_kind = QComboBox()
        self.start_kind.addItems(kinds)
        self.start_kind.setCurrentText(get(settings, "start_kind"))
        self.start_maximized = QCheckBox("Start with a maximised window")
        self.start_maximized.setChecked(get(settings, "start_maximized"))
        self.ui_scale = QComboBox()
        self.ui_scale.addItems(UI_SCALES)
        self.ui_scale.setCurrentText(get(settings, "ui_scale"))
        self.zoom = QComboBox()
        self.zoom.addItems(ZOOMS)
        self.zoom.setCurrentText(get(settings, "zoom"))
        form.addRow("Graph type at start", self.start_kind)
        form.addRow("", self.start_maximized)
        form.addRow("Interface size", self.ui_scale)
        form.addRow("", QLabel("Size of the app's text and controls; takes effect after restarting.",
                               objectName="muted", wordWrap=True))
        form.addRow("Graph zoom at start", self.zoom)
        self.dpi = QComboBox()
        self.dpi.addItems(DPIS)
        self.dpi.setCurrentText(get(settings, "dpi"))
        form.addRow("Image resolution", self.dpi)
        form.addRow("", QLabel("For exported and copied PNG and TIFF images. Journals usually ask for 300 dpi "
                               "for photos and 600–1200 dpi for line art; PDF and SVG are vector and always sharp.",
                               objectName="muted", wordWrap=True))
        self.check_updates = QCheckBox("Check for updates on startup")
        self.check_updates.setChecked(get(settings, "check_updates"))
        form.addRow("", self.check_updates)
        form.addRow("", QLabel("Asks GitHub whether a newer ExPlot is out; nothing else is sent. Help › Check for "
                               "updates checks at any time.", objectName="muted", wordWrap=True))
        lay.addLayout(form)
        lay.addWidget(QLabel("Graph settings you use every time (font, sizes, colours, statistics): "
                             "File › Save current style as default.", objectName="muted", wordWrap=True))
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def accept(self):
        s = self.settings
        s.setValue("prefs/start_kind", self.start_kind.currentText())
        s.setValue("prefs/start_maximized", self.start_maximized.isChecked())
        s.setValue("prefs/ui_scale", self.ui_scale.currentText())
        s.setValue("prefs/check_updates", self.check_updates.isChecked())
        s.setValue("prefs/zoom", self.zoom.currentText())
        s.setValue("prefs/dpi", self.dpi.currentText())
        super().accept()
