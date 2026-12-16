# -*- mode: python ; coding: utf-8 -*-
# PyInstaller recipe for all platforms:  pyinstaller --noconfirm --clean packaging/ExPlot.spec
#   macOS:   dist/ExPlot.app          (packed into a .dmg by the release workflow)
#   Windows: dist/ExPlot/ExPlot.exe   (zipped)
#   Linux:   dist/ExPlot/ExPlot       (packed into an AppImage with packaging/linux/*)
# The version comes from explot/__init__.py (the release workflow writes it from the tag).
import os
import re
import sys

from PyInstaller.utils.hooks import collect_data_files

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))
with open(os.path.join(ROOT, "explot", "__init__.py"), encoding="utf-8") as f:
    VERSION = re.search(r'__version__ = "([^"]+)"', f.read()).group(1)
SHORT = re.match(r"\d+\.\d+\.\d+", VERSION).group(0)
ICON_ICNS = os.path.join(ROOT, "explot.icns")
ICON_ICO = os.path.join(ROOT, "build", "explot.ico")

a = Analysis(
    [os.path.join(ROOT, "run.py")],
    pathex=[ROOT],
    datas=[
        (os.path.join(ROOT, "explot", "core", "models.json"), "explot/core"),
        (os.path.join(ROOT, "explot", "ui", "assets"), "explot/ui/assets"),
        (os.path.join(ROOT, "sample_data", "example_data.xlsx"), "sample_data"),
        (os.path.join(ROOT, "sample_data", "plates"), "sample_data/plates"),
        (os.path.join(ROOT, "sample_data", "qpcr"), "sample_data/qpcr"),
    ] + collect_data_files("certifi"),
    hiddenimports=["openpyxl.cell._writer", "matplotlib.backends.backend_pdf", "matplotlib.backends.backend_svg",
                   "matplotlib.backends.backend_ps", "certifi"],
    excludes=["tkinter", "PyQt5", "PyQt6", "PySide2", "IPython", "jupyter", "pytest"],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="ExPlot",
    console=False,
    icon=ICON_ICO if sys.platform.startswith("win") and os.path.exists(ICON_ICO) else ICON_ICNS,
    upx=False,
)

coll = COLLECT(exe, a.binaries, a.datas, upx=False, name="ExPlot")

if sys.platform == "darwin":
    app = BUNDLE(
        coll,
        name="ExPlot.app",
        icon=ICON_ICNS,
        bundle_identifier="io.github.beyerh.explot",
        version=SHORT,
        info_plist={
            "CFBundleDisplayName": "ExPlot",
            "CFBundleShortVersionString": SHORT,
            "CFBundleVersion": VERSION,
            "NSHighResolutionCapable": True,
            "NSRequiresAquaSystemAppearance": False,
            "LSMinimumSystemVersion": "12.0",
            "CFBundleDocumentTypes": [
                {"CFBundleTypeName": "ExPlot project", "CFBundleTypeRole": "Editor",
                 "LSHandlerRank": "Owner", "CFBundleTypeExtensions": ["explot"],
                 "CFBundleTypeIconFile": "explot.icns"},
                {"CFBundleTypeName": "ExPlot 0.8 project", "CFBundleTypeRole": "Viewer",
                 "LSHandlerRank": "Alternate", "CFBundleTypeExtensions": ["explt"]},
                {"CFBundleTypeName": "Data file", "CFBundleTypeRole": "Viewer", "LSHandlerRank": "Alternate",
                 "CFBundleTypeExtensions": ["xlsx", "xls", "csv", "tsv", "txt"]},
            ],
        },
    )
