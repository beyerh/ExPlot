# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec for the Linux build: a folder (onedir) that the release
# workflow packs into an AppImage together with packaging/linux/*.
# Same contents as ExPlot.spec (Windows), which builds a single .exe instead.
from PyInstaller.utils.hooks import collect_data_files

a = Analysis(
    ['launch.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('example_data.xlsx', '.'),
    ] + collect_data_files('ttkbootstrap') + collect_data_files('tkinterdnd2') + collect_data_files('certifi'),
    hiddenimports=['openpyxl.cell._writer', 'matplotlib.backends.backend_pdf', 'tkinterdnd2', 'certifi',
                   'PIL.ImageTk', 'PIL._tkinter_finder', 'PIL._imagingtk'],  # PIL Tk support for ttkbootstrap images
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='ExPlot',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,  # keeps stdout for 'ExPlot --check-fonts'; Linux opens no extra window
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name='ExPlot',
)
