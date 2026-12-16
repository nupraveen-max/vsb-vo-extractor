# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller GUI Spec for VSB VO Extractor (Windows --onedir, console=False)."""

import os
from pathlib import Path
import sys
import docx

SPEC_DIR = Path(SPECPATH).resolve()
ROOT_DIR = SPEC_DIR.parent
ICON_PATH = SPEC_DIR / "app_icon.ico"
DOCX_TEMPLATES = Path(docx.__file__).resolve().parent / "templates"

datas = [(str(DOCX_TEMPLATES), "docx/templates")]
if ICON_PATH.is_file():
    datas.append((str(ICON_PATH), "windows"))

binaries = []
msvc_search_dirs = [
    Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32",
    Path(sys.base_prefix),
    Path(sys.exec_prefix),
]
for dll_name in ("vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll"):
    for search_dir in msvc_search_dirs:
        candidate = search_dir / dll_name
        if candidate.is_file():
            binaries.append((str(candidate), "."))
            break

a = Analysis(
    [str(ROOT_DIR / "app.py")],
    pathex=[str(ROOT_DIR)],
    binaries=binaries,
    datas=datas,
    hiddenimports=["lxml.etree", "lxml._elementpath"],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "matplotlib",
        "scipy",
        "pandas",
        "numpy",
        "pytest",
        "IPython",
        "jupyter",
        "PySide6.QtWebEngineCore",
        "PySide6.QtWebEngineWidgets",
        "PySide6.QtWebEngineQuick",
        "PySide6.Qt3DCore",
        "PySide6.Qt3DRender",
        "PySide6.QtQuick",
        "PySide6.QtQml",
        "PySide6.QtMultimedia",
        "PySide6.QtSql",
        "PySide6.QtCharts",
        "PySide6.QtPdf",
    ],
    noarchive=False,
    optimize=0,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="VSB VO Extractor",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ICON_PATH) if ICON_PATH.is_file() else None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="VSB VO Extractor",
)
