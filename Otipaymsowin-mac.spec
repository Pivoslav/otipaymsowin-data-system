# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for macOS. Run: ./build_app_mac.sh on a Mac."""

from pathlib import Path

ROOT = Path(SPECPATH)

datas = [
    (str(ROOT / "Otipaymsowin-Data-System-DEMO.html"), "."),
    (str(ROOT / "STATE-OF-THE-PROJECT.html"), "."),
    (str(ROOT / "SHAREPOINT-INTEGRATION-GUIDE.html"), "."),
    (str(ROOT / "templates"), "templates"),
    (str(ROOT / "seed"), "seed"),
]

hiddenimports = [
    "flask",
    "werkzeug",
    "jinja2",
    "docx",
    "openpyxl",
    "reportlab",
    "form_import",
    "status_tracking",
    "form_tracking",
    "pdf_export",
]

a = Analysis(
    [str(ROOT / "launcher.py")],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["win32com", "pythoncom", "pywintypes"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Otipaymsowin",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

app = BUNDLE(
    exe,
    name="Otipaymsowin.app",
    icon=None,
    bundle_identifier="ca.ncsa.otipaymsowin",
)
