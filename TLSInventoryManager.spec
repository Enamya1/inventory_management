# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller build spec for the TLS Inventory Manager.

Bundles the Python interpreter and every dependency (openpyxl, reportlab,
matplotlib, tkinter) so the installed application needs no separate Python
installation on the target PC.

Build with:
    py -m PyInstaller --noconfirm --clean TLSInventoryManager.spec

Produces a one-folder build at:
    dist/TLSInventoryManager/TLSInventoryManager.exe
"""
from pathlib import Path

PROJECT_DIR = Path(SPECPATH).resolve()

# Files shipped alongside the executable. ``translations.json`` is read at runtime
# through tls_inventory_manager.resource_path(); the logo PNG is loaded through it too.
datas = [
    (str(PROJECT_DIR / "translations.json"), "."),
    (str(PROJECT_DIR / "product-management.png"), "."),
]

# matplotlib's Tk backend is imported lazily, so tell PyInstaller to bundle it.
hiddenimports = [
    "matplotlib.backends.backend_tkagg",
    "matplotlib.backends._backend_tk",
]

a = Analysis(
    [str(PROJECT_DIR / "tls_inventory_manager.py")],
    pathex=[str(PROJECT_DIR)],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="TLSInventoryManager",
    icon=str(PROJECT_DIR / "product-management.ico"),
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,          # windowed GUI application, no console window
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="TLSInventoryManager",
)
