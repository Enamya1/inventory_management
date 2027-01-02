# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller build spec for the TLS Inventory Manager.

Bundles the Python interpreter and every dependency (openpyxl, reportlab,
matplotlib, PySide6) so the installed application needs no separate Python
installation on the target PC.

The spec lives in ``packaging/`` and locates the rest of the project relative to
itself, so it can be invoked from any working directory.

Build with:
    py -m PyInstaller --noconfirm --clean packaging/TLSInventoryManager.spec

Produces a one-folder build at:
    dist/TLSInventoryManager/TLSInventoryManager.exe
"""
from pathlib import Path

# ``SPECPATH`` is the folder that contains this spec file (``packaging``).
PROJECT_DIR = Path(SPECPATH).resolve().parent
SOURCE_DIR = PROJECT_DIR / "src"
RESOURCES_DIR = PROJECT_DIR / "resources"

# Resource files shipped alongside the executable. They are placed in a
# ``resources`` sub-folder in the bundle, matching ``resource_path()`` in the app.
datas = [
    (str(RESOURCES_DIR / "translations.json"), "resources"),
    (str(RESOURCES_DIR / "product-management.png"), "resources"),
    # 3D inventory map: render.html is executed by map_view.py inside a Qt
    # WebEngine view and map_data.json is the default warehouse layout. Both are
    # placed at the bundle root, where map_view.py looks for them when frozen.
    (str(SOURCE_DIR / "render.html"), "."),
    (str(SOURCE_DIR / "map_data.json"), "."),
    # Standalone map builder opened by the rail's "Map Builder" button via
    # QDesktopServices; it lives next to the UI module (bundle root when frozen).
    (str(SOURCE_DIR / "3d_map_maker.html"), "."),
]

# matplotlib's Qt backend is imported lazily, so tell PyInstaller to bundle it.
hiddenimports = [
    "matplotlib.backends.backend_qtagg",
    "matplotlib.backends.backend_qt",
]

a = Analysis(
    [str(SOURCE_DIR / "tls_inventory_manager.py")],
    pathex=[str(SOURCE_DIR)],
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
    icon=str(RESOURCES_DIR / "product-management.ico"),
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
