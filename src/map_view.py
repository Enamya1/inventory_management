# -*- coding: utf-8 -*-
"""External 3D map renderer for the TLS Inventory Manager.

The dashboard's "INVENTORY MAP" panel embeds :class:`MapView`, which hosts the
JavaScript/three.js renderer shipped in ``test_unit/render.html`` inside a Qt
WebEngine browser view. The HTML file owns all of the rendering logic (scene,
camera, orbit controls, labels, tooltips); this module only:

  * locates ``render.html`` and the ``map_data.json`` layout file,
  * injects the layout as ``window.__TLS_MAP_DATA__`` before the page boots,
  * re-renders / reloads the scene on demand.

Layout JSON shape expected by ``render.html``::

    {
      "meta": {...}, "grid": {cell, cols, rows},
      "shelves": [ {id, name, x, y, z, w, h, d, rotation, color, levels}, ... ],
      "items":   [ {id, name, sku, x, y, z, w, h, d, color, qty, shelfId, level}, ... ]
    }

File lookup order (module directory → repository root → ``core.BASE_DIR`` → cwd):
  * ``render.html`` (also ``test_unit/render.html``)
  * ``map_data.json`` (also ``map.json`` / ``inventory_map.json``)
"""
from __future__ import annotations

import json
import traceback
from pathlib import Path
from typing import Any, Callable

from PySide6.QtCore import Qt, QUrl
from PySide6.QtWidgets import (
    QHBoxLayout, QLabel, QPushButton, QSizePolicy, QVBoxLayout, QWidget,
)

# --- Qt WebEngine (required to execute the HTML/three.js renderer) ----------
try:
    from PySide6.QtWebEngineCore import QWebEngineSettings
    from PySide6.QtWebEngineWidgets import QWebEngineView
    _HAS_WEB = True
except Exception:  # pragma: no cover - missing WebEngine build
    QWebEngineSettings = None
    QWebEngineView = None
    _HAS_WEB = False

# Palette shared with the Qt (dark) dashboard so the fallback/status blends in.
INK = "#D0D0D5"
MUTED = "#8B8B93"
ACCENT = "#EDEDEF"

HTML_FILE_NAME = "render.html"
JSON_FILE_NAMES = (
    "map_data.json",
    "map.json",
    "inventory_map.json",
)

_FALLBACK_HTML = """<!DOCTYPE html>
<html><head><meta charset="utf-8"><style>
  html,body{margin:0;height:100%;background:#0B0B0D;color:#8B8B93;
    font-family:ui-sans-serif,system-ui,"Segoe UI",Arial,sans-serif;display:flex;
    align-items:center;justify-content:center;text-align:center}
  b{color:#F4F4F6;display:block;margin-bottom:6px;font-size:15px}
</style></head><body><div>
  <b>3D renderer unavailable</b>
  Expected <code>render.html</code> next to map_view.py or in test_unit/.
</div></body></html>"""


# --------------------------------------------------------------------- paths ---
def _module_dir() -> Path:
    try:
        return Path(__file__).resolve().parent
    except Exception:
        return Path.cwd()


def _search_dirs() -> list[Path]:
    """Candidate directories, in priority order, de-duplicated."""
    dirs: list[Path] = []
    module_dir = _module_dir()
    for candidate in (module_dir, module_dir.parent, module_dir.parent / "test_unit"):
        if candidate not in dirs:
            dirs.append(candidate)
    try:
        import core
        base = getattr(core, "BASE_DIR", None)
        if base is not None:
            for candidate in (Path(base), Path(base) / "test_unit"):
                if candidate not in dirs:
                    dirs.append(candidate)
    except Exception:
        pass
    cwd = Path.cwd()
    for candidate in (cwd, cwd / "test_unit"):
        if candidate not in dirs:
            dirs.append(candidate)
    return dirs


def _find_html_path() -> Path | None:
    for d in _search_dirs():
        p = d / HTML_FILE_NAME
        if p.is_file():
            return p
    return None


def _find_json_path() -> Path | None:
    for d in _search_dirs():
        for name in JSON_FILE_NAMES:
            p = d / name
            if p.is_file():
                return p
    return None


def _load_map_data() -> tuple[dict[str, Any], Path | None]:
    """Return (data, path). ``data`` is always a dict the renderer understands."""
    path = _find_json_path()
    if path is None:
        return {}, None
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = json.load(fh)
    except Exception:
        traceback.print_exc()
        return {}, path
    if isinstance(data, list):
        # A bare list is treated as free-standing items.
        return {"items": [x for x in data if isinstance(x, dict)]}, path
    if not isinstance(data, dict):
        return {}, path
    return data, path


# ----------------------------------------------------------------- widget ---
class MapView(QWidget):
    """Hosts ``render.html`` in a Qt WebEngine view and feeds it the layout."""

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self._html_path: Path | None = None
        self._json_path: Path | None = None
        self._data: dict[str, Any] = {}
        self._items: list = []
        self._bridge_ready = False

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        if _HAS_WEB:
            self.view: QWebEngineView | None = QWebEngineView(self)
            self._configure_view()
            layout.addWidget(self.view, 1)
        else:
            self.view = None
            message = QLabel(
                "Qt WebEngine is required to render the 3D inventory map.\n"
                "Install it with: pip install PySide6-Addons"
            )
            message.setAlignment(Qt.AlignmentFlag.AlignCenter)
            message.setWordWrap(True)
            message.setStyleSheet(f"color: {MUTED}; font-size: 9pt;")
            layout.addWidget(message, 1)

        # Status + reload row.
        status_row = QHBoxLayout()
        status_row.setContentsMargins(6, 4, 6, 4)
        status_row.setSpacing(6)
        self._status = QLabel("")
        self._status.setStyleSheet(f"color: {INK}; font-size: 8pt;")
        self._status.setWordWrap(True)
        status_row.addWidget(self._status, 1)

        reload_btn = QPushButton("↻ Reload")
        reload_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        reload_btn.setEnabled(_HAS_WEB)
        reload_btn.setStyleSheet(
            "QPushButton { background: #1A1A1E; color: #D0D0D5; "
            "border: 1px solid #33333A; border-radius: 6px; "
            "padding: 4px 12px; font-size: 8pt; }"
            "QPushButton:hover { background: #26262A; }"
            "QPushButton:disabled { color: #6E6E76; }"
        )
        reload_btn.clicked.connect(self.reload)
        status_row.addWidget(reload_btn)
        layout.addLayout(status_row)

        self._load_data()
        self._render()

    # ---------------------------------------------------------- public API
    def reload(self) -> None:
        """Re-read the layout JSON and re-render the scene."""
        self._load_data()
        self._render()

    def set_items(self, items) -> None:
        """Hook from ``ui.py`` — inventory rows are surfaced in the status line.

        Inventory rows carry no 3D coordinates, so the layout stays driven by
        ``map_data.json``; the count is still reported here for context.
        """
        self._items = list(items or [])
        self._update_status()

    # ------------------------------------------------------------ internal
    def _configure_view(self) -> None:
        assert self.view is not None
        settings = self.view.settings()
        # ``render.html`` is local content that pulls three.js from a CDN and
        # needs WebGL, so both local↔remote access and WebGL must be enabled.
        settings.setAttribute(
            QWebEngineSettings.WebAttribute.LocalContentCanAccessRemoteUrls, True
        )
        settings.setAttribute(
            QWebEngineSettings.WebAttribute.LocalContentCanAccessFileUrls, True
        )
        settings.setAttribute(QWebEngineSettings.WebAttribute.WebGLEnabled, True)
        settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, True)
        settings.setAttribute(
            QWebEngineSettings.WebAttribute.Accelerated2dCanvasEnabled, True
        )
        self.view.setSizePolicy(
            QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding
        )
        self.view.loadFinished.connect(self._on_load_finished)

    def _load_data(self) -> None:
        self._data, self._json_path = _load_map_data()

    def _render(self) -> None:
        if not _HAS_WEB or self.view is None:
            return

        path = _find_html_path()
        self._html_path = path
        self._bridge_ready = False

        if path is None:
            self._status.setText("render.html not found — place it next to map_view.py.")
            self.view.setHtml(_FALLBACK_HTML)
            return

        try:
            html = path.read_text(encoding="utf-8")
        except Exception as exc:
            traceback.print_exc()
            self._status.setText(f"Failed to read {path.name}: {exc}")
            self.view.setHtml(_FALLBACK_HTML)
            return

        # Inject the layout before the page's module script runs, so the scene
        # boots directly with our data (see the boot bridge in render.html).
        payload = json.dumps(self._data or {}, ensure_ascii=False)
        payload = payload.replace("</", "<\\/")  # keep the JSON safe inside <script>
        inject = f"<script>window.__TLS_MAP_DATA__ = {payload};</script>\n"
        marker = '<script type="module">'
        if marker in html:
            html = html.replace(marker, inject + marker, 1)
        else:
            html = inject + html

        base = QUrl.fromLocalFile(str(path.parent) + "/")
        self.view.setHtml(html, base)
        self._status.setText(f"Loading 3D map from {path.name}…")

    def _on_load_finished(self, ok: bool) -> None:
        if not ok:
            self._status.setText("Failed to load the 3D renderer page.")
            return
        # Confirm the render.html bridge is present before trusting the scene.
        self._eval(
            "window.TLS3DMap && typeof window.TLS3DMap.buildMap === 'function' "
            "? 'ok' : 'missing'",
            self._after_bridge_check,
        )

    def _after_bridge_check(self, result: Any) -> None:
        self._bridge_ready = (result == "ok")
        if not self._bridge_ready:
            self._status.setText(
                "render.html loaded, but its 3D bridge (window.TLS3DMap) is missing."
            )
            return
        self._update_status()

    def _update_status(self) -> None:
        name = (self._data.get("meta") or {}).get("name") or "Inventory Map"
        shelves = len(self._data.get("shelves") or [])
        items = len(self._data.get("items") or [])
        source = self._json_path.name if self._json_path else "no layout file"
        suffix = f" · {len(self._items)} inventory row(s)" if self._items else ""
        self._status.setText(
            f"{name} · {shelves} shelf(s) · {items} item(s) · {source}{suffix}"
        )

    def _eval(self, js: str, callback: Callable[[Any], None] | None = None) -> None:
        if not _HAS_WEB or self.view is None:
            return
        if callback is None:
            self.view.page().runJavaScript(js)
        else:
            self.view.page().runJavaScript(js, callback)


# -------------------------------------------------------------- ui.py hooks ---
def create_map_widget(parent: QWidget | None = None) -> QWidget | None:
    """Entry point called by ``MainWindow._load_map_module()``."""
    try:
        return MapView(parent)
    except Exception:
        traceback.print_exc()
        return None


def set_inventory_items(widget: QWidget, items) -> None:
    """Called by ``MainWindow.refresh_map()`` on inventory reloads."""
    if hasattr(widget, "set_items"):
        try:
            widget.set_items(items)
        except Exception:
            traceback.print_exc()
