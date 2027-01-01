# -*- coding: utf-8 -*-
"""PySide6 user interface for the TLS Inventory Manager.

Every widget in this module replaces its former Tkinter/ttk counterpart. All
business logic (configuration, Excel access, templates, PDF/Excel rendering and
translations) is imported from :mod:`core`, so this module only deals with the
presentation layer.
"""





from __future__ import annotations

import calendar
import csv
import os
import sys
import traceback
from datetime import date, datetime
from pathlib import Path
from typing import Any

from PySide6.QtCore import QEasingCurve, QEvent, QPoint, QPropertyAnimation, QSize, Qt, QTimer
from PySide6.QtGui import QAction, QIcon, QKeySequence, QPixmap, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCalendarWidget,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

import core
from core import InventoryItem, WorkbookInventory

try:
    import matplotlib
    matplotlib.use("QtAgg")
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
    from matplotlib.figure import Figure
except ImportError:
    FigureCanvas = None
    Figure = None

# The dashboard's "INVENTORY MAP" panel embeds the external ``map_view`` module
# (see ``src/map_view.py``), which runs the JavaScript/three.js renderer
# ``test_unit/render.html`` inside a Qt WebEngine view. Qt WebEngine must be
# imported before the ``QApplication`` is created, so it is loaded here.
try:
    from PySide6 import QtWebEngineWidgets  # noqa: F401  (registers WebEngine early)
    _HAS_WEBENGINE = True
except Exception:
    _HAS_WEBENGINE = False

# Near-black, neutral monochrome palette: flat surfaces, hairline borders and a
# light accent — no warm tints and no glow/hatch effects.
WHITE = "#F4F4F6"            # primary text
WHITE_SMOKE = "#D0D0D5"      # strong/secondary text & icons
DUST_GREY = "#6E6E76"        # muted text, grid lines / scrollbar tracks
SILVER = "#A1A1A8"           # secondary text
STRAWBERRY = "#EDEDEF"       # light accent (kept under the legacy name)
MAHOGANY = "#B4B4BA"         # accent hover / mid tone
MAHOGANY_DEEP = "#2A2A30"    # pressed / selected surfaces
DARK_GARNET = "#26262A"      # deep surfaces / borders
CARBON = "#141416"           # card & panel surface
BLACK = "#0B0B0D"            # app background

# Chart palette mapped to a neutral grey ramp so the matplotlib views match the shell.
RETRO = {
    "bg": BLACK,
    "paper": CARBON,
    "ink": WHITE_SMOKE,
    "grid": DUST_GREY,
    "palette": [
        "#EDEDEF", "#B4B4BA", "#8B8B93", "#D0D0D5", "#6E6E76", "#4A4A52",
    ],
}

APP_STYLESHEET = """
QWidget {
    font-family: "Segoe UI";
    font-size: 9.5pt;
    color: #D0D0D5;
}
QMainWindow, QDialog { background: #0B0B0D; }
QLabel { background: transparent; }

QFrame#sideNav {
    background: #0F0F11;
    border-right: 1px solid #26262A;
}
QFrame#sideNavBackdrop {
    background: rgba(0, 0, 0, 190);
    border: none;
}
QPushButton#navToggleBtn {
    background: #1A1A1E;
    border: 1px solid #33333A;
    border-radius: 8px;
    padding: 7px 13px;
    color: #F4F4F6;
    font-size: 13pt;
    font-weight: 700;
    min-width: 34px;
}
QPushButton#navToggleBtn:hover { background: #26262A; border-color: #EDEDEF; color: #EDEDEF; }
QPushButton#navToggleBtn:pressed { background: #2A2A30; color: #0B0B0D; }
QPushButton#navToggleBtn[open="true"] { background: #EDEDEF; color: #0B0B0D; border-color: #EDEDEF; }
QLabel#sideNavTitle {
    color: #EDEDEF;
    font-size: 8pt;
    font-weight: 700;
    letter-spacing: 2px;
}
QPushButton#sideNavBtn {
    background: transparent;
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 10px 14px;
    color: #8B8B93;
    font-size: 10.5pt;
    text-align: left;
    min-height: 22px;
}
QPushButton#sideNavBtn:hover { background: #1A1A1E; color: #F4F4F6; }
QPushButton#sideNavBtn:checked {
    background: #EDEDEF;
    border: 1px solid #EDEDEF;
    color: #0B0B0D;
    font-weight: 700;
}
QPushButton#sideNavBtn:checked:hover { background: #FFFFFF; }
QFrame#sideNavDivider { background: #26262A; max-height: 1px; }

QPushButton {
    background: #1A1A1E;
    border: 1px solid #33333A;
    border-radius: 7px;
    padding: 7px 15px;
    color: #D0D0D5;
    min-height: 18px;
}
QPushButton:hover {
    background: #26262A;
    border-color: #33333A;
    color: #FFFFFF;
}
QPushButton:pressed {
    background: #2A2A30;
    border-color: #33333A;
}
QPushButton:disabled {
    background: #101012;
    color: #6E6E76;
    border-color: #1A1A1E;
}
QPushButton[primary="true"] {
    background: #EDEDEF;
    border: 1px solid #EDEDEF;
    color: #0B0B0D;
    font-weight: 700;
}
QPushButton[primary="true"]:hover {
    background: #FFFFFF;
    border-color: #FFFFFF;
}
QPushButton[primary="true"]:pressed {
    background: #B4B4BA;
    border-color: #B4B4BA;
    color: #0B0B0D;
}
QPushButton[primary="true"]:disabled {
    background: #3A3A42;
    color: #8B8B93;
    border-color: #3A3A42;
}

QLineEdit, QComboBox, QPlainTextEdit, QSpinBox, QDateEdit {
    background: #131315;
    border: 1px solid #33333A;
    border-radius: 7px;
    padding: 7px 10px;
    color: #F4F4F6;
    selection-background-color: #2A2A30;
    selection-color: #FFFFFF;
}
QLineEdit:focus, QComboBox:focus, QPlainTextEdit:focus,
QSpinBox:focus, QDateEdit:focus {
    border: 1px solid #4A4A52;
}
QLineEdit:disabled, QComboBox:disabled, QPlainTextEdit:disabled {
    color: #6E6E76;
}
QComboBox QAbstractItemView {
    background: #141416;
    color: #F4F4F6;
    border: 1px solid #33333A;
    selection-background-color: #2A2A30;
    selection-color: #FFFFFF;
    outline: none;
    padding: 3px;
}
QComboBox::drop-down { border: none; width: 22px; }
QComboBox::down-arrow {
    image: none;
    border-left: 4px solid transparent;
    border-right: 4px solid transparent;
    border-top: 5px solid #8B8B93;
    margin-right: 7px;
}

QGroupBox {
    background: #141416;
    border: 1px solid #26262A;
    border-radius: 11px;
    margin-top: 15px;
    padding: 12px 10px 10px 10px;
    color: #D0D0D5;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    left: 13px;
    padding: 0 6px;
    color: #F4F4F6;
    font-weight: 600;
}

QScrollArea#dashboardScroll { background: #0B0B0D; border: none; }
QWidget#dashboardPage { background: #0B0B0D; }
QFrame#dashboardKpiCard {
    background: #141416;
    border: 1px solid #26262A;
    border-radius: 10px;
}
QFrame#dashboardKpiCard:hover { border-color: #33333A; }
QFrame#mapPlaceholder {
    background: #161618;
    border: 1px solid #33333A;
    border-radius: 13px;
}
QGroupBox#dashboardPanel {
    background: #141416;
    border: 1px solid #26262A;
    border-radius: 11px;
}
QGroupBox#dashboardPanel::title {
    color: #F4F4F6;
    font-weight: 700;
}

QTableWidget {
    background: #131315;
    alternate-background-color: #17171A;
    gridline-color: #232327;
    border: 1px solid #26262A;
    border-radius: 9px;
    color: #D0D0D5;
    selection-background-color: #2E2E36;
    selection-color: #FFFFFF;
}
QHeaderView::section {
    background: #1A1A1E;
    color: #F4F4F6;
    padding: 9px 7px;
    border: none;
    border-bottom: 1px solid #33333A;
    font-weight: 600;
}
QTableWidget::item { padding: 7px; }
QTableWidget::item:selected { background: #2E2E36; color: #FFFFFF; }
QTableCornerButton::section { background: #1A1A1E; border: none; }

QListWidget {
    background: #131315;
    border: 1px solid #26262A;
    border-radius: 8px;
    color: #D0D0D5;
    outline: none;
}
QListWidget::item { padding: 7px 9px; }
QListWidget::item:hover { background: #202024; }
QListWidget::item:selected { background: #2A2A30; color: #FFFFFF; }

QCalendarWidget QWidget { background: #141416; color: #F4F4F6; }
QCalendarWidget QToolButton { color: #F4F4F6; }
QStatusBar {
    background: #0A0A0C;
    color: #8B8B93;
    border-top: 1px solid #232327;
}
QToolTip {
    background: #1A1A1E;
    color: #F4F4F6;
    border: 1px solid #33333A;
    padding: 5px 7px;
}
QScrollBar:vertical { background: #0B0B0D; width: 11px; margin: 0; }
QScrollBar::handle:vertical {
    background: #33333A;
    border-radius: 5px;
    min-height: 28px;
}
QScrollBar::handle:vertical:hover { background: #B4B4BA; }
QScrollBar:horizontal { background: #0B0B0D; height: 11px; margin: 0; }
QScrollBar::handle:horizontal {
    background: #33333A;
    border-radius: 5px;
    min-width: 28px;
}
QScrollBar::handle:horizontal:hover { background: #B4B4BA; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; width: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }

QMenu {
    background: #141416;
    border: 1px solid #33333A;
    color: #F4F4F6;
    padding: 5px;
}
QMenu::item:selected { background: #2A2A30; }

QPushButton#mapFullscreenBtn {
    background: #1A1A1E;
    border: 1px solid #33333A;
    border-radius: 6px;
    padding: 0;
    color: #D0D0D5;
    font-size: 11pt;
    font-weight: 700;
}
QPushButton#mapFullscreenBtn:hover { background: #26262A; border-color: #EDEDEF; color: #EDEDEF; }
QPushButton#mapFullscreenBtn:pressed { background: #2A2A30; }
QPushButton#mapFullscreenBtn:disabled { color: #4A4A52; border-color: #1A1A1E; }

QFrame#mapFullscreenBar {
    background: #101012;
    border: none;
    border-bottom: 1px solid #26262A;
}
QPushButton#mapFullscreenExit {
    background: #1A1A1E;
    border: 1px solid #33333A;
    border-radius: 6px;
    padding: 5px 12px;
    color: #D0D0D5;
}
QPushButton#mapFullscreenExit:hover { background: #26262A; border-color: #EDEDEF; color: #EDEDEF; }
QPushButton#mapFullscreenExit:pressed { background: #2A2A30; }
"""


def mark_primary(button: "QPushButton") -> "QPushButton":
    """Tag a button as a primary CTA so the stylesheet paints it in the light accent."""
    button.setProperty("primary", True)
    return button


# ------------------------------------------------------------------ sizing config
# Centralised, per-section sizing configuration. Every distinct UI section reads
# its dimensions, margins, spacing and font sizes from this dict, so the layout
# can be adjusted without touching the rendering code.
#
# API (all on ``MainWindow``):
#   window.get_sizing(section, key, default=None) -> value
#   window.set_sizing(section, key, value)          # clamped to the range below
#   window.sizing_section(section) -> dict          # copy of one section's values
#   window.reset_sizing(section=None)               # reset one section or all
#   window.rebuild_ui()                             # re-apply sizing at runtime
#
# Example:
#   w.set_sizing("dashboard", "kpi_min_height", 120)
#   w.set_sizing("header", "logo_size", 64)
#   w.rebuild_ui()
#
# Units: pixels for sizes/margins/spacing/radii; points for ``*_size`` font
# sizes; inches for ``fig_width``/``fig_height``; ``dpi`` for chart resolution.
#
# ``SECTION_SIZING_RANGES`` (below) is the authoritative list of every property
# and its allowed (min, max) range; ``set_sizing`` clamps out-of-range values.
SECTION_SIZING: dict[str, dict[str, Any]] = {
    # --- main window & root layout --------------------------------------
    "window": {
        "width": 1450, "height": 850,          # initial window size
        "min_width": 1100, "min_height": 700,  # minimum window size
    },
    "root": {
        "margin_left": 22, "margin_top": 16, "margin_right": 22, "margin_bottom": 13,
        "spacing": 10,
    },

    # --- header ---------------------------------------------------------
    "header": {
        "margin_left": 15, "margin_top": 10, "margin_right": 17, "margin_bottom": 10,
        "spacing": 12, "radius": 12, "logo_size": 48,
        "title_size": 16, "subtitle_size": 9, "title_spacing": 1,
        "status_pad_h": 11, "status_pad_v": 7, "status_radius": 8,
    },

    # --- data source path row -------------------------------------------
    "path_row": {
        "margin_left": 12, "margin_top": 6, "margin_right": 9, "margin_bottom": 6,
        "spacing": 10, "radius": 9,
    },

    # --- bottom action bar ----------------------------------------------
    "action_bar": {
        "margin_left": 12, "margin_top": 6, "margin_right": 9, "margin_bottom": 6,
        "spacing": 10, "radius": 9,
    },

    # --- dashboard tab --------------------------------------------------
    "dashboard": {
        "margin_left": 10, "margin_top": 10, "margin_right": 10, "margin_bottom": 12,
        "spacing": 10,
        "heading_spacing": 8,
        "lang_min_width": 135, "lang_max_width": 180,
        # KPI cards strip
        "kpi_h_spacing": 9, "kpi_v_spacing": 8,
        "kpi_min_height": 88, "kpi_max_height": 105,
        "kpi_margin_left": 11, "kpi_margin_top": 9, "kpi_margin_right": 11, "kpi_margin_bottom": 9,
        "kpi_spacing": 9, "kpi_icon_size": 37, "kpi_icon_radius": 18,
        "kpi_value_size": 18, "kpi_caption_size": 7.5, "kpi_icon_font_size": 15,
        # main grid (map + side panels)
        "main_h_spacing": 10, "main_v_spacing": 9,
        # map workspace
        "map_min_height": 315,
        "map_margin_left": 18, "map_margin_top": 14, "map_margin_right": 18, "map_margin_bottom": 14,
        "map_spacing": 7, "map_icon_size": 68, "map_title_size": 14, "map_hint_size": 8.5,
        # side panels
        "analysis_min_width": 250, "analysis_min_height": 125,
        "analysis_margin_left": 12, "analysis_margin_top": 20, "analysis_margin_right": 12, "analysis_margin_bottom": 10,
        "analysis_spacing": 7,
        "summary_min_height": 112,
        "summary_margin_left": 12, "summary_margin_top": 20, "summary_margin_right": 12, "summary_margin_bottom": 10,
        "summary_h_spacing": 10, "summary_v_spacing": 8, "summary_value_size": 12,
        "utilization_min_height": 82,
        "utilization_margin_left": 12, "utilization_margin_top": 19, "utilization_margin_right": 12, "utilization_margin_bottom": 9,
        "utilization_spacing": 4,
        # overview tiles + benefits
        "overview_h_spacing": 9, "overview_v_spacing": 8, "overview_min_height": 72,
        "overview_margin_left": 11, "overview_margin_top": 8, "overview_margin_right": 11, "overview_margin_bottom": 8,
        "overview_value_size": 14,
        "benefits_min_height": 72,
        "benefits_margin_left": 12, "benefits_margin_top": 19, "benefits_margin_right": 12, "benefits_margin_bottom": 8,
        # bottom chart placeholders
        "charts_h_spacing": 9, "charts_v_spacing": 8, "charts_min_height": 160,
    },

    # --- inventory tab --------------------------------------------------
    "inventory": {
        "margin": 12, "spacing": 10, "search_min_width": 320,
    },

    # --- dispatch tab ---------------------------------------------------
    "dispatch": {
        "margin": 12, "spacing": 10,
        "template_min_width": 340, "qty_max_width": 90, "meta_cols": 4,
    },

    # --- templates tab --------------------------------------------------
    "templates": {
        "margin": 12, "spacing": 10, "list_min_width": 220,
    },

    # --- history tab ----------------------------------------------------
    "history": {
        "margin": 12, "spacing": 10,
    },

    # --- slide-in side navigation (drawer) ------------------------------
    "sidebar": {
        "width": 240, "spacing": 6,
        "margin_left": 14, "margin_top": 14, "margin_right": 14, "margin_bottom": 14,
        "btn_pad_h": 14, "btn_pad_v": 10,
    },

    # --- charts tab -----------------------------------------------------
    "charts": {
        "margin": 12, "spacing": 10,
        "fig_width": 5, "fig_height": 3, "dpi": 100,   # fig size in inches
    },
}

# Allowed value ranges for every sizing property. Used for documentation and by
# ``set_sizing`` to clamp / validate user input. A tuple ``(low, high)`` means
# the value must be numeric in that inclusive range; ``None`` means unrestricted.
SECTION_SIZING_RANGES: dict[str, dict[str, Any]] = {
    "window": {"width": (800, 3840), "height": (600, 2400), "min_width": (640, 2560), "min_height": (480, 1600)},
    "root": {"margin_left": (0, 100), "margin_top": (0, 100), "margin_right": (0, 100), "margin_bottom": (0, 100), "spacing": (0, 60)},
    "header": {
        "margin_left": (0, 100), "margin_top": (0, 100), "margin_right": (0, 100), "margin_bottom": (0, 100),
        "spacing": (0, 60), "radius": (0, 40), "logo_size": (16, 256),
        "title_size": (8, 48), "subtitle_size": (6, 24), "title_spacing": (0, 40),
        "status_pad_h": (0, 40), "status_pad_v": (0, 40), "status_radius": (0, 30),
    },
    "path_row": {"margin_left": (0, 100), "margin_top": (0, 100), "margin_right": (0, 100), "margin_bottom": (0, 100), "spacing": (0, 60), "radius": (0, 40)},
    "action_bar": {"margin_left": (0, 100), "margin_top": (0, 100), "margin_right": (0, 100), "margin_bottom": (0, 100), "spacing": (0, 60), "radius": (0, 40)},
    "dashboard": {
        "margin_left": (0, 100), "margin_top": (0, 100), "margin_right": (0, 100), "margin_bottom": (0, 100), "spacing": (0, 60),
        "heading_spacing": (0, 60), "lang_min_width": (80, 400), "lang_max_width": (100, 600),
        "kpi_h_spacing": (0, 60), "kpi_v_spacing": (0, 60), "kpi_min_height": (40, 300), "kpi_max_height": (60, 400),
        "kpi_margin_left": (0, 80), "kpi_margin_top": (0, 80), "kpi_margin_right": (0, 80), "kpi_margin_bottom": (0, 80),
        "kpi_spacing": (0, 60), "kpi_icon_size": (16, 120), "kpi_icon_radius": (0, 60),
        "kpi_value_size": (10, 48), "kpi_caption_size": (5, 18), "kpi_icon_font_size": (8, 40),
        "main_h_spacing": (0, 60), "main_v_spacing": (0, 60),
        "map_min_height": (120, 800), "map_margin_left": (0, 80), "map_margin_top": (0, 80),
        "map_margin_right": (0, 80), "map_margin_bottom": (0, 80), "map_spacing": (0, 60),
        "map_icon_size": (24, 200), "map_title_size": (8, 32), "map_hint_size": (6, 18),
        "analysis_min_width": (120, 600), "analysis_min_height": (60, 400),
        "analysis_margin_left": (0, 80), "analysis_margin_top": (0, 80), "analysis_margin_right": (0, 80), "analysis_margin_bottom": (0, 80), "analysis_spacing": (0, 60),
        "summary_min_height": (60, 400), "summary_margin_left": (0, 80), "summary_margin_top": (0, 80),
        "summary_margin_right": (0, 80), "summary_margin_bottom": (0, 80), "summary_h_spacing": (0, 60), "summary_v_spacing": (0, 60), "summary_value_size": (8, 32),
        "utilization_min_height": (40, 300), "utilization_margin_left": (0, 80), "utilization_margin_top": (0, 80),
        "utilization_margin_right": (0, 80), "utilization_margin_bottom": (0, 80), "utilization_spacing": (0, 60),
        "overview_h_spacing": (0, 60), "overview_v_spacing": (0, 60), "overview_min_height": (40, 300),
        "overview_margin_left": (0, 80), "overview_margin_top": (0, 80), "overview_margin_right": (0, 80), "overview_margin_bottom": (0, 80), "overview_value_size": (8, 32),
        "benefits_min_height": (40, 300), "benefits_margin_left": (0, 80), "benefits_margin_top": (0, 80),
        "benefits_margin_right": (0, 80), "benefits_margin_bottom": (0, 80),
        "charts_h_spacing": (0, 60), "charts_v_spacing": (0, 60), "charts_min_height": (80, 600),
    },
    "inventory": {"margin": (0, 100), "spacing": (0, 60), "search_min_width": (120, 1200)},
    "dispatch": {"margin": (0, 100), "spacing": (0, 60), "template_min_width": (150, 1200), "qty_max_width": (40, 400), "meta_cols": (1, 8)},
    "templates": {"margin": (0, 100), "spacing": (0, 60), "list_min_width": (100, 800)},
    "history": {"margin": (0, 100), "spacing": (0, 60)},
    "sidebar": {"width": (160, 380), "spacing": (0, 40), "margin_left": (0, 60), "margin_top": (0, 60), "margin_right": (0, 60), "margin_bottom": (0, 60), "btn_pad_h": (0, 40), "btn_pad_v": (0, 30)},
    "charts": {"margin": (0, 100), "spacing": (0, 60), "fig_width": (2, 30), "fig_height": (1, 20), "dpi": (50, 300)},
}


# --------------------------------------------------------------- UI helpers
def _info(owner, title: str, text: str) -> None:
    QMessageBox.information(owner, title, text)


def _warn(owner, title: str, text: str) -> None:
    QMessageBox.warning(owner, title, text)


def _error(owner, title: str, text: str) -> None:
    QMessageBox.critical(owner, title, text)


def _ask(owner, title: str, text: str) -> bool:
    answer = QMessageBox.question(
        owner, title, text,
        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        QMessageBox.StandardButton.No,
    )
    return answer == QMessageBox.StandardButton.Yes


def load_logo(size: int | None = None) -> QPixmap | None:
    """Load the bundled application logo, optionally scaled to a square ``size``."""
    try:
        pixmap = QPixmap(str(core.resource_path("product-management.png")))
    except Exception:
        return None
    if pixmap.isNull():
        return None
    if size:
        pixmap = pixmap.scaled(size, size, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation)
    return pixmap


def title_label(text: str) -> QLabel:
    label = QLabel(text)
    font = label.font()
    font.setPointSize(14)
    font.setBold(True)
    label.setFont(font)
    label.setStyleSheet("color: #FFFFFF;")
    return label


class SearchLineEdit(QLineEdit):
    """Line edit that reports the navigation keys used by the suggestion popup."""

    def __init__(self, owner: "MainWindow", parent: QWidget | None = None):
        super().__init__(parent)
        self._owner = owner

    def keyPressEvent(self, event) -> None:
        if self._owner.handle_suggestion_key(event):
            return
        super().keyPressEvent(event)


class ItemDialog(QDialog):
    """Modal form used to add or edit one inventory item."""

    def __init__(self, parent, title: str, item: InventoryItem | None = None, next_poste: str = ""):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setModal(True)
        self.result_item: InventoryItem | None = None

        fields = [
            ("poste", core.tr("fld.poste"), item.poste if item else next_poste),
            ("brand", core.tr("fld.brand"), item.brand if item else ""),
            ("family", core.tr("fld.family"), item.family if item else ""),
            ("category", core.tr("fld.category"), item.category if item else ""),
            ("item_type", core.tr("fld.type"), item.item_type if item else ""),
            ("description", core.tr("fld.description"), item.description if item else ""),
            ("stock", core.tr("fld.stock"), str(item.stock) if item else "0"),
            ("location", core.tr("fld.location"), item.location if item else ""),
            ("new_qty", core.tr("fld.new_qty"), item.new_qty if item else ""),
            ("state", core.tr("fld.state"), item.state if item else ""),
        ]
        self.inputs: dict[str, QLineEdit] = {}

        outer = QVBoxLayout(self)
        grid = QGridLayout()
        grid.setColumnStretch(1, 1)
        for i, (key, label, value) in enumerate(fields):
            grid.addWidget(QLabel(label), i, 0)
            edit = QLineEdit(str(value))
            edit.setMinimumWidth(360)
            grid.addWidget(edit, i, 1)
            self.inputs[key] = edit
        outer.addLayout(grid)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        cancel = QPushButton(core.tr("dlg.cancel"))
        cancel.clicked.connect(self.reject)
        save = mark_primary(QPushButton(core.tr("dlg.save")))
        save.setDefault(True)
        save.clicked.connect(self._save)
        buttons.addWidget(cancel)
        buttons.addWidget(save)
        outer.addLayout(buttons)

        self.inputs["description"].setFocus()
        self.inputs["description"].returnPressed.connect(self._save)

    def _save(self) -> None:
        if not self.inputs["description"].text().strip():
            _warn(self, core.tr("dlg.required_title"), core.tr("dlg.required_msg"))
            return
        try:
            qty = int(float(self.inputs["stock"].text().replace(",", ".")))
            if qty < 0:
                raise ValueError
        except ValueError:
            _warn(self, core.tr("dlg.invalid_qty_title"), core.tr("dlg.invalid_qty_msg"))
            return
        self.result_item = InventoryItem(
            row=0,
            poste=self.inputs["poste"].text().strip(),
            brand=self.inputs["brand"].text().strip(),
            family=self.inputs["family"].text().strip(),
            category=self.inputs["category"].text().strip(),
            item_type=self.inputs["item_type"].text().strip(),
            description=self.inputs["description"].text().strip(),
            location=self.inputs["location"].text().strip(),
            stock=qty,
            new_qty=self.inputs["new_qty"].text().strip(),
            state=self.inputs["state"].text().strip(),
        )
        self.accept()


class CalendarDialog(QDialog):
    """Small month calendar used to pick a date for a date entry field."""

    def __init__(self, parent, initial_date: date | None = None):
        super().__init__(parent)
        self.setWindowTitle(core.tr("cal.title"))
        self.selected: date | None = None

        layout = QVBoxLayout(self)
        self.calendar = QCalendarWidget()
        initial = initial_date or date.today()
        self.calendar.setSelectedDate(self._qdate(initial))
        self.calendar.setGridVisible(True)
        layout.addWidget(self.calendar)

        buttons = QHBoxLayout()
        today_btn = QPushButton(core.tr("cal.today"))
        today_btn.clicked.connect(self._pick_today)
        cancel_btn = QPushButton(core.tr("cal.cancel"))
        cancel_btn.clicked.connect(self.reject)
        buttons.addWidget(today_btn)
        buttons.addStretch(1)
        buttons.addWidget(cancel_btn)
        layout.addLayout(buttons)

        self.calendar.clicked.connect(self._pick)
        self.calendar.activated.connect(self._pick)

    @staticmethod
    def _qdate(value: date):
        from PySide6.QtCore import QDate
        return QDate(value.year, value.month, value.day)

    def _pick(self, qdate) -> None:
        self.selected = date(qdate.year(), qdate.month(), qdate.day())
        self.accept()

    def _pick_today(self) -> None:
        self.selected = date.today()
        self.accept()


class _ChartCanvas(FigureCanvas):
    def __init__(self, figure, panel: "ChartPanel"):
        super().__init__(figure)
        self._panel = panel
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._panel.sync_size()


class ChartPanel(QWidget):
    """A matplotlib figure embedded in a Qt widget that resizes with the container.

    The figure size is locked to the canvas' real pixel size so charts are never
    drawn into only a corner of the widget on large displays.
    """

    def __init__(self, facecolor: str, redraw=None, parent: QWidget | None = None,
                 figsize: tuple[float, float] = (5, 3), dpi: int = 100):
        super().__init__(parent)
        self.dpi = dpi
        self.facecolor = facecolor
        self._redraw = redraw
        self.figure = Figure(figsize=figsize, dpi=self.dpi, facecolor=facecolor)
        self.canvas = _ChartCanvas(self.figure, self)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.canvas)

    def sync_size(self) -> None:
        width = self.canvas.width()
        height = self.canvas.height()
        if width < 20 or height < 20:
            return
        new_w = width / self.dpi
        new_h = height / self.dpi
        # Skip the redraw when the size is already correct; this avoids flicker and
        # prevents an endless resize feedback loop.
        if abs(self.figure.get_figwidth() - new_w) < 0.01 and abs(self.figure.get_figheight() - new_h) < 0.01:
            return
        self.figure.set_size_inches(new_w, new_h, forward=False)
        if self._redraw is not None:
            self._redraw()
        else:
            self.canvas.draw_idle()


def retro_style_axes(ax, title: str) -> None:
    """Apply the modern dark look to a single matplotlib axes."""
    ax.set_facecolor(RETRO["paper"])
    ax.figure.set_facecolor(RETRO["bg"])
    for spine in ax.spines.values():
        spine.set_color(RETRO["ink"])
        spine.set_linewidth(1.0)
        spine.set_alpha(0.6)
    ax.tick_params(colors=RETRO["ink"], labelsize=8)
    for label in ax.get_xticklabels() + ax.get_yticklabels():
        label.set_fontfamily("sans-serif")
    ax.grid(True, color=RETRO["grid"], linestyle=":", linewidth=0.6, alpha=0.4)
    ax.set_axisbelow(True)
    ax.set_title(title, color=RETRO["ink"], fontsize=11, fontweight="bold", fontfamily="sans-serif")


def retro_style_legend(legend) -> None:
    if not legend:
        return
    frame = legend.get_frame()
    frame.set_facecolor(RETRO["paper"])
    frame.set_edgecolor(RETRO["grid"])
    frame.set_alpha(0.9)
    for text in legend.get_texts():
        text.set_color(RETRO["ink"])
        text.set_fontfamily("sans-serif")
        text.set_fontsize(8)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        # Make sure the data / backup folders exist before anything reads the config.
        core.app_data_setup()
        # Restore the saved UI language before any label is built.
        core.set_language(core.load_config().get("language", "en") or "en")
        self.setWindowTitle(core.tr("app.title"))
        icon = load_logo()
        if icon is not None:
            self.setWindowIcon(QIcon(icon))

        # Per-section sizing configuration. Start from the defaults in
        # SECTION_SIZING; callers can adjust individual values via set_sizing()
        # and trigger rebuild_ui() to apply them.
        self.sizing: dict[str, dict[str, Any]] = {
            section: dict(props) for section, props in SECTION_SIZING.items()
        }
        self.resize(self.get_sizing("window", "width"), self.get_sizing("window", "height"))
        self.setMinimumSize(self.get_sizing("window", "min_width"), self.get_sizing("window", "min_height"))

        self.inv_a: WorkbookInventory | None = None
        self.original_paths: dict[str, str] = {"A": ""}
        self.working_paths: dict[str, str] = {"A": ""}
        self.has_unsaved_changes = False
        self.history = core.load_history()
        self.current_receipt_items: list[dict] = []
        self.template_by_name: dict[str, dict] = {}
        self._editing_template_id: str = ""
        self._filter_choices: list[tuple[str, str]] = []
        self._filter_key_by_label: dict[str, str] = {}
        self._item_index: list[dict] = []
        self.combo_items: dict[str, InventoryItem] = {}
        self._chart_export_data: dict = {}

        core.ensure_default_templates()
        self.templates = core.load_templates()

        self._shortcut_save = QShortcut(QKeySequence.Save, self)
        self._shortcut_save.activated.connect(self.commit_to_originals)

        self._build_ui()
        QTimer.singleShot(250, self._auto_load_workbooks)

    # ----------------------------------------------------------- sizing config
    def get_sizing(self, section: str, key: str, default: Any = None) -> Any:
        """Return a sizing property for ``section``.

        Falls back to ``SECTION_SIZING[section][key] then ``default``."""
        return self.sizing.get(section, {}).get(key, SECTION_SIZING.get(section, {}).get(key, default))

    def set_sizing(self, section: str, key: str, value: Any) -> None:
        """Set a sizing property for ``section``, validating it against the
        ``SECTION_SIZING_RANGES`` when a range is defined."""
        if section not in self.sizing:
            raise KeyError(f"Unknown sizing section: {section}")
        rng = SECTION_SIZING_RANGES.get(section, {}).get(key)
        if rng is not None and isinstance(value, (int, float)):
            low, high = rng
            value = max(low, min(high, value))
        self.sizing[section][key] = value

    def reset_sizing(self, section: str | None = None) -> None:
        """Reset one section (or all sections when ``section`` is ``None``) to defaults."""
        if section is None:
            self.sizing = {s: dict(p) for s, p in SECTION_SIZING.items()}
        elif section in SECTION_SIZING:
            self.sizing[section] = dict(SECTION_SIZING[section])

    def list_sizing_sections(self) -> list[str]:
        """Return the list of configurable section names."""
        return sorted(self.sizing.keys())

    def sizing_section(self, section: str) -> dict[str, Any]:
        """Return a copy of all sizing properties for ``section``."""
        return dict(self.sizing.get(section, {}))

    def rebuild_ui(self) -> None:
        """Tear down the central widget and rebuild every tab with the current
        sizing configuration. Used to apply sizing changes at runtime."""
        current_page = self.pages.currentIndex() if hasattr(self, "pages") else 0
        old = self.centralWidget()
        self._build_ui()
        if old is not None:
            old.deleteLater()
        if hasattr(self, "pages"):
            self.show_page(min(current_page, self.pages.count() - 1))
        self.statusBar().showMessage(core.tr("status.ready"))

    # ------------------------------------------------------------------ layout
    def _build_ui(self) -> None:
        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(
            self.get_sizing("root", "margin_left"), self.get_sizing("root", "margin_top"),
            self.get_sizing("root", "margin_right"), self.get_sizing("root", "margin_bottom"),
        )
        root.setSpacing(self.get_sizing("root", "spacing"))

        root.addWidget(self._build_header())
        root.addWidget(self._build_path_row())

        # --- pages (formerly tabs; now shown one at a time) -------------
        self.pages = QStackedWidget()
        root.addWidget(self.pages, 1)

        self.dashboard_tab = QWidget()
        self.inv_a_tab = QWidget()
        self.dispatch_tab = QWidget()
        self.templates_tab = QWidget()
        self.history_tab = QWidget()
        self.charts_tab = QWidget()
        self._page_widgets = [
            self.dashboard_tab, self.inv_a_tab, self.dispatch_tab,
            self.templates_tab, self.history_tab, self.charts_tab,
        ]
        self._page_titles = [
            core.tr("tab.dashboard"), core.tr("tab.inv_a"), core.tr("tab.dispatch"),
            core.tr("tab.templates"), core.tr("tab.history"), core.tr("tab.charts"),
        ]
        for page in self._page_widgets:
            self.pages.addWidget(page)

        self._build_dashboard()
        self._build_inventory_tab()
        self._build_dispatch_tab()
        self._build_templates_tab()
        self._build_history_tab()
        self._build_charts_tab()

        root.addWidget(self._build_action_bar())
        self.setCentralWidget(central)

        # --- slide-in vertical navigation drawer (hidden by default) ----
        # Lives directly on the main window (not in the root layout) so it
        # overlays the content on the right edge and slides in/out.
        self._build_sidebar()
        self._sidebar_open = False
        self._place_sidebar(animate=False)
        self._update_sidebar_buttons()

        self.statusBar().showMessage(core.tr("status.ready"))

    def _build_header(self) -> QWidget:
        h = self.sizing_section("header")
        header = QFrame()
        header.setObjectName("appHeader")
        header.setStyleSheet(
            "QFrame#appHeader { background: #141416; border: 1px solid #26262A; "
            f"border-radius: {h['radius']}px; }}"
        )
        row = QHBoxLayout(header)
        row.setContentsMargins(h["margin_left"], h["margin_top"], h["margin_right"], h["margin_bottom"])
        row.setSpacing(h["spacing"])

        # Slide-in navigation toggle — top-LEFT corner. Opens/closes the
        # vertical drawer built in _build_sidebar().
        self.nav_toggle_btn = QPushButton("☰")
        self.nav_toggle_btn.setObjectName("navToggleBtn")
        self.nav_toggle_btn.setToolTip(core.tr("tab.dashboard") + "  ·  " + core.tr("tab.inv_a") + "  ·  " + core.tr("tab.dispatch") + "  ·  " + core.tr("tab.templates") + "  ·  " + core.tr("tab.history") + "  ·  " + core.tr("tab.charts"))
        self.nav_toggle_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.nav_toggle_btn.setProperty("open", False)
        self.nav_toggle_btn.clicked.connect(lambda _checked=False: self.toggle_sidebar())
        row.addWidget(self.nav_toggle_btn)

        logo = load_logo(h["logo_size"])
        if logo is not None:
            logo_label = QLabel()
            logo_label.setPixmap(logo)
            row.addWidget(logo_label)

        titles = QVBoxLayout()
        titles.setSpacing(h["title_spacing"])
        name = title_label(core.tr("app.title"))
        name.setStyleSheet(f"color: #F4F4F6; font-size: {h['title_size']}pt; font-weight: 700;")
        titles.addWidget(name)
        subtitle = QLabel(core.tr("app.subtitle"))
        subtitle.setStyleSheet(f"color: #8B8B93; font-size: {h['subtitle_size']}pt;")
        subtitle.setWordWrap(True)
        titles.addWidget(subtitle)
        row.addLayout(titles)
        row.addStretch(1)

        self.header_status = QLabel("●  WORKSPACE READY")
        self.header_status.setStyleSheet(
            f"color: #EDEDEF; font-size: 8pt; font-weight: 700; "
            f"padding: {h['status_pad_v']}px {h['status_pad_h']}px; background: #202024; "
            f"border: 1px solid #3A3A42; border-radius: {h['status_radius']}px;"
        )
        row.addWidget(self.header_status)
        self._header_frame = header
        return header

    # ------------------------------------------------- slide-in navigation
    def _build_sidebar(self) -> None:
        """Build the hidden vertical navigation drawer.

        One button per page (Dashboard, Inventory, Dispatch, Templates,
        History, Charts). Clicking a button switches the visible page and
        closes the drawer. The drawer is a child of the main window so it
        overlays the content instead of pushing it.
        """
        s = self.sizing_section("sidebar")
        width = int(s.get("width", 240))

        # Dimmed backdrop behind the drawer; click it to close.
        self._sidebar_backdrop = QFrame(self)
        self._sidebar_backdrop.setObjectName("sideNavBackdrop")
        self._sidebar_backdrop.setStyleSheet("QFrame#sideNavBackdrop { background: rgba(0, 0, 0, 190); border: none; }")
        self._sidebar_backdrop.installEventFilter(self)
        self._sidebar_backdrop.hide()

        self._sidebar = QFrame(self)
        self._sidebar.setObjectName("sideNav")
        self._sidebar.setFixedWidth(width)
        layout = QVBoxLayout(self._sidebar)
        layout.setContentsMargins(
            int(s.get("margin_left", 14)), int(s.get("margin_top", 14)),
            int(s.get("margin_right", 14)), int(s.get("margin_bottom", 14)),
        )
        layout.setSpacing(int(s.get("spacing", 6)))

        title = QLabel(core.tr("app.title").upper())
        title.setObjectName("sideNavTitle")
        layout.addWidget(title)
        layout.addSpacing(4)

        divider = QFrame()
        divider.setObjectName("sideNavDivider")
        divider.setFixedHeight(1)
        layout.addWidget(divider)
        layout.addSpacing(6)

        icons = ["▦", "▤", "➤", "❏", "↺", "◔"]
        self._nav_buttons: list[QPushButton] = []
        for index, (page_title) in enumerate(self._page_titles):
            btn = QPushButton(f"{icons[index]}   {page_title}")
            btn.setObjectName("sideNavBtn")
            btn.setProperty("class", "sideNavBtn")
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda _checked=False, i=index: self._on_nav_clicked(i))
            layout.addWidget(btn)
            self._nav_buttons.append(btn)

        layout.addStretch(1)
        hint = QLabel("☰")
        hint.setStyleSheet("color: #6E6E76; font-size: 8pt;")
        layout.addWidget(hint)

        self._sidebar_anim = QPropertyAnimation(self._sidebar, b"geometry", self)
        self._sidebar_anim.setDuration(220)
        self._sidebar_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._sidebar.hide()

    def _sidebar_top(self) -> int:
        """Y offset where the drawer starts — just below the header, so the
        ☰ toggle button in the top-left stays visible/clickable when open."""
        header = getattr(self, "_header_frame", None)
        if header is not None and header.height() > 0:
            return header.y() + header.height() + 8
        return 0

    def _sidebar_target_x(self, open_: bool) -> int:
        width = self._sidebar.width()
        return 0 if open_ else -width

    def _place_sidebar(self, animate: bool = False) -> None:
        """Position drawer + backdrop instantly (used on resize / rebuild)."""
        if not hasattr(self, "_sidebar"):
            return
        w, h = self.width(), self.height()
        target_x = self._sidebar_target_x(getattr(self, "_sidebar_open", False))
        top = self._sidebar_top()
        self._sidebar.setGeometry(target_x, top, self._sidebar.width(), max(0, h - top))
        self._sidebar.setVisible(bool(getattr(self, "_sidebar_open", False)))
        # Backdrop covers everything except the drawer itself (and the header).
        drawer_w = self._sidebar.width()
        bx = drawer_w if getattr(self, "_sidebar_open", False) else 0
        self._sidebar_backdrop.setGeometry(bx, top, max(0, w - bx), max(0, h - top))
        self._sidebar_backdrop.setVisible(bool(getattr(self, "_sidebar_open", False)))
        if getattr(self, "_sidebar_open", False):
            self._sidebar_backdrop.raise_()
            self._sidebar.raise_()

    def eventFilter(self, watched, event) -> bool:
        # Click on the dimmed backdrop closes the drawer.
        if hasattr(self, "_sidebar_backdrop") and watched is self._sidebar_backdrop:
            if event.type() == QEvent.Type.MouseButtonPress and getattr(self, "_sidebar_open", False):
                self.toggle_sidebar(False)
                return True
        return super().eventFilter(watched, event)

    def toggle_sidebar(self, open_: bool | None = None) -> None:
        """Open/close the drawer (toggle when ``open_`` is None)."""
        if not hasattr(self, "_sidebar"):
            return
        self._sidebar_open = (not self._sidebar_open) if open_ is None else bool(open_)
        if hasattr(self, "nav_toggle_btn"):
            self.nav_toggle_btn.setProperty("open", self._sidebar_open)
            self.nav_toggle_btn.style().unpolish(self.nav_toggle_btn)
            self.nav_toggle_btn.style().polish(self.nav_toggle_btn)
        # Animate the slide from/to the left edge.
        w, h = self.width(), self.height()
        drawer_w = self._sidebar.width()
        open_x = 0
        closed_x = -drawer_w
        start_x = open_x if self._sidebar_open else self._sidebar.x()
        end_x = open_x if self._sidebar_open else closed_x
        if self._sidebar_open and not self._sidebar.isVisible():
            start_x = closed_x  # slide in from off-screen
        top = self._sidebar_top()
        self._sidebar.setGeometry(start_x, top, drawer_w, max(0, h - top))
        self._sidebar.show()
        self._sidebar_backdrop.setGeometry(drawer_w, top, max(0, w - drawer_w), max(0, h - top))
        self._sidebar_backdrop.setVisible(self._sidebar_open)
        self._sidebar_backdrop.raise_()
        self._sidebar.raise_()
        self._sidebar_anim.stop()
        self._sidebar_anim.setStartValue(self._sidebar.geometry())
        self._sidebar_anim.setEndValue(self._sidebar.geometry().translated(end_x - start_x, 0))
        self._sidebar_anim.start()
        if not self._sidebar_open:
            # Hide after the slide-out finishes.
            QTimer.singleShot(230, lambda: self._sidebar.hide() if not self._sidebar_open else None)

    def _update_sidebar_buttons(self) -> None:
        if not hasattr(self, "_nav_buttons"):
            return
        current = self.pages.currentIndex()
        for i, btn in enumerate(self._nav_buttons):
            btn.setChecked(i == current)

    def show_page(self, index: int) -> None:
        """Show one page by index and mark its drawer button active."""
        if not hasattr(self, "pages"):
            return
        index = max(0, min(int(index), self.pages.count() - 1))
        self.pages.setCurrentIndex(index)
        self._update_sidebar_buttons()

    def _on_nav_clicked(self, index: int) -> None:
        self.show_page(index)
        self.toggle_sidebar(False)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._place_sidebar(animate=False)

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape and getattr(self, "_sidebar_open", False):
            self.toggle_sidebar(False)
            return
        super().keyPressEvent(event)

    def _build_path_row(self) -> QWidget:
        p = self.sizing_section("path_row")
        row = QFrame()
        row.setObjectName("sourceBar")
        row.setStyleSheet(
            "QFrame#sourceBar { background: #101012; border: 1px solid #202024; "
            f"border-radius: {p['radius']}px; }}"
        )
        box = QHBoxLayout(row)
        box.setContentsMargins(p["margin_left"], p["margin_top"], p["margin_right"], p["margin_bottom"])
        box.setSpacing(p["spacing"])

        source_caption = QLabel("DATA SOURCE")
        source_caption.setStyleSheet(
            "color: #EDEDEF; font-size: 8pt; font-weight: 700; letter-spacing: 1px;"
        )
        box.addWidget(source_caption)
        self.path_a_label = QLabel(core.tr("path.inventory_a_none"))
        self.path_a_label.setStyleSheet("color: #9A9AA2;")
        box.addWidget(self.path_a_label, 1)

        choose = mark_primary(QPushButton(core.tr("path.choose_files")))
        choose.clicked.connect(self.choose_files)
        box.addWidget(choose)
        return row

    def _build_action_bar(self) -> QWidget:
        a = self.sizing_section("action_bar")
        bar = QFrame()
        bar.setObjectName("bottomActionBar")
        bar.setStyleSheet(
            "QFrame#bottomActionBar { background: #101012; border: 1px solid #202024; "
            f"border-radius: {a['radius']}px; }}"
        )
        row = QHBoxLayout(bar)
        row.setContentsMargins(a["margin_left"], a["margin_top"], a["margin_right"], a["margin_bottom"])
        row.setSpacing(a["spacing"])
        self.dirty_label = QLabel(core.tr("bar.no_changes"))
        self.dirty_label.setStyleSheet("color: #8B8B93;")
        row.addWidget(self.dirty_label)
        row.addStretch(1)
        self.save_original_btn = mark_primary(QPushButton(core.tr("bar.save_original")))
        self.save_original_btn.clicked.connect(self.commit_to_originals)
        row.addWidget(self.save_original_btn)
        self._update_dirty_state()
        return bar

    # --------------------------------------------------------------- dashboard
    def _build_dashboard(self) -> None:
        """Build the dashboard using the reference's monitoring-console grid.

        All layout dimensions come from the ``dashboard`` section of
        :attr:`sizing`, so every card / panel / tile can be resized
        independently without changing the rendering code.
        """
        d = self.sizing_section("dashboard")
        outer = QVBoxLayout(self.dashboard_tab)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        scroll = QScrollArea()
        scroll.setObjectName("dashboardScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        outer.addWidget(scroll)

        page = QWidget()
        page.setObjectName("dashboardPage")
        root = QVBoxLayout(page)
        root.setContentsMargins(d["margin_left"], d["margin_top"], d["margin_right"], d["margin_bottom"])
        root.setSpacing(d["spacing"])
        scroll.setWidget(page)

        # Header line and language selector.
        heading = QHBoxLayout()
        heading.setContentsMargins(2, 0, 2, 0)
        heading.setSpacing(d["heading_spacing"])
        overview = title_label(core.tr("dash.overview"))
        overview.setStyleSheet("color: #F4F4F6; font-size: 15pt; font-weight: 700;")
        heading.addWidget(overview)
        heading.addStretch(1)
        heading.addWidget(QLabel(core.tr("dash.language")))
        self.lang_combo = QComboBox()
        self.lang_combo.addItems(core.language_display_names())
        self.lang_combo.setCurrentText(core.language_display_name(core.get_language()))
        self.lang_combo.setMinimumWidth(d["lang_min_width"])
        self.lang_combo.setMaximumWidth(d["lang_max_width"])
        self.lang_combo.currentIndexChanged.connect(self._on_language_change)
        heading.addWidget(self.lang_combo)
        root.addLayout(heading)

        # Five equal KPI cards, matching the top strip in the reference.
        kpi_grid = QGridLayout()
        kpi_grid.setContentsMargins(0, 0, 0, 0)
        kpi_grid.setHorizontalSpacing(d["kpi_h_spacing"])
        kpi_grid.setVerticalSpacing(d["kpi_v_spacing"])
        self.stat_labels: dict[str, QLabel] = {}
        kpi_specs = (
            ("a", "TOTAL INVENTORY ITEMS", "▦"),
            ("active", "ITEMS ON ACTIVE DISPATCH", "↗"),
            ("receipts", "DISPATCH RECORDS", "▤"),
            ("categories", "EQUIPMENT CATEGORIES", "◈"),
            ("units", "TOTAL STOCK UNITS", "◉"),
        )
        for col, (key, caption, glyph) in enumerate(kpi_specs):
            card = QFrame()
            card.setObjectName("dashboardKpiCard")
            card.setMinimumHeight(d["kpi_min_height"])
            card.setMaximumHeight(d["kpi_max_height"])
            card_layout = QHBoxLayout(card)
            card_layout.setContentsMargins(d["kpi_margin_left"], d["kpi_margin_top"], d["kpi_margin_right"], d["kpi_margin_bottom"])
            card_layout.setSpacing(d["kpi_spacing"])

            icon = QLabel(glyph)
            icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
            icon.setFixedSize(d["kpi_icon_size"], d["kpi_icon_size"])
            icon.setStyleSheet(
                f"color: #EDEDEF; background: #202024; border: 1px solid #3A3A42; "
                f"border-radius: {d['kpi_icon_radius']}px; font-size: {d['kpi_icon_font_size']}pt; font-weight: 700;"
            )
            card_layout.addWidget(icon, 0, Qt.AlignmentFlag.AlignVCenter)

            details = QVBoxLayout()
            details.setSpacing(2)
            value = QLabel("—")
            value.setStyleSheet(f"color: #F4F4F6; font-size: {d['kpi_value_size']}pt; font-weight: 700;")
            caption_label = QLabel(caption)
            caption_label.setWordWrap(True)
            caption_label.setStyleSheet(
                f"color: #8B8B93; font-size: {d['kpi_caption_size']}pt; font-weight: 600;"
            )
            details.addWidget(value)
            details.addWidget(caption_label)
            card_layout.addLayout(details, 1)
            self.stat_labels[key] = value
            kpi_grid.addWidget(card, 0, col)
            kpi_grid.setColumnStretch(col, 1)
        root.addLayout(kpi_grid)

        # Main monitoring area: map (left, dominant) and three panels (right).
        main_grid = QGridLayout()
        main_grid.setContentsMargins(0, 0, 0, 0)
        main_grid.setHorizontalSpacing(d["main_h_spacing"])
        main_grid.setVerticalSpacing(d["main_v_spacing"])

        #         # --- INVENTORY MAP panel ------------------------------------
        # Persistent header ("INVENTORY MAP" + status badge) on top,
        # and a swappable content widget below that is filled by
        # ``_build_map_workspace()``: either the external map_view
        # widget (if that module exists) or the built-in placeholder.
        self._map_frame = QFrame()
        self._map_frame.setObjectName("mapPlaceholder")
        self._map_frame.setMinimumHeight(d["map_min_height"])
        self._map_frame.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self._map_layout = QVBoxLayout(self._map_frame)
        self._map_layout.setContentsMargins(
            d["map_margin_left"], d["map_margin_top"],
            d["map_margin_right"], d["map_margin_bottom"],
        )
        self._map_layout.setSpacing(d["map_spacing"])
        self._build_map_workspace(d)
        main_grid.addWidget(self._map_frame, 0, 0, 3, 3)

        # Right-side panel 1: actual workbook and dispatch figures, no invented ratios.
        analysis = QGroupBox("INVENTORY ANALYSIS")
        analysis.setObjectName("dashboardPanel")
        analysis.setMinimumWidth(d["analysis_min_width"])
        analysis.setMinimumHeight(d["analysis_min_height"])
        analysis_layout = QVBoxLayout(analysis)
        analysis_layout.setContentsMargins(d["analysis_margin_left"], d["analysis_margin_top"], d["analysis_margin_right"], d["analysis_margin_bottom"])
        analysis_layout.setSpacing(d["analysis_spacing"])
        self.dashboard_source_value = QLabel("No workbook loaded")
        self.dashboard_source_value.setWordWrap(True)
        self.dashboard_source_value.setStyleSheet(
            "color: #D0D0D5; font-size: 8pt; font-weight: 600;"
        )
        source_caption = QLabel("CURRENT WORKING FILE")
        source_caption.setStyleSheet("color: #A1A1A8; font-size: 7pt; font-weight: 700;")
        analysis_layout.addWidget(source_caption)
        analysis_layout.addWidget(self.dashboard_source_value)
        self.dashboard_analysis_items = QLabel("Inventory items       —")
        self.dashboard_analysis_active = QLabel("Active dispatch       —")
        for label in (self.dashboard_analysis_items, self.dashboard_analysis_active):
            label.setStyleSheet("color: #9A9AA2; font-size: 8pt;")
            analysis_layout.addWidget(label)
        main_grid.addWidget(analysis, 0, 3)

        # Right-side panel 2: compact live summary.
        summary = QGroupBox("INVENTORY SUMMARY")
        summary.setObjectName("dashboardPanel")
        summary.setMinimumHeight(d["summary_min_height"])
        summary_layout = QGridLayout(summary)
        summary_layout.setContentsMargins(d["summary_margin_left"], d["summary_margin_top"], d["summary_margin_right"], d["summary_margin_bottom"])
        summary_layout.setHorizontalSpacing(d["summary_h_spacing"])
        summary_layout.setVerticalSpacing(d["summary_v_spacing"])
        self.dashboard_summary_values: dict[str, QLabel] = {}
        summary_specs = (
            ("items", "TOTAL ITEMS"),
            ("dispatch", "DISPATCHED"),
            ("records", "RECORDS"),
            ("categories", "CATEGORIES"),
        )
        for i, (key, caption) in enumerate(summary_specs):
            cell = QVBoxLayout()
            value = QLabel("—")
            value.setStyleSheet(f"color: #EDEDEF; font-size: {d['summary_value_size']}pt; font-weight: 700;")
            label = QLabel(caption)
            label.setStyleSheet("color: #A1A1A8; font-size: 7pt;")
            cell.addWidget(value)
            cell.addWidget(label)
            summary_layout.addLayout(cell, i // 2, i % 2)
            self.dashboard_summary_values[key] = value
        main_grid.addWidget(summary, 1, 3)

        # Right-side panel 3: empty future module, intentionally no fake percentage.
        utilization = QGroupBox("STOCK & UTILIZATION")
        utilization.setObjectName("dashboardPanel")
        utilization.setMinimumHeight(d["utilization_min_height"])
        utilization_layout = QVBoxLayout(utilization)
        utilization_layout.setContentsMargins(d["utilization_margin_left"], d["utilization_margin_top"], d["utilization_margin_right"], d["utilization_margin_bottom"])
        utilization_layout.setSpacing(d["utilization_spacing"])
        utilization_note = QLabel(
            "Utilization indicators will be connected\n"
            "when stock movement analytics are added."
        )
        utilization_note.setWordWrap(True)
        utilization_note.setStyleSheet("color: #A1A1A8; font-size: 8pt;")
        utilization_layout.addWidget(utilization_note)
        main_grid.addWidget(utilization, 2, 3)

        main_grid.setColumnStretch(0, 1)
        main_grid.setColumnStretch(1, 1)
        main_grid.setColumnStretch(2, 1)
        main_grid.setColumnStretch(3, 1)
        main_grid.setRowStretch(0, 1)
        main_grid.setRowStretch(1, 1)
        main_grid.setRowStretch(2, 1)

        # Four compact overview tiles sit below the map, while the right column
        # receives its own fourth information panel, matching the reference grid.
        overview_grid = QGridLayout()
        overview_grid.setContentsMargins(0, 0, 0, 0)
        overview_grid.setHorizontalSpacing(d["overview_h_spacing"])
        overview_grid.setVerticalSpacing(d["overview_v_spacing"])
        self.dashboard_overview_values: dict[str, QLabel] = {}
        overview_specs = (
            ("inventory", "INVENTORY OVERVIEW", "—"),
            ("dispatch", "DISPATCH OVERVIEW", "—"),
            ("templates", "TEMPLATES OVERVIEW", "—"),
            ("history", "HISTORY OVERVIEW", "—"),
        )
        for col, (key, caption, initial) in enumerate(overview_specs):
            tile = QFrame()
            tile.setObjectName("dashboardKpiCard")
            tile.setMinimumHeight(d["overview_min_height"])
            tile_layout = QVBoxLayout(tile)
            tile_layout.setContentsMargins(d["overview_margin_left"], d["overview_margin_top"], d["overview_margin_right"], d["overview_margin_bottom"])
            tile_layout.setSpacing(2)
            title = QLabel(caption)
            title.setStyleSheet("color: #A1A1A8; font-size: 7pt; font-weight: 700;")
            value = QLabel(initial)
            value.setStyleSheet(f"color: #F4F4F6; font-size: {d['overview_value_size']}pt; font-weight: 700;")
            tile_layout.addWidget(title)
            tile_layout.addWidget(value)
            overview_grid.addWidget(tile, 0, col)
            overview_grid.setColumnStretch(col, 1)
            self.dashboard_overview_values[key] = value
        main_grid.addLayout(overview_grid, 3, 0, 1, 3)

        benefits = QGroupBox("OPERATIONAL BENEFITS")
        benefits.setObjectName("dashboardPanel")
        benefits.setMinimumHeight(d["benefits_min_height"])
        benefits_layout = QVBoxLayout(benefits)
        benefits_layout.setContentsMargins(d["benefits_margin_left"], d["benefits_margin_top"], d["benefits_margin_right"], d["benefits_margin_bottom"])
        benefits_note = QLabel(
            "Dispatch and stock efficiency indicators\n"
            "will be added when analytics are implemented."
        )
        benefits_note.setWordWrap(True)
        benefits_note.setStyleSheet("color: #A1A1A8; font-size: 7.5pt;")
        benefits_layout.addWidget(benefits_note)
        main_grid.addWidget(benefits, 3, 3)
        root.addLayout(main_grid)

        # Four empty chart panels matching the reference's bottom analytics row.
        # These are deliberate placeholders; they do not fabricate chart values.
        charts_grid = QGridLayout()
        charts_grid.setContentsMargins(0, 0, 0, 0)
        charts_grid.setHorizontalSpacing(d["charts_h_spacing"])
        charts_grid.setVerticalSpacing(d["charts_v_spacing"])
        chart_specs = (
            ("INVENTORY INFORMATION", "Inventory movement and stock history will be shown here."),
            ("DISPATCH ACTIVITY", "Dispatch activity chart will be connected here."),
            ("EQUIPMENT DISTRIBUTION", "Category distribution chart will be connected here."),
            ("INVENTORY TRENDS", "Inventory trend analysis will be shown here."),
        )
        for col, (caption, description) in enumerate(chart_specs):
            chart_panel = QGroupBox(caption)
            chart_panel.setObjectName("dashboardPanel")
            chart_panel.setMinimumHeight(d["charts_min_height"])
            chart_layout = QVBoxLayout(chart_panel)
            chart_layout.setContentsMargins(10, 20, 10, 10)
            chart_layout.setSpacing(6)
            empty = QLabel("◇")
            empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
            empty.setStyleSheet("color: #EDEDEF; font-size: 20pt;")
            chart_layout.addWidget(empty)
            note = QLabel("NO CHART DATA")
            note.setAlignment(Qt.AlignmentFlag.AlignCenter)
            note.setStyleSheet("color: #C4C4C8; font-size: 8pt; font-weight: 700;")
            chart_layout.addWidget(note)
            detail = QLabel(description)
            detail.setAlignment(Qt.AlignmentFlag.AlignCenter)
            detail.setWordWrap(True)
            detail.setStyleSheet("color: #A1A1A8; font-size: 7pt;")
            chart_layout.addWidget(detail)
            charts_grid.addWidget(chart_panel, 0, col)
            charts_grid.setColumnStretch(col, 1)
        root.addLayout(charts_grid)
        root.addStretch(1)

    # ------------------------------------------------------- inventory map
    def _build_map_workspace(self, d: dict) -> None:
        """Build the persistent INVENTORY MAP header + swappable content."""
        # --- Header (persistent) ---
        map_header = QHBoxLayout()
        map_dot = QLabel("●")
        map_dot.setStyleSheet("color: #EDEDEF; font-size: 10pt;")
        map_header.addWidget(map_dot)
        map_title_bar = QLabel("INVENTORY MAP")
        map_title_bar.setStyleSheet("color: #D0D0D5; font-size: 9pt; font-weight: 700;")
        map_header.addWidget(map_title_bar)
        map_header.addStretch(1)
        self._map_status_label = QLabel("MAP MODULE • CHECKING")
        self._map_status_label.setStyleSheet(
            "color: #6E6E76; font-size: 7pt; font-weight: 600;"
        )
        map_header.addWidget(self._map_status_label)

        # Full-screen toggle for the 3D map (opens the map in its own window).
        self._map_fullscreen_btn = QPushButton("⛶")
        self._map_fullscreen_btn.setObjectName("mapFullscreenBtn")
        self._map_fullscreen_btn.setToolTip("Full screen")
        self._map_fullscreen_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._map_fullscreen_btn.setFixedSize(26, 22)
        self._map_fullscreen_btn.clicked.connect(self.toggle_map_fullscreen)
        map_header.addWidget(self._map_fullscreen_btn)
        self._map_layout.addLayout(map_header)

        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #26262A;")
        self._map_layout.addWidget(line)

        # --- Swappable content area ---
        self._map_content = QWidget()
        self._map_content_layout = QVBoxLayout(self._map_content)
        self._map_content_layout.setContentsMargins(0, 0, 0, 0)
        self._map_content_layout.setSpacing(0)
        self._map_layout.addWidget(self._map_content, 1)

        self._map_widget: QWidget | None = None
        self._map_module = None
        self._load_map_module()

    def _load_map_module(self) -> None:
        """Try to embed an external map widget; fall back to the placeholder.

        Contract (see ``map_view.py`` stub):
            ``map_view.create_map_widget(parent) -> QWidget | None``
        When the module is absent, or returns None, the built-in placeholder
        is shown instead.
        """
        # Clear whatever was there previously (safe to call repeatedly).
        self._clear_layout(self._map_content_layout)
        self._map_widget = None
        self._map_module = None

        # Re-try the import each time so a map_view.py added after startup
        # is picked up when ``reload_map()`` is called.
        module = None
        try:
            import importlib
            module = importlib.import_module("map_view")
        except Exception:
            module = None

        if module is not None and hasattr(module, "create_map_widget"):
            try:
                widget = module.create_map_widget(self._map_content)
                if widget is not None:
                    self._map_content_layout.addWidget(widget)
                    self._map_widget = widget
                    self._map_module = module
                    self._map_status_label.setText("MAP MODULE • ACTIVE")
                    self._map_status_label.setStyleSheet(
                        "color: #EDEDEF; font-size: 7pt; font-weight: 600;"
                    )
                    self._map_fullscreen_btn.setEnabled(True)
                    return
            except Exception:
                traceback.print_exc()

        # Fallback: built-in placeholder.
        self._build_map_placeholder(self.sizing_section("dashboard"))
        self._map_status_label.setText("MAP MODULE • RESERVED")
        self._map_status_label.setStyleSheet(
            "color: #6E6E76; font-size: 7pt; font-weight: 600;"
        )
        self._map_fullscreen_btn.setEnabled(False)

    def _build_map_placeholder(self, d: dict) -> None:
        """Placeholder shown while no external map module is loaded."""
        holder = QWidget()
        holder_layout = QVBoxLayout(holder)
        holder_layout.setContentsMargins(0, 0, 0, 0)
        holder_layout.setSpacing(d["map_spacing"])
        holder_layout.addStretch(1)

        map_icon = QLabel("⌖")
        map_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        map_icon.setFixedSize(d["map_icon_size"], d["map_icon_size"])
        map_icon.setStyleSheet(
            "color: #EDEDEF; font-size: 32pt; background: #202024; "
            "border: 1px solid #3A3A42; border-radius: 22px;"
        )
        holder_layout.addWidget(map_icon, 0, Qt.AlignmentFlag.AlignHCenter)

        map_title = QLabel("INTERACTIVE EQUIPMENT MAP")
        map_title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        map_title.setStyleSheet(
            f"color: #F4F4F6; font-size: {d['map_title_size']}pt; font-weight: 700;"
        )
        holder_layout.addWidget(map_title)

        map_hint = QLabel(
            "3D map workspace reserved — no map_view.py module found.\n"
            "Add map_view.py next to this file exposing\n"
            "create_map_widget(parent) to render test_unit/render.html here."
        )
        map_hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        map_hint.setWordWrap(True)
        map_hint.setStyleSheet(
            f"color: #A1A1A8; font-size: {d['map_hint_size']}pt;"
        )
        holder_layout.addWidget(map_hint)
        holder_layout.addStretch(1)

        self._map_content_layout.addWidget(holder)

    def refresh_map(self) -> None:
        """Push the current inventory items into the map widget, if loaded.

        Optional hook on the map module:
            ``map_view.set_inventory_items(widget, items)``
        """
        if self._map_widget is None or self._map_module is None:
            return
        setter = getattr(self._map_module, "set_inventory_items", None)
        if callable(setter):
            try:
                items = self.inv_a.get_items() if self.inv_a else []
                setter(self._map_widget, items)
            except Exception:
                traceback.print_exc()

    def reload_map(self) -> None:
        """Hot-reload the map module without restarting the app.

        Useful during development: drop a new map_view.py, call this, and
        the map content area refreshes in place.
        """
        self._load_map_module()
        self.refresh_map()

    def toggle_map_fullscreen(self) -> None:
        """Open the 3D map in a full-screen window, or close it if already open."""
        window = getattr(self, "_map_fs_window", None)
        if window is not None and window.isVisible():
            window.close()
            return
        self._open_map_fullscreen()

    def _open_map_fullscreen(self) -> None:
        """Show a dedicated full-screen window hosting its own map widget."""
        dialog = QDialog(self)
        dialog.setWindowTitle("INVENTORY MAP")
        dialog.setModal(False)
        dialog_layout = QVBoxLayout(dialog)
        dialog_layout.setContentsMargins(0, 0, 0, 0)
        dialog_layout.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("mapFullscreenBar")
        bar_layout = QHBoxLayout(bar)
        bar_layout.setContentsMargins(14, 8, 10, 8)
        bar_layout.setSpacing(8)
        title = QLabel("INVENTORY MAP · FULL SCREEN")
        title.setStyleSheet("color: #F4F4F6; font-size: 9pt; font-weight: 700;")
        bar_layout.addWidget(title)
        bar_layout.addStretch(1)
        hint = QLabel("Press Esc to exit")
        hint.setStyleSheet("color: #6E6E76; font-size: 8pt;")
        bar_layout.addWidget(hint)
        exit_btn = QPushButton("✕  Exit")
        exit_btn.setObjectName("mapFullscreenExit")
        exit_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        exit_btn.clicked.connect(dialog.reject)
        bar_layout.addWidget(exit_btn)
        dialog_layout.addWidget(bar)

        widget = None
        if self._map_module is not None and hasattr(self._map_module, "create_map_widget"):
            try:
                widget = self._map_module.create_map_widget(dialog)
            except Exception:
                traceback.print_exc()
        if widget is None:
            widget = QLabel("The 3D map module is not available.")
            widget.setAlignment(Qt.AlignmentFlag.AlignCenter)
            widget.setStyleSheet("color: #8B8B93;")
            widget.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        dialog_layout.addWidget(widget, 1)

        # Mirror the inventory count currently shown in the embedded map.
        setter = getattr(self._map_module, "set_inventory_items", None) if self._map_module else None
        if callable(setter):
            try:
                setter(widget, self.inv_a.get_items() if self.inv_a else [])
            except Exception:
                traceback.print_exc()

        self._map_fs_window = dialog
        dialog.finished.connect(self._on_map_fullscreen_closed)
        dialog.showFullScreen()

    def _on_map_fullscreen_closed(self, _result: int = 0) -> None:
        self._map_fs_window = None

    # --------------------------------------------------------------- inventory
    def _build_inventory_tab(self) -> None:
        inv = self.sizing_section("inventory")
        layout = QVBoxLayout(self.inv_a_tab)
        layout.setContentsMargins(inv["margin"], inv["margin"], inv["margin"], inv["margin"])
        layout.setSpacing(inv["spacing"])
        layout.addWidget(title_label(core.tr("inv.title_a")))

        toolbar = QHBoxLayout()
        toolbar.addWidget(QLabel(core.tr("inv.search")))
        self.inv_search = QLineEdit()
        self.inv_search.setMinimumWidth(inv["search_min_width"])
        self.inv_search.textChanged.connect(lambda _t: self.refresh_inventory_table())
        toolbar.addWidget(self.inv_search)
        toolbar.addStretch(1)
        for text, slot in (
            (core.tr("inv.save_copy"), self.save_inventory),
            (core.tr("inv.delete"), self.delete_item),
            (core.tr("inv.edit"), self.edit_item),
            (core.tr("inv.add"), self.add_item),
        ):
            button = QPushButton(text)
            button.clicked.connect(slot)
            toolbar.addWidget(button)
        layout.addLayout(toolbar)

        columns = [
            ("row", core.tr("col.row"), 75),
            ("poste", core.tr("col.poste"), 70),
            ("brand", core.tr("col.brand"), 120),
            ("family", core.tr("col.family"), 90),
            ("category", core.tr("col.category"), 150),
            ("type", core.tr("col.type"), 105),
            ("description", core.tr("col.description"), 360),
            ("stock", core.tr("col.stock"), 75),
            ("location", core.tr("col.location"), 120),
            ("new_qty", core.tr("col.new_qty"), 100),
            ("state", core.tr("col.state"), 160),
        ]
        self.inventory_table = QTableWidget(0, len(columns))
        self.inventory_table.setHorizontalHeaderLabels([c[1] for c in columns])
        self.inventory_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.inventory_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.inventory_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.inventory_table.verticalHeader().setVisible(False)
        self.inventory_table.setAlternatingRowColors(True)
        header = self.inventory_table.horizontalHeader()
        for index, (_key, _label, width) in enumerate(columns):
            self.inventory_table.setColumnWidth(index, width)
        header.setSectionResizeMode(len(columns) - 1, QHeaderView.ResizeMode.Stretch)
        self.inventory_table.doubleClicked.connect(lambda _i: self.edit_item())
        layout.addWidget(self.inventory_table, 1)

    # ---------------------------------------------------------------- dispatch
    def _build_dispatch_tab(self) -> None:
        disp = self.sizing_section("dispatch")
        layout = QVBoxLayout(self.dispatch_tab)
        layout.setContentsMargins(disp["margin"], disp["margin"], disp["margin"], disp["margin"])
        layout.setSpacing(disp["spacing"])
        layout.addWidget(title_label(core.tr("disp.title")))

        top = QHBoxLayout()
        top.addWidget(QLabel(core.tr("disp.template")))
        self.template_combo = QComboBox()
        self.template_combo.setMinimumWidth(disp["template_min_width"])
        self.template_combo.currentIndexChanged.connect(lambda _i: self._on_template_change())
        top.addWidget(self.template_combo)
        manage = QPushButton(core.tr("disp.manage_templates"))
        manage.clicked.connect(lambda: self.show_page(self._page_widgets.index(self.templates_tab)))
        top.addWidget(manage)
        top.addStretch(1)
        layout.addLayout(top)

        self.meta_frame = QGroupBox(core.tr("disp.info"))
        self.meta_layout = QGridLayout(self.meta_frame)
        layout.addWidget(self.meta_frame)

        addbox = QGroupBox(core.tr("disp.addbox"))
        add_layout = QGridLayout(addbox)
        add_layout.addWidget(QLabel(core.tr("disp.equipment")), 0, 0)
        add_layout.addWidget(QLabel(core.tr("disp.quantity")), 0, 1)
        add_layout.addWidget(QLabel(core.tr("disp.observations")), 0, 2, 1, 2)

        self.item_search = SearchLineEdit(self)
        self.item_search.textChanged.connect(self._on_item_search_changed)
        self.item_search.installEventFilter(self)
        add_layout.addWidget(self.item_search, 1, 0)

        self._filter_choices = [
            ("all", core.tr("disp.filter.all")),
            ("brand", core.tr("disp.filter.brand")),
            ("category", core.tr("disp.filter.category")),
            ("location", core.tr("disp.filter.location")),
        ]
        self._filter_key_by_label = {label: key for key, label in self._filter_choices}
        self.item_filter_combo = QComboBox()
        self.item_filter_combo.addItems([label for _key, label in self._filter_choices])
        self.item_filter_combo.currentIndexChanged.connect(lambda _i: self.filter_item_combo())
        add_layout.addWidget(self.item_filter_combo, 2, 0)

        self.item_qty = QLineEdit("1")
        self.item_qty.setMaximumWidth(disp["qty_max_width"])
        add_layout.addWidget(self.item_qty, 1, 1)
        self.item_note = QLineEdit()
        add_layout.addWidget(self.item_note, 1, 2)
        add_button = mark_primary(QPushButton(core.tr("disp.add_item")))
        add_button.clicked.connect(self.add_dispatch_line)
        add_layout.addWidget(add_button, 1, 3)
        add_layout.setColumnStretch(0, 3)
        add_layout.setColumnStretch(2, 2)
        layout.addWidget(addbox)

        dcols = [
            ("name", core.tr("dcol.name"), 330),
            ("brand", core.tr("dcol.brand"), 110),
            ("category", core.tr("dcol.category"), 170),
            ("location", core.tr("dcol.location"), 110),
            ("available", core.tr("dcol.available"), 105),
            ("qty", core.tr("dcol.qty"), 85),
            ("remaining", core.tr("dcol.remaining"), 125),
            ("note", core.tr("dcol.note"), 180),
        ]
        self.dispatch_tree = QTableWidget(0, len(dcols))
        self.dispatch_tree.setHorizontalHeaderLabels([c[1] for c in dcols])
        self.dispatch_tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.dispatch_tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.dispatch_tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.dispatch_tree.verticalHeader().setVisible(False)
        for index, (_k, _l, width) in enumerate(dcols):
            self.dispatch_tree.setColumnWidth(index, width)
        self.dispatch_tree.horizontalHeader().setSectionResizeMode(len(dcols) - 1, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.dispatch_tree, 1)

        buttons = QHBoxLayout()
        primary_slots = (self.save_dispatch, self.export_dispatch_pdf)
        for text, slot in (
            (core.tr("disp.save"), self.save_dispatch),
            (core.tr("disp.export_excel"), self.export_dispatch_excel),
            (core.tr("disp.export_pdf"), self.export_dispatch_pdf),
            (core.tr("disp.print_pdf"), self.print_dispatch_pdf),
        ):
            button = QPushButton(text)
            if slot in primary_slots:
                mark_primary(button)
            button.clicked.connect(slot)
            buttons.addWidget(button)
        buttons.addStretch(1)
        clear = QPushButton(core.tr("disp.clear"))
        clear.clicked.connect(self.clear_dispatch)
        buttons.addWidget(clear)
        remove = QPushButton(core.tr("disp.remove_line"))
        remove.clicked.connect(self.remove_dispatch_line)
        buttons.addWidget(remove)
        layout.addLayout(buttons)

        # Non-intrusive suggestion popup: a borderless window that never takes focus,
        # so typing in the search box is never interrupted.
        self._sugg_popup = QListWidget(self.dispatch_tab)
        self._sugg_popup.setWindowFlags(
            Qt.WindowType.Tool
            | Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowDoesNotAcceptFocus
            | Qt.WindowType.NoDropShadowWindowHint
        )
        self._sugg_popup.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._sugg_popup.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._sugg_popup.itemClicked.connect(self._on_sugg_click)
        self._sugg_popup.hide()

        self._filter_timer = QTimer(self.dispatch_tab)
        self._filter_timer.setSingleShot(True)
        self._filter_timer.setInterval(120)
        self._filter_timer.timeout.connect(self._apply_item_filter)

        self._refresh_template_options()
        self._rebuild_meta_fields()

    # ------------------------------------------------------- template builder
    def _refresh_template_options(self) -> None:
        """Reload the template files and refresh the dispatch combo + builder list."""
        core.ensure_default_templates()
        self.templates = core.load_templates()
        self.template_by_name = {t.get("name", t.get("id")): t for t in self.templates}
        names = [t.get("name", t.get("id")) for t in self.templates]

        self.template_combo.blockSignals(True)
        current = self.template_combo.currentText()
        self.template_combo.clear()
        self.template_combo.addItems(names)
        if current in names:
            self.template_combo.setCurrentText(current)
        elif names:
            self.template_combo.setCurrentIndex(0)
        self.template_combo.blockSignals(False)

        if hasattr(self, "template_list"):
            self.template_list.blockSignals(True)
            self.template_list.clear()
            self.template_list.addItems(names)
            self.template_list.blockSignals(False)

    def _current_template(self) -> dict:
        tpl = self.template_by_name.get(self.template_combo.currentText())
        if tpl is None and self.templates:
            tpl = self.templates[0]
        if tpl is None:
            tpl = {"id": core.DEFAULT_TEMPLATE_ID, **core.default_template_parts()}
        return tpl

    def _on_template_change(self) -> None:
        self._rebuild_meta_fields()

    def _rebuild_meta_fields(self) -> None:
        """Rebuild the metadata inputs from the selected template's field definitions."""
        while self.meta_layout.count():
            item = self.meta_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
            elif item.layout() is not None:
                self._clear_layout(item.layout())

        self.dispatch_inputs: dict[str, QWidget] = {}
        fields = self._current_template().get("meta_fields") or core.default_template_parts()["meta_fields"]
        defaults = {"number": self._next_receipt_number(), "date": date.today().strftime("%d/%m/%Y"), "status": "En cours"}
        date_fields = {"date", "return_date"}
        col_count = int(self.get_sizing("dispatch", "meta_cols", 4))
        for i, field in enumerate(fields):
            key = field.get("key")
            if not key:
                continue
            label = field.get("label") or core.tr("field." + key) or key
            row, col = divmod(i, col_count)
            cell = QWidget()
            cell_layout = QVBoxLayout(cell)
            cell_layout.setContentsMargins(4, 4, 4, 4)
            cell_layout.setSpacing(2)
            cell_layout.addWidget(QLabel(label))
            if key == "status":
                combo = QComboBox()
                combo.addItems(["En cours", "Retourné", "Annulé"])
                cell_layout.addWidget(combo)
                self.dispatch_inputs[key] = combo
            elif key in date_fields:
                edit = QLineEdit(defaults.get(key, ""))
                self.dispatch_inputs[key] = edit
                date_row = QHBoxLayout()
                date_row.addWidget(edit, 1)
                today_btn = QPushButton(core.tr("disp.today"))
                today_btn.clicked.connect(lambda _c=False, e=edit: self._set_today(e))
                calendar_btn = QPushButton(core.tr("disp.calendar"))
                calendar_btn.clicked.connect(lambda _c=False, e=edit: self._open_calendar(e))
                date_row.addWidget(today_btn)
                date_row.addWidget(calendar_btn)
                cell_layout.addLayout(date_row)
            else:
                edit = QLineEdit(defaults.get(key, ""))
                cell_layout.addWidget(edit)
                self.dispatch_inputs[key] = edit
            self.meta_layout.addWidget(cell, row, col)
        for col in range(col_count):
            self.meta_layout.setColumnStretch(col, 1)

    @staticmethod
    def _clear_layout(layout) -> None:
        while layout.count():
            item = layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
            elif item.layout() is not None:
                MainWindow._clear_layout(item.layout())

    def _meta_value(self, key: str) -> str:
        widget = self.dispatch_inputs.get(key)
        if widget is None:
            return ""
        if isinstance(widget, QComboBox):
            return widget.currentText().strip()
        return widget.text().strip()

    # --------------------------------------------------------------- templates
    def _build_templates_tab(self) -> None:
        tpl = self.sizing_section("templates")
        layout = QVBoxLayout(self.templates_tab)
        layout.setContentsMargins(tpl["margin"], tpl["margin"], tpl["margin"], tpl["margin"])
        layout.setSpacing(tpl["spacing"])
        layout.addWidget(title_label(core.tr("tpl.title")))

        body = QHBoxLayout()
        left = QVBoxLayout()
        left.addWidget(QLabel(core.tr("tpl.list")))
        self.template_list = QListWidget()
        self.template_list.setMinimumWidth(tpl["list_min_width"])
        self.template_list.currentRowChanged.connect(lambda _r: self._load_template_into_editor())
        left.addWidget(self.template_list, 1)
        for text, slot in (
            (core.tr("tpl.new"), self._new_template),
            (core.tr("tpl.duplicate"), self._duplicate_template),
            (core.tr("tpl.delete"), self._delete_template),
        ):
            button = QPushButton(text)
            button.clicked.connect(slot)
            left.addWidget(button)
        left.addWidget(QLabel(core.tr("tpl.new_base")))
        base_row = QHBoxLayout()
        for lang in core.DEFAULT_TEMPLATE_LANGS:
            button = QPushButton(lang.upper())
            button.clicked.connect(lambda _c=False, l=lang: self._new_template_from_base(l))
            base_row.addWidget(button)
        left.addLayout(base_row)
        body.addLayout(left)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        editor = QWidget()
        editor_layout = QVBoxLayout(editor)
        self.tpl_widgets: dict[str, Any] = {}
        self._tpl_entry(editor_layout, "tpl.name", "name")
        self._tpl_entry(editor_layout, "tpl.doc_title", "title")
        self._tpl_entry(editor_layout, "tpl.doc_subtitle", "subtitle")
        self._tpl_text(editor_layout, "tpl.headers", "headers", 3)
        self._tpl_text(editor_layout, "tpl.footers", "footers", 3)
        self._tpl_text(editor_layout, "tpl.signatures", "signatures", 3)
        self._tpl_text(editor_layout, "tpl.meta_fields", "meta_fields", 6)
        hint = QLabel(core.tr("tpl.meta_hint", keys=", ".join(core.DISPATCH_META_KEYS)))
        hint.setStyleSheet("color: #8B8B93;")
        hint.setWordWrap(True)
        editor_layout.addWidget(hint)
        self._tpl_text(editor_layout, "tpl.columns", "columns", 9)
        hint2 = QLabel(core.tr("tpl.columns_hint", keys=", ".join(core.DISPATCH_COLUMN_KEYS)))
        hint2.setStyleSheet("color: #8B8B93;")
        hint2.setWordWrap(True)
        editor_layout.addWidget(hint2)
        save = mark_primary(QPushButton(core.tr("tpl.save")))
        save.clicked.connect(self._save_template)
        editor_layout.addWidget(save, 0, Qt.AlignmentFlag.AlignRight)
        editor_layout.addStretch(1)
        scroll.setWidget(editor)
        body.addWidget(scroll, 1)
        layout.addLayout(body, 1)

        self._refresh_template_options()
        if self.template_list.count():
            self.template_list.setCurrentRow(0)
            self._load_template_into_editor()

    def _tpl_entry(self, parent, label_key: str, key: str) -> None:
        parent.addWidget(QLabel(core.tr(label_key)))
        edit = QLineEdit()
        parent.addWidget(edit)
        self.tpl_widgets[key] = edit

    def _tpl_text(self, parent, label_key: str, key: str, height: int) -> None:
        parent.addWidget(QLabel(core.tr(label_key)))
        text = QPlainTextEdit()
        text.setFixedHeight(height * 22)
        parent.addWidget(text)
        self.tpl_widgets[key] = text

    @staticmethod
    def _set_text(widget: QPlainTextEdit, lines) -> None:
        widget.setPlainText("\n".join(str(x) for x in lines))

    @staticmethod
    def _text_lines(widget: QPlainTextEdit) -> list[str]:
        return [line.strip() for line in widget.toPlainText().splitlines() if line.strip()]

    def _set_editor(self, tpl: dict) -> None:
        self.tpl_widgets["name"].setText(tpl.get("name", ""))
        self.tpl_widgets["title"].setText(tpl.get("title", ""))
        self.tpl_widgets["subtitle"].setText(tpl.get("subtitle", ""))
        self._set_text(self.tpl_widgets["headers"], tpl.get("headers", []))
        self._set_text(self.tpl_widgets["footers"], tpl.get("footers", []))
        self._set_text(self.tpl_widgets["signatures"], tpl.get("signatures", []))
        self._set_text(self.tpl_widgets["meta_fields"],
                       [f"{f.get('key','')} | {f.get('label','')}" for f in tpl.get("meta_fields", [])])
        self._set_text(self.tpl_widgets["columns"],
                       [f"{c.get('key','')} | {c.get('label','')} | {c.get('width','')}" for c in tpl.get("columns", [])])

    def _load_template_into_editor(self) -> None:
        item = self.template_list.currentItem()
        if item is None:
            return
        tpl = self.template_by_name.get(item.text())
        if not tpl:
            return
        self._editing_template_id = tpl.get("id", "")
        self._set_editor(tpl)

    def _select_template_row(self, name: str) -> None:
        items = [self.template_list.item(i).text() for i in range(self.template_list.count())]
        if name in items:
            self.template_list.setCurrentRow(items.index(name))

    def _new_template(self) -> None:
        self._editing_template_id = ""
        self.template_list.clearSelection()
        self._set_editor({"id": "", **core.default_template_parts()})

    def _new_template_from_base(self, lang: str) -> None:
        """Start a new template pre-filled from one of the shipped base templates."""
        tpl = core.default_template_parts(lang)
        tpl["id"] = ""
        tpl["name"] = str(tpl.get("name", "Template")) + core.tr("tpl.copy_suffix")
        self._editing_template_id = ""
        self.template_list.clearSelection()
        self._set_editor(tpl)

    def _duplicate_template(self) -> None:
        item = self.template_list.currentItem()
        if item is None:
            _info(self, core.tr("tpl.select_title"), core.tr("tpl.select_msg"))
            return
        tpl = dict(self.template_by_name.get(item.text(), {}))
        self._editing_template_id = ""
        tpl["id"] = ""
        tpl["name"] = str(tpl.get("name", "Template")) + core.tr("tpl.copy_suffix")
        self._set_editor(tpl)

    def _delete_template(self) -> None:
        item = self.template_list.currentItem()
        if item is None:
            _info(self, core.tr("tpl.select_title"), core.tr("tpl.select_msg"))
            return
        name = item.text()
        tpl = self.template_by_name.get(name)
        if not tpl:
            return
        if len(self.templates) <= 1:
            _warn(self, core.tr("tpl.cannot_delete_title"), core.tr("tpl.cannot_delete_msg"))
            return
        if not _ask(self, core.tr("tpl.delete_title"), core.tr("tpl.delete_msg", name=name)):
            return
        core.delete_template(tpl.get("id", ""))
        self._editing_template_id = ""
        self._refresh_template_options()
        if self.template_list.count():
            self.template_list.setCurrentRow(0)
            self._load_template_into_editor()
        self._rebuild_meta_fields()

    def _save_template(self) -> None:
        name = self.tpl_widgets["name"].text().strip()
        if not name:
            _warn(self, core.tr("tpl.name_required_title"), core.tr("tpl.name_required_msg"))
            return
        new_id = core.safe_filename(name)
        meta_fields = []
        for line in self._text_lines(self.tpl_widgets["meta_fields"]):
            key, _, label = line.partition("|")
            key = key.strip()
            if key:
                meta_fields.append({"key": key, "label": label.strip() or key})
        columns = []
        for line in self._text_lines(self.tpl_widgets["columns"]):
            parts = [p.strip() for p in line.split("|")]
            if not parts or not parts[0]:
                continue
            columns.append({
                "key": parts[0],
                "label": parts[1] if len(parts) > 1 and parts[1] else parts[0],
                "width": core.safe_int(parts[2], 20) if len(parts) > 2 else 20,
            })
        if not meta_fields:
            meta_fields = core.default_template_parts()["meta_fields"]
        if not columns:
            columns = core.default_template_parts()["columns"]
        template = {
            "id": new_id, "name": name,
            "title": self.tpl_widgets["title"].text().strip(),
            "subtitle": self.tpl_widgets["subtitle"].text().strip(),
            "headers": self._text_lines(self.tpl_widgets["headers"]),
            "footers": self._text_lines(self.tpl_widgets["footers"]),
            "signatures": self._text_lines(self.tpl_widgets["signatures"]),
            "meta_fields": meta_fields,
            "columns": columns,
        }
        old_id = self._editing_template_id
        if old_id and old_id != new_id:
            core.delete_template(old_id)
        core.save_template(template)
        self._editing_template_id = new_id
        self._refresh_template_options()
        self._select_template_row(name)
        self._rebuild_meta_fields()
        self.statusBar().showMessage(core.tr("tpl.saved", name=name))
        _info(self, core.tr("tpl.saved_title"), core.tr("tpl.saved_msg", name=name))

    # ----------------------------------------------------------------- history
    def _build_history_tab(self) -> None:
        hist = self.sizing_section("history")
        layout = QVBoxLayout(self.history_tab)
        layout.setContentsMargins(hist["margin"], hist["margin"], hist["margin"], hist["margin"])
        layout.setSpacing(hist["spacing"])
        layout.addWidget(title_label(core.tr("hist.title")))

        bar = QHBoxLayout()
        returned = QPushButton(core.tr("hist.mark_returned"))
        returned.clicked.connect(lambda: self.set_dispatch_status("Retourné"))
        bar.addWidget(returned)
        cancelled = QPushButton(core.tr("hist.mark_cancelled"))
        cancelled.clicked.connect(lambda: self.set_dispatch_status("Annulé"))
        bar.addWidget(cancelled)
        bar.addStretch(1)
        open_excel = QPushButton(core.tr("hist.open_excel"))
        open_excel.clicked.connect(self.open_selected_excel)
        bar.addWidget(open_excel)
        open_pdf = QPushButton(core.tr("hist.open_pdf"))
        open_pdf.clicked.connect(self.open_selected_receipt)
        bar.addWidget(open_pdf)
        print_pdf = QPushButton(core.tr("hist.print_pdf"))
        print_pdf.clicked.connect(self.print_selected_receipt)
        bar.addWidget(print_pdf)
        layout.addLayout(bar)

        hcols = [
            ("number", core.tr("hcol.number"), 120),
            ("date", core.tr("hcol.date"), 100),
            ("event", core.tr("hcol.event"), 160),
            ("destination", core.tr("hcol.destination"), 180),
            ("requester", core.tr("hcol.requester"), 180),
            ("status", core.tr("hcol.status"), 100),
            ("lines", core.tr("hcol.lines"), 70),
            ("pdf", core.tr("hcol.pdf"), 300),
        ]
        self.history_tree = QTableWidget(0, len(hcols))
        self.history_tree.setHorizontalHeaderLabels([c[1] for c in hcols])
        self.history_tree.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.history_tree.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.history_tree.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.history_tree.verticalHeader().setVisible(False)
        for index, (_k, _l, width) in enumerate(hcols):
            self.history_tree.setColumnWidth(index, width)
        self.history_tree.horizontalHeader().setSectionResizeMode(len(hcols) - 1, QHeaderView.ResizeMode.Stretch)
        layout.addWidget(self.history_tree, 1)

    # ------------------------------------------------------------------ charts
    def _build_charts_tab(self) -> None:
        ch = self.sizing_section("charts")
        layout = QVBoxLayout(self.charts_tab)
        layout.setContentsMargins(ch["margin"], ch["margin"], ch["margin"], ch["margin"])
        layout.setSpacing(ch["spacing"])
        heading = QHBoxLayout()
        heading.addWidget(title_label(core.tr("chart.heading")))
        heading.addStretch(1)
        self.charts_loading = QLabel("")
        self.charts_loading.setStyleSheet("color: #8B8B93;")
        heading.addWidget(self.charts_loading)
        layout.addLayout(heading)

        controls = QHBoxLayout()
        controls.addWidget(QLabel(core.tr("chart.filter_brand")))
        self.chart_brand_combo = QComboBox()
        self.chart_brand_combo.addItem(core.tr("chart.filter_all"))
        self.chart_brand_combo.currentIndexChanged.connect(lambda _i: self.refresh_charts())
        controls.addWidget(self.chart_brand_combo)
        controls.addWidget(QLabel(core.tr("chart.filter_category")))
        self.chart_cat_combo = QComboBox()
        self.chart_cat_combo.addItem(core.tr("chart.filter_all"))
        self.chart_cat_combo.currentIndexChanged.connect(lambda _i: self.refresh_charts())
        controls.addWidget(self.chart_cat_combo)
        self._chart_sort_desc = True
        self.chart_sort_btn = QPushButton(core.tr("chart.sort_desc"))
        self.chart_sort_btn.clicked.connect(self._toggle_chart_sort)
        controls.addWidget(self.chart_sort_btn)
        controls.addStretch(1)
        for text, which in (
            (core.tr("chart.export_pie"), "pie"),
            (core.tr("chart.export_bar"), "bar"),
            (core.tr("chart.export_multi"), "multi"),
        ):
            button = QPushButton(text)
            button.clicked.connect(lambda _c=False, w=which: self._export_chart(w))
            controls.addWidget(button)
        refresh = QPushButton(core.tr("chart.refresh"))
        refresh.clicked.connect(self.refresh_charts)
        controls.addWidget(refresh)
        layout.addLayout(controls)

        if FigureCanvas is None:
            message = QLabel(core.tr("chart.needs_matplotlib"))
            message.setStyleSheet("color: #EDEDEF;")
            message.setWordWrap(True)
            layout.addWidget(message)
            self.pie_panel = self.bar_panel = self.multi_panel = None
            layout.addStretch(1)
            return

        body = QGridLayout()
        figsize = (ch["fig_width"], ch["fig_height"])
        self.pie_panel = ChartPanel(RETRO["bg"], figsize=figsize, dpi=ch["dpi"])
        self.bar_panel = ChartPanel(RETRO["bg"], figsize=figsize, dpi=ch["dpi"])
        self.multi_panel = ChartPanel(RETRO["bg"], figsize=figsize, dpi=ch["dpi"])
        body.addWidget(self.pie_panel, 0, 0)
        body.addWidget(self.bar_panel, 0, 1)
        body.addWidget(self.multi_panel, 1, 0, 1, 2)
        body.setColumnStretch(0, 1)
        body.setColumnStretch(1, 1)
        body.setRowStretch(0, 1)
        body.setRowStretch(1, 1)
        layout.addLayout(body, 1)

        # Clicking a chart reopens it in a large popup window.
        self.pie_panel.canvas.mpl_connect("button_press_event", lambda _e: self._open_chart_popup("pie"))
        self.bar_panel.canvas.mpl_connect("button_press_event", lambda _e: self._open_chart_popup("bar"))
        self.multi_panel.canvas.mpl_connect("button_press_event", lambda _e: self._open_chart_popup("multi"))

    def _chart_items(self):
        return self.inv_a.get_items() if self.inv_a else []

    @staticmethod
    def _category_of(item, unknown: str) -> str:
        return (item.category or "").strip() or (item.item_type or "").strip() or unknown

    def _toggle_chart_sort(self) -> None:
        self._chart_sort_desc = not self._chart_sort_desc
        self.chart_sort_btn.setText(core.tr("chart.sort_desc") if self._chart_sort_desc else core.tr("chart.sort_asc"))
        self.refresh_charts()

    def refresh_charts(self) -> None:
        """Show the loading state, then redraw the three charts on the next cycle."""
        if FigureCanvas is None or not hasattr(self, "charts_loading"):
            return
        self.charts_loading.setText(core.tr("chart.loading"))
        QTimer.singleShot(60, self._render_charts)

    def _render_charts(self) -> None:
        if FigureCanvas is None or getattr(self, "pie_panel", None) is None:
            return
        items = self._chart_items()
        unknown = core.tr("chart.unknown")
        self._populate_chart_filters(items, unknown)
        self._chart_export_data = {}
        self._render_pie(items, unknown)
        self._render_bar(items, unknown)
        self._render_multi(items, unknown)
        self.charts_loading.setText(core.tr("chart.ready", count=len(items)) if items else core.tr("chart.empty"))

    def _populate_chart_filters(self, items, unknown: str) -> None:
        all_label = core.tr("chart.filter_all")
        brands = sorted({(it.brand or "").strip() or unknown for it in items})
        cats = sorted({self._category_of(it, unknown) for it in items})
        for combo, values in (
            (self.chart_brand_combo, [all_label] + brands),
            (self.chart_cat_combo, [all_label] + cats),
        ):
            current = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(values)
            if current in values:
                combo.setCurrentText(current)
            combo.blockSignals(False)

    def _show_empty(self, ax) -> None:
        ax.text(0.5, 0.5, core.tr("chart.empty"), ha="center", va="center", transform=ax.transAxes,
                color=RETRO["ink"], fontsize=9, fontfamily="sans-serif", wrap=True)
        ax.set_xticks([])
        ax.set_yticks([])

    def _attach_tooltip(self, panel, ax, getter) -> None:
        old = getattr(panel, "_tooltip_cid", None)
        if old is not None:
            try:
                panel.canvas.mpl_disconnect(old)
            except Exception:
                pass
        annot = ax.annotate("", xy=(0, 0), xytext=(12, 12), textcoords="offset points",
                            bbox=dict(boxstyle="round,pad=0.4", fc=RETRO["paper"], ec=RETRO["ink"], lw=1.0),
                            color=RETRO["ink"], fontsize=8, fontfamily="sans-serif", zorder=10)
        annot.set_visible(False)

        def on_move(event):
            text = ""
            if event.inaxes == ax:
                try:
                    text = getter(event) or ""
                except Exception:
                    text = ""
            if text:
                annot.xy = (event.xdata, event.ydata)
                annot.set_text(text)
                annot.set_visible(True)
                panel.canvas.draw_idle()
            elif annot.get_visible():
                annot.set_visible(False)
                panel.canvas.draw_idle()

        panel._tooltip_cid = panel.canvas.mpl_connect("motion_notify_event", on_move)

    def _render_pie(self, items, unknown: str, panel=None) -> None:
        from collections import Counter
        panel = panel if panel is not None else self.pie_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, core.tr("chart.pie_title"))
        counts = Counter((it.brand or "").strip() or unknown for it in items)
        if not counts:
            self._show_empty(ax)
            fig.subplots_adjust(left=0.02, right=0.98, top=0.88, bottom=0.12)
            panel.canvas.draw_idle()
            return
        brands = list(counts.keys())
        values = [counts[b] for b in brands]
        total = sum(values) or 1
        colors = [RETRO["palette"][i % len(RETRO["palette"])] for i in range(len(brands))]
        wedges, _texts, autotexts = ax.pie(
            values, colors=colors, startangle=90, counterclock=False,
            wedgeprops={"edgecolor": RETRO["ink"], "linewidth": 1.1},
            autopct=lambda p: f"{p:.0f}%",
            textprops={"color": RETRO["ink"], "fontsize": 7, "fontfamily": "sans-serif"},
        )
        for at in autotexts:
            at.set_color(RETRO["ink"])
            at.set_fontsize(7)
        labels = [f"{b} ({counts[b]})" for b in brands]
        leg = ax.legend(wedges, labels, title=core.tr("chart.legend_brand"), loc="upper center",
                        bbox_to_anchor=(0.5, -0.02), ncol=2 if len(labels) <= 8 else 3, fontsize=7)
        retro_style_legend(leg)
        if leg.get_title():
            leg.get_title().set_color(RETRO["ink"])
            leg.get_title().set_fontfamily("sans-serif")
            leg.get_title().set_fontsize(8)

        def getter(event):
            if event.inaxes != ax:
                return ""
            for i, wedge in enumerate(wedges):
                if wedge.contains(event)[0]:
                    return core.tr("chart.tooltip_count", brand=brands[i], count=values[i],
                                   pct=f"{values[i] * 100.0 / total:.1f}")
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.pie_panel:
            self._chart_export_data["pie"] = (
                ["Brand", "Count", "Percent"],
                [[b, counts[b], round(counts[b] * 100.0 / total, 2)] for b in brands],
            )
        fig.subplots_adjust(left=0.02, right=0.98, top=0.9, bottom=0.22)
        panel.canvas.draw_idle()

    def _render_bar(self, items, unknown: str, panel=None) -> None:
        from collections import Counter
        panel = panel if panel is not None else self.bar_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, core.tr("chart.bar_title"))
        totals: Counter = Counter()
        for it in items:
            totals[self._category_of(it, unknown)] += max(0, core.safe_int(it.stock))
        if not totals:
            self._show_empty(ax)
            fig.subplots_adjust(left=0.12, right=0.98, top=0.88, bottom=0.12)
            panel.canvas.draw_idle()
            return
        pairs = sorted(totals.items(), key=lambda kv: kv[1], reverse=self._chart_sort_desc)
        cats = [p[0] for p in pairs]
        vals = [p[1] for p in pairs]
        colors = [RETRO["palette"][i % len(RETRO["palette"])] for i in range(len(cats))]
        bars = ax.bar(cats, vals, color=colors, edgecolor=RETRO["ink"], linewidth=1.0)
        ax.set_xlabel(core.tr("chart.axis_category"), color=RETRO["ink"], fontsize=8, fontfamily="sans-serif")
        ax.set_ylabel(core.tr("chart.axis_quantity"), color=RETRO["ink"], fontsize=8, fontfamily="sans-serif")
        ax.tick_params(axis="x", labelrotation=30)
        for label in ax.get_xticklabels():
            label.set_horizontalalignment("right")
        for bar, value in zip(bars, vals):
            ax.annotate(str(value), (bar.get_x() + bar.get_width() / 2, value), ha="center", va="bottom",
                        fontsize=7, color=RETRO["ink"], fontfamily="sans-serif")

        def getter(event):
            if event.inaxes != ax:
                return ""
            for i, bar in enumerate(bars):
                if bar.contains(event)[0]:
                    return core.tr("chart.tooltip_bar", category=cats[i], value=vals[i])
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.bar_panel:
            self._chart_export_data["bar"] = (
                [core.tr("chart.axis_category"), core.tr("chart.axis_quantity")],
                [[c, v] for c, v in zip(cats, vals)],
            )
        fig.subplots_adjust(left=0.12, right=0.98, top=0.9, bottom=0.3)
        panel.canvas.draw_idle()

    def _render_multi(self, items, unknown: str, panel=None) -> None:
        panel = panel if panel is not None else self.multi_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, core.tr("chart.multi_title"))
        all_label = core.tr("chart.filter_all")
        brand_filter = self.chart_brand_combo.currentText()
        cat_filter = self.chart_cat_combo.currentText()
        rows = []
        for it in items:
            brand = (it.brand or "").strip() or unknown
            cat = self._category_of(it, unknown)
            if brand_filter != all_label and brand != brand_filter:
                continue
            if cat_filter != all_label and cat != cat_filter:
                continue
            rows.append((cat, (it.item_type or "").strip() or unknown, brand, max(0, core.safe_int(it.stock))))
        if not rows:
            self._show_empty(ax)
            fig.subplots_adjust(left=0.08, right=0.98, top=0.88, bottom=0.12)
            panel.canvas.draw_idle()
            return
        types = sorted({r[1] for r in rows})
        type_index = {t: i for i, t in enumerate(types)}
        brands = sorted({r[2] for r in rows})
        by_brand: dict[str, list] = {}
        for row in rows:
            by_brand.setdefault(row[2], []).append(row)
        collections = []
        for i, brand in enumerate(brands):
            xs = [r[3] for r in by_brand[brand]]
            ys = [type_index[r[1]] for r in by_brand[brand]]
            coll = ax.scatter(xs, ys, s=80, color=RETRO["palette"][i % len(RETRO["palette"])],
                              edgecolors=RETRO["ink"], linewidths=0.8, alpha=0.9, zorder=3, label=brand)
            collections.append((coll, by_brand[brand]))
        ax.set_yticks(range(len(types)))
        ax.set_yticklabels(types, fontsize=8, fontfamily="sans-serif")
        ax.set_xlabel(core.tr("chart.axis_stock"), color=RETRO["ink"], fontsize=8, fontfamily="sans-serif")
        ax.set_ylabel(core.tr("chart.axis_type"), color=RETRO["ink"], fontsize=8, fontfamily="sans-serif")
        ax.set_ylim(-0.8, len(types) - 0.2)
        leg = ax.legend(loc="center left", bbox_to_anchor=(1.0, 0.5), title=core.tr("chart.legend_brand"),
                        fontsize=7, scatterpoints=1)
        retro_style_legend(leg)
        if leg.get_title():
            leg.get_title().set_color(RETRO["ink"])
            leg.get_title().set_fontfamily("sans-serif")
            leg.get_title().set_fontsize(8)

        def getter(event):
            if event.inaxes != ax:
                return ""
            for coll, rowset in collections:
                try:
                    contains, info = coll.contains(event)
                except Exception:
                    continue
                if contains and len(info.get("ind", [])) > 0:
                    _cat, typ, brand, stock = rowset[info["ind"][0]]
                    return core.tr("chart.tooltip_point", type=typ, brand=brand, stock=stock)
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.multi_panel:
            self._chart_export_data["multi"] = (
                [core.tr("chart.axis_category"), core.tr("chart.axis_type"),
                 core.tr("chart.legend_brand"), core.tr("chart.axis_stock")],
                [[r[0], r[1], r[2], r[3]] for r in rows],
            )
        fig.subplots_adjust(left=0.16, right=0.82, top=0.9, bottom=0.12)
        panel.canvas.draw_idle()

    def _open_chart_popup(self, which: str) -> None:
        """Open a large window showing the clicked chart (click-to-enlarge)."""
        if FigureCanvas is None or getattr(self, "pie_panel", None) is None:
            return
        if which == "pie":
            title, painter = core.tr("chart.pie_title"), self._render_pie
        elif which == "bar":
            title, painter = core.tr("chart.bar_title"), self._render_bar
        else:
            title, painter = core.tr("chart.multi_title"), self._render_multi
        items = self._chart_items()

        dialog = QDialog(self)
        dialog.setWindowTitle(title)
        dialog.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
        screen = self.screen().availableGeometry() if self.screen() else None
        if screen is not None:
            dialog.resize(max(640, int(screen.width() * 0.85)), max(420, int(screen.height() * 0.82)))
        else:
            dialog.resize(900, 640)

        panel = ChartPanel(RETRO["bg"])

        def paint():
            painter(items, core.tr("chart.unknown"), panel=panel)

        # ``redraw`` makes the panel re-render for the new aspect ratio on every resize,
        # so titles, legends and labels are never clipped at extreme window shapes.
        panel._redraw = paint
        layout = QVBoxLayout(dialog)
        layout.addWidget(panel)
        dialog._chart_panel = panel  # keep a reference so the panel is not garbage-collected
        dialog.show()
        QTimer.singleShot(0, panel.sync_size)

    def _export_chart(self, which: str) -> None:
        data = getattr(self, "_chart_export_data", {}).get(which)
        if not data or not data[1]:
            _info(self, core.tr("chart.export_empty_title"), core.tr("chart.export_empty_msg"))
            return
        headers, rows = data
        default_name = {"pie": "brand_distribution", "bar": "category_quantities", "multi": "stock_type_brand"}.get(which, "chart")
        path, _selected = QFileDialog.getSaveFileName(
            self, core.tr("chart.export_title"), f"{default_name}.csv",
            f"{core.tr('chart.export_csv')} (*.csv)",
        )
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as fh:
                writer = csv.writer(fh)
                writer.writerow(headers)
                writer.writerows(rows)
            _info(self, core.tr("chart.exported_title"), core.tr("chart.exported_msg", path=path))
            self.statusBar().showMessage(core.tr("chart.exported_status", path=path))
        except Exception as e:
            _error(self, core.tr("chart.export_failed_title"), str(e))

    # ----------------------------------------------------------- workbook load
    def _auto_load_workbooks(self) -> None:
        # 1) Reopen the working copy remembered in the config file (no reselection needed).
        config = core.load_config()
        originals = config.get("original_paths") or {}
        workings = config.get("working_paths") or {}
        org = originals.get("A") or originals.get("B")
        wrk = workings.get("A") or workings.get("B")
        if org and Path(org).exists():
            self.original_paths = {"A": org}
            if wrk and Path(wrk).exists():
                try:
                    self.working_paths = {"A": wrk}
                    self.load_workbooks(wrk)
                    self.statusBar().showMessage(core.tr("status.restored"))
                    return
                except Exception as e:
                    _warn(self, core.tr("msg.workbook_loading_title"), str(e))
            else:
                # Working copy is missing: recreate it from the remembered original.
                try:
                    self.create_working_copies(org, confirm=False)
                    self.statusBar().showMessage(core.tr("status.restored"))
                    return
                except Exception as e:
                    _warn(self, core.tr("msg.workbook_loading_title"), str(e))
        # 2) Fall back to the default workbook name next to the application (this is
        #    where the installer places the bundled workbook, so a fresh install works
        #    without the user having to select anything).
        base = core.BASE_DIR
        candidates_a = [base / "Inventaire General TECHNIQUE TLS.xlsx", Path("/mnt/data/Inventaire General TECHNIQUE TLS.xlsx")]
        pa = next((p for p in candidates_a if p.exists()), None)
        if pa:
            try:
                self.create_working_copies(str(pa), confirm=True)
                return
            except Exception as e:
                _warn(self, core.tr("msg.workbook_loading_title"), str(e))
        self.choose_files()

    def choose_files(self) -> None:
        path, _selected = QFileDialog.getOpenFileName(
            self, core.tr("msg.select_workbook_a"), "",
            f"{core.tr('label.excel_workbooks')} (*.xlsx)",
        )
        if not path:
            return
        try:
            self.create_working_copies(path, confirm=True)
        except Exception as e:
            _error(self, core.tr("msg.could_not_prepare_title"), str(e))

    def create_working_copies(self, original_a: str, confirm: bool = True) -> bool:
        """Copy the selected workbook into WORK_DIR and load the copy for editing."""
        if confirm and not _ask(
            self,
            core.tr("msg.create_copies_title"),
            core.tr("msg.create_copies_body", dir=str(core.WORK_DIR)),
        ):
            return False
        core.WORK_DIR.mkdir(parents=True, exist_ok=True)
        wa = core.WORK_DIR / Path(original_a).name
        import shutil
        shutil.copy2(original_a, wa)
        self.original_paths = {"A": str(Path(original_a))}
        self.working_paths = {"A": str(wa)}
        core.update_config(
            original_paths=self.original_paths,
            working_paths=self.working_paths,
            updated_at=datetime.now().isoformat(timespec="seconds"),
            language=core.get_language(),
        )
        self.load_workbooks(str(wa))
        self.has_unsaved_changes = False
        self._update_dirty_state()
        return True

    def load_workbooks(self, working_a: str) -> None:
        self.inv_a = WorkbookInventory(working_a)
        self._update_path_labels(working_a)
        self.refresh_all()
        self.statusBar().showMessage(core.tr("status.loaded"))

    def _update_path_labels(self, working_a: str | None = None) -> None:
        """Refresh the header label that shows the active working copy."""
        pa = working_a or self.working_paths.get("A", "")
        if pa:
            original = Path(self.original_paths["A"]).name if self.original_paths.get("A") else "—"
            self.path_a_label.setText(core.tr("path.working_a", name=Path(pa).name, original=original))

    def refresh_all(self) -> None:
        self.refresh_inventory_table()
        self.refresh_dashboard()
        self.refresh_history()
        self.refresh_item_combo()
        self.refresh_charts()
        self.refresh_map()

    def refresh_inventory_table(self) -> None:
        source = self.inv_a
        table = self.inventory_table
        table.setRowCount(0)
        if not source:
            return
        query = self.inv_search.text().strip().casefold()
        rows = []
        for item in source.get_items():
            searchable = " ".join([item.poste, item.brand, item.family, item.category, item.item_type,
                                   item.description, item.location, item.state]).casefold()
            if query and query not in searchable:
                continue
            rows.append(item)
        table.setRowCount(len(rows))
        for r, item in enumerate(rows):
            values = [item.row, item.poste, item.brand, item.family, item.category, item.item_type,
                      item.description, item.stock, item.location, item.new_qty, item.state]
            for c, value in enumerate(values):
                cell = QTableWidgetItem(str(value))
                if c == 0:
                    cell.setData(Qt.ItemDataRole.UserRole, item.row)
                table.setItem(r, c, cell)

    def _selected_item(self) -> InventoryItem | None:
        row = self.inventory_table.currentRow()
        if row < 0:
            _info(self, core.tr("msg.select_item_title"), core.tr("msg.select_item_msg"))
            return None
        if not self.inv_a:
            return None
        cell = self.inventory_table.item(row, 0)
        excel_row = cell.data(Qt.ItemDataRole.UserRole) if cell else None
        return next((x for x in self.inv_a.get_items() if x.row == excel_row), None)

    def _next_poste(self) -> str:
        nums = [core.safe_int(x.poste, 0) for x in self.inv_a.get_items()] if self.inv_a else []
        return str(max(nums, default=0) + 1)

    def confirm_workbook_write(self) -> bool:
        msg = core.tr(
            "msg.confirm_write_body",
            label=core.tr("label.original_inventory"),
            working=self.working_paths.get("A") or "—",
            original=self.original_paths.get("A") or "—",
        )
        msg += core.tr("msg.continue")
        return _ask(self, core.tr("msg.confirm_write_title"), msg)

    def _update_dirty_state(self) -> None:
        if not hasattr(self, "dirty_label"):
            return
        if self.has_unsaved_changes:
            self.dirty_label.setText(core.tr("bar.unsaved"))
            self.dirty_label.setStyleSheet("color: #EDEDEF;")
        else:
            self.dirty_label.setText(core.tr("bar.no_changes"))
            self.dirty_label.setStyleSheet("color: #8B8B93;")

    def _mark_dirty(self) -> None:
        self.has_unsaved_changes = True
        self._update_dirty_state()

    def commit_to_originals(self) -> None:
        """Warn the user and copy the edited working copy over the original workbook."""
        if not (self.working_paths.get("A") and self.original_paths.get("A")):
            _warn(self, core.tr("msg.nothing_to_save_title"), core.tr("msg.load_first"))
            return
        if not _ask(self, core.tr("msg.commit_title"), core.tr("msg.commit_body", original=self.original_paths["A"])):
            return
        try:
            import shutil
            core.app_data_setup()
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            src = Path(self.working_paths["A"])
            dst = Path(self.original_paths["A"])
            if dst.exists():
                shutil.copy2(dst, core.BACKUP_DIR / f"{dst.stem}_original_backup_{stamp}{dst.suffix}")
            shutil.copy2(src, dst)
            self.has_unsaved_changes = False
            self._update_dirty_state()
            self.statusBar().showMessage(core.tr("status.originals_updated"))
            _info(self, core.tr("msg.saved_originals_title"), core.tr("msg.saved_originals_msg", backup=str(core.BACKUP_DIR)))
        except PermissionError as e:
            _error(self, core.tr("msg.save_failed_title"), core.tr("msg.commit_failed_msg", error=str(e)))
        except Exception as e:
            _error(self, core.tr("msg.save_failed_title"), str(e))

    # ---------------------------------------------------------- inventory edit
    def add_item(self) -> None:
        if not self.inv_a:
            _warn(self, core.tr("msg.workbook_missing_title"), core.tr("msg.load_first"))
            return
        if not self.confirm_workbook_write():
            return
        dialog = ItemDialog(self, core.tr("dlg.add_title"), next_poste=self._next_poste())
        if dialog.exec() != QDialog.DialogCode.Accepted or dialog.result_item is None:
            return
        try:
            self.inv_a.write_item(dialog.result_item)
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            self.statusBar().showMessage(core.tr("status.new_item", name=self.inv_a.path.name))
        except Exception as e:
            _error(self, core.tr("msg.save_failed_title"), str(e))

    def edit_item(self) -> None:
        item = self._selected_item()
        if not self.inv_a or not item:
            return
        if not self.confirm_workbook_write():
            return
        dialog = ItemDialog(self, core.tr("dlg.edit_title"), item=item)
        if dialog.exec() != QDialog.DialogCode.Accepted or dialog.result_item is None:
            return
        try:
            dialog.result_item.row = item.row
            self.inv_a.write_item(dialog.result_item, row=item.row)
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            self.statusBar().showMessage(core.tr("status.item_updated", row=item.row))
        except Exception as e:
            _error(self, core.tr("msg.save_failed_title"), str(e))

    def delete_item(self) -> None:
        item = self._selected_item()
        if not self.inv_a or not item:
            return
        active_qty = self.active_dispatched_by_row().get(item.row, 0)
        if active_qty:
            _warn(self, core.tr("msg.active_dispatch_title"), core.tr("msg.active_dispatch_msg", qty=active_qty))
            return
        if not self.confirm_workbook_write():
            return
        if not _ask(self, core.tr("msg.confirm_delete_title"), core.tr("msg.confirm_delete_msg", desc=item.description)):
            return
        try:
            self.inv_a.delete_item(item.row)
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            self.statusBar().showMessage(core.tr("status.item_cleared", row=item.row))
        except Exception as e:
            _error(self, core.tr("msg.delete_failed_title"), str(e))

    def save_inventory(self) -> None:
        if not self.inv_a:
            _warn(self, core.tr("msg.workbook_missing_title"), core.tr("msg.load_first"))
            return
        if not self.confirm_workbook_write():
            return
        try:
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            _info(self, core.tr("msg.saved_title"), core.tr("msg.working_saved", backup=str(core.BACKUP_DIR)))
        except Exception as e:
            _error(self, core.tr("msg.save_failed_title"), str(e))

    def active_dispatched_by_row(self) -> dict[int, int]:
        totals: dict[int, int] = {}
        for record in self.history:
            if record.get("status", "En cours") not in ("En cours", "Pending", "In progress"):
                continue
            for line in record.get("items", []):
                row = core.safe_int(line.get("inventory_row"), -1)
                if row > 0:
                    totals[row] = totals.get(row, 0) + core.safe_int(line.get("quantity"))
        return totals

    def available_stock(self, item: InventoryItem) -> int:
        issued = self.active_dispatched_by_row().get(item.row, 0)
        return max(0, item.stock - issued)

    def refresh_item_combo(self) -> None:
        self._item_index = []
        self.combo_items = {}
        if not self.inv_a:
            return
        for x in self.inv_a.get_items():
            label = f"{x.poste} | {x.description} | {x.brand} | {x.location} (row {x.row})"
            self.combo_items[label] = x
            # Precompute the lower-cased field values once per item (a searchable
            # index) so partial-match filtering stays fast even for large inventories.
            self._item_index.append({
                "label": label,
                "item": x,
                "all": " ".join([x.poste, x.description, x.brand, x.family,
                                 x.category, x.item_type, x.location]).casefold(),
                "brand": x.brand.casefold(),
                "category": f"{x.category} {x.item_type}".casefold(),
                "location": x.location.casefold(),
            })

    def _current_filter_key(self) -> str:
        """Return the search-index key matching the selected criteria (default 'all')."""
        return self._filter_key_by_label.get(self.item_filter_combo.currentText(), "all")

    # ------------------------------------------------- equipment search popup
    def _on_item_search_changed(self, _text: str) -> None:
        self._filter_timer.start()

    def filter_item_combo(self) -> None:
        self._filter_timer.start()

    def _apply_item_filter(self) -> None:
        query = self.item_search.text().casefold().strip()
        if not query:
            self._hide_item_suggestions()
            return
        key = self._current_filter_key()
        matches = [e["label"] for e in self._item_index if query in e[key]]
        self._show_item_suggestions(matches)

    def _show_item_suggestions(self, matches) -> None:
        if not matches:
            self._hide_item_suggestions()
            return
        self._sugg_popup.clear()
        for value in matches[: self._SUGGESTION_LIMIT]:
            self._sugg_popup.addItem(value)
        rows = min(len(matches), 8)
        row_height = self._sugg_popup.sizeHintForRow(0) if self._sugg_popup.count() else 20
        if row_height <= 0:
            row_height = 20
        self._sugg_popup.setFixedSize(max(self.item_search.width(), 260), rows * row_height + 4)
        position = self.item_search.mapToGlobal(QPoint(0, self.item_search.height()))
        self._sugg_popup.move(position)
        self._sugg_popup.show()
        self._sugg_popup.raise_()

    def _hide_item_suggestions(self) -> None:
        self._sugg_popup.hide()

    def _open_suggestions_for_current(self) -> None:
        """Show suggestions for the current text (all items when the box is empty)."""
        query = self.item_search.text().casefold().strip()
        if query:
            key = self._current_filter_key()
            matches = [e["label"] for e in self._item_index if query in e[key]]
        else:
            matches = [e["label"] for e in self._item_index]
        self._show_item_suggestions(matches)

    def _move_item_suggestion(self, delta: int) -> None:
        size = self._sugg_popup.count()
        if not size:
            return
        current = self._sugg_popup.currentRow()
        if current < 0:
            index = size - 1 if delta < 0 else 0
        else:
            index = current + delta
        index = max(0, min(size - 1, index))
        self._sugg_popup.setCurrentRow(index)

    def _accept_item_suggestion(self) -> None:
        item = self._sugg_popup.currentItem()
        if item is None:
            return
        self.item_search.setText(item.text())
        self._hide_item_suggestions()
        self.item_search.setFocus()

    def _on_sugg_click(self, item) -> None:
        self.item_search.setText(item.text())
        self._hide_item_suggestions()
        self.item_search.setFocus()

    _SUGGESTION_LIMIT = 50

    def handle_suggestion_key(self, event) -> bool:
        """Handle Up/Down/Return/Escape for the equipment suggestion popup.

        Returns True when the key was consumed so the line edit does not process it.
        """
        key = event.key()
        if key == Qt.Key.Key_Down:
            if not self._sugg_popup.isVisible():
                self._open_suggestions_for_current()
            self._move_item_suggestion(1)
            return True
        if key == Qt.Key.Key_Up:
            if not self._sugg_popup.isVisible():
                self._open_suggestions_for_current()
            self._move_item_suggestion(-1)
            return True
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if self._sugg_popup.isVisible() and self._sugg_popup.count():
                self._accept_item_suggestion()
                return True
            return False
        if key == Qt.Key.Key_Escape:
            self._hide_item_suggestions()
            return True
        return False

    def eventFilter(self, obj, event) -> bool:
        if obj is getattr(self, "item_search", None) and event.type() == QEvent.Type.FocusOut:
            QTimer.singleShot(80, self._hide_item_suggestions)
        return super().eventFilter(obj, event)

    # ----------------------------------------------------------- dispatch line
    def add_dispatch_line(self) -> None:
        if not self.inv_a:
            _warn(self, core.tr("msg.workbook_missing_title"), core.tr("msg.load_first"))
            return
        selected = self.item_search.text().strip()
        item = self.combo_items.get(selected)
        if item is None:
            # Allow typed partial search and resolve only when exactly one match
            # exists, honouring the currently selected search criteria.
            q = selected.casefold()
            key = self._current_filter_key()
            matches = [e["item"] for e in self._item_index if q and q in e[key]]
            if len(matches) == 1:
                item = matches[0]
            else:
                _warn(self, core.tr("msg.choose_equipment_title"), core.tr("msg.choose_equipment_msg"))
                return
        try:
            qty = int(float(self.item_qty.text().replace(",", ".")))
            if qty <= 0:
                raise ValueError
        except ValueError:
            _warn(self, core.tr("msg.invalid_qty_title"), core.tr("msg.invalid_qty_msg"))
            return
        already = sum(x["quantity"] for x in self.current_receipt_items if x["inventory_row"] == item.row)
        available = self.available_stock(item) - already
        if qty > available:
            _warn(self, core.tr("msg.insufficient_title"),
                  core.tr("msg.insufficient_msg", qty=qty, available=max(0, available)))
            return
        self.current_receipt_items.append({
            "inventory_row": item.row, "poste": item.poste, "brand": item.brand, "family": item.family,
            "category": item.category, "type": item.item_type, "description": item.description,
            "location": item.location, "state": item.state, "stock_at_dispatch": self.available_stock(item),
            "quantity": qty, "observation": self.item_note.text().strip(),
        })
        self.item_qty.setText("1")
        self.item_note.setText("")
        self.refresh_dispatch_tree()

    def refresh_dispatch_tree(self) -> None:
        table = self.dispatch_tree
        table.setRowCount(0)
        per_row: dict[int, int] = {}
        table.setRowCount(len(self.current_receipt_items))
        for i, line in enumerate(self.current_receipt_items):
            row = line["inventory_row"]
            per_row[row] = per_row.get(row, 0) + line["quantity"]
            remaining = line["stock_at_dispatch"] - per_row[row]
            values = [
                f"{line['poste']} {line['description']}", line["brand"], f"{line['category']} / {line['type']}",
                line["location"], line["stock_at_dispatch"], line["quantity"], remaining, line["observation"],
            ]
            for c, value in enumerate(values):
                cell = QTableWidgetItem(str(value))
                if c == 0:
                    cell.setData(Qt.ItemDataRole.UserRole, i)
                table.setItem(i, c, cell)

    def remove_dispatch_line(self) -> None:
        row = self.dispatch_tree.currentRow()
        if row < 0 or row >= len(self.current_receipt_items):
            return
        self.current_receipt_items.pop(row)
        self.refresh_dispatch_tree()

    def clear_dispatch(self) -> None:
        if self.current_receipt_items and not _ask(self, core.tr("msg.clear_receipt_title"), core.tr("msg.clear_receipt_msg")):
            return
        self.current_receipt_items.clear()
        self.refresh_dispatch_tree()

    def _set_today(self, edit: QLineEdit) -> None:
        edit.setText(date.today().strftime("%d/%m/%Y"))

    def _open_calendar(self, edit: QLineEdit) -> None:
        try:
            initial = datetime.strptime(edit.text().strip(), "%d/%m/%Y").date()
        except ValueError:
            initial = date.today()
        dialog = CalendarDialog(self, initial_date=initial)
        if dialog.exec() == QDialog.DialogCode.Accepted and dialog.selected:
            edit.setText(dialog.selected.strftime("%d/%m/%Y"))

    def _next_receipt_number(self) -> str:
        year = date.today().year
        nums = []
        for rec in getattr(self, "history", []):
            m = __import__("re").search(r"(\d+)$", rec.get("number", ""))
            if m and str(year) in rec.get("number", ""):
                nums.append(int(m.group(1)))
        return f"BS-{year}-{max(nums, default=0)+1:03d}"

    def _collect_receipt(self) -> tuple[dict, dict] | None:
        """Validate the current draft and return ``(meta, template)``.

        Shared by every export/print action. Returns ``None`` (after showing a
        message) when the draft is empty, a required field is missing or the
        stock changed since the lines were added.
        """
        if not self.current_receipt_items:
            _warn(self, core.tr("msg.receipt_empty_title"), core.tr("msg.receipt_empty_msg"))
            return None
        meta = {key: self._meta_value(key) for key in self.dispatch_inputs}
        required = [k for k in ("number", "date", "event", "requester", "destination", "manager") if k in self.dispatch_inputs]
        missing = [core.tr("field." + k) for k in required if not meta.get(k, "").strip()]
        if missing:
            _warn(self, core.tr("msg.missing_info_title"), core.tr("msg.missing_info_msg", fields=", ".join(missing)))
            return None
        # Final stock validation before creating the document.
        requested_by_row: dict[int, int] = {}
        lines_by_row: dict[int, dict] = {}
        for line in self.current_receipt_items:
            row = line["inventory_row"]
            requested_by_row[row] = requested_by_row.get(row, 0) + line["quantity"]
            lines_by_row[row] = line
        a_items = self.inv_a.get_items() if self.inv_a else []
        for row, requested in requested_by_row.items():
            item = next((x for x in a_items if x.row == row), None)
            if not item or requested > self.available_stock(item):
                desc = lines_by_row[row]["description"]
                _error(self, core.tr("msg.stock_changed_title"),
                       core.tr("msg.stock_changed_msg", desc=desc, requested=requested,
                               available=self.available_stock(item) if item else 0))
                return None
        return meta, self._current_template()

    def _dispatch_base_name(self, meta: dict) -> str:
        """Default file name for a dispatch document, built from its number and event."""
        return core.safe_filename((meta.get("number", "") + "_" + meta.get("event", "")).strip("_")) or "bon_de_sortie"

    def _store_export_copy(self, source: str, base_name: str) -> str:
        """Copy an exported document into the application data folder.

        Returns the stored path, which is recorded on the dispatch so other pages
        (e.g. the dispatch history) can open the file from the data folder.
        """
        import shutil
        core.app_data_setup()
        dest = core.EXPORTS_DIR / f"{core.safe_filename(base_name)}{Path(source).suffix}"
        shutil.copy2(source, dest)
        return str(dest)

    def _register_dispatch(self, meta: dict, template: dict, pdf_path: str | None = None,
                           xlsx_path: str | None = None, xlsx_backup: str | None = None) -> dict:
        """Record the dispatch in the local history.

        Excel and PDF exports of the same receipt (same number and date) share a
        single history entry so exporting one format after the other keeps the
        record complete instead of duplicating it.
        """
        record_id = core.safe_filename(f"{meta.get('number', '')}_{meta.get('date', '')}") or datetime.now().strftime("%Y%m%d%H%M%S")
        record = next((r for r in self.history if r.get("id") == record_id), None)
        if record is None:
            record = {"id": record_id, "created_at": datetime.now().isoformat(timespec="seconds")}
            self.history.append(record)
        record.update(meta)
        record["template"] = template.get("name", "")
        record["items"] = [dict(line) for line in self.current_receipt_items]
        record["updated_at"] = datetime.now().isoformat(timespec="seconds")
        if xlsx_path:
            record["xlsx_path"] = xlsx_path
        if xlsx_backup:
            record["xlsx_backup"] = xlsx_backup
        if pdf_path:
            record["pdf_path"] = pdf_path
        core.save_history(self.history)
        return record

    def save_dispatch(self) -> None:
        """Persist the current dispatch to the record store without exporting a file.

        This saves the dispatch so it appears everywhere the history is used
        (the Dispatch History page and the dashboard counters) even when the user
        does not generate an Excel or PDF document.
        """
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        try:
            self._register_dispatch(meta, template)
            self.refresh_all()
            self.statusBar().showMessage(core.tr("status.dispatch_saved", number=meta.get("number", "")))
            _info(self, core.tr("msg.dispatch_saved_title"), core.tr("msg.dispatch_saved_msg", number=meta.get("number", "")))
        except Exception as e:
            _error(self, core.tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}")

    def export_dispatch_excel(self) -> None:
        """Save the current dispatch as a structured, tabular Excel workbook.

        A copy is also stored in the application data folder so other pages can
        reference the exported file.
        """
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        base = self._dispatch_base_name(meta)
        path, _selected = QFileDialog.getSaveFileName(
            self, core.tr("msg.save_excel_title"), f"{base}.xlsx",
            f"{core.tr('label.excel_file')} (*.xlsx)",
        )
        if not path:
            return
        try:
            core.render_dispatch_excel(path, template, meta, self.current_receipt_items)
            backup = self._store_export_copy(path, base)
            self._register_dispatch(meta, template, xlsx_path=str(path), xlsx_backup=backup)
            self.refresh_all()
            self.statusBar().showMessage(core.tr("status.excel_saved", path=path))
            _info(self, core.tr("msg.excel_saved_title"), core.tr("msg.excel_saved_msg", path=path, backup=backup))
        except Exception as e:
            _error(self, core.tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}")

    def export_dispatch_pdf(self) -> None:
        """Save the current dispatch as a formatted, printable PDF receipt."""
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        path, _selected = QFileDialog.getSaveFileName(
            self, core.tr("msg.save_pdf_title"), f"{self._dispatch_base_name(meta)}.pdf",
            f"{core.tr('label.pdf_file')} (*.pdf)",
        )
        if not path:
            return
        try:
            core.render_dispatch_pdf(path, template, meta, self.current_receipt_items)
            self._register_dispatch(meta, template, pdf_path=str(path))
            self.refresh_all()
            self.statusBar().showMessage(core.tr("status.pdf_saved", path=path))
            _info(self, core.tr("msg.pdf_saved_title"), core.tr("msg.pdf_saved_msg", path=path))
        except Exception as e:
            _error(self, core.tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}")

    def print_dispatch_pdf(self) -> None:
        """Generate the receipt PDF and hand it to the system print dialog."""
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        print_dir = core.DATA_DIR / "Printouts"
        try:
            print_dir.mkdir(parents=True, exist_ok=True)
            path = print_dir / f"{self._dispatch_base_name(meta)}.pdf"
            core.render_dispatch_pdf(str(path), template, meta, self.current_receipt_items)
            self._register_dispatch(meta, template, pdf_path=str(path))
            self.refresh_all()
        except Exception as e:
            _error(self, core.tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}")
            return
        self._print_file(str(path))

    def _print_file(self, path: str) -> None:
        """Send a document to the printer, showing the print dialog where possible.

        On Windows the shell "print" verb opens the file in its default reader and
        starts the print flow (which presents the reader's print dialog). If no
        application is registered for the verb the document is opened normally so
        the user can print it manually. Failures are reported, never raised.
        """
        if not path or not Path(path).exists():
            _warn(self, core.tr("msg.file_not_found_title"), core.tr("msg.file_not_found_msg"))
            return
        try:
            if sys.platform.startswith("win"):
                try:
                    os.startfile(path, "print")
                except OSError:
                    os.startfile(path)
            elif sys.platform == "darwin":
                os.system(f'lp "{path}"')
            else:
                if os.system(f'lp "{path}" 2>/dev/null') != 0:
                    os.system(f'xdg-open "{path}"')
            self.statusBar().showMessage(core.tr("status.print_sent", path=path))
        except Exception as e:
            _error(self, core.tr("msg.print_failed_title"), str(e))

    def refresh_history(self) -> None:
        if not hasattr(self, "history_tree"):
            return
        table = self.history_tree
        table.setRowCount(0)
        records = list(reversed(self.history))
        table.setRowCount(len(records))
        for r, rec in enumerate(records):
            values = [rec.get("number", ""), rec.get("date", ""), rec.get("event", ""), rec.get("destination", ""),
                      rec.get("requester", ""), rec.get("status", ""), len(rec.get("items", [])), rec.get("pdf_path", "")]
            for c, value in enumerate(values):
                cell = QTableWidgetItem(str(value))
                if c == 0:
                    cell.setData(Qt.ItemDataRole.UserRole, rec.get("id"))
                table.setItem(r, c, cell)

    def _selected_history_record(self) -> dict | None:
        row = self.history_tree.currentRow()
        if row < 0:
            _info(self, core.tr("msg.select_dispatch_title"), core.tr("msg.select_dispatch_msg"))
            return None
        cell = self.history_tree.item(row, 0)
        record_id = cell.data(Qt.ItemDataRole.UserRole) if cell else None
        return next((x for x in self.history if x.get("id") == record_id), None)

    def set_dispatch_status(self, status: str) -> None:
        rec = self._selected_history_record()
        if not rec:
            return
        rec["status"] = status
        rec["updated_at"] = datetime.now().isoformat(timespec="seconds")
        core.save_history(self.history)
        self.refresh_all()
        self.statusBar().showMessage(core.tr("status.dispatch_marked", number=rec.get("number"), status=status))

    def open_selected_receipt(self) -> None:
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("pdf_path", "")
        if not path or not Path(path).exists():
            _warn(self, core.tr("msg.file_not_found_title"), core.tr("msg.file_not_found_msg"))
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                os.system(f'open "{path}"')
            else:
                os.system(f'xdg-open "{path}"')
        except Exception as e:
            _error(self, core.tr("msg.cannot_open_pdf_title"), str(e))

    def print_selected_receipt(self) -> None:
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("pdf_path", "")
        if not path:
            _warn(self, core.tr("msg.no_pdf_title"), core.tr("msg.no_pdf_msg"))
            return
        self._print_file(path)

    def open_selected_excel(self) -> None:
        """Open the saved Excel export, preferring the copy stored in the data folder."""
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("xlsx_backup") or rec.get("xlsx_path") or ""
        if not path or not Path(path).exists():
            _warn(self, core.tr("msg.no_excel_title"), core.tr("msg.no_excel_msg"))
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                os.system(f'open "{path}"')
            else:
                os.system(f'xdg-open "{path}"')
        except Exception as e:
            _error(self, core.tr("msg.cannot_open_title"), str(e))

    def refresh_dashboard(self) -> None:
        if not hasattr(self, "stat_labels"):
            return

        items = self.inv_a.get_items() if self.inv_a else []
        item_count = len(items)
        active = sum(
            core.safe_int(line.get("quantity"))
            for rec in self.history
            if rec.get("status", "En cours") == "En cours"
            for line in rec.get("items", [])
        )
        categories = len({
            (item.category or "").strip() or (item.item_type or "").strip()
            for item in items
            if (item.category or "").strip() or (item.item_type or "").strip()
        })
        total_units = sum(core.safe_int(item.stock) for item in items)

        values = {
            "a": item_count if self.inv_a else None,
            "active": active,
            "receipts": len(self.history),
            "categories": categories,
            "units": total_units,
        }
        for key, value in values.items():
            if key in self.stat_labels:
                self.stat_labels[key].setText("—" if value is None else f"{value:,}")

        if hasattr(self, "dashboard_analysis_items"):
            self.dashboard_analysis_items.setText(f"Inventory items       {item_count:,}")
            self.dashboard_analysis_active.setText(f"Active dispatch       {active:,}")

        if hasattr(self, "dashboard_summary_values"):
            summary_values = {
                "items": item_count if self.inv_a else None,
                "dispatch": active,
                "records": len(self.history),
                "categories": categories,
            }
            for key, value in summary_values.items():
                self.dashboard_summary_values[key].setText(
                    "—" if value is None else f"{value:,}"
                )

        if hasattr(self, "dashboard_overview_values"):
            self.dashboard_overview_values["inventory"].setText(
                f"{item_count:,} items" if self.inv_a else "No workbook"
            )
            self.dashboard_overview_values["dispatch"].setText(f"{active:,} active")
            self.dashboard_overview_values["templates"].setText(f"{len(self.templates):,} templates")
            self.dashboard_overview_values["history"].setText(f"{len(self.history):,} records")

        if hasattr(self, "dashboard_source_value"):
            current_path = self.working_paths.get("A", "")
            self.dashboard_source_value.setText(
                Path(current_path).name if current_path else "No workbook loaded"
            )

        if hasattr(self, "header_status"):
            self.header_status.setText(
                "●  WORKBOOK CONNECTED" if self.inv_a else "●  AWAITING WORKBOOK"
            )
            self.header_status.setStyleSheet(
                "color: #EDEDEF; font-size: 8pt; font-weight: 700; "
                "padding: 7px 11px; background: #202024; border: 1px solid #3A3A42; "
                "border-radius: 8px;"
                if self.inv_a else
                "color: #EDEDEF; font-size: 8pt; font-weight: 700; "
                "padding: 7px 11px; background: #191920; border: 1px solid #3A3A42; "
                "border-radius: 8px;"
            )

    # ------------------------------------------------------------------- i18n
    def _on_language_change(self, _index: int) -> None:
        """Switch the UI language, persist the choice and reload every page."""
        code = core.code_for_display_name(self.lang_combo.currentText())
        if code == core.get_language():
            return
        core.set_language(code)
        core.update_config(language=code)
        # Rebuild on the next event-loop cycle so the combobox finishes handling its
        # own selection event before it (and its parent page) are destroyed.
        QTimer.singleShot(10, self._finish_language_change)

    def _finish_language_change(self) -> None:
        self._reload_ui()
        self.statusBar().showMessage(core.tr("status.lang_changed", lang=core.tr("lang.name")))

    def _reload_ui(self) -> None:
        """Rebuild all widgets in the new language and restore the current data."""
        self.setWindowTitle(core.tr("app.title"))
        self._build_ui()
        self._update_path_labels()
        self.refresh_all()
        self.refresh_dispatch_tree()
        self._update_dirty_state()


def main() -> None:
    # Create the required folders (project "data" folder, app data and backups) on launch.
    core.app_data_setup()

    app = QApplication.instance() or QApplication(sys.argv)
    app.setApplicationName(core.APP_NAME)
    app.setStyleSheet(APP_STYLESHEET)

    missing = []
    if core.openpyxl is None:
        missing.append("openpyxl")
    if core.SimpleDocTemplate is None:
        missing.append("reportlab")
    if FigureCanvas is None:
        missing.append("matplotlib")
    if missing:
        _error(None, core.tr("msg.missing_packages_title"),
               core.tr("msg.missing_packages_msg", packages=" ".join(missing)))
        sys.exit(1)

    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
