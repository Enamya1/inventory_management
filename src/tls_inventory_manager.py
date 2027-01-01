# -*- coding: utf-8 -*-
"""TLS Inventory Manager - application entry point.

This module is intentionally tiny: it only makes sure the ``src`` folder is
importable and then hands control to the PySide6 user interface defined in
:mod:`ui`. All business logic lives in :mod:`core` and all widgets in
:mod:`ui`.
"""
from __future__ import annotations

import os
import sys


def _ensure_source_on_path() -> None:
    """Make ``core``/``ui`` importable both from source and from a PyInstaller bundle."""
    if getattr(sys, "frozen", False):
        # PyInstaller unpacks the modules next to the executable; ``sys._MEIPASS``
        # is the extraction folder. Nothing else is required here.
        return
    here = os.path.dirname(os.path.abspath(__file__))
    if here not in sys.path:
        sys.path.insert(0, here)


def main() -> None:
    _ensure_source_on_path()
    import ui

    ui.main()


if __name__ == "__main__":
    main()
