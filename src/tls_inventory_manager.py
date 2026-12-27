# -*- coding: utf-8 -*-
from __future__ import annotations

import calendar
import csv
import json
import os
import re
import shutil
import sys
import traceback
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    import matplotlib
    matplotlib.use("TkAgg")
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    from matplotlib.figure import Figure
except ImportError:
    FigureCanvasTkAgg = None
    Figure = None

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
except ImportError:
    SimpleDocTemplate = None

APP_NAME = "TLS Inventory Manager"
APP_VERSION = "1.0.0"


def app_base_dir() -> Path:
    """Folder that holds the application files.

    When packaged with PyInstaller the files live next to the executable; when run
    from source the code lives in ``src/``, so the project root is one level up.
    This keeps an installed copy fully self-contained regardless of where the user
    chose to install it.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_path(name: str) -> Path:
    """Locate a bundled resource in the ``resources`` folder.

    PyInstaller (one-folder mode) unpacks the ``resources`` folder into
    ``sys._MEIPASS`` (the ``_internal`` folder), so check there first and fall back
    to the project ``resources`` folder for source runs.
    """
    base = getattr(sys, "_MEIPASS", None)
    if base:
        candidate = Path(base) / "resources" / name
        if candidate.exists():
            return candidate
    return app_base_dir() / "resources" / name


def load_logo(subsample: int = 1) -> "tk.PhotoImage | None":
    """Load the application logo (product-management.png), or return None if missing.

    ``subsample`` downscales the image by an integer factor (Tk has no smooth
    scaling), which lets the same bundled PNG be used both as the window icon
    (full size) and, halved, as the header logo.
    """
    try:
        image = tk.PhotoImage(file=str(resource_path("product-management.png")))
    except Exception:
        return None
    if subsample > 1:
        image = image.subsample(subsample, subsample)
    return image


BASE_DIR = app_base_dir()
# Per-user application data: dispatch history and timestamped workbook backups.
DATA_DIR = Path(os.getenv("APPDATA", str(Path.home()))) / "TLSInventoryManager"
HISTORY_FILE = DATA_DIR / "dispatch_history.json"
BACKUP_DIR = DATA_DIR / "Backups"

# Folder that holds the working copy of the Excel inventory and the app config.
# It sits next to the application so an installed copy is self-contained; set the
# TLS_WORK_DIR environment variable to override it.
WORK_DIR = Path(os.getenv("TLS_WORK_DIR") or (BASE_DIR / "data"))
CONFIG_FILE = WORK_DIR / "config.json"
# Dispatch document templates (PDF text templates + JSON configuration files).
TEMPLATES_DIR = WORK_DIR / "dispatch_templates"
# Copies of every exported dispatch document, kept in the application data folder
# so other pages (e.g. the dispatch history) can reference the generated files.
EXPORTS_DIR = WORK_DIR / "dispatch_exports"

# UI translation file and the languages it exposes.
TRANSLATIONS_FILE = resource_path("translations.json")
LANG_ORDER = ["en", "fr", "ar"]
_translations: dict[str, dict] = {}
_current_lang = "en"

# Classic-retro chart palette: warm paper background, ink outlines and muted colours.
RETRO = {
    "bg": "#f2e8d5",       # canvas / figure background (aged paper)
    "paper": "#fbf4e2",    # axes background
    "ink": "#33302a",      # text and outline colour
    "grid": "#cabfa4",     # dotted grid lines
    "palette": [
        "#b23a2e", "#1f6f8b", "#2e7d32", "#b8860b", "#7d3c98",
        "#a0522d", "#0b6e4f", "#8b0000", "#455a64", "#c27ba0",
        "#5d4037", "#3f51b5",
    ],
}

INV_HEADERS = ["Poste", "Marque", "Famille", "Catégorie", "Type", "Description", "Qté en stock", "Emplacement", "Nouvelle Qté", "État"]

# Column keys that a dispatch template may use in its item table. Each key maps to
# a value taken from the selected inventory item or the dispatch line.
DISPATCH_COLUMN_KEYS = [
    "index", "poste", "description", "brand", "family", "category", "type",
    "location", "stock", "qty", "remaining", "state", "observation",
]
# Metadata fields the dispatch form fills in for every generated document.
DISPATCH_META_KEYS = ["number", "date", "return_date", "event", "requester", "destination", "manager", "status"]

# One base dispatch template ships with the application per interface language.
# They are seeded into TEMPLATES_DIR on first run so the Dispatch Templates page
# always starts with a French, an English and an Arabic example.
DEFAULT_TEMPLATE_LANGS = ("fr", "en", "ar")
DEFAULT_TEMPLATE_IDS = {
    "fr": "Bon_de_Sortie_TLS",
    "en": "Dispatch_Receipt_TLS_EN",
    "ar": "Ithn_Sarf_TLS_AR",
}
DEFAULT_TEMPLATE_ID = DEFAULT_TEMPLATE_IDS["fr"]


def safe_int(value: Any, default: int = 0) -> int:
    if value is None or value == "":
        return default
    try:
        return int(float(str(value).replace(",", ".")))
    except (TypeError, ValueError):
        return default


def cell_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def make_search_key(poste: Any, description: Any, brand: Any, location: Any) -> str:
    return f"[{cell_text(poste)}] {cell_text(description)} ({cell_text(brand)} | Empl: {cell_text(location)})".strip()


def safe_filename(value: str) -> str:
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip())
    return value.strip("._") or "document"


def app_data_setup() -> None:
    """Create every folder the application needs.

    * ``WORK_DIR``     -> the project ``data`` folder that holds the working copy of
      the inventory workbook and ``config.json``.
    * ``TEMPLATES_DIR``-> dispatch document templates (PDF text + JSON configuration).
    * ``EXPORTS_DIR``  -> copies of exported dispatch documents kept in the data folder.
    * ``DATA_DIR``     -> per-user application data (dispatch history).
    * ``BACKUP_DIR``   -> timestamped backups of the original workbook.
    """
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)


def load_history() -> list[dict]:
    app_data_setup()
    if not HISTORY_FILE.exists():
        return []
    try:
        return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    except Exception:
        damaged = HISTORY_FILE.with_name(f"dispatch_history_corrupt_{datetime.now():%Y%m%d_%H%M%S}.json")
        shutil.copy2(HISTORY_FILE, damaged)
        return []


def save_history(history: list[dict]) -> None:
    app_data_setup()
    tmp = HISTORY_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(history, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(HISTORY_FILE)


def load_config() -> dict:

    try:
        if CONFIG_FILE.exists():
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}


def save_config(config: dict) -> None:
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    tmp = CONFIG_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(CONFIG_FILE)


def update_config(**changes: Any) -> dict:
    """Merge changes into the existing config so unrelated keys (e.g. language) are kept."""
    config = load_config()
    config.update(changes)
    save_config(config)
    return config


def load_translations() -> dict[str, dict]:
    """Read the UI translation file (translations.json) next to the application."""
    try:
        if TRANSLATIONS_FILE.exists():
            data = json.loads(TRANSLATIONS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
    except Exception:
        pass
    return {}


def set_language(code: str) -> str:
    """Set the active UI language. Falls back to English when the code is unknown."""
    global _current_lang
    if code in _translations:
        _current_lang = code
    elif "en" in _translations:
        _current_lang = "en"
    else:
        _current_lang = code or "en"
    return _current_lang


def get_language() -> str:
    return _current_lang


def tr(key: str, **kwargs: Any) -> Any:
    """Return the translated text for a dot-notation key in the current UI language."""
    table = _translations.get(_current_lang, {})
    value = table.get(key)
    if value is None:
        value = _translations.get("en", {}).get(key, key)
    if isinstance(value, (list, tuple)):
        return list(value)
    if kwargs:
        try:
            return str(value).format(**kwargs)
        except (KeyError, IndexError, ValueError):
            return str(value)
    return str(value)


def available_languages() -> list[str]:
    """Language codes that actually have a translation table."""
    codes = [c for c in LANG_ORDER if c in _translations]
    return codes or (["en"] if "en" in _translations else list(_translations.keys()))


def language_display_name(code: str) -> str:
    """Native name of a language (its own 'lang.name' entry)."""
    return _translations.get(code, {}).get("lang.name", code)


def language_display_names() -> list[str]:
    return [language_display_name(c) for c in available_languages()]


def code_for_display_name(display_name: str) -> str:
    for code in available_languages():
        if language_display_name(code) == display_name:
            return code
    return _current_lang


# Load the UI translations once at import time.
_translations = load_translations()


# ---------------------------------------------------------------------------
# Dispatch document templates
# ---------------------------------------------------------------------------
# A template is stored in TEMPLATES_DIR as a pair of files sharing its id:
#   * <id>.json -> structural configuration (metadata fields + table columns);
#   * <id>.txt  -> PDF text template (static title/subtitle/header/footer text).
# The template builder edits both files; the dispatch generator loads both at
# runtime and merges them with the data selected from the inventory workbook.

# Built-in dispatch template content, one per interface language (fr/en/ar).
# These three base templates ship with the application so the Dispatch Templates
# page starts with a ready-made example in each language.
_DEFAULT_TEMPLATE_PARTS: dict[str, dict] = {
    "fr": {
        "name": "Bon de Sortie TLS",
        "title": "BON DE SORTIE — MATÉRIEL & ÉQUIPEMENT TECHNIQUE TLS",
        "subtitle": "Sélectionnez un article puis générez le bon de sortie.",
        "headers": ["Document généré par TLS Inventory Manager"],
        "footers": [
            "Nombre de lignes : {line_count}",
            "Quantité totale sortie : {total_qty}",
        ],
        "signatures": [
            "Visa Magasinier / Préparateur",
            "Visa Responsable Technique",
            "Signature Réceptionnaire / Technicien",
        ],
        "meta_fields": [
            {"key": "number", "label": "N° Bon de Sortie"},
            {"key": "date", "label": "Date de Sortie"},
            {"key": "return_date", "label": "Date Retour Prévue"},
            {"key": "event", "label": "Événement / Projet"},
            {"key": "requester", "label": "Demandeur / Technicien"},
            {"key": "destination", "label": "Client / Destination"},
            {"key": "manager", "label": "Responsable Magasin"},
            {"key": "status", "label": "Statut du Bon"},
        ],
        "columns": [
            {"key": "index", "label": "N°", "width": 10},
            {"key": "poste", "label": "Poste", "width": 14},
            {"key": "description", "label": "Article / Description", "width": 62},
            {"key": "brand", "label": "Marque", "width": 26},
            {"key": "category", "label": "Catégorie / Type", "width": 34},
            {"key": "location", "label": "Emplacement", "width": 24},
            {"key": "stock", "label": "Stock dispo.", "width": 20},
            {"key": "qty", "label": "Qté sortie", "width": 18},
            {"key": "remaining", "label": "Stock restant", "width": 20},
            {"key": "state", "label": "État / Observations", "width": 42},
        ],
    },
    "en": {
        "name": "Dispatch Receipt TLS",
        "title": "DISPATCH RECEIPT — TLS TECHNICAL MATERIAL & EQUIPMENT",
        "subtitle": "Select an item, then generate the dispatch receipt.",
        "headers": ["Document generated by TLS Inventory Manager"],
        "footers": [
            "Number of lines: {line_count}",
            "Total quantity dispatched: {total_qty}",
        ],
        "signatures": [
            "Storekeeper / Preparer signature",
            "Technical Manager signature",
            "Receiver / Technician signature",
        ],
        "meta_fields": [
            {"key": "number", "label": "Dispatch No."},
            {"key": "date", "label": "Dispatch Date"},
            {"key": "return_date", "label": "Expected Return Date"},
            {"key": "event", "label": "Event / Project"},
            {"key": "requester", "label": "Requester / Technician"},
            {"key": "destination", "label": "Customer / Destination"},
            {"key": "manager", "label": "Store Manager"},
            {"key": "status", "label": "Receipt Status"},
        ],
        "columns": [
            {"key": "index", "label": "No.", "width": 10},
            {"key": "poste", "label": "Post", "width": 14},
            {"key": "description", "label": "Item / Description", "width": 62},
            {"key": "brand", "label": "Brand", "width": 26},
            {"key": "category", "label": "Category / Type", "width": 34},
            {"key": "location", "label": "Location", "width": 24},
            {"key": "stock", "label": "Available stock", "width": 20},
            {"key": "qty", "label": "Qty dispatched", "width": 18},
            {"key": "remaining", "label": "Remaining stock", "width": 20},
            {"key": "state", "label": "Condition / Notes", "width": 42},
        ],
    },
    "ar": {
        "name": "إيصال الإخراج TLS",
        "title": "إيصال إخراج — معدات ومواد TLS التقنية",
        "subtitle": "اختر مادة ثم أنشئ إيصال الإخراج.",
        "headers": ["مستند تم إنشاؤه بواسطة TLS Inventory Manager"],
        "footers": [
            "عدد الأسطر: {line_count}",
            "إجمالي الكمية المُخرجة: {total_qty}",
        ],
        "signatures": [
            "تأشيرة أمين المخزن / المُحضِّر",
            "تأشيرة المسؤول التقني",
            "توقيع المستلم / التقني",
        ],
        "meta_fields": [
            {"key": "number", "label": "رقم الإيصال"},
            {"key": "date", "label": "تاريخ الإخراج"},
            {"key": "return_date", "label": "تاريخ الإرجاع المتوقع"},
            {"key": "event", "label": "الحدث / المشروع"},
            {"key": "requester", "label": "مقدّم الطلب / التقني"},
            {"key": "destination", "label": "العميل / الوجهة"},
            {"key": "manager", "label": "مسؤول المخزن"},
            {"key": "status", "label": "حالة الإيصال"},
        ],
        "columns": [
            {"key": "index", "label": "رقم", "width": 10},
            {"key": "poste", "label": "المنصب", "width": 14},
            {"key": "description", "label": "المادة / الوصف", "width": 62},
            {"key": "brand", "label": "العلامة التجارية", "width": 26},
            {"key": "category", "label": "الفئة / النوع", "width": 34},
            {"key": "location", "label": "الموقع", "width": 24},
            {"key": "stock", "label": "المخزون المتاح", "width": 20},
            {"key": "qty", "label": "الكمية المُخرجة", "width": 18},
            {"key": "remaining", "label": "المخزون المتبقي", "width": 20},
            {"key": "state", "label": "الحالة / الملاحظات", "width": 42},
        ],
    },
}


def default_template_parts(lang: str = "fr") -> dict:
    """Return a fresh copy of the built-in template content for ``lang``.

    The application ships one base template per interface language (fr/en/ar);
    this returns the requested one (falling back to French) so callers can build
    a new template or seed the shipped defaults.
    """
    parts = _DEFAULT_TEMPLATE_PARTS.get(lang, _DEFAULT_TEMPLATE_PARTS["fr"])
    return json.loads(json.dumps(parts, ensure_ascii=False))


def write_template_files(template: dict) -> None:
    """Persist one template as its <id>.json configuration and <id>.txt text file."""
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)
    tid = safe_filename(template["id"])
    config = {
        "id": template["id"],
        "name": template.get("name", template["id"]),
        "meta_fields": template.get("meta_fields", []),
        "columns": template.get("columns", []),
    }
    (TEMPLATES_DIR / f"{tid}.json").write_text(
        json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    lines = [f"TITLE: {template.get('title', '')}", f"SUBTITLE: {template.get('subtitle', '')}"]
    lines += [f"HEADER: {h}" for h in template.get("headers", [])]
    lines += [f"FOOTER: {f}" for f in template.get("footers", [])]
    lines += [f"SIGN: {s}" for s in template.get("signatures", [])]
    (TEMPLATES_DIR / f"{tid}.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")


def parse_text_template(path: Path) -> dict:
    """Read a PDF text template file (TITLE/SUBTITLE/HEADER/FOOTER/SIGN lines)."""
    parts = {"title": "", "subtitle": "", "headers": [], "footers": [], "signatures": []}
    if not path.exists():
        return parts
    try:
        content = path.read_text(encoding="utf-8")
    except Exception:
        return parts
    for raw in content.splitlines():
        if ":" not in raw:
            continue
        tag, _, value = raw.partition(":")
        tag, value = tag.strip().upper(), value.strip()
        if tag == "TITLE":
            parts["title"] = value
        elif tag == "SUBTITLE":
            parts["subtitle"] = value
        elif tag == "HEADER":
            parts["headers"].append(value)
        elif tag == "FOOTER":
            parts["footers"].append(value)
        elif tag == "SIGN":
            parts["signatures"].append(value)
    return parts


def load_templates() -> list[dict]:
    """Load every template, merging each JSON configuration with its text template."""
    app_data_setup()
    templates: list[dict] = []
    for json_path in sorted(TEMPLATES_DIR.glob("*.json")):
        try:
            config = json.loads(json_path.read_text(encoding="utf-8"))
        except Exception:
            continue
        if not isinstance(config, dict):
            continue
        tid = config.get("id") or json_path.stem
        template = {
            "id": tid,
            "name": config.get("name", tid),
            "meta_fields": config.get("meta_fields") or [],
            "columns": config.get("columns") or [],
        }
        template.update(parse_text_template(json_path.with_suffix(".txt")))
        templates.append(template)
    return templates


def save_template(template: dict) -> None:
    write_template_files(template)


def delete_template(template_id: str) -> None:
    tid = safe_filename(template_id)
    for suffix in (".json", ".txt"):
        path = TEMPLATES_DIR / f"{tid}{suffix}"
        if path.exists():
            path.unlink()


def ensure_default_templates() -> None:
    """Seed the base dispatch templates that ship with the application.

    One base template is written per interface language (fr/en/ar). They are
    seeded only once (a flag is stored in config.json) so deleting a base
    template afterwards is respected and it is not recreated on every launch.
    """
    app_data_setup()
    if load_config().get("default_templates_seeded"):
        return
    for lang in DEFAULT_TEMPLATE_LANGS:
        template_id = DEFAULT_TEMPLATE_IDS[lang]
        if not (TEMPLATES_DIR / f"{safe_filename(template_id)}.json").exists():
            write_template_files({"id": template_id, **default_template_parts(lang)})
    update_config(default_templates_seeded=True)


def dispatch_column_value(key: str, item: dict, index: int, remaining: int) -> str:
    """Resolve one template column for a single dispatch line."""
    if key == "index":
        return str(index)
    if key == "category":
        return " / ".join(x for x in (cell_text(item.get("category")), cell_text(item.get("type"))) if x)
    if key == "stock":
        return cell_text(item.get("stock_at_dispatch"))
    if key == "qty":
        return cell_text(item.get("quantity"))
    if key == "remaining":
        return str(remaining)
    return cell_text(item.get(key))


def format_template_lines(lines, meta: dict, line_count: int, total_qty: int) -> list[str]:
    """Fill {placeholders} in a template's static text lines."""
    values = {k: cell_text(v) for k, v in meta.items()}
    values["line_count"] = line_count
    values["total_qty"] = total_qty
    out = []
    for text in lines:
        try:
            out.append(str(text).format(**values))
        except (KeyError, IndexError, ValueError):
            out.append(str(text))
    return out


def _scaled_column_widths(columns: list[dict], usable_mm: float) -> list[float]:
    """Scale the template's column widths so the table fits the printable width."""
    raw = [max(6, safe_int(c.get("width", 20), 20)) for c in columns] or [20]
    total = float(sum(raw)) or 1.0
    scale = usable_mm / total
    return [max(6.0, w * scale) for w in raw]


_PDF_UNICODE_FONT: "str | None" = None


def _pdf_unicode_font() -> "str | None":
    """Register and return a Unicode-capable PDF font, or None if unavailable.

    The built-in Helvetica font used by reportlab has no glyphs for non-Latin
    scripts (the Arabic base template, for instance), so such documents embed a
    system font instead. Returns None when no suitable font file exists, in
    which case the caller keeps Helvetica.
    """
    global _PDF_UNICODE_FONT
    if _PDF_UNICODE_FONT is not None:
        return _PDF_UNICODE_FONT
    candidates = [
        Path(os.getenv("WINDIR", r"C:\Windows")) / "Fonts" / "arial.ttf",
        Path(os.getenv("WINDIR", r"C:\Windows")) / "Fonts" / "tahoma.ttf",
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial Unicode.ttf"),
    ]
    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except Exception:
        return None
    for candidate in candidates:
        if candidate.exists():
            try:
                pdfmetrics.registerFont(TTFont("TLSUnicode", str(candidate)))
                _PDF_UNICODE_FONT = "TLSUnicode"
                return _PDF_UNICODE_FONT
            except Exception:
                continue
    return None


def render_dispatch_pdf(path: str, template: dict, meta: dict, items: list[dict]) -> None:
    """Build the printable PDF from the static template text and the dynamic data."""
    if SimpleDocTemplate is None:
        raise RuntimeError("reportlab is not installed. Install it with: pip install reportlab")
    from xml.sax.saxutils import escape

    usable_mm = 273.0
    line_count = len(items)
    total_qty = sum(safe_int(line.get("quantity")) for line in items)
    lines = format_template_lines(
        [template.get("title", "")] + [template.get("subtitle", "")] + list(template.get("headers", [])),
        meta, line_count, total_qty)
    title_text = lines[0] if lines else "BON DE SORTIE"
    rest_head = lines[1:]

    # Templates written in a non-Latin script (e.g. Arabic) need a Unicode font,
    # since the built-in Helvetica has no such glyphs. French/English use only
    # Latin-1 / CP1252 characters so they stay on Helvetica, unchanged.
    probe = "".join([
        str(template.get("title", "")), str(template.get("subtitle", "")),
        *[str(x) for x in template.get("headers", [])],
        *[str(x) for x in template.get("footers", [])],
        *[str(x) for x in template.get("signatures", [])],
        *[str(f.get("label", "")) for f in template.get("meta_fields", [])],
        *[str(c.get("label", "")) for c in template.get("columns", [])],
    ])
    try:
        probe.encode("cp1252")
        unicode_font = None
    except UnicodeEncodeError:
        unicode_font = _pdf_unicode_font()
    body_font = unicode_font or "Helvetica"
    bold_font = unicode_font or "Helvetica-Bold"
    italic_font = unicode_font or "Helvetica-Oblique"

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="TLSHeader", parent=styles["Title"], fontName=bold_font,
                              fontSize=16, leading=19, textColor=colors.HexColor("#17324d"),
                              alignment=TA_CENTER, spaceAfter=4))
    styles.add(ParagraphStyle(name="TLSSubTitle", parent=styles["Normal"], fontName=italic_font,
                              fontSize=8.5, leading=11, textColor=colors.HexColor("#4a5a6a"),
                              alignment=TA_CENTER, spaceAfter=2))
    styles.add(ParagraphStyle(name="SmallTLS", parent=styles["Normal"], fontName=body_font, fontSize=8, leading=10))
    styles.add(ParagraphStyle(name="CellTLS", parent=styles["Normal"], fontName=body_font, fontSize=7.2, leading=9))
    styles.add(ParagraphStyle(name="StaticTLS", parent=styles["Normal"], fontName=body_font, fontSize=8, leading=10,
                              textColor=colors.HexColor("#33302a")))

    doc = SimpleDocTemplate(path, pagesize=landscape(A4), rightMargin=12 * mm, leftMargin=12 * mm,
                            topMargin=10 * mm, bottomMargin=12 * mm)
    story: list = [Paragraph(escape(title_text), styles["TLSHeader"])]
    for text in rest_head:
        story.append(Paragraph(escape(text), styles["TLSSubTitle"] if text is rest_head[0] else styles["StaticTLS"]))
    story.append(Spacer(1, 3 * mm))

    # Fixed metadata block (label/value pairs laid out three per row).
    meta_fields = [f for f in template.get("meta_fields", []) if f.get("key")]
    if meta_fields:
        rows: list[list[str]] = []
        row: list[str] = []
        for field in meta_fields:
            row.append(cell_text(field.get("label") or field.get("key")))
            row.append(cell_text(meta.get(field["key"], "")))
            if len(row) == 6:
                rows.append(row)
                row = []
        if row:
            row += [""] * (6 - len(row))
            rows.append(row)
        col_w = [usable_mm / 6.0 * mm] * 6
        table = Table(rows, colWidths=col_w)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#e8eef5")),
            ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#e8eef5")),
            ("BACKGROUND", (4, 0), (4, -1), colors.HexColor("#e8eef5")),
            ("FONTNAME", (0, 0), (0, -1), bold_font),
            ("FONTNAME", (2, 0), (2, -1), bold_font),
            ("FONTNAME", (4, 0), (4, -1), bold_font),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("GRID", (0, 0), (-1, -1), .45, colors.HexColor("#aebdca")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story += [table, Spacer(1, 5 * mm)]

    # Dynamic item table (columns defined by the template).
    columns = template.get("columns") or default_template_parts()["columns"]
    widths = [w * mm for w in _scaled_column_widths(columns, usable_mm)]
    data = [[Paragraph(escape(cell_text(c.get("label"))), styles["SmallTLS"]) for c in columns]]
    cumulative: dict[int, int] = {}
    for idx, line in enumerate(items, 1):
        row_key = safe_int(line.get("inventory_row"), idx)
        cumulative[row_key] = cumulative.get(row_key, 0) + safe_int(line.get("quantity"))
        remaining = safe_int(line.get("stock_at_dispatch")) - cumulative[row_key]
        cells = []
        for c in columns:
            value = dispatch_column_value(c.get("key", ""), line, idx, remaining)
            cells.append(Paragraph(escape(value), styles["CellTLS"]))
        data.append(cells)
    table = Table(data, colWidths=widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17324d")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), bold_font), ("FONTSIZE", (0, 0), (-1, 0), 7.5),
        ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#b8c3ce")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (0, 1), (-1, -1), 7), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f3f6f9")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story += [table, Spacer(1, 4 * mm)]

    footer_lines = format_template_lines(template.get("footers", []), meta, line_count, total_qty)
    for text in footer_lines:
        story.append(Paragraph(escape(text), styles["StaticTLS"]))
    story.append(Spacer(1, 8 * mm))

    signatures = template.get("signatures", [])
    if signatures:
        widths = [usable_mm / len(signatures) * mm] * len(signatures)
        sign_table = Table([signatures, ["\n\n\n"] * len(signatures)], colWidths=widths)
        sign_table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), .5, colors.HexColor("#aebdca")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e8eef5")),
            ("FONTNAME", (0, 0), (-1, 0), bold_font), ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(sign_table)
    doc.build(story)


def render_dispatch_excel(path: str, template: dict, meta: dict, items: list[dict]) -> None:
    """Build the dispatch Excel workbook that mirrors the PDF template structure."""
    if openpyxl is None:
        raise RuntimeError("openpyxl is not installed. Install it with: pip install openpyxl")
    line_count = len(items)
    total_qty = sum(safe_int(line.get("quantity")) for line in items)
    columns = template.get("columns") or default_template_parts()["columns"]
    ncols = max(1, len(columns))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bon de Sortie"

    def put(row: int, col: int, value, bold: bool = False, size: int = 10):
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = Font(bold=bold, size=size)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        return cell

    title = format_template_lines([template.get("title", "")], meta, line_count, total_qty)[0]
    put(1, 1, title, bold=True, size=14)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    subtitle = format_template_lines([template.get("subtitle", "")], meta, line_count, total_qty)[0]
    put(2, 1, subtitle, size=9)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    row = 3
    for text in template.get("headers", []):
        put(row, 1, text, size=9)
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
        row += 1
    row += 1

    # Metadata block: label in one cell, value in the next.
    meta_fields = [f for f in template.get("meta_fields", []) if f.get("key")]
    for field in meta_fields:
        label_cell = put(row, 1, cell_text(field.get("label") or field.get("key")), bold=True, size=9)
        label_cell.fill = PatternFill("solid", fgColor="E8EEF5")
        put(row, 2, cell_text(meta.get(field["key"], "")), size=9)
        row += 1
    row += 1

    header_row = row
    for c_idx, col in enumerate(columns, 1):
        cell = put(header_row, c_idx, cell_text(col.get("label")), bold=True, size=9)
        cell.fill = PatternFill("solid", fgColor="17324D")
        cell.font = Font(bold=True, size=9, color="FFFFFF")
        ws.column_dimensions[get_column_letter(c_idx)].width = max(9, safe_int(col.get("width", 20), 20) / 4.0 + 6)
    row += 1

    cumulative: dict[int, int] = {}
    for idx, line in enumerate(items, 1):
        row_key = safe_int(line.get("inventory_row"), idx)
        cumulative[row_key] = cumulative.get(row_key, 0) + safe_int(line.get("quantity"))
        remaining = safe_int(line.get("stock_at_dispatch")) - cumulative[row_key]
        for c_idx, col in enumerate(columns, 1):
            put(row, c_idx, dispatch_column_value(col.get("key", ""), line, idx, remaining), size=9)
        row += 1

    row += 1
    for text in format_template_lines(template.get("footers", []), meta, line_count, total_qty):
        put(row, 1, text, bold=True, size=9)
        row += 1
    row += 1
    for sign in template.get("signatures", []):
        put(row, 1, sign, bold=True, size=9)
        row += 1

    wb.save(path)


@dataclass
class InventoryItem:
    row: int
    poste: str
    brand: str
    family: str
    category: str
    item_type: str
    description: str
    location: str
    stock: int
    new_qty: str
    state: str
    search_key: str = ""

    @property
    def display_name(self) -> str:
        return f"{self.poste} {self.description} ({self.brand})"


class WorkbookInventory:
    """Adapter for the original Feuil1 inventory workbook."""
    def __init__(self, path: str):
        self.path = Path(path)
        self.wb = None
        self.ws = None
        self.load()

    def load(self) -> None:
        if openpyxl is None:
            raise RuntimeError("openpyxl is not installed. Install it with: pip install openpyxl")
        if not self.path.exists():
            raise FileNotFoundError(self.path)
        self.wb = openpyxl.load_workbook(self.path, data_only=False)
        if "Feuil1" not in self.wb.sheetnames:
            raise ValueError(f"The workbook {self.path.name} does not contain the expected 'Feuil1' worksheet.")
        self.ws = self.wb["Feuil1"]
        self.header_row, self.first_data_row = 3, 4

    def get_items(self) -> list[InventoryItem]:
        items = []
        for r in range(self.first_data_row, self.ws.max_row + 1):
            vals = [self.ws.cell(r, c).value for c in range(1, 11)]
            poste, brand, family, category, item_type, desc, stock, location, new_qty, state = vals
            # Ignore preallocated blank rows even when the sheet has a sequence number in Poste.
            if not any(cell_text(v) for v in (brand, family, category, item_type, desc, location, state)):
                continue
            items.append(InventoryItem(
                row=r, poste=cell_text(poste), brand=cell_text(brand), family=cell_text(family),
                category=cell_text(category), item_type=cell_text(item_type), description=cell_text(desc),
                location=cell_text(location), stock=safe_int(stock), new_qty=cell_text(new_qty),
                state=cell_text(state), search_key=""
            ))
        return items

    def _blank_row(self) -> int:
        for r in range(self.first_data_row, self.ws.max_row + 1):
            values = [self.ws.cell(r, c).value for c in (2, 6)]
            if not any(cell_text(v) for v in values):
                return r
        new_row = self.ws.max_row + 1
        self._copy_row_style(new_row - 1, new_row)
        return new_row

    def _copy_row_style(self, source_row: int, target_row: int) -> None:
        for c in range(1, self.ws.max_column + 1):
            src, dst = self.ws.cell(source_row, c), self.ws.cell(target_row, c)
            if src.has_style:
                dst._style = src._style
            if src.number_format:
                dst.number_format = src.number_format
            if src.alignment:
                dst.alignment = src.alignment.copy()

    def write_item(self, item: InventoryItem, row: int | None = None) -> int:
        r = row or item.row or self._blank_row()
        values = [item.poste, item.brand, item.family, item.category, item.item_type,
                  item.description, item.stock, item.location,
                  item.new_qty if item.new_qty != "" else None, item.state or None]
        for c, value in enumerate(values, 1):
            self.ws.cell(r, c).value = value
        return r

    def delete_item(self, row: int) -> None:
        # Clear values rather than deleting the physical row: this keeps formula row references stable.
        for c in range(1, self.ws.max_column + 1):
            self.ws.cell(row, c).value = None

    def save(self) -> None:
        app_data_setup()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup = BACKUP_DIR / f"{self.path.stem}_backup_{stamp}{self.path.suffix}"
        shutil.copy2(self.path, backup)
        try:
            self.wb.save(self.path)
        except PermissionError as exc:
            raise PermissionError(tr("msg.excel_open")) from exc
        self.load()


class ItemDialog(tk.Toplevel):
    def __init__(self, parent, title: str, item: InventoryItem | None = None, next_poste: str = ""):
        super().__init__(parent)
        self.title(title)
        # moook dha fiha ( mtb9ach t9rali b ).
        self._blank_icon = tk.PhotoImage(width=1, height=1)
        self.iconphoto(True, self._blank_icon)
        self.resizable(False, False)
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.configure(bg="#f4f6f9")
        self.vars: dict[str, tk.StringVar] = {}
        fields = [
            ("poste", tr("fld.poste"), item.poste if item else next_poste),
            ("brand", tr("fld.brand"), item.brand if item else ""),
            ("family", tr("fld.family"), item.family if item else ""),
            ("category", tr("fld.category"), item.category if item else ""),
            ("item_type", tr("fld.type"), item.item_type if item else ""),
            ("description", tr("fld.description"), item.description if item else ""),
            ("stock", tr("fld.stock"), str(item.stock) if item else "0"),
            ("location", tr("fld.location"), item.location if item else ""),
            ("new_qty", tr("fld.new_qty"), item.new_qty if item else ""),
            ("state", tr("fld.state"), item.state if item else ""),
        ]
        frame = ttk.Frame(self, padding=16)
        frame.pack(fill="both", expand=True)
        for i, (key, label, value) in enumerate(fields):
            ttk.Label(frame, text=label).grid(row=i, column=0, sticky="w", padx=(0, 12), pady=5)
            var = tk.StringVar(value=value)
            self.vars[key] = var
            ent = ttk.Entry(frame, textvariable=var, width=48)
            ent.grid(row=i, column=1, sticky="ew", pady=5)
            if key == "description":
                ent.focus_set()
        buttons = ttk.Frame(frame)
        buttons.grid(row=len(fields), column=0, columnspan=2, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text=tr("dlg.cancel"), command=self.destroy).pack(side="right", padx=4)
        ttk.Button(buttons, text=tr("dlg.save"), command=self._save).pack(side="right", padx=4)
        self.bind("<Return>", lambda _e: self._save())
        self.bind("<Escape>", lambda _e: self.destroy())

    def _save(self):
        if not self.vars["description"].get().strip():
            messagebox.showwarning(tr("dlg.required_title"), tr("dlg.required_msg"), parent=self)
            return
        try:
            qty = int(float(self.vars["stock"].get().replace(",", ".")))
            if qty < 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning(tr("dlg.invalid_qty_title"), tr("dlg.invalid_qty_msg"), parent=self)
            return
        self.result = InventoryItem(
            row=0, poste=self.vars["poste"].get().strip(), brand=self.vars["brand"].get().strip(),
            family=self.vars["family"].get().strip(), category=self.vars["category"].get().strip(),
            item_type=self.vars["item_type"].get().strip(), description=self.vars["description"].get().strip(),
            location=self.vars["location"].get().strip(), stock=qty,
            new_qty=self.vars["new_qty"].get().strip(), state=self.vars["state"].get().strip()
        )
        self.destroy()


class CalendarPopup(tk.Toplevel):
    """Small month calendar used to pick a date for a date entry field."""
    def __init__(self, parent, initial_date: date | None = None):
        super().__init__(parent)
        self.title(tr("cal.title"))
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.configure(bg="#f4f6f9")
        self._blank_icon = tk.PhotoImage(width=1, height=1)
        self.iconphoto(True, self._blank_icon)
        self._selected: date | None = None
        self._view = (initial_date or date.today()).replace(day=1)
        self._header_var = tk.StringVar()
        header = ttk.Frame(self, padding=8)
        header.pack(fill="x")
        ttk.Button(header, text="<", width=3, command=lambda: self._shift_month(-1)).pack(side="left")
        ttk.Label(header, textvariable=self._header_var, anchor="center").pack(side="left", expand=True, fill="x")
        ttk.Button(header, text=">", width=3, command=lambda: self._shift_month(1)).pack(side="left")
        self._grid = ttk.Frame(self, padding=(8, 0, 8, 4))
        self._grid.pack()
        footer = ttk.Frame(self, padding=(8, 0, 8, 8))
        footer.pack(fill="x")
        ttk.Button(footer, text=tr("cal.today"), command=lambda: self._pick(date.today())).pack(side="left")
        ttk.Button(footer, text=tr("cal.cancel"), command=self.destroy).pack(side="right")
        self._render()
        self.bind("<Escape>", lambda _e: self.destroy())
        self._center_on(parent)

    def _center_on(self, parent) -> None:
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
            y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 3
            self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        except Exception:
            pass

    def _render(self) -> None:
        for child in self._grid.winfo_children():
            child.destroy()
        months = tr("cal.months")
        self._header_var.set(f"{months[self._view.month - 1]} {self._view.year}")
        weekdays = tr("cal.weekdays")
        for c, day_name in enumerate(weekdays):
            ttk.Label(self._grid, text=day_name, width=4, anchor="center").grid(row=0, column=c, padx=1, pady=1)
        today = date.today()
        for r, week in enumerate(calendar.monthcalendar(self._view.year, self._view.month), 1):
            for c, day in enumerate(week):
                if day == 0:
                    continue
                day_date = date(self._view.year, self._view.month, day)
                text = f"[{day}]" if day_date == today else str(day)
                ttk.Button(self._grid, text=text, width=4, command=lambda d=day_date: self._pick(d)).grid(row=r, column=c, padx=1, pady=1)

    def _shift_month(self, delta: int) -> None:
        month_index = self._view.month - 1 + delta
        self._view = date(self._view.year + month_index // 12, month_index % 12 + 1, 1)
        self._render()

    def _pick(self, value: date) -> None:
        self._selected = value
        self.destroy()


class ChartPanel:
    """A matplotlib figure embedded in a ttk frame that resizes with the widget.

    A matplotlib ``Figure`` renders a bitmap of exactly ``size_inches * dpi`` pixels
    and blits it at the top-left corner of the Tk canvas without scaling it back up.
    The Tk geometry manager, meanwhile, stretches the canvas to the container size.
    If those two sizes disagree the chart is drawn into only a corner of the widget,
    which is what produces a "partial"/clipped chart on large displays. This class
    keeps the figure size locked to the widget's real pixel size so the two always match.
    """

    def __init__(self, master, facecolor: str, dpi: int = 100, redraw=None):
        self.frame = ttk.Frame(master)
        self.dpi = dpi
        self.facecolor = facecolor
        # Optional callback used to re-run the chart rendering after a resize. Passing
        # None simply repaints the existing figure; the popup uses it so legends and
        # labels are re-laid out for the new aspect ratio instead of being clipped.
        self._redraw = redraw
        self.figure = Figure(figsize=(5, 3), dpi=dpi, facecolor=facecolor)
        self.canvas = FigureCanvasTkAgg(self.figure, master=self.frame)
        self.widget = self.canvas.get_tk_widget()
        self.widget.configure(bg=facecolor, highlightthickness=0)
        self.widget.pack(fill="both", expand=True)
        self._resize_job = None
        self.widget.bind("<Configure>", self._on_configure)

    def _on_configure(self, _event=None) -> None:
        # Debounce bursts of <Configure> events, then resync from the widget's real size.
        if self._resize_job:
            try:
                self.widget.after_cancel(self._resize_job)
            except Exception:
                pass
        self._resize_job = self.widget.after(30, self.sync_size)

    def sync_size(self) -> None:
        """Lock the figure size to the widget's real pixel size and repaint.

        Uses ``winfo_width``/``winfo_height`` (the actual laid-out size) instead of the
        <Configure> event payload, which can be stale by the time the debounce fires.
        """
        self._resize_job = None
        width = self.widget.winfo_width()
        height = self.widget.winfo_height()
        if width < 20 or height < 20:
            return
        new_w = width / self.dpi
        new_h = height / self.dpi
        # Skip the redraw when the size is already correct; this both avoids flicker and
        # prevents an endless <Configure> -> resize -> <Configure> feedback loop.
        if abs(self.figure.get_figwidth() - new_w) < 0.01 and abs(self.figure.get_figheight() - new_h) < 0.01:
            return
        self.figure.set_size_inches(new_w, new_h, forward=False)
        if self._redraw is not None:
            self._redraw()
        else:
            self.canvas.draw()


def retro_style_axes(ax, title: str) -> None:
    """Apply the classic-retro look to a single matplotlib axes."""
    ax.set_facecolor(RETRO["paper"])
    ax.figure.set_facecolor(RETRO["bg"])
    for spine in ax.spines.values():
        spine.set_color(RETRO["ink"])
        spine.set_linewidth(1.4)
    ax.tick_params(colors=RETRO["ink"], labelsize=8)
    for label in ax.get_xticklabels() + ax.get_yticklabels():
        label.set_fontfamily("serif")
    ax.grid(True, color=RETRO["grid"], linestyle=":", linewidth=0.7)
    ax.set_axisbelow(True)
    ax.set_title(title, color=RETRO["ink"], fontsize=11, fontweight="bold", fontfamily="serif")


def retro_style_legend(legend) -> None:
    if not legend:
        return
    frame = legend.get_frame()
    frame.set_facecolor(RETRO["paper"])
    frame.set_edgecolor(RETRO["ink"])
    for text in legend.get_texts():
        text.set_color(RETRO["ink"])
        text.set_fontfamily("serif")
        text.set_fontsize(8)


class TLSInventoryApp(tk.Tk):
    def __init__(self):
        super().__init__()
        # Make sure the data / backup folders exist before anything reads the config.
        app_data_setup()
        # Restore the saved UI language before any label is built.
        set_language(load_config().get("language", "en") or "en")
        self.title(tr("app.title"))
        # Use the bundled logo as the window/taskbar icon; fall back to a blank 1x1
        # image (which hides Tk's default feather icon) if the logo is missing.
        self._app_icon = load_logo()
        if self._app_icon is None:
            self._app_icon = tk.PhotoImage(width=1, height=1)
        self.iconphoto(True, self._app_icon)
        self.geometry("1450x850")
        self.minsize(1100, 700)
        self.configure(bg="#f3f5f8")
        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass
        self.style.configure("Treeview", rowheight=27, font=("Segoe UI", 9))
        self.style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        self.style.configure("TButton", padding=7)
        self.style.configure("Header.TLabel", font=("Segoe UI", 17, "bold"), foreground="#17324d")
        self.style.configure("Sub.TLabel", font=("Segoe UI", 9), foreground="#617286")

        self.inv_a: WorkbookInventory | None = None
        self.original_paths: dict[str, str] = {"A": ""}
        self.working_paths: dict[str, str] = {"A": ""}
        self.has_unsaved_changes = False
        self.history = load_history()
        self.current_receipt_items: list[dict] = []
        self.inventory_view: dict = {}
        self.template_by_name: dict[str, dict] = {}
        self._editing_template_id: str = ""
        ensure_default_templates()
        self.templates = load_templates()
        self._build_ui()
        self.bind_all("<Control-s>", self._on_ctrl_s)
        self.after(250, self._auto_load_workbooks)

    def _build_ui(self):
        header = ttk.Frame(self, padding=(18, 14))
        header.pack(fill="x")
        # Logo on the left of the header, with the title/subtitle stacked beside it.
        self._header_logo = load_logo(subsample=2)
        if self._header_logo is not None:
            ttk.Label(header, image=self._header_logo).pack(side="left", padx=(0, 14))
        title_box = ttk.Frame(header)
        title_box.pack(side="left")
        ttk.Label(title_box, text=tr("app.title"), style="Header.TLabel").pack(anchor="w")
        ttk.Label(title_box, text=tr("app.subtitle"), style="Sub.TLabel").pack(anchor="w", pady=(3, 0))

        self.path_frame = ttk.Frame(self, padding=(18, 0, 18, 10))
        self.path_frame.pack(fill="x")
        self.path_a_label = ttk.Label(self.path_frame, text=tr("path.inventory_a_none"))
        self.path_a_label.pack(side="left", padx=(0, 20))
        ttk.Button(self.path_frame, text=tr("path.choose_files"), command=self.choose_files).pack(side="right")

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.dashboard_tab = ttk.Frame(self.notebook, padding=16)
        self.inv_a_tab = ttk.Frame(self.notebook, padding=12)
        self.dispatch_tab = ttk.Frame(self.notebook, padding=12)
        self.templates_tab = ttk.Frame(self.notebook, padding=12)
        self.history_tab = ttk.Frame(self.notebook, padding=12)
        self.charts_tab = ttk.Frame(self.notebook, padding=12)
        self.notebook.add(self.dashboard_tab, text=tr("tab.dashboard"))
        self.notebook.add(self.inv_a_tab, text=tr("tab.inv_a"))
        self.notebook.add(self.dispatch_tab, text=tr("tab.dispatch"))
        self.notebook.add(self.templates_tab, text=tr("tab.templates"))
        self.notebook.add(self.history_tab, text=tr("tab.history"))
        self.notebook.add(self.charts_tab, text=tr("tab.charts"))
        self._build_dashboard()
        self._build_inventory_tab(self.inv_a_tab)
        self._build_dispatch_tab()
        self._build_templates_tab()
        self._build_history_tab()
        self._build_charts_tab()
        self.status_var = tk.StringVar(value=tr("status.ready"))
        ttk.Label(self, textvariable=self.status_var, relief="sunken", anchor="w", padding=(8, 4)).pack(fill="x", side="bottom")
        self._build_action_bar()

    def _build_action_bar(self):
        """Bottom bar with the action that writes the working copies back to the original files."""
        bar = ttk.Frame(self, padding=(16, 8))
        bar.pack(fill="x", side="bottom")
        self.save_original_btn = ttk.Button(bar, text=tr("bar.save_original"), command=self.commit_to_originals)
        self.save_original_btn.pack(side="right")
        self.dirty_label = ttk.Label(bar, text=tr("bar.no_changes"))
        self.dirty_label.pack(side="left")
        self._update_dirty_state()

    def _build_dashboard(self):
        f = self.dashboard_tab
        ttk.Label(f, text=tr("dash.overview"), style="Header.TLabel").pack(anchor="w", pady=(0, 12))
        lang_row = ttk.Frame(f)
        lang_row.pack(fill="x", pady=(0, 14))
        ttk.Label(lang_row, text=tr("dash.language")).pack(side="left", padx=(0, 8))
        self.lang_var = tk.StringVar(value=language_display_name(get_language()))
        self.lang_combo = ttk.Combobox(lang_row, textvariable=self.lang_var, values=language_display_names(), state="readonly", width=18)
        self.lang_combo.pack(side="left")
        self.lang_combo.bind("<<ComboboxSelected>>", self._on_language_change)
        self.stat_vars = {k: tk.StringVar(value="—") for k in ("a", "active", "receipts")}
        cards = ttk.Frame(f)
        cards.pack(fill="x")
        for col, (key, title) in enumerate((("a", tr("dash.card_a")), ("active", tr("dash.card_active")), ("receipts", tr("dash.card_receipts")))):
            box = ttk.LabelFrame(cards, text=title, padding=16)
            box.grid(row=0, column=col, sticky="nsew", padx=5)
            ttk.Label(box, textvariable=self.stat_vars[key], font=("Segoe UI", 23, "bold"), foreground="#17324d").pack()
            cards.columnconfigure(col, weight=1)
        note = ttk.LabelFrame(f, text=tr("dash.notes_title"), padding=14)
        note.pack(fill="x", pady=18)
        notes = [tr(f"dash.note{i}") for i in range(1, 7)]
        for line in notes:
            ttk.Label(note, text=line, wraplength=1100).pack(anchor="w", pady=3)
        ttk.Button(f, text=tr("dash.choose_reload"), command=self.choose_files).pack(anchor="w", pady=8)

    def _build_inventory_tab(self, parent):
        ttk.Label(parent, text=tr("inv.title_a"), style="Header.TLabel").pack(anchor="w", pady=(0, 8))
        toolbar = ttk.Frame(parent)
        toolbar.pack(fill="x", pady=(0, 8))
        search_var = tk.StringVar()
        ttk.Label(toolbar, text=tr("inv.search")).pack(side="left")
        search = ttk.Entry(toolbar, textvariable=search_var, width=38)
        search.pack(side="left", padx=6)
        ttk.Button(toolbar, text=tr("inv.add"), command=self.add_item).pack(side="right", padx=3)
        ttk.Button(toolbar, text=tr("inv.edit"), command=self.edit_item).pack(side="right", padx=3)
        ttk.Button(toolbar, text=tr("inv.delete"), command=self.delete_item).pack(side="right", padx=3)
        ttk.Button(toolbar, text=tr("inv.save_copy"), command=self.save_inventory).pack(side="right", padx=3)
        columns = ("row", "poste", "brand", "family", "category", "type", "description", "stock", "location", "new_qty", "state")
        tree_frame = ttk.Frame(parent)
        tree_frame.pack(fill="both", expand=True)
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
        headings = {"row":tr("col.row"), "poste":tr("col.poste"), "brand":tr("col.brand"), "family":tr("col.family"), "category":tr("col.category"), "type":tr("col.type"), "description":tr("col.description"), "stock":tr("col.stock"), "location":tr("col.location"), "new_qty":tr("col.new_qty"), "state":tr("col.state")}
        widths = {"row":75,"poste":70,"brand":120,"family":90,"category":150,"type":105,"description":360,"stock":75,"location":120,"new_qty":100,"state":160}
        for c in columns:
            tree.heading(c, text=headings[c])
            tree.column(c, width=widths[c], minwidth=55, anchor="w")
        yscroll = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        xscroll = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)
        xscroll.pack(fill="x")
        tree.bind("<Double-1>", lambda _e: self.edit_item())
        search_var.trace_add("write", lambda *_a: self.refresh_inventory_tree())
        self.inventory_view = {"tree": tree, "search": search_var}

    def _build_dispatch_tab(self):
        f = self.dispatch_tab
        ttk.Label(f, text=tr("disp.title"), style="Header.TLabel").pack(anchor="w", pady=(0, 8))
        top = ttk.Frame(f)
        top.pack(fill="x", pady=(0, 8))
        ttk.Label(top, text=tr("disp.template")).pack(side="left")
        self.template_var = tk.StringVar()
        self.template_combo = ttk.Combobox(top, textvariable=self.template_var, state="readonly", width=44)
        self.template_combo.pack(side="left", padx=6)
        self.template_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_template_change())
        ttk.Button(top, text=tr("disp.manage_templates"), command=lambda: self.notebook.select(self.templates_tab)).pack(side="left", padx=6)
        # Action bar is packed with side="bottom" before the expanding item list so
        # the Save / export / print buttons always stay visible, even when the
        # metadata block and the item list are tall.
        buttons = ttk.Frame(f)
        buttons.pack(side="bottom", fill="x", pady=10)
        ttk.Button(buttons, text=tr("disp.save"), command=self.save_dispatch).pack(side="left")
        ttk.Button(buttons, text=tr("disp.export_excel"), command=self.export_dispatch_excel).pack(side="left", padx=6)
        ttk.Button(buttons, text=tr("disp.export_pdf"), command=self.export_dispatch_pdf).pack(side="left", padx=6)
        ttk.Button(buttons, text=tr("disp.print_pdf"), command=self.print_dispatch_pdf).pack(side="left", padx=6)
        ttk.Button(buttons, text=tr("disp.remove_line"), command=self.remove_dispatch_line).pack(side="right")
        ttk.Button(buttons, text=tr("disp.clear"), command=self.clear_dispatch).pack(side="right", padx=6)

        self.meta_frame = ttk.LabelFrame(f, text=tr("disp.info"), padding=10)
        self.meta_frame.pack(fill="x")
        addbox = ttk.LabelFrame(f, text=tr("disp.addbox"), padding=10)
        addbox.pack(fill="x", pady=10)
        self.item_search_var = tk.StringVar()
        self.item_qty_var = tk.StringVar(value="1")
        self.item_note_var = tk.StringVar()
        # Unified search box paired with a criteria dropdown: the dropdown narrows
        # the partial-match search to brand (marque), category/type or placement.
        self._filter_choices = [
            ("all", tr("disp.filter.all")),
            ("brand", tr("disp.filter.brand")),
            ("category", tr("disp.filter.category")),
            ("location", tr("disp.filter.location")),
        ]
        self._filter_key_by_label = {label: key for key, label in self._filter_choices}
        self.item_filter_var = tk.StringVar(value=self._filter_choices[0][1])
        self._filter_job = None
        ttk.Label(addbox, text=tr("disp.equipment")).grid(row=0, column=0, sticky="w")
        search_row = ttk.Frame(addbox)
        search_row.grid(row=1, column=0, sticky="ew", padx=(0, 8))
        self.item_combo = ttk.Combobox(search_row, textvariable=self.item_search_var)
        self.item_combo.pack(side="left", fill="x", expand=True)
        self.item_combo.bind("<KeyRelease>", self.filter_item_combo)
        # Suggestions are shown in a lightweight, non-focusable popup instead of
        # posting the combobox dropdown, so the entry keeps focus and typing is
        # never interrupted while the suggestions are visible.
        self._sugg_popup = None
        self._sugg_list = None
        self.item_combo.bind("<Down>", self._on_item_combo_down)
        self.item_combo.bind("<Up>", self._on_item_combo_up)
        self.item_combo.bind("<Return>", self._on_item_combo_return)
        self.item_combo.bind("<Escape>", self._on_item_combo_escape)
        self.item_combo.bind("<FocusOut>", self._on_item_combo_focus_out)
        self.item_filter_combo = ttk.Combobox(
            search_row, textvariable=self.item_filter_var,
            values=[label for _key, label in self._filter_choices],
            state="readonly", width=18)
        self.item_filter_combo.pack(side="left", padx=(6, 0))
        self.item_filter_combo.bind("<<ComboboxSelected>>", self.filter_item_combo)
        ttk.Label(addbox, text=tr("disp.quantity")).grid(row=0, column=1, sticky="w")
        ttk.Entry(addbox, textvariable=self.item_qty_var, width=10).grid(row=1, column=1, sticky="w", padx=6)
        ttk.Label(addbox, text=tr("disp.observations")).grid(row=0, column=2, sticky="w")
        ttk.Entry(addbox, textvariable=self.item_note_var, width=35).grid(row=1, column=2, sticky="ew", padx=6)
        ttk.Button(addbox, text=tr("disp.add_item"), command=self.add_dispatch_line).grid(row=1, column=3, padx=6)
        addbox.columnconfigure(0, weight=3)
        addbox.columnconfigure(2, weight=2)
        self.dispatch_tree = ttk.Treeview(f, columns=("name", "brand", "category", "location", "available", "qty", "remaining", "note"), show="headings", height=12)
        for c, label, width in [("name",tr("dcol.name"),330),("brand",tr("dcol.brand"),110),("category",tr("dcol.category"),170),("location",tr("dcol.location"),110),("available",tr("dcol.available"),105),("qty",tr("dcol.qty"),85),("remaining",tr("dcol.remaining"),125),("note",tr("dcol.note"),180)]:
            self.dispatch_tree.heading(c, text=label)
            self.dispatch_tree.column(c, width=width, anchor="w")
        self.dispatch_tree.pack(fill="both", expand=True)
        self._refresh_template_options()
        self._rebuild_meta_fields()

    # ------------------------------------------------- dispatch template builder
    def _refresh_template_options(self):
        """Reload the template files and refresh the dispatch combo + builder list."""
        ensure_default_templates()
        self.templates = load_templates()
        self.template_by_name = {t.get("name", t.get("id")): t for t in self.templates}
        names = [t.get("name", t.get("id")) for t in self.templates]
        if hasattr(self, "template_combo"):
            self.template_combo["values"] = names
            if self.template_var.get() not in names:
                self.template_var.set(names[0] if names else "")
        if hasattr(self, "template_list"):
            self.template_list.delete(0, "end")
            for name in names:
                self.template_list.insert("end", name)

    def _current_template(self) -> dict:
        tpl = self.template_by_name.get(self.template_var.get())
        if tpl is None and self.templates:
            tpl = self.templates[0]
        if tpl is None:
            tpl = {"id": DEFAULT_TEMPLATE_ID, **default_template_parts()}
        return tpl

    def _on_template_change(self):
        self._rebuild_meta_fields()

    def _rebuild_meta_fields(self):
        """Rebuild the metadata inputs from the selected template's field definitions."""
        for child in self.meta_frame.winfo_children():
            child.destroy()
        self.dispatch_vars: dict[str, tk.StringVar] = {}
        fields = self._current_template().get("meta_fields") or default_template_parts()["meta_fields"]
        defaults = {"number": self._next_receipt_number(), "date": date.today().strftime("%d/%m/%Y"), "status": "En cours"}
        date_fields = {"date", "return_date"}
        col_count = 4
        for i, field in enumerate(fields):
            key = field.get("key")
            if not key:
                continue
            label = field.get("label") or tr("field." + key) or key
            row, col = divmod(i, col_count)
            cell = ttk.Frame(self.meta_frame)
            cell.grid(row=row, column=col, sticky="ew", padx=6, pady=5)
            ttk.Label(cell, text=label).pack(anchor="w")
            var = tk.StringVar(value=defaults.get(key, ""))
            self.dispatch_vars[key] = var
            if key == "status":
                ttk.Combobox(cell, textvariable=var, values=["En cours", "Retourné", "Annulé"], state="readonly", width=24).pack(fill="x")
            elif key in date_fields:
                date_row = ttk.Frame(cell)
                date_row.pack(fill="x")
                ttk.Entry(date_row, textvariable=var, width=12).pack(side="left", fill="x", expand=True)
                ttk.Button(date_row, text=tr("disp.today"), width=6, command=lambda v=var: self._set_today(v)).pack(side="left", padx=(4, 0))
                ttk.Button(date_row, text=tr("disp.calendar"), width=9, command=lambda v=var: self._open_calendar(v)).pack(side="left", padx=(3, 0))
            else:
                ttk.Entry(cell, textvariable=var, width=27).pack(fill="x")
            self.meta_frame.columnconfigure(col, weight=1)

    def _make_scrollable(self, parent):
        """Wrap a frame in a vertically scrollable canvas so long forms always fit."""
        canvas = tk.Canvas(parent, highlightthickness=0)
        vbar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        window = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(window, width=e.width))
        canvas.configure(yscrollcommand=vbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        vbar.pack(side="right", fill="y")
        return inner

    def _tpl_entry(self, parent, label_key: str, key: str) -> tk.StringVar:
        ttk.Label(parent, text=tr(label_key)).pack(anchor="w", pady=(6, 0))
        var = tk.StringVar()
        ttk.Entry(parent, textvariable=var).pack(fill="x")
        self.tpl_widgets[key] = var
        return var

    def _tpl_text(self, parent, label_key: str, key: str, height: int) -> tk.Text:
        ttk.Label(parent, text=tr(label_key)).pack(anchor="w", pady=(6, 0))
        widget = tk.Text(parent, height=height, wrap="word")
        widget.pack(fill="x")
        self.tpl_widgets[key] = widget
        return widget

    def _build_templates_tab(self):
        f = self.templates_tab
        ttk.Label(f, text=tr("tpl.title"), style="Header.TLabel").pack(anchor="w", pady=(0, 8))
        body = ttk.Frame(f)
        body.pack(fill="both", expand=True)
        left = ttk.Frame(body)
        left.pack(side="left", fill="y", padx=(0, 14))
        ttk.Label(left, text=tr("tpl.list")).pack(anchor="w")
        self.template_list = tk.Listbox(left, width=32, exportselection=False, activestyle="dotbox")
        self.template_list.pack(fill="y", expand=True)
        self.template_list.bind("<<ListboxSelect>>", lambda _e: self._load_template_into_editor())
        lb = ttk.Frame(left)
        lb.pack(fill="x", pady=8)
        ttk.Button(lb, text=tr("tpl.new"), command=self._new_template).pack(fill="x", pady=2)
        ttk.Button(lb, text=tr("tpl.duplicate"), command=self._duplicate_template).pack(fill="x", pady=2)
        ttk.Button(lb, text=tr("tpl.delete"), command=self._delete_template).pack(fill="x", pady=2)
        # One button per shipped base template, so a new template can be started
        # from the French, English or Arabic base supplied with the application.
        ttk.Label(lb, text=tr("tpl.new_base")).pack(anchor="w", pady=(8, 0))
        base_row = ttk.Frame(lb)
        base_row.pack(fill="x")
        for lang in DEFAULT_TEMPLATE_LANGS:
            ttk.Button(base_row, text=lang.upper(), width=6,
                       command=lambda l=lang: self._new_template_from_base(l)).pack(side="left", expand=True, fill="x", padx=2)
        editor = self._make_scrollable(body)
        self.tpl_widgets: dict[str, Any] = {}
        self._tpl_entry(editor, "tpl.name", "name")
        self._tpl_entry(editor, "tpl.doc_title", "title")
        self._tpl_entry(editor, "tpl.doc_subtitle", "subtitle")
        self._tpl_text(editor, "tpl.headers", "headers", 2)
        self._tpl_text(editor, "tpl.footers", "footers", 2)
        self._tpl_text(editor, "tpl.signatures", "signatures", 2)
        self._tpl_text(editor, "tpl.meta_fields", "meta_fields", 5)
        ttk.Label(editor, text=tr("tpl.meta_hint", keys=", ".join(DISPATCH_META_KEYS)), foreground="#617286", wraplength=900).pack(anchor="w")
        self._tpl_text(editor, "tpl.columns", "columns", 8)
        ttk.Label(editor, text=tr("tpl.columns_hint", keys=", ".join(DISPATCH_COLUMN_KEYS)), foreground="#617286", wraplength=900).pack(anchor="w")
        ttk.Button(editor, text=tr("tpl.save"), command=self._save_template).pack(anchor="e", pady=10)
        self._refresh_template_options()
        if self.templates:
            self.template_list.selection_set(0)
            self._load_template_into_editor()

    def _set_text(self, key: str, lines: list) -> None:
        widget = self.tpl_widgets[key]
        widget.delete("1.0", "end")
        widget.insert("1.0", "\n".join(str(x) for x in lines))

    def _text_lines(self, key: str) -> list[str]:
        return [line.strip() for line in self.tpl_widgets[key].get("1.0", "end").splitlines() if line.strip()]

    def _set_editor(self, tpl: dict) -> None:
        self.tpl_widgets["name"].set(tpl.get("name", ""))
        self.tpl_widgets["title"].set(tpl.get("title", ""))
        self.tpl_widgets["subtitle"].set(tpl.get("subtitle", ""))
        self._set_text("headers", tpl.get("headers", []))
        self._set_text("footers", tpl.get("footers", []))
        self._set_text("signatures", tpl.get("signatures", []))
        self._set_text("meta_fields", [f"{f.get('key','')} | {f.get('label','')}" for f in tpl.get("meta_fields", [])])
        self._set_text("columns", [f"{c.get('key','')} | {c.get('label','')} | {c.get('width','')}" for c in tpl.get("columns", [])])

    def _load_template_into_editor(self):
        sel = self.template_list.curselection()
        if not sel:
            return
        tpl = self.template_by_name.get(self.template_list.get(sel[0]))
        if not tpl:
            return
        self._editing_template_id = tpl.get("id", "")
        self._set_editor(tpl)

    def _new_template(self):
        self._editing_template_id = ""
        self.template_list.selection_clear(0, "end")
        self._set_editor({"id": "", **default_template_parts()})

    def _new_template_from_base(self, lang: str):
        """Start a new template pre-filled from one of the shipped base templates."""
        tpl = default_template_parts(lang)
        tpl["id"] = ""
        tpl["name"] = str(tpl.get("name", "Template")) + tr("tpl.copy_suffix")
        self._editing_template_id = ""
        self.template_list.selection_clear(0, "end")
        self._set_editor(tpl)

    def _duplicate_template(self):
        sel = self.template_list.curselection()
        if not sel:
            messagebox.showinfo(tr("tpl.select_title"), tr("tpl.select_msg"), parent=self)
            return
        tpl = dict(self.template_by_name.get(self.template_list.get(sel[0]), {}))
        self._editing_template_id = ""
        tpl["id"] = ""
        tpl["name"] = str(tpl.get("name", "Template")) + tr("tpl.copy_suffix")
        self._set_editor(tpl)

    def _delete_template(self):
        sel = self.template_list.curselection()
        if not sel:
            messagebox.showinfo(tr("tpl.select_title"), tr("tpl.select_msg"), parent=self)
            return
        name = self.template_list.get(sel[0])
        tpl = self.template_by_name.get(name)
        if not tpl:
            return
        if len(self.templates) <= 1:
            messagebox.showwarning(tr("tpl.cannot_delete_title"), tr("tpl.cannot_delete_msg"), parent=self)
            return
        if not messagebox.askyesno(tr("tpl.delete_title"), tr("tpl.delete_msg", name=name), parent=self):
            return
        delete_template(tpl.get("id", ""))
        self._editing_template_id = ""
        self._refresh_template_options()
        if self.templates:
            self.template_list.selection_set(0)
            self._load_template_into_editor()
        self._rebuild_meta_fields()

    def _save_template(self):
        name = self.tpl_widgets["name"].get().strip()
        if not name:
            messagebox.showwarning(tr("tpl.name_required_title"), tr("tpl.name_required_msg"), parent=self)
            return
        new_id = safe_filename(name)
        meta_fields = []
        for line in self._text_lines("meta_fields"):
            key, _, label = line.partition("|")
            key = key.strip()
            if key:
                meta_fields.append({"key": key, "label": label.strip() or key})
        columns = []
        for line in self._text_lines("columns"):
            parts = [p.strip() for p in line.split("|")]
            if not parts or not parts[0]:
                continue
            columns.append({
                "key": parts[0],
                "label": parts[1] if len(parts) > 1 and parts[1] else parts[0],
                "width": safe_int(parts[2], 20) if len(parts) > 2 else 20,
            })
        if not meta_fields:
            meta_fields = default_template_parts()["meta_fields"]
        if not columns:
            columns = default_template_parts()["columns"]
        template = {
            "id": new_id, "name": name,
            "title": self.tpl_widgets["title"].get().strip(),
            "subtitle": self.tpl_widgets["subtitle"].get().strip(),
            "headers": self._text_lines("headers"),
            "footers": self._text_lines("footers"),
            "signatures": self._text_lines("signatures"),
            "meta_fields": meta_fields,
            "columns": columns,
        }
        old_id = self._editing_template_id
        if old_id and old_id != new_id:
            delete_template(old_id)
        save_template(template)
        self._editing_template_id = new_id
        self._refresh_template_options()
        items = self.template_list.get(0, "end")
        if name in items:
            self.template_list.selection_clear(0, "end")
            self.template_list.selection_set(items.index(name))
        self._rebuild_meta_fields()
        self.status_var.set(tr("tpl.saved", name=name))
        messagebox.showinfo(tr("tpl.saved_title"), tr("tpl.saved_msg", name=name), parent=self)

    def _build_history_tab(self):
        f = self.history_tab
        ttk.Label(f, text=tr("hist.title"), style="Header.TLabel").pack(anchor="w", pady=(0, 8))
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 8))
        ttk.Button(bar, text=tr("hist.mark_returned"), command=lambda: self.set_dispatch_status("Retourné")).pack(side="left")
        ttk.Button(bar, text=tr("hist.mark_cancelled"), command=lambda: self.set_dispatch_status("Annulé")).pack(side="left", padx=6)
        ttk.Button(bar, text=tr("hist.print_pdf"), command=self.print_selected_receipt).pack(side="right")
        ttk.Button(bar, text=tr("hist.open_pdf"), command=self.open_selected_receipt).pack(side="right", padx=6)
        ttk.Button(bar, text=tr("hist.open_excel"), command=self.open_selected_excel).pack(side="right", padx=6)
        self.history_tree = ttk.Treeview(f, columns=("number", "date", "event", "destination", "requester", "status", "lines", "pdf"), show="headings")
        for c, label, width in [("number",tr("hcol.number"),120),("date",tr("hcol.date"),100),("event",tr("hcol.event"),160),("destination",tr("hcol.destination"),180),("requester",tr("hcol.requester"),180),("status",tr("hcol.status"),100),("lines",tr("hcol.lines"),70),("pdf",tr("hcol.pdf"),300)]:
            self.history_tree.heading(c, text=label)
            self.history_tree.column(c, width=width, anchor="w")
        self.history_tree.pack(fill="both", expand=True)

    # ------------------------------------------------------------- charts tab
    def _build_charts_tab(self):
        f = self.charts_tab
        heading = ttk.Frame(f)
        heading.pack(fill="x", pady=(0, 8))
        ttk.Label(heading, text=tr("chart.heading"), style="Header.TLabel").pack(side="left")
        self.charts_loading = ttk.Label(heading, text="", foreground="#b45309")
        self.charts_loading.pack(side="right")

        controls = ttk.Frame(f)
        controls.pack(fill="x", pady=(0, 8))

        ttk.Label(controls, text=tr("chart.filter_brand")).pack(side="left")
        self.chart_brand_var = tk.StringVar(value=tr("chart.filter_all"))
        self.chart_brand_combo = ttk.Combobox(controls, textvariable=self.chart_brand_var, values=[tr("chart.filter_all")], state="readonly", width=18)
        self.chart_brand_combo.pack(side="left", padx=(6, 16))
        self.chart_brand_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_charts())

        ttk.Label(controls, text=tr("chart.filter_category")).pack(side="left")
        self.chart_cat_var = tk.StringVar(value=tr("chart.filter_all"))
        self.chart_cat_combo = ttk.Combobox(controls, textvariable=self.chart_cat_var, values=[tr("chart.filter_all")], state="readonly", width=18)
        self.chart_cat_combo.pack(side="left", padx=(6, 16))
        self.chart_cat_combo.bind("<<ComboboxSelected>>", lambda e: self.refresh_charts())

        self._chart_sort_desc = True
        self.chart_sort_btn = ttk.Button(controls, text=tr("chart.sort_desc"), command=self._toggle_chart_sort)
        self.chart_sort_btn.pack(side="left", padx=(0, 10))

        ttk.Button(controls, text=tr("chart.refresh"), command=self.refresh_charts).pack(side="right", padx=(3, 10))
        ttk.Button(controls, text=tr("chart.export_multi"), command=lambda: self._export_chart("multi")).pack(side="right", padx=3)
        ttk.Button(controls, text=tr("chart.export_bar"), command=lambda: self._export_chart("bar")).pack(side="right", padx=3)
        ttk.Button(controls, text=tr("chart.export_pie"), command=lambda: self._export_chart("pie")).pack(side="right", padx=3)

        self._chart_export_data = {}
        if FigureCanvasTkAgg is None:
            ttk.Label(f, text=tr("chart.needs_matplotlib"), wraplength=1100, foreground="#b23a2e").pack(anchor="w", pady=20)
            self.pie_panel = self.bar_panel = self.multi_panel = None
            return

        body = ttk.Frame(f)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1, uniform="chart")
        body.columnconfigure(1, weight=1, uniform="chart")
        body.rowconfigure(0, weight=1)
        body.rowconfigure(1, weight=1)
        self.pie_panel = ChartPanel(body, RETRO["bg"])
        self.pie_panel.frame.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=(0, 6))
        self.bar_panel = ChartPanel(body, RETRO["bg"])
        self.bar_panel.frame.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=(0, 6))
        self.multi_panel = ChartPanel(body, RETRO["bg"])
        self.multi_panel.frame.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(6, 0))
        # Clicking a chart reopens it in a large popup window.
        self.pie_panel.widget.bind("<Button-1>", lambda _e: self._open_chart_popup("pie"))
        self.bar_panel.widget.bind("<Button-1>", lambda _e: self._open_chart_popup("bar"))
        self.multi_panel.widget.bind("<Button-1>", lambda _e: self._open_chart_popup("multi"))

    def _chart_items(self):
        return self.inv_a.get_items() if self.inv_a else []

    @staticmethod
    def _category_of(item, unknown: str) -> str:
        return (item.category or "").strip() or (item.item_type or "").strip() or unknown

    def _toggle_chart_sort(self):
        self._chart_sort_desc = not self._chart_sort_desc
        self.chart_sort_btn.configure(text=tr("chart.sort_desc") if self._chart_sort_desc else tr("chart.sort_asc"))
        self.refresh_charts()

    def refresh_charts(self):
        """Show the loading state, then redraw the three charts on the next loop cycle."""
        if FigureCanvasTkAgg is None or not hasattr(self, "charts_loading"):
            return
        self.charts_loading.configure(text=tr("chart.loading"))
        self.after(60, self._render_charts)

    def _render_charts(self):
        if FigureCanvasTkAgg is None or getattr(self, "pie_panel", None) is None:
            return
        items = self._chart_items()
        unknown = tr("chart.unknown")
        self._populate_chart_filters(items, unknown)
        self._chart_export_data = {}
        self._render_pie(items, unknown)
        self._render_bar(items, unknown)
        self._render_multi(items, unknown)
        self.charts_loading.configure(text=tr("chart.ready", count=len(items)) if items else tr("chart.empty"))

    def _populate_chart_filters(self, items, unknown: str):
        all_label = tr("chart.filter_all")
        brands = sorted({(it.brand or "").strip() or unknown for it in items})
        cats = sorted({self._category_of(it, unknown) for it in items})
        for combo, var, values in (
            (self.chart_brand_combo, self.chart_brand_var, [all_label] + brands),
            (self.chart_cat_combo, self.chart_cat_var, [all_label] + cats),
        ):
            current = var.get()
            combo.configure(values=values)
            if current not in values:
                var.set(all_label)

    def _show_empty(self, ax):
        ax.text(0.5, 0.5, tr("chart.empty"), ha="center", va="center", transform=ax.transAxes,
                color=RETRO["ink"], fontsize=9, fontfamily="serif", wrap=True)
        ax.set_xticks([])
        ax.set_yticks([])

    def _attach_tooltip(self, panel, ax, getter):
        old = getattr(panel, "_tooltip_cid", None)
        if old is not None:
            try:
                panel.canvas.mpl_disconnect(old)
            except Exception:
                pass
        annot = ax.annotate("", xy=(0, 0), xytext=(12, 12), textcoords="offset points",
                            bbox=dict(boxstyle="round,pad=0.4", fc=RETRO["paper"], ec=RETRO["ink"], lw=1.0),
                            color=RETRO["ink"], fontsize=8, fontfamily="serif", zorder=10)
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

    def _render_pie(self, items, unknown: str, panel=None):
        panel = panel if panel is not None else self.pie_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, tr("chart.pie_title"))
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
            textprops={"color": RETRO["ink"], "fontsize": 7, "fontfamily": "serif"},
        )
        for at in autotexts:
            at.set_color(RETRO["ink"])
            at.set_fontsize(7)
        labels = [f"{b} ({counts[b]})" for b in brands]
        leg = ax.legend(wedges, labels, title=tr("chart.legend_brand"), loc="upper center",
                        bbox_to_anchor=(0.5, -0.02), ncol=2 if len(labels) <= 8 else 3, fontsize=7)
        retro_style_legend(leg)
        if leg.get_title():
            leg.get_title().set_color(RETRO["ink"])
            leg.get_title().set_fontfamily("serif")
            leg.get_title().set_fontsize(8)

        def getter(event):
            if event.inaxes != ax:
                return ""
            for i, wedge in enumerate(wedges):
                if wedge.contains(event)[0]:
                    return tr("chart.tooltip_count", brand=brands[i], count=values[i], pct=f"{values[i] * 100.0 / total:.1f}")
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.pie_panel:
            self._chart_export_data["pie"] = (
                ["Brand", "Count", "Percent"],
                [[b, counts[b], round(counts[b] * 100.0 / total, 2)] for b in brands],
            )
        fig.subplots_adjust(left=0.02, right=0.98, top=0.9, bottom=0.22)
        panel.canvas.draw_idle()

    def _render_bar(self, items, unknown: str, panel=None):
        panel = panel if panel is not None else self.bar_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, tr("chart.bar_title"))
        totals: Counter = Counter()
        for it in items:
            totals[self._category_of(it, unknown)] += max(0, safe_int(it.stock))
        if not totals:
            self._show_empty(ax)
            fig.subplots_adjust(left=0.12, right=0.98, top=0.88, bottom=0.12)
            panel.canvas.draw_idle()
            return
        pairs = sorted(totals.items(), key=lambda kv: kv[1], reverse=self._chart_sort_desc)
        cats = [p[0] for p in pairs]
        vals = [p[1] for p in pairs]
        colors = [RETRO["palette"][i % len(RETRO["palette"])] for i in range(len(cats))]
        bars = ax.bar(cats, vals, color=colors, edgecolor=RETRO["ink"], linewidth=1.0, hatch="//")
        ax.set_xlabel(tr("chart.axis_category"), color=RETRO["ink"], fontsize=8, fontfamily="serif")
        ax.set_ylabel(tr("chart.axis_quantity"), color=RETRO["ink"], fontsize=8, fontfamily="serif")
        ax.tick_params(axis="x", labelrotation=30)
        for label in ax.get_xticklabels():
            label.set_horizontalalignment("right")
        for bar, value in zip(bars, vals):
            ax.annotate(str(value), (bar.get_x() + bar.get_width() / 2, value), ha="center", va="bottom",
                        fontsize=7, color=RETRO["ink"], fontfamily="serif")

        def getter(event):
            if event.inaxes != ax:
                return ""
            for i, bar in enumerate(bars):
                if bar.contains(event)[0]:
                    return tr("chart.tooltip_bar", category=cats[i], value=vals[i])
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.bar_panel:
            self._chart_export_data["bar"] = (
                [tr("chart.axis_category"), tr("chart.axis_quantity")],
                [[c, v] for c, v in zip(cats, vals)],
            )
        fig.subplots_adjust(left=0.12, right=0.98, top=0.9, bottom=0.3)
        panel.canvas.draw_idle()

    def _render_multi(self, items, unknown: str, panel=None):
        panel = panel if panel is not None else self.multi_panel
        fig = panel.figure
        fig.clear()
        ax = fig.add_subplot(111)
        retro_style_axes(ax, tr("chart.multi_title"))
        all_label = tr("chart.filter_all")
        brand_filter = self.chart_brand_var.get()
        cat_filter = self.chart_cat_var.get()
        rows = []
        for it in items:
            brand = (it.brand or "").strip() or unknown
            cat = self._category_of(it, unknown)
            if brand_filter != all_label and brand != brand_filter:
                continue
            if cat_filter != all_label and cat != cat_filter:
                continue
            rows.append((cat, (it.item_type or "").strip() or unknown, brand, max(0, safe_int(it.stock))))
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
        ax.set_yticklabels(types, fontsize=8, fontfamily="serif")
        ax.set_xlabel(tr("chart.axis_stock"), color=RETRO["ink"], fontsize=8, fontfamily="serif")
        ax.set_ylabel(tr("chart.axis_type"), color=RETRO["ink"], fontsize=8, fontfamily="serif")
        ax.set_ylim(-0.8, len(types) - 0.2)
        leg = ax.legend(loc="center left", bbox_to_anchor=(1.0, 0.5), title=tr("chart.legend_brand"),
                        fontsize=7, scatterpoints=1)
        retro_style_legend(leg)
        if leg.get_title():
            leg.get_title().set_color(RETRO["ink"])
            leg.get_title().set_fontfamily("serif")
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
                    return tr("chart.tooltip_point", type=typ, brand=brand, stock=stock)
            return ""

        self._attach_tooltip(panel, ax, getter)
        if panel is self.multi_panel:
            self._chart_export_data["multi"] = (
                [tr("chart.axis_category"), tr("chart.axis_type"), tr("chart.legend_brand"), tr("chart.axis_stock")],
                [[r[0], r[1], r[2], r[3]] for r in rows],
            )
        fig.subplots_adjust(left=0.16, right=0.82, top=0.9, bottom=0.12)
        panel.canvas.draw_idle()

    def _open_chart_popup(self, which: str):
        """Open a large window showing the clicked chart (click-to-enlarge)."""
        if FigureCanvasTkAgg is None or getattr(self, "pie_panel", None) is None:
            return
        if which == "pie":
            title, painter = tr("chart.pie_title"), self._render_pie
        elif which == "bar":
            title, painter = tr("chart.bar_title"), self._render_bar
        else:
            title, painter = tr("chart.multi_title"), self._render_multi
        items = self._chart_items()

        win = tk.Toplevel(self)
        win.title(title)
        win.configure(bg=RETRO["bg"])
        win.minsize(640, 420)
        # Size the popup from the real screen so the whole chart uses the space that is
        # actually available on large displays, then centre it on screen.
        screen_w = win.winfo_screenwidth()
        screen_h = win.winfo_screenheight()
        width = max(640, int(screen_w * 0.85))
        height = max(420, int(screen_h * 0.82))
        win.geometry(f"{width}x{height}+{max(0, (screen_w - width) // 2)}+{max(0, (screen_h - height) // 3)}")

        def paint():
            painter(items, tr("chart.unknown"), panel=panel)

        # ``redraw`` makes the panel re-render for the new aspect ratio on every resize,
        # so titles, legends and labels are never clipped at extreme window shapes.
        panel = ChartPanel(win, RETRO["bg"])
        panel._redraw = paint
        panel.frame.pack(fill="both", expand=True)
        win._chart_panel = panel  # keep a reference so the panel is not garbage-collected

        # Paint once the window has been laid out so the figure matches the real widget
        # size; painting before the window is mapped is what produced the tiny/partial
        # chart on large screens (the figure was still at its default 5x3 inch size).
        win.update_idletasks()
        if panel.widget.winfo_width() >= 20 and panel.widget.winfo_height() >= 20:
            panel.sync_size()  # locks the size, then re-renders via the _redraw callback
        else:
            paint()  # not laid out yet; the debounced <Configure> handler will resync

        win.lift()
        win.focus_set()

    def _export_chart(self, which: str):
        data = getattr(self, "_chart_export_data", {}).get(which)
        if not data or not data[1]:
            messagebox.showinfo(tr("chart.export_empty_title"), tr("chart.export_empty_msg"), parent=self)
            return
        headers, rows = data
        default_name = {"pie": "brand_distribution", "bar": "category_quantities", "multi": "stock_type_brand"}.get(which, "chart")
        path = filedialog.asksaveasfilename(
            title=tr("chart.export_title"), defaultextension=".csv",
            initialfile=f"{default_name}.csv", filetypes=[(tr("chart.export_csv"), "*.csv")],
        )
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as fh:
                writer = csv.writer(fh)
                writer.writerow(headers)
                writer.writerows(rows)
            messagebox.showinfo(tr("chart.exported_title"), tr("chart.exported_msg", path=path), parent=self)
            self.status_var.set(tr("chart.exported_status", path=path))
        except Exception as e:
            messagebox.showerror(tr("chart.export_failed_title"), str(e), parent=self)

    def _auto_load_workbooks(self):
        # 1) Reopen the working copy remembered in the config file (no reselection needed).
        config = load_config()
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
                    self.status_var.set(tr("status.restored"))
                    return
                except Exception as e:
                    messagebox.showwarning(tr("msg.workbook_loading_title"), str(e), parent=self)
            else:
                # Working copy is missing: recreate it from the remembered original.
                try:
                    self.create_working_copies(org, confirm=False)
                    self.status_var.set(tr("status.restored"))
                    return
                except Exception as e:
                    messagebox.showwarning(tr("msg.workbook_loading_title"), str(e), parent=self)
        # 2) Fall back to the default workbook name next to the application (this is
        #    where the installer places the bundled workbook, so a fresh install works
        #    without the user having to select anything).
        base = BASE_DIR
        candidates_a = [base / "Inventaire General TECHNIQUE TLS.xlsx", Path("/mnt/data/Inventaire General TECHNIQUE TLS.xlsx")]
        pa = next((p for p in candidates_a if p.exists()), None)
        if pa:
            try:
                self.create_working_copies(str(pa), confirm=True)
                return
            except Exception as e:
                messagebox.showwarning(tr("msg.workbook_loading_title"), str(e), parent=self)
        self.choose_files()

    def choose_files(self):
        pa = filedialog.askopenfilename(title=tr("msg.select_workbook_a"), filetypes=[(tr("label.excel_workbooks"), "*.xlsx")])
        if not pa:
            return
        try:
            self.create_working_copies(pa, confirm=True)
        except Exception as e:
            messagebox.showerror(tr("msg.could_not_prepare_title"), str(e), parent=self)

    def create_working_copies(self, original_a: str, confirm: bool = True) -> bool:
        """Copy the selected workbook into WORK_DIR and load the copy for editing."""
        if confirm and not messagebox.askyesno(
            tr("msg.create_copies_title"),
            tr("msg.create_copies_body", dir=str(WORK_DIR)),
            parent=self,
        ):
            return False
        WORK_DIR.mkdir(parents=True, exist_ok=True)
        wa = WORK_DIR / Path(original_a).name
        shutil.copy2(original_a, wa)
        self.original_paths = {"A": str(Path(original_a))}
        self.working_paths = {"A": str(wa)}
        update_config(
            original_paths=self.original_paths,
            working_paths=self.working_paths,
            updated_at=datetime.now().isoformat(timespec="seconds"),
            language=get_language(),
        )
        self.load_workbooks(str(wa))
        self.has_unsaved_changes = False
        self._update_dirty_state()
        return True

    def load_workbooks(self, working_a: str):
        self.inv_a = WorkbookInventory(working_a)
        self._update_path_labels(working_a)
        self.refresh_all()
        self.status_var.set(tr("status.loaded"))

    def _update_path_labels(self, working_a: str | None = None) -> None:
        """Refresh the header label that shows the active working copy."""
        pa = working_a or self.working_paths.get("A", "")
        if pa:
            self.path_a_label.configure(text=tr("path.working_a", name=Path(pa).name, original=Path(self.original_paths["A"]).name if self.original_paths.get("A") else "—"))

    def refresh_all(self):
        self.refresh_inventory_tree()
        self.refresh_dashboard()
        self.refresh_history()
        self.refresh_item_combo()
        self.refresh_charts()

    def refresh_inventory_tree(self):
        source = self.inv_a
        tree = self.inventory_view["tree"]
        tree.delete(*tree.get_children())
        if not source:
            return
        query = self.inventory_view["search"].get().strip().casefold()
        for item in source.get_items():
            searchable = " ".join([item.poste, item.brand, item.family, item.category, item.item_type, item.description, item.location, item.state]).casefold()
            if query and query not in searchable:
                continue
            tree.insert("", "end", iid=str(item.row), values=(item.row, item.poste, item.brand, item.family, item.category, item.item_type, item.description, item.stock, item.location, item.new_qty, item.state))

    def _selected_item(self) -> InventoryItem | None:
        tree = self.inventory_view["tree"]
        selected = tree.selection()
        if not selected:
            messagebox.showinfo(tr("msg.select_item_title"), tr("msg.select_item_msg"), parent=self)
            return None
        row = int(selected[0])
        if not self.inv_a:
            return None
        return next((x for x in self.inv_a.get_items() if x.row == row), None)

    def _next_poste(self) -> str:
        nums = [safe_int(x.poste, 0) for x in self.inv_a.get_items()] if self.inv_a else []
        return str(max(nums, default=0) + 1)

    def confirm_workbook_write(self) -> bool:
        msg = tr(
            "msg.confirm_write_body",
            label=tr("label.original_inventory"),
            working=self.working_paths.get("A") or "—",
            original=self.original_paths.get("A") or "—",
        )
        msg += tr("msg.continue")
        return messagebox.askyesno(tr("msg.confirm_write_title"), msg, parent=self)

    def _update_dirty_state(self):
        if not hasattr(self, "dirty_label"):
            return
        if self.has_unsaved_changes:
            self.dirty_label.configure(
                text=tr("bar.unsaved"),
                foreground="#b45309",
            )
        else:
            self.dirty_label.configure(
                text=tr("bar.no_changes"),
                foreground="#617286",
            )

    def _on_ctrl_s(self, event=None):
        self.commit_to_originals()
        return "break"

    def _mark_dirty(self):
        self.has_unsaved_changes = True
        self._update_dirty_state()

    def commit_to_originals(self):
        """Warn the user and copy the edited working copy over the original workbook."""
        if not (self.working_paths.get("A") and self.original_paths.get("A")):
            messagebox.showwarning(tr("msg.nothing_to_save_title"), tr("msg.load_first"), parent=self)
            return
        if not messagebox.askyesno(
            tr("msg.commit_title"),
            tr("msg.commit_body", original=self.original_paths["A"]),
            parent=self,
        ):
            return
        try:
            app_data_setup()
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            src = Path(self.working_paths["A"])
            dst = Path(self.original_paths["A"])
            if dst.exists():
                shutil.copy2(dst, BACKUP_DIR / f"{dst.stem}_original_backup_{stamp}{dst.suffix}")
            shutil.copy2(src, dst)
            self.has_unsaved_changes = False
            self._update_dirty_state()
            self.status_var.set(tr("status.originals_updated"))
            messagebox.showinfo(tr("msg.saved_originals_title"), tr("msg.saved_originals_msg", backup=str(BACKUP_DIR)), parent=self)
        except PermissionError as e:
            messagebox.showerror(tr("msg.save_failed_title"), tr("msg.commit_failed_msg", error=str(e)), parent=self)
        except Exception as e:
            messagebox.showerror(tr("msg.save_failed_title"), str(e), parent=self)

    def add_item(self):
        if not self.inv_a:
            messagebox.showwarning(tr("msg.workbook_missing_title"), tr("msg.load_first"), parent=self)
            return
        if not self.confirm_workbook_write():
            return
        dlg = ItemDialog(self, tr("dlg.add_title"), next_poste=self._next_poste())
        self.wait_window(dlg)
        if dlg.result:
            try:
                self.inv_a.write_item(dlg.result)
                self.inv_a.save()
                self.refresh_all()
                self._mark_dirty()
                self.status_var.set(tr("status.new_item", name=self.inv_a.path.name))
            except Exception as e:
                messagebox.showerror(tr("msg.save_failed_title"), str(e), parent=self)

    def edit_item(self):
        item = self._selected_item()
        if not self.inv_a or not item:
            return
        if not self.confirm_workbook_write():
            return
        dlg = ItemDialog(self, tr("dlg.edit_title"), item=item)
        self.wait_window(dlg)
        if dlg.result:
            try:
                dlg.result.row = item.row
                self.inv_a.write_item(dlg.result, row=item.row)
                self.inv_a.save()
                self.refresh_all()
                self._mark_dirty()
                self.status_var.set(tr("status.item_updated", row=item.row))
            except Exception as e:
                messagebox.showerror(tr("msg.save_failed_title"), str(e), parent=self)

    def delete_item(self):
        item = self._selected_item()
        if not self.inv_a or not item:
            return
        active_qty = self.active_dispatched_by_row().get(item.row, 0)
        if active_qty:
            messagebox.showwarning(tr("msg.active_dispatch_title"), tr("msg.active_dispatch_msg", qty=active_qty), parent=self)
            return
        if not self.confirm_workbook_write():
            return
        if not messagebox.askyesno(tr("msg.confirm_delete_title"), tr("msg.confirm_delete_msg", desc=item.description), parent=self):
            return
        try:
            self.inv_a.delete_item(item.row)
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            self.status_var.set(tr("status.item_cleared", row=item.row))
        except Exception as e:
            messagebox.showerror(tr("msg.delete_failed_title"), str(e), parent=self)

    def save_inventory(self):
        if not self.inv_a:
            messagebox.showwarning(tr("msg.workbook_missing_title"), tr("msg.load_first"), parent=self)
            return
        if not self.confirm_workbook_write():
            return
        try:
            self.inv_a.save()
            self.refresh_all()
            self._mark_dirty()
            messagebox.showinfo(tr("msg.saved_title"), tr("msg.working_saved", backup=str(BACKUP_DIR)), parent=self)
        except Exception as e:
            messagebox.showerror(tr("msg.save_failed_title"), str(e), parent=self)

    def active_dispatched_by_row(self) -> dict[int, int]:
        totals: dict[int, int] = {}
        for record in self.history:
            if record.get("status", "En cours") not in ("En cours", "Pending", "In progress"):
                continue
            for line in record.get("items", []):
                row = safe_int(line.get("inventory_row"), -1)
                if row > 0:
                    totals[row] = totals.get(row, 0) + safe_int(line.get("quantity"))
        return totals

    def available_stock(self, item: InventoryItem) -> int:
        issued = self.active_dispatched_by_row().get(item.row, 0)
        return max(0, item.stock - issued)

    def refresh_item_combo(self):
        if not self.inv_a:
            self.item_combo["values"] = []
            self.combo_items = {}
            self._item_index = []
            return
        items = self.inv_a.get_items()
        self.combo_items = {}
        # Precompute the lower-cased field values once per item (a searchable
        # index) so partial-match filtering stays fast even for large inventories.
        self._item_index = []
        for x in items:
            label = f"{x.poste} | {x.description} | {x.brand} | {x.location} (row {x.row})"
            self.combo_items[label] = x
            self._item_index.append({
                "label": label,
                "item": x,
                "all": " ".join([x.poste, x.description, x.brand, x.family,
                                 x.category, x.item_type, x.location]).casefold(),
                "brand": x.brand.casefold(),
                "category": f"{x.category} {x.item_type}".casefold(),
                "location": x.location.casefold(),
            })
        self.item_combo["values"] = list(self.combo_items.keys())

    def _current_filter_key(self) -> str:
        """Return the search-index key matching the selected criteria (default 'all')."""
        return self._filter_key_by_label.get(self.item_filter_var.get(), "all")

    def filter_item_combo(self, event=None):
        if event and getattr(event, "keysym", "") in ("Up", "Down", "Return", "Escape", "Tab"):
            return
        # Coalesce rapid keystrokes so filtering runs once the user pauses typing.
        if self._filter_job:
            self.after_cancel(self._filter_job)
        self._filter_job = self.after(120, self._apply_item_filter)

    def _apply_item_filter(self):
        self._filter_job = None
        if not self.item_combo.winfo_exists():
            return
        query = self.item_search_var.get().casefold().strip()
        index = getattr(self, "_item_index", [])
        if not query:
            self.item_combo["values"] = [e["label"] for e in index]
            self._hide_item_suggestions()
            return
        key = self._current_filter_key()
        matches = [e["label"] for e in index if query in e[key]]
        self.item_combo["values"] = matches
        self._show_item_suggestions(matches)

    # ---- non-intrusive autocomplete suggestion popup -------------------------
    _SUGGESTION_LIMIT = 50

    def _ensure_sugg_popup(self):
        """Create (once) the suggestion popup, a borderless window below the box."""
        if self._sugg_popup is not None and self._sugg_popup.winfo_exists():
            return
        popup = tk.Toplevel(self)
        popup.withdraw()
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        listbox = tk.Listbox(popup, activestyle="none", exportselection=False,
                             takefocus=0, highlightthickness=0, borderwidth=1,
                             relief="solid", selectmode="browse")
        listbox.pack(fill="both", expand=True)
        listbox.bind("<Button-1>", self._on_sugg_click)
        self._sugg_popup = popup
        self._sugg_list = listbox

    def _sugg_popup_visible(self) -> bool:
        return bool(self._sugg_popup is not None and self._sugg_popup.winfo_exists()
                    and self._sugg_popup.state() == "normal")

    def _show_item_suggestions(self, matches):
        if not matches:
            self._hide_item_suggestions()
            return
        self._ensure_sugg_popup()
        listbox = self._sugg_list
        listbox.delete(0, "end")
        for value in matches[: self._SUGGESTION_LIMIT]:
            listbox.insert("end", value)
        listbox.selection_clear(0, "end")
        rows = min(len(matches), 8)
        listbox.configure(height=rows)
        self.update_idletasks()
        x = self.item_combo.winfo_rootx()
        y = self.item_combo.winfo_rooty() + self.item_combo.winfo_height()
        width = max(self.item_combo.winfo_width(), 240)
        self._sugg_popup.geometry(f"{width}x{rows * 20}+{x}+{y}")
        self._sugg_popup.deiconify()
        self._sugg_popup.lift()
        # Only reclaim focus if the popup actually stole it; otherwise leave the
        # entry (and its insertion cursor) exactly as the user left it.
        if self.focus_get() in (self._sugg_popup, self._sugg_list):
            self.item_combo.focus_set()

    def _hide_item_suggestions(self):
        if self._sugg_popup is not None and self._sugg_popup.winfo_exists():
            self._sugg_popup.withdraw()

    def _on_sugg_click(self, event):
        listbox = self._sugg_list
        index = listbox.nearest(event.y)
        if 0 <= index < listbox.size():
            self._accept_item_suggestion(index)
        return "break"

    def _open_suggestions_for_current(self):
        """Show suggestions for the current text (all items when the box is empty)."""
        if self.item_search_var.get().strip():
            self._apply_item_filter()
        else:
            index = getattr(self, "_item_index", [])
            self._show_item_suggestions([e["label"] for e in index])

    def _on_item_combo_down(self, event=None):
        if not self._sugg_popup_visible():
            self._open_suggestions_for_current()
        return self._move_item_suggestion(1)

    def _on_item_combo_up(self, event=None):
        if not self._sugg_popup_visible():
            self._open_suggestions_for_current()
        return self._move_item_suggestion(-1)

    def _move_item_suggestion(self, delta):
        """Move the suggestion highlight with the arrow keys without changing text."""
        if not self._sugg_popup_visible():
            return "break"
        listbox = self._sugg_list
        size = listbox.size()
        if not size:
            return "break"
        current = listbox.curselection()
        if current:
            index = current[0] + delta
        else:
            index = size - 1 if delta < 0 else 0
        index = max(0, min(size - 1, index))
        listbox.selection_clear(0, "end")
        listbox.selection_set(index)
        listbox.activate(index)
        listbox.see(index)
        return "break"

    def _accept_item_suggestion(self, index=None):
        listbox = self._sugg_list
        if listbox is None or not listbox.size():
            return
        if index is None:
            current = listbox.curselection()
            if not current:
                return
            index = current[0]
        self.item_search_var.set(listbox.get(index))
        self.item_combo.icursor("end")
        self._hide_item_suggestions()
        self.item_combo.focus_set()

    def _on_item_combo_return(self, event=None):
        if self._sugg_popup_visible():
            listbox = self._sugg_list
            if listbox is not None and listbox.size():
                current = listbox.curselection()
                self._accept_item_suggestion(current[0] if current else 0)
                return "break"
        return None

    def _on_item_combo_escape(self, event=None):
        self._hide_item_suggestions()
        return "break"

    def _on_item_combo_focus_out(self, event=None):
        # Defer the hide so a click on the popup is handled before it disappears.
        self.after(80, self._hide_suggestions_if_unfocused)

    def _hide_suggestions_if_unfocused(self):
        if not self.winfo_exists():
            return
        if self.focus_get() is self._sugg_list:
            return
        self._hide_item_suggestions()

    def add_dispatch_line(self):
        if not self.inv_a:
            messagebox.showwarning(tr("msg.workbook_missing_title"), tr("msg.load_first"), parent=self)
            return
        selected = self.item_search_var.get().strip()
        item = getattr(self, "combo_items", {}).get(selected)
        if item is None:
            # Allow typed partial search and resolve only when exactly one match
            # exists, honouring the currently selected search criteria.
            q = selected.casefold()
            key = self._current_filter_key()
            matches = [e["item"] for e in getattr(self, "_item_index", []) if q and q in e[key]]
            if len(matches) == 1:
                item = matches[0]
            else:
                messagebox.showwarning(tr("msg.choose_equipment_title"), tr("msg.choose_equipment_msg"), parent=self)
                return
        try:
            qty = int(float(self.item_qty_var.get().replace(",", ".")))
            if qty <= 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning(tr("msg.invalid_qty_title"), tr("msg.invalid_qty_msg"), parent=self)
            return
        already = sum(x["quantity"] for x in self.current_receipt_items if x["inventory_row"] == item.row)
        available = self.available_stock(item) - already
        if qty > available:
            messagebox.showwarning(tr("msg.insufficient_title"), tr("msg.insufficient_msg", qty=qty, available=max(0, available)), parent=self)
            return
        self.current_receipt_items.append({
            "inventory_row": item.row, "poste": item.poste, "brand": item.brand, "family": item.family,
            "category": item.category, "type": item.item_type, "description": item.description,
            "location": item.location, "state": item.state, "stock_at_dispatch": self.available_stock(item),
            "quantity": qty, "observation": self.item_note_var.get().strip()
        })
        self.item_qty_var.set("1")
        self.item_note_var.set("")
        self.refresh_dispatch_tree()

    def refresh_dispatch_tree(self):
        self.dispatch_tree.delete(*self.dispatch_tree.get_children())
        per_row: dict[int, int] = {}
        for i, line in enumerate(self.current_receipt_items):
            row = line["inventory_row"]
            per_row[row] = per_row.get(row, 0) + line["quantity"]
            remaining = line["stock_at_dispatch"] - per_row[row]
            self.dispatch_tree.insert("", "end", iid=str(i), values=(
                f"{line['poste']} {line['description']}", line["brand"], f"{line['category']} / {line['type']}",
                line["location"], line["stock_at_dispatch"], line["quantity"], remaining, line["observation"]
            ))

    def remove_dispatch_line(self):
        sel = self.dispatch_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        self.current_receipt_items.pop(idx)
        self.refresh_dispatch_tree()

    def clear_dispatch(self):
        if self.current_receipt_items and not messagebox.askyesno(tr("msg.clear_receipt_title"), tr("msg.clear_receipt_msg"), parent=self):
            return
        self.current_receipt_items.clear()
        self.refresh_dispatch_tree()

    def _set_today(self, var: tk.StringVar) -> None:
        var.set(date.today().strftime("%d/%m/%Y"))

    def _open_calendar(self, var: tk.StringVar) -> None:
        try:
            initial = datetime.strptime(var.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            initial = date.today()
        popup = CalendarPopup(self, initial_date=initial)
        self.wait_window(popup)
        if popup._selected:
            var.set(popup._selected.strftime("%d/%m/%Y"))

    def _next_receipt_number(self) -> str:
        year = date.today().year
        nums = []
        for rec in getattr(self, "history", []):
            m = re.search(r"(\d+)$", rec.get("number", ""))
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
            messagebox.showwarning(tr("msg.receipt_empty_title"), tr("msg.receipt_empty_msg"), parent=self)
            return None
        meta = {k: v.get().strip() for k, v in self.dispatch_vars.items()}
        required = [k for k in ("number", "date", "event", "requester", "destination", "manager") if k in self.dispatch_vars]
        missing = [tr("field." + k) for k in required if not meta.get(k, "").strip()]
        if missing:
            messagebox.showwarning(tr("msg.missing_info_title"), tr("msg.missing_info_msg", fields=", ".join(missing)), parent=self)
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
                messagebox.showerror(tr("msg.stock_changed_title"), tr("msg.stock_changed_msg", desc=desc, requested=requested, available=self.available_stock(item) if item else 0), parent=self)
                return None
        return meta, self._current_template()

    def _dispatch_base_name(self, meta: dict) -> str:
        """Default file name for a dispatch document, built from its number and event."""
        return safe_filename((meta.get("number", "") + "_" + meta.get("event", "")).strip("_")) or "bon_de_sortie"

    def _store_export_copy(self, source: str, base_name: str) -> str:
        """Copy an exported document into the application data folder.

        Returns the stored path, which is recorded on the dispatch so other pages
        (e.g. the dispatch history) can open the file from the data folder.
        """
        app_data_setup()
        dest = EXPORTS_DIR / f"{safe_filename(base_name)}{Path(source).suffix}"
        shutil.copy2(source, dest)
        return str(dest)

    def _register_dispatch(self, meta: dict, template: dict, pdf_path: str | None = None, xlsx_path: str | None = None, xlsx_backup: str | None = None) -> dict:
        """Record the dispatch in the local history.

        Excel and PDF exports of the same receipt (same number and date) share a
        single history entry so exporting one format after the other keeps the
        record complete instead of duplicating it.
        """
        record_id = safe_filename(f"{meta.get('number', '')}_{meta.get('date', '')}") or datetime.now().strftime("%Y%m%d%H%M%S")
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
        save_history(self.history)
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
            self.status_var.set(tr("status.dispatch_saved", number=meta.get("number", "")))
            messagebox.showinfo(tr("msg.dispatch_saved_title"), tr("msg.dispatch_saved_msg", number=meta.get("number", "")), parent=self)
        except Exception as e:
            messagebox.showerror(tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}", parent=self)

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
        path = filedialog.asksaveasfilename(
            title=tr("msg.save_excel_title"),
            initialfile=f"{base}.xlsx",
            defaultextension=".xlsx",
            filetypes=[(tr("label.excel_file"), "*.xlsx")],
        )
        if not path:
            return
        try:
            render_dispatch_excel(path, template, meta, self.current_receipt_items)
            backup = self._store_export_copy(path, base)
            self._register_dispatch(meta, template, xlsx_path=str(path), xlsx_backup=backup)
            self.refresh_all()
            self.status_var.set(tr("status.excel_saved", path=path))
            messagebox.showinfo(tr("msg.excel_saved_title"), tr("msg.excel_saved_msg", path=path, backup=backup), parent=self)
        except Exception as e:
            messagebox.showerror(tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}", parent=self)

    def export_dispatch_pdf(self) -> None:
        """Save the current dispatch as a formatted, printable PDF receipt."""
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        path = filedialog.asksaveasfilename(
            title=tr("msg.save_pdf_title"),
            initialfile=f"{self._dispatch_base_name(meta)}.pdf",
            defaultextension=".pdf",
            filetypes=[(tr("label.pdf_file"), "*.pdf")],
        )
        if not path:
            return
        try:
            render_dispatch_pdf(path, template, meta, self.current_receipt_items)
            self._register_dispatch(meta, template, pdf_path=str(path))
            self.refresh_all()
            self.status_var.set(tr("status.pdf_saved", path=path))
            messagebox.showinfo(tr("msg.pdf_saved_title"), tr("msg.pdf_saved_msg", path=path), parent=self)
        except Exception as e:
            messagebox.showerror(tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}", parent=self)

    def print_dispatch_pdf(self) -> None:
        """Generate the receipt PDF and hand it to the system print dialog."""
        collected = self._collect_receipt()
        if not collected:
            return
        meta, template = collected
        print_dir = DATA_DIR / "Printouts"
        try:
            print_dir.mkdir(parents=True, exist_ok=True)
            path = print_dir / f"{self._dispatch_base_name(meta)}.pdf"
            render_dispatch_pdf(str(path), template, meta, self.current_receipt_items)
            self._register_dispatch(meta, template, pdf_path=str(path))
            self.refresh_all()
        except Exception as e:
            messagebox.showerror(tr("msg.receipt_failed_title"), f"{e}\n\n{traceback.format_exc()}", parent=self)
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
            messagebox.showwarning(tr("msg.file_not_found_title"), tr("msg.file_not_found_msg"), parent=self)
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
            self.status_var.set(tr("status.print_sent", path=path))
        except Exception as e:
            messagebox.showerror(tr("msg.print_failed_title"), str(e), parent=self)


    def refresh_history(self):
        if not hasattr(self, "history_tree"):
            return
        self.history_tree.delete(*self.history_tree.get_children())
        for rec in reversed(self.history):
            self.history_tree.insert("", "end", iid=rec["id"], values=(rec.get("number", ""), rec.get("date", ""), rec.get("event", ""), rec.get("destination", ""), rec.get("requester", ""), rec.get("status", ""), len(rec.get("items", [])), rec.get("pdf_path", "")))

    def _selected_history_record(self) -> dict | None:
        sel = self.history_tree.selection()
        if not sel:
            messagebox.showinfo(tr("msg.select_dispatch_title"), tr("msg.select_dispatch_msg"), parent=self)
            return None
        rid = sel[0]
        return next((x for x in self.history if x.get("id") == rid), None)

    def set_dispatch_status(self, status: str):
        rec = self._selected_history_record()
        if not rec:
            return
        rec["status"] = status
        rec["updated_at"] = datetime.now().isoformat(timespec="seconds")
        save_history(self.history)
        self.refresh_all()
        self.status_var.set(tr("status.dispatch_marked", number=rec.get('number'), status=status))

    def open_selected_receipt(self):
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("pdf_path", "")
        if not path or not Path(path).exists():
            messagebox.showwarning(tr("msg.file_not_found_title"), tr("msg.file_not_found_msg"), parent=self)
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                os.system(f'open "{path}"')
            else:
                os.system(f'xdg-open "{path}"')
        except Exception as e:
            messagebox.showerror(tr("msg.cannot_open_pdf_title"), str(e), parent=self)

    def print_selected_receipt(self):
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("pdf_path", "")
        if not path:
            messagebox.showwarning(tr("msg.no_pdf_title"), tr("msg.no_pdf_msg"), parent=self)
            return
        self._print_file(path)

    def open_selected_excel(self):
        """Open the saved Excel export, preferring the copy stored in the data folder."""
        rec = self._selected_history_record()
        if not rec:
            return
        path = rec.get("xlsx_backup") or rec.get("xlsx_path") or ""
        if not path or not Path(path).exists():
            messagebox.showwarning(tr("msg.no_excel_title"), tr("msg.no_excel_msg"), parent=self)
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)
            elif sys.platform == "darwin":
                os.system(f'open "{path}"')
            else:
                os.system(f'xdg-open "{path}"')
        except Exception as e:
            messagebox.showerror(tr("msg.cannot_open_title"), str(e), parent=self)

    def refresh_dashboard(self):
        if not hasattr(self, "stat_vars"):
            return
        a_count = len(self.inv_a.get_items()) if self.inv_a else 0
        active = sum(safe_int(line.get("quantity")) for rec in self.history if rec.get("status", "En cours") == "En cours" for line in rec.get("items", []))
        self.stat_vars["a"].set(str(a_count) if self.inv_a else "—")
        self.stat_vars["active"].set(str(active))
        self.stat_vars["receipts"].set(str(len(self.history)))

    def _on_language_change(self, event=None):
        """Switch the UI language, persist the choice and reload every page."""
        code = code_for_display_name(self.lang_var.get())
        if code == get_language():
            return
        set_language(code)
        update_config(language=code)
        # Rebuild on the next event-loop cycle so the combobox finishes handling its
        # own selection event before it (and its parent page) are destroyed.
        self.after(10, self._finish_language_change)

    def _finish_language_change(self):
        self._reload_ui()
        self.status_var.set(tr("status.lang_changed", lang=tr("lang.name")))

    def _reload_ui(self):
        """Rebuild all widgets in the new language and restore the current data."""
        for widget in self.winfo_children():
            widget.destroy()
        self.inventory_view = {}
        self._build_ui()
        self._update_path_labels()
        self.refresh_all()
        self.refresh_dispatch_tree()
        self._update_dirty_state()


def main():
    # Create the required folders (project "data" folder, app data and backups) on launch.
    app_data_setup()
    if openpyxl is None or SimpleDocTemplate is None:
        root = tk.Tk()
        root.withdraw()
        missing = []
        if openpyxl is None:
            missing.append("openpyxl")
        if SimpleDocTemplate is None:
            missing.append("reportlab")
        messagebox.showerror(tr("msg.missing_packages_title"), tr("msg.missing_packages_msg", packages=" ".join(missing)))
        return
    app = TLSInventoryApp()
    app.mainloop()


if __name__ == "__main__":
    main()
