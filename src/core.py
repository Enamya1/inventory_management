# -*- coding: utf-8 -*-
"""Core business logic for the TLS Inventory Manager.

This module is deliberately UI-agnostic: it holds configuration, the
internationalisation layer, Excel inventory access, dispatch template storage
and the Excel/PDF document renderers. The PySide6 user interface lives in
:mod:`ui` and only calls into these helpers.
"""
from __future__ import annotations

import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
except ImportError:
    SimpleDocTemplate = None

APP_NAME = "TLS Inventory Manager"
APP_VERSION = "0.0.1"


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
