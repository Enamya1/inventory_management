# -*- coding: utf-8 -*-
"""Sync the inventory item locations in ``src/map_data.json`` from the Excel workbook.

The 3D map (``render.html``) reads its layout from ``map_data.json``. This
script keeps that file's *items* aligned with the source spreadsheet, so that
every item sits on the shelf that matches its ``EMPLACEMENT`` value.

Design contract
---------------
* **Shelf geometry belongs to you.** Position / size / rotation / colour /
  name of the shelves are never touched. Only ``recordCount`` is refreshed and
  ``levels`` may be *extended* when a shelf needs more room for its items.
* **Items are placed by slot** (``level`` + ``slot``), not by absolute world
  coordinates, so they automatically follow their shelf whenever you move or
  rebuild it.  ``x`` / ``y`` / ``z`` are written as ``null``.
* **Idempotent.** When nothing changed the file is left untouched; run it as
  often as you like.

Usage
-----
    python src/build_map_locations.py
    python src/build_map_locations.py --dry-run
    python src/build_map_locations.py --excel "path/to/book.xlsx" --map "src/map_data.json"
"""
from __future__ import annotations

import argparse
import copy
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

# --- Workbook contract (mirrors core.WorkbookInventory) --------------------
SHEET_NAME = "Feuil1"
FIRST_DATA_ROW = 4

# --- Layout defaults -------------------------------------------------------
UNKNOWN_LOCATION = "EMPLACEMENT NON RENSEIGNÉ"
DEFAULT_SLOTS = 4
DEFAULT_SIZE = 0.4
DEFAULT_COLOR = "#b4b4ba"
PLACEHOLDER_COLOR = "#f59e0b"
PLACEHOLDER_W, PLACEHOLDER_H, PLACEHOLDER_D = 2.4, 2.0, 1.2


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def cell_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def safe_int(value: Any, default: int = 0) -> int:
    if value is None or value == "":
        return default
    try:
        return int(float(str(value).replace(",", ".")))
    except (TypeError, ValueError):
        return default


def num(value: Any, default: float) -> float:
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def normalize_location(text: Any) -> str:
    """Normalise an ``EMPLACEMENT`` value to a shelf location label."""
    label = cell_text(text)
    return label if label else UNKNOWN_LOCATION


def new_qty_value(raw: Any) -> Any:
    """Return ``NOUVELLE QTE`` in a JSON-friendly form (int/text/None)."""
    text = cell_text(raw)
    if text == "":
        return None
    if isinstance(raw, bool):
        return text
    if isinstance(raw, (int, float)):
        return int(raw) if float(raw).is_integer() else float(raw)
    return text


# ---------------------------------------------------------------------------
# Excel loading
# ---------------------------------------------------------------------------
def read_records(excel_path: Path) -> list[dict[str, Any]]:
    """Return the inventory rows of ``Feuil1`` (blank rows skipped)."""
    if openpyxl is None:
        raise RuntimeError("openpyxl is required. Install it with: pip install openpyxl")
    if not excel_path.exists():
        raise FileNotFoundError(excel_path)

    wb = openpyxl.load_workbook(excel_path, data_only=False)
    if SHEET_NAME not in wb.sheetnames:
        raise ValueError(f"{excel_path.name} has no '{SHEET_NAME}' worksheet.")
    ws = wb[SHEET_NAME]

    records: list[dict[str, Any]] = []
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        poste, brand, family, category, item_type, desc, stock, location, new_qty, state = (
            ws.cell(r, c).value for c in range(1, 11)
        )
        # Ignore pre-allocated blank rows even when they carry a Poste sequence number.
        if not any(cell_text(v) for v in (brand, family, category, item_type, desc, location, state)):
            continue
        records.append({
            "row": r,
            "poste": cell_text(poste),
            "brand": cell_text(brand),
            "family": cell_text(family),
            "category": cell_text(category),
            "type": cell_text(item_type),
            "description": cell_text(desc),
            "stock": safe_int(stock),
            "location": normalize_location(location),
            "new_qty": new_qty_value(new_qty),
            "state": cell_text(state),
        })
    return records


# ---------------------------------------------------------------------------
# Shelf helpers
# ---------------------------------------------------------------------------
def shelf_slots(shelf: dict[str, Any], level: int) -> int:
    """Slots of ``level`` (1-based), extending ``levels`` when it is missing."""
    levels = shelf.setdefault("levels", [])
    while len(levels) < level:
        slots = safe_int(levels[0].get("slots"), DEFAULT_SLOTS) if levels else DEFAULT_SLOTS
        levels.append({"name": f"Level {len(levels) + 1}", "slots": slots or DEFAULT_SLOTS})
    return safe_int(levels[level - 1].get("slots"), DEFAULT_SLOTS) or DEFAULT_SLOTS


def place_index(shelf: dict[str, Any], idx: int) -> tuple[int, int]:
    """Return ``(level, slot)`` for the ``idx``-th item (0-based) on a shelf."""
    remaining, level = idx, 1
    while True:
        slots = shelf_slots(shelf, level)
        if remaining < slots:
            return level, remaining
        remaining -= slots
        level += 1


def next_shelf_id(shelves: list[dict[str, Any]]) -> str:
    top = 0
    for sh in shelves:
        sid = str(sh.get("id") or "")
        if sid.startswith("s-") and sid[2:].isdigit():
            top = max(top, int(sid[2:]))
    return f"s-{top + 1:03d}"


def next_item_id(items: list[dict[str, Any]]) -> str:
    top = 0
    for it in items:
        iid = str(it.get("id") or "")
        if iid.startswith("i-") and iid[2:].isdigit():
            top = max(top, int(iid[2:]))
    return f"i-{top + 1:04d}"


def make_placeholder_shelf(shelves: list[dict[str, Any]], label: str) -> dict[str, Any]:
    """Create a shelf for a location that has no geometry yet."""
    z = 0.0
    if shelves:
        z = max(num(sh.get("z"), 0.0) + num(sh.get("d"), PLACEHOLDER_D) for sh in shelves) + 1.5
    shelf = {
        "id": next_shelf_id(shelves),
        "name": label,
        "x": 0.0,
        "y": 0,
        "z": round(z, 2),
        "w": PLACEHOLDER_W,
        "h": PLACEHOLDER_H,
        "d": PLACEHOLDER_D,
        "rotation": 0,
        "color": PLACEHOLDER_COLOR,
        "levels": [{"name": "Level 1", "slots": DEFAULT_SLOTS}],
        "locationCode": label,
        "recordCount": 0,
        "isVirtualLayout": True,
    }
    shelves.append(shelf)
    return shelf


# ---------------------------------------------------------------------------
# Item builder
# ---------------------------------------------------------------------------
def build_item(rec: dict[str, Any], shelf: dict[str, Any], level: int, slot: int,
               existing: dict[str, Any] | None, item_id: str,
               group_by_family: dict[str, str], group_color: dict[str, str]) -> dict[str, Any]:
    """Build one item entry, preserving the user's per-item tweaks when matched."""
    old = existing or {}

    family = rec["family"]
    group_id = group_by_family.get(family.upper())
    if group_id is None and existing is not None:
        group_id = old.get("groupId")

    color = old.get("color")
    if not color:
        color = group_color.get(group_id) or DEFAULT_COLOR

    name = rec["description"] or f"Inventory record {rec['poste']}".strip()

    return {
        "id": item_id,
        "name": name,
        "sku": rec["poste"],
        "groupId": group_id,
        "x": None,
        "y": None,
        "z": None,
        "w": num(old.get("w"), DEFAULT_SIZE),
        "h": num(old.get("h"), DEFAULT_SIZE),
        "d": num(old.get("d"), DEFAULT_SIZE),
        "rotation": num(old.get("rotation"), 0),
        "color": color,
        "qty": rec["stock"],
        "shelfId": shelf["id"],
        "level": level,
        "slot": slot,
        "locationCode": shelf.get("locationCode") or shelf.get("name"),
        "brand": rec["brand"],
        "family": family,
        "category": rec["category"],
        "type": rec["type"],
        "newQty": rec["new_qty"],
        "condition": rec["state"],
        "sourceRow": rec["row"],
    }


# ---------------------------------------------------------------------------
# Document assembly
# ---------------------------------------------------------------------------
def build_document(old: dict[str, Any], records: list[dict[str, Any]],
                   excel_path: Path) -> tuple[dict[str, Any], dict[str, int]]:
    """Return the updated document plus a change summary."""
    doc = copy.deepcopy(old)
    shelves: list[dict[str, Any]] = doc.setdefault("shelves", [])
    groups: list[dict[str, Any]] = doc.get("groups", []) or []
    old_items: list[dict[str, Any]] = doc.get("items", []) or []

    # Shelf lookup by normalised location label.
    shelf_by_location: dict[str, dict[str, Any]] = {}
    for sh in shelves:
        label = normalize_location(sh.get("locationCode") or sh.get("name"))
        shelf_by_location.setdefault(label, sh)

    # Group lookup (family -> group id) and per-group colour.
    group_by_family: dict[str, str] = {}
    group_color: dict[str, str] = {}
    for g in groups:
        gid = g.get("id")
        if not gid:
            continue
        group_by_family[cell_text(g.get("name")).upper()] = gid
        if g.get("color"):
            group_color[gid] = g["color"]

    # Item lookup for matching (sku == Poste, unique).
    by_sku: dict[str, dict[str, Any]] = {}
    by_row: dict[int, dict[str, Any]] = {}
    for it in old_items:
        sku = it.get("sku")
        if sku is not None and sku != "":
            by_sku.setdefault(str(sku), it)
        if it.get("sourceRow") is not None:
            by_row.setdefault(it["sourceRow"], it)

    max_id = max((int(str(it["id"])[2:]) for it in old_items
                  if str(it.get("id", "")).startswith("i-") and str(it["id"])[2:].isdigit()),
                 default=0)

    counters: dict[str, int] = {}
    new_items: list[dict[str, Any]] = []
    added = 0

    for rec in records:
        label = rec["location"]
        shelf = shelf_by_location.get(label)
        if shelf is None:
            shelf = make_placeholder_shelf(shelves, label)
            shelf_by_location[label] = shelf

        sid = shelf["id"]
        idx = counters.get(sid, 0)
        counters[sid] = idx + 1
        level, slot = place_index(shelf, idx)

        existing = by_sku.get(rec["poste"]) or by_row.get(rec["row"])
        if existing is not None and existing.get("id"):
            item_id = existing["id"]
        else:
            max_id += 1
            item_id = f"i-{max_id:04d}"
            added += 1

        new_items.append(build_item(rec, shelf, level, slot, existing, item_id,
                                    group_by_family, group_color))

    # Stale items (present in the map but no longer in the workbook).
    live_skus = {rec["poste"] for rec in records}
    removed = sum(1 for it in old_items if str(it.get("sku") or "") not in live_skus)

    doc["items"] = new_items
    for sh in shelves:
        sh["recordCount"] = counters.get(sh["id"], 0)

    meta = doc.setdefault("meta", {})
    meta["sourceFile"] = excel_path.name
    meta["sourceSheet"] = SHEET_NAME
    meta["sourceRecordCount"] = len(records)

    reassigned = sum(
        1 for it in new_items
        if (by_sku.get(str(it["sku"])) or {}).get("shelfId") not in (None, it["shelfId"])
    )
    summary = {
        "records": len(records),
        "items": len(new_items),
        "added": added,
        "removed": removed,
        "reassigned": reassigned,
        "shelves": len(shelves),
    }
    return doc, summary


# ---------------------------------------------------------------------------
# Change detection / IO
# ---------------------------------------------------------------------------
def comparable(doc: dict[str, Any]) -> str:
    clone = copy.deepcopy(doc)
    meta = clone.get("meta")
    if isinstance(meta, dict):
        meta.pop("savedAt", None)
    return json.dumps(clone, ensure_ascii=False, sort_keys=True)


def configured_workbook(root: Path) -> Path:
    """Workbook path from ``data/config.json`` (working_paths -> original_paths)."""
    default = root / "data" / "Inventaire General TECHNIQUE TLS.xlsx"
    cfg = root / "data" / "config.json"
    candidates: list[Path] = []
    if cfg.exists():
        try:
            data = json.loads(cfg.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            data = {}
        for section in ("working_paths", "original_paths"):
            value = (data.get(section) or {}).get("A")
            if value:
                candidates.append(Path(value))
    candidates.append(default)
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return candidates[0]


def parse_args(argv: list[str]) -> argparse.Namespace:
    root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description="Sync item locations in map_data.json from the Excel workbook.")
    parser.add_argument("--excel", type=Path, default=None,
                        help="Inventory workbook (.xlsx). Defaults to data/config.json -> working_paths.A.")
    parser.add_argument("--map", type=Path, default=root / "src" / "map_data.json",
                        help="Target map_data.json. Defaults to src/map_data.json.")
    parser.add_argument("--dry-run", action="store_true",
                        help="Report what would change without writing the file.")
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(sys.argv[1:] if argv is None else argv)
    root = Path(__file__).resolve().parent.parent

    excel_path = args.excel or configured_workbook(root)
    map_path: Path = args.map

    print(f"Workbook : {excel_path}")
    print(f"Map file : {map_path}")

    try:
        old = json.loads(map_path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        print(f"error: map file not found: {map_path}", file=sys.stderr)
        return 2
    except json.JSONDecodeError as exc:
        print(f"error: {map_path} is not valid JSON: {exc}", file=sys.stderr)
        return 2

    records = read_records(excel_path)
    new_doc, summary = build_document(old, records, excel_path)

    print(f"Records  : {summary['records']} from '{SHEET_NAME}'")
    print(f"Items    : {summary['items']} "
          f"(+{summary['added']} added, -{summary['removed']} removed, "
          f"{summary['reassigned']} reassigned)")
    print(f"Shelves  : {summary['shelves']}")

    if comparable(old) == comparable(new_doc):
        print("Result   : already up to date — nothing written.")
        return 0

    if args.dry_run:
        print("Result   : changes detected (dry run — file not written).")
        return 0

    new_doc.setdefault("meta", {})["savedAt"] = (
        datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    )
    map_path.write_text(json.dumps(new_doc, ensure_ascii=False, indent=2) + "\n",
                        encoding="utf-8")
    print("Result   : map_data.json updated.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
