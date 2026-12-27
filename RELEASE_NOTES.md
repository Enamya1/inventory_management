# TLS Inventory Manager — v1.0.0

**Release date:** 2026-12-27

The first public release of the **TLS Inventory Manager** — a Windows desktop
application for managing TLS equipment inventory and producing dispatch receipts
(bons de sortie) in **French, English and Arabic**.

---

## Highlights

- **Inventory management** — import an Excel workbook, then add, edit, search,
  filter and delete equipment; every save creates a timestamped backup first.
- **Dispatch receipts** — build reusable document templates and generate Excel
  and PDF receipts from live inventory data.
- **Three shipped templates** — ready-made French, English and Arabic base
  templates.
- **Smart equipment search** — a unified search box with a criteria selector
  (marque, category type, placement) and partial-match suggestions.
- **Save / Excel / PDF / Print** — four actions on every dispatch, with a backup
  copy of each export kept in the data folder.
- **Multilingual UI** — English, French and Arabic, switchable at runtime.
- **No Python required** — the installer bundles the full Python runtime.

---

## Download & install

1. Download **`TLSInventoryManager_Setup.exe`** from the **Assets** section below.
2. Double-click it and follow the wizard — per-user install, no administrator
   rights required.
3. On first launch, select your Excel inventory workbook; the app copies it into
   its own local `data` folder.

Permanent link:
<https://github.com/Enamya1/inventory_management/releases/latest>

---

## Requirements

- Windows 10 / 11 (64-bit)
- ~500 MB free disk space
- Microsoft Excel (or a compatible spreadsheet editor) if you want to open the
  generated workbooks

---

## Notes

- **Inventory workbook.** The installer does not include an inventory workbook.
  On first launch, select your own Excel file; the application copies it into its
  local `data` folder and applies all subsequent edits to that working copy.

- **Data storage.** The application operates entirely on local files. The working
  copy of the workbook is stored in the application's `data` folder, while the
  dispatch history and timestamped backups are stored in
  `%APPDATA%\TLSInventoryManager`.

- **Distribution.** This installer is published as a Release asset rather than
  committed to the source tree, because it exceeds GitHub's 100 MB per-file limit.

---

## Assets

| Asset | Size | Description |
| --- | --- | --- |
| `TLSInventoryManager_Setup.exe` | ~103 MB | Windows installer (bundles the Python runtime and all dependencies) |

---

## Documentation

- Repository README: <https://github.com/Enamya1/inventory_management#readme>
- End-user manual: `docs/USER_GUIDE.txt` in the repository.

**Full Changelog:** <https://github.com/Enamya1/inventory_management/commits/main>
