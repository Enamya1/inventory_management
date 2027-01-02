# TLS Inventory Manager

A Windows desktop application for managing TLS equipment inventory and producing
dispatch receipts (bons de sortie) in **French, English and Arabic**.

Built with Python and **PySide6 (Qt)**, shipped as a self-contained installer that
needs no Python installation on the target PC.

[![Platform](https://img.shields.io/badge/platform-Windows-0078D6?logo=windows&logoColor=white)](#)
[![Python](https://img.shields.io/badge/python-3.11%2B-3776AB?logo=python&logoColor=white)](#)
[![License](https://img.shields.io/badge/license-proprietary-lightgrey)](#)

---

## Download & Install

1. Open the **[latest release](https://github.com/Enamya1/inventory_management/releases/latest)**.
2. Under **Assets**, download **`TLSInventoryManager_Setup.exe`**.
3. Double-click it and follow the wizard. No Python or other software is required.
4. On first launch, select your Excel inventory workbook — the app copies it into
   its own local `data` folder and works on that copy.

> The setup file is distributed through **GitHub Releases** rather than committed
> to the source tree, because it exceeds GitHub's 100 MB per-file limit.

---

## Features

The window is built around a persistent **left navigation rail** with six pages,
each carrying its own accent colour:

| Page | Purpose |
| --- | --- |
| **Dashboard** | Workbook overview, headline figures and the interactive 3D inventory map. |
| **Inventory Excel** | The equipment table (import / edit / search / save). |
| **New Dispatch Receipt** | Build and export a dispatch document (bon de sortie). |
| **Dispatch Templates** | Create and edit reusable document templates. |
| **Dispatch History** | Every saved dispatch, with its returned / cancelled status. |
| **Charts** | Graphical breakdowns of the inventory with image export. |

Two map tools sit at the foot of the rail, next to the version label:
**Map Builder** and **Upload Map**.

**Dashboard & 3D inventory map**

- The Dashboard shows the workbook status, headline figures (items, active
  dispatches, receipts, categories, units) and an inspector with the current
  workbook context.
- Its centrepiece is an **interactive 3D warehouse map**, rendered by a three.js
  view (`render.html`) hosted in a Qt WebEngine panel. Locations are coloured by
  their reservation state and can be orbited and zoomed.
- **Full screen** shows the map on its own; press `Esc` (or the **Exit** button)
  to return.
- The map layout is read from `src/map_data.json`.

**Inventory**

- Import an Excel workbook (sheet `Feuil1`); the app copies it into its local
  `data` folder and applies every edit to that working copy.
- Add, edit, search, filter and clear/delete equipment rows.
- "Save to original file" (or `Ctrl+S`) writes the working copy back to the
  original location, creating a timestamped backup first.
- `data/config.json` remembers the selected workbook so it reloads automatically
  on the next launch.

**Map tools**

- **Map Builder** (rail footer) opens the bundled standalone **3D map maker**
  (`3d_map_maker.html`) in your default web browser so you can build or adjust a
  warehouse layout.
- **Upload Map** (rail footer) lets you pick a `.json` map file. The file is
  validated before it replaces the app's map data (`map_data.json`), and the 3D
  map reloads immediately. Clear messages are shown for unreadable files, invalid
  JSON, or JSON that is not an object/array.

**Dispatch receipts**

- Build your own document templates (title/subtitle, header & footer lines,
  signature cells, metadata fields and table columns) in the *Dispatch Templates*
  page. Templates are stored as a paired `.json` + `.txt` file.
- Three base templates ship with the app (🇫🇷 French, 🇬🇧 English, 🇸🇦 Arabic); the
  **FR / EN / AR** buttons start a new template from the matching base.
- Prepare a receipt from live inventory data; the *Add Equipment* box offers a
  unified search field with a criteria selector (**marque, category type,
  placement**) and partial-match suggestions.
- Four actions on the *New Dispatch Receipt* tab:
  | Action | Result |
  | --- | --- |
  | **Save dispatch** | Records the receipt locally (visible in Dispatch History). |
  | **Save as Excel (.xlsx)** | Structured tabular export + a copy kept in `data/dispatch_exports`. |
  | **Generate PDF (.pdf)** | Formatted, printable receipt (Unicode fonts for Arabic). |
  | **Print PDF** | Generates the PDF and opens the system print dialog. |
- Keep dispatch history locally; active dispatches reduce available stock.
- Mark a dispatch **Returned** or **Cancelled** to release its quantities.

**Charts**

- Graphical breakdowns of the inventory, drawn with Matplotlib.
- Filter by brand and by category, and sort ascending/descending.
- Export the pie, bar and multi-series charts to image files.

**General**

- Dependency-free internationalisation (English / French / Arabic) driven by
  `resources/translations.json`.
- A confirmation warning is shown before every change to the working copy and
  before writing back to the original.

---

## Run from source

Requires Python 3.11 or newer on Windows.

```powershell
py -m pip install -r requirements.txt
py src\tls_inventory_manager.py
```

---

## Build the Windows installer

Requires the [Inno Setup 6](https://jrsoftware.org/isdl.php) compiler in addition
to the Python dependencies.

**One command** (builds the payload and the setup):

```powershell
powershell -ExecutionPolicy Bypass -File .\packaging\build_installer.ps1
```

**Or run the two steps manually:**

```powershell
py -m PyInstaller --noconfirm --clean packaging\TLSInventoryManager.spec
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" packaging\TLSInventoryManager.iss
```

**Result:**

```
dist\TLSInventoryManager\TLSInventoryManager.exe   # application payload
installer\TLSInventoryManager_Setup.exe            # share this single file
```

The wizard installs per user (no administrator rights required), lets the user
choose the destination folder, and copies the payload next to the executable. The
Excel workbook is **not** bundled — the user selects it on first launch.

---

## Publishing a release (installation link)

1. Push the code to `main`.
2. On GitHub: **Releases → Draft a new release**.
3. **Choose a tag** → e.g. `v0.0.1` → *Create new tag*.
4. Title: `TLS Inventory Manager v0.0.1`.
5. Drag `installer\TLSInventoryManager_Setup.exe` into **Attach binaries**.
6. **Publish release** — the permanent link is then
   `https://github.com/Enamya1/inventory_management/releases/latest`.

With the [GitHub CLI](https://cli.github.com/):

```powershell
git tag v0.0.1
git push origin v0.0.1
gh release create v0.0.1 "installer\TLSInventoryManager_Setup.exe" --title "TLS Inventory Manager v0.0.1"
```

---

## Project structure

```
sono_inv_managment/
├── src/
│   ├── tls_inventory_manager.py      # entry point (thin launcher)
│   ├── core.py                       # business logic (Excel, templates, PDF/i18n)
│   ├── ui.py                         # PySide6 user interface
│   ├── map_view.py                   # 3D map widget (hosts render.html)
│   ├── render.html                   # three.js 3D inventory map renderer
│   ├── 3d_map_maker.html             # standalone 3D map maker (Map Builder)
│   └── map_data.json                 # default warehouse layout
├── resources/
│   ├── translations.json             # UI text (en / fr / ar)
│   ├── product-management.ico        # application icon
│   └── product-management.png        # header logo
├── packaging/
│   ├── TLSInventoryManager.spec      # PyInstaller build spec
│   ├── TLSInventoryManager.iss       # Inno Setup installer script
│   └── build_installer.ps1           # one-command build
├── docs/
│   └── USER_GUIDE.txt                # full end-user manual
├── requirements.txt
├── .gitignore
└── README.md
```

Generated at build/run time and **not** committed: `build/`, `dist/`,
`installer/`, `data/`.

---

## Where your data is stored

| Path | Contents |
| --- | --- |
| `data/` (next to the application) | Working copy of the workbook, `config.json`, `dispatch_templates/`, `dispatch_exports/` |
| `%APPDATA%\TLSInventoryManager\dispatch_history.json` | Dispatch history |
| `%APPDATA%\TLSInventoryManager\Backups\` | Timestamped backups of the original workbook |

Set the `TLS_WORK_DIR` environment variable to override the `data` folder
location. When you move to another PC, copy both the `data` folder and the
`%APPDATA%\TLSInventoryManager` folder.

---

## Documentation

- **[docs/USER_GUIDE.txt](docs/USER_GUIDE.txt)** — full end-user manual.
- Close the workbook in Microsoft Excel before saving it from this application.

---

## Testing checklist

- Add, edit, search and delete an item in the inventory tab; confirm a backup is
  created before each save.
- Create or edit a dispatch template and confirm it is saved in `data/dispatch_templates`.
- Create a small test dispatch and confirm **both** the Excel file and the PDF are
  written with data matching the selected template.
- Click **Save dispatch** and confirm the receipt appears in the Dispatch History page.
- Export to Excel and confirm a copy is created in `data/dispatch_exports` and can
  be reopened from the History page (**Open Excel**).
- Confirm stock is reduced while the dispatch is *En cours* and released when marked *Returned*.
- Confirm the Dashboard's 3D map renders and that **Full screen** / `Esc` work.
- Click **Map Builder** and confirm `3d_map_maker.html` opens in your browser.
- Click **Upload Map**, pick a `.json` map file, and confirm the map reloads; then
  try an invalid file and confirm the error message appears.
- Test installation on a separate Windows computer.

---

## Limitations

- The workbook (sheet `Feuil1`) is the single equipment source for dispatch documents.
- Return tracking is whole-receipt status (Returned / Cancelled), not partial returns.
- For multiple PCs sharing one inventory at the same time, use a shared
  database/server instead of copying local Excel files and JSON history.
