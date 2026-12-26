TLS INVENTORY MANAGER
=====================

FILES
-----
tls_inventory_manager.py    Main Windows desktop application
translations.json           UI text for English / French / Arabic
requirements.txt            Python packages needed for development/building
TLSInventoryManager.spec    PyInstaller build spec
TLSInventoryManager.iss     Inno Setup script for the Windows installer
build_installer.ps1         One-command build (payload + setup)
product-management.ico/.png Application icon and logo
README.txt                  This file (developer / packaging guide)
USER_GUIDE.txt              End-user manual

DOWNLOAD AND INSTALL (END USERS)
--------------------------------
1. Open the Releases page of this repository:
      https://github.com/<YOUR-USERNAME>/<YOUR-REPO>/releases/latest
2. Under "Assets", download:  TLSInventoryManager_Setup.exe
3. Double-click it and follow the wizard. Windows only; no Python or other
   software is required.
4. On first launch the app asks you to select your Excel inventory workbook and
   copies it into its own local "data" folder.

The setup file is published as a GitHub Release asset rather than stored in the
source tree, because it is larger than GitHub's 100 MB per-file limit.

FEATURES
--------
- Selecting the Excel inventory workbook copies it into the local "data" folder (next to the app) and all edits are applied to that working copy.
- A config file (data\config.json) remembers the selected path so the app reopens the same workbook next time without reselecting it.
- "Save to original file" button (or Ctrl+S) writes the working copy back to the original location, creating a timestamped backup of the original first.
- Edit the inventory workbook (Feuil1): add, edit, search, filter and clear/delete equipment rows.
- Create timestamped Excel backups before saving inventory changes.
- Build your own dispatch document templates in the "Dispatch Templates" tab (document title/subtitle, header and footer lines, signature cells, metadata fields and table columns). Templates are stored in the data folder as a paired .json configuration file and .txt text file. Three base templates ship with the app (French, English and Arabic); the FR/EN/AR buttons start a new template from the matching base.
- Prepare a dispatch receipt from the inventory data using the template you select. Four actions are offered on the "New Dispatch Receipt" tab:
      * Save dispatch             - records the receipt locally (visible in Dispatch History) without creating a file.
      * Save as Excel (.xlsx)     - writes a structured, tabular Excel file to the location you choose, and also stores a copy in the data folder.
      * Generate PDF (.pdf)       - writes a formatted, printable PDF receipt to the location you choose.
      * Print PDF                 - generates the PDF and sends it to the system print dialog.
  The PDF combines the fixed template sections with the items you pick from the inventory and the values you type in.
- Keep dispatch history locally; active dispatches reduce available stock in the inventory.
- Mark dispatches Returned or Cancelled to release their quantities.
- A warning is shown before every change to the working copy and before writing back to the original.

FIRST RUN (DEVELOPMENT)
-----------------------
1. Install Python 3.11 or newer from https://www.python.org/downloads/windows/.
2. During installation, enable "Add python.exe to PATH".
3. Put the supplied inventory workbook in the same folder as tls_inventory_manager.py (optional; otherwise browse for it in the app).
4. Open Command Prompt in this folder.
5. Run:
      py -m pip install -r requirements.txt
6. Run:
      py tls_inventory_manager.py

IMPORTANT DATA NOTES
--------------------
- The selected workbook is copied into the local "data" folder (d:\tls_dev\sono_inv_managment\data). All editing happens on that copy; the original file remains untouched until you click "Save to original file" (or press Ctrl+S).
- The app remembers the original and working-copy paths in data\config.json, so on the next launch it reloads automatically without asking you to select the file again.
- When you save back to the original, a timestamped backup of the original file is created first.
- Deleting an item clears the row instead of physically shifting rows, protecting formulas that refer to fixed row positions.
- Before saving the edited workbook, the application creates a backup in:
      %APPDATA%\TLSInventoryManager\Backups
- Dispatch history is stored in:
      %APPDATA%\TLSInventoryManager\dispatch_history.json
- Dispatch document templates are stored in:
      data\dispatch_templates\<template>.json   (structure: name, metadata fields, columns)
      data\dispatch_templates\<template>.txt    (PDF text: title, subtitle, headers, footers, signatures)
- A copy of every exported dispatch Excel file is kept in:
      data\dispatch_exports
  The Dispatch History page can open this stored copy (button "Open Excel") so the exported data is reusable from other pages.
- Keep the history JSON file and the generated dispatch documents together with your operational backups. If you move to another PC, copy the TLSInventoryManager folder from %APPDATA% and the data folder.
- The dispatch document is generated from the selected template and the live inventory data. Existing dispatch templates are never overwritten by generating a document.
- Close the Excel workbook in Microsoft Excel before saving it from this application.

BUILD THE APPLICATION PAYLOAD (NO PYTHON REQUIRED ON THE OTHER PC)
------------------------------------------------------------------
1. On the development PC, install dependencies:
      py -m pip install -r requirements.txt
2. Build the one-folder payload with the build spec. TLSInventoryManager.spec
   bundles the Python runtime, every dependency and translations.json:
      py -m PyInstaller --noconfirm --clean TLSInventoryManager.spec
3. The executable is created at:
      dist\TLSInventoryManager\TLSInventoryManager.exe
   The installer does NOT include the Excel workbook. On first launch the app
   asks you to select the Excel file and copies it into its local "data"
   folder; when running the EXE directly, browse for the file on first launch.

OPTIONAL: SINGLE-FILE EXE
-------------------------
      py -m PyInstaller --noconfirm --clean --windowed --onefile --name TLSInventoryManager tls_inventory_manager.py
The result is:
      dist\TLSInventoryManager.exe

CREATE THE STANDALONE SETUP (BUNDLED PYTHON + FOLDER SELECTION)
--------------------------------------------------------------
The installer is defined by TLSInventoryManager.iss and compiled with Inno Setup.
It bundles the whole Python runtime, so the target PC needs nothing else installed.

One-command build (payload + installer):
      powershell -ExecutionPolicy Bypass -File .\build_installer.ps1

Or run the two steps manually:
      py -m PyInstaller --noconfirm --clean TLSInventoryManager.spec
      "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" TLSInventoryManager.iss

The wizard:
- Shows a "Select Destination Location" step (DisableDirPage=no), so the user can
  accept the suggested default (%LOCALAPPDATA%\Programs\TLS Inventory Manager) or
  type/browse any custom folder.
- Installs per user (PrivilegesRequired=lowest), so no administrator rights are needed.
- Copies the application payload next to the EXE (the Excel workbook is NOT
  included; the user selects it on first launch), and creates the required
  folders up-front:
      {app}\data                                  working copy + config.json + dispatch_templates + dispatch_exports
      %APPDATA%\TLSInventoryManager                dispatch history
      %APPDATA%\TLSInventoryManager\Backups        timestamped backups
- Offers to launch the application when setup finishes.

Result:
      installer\TLSInventoryManager_Setup.exe

Share that single setup EXE. End users double-click it, choose a folder, and the
app runs with no Python required; they select their own Excel workbook on first
launch.

PUBLISH A GITHUB RELEASE (INSTALLATION LINK)
--------------------------------------------
The setup EXE is distributed through GitHub Releases (it exceeds the 100 MB
per-file limit for the source tree, so it is NOT committed to the repository).

1. Push the code first (see the repository instructions).
2. On GitHub, open your repository, click "Releases" -> "Draft a new release".
3. "Choose a tag" -> type a version, e.g. v1.0.0 -> "Create new tag".
4. Title: e.g. "TLS Inventory Manager v1.0.0".
5. Drag installer\TLSInventoryManager_Setup.exe into the "Attach binaries" box.
6. Click "Publish release".
7. The permanent installation link is then:
      https://github.com/<YOUR-USERNAME>/<YOUR-REPO>/releases/latest

Command-line equivalent (if the GitHub CLI "gh" is installed):
      git tag v1.0.0
      git push origin v1.0.0
      gh release create v1.0.0 "installer\TLSInventoryManager_Setup.exe" --title "TLS Inventory Manager v1.0.0"

TEST BEFORE SHARING
-------------------
- Test adding, editing, searching and deleting an item in the inventory tab.
- Confirm a backup is created before each save.
- Create or edit a dispatch template and confirm it is saved in data\dispatch_templates.
- Create a small test dispatch and confirm BOTH the Excel file and the PDF are
  written and that the fields and quantities match the selected template.
- Click "Save dispatch" and confirm the receipt appears in the Dispatch History tab.
- Export the dispatch to Excel and confirm a copy is created in data\dispatch_exports
  and can be reopened from the History tab ("Open Excel").
- Confirm stock is reduced while the dispatch is En cours.
- Mark the dispatch Returned and confirm stock is released.
- Test installation on a separate Windows computer.

LIMITATIONS / NEXT IMPROVEMENTS
------------------------------
- The app uses the inventory workbook (sheet "Feuil1") as the single equipment source for dispatch documents.
- Return tracking is whole-receipt status (Returned or Cancelled), not partial returns.
- For multiple PCs sharing the same inventory simultaneously, use a shared database/server rather than copying local Excel files and local JSON history.
