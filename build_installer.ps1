# ---------------------------------------------------------------------------
#  One-command build for the TLS Inventory Manager Windows setup.
#
#  Steps:
#    1) Build the application payload with PyInstaller (TLSInventoryManager.spec)
#    2) Compile the standalone setup with Inno Setup (TLSInventoryManager.iss)
#
#  Usage:
#      powershell -ExecutionPolicy Bypass -File .\build_installer.ps1
#
#  Requirements:
#    - Python 3.11+ with the packages in requirements.txt (py -m pip install -r requirements.txt)
#    - Inno Setup 6 (https://jrsoftware.org/isdl.php)
#
#  Output:
#      dist\TLSInventoryManager\TLSInventoryManager.exe   (application payload)
#      installer\TLSInventoryManager_Setup.exe            (share this file)
# ---------------------------------------------------------------------------
$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

Write-Host "==> Building application payload with PyInstaller..." -ForegroundColor Cyan
py -m PyInstaller --noconfirm --clean TLSInventoryManager.spec
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed (exit $LASTEXITCODE)." }

# Locate ISCC.exe (the Inno Setup compiler).
$isccCandidates = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
)
$iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) {
    Write-Warning "ISCC.exe (Inno Setup 6) was not found. Install it from https://jrsoftware.org/isdl.php and re-run."
    exit 1
}

Write-Host "==> Compiling setup with Inno Setup: $iscc" -ForegroundColor Cyan
& $iscc "TLSInventoryManager.iss"
if ($LASTEXITCODE -ne 0) { throw "Inno Setup compile failed (exit $LASTEXITCODE)." }

Write-Host "==> Done. Setup written to: installer\TLSInventoryManager_Setup.exe" -ForegroundColor Green
