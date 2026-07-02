#Requires -Version 5.1
<#
  Build the desktop app. Everything you need ends up in THIS folder (project root):

    Run Otipaymsowin.exe      — double-click to run (no install)
    Install Otipaymsowin.exe  — setup wizard for staff PCs (needs Inno Setup 6)

  Usage:
    .\build_app.ps1              # app only
    .\build_app.ps1 -Installer   # app + installer
    Or double-click BUILD.bat
#>

param(
    [switch]$Installer
)

$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
Set-Location $Root

$RunExe = Join-Path $Root "Run Otipaymsowin.exe"
$InstallExe = Join-Path $Root "Install Otipaymsowin.exe"

Write-Host "==> Checking Word templates..." -ForegroundColor Cyan
$templates = Join-Path $Root "templates"
$required = @(
    "2026-05-29 Final Referral Form.docx",
    "2026-06-01 New Intake Form.docx",
    "2026-06 Client Privacy Notification.docx",
    "2026-06 Draft Parole- Probation Report Back Form.docx"
)
foreach ($name in $required) {
    if (-not (Test-Path (Join-Path $templates $name))) {
        throw "Missing template: templates\$name"
    }
}

Write-Host "==> Building demo seed data..." -ForegroundColor Cyan
python build_demo_documents.py
if ($LASTEXITCODE -ne 0) { throw "build_demo_documents.py failed" }

$seed = Join-Path $Root "seed\demo_data"
if (Test-Path $seed) { Remove-Item -Recurse -Force $seed }
New-Item -ItemType Directory -Force -Path $seed | Out-Null
Copy-Item -Recurse -Force (Join-Path $Root "demo_data\*") $seed

Write-Host "==> Installing build tools (local venv)..." -ForegroundColor Cyan
$venv = Join-Path $Root ".build-venv"
if (-not (Test-Path $venv)) { python -m venv $venv }
$py = Join-Path $venv "Scripts\python.exe"
& $py -m pip install -U pip -q
& $py -m pip install -r requirements.txt -r requirements-build.txt -q

Write-Host "==> Running PyInstaller..." -ForegroundColor Cyan
& $py -m PyInstaller --noconfirm --clean Otipaymsowin.spec
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }

$built = Join-Path $Root "dist\Otipaymsowin.exe"
Copy-Item -Force $built $RunExe

# Remove old confusing names if present
@(
    "Otipaymsowin-Data-System.exe",
    "Otipaymsowin-Data-System-Installer.exe"
) | ForEach-Object {
    $old = Join-Path $Root $_
    if (Test-Path $old) { Remove-Item -Force $old }
}

Write-Host ""
Write-Host 'DONE - in this folder:' -ForegroundColor Green
Write-Host '  Run Otipaymsowin.exe' -ForegroundColor Green

if (-not $Installer) {
    Write-Host ""
    Write-Host 'For the installer too, run:  .\build_app.ps1 -Installer' -ForegroundColor Cyan
    Write-Host 'Or double-click BUILD.bat' -ForegroundColor Cyan
    exit 0
}

$iscc = @(
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $iscc) {
    Write-Host ""
    Write-Host 'Install Otipaymsowin.exe was NOT built - Inno Setup 6 is missing.' -ForegroundColor Yellow
    Write-Host 'Install it once (free): https://jrsoftware.org/isinfo.php' -ForegroundColor Yellow
    Write-Host 'Then run BUILD.bat again.' -ForegroundColor Yellow
    exit 0
}

Write-Host '==> Building installer...' -ForegroundColor Cyan
& $iscc (Join-Path $Root "installer\setup.iss")
if ($LASTEXITCODE -ne 0) { throw "Inno Setup failed" }
if (-not (Test-Path $InstallExe)) {
    throw "Installer not found: $InstallExe"
}

Write-Host '  Install Otipaymsowin.exe' -ForegroundColor Green
Write-Host ""
