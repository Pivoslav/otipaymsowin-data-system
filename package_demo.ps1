#Requires -Version 5.1
<#
  Assemble demo-package/ for zip distribution.

  Usage:
    .\package_demo.ps1              # use existing Windows builds if present
    .\package_demo.ps1 -Rebuild     # rebuild Windows exe + installer first
#>

param(
    [switch]$Rebuild
)

$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
Set-Location $Root

function Set-MacUnixLineEndings {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return }
    $text = [System.IO.File]::ReadAllText($Path)
    $text = $text -replace "`r`n", "`n" -replace "`r", "`n"
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($Path, $text, $utf8)
}

function Normalize-MacScripts {
    param([string]$MacFolder)
    Get-ChildItem -Path $MacFolder -Recurse -File -Include *.sh,*.command | ForEach-Object {
        Set-MacUnixLineEndings $_.FullName
    }
    $buildApp = Join-Path $MacFolder "BUILD-APP.sh"
    if (Test-Path $buildApp) { Set-MacUnixLineEndings $buildApp }
}

$Pkg = Join-Path $Root "demo-package"
$Win = Join-Path $Pkg "Windows"
$Mac = Join-Path $Pkg "Mac"
$MacApp = Join-Path $Mac "app"

$RunExe = Join-Path $Root "Run Otipaymsowin.exe"
$InstallExe = Join-Path $Root "Install Otipaymsowin.exe"

if ($Rebuild -or -not (Test-Path $RunExe)) {
    Write-Host "==> Building Windows app..." -ForegroundColor Cyan
    & (Join-Path $Root "build_app.ps1") -Installer
}

Write-Host "==> Preparing demo-package folders..." -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path $Win, $MacApp | Out-Null

# --- Windows ---
Write-Host "==> Copying Windows essentials..." -ForegroundColor Cyan
foreach ($name in @("Run Otipaymsowin.exe", "Install Otipaymsowin.exe")) {
    $src = Join-Path $Root $name
    if (Test-Path $src) {
        Copy-Item -Force $src (Join-Path $Win $name)
    } else {
        Write-Host "  Warning: missing $name - run BUILD.bat first" -ForegroundColor Yellow
    }
}
foreach ($doc in @("STATE-OF-THE-PROJECT.html", "PHASE-1-IMPLEMENTATION-PLAN.html", "SHAREPOINT-INTEGRATION-GUIDE.html")) {
    $src = Join-Path $Root $doc
    if (Test-Path $src) { Copy-Item -Force $src (Join-Path $Win $doc) }
}

# --- Mac app source ---
Write-Host "==> Copying Mac app source..." -ForegroundColor Cyan
if (Test-Path $MacApp) { Remove-Item -Recurse -Force $MacApp }
New-Item -ItemType Directory -Force -Path $MacApp | Out-Null

$pyFiles = @(
    "launcher.py", "serve_demo.py", "form_utils.py", "form_data.py", "form_import.py",
    "form_tracking.py", "status_tracking.py", "pdf_export.py", "export_utils.py",
    "app_paths.py", "build_demo_documents.py", "build_app_mac.sh", "Otipaymsowin-mac.spec"
)
foreach ($f in $pyFiles) {
    Copy-Item -Force (Join-Path $Root $f) (Join-Path $MacApp $f)
}

Copy-Item -Recurse -Force (Join-Path $Root "templates") (Join-Path $MacApp "templates")
foreach ($html in @("Otipaymsowin-Data-System-DEMO.html", "STATE-OF-THE-PROJECT.html", "SHAREPOINT-INTEGRATION-GUIDE.html")) {
    Copy-Item -Force (Join-Path $Root $html) (Join-Path $MacApp $html)
}
Copy-Item -Force (Join-Path $Root "requirements-mac.txt") (Join-Path $MacApp "requirements-mac.txt")
Copy-Item -Force (Join-Path $Root "requirements-build.txt") (Join-Path $MacApp "requirements-build.txt")

# Mac launcher scripts (in Mac folder root)
Copy-Item -Force (Join-Path $Root "mac\install_mac.sh") (Join-Path $Mac "install_mac.sh")
Copy-Item -Force (Join-Path $Root "mac\run_mac.sh") (Join-Path $Mac "run_mac.sh")
Copy-Item -Force (Join-Path $Root "mac\run_app_or_source.sh") (Join-Path $Mac "run_app_or_source.sh")
Copy-Item -Force (Join-Path $Root "mac\Install Otipaymsowin.command") (Join-Path $Mac "Install Otipaymsowin.command")
Copy-Item -Force (Join-Path $Root "mac\Run Otipaymsowin.command") (Join-Path $Mac "Run Otipaymsowin.command")
Copy-Item -Force (Join-Path $Root "mac\TROUBLESHOOTING.txt") (Join-Path $Mac "TROUBLESHOOTING.txt")
Copy-Item -Force (Join-Path $Root "STATE-OF-THE-PROJECT.html") (Join-Path $Mac "STATE-OF-THE-PROJECT.html")
Copy-Item -Force (Join-Path $Root "SHAREPOINT-INTEGRATION-GUIDE.html") (Join-Path $Mac "SHAREPOINT-INTEGRATION-GUIDE.html")

Write-Host "==> Normalizing Mac script line endings (LF)..." -ForegroundColor Cyan
Normalize-MacScripts $Mac
Set-MacUnixLineEndings (Join-Path $MacApp "build_app_mac.sh")

# install_mac.sh paths already use $ROOT/app
@(
    "Install Otipaymsowin.command",
    "Run Otipaymsowin.command",
    "BUILD-APP.sh",
    "README-START-HERE.txt"
) | ForEach-Object {
    if (-not (Test-Path (Join-Path $Mac $_))) {
        Write-Host "  Warning: missing Mac\$_" -ForegroundColor Yellow
    }
}

Set-Content -Path (Join-Path $Mac "PLACEHOLDER-Otipaymsowin.app.txt") -Encoding UTF8 @"
Otipaymsowin.app is not bundled in this zip.

On a Mac, after running Install Otipaymsowin.command once, you can optionally run:
  BUILD-APP.sh

That creates Otipaymsowin.app in this folder. Run Otipaymsowin.command will then
launch the app bundle instead of Python source.
"@

Write-Host ""
Write-Host "DONE - demo package ready:" -ForegroundColor Green
Write-Host "  $Pkg" -ForegroundColor Green
Write-Host ""
Write-Host "Zip for distribution:" -ForegroundColor Cyan
Write-Host "  demo-package\Windows\   (ready to demo on Windows)" -ForegroundColor Cyan
Write-Host "  demo-package\Mac\       (Install + Run .command files)" -ForegroundColor Cyan
Write-Host "  demo-package\          (both platforms + README)" -ForegroundColor Cyan
Write-Host ""
Write-Host "To create a zip from PowerShell:" -ForegroundColor Yellow
Write-Host "  Compress-Archive -Path demo-package\* -DestinationPath Otipaymsowin-Demo-Package.zip -Force" -ForegroundColor Yellow
