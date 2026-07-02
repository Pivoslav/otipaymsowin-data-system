# Restore demo participants and state from bundled seed (packaged app AppData).
# Use when demo records were overwritten during testing.

$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
$Seed = Join-Path $Root "seed\demo_data"
if (-not (Test-Path $Seed)) {
    Write-Host "Seed data missing. Run BUILD.bat or: python build_demo_documents.py" -ForegroundColor Red
    exit 1
}

$Target = Join-Path $env:LOCALAPPDATA "Otipaymsowin\demo_data"
if (-not (Test-Path $Target)) {
    Write-Host "No AppData demo folder at $Target (dev mode uses .\demo_data instead)." -ForegroundColor Yellow
    exit 0
}

Write-Host "Restoring demo data to:" $Target
Copy-Item -Force (Join-Path $Seed "state.json") (Join-Path $Target "state.json")
foreach ($pid in @("ORC-2026-0001", "ORC-2026-0003")) {
    $src = Join-Path $Seed "Participants\$pid"
    $dst = Join-Path $Target "Participants\$pid"
    if (Test-Path $src) {
        if (Test-Path $dst) { Remove-Item -Recurse -Force $dst }
        Copy-Item -Recurse $src $dst
    }
}
Write-Host "Done. Restart Run Otipaymsowin.exe and refresh the browser." -ForegroundColor Green
