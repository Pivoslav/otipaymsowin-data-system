# Build docs/ for GitHub Pages. Run before commit/push.
$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path "demo_data\state.json")) {
    Write-Host "Building demo seed data..." -ForegroundColor Cyan
    python build_demo_documents.py
}

python build_github_pages.py
Write-Host ""
Write-Host "docs/ is ready. Commit and push, then enable GitHub Pages (branch: main, folder: /docs)." -ForegroundColor Green
