#!/usr/bin/env bash
# First-time setup for the Mac demo package (Python + dependencies + demo data).
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
APP="$ROOT/app"
cd "$APP"

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is required."
  echo "Install from https://www.python.org/downloads/macos/ then run this again."
  exit 1
fi

echo "==> Creating virtual environment..."
python3 -m venv .venv
# shellcheck disable=SC1091
source .venv/bin/activate

echo "==> Installing dependencies..."
pip install -U pip -q
pip install -r requirements-mac.txt -q

echo "==> Building demo data..."
python build_demo_documents.py

echo ""
echo "Installation complete."
echo "Double-click 'Run Otipaymsowin.command' to start the demo."
echo "PDF export requires Microsoft Word for Mac."
