#!/usr/bin/env bash
# Build standalone Otipaymsowin.app on macOS.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
cd "$ROOT"

echo "==> Checking Word templates..."
for name in \
  "2026-05-29 Final Referral Form.docx" \
  "2026-06-01 New Intake Form.docx" \
  "2026-06 Client Privacy Notification.docx" \
  "2026-06 Draft Parole- Probation Report Back Form.docx"
do
  test -f "templates/$name" || { echo "Missing templates/$name"; exit 1; }
done

echo "==> Building demo seed data..."
python3 build_demo_documents.py

rm -rf seed/demo_data
mkdir -p seed/demo_data
cp -R demo_data/* seed/demo_data/

echo "==> Installing build tools..."
VENV="$ROOT/.build-venv-mac"
if [ ! -d "$VENV" ]; then
  python3 -m venv "$VENV"
fi
# shellcheck disable=SC1091
source "$VENV/bin/activate"
pip install -U pip -q
pip install -r requirements-mac.txt -r requirements-build.txt -q

echo "==> Running PyInstaller..."
pyinstaller --noconfirm --clean Otipaymsowin-mac.spec

echo ""
echo "DONE — open dist/Otipaymsowin.app"
echo "Or copy dist/Otipaymsowin.app into demo-package/Mac/"
