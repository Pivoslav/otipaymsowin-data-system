#!/usr/bin/env bash
# Launch Otipaymsowin demo (Mac).
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
APP="$ROOT/app"
cd "$APP"

if [ ! -d ".venv" ]; then
  echo "Run 'Install Otipaymsowin.command' first."
  osascript -e 'display alert "Install required" message "Double-click Install Otipaymsowin.command in this folder first."' 2>/dev/null || true
  exit 1
fi

# shellcheck disable=SC1091
source .venv/bin/activate
python launcher.py
