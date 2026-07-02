#!/usr/bin/env bash
# Launch pre-built Otipaymsowin.app if present, otherwise source install.
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"

if [ -d "$ROOT/Otipaymsowin.app" ]; then
  open "$ROOT/Otipaymsowin.app"
  exit 0
fi

exec "$ROOT/run_mac.sh"
