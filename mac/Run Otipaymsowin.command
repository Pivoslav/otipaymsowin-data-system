#!/bin/bash
DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$DIR"

xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true

chmod +x run_mac.sh run_app_or_source.sh install_mac.sh BUILD-APP.sh 2>/dev/null || true
chmod +x "Install Otipaymsowin.command" "Run Otipaymsowin.command" 2>/dev/null || true

bash ./run_app_or_source.sh
