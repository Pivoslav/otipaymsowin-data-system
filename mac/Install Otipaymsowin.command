#!/bin/bash
DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$DIR"

# Clear macOS "downloaded from internet" block (Gatekeeper quarantine).
xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true

chmod +x install_mac.sh run_mac.sh run_app_or_source.sh BUILD-APP.sh 2>/dev/null || true
chmod +x "Install Otipaymsowin.command" "Run Otipaymsowin.command" 2>/dev/null || true

bash ./install_mac.sh
echo ""
read -r -p "Press Enter to close this window..."
