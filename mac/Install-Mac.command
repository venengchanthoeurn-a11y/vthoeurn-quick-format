#!/bin/bash
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"
xattr -dr com.apple.quarantine "$DIR" 2>/dev/null || true
bash "$DIR/install-mac.sh"
echo ""
read -p "ចុច Enter ដើម្បីបិទផ្ទាំងនេះ (Press Enter to close)..."
