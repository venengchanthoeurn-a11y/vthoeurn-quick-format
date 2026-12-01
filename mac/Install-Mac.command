#!/bin/bash
set -e
DIR="$(cd "$(dirname "$0")" && pwd)"
WORD_WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
REMOTE_MANIFEST="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/manifest.xml"

echo "=== Installing V-thoeurn (Quick Format) v14 for MacBook (Word & PowerPoint) ==="

TMP_FILE="/tmp/vthoeurn-quick-format.xml.$$"
if curl -fsSL --max-time 8 "$REMOTE_MANIFEST" -o "$TMP_FILE"; then
  echo "Downloaded latest cloud manifest."
else
  cp "$DIR/manifest.xml" "$TMP_FILE"
  echo "Using local manifest."
fi

mkdir -p "$WORD_WEF"
cp "$TMP_FILE" "$WORD_WEF/vthoeurn-quick-format.xml"
echo "1. Installed for Microsoft Word:       $WORD_WEF/vthoeurn-quick-format.xml"

mkdir -p "$PPT_WEF"
cp "$TMP_FILE" "$PPT_WEF/vthoeurn-quick-format.xml"
echo "2. Installed for Microsoft PowerPoint: $PPT_WEF/vthoeurn-quick-format.xml"

rm -f "$TMP_FILE"

# Clean up legacy local Python LaunchAgent if previously installed
PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"
if [ -f "$PLIST" ]; then
  launchctl unload "$PLIST" 2>/dev/null || true
  rm -f "$PLIST"
  echo "3. Cleaned up legacy localhost background server."
fi

echo ""
echo "=== Installation Complete! ==="
echo "Auto-Update is enabled! Future updates load automatically when you open or reload Word / PowerPoint."
echo "Open Microsoft Word or PowerPoint -> Home tab -> Click 'Quick Format' (or Insert -> My Add-ins)."
read -p "Press Enter to close..."
