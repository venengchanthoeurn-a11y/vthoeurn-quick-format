#!/bin/bash
set -e
WORD_WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"

rm -f "$WORD_WEF/vthoeurn-quick-format.xml"
rm -f "$PPT_WEF/vthoeurn-quick-format.xml"

PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"
if [ -f "$PLIST" ]; then
  launchctl unload "$PLIST" 2>/dev/null || true
  rm -f "$PLIST"
fi

echo "✓ បានលុប V-thoeurn (Quick Format) ចេញពី Word & PowerPoint លើ MacBook រួចរាល់!"
if command -v osascript >/dev/null 2>&1; then
  osascript -e 'display dialog "បានលុប V-thoeurn (Quick Format) ចេញពី MacBook រួចរាល់!" with title "V-thoeurn Uninstall" buttons {"OK"} default button 1' >/dev/null 2>&1 || true
fi
read -p "Press Enter to close..."
