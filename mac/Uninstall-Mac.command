#!/bin/bash
rm -f "$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/vthoeurn-quick-format.xml"
rm -f "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/vthoeurn-quick-format.xml"
PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"
if [ -f "$PLIST" ]; then
  launchctl unload "$PLIST" 2>/dev/null || true
  rm -f "$PLIST"
fi
echo "Uninstalled V-thoeurn (Quick Format) from Word & PowerPoint on Mac."
read -p "Press Enter to close..."
