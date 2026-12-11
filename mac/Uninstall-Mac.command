#!/bin/bash
set -e
WORD_WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
PPT_WEF_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint/Data/Documents/wef"
APP_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"

rm -f "$WORD_WEF/vthoeurn-quick-format.xml"
rm -f "$PPT_WEF/vthoeurn-quick-format.xml"
rm -f "$PPT_WEF_ALT/vthoeurn-quick-format.xml"

UID_NUM="$(id -u)"
AGENT_LABEL="com.vthoeurn.quickformat.agent"
AGENT_PLIST="$HOME/Library/LaunchAgents/$AGENT_LABEL.plist"
OLD_PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"

if [ -f "$AGENT_PLIST" ]; then
  launchctl bootout "gui/$UID_NUM/$AGENT_LABEL" >/dev/null 2>&1 || true
  launchctl unload "$AGENT_PLIST" >/dev/null 2>&1 || true
  rm -f "$AGENT_PLIST"
fi
if [ -f "$OLD_PLIST" ]; then
  launchctl unload "$OLD_PLIST" >/dev/null 2>&1 || true
  rm -f "$OLD_PLIST"
fi
rm -rf "$APP_HOME" 2>/dev/null || true

echo "✓ បានលុប E.C.THOEURN-Q-FORMAT (Offline Server & Add-in) ចេញពី MacBook រួចរាល់!"
if command -v osascript >/dev/null 2>&1; then
  osascript -e 'display dialog "បានលុប E.C.THOEURN-Q-FORMAT ចេញពី Word & PowerPoint លើ MacBook រួចរាល់!" with title "E.C.THOEURN-Q-FORMAT Uninstall" buttons {"OK"} default button 1' >/dev/null 2>&1 || true
fi
read -p "Press Enter to close..."
