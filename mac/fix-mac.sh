#!/bin/bash
# E.C.THOEURN-Q-FORMAT — Unconditional macOS Add-in Repair (Word & PowerPoint)
# Clears Office WebKit/WEF cache, restarts Offline Server, re-installs WEF manifests (with Cloud fallback if needed)
# Usage: curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/fix-mac.sh | bash

echo "============================================================"
echo "  E.C.THOEURN-Q-FORMAT — Unconditional Fix (macOS Word & PPT)"
echo "============================================================"

REMOTE_BASE="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
APP_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"
AGENT_PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.agent.plist"
WORD_CONT="$HOME/Library/Containers/com.microsoft.Word"
PPT_CONT="$HOME/Library/Containers/com.microsoft.Powerpoint"
PPT_CONT_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint"

echo "[1/5] Quitting Microsoft Word & PowerPoint cleanly..."
osascript -e 'tell application "Microsoft Word" to quit saving ask' >/dev/null 2>&1 || true
osascript -e 'tell application "Microsoft PowerPoint" to quit saving ask' >/dev/null 2>&1 || true
sleep 2

echo "[2/5] Clearing stale Microsoft Office Add-in & WebKit caches..."
rm -rf "$WORD_CONT/Data/Library/Caches/"* "$WORD_CONT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONT/Data/Library/Caches/"* "$PPT_CONT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONT_ALT/Data/Library/Caches/"* "$PPT_CONT_ALT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true

echo "[3/5] Restarting Local Offline HTTPS Server (localhost:47821)..."
if [ ! -f "$APP_HOME/www/taskpane.html" ] || [ ! -f "$AGENT_PLIST" ]; then
  echo "  -> Local Offline installation incomplete; running full installer..."
  curl -fsSL "$REMOTE_BASE/mac/install-mac.sh?t=$(date +%s)" | bash
  exit $?
fi

launchctl bootout "gui/$(id -u)" "$AGENT_PLIST" >/dev/null 2>&1 || launchctl unload "$AGENT_PLIST" >/dev/null 2>&1 || true
sleep 1
launchctl bootstrap "gui/$(id -u)" "$AGENT_PLIST" >/dev/null 2>&1 || launchctl load -w "$AGENT_PLIST" >/dev/null 2>&1 || true
sleep 2

USE_OFFLINE=0
if curl -fsS --max-time 4 https://localhost:47821/api/health >/dev/null 2>&1; then
  echo "  [OK] Local Offline HTTPS server is running and trusted!"
  USE_OFFLINE=1
else
  echo "  [WARN] Local HTTPS cert not trusted or server unreachable -> switching manifest to Cloud fallback so Add-in shows immediately!"
fi

echo "[4/5] Re-installing WEF manifests into Word & PowerPoint containers..."
TMP_XML="/tmp/vthoeurn-fix-$$.xml"
TS="$(date +%s)"
if [ "$USE_OFFLINE" -eq 1 ] && [ -f "$APP_HOME/manifest-offline.xml" ]; then
  cp -f "$APP_HOME/manifest-offline.xml" "$TMP_XML"
elif [ "$USE_OFFLINE" -eq 1 ]; then
  curl -fsSL --max-time 15 "$REMOTE_BASE/mac/manifest-offline.xml?t=$TS" -o "$TMP_XML"
else
  curl -fsSL --max-time 15 "$REMOTE_BASE/mac/manifest.xml?t=$TS" -o "$TMP_XML"
fi

if [ ! -s "$TMP_XML" ] || ! grep -q "<OfficeApp" "$TMP_XML"; then
  echo "  [FAIL] Could not obtain valid Add-in manifest XML."
  rm -f "$TMP_XML"
  exit 1
fi

TCC_ERR=0
for WEF in "$WORD_CONT/Data/Documents/wef" "$PPT_CONT/Data/Documents/wef"; do
  if mkdir -p "$WEF" 2>/dev/null && cp -f "$TMP_XML" "$WEF/vthoeurn-quick-format.xml" 2>/dev/null; then
    rm -f "$WEF/VthoeurnQuickFormat.xml" 2>/dev/null || true
    echo "  [OK] Installed manifest -> $WEF/vthoeurn-quick-format.xml"
  else
    echo "  [FAIL] macOS blocked access to $WEF"
    TCC_ERR=1
  fi
done
if [ -d "$PPT_CONT_ALT" ]; then
  mkdir -p "$PPT_CONT_ALT/Data/Documents/wef" 2>/dev/null && cp -f "$TMP_XML" "$PPT_CONT_ALT/Data/Documents/wef/vthoeurn-quick-format.xml" 2>/dev/null || true
fi
rm -f "$TMP_XML"

echo ""
echo "[5/5] Repair Summary:"
if [ "$TCC_ERR" -eq 1 ]; then
  echo "  [ACTION NEEDED] Please enable: System Settings -> Privacy & Security -> Full Disk Access -> Terminal (ON)"
  echo "  Then quit Terminal and run this command again!"
else
  echo "  REPAIR COMPLETE! Open Microsoft Word or PowerPoint now."
  echo "  Click: Home -> Add-ins -> E.C.THOEURN-Q-FORMAT (or Insert -> Add-ins -> My Add-ins)."
fi
echo "============================================================"
