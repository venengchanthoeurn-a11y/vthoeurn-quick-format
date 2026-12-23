#!/bin/bash
# E.C.THOEURN-Q-FORMAT V1.2.0 — Unconditional macOS Add-in Auto-Repair (Word & PowerPoint)
# Auto-heals Local Offline Server, refreshes latest V1.2.0 files, clears WebKit/WEF caches,
# hard-links active-manifest.xml into Word & PowerPoint WEF folders & verifies Ribbon health!
# Usage: curl -fsSL "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/fix-mac.sh?v=43" | bash

echo "============================================================"
echo "  E.C.THOEURN-Q-FORMAT V1.2.0 — Auto-Repair (macOS Word & PPT)"
echo "============================================================"

REMOTE_BASE="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
REMOTE_RAW_BASE="https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main"
APP_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"
WWW_DIR="$APP_HOME/www"
PORT="47821"
AGENT_LABEL="com.vthoeurn.quickformat.agent"
AGENT_PLIST="$HOME/Library/LaunchAgents/$AGENT_LABEL.plist"
WORD_CONT="$HOME/Library/Containers/com.microsoft.Word"
PPT_CONT="$HOME/Library/Containers/com.microsoft.Powerpoint"
PPT_CONT_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint"

echo "[1/5] Quitting Microsoft Word & PowerPoint cleanly..."
osascript -e 'tell application "Microsoft Word" to quit saving ask' >/dev/null 2>&1 || true
osascript -e 'tell application "Microsoft PowerPoint" to quit saving ask' >/dev/null 2>&1 || true
for _ in 1 2 3 4 5; do
  if ! pgrep -x "Microsoft Word" >/dev/null 2>&1 && ! pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1; then
    break
  fi
  sleep 1
done

echo "[2/5] Clearing stale Microsoft Office Add-in, WebKit & Ribbon Icon caches..."
rm -rf "$WORD_CONT/Data/Library/Caches/com.microsoft.Word/WebKit" "$WORD_CONT/Data/Library/Caches/Microsoft" "$WORD_CONT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONT/Data/Library/Caches/com.microsoft.Powerpoint/WebKit" "$PPT_CONT/Data/Library/Caches/Microsoft" "$PPT_CONT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONT_ALT/Data/Library/Caches/com.microsoft.PowerPoint/WebKit" "$PPT_CONT_ALT/Data/Library/Caches/Microsoft" "$PPT_CONT_ALT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$HOME/Library/Group Containers/UBF8T346G9.Office/Wef/"* 2>/dev/null || true

# Ensure Office developer popup is off & PowerPoint Khmer red spellcheck squiggles stay disabled
defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint NSAllowContinuousSpellChecking -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint CheckSpellingAsYouType -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint NSAllowContinuousSpellChecking -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint CheckSpellingAsYouType -bool false 2>/dev/null || true

echo "[3/5] Repairing & syncing Local Offline HTTPS Server (localhost:$PORT)..."
if [ ! -f "$WWW_DIR/taskpane.html" ] || [ ! -f "$AGENT_PLIST" ] || [ ! -f "$APP_HOME/certs/localhost.crt" ]; then
  echo "  -> Local Offline installation incomplete; running full Auto-Heal installer..."
  if ! curl -fsSL "$REMOTE_BASE/mac/install-mac.sh?t=$(date +%s)" | bash; then
    curl -fsSL "$REMOTE_RAW_BASE/mac/install-mac.sh?t=$(date +%s)" | bash
  fi
  exit $?
fi

lsof -ti :"$PORT" 2>/dev/null | xargs kill -9 2>/dev/null || true
UID_NUM="$(id -u)"
launchctl bootout "gui/$UID_NUM/$AGENT_LABEL" >/dev/null 2>&1 || launchctl unload "$AGENT_PLIST" >/dev/null 2>&1 || true
sleep 1
launchctl bootstrap "gui/$UID_NUM" "$AGENT_PLIST" >/dev/null 2>&1 || launchctl load -w "$AGENT_PLIST" >/dev/null 2>&1 || true

USE_OFFLINE=0
for _ in 1 2 3 4 5 6; do
  if curl -fsS --max-time 2 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
    USE_OFFLINE=1
    break
  fi
  sleep 1
done
if [ "$USE_OFFLINE" -eq 0 ] && curl -fsSk --max-time 2 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
  USE_OFFLINE=1
fi

if [ "$USE_OFFLINE" -eq 1 ]; then
  echo "  [OK] Local Offline HTTPS server is running — syncing latest V1.2.0 files..."
  curl -fsSk --max-time 25 "https://localhost:$PORT/api/sync?force=1&t=$(date +%s)" >/dev/null 2>&1 || true
  sleep 2
else
  echo "  [WARN] Local HTTPS cert not trusted or server unreachable -> switching manifest to Cloud fallback so Add-in shows immediately!"
fi

echo "[4/5] Re-installing WEF manifests into Word & PowerPoint containers..."
TMP_XML="/tmp/vthoeurn-fix-$$.xml"
TS="$(date +%s)"
MAC_SHORT_VER="$(sw_vers -productVersion 2>/dev/null | awk -F. '{if ($2 != "") print $1"."$2; else print $1}')"
if [ "$USE_OFFLINE" -eq 1 ] && [ -f "$APP_HOME/manifest-offline.xml" ]; then
  if [ -n "$MAC_SHORT_VER" ]; then
    sed "s/id=\"B\.Os\" DefaultValue=\"[^\"]*\"/id=\"B.Os\" DefaultValue=\"macOS ${MAC_SHORT_VER}\"/" "$APP_HOME/manifest-offline.xml" > "$APP_HOME/active-manifest.xml" 2>/dev/null || cp -f "$APP_HOME/manifest-offline.xml" "$APP_HOME/active-manifest.xml"
  else
    cp -f "$APP_HOME/manifest-offline.xml" "$APP_HOME/active-manifest.xml"
  fi
  cp -f "$APP_HOME/active-manifest.xml" "$TMP_XML"
elif [ "$USE_OFFLINE" -eq 1 ]; then
  curl -fsSL --max-time 15 "$REMOTE_BASE/mac/manifest-offline.xml?t=$TS" -o "$TMP_XML" 2>/dev/null || curl -fsSL --max-time 15 "$REMOTE_RAW_BASE/mac/manifest-offline.xml?t=$TS" -o "$TMP_XML"
else
  curl -fsSL --max-time 15 "$REMOTE_BASE/mac/manifest.xml?t=$TS" -o "$TMP_XML" 2>/dev/null || curl -fsSL --max-time 15 "$REMOTE_RAW_BASE/mac/manifest.xml?t=$TS" -o "$TMP_XML"
fi

if [ ! -s "$TMP_XML" ] || ! grep -q "<OfficeApp" "$TMP_XML"; then
  echo "  [FAIL] Could not obtain valid Add-in manifest XML."
  rm -f "$TMP_XML"
  exit 1
fi

TCC_ERR=0
for WEF in "$WORD_CONT/Data/Documents/wef" "$PPT_CONT/Data/Documents/wef"; do
  LINK_OK=0
  if mkdir -p "$WEF" 2>/dev/null; then
    if [ "$USE_OFFLINE" -eq 1 ] && [ -f "$APP_HOME/active-manifest.xml" ] && ln -f "$APP_HOME/active-manifest.xml" "$WEF/vthoeurn-quick-format.xml" 2>/dev/null; then
      LINK_OK=1
    elif cp -f "$TMP_XML" "$WEF/vthoeurn-quick-format.xml" 2>/dev/null; then
      LINK_OK=1
    fi
  fi
  if [ "$LINK_OK" -eq 1 ]; then
    rm -f "$WEF/VthoeurnQuickFormat.xml" "$WEF/manifest.xml" 2>/dev/null || true
    chmod 644 "$WEF/vthoeurn-quick-format.xml" 2>/dev/null || true
    xattr -c "$WEF/vthoeurn-quick-format.xml" 2>/dev/null || true
    echo "  [OK] Installed manifest -> $WEF/vthoeurn-quick-format.xml"
  else
    echo "  [FAIL] macOS blocked access to $WEF"
    TCC_ERR=1
  fi
done
if [ -d "$PPT_CONT_ALT/Data" ]; then
  if mkdir -p "$PPT_CONT_ALT/Data/Documents/wef" 2>/dev/null; then
    ln -f "$APP_HOME/active-manifest.xml" "$PPT_CONT_ALT/Data/Documents/wef/vthoeurn-quick-format.xml" 2>/dev/null || cp -f "$TMP_XML" "$PPT_CONT_ALT/Data/Documents/wef/vthoeurn-quick-format.xml" 2>/dev/null || true
  fi
fi
rm -f "$TMP_XML"

echo ""
echo "[5/5] Repair Summary:"
if [ "$TCC_ERR" -eq 1 ]; then
  echo "  [ACTION NEEDED] Please enable: System Settings -> Privacy & Security -> Full Disk Access -> Terminal (ON)"
  echo "  Then quit Terminal and run this command again!"
  open "x-apple.systempreferences:com.apple.preference.security?Privacy_AllFiles" 2>/dev/null || true
else
  echo "  REPAIR COMPLETE V1.2.0! Open Microsoft Word or PowerPoint now."
  echo "  Look for the 'E.C.THOEURN-Q-FORMAT' tab on the top Ribbon (or Home -> Add-ins)."
fi
echo "============================================================"
