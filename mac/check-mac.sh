#!/bin/bash
# E.C.THOEURN-Q-FORMAT — macOS Add-in Diagnostic Check (Word & PowerPoint)
# Usage: curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/check-mac.sh | bash

echo "============================================================"
echo "  E.C.THOEURN-Q-FORMAT — Add-in Diagnostic Check (macOS)"
echo "============================================================"

ISSUES=0
ok()   { echo "  [OK]   $1"; }
warn() { echo "  [WARN] $1"; }
fail() { echo "  [FAIL] $1"; ISSUES=$((ISSUES + 1)); }

APP_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"
WORD_WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"
PPT_WEF_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint/Data/Documents/wef"

echo ""
echo "[1/5] macOS & Microsoft Office:"
echo "  macOS : $(sw_vers -productVersion 2>/dev/null || echo unknown) ($(uname -m))"
[ -d "/Applications/Microsoft Word.app" ] && ok "Microsoft Word installed" || warn "Microsoft Word not found in /Applications"
[ -d "/Applications/Microsoft PowerPoint.app" ] && ok "Microsoft PowerPoint installed" || warn "Microsoft PowerPoint not found in /Applications"

echo ""
echo "[2/5] Local Offline Files:"
if [ -f "$APP_HOME/www/taskpane.html" ] && [ -f "$APP_HOME/www/taskpane.js" ]; then
  ok "Offline web files present in $APP_HOME/www"
else
  fail "Missing Offline web files in $APP_HOME/www"
fi

echo ""
echo "[3/5] Local Offline HTTPS Server (localhost:47821):"
if launchctl list 2>/dev/null | grep -q "com.vthoeurn.quickformat.agent"; then
  ok "LaunchAgent com.vthoeurn.quickformat.agent is loaded"
else
  fail "LaunchAgent com.vthoeurn.quickformat.agent is NOT running"
fi
HEALTH=$(curl -fsS --max-time 3 https://localhost:47821/api/health 2>/dev/null || true)
if [ -n "$HEALTH" ]; then
  ok "HTTPS server trusted & healthy: $HEALTH"
else
  HEALTH_INSEC=$(curl -fsSk --max-time 3 https://localhost:47821/api/health 2>/dev/null || true)
  if [ -n "$HEALTH_INSEC" ]; then
    fail "Server is running, but localhost TLS certificate is NOT trusted by macOS Keychain"
  else
    fail "Local HTTPS server https://localhost:47821 is NOT responding"
  fi
fi

echo ""
echo "[4/5] Word & PowerPoint WEF Sideload Manifests:"
if [ -f "$WORD_WEF/vthoeurn-quick-format.xml" ]; then
  ok "Word manifest installed ($WORD_WEF/vthoeurn-quick-format.xml)"
else
  fail "Word manifest MISSING in $WORD_WEF (check Terminal Full Disk Access)"
fi
if [ -f "$PPT_WEF/vthoeurn-quick-format.xml" ] || [ -f "$PPT_WEF_ALT/vthoeurn-quick-format.xml" ]; then
  ok "PowerPoint manifest installed"
else
  fail "PowerPoint manifest MISSING in $PPT_WEF (check Terminal Full Disk Access)"
fi

echo ""
echo "[5/5] Summary:"
if [ "$ISSUES" -eq 0 ]; then
  echo "  ALL CHECKS PASSED! Open Word or PowerPoint -> Home -> Add-ins -> E.C.THOEURN-Q-FORMAT."
else
  echo "  Found $ISSUES issue(s). Run the 1-line Fix command to repair automatically:"
  echo "  curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/fix-mac.sh | bash"
fi
echo "============================================================"
