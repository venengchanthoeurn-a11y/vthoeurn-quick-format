#!/bin/bash

# E.C.THOEURN-Q-FORMAT — MacBook Offline + Auto-Sync One-Time Installer
# Works 100% OFFLINE via local HTTPS LaunchAgent (https://localhost:47821) + Auto-Syncs from GitHub Pages whenever online!
# Pass --cloud to install Cloud-only mode (zero password prompt, requires Internet).

REMOTE_BASE="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
REMOTE_RAW_BASE="https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main"
REMOTE_MAC_BASE="$REMOTE_BASE/mac"
REMOTE_MAC_RAW_BASE="$REMOTE_RAW_BASE/mac"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd || pwd)"

dl_mac_file() {
  local rel="$1"
  local dst="$2"
  local ts_now
  ts_now="$(date +%s)"
  if curl -fsSL --retry 2 --retry-delay 1 --max-time 25 "$REMOTE_MAC_BASE/$rel?t=$ts_now" -o "$dst" 2>/dev/null && [ -s "$dst" ]; then
    return 0
  fi
  if curl -fsSL --retry 2 --retry-delay 1 --max-time 25 "$REMOTE_MAC_RAW_BASE/$rel?t=$ts_now" -o "$dst" 2>/dev/null && [ -s "$dst" ]; then
    return 0
  fi
  rm -f "$dst" 2>/dev/null || true
  return 1
}

APP_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"
WWW_DIR="$APP_HOME/www"
CERT_DIR="$APP_HOME/certs"
CERT_FILE="$CERT_DIR/localhost.crt"
KEY_FILE="$CERT_DIR/localhost.key"
PORT="47821"

LAUNCH_DIR="$HOME/Library/LaunchAgents"
AGENT_LABEL="com.vthoeurn.quickformat.agent"
AGENT_PLIST="$LAUNCH_DIR/$AGENT_LABEL.plist"
OLD_PLIST="$LAUNCH_DIR/com.vthoeurn.quickformat.plist"

WORD_CONTAINER="$HOME/Library/Containers/com.microsoft.Word"
PPT_CONTAINER="$HOME/Library/Containers/com.microsoft.Powerpoint"
PPT_CONTAINER_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint"
WORD_WEF="$WORD_CONTAINER/Data/Documents/wef"
PPT_WEF="$PPT_CONTAINER/Data/Documents/wef"

MODE="offline"
if [ "${1:-}" = "--cloud" ]; then
  MODE="cloud"
fi

echo "============================================================"
echo "  E.C.THOEURN-Q-FORMAT — MacBook Installer V1.2.1"
echo "  ម៉ូដ Offline 100% + Auto-Sync ស្វ័យប្រវត្តិ (Word & PowerPoint)"
echo "============================================================"
echo ""

# 1. Gracefully quit running Word / PowerPoint so WEF manifest reloads cleanly
if pgrep -x "Microsoft Word" >/dev/null 2>&1; then
  echo "• កំពុងបិទ Microsoft Word ជាបណ្តោះអាសន្ន ដើម្បីដំឡើង Add-in..."
  osascript -e 'tell application "Microsoft Word" to quit saving ask' >/dev/null 2>&1 || true
  for _ in 1 2 3 4 5 6 7 8; do
    pgrep -x "Microsoft Word" >/dev/null 2>&1 || break
    sleep 1
  done
fi
if pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1; then
  echo "• កំពុងបិទ Microsoft PowerPoint ជាបណ្តោះអាសន្ន ដើម្បីដំឡើង Add-in..."
  osascript -e 'tell application "Microsoft PowerPoint" to quit saving ask' >/dev/null 2>&1 || true
  for _ in 1 2 3 4 5 6 7 8; do
    pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1 || break
    sleep 1
  done
fi

# 2. Prepare Offline Local Server + Auto-Sync files
OFFLINE_READY=0
TMP_MANIFEST="/tmp/vthoeurn-quick-format.$$.xml"

if [ "$MODE" = "offline" ]; then
  echo "• ១. កំពុងរៀបចំឯកសារម៉ូដ Offline ក្នុងម៉ាស៊ីន..."
  mkdir -p "$WWW_DIR/assets/ribbon" "$WWW_DIR/officejs/en-us" "$WWW_DIR/officejs/telemetry" "$CERT_DIR" "$LAUNCH_DIR"

  CORE_FILES=(
    "taskpane.html" "commands.html" "thesis_dialog.html" "slide_dialog.html" "taskpane.js" "commands.js" "taskpane.css"
    "icons.js" "lang.js" "chart_editor.js" "ooxml_tools.js" "math_omml.js"
    "visual_templates.js" "visual_catalog.js" "kbach_textures.js"
    "ume_logos.js" "khmer_templates.js" "khmer_tools.js" "auto_slide_mac.js" "ppt_mac.js"
    "mail_merge_mac.js" "mail_merge_dialog.html"
    "assets/icon-16.png" "assets/icon-32.png" "assets/icon-80.png" "assets/wu_logo.png"
    "officejs/office.js" "officejs/microsoftajax.js"
    "officejs/o15apptofilemappingtable.js"
    "officejs/word-mac-16.00.js" "officejs/powerpoint-mac-16.00.js"
    "officejs/en-us/office_strings.js" "officejs/telemetry/oteljs_agave.js"
  )

  COPY_OK=1
  for rel in "${CORE_FILES[@]}"; do
    dst="$WWW_DIR/$rel"
    mkdir -p "$(dirname "$dst")"
    if [ -f "$SCRIPT_DIR/$rel" ]; then
      cp -f "$SCRIPT_DIR/$rel" "$dst"
    elif dl_mac_file "$rel" "$dst"; then
      :
    else
      echo "  ⚠ មិនអាចទាញយក $rel បានទេ"
      COPY_OK=0
      break
    fi
  done

  # Fast parallel download/copy of all 69 Retina Ribbon PNG icons (~2 seconds!)
  if [ "$COPY_OK" -eq 1 ]; then
    echo "• ១ខ. កំពុងទាញយកនិមិត្តសញ្ញា Ribbon ផ្លូវការ (៦៩ រូបភាព Retina)..."
    RIBBON_KEYS=(
      "thesis" "autoslide" "slideupd" "justify" "cleanai" "paste"
      "toc" "math" "khdate" "numword" "calc" "char" "line" "para"
      "mergepdf" "tocupd" "list" "pagenum" "fontsync" "imgtbl" "perf"
      "visual" "lang" "update" "sysinfo"
    )
    RIBBON_PIDS=()
    for rk in "${RIBBON_KEYS[@]}"; do
      (
        for rsz in 16 32 80; do
          rel="assets/ribbon/r_${rk}_${rsz}.png"
          dst="$WWW_DIR/$rel"
          if [ -f "$SCRIPT_DIR/$rel" ]; then
            cp -f "$SCRIPT_DIR/$rel" "$dst"
          else
            dl_mac_file "$rel" "$dst" || true
          fi
        done
      ) &
      RIBBON_PIDS+=($!)
      if [ "${#RIBBON_PIDS[@]}" -ge 8 ]; then
        wait "${RIBBON_PIDS[0]}" 2>/dev/null || true
        RIBBON_PIDS=("${RIBBON_PIDS[@]:1}")
      fi
    done
    for pid in "${RIBBON_PIDS[@]}"; do
      wait "$pid" 2>/dev/null || true
    done
    RIBBON_CNT=$(find "$WWW_DIR/assets/ribbon" -name "r_*.png" -size +50c 2>/dev/null | wc -l | tr -d ' ')
    echo "✓ បានទាញយកនិមិត្តសញ្ញា Ribbon ចំនួន ${RIBBON_CNT}/75 រូបរួចរាល់!"
  fi

  for srv in "vthoeurn_mac_server.py" "vthoeurn_mac_server.rb" "manifest-offline.xml"; do
    dst="$APP_HOME/$srv"
    if [ -f "$SCRIPT_DIR/$srv" ]; then
      cp -f "$SCRIPT_DIR/$srv" "$dst"
    elif dl_mac_file "$srv" "$dst"; then
      :
    else
      COPY_OK=0
      break
    fi
  done

  if [ "$COPY_OK" -eq 1 ]; then
    chmod +x "$APP_HOME/vthoeurn_mac_server.py" "$APP_HOME/vthoeurn_mac_server.rb" 2>/dev/null || true

    # Preserve user's chosen Ribbon language (kh/en/both) before refreshing .sync_state.json
    SAVED_LANG="kh"
    if [ -f "$WWW_DIR/.sync_state.json" ]; then
      PARSED_LANG="$(grep -o '"lang"[[:space:]]*:[[:space:]]*"[^"]*"' "$WWW_DIR/.sync_state.json" 2>/dev/null | head -n 1 | sed 's/.*"lang"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/')"
      if [ "$PARSED_LANG" = "en" ] || [ "$PARSED_LANG" = "both" ] || [ "$PARSED_LANG" = "kh" ]; then
        SAVED_LANG="$PARSED_LANG"
      fi
    fi

    # Save initial sync_state.json if online
    if curl -fsSL --max-time 8 "$REMOTE_BASE/version.json?t=$(date +%s)" -o "$WWW_DIR/.sync_state.json" 2>/dev/null; then
      :
    elif curl -fsSL --max-time 8 "$REMOTE_RAW_BASE/version.json?t=$(date +%s)" -o "$WWW_DIR/.sync_state.json" 2>/dev/null; then
      :
    elif [ ! -f "$WWW_DIR/.sync_state.json" ]; then
      printf '{"version":45,"updatedAt":""}\n' > "$WWW_DIR/.sync_state.json"
    fi

    # 2b. Generate or auto-repair 10-year SAN TLS cert for localhost + 127.0.0.1 (works on ALL macOS LibreSSL & OpenSSL versions!)
    NEED_CERT=0
    if [ ! -f "$CERT_FILE" ] || [ ! -f "$KEY_FILE" ]; then
      NEED_CERT=1
    elif ! openssl x509 -in "$CERT_FILE" -noout -checkend 86400 >/dev/null 2>&1; then
      echo "• ២. រកឃើញ Local Certificate ចាស់/ខូច — កំពុងជួសជុលបង្កើតថ្មីស្វ័យប្រវត្តិ..."
      NEED_CERT=1
    fi
    if [ "$NEED_CERT" -eq 1 ]; then
      echo "• ២. កំពុងបង្កើត Local HTTPS Certificate សម្រាប់ប្រើ Offline..."
      rm -f "$CERT_FILE" "$KEY_FILE" 2>/dev/null || true
      CNF_TMP="/tmp/vthoeurn-openssl.$$.cnf"
      cat > "$CNF_TMP" <<'EOF'
[req]
default_bits = 2048
prompt = no
default_md = sha256
distinguished_name = dn
x509_extensions = v3_req

[dn]
CN = localhost
O = E.C.THOEURN-Q-FORMAT Local

[v3_req]
basicConstraints = critical, CA:TRUE
keyUsage = critical, digitalSignature, keyEncipherment, keyCertSign
extendedKeyUsage = serverAuth
subjectAltName = DNS:localhost, IP:127.0.0.1
EOF
      openssl req -x509 -nodes -days 3650 -newkey rsa:2048 \
        -keyout "$KEY_FILE" -out "$CERT_FILE" \
        -config "$CNF_TMP" -extensions v3_req >/dev/null 2>&1 || true
      rm -f "$CNF_TMP"
    fi

    # 2c. Trust certificate in macOS Keychain so Word/PowerPoint WKWebView accepts https://localhost:47821 offline!
    CERT_TRUSTED=0
    if [ -f "$CERT_FILE" ]; then
      if security verify-cert -c "$CERT_FILE" >/dev/null 2>&1; then
        CERT_TRUSTED=1
        echo "✓ ២. Local HTTPS Certificate ត្រូវបានអនុញ្ញាតរួចស្រេច"
      else
        echo ""
        echo "🔐 សូមបញ្ចូល Password របស់ MacBook ១ ដង ដើម្បីអនុញ្ញាតម៉ូដ Offline 100%:"
        echo "   (ពេលវាយ Password វានឹងមិនបង្ហាញតួអក្សរទេ — វាយរួចចុច Enter)"
        if [ -r /dev/tty ] && sudo security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$CERT_FILE" </dev/tty 2>/dev/null; then
          CERT_TRUSTED=1
          echo "✓ ២. បានអនុញ្ញាត Local HTTPS Certificate ក្នុង System Keychain ជោគជ័យ!"
        elif sudo -n security add-trusted-cert -d -r trustRoot -k /Library/Keychains/System.keychain "$CERT_FILE" 2>/dev/null; then
          CERT_TRUSTED=1
          echo "✓ ២. បានអនុញ្ញាត Local HTTPS Certificate ក្នុង System Keychain ជោគជ័យ!"
        elif security add-trusted-cert -r trustRoot -k "$HOME/Library/Keychains/login.keychain-db" "$CERT_FILE" 2>/dev/null; then
          CERT_TRUSTED=1
          echo "✓ ២. បានអនុញ្ញាត Local HTTPS Certificate ក្នុង Login Keychain ជោគជ័យ!"
        else
          echo "⚠ មិនបានអនុញ្ញាត Local Certificate ទេ — នឹងប្តូរទៅម៉ូដ Cloud ជំនួសវិញ!"
        fi
      fi
    fi

    # 2d. Create smart launcher (finds Python 3 anywhere on Mac; falls back to Ruby if WEBrick available)
    if [ "$CERT_TRUSTED" -eq 1 ]; then
      cat > "$APP_HOME/start-server.sh" <<'EOF'
#!/bin/bash
export VTHOEURN_HOME="$HOME/Library/Application Support/VthoeurnQuickFormat"
export VTHOEURN_PORT="47821"
for PY in /opt/homebrew/bin/python3 /usr/local/bin/python3 /Library/Frameworks/Python.framework/Versions/Current/bin/python3 /Library/Frameworks/Python.framework/Versions/3.*/bin/python3; do
  if [ -x "$PY" ] && "$PY" -c "import ssl, http.server" >/dev/null 2>&1; then
    exec "$PY" "$VTHOEURN_HOME/vthoeurn_mac_server.py"
  fi
done
if xcode-select -p >/dev/null 2>&1 && [ -x /usr/bin/python3 ] && /usr/bin/python3 -c "import ssl, http.server" >/dev/null 2>&1; then
  exec /usr/bin/python3 "$VTHOEURN_HOME/vthoeurn_mac_server.py"
fi
if [ -x /usr/bin/ruby ] && /usr/bin/ruby -r webrick -r webrick/https -e '' >/dev/null 2>&1; then
  exec /usr/bin/ruby "$VTHOEURN_HOME/vthoeurn_mac_server.rb"
fi
exit 1
EOF
      chmod +x "$APP_HOME/start-server.sh"

      # Remove legacy plist, kill any stale process hogging port 47821 & install LaunchAgent
      rm -f "$OLD_PLIST" 2>/dev/null || true
      lsof -ti :"$PORT" 2>/dev/null | xargs kill -9 2>/dev/null || true
      cat > "$AGENT_PLIST" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key>
  <string>$AGENT_LABEL</string>
  <key>ProgramArguments</key>
  <array>
    <string>/bin/bash</string>
    <string>$APP_HOME/start-server.sh</string>
  </array>
  <key>RunAtLoad</key>
  <true/>
  <key>KeepAlive</key>
  <true/>
  <key>StandardOutPath</key>
  <string>$APP_HOME/server.log</string>
  <key>StandardErrorPath</key>
  <string>$APP_HOME/server.err</string>
</dict>
</plist>
EOF

      UID_NUM="$(id -u)"
      launchctl bootout "gui/$UID_NUM/$AGENT_LABEL" >/dev/null 2>&1 || true
      launchctl unload "$AGENT_PLIST" >/dev/null 2>&1 || true
      sleep 1
      if ! launchctl bootstrap "gui/$UID_NUM" "$AGENT_PLIST" >/dev/null 2>&1; then
        launchctl load -w "$AGENT_PLIST" >/dev/null 2>&1 || true
      fi

      # Verify local HTTPS server is alive!
      for _ in 1 2 3 4 5 6 7 8; do
        if curl -fsS --max-time 2 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
          OFFLINE_READY=1
          break
        fi
        sleep 1
      done
      # Also test with -k in case macOS System trust takes 1s to propagate to curl
      if [ "$OFFLINE_READY" -eq 0 ] && curl -fsSk --max-time 2 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
        OFFLINE_READY=1
      fi
    fi
  fi
fi

if [ "$OFFLINE_READY" -eq 1 ]; then
  # Prepare active-manifest.xml inside Application Support: preserve saved language (kh/en/both) + inject real macOS version label on Ribbon!
  MAC_SHORT_VER="$(sw_vers -productVersion 2>/dev/null | awk -F. '{if ($2 != "") print $1"."$2; else print $1}')"
  SAVED_LANG="${SAVED_LANG:-kh}"
  if [ -n "$MAC_SHORT_VER" ]; then
    sed "s/id=\"B\.Os\" DefaultValue=\"[^\"]*\"/id=\"B.Os\" DefaultValue=\"macOS ${MAC_SHORT_VER}\"/" "$APP_HOME/manifest-offline.xml" > "$APP_HOME/active-manifest.xml" 2>/dev/null || cp -f "$APP_HOME/manifest-offline.xml" "$APP_HOME/active-manifest.xml"
  else
    cp -f "$APP_HOME/manifest-offline.xml" "$APP_HOME/active-manifest.xml"
  fi
  if [ "$SAVED_LANG" != "kh" ]; then
    curl -fsSk --max-time 4 "https://localhost:$PORT/api/set-lang?lang=${SAVED_LANG}&t=$(date +%s)" >/dev/null 2>&1 || true
  fi
  cp -f "$APP_HOME/active-manifest.xml" "$TMP_MANIFEST"
  echo "✓ ៣. ម៉ាស៊ីនមេ Local Offline HTTPS (https://localhost:$PORT) ដំណើរការជោគជ័យ 100%!"
  echo "✓    Auto-Sync នឹងទាញយក Update ថ្មីស្វ័យប្រវត្តិរៀងរាល់ពេលមានអ៊ីនធឺណិត!"
else
  echo "• កំពុងដំឡើងម៉ូដ Cloud (ត្រូវការអ៊ីនធឺណិត)..."
  if curl -fsSL --max-time 20 "$REMOTE_MAC_BASE/manifest.xml?t=$(date +%s)" -o "$TMP_MANIFEST" 2>/dev/null && grep -q "<OfficeApp" "$TMP_MANIFEST"; then
    echo "✓ បានទាញយក Cloud Manifest ថ្មីបំផុត"
  elif curl -fsSL --max-time 20 "https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main/mac/manifest.xml?t=$(date +%s)" -o "$TMP_MANIFEST" 2>/dev/null && grep -q "<OfficeApp" "$TMP_MANIFEST"; then
    echo "✓ បានទាញយក Cloud Manifest ពី Mirror បម្រុង"
  elif [ -f "$SCRIPT_DIR/manifest.xml" ] && grep -q "<OfficeApp" "$SCRIPT_DIR/manifest.xml"; then
    cp -f "$SCRIPT_DIR/manifest.xml" "$TMP_MANIFEST"
    echo "✓ ប្រើប្រាស់ Local Cloud Manifest"
  else
    echo "✗ មិនអាចទាញយក manifest.xml បានទេ។ សូមពិនិត្យអ៊ីនធឺណិត រួចសាកល្បងម្តងទៀត។"
    rm -f "$TMP_MANIFEST" 2>/dev/null || true
    exit 1
  fi
fi

# 3. Ensure genuine macOS sandbox containers exist if Word/PowerPoint were never opened yet
if [ -d "/Applications/Microsoft Word.app" ] && [ ! -d "$WORD_CONTAINER/Data" ]; then
  open -g -j -a "Microsoft Word" >/dev/null 2>&1 || true
  sleep 3
  osascript -e 'tell application "Microsoft Word" to quit saving no' >/dev/null 2>&1 || true
  sleep 1
fi
if [ -d "/Applications/Microsoft PowerPoint.app" ] && [ ! -d "$PPT_CONTAINER/Data" ] && [ ! -d "$PPT_CONTAINER_ALT/Data" ]; then
  open -g -j -a "Microsoft PowerPoint" >/dev/null 2>&1 || true
  for _ in 1 2 3 4 5 6 7 8 9 10; do
    [ -d "$PPT_CONTAINER/Data" ] || [ -d "$PPT_CONTAINER_ALT/Data" ] && break
    sleep 1
  done
  osascript -e 'tell application "Microsoft PowerPoint" to quit saving no' >/dev/null 2>&1 || true
  sleep 1
fi
if [ ! -d "$PPT_CONTAINER/Data" ] && [ -d "$PPT_CONTAINER_ALT/Data" ]; then
  PPT_CONTAINER="$PPT_CONTAINER_ALT"
  PPT_WEF="$PPT_CONTAINER/Data/Documents/wef"
fi

# 4. Disable OfficeWebAddinDeveloperExtras (no blank white Developer Window) & PowerPoint Khmer false-positive red spellcheck squiggles!
defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint OfficeWebAddinDeveloperExtras -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint NSAllowContinuousSpellChecking -bool false 2>/dev/null || true
defaults write com.microsoft.Powerpoint CheckSpellingAsYouType -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint NSAllowContinuousSpellChecking -bool false 2>/dev/null || true
defaults write com.microsoft.PowerPoint CheckSpellingAsYouType -bool false 2>/dev/null || true

INSTALLED_COUNT=0
TCC_BLOCKED=0

install_into_wef() {
  local app_name="$1"
  local wef_dir="$2"
  local container_dir="$3"

  local link_ok=0
  if mkdir -p "$wef_dir" 2>/dev/null; then
    if [ "$OFFLINE_READY" -eq 1 ] && [ -f "$APP_HOME/active-manifest.xml" ] && ln -f "$APP_HOME/active-manifest.xml" "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null; then
      link_ok=1
    elif cp -f "$TMP_MANIFEST" "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null; then
      link_ok=1
    fi
  fi
  if [ "$link_ok" -eq 1 ]; then
    # Remove any legacy duplicate manifest filename (same Add-in Id in 2 XMLs causes PowerPoint Mac to reject both!)
    rm -f "$wef_dir/VthoeurnQuickFormat.xml" "$wef_dir/manifest.xml" 2>/dev/null || true
    chmod 644 "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null || true
    xattr -c "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null || true
    echo "✓ បានដំឡើង E.C.THOEURN-Q-FORMAT Add-in ចូល Microsoft $app_name ជោគជ័យ!"
    INSTALLED_COUNT=$((INSTALLED_COUNT + 1))
  else
    if [ -d "$container_dir" ]; then
      echo "⚠ macOS បានប្លុកសិទ្ធិចូល Folder របស់ $app_name (TCC Privacy)"
      TCC_BLOCKED=1
    else
      echo "• រកមិនឃើញ Microsoft $app_name លើ MacBook នេះទេ (រំលង)"
    fi
  fi
}

install_into_wef "Word" "$WORD_WEF" "$WORD_CONTAINER"
install_into_wef "PowerPoint" "$PPT_WEF" "$PPT_CONTAINER"
if [ -d "$PPT_CONTAINER_ALT/Data" ] && [ "$PPT_CONTAINER_ALT" != "$PPT_CONTAINER" ]; then
  install_into_wef "PowerPoint (Alt)" "$PPT_CONTAINER_ALT/Data/Documents/wef" "$PPT_CONTAINER_ALT"
fi

# Clear stale Office Add-in WKWebView, WEF & Ribbon Icon caches so Mac Word & PowerPoint load ALL 69 brand-new Retina icons immediately!
rm -rf "$WORD_CONTAINER/Data/Library/Caches/com.microsoft.Word/WebKit" "$WORD_CONTAINER/Data/Library/Caches/Microsoft" "$WORD_CONTAINER/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONTAINER/Data/Library/Caches/com.microsoft.Powerpoint/WebKit" "$PPT_CONTAINER/Data/Library/Caches/Microsoft" "$PPT_CONTAINER/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$PPT_CONTAINER_ALT/Data/Library/Caches/com.microsoft.PowerPoint/WebKit" "$PPT_CONTAINER_ALT/Data/Library/Caches/Microsoft" "$PPT_CONTAINER_ALT/Data/Library/Application Support/Microsoft/Office/16.0/Wef/"* 2>/dev/null || true
rm -rf "$HOME/Library/Group Containers/UBF8T346G9.Office/Wef/"* 2>/dev/null || true
rm -f "$TMP_MANIFEST" 2>/dev/null || true

# Auto-verify Offline HTTPS taskpane + Ribbon icons + WEF XML & auto-repair once if needed
if [ "$OFFLINE_READY" -eq 1 ]; then
  if ! curl -fsSk --max-time 3 "https://localhost:$PORT/assets/ribbon/r_thesis_32.png" -o /dev/null 2>/dev/null || \
     ! curl -fsSk --max-time 3 "https://localhost:$PORT/commands.html" 2>/dev/null | grep -qi "E\.C\.THOEURN" || \
     ! curl -fsSk --max-time 3 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
    echo "• កំពុងជួសជុលស្វ័យប្រវត្តិ (Restart Local Offline Server)..."
    lsof -ti :"$PORT" 2>/dev/null | xargs kill -9 2>/dev/null || true
    sleep 1
    launchctl kickstart -k "gui/$(id -u)/$AGENT_LABEL" >/dev/null 2>&1 || launchctl load -w "$AGENT_PLIST" >/dev/null 2>&1 || true
    sleep 2
  fi
  if curl -fsSk --max-time 3 "https://localhost:$PORT/assets/ribbon/r_thesis_32.png" -o /dev/null 2>/dev/null && \
     curl -fsSk --max-time 3 "https://localhost:$PORT/api/health" 2>/dev/null | grep -q '"ok"'; then
    echo "✓ ផ្ទៀងផ្ទាត់ Local Server + និមិត្តសញ្ញា Ribbon លើ https://localhost:$PORT ដំណើរការ 100%!"
  fi
fi

echo ""
if [ "$INSTALLED_COUNT" -gt 0 ]; then
  echo "============================================================"
  if [ "$OFFLINE_READY" -eq 1 ]; then
    echo "🎉 ដំឡើង E.C.THOEURN-Q-FORMAT Mac Offline + Auto-Sync ជោគជ័យ ១០០%!"
    echo "   • បិទ Wi-Fi ក៏នៅតែប្រើបានពេញលេញ (100% Offline Ready)"
    echo "   • ពេលមានអ៊ីនធឺណិត វា Auto-Sync ទាញយក Update ថ្មីស្វ័យប្រវត្តិ"
  else
    echo "🎉 ដំឡើង E.C.THOEURN-Q-FORMAT ជោគជ័យ ១០០%!"
  fi
  echo "   • សូមបើក Microsoft Word ឬ PowerPoint ឡើងវិញ"
  echo "   • ចុចប៊ូតុង «E.C.THOEURN-Q-FORMAT» នៅលើផ្ទាំង Home ឬ Insert -> My Add-ins"
  echo "============================================================"
  if command -v osascript >/dev/null 2>&1; then
    if [ "$OFFLINE_READY" -eq 1 ]; then
      osascript -e 'display dialog "ដំឡើង E.C.THOEURN-Q-FORMAT Mac Offline + Auto-Sync V1.2.1 ជោគជ័យ!\n\n• ប្រើបាន 100% ទោះគ្មានអ៊ីនធឺណិត (Offline)\n• ពេលមានអ៊ីនធឺណិត Auto-Sync ស្វ័យប្រវត្តិ\n\nសូមបើក Word ឬ PowerPoint ឡើងវិញ!" with title "E.C.THOEURN-Q-FORMAT" buttons {"OK"} default button 1' >/dev/null 2>&1 || true
    else
      osascript -e 'display dialog "ដំឡើង E.C.THOEURN-Q-FORMAT ជោគជ័យ!\n\nសូមបើក Word ឬ PowerPoint ឡើងវិញ!" with title "E.C.THOEURN-Q-FORMAT" buttons {"OK"} default button 1' >/dev/null 2>&1 || true
    fi
  fi
else
  echo "============================================================"
  if [ "$TCC_BLOCKED" -eq 1 ]; then
    echo "⚠ macOS ត្រូវការសិទ្ធិ «Full Disk Access» សម្រាប់ Terminal៖"
    echo "   ១. កំពុងបើក System Settings -> Privacy & Security -> Full Disk Access ជូនអ្នក..."
    echo "   ២. បើក (Turn ON) សម្រាប់ Terminal"
    echo "   ៣. បិទ Terminal ហើយរត់កូដដំឡើងម្តងទៀត!"
    open "x-apple.systempreferences:com.apple.preference.security?Privacy_AllFiles" 2>/dev/null || true
  else
    echo "⚠ សូមបើក Microsoft Word ឬ PowerPoint ១ ដងសិន រួចចុច Install-Mac.command ម្តងទៀត។"
  fi
  echo "============================================================"
  exit 1
fi
