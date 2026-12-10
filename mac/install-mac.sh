#!/bin/bash

REMOTE_MANIFEST="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/manifest.xml"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd || pwd)"
WORD_CONTAINER="$HOME/Library/Containers/com.microsoft.Word"
PPT_CONTAINER="$HOME/Library/Containers/com.microsoft.Powerpoint"
PPT_CONTAINER_ALT="$HOME/Library/Containers/com.microsoft.PowerPoint"
WORD_WEF="$WORD_CONTAINER/Data/Documents/wef"
PPT_WEF="$PPT_CONTAINER/Data/Documents/wef"

echo "============================================================"
echo "  V-thoeurn (Quick Format) — MacBook One-Time Installer"
echo "  ដំឡើងតែម្តងគត់ • Auto-Update ស្វ័យប្រវត្តិរហូត (Word & PowerPoint)"
echo "============================================================"
echo ""

# 1. Fetch latest valid manifest.xml from GitHub Pages (or local fallback)
TMP_FILE="/tmp/vthoeurn-quick-format.$$.xml"
if curl -fsSL --max-time 20 "$REMOTE_MANIFEST?t=$(date +%s)" -o "$TMP_FILE" 2>/dev/null && grep -q "<OfficeApp" "$TMP_FILE"; then
  echo "✓ ១. បានទាញយក Manifest ថ្មីបំផុតពី Cloud (Auto-Update Ready)"
elif [ -f "$SCRIPT_DIR/manifest.xml" ] && grep -q "<OfficeApp" "$SCRIPT_DIR/manifest.xml"; then
  cp "$SCRIPT_DIR/manifest.xml" "$TMP_FILE"
  echo "✓ ១. ប្រើប្រាស់ Manifest ក្នុងម៉ាស៊ីន (Local Manifest)"
else
  echo "✗ មិនអាចទាញយក manifest.xml បានទេ។ សូមពិនិត្យអ៊ីនធឺណិត រួចសាកល្បងម្តងទៀត។"
  rm -f "$TMP_FILE" 2>/dev/null || true
  exit 1
fi

# 2. Gracefully quit running Word / PowerPoint first (asks to save unsaved docs; prevents Office overwriting WEF state!)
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
  for _ in 1 2 3 4 5 6; do
    pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1 || break
    sleep 1
  done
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
  sleep 3
  osascript -e 'tell application "Microsoft PowerPoint" to quit saving no' >/dev/null 2>&1 || true
  sleep 1
fi
if [ ! -d "$PPT_CONTAINER/Data" ] && [ -d "$PPT_CONTAINER_ALT/Data" ]; then
  PPT_CONTAINER="$PPT_CONTAINER_ALT"
  PPT_WEF="$PPT_CONTAINER/Data/Documents/wef"
fi

# 4. Enable Office Web Add-in Developer Sideloading flags
defaults write com.microsoft.Word OfficeWebAddinDeveloperExtras -bool true 2>/dev/null || true
defaults write com.microsoft.Powerpoint OfficeWebAddinDeveloperExtras -bool true 2>/dev/null || true

INSTALLED_COUNT=0
TCC_BLOCKED=0

install_into_wef() {
  local app_name="$1"
  local wef_dir="$2"
  local container_dir="$3"

  if mkdir -p "$wef_dir" 2>/dev/null && cp -f "$TMP_FILE" "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null; then
    chmod 644 "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null || true
    xattr -c "$wef_dir/vthoeurn-quick-format.xml" 2>/dev/null || true
    # Clear ONLY HTTP/WebKit asset cache (NEVER delete Office/16.0/Wef trust DB!)
    rm -rf "$container_dir/Data/Library/Caches/"*/WebKit 2>/dev/null || true
    rm -rf "$container_dir/Data/Library/Caches/WebKit" 2>/dev/null || true
    echo "✓ បានដំឡើងចូល $app_name ជោគជ័យ ($wef_dir)"
    INSTALLED_COUNT=$((INSTALLED_COUNT + 1))
  else
    TCC_BLOCKED=1
    echo "⚠ macOS បានទាមទារសិទ្ធិថត $app_name (សូមចុច Allow បើមានផ្ទាំងសួរ)"
  fi
}

if [ -d "/Applications/Microsoft Word.app" ] || [ -d "$WORD_CONTAINER" ]; then
  install_into_wef "Microsoft Word" "$WORD_WEF" "$WORD_CONTAINER"
fi
if [ -d "/Applications/Microsoft PowerPoint.app" ] || [ -d "$PPT_CONTAINER" ]; then
  install_into_wef "Microsoft PowerPoint" "$PPT_WEF" "$PPT_CONTAINER"
fi

# Fallback if macOS Sonoma/Sequoia Privacy blocked Terminal from writing directly to Containers
if [ "$INSTALLED_COUNT" -eq 0 ] || [ "$TCC_BLOCKED" -eq 1 ]; then
  FALLBACK_XML="$HOME/Downloads/vthoeurn-quick-format.xml"
  cp -f "$TMP_FILE" "$FALLBACK_XML" 2>/dev/null || true
  xattr -c "$FALLBACK_XML" 2>/dev/null || true
  if [ "$INSTALLED_COUNT" -eq 0 ]; then
    echo ""
    echo "============================================================"
    echo "⚠ macOS Privacy បានបិទ Terminal មិនឲ្យសរសេរចូលថត Word ផ្ទាល់!"
    echo "ដំណោះស្រាយងាយបំផុត (១០ វិនាទី)៖"
    echo "  1. បើក System Settings → Privacy & Security → App Management (ឬ Full Disk Access)"
    echo "     រួចបើកកុងតាក់ឲ្យ Terminal រួច Run កូដនេះម្តងទៀត"
    echo "  ឬ អូសឯកសារ ~/Downloads/vthoeurn-quick-format.xml ចូលថត wef ដែលបើកជូនភ្លាមៗនេះ!"
    echo "============================================================"
    open "$HOME/Downloads" >/dev/null 2>&1 || true
    open "$WORD_CONTAINER/Data/Documents" >/dev/null 2>&1 || true
  fi
fi

rm -f "$TMP_FILE" 2>/dev/null || true

# Clean up any legacy localhost LaunchAgent
PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"
if [ -f "$PLIST" ]; then
  launchctl unload "$PLIST" 2>/dev/null || true
  rm -f "$PLIST" 2>/dev/null || true
fi

echo ""
echo "============================================================"
echo "  ✓ ដំឡើងជោគជ័យ 100%! (ដំឡើងតែម្តង • Auto-Update រហូត!)"
echo "============================================================"
echo "របៀបបើកឲ្យលោតលើ Home Tab (ធ្វើតែម្តងគត់លើកដំបូង)៖"
echo "  1. បើក Microsoft Word (កំពុងបើកជូនស្វ័យប្រវត្តិ...) → បង្កើត Blank Document"
echo "  2. ចុចប៊ូតុង 'Add-ins' លើ Home Tab (ឬ Insert → Add-ins → My Add-ins)"
echo "  3. ចុចលើ 'V-thoeurn (Quick Format)' → ប៊ូតុង 'Quick Format' នឹងលោតជាប់លើ Home Tab រហូត!"
echo "  4. ពេលមាន Update ថ្មី (v24, v25...) កម្មវិធីនឹង Auto-Update ដោយស្វ័យប្រវត្តិ 100%!"
echo ""

# Automatically open Microsoft Word so the user sees it right away
if [ -d "/Applications/Microsoft Word.app" ] && [ "$INSTALLED_COUNT" -gt 0 ]; then
  open -a "Microsoft Word" >/dev/null 2>&1 || true
fi

if command -v osascript >/dev/null 2>&1 && [ "$INSTALLED_COUNT" -gt 0 ]; then
  osascript -e 'display dialog "ដំឡើង V-thoeurn (Quick Format) ជោគជ័យ 100%!\n\nសម្រាប់លើកដំបូង (ធ្វើតែ ១ ដងគត់)៖\n1. ក្នុង Word សូមបើក Blank Document\n2. ចុចប៊ូតុង Add-ins លើ Home Tab (ឬ Insert → Add-ins → My Add-ins)\n3. ចុចលើ V-thoeurn (Quick Format) → ប៊ូតុង Quick Format នឹងលោតជាប់លើ Home Tab និង Auto-Update ស្វ័យប្រវត្តិរហូត!" with title "V-thoeurn (Quick Format)" buttons {"យល់ព្រម (OK)"} default button 1' >/dev/null 2>&1 || true
fi
