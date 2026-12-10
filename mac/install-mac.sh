#!/bin/bash
set -e

REMOTE_MANIFEST="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/mac/manifest.xml"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd || pwd)"
WORD_WEF="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
PPT_WEF="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef"

echo "============================================================"
echo "  V-thoeurn (Quick Format) — MacBook Easy Installer"
echo "  ដំឡើងសម្រាប់ Microsoft Word & PowerPoint លើ MacBook"
echo "============================================================"
echo ""

TMP_FILE="/tmp/vthoeurn-quick-format.$$.xml"
if curl -fsSL --max-time 15 "$REMOTE_MANIFEST?t=$(date +%s)" -o "$TMP_FILE" 2>/dev/null && grep -q "OfficeApp" "$TMP_FILE"; then
  echo "✓ បានទាញយក Manifest ថ្មីបំផុតពី Cloud (Auto-Update Ready)"
elif [ -f "$SCRIPT_DIR/manifest.xml" ]; then
  cp "$SCRIPT_DIR/manifest.xml" "$TMP_FILE"
  echo "✓ ប្រើប្រាស់ Manifest ក្នុងថតម៉ាស៊ីន (Local Manifest)"
else
  echo "✗ មិនអាចទាញយក manifest.xml បានទេ។ សូមពិនិត្យអ៊ីនធឺណិត រួចសាកល្បងម្តងទៀត។"
  exit 1
fi

# 1. Install into Microsoft Word WEF folder
mkdir -p "$WORD_WEF"
cp -f "$TMP_FILE" "$WORD_WEF/vthoeurn-quick-format.xml"
xattr -d com.apple.quarantine "$WORD_WEF/vthoeurn-quick-format.xml" 2>/dev/null || true
echo "✓ ១. ដំឡើងចូល Microsoft Word រួចរាល់"

# 2. Install into Microsoft PowerPoint WEF folder
mkdir -p "$PPT_WEF"
cp -f "$TMP_FILE" "$PPT_WEF/vthoeurn-quick-format.xml"
xattr -d com.apple.quarantine "$PPT_WEF/vthoeurn-quick-format.xml" 2>/dev/null || true
echo "✓ ២. ដំឡើងចូល Microsoft PowerPoint រួចរាល់"

rm -f "$TMP_FILE"

# 3. Clear old Office WebView / WEF cache so latest version loads immediately
rm -rf "$HOME/Library/Containers/com.microsoft.Word/Data/Library/Caches/com.microsoft.Word/WebKit" 2>/dev/null || true
rm -rf "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Library/Caches/com.microsoft.Powerpoint/WebKit" 2>/dev/null || true
rm -rf "$HOME/Library/Containers/com.microsoft.Word/Data/Library/Application Support/Microsoft/Office/16.0/Wef" 2>/dev/null || true
rm -rf "$HOME/Library/Containers/com.microsoft.Powerpoint/Data/Library/Application Support/Microsoft/Office/16.0/Wef" 2>/dev/null || true
echo "✓ ៣. សម្អាត Cache ចាស់របស់ Word & PowerPoint រួចរាល់"

# 4. Clean up legacy localhost LaunchAgent if previously installed
PLIST="$HOME/Library/LaunchAgents/com.vthoeurn.quickformat.plist"
if [ -f "$PLIST" ]; then
  launchctl unload "$PLIST" 2>/dev/null || true
  rm -f "$PLIST"
  echo "✓ ៤. សម្អាត Server ចាស់រួចរាល់"
fi

echo ""
echo "============================================================"
echo "  ដំឡើងជោគជ័យ 100%! (Installation Complete!)"
echo "============================================================"
echo "របៀបបើកប្រើប្រាស់៖"
echo "  1. បិទ-បើក Microsoft Word ឬ PowerPoint ឡើងវិញ"
echo "  2. ចូល Home Tab -> ចុច 'Quick Format' (ឬ Insert -> Add-ins -> My Add-ins)"
echo "  3. ក្នុង Word មាន Coverbook 70 ម៉ូដ • ក្នុង PowerPoint មាន គំរូ Slide 100 ម៉ូដ!"
echo ""

# Show friendly native macOS completion alert (non-blocking)
if command -v osascript >/dev/null 2>&1; then
  osascript -e 'display dialog "ដំឡើង V-thoeurn (Quick Format) លើ MacBook ជោគជ័យ!\n\nសូមបិទ-បើក Microsoft Word ឬ PowerPoint ឡើងវិញ រួចចុចប៊ូតុង Quick Format លើ Home Tab (ឬ Insert → Add-ins → My Add-ins)។" with title "V-thoeurn (Quick Format)" buttons {"យល់ព្រម (OK)"} default button 1' >/dev/null 2>&1 || true
fi
