#!/usr/bin/env bash
# E.C.THOEURN-Q-FORMAT - Windows Installer via Git Bash / MSYS2 / WSL
# Usage: curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.sh | bash

set -euo pipefail

PS_URL="https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.ps1"
PS_MIRROR="https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main/win/install-win.ps1"
PS_BIN=""

if command -v powershell.exe >/dev/null 2>&1; then
  PS_BIN="powershell.exe"
elif [ -x "/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe" ]; then
  PS_BIN="/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
elif [ -x "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe" ]; then
  PS_BIN="/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
elif command -v pwsh.exe >/dev/null 2>&1; then
  PS_BIN="pwsh.exe"
else
  echo "ERROR: powershell.exe not found. Please run this command inside Windows (Git Bash / PowerShell / WSL)."
  exit 1
fi

TMP_PS1="$(mktemp "${TMPDIR:-/tmp}/vthoeurn-install-win.XXXXXX.ps1")"
trap 'rm -f "$TMP_PS1" 2>/dev/null || true' EXIT

echo "-> Downloading Windows PowerShell Auto-Heal installer (v43)..."
TS_NOW="$(date +%s)"
if ! curl -fsSL --retry 2 "${PS_URL}?t=${TS_NOW}" -o "$TMP_PS1" 2>/dev/null || [ ! -s "$TMP_PS1" ]; then
  curl -fsSL --retry 2 "${PS_MIRROR}?t=${TS_NOW}" -o "$TMP_PS1"
fi

WIN_PS1="$TMP_PS1"
if command -v cygpath >/dev/null 2>&1; then
  WIN_PS1="$(cygpath -w "$TMP_PS1")"
elif command -v wslpath >/dev/null 2>&1; then
  WIN_PS1="$(wslpath -w "$TMP_PS1")"
fi

"$PS_BIN" -NoProfile -ExecutionPolicy Bypass -File "$WIN_PS1"
