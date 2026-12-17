# E.C.THOEURN-Q-FORMAT - Windows Add-in Diagnostic Check (Word & PowerPoint)
# Usage: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/check-win.ps1 | iex

$ErrorActionPreference = "Continue"

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT - Add-in Diagnostic Check (Windows)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

$issues = New-Object System.Collections.ArrayList

function Add-Issue {
    param([string]$Msg)
    [void]$issues.Add($Msg)
    Write-Host ("  [FAIL] " + $Msg) -ForegroundColor Red
}

function Write-Ok {
    param([string]$Msg)
    Write-Host ("  [OK]   " + $Msg) -ForegroundColor Green
}

function Write-Warn {
    param([string]$Msg)
    Write-Host ("  [WARN] " + $Msg) -ForegroundColor Yellow
}

# 1. Environment & .NET 4.x Check
Write-Host ""
Write-Host "[1/6] System & Runtime:" -ForegroundColor White
Write-Host ("  User    : " + $env:USERDOMAIN + "\" + $env:USERNAME)
Write-Host ("  OS Arch : " + $(if ([Environment]::Is64BitOperatingSystem) { "64-bit" } else { "32-bit" }) + " | PS Arch: " + $(if ([IntPtr]::Size -eq 8) { "64-bit" } else { "32-bit" }))
$netRel = $null
try {
    $netRel = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -ErrorAction SilentlyContinue).Release
} catch {}
if ($netRel -and $netRel -ge 378389) {
    Write-Ok (".NET Framework 4.5+ installed (Release=" + $netRel + ")")
} else {
    Add-Issue ".NET Framework 4.5+ not found (required for Office COM Add-in)."
}

# 2. DLL Files & Mark-of-the-Web Check
Write-Host ""
Write-Host "[2/6] Add-in DLL Files:" -ForegroundColor White
$publicDir = "C:\Users\Public\VthoeurnQuickFormat"
$localDir = Join-Path $env:LOCALAPPDATA "VthoeurnQuickFormat"
$installDir = $null
if ((Test-Path $publicDir) -and ((Get-ChildItem -Path $publicDir -Filter "*.dll" -ErrorAction SilentlyContinue).Count -gt 0)) {
    $installDir = $publicDir
} elseif (Test-Path $localDir) {
    $installDir = $localDir
} elseif (Test-Path $publicDir) {
    $installDir = $publicDir
} else {
    $installDir = $publicDir
}
if (Test-Path $installDir) {
    Write-Ok ("Install folder exists: " + $installDir)
    $wDlls = Get-ChildItem -Path $installDir -Filter "QuickFormatWordAddin_*.dll" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending
    $pDlls = Get-ChildItem -Path $installDir -Filter "VthoeurnPptAddin_*.dll" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending
    if ($wDlls) {
        $f = $wDlls[0]
        $blocked = Test-Path -LiteralPath ($f.FullName + ":Zone.Identifier") -ErrorAction SilentlyContinue
        if ($blocked) { Add-Issue ("Word DLL is blocked by Windows SmartScreen (Zone.Identifier): " + $f.Name) }
        else { Write-Ok ("Word DLL: " + $f.Name + " (" + [math]::Round($f.Length / 1KB, 1) + " KB)") }
    } else {
        Add-Issue ("QuickFormatWordAddin DLL not found in " + $installDir)
    }
    if ($pDlls) {
        $f = $pDlls[0]
        $blocked = Test-Path -LiteralPath ($f.FullName + ":Zone.Identifier") -ErrorAction SilentlyContinue
        if ($blocked) { Add-Issue ("PowerPoint DLL is blocked by Windows SmartScreen (Zone.Identifier): " + $f.Name) }
        else { Write-Ok ("PowerPoint DLL: " + $f.Name + " (" + [math]::Round($f.Length / 1KB, 1) + " KB)") }
    } else {
        Add-Issue ("VthoeurnPptAddin DLL not found in " + $installDir)
    }
} else {
    Add-Issue ("Install folder missing: " + $publicDir + " (or " + $localDir + ")")
}

# 3. Registry CLSID & Office Addins (Both 64-bit and 32-bit Views)
Write-Host ""
Write-Host "[3/6] COM CLSID & Office Addins Registry (64-bit & 32-bit Views):" -ForegroundColor White
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) {
    $views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)
}

$targets = @(
    @{ App = "Word"; ProgId = "QuickFormatWordAddin.Connect"; Clsid = "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" },
    @{ App = "PowerPoint"; ProgId = "VthoeurnPptAddin.Connect"; Clsid = "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" }
)

foreach ($v in $views) {
    $vName = $v.ToString()
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $v)
    foreach ($t in $targets) {
        $inproc = $hkcu.OpenSubKey("Software\Classes\CLSID\" + $t.Clsid + "\InprocServer32")
        if ($inproc) {
            $cb = [string]$inproc.GetValue("CodeBase")
            $localPath = ""
            if ($cb -match "^file:///") {
                $localPath = ($cb.Substring(8) -replace "/", "\")
            } else {
                try { $localPath = ([System.Uri]$cb).LocalPath } catch {}
            }
            if ($cb -match "%20") {
                Add-Issue ($vName + " " + $t.App + " CLSID CodeBase contains URL-encoded %20 (causes 0x80070002 on spaced usernames): " + $cb)
            } elseif ($localPath -and (Test-Path -LiteralPath $localPath)) {
                Write-Ok ($vName + " " + $t.App + " CLSID -> " + (Split-Path $localPath -Leaf))
            } else {
                Add-Issue ($vName + " " + $t.App + " CLSID CodeBase points to missing file: " + $cb)
            }
            $inproc.Close()
        } else {
            Add-Issue ($vName + " " + $t.App + " CLSID missing (" + $t.Clsid + ")")
        }

        $addKey = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $t.App + "\Addins\" + $t.ProgId)
        if ($addKey) {
            $lb = $addKey.GetValue("LoadBehavior")
            if ($lb -eq 3) {
                Write-Ok ($vName + " " + $t.App + " Addin LoadBehavior = 3 (Auto-Load)")
            } else {
                Add-Issue ($vName + " " + $t.App + " Addin LoadBehavior = " + $lb + " (must be 3!)")
            }
            $addKey.Close()
        } else {
            Add-Issue ($vName + " " + $t.App + " Addins registry key missing")
        }
    }
    $hkcu.Close()
}

# 4. Office Resiliency DisabledItems & Trust Center Security Check
Write-Host ""
Write-Host "[4/6] Office DisabledItems & Trust Center Security:" -ForegroundColor White
$blockedFound = $false
foreach ($v in $views) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $v)
    foreach ($ver in @("14.0", "15.0", "16.0")) {
        foreach ($app in @("Word", "PowerPoint")) {
            foreach ($sub in @("DisabledItems", "CrashingAddinList")) {
                $rk = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $ver + "\" + $app + "\Resiliency\" + $sub)
                if ($rk) {
                    foreach ($vn in $rk.GetValueNames()) {
                        $val = $rk.GetValue($vn)
                        $txt = ""
                        if ($val -is [byte[]]) { $txt = ([System.Text.Encoding]::Unicode.GetString($val) -replace "`0", "") }
                        else { $txt = [string]$val }
                        if ($txt -match "quickformat|vthoeurn|thoeurn|mscoree") {
                            Add-Issue ($v.ToString() + " Office " + $ver + " " + $app + " has blocked entry in " + $sub)
                            $blockedFound = $true
                        }
                    }
                    $rk.Close()
                }
            }
            $secK = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $ver + "\" + $app + "\Security")
            if ($secK) {
                $da = $secK.GetValue("DisableAllAddins")
                $rs = $secK.GetValue("RequireAddinSig")
                if ($da -eq 1) { Add-Issue ($v.ToString() + " Office " + $ver + " " + $app + " Security\DisableAllAddins = 1 (All Add-ins disabled!)"); $blockedFound = $true }
                if ($rs -eq 1) { Add-Issue ($v.ToString() + " Office " + $ver + " " + $app + " Security\RequireAddinSig = 1 (Blocks unsigned Add-ins!)"); $blockedFound = $true }
                $secK.Close()
            }
        }
    }
    $hkcu.Close()
}
# Check Group Policy locks
foreach ($ver in @("14.0", "15.0", "16.0")) {
    foreach ($app in @("Word", "PowerPoint")) {
        $pol = Get-ItemProperty ("HKLM:\SOFTWARE\Policies\Microsoft\Office\" + $ver + "\" + $app + "\Security") -ErrorAction SilentlyContinue
        if ($pol) {
            if ($pol.DisableAllAddins -eq 1) { Add-Issue ("IT Group Policy locks DisableAllAddins=1 on " + $app + " " + $ver); $blockedFound = $true }
            if ($pol.RequireAddinSig -eq 1) { Add-Issue ("IT Group Policy locks RequireAddinSig=1 on " + $app + " " + $ver); $blockedFound = $true }
        }
    }
}
if (-not $blockedFound) { Write-Ok "No DisabledItems or Trust Center blocks detected" }

# 5. Running Office Processes Check
Write-Host ""
Write-Host "[5/6] Running Office Processes:" -ForegroundColor White
$wProcs = Get-Process WINWORD -ErrorAction SilentlyContinue
$pProcs = Get-Process POWERPNT -ErrorAction SilentlyContinue
if ($wProcs) { Write-Warn ("WINWORD.EXE is running (" + $wProcs.Count + " process) - close & reopen Word to reload Add-in") }
else { Write-Ok "No background WINWORD.EXE blocking reload" }
if ($pProcs) { Write-Warn ("POWERPNT.EXE is running (" + $pProcs.Count + " process) - close & reopen PowerPoint to reload Add-in") }
else { Write-Ok "No background POWERPNT.EXE blocking reload" }

# 6. Summary & Recommendation
Write-Host ""
Write-Host "[6/6] Summary:" -ForegroundColor White
if ($issues.Count -eq 0) {
    Write-Host "  ALL CHECKS PASSED! Restart Microsoft Word & PowerPoint to see E.C.THOEURN-Q-FORMAT." -ForegroundColor Green
} else {
    Write-Host ("  Found " + $issues.Count + " issue(s). Run the 1-line Repair command to fix automatically:") -ForegroundColor Red
    Write-Host "  irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/fix-win.ps1 | iex" -ForegroundColor Yellow
}
Write-Host "============================================================" -ForegroundColor Cyan
