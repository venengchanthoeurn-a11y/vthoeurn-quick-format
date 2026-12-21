# E.C.THOEURN-Q-FORMAT - Unconditional Windows Add-in Repair (Word & PowerPoint)
# Forces E.C.THOEURN-Q-FORMAT to load cleanly in BOTH Microsoft Word & PowerPoint (32-bit & 64-bit Office 2010-365)
# Usage: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/fix-win.ps1 | iex

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch {}
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288 } catch {}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT - Unconditional Fix (Word & PPT)" -ForegroundColor Cyan
Write-Host "  Fixes LoadBehavior, DisabledItems, 32/64-bit, Trust Center" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

$remoteBase   = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
$remoteMirror = "https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main"
$localApp = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [Environment]::GetFolderPath("LocalApplicationData") }
$installDir = Join-Path $localApp "VthoeurnQuickFormat"
$candidates = @()
$publicRoot = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
if ($publicRoot -and ($publicRoot -notmatch " ") -and ($publicRoot -notmatch "[^\x00-\x7F]")) {
    $candidates += (Join-Path $publicRoot "VthoeurnQuickFormat")
}
$candidates += "C:\VthoeurnQuickFormat"
foreach ($candDir in $candidates) {
    try {
        if (-not (Test-Path $candDir)) { New-Item -Path $candDir -ItemType Directory -Force | Out-Null }
        $probe = Join-Path $candDir (".probe_" + [Guid]::NewGuid().ToString("N") + ".tmp")
        [System.IO.File]::WriteAllText($probe, "ok")
        Remove-Item $probe -Force -ErrorAction SilentlyContinue
        $installDir = $candDir
        break
    } catch {}
}
if (-not (Test-Path $installDir)) { New-Item -Path $installDir -ItemType Directory -Force | Out-Null }
$ts = [int64](([DateTime]::UtcNow - [DateTime]"1970-01-01T00:00:00Z").TotalSeconds)

# 1. Stop hidden ghost WINWORD/POWERPNT processes & gracefully close open Office apps so DLLs & Registry reload cleanly
Write-Host "[1/6] Checking running Word & PowerPoint processes..." -ForegroundColor Yellow
foreach ($procName in @("WINWORD", "POWERPNT")) {
    $procs = Get-Process -Name $procName -ErrorAction SilentlyContinue
    if ($procs) {
        Write-Host ("  -> Closing " + $procName + " so the repaired Add-in can load cleanly...") -ForegroundColor DarkYellow
        foreach ($p in $procs) {
            try {
                if ($p.MainWindowHandle -ne [IntPtr]::Zero) { [void]$p.CloseMainWindow() }
            } catch {}
        }
        Start-Sleep -Milliseconds 1500
        $still = Get-Process -Name $procName -ErrorAction SilentlyContinue
        foreach ($p in $still) {
            if ($p.MainWindowHandle -eq [IntPtr]::Zero) {
                try { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue } catch {}
            } else {
                Write-Host ("  -> Please save & close open " + $procName + " window, then reopen it after repair finishes.") -ForegroundColor Yellow
            }
        }
    }
}

function New-FixWebClient {
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("User-Agent", "ECThoeurnQFormat-WinFix/43")
    $wc.Headers.Add("Cache-Control", "no-cache")
    try {
        $wc.Proxy = [System.Net.WebRequest]::GetSystemWebProxy()
        $wc.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    } catch {}
    return $wc
}

function Remove-MotwFile {
    param([string]$FilePath)
    try { if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -Path $FilePath -ErrorAction SilentlyContinue } } catch {}
    try {
        $z = $FilePath + ":Zone.Identifier"
        if (Test-Path -LiteralPath $z -ErrorAction SilentlyContinue) { Remove-Item -LiteralPath $z -Force -ErrorAction SilentlyContinue }
    } catch {}
}

# 2. Ensure canonical Word & PowerPoint DLLs exist locally (auto-download if missing or damaged)
Write-Host "[2/6] Verifying Add-in DLL files..." -ForegroundColor Yellow
$meta = $null
foreach ($mb in @($remoteBase, $remoteMirror)) {
    try {
        $wc = New-FixWebClient
        $mTxt = $wc.DownloadString($mb + "/version.json?t=" + $ts)
        $wc.Dispose()
        if ($mTxt -and $mTxt.Length -gt 0 -and [int]$mTxt[0] -eq 0xFEFF) { $mTxt = $mTxt.Substring(1) }
        if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) {
            $meta = $mTxt | ConvertFrom-Json
            $remoteBase = $mb
            break
        }
    } catch {}
}

$ver = if ($meta -and $meta.version) { $meta.version } else { 43 }
$wDllName = if ($meta -and $meta.wordDllName) { [string]$meta.wordDllName } else { "QuickFormatWordAddin_v" + $ver + ".dll" }
$pDllName = if ($meta -and $meta.pptDllName) { [string]$meta.pptDllName } else { "VthoeurnPptAddin_v" + $ver + ".dll" }
$wUrl = if ($meta -and $meta.wordDllUrl) { [string]$meta.wordDllUrl } else { $remoteBase + "/win/" + $wDllName }
$pUrl = if ($meta -and $meta.pptDllUrl) { [string]$meta.pptDllUrl } else { $remoteBase + "/win/" + $pDllName }
$wSha = if ($meta -and $meta.wordDllSha256) { [string]$meta.wordDllSha256 } else { "" }
$pSha = if ($meta -and $meta.pptDllSha256) { [string]$meta.pptDllSha256 } else { "" }

function Get-FixSha256Hex {
    param([string]$FilePath)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($FilePath)
    try { return ([BitConverter]::ToString($sha.ComputeHash($fs)) -replace "-", "").ToLowerInvariant() }
    finally { $fs.Dispose(); $sha.Dispose() }
}

function Ensure-Dll {
    param([string]$FileName, [string]$Url, [string]$ExpectedSha, [string]$Pattern)
    $target = Join-Path $installDir $FileName
    $needDownload = (-not (Test-Path $target)) -or ((Get-Item $target).Length -lt 50000)
    if (-not $needDownload -and -not [string]::IsNullOrEmpty($ExpectedSha)) {
        try {
            if ((Get-FixSha256Hex -FilePath $target) -ne $ExpectedSha.ToLowerInvariant()) {
                $needDownload = $true
            }
        } catch { $needDownload = $true }
    }
    if ($needDownload) {
        $downloaded = $false
        $urls = @($Url, ($remoteMirror + "/win/" + $FileName))
        foreach ($u in $urls) {
            try {
                Write-Host ("  -> Downloading latest verified " + $FileName + "...") -ForegroundColor Cyan
                $tmp = $target + "." + $ts + ".tmp"
                $wc = New-FixWebClient
                $wc.DownloadFile($u + "?t=" + $ts, $tmp)
                $wc.Dispose()
                Remove-MotwFile -FilePath $tmp
                if ((Get-Item $tmp).Length -ge 50000 -and ([string]::IsNullOrEmpty($ExpectedSha) -or (Get-FixSha256Hex -FilePath $tmp) -eq $ExpectedSha.ToLowerInvariant())) {
                    try {
                        Move-Item -Path $tmp -Destination $target -Force -ErrorAction Stop
                    } catch {
                        $stDir = Join-Path $installDir ("stage_" + $ts)
                        New-Item -Path $stDir -ItemType Directory -Force | Out-Null
                        $alt = Join-Path $stDir $FileName
                        Move-Item -Path $tmp -Destination $alt -Force
                        $target = $alt
                    }
                    $downloaded = $true
                    break
                }
                Remove-Item $tmp -Force -ErrorAction SilentlyContinue
            } catch {}
        }
        if (-not $downloaded) {
            # Offline fallback: use newest existing local DLL
            $existing = Get-ChildItem -Path $installDir -Filter $Pattern -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($existing) { $target = $existing.FullName }
            else { throw ("Missing DLL and offline download failed for " + $FileName) }
        }
    }
    Remove-MotwFile -FilePath $target
    return $target
}

$wordDll = Ensure-Dll -FileName $wDllName -Url $wUrl -ExpectedSha $wSha -Pattern "QuickFormatWordAddin_*.dll"
$pptDll  = Ensure-Dll -FileName $pDllName -Url $pUrl -ExpectedSha $pSha -Pattern "VthoeurnPptAddin_*.dll"
Write-Host ("  -> Word DLL: " + $wordDll) -ForegroundColor Green
Write-Host ("  -> PPT  DLL: " + $pptDll) -ForegroundColor Green

# 3. Force-Register COM CLSID + ProgID + Office Addins in BOTH 64-bit AND 32-bit Registry Views!
Write-Host "[3/6] Force-registering COM CLSID & Addins (64-bit + 32-bit views)..." -ForegroundColor Yellow
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ([Environment]::Is64BitOperatingSystem) {
    $views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)
}

function Force-RegisterInView {
    param(
        [Microsoft.Win32.RegistryView]$View,
        [string]$DllPath,
        [string]$Clsid,
        [string]$ProgId,
        [string]$OfficeAppName,
        [string]$Description,
        [string]$FriendlyName
    )
    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($DllPath))
    $asmFullName = $asm.FullName
    $asmVersion  = $asm.GetName().Version.ToString()
    # CRITICAL: NEVER use ([System.Uri]$DllPath).AbsoluteUri - %20 breaks .NET mscoree.dll with 0x80070002 on usernames with spaces!
    $codeBase    = "file:///" + ($DllPath -replace "\\", "/")

    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $View)
    try {
        # ProgID
        $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId)
        $k.SetValue("", $ProgId)
        $k.Close()
        $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId + "\CLSID")
        $k.SetValue("", $Clsid)
        $k.Close()

        # CLSID + InprocServer32
        $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid)
        $k.SetValue("", $ProgId)
        $k.Close()

        foreach ($subPath in @(
            ("Software\Classes\CLSID\" + $Clsid + "\InprocServer32"),
            ("Software\Classes\CLSID\" + $Clsid + "\InprocServer32\" + $asmVersion)
        )) {
            $ik = $hkcu.CreateSubKey($subPath)
            if ($subPath -notlike ("*\" + $asmVersion)) {
                try {
                    foreach ($oldSub in $ik.GetSubKeyNames()) {
                        if ($oldSub -ne $asmVersion) { try { $ik.DeleteSubKeyTree($oldSub) } catch {} }
                    }
                } catch {}
                $ik.SetValue("", "mscoree.dll")
                $ik.SetValue("ThreadingModel", "Both")
            }
            $ik.SetValue("Class", $ProgId)
            $ik.SetValue("Assembly", $asmFullName)
            $ik.SetValue("RuntimeVersion", "v4.0.30319")
            $ik.SetValue("CodeBase", $codeBase)
            $ik.Close()
        }

        $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\ProgId")
        $k.SetValue("", $ProgId)
        $k.Close()

        $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}")
        $k.Close()

        # Explicit WOW6432Node CLSID mirror for 32-bit Office on 64-bit Windows 7 / 8 / 10 / 11
        if ([Environment]::Is64BitOperatingSystem -and $View -eq [Microsoft.Win32.RegistryView]::Registry64) {
            try {
                $wk = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid); $wk.SetValue("", $ProgId); $wk.Close()
                $wi = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\InprocServer32")
                $wi.SetValue("", "mscoree.dll"); $wi.SetValue("ThreadingModel", "Both"); $wi.SetValue("Class", $ProgId)
                $wi.SetValue("Assembly", $asmFullName); $wi.SetValue("RuntimeVersion", "v4.0.30319"); $wi.SetValue("CodeBase", $codeBase); $wi.Close()
                $wiv = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\InprocServer32\" + $asmVersion)
                $wiv.SetValue("Class", $ProgId); $wiv.SetValue("Assembly", $asmFullName); $wiv.SetValue("RuntimeVersion", "v4.0.30319"); $wiv.SetValue("CodeBase", $codeBase); $wiv.Close()
                $wp = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\ProgId"); $wp.SetValue("", $ProgId); $wp.Close()
                $wc2 = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"); $wc2.Close()
            } catch {}
        }

        # Office Addins key (LoadBehavior = 3)
        $ak = $hkcu.CreateSubKey("Software\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
        $ak.SetValue("Description", $Description)
        $ak.SetValue("FriendlyName", $FriendlyName)
        $ak.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord)
        $ak.Close()

        # Also write explicit Wow6432Node Office Addins path for 32-bit Office on 64-bit Windows
        if ([Environment]::Is64BitOperatingSystem -and $View -eq [Microsoft.Win32.RegistryView]::Registry64) {
            try {
                $ak32 = $hkcu.CreateSubKey("Software\Wow6432Node\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
                $ak32.SetValue("Description", $Description)
                $ak32.SetValue("FriendlyName", $FriendlyName)
                $ak32.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord)
                $ak32.Close()
            } catch {}
        }

        # Delete stale cached AddinsData so Office always reads fresh LoadBehavior = 3
        try { $hkcu.DeleteSubKeyTree("Software\Microsoft\Office\" + $OfficeAppName + "\AddinsData\" + $ProgId, $false) } catch {}
    } finally {
        $hkcu.Close()
    }
}

foreach ($v in $views) {
    Force-RegisterInView -View $v -DllPath $wordDll -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT" -FriendlyName "E.C.THOEURN-Q-FORMAT"
    Force-RegisterInView -View $v -DllPath $pptDll  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT" -FriendlyName "E.C.THOEURN-Q-FORMAT"
}

# 4. Purge DisabledItems / CrashingAddinList / NotificationReminder + Whitelist + Unblock Trust Center Security
Write-Host "[4/6] Clearing Office DisabledItems & unlocking Trust Center..." -ForegroundColor Yellow
$cleared = 0
foreach ($v in $views) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $v)
    try {
        foreach ($oVer in @("14.0", "15.0", "16.0")) {
            foreach ($appInfo in @(
                @{ App = "Word"; ProgId = "QuickFormatWordAddin.Connect" },
                @{ App = "PowerPoint"; ProgId = "VthoeurnPptAddin.Connect" }
            )) {
                $resBase = "Software\Microsoft\Office\" + $oVer + "\" + $appInfo.App + "\Resiliency"
                foreach ($sub in @("DisabledItems", "CrashingAddinList", "NotificationReminderAddinData", "StartupItems")) {
                    $rk = $hkcu.OpenSubKey($resBase + "\" + $sub, $true)
                    if ($rk) {
                        foreach ($vn in $rk.GetValueNames()) {
                            $val = $rk.GetValue($vn)
                            $txt = if ($val -is [byte[]]) { ([System.Text.Encoding]::Unicode.GetString($val) -replace "`0", "") } else { [string]$val }
                            if ($vn -match "quickformat|vthoeurn|thoeurn" -or $txt -match "quickformat|vthoeurn|thoeurn|mscoree") {
                                $rk.DeleteValue($vn, $false)
                                $cleared++
                            }
                        }
                        $rk.Close()
                    }
                }
                # Whitelist in DoNotDisableAddinList
                $dn = $hkcu.CreateSubKey($resBase + "\DoNotDisableAddinList")
                $dn.SetValue($appInfo.ProgId, 1, [Microsoft.Win32.RegistryValueKind]::DWord)
                $dn.Close()

                # Remove any stale AddinList disable flag
                $al = $hkcu.OpenSubKey($resBase + "\AddinList", $true)
                if ($al) {
                    try { $al.DeleteValue($appInfo.ProgId, $false) } catch {}
                    $al.Close()
                }

                # Ensure user-level Trust Center does not disable application add-ins or require publisher signatures
                $sec = $hkcu.CreateSubKey("Software\Microsoft\Office\" + $oVer + "\" + $appInfo.App + "\Security")
                if ($sec.GetValue("DisableAllAddins") -eq 1) {
                    $sec.SetValue("DisableAllAddins", 0, [Microsoft.Win32.RegistryValueKind]::DWord)
                    $cleared++
                }
                if ($sec.GetValue("RequireAddinSig") -eq 1) {
                    $sec.SetValue("RequireAddinSig", 0, [Microsoft.Win32.RegistryValueKind]::DWord)
                    $cleared++
                }
                $sec.Close()
            }
        }
    } finally {
        $hkcu.Close()
    }
}
Write-Host ("  -> Cleared " + $cleared + " blocked/disabled Office entries & whitelisted both Add-ins.") -ForegroundColor Green

# 5. Live Verification Test (Loads Word & PowerPoint COM Add-ins directly!)
Write-Host "[5/6] Verifying live Word & PowerPoint COM Add-in loading..." -ForegroundColor Yellow
$wordOk = $false
$pptOk  = $false

$wordErr = ""
$wordFound = $false
try {
    $wApp = New-Object -ComObject Word.Application
    $wApp.Visible = $false
    try {
        $wa = $wApp.COMAddIns | Where-Object { $_.ProgId -eq "QuickFormatWordAddin.Connect" } | Select-Object -First 1
        if ($wa) {
            $wordFound = $true
            if (-not $wa.Connect) {
                try { $wa.Connect = $true } catch { $wordErr = $_.Exception.Message }
            }
            $wordOk = [bool]$wa.Connect
        } else {
            $wordErr = "QuickFormatWordAddin.Connect not listed in Word.COMAddIns"
        }
    } finally {
        $saveFlag = [ref]$false
        try { $wApp.Quit($saveFlag) } catch { try { $wApp.Quit() } catch {} }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wApp)
    }
} catch {
    $wordErr = $_.Exception.Message
    Write-Host ("  [WARN] Word COM test note: " + $wordErr) -ForegroundColor Yellow
}
Write-Host ("  -> Word       COM Status: Found=" + $wordFound + " | Connected=" + $wordOk) -ForegroundColor $(if ($wordOk) { "Green" } else { "Yellow" })
if (-not [string]::IsNullOrEmpty($wordErr)) {
    Write-Host ("  -> Word       Error Detail: " + $wordErr) -ForegroundColor Red
}

$pptErr = ""
$pptFound = $false
try {
    $pApp = New-Object -ComObject PowerPoint.Application
    try {
        $pa = $pApp.COMAddIns | Where-Object { $_.ProgId -eq "VthoeurnPptAddin.Connect" } | Select-Object -First 1
        if ($pa) {
            $pptFound = $true
            if (-not $pa.Connect) {
                try { $pa.Connect = $true } catch { $pptErr = $_.Exception.Message }
            }
            $pptOk = [bool]$pa.Connect
        } else {
            $pptErr = "VthoeurnPptAddin.Connect not listed in PowerPoint.COMAddIns"
        }
    } finally {
        try { if ($pApp.Presentations.Count -eq 0) { $pApp.Quit() } } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pApp)
    }
} catch {
    $pptErr = $_.Exception.Message
    Write-Host ("  [WARN] PowerPoint COM test note: " + $pptErr) -ForegroundColor Yellow
}

# Check post-load PowerPoint LoadBehavior & Group Policy blocks
$pptLbAfter = $null
try {
    $lbKey = Get-ItemProperty -Path "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\VthoeurnPptAddin.Connect" -ErrorAction SilentlyContinue
    if ($lbKey) { $pptLbAfter = $lbKey.LoadBehavior }
} catch {}
Write-Host ("  -> PowerPoint COM Status: Found=" + $pptFound + " | Connected=" + $pptOk + " | LoadBehavior=" + $pptLbAfter) -ForegroundColor $(if ($pptOk) { "Green" } else { "Yellow" })
if (-not [string]::IsNullOrEmpty($pptErr)) {
    Write-Host ("  -> PowerPoint Error Detail: " + $pptErr) -ForegroundColor Red
}
foreach ($polBase in @("HKCU:\Software\Policies\Microsoft\Office", "HKLM:\Software\Policies\Microsoft\Office")) {
    foreach ($ov in @("14.0", "15.0", "16.0")) {
        $polSec = $polBase + "\" + $ov + "\PowerPoint\Security"
        if (Test-Path $polSec) {
            $pv = Get-ItemProperty -Path $polSec -ErrorAction SilentlyContinue
            if ($pv.DisableAllAddins -eq 1 -or $pv.RequireAddinSig -eq 1) {
                Write-Host ("  [POLICY BLOCK] " + $polSec + " DisableAllAddins=" + $pv.DisableAllAddins + " RequireAddinSig=" + $pv.RequireAddinSig) -ForegroundColor Red
            }
        }
    }
}

# Re-assert LoadBehavior = 3 after COM test
foreach ($v in $views) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $v)
    foreach ($t in @(
        @{ App = "Word"; ProgId = "QuickFormatWordAddin.Connect" },
        @{ App = "PowerPoint"; ProgId = "VthoeurnPptAddin.Connect" }
    )) {
        $k = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $t.App + "\Addins\" + $t.ProgId, $true)
        if ($k) { $k.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $k.Close() }
    }
    $hkcu.Close()
}

Write-Host ""
Write-Host "[6/6] Repair Result:" -ForegroundColor White
Write-Host ("  Microsoft Word       : " + $(if ($wordOk) { "CONNECTED & READY (OK!)" } else { "Registered (LoadBehavior=3) - Reopen Word" })) -ForegroundColor $(if ($wordOk) { "Green" } else { "Yellow" })
Write-Host ("  Microsoft PowerPoint : " + $(if ($pptOk) { "CONNECTED & READY (OK!)" } else { "Registered (LoadBehavior=3) - Reopen PowerPoint" })) -ForegroundColor $(if ($pptOk) { "Green" } else { "Yellow" })
if ($wordErr -match "0x800711C7|Application Control" -or $pptErr -match "0x800711C7|Application Control") {
    Write-Host ""
    Write-Host "  [WINDOWS 11 SMART APP CONTROL DETECTED - 0x800711C7]" -ForegroundColor Yellow
    Write-Host "  1. Run: start windowsdefender://smartapp/" -ForegroundColor Yellow
    Write-Host "  2. Switch Smart App Control to Off, then re-run fix-win.ps1" -ForegroundColor Yellow
}
Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  REPAIR COMPLETE! Open Microsoft Word or PowerPoint now." -ForegroundColor Green
Write-Host "  Look for the 'E.C.THOEURN-Q-FORMAT' tab on the top Ribbon." -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
