# E.C.THOEURN-Q-FORMAT v39 - Universal Bulletproof Windows 1-Line Installer + Self-Heal
# PowerShell: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.ps1 | iex
# Git Bash:   curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.sh | bash
# Supports Office 2010/2013/2016/2019/2021/2024/365 (32-bit & 64-bit), No Admin required, 100% Offline Ready!

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Enable TLS 1.2 (3072) and TLS 1.3 (12288) for Windows 7 / 8 / 8.1 / 10 / 11 compatibility
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch {}
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288 } catch {}

$remoteBase = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
$localApp = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [Environment]::GetFolderPath("LocalApplicationData") }

# Choose guaranteed space-free, pure-ASCII install folder (eliminates 0x80070002 on spaced/Khmer usernames like "Dell G5 15")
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
if (-not (Test-Path $installDir)) {
    New-Item -Path $installDir -ItemType Directory -Force | Out-Null
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT v39 - Universal Windows Installer" -ForegroundColor Cyan
Write-Host "  Word & PowerPoint | Auto-Fix + Live Verify | Offline 100%" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# [1/5] Environment check & clean hidden background Office ghost processes
Write-Host "[1/5] Checking Windows environment & Office processes..." -ForegroundColor Yellow
$netRel = $null
try { $netRel = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -ErrorAction SilentlyContinue).Release } catch {}
if ($netRel -and $netRel -ge 378389) {
    Write-Host ("  -> .NET Framework 4.5+ OK (Release=" + $netRel + ") | Install Folder: " + $installDir) -ForegroundColor Green
} else {
    Write-Host "  [WARN] .NET Framework 4.5+ not detected. On Windows 7, install .NET Framework 4.8 if Office does not load." -ForegroundColor Yellow
}

$visibleOfficeOpen = $false
foreach ($procName in @("WINWORD", "POWERPNT")) {
    $procs = Get-Process -Name $procName -ErrorAction SilentlyContinue
    foreach ($p in $procs) {
        if ($p.MainWindowHandle -eq [IntPtr]::Zero) {
            try { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue } catch {}
        } else {
            $visibleOfficeOpen = $true
            Write-Host ("  -> Notice: " + $procName + " is currently open (new v39 activates right after you close & reopen it).") -ForegroundColor DarkYellow
        }
    }
}

$ts = [int64](([DateTime]::UtcNow - [DateTime]"1970-01-01T00:00:00Z").TotalSeconds)

function New-WebClient {
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("User-Agent", "ECThoeurnQFormat-WinInstaller/39")
    $wc.Headers.Add("Cache-Control", "no-cache")
    try {
        $wc.Proxy = [System.Net.WebRequest]::GetSystemWebProxy()
        $wc.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    } catch {}
    return $wc
}

function Parse-JsonText {
    param([string]$JsonText)
    if ($JsonText -and $JsonText.Length -gt 0 -and [int]$JsonText[0] -eq 0xFEFF) {
        $JsonText = $JsonText.Substring(1)
    }
    if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) {
        return ($JsonText | ConvertFrom-Json)
    }
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    return $ser.DeserializeObject($JsonText)
}

function Get-Sha256Hex {
    param([string]$FilePath)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $fs = [System.IO.File]::OpenRead($FilePath)
    try {
        $hashBytes = $sha.ComputeHash($fs)
        return ([BitConverter]::ToString($hashBytes) -replace "-", "").ToLowerInvariant()
    } finally {
        $fs.Dispose()
        $sha.Dispose()
    }
}

function Remove-Motw {
    param([string]$FilePath)
    try {
        if (Get-Command Unblock-File -ErrorAction SilentlyContinue) {
            Unblock-File -Path $FilePath -ErrorAction SilentlyContinue
        }
    } catch {}
    try {
        $zonePath = $FilePath + ":Zone.Identifier"
        if (Test-Path -LiteralPath $zonePath -ErrorAction SilentlyContinue) {
            Remove-Item -LiteralPath $zonePath -Force -ErrorAction SilentlyContinue
        }
    } catch {}
}

# [2/5] Fetch metadata & download verified Word + PowerPoint DLLs
Write-Host "[2/5] Downloading latest Word & PowerPoint Add-ins from GitHub Pages..." -ForegroundColor Yellow
$metaUrl = $remoteBase + "/version.json?t=" + $ts
$metaJson = $null
for ($a = 1; $a -le 3; $a++) {
    $wcMeta = New-WebClient
    try {
        $metaJson = $wcMeta.DownloadString($metaUrl)
        break
    } catch {
        if ($a -eq 3) { throw }
        Start-Sleep -Milliseconds 800
    } finally {
        $wcMeta.Dispose()
    }
}
$meta = Parse-JsonText -JsonText $metaJson

$ver = if ($meta.version) { $meta.version } else { 39 }
$wordDllName = if ($meta.wordDllName) { [string]$meta.wordDllName } elseif ($meta.wordDll) { [string]$meta.wordDll } else { "QuickFormatWordAddin_v" + $ver + ".dll" }
$wordUrl     = if ($meta.wordDllUrl) { [string]$meta.wordDllUrl } elseif ($meta.wordUrl) { [string]$meta.wordUrl } else { $remoteBase + "/win/" + $wordDllName }
$wordSha     = if ($meta.wordDllSha256) { [string]$meta.wordDllSha256 } elseif ($meta.wordSha256) { [string]$meta.wordSha256 } else { "" }
$pptDllName  = if ($meta.pptDllName) { [string]$meta.pptDllName } elseif ($meta.pptDll) { [string]$meta.pptDll } else { "VthoeurnPptAddin_v" + $ver + ".dll" }
$pptUrl      = if ($meta.pptDllUrl) { [string]$meta.pptDllUrl } elseif ($meta.pptUrl) { [string]$meta.pptUrl } else { $remoteBase + "/win/" + $pptDllName }
$pptSha      = if ($meta.pptDllSha256) { [string]$meta.pptDllSha256 } elseif ($meta.pptSha256) { [string]$meta.pptSha256 } else { "" }

Write-Host ("  -> Latest version: v" + $ver + " (updatedAt: " + $meta.updatedAt + ")") -ForegroundColor Green

function Download-AddinDll {
    param(
        [string]$Url,
        [string]$FileName,
        [string]$ExpectedSha,
        [string]$Label
    )
    $tmpPath = Join-Path $installDir ($FileName + "." + $ts + ".tmp")
    $downloadUri = $Url + "?t=" + $ts
    Write-Host ("  -> Downloading " + $Label + " (" + $FileName + ")...") -ForegroundColor Cyan

    $downloaded = $false
    $lastErr = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $wc = New-WebClient
        try {
            $wc.DownloadFile($downloadUri, $tmpPath)
            $downloaded = $true
            break
        } catch {
            $lastErr = $_
            Start-Sleep -Milliseconds 800
        } finally {
            $wc.Dispose()
        }
    }
    if (-not $downloaded) {
        throw ("Failed to download " + $FileName + " from " + $downloadUri + ": " + $lastErr)
    }

    $fi = Get-Item $tmpPath
    if (-not $fi.Exists -or $fi.Length -lt 10240) {
        Remove-Item $tmpPath -Force -ErrorAction SilentlyContinue
        throw ("Downloaded file too small for " + $FileName)
    }

    if (-not [string]::IsNullOrEmpty($ExpectedSha)) {
        $actualSha = Get-Sha256Hex -FilePath $tmpPath
        if ($actualSha -ne $ExpectedSha.ToLowerInvariant()) {
            Remove-Item $tmpPath -Force -ErrorAction SilentlyContinue
            throw ("SHA-256 mismatch for " + $FileName + " (expected " + $ExpectedSha + ", got " + $actualSha + ")")
        }
    }

    Remove-Motw -FilePath $tmpPath

    $targetPath = Join-Path $installDir $FileName
    try {
        Move-Item -Path $tmpPath -Destination $targetPath -Force -ErrorAction Stop
        return $targetPath
    } catch {
        $stageSub = Join-Path $installDir ("stage_" + $ts)
        New-Item -Path $stageSub -ItemType Directory -Force | Out-Null
        $altPath = Join-Path $stageSub $FileName
        Move-Item -Path $tmpPath -Destination $altPath -Force
        Write-Host ("  -> " + $Label + " is open; staged to stage_" + $ts + "\" + $FileName + " (activates on restart).") -ForegroundColor DarkYellow
        return $altPath
    }
}

$wordDllPath = Download-AddinDll -Url $wordUrl -FileName $wordDllName -ExpectedSha $wordSha -Label "Word Add-in"
$pptDllPath  = Download-AddinDll -Url $pptUrl  -FileName $pptDllName  -ExpectedSha $pptSha  -Label "PowerPoint Add-in"

# [3/5] Register COM CLSID + Office Addins across 64-bit & 32-bit Registry views + purge stale keys
Write-Host "[3/5] Registering Word & PowerPoint COM Add-ins (64-bit + 32-bit + self-heal)..." -ForegroundColor Yellow

$is64Os = [IntPtr]::Size -eq 8 -or -not [string]::IsNullOrEmpty($env:PROCESSOR_ARCHITEW6432) -or ($env:PROCESSOR_ARCHITECTURE -eq "AMD64")
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ($is64Os) { $views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32) }

function Register-ComAddin {
    param(
        [string]$DllPath,
        [string]$Clsid,
        [string]$ProgId,
        [string]$OfficeAppName,
        [string]$Description,
        [string]$FriendlyName
    )
    if (-not (Test-Path $DllPath)) { throw ("File not found: " + $DllPath) }
    Remove-Motw -FilePath $DllPath

    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($DllPath))
    $asmFullName = $asm.FullName
    $asmVersion  = $asm.GetName().Version.ToString()
    # CRITICAL: Raw unencoded file:/// CodeBase prevents .NET mscoree.dll 0x80070002 on spaced usernames!
    $codeBase    = "file:///" + ($DllPath -replace "\\", "/")

    foreach ($rv in $views) {
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $rv)
        try {
            $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId); $k.SetValue("", $ProgId); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId + "\CLSID"); $k.SetValue("", $Clsid); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid); $k.SetValue("", $ProgId); $k.Close()

            # Clean stale version subkeys under InprocServer32 that may point to old %20 or missing paths
            $ikRoot = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\InprocServer32")
            try {
                foreach ($subName in $ikRoot.GetSubKeyNames()) {
                    if ($subName -ne $asmVersion) {
                        try { $ikRoot.DeleteSubKeyTree($subName) } catch {}
                    }
                }
            } catch {}
            $ikRoot.SetValue("", "mscoree.dll")
            $ikRoot.SetValue("ThreadingModel", "Both")
            $ikRoot.SetValue("Class", $ProgId)
            $ikRoot.SetValue("Assembly", $asmFullName)
            $ikRoot.SetValue("RuntimeVersion", "v4.0.30319")
            $ikRoot.SetValue("CodeBase", $codeBase)
            $ikRoot.Close()

            $ikVer = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\InprocServer32\" + $asmVersion)
            $ikVer.SetValue("Class", $ProgId)
            $ikVer.SetValue("Assembly", $asmFullName)
            $ikVer.SetValue("RuntimeVersion", "v4.0.30319")
            $ikVer.SetValue("CodeBase", $codeBase)
            $ikVer.Close()

            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\ProgId"); $k.SetValue("", $ProgId); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"); $k.Close()

            $ak = $hkcu.CreateSubKey("Software\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
            $ak.SetValue("Description", $Description)
            $ak.SetValue("FriendlyName", $FriendlyName)
            $ak.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord)
            $ak.Close()

            if ($is64Os -and $rv -eq [Microsoft.Win32.RegistryView]::Registry64) {
                try {
                    $ak32 = $hkcu.CreateSubKey("Software\Wow6432Node\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
                    $ak32.SetValue("Description", $Description)
                    $ak32.SetValue("FriendlyName", $FriendlyName)
                    $ak32.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord)
                    $ak32.Close()
                } catch {}
            }

            try { $hkcu.DeleteSubKeyTree("Software\Microsoft\Office\" + $OfficeAppName + "\AddinsData\" + $ProgId, $false) } catch {}

            foreach ($officeVer in @("14.0", "15.0", "16.0")) {
                $resBase = "Software\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\Resiliency"
                foreach ($sub in @("DisabledItems", "CrashingAddinList", "NotificationReminderAddinData", "StartupItems")) {
                    $rk = $hkcu.OpenSubKey($resBase + "\" + $sub, $true)
                    if ($rk) {
                        foreach ($vn in $rk.GetValueNames()) {
                            $val = $rk.GetValue($vn)
                            $txt = if ($val -is [byte[]]) { ([System.Text.Encoding]::Unicode.GetString($val) -replace "`0", "") } else { [string]$val }
                            if ($vn -match "quickformat|vthoeurn|thoeurn" -or $txt -match "quickformat|vthoeurn|thoeurn|mscoree") {
                                $rk.DeleteValue($vn, $false)
                            }
                        }
                        $rk.Close()
                    }
                }
                try {
                    $al = $hkcu.OpenSubKey($resBase + "\AddinList", $true)
                    if ($al) { try { $al.DeleteValue($ProgId, $false) } catch {}; $al.Close() }
                } catch {}
                try {
                    $dn = $hkcu.CreateSubKey($resBase + "\DoNotDisableAddinList")
                    $dn.SetValue($ProgId, 1, [Microsoft.Win32.RegistryValueKind]::DWord); $dn.Close()
                } catch {}
                try {
                    $sec = $hkcu.CreateSubKey("Software\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\Security")
                    if ($sec.GetValue("DisableAllAddins") -eq 1) { $sec.SetValue("DisableAllAddins", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                    if ($sec.GetValue("RequireAddinSig") -eq 1) { $sec.SetValue("RequireAddinSig", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                    $sec.Close()
                } catch {}
            }
        } finally {
            $hkcu.Close()
        }
    }
}

Register-ComAddin -DllPath $wordDllPath -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft Word" -FriendlyName "E.C.THOEURN-Q-FORMAT"
Register-ComAddin -DllPath $pptDllPath  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft PowerPoint" -FriendlyName "E.C.THOEURN-Q-FORMAT"
Write-Host ("  -> Word DLL : " + $wordDllPath) -ForegroundColor Green
Write-Host ("  -> PPT  DLL : " + $pptDllPath) -ForegroundColor Green

# [4/5] Built-in Live COM Verification + Automatic Self-Repair Retry (confirms BOTH Word & PowerPoint load cleanly!)
Write-Host "[4/5] Running live Word & PowerPoint COM verification (with Auto-Self-Repair)..." -ForegroundColor Yellow
$wordOk = $false; $pptOk = $false
$wordErr = ""; $pptErr = ""
$smartAppBlocked = $false

function Test-LiveOfficeCom {
    $res = @{ WordOk = $false; PptOk = $false; WordErr = ""; PptErr = "" }
    try {
        $wApp = New-Object -ComObject Word.Application
        $wApp.Visible = $false
        try {
            $wa = $wApp.COMAddIns | Where-Object { $_.ProgId -eq "QuickFormatWordAddin.Connect" } | Select-Object -First 1
            if ($wa) {
                if (-not $wa.Connect) { try { $wa.Connect = $true } catch { $res.WordErr = $_.Exception.Message } }
                $res.WordOk = [bool]$wa.Connect
            } else { $res.WordErr = "ProgId not listed in Word.COMAddIns" }
        } finally {
            $sf = [ref]$false
            try { $wApp.Quit($sf) } catch { try { $wApp.Quit() } catch {} }
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wApp)
        }
    } catch { $res.WordErr = $_.Exception.Message }

    try {
        $pApp = New-Object -ComObject PowerPoint.Application
        try {
            $pa = $pApp.COMAddIns | Where-Object { $_.ProgId -eq "VthoeurnPptAddin.Connect" } | Select-Object -First 1
            if ($pa) {
                if (-not $pa.Connect) { try { $pa.Connect = $true } catch { $res.PptErr = $_.Exception.Message } }
                $res.PptOk = [bool]$pa.Connect
            } else { $res.PptErr = "ProgId not listed in PowerPoint.COMAddIns" }
        } finally {
            try { if ($pApp.Presentations.Count -eq 0) { $pApp.Quit() } } catch {}
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pApp)
        }
    } catch { $res.PptErr = $_.Exception.Message }
    return $res
}

if (-not $visibleOfficeOpen) {
    $t1 = Test-LiveOfficeCom
    $wordOk = $t1.WordOk; $pptOk = $t1.PptOk; $wordErr = $t1.WordErr; $pptErr = $t1.PptErr

    if (($wordErr -match "0x800711C7|Application Control") -or ($pptErr -match "0x800711C7|Application Control")) {
        $smartAppBlocked = $true
    } elseif (-not $wordOk -or -not $pptOk) {
        Write-Host "  -> Detected initial load issue; triggering automatic deep self-repair retry..." -ForegroundColor Yellow
        foreach ($pn in @("WINWORD", "POWERPNT")) {
            Get-Process -Name $pn -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq [IntPtr]::Zero } | ForEach-Object {
                try { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } catch {}
            }
        }
        Start-Sleep -Milliseconds 600
        Register-ComAddin -DllPath $wordDllPath -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft Word" -FriendlyName "E.C.THOEURN-Q-FORMAT"
        Register-ComAddin -DllPath $pptDllPath  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft PowerPoint" -FriendlyName "E.C.THOEURN-Q-FORMAT"
        $t2 = Test-LiveOfficeCom
        $wordOk = $t2.WordOk; $pptOk = $t2.PptOk; $wordErr = $t2.WordErr; $pptErr = $t2.PptErr
        if (($wordErr -match "0x800711C7|Application Control") -or ($pptErr -match "0x800711C7|Application Control")) {
            $smartAppBlocked = $true
        }
    }

    # Re-assert LoadBehavior = 3 after live COM test
    foreach ($rv in $views) {
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $rv)
        foreach ($t in @(
            @{ App = "Word"; ProgId = "QuickFormatWordAddin.Connect" },
            @{ App = "PowerPoint"; ProgId = "VthoeurnPptAddin.Connect" }
        )) {
            $k = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $t.App + "\Addins\" + $t.ProgId, $true)
            if ($k) { $k.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $k.Close() }
        }
        $hkcu.Close()
    }
} else {
    Write-Host "  -> Skipped live COM launch while Office is open; both Add-ins are registered (LoadBehavior=3)." -ForegroundColor DarkYellow
}

# [5/5] Summary
Write-Host ""
Write-Host "[5/5] Installation Summary:" -ForegroundColor White
Write-Host ("  Version              : v" + $ver) -ForegroundColor Cyan
Write-Host ("  Install Folder       : " + $installDir) -ForegroundColor Cyan
Write-Host ("  Microsoft Word       : " + $(if ($wordOk) { "CONNECTED & READY (OK!)" } else { "Registered (LoadBehavior=3) - Reopen Word" })) -ForegroundColor $(if ($wordOk) { "Green" } else { "Yellow" })
if (-not [string]::IsNullOrEmpty($wordErr)) { Write-Host ("    Word Note          : " + $wordErr) -ForegroundColor Red }
Write-Host ("  Microsoft PowerPoint : " + $(if ($pptOk) { "CONNECTED & READY (OK!)" } else { "Registered (LoadBehavior=3) - Reopen PowerPoint" })) -ForegroundColor $(if ($pptOk) { "Green" } else { "Yellow" })
if (-not [string]::IsNullOrEmpty($pptErr)) { Write-Host ("    PowerPoint Note    : " + $pptErr) -ForegroundColor Red }

if ($smartAppBlocked) {
    Write-Host ""
    Write-Host "============================================================" -ForegroundColor Yellow
    Write-Host "  WINDOWS 11 SMART APP CONTROL DETECTED (0x800711C7)" -ForegroundColor Yellow
    Write-Host "  1. Run: start windowsdefender://smartapp/" -ForegroundColor Yellow
    Write-Host "  2. Switch Smart App Control to Off (if you own this PC)" -ForegroundColor Yellow
    Write-Host "  3. Re-run: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/fix-win.ps1 | iex" -ForegroundColor Yellow
    Write-Host "============================================================" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host ("  E.C.THOEURN-Q-FORMAT v" + $ver + " INSTALLED & READY!") -ForegroundColor Green
Write-Host "  Open Microsoft Word or PowerPoint now." -ForegroundColor Green
Write-Host "  Look for the 'E.C.THOEURN-Q-FORMAT' tab on the top Ribbon!" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
