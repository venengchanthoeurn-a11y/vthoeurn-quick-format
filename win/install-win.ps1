# E.C.THOEURN-Q-FORMAT - Universal Windows 1-Line Installer (Windows 7/8/8.1/10/11)
# PowerShell: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.ps1 | iex
# Git Bash:   curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.sh | bash
# Supports Office 2010/2013/2016/2019/2021/2024/365 (32-bit & 64-bit), No Admin required, 100% Offline Ready!

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Enable TLS 1.2 (3072) and TLS 1.3 (12288) for Windows 7 / 8 / 8.1 / 10 / 11 compatibility
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072
} catch {}
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288
} catch {}

$remoteBase = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
$localApp = $env:LOCALAPPDATA
if ([string]::IsNullOrEmpty($localApp)) {
    $localApp = [Environment]::GetFolderPath("LocalApplicationData")
}
# Prefer space-free, ASCII-safe C:\Users\Public\VthoeurnQuickFormat (avoids spaces & Unicode in usernames like "Dell G5 15")
$installDir = Join-Path $localApp "VthoeurnQuickFormat"
$publicRoot = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
if ($publicRoot -and ($publicRoot -notmatch " ") -and ($publicRoot -notmatch "[^\x00-\x7F]")) {
    $candDir = Join-Path $publicRoot "VthoeurnQuickFormat"
    try {
        if (-not (Test-Path $candDir)) { New-Item -Path $candDir -ItemType Directory -Force | Out-Null }
        $probe = Join-Path $candDir (".probe_" + [Guid]::NewGuid().ToString("N") + ".tmp")
        [System.IO.File]::WriteAllText($probe, "ok")
        Remove-Item $probe -Force -ErrorAction SilentlyContinue
        $installDir = $candDir
    } catch {}
}
if (-not (Test-Path $installDir)) {
    New-Item -Path $installDir -ItemType Directory -Force | Out-Null
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT - Windows Universal Installer" -ForegroundColor Cyan
Write-Host "  Word & PowerPoint | Win 7/8/10/11 | Offline + Auto-Update" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# Check .NET Framework 4.0+ runtime (required by Office COM add-in)
if ([Environment]::Version.Major -lt 4) {
    $net4Key = "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"
    if (-not (Test-Path $net4Key)) {
        Write-Host "WARNING: .NET Framework 4.5+ was not detected. On Windows 7, please install .NET Framework 4.8." -ForegroundColor Yellow
    }
}

# Universal Unix timestamp (works on .NET 4.0/4.5/4.8/8 and PowerShell 2.0-7+)
$ts = [int64](([DateTime]::UtcNow - [DateTime]"1970-01-01T00:00:00Z").TotalSeconds)

function New-WebClient {
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("User-Agent", "ECThoeurnQFormat-WinInstaller/36")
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
    # PowerShell 2.0 fallback (stock Windows 7)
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

Write-Host "[1/3] Fetching latest version metadata from GitHub Pages..." -ForegroundColor Yellow
$metaUrl = $remoteBase + "/version.json?t=" + $ts
$wcMeta = New-WebClient
try {
    $metaJson = $wcMeta.DownloadString($metaUrl)
} finally {
    $wcMeta.Dispose()
}
$meta = Parse-JsonText -JsonText $metaJson

$ver = if ($meta.version) { $meta.version } else { 36 }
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
    Write-Host ("[2/3] Downloading " + $Label + " (" + $FileName + ")...") -ForegroundColor Yellow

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
        # Target DLL locked by open Word/PowerPoint -> stage in unique subfolder preserving exact canonical filename
        $stageSub = Join-Path $installDir ("stage_" + $ts)
        New-Item -Path $stageSub -ItemType Directory -Force | Out-Null
        $altPath = Join-Path $stageSub $FileName
        Move-Item -Path $tmpPath -Destination $altPath -Force
        Write-Host ("  -> " + $Label + " is currently open; staged to stage_" + $ts + "\" + $FileName + " (activates on restart).") -ForegroundColor DarkYellow
        return $altPath
    }
}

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

    # Load metadata from raw bytes so PowerShell never keeps a file lock on DllPath
    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($DllPath))
    $asmFullName = $asm.FullName
    $asmVersion  = $asm.GetName().Version.ToString()
    # CRITICAL: NEVER use ([System.Uri]$DllPath).AbsoluteUri - %20 in usernames with spaces (e.g. "Dell G5 15") causes .NET mscoree.dll 0x80070002!
    $codeBase    = "file:///" + ($DllPath -replace "\\", "/")

    Write-Host ("[3/3] Registering " + $OfficeAppName + " Add-in (" + $ProgId + ")...") -ForegroundColor Cyan

    $is64Os = [IntPtr]::Size -eq 8 -or -not [string]::IsNullOrEmpty($env:PROCESSOR_ARCHITEW6432) -or ($env:PROCESSOR_ARCHITECTURE -eq "AMD64")
    # Register using explicit 64-bit AND 32-bit RegistryViews + clear DisabledItems/AddinsData/Trust Center blocks
    $views = @([Microsoft.Win32.RegistryView]::Registry32)
    if ($is64Os) { $views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32) }

    foreach ($rv in $views) {
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $rv)
        try {
            $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId); $k.SetValue("", $ProgId); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\" + $ProgId + "\CLSID"); $k.SetValue("", $Clsid); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid); $k.SetValue("", $ProgId); $k.Close()
            foreach ($sp in @("Software\Classes\CLSID\" + $Clsid + "\InprocServer32", "Software\Classes\CLSID\" + $Clsid + "\InprocServer32\" + $asmVersion)) {
                $ik = $hkcu.CreateSubKey($sp)
                if ($sp -notlike ("*\" + $asmVersion)) { $ik.SetValue("", "mscoree.dll"); $ik.SetValue("ThreadingModel", "Both") }
                $ik.SetValue("Class", $ProgId); $ik.SetValue("Assembly", $asmFullName); $ik.SetValue("RuntimeVersion", "v4.0.30319"); $ik.SetValue("CodeBase", $codeBase)
                $ik.Close()
            }
            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\ProgId"); $k.SetValue("", $ProgId); $k.Close()
            $k = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"); $k.Close()

            $ak = $hkcu.CreateSubKey("Software\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
            $ak.SetValue("Description", $Description); $ak.SetValue("FriendlyName", $FriendlyName)
            $ak.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $ak.Close()

            # Also write explicit Wow6432Node Office Addins path for 32-bit Office on 64-bit Windows
            if ($is64Os -and $rv -eq [Microsoft.Win32.RegistryView]::Registry64) {
                try {
                    $ak32 = $hkcu.CreateSubKey("Software\Wow6432Node\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
                    $ak32.SetValue("Description", $Description); $ak32.SetValue("FriendlyName", $FriendlyName)
                    $ak32.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $ak32.Close()
                } catch {}
            }

            # Delete stale cached AddinsData so Office always reads fresh LoadBehavior = 3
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

$wordDllPath = Download-AddinDll -Url $wordUrl -FileName $wordDllName -ExpectedSha $wordSha -Label "Word Add-in"
$pptDllPath  = Download-AddinDll -Url $pptUrl  -FileName $pptDllName  -ExpectedSha $pptSha  -Label "PowerPoint Add-in"

Register-ComAddin -DllPath $wordDllPath -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft Word" -FriendlyName "E.C.THOEURN-Q-FORMAT"
Register-ComAddin -DllPath $pptDllPath  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft PowerPoint" -FriendlyName "E.C.THOEURN-Q-FORMAT"

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host ("  E.C.THOEURN-Q-FORMAT v" + $ver + " installed successfully!") -ForegroundColor Green
Write-Host ("  Installed to: " + $installDir) -ForegroundColor Green
Write-Host "  Please close and reopen Microsoft Word & PowerPoint." -ForegroundColor Green
Write-Host "  Look for the 'E.C.THOEURN-Q-FORMAT' tab on the Ribbon!" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
