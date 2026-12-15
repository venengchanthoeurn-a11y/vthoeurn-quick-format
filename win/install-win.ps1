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
$installDir = Join-Path $localApp "VthoeurnQuickFormat"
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
$wordDllName = if ($meta.wordDll) { [string]$meta.wordDll } else { "QuickFormatWordAddin_v" + $ver + ".dll" }
$wordUrl     = if ($meta.wordUrl) { [string]$meta.wordUrl } else { $remoteBase + "/win/" + $wordDllName }
$wordSha     = if ($meta.wordSha256) { [string]$meta.wordSha256 } else { "" }
$pptDllName  = if ($meta.pptDll) { [string]$meta.pptDll } else { "VthoeurnPptAddin_v" + $ver + ".dll" }
$pptUrl      = if ($meta.pptUrl) { [string]$meta.pptUrl } else { $remoteBase + "/win/" + $pptDllName }
$pptSha      = if ($meta.pptSha256) { [string]$meta.pptSha256 } else { "" }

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
    $codeBase    = ([System.Uri]$DllPath).AbsoluteUri

    Write-Host ("[3/3] Registering " + $OfficeAppName + " Add-in (" + $ProgId + ")...") -ForegroundColor Cyan

    $is64Os = [IntPtr]::Size -eq 8 -or -not [string]::IsNullOrEmpty($env:PROCESSOR_ARCHITEW6432) -or ($env:PROCESSOR_ARCHITECTURE -eq "AMD64")
    $classRoots = @("HKCU:\Software\Classes")
    if ($is64Os) { $classRoots += "HKCU:\Software\Classes\WOW6432Node" }

    foreach ($root in $classRoots) {
        $progIdKey = $root + "\" + $ProgId
        New-Item -Path $progIdKey -Force | Out-Null
        Set-ItemProperty -Path $progIdKey -Name "(Default)" -Value $ProgId
        New-Item -Path ($progIdKey + "\CLSID") -Force | Out-Null
        Set-ItemProperty -Path ($progIdKey + "\CLSID") -Name "(Default)" -Value $Clsid

        $clsidKey = $root + "\CLSID\" + $Clsid
        New-Item -Path $clsidKey -Force | Out-Null
        Set-ItemProperty -Path $clsidKey -Name "(Default)" -Value $ProgId

        $inprocKey = $clsidKey + "\InprocServer32"
        New-Item -Path $inprocKey -Force | Out-Null
        Set-ItemProperty -Path $inprocKey -Name "(Default)" -Value "mscoree.dll"
        Set-ItemProperty -Path $inprocKey -Name "ThreadingModel" -Value "Both"
        Set-ItemProperty -Path $inprocKey -Name "Class" -Value $ProgId
        Set-ItemProperty -Path $inprocKey -Name "Assembly" -Value $asmFullName
        Set-ItemProperty -Path $inprocKey -Name "RuntimeVersion" -Value "v4.0.30319"
        Set-ItemProperty -Path $inprocKey -Name "CodeBase" -Value $codeBase

        $inprocVerKey = $inprocKey + "\" + $asmVersion
        New-Item -Path $inprocVerKey -Force | Out-Null
        Set-ItemProperty -Path $inprocVerKey -Name "Class" -Value $ProgId
        Set-ItemProperty -Path $inprocVerKey -Name "Assembly" -Value $asmFullName
        Set-ItemProperty -Path $inprocVerKey -Name "RuntimeVersion" -Value "v4.0.30319"
        Set-ItemProperty -Path $inprocVerKey -Name "CodeBase" -Value $codeBase

        New-Item -Path ($clsidKey + "\ProgId") -Force | Out-Null
        Set-ItemProperty -Path ($clsidKey + "\ProgId") -Name "(Default)" -Value $ProgId
        New-Item -Path ($clsidKey + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}") -Force | Out-Null
    }

    # Register in BOTH native Office Addins and WOW6432Node (covers 64-bit & 32-bit Office 2010/2013/2016/2019/2021/2024/365)
    $officeRoots = @("HKCU:\Software\Microsoft\Office")
    if ($is64Os) { $officeRoots += "HKCU:\Software\WOW6432Node\Microsoft\Office" }

    foreach ($oRoot in $officeRoots) {
        $officeAddinKey = $oRoot + "\" + $OfficeAppName + "\Addins\" + $ProgId
        New-Item -Path $officeAddinKey -Force | Out-Null
        Set-ItemProperty -Path $officeAddinKey -Name "Description" -Value $Description
        Set-ItemProperty -Path $officeAddinKey -Name "FriendlyName" -Value $FriendlyName
        New-ItemProperty -Path $officeAddinKey -Name "LoadBehavior" -Value 3 -PropertyType DWord -Force | Out-Null
    }

    # Clear DisabledItems & CrashingAddinList and whitelist in DoNotDisableAddinList for Office 2010/2013/2016/2019/2021/2024/365
    foreach ($officeVer in @("14.0", "15.0", "16.0")) {
        $resBase = "HKCU:\Software\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\Resiliency"
        foreach ($sub in @("DisabledItems", "CrashingAddinList")) {
            $dPath = $resBase + "\" + $sub
            if (Test-Path $dPath) {
                $props = Get-ItemProperty -Path $dPath -ErrorAction SilentlyContinue
                if ($props) {
                    foreach ($p in $props.PSObject.Properties) {
                        if ($p.Value -is [byte[]]) {
                            $txt = [System.Text.Encoding]::Unicode.GetString($p.Value) -replace "`0", ""
                            if ($txt -match [regex]::Escape($ProgId) -or $txt -match "quickformat" -or $txt -match "vthoeurn") {
                                Remove-ItemProperty -Path $dPath -Name $p.Name -ErrorAction SilentlyContinue
                            }
                        }
                    }
                }
            }
        }
        try {
            $doNotDisable = $resBase + "\DoNotDisableAddinList"
            New-Item -Path $doNotDisable -Force | Out-Null
            New-ItemProperty -Path $doNotDisable -Name $ProgId -Value 1 -PropertyType DWord -Force | Out-Null
        } catch {}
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
