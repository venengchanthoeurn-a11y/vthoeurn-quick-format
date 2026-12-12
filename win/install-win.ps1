# E.C.THOEURN-Q-FORMAT — Windows 1-Line Terminal Installer (PowerShell / Git Bash)
# Usage (PowerShell): irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.ps1 | iex
# Usage (Git Bash):   curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.sh | bash
# Installs latest Word & PowerPoint Add-ins into %LOCALAPPDATA%\VthoeurnQuickFormat (No Admin required, 100% Offline Ready!)

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 -bor [Net.SecurityProtocolType]::Tls11 -bor [Net.SecurityProtocolType]::Tls } catch {}

$remoteBase = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
$installDir = Join-Path $env:LOCALAPPDATA "VthoeurnQuickFormat"
New-Item -Path $installDir -ItemType Directory -Force | Out-Null

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT — Windows Terminal Installer" -ForegroundColor Cyan
Write-Host "  Word & PowerPoint • Offline 100% + Auto-Update (No Admin)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

$ts = [DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
Write-Host "[1/3] Fetching latest version metadata from GitHub Pages..." -ForegroundColor Yellow
$meta = Invoke-RestMethod -Uri "$remoteBase/version.json?t=$ts" -TimeoutSec 25
$ver = if ($meta.version) { $meta.version } else { 32 }
$wordDllName = if ($meta.wordDll) { $meta.wordDll } else { "QuickFormatWordAddin_v$ver.dll" }
$wordUrl     = if ($meta.wordUrl) { $meta.wordUrl } else { "$remoteBase/win/$wordDllName" }
$wordSha     = if ($meta.wordSha256) { [string]$meta.wordSha256 } else { "" }
$pptDllName  = if ($meta.pptDll) { $meta.pptDll } else { "VthoeurnPptAddin_v$ver.dll" }
$pptUrl      = if ($meta.pptUrl) { $meta.pptUrl } else { "$remoteBase/win/$pptDllName" }
$pptSha      = if ($meta.pptSha256) { [string]$meta.pptSha256 } else { "" }

Write-Host "  -> Latest version: v$ver (updatedAt: $($meta.updatedAt))" -ForegroundColor Green

function Download-AddinDll {
    param(
        [string]$Url,
        [string]$FileName,
        [string]$ExpectedSha,
        [string]$Label
    )
    $tmpPath = Join-Path $installDir ($FileName + ".tmp")
    Write-Host "[2/3] Downloading $Label ($FileName)..." -ForegroundColor Yellow
    Invoke-WebRequest -Uri "$Url?t=$ts" -OutFile $tmpPath -UseBasicParsing -TimeoutSec 60

    $fi = Get-Item $tmpPath
    if (-not $fi.Exists -or $fi.Length -lt 10240) {
        Remove-Item $tmpPath -Force -ErrorAction SilentlyContinue
        throw "Downloaded file too small for $FileName"
    }

    if (-not [string]::IsNullOrWhiteSpace($ExpectedSha)) {
        $actualSha = (Get-FileHash $tmpPath -Algorithm SHA256).Hash.ToLowerInvariant()
        if ($actualSha -ne $ExpectedSha.ToLowerInvariant()) {
            Remove-Item $tmpPath -Force -ErrorAction SilentlyContinue
            throw "SHA-256 mismatch for $FileName (expected $ExpectedSha, got $actualSha)"
        }
    }

    try { Unblock-File -Path $tmpPath -ErrorAction SilentlyContinue } catch {}

    $targetPath = Join-Path $installDir $FileName
    try {
        Move-Item -Path $tmpPath -Destination $targetPath -Force -ErrorAction Stop
        return $targetPath
    } catch {
        # Target DLL currently locked by an open Word/PowerPoint window -> stage inside unique subfolder keeping EXACT canonical filename so CLR AssemblyName matches 100%!
        $stageSub = Join-Path $installDir ("stage_" + $ts)
        New-Item -Path $stageSub -ItemType Directory -Force | Out-Null
        $altPath = Join-Path $stageSub $FileName
        Move-Item -Path $tmpPath -Destination $altPath -Force
        Write-Host "  -> $Label is currently open; staged new build to stage_$ts\$FileName (activates on restart)." -ForegroundColor DarkYellow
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
    if (-not (Test-Path $DllPath)) { throw "File not found: $DllPath" }
    # Load metadata from raw bytes so PowerShell never keeps a file lock on DllPath!
    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($DllPath))
    $asmFullName = $asm.FullName
    $asmVersion  = $asm.GetName().Version.ToString()
    $codeBase    = ([System.Uri]$DllPath).AbsoluteUri

    Write-Host "[3/3] Registering $OfficeAppName Add-in ($ProgId)..." -ForegroundColor Cyan

    $classRoots = @("HKCU:\Software\Classes", "HKCU:\Software\Classes\WOW6432Node")
    foreach ($root in $classRoots) {
        if ($root -like "*WOW6432Node" -and -not [Environment]::Is64BitOperatingSystem) { continue }

        $progIdKey = "$root\$ProgId"
        New-Item -Path $progIdKey -Force | Out-Null
        Set-ItemProperty -Path $progIdKey -Name "(Default)" -Value $ProgId
        New-Item -Path "$progIdKey\CLSID" -Force | Out-Null
        Set-ItemProperty -Path "$progIdKey\CLSID" -Name "(Default)" -Value $Clsid

        $clsidKey = "$root\CLSID\$Clsid"
        New-Item -Path $clsidKey -Force | Out-Null
        Set-ItemProperty -Path $clsidKey -Name "(Default)" -Value $ProgId

        $inprocKey = "$clsidKey\InprocServer32"
        New-Item -Path $inprocKey -Force | Out-Null
        Set-ItemProperty -Path $inprocKey -Name "(Default)" -Value "mscoree.dll"
        Set-ItemProperty -Path $inprocKey -Name "ThreadingModel" -Value "Both"
        Set-ItemProperty -Path $inprocKey -Name "Class" -Value $ProgId
        Set-ItemProperty -Path $inprocKey -Name "Assembly" -Value $asmFullName
        Set-ItemProperty -Path $inprocKey -Name "RuntimeVersion" -Value "v4.0.30319"
        Set-ItemProperty -Path $inprocKey -Name "CodeBase" -Value $codeBase

        $inprocVerKey = "$inprocKey\$asmVersion"
        New-Item -Path $inprocVerKey -Force | Out-Null
        Set-ItemProperty -Path $inprocVerKey -Name "Class" -Value $ProgId
        Set-ItemProperty -Path $inprocVerKey -Name "Assembly" -Value $asmFullName
        Set-ItemProperty -Path $inprocVerKey -Name "RuntimeVersion" -Value "v4.0.30319"
        Set-ItemProperty -Path $inprocVerKey -Name "CodeBase" -Value $codeBase

        New-Item -Path "$clsidKey\ProgId" -Force | Out-Null
        Set-ItemProperty -Path "$clsidKey\ProgId" -Name "(Default)" -Value $ProgId
        New-Item -Path "$clsidKey\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}" -Force | Out-Null
    }

    $officeAddinKey = "HKCU:\Software\Microsoft\Office\$OfficeAppName\Addins\$ProgId"
    New-Item -Path $officeAddinKey -Force | Out-Null
    Set-ItemProperty -Path $officeAddinKey -Name "Description" -Value $Description
    Set-ItemProperty -Path $officeAddinKey -Name "FriendlyName" -Value $FriendlyName
    New-ItemProperty -Path $officeAddinKey -Name "LoadBehavior" -Value 3 -PropertyType DWord -Force | Out-Null

    foreach ($officeVer in @("15.0", "16.0")) {
        $disabledPath = "HKCU:\Software\Microsoft\Office\$officeVer\$OfficeAppName\Resiliency\DisabledItems"
        if (Test-Path $disabledPath) {
            $props = Get-ItemProperty -Path $disabledPath -ErrorAction SilentlyContinue
            if ($props) {
                foreach ($p in $props.PSObject.Properties) {
                    if ($p.Value -is [byte[]]) {
                        $txt = [System.Text.Encoding]::Unicode.GetString($p.Value) -replace "`0", ""
                        if ($txt -match [regex]::Escape($ProgId) -or $txt -match "quickformat" -or $txt -match "vthoeurn") {
                            Remove-ItemProperty -Path $disabledPath -Name $p.Name -ErrorAction SilentlyContinue
                        }
                    }
                }
            }
        }
    }
}

$wordDllPath = Download-AddinDll -Url $wordUrl -FileName $wordDllName -ExpectedSha $wordSha -Label "Word Add-in"
$pptDllPath  = Download-AddinDll -Url $pptUrl  -FileName $pptDllName  -ExpectedSha $pptSha  -Label "PowerPoint Add-in"

Register-ComAddin -DllPath $wordDllPath -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft Word" -FriendlyName "E.C.THOEURN-Q-FORMAT"
Register-ComAddin -DllPath $pptDllPath  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft PowerPoint" -FriendlyName "E.C.THOEURN-Q-FORMAT"

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host "  E.C.THOEURN-Q-FORMAT v$ver installed successfully!" -ForegroundColor Green
Write-Host "  Install folder: $installDir" -ForegroundColor Green
Write-Host "  Offline Ready:  100% (No Internet required to run)" -ForegroundColor Green
Write-Host "  Please close and reopen Microsoft Word & PowerPoint." -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
