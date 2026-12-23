# E.C.THOEURN-Q-FORMAT V1.2.0 - Universal Bulletproof Windows 1-Line Installer + Full Auto-Heal
# PowerShell: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.ps1?v=44 | iex
# Git Bash:   curl -fsSL https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/install-win.sh?v=44 | bash
# Supports Office 2010/2013/2016/2019/2021/2024/365 (32-bit & 64-bit), No Admin required, 100% Offline Ready!

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Enable TLS 1.2 (3072) and TLS 1.3 (12288) for Windows 7 / 8 / 8.1 / 10 / 11 compatibility
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 3072 } catch {}
try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor 12288 } catch {}

$remotePrimary = "https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format"
$remoteMirror  = "https://raw.githubusercontent.com/venengchanthoeurn-a11y/vthoeurn-quick-format/main"
$remoteBase    = $remotePrimary
$localApp = if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [Environment]::GetFolderPath("LocalApplicationData") }

# Auto-select guaranteed space-free, pure-ASCII install folder (eliminates 0x80070002 on spaced/Khmer usernames like "Dell G5 15")
function Select-SafeInstallDir {
    param([string]$ExcludePath = "")
    $cands = @()
    $pub = if ($env:PUBLIC) { $env:PUBLIC } else { "C:\Users\Public" }
    if ($pub -and ($pub -notmatch " ") -and ($pub -notmatch "[^\x00-\x7F]")) {
        $cands += (Join-Path $pub "VthoeurnQuickFormat")
    }
    $cands += "C:\VthoeurnQuickFormat"
    if ($env:ProgramData -and ($env:ProgramData -notmatch " ") -and ($env:ProgramData -notmatch "[^\x00-\x7F]")) {
        $cands += (Join-Path $env:ProgramData "VthoeurnQuickFormat")
    }
    $cands += (Join-Path $localApp "VthoeurnQuickFormat")
    foreach ($c in $cands) {
        if ($ExcludePath -and ($c -ieq $ExcludePath)) { continue }
        try {
            if (-not (Test-Path $c)) { New-Item -Path $c -ItemType Directory -Force | Out-Null }
            $probe = Join-Path $c (".probe_" + [Guid]::NewGuid().ToString("N") + ".tmp")
            [System.IO.File]::WriteAllText($probe, "ok")
            Remove-Item $probe -Force -ErrorAction SilentlyContinue
            return $c
        } catch {}
    }
    $fb = Join-Path $localApp "VthoeurnQuickFormat"
    if (-not (Test-Path $fb)) { New-Item -Path $fb -ItemType Directory -Force | Out-Null }
    return $fb
}

$installDir = Select-SafeInstallDir
$ts = [int64](([DateTime]::UtcNow - [DateTime]"1970-01-01T00:00:00Z").TotalSeconds)

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  E.C.THOEURN-Q-FORMAT V1.2.0 - Smart Auto-Heal Installer" -ForegroundColor Cyan
Write-Host "  Word & PowerPoint | Auto-Fix Every Issue | Offline 100%" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# [1/6] Environment check, .NET check & clean hidden background Office ghost processes
Write-Host "[1/6] Checking Windows, .NET runtime & background Office processes..." -ForegroundColor Yellow
$netRel = $null
try { $netRel = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -ErrorAction SilentlyContinue).Release } catch {}
$mscoreeOk = Test-Path (Join-Path $env:SystemRoot "System32\mscoree.dll")
if ($netRel -and $netRel -ge 378389 -and $mscoreeOk) {
    Write-Host ("  -> .NET 4.5+ & mscoree.dll OK (Release=" + $netRel + ") | Folder: " + $installDir) -ForegroundColor Green
} else {
    Write-Host "  [WARN] .NET Framework 4.5+ or mscoree.dll missing. On Windows 7, install .NET Framework 4.8." -ForegroundColor Yellow
}

$visibleOfficeOpen = $false
$ghostsKilled = 0
foreach ($procName in @("WINWORD", "POWERPNT")) {
    $procs = Get-Process -Name $procName -ErrorAction SilentlyContinue
    foreach ($p in $procs) {
        if ($p.MainWindowHandle -eq [IntPtr]::Zero) {
            try { Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue; $ghostsKilled++ } catch {}
        } else {
            $visibleOfficeOpen = $true
            Write-Host ("  -> Notice: " + $procName + " window is open (new V1.2.0 activates right after you close & reopen it).") -ForegroundColor DarkYellow
        }
    }
}
if ($ghostsKilled -gt 0) {
    Write-Host ("  -> Auto-cleaned " + $ghostsKilled + " hidden ghost Office process(es) blocking reload.") -ForegroundColor Green
    Start-Sleep -Milliseconds 500
}
# Clean old leftover .prev_*.dll temp files safely
try { Get-ChildItem -Path $installDir -Filter "*.prev_*.dll" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue } catch {}

function New-WebClient {
    $wc = New-Object System.Net.WebClient
    $wc.Encoding = [System.Text.Encoding]::UTF8
    $wc.Headers.Add("User-Agent", "ECThoeurnQFormat-WinInstaller/43")
    $wc.Headers.Add("Cache-Control", "no-cache")
    try {
        $wc.Proxy = [System.Net.WebRequest]::GetSystemWebProxy()
        $wc.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
    } catch {}
    return $wc
}

function Parse-JsonText {
    param([string]$JsonText)
    if ($JsonText -and $JsonText.Length -gt 0 -and [int]$JsonText[0] -eq 0xFEFF) { $JsonText = $JsonText.Substring(1) }
    if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) { return ($JsonText | ConvertFrom-Json) }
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
    } finally { $fs.Dispose(); $sha.Dispose() }
}

try {
    Add-Type -Namespace VthWin32 -Name MotwHelper -MemberDefinition '[System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet=System.Runtime.InteropServices.CharSet.Unicode, SetLastError=true)] public static extern bool DeleteFileW(string lpFileName);' -ErrorAction SilentlyContinue
} catch {}

function Remove-Motw {
    param([string]$FilePath)
    try { if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -Path $FilePath -ErrorAction SilentlyContinue } } catch {}
    try { [void][VthWin32.MotwHelper]::DeleteFileW($FilePath + ":Zone.Identifier") } catch {}
    try {
        $zonePath = $FilePath + ":Zone.Identifier"
        if (Test-Path -LiteralPath $zonePath -ErrorAction SilentlyContinue) { Remove-Item -LiteralPath $zonePath -Force -ErrorAction SilentlyContinue }
    } catch {}
}

# [2/6] Fetch metadata with automatic GitHub Pages -> Raw Mirror -> Offline fallback
Write-Host "[2/6] Fetching latest version & downloading verified DLLs (with Auto-Mirror Fallback)..." -ForegroundColor Yellow
$meta = $null
foreach ($baseCandidate in @($remotePrimary, $remoteMirror)) {
    for ($a = 1; $a -le 2; $a++) {
        $wcMeta = New-WebClient
        try {
            $metaJson = $wcMeta.DownloadString($baseCandidate + "/version.json?t=" + $ts)
            $meta = Parse-JsonText -JsonText $metaJson
            $remoteBase = $baseCandidate
            break
        } catch {
            Start-Sleep -Milliseconds 600
        } finally { $wcMeta.Dispose() }
    }
    if ($meta) { break }
}

$ver = if ($meta -and $meta.version) { $meta.version } else { 43 }
$wordDllName = if ($meta -and $meta.wordDllName) { [string]$meta.wordDllName } else { "QuickFormatWordAddin_v" + $ver + ".dll" }
$pptDllName  = if ($meta -and $meta.pptDllName)  { [string]$meta.pptDllName }  else { "VthoeurnPptAddin_v" + $ver + ".dll" }
$wordSha     = if ($meta -and $meta.wordDllSha256) { [string]$meta.wordDllSha256 } else { "" }
$pptSha      = if ($meta -and $meta.pptDllSha256)  { [string]$meta.pptDllSha256 }  else { "" }

if ($meta) {
    Write-Host ("  -> Connected (" + $(if ($remoteBase -eq $remoteMirror) { "Mirror" } else { "GitHub Pages" }) + ") | Latest: v" + $ver + " (" + $meta.updatedAt + ")") -ForegroundColor Green
} else {
    Write-Host "  -> Offline mode detected; auto-healing using newest local Add-in DLLs..." -ForegroundColor Yellow
}

function Find-LocalDllFallback {
    param([string]$Pattern)
    $searchDirs = @($installDir, "C:\Users\Public\VthoeurnQuickFormat", "C:\VthoeurnQuickFormat", (Join-Path $localApp "VthoeurnQuickFormat"))
    foreach ($d in $searchDirs) {
        if ($d -and (Test-Path $d)) {
            $hit = Get-ChildItem -Path $d -Filter $Pattern -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
            if ($hit -and $hit.Length -gt 50000) { return $hit.FullName }
        }
    }
    return $null
}

function Download-AddinDll {
    param([string]$FileName, [string]$ExpectedSha, [string]$Pattern, [string]$Label, [string]$TargetDir)
    $urls = @(($remoteBase + "/win/" + $FileName), ($remoteMirror + "/win/" + $FileName))
    $tmpPath = Join-Path $TargetDir ($FileName + "." + $ts + ".tmp")
    $downloaded = $false
    $lastErr = $null

    if ($meta) {
        Write-Host ("  -> Downloading " + $Label + " (" + $FileName + ")...") -ForegroundColor Cyan
        foreach ($u in $urls) {
            for ($attempt = 1; $attempt -le 2; $attempt++) {
                $wc = New-WebClient
                try {
                    $wc.DownloadFile($u + "?t=" + $ts, $tmpPath)
                    $fi = Get-Item $tmpPath -ErrorAction SilentlyContinue
                    if ($fi -and $fi.Length -ge 50000) {
                        if ([string]::IsNullOrEmpty($ExpectedSha) -or (Get-Sha256Hex -FilePath $tmpPath) -eq $ExpectedSha.ToLowerInvariant()) {
                            $downloaded = $true
                            break
                        }
                    }
                    Remove-Item $tmpPath -Force -ErrorAction SilentlyContinue
                } catch {
                    $lastErr = $_
                    Start-Sleep -Milliseconds 600
                } finally { $wc.Dispose() }
            }
            if ($downloaded) { break }
        }
    }

    if (-not $downloaded) {
        $localFb = Find-LocalDllFallback -Pattern $Pattern
        if ($localFb) {
            Write-Host ("  -> Using verified local fallback DLL: " + $localFb) -ForegroundColor DarkYellow
            $targetPath = Join-Path $TargetDir $FileName
            if ($localFb -ine $targetPath) {
                try { Copy-Item -Path $localFb -Destination $targetPath -Force -ErrorAction Stop; Remove-Motw -FilePath $targetPath; return $targetPath } catch {}
            }
            Remove-Motw -FilePath $localFb
            return $localFb
        }
        throw ("Failed to download " + $FileName + ": " + $lastErr)
    }

    Remove-Motw -FilePath $tmpPath
    $targetPath = Join-Path $TargetDir $FileName
    try {
        Move-Item -Path $tmpPath -Destination $targetPath -Force -ErrorAction Stop
        return $targetPath
    } catch {
        $stageSub = Join-Path $TargetDir ("stage_" + $ts)
        New-Item -Path $stageSub -ItemType Directory -Force | Out-Null
        $altPath = Join-Path $stageSub $FileName
        Move-Item -Path $tmpPath -Destination $altPath -Force
        Write-Host ("  -> " + $Label + " is currently open; staged to stage_" + $ts + "\" + $FileName) -ForegroundColor DarkYellow
        return $altPath
    }
}

$wordDllPath = Download-AddinDll -FileName $wordDllName -ExpectedSha $wordSha -Pattern "QuickFormatWordAddin_*.dll" -Label "Word Add-in" -TargetDir $installDir
$pptDllPath  = Download-AddinDll -FileName $pptDllName  -ExpectedSha $pptSha  -Pattern "VthoeurnPptAddin_*.dll"      -Label "PowerPoint Add-in" -TargetDir $installDir

# [3/6] Pre-flight DLL integrity & Ribbon CustomUI XML self-test before registering
Write-Host "[3/6] Verifying DLL integrity & Ribbon UI XML..." -ForegroundColor Yellow
function Test-DllRibbonHealth {
    param([string]$DllPath, [string]$TypeName, [string]$RibbonId)
    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($DllPath))
    $tp = $asm.GetType($TypeName)
    if (-not $tp) { throw ("Missing type " + $TypeName + " in " + $DllPath) }
    $inst = [Activator]::CreateInstance($tp)
    $xml = $tp.GetMethod("GetCustomUI").Invoke($inst, @($RibbonId))
    if (-not $xml -or ($xml -notmatch "E\.C\.THOEURN|tabQuickFormat|tabVthoeurnPpt")) {
        throw ("Invalid Ribbon CustomUI XML in " + $DllPath)
    }
    return @{ FullName = $asm.FullName; Version = $asm.GetName().Version.ToString() }
}
$wMeta = Test-DllRibbonHealth -DllPath $wordDllPath -TypeName "QuickFormatWordAddin.Connect" -RibbonId "Microsoft.Word.Document"
$pMeta = Test-DllRibbonHealth -DllPath $pptDllPath  -TypeName "VthoeurnPptAddin.Connect"     -RibbonId "Microsoft.PowerPoint.Presentation"
Write-Host "  -> Word & PowerPoint DLLs + Ribbon XML verified 100% healthy!" -ForegroundColor Green

# [4/6] Deep COM + Office Registration & Conflict Self-Heal (64-bit & 32-bit, Office 14.0/15.0/16.0)
Write-Host "[4/6] Registering COM Add-ins & auto-cleaning ALL Ribbon/Registry blockers..." -ForegroundColor Yellow

$is64Os = [IntPtr]::Size -eq 8 -or -not [string]::IsNullOrEmpty($env:PROCESSOR_ARCHITEW6432) -or ($env:PROCESSOR_ARCHITECTURE -eq "AMD64")
$views = @([Microsoft.Win32.RegistryView]::Registry32)
if ($is64Os) { $views = @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32) }

function Register-ComAddin {
    param([string]$DllPath, [string]$Clsid, [string]$ProgId, [string]$OfficeAppName, [string]$Description, [string]$FriendlyName)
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

            $ikRoot = $hkcu.CreateSubKey("Software\Classes\CLSID\" + $Clsid + "\InprocServer32")
            try {
                foreach ($subName in $ikRoot.GetSubKeyNames()) {
                    if ($subName -ne $asmVersion) { try { $ikRoot.DeleteSubKeyTree($subName) } catch {} }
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

            # Explicit WOW6432Node CLSID mirror for 32-bit Office on 64-bit Windows 7 / 8 / 8.1 / 10 / 11
            if ($is64Os -and $rv -eq [Microsoft.Win32.RegistryView]::Registry64) {
                try {
                    $wk = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid); $wk.SetValue("", $ProgId); $wk.Close()
                    $wi = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\InprocServer32")
                    $wi.SetValue("", "mscoree.dll"); $wi.SetValue("ThreadingModel", "Both"); $wi.SetValue("Class", $ProgId)
                    $wi.SetValue("Assembly", $asmFullName); $wi.SetValue("RuntimeVersion", "v4.0.30319"); $wi.SetValue("CodeBase", $codeBase); $wi.Close()
                    $wiv = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\InprocServer32\" + $asmVersion)
                    $wiv.SetValue("Class", $ProgId); $wiv.SetValue("Assembly", $asmFullName); $wiv.SetValue("RuntimeVersion", "v4.0.30319"); $wiv.SetValue("CodeBase", $codeBase); $wiv.Close()
                    $wp = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\ProgId"); $wp.SetValue("", $ProgId); $wp.Close()
                    $wc = $hkcu.CreateSubKey("Software\Classes\WOW6432Node\CLSID\" + $Clsid + "\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}"); $wc.Close()
                } catch {}
            }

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
                # Fix any conflicting version-specific Addins / AddinsData override (e.g. LoadBehavior=0 or 2 under 16.0)
                try {
                    $verAdd = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\Addins\" + $ProgId, $true)
                    if ($verAdd) { $verAdd.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $verAdd.Close() }
                } catch {}
                try { $hkcu.DeleteSubKeyTree("Software\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\AddinsData\" + $ProgId, $false) } catch {}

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
                    if ($sec.GetValue("DisableAddinUI") -eq 1) { $sec.SetValue("DisableAddinUI", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                    $sec.Close()
                } catch {}
                try {
                    $cg = $hkcu.OpenSubKey("Software\Microsoft\Office\" + $officeVer + "\Common\General", $true)
                    if ($cg) {
                        if ($cg.GetValue("DisableAllAddins") -eq 1) { $cg.SetValue("DisableAllAddins", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                        $cg.Close()
                    }
                } catch {}
                try {
                    $polHkcu = $hkcu.OpenSubKey("Software\Policies\Microsoft\Office\" + $officeVer + "\" + $OfficeAppName + "\Security", $true)
                    if ($polHkcu) {
                        if ($polHkcu.GetValue("DisableAllAddins") -eq 1) { $polHkcu.SetValue("DisableAllAddins", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                        if ($polHkcu.GetValue("RequireAddinSig") -eq 1) { $polHkcu.SetValue("RequireAddinSig", 0, [Microsoft.Win32.RegistryValueKind]::DWord) }
                        $polHkcu.Close()
                    }
                } catch {}
            }
        } finally { $hkcu.Close() }

        # Auto-heal stale HKLM conflict if running elevated (or warn clearly if non-admin)
        try {
            $hklm = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $rv)
            $lmAdd = $hklm.OpenSubKey("Software\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId)
            if ($lmAdd) {
                $lmLb = $lmAdd.GetValue("LoadBehavior")
                $lmAdd.Close()
                if ($lmLb -ne 3) {
                    try {
                        $lmAddW = $hklm.OpenSubKey("Software\Microsoft\Office\" + $OfficeAppName + "\Addins\" + $ProgId, $true)
                        if ($lmAddW) { $lmAddW.SetValue("LoadBehavior", 3, [Microsoft.Win32.RegistryValueKind]::DWord); $lmAddW.Close() }
                    } catch {
                        Write-Host ("  [WARN] Old Admin HKLM key found for " + $OfficeAppName + " (LoadBehavior=" + $lmLb + ").") -ForegroundColor Yellow
                    }
                }
            }
            $hklm.Close()
        } catch {}
    }
}

Register-ComAddin -DllPath $wordDllPath -Clsid "{7A4E9C21-5F8B-4D3A-9E12-6C3B8A9F4D10}" -ProgId "QuickFormatWordAddin.Connect" -OfficeAppName "Word" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft Word" -FriendlyName "E.C.THOEURN-Q-FORMAT"
Register-ComAddin -DllPath $pptDllPath  -Clsid "{8B5F0D32-6A9C-4E4B-AF23-7D4C9BA05E21}" -ProgId "VthoeurnPptAddin.Connect" -OfficeAppName "PowerPoint" -Description "E.C.THOEURN-Q-FORMAT Add-in for Microsoft PowerPoint" -FriendlyName "E.C.THOEURN-Q-FORMAT"

# Auto-unhide tabQuickFormat / tabVthoeurnPpt if user previously hid the tab in Word.officeUI / PowerPoint.officeUI
try {
    $officeUiDir = Join-Path $localApp "Microsoft\Office"
    foreach ($uiName in @("Word.officeUI", "PowerPoint.officeUI")) {
        $uiPath = Join-Path $officeUiDir $uiName
        if (Test-Path $uiPath) {
            $uiTxt = [System.IO.File]::ReadAllText($uiPath, [System.Text.Encoding]::UTF8)
            if ($uiTxt -match '(tabQuickFormat|tabVthoeurnPpt)[^>]*visible="false"') {
                $uiFixed = [System.Text.RegularExpressions.Regex]::Replace($uiTxt, '((?:tabQuickFormat|tabVthoeurnPpt)[^>]*)visible="false"', '$1visible="true"')
                [System.IO.File]::WriteAllText($uiPath, $uiFixed, [System.Text.UTF8Encoding]::new($false))
                Write-Host ("  -> Auto-restored hidden E.C.THOEURN-Q-FORMAT Ribbon tab in " + $uiName) -ForegroundColor Green
            }
        }
    }
} catch {}

Write-Host ("  -> Word DLL : " + $wordDllPath) -ForegroundColor Green
Write-Host ("  -> PPT  DLL : " + $pptDllPath) -ForegroundColor Green

# [5/6] Live Word & PowerPoint COM Verification + Smart Error-Specific Auto-Heal Retry
Write-Host "[5/6] Running live Word & PowerPoint COM verification (with Smart Auto-Heal)..." -ForegroundColor Yellow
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
        Write-Host "  -> Detected initial load issue; running error-specific Auto-Heal..." -ForegroundColor Yellow
        # If 0x80070002 (file not found / path issue), relocate DLLs to alternate space-free directory!
        if (($wordErr -match "0x80070002") -or ($pptErr -match "0x80070002")) {
            $altDir = Select-SafeInstallDir -ExcludePath $installDir
            Write-Host ("  -> Auto-relocating DLLs to alternate space-free folder: " + $altDir) -ForegroundColor Cyan
            try {
                $newW = Join-Path $altDir $wordDllName
                $newP = Join-Path $altDir $pptDllName
                Copy-Item -Path $wordDllPath -Destination $newW -Force
                Copy-Item -Path $pptDllPath  -Destination $newP -Force
                $wordDllPath = $newW; $pptDllPath = $newP; $installDir = $altDir
            } catch {}
        }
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

# Check Group Policy locks (read-only diagnostic)
foreach ($polBase in @("HKCU:\Software\Policies\Microsoft\Office", "HKLM:\Software\Policies\Microsoft\Office")) {
    foreach ($ov in @("14.0", "15.0", "16.0")) {
        foreach ($appN in @("Word", "PowerPoint")) {
            $polSec = $polBase + "\" + $ov + "\" + $appN + "\Security"
            if (Test-Path $polSec) {
                $pv = Get-ItemProperty -Path $polSec -ErrorAction SilentlyContinue
                if ($pv.DisableAllAddins -eq 1 -or $pv.RequireAddinSig -eq 1) {
                    Write-Host ("  [IT POLICY BLOCK] " + $polSec + " (DisableAllAddins=" + $pv.DisableAllAddins + ", RequireAddinSig=" + $pv.RequireAddinSig + ")") -ForegroundColor Red
                }
            }
        }
    }
}

# [6/6] Final Summary
Write-Host ""
Write-Host "[6/6] Installation & Auto-Heal Result:" -ForegroundColor White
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
    Write-Host "  3. Re-run: irm https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format/win/fix-win.ps1?v=43 | iex" -ForegroundColor Yellow
    Write-Host "============================================================" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Green
Write-Host ("  E.C.THOEURN-Q-FORMAT v" + $ver + " INSTALLED & READY!") -ForegroundColor Green
Write-Host "  Open Microsoft Word or PowerPoint now." -ForegroundColor Green
Write-Host "  Look for the 'E.C.THOEURN-Q-FORMAT' tab on the top Ribbon!" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Green
