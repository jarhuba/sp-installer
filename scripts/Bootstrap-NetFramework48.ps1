<#
.SYNOPSIS
    Bootstrap installer for Microsoft .NET Framework 4.8 and Windows Server 2012 R2 prerequisites.

.DESCRIPTION
    Performs pre-flight environment checks and installation in CLI before launching the main WinForms GUI:
      1. Detects Windows Operating System version and architecture (Windows Server 2012 R2 - 2025, Windows 7 SP1 - 11).
      2. For Windows Server 2012 R2 / Windows 8.1: downloads and installs the Servicing Stack Update (KB3021910),
         Root Certificates Update, and Universal C Runtime (KB2999226) from modular config/links-*.json manifests.
      3. For all Windows platforms: downloads and installs .NET Framework 4.8 offline installer
         (NDP48-x86-x64-AllOS-ENU.exe) and WMF 5.1 (if PowerShell < 5.1) from config/links-*.json.
      4. Manages reboot requirements (RunOnce auto-resume) and returns control to install-sp.ps1.

.PARAMETER ProjectRoot
    Root directory of the sp-installer project.

.PARAMETER DlDir
    Directory where downloaded packages are stored (DL).

.PARAMETER ConfigDir
    Configuration directory containing modular links-*.json catalogs, languages, and state files.

.PARAMETER StateDir
    Directory for storing persistent installation state across reboots.

.PARAMETER CallerScript
    Full path to the main installer script to resume after reboot.

.PARAMETER OriginalUser
    Original interactive Windows user account prior to elevation.

.PARAMETER CalledFromMain
    Indicates that the bootstrap script was invoked by install-sp.ps1.

.PARAMETER ForceReboot
    Forces an immediate system restart if .NET Framework 4.8 installation requires a reboot.

.PARAMETER NoReboot
    Suppresses automatic system restart even if a reboot is required.

.EXAMPLE
    .\scripts\Bootstrap-NetFramework48.ps1 -CalledFromMain

.NOTES
    File Name: Bootstrap-NetFramework48.ps1
    Requires:  PowerShell 2.0+ (Administrator privileges; Windows 7 SP1 / Server 2012 R2+)
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [string]$ProjectRoot = "",
    [string]$DlDir = "",
    [string]$ConfigDir = "",
    [string]$StateDir = "",
    [string]$CallerScript = "",
    [string]$OriginalUser = "",
    [switch]$CalledFromMain,
    [switch]$ForceReboot,
    [switch]$NoReboot,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$ErrorActionPreference = "Stop"

$bootstrapScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
$coreModuleBootstrap = Join-Path $bootstrapScriptDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreModuleBootstrap -ErrorAction SilentlyContinue) {
    . $coreModuleBootstrap
    if (Get-Command Disable-SPConsoleQuickEdit -ErrorAction SilentlyContinue) {
        Disable-SPConsoleQuickEdit
    }
    if (Get-Command Set-SPConsoleWindowLayout -ErrorAction SilentlyContinue) {
        Set-SPConsoleWindowLayout
    }
}

# Ensure %TEMP% and %TMP% point to a local fixed drive (.NET 4.8 Setup.exe fails with code 5101 if %TEMP% is a UNC path)
if ([string]::IsNullOrEmpty(([string]($env:TEMP)).Trim()) -or $env:TEMP -like "\\*") {
    $env:TEMP = Join-Path "$env:windir\Temp" "sp-installer-temp"
    $env:TMP = $env:TEMP
    if (-not (Test-Path $env:TEMP)) { New-Item -ItemType Directory -Path $env:TEMP -Force | Out-Null }
}

# Enable modern TLS protocols (PowerShell 2.0 / CLR 2.0 safe)
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Enum]::ToObject([Net.SecurityProtocolType], 3072)
} catch { }

function ConvertTo-BootstrapPSObject {
    param($InputObj)
    if ($null -eq $InputObj) { return $null }
    if ($InputObj -is [System.Collections.IDictionary]) {
        $pso = New-Object PSObject
        foreach ($k in $InputObj.Keys) {
            $pso | Add-Member -MemberType NoteProperty -Name ([string]$k) -Value (ConvertTo-BootstrapPSObject -InputObj $InputObj[$k]) -Force
        }
        return $pso
    }
    if (($InputObj -is [System.Collections.IEnumerable]) -and -not ($InputObj -is [string])) {
        $arr = New-Object System.Collections.ArrayList
        foreach ($item in $InputObj) {
            $null = $arr.Add((ConvertTo-BootstrapPSObject -InputObj $item))
        }
        return ,$arr.ToArray()
    }
    return $InputObj
}

function ConvertFrom-BootstrapJson {
    param([string]$JsonText)
    if ([string]::IsNullOrEmpty(([string]($JsonText)).Trim())) { return $null }
    if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) {
        return (ConvertFrom-Json -InputObject $JsonText)
    }
    try {
        Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength = 67108864
        $rawObj = $ser.DeserializeObject($JsonText)
        return (ConvertTo-BootstrapPSObject -InputObj $rawObj)
    } catch {
        return $null
    }
}

function ConvertTo-BootstrapJson {
    param($InputObject, [int]$Depth = 4)
    if (Get-Command ConvertTo-Json -ErrorAction SilentlyContinue) {
        return ($InputObject | ConvertTo-Json -Depth $Depth)
    }
    try {
        Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength = 67108864
        return $ser.Serialize($InputObject)
    } catch {
        return "{}"
    }
}

function Get-BootstrapFileSha256 {
    param([string]$FilePath)
    if (Get-Command Get-FileHash -ErrorAction SilentlyContinue) {
        $fh = Get-FileHash -LiteralPath $FilePath -Algorithm SHA256 -ErrorAction SilentlyContinue
        if ($fh) { return $fh.Hash }
        return ""
    }
    $sha = New-Object System.Security.Cryptography.SHA256Managed
    $fs = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $bytes = $sha.ComputeHash($fs)
        return ([System.BitConverter]::ToString($bytes)).Replace("-", "").ToUpperInvariant()
    } finally {
        $fs.Close()
        $fs.Dispose()
        try { $sha.Clear() } catch { }
    }
}

# ------------------------------------------------------------------------------
# 1. DIRECTORY SETUP
# ------------------------------------------------------------------------------
function Test-BootstrapNetworkPath {
    param([string]$PathToCheck)
    if ([string]::IsNullOrEmpty(([string]($PathToCheck)).Trim())) { return $false }
    if ($PathToCheck -like "\\*" -or $PathToCheck -like "*::\\*") { return $true }
    if ($PathToCheck -match '^([a-zA-Z]):') {
        $drv = $matches[1].ToUpper()
        try {
            $di = New-Object System.IO.DriveInfo($drv)
            if ($di.DriveType -eq [System.IO.DriveType]::Network) { return $true }
        } catch { }
        try {
            if (Test-Path "HKCU:\Network\$drv") { return $true }
        } catch { }
    }
    return $false
}

function Get-BootstrapLocalWorkRoot {
    param([string]$UserHint = "")
    if (-not [string]::IsNullOrEmpty(([string]($env:SP_INSTALL_DIR)).Trim()) -and $env:SP_INSTALL_DIR -match '^[A-Za-z]:\\' -and $env:SP_INSTALL_DIR -notmatch '(?i)\\Desktop\\') {
        return $env:SP_INSTALL_DIR
    }
    $progData = if (-not [string]::IsNullOrEmpty(([string]($env:ProgramData)).Trim()) -and $env:ProgramData -match '^[A-Za-z]:\\') {
        $env:ProgramData
    } else {
        "C:\ProgramData"
    }
    return (Join-Path $progData "sp-install")
}

if (-not $ProjectRoot) {
    $scriptFolder = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
    $ProjectRoot = Split-Path -Parent $scriptFolder
}

$isBootstrapNetSource = (Test-BootstrapNetworkPath $ProjectRoot) -or (Test-BootstrapNetworkPath $CallerScript)
$LocalWorkRoot = Get-BootstrapLocalWorkRoot -UserHint $OriginalUser

if (-not $DlDir) { $DlDir = Join-Path $ProjectRoot "DL" }
if (-not $ConfigDir) { $ConfigDir = Join-Path $ProjectRoot "config" }
$LinksFile = Join-Path $ConfigDir "links-windows-updates.json"
if (-not (Test-Path -LiteralPath $LinksFile)) {
    $LinksFile = Join-Path $ConfigDir "links-w2012r2-updates.json"
}

$isDlWritable = $true
if (Test-BootstrapNetworkPath $DlDir) {
    $isDlWritable = $false
    try {
        if (-not (Test-Path -LiteralPath $DlDir -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $DlDir -Force -ErrorAction Stop | Out-Null
        }
        $probeFile = Join-Path $DlDir "sp_write_probe_$PID.tmp"
        [System.IO.File]::WriteAllText($probeFile, "ok", [System.Text.Encoding]::ASCII)
        try { [System.IO.File]::Delete($probeFile) } catch { Remove-Item -LiteralPath $probeFile -Force -ErrorAction SilentlyContinue }
        $isDlWritable = $true
    } catch {
        $isDlWritable = $false
    }
}

if ($isBootstrapNetSource -or -not $isDlWritable) {
    if (-not $StateDir -or (Test-BootstrapNetworkPath $StateDir)) {
        $StateDir = Join-Path $LocalWorkRoot "config\state"
    }
    $localFolders = @(
        $LocalWorkRoot,
        (Join-Path $LocalWorkRoot "InstallersUnpacked"),
        (Join-Path $LocalWorkRoot "SharePointFundation2013"),
        $StateDir,
        (Join-Path $LocalWorkRoot "logs")
    )
    if (-not $isDlWritable) {
        $localFolders += @(
            (Join-Path $LocalWorkRoot "DL"),
            (Join-Path $LocalWorkRoot "DL\windows-7sp1\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-81\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-2012r2\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-2016\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-2019\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-2022\updates"),
            (Join-Path $LocalWorkRoot "DL\windows-2025\updates")
        )
    }
    foreach ($lf in $localFolders) {
        if (-not (Test-Path -LiteralPath $lf -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $lf -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }
}
else {
    if (-not $StateDir) { $StateDir = Join-Path $ConfigDir "state" }
    $requiredFolders = @(
        $DlDir,
        (Join-Path $DlDir "windows-7sp1\updates"),
        (Join-Path $DlDir "windows-81\updates"),
        (Join-Path $DlDir "windows-2012r2\updates"),
        (Join-Path $DlDir "windows-2016\updates"),
        (Join-Path $DlDir "windows-2019\updates"),
        (Join-Path $DlDir "windows-2022\updates"),
        (Join-Path $DlDir "windows-2025\updates"),
        $StateDir,
        $ConfigDir
    )
    foreach ($f in $requiredFolders) {
        if (-not (Test-Path -LiteralPath $f -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $f -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }
}

if (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue) {
    Set-SPDirectoryAdminOnlyAcl -DirectoryPath $StateDir
}

# ------------------------------------------------------------------------------
# 2. LOGGING & LOCALIZATION HELPER
# ------------------------------------------------------------------------------
if (Get-Command Initialize-SPLocalization -ErrorAction SilentlyContinue) {
    $null = Initialize-SPLocalization -Language $Language -StateDir $StateDir -LanguagesDir (Join-Path $ConfigDir "languages")
}

function Get-BootstrapText {
    param(
        [string]$Key,
        [string]$Default,
        [object[]]$FormatArgs = @()
    )
    if (Get-Command Get-SPText -ErrorAction SilentlyContinue) {
        return Get-SPText -Key $Key -Default $Default -FormatArgs $FormatArgs
    }
    if ($FormatArgs -and $FormatArgs.Count -gt 0) {
        try { return ($Default -f $FormatArgs) } catch { return $Default }
    }
    return $Default
}

function Write-BootstrapLog {
    param(
        [string]$Message,
        [ValidateSet("Info", "Success", "Warning", "Error", "Cyan")]
        [string]$Type = "Info"
    )
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $prefix = "[$ts] [NET-BOOTSTRAP]"
    $logLine = switch ($Type) {
        "Success" { "$prefix [OK] $Message" }
        "Warning" { "$prefix [WARN] $Message" }
        "Error"   { "$prefix [ERROR] $Message" }
        "Cyan"    { "$prefix [INFO] $Message" }
        default   { "$prefix $Message" }
    }
    switch ($Type) {
        "Success" { Write-Host $logLine -ForegroundColor Green }
        "Warning" { Write-Host $logLine -ForegroundColor Yellow }
        "Error"   { Write-Host $logLine -ForegroundColor Red }
        "Cyan"    { Write-Host $logLine -ForegroundColor Cyan }
        default   { Write-Host $logLine -ForegroundColor White }
    }
    try {
        if ($LocalWorkRoot) {
            $bootLogDir = Join-Path $LocalWorkRoot "logs"
            if (-not (Test-Path -LiteralPath $bootLogDir -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $bootLogDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            $bootLogFile = Join-Path $bootLogDir "bootstrap_net48.log"
            [System.IO.File]::AppendAllText($bootLogFile, ($logLine + [Environment]::NewLine), [System.Text.Encoding]::UTF8)
        }
    } catch { }
}

# ------------------------------------------------------------------------------
# 3. HELPER FUNCTIONS: MANIFEST, DOWNLOAD & VERIFICATION
# ------------------------------------------------------------------------------
function Load-LinksCatalog {
    param([string]$FilePath)
    $cfgDir = if ($FilePath) { Split-Path -Parent $FilePath } else { $ConfigDir }
    $items = @()
    $winUpdFn = if (Test-Path -LiteralPath (Join-Path $cfgDir "links-windows-updates.json")) { "links-windows-updates.json" } else { "links-w2012r2-updates.json" }
    foreach ($fn in @($winUpdFn, "links-prerequirements.json", "links.json")) {
        $cand = Join-Path $cfgDir $fn
        if (Test-Path -LiteralPath $cand) {
            try {
                $rawText = [System.IO.File]::ReadAllText($cand, [System.Text.Encoding]::UTF8)
                $raw = ConvertFrom-BootstrapJson -JsonText $rawText
                if ($raw -and $raw.PSObject.Properties['items']) {
                    $items += @($raw.items)
                } elseif ($raw) {
                    $items += @($raw)
                }
            } catch { }
        }
    }
    if ($items.Count -eq 0) {
        throw "Links manifest files not found in: $cfgDir"
    }
    return $items
}

function Invoke-DownloadWithProgress {
    param(
        [string]$Url,
        [string]$DestinationPath,
        [string]$ExpectedHash = "",
        [int64]$ExpectedSize = 0,
        [string]$DisplayName = ""
    )

    $fileName = Split-Path -Leaf $DestinationPath
    $destFolder = Split-Path -Parent $DestinationPath

    # Verify if file already exists
    if (Test-Path -LiteralPath $DestinationPath -ErrorAction SilentlyContinue) {
        $existing = Get-Item -LiteralPath $DestinationPath -ErrorAction SilentlyContinue
        if ($existing -and $existing.Length -gt 0) {
            $sizeOk = ($ExpectedSize -le 0) -or ($existing.Length -eq $ExpectedSize)
            if (-not [string]::IsNullOrEmpty(([string]($ExpectedHash)).Trim())) {
                Write-BootstrapLog "Verifying checksum of existing file: $fileName..." "Info"
                $curHash = Get-BootstrapFileSha256 -FilePath $DestinationPath
                if ($curHash -ieq $ExpectedHash.Trim()) {
                    Write-BootstrapLog "File already exists and passed SHA256 verification: $fileName" "Success"
                    return $true
                } else {
                    Write-BootstrapLog "Existing file checksum mismatch! Re-downloading $fileName..." "Warning"
                    Remove-Item -LiteralPath $DestinationPath -Force -ErrorAction SilentlyContinue
                }
            } elseif ($sizeOk) {
                Write-BootstrapLog "File already exists: $fileName" "Success"
                return $true
            } else {
                Write-BootstrapLog "Existing file size mismatch ($($existing.Length) != $ExpectedSize)! Re-downloading $fileName..." "Warning"
                Remove-Item -LiteralPath $DestinationPath -Force -ErrorAction SilentlyContinue
            }
        }
    }

    if (-not (Test-Path -LiteralPath $destFolder -ErrorAction SilentlyContinue)) {
        New-Item -ItemType Directory -Path $destFolder -Force -ErrorAction SilentlyContinue | Out-Null
    }

    Write-BootstrapLog "Downloading $DisplayName ($fileName)..." "Cyan"
    Write-BootstrapLog "Source URL: $Url" "Info"

    $hostTag = if ($env:COMPUTERNAME) { ($env:COMPUTERNAME -replace '[^A-Za-z0-9_-]', '') } else { "host" }
    $tempPath = "$DestinationPath.$hostTag.$PID.dlpart"
    if (Test-Path -LiteralPath $tempPath -ErrorAction SilentlyContinue) { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }

    # Enable TLS 1.2 (PowerShell 2.0 / CLR 2.0 safe)
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Enum]::ToObject([Net.SecurityProtocolType], 3072)
    } catch { }

    $webReq = [System.Net.HttpWebRequest][System.Net.WebRequest]::Create($Url)
    $webReq.Timeout = 60000
    $webReq.ReadWriteTimeout = 120000
    $webReq.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) NetFrameworkBootstrap/1.0"

    $webResp = $null
    $respStream = $null
    $fileStream = $null
    $totalBytes = -1L
    $downloaded = 0L

    try {
        $webResp = $webReq.GetResponse()
        $totalBytes = [int64]$webResp.ContentLength
        $respStream = $webResp.GetResponseStream()
        $fileStream = New-Object System.IO.FileStream($tempPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)

        $buffer = New-Object byte[] 65536
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

        while (($read = $respStream.Read($buffer, 0, $buffer.Length)) -gt 0) {
            $fileStream.Write($buffer, 0, $read)
            $downloaded += [int64]$read

            if ($stopwatch.ElapsedMilliseconds -ge 500) {
                $stopwatch.Reset()
                $stopwatch.Start()
                $dlMB = [math]::Round($downloaded / 1MB, 2)
                $totMB = if ($totalBytes -gt 0) { [math]::Round($totalBytes / 1MB, 2) } else { 0 }
                $pct = if ($totalBytes -gt 0) { [math]::Round(($downloaded / $totalBytes) * 100, 1) } else { 0 }
                $pctClamped = [math]::Min(100, [math]::Max(0, [int]$pct))
                Write-Progress -Activity "Downloading $fileName" -Status "$dlMB MB / $totMB MB ($pctClamped%)" -PercentComplete $pctClamped
            }
        }
        Write-Progress -Activity "Downloading $fileName" -Completed
        if ($totalBytes -gt 0 -and $downloaded -ne $totalBytes) {
            throw "Incomplete download for $($fileName): received $downloaded of $totalBytes bytes."
        }
    }
    catch {
        if ($fileStream) { $fileStream.Close(); $fileStream.Dispose(); $fileStream = $null }
        if ($respStream) { $respStream.Close(); $respStream.Dispose(); $respStream = $null }
        if ($webResp) { $webResp.Close(); $webResp = $null }
        if (Test-Path -LiteralPath $tempPath -ErrorAction SilentlyContinue) { try { [System.IO.File]::Delete($tempPath) } catch { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue } }

        # Fallback for Windows 7 SP1 CLR 2.0 (prior to .NET 4.8) using native OS WinHTTP TLS 1.2
        $winHttpOk = $false
        if ($PSVersionTable.PSVersion.Major -lt 3) {
            $wh = $null
            try {
                Write-BootstrapLog "CLR 2.0 HTTPS fallback: downloading $fileName via WinHTTP TLS 1.2..." "Warning"
                $wh = New-Object -ComObject WinHttp.WinHttpRequest.5.1
                $wh.SetTimeouts(30000, 60000, 60000, 600000)
                $wh.Open("GET", $Url, $false)
                try { $wh.Option(9) = 2048 } catch { }
                $wh.SetRequestHeader("User-Agent", "Mozilla/5.0 (Windows NT 6.1; Win64; x64) NetFrameworkBootstrap/1.0")
                $wh.Send()
                if ([int]$wh.Status -ge 200 -and [int]$wh.Status -lt 300) {
                    $whBytes = [byte[]]$wh.ResponseBody
                    if ($whBytes -and $whBytes.Length -gt 0) {
                        [System.IO.File]::WriteAllBytes($tempPath, $whBytes)
                        $winHttpOk = $true
                    }
                }
            } catch {
                $winHttpOk = $false
            } finally {
                if ($null -ne $wh) {
                    try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($wh) } catch { }
                }
            }
        }
        if (-not $winHttpOk) {
            Write-BootstrapLog "Error during download of $($fileName): $($_.Exception.Message)" "Error"
            throw $_
        }
    }
    finally {
        if ($fileStream) { $fileStream.Flush(); $fileStream.Close(); $fileStream.Dispose() }
        if ($respStream) { $respStream.Close(); $respStream.Dispose() }
        if ($webResp) { $webResp.Close() }
    }

    if (Test-Path -LiteralPath $tempPath -ErrorAction SilentlyContinue) {
        $tmpItem = Get-Item -LiteralPath $tempPath -ErrorAction SilentlyContinue
        if (-not $tmpItem -or $tmpItem.Length -le 0) {
            try { [System.IO.File]::Delete($tempPath) } catch { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
            throw "Downloaded file '$fileName' is empty."
        }
        if ($ExpectedSize -gt 0 -and $tmpItem.Length -ne $ExpectedSize) {
            try { [System.IO.File]::Delete($tempPath) } catch { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
            throw "Downloaded file size mismatch for $($fileName)! Expected: $ExpectedSize, Actual: $($tmpItem.Length)"
        }
        if (-not [string]::IsNullOrEmpty(([string]($ExpectedHash)).Trim())) {
            Write-BootstrapLog "Verifying SHA256 checksum for $fileName..." "Info"
            $calcHash = Get-BootstrapFileSha256 -FilePath $tempPath
            if ($calcHash -ine $ExpectedHash.Trim()) {
                try { [System.IO.File]::Delete($tempPath) } catch { Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue }
                throw "SHA256 checksum mismatch for $fileName! Expected: $ExpectedHash, Computed: $calcHash"
            }
            Write-BootstrapLog "SHA256 checksum verified: $fileName" "Success"
        }
        try {
            Move-Item -LiteralPath $tempPath -Destination $DestinationPath -Force -ErrorAction Stop
        } catch {
            Copy-Item -LiteralPath $tempPath -Destination $DestinationPath -Force -ErrorAction Stop
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
        Write-BootstrapLog "Download completed successfully: $fileName" "Success"
        return $true
    }
    return $false
}

function Update-BootstrapStepState {
    param(
        [string]$StepKey,
        [string]$Status,
        [string]$Reason = ""
    )
    $progressFile = Join-Path $StateDir "progress.json"
    $dict = @{}
    if (Test-Path -LiteralPath $progressFile -ErrorAction SilentlyContinue) {
        try {
            $raw = [System.IO.File]::ReadAllText($progressFile, [System.Text.Encoding]::UTF8)
            if ($raw) {
                $obj = ConvertFrom-BootstrapJson -JsonText $raw
                if ($obj) {
                    foreach ($prop in $obj.PSObject.Properties) {
                        $dict[$prop.Name] = @{ Status = $prop.Value.Status; Reason = $prop.Value.Reason }
                    }
                }
            }
        } catch { }
    }

    $entryVal = @{
        Status  = $Status
        Reason  = $Reason
        Updated = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    }
    $dict[$StepKey] = $entryVal
    switch ($StepKey) {
        "install KB2999226"          { $dict["kb2999226"] = $entryVal }
        "install .NET Framework 4.8" { $dict["install-netfx48"] = $entryVal }
        "install KB3191564"          { $dict["kb3191564"] = $entryVal }
        "install KB3191566"          { $dict["kb3191566"] = $entryVal }
    }

    try {
        $jsonOut = ConvertTo-BootstrapJson -InputObject $dict -Depth 4
        [System.IO.File]::WriteAllText($progressFile, $jsonOut, [System.Text.Encoding]::UTF8)
    } catch { }
}

function Test-BootstrapAccountCredential {
    param(
        [string]$Domain,
        [string]$UserName,
        [string]$Password
    )
    if ([string]::IsNullOrEmpty(([string]($UserName)).Trim())) { return $false }
    $isUpn = ($UserName -like '*@*')
    $effDom = if ($isUpn) { $null } elseif ([string]::IsNullOrEmpty(([string]($Domain)).Trim()) -or $Domain -eq ".") { $env:COMPUTERNAME } else { $Domain }
    try {
        if (-not ('SPBootstrapLogonHelper' -as [type])) {
            $sig = @"
using System;
using System.Runtime.InteropServices;
public static class SPBootstrapLogonHelper {
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword,
        int dwLogonType, int dwLogonProvider, out IntPtr phToken);
    [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
    public static extern bool CloseHandle(IntPtr handle);
}
"@
            Add-Type -TypeDefinition $sig -ErrorAction Stop
        }
        $domTries = if ($isUpn) { @($null) } else { @($effDom, ".") | Select-Object -Unique }
        foreach ($domTry in $domTries) {
            $token = [IntPtr]::Zero
            $ok = [SPBootstrapLogonHelper]::LogonUser($UserName, $domTry, $Password, 2, 0, [ref]$token)
            if ($token -ne [IntPtr]::Zero) {
                $null = [SPBootstrapLogonHelper]::CloseHandle($token)
            }
            if ($ok) { return $true }
        }
    } catch { }
    return $false
}

function Enable-BootstrapWinlogonAutoLogon {
    param(
        [string]$TargetAccount,
        [string]$StateDirectory
    )
    if ([string]::IsNullOrEmpty(([string]($TargetAccount)).Trim())) { return $false }
    $isBootDc = $false
    $bootDomNb = ""
    try {
        $csBoot = Get-WmiObject -Class Win32_ComputerSystem -ErrorAction SilentlyContinue
        if ($csBoot) {
            $isBootDc = ([int]$csBoot.DomainRole -ge 4)
            if ($csBoot.PartOfDomain -and $csBoot.Domain) {
                $candEnvD = [string]$env:USERDOMAIN
                if ($candEnvD -and ($candEnvD -ine $env:COMPUTERNAME) -and ($candEnvD -ine "NT AUTHORITY") -and ($candEnvD -ine "BUILTIN") -and ($candEnvD -ine "WORKGROUP") -and ($candEnvD -ne ".")) {
                    $bootDomNb = $candEnvD
                } else {
                    $bootDomNb = ([string]$csBoot.Domain).Split('.')[0].ToUpper()
                }
            }
        }
    } catch { }

    $currDom = if ($isBootDc -and $bootDomNb) { $bootDomNb } else { $env:COMPUTERNAME }
    $currUsr = $TargetAccount.Trim()
    $isUpnAccount = $false
    if ($currUsr -match '^([^\\]+)\\(.+)$') {
        $currDom = $matches[1]
        $currUsr = $matches[2]
    } elseif ($currUsr -match '^([^@]+)@(.+)$') {
        $isUpnAccount = $true
        $currDom = if ($bootDomNb) { $bootDomNb } else { $matches[2] }
    }
    if (-not $isUpnAccount) {
        if ([string]::IsNullOrEmpty(([string]($currDom)).Trim()) -or $currDom -eq ".") {
            $currDom = if ($isBootDc -and $bootDomNb) { $bootDomNb } else { $env:COMPUTERNAME }
        } elseif ($isBootDc -and $bootDomNb -and ($currDom -ieq $env:COMPUTERNAME)) {
            $currDom = $bootDomNb
        }
    }

    $alFile = if ($StateDirectory) { Join-Path $StateDirectory "autologon.json" } else { "" }
    $explicitlyDisabled = $false
    $existingAlObj = $null
    if ($alFile -and (Test-Path -LiteralPath $alFile -ErrorAction SilentlyContinue)) {
        try {
            $rawAl = [System.IO.File]::ReadAllText($alFile, [System.Text.Encoding]::UTF8)
            if ($rawAl) {
                $existingAlObj = ConvertFrom-BootstrapJson -JsonText $rawAl
                $isBootAutoManaged = ($existingAlObj -and $existingAlObj.PSObject.Properties["bootstrapAutoManaged"] -and ($existingAlObj.bootstrapAutoManaged -eq $true))
                if ($existingAlObj -and $existingAlObj.PSObject.Properties["enabled"] -and ($existingAlObj.enabled -eq $false) -and (-not $isBootAutoManaged)) {
                    $explicitlyDisabled = $true
                }
            }
        } catch { }
    }
    if ($explicitlyDisabled) {
        return $false
    }

    $winlogonPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"
    $regPass = ""
    try {
        $wl = Get-ItemProperty -Path $winlogonPath -ErrorAction SilentlyContinue
        if ($wl -and $wl.PSObject.Properties["DefaultPassword"]) {
            $regPass = [string]$wl.DefaultPassword
        }
    } catch { }

    $candidates = New-Object System.Collections.Generic.List[string]
    if ($existingAlObj -and $existingAlObj.PSObject.Properties["protectedPassword"] -and (-not [string]::IsNullOrEmpty([string]$existingAlObj.protectedPassword))) {
        if (Get-Command Unprotect-SPAutoLogonSecret -ErrorAction SilentlyContinue) {
            $unp = Unprotect-SPAutoLogonSecret -ProtectedBase64 ([string]$existingAlObj.protectedPassword)
            if (-not [string]::IsNullOrEmpty($unp) -and -not $candidates.Contains($unp)) { $candidates.Add($unp) }
        }
    }
    if (-not [string]::IsNullOrEmpty($regPass) -and -not $candidates.Contains($regPass)) {
        $candidates.Add($regPass)
    }
    if ($StateDirectory) {
        $modeFile = Join-Path $StateDirectory "install_mode.txt"
        if (Test-Path -LiteralPath $modeFile -ErrorAction SilentlyContinue) {
            try {
                $mLines = @([System.IO.File]::ReadAllLines($modeFile, [System.Text.Encoding]::UTF8))
                if ($mLines.Count -ge 4 -and -not [string]::IsNullOrEmpty($mLines[3])) {
                    $mPass = $mLines[3].Trim()
                    if (-not $candidates.Contains($mPass)) { $candidates.Add($mPass) }
                }
            } catch { }
        }
        $accCfgFile = Join-Path $StateDirectory "sp_accounts_config.json"
        if (Test-Path -LiteralPath $accCfgFile -ErrorAction SilentlyContinue) {
            try {
                $accRaw = [System.IO.File]::ReadAllText($accCfgFile, [System.Text.Encoding]::UTF8)
                $accObj = ConvertFrom-BootstrapJson -JsonText $accRaw
                $accPwCand = if ($accObj -and $accObj.PSObject.Properties['AccountPassword'] -and $null -ne $accObj.AccountPassword) {
                    if ($accObj.AccountPassword -isnot [string] -and $accObj.AccountPassword.PSObject.Properties['value']) { [string]$accObj.AccountPassword.value }
                    elseif ([string]$accObj.AccountPassword -match '(?is)^@\{value=(.*?);\s*PSPath=') { $matches[1] }
                    else { [string]$accObj.AccountPassword }
                } else { "" }
                if (-not [string]::IsNullOrEmpty($accPwCand) -and -not $candidates.Contains($accPwCand)) {
                    $candidates.Add($accPwCand)
                }
            } catch { }
        }
    }
    $resolvedPass = ""
    foreach ($cand in $candidates) {
        if (Test-BootstrapAccountCredential -Domain $currDom -UserName $currUsr -Password $cand) {
            $resolvedPass = $cand
            break
        }
    }

    if ([string]::IsNullOrEmpty($resolvedPass)) {
        try {
            $acctDisp = if ($isUpnAccount) { $currUsr } else { "$currDom\$currUsr" }
            Write-BootstrapLog "Account password required to enable automatic Windows sign-in for '$acctDisp' after reboot." "Cyan"
            $pwPrompt = Get-BootstrapText -Key "ConsoleBootstrapPasswordPromptFmt" -Default "  Enter password for '{0}' (waiting 15s, or press Enter for manual login): " -FormatArgs @($acctDisp)
            Write-Host $pwPrompt -NoNewline -ForegroundColor Yellow
            $sbPass = New-Object System.Text.StringBuilder
            $waitDeadline = [datetime]::UtcNow.AddSeconds(15)
            $keyEntered = $false
            while ([datetime]::UtcNow -lt $waitDeadline) {
                if ([Console]::KeyAvailable) {
                    $keyEntered = $true
                    $k = [Console]::ReadKey($true)
                    if ($k.Key -eq [ConsoleKey]::Enter) {
                        break
                    } elseif ($k.Key -eq [ConsoleKey]::Backspace) {
                        if ($sbPass.Length -gt 0) {
                            $null = $sbPass.Remove($sbPass.Length - 1, 1)
                        }
                    } elseif ($k.KeyChar -ne [char]0) {
                        $null = $sbPass.Append($k.KeyChar)
                        $waitDeadline = [datetime]::UtcNow.AddSeconds(30)
                    }
                } else {
                    Start-Sleep -Milliseconds 100
                }
            }
            Write-Host ""
            if ($keyEntered -and $sbPass.Length -gt 0) {
                $typedPass = $sbPass.ToString()
                if (Test-BootstrapAccountCredential -Domain $currDom -UserName $currUsr -Password $typedPass) {
                    $resolvedPass = $typedPass
                } else {
                    Write-BootstrapLog "Entered password for '$acctDisp' failed Windows logon validation. One-time AutoAdminLogon will NOT be enabled." "Warning"
                    return $false
                }
            }
        } catch { }
    }

    if ([string]::IsNullOrEmpty($resolvedPass)) {
        return $false
    }

    try {
        New-ItemProperty -Path $winlogonPath -Name "AutoAdminLogon" -Value "1" -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $winlogonPath -Name "AutoLogonCount" -Value 1 -PropertyType DWord -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $winlogonPath -Name "ForceAutoLogon" -Value "0" -PropertyType String -Force -ErrorAction Stop | Out-Null
        if (-not $isUpnAccount) {
            New-ItemProperty -Path $winlogonPath -Name "DefaultDomainName" -Value $currDom -PropertyType String -Force -ErrorAction Stop | Out-Null
        } else {
            Remove-ItemProperty -Path $winlogonPath -Name "DefaultDomainName" -Force -ErrorAction SilentlyContinue
        }
        New-ItemProperty -Path $winlogonPath -Name "DefaultUserName" -Value $currUsr -PropertyType String -Force -ErrorAction Stop | Out-Null
        New-ItemProperty -Path $winlogonPath -Name "DefaultPassword" -Value $resolvedPass -PropertyType String -Force -ErrorAction Stop | Out-Null
        Remove-ItemProperty -Path $winlogonPath -Name "AutoLogonSID" -Force -ErrorAction SilentlyContinue
    } catch {
        Write-BootstrapLog "Failed to write Winlogon AutoAdminLogon registry keys: $($_.Exception.Message)" "Warning"
        return $false
    }

    $acctLabel = if ($isUpnAccount) { $currUsr } else { "$currDom\$currUsr" }
    if ($alFile) {
        try {
            $alDir = Split-Path -Parent $alFile
            if (-not (Test-Path -LiteralPath $alDir -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $alDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            if (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue) {
                Set-SPDirectoryAdminOnlyAcl -DirectoryPath $alDir
            }
            if (-not ($existingAlObj -and $existingAlObj.PSObject.Properties["enabled"] -and ($existingAlObj.enabled -eq $true))) {
                $stateObj = @{
                    enabled              = $false
                    bootstrapAutoManaged = $true
                    account              = $acctLabel
                    passwordUpdatedAtUtc = ""
                    protectedPassword    = ""
                }
                $jsonAl = ConvertTo-BootstrapJson -InputObject $stateObj -Depth 2
                [System.IO.File]::WriteAllText($alFile, $jsonAl, [System.Text.Encoding]::UTF8)
            }
            $onceFlagLocal = Join-Path $alDir "bootstrap_autologon_once.flag"
            [System.IO.File]::WriteAllText($onceFlagLocal, $acctLabel, [System.Text.Encoding]::UTF8)
            $onceAutoFlag = Join-Path $alDir "autologon_once.flag"
            [System.IO.File]::WriteAllText($onceAutoFlag, $acctLabel, [System.Text.Encoding]::UTF8)
        } catch { }
    }

    Write-BootstrapLog "One-time automatic Windows sign-in (Winlogon AutoAdminLogon) configured for '$acctLabel' (will be disabled after restart)." "Success"
    return $true
}

# ------------------------------------------------------------------------------
# ------------------------------------------------------------------------------
# 4. OS ENVIRONMENT DETECTION (OS VERSION & ARCHITECTURE)
# ------------------------------------------------------------------------------
Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapBanner" -Default "=== Microsoft .NET Framework 4.8 & WMF 5.1 Pre-flight Bootstrap ===") "Cyan"

$os = try {
    if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
        Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
    } else {
        Get-WmiObject Win32_OperatingSystem -ErrorAction SilentlyContinue
    }
} catch { }
$osCaption = if ($os -and $os.Caption) { $os.Caption.Trim() } else { "Windows Server" }
$osBuild = if ($os -and $os.BuildNumber) { [int]$os.BuildNumber } else { 0 }
$osVersion = if ($os -and $os.Version) { $os.Version } else { "" }
$osArch = if ($os -and $os.OSArchitecture) { $os.OSArchitecture } else { "64-bit" }

Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapDetectedOsFmt" -Default "Detected OS: {0} (Build: {1}, Version: {2}, Arch: {3})" -FormatArgs @($osCaption, $osBuild, $osVersion, $osArch)) "Info"

$isWin81 = ($osBuild -eq 9600 -and $osCaption -match "Windows 8\.1")
$isWS2012R2 = ($osBuild -eq 9600 -or $osCaption -match "2012\s*R2" -or $osCaption -match "Windows 8\.1")
$isWin7SP1 = ($osBuild -eq 7601 -or $osCaption -match "Windows 7")
$needsWmf51 = ($isWS2012R2 -or $isWin7SP1)

# Check if .NET Framework 4.8 is already installed
$regNet48 = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
$net48Release = if ($regNet48 -and $regNet48.PSObject.Properties['Release']) { [int]$regNet48.Release } else { 0 }
$isNet48Ready = ($net48Release -ge 528040)

# Check if WMF 5.1 (PowerShell 5.1+) is already active
$psVer = $PSVersionTable.PSVersion
$isWmf51Ready = (-not $needsWmf51) -or ($psVer.Major -gt 5) -or ($psVer.Major -eq 5 -and $psVer.Minor -ge 1)

if ($isNet48Ready -and $isWmf51Ready) {
    Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapAlreadyReadyFmt" -Default ".NET Framework 4.8 (Release: {0}) and WMF 5.1 (PowerShell {1}) are ALREADY INSTALLED." -FormatArgs @($net48Release, $psVer)) "Success"
    Update-BootstrapStepState -StepKey "install .NET Framework 4.8" -Status "ok" -Reason "Verified Release $net48Release"
    if ($isWS2012R2) {
        Update-BootstrapStepState -StepKey "install KB3191564" -Status "ok" -Reason "Verified WMF $psVer"
    }
    elseif ($isWin7SP1) {
        Update-BootstrapStepState -StepKey "install KB3191566" -Status "ok" -Reason "Verified WMF $psVer"
    }

    if ($CalledFromMain) {
        Write-BootstrapLog "Returning control automatically to the caller script..." "Info"
        exit 0
    }
    else {
        $mainScript = Join-Path $ProjectRoot "install-sp.ps1"
        if (Test-Path $mainScript) {
            Write-BootstrapLog "Starting main installer: $mainScript..." "Cyan"
            if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) {
                & $mainScript -Language $Language
            } else {
                & $mainScript
            }
            exit $LASTEXITCODE
        }
        exit 0
    }
}

Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapRequiredFmt" -Default "Bootstrap required (.NET 4.8 Release: {0} [Ready={1}], PowerShell: {2} [WMF5.1 Ready={3}]). Initiating setup..." -FormatArgs @($net48Release, $isNet48Ready, $psVer, $isWmf51Ready)) "Warning"

# ------------------------------------------------------------------------------
# 5. LOAD MODULAR MANIFESTS (config/links-*.json)
# ------------------------------------------------------------------------------
Write-BootstrapLog "Loading link definitions from: $LinksFile" "Info"
$linksCatalog = Load-LinksCatalog -FilePath $LinksFile
$rebootRequired = $false
$env:SEE_MASK_NOZONECHECKS = "1"

# ------------------------------------------------------------------------------
# 6. UNIVERSAL C RUNTIME (UCRT / KB2999226) FOR WINDOWS SERVER 2012 R2
# ------------------------------------------------------------------------------
if ($isWS2012R2) {
    Write-BootstrapLog "Operating system is Windows Server 2012 R2 / Windows 8.1. Checking Universal C Runtime (UCRT) dependency..." "Info"
    $isUcrtPresent = $false

    if (Test-Path "$env:windir\System32\ucrtbase.dll") {
        $isUcrtPresent = $true
    }
    if (-not $isUcrtPresent) {
        $hfUcrt = try { Get-HotFix -Id "KB2999226" -ErrorAction SilentlyContinue } catch { }
        if ($hfUcrt) { $isUcrtPresent = $true }
    }

    if ($isUcrtPresent) {
        Write-BootstrapLog "Universal C Runtime (UCRT / KB2999226) is already present in the system." "Success"
        Update-BootstrapStepState -StepKey "install KB2999226" -Status "ok" -Reason "UCRT present"
    }
    else {
        Write-BootstrapLog "Universal C Runtime (KB2999226) is MISSING. Resolving download from links-windows-updates.json..." "Warning"
        $ucrtItem = $linksCatalog | Where-Object { $_.kb -eq "KB2999226" -or $_.id -eq "ws2012r2-ucrt-kb2999226" } | Select-Object -First 1

        $ucrtUrl = if ($ucrtItem -and $ucrtItem.downloadUrl) {
            $ucrtItem.downloadUrl
        } else {
            "https://download.microsoft.com/download/D/1/3/D13E3150-3BB2-4B22-9D8A-47EE2D609FFF/Windows8.1-KB2999226-x64.msu"
        }
        $ucrtHash = if ($ucrtItem -and $ucrtItem.sha256) { $ucrtItem.sha256 } else { "9F707096C7D279ED4BC2A40BA695EFAC69C20406E0CA97E2B3E08443C6381D15" }
        $ucrtFileName = if ($ucrtItem -and $ucrtItem.downloadFileName) { $ucrtItem.downloadFileName } else { "Windows8.1-KB2999226-x64.msu" }

        $ucrtPrimaryRel = if ($isWin81) { "windows-81\updates" } else { "windows-2012r2\updates" }
        $ucrtAltRel = if ($isWin81) { "windows-2012r2\updates" } else { "windows-81\updates" }
        $ucrtDestPath = Join-Path (Join-Path $DlDir $ucrtPrimaryRel) $ucrtFileName
        if (-not (Test-Path -LiteralPath $ucrtDestPath -ErrorAction SilentlyContinue)) {
            $ucrtAltPath = Join-Path (Join-Path $DlDir $ucrtAltRel) $ucrtFileName
            if (Test-Path -LiteralPath $ucrtAltPath -ErrorAction SilentlyContinue) {
                $ucrtDestPath = $ucrtAltPath
            }
        }
        if ($isBootstrapNetSource -and -not (Test-Path -LiteralPath $ucrtDestPath -ErrorAction SilentlyContinue) -and $LocalWorkRoot) {
            $ucrtDestPath = Join-Path (Join-Path $LocalWorkRoot "DL\$ucrtPrimaryRel") $ucrtFileName
        }

        $ucrtSize = if ($ucrtItem -and $ucrtItem.PSObject.Properties['sizeBytes'] -and $ucrtItem.sizeBytes) { [int64]$ucrtItem.sizeBytes } else { 0L }
        Invoke-DownloadWithProgress -Url $ucrtUrl -DestinationPath $ucrtDestPath -ExpectedHash $ucrtHash -ExpectedSize $ucrtSize -DisplayName "Universal C Runtime (KB2999226)"

        Write-BootstrapLog "Installing UCRT (KB2999226) via Windows Update Standalone Installer (wusa.exe)..." "Info"
        $wusaMsuPath = $ucrtDestPath
        if (Test-BootstrapNetworkPath $wusaMsuPath) {
            $localMsuDir = if ($LocalWorkRoot) { Join-Path $LocalWorkRoot "DL\$ucrtPrimaryRel" } else { $env:TEMP }
            if (-not (Test-Path -LiteralPath $localMsuDir -ErrorAction SilentlyContinue)) { New-Item -ItemType Directory -Path $localMsuDir -Force -ErrorAction SilentlyContinue | Out-Null }
            $localMsu = Join-Path $localMsuDir $ucrtFileName
            if (-not (Test-Path -LiteralPath $localMsu -ErrorAction SilentlyContinue) -or ((Get-Item -LiteralPath $localMsu).Length -ne (Get-Item -LiteralPath $ucrtDestPath).Length)) {
                Copy-Item -LiteralPath $ucrtDestPath -Destination $localMsu -Force
            }
            try { if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -LiteralPath $localMsu -ErrorAction SilentlyContinue } } catch { }
            $wusaMsuPath = $localMsu
        }
        $wusaArgs = "`"$wusaMsuPath`" /quiet /norestart"
        $procWusa = Start-Process -FilePath "$env:windir\System32\wusa.exe" -ArgumentList $wusaArgs -Wait -PassThru

        # 0 = Success, 3010 = Reboot required, 2359302 (0x00240006) = Already installed
        if (@(0, 3010, 2359302) -contains $procWusa.ExitCode) {
            if ($procWusa.ExitCode -eq 3010) {
                $rebootRequired = $true
            }
            Write-BootstrapLog "UCRT (KB2999226) installed successfully (Exit Code: $($procWusa.ExitCode))." "Success"
            Update-BootstrapStepState -StepKey "install KB2999226" -Status "ok" -Reason "Installed via bootstrap"
        }
        else {
            Write-BootstrapLog "Failed to install UCRT (KB2999226). WUSA exit code: $($procWusa.ExitCode)" "Error"
            throw "UCRT installation failed with code $($procWusa.ExitCode)"
        }
    }
}
else {
    Write-BootstrapLog "Operating system is $osCaption (Not WS2012R2). UCRT prerequisite check skipped." "Info"
}

# ------------------------------------------------------------------------------
# 7. DOWNLOAD & INSTALL .NET FRAMEWORK 4.8 OFFLINE INSTALLER EXE (IF MISSING)
# ------------------------------------------------------------------------------
if ($isNet48Ready) {
    Write-BootstrapLog ".NET Framework 4.8 is already installed (Release: $net48Release >= 528040)." "Success"
    Update-BootstrapStepState -StepKey "install .NET Framework 4.8" -Status "ok" -Reason "Verified Release $net48Release"
}
else {
    Write-BootstrapLog "Resolving .NET Framework 4.8 offline installer executable from links-prerequirements.json..." "Info"
    $net48Item = $linksCatalog | Where-Object {
        $_.id -eq "dotnet48-offline-installer-exe" -or
        $_.downloadFileName -eq "NDP48-x86-x64-AllOS-ENU.exe"
    } | Select-Object -First 1

    $net48Url = if ($net48Item -and $net48Item.downloadUrl) {
        $net48Item.downloadUrl
    } else {
        "https://go.microsoft.com/fwlink/?linkid=2088631"
    }
    $net48Hash = if ($net48Item -and $net48Item.sha256) { $net48Item.sha256 } else { "0A3A390C47E639D0F7FC65B21195FEE6B7F65B066F80F70C60FAB191D14B7E40" }
    $net48FileName = if ($net48Item -and $net48Item.downloadFileName) { $net48Item.downloadFileName } else { "NDP48-x86-x64-AllOS-ENU.exe" }
    $hostWinUpdRel = if ($isWin7SP1) {
        "windows-7sp1\updates"
    } elseif ($isWin81) {
        "windows-81\updates"
    } elseif ($osBuild -eq 14393) {
        "windows-2016\updates"
    } elseif ($osBuild -ge 26100) {
        "windows-2025\updates"
    } elseif ($osBuild -ge 20348) {
        "windows-2022\updates"
    } elseif ($osBuild -ge 17763) {
        "windows-2019\updates"
    } else {
        "windows-2012r2\updates"
    }
    $net48DestPath = Join-Path (Join-Path $DlDir $hostWinUpdRel) $net48FileName
    if (-not (Test-Path -LiteralPath $net48DestPath -ErrorAction SilentlyContinue)) {
        foreach ($altRel in @("windows-7sp1\updates", "windows-81\updates", "windows-2012r2\updates", "windows-2016\updates", "windows-2019\updates", "windows-2022\updates", "windows-2025\updates", "windows-client\updates")) {
            $altNet48 = Join-Path (Join-Path $DlDir $altRel) $net48FileName
            if (Test-Path -LiteralPath $altNet48 -ErrorAction SilentlyContinue) {
                $net48DestPath = $altNet48
                break
            }
        }
    }
    if (-not (Test-Path -LiteralPath $net48DestPath -ErrorAction SilentlyContinue)) {
        $legacyNet48 = Join-Path $DlDir $net48FileName
        if (Test-Path -LiteralPath $legacyNet48 -ErrorAction SilentlyContinue) { $net48DestPath = $legacyNet48 }
    }
    if ($isBootstrapNetSource -and -not (Test-Path -LiteralPath $net48DestPath -ErrorAction SilentlyContinue) -and $LocalWorkRoot) {
        $net48DestPath = Join-Path (Join-Path $LocalWorkRoot "DL\$hostWinUpdRel") $net48FileName
    }

    $net48Size = if ($net48Item -and $net48Item.PSObject.Properties['sizeBytes'] -and $net48Item.sizeBytes) { [int64]$net48Item.sizeBytes } else { 0L }
    Invoke-DownloadWithProgress -Url $net48Url -DestinationPath $net48DestPath -ExpectedHash $net48Hash -ExpectedSize $net48Size -DisplayName ".NET Framework 4.8 Offline Installer"

    $net48RunPath = $net48DestPath
    if (Test-BootstrapNetworkPath $net48DestPath) {
        $localDlDir = if ($LocalWorkRoot) { Join-Path $LocalWorkRoot "DL\$hostWinUpdRel" } else { $env:TEMP }
        if (-not (Test-Path -LiteralPath $localDlDir -ErrorAction SilentlyContinue)) { New-Item -ItemType Directory -Path $localDlDir -Force -ErrorAction SilentlyContinue | Out-Null }
        $localNet48 = Join-Path $localDlDir $net48FileName
        if (-not (Test-Path -LiteralPath $localNet48 -ErrorAction SilentlyContinue) -or ((Get-Item -LiteralPath $localNet48).Length -ne (Get-Item -LiteralPath $net48DestPath).Length)) {
            Write-BootstrapLog "Copying .NET 4.8 installer to local working folder: $localNet48..." "Info"
            Copy-Item -LiteralPath $net48DestPath -Destination $localNet48 -Force -ErrorAction SilentlyContinue
        }
        if (Test-Path -LiteralPath $localNet48 -ErrorAction SilentlyContinue) {
            try { if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -LiteralPath $localNet48 -ErrorAction SilentlyContinue } } catch { }
            $net48RunPath = $localNet48
        }
    }
    Write-BootstrapLog "Starting silent installation of Microsoft .NET Framework 4.8..." "Cyan"
    Write-BootstrapLog "Executing: `"$net48RunPath`" /q /norestart" "Info"
    Write-BootstrapLog "Please wait, .NET 4.8 setup takes between 2 to 8 minutes..." "Info"

    $procNet = Start-Process -FilePath $net48RunPath -ArgumentList "/q /norestart" -Wait -PassThru
    $exitCode = $procNet.ExitCode
    Write-BootstrapLog ".NET Framework 4.8 installer finished with Exit Code: $exitCode" "Info"

    $installSuccess = $false
    switch ($exitCode) {
        0 {
            $installSuccess = $true
            Write-BootstrapLog ".NET Framework 4.8 installation succeeded without requiring an immediate reboot." "Success"
        }
        3010 {
            $installSuccess = $true
            $rebootRequired = $true
            Write-BootstrapLog ".NET Framework 4.8 installation succeeded. A system restart is REQUIRED (Exit code 3010)." "Warning"
        }
        1641 {
            $installSuccess = $true
            $rebootRequired = $true
            Write-BootstrapLog ".NET Framework 4.8 installation initiated a reboot (Exit code 1641)." "Warning"
        }
        default {
            $installSuccess = $false
            Write-BootstrapLog "Failed to install .NET Framework 4.8! Error code: $exitCode" "Error"
            throw "Failed to install .NET Framework 4.8 (Installer exit code: $exitCode)."
        }
    }

    if ($installSuccess) {
        Update-BootstrapStepState -StepKey "install .NET Framework 4.8" -Status "ok" -Reason "Installed via CLI bootstrap"
    }
}

# ------------------------------------------------------------------------------
# 8. WINDOWS MANAGEMENT FRAMEWORK 5.1 / POWERSHELL 5.1 (KB3191564) ON WS2012R2
# ------------------------------------------------------------------------------
if ($isWS2012R2) {
    if ($isWmf51Ready) {
        Write-BootstrapLog "Windows Management Framework 5.1 (PowerShell $psVer) is already active." "Success"
        Update-BootstrapStepState -StepKey "install KB3191564" -Status "ok" -Reason "Verified WMF $psVer"
    }
    else {
        $hfWmf = try { Get-HotFix -Id "KB3191564" -ErrorAction SilentlyContinue } catch { $null }
        if ($hfWmf) {
            Write-BootstrapLog "WMF 5.1 (KB3191564) is already installed in Windows and awaiting reboot to activate PowerShell 5.1." "Warning"
            Update-BootstrapStepState -StepKey "install KB3191564" -Status "ok" -Reason "Installed via CLI bootstrap"
            $rebootRequired = $true
        }
        else {
            Write-BootstrapLog "Windows Management Framework 5.1 (KB3191564) is MISSING (Current PowerShell: $psVer). Resolving from links-windows-updates.json..." "Warning"
            $wmfItem = $linksCatalog | Where-Object { $_.kb -eq "KB3191564" -or $_.id -eq "ws2012r2-wmf51-kb3191564" } | Select-Object -First 1

            $wmfUrl = if ($wmfItem -and $wmfItem.downloadUrl) {
                $wmfItem.downloadUrl
            } else {
                "https://download.microsoft.com/download/6/F/5/6F5FF66C-6775-42B0-86C4-47D41F2DA187/Win8.1AndW2K12R2-KB3191564-x64.msu"
            }
            $wmfHash = if ($wmfItem -and $wmfItem.sha256) { $wmfItem.sha256 } else { "A8D788FA31B02A999CC676FB546FC782E86C2A0ACD837976122A1891CEEE42C0" }
            $wmfFileName = if ($wmfItem -and $wmfItem.downloadFileName) { $wmfItem.downloadFileName } else { "Win8.1AndW2K12R2-KB3191564-x64.msu" }

            $wmfPrimaryRel = if ($isWin81) { "windows-81\updates" } else { "windows-2012r2\updates" }
            $wmfAltRel = if ($isWin81) { "windows-2012r2\updates" } else { "windows-81\updates" }
            $wmfCand1 = Join-Path (Join-Path $DlDir $wmfPrimaryRel) $wmfFileName
            $wmfCandAlt = Join-Path (Join-Path $DlDir $wmfAltRel) $wmfFileName
            $wmfDestPath = if (Test-Path -LiteralPath $wmfCand1 -ErrorAction SilentlyContinue) {
                $wmfCand1
            } elseif (Test-Path -LiteralPath $wmfCandAlt -ErrorAction SilentlyContinue) {
                $wmfCandAlt
            } elseif ($isBootstrapNetSource -and $LocalWorkRoot) {
                Join-Path (Join-Path $LocalWorkRoot "DL\$wmfPrimaryRel") $wmfFileName
            } else {
                $wmfCand1
            }

            $wmfSize = if ($wmfItem -and $wmfItem.PSObject.Properties['sizeBytes'] -and $wmfItem.sizeBytes) { [int64]$wmfItem.sizeBytes } else { 0L }
            Invoke-DownloadWithProgress -Url $wmfUrl -DestinationPath $wmfDestPath -ExpectedHash $wmfHash -ExpectedSize $wmfSize -DisplayName "Windows Management Framework 5.1 (KB3191564)"

            $wmfLocalMsu = $wmfDestPath
            if (Test-BootstrapNetworkPath $wmfLocalMsu) {
                $localWmfDir = if ($LocalWorkRoot) { Join-Path $LocalWorkRoot "DL\$wmfPrimaryRel" } else { $env:TEMP }
                if (-not (Test-Path -LiteralPath $localWmfDir -ErrorAction SilentlyContinue)) { New-Item -ItemType Directory -Path $localWmfDir -Force -ErrorAction SilentlyContinue | Out-Null }
                $stagedWmf = Join-Path $localWmfDir $wmfFileName
                if (-not (Test-Path -LiteralPath $stagedWmf -ErrorAction SilentlyContinue) -or ((Get-Item -LiteralPath $stagedWmf).Length -ne (Get-Item -LiteralPath $wmfDestPath).Length)) {
                    Write-BootstrapLog "Copying WMF 5.1 package to local working folder: $stagedWmf..." "Info"
                    Copy-Item -LiteralPath $wmfDestPath -Destination $stagedWmf -Force
                }
                try { if (Get-Command Unblock-File -ErrorAction SilentlyContinue) { Unblock-File -LiteralPath $stagedWmf -ErrorAction SilentlyContinue } } catch { }
                $wmfLocalMsu = $stagedWmf
            }

            Write-BootstrapLog "Installing Windows Management Framework 5.1 (KB3191564) via wusa.exe..." "Cyan"
            $procWmf = Start-Process -FilePath "$env:windir\System32\wusa.exe" -ArgumentList "`"$wmfLocalMsu`" /quiet /norestart" -Wait -PassThru
            $wmfCode = $procWmf.ExitCode
            Write-BootstrapLog "WUSA for WMF 5.1 (KB3191564) finished with Exit Code: $wmfCode" "Info"

            $wmfInstalledOk = (@(0, 3010, 2359302) -contains $wmfCode)
            if (-not $wmfInstalledOk) {
                Write-BootstrapLog "WUSA returned $wmfCode (likely due to pending .NET 4.8 reboot). Attempting direct CBS package staging via DISM..." "Warning"
                $cabExtractDir = Join-Path $env:TEMP "wmf51_cab_extract"
                if (Test-Path $cabExtractDir) { Remove-Item -Path $cabExtractDir -Recurse -Force -ErrorAction SilentlyContinue }
                New-Item -ItemType Directory -Path $cabExtractDir -Force | Out-Null
                $null = Start-Process -FilePath "$env:windir\System32\expand.exe" -ArgumentList "-F:*KB3191564*.cab `"$wmfLocalMsu`" `"$cabExtractDir`"" -WindowStyle Hidden -Wait -PassThru
                $wmfCab = Get-ChildItem -Path $cabExtractDir -Filter "*KB3191564*.cab" -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1
                if ($wmfCab) {
                    $procDismWmf = Start-Process -FilePath "$env:windir\System32\dism.exe" -ArgumentList "/Online /Add-Package /PackagePath:`"$($wmfCab.FullName)`" /Quiet /NoRestart" -WindowStyle Hidden -Wait -PassThru
                    Write-BootstrapLog "DISM /Add-Package for WMF 5.1 finished with Exit Code: $($procDismWmf.ExitCode)" "Info"
                    if (@(0, 3010) -contains $procDismWmf.ExitCode) {
                        $wmfInstalledOk = $true
                    }
                }
                Remove-Item -Path $cabExtractDir -Recurse -Force -ErrorAction SilentlyContinue
            }

            if ($wmfInstalledOk) {
                Write-BootstrapLog "Windows Management Framework 5.1 (KB3191564) installed successfully. System restart required to load PowerShell 5.1." "Success"
                Update-BootstrapStepState -StepKey "install KB3191564" -Status "ok" -Reason "Installed via CLI bootstrap"
                $rebootRequired = $true
            }
            elseif ($rebootRequired) {
                Write-BootstrapLog "WMF 5.1 (KB3191564) requires the pending .NET Framework 4.8 reboot to complete first. It will be installed automatically after reboot." "Warning"
            }
            else {
                throw "Failed to install Windows Management Framework 5.1 (KB3191564). WUSA Exit Code: $wmfCode"
            }
        }
    }
}
elseif ($isWin7SP1) {
    if ($isWmf51Ready) {
        Write-BootstrapLog "Windows Management Framework 5.1 (PowerShell $psVer) is already active." "Success"
        Update-BootstrapStepState -StepKey "install KB3191566" -Status "ok" -Reason "Verified WMF $psVer"
    }
    else {
        $hfWmf7 = try { Get-HotFix -Id "KB3191566" -ErrorAction SilentlyContinue } catch { $null }
        if ($hfWmf7) {
            Write-BootstrapLog "WMF 5.1 (KB3191566) is already installed in Windows 7 SP1 and awaiting reboot to activate PowerShell 5.1." "Warning"
            Update-BootstrapStepState -StepKey "install KB3191566" -Status "ok" -Reason "Installed via CLI bootstrap"
            $rebootRequired = $true
        }
        else {
            Write-BootstrapLog "Windows Management Framework 5.1 for Windows 7 SP1 (KB3191566) is MISSING (Current PowerShell: $psVer)..." "Warning"
            $wmf7Item = $linksCatalog | Where-Object { $_.id -eq "win7sp1-wmf51-kb3191566" -or $_.kb -eq "KB3191566" } | Select-Object -First 1
            $wmf7ZipName = if ($wmf7Item -and $wmf7Item.downloadFileName) { [string]$wmf7Item.downloadFileName } else { "Win7AndW2K8R2-KB3191566-x64.zip" }
            $wmf7Url = if ($wmf7Item -and $wmf7Item.downloadUrl) { [string]$wmf7Item.downloadUrl } else { "https://download.microsoft.com/download/6/F/5/6F5FF66C-6775-42B0-86C4-47D41F2DA187/Win7AndW2K8R2-KB3191566-x64.zip" }
            $wmf7Hash = if ($wmf7Item -and $wmf7Item.PSObject.Properties['sha256'] -and $wmf7Item.sha256) { [string]$wmf7Item.sha256 } else { "" }
            $wmf7Size = if ($wmf7Item -and $wmf7Item.PSObject.Properties['downloadFileSizeBytes'] -and $wmf7Item.downloadFileSizeBytes) { [int64]$wmf7Item.downloadFileSizeBytes } elseif ($wmf7Item -and $wmf7Item.PSObject.Properties['sizeBytes'] -and $wmf7Item.sizeBytes) { [int64]$wmf7Item.sizeBytes } else { 0L }

            $wmf7CandPrimary = Join-Path (Join-Path $DlDir "windows-7sp1\updates") $wmf7ZipName
            $wmf7CandLegacy  = Join-Path (Join-Path $DlDir "windows-client\updates") $wmf7ZipName
            $wmf7ZipPath = if (Test-Path -LiteralPath $wmf7CandPrimary -ErrorAction SilentlyContinue) {
                $wmf7CandPrimary
            } elseif (Test-Path -LiteralPath $wmf7CandLegacy -ErrorAction SilentlyContinue) {
                $wmf7CandLegacy
            } elseif (($isBootstrapNetSource -or (-not $isDlWritable)) -and $LocalWorkRoot) {
                Join-Path (Join-Path $LocalWorkRoot "DL\windows-7sp1\updates") $wmf7ZipName
            } else {
                $wmf7CandPrimary
            }

            Invoke-DownloadWithProgress -Url $wmf7Url -DestinationPath $wmf7ZipPath -ExpectedHash $wmf7Hash -ExpectedSize $wmf7Size -DisplayName "Windows Management Framework 5.1 for Windows 7 SP1 (KB3191566)"

            $wmf7ExtractDir = Join-Path $env:TEMP "wmf51_win7_extract"
            if (Test-Path -LiteralPath $wmf7ExtractDir -ErrorAction SilentlyContinue) { Remove-Item -LiteralPath $wmf7ExtractDir -Recurse -Force -ErrorAction SilentlyContinue }
            New-Item -ItemType Directory -Path $wmf7ExtractDir -Force | Out-Null

            $localZip7 = Join-Path $wmf7ExtractDir $wmf7ZipName
            Copy-Item -LiteralPath $wmf7ZipPath -Destination $localZip7 -Force

            # 1. Try existing 7-Zip synchronously (fastest and headless-safe)
            $sevenZExe = Join-Path ${env:ProgramFiles} "7-Zip\7z.exe"
            if (-not (Test-Path -LiteralPath $sevenZExe -ErrorAction SilentlyContinue) -and ${env:ProgramFiles(x86)}) {
                $alt7z = Join-Path ${env:ProgramFiles(x86)} "7-Zip\7z.exe"
                if (Test-Path -LiteralPath $alt7z -ErrorAction SilentlyContinue) { $sevenZExe = $alt7z }
            }
            if (Test-Path -LiteralPath $sevenZExe -ErrorAction SilentlyContinue) {
                $null = Start-Process -FilePath $sevenZExe -ArgumentList "x `"$localZip7`" -o`"$wmf7ExtractDir`" -y" -WindowStyle Hidden -Wait -PassThru
            }

            $wmf7Msu = Get-ChildItem -LiteralPath $wmf7ExtractDir -Filter "*KB3191566*.msu" -Recurse -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1

            # 2. Try .NET 4.5+ System.IO.Compression.ZipFile synchronously if loaded in current CLR
            if (-not $wmf7Msu) {
                try {
                    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
                    $zfDest = Join-Path $wmf7ExtractDir "unpacked"
                    New-Item -ItemType Directory -Path $zfDest -Force | Out-Null
                    [System.IO.Compression.ZipFile]::ExtractToDirectory($localZip7, $zfDest)
                    $wmf7Msu = Get-ChildItem -LiteralPath $zfDest -Filter "*KB3191566*.msu" -Recurse -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1
                } catch { }
            }

            # 3. Try Shell.Application.CopyHere WITH a synchronous completion & file-lock wait loop
            if (-not $wmf7Msu) {
                $shellApp = $null; $zipNs = $null; $dstNs = $null
                try {
                    $shellOutDir = Join-Path $wmf7ExtractDir "shell"
                    New-Item -ItemType Directory -Path $shellOutDir -Force | Out-Null
                    $shellApp = New-Object -ComObject Shell.Application
                    $zipNs = $shellApp.NameSpace($localZip7)
                    $dstNs = $shellApp.NameSpace($shellOutDir)
                    if ($zipNs -and $dstNs) {
                        $dstNs.CopyHere($zipNs.Items(), 0x14)
                        $waitEnd = [DateTime]::UtcNow.AddSeconds(90)
                        $lastLen = -1L
                        $stableTicks = 0
                        while ([DateTime]::UtcNow -lt $waitEnd) {
                            Start-Sleep -Milliseconds 500
                            $candMsu = Get-ChildItem -LiteralPath $shellOutDir -Filter "*KB3191566*.msu" -Recurse -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1
                            if ($candMsu -and $candMsu.Length -gt 0) {
                                $canRead = $false
                                try {
                                    $probeFs = [System.IO.File]::Open($candMsu.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
                                    $probeFs.Close(); $probeFs.Dispose()
                                    $canRead = $true
                                } catch { $canRead = $false }
                                if ($canRead -and $candMsu.Length -eq $lastLen) {
                                    $stableTicks++
                                    if ($stableTicks -ge 2) {
                                        $wmf7Msu = $candMsu
                                        break
                                    }
                                } else {
                                    $lastLen = $candMsu.Length
                                    $stableTicks = 0
                                }
                            }
                        }
                    }
                } catch { } finally {
                    foreach ($comObj in @($dstNs, $zipNs, $shellApp)) {
                        if ($null -ne $comObj) { try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObj) } catch { } }
                    }
                }
            }

            # 4. Secondary fallback via bundled 7-Zip installer in DL\tools (verified against catalog SHA-256 if available)
            if (-not $wmf7Msu) {
                $sevenZSetup = Get-ChildItem -LiteralPath (Join-Path $DlDir "tools") -Filter "7z*-x64.exe" -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Sort-Object Name -Descending | Select-Object -First 1
                if ($sevenZSetup) {
                    $szItem = $linksCatalog | Where-Object { $_.downloadFileName -ieq $sevenZSetup.Name } | Select-Object -First 1
                    $szHashOk = $true
                    if ($szItem -and $szItem.PSObject.Properties['sha256'] -and (-not [string]::IsNullOrEmpty([string]$szItem.sha256))) {
                        $actualSzHash = Get-BootstrapFileSha256 -FilePath $sevenZSetup.FullName
                        if ($actualSzHash -ine ([string]$szItem.sha256).Trim()) {
                            Write-BootstrapLog "Skipping 7-Zip installer '$($sevenZSetup.Name)' due to SHA256 mismatch!" "Warning"
                            $szHashOk = $false
                        }
                    }
                    if ($szHashOk) {
                        $local7zSetup = Join-Path $wmf7ExtractDir "7z-setup.exe"
                        Copy-Item -LiteralPath $sevenZSetup.FullName -Destination $local7zSetup -Force
                        $null = Start-Process -FilePath $local7zSetup -ArgumentList "/S" -Wait -PassThru
                        $sevenZExe = Join-Path ${env:ProgramFiles} "7-Zip\7z.exe"
                        if (Test-Path -LiteralPath $sevenZExe -ErrorAction SilentlyContinue) {
                            $null = Start-Process -FilePath $sevenZExe -ArgumentList "x `"$localZip7`" -o`"$wmf7ExtractDir`" -y" -WindowStyle Hidden -Wait -PassThru
                            $wmf7Msu = Get-ChildItem -LiteralPath $wmf7ExtractDir -Filter "*KB3191566*.msu" -Recurse -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1
                        }
                    }
                }
            }

            if (-not $wmf7Msu) {
                throw "Failed to extract Win7AndW2K8R2-KB3191566-x64.msu from $wmf7ZipPath"
            }

            Write-BootstrapLog "Installing Windows Management Framework 5.1 (KB3191566) via wusa.exe..." "Cyan"
            $procWmf7 = Start-Process -FilePath "$env:windir\System32\wusa.exe" -ArgumentList "`"$($wmf7Msu.FullName)`" /quiet /norestart" -Wait -PassThru
            $wmf7Code = $procWmf7.ExitCode
            Write-BootstrapLog "WUSA for WMF 5.1 (KB3191566) finished with Exit Code: $wmf7Code" "Info"

            $wmf7InstalledOk = (@(0, 3010, 2359302) -contains $wmf7Code)
            if (-not $wmf7InstalledOk) {
                Write-BootstrapLog "WUSA returned $wmf7Code. Attempting direct CBS package staging via DISM..." "Warning"
                $cab7Dir = Join-Path $wmf7ExtractDir "cab"
                New-Item -ItemType Directory -Path $cab7Dir -Force | Out-Null
                $null = Start-Process -FilePath "$env:windir\System32\expand.exe" -ArgumentList "-F:*KB3191566*.cab `"$($wmf7Msu.FullName)`" `"$cab7Dir`"" -WindowStyle Hidden -Wait -PassThru
                $wmf7Cab = Get-ChildItem -Path $cab7Dir -Filter "*KB3191566*.cab" -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer } | Select-Object -First 1
                if ($wmf7Cab) {
                    $procDism7 = Start-Process -FilePath "$env:windir\System32\dism.exe" -ArgumentList "/Online /Add-Package /PackagePath:`"$($wmf7Cab.FullName)`" /Quiet /NoRestart" -WindowStyle Hidden -Wait -PassThru
                    Write-BootstrapLog "DISM /Add-Package for WMF 5.1 (KB3191566) finished with Exit Code: $($procDism7.ExitCode)" "Info"
                    if (@(0, 3010) -contains $procDism7.ExitCode) {
                        $wmf7InstalledOk = $true
                    }
                }
            }

            Remove-Item -Path $wmf7ExtractDir -Recurse -Force -ErrorAction SilentlyContinue

            if ($wmf7InstalledOk) {
                Write-BootstrapLog "Windows Management Framework 5.1 (KB3191566) installed successfully. System restart required to load PowerShell 5.1." "Success"
                Update-BootstrapStepState -StepKey "install KB3191566" -Status "ok" -Reason "Installed via CLI bootstrap"
                $rebootRequired = $true
            }
            elseif ($rebootRequired) {
                Write-BootstrapLog "WMF 5.1 (KB3191566) requires the pending .NET Framework 4.8 reboot to complete first. It will be installed automatically after reboot." "Warning"
            }
            else {
                throw "Failed to install Windows Management Framework 5.1 (KB3191566). WUSA Exit Code: $wmf7Code"
            }
        }
    }
}

# ------------------------------------------------------------------------------
# 9. RETURN TO MAIN SCRIPT OR CONFIGURE AUTOMATIC RESUMPTION
# ------------------------------------------------------------------------------

$localCopyScript = if ($LocalWorkRoot) { Join-Path $LocalWorkRoot "install-sp.ps1" } else { "C:\ProgramData\sp-install\install-sp.ps1" }
$mainScriptPath = if (Test-Path -LiteralPath $localCopyScript -ErrorAction SilentlyContinue) {
    $localCopyScript
} elseif ($CallerScript -and (Test-Path $CallerScript)) {
    $CallerScript
} else {
    Join-Path $ProjectRoot "install-sp.ps1"
}

if ($mainScriptPath -match '^([A-Za-z]):\\(.*)$') {
    if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        $mainScriptPath = Resolve-SPCanonicalNetworkPath -PathToResolve $mainScriptPath
    } else {
        $drvLetter = $matches[1].ToUpper()
        $relRest = $matches[2]
        $isFixedDrive = $false
        try {
            $diMain = New-Object System.IO.DriveInfo($drvLetter)
            if ($diMain.DriveType -eq [System.IO.DriveType]::Fixed) { $isFixedDrive = $true }
        } catch { }
        if (-not $isFixedDrive) {
            try {
                $netProps = @(Get-ItemProperty -Path "Registry::HKEY_USERS\*\Network\$drvLetter" -ErrorAction SilentlyContinue)
                foreach ($np in $netProps) {
                    if ($np -and $np.PSObject.Properties['RemotePath'] -and $np.RemotePath) {
                        $mainScriptPath = Join-Path ([string]$np.RemotePath) $relRest
                        break
                    }
                }
            } catch { }
        }
    }
}

$origUserFile = Join-Path $StateDir "original_user.txt"
if (-not [string]::IsNullOrEmpty(([string]($OriginalUser)).Trim()) -and $OriginalUser -notlike "-*") {
    try { [System.IO.File]::WriteAllText($origUserFile, $OriginalUser.Trim(), [System.Text.Encoding]::UTF8) } catch { }
} elseif (Test-Path -LiteralPath $origUserFile -ErrorAction SilentlyContinue) {
    try {
        $savedOrig = (Get-Content -LiteralPath $origUserFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim()
        if ($savedOrig -notlike "-*") { $OriginalUser = $savedOrig } else { $OriginalUser = "" }
    } catch { }
}

if ($rebootRequired) {
    $taskUser = if (-not [string]::IsNullOrEmpty(([string]($OriginalUser)).Trim()) -and $OriginalUser -notlike "-*") { $OriginalUser } else { [Security.Principal.WindowsIdentity]::GetCurrent().Name }

    # Configure automatic resumption after reboot via shared SPInstaller.Core helper
    if (Get-Command Register-SPAutoResume -ErrorAction SilentlyContinue) {
        $regRes = Register-SPAutoResume -TargetScriptPath $mainScriptPath -TaskUser $taskUser -StateDir $StateDir -InstallRoot $LocalWorkRoot -Language $Language -ClearWinlogonOnResume
        Write-BootstrapLog "Automatic resumption registered (ScheduledTask=$($regRes.ScheduledTask), RunOnce=$($regRes.RegistryKeys)) for '$taskUser'." "Success"
    }

    if ($NoReboot) {
        Write-BootstrapLog "NoReboot flag specified. Please restart the computer manually to complete .NET Framework 4.8 / WMF 5.1 setup." "Warning"
        exit 3010
    }
    elseif ($ForceReboot) {
        $null = Enable-BootstrapWinlogonAutoLogon -TargetAccount $taskUser -StateDirectory $StateDir
        Write-BootstrapLog "ForceReboot flag specified. Restarting system now..." "Warning"
        Restart-Computer -Force
        exit 3010
    }
    else {
        # Configure one-time Windows AutoAdminLogon (always disarmed in finally if reboot is cancelled or interrupted)
        $autoLogonConfigured = Enable-BootstrapWinlogonAutoLogon -TargetAccount $taskUser -StateDirectory $StateDir
        $rebootInitiated = $false
        $languageSwitched = $false
        try {
            Write-BootstrapLog "==========================================================================" "Warning"
            Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapRebootReq" -Default "[IMPORTANT] .NET Framework 4.8 / WMF 5.1 requires a system reboot to take full effect.") "Warning"
            if ($autoLogonConfigured) {
                Write-BootstrapLog "One-time Windows AutoAdminLogon is active for '$taskUser' - the system will sign in once and disable AutoLogon after restart." "Success"
            } else {
                Write-BootstrapLog "The installer is configured to automatically resume after you log in." "Warning"
            }
            Write-BootstrapLog "==========================================================================" "Warning"

            try {
                while ([Console]::KeyAvailable) { $null = [Console]::ReadKey($true) }
            } catch { }

            $rebootCancelled = $false
            for ($sec = 15; $sec -ge 1; $sec--) {
                Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapRebootCountdownFmt" -Default "Restarting in {0} second(s)... (Press [ESC]/[C] to cancel, [L] to switch language)" -FormatArgs @($sec)) "Info"
                for ($tick = 0; $tick -lt 10; $tick++) {
                    try {
                        if ([Console]::KeyAvailable) {
                            $k = [Console]::ReadKey($true)
                            if ($k.Key -eq [ConsoleKey]::L -or (@('l', 'L') -contains $k.KeyChar)) {
                                if (Get-Command Set-SPConsoleLanguage -ErrorAction SilentlyContinue) {
                                    $curLang = Get-SPConsoleLanguage
                                    $osCultBoot = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" }
                                    if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) {
                                        $osCultBoot = Resolve-SPLanguageCulture -Code $osCultBoot -DefaultCulture "en-US"
                                    }
                                    $cycleLangs = @($Language, $osCultBoot, "en-US", "pl-PL") | Where-Object { -not [string]::IsNullOrEmpty(([string]$_).Trim()) } | Select-Object -Unique
                                    if ($cycleLangs.Count -lt 2) { $cycleLangs = @("en-US", "pl-PL") }
                                    $curIdx = [Array]::IndexOf($cycleLangs, $curLang)
                                    $nextLang = if ($curIdx -ge 0) { $cycleLangs[($curIdx + 1) % $cycleLangs.Count] } else { $cycleLangs[0] }
                                    $switched = Set-SPConsoleLanguage -Culture $nextLang -StateDir $StateDir -LanguagesDir (Join-Path $ConfigDir "languages")
                                    $Language = $switched
                                    $languageSwitched = $true
                                    Write-BootstrapLog (Get-BootstrapText -Key "ConsoleLanguageSwitchedFmt" -Default "[LANG] Console language switched to: {0} ({1})" -FormatArgs @($switched, $switched)) "Cyan"
                                }
                            }
                            elseif ((@([ConsoleKey]::Escape, [ConsoleKey]::C, [ConsoleKey]::Q, [ConsoleKey]::N, [ConsoleKey]::Spacebar) -contains $k.Key) -or (@('c', 'C', 'q', 'Q', 'n', 'N') -contains $k.KeyChar)) {
                                $rebootCancelled = $true
                                break
                            }
                        }
                    } catch { }
                    Start-Sleep -Milliseconds 100
                }
                if ($rebootCancelled) { break }
            }

            if ($rebootCancelled) {
                Write-BootstrapLog "==========================================================================" "Warning"
                Write-BootstrapLog (Get-BootstrapText -Key "ConsoleBootstrapRebootCancelled" -Default "Automatic system restart was CANCELLED by user. Please restart Windows manually when ready.") "Warning"
                Write-BootstrapLog "==========================================================================" "Warning"
                exit 3010
            }

            if ($languageSwitched -and (Get-Command Register-SPAutoResume -ErrorAction SilentlyContinue)) {
                $null = Register-SPAutoResume -TargetScriptPath $mainScriptPath -TaskUser $taskUser -StateDir $StateDir -InstallRoot $LocalWorkRoot -Language $Language -ClearWinlogonOnResume
            }

            Write-BootstrapLog "Initiating system reboot now..." "Cyan"
            $rebootInitiated = $true
            Restart-Computer -Force
            exit 3010
        }
        finally {
            if (-not $rebootInitiated -and $autoLogonConfigured) {
                if (Get-Command Disable-SPBootstrapAutoLogonOnce -ErrorAction SilentlyContinue) {
                    $null = Disable-SPBootstrapAutoLogonOnce -StateDir $StateDir -Account $taskUser
                }
                if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                    $null = Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $taskUser -OnlyIfArmedByInstaller
                }
            }
        }
    }
}
else {
    # No reboot required
    if ($CalledFromMain) {
        Write-BootstrapLog "Control will now return automatically to the main installer script." "Success"
        exit 0
    }
    else {
        Write-BootstrapLog ".NET Framework 4.8 & WMF 5.1 bootstrap is complete." "Success"
        if (Test-Path $mainScriptPath) {
            Write-BootstrapLog "Automatically starting main installer script ($mainScriptPath)..." "Cyan"
            if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) {
                & $mainScriptPath -Language $Language
            } else {
                & $mainScriptPath
            }
            exit $LASTEXITCODE
        }
        exit 0
    }
}

