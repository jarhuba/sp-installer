<#
.SYNOPSIS
    Manages the SQL Server SHAREPOINT instance registry version reporting for SharePoint Stand-alone mode (dbwrap.exe bypass).

.DESCRIPTION
    In Stand-alone installation mode (SERVERROLE=SINGLESERVER), SharePoint 2010/2013 Core setup.exe and Language Pack setup.exe
    launch dbwrap.exe (Microsoft.SingleServer.SqlexpressWrapper), which inspects:
      HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion -> CurrentVersion
    Using String.StartsWith("10") and Version >= 10.50.2500.0 (SP2013) or >= 10.0.2531.0 (SP2010), dbwrap.exe checks whether
    SQL Server 2008 / 2008 R2 Express is already present. If CurrentVersion starts with "11.", "12.", "13.", "14.", "15.",
    "16.", or "17." (SQL Server 2012-2025), dbwrap.exe fails its "10" prefix check and attempts to unpack and install the
    legacy embedded SQL Server Express over the existing instance.

    This script provides two operations visible as dedicated installation stages in Stand-alone mode:
      1. Spoof2008R2        - Saves the genuine SQL Server version and original CSD state on the logical registry key
                              and sets CurrentVersion = 10.50.6000.34 (SQL 2008 R2 SP3) before SharePoint Core & Language Packs.
      2. RestoreTrueVersion - Restores the genuine SQL Server version from OriginalCurrentVersion or sqlservr.exe metadata
                              and cleans up spoofed CSDVersion / CSDVersionNumber values if they did not originally exist.

.PARAMETER Action
    Operation to perform:
      - Spoof2008R2        (alias: Spoof, EnableSpoof)
      - RestoreTrueVersion (alias: Restore, RestoreVersion)
      - Status

.PARAMETER InstanceName
    SQL Server instance name used by SharePoint Stand-alone mode (default: "SHAREPOINT").

.PARAMETER SpoofVersion
    Version string reported to dbwrap.exe during Spoof2008R2 (default: "10.50.6000.34").

.PARAMETER SpoofCsdVersion
    CSDVersion string reported during Spoof2008R2 (default: "10.50.6000.0").

.PARAMETER SpEdition
    Optional SharePoint edition code (e.g., "SPF2010", "SPS2010", "SPF2013", "SPS2013").

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.PARAMETER PassThru
    Returns a status object describing the before/after registry state.

.EXAMPLE
    .\scripts\Set-SPSqlStandaloneRegistry.ps1 -Action Spoof2008R2

.EXAMPLE
    .\scripts\Set-SPSqlStandaloneRegistry.ps1 -Action RestoreTrueVersion

.NOTES
    File Name: Set-SPSqlStandaloneRegistry.ps1
    Requires:  PowerShell 5.1+, Administrator privileges
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidateSet("Spoof2008R2", "Spoof", "EnableSpoof", "RestoreTrueVersion", "Restore", "RestoreVersion", "Status")]
    [string]$Action = "Status",

    [Parameter(Mandatory = $false)]
    [string]$InstanceName = "SHAREPOINT",

    [Parameter(Mandatory = $false)]
    [string]$SpoofVersion = "10.50.6000.34",

    [Parameter(Mandatory = $false)]
    [string]$SpoofCsdVersion = "10.50.6000.0",

    [Parameter(Mandatory = $false)]
    [string]$SpEdition = "",

    [Parameter(Mandatory = $false)]
    [Alias("Lang", "UiLanguage")]
    [string]$Language = "",

    [Parameter(Mandatory = $false)]
    [switch]$PassThru
)

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$projectRoot = Split-Path -Parent $scriptDir
$coreMod = Join-Path $scriptDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreMod) {
    . $coreMod
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot
}

function Write-SqlSpoofOut {
    param(
        [string]$Message,
        [ConsoleColor]$Color = [ConsoleColor]::Gray
    )
    if (Get-Command Write-SPConsole -ErrorAction SilentlyContinue) {
        Write-SPConsole -Text $Message -Color $Color
    } else {
        Write-Host $Message -ForegroundColor $Color
    }
}

if ($SpEdition -match '^(?i)SP[FS]2010$' -and -not $PSBoundParameters.ContainsKey('SpoofVersion')) {
    $SpoofVersion = "10.0.5500.0"
    if (-not $PSBoundParameters.ContainsKey('SpoofCsdVersion')) {
        $SpoofCsdVersion = "10.0.5500.0"
    }
}

$sqlRootKey = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server"
$instMapPath = "$sqlRootKey\Instance Names\SQL"
$instanceId = ""
$instanceFound = $false
if (Test-Path -LiteralPath $instMapPath) {
    try {
        $instProp = Get-ItemProperty -LiteralPath $instMapPath -Name $InstanceName -ErrorAction SilentlyContinue
        if ($instProp -and $instProp.PSObject.Properties[$InstanceName]) {
            $instanceId = [string]$instProp.$InstanceName
            if (-not [string]::IsNullOrWhiteSpace($instanceId)) { $instanceFound = $true }
        }
    } catch { $null = $_ }
}

if ([string]::IsNullOrWhiteSpace($instanceId) -and (Test-Path -LiteralPath $sqlRootKey)) {
    try {
        $escInst = [regex]::Escape($InstanceName)
        $matchingSubKeys = @(Get-ChildItem -LiteralPath $sqlRootKey -ErrorAction SilentlyContinue | Where-Object {
            $_.PSChildName -match "^MSSQL(\d+(?:_\d+)?)\.$escInst$"
        } | Sort-Object -Property @{ Expression = {
            if ($_.PSChildName -match '^MSSQL(\d+)') { [int]$matches[1] } else { 0 }
        } } -Descending)
        if ($matchingSubKeys.Count -gt 0) {
            $instanceId = [string]$matchingSubKeys[0].PSChildName
            $instanceFound = $true
        }
    } catch { $null = $_ }
}
if ([string]::IsNullOrWhiteSpace($instanceId)) {
    foreach ($verPfx in @("MSSQL17", "MSSQL16", "MSSQL15", "MSSQL14", "MSSQL13", "MSSQL12", "MSSQL11", "MSSQL10_50", "MSSQL10")) {
        $candId = "$verPfx.$InstanceName"
        if (Test-Path -LiteralPath "$sqlRootKey\$candId") {
            $instanceId = $candId
            $instanceFound = $true
            break
        }
    }
}

$logicalRegPath  = "$sqlRootKey\$InstanceName\MSSQLServer\CurrentVersion"
$physicalRegPath = if ($instanceId) { "$sqlRootKey\$instanceId\MSSQLServer\CurrentVersion" } else { "" }
$setupRegPath    = if ($instanceId) { "$sqlRootKey\$instanceId\Setup" } else { "" }

$sqlBinDir = ""
if ($setupRegPath -and (Test-Path -LiteralPath $setupRegPath)) {
    try {
        $setupProps = Get-ItemProperty -LiteralPath $setupRegPath -ErrorAction SilentlyContinue
        if ($setupProps) {
            if ($setupProps.PSObject.Properties['SQLBinRoot'] -and -not [string]::IsNullOrWhiteSpace([string]$setupProps.SQLBinRoot)) {
                $sqlBinDir = [string]$setupProps.SQLBinRoot
            } elseif ($setupProps.PSObject.Properties['SQLPath'] -and -not [string]::IsNullOrWhiteSpace([string]$setupProps.SQLPath)) {
                $sqlBinDir = Join-Path ([string]$setupProps.SQLPath) "Binn"
            }
        }
    } catch { $null = $_ }
}
if ([string]::IsNullOrWhiteSpace($sqlBinDir) -and $instanceId) {
    $sqlBinDir = "$env:ProgramFiles\Microsoft SQL Server\$instanceId\MSSQL\Binn"
}
$sqlServrExe = if ($sqlBinDir) { Join-Path $sqlBinDir "sqlservr.exe" } else { "" }
$isGenuineSql2008Family = ($instanceId -match '^MSSQL10(?:_50)?\.')

function Get-TrueSqlEngineVersion {
    # 1. Check saved backup property on logical key
    if (Test-Path -LiteralPath $logicalRegPath) {
        try {
            $lp = Get-ItemProperty -LiteralPath $logicalRegPath -ErrorAction SilentlyContinue
            if ($lp -and $lp.PSObject.Properties['OriginalCurrentVersion'] -and $lp.OriginalCurrentVersion -and ($isGenuineSql2008Family -or ($lp.OriginalCurrentVersion -notlike "10.*"))) {
                return [string]$lp.OriginalCurrentVersion
            }
        } catch { $null = $_ }
    }
    # 2. Check physical instance Setup key (PatchLevel or Version)
    if ($setupRegPath -and (Test-Path -LiteralPath $setupRegPath)) {
        try {
            $sp = Get-ItemProperty -LiteralPath $setupRegPath -ErrorAction SilentlyContinue
            if ($sp -and $sp.PSObject.Properties['PatchLevel'] -and $sp.PatchLevel -and ($isGenuineSql2008Family -or ($sp.PatchLevel -notlike "10.*"))) {
                return [string]$sp.PatchLevel
            }
            if ($sp -and $sp.PSObject.Properties['Version'] -and $sp.Version -and ($isGenuineSql2008Family -or ($sp.Version -notlike "10.*"))) {
                return [string]$sp.Version
            }
        } catch { $null = $_ }
    }
    # 3. Check physical instance CurrentVersion key if unspoofed
    if ($physicalRegPath -and (Test-Path -LiteralPath $physicalRegPath)) {
        try {
            $pp = Get-ItemProperty -LiteralPath $physicalRegPath -ErrorAction SilentlyContinue
            if ($pp -and $pp.PSObject.Properties['CurrentVersion'] -and $pp.CurrentVersion -and ($isGenuineSql2008Family -or ($pp.CurrentVersion -notlike "10.*"))) {
                return [string]$pp.CurrentVersion
            }
        } catch { $null = $_ }
    }
    # 4. Check sqlservr.exe binary ProductVersion
    if ($sqlServrExe -and (Test-Path -LiteralPath $sqlServrExe)) {
        try {
            $binVer = (Get-Item -LiteralPath $sqlServrExe -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
            if ($binVer -and ($isGenuineSql2008Family -or ($binVer -notlike "10.*"))) {
                return [string]$binVer.Trim()
            }
        } catch { $null = $_ }
    }
    if ($instanceId -like "MSSQL17.*")    { return "17.0.5075.4" }
    if ($instanceId -like "MSSQL16.*")    { return "16.0.4335.5" }
    if ($instanceId -like "MSSQL15.*")    { return "15.0.4385.2" }
    if ($instanceId -like "MSSQL14.*")    { return "14.0.3580.5" }
    if ($instanceId -like "MSSQL13.*")    { return "13.0.6500.1" }
    if ($instanceId -like "MSSQL12.*")    { return "12.0.6449.1" }
    if ($instanceId -like "MSSQL11.*")    { return "11.0.7001.0" }
    if ($instanceId -like "MSSQL10_50.*") { return "10.50.6000.34" }
    if ($instanceId -like "MSSQL10.*")    { return "10.0.5500.0" }
    return ""
}

$curLogicalVer       = ""
$curLogicalCsd       = ""
$curLogicalCsdNum    = $null
$hasLogicalCsd       = $false
$hasLogicalCsdNum    = $false
$origSavedVer        = ""
$spoofedMarkerActive = $false

if (Test-Path -LiteralPath $logicalRegPath) {
    try {
        $p = Get-ItemProperty -LiteralPath $logicalRegPath -ErrorAction SilentlyContinue
        if ($p) {
            if ($p.PSObject.Properties['CurrentVersion']) {
                $curLogicalVer = [string]$p.CurrentVersion
            }
            if ($p.PSObject.Properties['CSDVersion']) {
                $hasLogicalCsd = $true
                $curLogicalCsd = [string]$p.CSDVersion
            }
            if ($p.PSObject.Properties['CSDVersionNumber']) {
                $hasLogicalCsdNum = $true
                $curLogicalCsdNum = [int]$p.CSDVersionNumber
            }
            if ($p.PSObject.Properties['OriginalCurrentVersion']) {
                $origSavedVer = [string]$p.OriginalCurrentVersion
            }
            if ($p.PSObject.Properties['SpoofedBySpInstaller']) {
                $spoofedMarkerActive = ([int]$p.SpoofedBySpInstaller -eq 1)
            }
        }
    } catch { $null = $_ }
}

$trueEngineVer = Get-TrueSqlEngineVersion
$isTrulySpoofed = $spoofedMarkerActive -or ((-not $isGenuineSql2008Family) -and ($curLogicalVer -like "10.*") -and ($trueEngineVer -and ($trueEngineVer -notlike "10.*")))

switch -Regex ($Action) {
    "^(Spoof2008R2|Spoof|EnableSpoof)$" {
        if (-not $instanceFound -and -not (Test-Path -LiteralPath $logicalRegPath)) {
            $errMsg = "[SQL-REG-SPOOF] SQL Server instance '$InstanceName' was not found in registry - refusing to create fake registry key."
            Write-SqlSpoofOut $errMsg ([ConsoleColor]::Red)
            throw $errMsg
        }
        if ($isGenuineSql2008Family -or ($trueEngineVer -like "10.*" -and -not $spoofedMarkerActive)) {
            Write-SqlSpoofOut "[SQL-REG-SPOOF] Instance '$InstanceName' ($instanceId) is already genuine SQL Server 2008/2008 R2 ($trueEngineVer) - no version spoof required." ([ConsoleColor]::Green)
            break
        }
        if (-not (Test-Path -LiteralPath $logicalRegPath)) {
            $null = New-Item -Path $logicalRegPath -Force -ErrorAction Stop
        }
        $alreadySpoofed = $isTrulySpoofed
        $verToBackup = if ($curLogicalVer -and -not $alreadySpoofed -and ($curLogicalVer -notlike "10.*")) { $curLogicalVer } elseif ($origSavedVer -and ($origSavedVer -notlike "10.*")) { $origSavedVer } else { $trueEngineVer }

        if (-not $alreadySpoofed) {
            if ($verToBackup -and ($verToBackup -notlike "10.*")) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "OriginalCurrentVersion" -Value $verToBackup -Force -ErrorAction Stop
            }
            Set-ItemProperty -LiteralPath $logicalRegPath -Name "OriginalCSDExisted" -Value ([int][bool]$hasLogicalCsd) -Type DWord -Force -ErrorAction SilentlyContinue
            if ($hasLogicalCsd -and $curLogicalCsd -and ($curLogicalCsd -notlike "10.*")) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "OriginalCSDVersion" -Value $curLogicalCsd -Force -ErrorAction SilentlyContinue
            }
            Set-ItemProperty -LiteralPath $logicalRegPath -Name "OriginalCSDNumExisted" -Value ([int][bool]$hasLogicalCsdNum) -Type DWord -Force -ErrorAction SilentlyContinue
            if ($hasLogicalCsdNum -and $null -ne $curLogicalCsdNum) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "OriginalCSDVersionNumber" -Value ([int]$curLogicalCsdNum) -Type DWord -Force -ErrorAction SilentlyContinue
            }
        }

        # 0x300 (768) = Service Pack 3 for SQL Server 2008 / 2008 R2
        $spoofCsdDword = 768
        Set-ItemProperty -LiteralPath $logicalRegPath -Name "CurrentVersion" -Value $SpoofVersion -Force -ErrorAction Stop
        Set-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersion" -Value $SpoofCsdVersion -Force -ErrorAction SilentlyContinue
        Set-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersionNumber" -Value $spoofCsdDword -Type DWord -Force -ErrorAction SilentlyContinue
        Set-ItemProperty -LiteralPath $logicalRegPath -Name "SpoofedBySpInstaller" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue

        Write-SqlSpoofOut "[SQL-REG-SPOOF] Set $logicalRegPath -> CurrentVersion = $SpoofVersion (edition: $(if ($SpEdition) { $SpEdition } else { 'default' }), saved original: $verToBackup)" ([ConsoleColor]::Cyan)
        $curLogicalVer = $SpoofVersion
        $origSavedVer = $verToBackup
        $isTrulySpoofed = $true
    }

    "^(RestoreTrueVersion|Restore|RestoreVersion)$" {
        if (Test-Path -LiteralPath $logicalRegPath) {
            if ($isGenuineSql2008Family -and -not $spoofedMarkerActive -and [string]::IsNullOrWhiteSpace($origSavedVer)) {
                Write-SqlSpoofOut "[SQL-REG-RESTORE] Instance '$InstanceName' ($instanceId) is genuine SQL Server 2008/2008 R2 ($curLogicalVer) and was not spoofed - nothing to restore." ([ConsoleColor]::Green)
                break
            }
            $restoreVer = if ($origSavedVer -and ($origSavedVer -notlike "10.*")) { $origSavedVer } elseif ($trueEngineVer) { $trueEngineVer } else { $curLogicalVer }
            if (-not [string]::IsNullOrWhiteSpace($restoreVer)) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "CurrentVersion" -Value $restoreVer -Force -ErrorAction Stop
            }

            $pNow = Get-ItemProperty -LiteralPath $logicalRegPath -ErrorAction SilentlyContinue
            $hadOrigCsdProp = ($pNow -and $null -ne $pNow.PSObject.Properties['OriginalCSDExisted'])
            $origCsdExisted = if ($hadOrigCsdProp) { [int]$pNow.OriginalCSDExisted -eq 1 } else { $false }
            $hadOrigCsdNumProp = ($pNow -and $null -ne $pNow.PSObject.Properties['OriginalCSDNumExisted'])
            $origCsdNumExisted = if ($hadOrigCsdNumProp) { [int]$pNow.OriginalCSDNumExisted -eq 1 } else { $false }

            if ($pNow -and $pNow.PSObject.Properties['OriginalCSDVersion'] -and $pNow.OriginalCSDVersion) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersion" -Value ([string]$pNow.OriginalCSDVersion) -Force -ErrorAction SilentlyContinue
            } elseif (-not $origCsdExisted) {
                if ($pNow -and $pNow.PSObject.Properties['CSDVersion'] -and ([string]$pNow.CSDVersion -like "10.*")) {
                    Remove-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersion" -Force -ErrorAction SilentlyContinue
                }
            }

            if ($origCsdNumExisted -and $pNow -and $null -ne $pNow.PSObject.Properties['OriginalCSDVersionNumber']) {
                Set-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersionNumber" -Value ([int]$pNow.OriginalCSDVersionNumber) -Type DWord -Force -ErrorAction SilentlyContinue
            } elseif (-not $origCsdNumExisted) {
                Remove-ItemProperty -LiteralPath $logicalRegPath -Name "CSDVersionNumber" -Force -ErrorAction SilentlyContinue
            }

            foreach ($bakProp in @("OriginalCurrentVersion", "OriginalCSDVersion", "OriginalCSDExisted", "OriginalCSDNumExisted", "OriginalCSDVersionNumber", "SpoofedBySpInstaller")) {
                Remove-ItemProperty -LiteralPath $logicalRegPath -Name $bakProp -Force -ErrorAction SilentlyContinue
            }

            Write-SqlSpoofOut "[SQL-REG-RESTORE] Restored $logicalRegPath -> CurrentVersion = $restoreVer" ([ConsoleColor]::Green)
            $curLogicalVer = $restoreVer
            $origSavedVer = ""
            $isTrulySpoofed = $false
        } else {
            Write-SqlSpoofOut "[SQL-REG-RESTORE] Registry key $logicalRegPath not found - nothing to restore." ([ConsoleColor]::Yellow)
        }
    }

    default {
        Write-SqlSpoofOut "[SQL-REG-STATUS] Instance=$InstanceName ($instanceId) | Found=$instanceFound | CurrentVersion=$curLogicalVer | TrueVersion=$trueEngineVer | OriginalSaved=$origSavedVer | IsSpoofed=$isTrulySpoofed" ([ConsoleColor]::Gray)
    }
}

$statusObj = [PSCustomObject]@{
    InstanceName           = $InstanceName
    InstanceId             = $instanceId
    InstanceFound          = $instanceFound
    SqlBinRoot             = $sqlBinDir
    RegistryPath           = $logicalRegPath
    CurrentVersion         = $curLogicalVer
    OriginalCurrentVersion = $origSavedVer
    TrueEngineVersion      = $trueEngineVer
    IsSpoofed              = $isTrulySpoofed
}

if ($PassThru -or $Action -eq "Status") {
    return $statusObj
}
