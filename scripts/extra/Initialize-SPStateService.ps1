<#
.SYNOPSIS
    Initializes or repairs the SharePoint Server State Service Application, Database, and Proxy.

.DESCRIPTION
    Checks whether the State Service Application and Database exist in the SharePoint Server farm.
    Automatically detects SharePoint Foundation (where State Service does not exist) and exits cleanly.
    If present, refreshes the database schema using Initialize-SPStateServiceDatabase and ensures
    the default State Service Proxy exists. If absent (and -RepairOnly is not set), provisions
    a new State Service Database, Service Application, and Proxy.

.PARAMETER DatabaseName
    Name of the State Service SQL database to create if not already present (default: "StateService_DB").

.PARAMETER RepairOnly
    Only repairs an existing State Service without creating a new one if missing.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Initialize-SPStateService.ps1 -DatabaseName "StateService_DB"

.NOTES
    File Name: Initialize-SPStateService.ps1
    Requires:  PowerShell 2.0+ (Hive 14) / 5.1+ (Hive 15/16), Microsoft.SharePoint.PowerShell snap-in (SharePoint Server)
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [string]$DatabaseName = "StateService_DB",
    [switch]$RepairOnly,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$extraDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$scriptsDir = Split-Path -Parent $extraDir
$projectRoot = Split-Path -Parent $scriptsDir
$coreMod = Join-Path $scriptsDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreMod) {
    . $coreMod
    $null = Initialize-SPLocalization -Language $Language -ProjectRoot $projectRoot
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-Warning "Administrator privileges required."
}

$hiveInfo = if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) { Get-SPInstalledHiveInfo } else { $null }
if ($hiveInfo -and $hiveInfo.IsFoundation) {
    $skipMsg = if (Get-Command Get-SPText -ErrorAction SilentlyContinue) {
        Get-SPText -Key "ConsoleFoundationSkipStateSvc" -Default "Detected SharePoint Foundation ({0}). State Service Application is a SharePoint Server feature and is not applicable to Foundation." -FormatArgs @("Hive $($hiveInfo.Hive)")
    } else {
        "Detected SharePoint Foundation (Hive $($hiveInfo.Hive)). State Service Application is a SharePoint Server feature and is not applicable to Foundation."
    }
    Write-Host "[INFO] $skipMsg" -ForegroundColor Yellow
    exit 0
}

# SharePoint 2010 (Hive 14) snap-in requires CLR 2.0 (powershell.exe -Version 2.0)
if ($hiveInfo -and $hiveInfo.Hive -eq "14" -and [Environment]::Version.Major -ge 4 -and $env:SP_PS2_RELAUNCHED -ne "1") {
    if (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue) { $null = Repair-SPNet20MachineConfigForPs2 }
    $ps2Exe = if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) { Get-SPPowerShell20Exe } else { "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" }
    $ps2Args = @("-Version", "2.0", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $MyInvocation.MyCommand.Path, "-DatabaseName", $DatabaseName)
    if ($RepairOnly) { $ps2Args += "-RepairOnly" }
    if ($Language) { $ps2Args += @("-Language", $Language) }
    $env:SP_PS2_RELAUNCHED = "1"
    & $ps2Exe @ps2Args
    exit $LASTEXITCODE
}

try {
    if (Get-Command Import-SPPowerShellSnapIn -ErrorAction SilentlyContinue) {
        Import-SPPowerShellSnapIn
    } elseif (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
        Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
    }
} catch {
    Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

if (-not (Get-Command New-SPStateServiceApplication -ErrorAction SilentlyContinue)) {
    $skipMsg = if (Get-Command Get-SPText -ErrorAction SilentlyContinue) {
        Get-SPText -Key "ConsoleFoundationSkipStateSvc" -Default "State Service cmdlets are not available on this SharePoint Foundation installation - skipping." -FormatArgs @("SharePoint Foundation")
    } else {
        "State Service cmdlets are not available on this SharePoint Foundation installation - skipping."
    }
    Write-Host "[INFO] $skipMsg" -ForegroundColor Yellow
    exit 0
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " STATE SERVICE CONFIGURATION AND REPAIR" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

# Use type-safe SharePoint State Service cmdlets (locale-independent, works on PL/DE/FR/EN SharePoint)
$existingApp   = @(Get-SPStateServiceApplication -ErrorAction SilentlyContinue) | Select-Object -First 1
$existingDb    = @(Get-SPStateServiceDatabase -ErrorAction SilentlyContinue) | Select-Object -First 1
$existingProxy = @(Get-SPStateServiceApplicationProxy -ErrorAction SilentlyContinue) | Select-Object -First 1
$hadError = $false

if ($existingApp -or $existingDb) {
    Write-Host "`n[INFO] Existing State Service components detected in farm." -ForegroundColor Green
    if ($existingApp) { Write-Host "  Application: $($existingApp.Name) (ID: $($existingApp.Id))" }
    if ($existingDb)  { Write-Host "  Database:    $($existingDb.Name) (NeedsUpgrade: $($existingDb.NeedsUpgrade))" }

    try {
        if (-not $existingDb -and (-not $RepairOnly)) {
            Write-Host "  -> Missing State Service database. Creating database '$DatabaseName'..." -ForegroundColor Yellow
            $existingDb = New-SPStateServiceDatabase -Name $DatabaseName -ServiceApplication $existingApp -ErrorAction Stop
        }
        if (-not $existingApp -and $existingDb -and (-not $RepairOnly)) {
            Write-Host "  -> Missing State Service application. Creating and binding to database '$($existingDb.Name)'..." -ForegroundColor Yellow
            $existingApp = New-SPStateServiceApplication -Name "State Service" -Database $existingDb -ErrorAction Stop
        }
        if ($existingDb) {
            Write-Host "Starting database schema verification and repair procedure..." -ForegroundColor Cyan
            Initialize-SPStateServiceDatabase -Identity $existingDb -ErrorAction Stop
            Write-Host "[OK] State Service database schema ($($existingDb.Name)) refreshed successfully." -ForegroundColor Green
        }
        if ($existingApp -and (-not $existingProxy)) {
            Write-Host "`n[INFO] Missing State Service Proxy. Creating State Service Proxy..." -ForegroundColor Yellow
            $null = New-SPStateServiceApplicationProxy -Name "State Service Proxy" -ServiceApplication $existingApp -DefaultProxyGroup -ErrorAction Stop
            Write-Host "[OK] Created service proxy." -ForegroundColor Green
        } elseif ($existingProxy) {
            Write-Host "[OK] State Service Proxy is present and active." -ForegroundColor Green
        }
    } catch {
        $hadError = $true
        Write-Host "[ERROR] Error repairing State Service: $($_.Exception.Message)" -ForegroundColor Red
    }
} elseif (-not $RepairOnly) {
    Write-Host "`n[INFO] State Service has not been configured yet." -ForegroundColor Yellow
    Write-Host "Creating new State Service database, application, and proxy..." -ForegroundColor Cyan

    try {
        Write-Host "  1. Creating database: $DatabaseName..." -ForegroundColor Gray
        $serviceDB = New-SPStateServiceDatabase -Name $DatabaseName -ErrorAction Stop

        Write-Host "  2. Creating Service Application..." -ForegroundColor Gray
        $serviceApp = New-SPStateServiceApplication -Name "State Service" -Database $serviceDB -ErrorAction Stop

        Write-Host "  3. Creating Service Application Proxy..." -ForegroundColor Gray
        $null = New-SPStateServiceApplicationProxy -Name "State Service Proxy" -ServiceApplication $serviceApp -DefaultProxyGroup -ErrorAction Stop

        Write-Host "  4. Initializing database schema..." -ForegroundColor Gray
        Initialize-SPStateServiceDatabase -Identity $serviceDB -ErrorAction Stop

        Write-Host "`n[OK] State Service initialized and bound to the farm successfully!" -ForegroundColor Green
    } catch {
        $hadError = $true
        Write-Host "`n[ERROR] Error configuring State Service: $($_.Exception.Message)" -ForegroundColor Red
    }
} else {
    Write-Host "[INFO] No existing State Service found to repair." -ForegroundColor Yellow
}

Write-Host "`n==========================================================" -ForegroundColor Cyan
Write-Host " Completed." -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan
if ($hadError) { exit 1 }
exit 0
