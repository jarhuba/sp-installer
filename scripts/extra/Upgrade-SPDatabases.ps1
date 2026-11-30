<#
.SYNOPSIS
    Upgrades all SharePoint databases that have the NeedsUpgrade flag set.

.DESCRIPTION
    Queries the SharePoint farm for databases where NeedsUpgrade is True, prompts for console
    confirmation with live language switching [L] (unless -Force is specified), runs
    Upgrade-SPContentDatabase (for content databases) or $db.Upgrade($true) (for service/config
    databases), and triggers Upgrade-SPFarm if required.

.PARAMETER Force
    Skips the interactive confirmation prompt and upgrades all flagged databases immediately.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Upgrade-SPDatabases.ps1 -Force

.NOTES
    File Name: Upgrade-SPDatabases.ps1
    Requires:  PowerShell 2.0+ (Hive 14) / 5.1+ (Hive 15/16), Microsoft.SharePoint.PowerShell snap-in
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [switch]$Force,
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

# SharePoint 2010 (Hive 14) snap-in requires CLR 2.0 (powershell.exe -Version 2.0)
$hiveInfo = if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) { Get-SPInstalledHiveInfo } else { $null }
if ($hiveInfo -and $hiveInfo.Hive -eq "14" -and [Environment]::Version.Major -ge 4 -and $env:SP_PS2_RELAUNCHED -ne "1") {
    if (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue) { $null = Repair-SPNet20MachineConfigForPs2 }
    $ps2Exe = if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) { Get-SPPowerShell20Exe } else { "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" }
    $ps2Args = @("-Version", "2.0", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $MyInvocation.MyCommand.Path)
    if ($Force) { $ps2Args += "-Force" }
    if ($Language) { $ps2Args += @("-Language", $Language) }
    $env:SP_PS2_RELAUNCHED = "1"
    & $ps2Exe @ps2Args
    exit $LASTEXITCODE
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-Host "[WARNING] This script requires Administrator privileges." -ForegroundColor Yellow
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

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " SHAREPOINT DATABASE UPGRADE" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

try {
    $databases = @(Get-SPDatabase -ErrorAction Stop | Where-Object { $_.NeedsUpgrade -or $_.NeedsUpgradeIncludeChildren })
} catch {
    Write-Host "[ERROR] Failed to retrieve database list: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

if ($databases.Count -eq 0) {
    Write-Host "`n[OK] No databases require an upgrade (NeedsUpgrade = False)." -ForegroundColor Green
    exit 0
}

Write-Host "`nFound $($databases.Count) database(s) requiring upgrade:" -ForegroundColor Yellow
foreach ($db in $databases) {
    Write-Host "  - $($db.Name) [Type: $($db.Type), NeedsUpgrade=$($db.NeedsUpgrade), Children=$($db.NeedsUpgradeIncludeChildren)]" -ForegroundColor Gray
}

if (-not $Force) {
    $defaultPrompt = "Start upgrading $($databases.Count) database(s) now? [Y/N, L=Language]"
    $confirmed = if (Get-Command Read-SPConsoleConfirmation -ErrorAction SilentlyContinue) {
        Read-SPConsoleConfirmation -PromptKey "ConsoleConfirmProceed" -DefaultPrompt $defaultPrompt
    } else {
        $ans = Read-Host $defaultPrompt
        ($ans -match '^(?i)y(es)?|t(ak)?$')
    }
    if (-not $confirmed) {
        Write-Host "Operation cancelled by user." -ForegroundColor Yellow
        exit 0
    }
}

$successCount = 0
$failCount = 0

foreach ($db in $databases) {
    Write-Host "`nUpgrading database: $($db.Name)..." -ForegroundColor Cyan
    try {
        if ($db -is [Microsoft.SharePoint.Administration.SPContentDatabase]) {
            Upgrade-SPContentDatabase -Identity $db -Confirm:$false -ErrorAction Stop | Out-Null
        } else {
            $db.Upgrade($true)
        }
        Write-Host "  -> [OK] Database $($db.Name) upgraded successfully." -ForegroundColor Green
        $successCount++
    } catch {
        Write-Host "  -> [ERROR] Failed to upgrade $($db.Name): $($_.Exception.Message)" -ForegroundColor Red
        $failCount++
    }
}

Write-Host "`n==========================================================" -ForegroundColor Cyan
Write-Host " Summary: Upgraded $successCount, Errors: $failCount" -ForegroundColor $(if ($failCount -gt 0) { "Yellow" } else { "Green" })
Write-Host "==========================================================" -ForegroundColor Cyan

try {
    $farm = Get-SPFarm -ErrorAction Stop
    if ($farm.NeedsUpgrade) {
        Write-Host "`n[INFO] The farm object also reports NeedsUpgrade = True." -ForegroundColor Yellow
        Write-Host "Running Upgrade-SPFarm..." -ForegroundColor Cyan
        Upgrade-SPFarm -Confirm:$false -ErrorAction Stop -Verbose
    }
} catch {
    Write-Host "[ERROR] Upgrade-SPFarm failed: $($_.Exception.Message)" -ForegroundColor Red
    $failCount++
}

if ($failCount -gt 0) { exit 1 }
exit 0
