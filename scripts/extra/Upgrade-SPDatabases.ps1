<#
.SYNOPSIS
    Upgrades all SharePoint databases that have the NeedsUpgrade flag set.

.DESCRIPTION
    Queries the SharePoint farm for databases where NeedsUpgrade / NeedsUpgradeIncludeChildren is True
    or IsBackwardsCompatible is False, prompts for console confirmation with live language switching [L]
    (unless -Force is specified), runs Upgrade-SPContentDatabase (for content databases) and
    psconfig.exe -cmd upgrade -inplace b2b -wait -force / Upgrade-SPFarm (for service/config databases,
    avoiding raw SPDatabase.Upgrade calls which fail in the global upgrade session).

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
    $databases = @(Get-SPDatabase -ErrorAction Stop | Where-Object { $_.NeedsUpgrade -or $_.NeedsUpgradeIncludeChildren -or ([string]$_.IsBackwardsCompatible -eq 'False') })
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
    Write-Host "  - $($db.Name) [Type: $($db.Type), NeedsUpgrade=$($db.NeedsUpgrade), Children=$($db.NeedsUpgradeIncludeChildren), BackwardsCompatible=$($db.IsBackwardsCompatible)]" -ForegroundColor Gray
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
$nonContentDbs = New-Object System.Collections.ArrayList

foreach ($db in $databases) {
    if ($db -is [Microsoft.SharePoint.Administration.SPContentDatabase]) {
        Write-Host "`nUpgrading content database: $($db.Name)..." -ForegroundColor Cyan
        try {
            Upgrade-SPContentDatabase -Identity $db -Confirm:$false -ErrorAction Stop | Out-Null
            Write-Host "  -> [OK] Content database $($db.Name) upgraded successfully." -ForegroundColor Green
            $successCount++
        } catch {
            Write-Host "  -> [ERROR] Failed to upgrade $($db.Name): $($_.Exception.Message)" -ForegroundColor Red
            $failCount++
        }
    } else {
        if ($db.GetType().Name -eq 'StateDatabase') {
            try {
                $farmDefAcctU = (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount
                if ($farmDefAcctU -and (-not [string]::IsNullOrEmpty([string]$farmDefAcctU.Name)) -and $db.PSObject.Methods['GrantAccessToProcessIdentity']) {
                    $db.GrantAccessToProcessIdentity([string]$farmDefAcctU.Name)
                }
            } catch { $null = $_ }
            if (([string]$db.IsBackwardsCompatible -eq 'False') -and (Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue)) {
                try { $null = Initialize-SPStateServiceDatabase -Identity $db -ErrorAction SilentlyContinue } catch { $null = $_ }
            }
        }
        $null = $nonContentDbs.Add($db)
    }
}

if ($nonContentDbs.Count -gt 0) {
    $ncNamesU = (($nonContentDbs | ForEach-Object { [string]$_.Name }) -join ", ")
    Write-Host "`nUpgrading $($nonContentDbs.Count) service/system database(s) via PSConfig B2B ($ncNamesU)..." -ForegroundColor Cyan
    $psCfgBinU = ""
    $hiveCandList = if ($hiveInfo -and (-not [string]::IsNullOrEmpty([string]$hiveInfo.Hive))) { @([string]$hiveInfo.Hive, "16", "15", "14") } else { @("16", "15", "14") }
    foreach ($hc in $hiveCandList) {
        $candPath = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\$hc\BIN\psconfig.exe"
        if (Test-Path -LiteralPath $candPath) {
            $psCfgBinU = $candPath
            break
        }
    }
    if (-not [string]::IsNullOrEmpty($psCfgBinU)) {
        & $psCfgBinU -cmd upgrade -inplace b2b -wait -force
        if ($LASTEXITCODE -eq 0) {
            Write-Host "  -> [OK] PSConfig B2B upgrade completed cleanly." -ForegroundColor Green
        } else {
            Write-Host "  -> [ERROR] PSConfig B2B upgrade exited with code $LASTEXITCODE." -ForegroundColor Red
            $failCount++
        }
    } elseif (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {
        try {
            Upgrade-SPFarm -Confirm:$false -ErrorAction Stop -Verbose
            Write-Host "  -> [OK] Upgrade-SPFarm completed." -ForegroundColor Green
        } catch {
            Write-Host "  -> [ERROR] Upgrade-SPFarm failed: $($_.Exception.Message)" -ForegroundColor Red
            $failCount++
        }
    } else {
        Write-Host "  -> [ERROR] Neither psconfig.exe nor Upgrade-SPFarm is available to upgrade non-content databases." -ForegroundColor Red
        $failCount++
    }
    foreach ($stRemU in @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { $_.GetType().Name -eq 'StateDatabase' -and ([string]$_.IsBackwardsCompatible -eq 'False') })) {
        try {
            $stRemU.Provision()
            Write-Host "  -> [OK] Re-provisioned StateDatabase schema: $($stRemU.Name)" -ForegroundColor Green
        } catch {
            Write-Host "  -> [WARN] Re-provisioning StateDatabase '$($stRemU.Name)': $($_.Exception.Message)" -ForegroundColor Yellow
        }
    }
    $stillPendingU = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { (-not ($_ -is [Microsoft.SharePoint.Administration.SPContentDatabase])) -and ($_.NeedsUpgrade -or $_.NeedsUpgradeIncludeChildren -or ([string]$_.IsBackwardsCompatible -eq 'False')) })
    $upgradedNcCount = [Math]::Max(0, ($nonContentDbs.Count - $stillPendingU.Count))
    $successCount += $upgradedNcCount
    if ($stillPendingU.Count -gt 0) {
        foreach ($spDb in $stillPendingU) {
            Write-Host "  -> [WARN] Database still reports upgrade needed: $($spDb.Name)" -ForegroundColor Yellow
        }
        $failCount += $stillPendingU.Count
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
