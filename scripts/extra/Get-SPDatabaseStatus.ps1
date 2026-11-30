<#
.SYNOPSIS
    Displays the status, schema version, and upgrade readiness of all SharePoint databases.

.DESCRIPTION
    Connects to the local SharePoint farm, retrieves all registered databases via Get-SPDatabase,
    compares their schema versions against the farm build version, and highlights any databases
    with NeedsUpgrade = True.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Get-SPDatabaseStatus.ps1

.NOTES
    File Name: Get-SPDatabaseStatus.ps1
    Requires:  PowerShell 2.0+ (Hive 14) / 5.1+ (Hive 15/16), Microsoft.SharePoint.PowerShell snap-in
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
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
    if ($Language) { $ps2Args += @("-Language", $Language) }
    $env:SP_PS2_RELAUNCHED = "1"
    & $ps2Exe @ps2Args
    exit $LASTEXITCODE
}

function Get-SPDatabaseSchemaDisplayVersion {
    param($DbObj)
    try {
        if ($DbObj.PSObject.Properties['SchemaVersionXml'] -and $DbObj.SchemaVersionXml) {
            [xml]$sx = [string]$DbObj.SchemaVersionXml
            $verNode = $sx.SelectSingleNode("//*[@CurrentVersion]")
            if ($verNode -and $verNode.CurrentVersion) { return [string]$verNode.CurrentVersion }
            $verNode2 = $sx.SelectSingleNode("//Version")
            if ($verNode2 -and $verNode2.InnerText) { return [string]$verNode2.InnerText.Trim() }
        }
    } catch { $null = $_ }
    if ($DbObj.PSObject.Properties['SchemaVersion'] -and $DbObj.SchemaVersion) {
        return [string]$DbObj.SchemaVersion
    }
    return [string]$DbObj.Version
}

try {
    if (Get-Command Import-SPPowerShellSnapIn -ErrorAction SilentlyContinue) {
        Import-SPPowerShellSnapIn
    } elseif (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
        Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
    }
    $farm = Get-SPFarm -ErrorAction Stop
    $farmVersion = $farm.BuildVersion
} catch {
    Write-Host "[ERROR] Cannot connect to SharePoint farm: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " SHAREPOINT FARM DATABASE STATUS" -ForegroundColor Cyan
Write-Host " Farm Build Version: $farmVersion" -ForegroundColor Green
Write-Host "==========================================================" -ForegroundColor Cyan

$allDbs = @(Get-SPDatabase -ErrorAction Stop | Sort-Object Name)
$needingUpgrade = @($allDbs | Where-Object { $_.NeedsUpgrade -or $_.NeedsUpgradeIncludeChildren })

$allDbs | Select-Object Name, Type, NeedsUpgrade, NeedsUpgradeIncludeChildren, @{ Name = "SchemaVersion"; Expression = { Get-SPDatabaseSchemaDisplayVersion $_ } }, @{ Name = "Farm_Build"; Expression = { $farmVersion } } | Format-Table -AutoSize

Write-Host "Summary:" -ForegroundColor Cyan
Write-Host "  Total databases: $($allDbs.Count)"
if ($needingUpgrade.Count -gt 0) {
    Write-Host "  [WARNING] Databases requiring upgrade: $($needingUpgrade.Count)" -ForegroundColor Red
    Write-Host "  To run the upgrade, execute: .\scripts\extra\Upgrade-SPDatabases.ps1" -ForegroundColor Yellow
} else {
    Write-Host "  [OK] All databases have up-to-date schemas." -ForegroundColor Green
}
