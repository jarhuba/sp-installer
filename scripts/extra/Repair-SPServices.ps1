<#
.SYNOPSIS
    Repairs and upgrades SharePoint Service Application Proxies.

.DESCRIPTION
    Iterates through SharePoint Service Application Proxies matching the specified regex pattern,
    validates backward compatibility, invokes Upgrade() and Update(), refreshes the SPFarm object,
    and performs an iisreset /noforce to clear 'Upgrade Required' / 'Action Required' warnings.

.PARAMETER ServicePattern
    Regular expression pattern matching Service Application Proxy names or types (default: ".*").

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Repair-SPServices.ps1

.NOTES
    File Name: Repair-SPServices.ps1
    Requires:  PowerShell 2.0+ (Hive 14) / 5.1+ (Hive 15/16), Microsoft.SharePoint.PowerShell snap-in
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [string]$ServicePattern = ".*",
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
    $ps2Args = @("-Version", "2.0", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $MyInvocation.MyCommand.Path, "-ServicePattern", $ServicePattern)
    if ($Language) { $ps2Args += @("-Language", $Language) }
    $env:SP_PS2_RELAUNCHED = "1"
    & $ps2Exe @ps2Args
    exit $LASTEXITCODE
}

$isAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else {
    ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}
if (-not $isAdmin) {
    Write-Warning "Administrator privileges required."
}

try {
    if (Get-Command Import-SPPowerShellSnapIn -ErrorAction SilentlyContinue) {
        Import-SPPowerShellSnapIn
    } elseif (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
        Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop
    }
    $proxies = @(Get-SPServiceApplicationProxy -ErrorAction Stop | Where-Object { $_.TypeName -match $ServicePattern -or $_.Name -match $ServicePattern })
} catch {
    Write-Host "[ERROR] Failed to retrieve proxy list: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " SHAREPOINT SERVICE APPLICATION PROXY REPAIR AND UPGRADE" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

if ($proxies.Count -eq 0) {
    Write-Host "No proxies found matching pattern '$ServicePattern'." -ForegroundColor Yellow
    exit 0
}

Write-Host "Found $($proxies.Count) service proxies to verify:`n" -ForegroundColor Yellow
$errCount = 0

foreach ($proxy in $proxies) {
    Write-Host "Processing proxy: $($proxy.Name) [$($proxy.TypeName)]..." -ForegroundColor Cyan
    try {
        if ($proxy.PSObject.Methods['ValidateBackwardsCompatibility']) {
            $proxy.ValidateBackwardsCompatibility()
        }
        if ($proxy.PSObject.Methods['Upgrade']) {
            $proxy.Upgrade()
        }
        $proxy.Update()
        Write-Host "  -> [OK] Proxy updated." -ForegroundColor Green
    } catch {
        $errCount++
        Write-Host "  -> [WARNING] $($_.Exception.Message)" -ForegroundColor Yellow
    }
}

Write-Host "`nRefreshing SharePoint farm bindings..." -ForegroundColor Cyan
try {
    $farm = Get-SPFarm -ErrorAction Stop
    $farm.Update()
    Write-Host "[OK] Farm configuration refreshed." -ForegroundColor Green
} catch {
    $errCount++
    Write-Host "[WARNING] Failed to update farm: $($_.Exception.Message)" -ForegroundColor Yellow
}

Write-Host "`nRestarting IIS services (iisreset /noforce)..." -ForegroundColor Cyan
& iisreset.exe /noforce
if ($LASTEXITCODE -ne 0) {
    Write-Host "[ERROR] iisreset.exe returned exit code $LASTEXITCODE." -ForegroundColor Red
    exit $LASTEXITCODE
}
if ($errCount -gt 0) {
    Write-Host "`n[WARNING] Completed with $errCount proxy/farm warning(s)." -ForegroundColor Yellow
    exit 1
}
Write-Host "`n[OK] Completed. You can now refresh Central Administration." -ForegroundColor Green
exit 0
