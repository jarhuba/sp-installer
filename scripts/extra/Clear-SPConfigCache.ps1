<#
.SYNOPSIS
    Clears and rebuilds the local SharePoint Configuration Cache (SP Config Cache).

.DESCRIPTION
    Stops the SharePoint Timer Service (SPTimerV4), resolves the active Farm GUID from the
    SharePoint ConfigDB registry key (or most recently updated cache.ini), deletes cached *.xml files
    in %ProgramData%\Microsoft\SharePoint\Config\<GUID>, resets cache.ini to "1" (pure ASCII without CRLF),
    restarts SPTimerV4 to force XML synchronization from SQL, and runs iisreset /noforce.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Clear-SPConfigCache.ps1

.NOTES
    File Name: Clear-SPConfigCache.ps1
    Requires:  PowerShell 2.0+ (Hive 14) / 5.1+ (Hive 15/16) (Administrator privileges)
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

$relaunchArgs = @()
if (-not [string]::IsNullOrWhiteSpace($Language)) {
    $qLang = if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) { ConvertTo-SPWindowsArgument -Value $Language } else { "`"$($Language -replace '"', '\"')`"" }
    $relaunchArgs += @("-Language", $qLang)
}
if (Get-Command Assert-SPAdministrator -ErrorAction SilentlyContinue) {
    Assert-SPAdministrator -Tag "SP-CACHE" -RelaunchScript $PSCommandPath -RelaunchArgs $relaunchArgs
} else {
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $isAdmin) {
        Write-Host "[WARNING] Administrator privileges required! Restarting script as Administrator..." -ForegroundColor Yellow
        $qScript = if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) { ConvertTo-SPWindowsArgument -Value $PSCommandPath } else { "`"$PSCommandPath`"" }
        $pElev = Start-Process powershell.exe -ArgumentList ("-NoProfile -ExecutionPolicy Bypass -File $qScript " + ($relaunchArgs -join " ")) -Verb RunAs -Wait -PassThru
        exit $(if ($pElev) { $pElev.ExitCode } else { 0 })
    }
}

Write-Host "==========================================================" -ForegroundColor Cyan
Write-Host " CLEARING SHAREPOINT CONFIGURATION CACHE (SP CONFIG CACHE)" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$configPath = Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "Microsoft\SharePoint\Config"
if (-not (Test-Path -LiteralPath $configPath)) {
    Write-Host "[ERROR] Configuration directory not found: $configPath" -ForegroundColor Red
    exit 1
}

# Resolve active Farm GUID from ConfigDB registry key first
$activeFarmId = ""
foreach ($hv in @(16, 15, 14)) {
    $cfgReg = "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$hv.0\Secure\ConfigDB"
    if (Test-Path -LiteralPath $cfgReg) {
        try {
            $idVal = (Get-ItemProperty -LiteralPath $cfgReg -Name "Id" -ErrorAction SilentlyContinue).Id
            if (-not [string]::IsNullOrWhiteSpace([string]$idVal)) {
                $activeFarmId = ([string]$idVal).Trim('{}').Trim()
                break
            }
        } catch { $null = $_ }
    }
}

$guidFolder = $null
if (-not [string]::IsNullOrWhiteSpace($activeFarmId)) {
    $exactPath = Join-Path $configPath $activeFarmId
    if ((Test-Path -LiteralPath $exactPath) -and (Test-Path -LiteralPath (Join-Path $exactPath "cache.ini"))) {
        $guidFolder = Get-Item -LiteralPath $exactPath -ErrorAction SilentlyContinue
    }
}
if (-not $guidFolder) {
    $guidFolder = Get-ChildItem -LiteralPath $configPath -Directory -ErrorAction SilentlyContinue |
        Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName "cache.ini") } |
        Sort-Object -Property @{ Expression = { (Get-Item -LiteralPath (Join-Path $_.FullName "cache.ini") -ErrorAction SilentlyContinue).LastWriteTime } } -Descending |
        Select-Object -First 1
}

if (-not $guidFolder) {
    Write-Host "[ERROR] Could not find subfolder with cache.ini in $configPath." -ForegroundColor Red
    exit 1
}

$timerWasStopped = $false
$exitStatus = 0
try {
    Write-Host "`n1. Stopping SharePoint Timer Service (SPTimerV4)..." -ForegroundColor Cyan
    $svcTimer = Get-Service -Name "SPTimerV4" -ErrorAction SilentlyContinue
    if ($svcTimer) {
        Stop-Service -Name "SPTimerV4" -Force -ErrorAction Stop
        $svcTimer.WaitForStatus([System.ServiceProcess.ServiceControllerStatus]::Stopped, [TimeSpan]::FromSeconds(30))
        $svcTimer.Refresh()
        if ($svcTimer.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Stopped) {
            throw "SPTimerV4 failed to reach Stopped state within 30 seconds (current status: $($svcTimer.Status))."
        }
        $timerWasStopped = $true
    }

    $xmlFiles = @(Get-ChildItem -LiteralPath $guidFolder.FullName -Filter "*.xml" -File -ErrorAction SilentlyContinue)
    Write-Host "`n2. Found active farm cache folder: $($guidFolder.Name)." -ForegroundColor Yellow
    Write-Host "   Removing $($xmlFiles.Count) cached XML files..." -ForegroundColor Yellow

    $lockedXmls = @()
    foreach ($xf in $xmlFiles) {
        try {
            Remove-Item -LiteralPath $xf.FullName -Force -ErrorAction Stop
        } catch {
            $lockedXmls += $xf.Name
        }
    }
    if ($lockedXmls.Count -gt 0) {
        throw "Aborting before cache.ini reset: $($lockedXmls.Count) XML file(s) could not be deleted (locked by another process): $($lockedXmls[0..([Math]::Min(4, $lockedXmls.Count - 1))] -join ', ')"
    }

    # Write "1" as pure ASCII without BOM or trailing CRLF (prevents OWSTIMER cache.ini parse failures)
    $cacheIni = Join-Path $guidFolder.FullName "cache.ini"
    Write-Host "`n3. Resetting cache.ini to 1..." -ForegroundColor Yellow
    [System.IO.File]::WriteAllText($cacheIni, "1", [System.Text.Encoding]::ASCII)

    Write-Host "`n4. Restarting SharePoint Timer Service (SPTimerV4)..." -ForegroundColor Cyan
    if ($svcTimer) {
        Start-Service -Name "SPTimerV4" -ErrorAction Stop
        $timerWasStopped = $false
    }

    Write-Host "`n5. Waiting for XML cache synchronization from SQL database (15 seconds)..." -ForegroundColor Yellow
    Start-Sleep -Seconds 15

    Write-Host "`n6. Restarting IIS services (iisreset /noforce)..." -ForegroundColor Cyan
    & iisreset.exe /noforce
    if ($LASTEXITCODE -ne 0) {
        Write-Host "[WARNING] iisreset.exe returned exit code $LASTEXITCODE." -ForegroundColor Yellow
        $exitStatus = $LASTEXITCODE
    } else {
        Write-Host "`n==========================================================" -ForegroundColor Green
        Write-Host " [OK] Configuration cache cleared and rebuilt successfully!" -ForegroundColor Green
        Write-Host " You can now refresh Central Administration." -ForegroundColor Green
        Write-Host "==========================================================" -ForegroundColor Green
    }
} catch {
    Write-Host "[ERROR] $($_.Exception.Message)" -ForegroundColor Red
    $exitStatus = 1
} finally {
    if ($timerWasStopped) {
        Write-Host "Ensuring SharePoint Timer Service (SPTimerV4) is restarted..." -ForegroundColor Yellow
        try { Start-Service -Name "SPTimerV4" -ErrorAction SilentlyContinue } catch { $null = $_ }
    }
}

exit $exitStatus
