<#
.SYNOPSIS
    Forces an in-place build-to-build SharePoint farm upgrade via PSConfig.exe.

.DESCRIPTION
    Executes psconfig.exe with '-cmd upgrade -inplace b2b -force -cmd applicationcontent -install -cmd installfeatures'
    to synchronize farm schemas, application content, and features after installing SharePoint Cumulative Updates
    or Language Packs. Automatically discovers SharePoint Hive 16/15/14 and elevates to Administrator if needed.

.PARAMETER Language
    Optional UI/console language code or alias (e.g., "en", "pl", "de-DE").

.EXAMPLE
    .\scripts\extra\Run-PSConfigUpgrade.ps1 -Lang pl

.NOTES
    File Name: Run-PSConfigUpgrade.ps1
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
    Assert-SPAdministrator -Tag "PSCONFIG" -RelaunchScript $PSCommandPath -RelaunchArgs $relaunchArgs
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
Write-Host " FORCED SHAREPOINT FARM UPGRADE (PSCONFIG)" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor Cyan

$hiveInfo = if (Get-Command Get-SPInstalledHiveInfo -ErrorAction SilentlyContinue) { Get-SPInstalledHiveInfo } else { $null }
$psconfigPath = if ($hiveInfo -and $hiveInfo.PsConfigExe) { [string]$hiveInfo.PsConfigExe } else { "" }
$logsDir = if ($hiveInfo -and $hiveInfo.LogsDir) { [string]$hiveInfo.LogsDir } else { "" }
$commonPf = if (${env:CommonProgramFiles}) { ${env:CommonProgramFiles} } else { "C:\Program Files\Common Files" }

if ([string]::IsNullOrWhiteSpace($psconfigPath) -or -not (Test-Path -LiteralPath $psconfigPath)) {
    foreach ($hv in @(16, 15, 14)) {
        $cand = Join-Path $commonPf "Microsoft Shared\Web Server Extensions\$hv\BIN\psconfig.exe"
        if (Test-Path -LiteralPath $cand) {
            $psconfigPath = $cand
            $logsDir = Join-Path $commonPf "Microsoft Shared\Web Server Extensions\$hv\LOGS"
            break
        }
    }
}
if ([string]::IsNullOrWhiteSpace($psconfigPath) -or -not (Test-Path -LiteralPath $psconfigPath)) {
    $found = Get-Command "psconfig.exe" -ErrorAction SilentlyContinue
    if ($found -and $found.Source) {
        $psconfigPath = $found.Source
        $logsDir = Join-Path (Split-Path -Parent (Split-Path -Parent $psconfigPath)) "LOGS"
    } else {
        Write-Host "[ERROR] Could not find psconfig.exe in SharePoint Hive 16/15/14 or PATH!" -ForegroundColor Red
        exit 1
    }
}

Write-Host "Executable used: $psconfigPath" -ForegroundColor DarkGray
Write-Host "Starting upgrade (in-place b2b force with application content & feature installation)...`n" -ForegroundColor Yellow

$psconfigArgs = @(
    "-cmd", "upgrade", "-inplace", "b2b", "-force",
    "-cmd", "applicationcontent", "-install",
    "-cmd", "installfeatures"
)

Write-Host "Command line: `"$psconfigPath`" $($psconfigArgs -join ' ')`n" -ForegroundColor Yellow

$proc = Start-Process -FilePath $psconfigPath -ArgumentList $psconfigArgs -Wait -NoNewWindow -PassThru
$exitCode = if ($proc -and $null -ne $proc.ExitCode) { [int]$proc.ExitCode } else { 1 }

if ($exitCode -eq 0) {
    Write-Host "`n[SUCCESS] PSConfig wizard completed successfully (Exit Code: 0)." -ForegroundColor Green
    exit 0
} else {
    Write-Host "`n[ERROR] PSConfig wizard returned exit code: $exitCode!" -ForegroundColor Red
    Write-Host "Check detailed SharePoint logs in: $logsDir" -ForegroundColor Yellow
    exit $exitCode
}
