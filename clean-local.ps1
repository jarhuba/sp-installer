<#
.SYNOPSIS
Cleans all local DL downloads and unpacked installer directories for the SharePoint Installer.

.DESCRIPTION
Removes all local DL directories, unpacked SharePoint / Prerequisite / SQL directories,
and resets previous installation progress, update states, and user settings from:
  - C:\ProgramData\sp-install (and %SP_INSTALL_DIR%)
  - Current script directory (only if located on a local drive; network share DL is NEVER deleted)
  - %TEMP%\sp-installer-stage
Preserves config\state\network_source.json, config\state\original_user.txt, and autologon.json so the
remembered network repository path and interactive user account remain intact.

.PARAMETER Force
Executes cleanup without interactive confirmation prompt.

.PARAMETER Language
Optional console language override (e.g. en, pl, en-US, pl-PL, de-DE). Also supports [L] during prompt.
#>
[CmdletBinding()]
param(
    [switch]$Force,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = ""
)

$ErrorActionPreference = "Continue"

$ScriptDir = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($PSCommandPath) {
    Split-Path -Parent $PSCommandPath
} else {
    (Get-Location).Path
}
if ($ScriptDir -match '^[^\\/:]+::(.*)$') {
    $ScriptDir = $matches[1]
}
$ScriptDir = $ScriptDir.TrimEnd('\')

$coreModule = Join-Path $ScriptDir "scripts\modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreModule -ErrorAction SilentlyContinue) {
    . $coreModule
}

$progDataRoot = Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install"
$activeInstallRoot = if (-not [string]::IsNullOrEmpty(([string]($env:SP_INSTALL_DIR)).Trim()) -and $env:SP_INSTALL_DIR -match '^[A-Za-z]:\\' -and $env:SP_INSTALL_DIR -notmatch '(?i)\\Desktop(\\|$)') {
    $env:SP_INSTALL_DIR.TrimEnd('\')
} else {
    $progDataRoot
}
if (Get-Command Initialize-SPLocalization -ErrorAction SilentlyContinue) {
    $langDir = Join-Path $ScriptDir "config\languages"
    if (-not (Test-Path -LiteralPath $langDir -ErrorAction SilentlyContinue)) {
        $langDir = Join-Path $activeInstallRoot "config\languages"
    }
    if (-not (Test-Path -LiteralPath $langDir -ErrorAction SilentlyContinue)) {
        $langDir = Join-Path $progDataRoot "config\languages"
    }
    $null = Initialize-SPLocalization -Language $Language -StateDir (Join-Path $activeInstallRoot "config\state") -LanguagesDir $langDir
}

function Write-CleanConsole {
    param(
        [string]$Key,
        [string]$Default,
        [object[]]$FormatArgs = @(),
        [ConsoleColor]$Color = [ConsoleColor]::Gray
    )
    if (Get-Command Write-SPConsole -ErrorAction SilentlyContinue) {
        Write-SPConsole -Key $Key -Default $Default -FormatArgs $FormatArgs -Color $Color
    } else {
        $msg = if ($FormatArgs -and $FormatArgs.Count -gt 0) { try { $Default -f $FormatArgs } catch { $Default } } else { $Default }
        Write-Host $msg -ForegroundColor $Color
    }
}

$calledFromSync = [bool](Get-PSCallStack | Where-Object { $_.FunctionName -eq "Sync-SPInstallerLocalCopy" })
if ($calledFromSync -and $Force) {
    $syncCheckRoots = @($activeInstallRoot, $progDataRoot)
    foreach ($chkRoot in $syncCheckRoots) {
        $progDir = Join-Path $chkRoot "config\state"
        if ((Test-Path -LiteralPath (Join-Path $progDir "progress.json") -ErrorAction SilentlyContinue) -or (Test-Path -LiteralPath (Join-Path $progDir "resume_pipeline.flag") -ErrorAction SilentlyContinue)) {
            Write-CleanConsole -Key "ConsoleCleanActiveSyncSkip" -Default "[CLEAN-LOCAL] Active installation state detected during hotfix sync - preserving progress and unpacked files." -Color Green
            exit 0
        }
    }
}

$isElevatedAdmin = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) {
    Test-SPIsAdministrator
} else {
    $currentPrincipal = [Security.Principal.WindowsPrincipal]([Security.Principal.WindowsIdentity]::GetCurrent())
    $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

if (-not $isElevatedAdmin -and (-not $calledFromSync)) {
    $scriptPath = if ($PSCommandPath) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
    if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        if (Test-SPIsNetworkPath -PathToCheck $scriptPath) {
            $localCleanCopy = Join-Path $activeInstallRoot "clean-local.ps1"
            if (-not (Test-Path -LiteralPath $localCleanCopy -ErrorAction SilentlyContinue)) {
                $localCleanCopy = Join-Path $progDataRoot "clean-local.ps1"
            }
            if (Test-Path -LiteralPath $localCleanCopy -ErrorAction SilentlyContinue) {
                $scriptPath = $localCleanCopy
            } else {
                $scriptPath = Resolve-SPCanonicalNetworkPath -PathToResolve $scriptPath
            }
        }
    }
    $fmtWinArg = {
        param([string]$Val)
        if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) {
            return (ConvertTo-SPWindowsArgument -Value $Val)
        }
        $esc = [regex]::Replace([string]$Val, '(\\*)"', '$1$1\"')
        $esc = [regex]::Replace($esc, '(\\+)$', '$1$1')
        return "`"$esc`""
    }
    $argList = "-NoProfile -ExecutionPolicy Bypass -File " + (& $fmtWinArg $scriptPath)
    if ($Force) { $argList += " -Force" }
    if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) { $argList += " -Language " + (& $fmtWinArg $Language) }
    if (Get-Command Invoke-SPElevatedRelaunchWithFallback -ErrorAction SilentlyContinue) {
        $elevOk = Invoke-SPElevatedRelaunchWithFallback -PsLaunchArgs $argList -Wait
        exit $(if ($elevOk) { 0 } else { 1 })
    }
    try {
        $nativePs = if (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "powershell.exe" }
        $elevProc = Start-Process -FilePath $nativePs -ArgumentList $argList -Verb RunAs -PassThru -Wait -ErrorAction Stop
        exit $(if ($null -ne $elevProc.ExitCode) { $elevProc.ExitCode } else { 0 })
    } catch {
        Write-CleanConsole -Key "ConsoleCleanAdminRequired" -Default "[CLEAN-LOCAL] Administrator privileges are required to clean C:\ProgramData\sp-install." -Color Red
        exit 1
    }
}

$catalogModule = Join-Path $ScriptDir "scripts\modules\SPInstaller.Catalog.ps1"
if ($PSVersionTable.PSVersion.Major -ge 3 -and (Test-Path -LiteralPath $catalogModule -ErrorAction SilentlyContinue)) {
    . $catalogModule
}

function Test-LocalDiskPath {
    param([string]$PathToCheck)
    if ([string]::IsNullOrEmpty(([string]($PathToCheck)).Trim())) { return $false }
    if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) {
        return (-not (Test-SPIsNetworkPath -PathToCheck $PathToCheck))
    }
    if ($PathToCheck -like "\\*" -or $PathToCheck -like "*::\\*") { return $false }
    if ($PathToCheck -match '^([a-zA-Z]):') {
        $drv = $matches[1].ToUpper()
        try {
            $di = New-Object System.IO.DriveInfo($drv)
            if ($di.DriveType -eq [System.IO.DriveType]::Network) { return $false }
        } catch { $null = $_ }
    }
    return $true
}

$candidateRootSet = New-Object "System.Collections.Generic.HashSet[string]" ([System.StringComparer]::OrdinalIgnoreCase)
$candidateRoots = New-Object System.Collections.Generic.List[string]
if ($candidateRootSet.Add($progDataRoot)) { $candidateRoots.Add($progDataRoot) }

if ($env:SP_INSTALL_DIR -and (Test-LocalDiskPath -PathToCheck $env:SP_INSTALL_DIR)) {
    $envRoot = $env:SP_INSTALL_DIR.TrimEnd('\')
    if ($candidateRootSet.Add($envRoot)) {
        $candidateRoots.Add($envRoot)
    }
}

if (Test-LocalDiskPath -PathToCheck $ScriptDir) {
    if ($candidateRootSet.Add($ScriptDir)) {
        $candidateRoots.Add($ScriptDir)
    }
}

$targetSubfolders = @(
    "DL",
    "InstallersUnpacked",
    "SharePointFundation2010",
    "SharePointServer2010",
    "SharePointFundation2013",
    "SharePointServer2013",
    "SharePointServer2016",
    "SharePointServer2019",
    "SharePointServerSE",
    "SharePoint2013Fundation",
    "SharePointUnpacked",
    "runtime"
)

$dirSeen = New-Object "System.Collections.Generic.HashSet[string]" ([System.StringComparer]::OrdinalIgnoreCase)
$dirsToRemove = New-Object System.Collections.Generic.List[string]
foreach ($root in $candidateRoots) {
    if (-not (Test-LocalDiskPath -PathToCheck $root)) { continue }
    foreach ($sub in $targetSubfolders) {
        $fullTarget = Join-Path $root $sub
        if ((Test-Path -LiteralPath $fullTarget -ErrorAction SilentlyContinue) -and $dirSeen.Add($fullTarget)) {
            $dirsToRemove.Add($fullTarget)
        }
    }
}

$tempStageDir = Join-Path $env:TEMP "sp-installer-stage"
if ((Test-Path -LiteralPath $tempStageDir -ErrorAction SilentlyContinue) -and $dirSeen.Add($tempStageDir)) {
    $dirsToRemove.Add($tempStageDir)
}

$preservedStateFiles = @("network_source.json", "original_user.txt", "autologon.json")
$stateFileSeen = New-Object "System.Collections.Generic.HashSet[string]" ([System.StringComparer]::OrdinalIgnoreCase)
$stateFilesToRemove = New-Object System.Collections.Generic.List[string]
foreach ($root in $candidateRoots) {
    if (-not (Test-LocalDiskPath -PathToCheck $root)) { continue }
    foreach ($stSub in @("config\state", ".state")) {
        $stDir = Join-Path $root $stSub
        if (Test-Path -LiteralPath $stDir -ErrorAction SilentlyContinue) {
            $stItems = @(Get-ChildItem -LiteralPath $stDir -Force -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer })
            foreach ($stFile in $stItems) {
                if ($preservedStateFiles -notcontains $stFile.Name.ToLower()) {
                    if ($stateFileSeen.Add($stFile.FullName)) {
                        $stateFilesToRemove.Add($stFile.FullName)
                    }
                }
            }
        }
    }
}

function Remove-SPLocalDirectorySafely {
    param([string]$PathToDelete)
    try {
        Remove-Item -LiteralPath $PathToDelete -Recurse -Force -ErrorAction Stop
        return $true
    } catch {
        # Clear read-only/system/hidden attributes via .NET/PowerShell without shelling out to cmd.exe
        try {
            $items = @(Get-ChildItem -LiteralPath $PathToDelete -Recurse -Force -ErrorAction SilentlyContinue)
            foreach ($it in $items) {
                try { $it.Attributes = [System.IO.FileAttributes]::Normal } catch { $null = $_ }
            }
            $rootItem = Get-Item -LiteralPath $PathToDelete -Force -ErrorAction SilentlyContinue
            if ($rootItem) {
                try { $rootItem.Attributes = [System.IO.FileAttributes]::Normal } catch { $null = $_ }
            }
            [System.IO.Directory]::Delete($PathToDelete, $true)
        } catch {
            try { Remove-Item -LiteralPath $PathToDelete -Recurse -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
        }
        return (-not (Test-Path -LiteralPath $PathToDelete -ErrorAction SilentlyContinue))
    }
}

Write-Host "==========================================================================" -ForegroundColor Cyan
Write-CleanConsole -Key "ConsoleCleanBanner" -Default "[CLEAN-LOCAL] SharePoint Installer Local Cleanup & Settings Reset Utility" -Color Cyan
Write-Host "==========================================================================" -ForegroundColor Cyan

if ($dirsToRemove.Count -eq 0 -and $stateFilesToRemove.Count -eq 0) {
    Write-CleanConsole -Key "ConsoleCleanNothingToDo" -Default "[CLEAN-LOCAL] No local DL, unpacked directories, or saved settings found to remove." -Color Green
} else {
    if ($dirsToRemove.Count -gt 0) {
        Write-CleanConsole -Key "ConsoleCleanDirsHeader" -Default "The following local directories will be permanently removed:" -Color Yellow
        foreach ($d in $dirsToRemove) {
            Write-Host "  - $d" -ForegroundColor Gray
        }
    }
    if ($stateFilesToRemove.Count -gt 0) {
        Write-CleanConsole -Key "ConsoleCleanStateHeader" -Default "The following saved settings and progress state files will be reset:" -Color Yellow
        foreach ($sf in $stateFilesToRemove) {
            Write-Host "  - $sf" -ForegroundColor Gray
        }
    }

    if (-not $Force) {
        Write-Host ""
        $confirmed = if (Get-Command Read-SPConsoleConfirmation -ErrorAction SilentlyContinue) {
            Read-SPConsoleConfirmation -PromptKey "ConsoleCleanConfirmPrompt" -DefaultPrompt "Proceed with deleting local directories and resetting saved settings/state? [Y/N, L=Language]"
        } else {
            $rawAns = Read-Host "Proceed with deleting local directories and resetting saved settings/state? [Y/N]"
            ($rawAns -match '^(?i)(?:y(?:es)?|t(?:ak)?)$')
        }
        if (-not $confirmed) {
            Write-CleanConsole -Key "ConsoleCleanCancelled" -Default "[CLEAN-LOCAL] Cleanup cancelled by user." -Color Yellow
            exit 0
        }
    }

    # IMPORTANT: Disarm AutoResume and Winlogon AutoAdminLogon BEFORE deleting state flag files,
    # because Disable-SPWinlogonAutoLogon / Disable-SPBootstrapAutoLogonOnce inspect state flags to verify ownership!
    if (Get-Command Unregister-SPAutoResume -ErrorAction SilentlyContinue) {
        foreach ($root in $candidateRoots) {
            Unregister-SPAutoResume -InstallRoot $root
        }
    }
    foreach ($root in $candidateRoots) {
        $stDir = Join-Path $root "config\state"
        if (Get-Command Disable-SPBootstrapAutoLogonOnce -ErrorAction SilentlyContinue) {
            $null = Disable-SPBootstrapAutoLogonOnce -StateDir $stDir
        }
        if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
            $null = Disable-SPWinlogonAutoLogon -StateDir $stDir -OnlyIfArmedByInstaller
        }
    }

    foreach ($d in $dirsToRemove) {
        if (-not (Test-LocalDiskPath -PathToCheck $d)) {
            Write-Host "[SKIP] Refusing to remove non-local path: $d" -ForegroundColor Yellow
            continue
        }
        Write-CleanConsole -Key "ConsoleCleanRemovingDirFmt" -Default "[REMOVE] Deleting {0} ..." -FormatArgs @($d) -Color Cyan
        if (Remove-SPLocalDirectorySafely -PathToDelete $d) {
            Write-CleanConsole -Key "ConsoleCleanRemovedOkFmt" -Default "  [OK] Removed: {0}" -FormatArgs @($d) -Color Green
        } else {
            Write-Host "  [ERROR] Could not completely remove: $d" -ForegroundColor Red
        }
    }

    foreach ($sf in $stateFilesToRemove) {
        if (-not (Test-LocalDiskPath -PathToCheck $sf)) { continue }
        try {
            Remove-Item -LiteralPath $sf -Force -ErrorAction Stop
            Write-CleanConsole -Key "ConsoleCleanResetStateOkFmt" -Default "  [OK] Reset state/setting file: {0}" -FormatArgs @($sf) -Color Green
        } catch {
            Write-Host "  [WARN] Could not remove state file: $sf ($($_.Exception.Message))" -ForegroundColor Yellow
        }
    }
}

# Ensure AutoResume and one-time AutoLogon hooks are also cleaned when no directories/state files were queued
if (Get-Command Unregister-SPAutoResume -ErrorAction SilentlyContinue) {
    foreach ($root in $candidateRoots) {
        Unregister-SPAutoResume -InstallRoot $root
    }
}
foreach ($root in $candidateRoots) {
    $stDir = Join-Path $root "config\state"
    if (Get-Command Disable-SPBootstrapAutoLogonOnce -ErrorAction SilentlyContinue) {
        $null = Disable-SPBootstrapAutoLogonOnce -StateDir $stDir
    }
    if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
        $null = Disable-SPWinlogonAutoLogon -StateDir $stDir -OnlyIfArmedByInstaller
    }
}

Write-Host "==========================================================================" -ForegroundColor Cyan
Write-CleanConsole -Key "ConsoleCleanFinished" -Default "[CLEAN-LOCAL] Cleanup and settings reset finished." -Color Green
Write-Host "==========================================================================" -ForegroundColor Cyan
