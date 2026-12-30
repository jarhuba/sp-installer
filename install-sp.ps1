<#
.SYNOPSIS
Lightweight Startup & CLI Environment Bootstrapper for the Unified SharePoint Installer (2010 / 2013 / 2016 / 2019 / SE).

.DESCRIPTION
Compatible with unpatched older systems (including Windows 7 SP1 with PowerShell 2.0 and Windows Server 2012 R2 / Windows 8.1 with PowerShell 4.0 / .NET 4.5).
Performs initial pre-GUI setup and environment preparation:
  1. Disables Console Quick-Edit mode and suppresses Open File Security Warnings (SEE_MASK_NOZONECHECKS).
  2. Synchronizes installer files (excluding DL) from the network share to C:\ProgramData\sp-install,
     saves the network share path in config\state\network_source.json, creates the Public Desktop shortcut,
     and checks/self-updates against config\version.json on subsequent runs.
  3. Elevates to Administrator privileges (UAC RunAs) running from the local C:\ProgramData\sp-install copy.
  4. Configures EnableLinkedConnections and SMB ZoneMap trust for the network repository.
  5. Verifies and installs .NET Framework 4.8 (plus UCRT KB2999226 and WMF 5.1 KB3191564 on Windows 7 SP1 / 8.1 / Server 2012 R2)
     in CLI mode via scripts\Bootstrap-NetFramework48.ps1 with automatic reboot resumption.
  6. Hands off execution to the GUI & installation orchestrator in scripts\Start-SPInstallerGUI.ps1.

.PARAMETER OriginalUser
Specifies the original interactive Windows account that launched the installer prior to UAC elevation.

.PARAMETER AutoStart
Indicates that the installer was launched automatically after a reboot or relogon.

.PARAMETER Phase
Executes a specific standalone deployment phase or opens a specific GUI tab.

.PARAMETER Force
Forces re-execution of steps or closes existing installer instances.

.PARAMETER SkipNetBootstrap
Skips the pre-flight .NET Framework 4.8 / WMF 5.1 CLI bootstrap check.

.PARAMETER NetworkSource
Explicit UNC or mapped network source path used during self-update or local re-launch.

.PARAMETER SkipUpdateCheck
Skips checking the network source for newer installer versions during the current invocation.

.PARAMETER Language
Optional UI/console language override (e.g. en, pl, en-US, pl-PL, de-DE, auto). Also reads $env:SP_INSTALL_LANG.

.PARAMETER AcceptBinaryCompatPatch
Deprecated no-op switch retained only for backward compatibility with older automation scripts. SharePoint 2013 on Windows Build 17763+ now uses the zero-DLL-modification SP2013.ReOpenFileShim (no Microsoft binaries or StrongName registry keys are ever modified).
#>
[CmdletBinding()]
param(
    [string]$OriginalUser = "",
    [switch]$AutoStart,
    [string]$Phase = "",
    [switch]$Force,
    [switch]$SkipNetBootstrap,
    [string]$NetworkSource = "",
    [switch]$SkipUpdateCheck,
    [Alias("Lang", "UiLanguage")]
    [string]$Language = "",
    [switch]$AcceptBinaryCompatPatch
)

$env:SEE_MASK_NOZONECHECKS = "1"

$InitScriptDir = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($PSCommandPath) {
    Split-Path -Parent $PSCommandPath
} elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Path) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
} else {
    (Get-Location).Path
}
if ($InitScriptDir -match '^[^\\/:]+::(.*)$') {
    $InitScriptDir = $matches[1]
}
$InitScriptDir = $InitScriptDir.TrimEnd('\')

$initCoreModule = Join-Path $InitScriptDir "scripts\modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $initCoreModule -ErrorAction SilentlyContinue) {
    . $initCoreModule
}

# Re-execute in native 64-bit PowerShell if launched inside 32-bit WOW64 on 64-bit Windows
if ([IntPtr]::Size -eq 4) {
    $sysnativePs = Join-Path $(if ($env:SystemRoot) { $env:SystemRoot } else { "C:\Windows" }) "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
    if (Test-Path -LiteralPath $sysnativePs -ErrorAction SilentlyContinue) {
        $selfPath64 = if ($PSCommandPath) {
            $PSCommandPath
        } elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Path) {
            $MyInvocation.MyCommand.Path
        } else {
            Join-Path $InitScriptDir "install-sp.ps1"
        }
        $wowArgs = New-Object System.Collections.Generic.List[string]
        $wowArgs.Add("-NoProfile")
        $wowArgs.Add("-ExecutionPolicy")
        $wowArgs.Add("Bypass")
        $wowArgs.Add("-File")
        $wowArgs.Add($selfPath64)
        if (-not [string]::IsNullOrEmpty(([string]($OriginalUser)).Trim())) { $wowArgs.Add("-OriginalUser"); $wowArgs.Add($OriginalUser) }
        if ($AutoStart) { $wowArgs.Add("-AutoStart") }
        if (-not [string]::IsNullOrEmpty(([string]($Phase)).Trim())) { $wowArgs.Add("-Phase"); $wowArgs.Add($Phase) }
        if ($Force) { $wowArgs.Add("-Force") }
        if ($SkipNetBootstrap) { $wowArgs.Add("-SkipNetBootstrap") }
        if (-not [string]::IsNullOrEmpty(([string]($NetworkSource)).Trim())) { $wowArgs.Add("-NetworkSource"); $wowArgs.Add($NetworkSource) }
        if ($SkipUpdateCheck) { $wowArgs.Add("-SkipUpdateCheck") }
        if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) { $wowArgs.Add("-Language"); $wowArgs.Add($Language) }
        if ($AcceptBinaryCompatPatch) { $wowArgs.Add("-AcceptBinaryCompatPatch") }
        & $sysnativePs @wowArgs
        exit $LASTEXITCODE
    }
}

# ==============================================================================
# 0. DISABLE CONSOLE QUICK-EDIT & INITIALIZE EARLY TRUST / LOCALIZATION
# ==============================================================================
if (Get-Command Disable-SPConsoleQuickEdit -ErrorAction SilentlyContinue) {
    Disable-SPConsoleQuickEdit
}
if (Get-Command Set-SPConsoleWindowLayout -ErrorAction SilentlyContinue) {
    Set-SPConsoleWindowLayout
}

$currentIdentity = [Security.Principal.WindowsIdentity]::GetCurrent()
$currentPrincipal = [Security.Principal.WindowsPrincipal]$currentIdentity
$isElevatedAdmin = $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if (Get-Command Initialize-SPNetworkShareTrust -ErrorAction SilentlyContinue) {
    Initialize-SPNetworkShareTrust -SourcePath $InitScriptDir -IncludeMachineScope:$isElevatedAdmin
}

$CanonicalLocalRoot = if (-not [string]::IsNullOrEmpty(([string]($env:SP_INSTALL_DIR)).Trim()) -and $env:SP_INSTALL_DIR -match '^[A-Za-z]:\\' -and $env:SP_INSTALL_DIR -notmatch '(?i)\\Desktop(\\|$)') {
    $env:SP_INSTALL_DIR.TrimEnd('\')
} else {
    Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install"
}
$CanonicalLocalScript = Join-Path $CanonicalLocalRoot "install-sp.ps1"

if (Get-Command Initialize-SPLocalization -ErrorAction SilentlyContinue) {
    $earlyLangDir = Join-Path $InitScriptDir "config\languages"
    if (-not (Test-Path -LiteralPath $earlyLangDir -ErrorAction SilentlyContinue)) {
        $earlyLangDir = Join-Path $CanonicalLocalRoot "config\languages"
    }
    $null = Initialize-SPLocalization -Language $Language -StateDir (Join-Path $CanonicalLocalRoot "config\state") -LanguagesDir $earlyLangDir
}

function Write-EarlyConsole {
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

$isRunningFromNetworkNow = if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) {
    Test-SPIsNetworkPath -PathToCheck $InitScriptDir
} else {
    ($InitScriptDir -like "\\*")
}
$isRunningFromLegacyDesktop = ($InitScriptDir -match '(?i)\\Desktop\\sp-install$')

# Invoke-LocalInstallerRelaunch is provided by scripts/modules/SPInstaller.Core.ps1

# ==============================================================================
# 1. PRE-GUI LOCAL WORKSPACE COPY & AUTOMATIC VERSION SELF-UPDATE
# ==============================================================================
if ($isRunningFromNetworkNow -or $isRunningFromLegacyDesktop) {
    $resolvedSourceNet = if ($isRunningFromNetworkNow) {
        if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
            Resolve-SPCanonicalNetworkPath -PathToResolve $InitScriptDir
        } else {
            $InitScriptDir
        }
    } else {
        $NetworkSource
    }

    $initCatalogModule = Join-Path $InitScriptDir "scripts\modules\SPInstaller.Catalog.ps1"
    if ($PSVersionTable.PSVersion.Major -ge 3 -and (Test-Path -LiteralPath $initCatalogModule -ErrorAction SilentlyContinue)) {
        try { . $initCatalogModule } catch { $null = $_ }
    }

    if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
        # Local copy already exists: only overwrite/sync when elevated (C:\ProgramData\sp-install is ACL-protected as Users:RX)
        if ($isElevatedAdmin -and (Get-Command Get-SPInstallerVersionInfo -ErrorAction SilentlyContinue) -and (Get-Command Sync-SPInstallerLocalCopy -ErrorAction SilentlyContinue)) {
            $netVerObj = Get-SPInstallerVersionInfo -RootPath $InitScriptDir
            $locVerObj = Get-SPInstallerVersionInfo -RootPath $CanonicalLocalRoot
            if (($netVerObj.Version -ne $locVerObj.Version) -or ($netVerObj.BuildSignature -ne $locVerObj.BuildSignature)) {
                Write-Host "==========================================================================" -ForegroundColor Yellow
                Write-EarlyConsole -Key "ConsoleSyncNewVersionFmt" -Default "[SP-INSTALLER] New version found on network share ({0}): Local v{1} [{2}] -> Remote v{3} [{4}]" -FormatArgs @($resolvedSourceNet, $locVerObj.Version, $locVerObj.BuildSignature, $netVerObj.Version, $netVerObj.BuildSignature) -Color Yellow
                $hasInProgressState = (Test-Path -LiteralPath (Join-Path $CanonicalLocalRoot "config\state\progress.json") -ErrorAction SilentlyContinue)
                $isMajorVerChange = ($netVerObj.Version -ne $locVerObj.Version)
                $shouldCleanOnUpdate = ($isMajorVerChange -and (-not $AutoStart) -and (-not $hasInProgressState))
                Write-EarlyConsole -Key "ConsoleSyncUpdatingFmt" -Default "  Updating local files in {0} (CleanState={1})..." -FormatArgs @($CanonicalLocalRoot, $shouldCleanOnUpdate) -Color Cyan
                Write-Host "==========================================================================" -ForegroundColor Yellow
                $syncRes = Sync-SPInstallerLocalCopy -SourceRoot $InitScriptDir -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll -CleanOnUpdate:$shouldCleanOnUpdate
                if ($syncRes -and $syncRes.Success) {
                    Save-SPNetworkSourceInfo -NetworkRoot $resolvedSourceNet -LocalWorkRoot $CanonicalLocalRoot -Version $syncRes.Version -BuildSignature $syncRes.BuildSignature
                    $SkipUpdateCheck = $true
                } else {
                    Write-Warning "[SP-INSTALLER] Local synchronization reported errors; keeping previous update state."
                }
            }
        } elseif ($isElevatedAdmin -and $PSVersionTable.PSVersion.Major -lt 3) {
            $rcArgsUpd = @($InitScriptDir, $CanonicalLocalRoot, "/E", "/XO", "/XD", "DL", "InstallersUnpacked", "SharePointFundation2010", "SharePointServer2010", "SharePointFundation2013", "SharePointServer2013", "SharePointServer2016", "SharePointServer2019", "SharePointServerSE", "SharePoint2013Fundation", "SharePointUnpacked", ".git", "logs", "runtime", (Join-Path $InitScriptDir "config\state"))
            if (Test-Path -LiteralPath (Join-Path $CanonicalLocalRoot "config\license-override.ini") -ErrorAction SilentlyContinue) {
                $rcArgsUpd += @("/XF", "license-override.ini")
            }
            $rcArgsUpd += @("/R:2", "/W:1", "/NFL", "/NDL", "/NJH", "/NJS", "/NP")
            $null = & "$env:windir\System32\robocopy.exe" @rcArgsUpd
            if ($LASTEXITCODE -lt 8) { $SkipUpdateCheck = $true }
        }
        Write-Host "==========================================================================" -ForegroundColor Cyan
        Write-EarlyConsole -Key "ConsoleLocalDetectedFmt" -Default "[SP-INSTALLER] Local installation copy detected: {0} (Share: {1}) - launching local installer..." -FormatArgs @($CanonicalLocalScript, $resolvedSourceNet) -Color Cyan
        Write-Host "==========================================================================" -ForegroundColor Cyan
        $NetworkSource = $resolvedSourceNet
        if ($isElevatedAdmin) {
            Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $resolvedSourceNet -SkipUpdate:$SkipUpdateCheck
        }
    } else {
        # First-time run on this computer: copy files from network share to C:\ProgramData\sp-install
        # If the folder already exists (e.g. hardened ACL from a prior run) and we are not elevated yet, defer copy until after UAC elevation
        $canFirstTimeCopy = $isElevatedAdmin -or (-not (Test-Path -LiteralPath $CanonicalLocalRoot -ErrorAction SilentlyContinue))
        if ($canFirstTimeCopy) {
            Write-Host "==========================================================================" -ForegroundColor Cyan
            Write-EarlyConsole -Key "ConsoleFirstTimeCopyFmt" -Default "[SP-INSTALLER] First-time setup: copying installer files from {0} to {1} (excluding DL)..." -FormatArgs @($InitScriptDir, $CanonicalLocalRoot) -Color Cyan
            Write-Host "==========================================================================" -ForegroundColor Cyan

            $firstSyncOk = $false
            if (Get-Command Sync-SPInstallerLocalCopy -ErrorAction SilentlyContinue) {
                $syncRes = Sync-SPInstallerLocalCopy -SourceRoot $InitScriptDir -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll
                $firstSyncOk = [bool]($syncRes -and $syncRes.Success)
                if ($firstSyncOk -and $isRunningFromNetworkNow -and $resolvedSourceNet) {
                    Save-SPNetworkSourceInfo -NetworkRoot $resolvedSourceNet -LocalWorkRoot $CanonicalLocalRoot -Version $syncRes.Version -BuildSignature $syncRes.BuildSignature
                }
            } else {
                # PowerShell 2.0 fallback (Windows 7 SP1 prior to WMF 5.1 bootstrap): copy workspace via robocopy
                if (-not (Test-Path -LiteralPath $CanonicalLocalRoot -ErrorAction SilentlyContinue)) {
                    New-Item -ItemType Directory -Path $CanonicalLocalRoot -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $rcArgsFirst = @($InitScriptDir, $CanonicalLocalRoot, "/E", "/XD", "DL", "InstallersUnpacked", "SharePointFundation2010", "SharePointServer2010", "SharePointFundation2013", "SharePointServer2013", "SharePointServer2016", "SharePointServer2019", "SharePointServerSE", "SharePoint2013Fundation", "SharePointUnpacked", ".git", "logs", "runtime", (Join-Path $InitScriptDir "config\state"))
                if (Test-Path -LiteralPath (Join-Path $CanonicalLocalRoot "config\license-override.ini") -ErrorAction SilentlyContinue) {
                    $rcArgsFirst += @("/XF", "license-override.ini")
                }
                $rcArgsFirst += @("/R:2", "/W:1", "/NFL", "/NDL", "/NJH", "/NJS", "/NP")
                $null = & "$env:windir\System32\robocopy.exe" @rcArgsFirst
                $firstSyncOk = ($LASTEXITCODE -lt 8)
                if ($firstSyncOk -and $isRunningFromNetworkNow -and $resolvedSourceNet) {
                    try {
                        $ps2StateDir = Join-Path $CanonicalLocalRoot "config\state"
                        if (-not (Test-Path -LiteralPath $ps2StateDir -ErrorAction SilentlyContinue)) {
                            New-Item -ItemType Directory -Path $ps2StateDir -Force -ErrorAction SilentlyContinue | Out-Null
                        }
                        $escapedNet1 = ([string]$resolvedSourceNet).Replace('\', '\\').Replace('"', '\"')
                        $utcNow1 = [DateTime]::UtcNow.ToString("o")
                        $ps2Json1 = "{`r`n  `"NetworkRoot`": `"$escapedNet1`",`r`n  `"Version`": `"2.9.0`",`r`n  `"BuildSignature`": `"ps2-bootstrap`",`r`n  `"LastSyncedUtc`": `"$utcNow1`"`r`n}"
                        [System.IO.File]::WriteAllText((Join-Path $ps2StateDir "network_source.json"), $ps2Json1, [System.Text.Encoding]::UTF8)
                    } catch { $null = $_ }
                }
            }

            if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
                $NetworkSource = $resolvedSourceNet
                if ($firstSyncOk) { $SkipUpdateCheck = $true }
                if ($isElevatedAdmin) {
                    Write-EarlyConsole -Key "ConsoleLaunchingLocalFmt" -Default "[SP-INSTALLER] Launching installer from local copy: {0}" -FormatArgs @($CanonicalLocalScript) -Color Green
                    Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $resolvedSourceNet -SkipUpdate:$SkipUpdateCheck
                }
            }
        } else {
            $NetworkSource = $resolvedSourceNet
        }
    }
}
elseif ($isElevatedAdmin -and (-not $SkipUpdateCheck) -and $PSVersionTable.PSVersion.Major -ge 3) {
    $localCatalogModule = Join-Path $CanonicalLocalRoot "scripts\modules\SPInstaller.Catalog.ps1"
    if (Test-Path -LiteralPath $localCatalogModule -ErrorAction SilentlyContinue) {
        try { . $localCatalogModule } catch { $null = $_ }
    }
    if (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
        $netSrcInfo = Get-SPNetworkSourceInfo -LocalWorkRoot $CanonicalLocalRoot
        $remNetRoot = if (-not [string]::IsNullOrEmpty(([string]($NetworkSource)).Trim())) {
            Resolve-SPCanonicalNetworkPath -PathToResolve $NetworkSource
        } elseif ($netSrcInfo -and $netSrcInfo.NetworkRoot) {
            $netSrcInfo.NetworkRoot
        } else {
            ""
        }
        if (-not [string]::IsNullOrEmpty(([string]($remNetRoot)).Trim())) {
            $remNetScript = Join-Path $remNetRoot "install-sp.ps1"
            if (Test-Path -LiteralPath $remNetScript -ErrorAction SilentlyContinue) {
                $remCatalogModule = Join-Path $remNetRoot "scripts\modules\SPInstaller.Catalog.ps1"
                if (Test-Path -LiteralPath $remCatalogModule -ErrorAction SilentlyContinue) {
                    try { . $remCatalogModule } catch { $null = $_ }
                }
                $netVerObj = Get-SPInstallerVersionInfo -RootPath $remNetRoot
                $locVerObj = Get-SPInstallerVersionInfo -RootPath $CanonicalLocalRoot
                if (($netVerObj.Version -ne $locVerObj.Version) -or ($netVerObj.BuildSignature -ne $locVerObj.BuildSignature)) {
                    Write-Host "==========================================================================" -ForegroundColor Yellow
                    Write-EarlyConsole -Key "ConsoleSyncNewVersionFmt" -Default "[SP-INSTALLER] New version found on network share ({0}): Local v{1} [{2}] -> Remote v{3} [{4}]" -FormatArgs @($remNetRoot, $locVerObj.Version, $locVerObj.BuildSignature, $netVerObj.Version, $netVerObj.BuildSignature) -Color Yellow
                    $hasInProgressState = (Test-Path -LiteralPath (Join-Path $CanonicalLocalRoot "config\state\progress.json") -ErrorAction SilentlyContinue)
                    $isMajorVerChange = ($netVerObj.Version -ne $locVerObj.Version)
                    $shouldCleanOnUpdate = ($isMajorVerChange -and (-not $AutoStart) -and (-not $hasInProgressState))
                    Write-EarlyConsole -Key "ConsoleSyncUpdatingFmt" -Default "  Updating local files in {0} (CleanState={1})..." -FormatArgs @($CanonicalLocalRoot, $shouldCleanOnUpdate) -Color Cyan
                    Write-Host "==========================================================================" -ForegroundColor Yellow
                    $syncRes = Sync-SPInstallerLocalCopy -SourceRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll -CleanOnUpdate:$shouldCleanOnUpdate
                    if ($syncRes -and $syncRes.Success) {
                        Save-SPNetworkSourceInfo -NetworkRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -Version $syncRes.Version -BuildSignature $syncRes.BuildSignature
                        $NetworkSource = $remNetRoot
                        $SkipUpdateCheck = $true
                        if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
                            Write-EarlyConsole -Key "ConsoleRelaunchUpdated" -Default "[SP-INSTALLER] Re-launching updated local installer in a clean session..." -Color Green
                            Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $remNetRoot -SkipUpdate
                        }
                    } else {
                        Write-Warning "[SP-INSTALLER] Update sync from '$remNetRoot' reported errors; continuing with local copy."
                    }
                } else {
                    if (-not [string]::IsNullOrEmpty(([string]($NetworkSource)).Trim())) {
                        Save-SPNetworkSourceInfo -NetworkRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -Version $locVerObj.Version -BuildSignature $locVerObj.BuildSignature
                    }
                    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $CanonicalLocalRoot
                }
            }
        }
    }
}

# ==============================================================================
# 2. ADMINISTRATOR PRIVILEGES CHECK AND ELEVATION
# ==============================================================================
if (-not $isElevatedAdmin) {
    $checkGlobalMutex = {
        if (Get-Command Test-SPGlobalInstallerMutexOwned -ErrorAction SilentlyContinue) {
            return (Test-SPGlobalInstallerMutexOwned)
        }
        $openedMtx = $null
        try {
            $openedMtx = [System.Threading.Mutex]::OpenExisting("Global\SP_Install_SharePoint2013_Unified")
            if ($null -ne $openedMtx) { try { $openedMtx.Dispose() } catch { $null = $_ } }
            return $true
        } catch [System.UnauthorizedAccessException] {
            return $true
        } catch {
            return $false
        }
    }

    if ($AutoStart -and (& $checkGlobalMutex)) {
        exit 0
    }

    $elevMutexCreated = $false
    $elevMutex = $null
    $elevSidSuffix = try { if ($currentIdentity -and $currentIdentity.User) { "_" + $currentIdentity.User.Value } else { "" } } catch { "" }
    try {
        $elevMutex = New-Object System.Threading.Mutex($true, "Local\SP_Install_SharePoint2013_Elevating$elevSidSuffix", [ref]$elevMutexCreated)
        if (-not $elevMutexCreated) {
            try { $elevMutex.Dispose() } catch { $null = $_ }
            exit 0
        }
    } catch {
        if ($elevMutex) { try { $elevMutex.Dispose() } catch { $null = $_ } }
        $elevMutex = $null
    }

    $callingUser = if ($OriginalUser) { $OriginalUser } else { try { $currentIdentity.Name } catch { "$env:USERDOMAIN\$env:USERNAME" } }
    if (-not [string]::IsNullOrEmpty(([string]($env:TEMP)).Trim())) {
        try {
            [System.IO.File]::WriteAllText((Join-Path $env:TEMP "sp_original_user.txt"), $callingUser, [System.Text.Encoding]::UTF8)
        } catch { $null = $_ }
    }
    try {
        $localStateDir = Join-Path $CanonicalLocalRoot "config\state"
        if (-not (Test-Path -LiteralPath $localStateDir -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $localStateDir -Force -ErrorAction SilentlyContinue | Out-Null
        }
        [System.IO.File]::WriteAllText((Join-Path $localStateDir "original_user.txt"), $callingUser, [System.Text.Encoding]::UTF8)
    } catch { $null = $_ }

    $isCallerInLocalAdmins = $false
    try {
        if ($null -ne ($currentIdentity.Groups | Where-Object { $_.Value -eq "S-1-5-32-544" })) {
            $isCallerInLocalAdmins = $true
        }
    } catch { $null = $_ }
    if (-not $isCallerInLocalAdmins -and $callingUser -and (Get-Command Test-SPUserIsLocalAdmin -ErrorAction SilentlyContinue)) {
        $isCallerInLocalAdmins = Test-SPUserIsLocalAdmin -Account $callingUser
    }

    if ($AutoStart -and $isCallerInLocalAdmins) {
        try {
            $pSch = Start-Process -FilePath "schtasks.exe" -ArgumentList "/Run /TN `"SP2013_AutoResumeTask`"" -WindowStyle Hidden -Wait -PassThru -ErrorAction SilentlyContinue
            if ($pSch -and $pSch.ExitCode -eq 0) {
                for ($w = 0; $w -lt 16; $w++) {
                    Start-Sleep -Milliseconds 250
                    if (& $checkGlobalMutex) {
                        if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
                        exit 0
                    }
                }
            }
        } catch { $null = $_ }
    }

    $scriptToRun = if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
        $CanonicalLocalScript
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        Join-Path $InitScriptDir "install-sp.ps1"
    }

    if ($AutoStart) {
        for ($eWait = 0; $eWait -lt 30; $eWait++) {
            if (Get-Process -Name "explorer" -ErrorAction SilentlyContinue) { break }
            Start-Sleep -Milliseconds 500
        }
        Start-Sleep -Seconds 2
        if (& $checkGlobalMutex) {
            if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
            exit 0
        }
        Write-Host "==========================================================================" -ForegroundColor Cyan
        Write-EarlyConsole -Key "ConsoleAutoResumeNonAdminFmt" -Default "[SP-INSTALLER] Automatic installer resumption after logon. Account '{0}' is not in local Administrators - enter Administrator credentials in the UAC prompt..." -FormatArgs @($callingUser) -Color Yellow
        Write-Host "==========================================================================" -ForegroundColor Cyan
    }

    $quoteWinArg = {
        param([string]$Val)
        if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) {
            return (ConvertTo-SPWindowsArgument -Value $Val)
        }
        $esc = [regex]::Replace([string]$Val, '(\\*)"', '$1$1\"')
        $esc = [regex]::Replace($esc, '(\\+)$', '$1$1')
        return "`"$esc`""
    }
    $launchTokens = New-Object System.Collections.Generic.List[string]
    $launchTokens.Add("-NoProfile")
    $launchTokens.Add("-ExecutionPolicy")
    $launchTokens.Add("Bypass")
    $launchTokens.Add("-File")
    $launchTokens.Add((& $quoteWinArg $scriptToRun))
    if (-not [string]::IsNullOrEmpty(([string]($callingUser)).Trim())) {
        $launchTokens.Add("-OriginalUser")
        $launchTokens.Add((& $quoteWinArg $callingUser))
    }
    if (-not [string]::IsNullOrEmpty(([string]($Phase)).Trim())) {
        $launchTokens.Add("-Phase")
        $launchTokens.Add((& $quoteWinArg $Phase))
    }
    if ($AutoStart) { $launchTokens.Add("-AutoStart") }
    if ($Force) { $launchTokens.Add("-Force") }
    if ($SkipNetBootstrap) { $launchTokens.Add("-SkipNetBootstrap") }
    if (-not [string]::IsNullOrEmpty(([string]($NetworkSource)).Trim())) {
        $launchTokens.Add("-NetworkSource")
        $launchTokens.Add((& $quoteWinArg $NetworkSource))
    }
    if ($SkipUpdateCheck) { $launchTokens.Add("-SkipUpdateCheck") }
    if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) {
        $launchTokens.Add("-Language")
        $launchTokens.Add((& $quoteWinArg $Language))
    }
    if ($AcceptBinaryCompatPatch) { $launchTokens.Add("-AcceptBinaryCompatPatch") }
    $psLaunchArgs = ($launchTokens.ToArray() -join " ")

    if (-not (Get-Command Invoke-SPElevatedRelaunchWithFallback -ErrorAction SilentlyContinue)) {
        $localCoreFallback = Join-Path $CanonicalLocalRoot "scripts\modules\SPInstaller.Core.ps1"
        if (Test-Path -LiteralPath $localCoreFallback -ErrorAction SilentlyContinue) {
            try { . $localCoreFallback } catch { $null = $_ }
        }
    }

    Set-Location "$env:windir\System32"
    if (Get-Command Invoke-SPElevatedRelaunchWithFallback -ErrorAction SilentlyContinue) {
        $elevatedStarted = Invoke-SPElevatedRelaunchWithFallback -PsLaunchArgs $psLaunchArgs -WorkingDirectory "$env:windir\System32" -WaitReadyCheck $checkGlobalMutex
        if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
        exit $(if ($elevatedStarted) { 0 } else { 1 })
    }

    $nativePsFallback = if (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "powershell.exe" }
    while ($true) {
        try {
            Start-Process -FilePath $nativePsFallback -WorkingDirectory "$env:windir\System32" -ArgumentList $psLaunchArgs -Verb RunAs -ErrorAction Stop
            for ($w = 0; $w -lt 16; $w++) {
                Start-Sleep -Milliseconds 250
                if (& $checkGlobalMutex) { break }
            }
            if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
            exit 0
        }
        catch {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $topOwner = New-Object System.Windows.Forms.Form -Property @{ TopMost = $true; ShowInTaskbar = $false }
            try {
                $dlgRes = [System.Windows.Forms.MessageBox]::Show(
                    $topOwner,
                    "SharePoint Installer requires Administrator privileges.`nClick 'Retry' and enter the Administrator password in the UAC prompt.`n`nDetails: $($_.Exception.Message)",
                    "Administrator Privileges Required",
                    [System.Windows.Forms.MessageBoxButtons]::RetryCancel,
                    [System.Windows.Forms.MessageBoxIcon]::Warning
                )
            } finally {
                try { $topOwner.Dispose() } catch { $null = $_ }
            }
            if ($dlgRes -ne [System.Windows.Forms.DialogResult]::Retry) {
                if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
                exit 1
            }
        }
    }
}

$ErrorActionPreference = "Stop"

trap {
    $fatalErr = $_
    $fatalMsg = if ($fatalErr -and $fatalErr.Exception) { [string]$fatalErr.Exception.Message } else { [string]$fatalErr }
    $fatalLine = if ($fatalErr -and $fatalErr.InvocationInfo) { [string]$fatalErr.InvocationInfo.PositionMessage } else { "" }
    $tsFatal = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $fullDiag = "[$tsFatal] [FATAL] Unhandled error in install-sp.ps1: $fatalMsg`r`n$fatalLine`r`n"
    try {
        $fallbackFatalLog = Join-Path $(if ($env:TEMP) { $env:TEMP } else { [System.IO.Path]::GetTempPath() }) "sp-installer-fatal.log"
        Add-Content -Path $fallbackFatalLog -Value $fullDiag -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch { $null = $_ }
    try {
        Write-Host ""
        Write-Host "==========================================================================" -ForegroundColor Red
        Write-Host "[SP-INSTALLER] FATAL ERROR: $fatalMsg" -ForegroundColor Red
        if ($fatalLine) { Write-Host $fatalLine -ForegroundColor Yellow }
        Write-Host "==========================================================================" -ForegroundColor Red
    } catch { $null = $_ }
    if ((-not $AutoStart) -and [Environment]::UserInteractive) {
        try {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $logHint = Join-Path $(if ($env:TEMP) { $env:TEMP } else { [System.IO.Path]::GetTempPath() }) "sp-installer-fatal.log"
            [System.Windows.Forms.MessageBox]::Show("SharePoint Installer launcher failed:`n`n$fatalMsg`n`nLog: $logHint", "SharePoint Installer - Startup Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        } catch { $null = $_ }
    }
    exit 1
}

# ==============================================================================
# 3. LOCAL ENVIRONMENT INITIALIZATION & NETWORK SHARE TRUST
# ==============================================================================
$ScriptDir = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($PSCommandPath) {
    Split-Path -Parent $PSCommandPath
} elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Path) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
} else {
    (Get-Location).Path
}
if ($ScriptDir -match '^[^\\/:]+::(.*)$') {
    $ScriptDir = $matches[1]
}
$ScriptDir = $ScriptDir.TrimEnd('\')
Set-Location -LiteralPath $ScriptDir
$ProjectRoot = $ScriptDir
$ConfigDir = Join-Path $ScriptDir "config"
$StateDir = Join-Path $ConfigDir "state"
$ToolsDir = Join-Path $ScriptDir "scripts"

if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
    New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
}

$coreModuleFile = Join-Path $ToolsDir "modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $coreModuleFile) {
    . $coreModuleFile
}
$catalogModuleFileEarly = Join-Path $ToolsDir "modules\SPInstaller.Catalog.ps1"
if ($PSVersionTable.PSVersion.Major -ge 3 -and (Test-Path -LiteralPath $catalogModuleFileEarly)) {
    . $catalogModuleFileEarly
}

if (Get-Command Initialize-SPLocalization -ErrorAction SilentlyContinue) {
    $null = Initialize-SPLocalization -Language $Language -StateDir $StateDir -LanguagesDir (Join-Path $ConfigDir "languages") -PersistExplicit:(-not [string]::IsNullOrEmpty(([string]($Language)).Trim()))
}

$script:NetworkSourceRoot = ""
if (-not [string]::IsNullOrEmpty(([string]($NetworkSource)).Trim())) {
    $script:NetworkSourceRoot = if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        Resolve-SPCanonicalNetworkPath -PathToResolve $NetworkSource
    } else {
        $NetworkSource.TrimEnd('\')
    }
    if (Get-Command Save-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
        $locVerQuick = Get-SPInstallerVersionInfo -RootPath $ScriptDir
        Save-SPNetworkSourceInfo -NetworkRoot $script:NetworkSourceRoot -LocalWorkRoot $ScriptDir -Version $locVerQuick.Version -BuildSignature $locVerQuick.BuildSignature
    } else {
        try {
            $escapedNet2 = ([string]$script:NetworkSourceRoot).Replace('\', '\\').Replace('"', '\"')
            $utcNow2 = [DateTime]::UtcNow.ToString("o")
            $ps2Json2 = "{`r`n  `"NetworkRoot`": `"$escapedNet2`",`r`n  `"Version`": `"2.9.0`",`r`n  `"BuildSignature`": `"ps2-bootstrap`",`r`n  `"LastSyncedUtc`": `"$utcNow2`"`r`n}"
            [System.IO.File]::WriteAllText((Join-Path $StateDir "network_source.json"), $ps2Json2, [System.Text.Encoding]::UTF8)
        } catch { $null = $_ }
    }
} elseif (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
    $savedNetInfo = Get-SPNetworkSourceInfo -LocalWorkRoot $ScriptDir
    if ($savedNetInfo -and $savedNetInfo.NetworkRoot) {
        $script:NetworkSourceRoot = $savedNetInfo.NetworkRoot
    }
} elseif (Test-Path -LiteralPath (Join-Path $StateDir "network_source.json") -ErrorAction SilentlyContinue) {
    try {
        $rawSavedNet = [System.IO.File]::ReadAllText((Join-Path $StateDir "network_source.json"), [System.Text.Encoding]::UTF8)
        if (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue) {
            $objSavedNet = ConvertFrom-Json -InputObject $rawSavedNet
            if ($objSavedNet -and $objSavedNet.PSObject.Properties['NetworkRoot'] -and $objSavedNet.NetworkRoot) {
                $script:NetworkSourceRoot = ([string]$objSavedNet.NetworkRoot).Trim()
            }
        } elseif ($rawSavedNet -match '"NetworkRoot"\s*:\s*"([^"]+)"') {
            $script:NetworkSourceRoot = $matches[1].Replace('\\', '\').Trim()
        }
    } catch { $null = $_ }
}

if (($ScriptDir -ieq $CanonicalLocalRoot) -and (Get-Command Set-SPInstallRootSafeAcl -ErrorAction SilentlyContinue)) {
    Set-SPInstallRootSafeAcl -InstallRoot $ScriptDir
}

if (-not [string]::IsNullOrEmpty(([string]($script:NetworkSourceRoot)).Trim())) {
    Initialize-SPNetworkShareTrust -SourcePath $script:NetworkSourceRoot -IncludeMachineScope
}
Initialize-SPNetworkShareTrust -SourcePath $ScriptDir -IncludeMachineScope

if (Get-Command Move-SPLegacyDesktopWorkRoots -ErrorAction SilentlyContinue) {
    Move-SPLegacyDesktopWorkRoots -TargetWorkRoot $ScriptDir
}
if (Get-Command Ensure-SPInstallerPublicShortcuts -ErrorAction SilentlyContinue) {
    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $ScriptDir
}

$DlDir = if (-not [string]::IsNullOrEmpty(([string]($script:NetworkSourceRoot)).Trim()) -and (Test-Path -LiteralPath $script:NetworkSourceRoot -ErrorAction SilentlyContinue)) {
    Join-Path $script:NetworkSourceRoot "DL"
} else {
    Join-Path $ScriptDir "DL"
}

# ==============================================================================
# 4. CLI PRE-FLIGHT CHECK & BOOTSTRAP (.NET FRAMEWORK 4.8 + WMF 5.1 FOR WS2012R2)
# ==============================================================================
$osBuild = 9600
$osCaption = "Windows Server"
try {
    $osReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -ErrorAction SilentlyContinue
    if ($osReg) {
        if ($osReg.CurrentBuildNumber) { $osBuild = [int]$osReg.CurrentBuildNumber }
        elseif ($osReg.CurrentBuild) { $osBuild = [int]$osReg.CurrentBuild }
        if ($osReg.ProductName) { $osCaption = [string]$osReg.ProductName }
    }
} catch { $null = $_ }
$isWS2012R2 = ($osBuild -eq 9600)
$needsWmf51 = ($osBuild -eq 9600 -or $osBuild -eq 7601)

$detectedUser = if (Get-Command Resolve-SPOriginalInteractiveUser -ErrorAction SilentlyContinue) {
    Resolve-SPOriginalInteractiveUser -ExplicitUser $OriginalUser -StateDir $StateDir -Persist
} elseif (-not [string]::IsNullOrEmpty(([string]($OriginalUser)).Trim()) -and $OriginalUser -notlike "-*") {
    $OriginalUser.Trim()
} else {
    $currentIdentity.Name
}

$regNet48 = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
$net48Release = if ($regNet48 -and $regNet48.PSObject.Properties['Release']) { [int]$regNet48.Release } else { 0 }
$isNet48Installed = ($net48Release -ge 528040)
$psVer = $PSVersionTable.PSVersion
$isWmf51Installed = (-not $needsWmf51) -or ($psVer.Major -gt 5) -or ($psVer.Major -eq 5 -and $psVer.Minor -ge 1)

if (-not ($isNet48Installed -and $isWmf51Installed) -and (-not $SkipNetBootstrap)) {
    Write-Host "==========================================================================" -ForegroundColor Yellow
    Write-EarlyConsole -Key "ConsolePreflightBootstrapFmt" -Default "[SP-INSTALLER] Pre-flight CLI bootstrap required for {0} (Build {1}) - .NET Release: {2}, PowerShell: {3}" -FormatArgs @($osCaption, $osBuild, $net48Release, $psVer) -Color Yellow
    Write-Host "  Starting scripts\Bootstrap-NetFramework48.ps1..." -ForegroundColor Cyan
    Write-Host "==========================================================================" -ForegroundColor Yellow

    $bootstrapScript = Join-Path $ToolsDir "Bootstrap-NetFramework48.ps1"
    if (-not (Test-Path -LiteralPath $bootstrapScript)) {
        throw ".NET / WMF 5.1 bootstrap script not found: $bootstrapScript"
    }

    $callerScriptPath = if (Test-Path -LiteralPath $CanonicalLocalScript) { $CanonicalLocalScript } elseif ($PSCommandPath) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
    $bootstrapArgs = @{
        ProjectRoot    = $ProjectRoot
        DlDir          = $DlDir
        ConfigDir      = $ConfigDir
        StateDir       = $StateDir
        CallerScript   = $callerScriptPath
        OriginalUser   = $detectedUser
        CalledFromMain = $true
    }
    if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) {
        $bootstrapArgs['Language'] = $Language
    }
    & $bootstrapScript @bootstrapArgs
    $bootstrapExitCode = $LASTEXITCODE

    $regNet48After = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
    $net48ReleaseAfter = if ($regNet48After -and $regNet48After.PSObject.Properties['Release']) { [int]$regNet48After.Release } else { 0 }
    if ($bootstrapExitCode -eq 3010 -or $net48ReleaseAfter -lt 528040 -or (-not $isWmf51Installed)) {
        Write-EarlyConsole -Key "ConsoleBootstrapRebootWaitFmt" -Default "[SP-INSTALLER] .NET Framework 4.8 / WMF 5.1 bootstrap requires a system restart (Exit Code: {0}). Exiting until reboot completes..." -FormatArgs @($bootstrapExitCode) -Color Yellow
        exit 0
    }
}

# Disable one-time Windows AutoAdminLogon immediately after system startup/restart
if (Get-Command Disable-SPBootstrapAutoLogonOnce -ErrorAction SilentlyContinue) {
    if (Disable-SPBootstrapAutoLogonOnce -StateDir $StateDir -Account $detectedUser) {
        Write-EarlyConsole -Key "ConsoleAutoLogonCleared" -Default "[SP-INSTALLER] One-time automatic Windows sign-in (AutoAdminLogon) disabled after prerequisites restart." -Color Green
    }
}
if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
    if (Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -OnlyIfArmedByInstaller) {
        Write-EarlyConsole -Key "ConsoleAutoLogonCleared" -Default "[SP-INSTALLER] One-time automatic Windows sign-in (AutoAdminLogon) disabled after restart." -Color Green
    }
}

# ==============================================================================
# 5. LAUNCH EXTRACTED GUI & ORCHESTRATOR STAGE IN scripts\Start-SPInstallerGUI.ps1
# ==============================================================================
$guiStageScript = Join-Path $ToolsDir "Start-SPInstallerGUI.ps1"
if (-not (Test-Path -LiteralPath $guiStageScript)) {
    throw "Missing GUI stage script: $guiStageScript"
}

$guiStageArgs = @{
    SkipNetBootstrap = $true
    SkipUpdateCheck  = $true
}
if (-not [string]::IsNullOrEmpty(([string]($detectedUser)).Trim())) { $guiStageArgs['OriginalUser'] = $detectedUser }
if ($AutoStart) { $guiStageArgs['AutoStart'] = $true }
if (-not [string]::IsNullOrEmpty(([string]($Phase)).Trim())) { $guiStageArgs['Phase'] = $Phase }
if ($Force) { $guiStageArgs['Force'] = $true }
if (-not [string]::IsNullOrEmpty(([string]($script:NetworkSourceRoot)).Trim())) { $guiStageArgs['NetworkSource'] = $script:NetworkSourceRoot }
if (-not [string]::IsNullOrEmpty(([string]($Language)).Trim())) { $guiStageArgs['Language'] = $Language }
if ($AcceptBinaryCompatPatch) { $guiStageArgs['AcceptBinaryCompatPatch'] = $true }

& $guiStageScript @guiStageArgs
exit $LASTEXITCODE
