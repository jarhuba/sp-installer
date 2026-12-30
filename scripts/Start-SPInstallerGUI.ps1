<#
.SYNOPSIS
Unified Graphical and Automated Installer for Microsoft SharePoint Foundation 2013.

.DESCRIPTION
Orchestrates the end-to-end deployment lifecycle of SharePoint Foundation 2013 on Windows Server 2012 R2, 2016, and 2019:
  1. Component Downloads & SxS Media Ingestion (ISO/DVD/CAB into DL\sxs\<OS>\<Build>_<Lang>).
  2. Installer Extraction & Slipstreaming (SharePointUnpacked, InstallersUnpacked).
  3. Operating System Servicing (.NET Framework 3.5, OS Cumulative Updates, .NET Framework 4.8, WMF 5.1).
  4. Windows Server Roles & Features (IIS, WAS, WCF, Windows Identity Foundation).
  5. Interactive Architecture Mode & Farm Configuration (Complete, Stand-alone, Single Server Farm).
  6. SharePoint 2013 Prerequisites & AppFabric 1.1 Cumulative Updates.
  7. SQL Server 2016 Express / Remote SQL Client Alias (cliconfg) & Server Optimization.
  8. SharePoint Foundation 2013 Core, Language Packs & Proofing Tools (KB2920730).
  9. SharePoint Service Pack 1 Mark 2 (KB2880551 / KB2880555) & Cumulative Update (KB5002379).
  10. Farm Configuration Wizard (PSConfig / psconfigui.exe) & Database Schema Upgrade.

.PARAMETER OriginalUser
Specifies the original interactive Windows account that launched the installer prior to UAC elevation.

.PARAMETER AutoStart
Indicates that the installer was launched automatically after a reboot or relogon (via RunOnce or Scheduled Task).

.PARAMETER Phase
Executes a specific standalone deployment phase (e.g., DownloadOnly, ExtractOnly, PrerequisitesOnly, SqlOnly, PSConfigOnly) or opens a specific GUI tab (1..5).

.PARAMETER Force
Forces re-execution of steps even if marked as completed.

.PARAMETER SkipNetBootstrap
Skips the pre-flight .NET Framework 4.8 CLI bootstrap check.

.EXAMPLE
.\scripts\Start-SPInstallerGUI.ps1
Launches the unified 4-tab Windows Forms installer GUI.

.EXAMPLE
.\scripts\Start-SPInstallerGUI.ps1 -AutoStart
Resumes the active installation pipeline automatically after a system restart.

.NOTES
File Name  : Start-SPInstallerGUI.ps1
Requires   : Windows PowerShell 5.1, Administrator privileges
State File : config\state\progress.json
Log File   : logs\install.log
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
$currentIdentity = [Security.Principal.WindowsIdentity]::GetCurrent()
$currentPrincipal = [Security.Principal.WindowsPrincipal]$currentIdentity
$isElevatedAdmin = $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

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
if ($InitScriptDir -match '(?i)\\(scripts|tools)$') {
    $InitScriptDir = (Split-Path -Parent $InitScriptDir).TrimEnd('\')
}

$initCoreModuleGui = Join-Path $InitScriptDir "scripts\modules\SPInstaller.Core.ps1"
if (Test-Path -LiteralPath $initCoreModuleGui -ErrorAction SilentlyContinue) {
    . $initCoreModuleGui
}
if (Get-Command Disable-SPConsoleQuickEdit -ErrorAction SilentlyContinue) {
    Disable-SPConsoleQuickEdit
}
if (Get-Command Set-SPConsoleWindowLayout -ErrorAction SilentlyContinue) {
    Set-SPConsoleWindowLayout
}

function Resolve-EarlyCanonicalNetworkPath {
    param([string]$PathToResolve)
    if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        return (Resolve-SPCanonicalNetworkPath -PathToResolve $PathToResolve)
    }
    if ([string]::IsNullOrWhiteSpace($PathToResolve)) { return "" }
    return $PathToResolve.Trim().TrimEnd('\')
}

function Test-EarlyIsNetworkPath {
    param([string]$PathToCheck)
    if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) {
        return (Test-SPIsNetworkPath -PathToCheck $PathToCheck)
    }
    return ($PathToCheck -like "\\*")
}

$CanonicalLocalRoot = if (-not [string]::IsNullOrWhiteSpace($env:SP_INSTALL_DIR) -and $env:SP_INSTALL_DIR -match '^[A-Za-z]:\\' -and $env:SP_INSTALL_DIR -notmatch '(?i)\\Desktop(\\|$)') {
    $env:SP_INSTALL_DIR.TrimEnd('\')
} else {
    Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install"
}
$CanonicalLocalScript = Join-Path $CanonicalLocalRoot "scripts\Start-SPInstallerGUI.ps1"
$isRunningFromNetworkNow = Test-EarlyIsNetworkPath -PathToCheck $InitScriptDir
$isRunningFromLegacyDesktop = ($InitScriptDir -match '(?i)\\Desktop\\sp-install$')

# Invoke-LocalInstallerRelaunch is provided by scripts/modules/SPInstaller.Core.ps1

if ($isRunningFromNetworkNow -or $isRunningFromLegacyDesktop) {
    $resolvedSourceNet = if ($isRunningFromNetworkNow) {
        Resolve-EarlyCanonicalNetworkPath -PathToResolve $InitScriptDir
    } else {
        $NetworkSource
    }

    if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
        Write-Host "==========================================================================" -ForegroundColor Cyan
        Write-Host "[SP-INSTALLER] Local version detected on this computer:" -ForegroundColor Cyan
        Write-Host "  Local  : $CanonicalLocalScript" -ForegroundColor Green
        Write-Host "  Share  : $resolvedSourceNet" -ForegroundColor Gray
        Write-Host "  Launching local installer (it will verify version & self-update if needed)..." -ForegroundColor Cyan
        Write-Host "==========================================================================" -ForegroundColor Cyan
        $NetworkSource = $resolvedSourceNet
        $SkipUpdateCheck = $false
        if ($isElevatedAdmin) {
            Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $resolvedSourceNet
        }
    } else {
        $initCatalogModule = Join-Path $InitScriptDir "scripts\modules\SPInstaller.Catalog.ps1"
        if (Test-Path -LiteralPath $initCatalogModule -ErrorAction SilentlyContinue) {
            try { . $initCatalogModule } catch { $null = $_ }
        }
        Write-Host "==========================================================================" -ForegroundColor Cyan
        Write-Host "[SP-INSTALLER] First-time setup: copying installer files to local workspace:" -ForegroundColor Cyan
        Write-Host "  Source : $InitScriptDir" -ForegroundColor Gray
        Write-Host "  Target : $CanonicalLocalRoot (excluding DL)" -ForegroundColor Green
        Write-Host "==========================================================================" -ForegroundColor Cyan

        $canFirstCopyGui = $isElevatedAdmin -or (-not (Test-Path -LiteralPath $CanonicalLocalRoot -ErrorAction SilentlyContinue))
        if ($canFirstCopyGui -and (Get-Command Sync-SPInstallerLocalCopy -ErrorAction SilentlyContinue)) {
            $syncRes = Sync-SPInstallerLocalCopy -SourceRoot $InitScriptDir -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll
            if ($syncRes -and $syncRes.Success -and $isRunningFromNetworkNow -and $resolvedSourceNet) {
                Save-SPNetworkSourceInfo -NetworkRoot $resolvedSourceNet -LocalWorkRoot $CanonicalLocalRoot -Version $syncRes.Version -BuildSignature $syncRes.BuildSignature
            }
        } else {
            $NetworkSource = $resolvedSourceNet
        }

        if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
            $NetworkSource = $resolvedSourceNet
            $SkipUpdateCheck = $true
            if ($isElevatedAdmin) {
                Write-Host "[SP-INSTALLER] Launching installer from local copy: $CanonicalLocalScript" -ForegroundColor Green
                Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $resolvedSourceNet -SkipUpdate
            }
        }
    }
}
elseif ($isElevatedAdmin -and (-not $SkipUpdateCheck)) {
    $localCatalogModule = Join-Path $CanonicalLocalRoot "scripts\modules\SPInstaller.Catalog.ps1"
    if (Test-Path -LiteralPath $localCatalogModule -ErrorAction SilentlyContinue) {
        try { . $localCatalogModule } catch { $null = $_ }
    }
    if (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
        $netSrcInfo = Get-SPNetworkSourceInfo -LocalWorkRoot $CanonicalLocalRoot
        $remNetRoot = if (-not [string]::IsNullOrWhiteSpace($NetworkSource)) {
            Resolve-SPCanonicalNetworkPath -PathToResolve $NetworkSource
        } elseif ($netSrcInfo -and $netSrcInfo.NetworkRoot) {
            $netSrcInfo.NetworkRoot
        } else {
            ""
        }
        if (-not [string]::IsNullOrWhiteSpace($remNetRoot)) {
            $remNetScript = Join-Path $remNetRoot "install-sp.ps1"
            if (Test-Path -LiteralPath $remNetScript -ErrorAction SilentlyContinue) {
                $remCatalogModule = Join-Path $remNetRoot "scripts\modules\SPInstaller.Catalog.ps1"
                if (Test-Path -LiteralPath $remCatalogModule -ErrorAction SilentlyContinue) {
                    try { . $remCatalogModule } catch { $null = $_ }
                }
                $netVerObj = Get-SPInstallerVersionInfo -RootPath $remNetRoot
                $locVerObj = Get-SPInstallerVersionInfo -RootPath $CanonicalLocalRoot
                if (($netVerObj.Version -ne $locVerObj.Version) -or ($netVerObj.BuildSignature -ne $locVerObj.BuildSignature)) {
                    $isMajorVerChange = ($netVerObj.Version -ne $locVerObj.Version)
                    Write-Host "==========================================================================" -ForegroundColor Yellow
                    Write-Host "[SP-INSTALLER] New version found on network share ($remNetRoot):" -ForegroundColor Yellow
                    Write-Host "  Local  : v$($locVerObj.Version) [$($locVerObj.BuildSignature)]" -ForegroundColor Gray
                    Write-Host "  Remote : v$($netVerObj.Version) [$($netVerObj.BuildSignature)]" -ForegroundColor Green
                    Write-Host "  Updating all local files in $CanonicalLocalRoot..." -ForegroundColor Cyan
                    Write-Host "==========================================================================" -ForegroundColor Yellow
                    $syncRes = if ($isMajorVerChange -and -not $AutoStart) {
                        Sync-SPInstallerLocalCopy -SourceRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll -CleanOnUpdate
                    } else {
                        Sync-SPInstallerLocalCopy -SourceRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -ForceCopyAll
                    }
                    if ($syncRes -and $syncRes.Success) {
                        $NetworkSource = $remNetRoot
                        $SkipUpdateCheck = $true
                        if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
                            Write-Host "[SP-INSTALLER] Re-launching updated local installer in a clean session..." -ForegroundColor Green
                            Invoke-LocalInstallerRelaunch -TargetScriptPath $CanonicalLocalScript -NetSourcePath $remNetRoot -SkipUpdate
                        }
                    } else {
                        Write-Warning "[SP-INSTALLER] Update sync from '$remNetRoot' reported errors; continuing with local copy."
                    }
                } else {
                    if (-not [string]::IsNullOrWhiteSpace($NetworkSource)) {
                        Save-SPNetworkSourceInfo -NetworkRoot $remNetRoot -LocalWorkRoot $CanonicalLocalRoot -Version $locVerObj.Version -BuildSignature $locVerObj.BuildSignature
                    }
                    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $CanonicalLocalRoot
                }
            }
        }
    }
}

# ==============================================================================
# 1. ADMINISTRATOR PRIVILEGES CHECK AND ELEVATION
# ==============================================================================
if (-not $isElevatedAdmin) {
    $checkGlobalMutexGui = {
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

    if ($AutoStart -and (& $checkGlobalMutexGui)) {
        exit 0
    }

    # Prevent multiple concurrent autostart triggers in the same user session from opening duplicate UAC prompts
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
    if (-not [string]::IsNullOrWhiteSpace($env:TEMP)) {
        try {
            [System.IO.File]::WriteAllText((Join-Path $env:TEMP "sp_original_user.txt"), $callingUser, [System.Text.Encoding]::UTF8)
        } catch { $null = $_ }
    }
    try {
        $localStateDir = Join-Path $CanonicalLocalRoot "config\state"
        if (-not (Test-Path -LiteralPath $localStateDir -ErrorAction SilentlyContinue)) { New-Item -ItemType Directory -Path $localStateDir -Force -ErrorAction SilentlyContinue | Out-Null }
        [System.IO.File]::WriteAllText((Join-Path $localStateDir "original_user.txt"), $callingUser, [System.Text.Encoding]::UTF8)
    } catch { $null = $_ }

    # Check if the current user is actually a member of local Administrators (S-1-5-32-544)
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
                    if (& $checkGlobalMutexGui) {
                        if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
                        exit 0
                    }
                }
            }
        } catch { $null = $_ }
    }

    # Always elevate the local copy in C:\ProgramData\sp-install\scripts\Start-SPInstallerGUI.ps1
    $scriptToRun = if (Test-Path -LiteralPath $CanonicalLocalScript -ErrorAction SilentlyContinue) {
        $CanonicalLocalScript
    } elseif ($PSCommandPath) {
        $PSCommandPath
    } else {
        Join-Path $InitScriptDir "scripts\Start-SPInstallerGUI.ps1"
    }

    if ($AutoStart) {
        for ($eWait = 0; $eWait -lt 30; $eWait++) {
            if (Get-Process -Name "explorer" -ErrorAction SilentlyContinue) { break }
            Start-Sleep -Milliseconds 500
        }
        Start-Sleep -Seconds 2
        if (& $checkGlobalMutexGui) {
            if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
            exit 0
        }
        Write-Host "==========================================================================" -ForegroundColor Cyan
        Write-Host "[SP-INSTALLER] Automatic installer resumption after logon." -ForegroundColor Cyan
        Write-Host "Account '$callingUser' is not a member of local Administrators." -ForegroundColor Yellow
        Write-Host "Enter the Administrator password in the UAC prompt to continue installation..." -ForegroundColor Yellow
        Write-Host "==========================================================================" -ForegroundColor Cyan
    }

    $quoteWinArgGui = {
        param([string]$Val)
        if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) {
            return (ConvertTo-SPWindowsArgument -Value $Val)
        }
        $esc = [regex]::Replace([string]$Val, '(\\*)"', '$1$1\"')
        $esc = [regex]::Replace($esc, '(\\+)$', '$1$1')
        return "`"$esc`""
    }
    $launchTokensGui = New-Object System.Collections.Generic.List[string]
    $launchTokensGui.Add("-NoProfile")
    $launchTokensGui.Add("-ExecutionPolicy")
    $launchTokensGui.Add("Bypass")
    $launchTokensGui.Add("-File")
    $launchTokensGui.Add((& $quoteWinArgGui $scriptToRun))
    if (-not [string]::IsNullOrWhiteSpace($callingUser)) {
        $launchTokensGui.Add("-OriginalUser")
        $launchTokensGui.Add((& $quoteWinArgGui $callingUser))
    }
    if (-not [string]::IsNullOrWhiteSpace($Phase)) {
        $launchTokensGui.Add("-Phase")
        $launchTokensGui.Add((& $quoteWinArgGui $Phase))
    }
    if ($AutoStart) { $launchTokensGui.Add("-AutoStart") }
    if ($Force) { $launchTokensGui.Add("-Force") }
    if ($SkipNetBootstrap) { $launchTokensGui.Add("-SkipNetBootstrap") }
    if (-not [string]::IsNullOrWhiteSpace($NetworkSource)) {
        $launchTokensGui.Add("-NetworkSource")
        $launchTokensGui.Add((& $quoteWinArgGui $NetworkSource))
    }
    if ($SkipUpdateCheck) { $launchTokensGui.Add("-SkipUpdateCheck") }
    if (-not [string]::IsNullOrWhiteSpace($Language)) {
        $launchTokensGui.Add("-Language")
        $launchTokensGui.Add((& $quoteWinArgGui $Language))
    }
    $psLaunchArgs = ($launchTokensGui.ToArray() -join " ")

    if (-not (Get-Command Invoke-SPElevatedRelaunchWithFallback -ErrorAction SilentlyContinue)) {
        foreach ($coreCand in @(
            (Join-Path $CanonicalLocalRoot "scripts\modules\SPInstaller.Core.ps1"),
            (Join-Path $InitScriptDir "scripts\modules\SPInstaller.Core.ps1"),
            (Join-Path $InitScriptDir "modules\SPInstaller.Core.ps1")
        )) {
            if (Test-Path -LiteralPath $coreCand -ErrorAction SilentlyContinue) {
                try { . $coreCand; break } catch { $null = $_ }
            }
        }
    }

    Set-Location "$env:windir\System32"
    if (Get-Command Invoke-SPElevatedRelaunchWithFallback -ErrorAction SilentlyContinue) {
        $elevatedStarted = Invoke-SPElevatedRelaunchWithFallback -PsLaunchArgs $psLaunchArgs -WorkingDirectory "$env:windir\System32" -WaitReadyCheck $checkGlobalMutexGui
        if ($elevMutex) { try { $elevMutex.ReleaseMutex(); $elevMutex.Dispose() } catch { $null = $_ } }
        exit $(if ($elevatedStarted) { 0 } else { 1 })
    }

    $nativePsGui = if (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "powershell.exe" }
    while ($true) {
        try {
            Start-Process -FilePath $nativePsGui -WorkingDirectory "$env:windir\System32" -ArgumentList $psLaunchArgs -Verb RunAs -ErrorAction Stop
            for ($w = 0; $w -lt 16; $w++) {
                Start-Sleep -Milliseconds 250
                if (& $checkGlobalMutexGui) { break }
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
                    "SharePoint 2013 Installer requires Administrator privileges.`nClick 'Retry' and enter the Administrator password in the UAC prompt.`n`nDetails: $($_.Exception.Message)",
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
    $fatalStack = if ($fatalErr -and $fatalErr.ScriptStackTrace) { [string]$fatalErr.ScriptStackTrace } else { "" }
    $fatalLine = if ($fatalErr -and $fatalErr.InvocationInfo) { [string]$fatalErr.InvocationInfo.PositionMessage } else { "" }
    $tsFatal = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $fullDiag = "[$tsFatal] [FATAL] Unhandled error in Start-SPInstallerGUI.ps1: $fatalMsg`r`n$fatalLine`r`n$fatalStack`r`n"
    try {
        if ($LogFile) {
            Add-Content -Path $LogFile -Value $fullDiag -Encoding UTF8 -ErrorAction SilentlyContinue
        }
    } catch { $null = $_ }
    try {
        $fallbackFatalLog = Join-Path $(if ($env:TEMP) { $env:TEMP } else { [System.IO.Path]::GetTempPath() }) "sp-installer-fatal.log"
        Add-Content -Path $fallbackFatalLog -Value $fullDiag -Encoding UTF8 -ErrorAction SilentlyContinue
    } catch { $null = $_ }
    try {
        Write-Host ""
        Write-Host "==========================================================================" -ForegroundColor Red
        Write-Host "[SP-INSTALLER] FATAL ERROR: $fatalMsg" -ForegroundColor Red
        if ($fatalLine) { Write-Host $fatalLine -ForegroundColor Yellow }
        if ($fatalStack) { Write-Host $fatalStack -ForegroundColor Gray }
        Write-Host "==========================================================================" -ForegroundColor Red
    } catch { $null = $_ }
    if ($script:InstallMutex) {
        try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
        try { $script:InstallMutex.Dispose() } catch { $null = $_ }
        $script:InstallMutex = $null
    }
    if ((-not $AutoStart) -and [Environment]::UserInteractive) {
        try {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $logHint = if ($LogFile) { $LogFile } else { (Join-Path $(if ($env:TEMP) { $env:TEMP } else { [System.IO.Path]::GetTempPath() }) "sp-installer-fatal.log") }
            $boxText = "SharePoint Installer failed to start:`n`n$fatalMsg`n`n$fatalStack`n`nLog: $logHint"
            [System.Windows.Forms.MessageBox]::Show($boxText, "SharePoint Installer - Startup Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        } catch { $null = $_ }
    }
    exit 1
}

# Ensure EnableLinkedConnections is set so elevated token shares SMB sessions with standard token
try {
    $sysPolKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System"
    if (Test-Path -LiteralPath $sysPolKey -ErrorAction SilentlyContinue) {
        New-ItemProperty -Path $sysPolKey -Name "EnableLinkedConnections" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
    }
} catch { $null = $_ }

# ==============================================================================
# 2. ENVIRONMENT AND DIRECTORIES
# ==============================================================================
$ScriptDir = if ($PSScriptRoot) {
    $PSScriptRoot
} elseif ($PSCommandPath) {
    Split-Path -Parent $PSCommandPath
} elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Path) {
    Split-Path -Parent $MyInvocation.MyCommand.Path
} elseif ($MyInvocation -and $MyInvocation.MyCommand -and $MyInvocation.MyCommand.Definition -and (Test-Path -LiteralPath $MyInvocation.MyCommand.Definition -ErrorAction SilentlyContinue)) {
    Split-Path -Parent $MyInvocation.MyCommand.Definition
} else {
    (Get-Location).Path
}
if ($ScriptDir -match '^[^\\/:]+::(.*)$') {
    $ScriptDir = $matches[1]
}
$ScriptDir = $ScriptDir.TrimEnd('\')
if ($ScriptDir -match '(?i)\\(scripts|tools)$') {
    $ScriptDir = (Split-Path -Parent $ScriptDir).TrimEnd('\')
}
Set-Location -LiteralPath $ScriptDir
$ProjectRoot = $ScriptDir

$UnpackedDir = Join-Path $ScriptDir "InstallersUnpacked"
$ConfigDir = Join-Path $ScriptDir "config"
$ToolsDir = Join-Path $ScriptDir "scripts"
$catalogModuleFileEarly = Join-Path $ToolsDir "modules\SPInstaller.Catalog.ps1"
if (Test-Path -LiteralPath $catalogModuleFileEarly) {
    . $catalogModuleFileEarly
}

function Test-IsNetworkPath {
    param([string]$PathToCheck)
    if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) {
        return (Test-SPIsNetworkPath -PathToCheck $PathToCheck)
    }
    if ([string]::IsNullOrWhiteSpace($PathToCheck)) { return $false }
    if ($PathToCheck -like "\\*" -or $PathToCheck -like "*::\\*") { return $true }
    if ($PathToCheck -match '^([a-zA-Z]):') {
        $drv = $matches[1].ToUpper()
        try {
            $di = New-Object System.IO.DriveInfo($drv)
            if ($di.DriveType -eq [System.IO.DriveType]::Network) { return $true }
        } catch { $null = $_ }
        try {
            if (Test-Path "HKCU:\Network\$drv") { return $true }
        } catch { $null = $_ }
    }
    return $false
}

# Automate suppression of Windows "Open File - Security Warning" for UNC network shares
$env:SEE_MASK_NOZONECHECKS = "1"
function Initialize-NetworkShareTrust {
    param([string]$SourcePath)
    if (Get-Command Initialize-SPNetworkShareTrust -ErrorAction SilentlyContinue) {
        Initialize-SPNetworkShareTrust -SourcePath $SourcePath -IncludeMachineScope
    }
}

# Mutex preventing duplicate installer instances
# 1. Release mutex from the current PowerShell session (if re-launched in the same window)
if ($script:InstallMutex) {
    try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
    try { $script:InstallMutex.Dispose() } catch { $null = $_ }
    $script:InstallMutex = $null
}

if ($Force) {
    $otherProcs = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object {
        $_.ProcessId -ne $PID -and (
            $_.CommandLine -like "*install-sp*" -or
            $_.CommandLine -like "*Start-SPInstallerGUI*" -or
            $_.CommandLine -like "*Install_SharePoint2013*" -or
            $_.CommandLine -like "*SP2013_ElevatedLaunch*" -or
            $_.CommandLine -like "*SP2013_AutoResume*" -or
            $_.CommandLine -like "*Show-SPInstallerGUI*"
        )
    })
    foreach ($p in $otherProcs) {
        Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Milliseconds 300
}

$mutexName = "Global\SP_Install_SharePoint2013_Unified"
$script:InstallMutex = $null
$isSingleInstance = $false

function Request-InstallerMutex {
    if ($script:InstallMutex) {
        try { $script:InstallMutex.Dispose() } catch { $null = $_ }
        $script:InstallMutex = $null
    }
    $created = $false
    try {
        $m = New-Object System.Threading.Mutex($true, $mutexName, [ref]$created)
        if ($created) {
            $script:InstallMutex = $m
            return $true
        }
        try {
            if ($m.WaitOne(0)) {
                $script:InstallMutex = $m
                return $true
            }
        } catch [System.Threading.AbandonedMutexException] {
            $script:InstallMutex = $m
            return $true
        } catch {
            $null = $_
        }
        try { $m.Dispose() } catch { $null = $_ }
        return $false
    }
    catch [System.Threading.AbandonedMutexException] {
        return $true
    }
    catch {
        return $false
    }
}

$isSingleInstance = Request-InstallerMutex

if (-not $isSingleInstance) {
    if ($AutoStart) {
        if ($script:InstallMutex) {
            try { $script:InstallMutex.Dispose() } catch { $null = $_ }
            $script:InstallMutex = $null
        }
        exit 0
    }
    $otherProcs = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object {
        $_.ProcessId -ne $PID -and (
            $_.CommandLine -like "*install-sp*" -or
            $_.CommandLine -like "*Start-SPInstallerGUI*" -or
            $_.CommandLine -like "*Install_SharePoint2013*" -or
            $_.CommandLine -like "*SP2013_ElevatedLaunch*" -or
            $_.CommandLine -like "*SP2013_AutoResume*" -or
            $_.CommandLine -like "*Show-SPInstallerGUI*"
        )
    })

    Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
    $pidsText = if ($otherProcs.Count -gt 0) { " (PID: $($otherProcs.ProcessId -join ', '))" } else { "" }
    $promptMsg = "Detected that SharePoint 2013 Installer is already running or a previous session did not release the lock$pidsText.`n`nDo you want to force-close the previous process and continue?"

    $dlgResult = [System.Windows.Forms.MessageBox]::Show(
        $promptMsg,
        "SharePoint 2013 Installer - Instance Lock",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )

    if ($dlgResult -eq [System.Windows.Forms.DialogResult]::Yes) {
        foreach ($p in $otherProcs) {
            Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
        }
        if ($script:InstallMutex) {
            try { $script:InstallMutex.Dispose() } catch { $null = $_ }
            $script:InstallMutex = $null
        }
        Start-Sleep -Milliseconds 500
        $isSingleInstance = Request-InstallerMutex
        if (-not $isSingleInstance) {
            $retryInstallerProcs = @(Get-CimInstance Win32_Process -ErrorAction SilentlyContinue | Where-Object {
                $_.ProcessId -ne $PID -and $_.Name -match '^(?i)powershell(_ise)?\.exe$' -and (
                    $_.CommandLine -like "*install-sp*" -or
                    $_.CommandLine -like "*Start-SPInstallerGUI*" -or
                    $_.CommandLine -like "*Show-SPInstallerGUI*" -or
                    $_.CommandLine -like "*SP2013_ElevatedLaunch*" -or
                    $_.CommandLine -like "*SP2013_AutoResume*" -or
                    $_.CommandLine -like "*Install_SharePoint2013*"
                )
            })
            if ($retryInstallerProcs.Count -gt 0) {
                foreach ($proc in $retryInstallerProcs) {
                    Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue
                }
                Start-Sleep -Milliseconds 500
                $isSingleInstance = Request-InstallerMutex
            }
        }
    }

    if (-not $isSingleInstance) {
        exit 0
    }
}

# Initialize desktop shell (explorer.exe) if script was launched at logon via RunOnce (provided by SPInstaller.Shell.ps1)
if (Get-Command Start-DesktopShell -ErrorAction SilentlyContinue) { Start-DesktopShell }

function Get-InstallerLocalDesktopRoot {
    param([string]$UserHint = "")
    if (Get-Command Get-SPInstallerLocalWorkRoot -ErrorAction SilentlyContinue) {
        return (Get-SPInstallerLocalWorkRoot -ProjectRoot $ScriptDir -UserHint $UserHint)
    }
    return (Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install")
}

$script:LocalWorkRoot = Get-InstallerLocalDesktopRoot -UserHint $OriginalUser
$StateDir = Join-Path $ConfigDir "state"

# Automatic migration from legacy .state folder if present
$oldStateDir = Join-Path $ScriptDir ".state"
if ((Test-Path $oldStateDir) -and (-not (Test-Path $StateDir))) {
    try { Move-Item -Path $oldStateDir -Destination $StateDir -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
} elseif (Test-Path $oldStateDir) {
    try {
        Get-ChildItem -Path $oldStateDir -File -ErrorAction SilentlyContinue | ForEach-Object {
            $destFile = Join-Path $StateDir $_.Name
            if (-not (Test-Path $destFile)) { Copy-Item -Path $_.FullName -Destination $destFile -Force -ErrorAction SilentlyContinue }
        }
        Remove-Item -Path $oldStateDir -Recurse -Force -ErrorAction SilentlyContinue
    } catch { $null = $_ }
}

if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
    New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
}

# Resolve remembered network share source path
$script:NetworkSourceRoot = ""
if (-not [string]::IsNullOrWhiteSpace($NetworkSource)) {
    $script:NetworkSourceRoot = if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        Resolve-SPCanonicalNetworkPath -PathToResolve $NetworkSource
    } else {
        $NetworkSource.TrimEnd('\')
    }
    if (Get-Command Save-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
        $locVerQuick = Get-SPInstallerVersionInfo -RootPath $ScriptDir
        Save-SPNetworkSourceInfo -NetworkRoot $script:NetworkSourceRoot -LocalWorkRoot $ScriptDir -Version $locVerQuick.Version -BuildSignature $locVerQuick.BuildSignature
    }
} elseif (Test-IsNetworkPath $ScriptDir) {
    $script:NetworkSourceRoot = if (Get-Command Resolve-SPCanonicalNetworkPath -ErrorAction SilentlyContinue) {
        Resolve-SPCanonicalNetworkPath -PathToResolve $ScriptDir
    } else {
        $ScriptDir
    }
} elseif (Get-Command Get-SPNetworkSourceInfo -ErrorAction SilentlyContinue) {
    $savedNetInfo = Get-SPNetworkSourceInfo -LocalWorkRoot $ScriptDir
    if ($savedNetInfo -and $savedNetInfo.NetworkRoot) {
        $script:NetworkSourceRoot = $savedNetInfo.NetworkRoot
    }
}

if (-not [string]::IsNullOrWhiteSpace($script:NetworkSourceRoot)) {
    Initialize-NetworkShareTrust -SourcePath $script:NetworkSourceRoot
}
Initialize-NetworkShareTrust -SourcePath $ScriptDir

$script:InstallerVersionInfo = if (Get-Command Get-SPInstallerVersionInfo -ErrorAction SilentlyContinue) {
    Get-SPInstallerVersionInfo -RootPath $ScriptDir
} else {
    [PSCustomObject]@{ Version = "2.5.0"; BuildSignature = "" }
}

$SpFolderName = "SharePointFundation2013"
$SpDlSubfolder = "sharePointFundation-2013"
$earlySettings = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
    Get-SPInstallerSettings -StateDir $StateDir
} else { $null }
$edCodeEarly = if ($earlySettings -and $earlySettings.SpEdition) {
    [string](@($earlySettings.SpEdition)[0]).Trim()
} elseif (Test-Path -LiteralPath (Join-Path $StateDir "selected_sp_edition.txt")) {
    (Get-Content -LiteralPath (Join-Path $StateDir "selected_sp_edition.txt") -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim()
} else {
    "SPF2013"
}
$script:SpEdition = $edCodeEarly
function Get-ActiveSpEdition {
    if ($script:GUIController -and $script:GUIController.SpEdition) {
        return [string]$script:GUIController.SpEdition
    }
    if ($script:SpEdition) {
        return [string]$script:SpEdition
    }
    return "SPF2013"
}

function Test-SPOffice16EditionInstalled {
    param([string]$EditionCode = "")
    $arpPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSERVER"
    if (-not (Test-Path -LiteralPath $arpPath)) { return $false }
    if ([string]::IsNullOrWhiteSpace($EditionCode) -or $EditionCode -notin @("SPS2016", "SPS2019", "SPSSE")) {
        return $true
    }
    try {
        $props = Get-ItemProperty -LiteralPath $arpPath -ErrorAction SilentlyContinue
        $dispVer = if ($props -and $props.PSObject.Properties['DisplayVersion']) { [string]$props.DisplayVersion } else { "" }
        $dispName = if ($props -and $props.PSObject.Properties['DisplayName']) { [string]$props.DisplayName } else { "" }
        if ($dispVer -match '^16\.0\.(\d+)\.') {
            $bld = [int]$matches[1]
            switch ($EditionCode.ToUpperInvariant()) {
                "SPS2016" { return ($bld -lt 10000) }
                "SPS2019" { return ($bld -ge 10000 -and $bld -lt 14000) }
                "SPSSE"   { return ($bld -ge 14000) }
            }
        }
        switch ($EditionCode.ToUpperInvariant()) {
            "SPS2016" { return ($dispName -match '2016') }
            "SPS2019" { return ($dispName -match '2019') }
            "SPSSE"   { return ($dispName -match 'Subscription') }
        }
    } catch { $null = $_ }
    return $true
}

function Sync-SPPipelineRuntimeStateFromGui {
    $edNow = Get-ActiveSpEdition
    $script:SpEdition = $edNow
    if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
        $edObjNow = Get-SPEditionInfo -EditionCode $edNow
        if ($edObjNow) {
            if ($edObjNow.FolderName) { $script:SpFolderName = [string]$edObjNow.FolderName }
            if ($edObjNow.PSObject.Properties['DlSubfolder'] -and $edObjNow.DlSubfolder) {
                $script:SpDlSubfolder = [string]$edObjNow.DlSubfolder
            }
        }
    }
    $script:SpDir = Join-Path $ScriptDir $script:SpFolderName
    $script:LocalSpDir = $script:SpDir
    $script:LogDir = Join-Path $script:SpDir "logs"
    if (-not (Test-Path -LiteralPath $script:LogDir -ErrorAction SilentlyContinue)) {
        try { New-Item -ItemType Directory -Path $script:LogDir -Force -ErrorAction SilentlyContinue | Out-Null } catch { $null = $_ }
    }
    if ($script:GUIController) {
        if ($script:GUIController.PSObject.Properties['BaseSpLanguage'] -and -not [string]::IsNullOrWhiteSpace([string]$script:GUIController.BaseSpLanguage)) {
            $script:BaseSpLanguage = [string]$script:GUIController.BaseSpLanguage
        }
        if ($script:GUIController.PSObject.Properties['CurrentModeNumber'] -and -not [string]::IsNullOrWhiteSpace([string]$script:GUIController.CurrentModeNumber)) {
            $script:CurrentSelectedModeNumber = [string]$script:GUIController.CurrentModeNumber
        }
        if ($script:GUIController.PSObject.Properties['CurrentMode'] -and -not [string]::IsNullOrWhiteSpace([string]$script:GUIController.CurrentMode)) {
            $script:CurrentSelectedMode = [string]$script:GUIController.CurrentMode
        }
        if ($script:GUIController.PSObject.Properties['CurrentLanguage'] -and -not [string]::IsNullOrWhiteSpace([string]$script:GUIController.CurrentLanguage)) {
            $script:CurrentSelectedLanguage = [string]$script:GUIController.CurrentLanguage
        }
    } elseif (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try {
            $stSync = Get-SPInstallerSettings -StateDir $StateDir
            if ($stSync -and $stSync.BaseSpLanguage) { $script:BaseSpLanguage = [string](@($stSync.BaseSpLanguage)[0]) }
        } catch { $null = $_ }
    }
    if ($script:ResolvedInstallPathCache) {
        $script:ResolvedInstallPathCache.Clear()
    }
}
if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) {
    $edObjEarly = Get-SPEditionInfo -EditionCode $edCodeEarly
    $SpFolderName = $edObjEarly.FolderName
    if ($edObjEarly.PSObject.Properties['DlSubfolder'] -and $edObjEarly.DlSubfolder) {
        $SpDlSubfolder = $edObjEarly.DlSubfolder
    }
}
$SpDir = Join-Path $ScriptDir $SpFolderName
$script:LocalSpDir = $SpDir
$script:LocalUnpackedDir = $UnpackedDir
$LogDir = Join-Path $SpDir "logs"

function ConvertTo-SpCultureFolderName {
    param([string]$Culture = "en-US")
    if ([string]::IsNullOrWhiteSpace($Culture)) { return "en-US" }
    $c = $Culture.Trim()
    if ($c -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})-(.+)$') {
        return ($matches[1].ToLower() + "-" + $matches[2].Substring(0,1).ToUpper() + $matches[2].Substring(1).ToLower() + "-" + $matches[3].ToUpper())
    }
    if ($c -match '^([a-zA-Z]{2,3})-([a-zA-Z]{2,4})$') {
        return ($matches[1].ToLower() + "-" + $matches[2].ToUpper())
    }
    return $c
}

# Configure DL repository:
# - Use network share DL when remembered network source is reachable.
# - Keep DL in sp-install ONLY when the network share is read-only (or when no network share is configured/reachable).
$script:IsNetworkSource = $false
$script:IsNetworkDlWritable = $false
if (-not [string]::IsNullOrWhiteSpace($script:NetworkSourceRoot) -and (Test-Path -LiteralPath $script:NetworkSourceRoot -ErrorAction SilentlyContinue)) {
    $script:IsNetworkSource = $true
    $DlDir = Join-Path $script:NetworkSourceRoot "DL"
    $script:IsNetworkDlWritable = Test-SPDirectoryWritable -DirectoryPath $DlDir
    if ($script:IsNetworkDlWritable) {
        $script:LocalDlDir = $DlDir
        # Remove empty local DL directory if network DL is writable
        $legacyLocalDl = Join-Path $ScriptDir "DL"
        if (Test-Path -LiteralPath $legacyLocalDl -ErrorAction SilentlyContinue) {
            try {
                $localDlFiles = @(Get-ChildItem -LiteralPath $legacyLocalDl -File -Recurse -Force -ErrorAction SilentlyContinue)
                if ($localDlFiles.Count -eq 0) {
                    Remove-Item -LiteralPath $legacyLocalDl -Recurse -Force -ErrorAction SilentlyContinue
                }
            } catch { $null = $_ }
        }
    } else {
        # Network share is read-only -> keep local DL in sp-install for new downloads
        $script:LocalDlDir = Join-Path $ScriptDir "DL"
    }
} else {
    $DlDir = Join-Path $ScriptDir "DL"
    $script:LocalDlDir = $DlDir
}

$activeWriteDlDir = $script:LocalDlDir
$requiredLocalFolders = @(
    $ScriptDir,
    $SpDir,
    $UnpackedDir,
    $StateDir,
    $LogDir,
    $ConfigDir,
    $ToolsDir
)
foreach ($d in $requiredLocalFolders) {
    if (-not (Test-Path -LiteralPath $d -ErrorAction SilentlyContinue)) {
        New-Item -ItemType Directory -Path $d -Force -ErrorAction SilentlyContinue | Out-Null
    }
}

$requiredDlFolders = @(
    $activeWriteDlDir,
    (Join-Path $activeWriteDlDir "sharePointFundation-2010"),
    (Join-Path $activeWriteDlDir "sharePointServer-2010"),
    (Join-Path $activeWriteDlDir "sharePointFundation-2013"),
    (Join-Path $activeWriteDlDir "sharePointServer-2013"),
    (Join-Path $activeWriteDlDir "sharePointServer-2016"),
    (Join-Path $activeWriteDlDir "sharePointServer-2019"),
    (Join-Path $activeWriteDlDir "sharePointServer-SE"),
    (Join-Path $activeWriteDlDir "$SpDlSubfolder\en_US"),
    (Join-Path $activeWriteDlDir "$SpDlSubfolder\pl_PL"),
    (Join-Path $activeWriteDlDir "$SpDlSubfolder\updates"),
    (Join-Path $activeWriteDlDir "prerequisities-2010"),
    (Join-Path $activeWriteDlDir "prerequisities-2013"),
    (Join-Path $activeWriteDlDir "prerequisities-2016"),
    (Join-Path $activeWriteDlDir "prerequisities-2019"),
    (Join-Path $activeWriteDlDir "prerequisities-SE"),
    (Join-Path $activeWriteDlDir "sql"),
    (Join-Path $activeWriteDlDir "sql\updates"),
    (Join-Path $activeWriteDlDir "tools"),
    (Join-Path $activeWriteDlDir "windows-2012r2"),
    (Join-Path $activeWriteDlDir "windows-2012r2\updates"),
    (Join-Path $activeWriteDlDir "windows-2016"),
    (Join-Path $activeWriteDlDir "windows-2016\updates"),
    (Join-Path $activeWriteDlDir "windows-2019"),
    (Join-Path $activeWriteDlDir "windows-2019\updates"),
    (Join-Path $activeWriteDlDir "windows-2022"),
    (Join-Path $activeWriteDlDir "windows-2022\updates"),
    (Join-Path $activeWriteDlDir "windows-2025"),
    (Join-Path $activeWriteDlDir "windows-2025\updates"),
    (Join-Path $activeWriteDlDir "windows-7sp1"),
    (Join-Path $activeWriteDlDir "windows-7sp1\updates"),
    (Join-Path $activeWriteDlDir "windows-81"),
    (Join-Path $activeWriteDlDir "windows-81\updates"),
    (Join-Path $activeWriteDlDir "windows-10"),
    (Join-Path $activeWriteDlDir "windows-10\updates"),
    (Join-Path $activeWriteDlDir "windows-11"),
    (Join-Path $activeWriteDlDir "windows-11\updates"),
    (Join-Path $activeWriteDlDir "windows-client"),
    (Join-Path $activeWriteDlDir "windows-client\updates")
)
foreach ($d in $requiredDlFolders) {
    if (-not (Test-Path -LiteralPath $d -ErrorAction SilentlyContinue)) {
        New-Item -ItemType Directory -Path $d -Force -ErrorAction SilentlyContinue | Out-Null
    }
}

if (Get-Command Move-SPLegacyDesktopWorkRoots -ErrorAction SilentlyContinue) {
    Move-SPLegacyDesktopWorkRoots -TargetWorkRoot $ScriptDir
}
if (Get-Command Ensure-SPInstallerPublicShortcuts -ErrorAction SilentlyContinue) {
    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $ScriptDir
}
try {
    if (($ScriptDir -ieq $CanonicalLocalRoot) -and (Get-Command Set-SPInstallRootSafeAcl -ErrorAction SilentlyContinue)) {
        Set-SPInstallRootSafeAcl -InstallRoot $ScriptDir
    }
    [Environment]::SetEnvironmentVariable("SP_INSTALL_DIR", $ScriptDir, "Machine")
    $env:SP_INSTALL_DIR = $ScriptDir
} catch { $null = $_ }

$SevenZipFullDir = Join-Path $UnpackedDir "7zip"
$SevenZipExe = Join-Path $SevenZipFullDir "7z.exe"
$script:SevenZip = $SevenZipExe

$OrigTemp = $env:TEMP

# ==============================================================================
# 3. CENTRAL LOGGING (<SharePointFolder>\logs\install.log)
# ==============================================================================
$LogFile = Join-Path $LogDir "install.log"
$TranscriptFile = Join-Path $LogDir "transcript.log"
try {
    Start-Transcript -Path $TranscriptFile -Append -Force -ErrorAction SilentlyContinue | Out-Null
}
catch { $null = $_ }

function Wait-SPGuiResponsive {
    param([int]$Milliseconds = 250)
    if (-not $script:GUIController) {
        Start-Sleep -Milliseconds $Milliseconds
        return
    }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    while ($sw.ElapsedMilliseconds -lt $Milliseconds) {
        try { [System.Windows.Forms.Application]::DoEvents() } catch { $null = $_ }
        [System.Threading.Thread]::Sleep(15)
    }
    try { [System.Windows.Forms.Application]::DoEvents() } catch { $null = $_ }
}

function Wait-SPProcessResponsive {
    param(
        [Parameter(Mandatory = $true)]$Process,
        [int]$PollMilliseconds = 25
    )
    if ($Process) {
        try { $null = $Process.Handle } catch { $null = $_ }
    }
    while ($Process -and (-not $Process.HasExited)) {
        if ($script:GUIController) {
            try { [System.Windows.Forms.Application]::DoEvents() } catch { $null = $_ }
        }
        [System.Threading.Thread]::Sleep($PollMilliseconds)
    }
    if ($script:GUIController) {
        try { [System.Windows.Forms.Application]::DoEvents() } catch { $null = $_ }
    }
}

function ConvertTo-SPRedactedLogText {
    param([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return $Text }
    $redacted = $Text
    # Redact CLI passwords/passphrases (-password "...", -passphrase "...", /SQLSVCPASSWORD="...", /SAPWD="...")
    $redacted = [regex]::Replace($redacted, '(?i)(-(?:password|passphrase)\s+)(?:"[^"]*"|\S+)', '$1"********"')
    $redacted = [regex]::Replace($redacted, '(?i)(/(?:SQLSVCPASSWORD|AGTSVCPASSWORD|SAPWD|FTSVCPASSWORD|ASSVCPASSWORD|RSSVCPASSWORD|ISSVCPASSWORD)\s*=\s*)(?:"[^"]*"|\S+)', '$1"********"')
    $redacted = [regex]::Replace($redacted, '(?i)(\b(?:Password|PWD|DefaultPassword)\s*=\s*)(?:"[^"]*"|[^;\s"]+)', '$1********')
    # Redact Product Keys / PIDKEY / PID values (25-character 5x5 keys)
    $redacted = [regex]::Replace($redacted, '(?i)(\b(?:PIDKEY|PID)\s*(?:Value)?\s*[:=]\s*"?)[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}("?)', '$1*****-*****-*****-*****-*****$2')
    return $redacted
}

function Write-InstallLog {
    param(
        [string]$Message,
        [string]$Type = "Info"
    )
    $safeMessage = ConvertTo-SPRedactedLogText -Text $Message
    $ts = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Type] $safeMessage"
    Add-Content -Path $LogFile -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue
    try {
        switch ($Type) {
            "Success" { Write-Host "[$ts] $safeMessage" -ForegroundColor Green }
            "Warning" { Write-Host "[$ts] $safeMessage" -ForegroundColor Yellow }
            "Error"   { Write-Host "[$ts] $safeMessage" -ForegroundColor Red }
            "Cyan"    { Write-Host "[$ts] $safeMessage" -ForegroundColor Cyan }
            default   { Write-Host "[$ts] $safeMessage" }
        }
    } catch { $null = $_ }
    if ($script:GUIController) {
        $script:GUIController.AppendLog($safeMessage, $Type, $true)
    }
}

# ==============================================================================
# 3.5 LOAD MODULAR STEP HANDLERS (scripts/steps/Steps.*.ps1)
# Must be loaded BEFORE Resolve-SPValidWindowsAccount / Get-SPHostDomainState!
# ==============================================================================
$_spStepsDir = Join-Path $ScriptDir "scripts\steps"
if (-not (Test-Path -LiteralPath $_spStepsDir) -and $PSScriptRoot) {
    $_spStepsDir = Join-Path $PSScriptRoot "steps"
}
foreach ($_spStepFile in @("Steps.OS.ps1", "Steps.AD.ps1", "Steps.SQL.ps1", "Steps.SharePoint.ps1")) {
    $_spStepPath = Join-Path $_spStepsDir $_spStepFile
    if (Test-Path -LiteralPath $_spStepPath) {
        . $_spStepPath
    } else {
        throw "Required installer step module not found: $_spStepPath"
    }
}

if (-not [string]::IsNullOrWhiteSpace($OriginalUser)) {
    $resolvedOrigInit = Resolve-SPValidWindowsAccount -AccountName $OriginalUser
    if (-not [string]::IsNullOrWhiteSpace($resolvedOrigInit)) {
        $OriginalUser = $resolvedOrigInit
    }
    try {
        [System.IO.File]::WriteAllText((Join-Path $StateDir "original_user.txt"), $OriginalUser.Trim(), [System.Text.Encoding]::UTF8)
        if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
            $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{ OriginalUser = $OriginalUser.Trim() }
        }
    } catch { $null = $_ }
}
# ==============================================================================
# 4. STAGE DEFINITIONS AND STATE MANAGEMENT IN config/state/progress.json
# ==============================================================================
$catalogModuleFile = Join-Path $ToolsDir "modules\SPInstaller.Catalog.ps1"
if (Test-Path $catalogModuleFile) {
    . $catalogModuleFile
}

function Get-SPUiString {
    param(
        [string]$Key,
        [Alias("Fallback")]
        [string]$DefaultValue = "",
        [Alias("Args")]
        [object[]]$ArgsList = @()
    )
    $t = if ($script:GUIController -and $script:GUIController.CurrentStrings) {
        $script:GUIController.CurrentStrings
    } elseif ($script:CachedLangStrings) {
        $script:CachedLangStrings
    } elseif (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        $script:CachedLangStrings = Get-SPLanguageStrings -Culture $script:CurrentSelectedLanguage
        $script:CachedLangStrings
    } else {
        $null
    }
    $val = if ($t -and $t.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$t.$Key)) {
        [string]$t.$Key
    } else {
        $DefaultValue
    }
    if ($ArgsList -and $ArgsList.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($val)) {
        try {
            return [string]::Format($val, $ArgsList)
        } catch {
            if (-not [string]::IsNullOrWhiteSpace($DefaultValue)) {
                try { return [string]::Format($DefaultValue, $ArgsList) } catch {}
            }
            return $val
        }
    }
    return $val
}

function Write-LogStep {
    param(
        [string]$StepNumber,
        [string]$StepName,
        [ValidateSet("START", "END", "ZAKONCZENIE")]
        [string]$Action
    )
    $msg = if ($Action -eq "START") {
        Get-SPUiString -Key "LogStepStartFmt" -DefaultValue "STEP [{0}] - {1} - START" -ArgsList @($StepNumber, $StepName)
    } else {
        Get-SPUiString -Key "LogStepEndFmt" -DefaultValue "STEP [{0}] - {1} - END" -ArgsList @($StepNumber, $StepName)
    }
    Write-InstallLog $msg "Info"
}

$script:ProgressStateFile = Join-Path $StateDir "progress.json"
$script:ProgressState = @{}

$InstallModeFile = Join-Path $StateDir "install_mode.txt"
$script:InstallLanguageFile = Join-Path $StateDir "install_language.txt"
$initHostDomState = Get-SPHostDomainState
$isHostDomainJoined = [bool]$initHostDomState.IsDomainJoined
$isHostDomainController = [bool]$initHostDomState.IsDomainController

function Resolve-SPEffectiveInstallMode {
    param(
        [string]$ModeInput = "",
        [switch]$PersistIfCoerced,
        [switch]$QuietLog
    )
    $domSt = Get-SPHostDomainState
    $edCur = Get-ActiveSpEdition
    $edBlocksStandalone = ($edCur -in @("SPS2016", "SPS2019", "SPSSE"))

    $rawMode = if (-not [string]::IsNullOrWhiteSpace($ModeInput)) { $ModeInput.Trim() } else { "" }
    if ([string]::IsNullOrWhiteSpace($rawMode) -and (Test-Path -LiteralPath $InstallModeFile)) {
        $mCfg = try { [System.IO.File]::ReadAllLines($InstallModeFile, [System.Text.Encoding]::UTF8) } catch { @() }
        if ($mCfg.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($mCfg[0])) {
            $rawMode = $mCfg[0].Trim()
        }
    }
    if ([string]::IsNullOrWhiteSpace($rawMode) -and (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue)) {
        try {
            $stObj = Get-SPInstallerSettings -StateDir $StateDir
            if ($stObj -and -not [string]::IsNullOrWhiteSpace([string]$stObj.InstallMode)) {
                $rawMode = ([string]$stObj.InstallMode).Trim()
            }
        } catch { $null = $_ }
    }

    $normNum = switch -Regex ($rawMode) {
        '^(1|complete)$' { "1" }
        '^(2|stand-alone|standalone)$' { "2" }
        '^(3|single-server-farm|singleserver|singleserverfarm)$' { "3" }
        default { "" }
    }
    if ([string]::IsNullOrWhiteSpace($normNum)) {
        $accJsonTry = Join-Path $StateDir "sp_accounts_config.json"
        $accSavedTry = if (Test-Path -LiteralPath $accJsonTry) {
            try { Get-Content -LiteralPath $accJsonTry -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $null }
        } else { $null }
        if ($domSt.IsDomainController -or ($accSavedTry -and ($accSavedTry.InstallMode -eq "3" -or $accSavedTry.PromoteToDcInMode3))) {
            $normNum = "3"
        } elseif ($domSt.IsDomainJoined) {
            $normNum = "1"
        } else {
            $normNum = "3"
        }
    }

    $wasCoerced = $false
    $coerceReason = ""
    if ($normNum -eq "1" -and (-not $domSt.IsDomainJoined)) {
        $normNum = "3"
        $wasCoerced = $true
        $coerceReason = "Server is in WORKGROUP (Mode 1 requires Active Directory)"
    }
    if ($normNum -eq "2" -and ($domSt.IsDomainController -or $edBlocksStandalone)) {
        $normNum = "3"
        $wasCoerced = $true
        $coerceReason = if ($domSt.IsDomainController) {
            "Host '$($domSt.ComputerName)' is an Active Directory Domain Controller (DomainRole=$($domSt.DomainRole)); Stand-alone mode (LocalService) is unsupported on a DC"
        } else {
            "Edition '$edCur' requires MinRole farm configuration (Stand-alone mode is unsupported)"
        }
    }

    if ($wasCoerced) {
        if (-not $QuietLog) {
            Write-InstallLog "Automatically adjusted installation mode '$rawMode' -> '3' (Single-Server Farm): $coerceReason." "Warning"
        }
        $script:CurrentSelectedModeNumber = $normNum
        $script:CurrentSelectedMode = switch ($normNum) {
            "1" { "complete" }
            "2" { "stand-alone" }
            default { "single-server-farm" }
        }
        if ($PersistIfCoerced) {
            try {
                $unwrapPlainCoerce = {
                    param($v)
                    if ($null -eq $v) { return "" }
                    if ($v -isnot [string] -and $v.PSObject -and $v.PSObject.Properties['value'] -and $v.PSObject.Properties['PSPath']) { return [string]$v.value }
                    $sv = [string]$v
                    if ($sv -match '(?is)^@\{value=(.*?);\s*PSPath=') { return $matches[1] }
                    return $sv
                }
                $existingLines = if (Test-Path -LiteralPath $InstallModeFile) { try { [System.IO.File]::ReadAllLines($InstallModeFile, [System.Text.Encoding]::UTF8) } catch { @() } } else { @() }
                $accJsonPathCoerce = Join-Path $StateDir "sp_accounts_config.json"
                $accObjCoerce = if (Test-Path -LiteralPath $accJsonPathCoerce) {
                    try { Get-Content -LiteralPath $accJsonPathCoerce -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $null }
                } else { $null }
                if (-not $accObjCoerce -and $domSt.IsDomainJoined) {
                    $accModCoerce = Join-Path $ScriptDir "scripts\modules\SPInstaller.Accounts.ps1"
                    if (-not (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $accModCoerce)) {
                        try { . $accModCoerce } catch { $null = $_ }
                    }
                    if (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) {
                        $accObjCoerce = try { Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3" } catch { $null }
                    }
                }
                $newSrv = "sql-server (localhost\SHAREPOINT)"
                $oldUsr = if ($existingLines.Count -gt 2) { (& $unwrapPlainCoerce $existingLines[2]).Trim() } else { "" }
                $accUsrCoerce = if ($accObjCoerce) { (& $unwrapPlainCoerce $accObjCoerce.FarmAccount).Trim() } else { "" }
                $newUsr = if (-not [string]::IsNullOrWhiteSpace($accUsrCoerce)) {
                    $accUsrCoerce
                } elseif (-not [string]::IsNullOrWhiteSpace($oldUsr) -and $oldUsr -ne "NT AUTHORITY\NetworkService" -and (-not ($domSt.IsDomainController -and $oldUsr -match '^(?:\.|' + [regex]::Escape($domSt.ComputerName) + ')\\'))) {
                    $oldUsr
                } elseif ($domSt.DomainNetBios) {
                    "$($domSt.DomainNetBios)\sp-farm"
                } else {
                    [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
                }
                $accPwdCoerce = if ($accObjCoerce) { & $unwrapPlainCoerce $accObjCoerce.AccountPassword } else { "" }
                $accPhrCoerce = if ($accObjCoerce) { & $unwrapPlainCoerce $accObjCoerce.FarmPassphrase } else { "" }
                $newPwd = if ($existingLines.Count -gt 3 -and -not [string]::IsNullOrWhiteSpace($existingLines[3])) {
                    & $unwrapPlainCoerce $existingLines[3]
                } elseif (-not [string]::IsNullOrWhiteSpace($accPwdCoerce)) {
                    $accPwdCoerce
                } else { "q1!" }
                $newPhrase = if ($existingLines.Count -gt 4 -and -not [string]::IsNullOrWhiteSpace($existingLines[4])) {
                    & $unwrapPlainCoerce $existingLines[4]
                } elseif (-not [string]::IsNullOrWhiteSpace($accPhrCoerce)) {
                    $accPhrCoerce
                } else { 'Pa$$w0rd' }
                @($normNum, $newSrv, $newUsr, $newPwd, $newPhrase) | Out-File -FilePath $InstallModeFile -Encoding UTF8 -Force
                if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
                    $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{
                        InstallMode    = $normNum
                        SqlServer      = $newSrv
                        FarmUser       = $newUsr
                        FarmPassword   = $newPwd
                        FarmPassphrase = $newPhrase
                    }
                }
                if ($script:GUIController) {
                    try {
                        $script:GUIController.RefreshDomainStatus()
                        $script:GUIController.SetMode($normNum)
                    } catch { $null = $_ }
                }
            } catch { $null = $_ }
        }
    }
    return $normNum
}

function Sync-SPWssServerRoleRegistry {
    param(
        [Parameter(Mandatory = $true)][string]$HiveVersion,
        [Parameter(Mandatory = $true)][string]$InstallMode,
        [string]$EditionCode = ""
    )
    $domSt = Get-SPHostDomainState
    $wssRoleKey = "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$HiveVersion.0\WSS"
    if (-not (Test-Path -LiteralPath $wssRoleKey)) { return }

    $curRole = [string](Get-ItemProperty -LiteralPath $wssRoleKey -Name "ServerRole" -ErrorAction SilentlyContinue).ServerRole
    $wantsSingleServer = ($InstallMode -eq "2") -and ($HiveVersion -in @("14", "15")) -and (-not $domSt.IsDomainController)
    if ($wantsSingleServer) {
        if ($curRole -ine "SINGLESERVER") {
            Set-ItemProperty -LiteralPath $wssRoleKey -Name "ServerRole" -Value "SINGLESERVER" -ErrorAction SilentlyContinue
            Write-InstallLog "Synchronized WSS ServerRole='$curRole' -> 'SINGLESERVER' (Hive $HiveVersion.0, Stand-alone mode)." "Info"
        }
    } else {
        if ($curRole -ieq "SINGLESERVER" -or [string]::IsNullOrWhiteSpace($curRole)) {
            Set-ItemProperty -LiteralPath $wssRoleKey -Name "ServerRole" -Value "APPLICATION" -ErrorAction SilentlyContinue
            Write-InstallLog "Synchronized WSS ServerRole='$curRole' -> 'APPLICATION' (Hive $HiveVersion.0, Mode $InstallMode)." "Info"
        }
    }
}


$resolvedStartupMode = Resolve-SPEffectiveInstallMode -PersistIfCoerced -QuietLog
$script:CurrentSelectedModeNumber = $resolvedStartupMode
$script:CurrentSelectedMode = switch ($resolvedStartupMode) {
    "1" { "complete" }
    "2" { "stand-alone" }
    default { "single-server-farm" }
}

$osUiCult = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "" }
if ([string]::IsNullOrWhiteSpace($osUiCult)) {
    $osUiCult = try { (Get-UICulture).Name } catch { "en-US" }
}
if ([string]::IsNullOrWhiteSpace($osUiCult)) { $osUiCult = "en-US" }
$script:CurrentSelectedLanguage = $osUiCult
if (Get-Command Resolve-SPUiLanguage -ErrorAction SilentlyContinue) {
    $script:CurrentSelectedLanguage = Resolve-SPUiLanguage -ExplicitLanguage $Language -StateDir $StateDir -LanguagesDir (Join-Path $ConfigDir "languages") -DefaultCulture "en-US"
    if (-not [string]::IsNullOrWhiteSpace($Language) -and (Get-Command Set-SPConsoleLanguage -ErrorAction SilentlyContinue)) {
        $null = Set-SPConsoleLanguage -Culture $script:CurrentSelectedLanguage -StateDir $StateDir -LanguagesDir (Join-Path $ConfigDir "languages") -Persist
        if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
            $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{ UiLanguage = $script:CurrentSelectedLanguage }
        }
    }
} else {
    if (Test-Path $script:InstallLanguageFile) {
        $l = (Get-Content $script:InstallLanguageFile -ErrorAction SilentlyContinue | Select-Object -First 1)
        if ($l -and $l.Trim()) {
            $trimmedLang = $l.Trim()
            $script:CurrentSelectedLanguage = if ($trimmedLang -ieq "PL") { "pl-PL" } elseif ($trimmedLang -ieq "EN") { "en-US" } else { $trimmedLang }
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($Language)) {
        $script:CurrentSelectedLanguage = $Language.Trim()
    }
    if (Get-Command Resolve-SPLanguageCulture -ErrorAction SilentlyContinue) {
        $script:CurrentSelectedLanguage = Resolve-SPLanguageCulture -Code $script:CurrentSelectedLanguage -DefaultCulture "en-US"
    }
}
if (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
    $script:CachedLangStrings = Get-SPLanguageStrings -Culture $script:CurrentSelectedLanguage
}

$initOsObj = try { Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue } catch { $null }
$initOsBuild = if ($initOsObj -and $initOsObj.BuildNumber) { [int]$initOsObj.BuildNumber } else { 9600 }
$initOsCaption = if ($initOsObj -and $initOsObj.Caption) { [string]$initOsObj.Caption } else { "" }
$initOsProdType = if ($initOsObj -and $initOsObj.ProductType) { [int]$initOsObj.ProductType } else { 3 }
$initOsCode = if (Get-Command Resolve-SPDetectedOsCode -ErrorAction SilentlyContinue) {
    Resolve-SPDetectedOsCode -OsCaption $initOsCaption -OsBuild $initOsBuild -ProductType $initOsProdType
} elseif ($initOsProdType -eq 1) {
    if ($initOsBuild -eq 7601 -or $initOsCaption -match "Windows 7") { "WIN7SP1" }
    elseif ($initOsBuild -eq 9600 -or $initOsCaption -match "Windows 8") { "WIN81" }
    elseif ($initOsBuild -ge 22000 -or $initOsCaption -match "Windows 11") { "WIN11" }
    else { "WIN10" }
} elseif ($initOsBuild -ge 26100) {
    "WS2025"
} elseif ($initOsBuild -ge 20348) {
    "WS2022"
} elseif ($initOsBuild -ge 17763) {
    "WS2019"
} elseif ($initOsBuild -ge 14393) {
    "WS2016"
} else {
    "WS2012R2"
}
$isWS2012R2 = ($initOsCode -eq "WS2012R2" -or ($initOsBuild -eq 9600 -and $initOsProdType -ne 1))
$isWS2016   = ($initOsCode -eq "WS2016" -or $initOsBuild -eq 14393)
$isWS2019   = ($initOsCode -eq "WS2019" -or $initOsBuild -eq 17763)
$initLangSt = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
    try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
} else { $null }
$initBaseSpLangFile = Join-Path $StateDir "base_sp_language.txt"
$script:BaseSpLanguage = "en-US"
if ($initLangSt -and -not [string]::IsNullOrWhiteSpace([string]$initLangSt.BaseSpLanguage)) {
    $script:BaseSpLanguage = ([string]$initLangSt.BaseSpLanguage).Trim()
} elseif (Test-Path $initBaseSpLangFile) {
    $rawBaseLang = (Get-Content $initBaseSpLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue)
    if ($rawBaseLang -and $rawBaseLang.Trim()) {
        $script:BaseSpLanguage = $rawBaseLang.Trim()
    }
}
$initSpLangsFile = Join-Path $StateDir "selected_sp_languages.txt"
$initSpLangs = if ($initLangSt -and $initLangSt.PSObject.Properties['SelectedSpLanguages'] -and $null -ne $initLangSt.SelectedSpLanguages) {
    @($initLangSt.SelectedSpLanguages | ForEach-Object { ([string]$_).Trim().ToLower() } | Where-Object { $_ -and $_ -ine $script:BaseSpLanguage })
} elseif (Test-Path $initSpLangsFile) {
    @(Get-Content $initSpLangsFile -ErrorAction SilentlyContinue | ForEach-Object { $_.Trim().ToLower() } | Where-Object { $_ -and $_ -ine $script:BaseSpLanguage })
} else {
    @($script:CurrentSelectedLanguage.ToLower() | Where-Object { $_ -ine $script:BaseSpLanguage })
}

if (Get-Command Get-SPInstallationSteps -ErrorAction SilentlyContinue) {
    $script:AllSteps = @(Get-SPInstallationSteps -ModeNumber $script:CurrentSelectedModeNumber -OsCode $initOsCode -SelectedLanguages $initSpLangs -BaseLanguage $script:BaseSpLanguage -UiCulture $script:CurrentSelectedLanguage -EditionCode (Get-ActiveSpEdition))
} else {
    $script:AllSteps = @()
}


function Initialize-ProgressState {
    if (Test-Path $script:ProgressStateFile) {
        try {
            $raw = Get-Content -Path $script:ProgressStateFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue
            if ($raw) {
                $obj = ConvertFrom-Json $raw -ErrorAction SilentlyContinue
                if ($obj) {
                    foreach ($prop in $obj.PSObject.Properties) {
                        $script:ProgressState[$prop.Name] = @{
                            Status = $prop.Value.Status
                            Reason = $prop.Value.Reason
                        }
                    }
                }
            }
        }
        catch { $null = $_ }
    }
}
Initialize-ProgressState

$script:PendingRebootFlagFile = Join-Path $StateDir "pending_reboot.flag"

function Set-PendingRebootMarker {
    param([string]$Reason = "ExitCode 3010")
    try {
        if (-not (Test-Path $StateDir)) { New-Item -ItemType Directory -Path $StateDir -Force | Out-Null }
        [System.IO.File]::WriteAllText($script:PendingRebootFlagFile, $Reason, [System.Text.Encoding]::UTF8)
    } catch { $null = $_ }
}

function Clear-PendingRebootMarker {
    if ($script:PendingRebootFlagFile -and (Test-Path -LiteralPath $script:PendingRebootFlagFile -ErrorAction SilentlyContinue)) {
        Remove-Item -LiteralPath $script:PendingRebootFlagFile -Force -ErrorAction SilentlyContinue
    }
}

function Test-PendingRebootState {
    param([switch]$IncludeFileRename)
    $reasons = @()
    if ($script:PendingRebootFlagFile -and (Test-Path -LiteralPath $script:PendingRebootFlagFile -ErrorAction SilentlyContinue)) {
        $flagTxt = try { (Get-Content -LiteralPath $script:PendingRebootFlagFile -Raw -ErrorAction SilentlyContinue).Trim() } catch { "ExitCode 3010" }
        $reasons += $(if ($flagTxt) { $flagTxt } else { "ExitCode 3010" })
    }
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending") {
        $reasons += "CBS RebootPending"
    }
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired") {
        $reasons += "WindowsUpdate RebootRequired"
    }
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\ServerManager\CurrentRebootAttempts") {
        $reasons += "ServerManager CurrentRebootAttempts"
    }
    $smKey = Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -ErrorAction SilentlyContinue
    if ($smKey -and $smKey.PSObject.Properties['PoqexecCmdline'] -and -not [string]::IsNullOrWhiteSpace([string]$smKey.PoqexecCmdline)) {
        $reasons += "WinSxS PoqexecCmdline (Fusion/SideBySide)"
    }
    if ($IncludeFileRename -and $smKey) {
        $pfro = @()
        if ($smKey.PSObject.Properties['PendingFileRenameOperations'] -and $smKey.PendingFileRenameOperations) {
            $pfro += @($smKey.PendingFileRenameOperations | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        }
        if ($smKey.PSObject.Properties['PendingFileRenameOperations2'] -and $smKey.PendingFileRenameOperations2) {
            $pfro += @($smKey.PendingFileRenameOperations2 | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
        }
        if ($pfro.Count -gt 0) {
            $reasons += "SessionManager PendingFileRenameOperations"
        }
        $updKey = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Updates" -ErrorAction SilentlyContinue
        if ($updKey -and $updKey.PSObject.Properties['UpdateExeVolatile'] -and $updKey.UpdateExeVolatile -ne 0) {
            $reasons += "Updates UpdateExeVolatile"
        }
    }
    $compKey = Get-ItemProperty -Path "HKLM:\COMPONENTS" -ErrorAction SilentlyContinue
    if ($compKey -and $compKey.PSObject.Properties['PendingXmlIdentifier'] -and -not [string]::IsNullOrWhiteSpace([string]$compKey.PendingXmlIdentifier)) {
        $reasons += "WinSxS PendingXmlIdentifier"
    }
    return @{
        IsPending = ($reasons.Count -gt 0)
        Reasons   = $reasons
    }
}

function Get-CachedWindowsFeatureInstalled {
    param([string]$FeatureName)
    if ($null -eq $script:CachedWinFeatures) {
        $script:CachedWinFeatures = @{}
        if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
            try {
                $coreCheckNames = New-Object System.Collections.Generic.List[string]
                foreach ($fn in @('Net-Framework-Core', 'Web-Server', 'Windows-Identity-Foundation', 'Server-Media-Foundation', 'AD-Domain-Services', 'DNS', 'RSAT-AD-Tools', 'RSAT-AD-PowerShell', 'RSAT-ADDS', 'RSAT-DNS-Server')) {
                    if (-not $coreCheckNames.Contains($fn)) { $coreCheckNames.Add($fn) }
                }
                if ($isWS2012R2 -and -not $coreCheckNames.Contains('Application-Server')) {
                    $coreCheckNames.Add('Application-Server')
                }
                if (Get-Command Get-SPOsRolePackageDefinitions -ErrorAction SilentlyContinue) {
                    $osForPkg = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } elseif ($initOsBuild -ge 26100) { "WS2025" } elseif ($initOsBuild -ge 20348) { "WS2022" } elseif ($initOsBuild -ge 17763) { "WS2019" } else { "WS2016" }
                    foreach ($pkg in @(Get-SPOsRolePackageDefinitions -OsCode $osForPkg -EditionCode (Get-ActiveSpEdition))) {
                        foreach ($wf in @($pkg.WindowsFeatures)) {
                            if ($wf -and -not $coreCheckNames.Contains($wf)) {
                                $coreCheckNames.Add($wf)
                            }
                        }
                    }
                }
                foreach ($f in (Get-WindowsFeature -Name $coreCheckNames.ToArray() -ErrorAction SilentlyContinue)) {
                    if ($f -and $f.Name) {
                        $script:CachedWinFeatures[$f.Name] = [bool]$f.Installed
                    }
                }
            } catch { $null = $_ }
        } elseif (Get-Command Get-WindowsOptionalFeature -ErrorAction SilentlyContinue) {
            try {
                foreach ($of in (Get-WindowsOptionalFeature -Online -ErrorAction SilentlyContinue)) {
                    if ($of -and $of.FeatureName) {
                        $isEn = ($of.State -eq 'Enabled' -or [string]$of.State -eq 'Enabled')
                        $script:CachedWinFeatures[$of.FeatureName] = [bool]$isEn
                    }
                }
                if ($script:CachedWinFeatures.ContainsKey('NetFx3')) {
                    $script:CachedWinFeatures['Net-Framework-Core'] = [bool]$script:CachedWinFeatures['NetFx3']
                }
                if ($script:CachedWinFeatures.ContainsKey('IIS-WebServerRole')) {
                    $script:CachedWinFeatures['Web-Server'] = [bool]$script:CachedWinFeatures['IIS-WebServerRole']
                }
            } catch { $null = $_ }
        } else {
            try {
                $dismListOut = & "$env:windir\System32\dism.exe" /Online /Get-Features /Format:Table /English 2>$null
                foreach ($ln in @($dismListOut)) {
                    if ($ln -match '^\s*([A-Za-z0-9_\-\.]+)\s*\|\s*(Enabled|Disabled|Enable Pending|Disable Pending)\s*$') {
                        $fnName = $matches[1].Trim()
                        $fnState = $matches[2].Trim()
                        $script:CachedWinFeatures[$fnName] = ($fnState -ieq 'Enabled' -or $fnState -ieq 'Enable Pending')
                    }
                }
                if ($script:CachedWinFeatures.ContainsKey('NetFx3')) {
                    $script:CachedWinFeatures['Net-Framework-Core'] = [bool]$script:CachedWinFeatures['NetFx3']
                }
                if ($script:CachedWinFeatures.ContainsKey('IIS-WebServerRole')) {
                    $script:CachedWinFeatures['Web-Server'] = [bool]$script:CachedWinFeatures['IIS-WebServerRole']
                }
            } catch { $null = $_ }
        }
    }
    if (-not $script:CachedWinFeatures.ContainsKey($FeatureName)) {
        if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
            $feat = Get-WindowsFeature -Name $FeatureName -ErrorAction SilentlyContinue
            $script:CachedWinFeatures[$FeatureName] = [bool]($feat -and $feat.Installed)
        } elseif (Get-Command Get-WindowsOptionalFeature -ErrorAction SilentlyContinue) {
            $optName = switch ($FeatureName) {
                'Net-Framework-Core' { 'NetFx3' }
                'Web-Server'         { 'IIS-WebServerRole' }
                default              { $FeatureName }
            }
            $of = Get-WindowsOptionalFeature -Online -FeatureName $optName -ErrorAction SilentlyContinue
            $script:CachedWinFeatures[$FeatureName] = [bool]($of -and ([string]$of.State -eq 'Enabled'))
        } else {
            $optName = switch ($FeatureName) {
                'Net-Framework-Core' { 'NetFx3' }
                'Web-Server'         { 'IIS-WebServerRole' }
                default              { $FeatureName }
            }
            if ($script:CachedWinFeatures.ContainsKey($optName)) {
                $script:CachedWinFeatures[$FeatureName] = [bool]$script:CachedWinFeatures[$optName]
            } else {
                $script:CachedWinFeatures[$FeatureName] = $false
            }
        }
    }
    return [bool]$script:CachedWinFeatures[$FeatureName]
}

function Test-SPOsRolePackageInstalled {
    param([string]$StepKey)
    if ($StepKey -eq "role-adds-dns") {
        $domRoleSt = Get-SPHostDomainState
        $reqAdFeats = if ($domRoleSt.IsDomainJoined -and (-not $domRoleSt.IsDomainController)) {
            @('RSAT-AD-PowerShell', 'RSAT-ADDS')
        } else {
            @('AD-Domain-Services', 'DNS', 'RSAT-AD-PowerShell', 'RSAT-ADDS')
        }
        foreach ($af in $reqAdFeats) {
            if (-not (Get-CachedWindowsFeatureInstalled -FeatureName $af)) {
                return $false
            }
        }
        return $true
    }
    $osForPkg = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } elseif ($initOsBuild -ge 26100) { "WS2025" } elseif ($initOsBuild -ge 20348) { "WS2022" } elseif ($initOsBuild -ge 17763) { "WS2019" } else { "WS2016" }
    $osInfoForPkg = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $osForPkg } else { $null }
    $useDismForPkg = ($osInfoForPkg -and $osInfoForPkg.UseDismFeatures) -or ($osForPkg -in @("WIN7SP1", "WIN81", "WIN10", "WIN11", "WINCLIENT"))
    if (Get-Command Get-SPOsRolePackageDefinitions -ErrorAction SilentlyContinue) {
        $pkgs = @(Get-SPOsRolePackageDefinitions -OsCode $osForPkg -EditionCode (Get-ActiveSpEdition))
        if ($StepKey -eq "install role IIS, WAS, WCF") {
            foreach ($p in $pkgs) {
                $chkList = if ($useDismForPkg -and $p.DismFeatures) {
                    @($p.DismFeatures)
                } elseif ($p.PrimaryCheckFeatures -and $p.PrimaryCheckFeatures.Count -gt 0) {
                    @($p.PrimaryCheckFeatures)
                } else {
                    @($p.WindowsFeatures)
                }
                foreach ($fn in $chkList) {
                    if (-not (Get-CachedWindowsFeatureInstalled -FeatureName $fn)) {
                        return $false
                    }
                }
            }
            return $true
        }
        $matchPkg = $pkgs | Where-Object { $_.Key -ieq $StepKey } | Select-Object -First 1
        if ($matchPkg) {
            $chkList = if ($useDismForPkg -and $matchPkg.DismFeatures) {
                @($matchPkg.DismFeatures)
            } elseif ($matchPkg.PrimaryCheckFeatures -and $matchPkg.PrimaryCheckFeatures.Count -gt 0) {
                @($matchPkg.PrimaryCheckFeatures)
            } else {
                @($matchPkg.WindowsFeatures)
            }
            if ($chkList.Count -eq 0) { return $false }
            foreach ($fn in $chkList) {
                if (-not (Get-CachedWindowsFeatureInstalled -FeatureName $fn)) {
                    return $false
                }
            }
            return $true
        }
    }
    $appSrvOk = (-not $isWS2012R2) -or (Get-CachedWindowsFeatureInstalled -FeatureName 'Application-Server')
    $mediaFoundOk = ($osForPkg -eq "WS2025") -or (Get-CachedWindowsFeatureInstalled -FeatureName 'Server-Media-Foundation')
    return ((Get-CachedWindowsFeatureInstalled -FeatureName 'Web-Server') -and
            (Get-CachedWindowsFeatureInstalled -FeatureName 'Windows-Identity-Foundation') -and
            $appSrvOk -and
            $mediaFoundOk)
}

function Test-CachedHotFixInstalled {
    param([string]$KbId)
    if ($null -eq $script:CachedHotFixSet) {
        $script:CachedHotFixSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        try {
            $qfes = Get-CimInstance -ClassName Win32_QuickFixEngineering -Property HotFixID -ErrorAction SilentlyContinue
            foreach ($q in $qfes) {
                if ($q -and $q.HotFixID) {
                    $null = $script:CachedHotFixSet.Add([string]$q.HotFixID.Trim())
                }
            }
        } catch {
            try {
                foreach ($hf in (Get-HotFix -ErrorAction SilentlyContinue)) {
                    if ($hf -and $hf.HotFixID) {
                        $null = $script:CachedHotFixSet.Add([string]$hf.HotFixID.Trim())
                    }
                }
            } catch { $null = $_ }
        }
        try {
            $cbsPkgBase = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\Packages"
            if (Test-Path -LiteralPath $cbsPkgBase) {
                foreach ($pkgKey in (Get-ChildItem -LiteralPath $cbsPkgBase -ErrorAction SilentlyContinue)) {
                    if ($pkgKey.PSChildName -match '(?i)(KB\d{6,8})') {
                        $kbMatch = $matches[1].ToUpper()
                        $curState = try { (Get-ItemProperty -LiteralPath $pkgKey.PSPath -Name "CurrentState" -ErrorAction SilentlyContinue).CurrentState } catch { $null }
                        # CBS CurrentState: 80=Staged, 96=InstallPending, 112=Installed, 128=Superseded
                        if ($curState -in @(112, 128)) {
                            $null = $script:CachedHotFixSet.Add($kbMatch)
                        }
                    }
                }
            }
        } catch { $null = $_ }
        try {
            $msUpdatesBase = "HKLM:\SOFTWARE\Microsoft\Updates"
            if (Test-Path -LiteralPath $msUpdatesBase) {
                foreach ($prodKey in (Get-ChildItem -LiteralPath $msUpdatesBase -ErrorAction SilentlyContinue)) {
                    if ($prodKey.PSChildName -match '(?i)(KB\d{6,8})') {
                        $null = $script:CachedHotFixSet.Add($matches[1].ToUpper())
                    }
                    foreach ($updSub in (Get-ChildItem -LiteralPath $prodKey.PSPath -ErrorAction SilentlyContinue)) {
                        if ($updSub.PSChildName -match '(?i)(KB\d{6,8})') {
                            $null = $script:CachedHotFixSet.Add($matches[1].ToUpper())
                        }
                    }
                }
            }
        } catch { $null = $_ }
    }
    if ([string]::IsNullOrWhiteSpace($KbId)) { return $false }
    $normalizedKb = if ($KbId -match '^(?i)KB') { $KbId.Trim().ToUpper() } else { "KB$($KbId.Trim().ToUpper())" }
    if ($script:CachedHotFixSet.Contains($normalizedKb)) {
        return $true
    }
    $cleanId = $normalizedKb -replace '^(?i)KB', ''
    $anchoredKbPattern = "(?i)^KB$([regex]::Escape($cleanId))$"
    foreach ($hf in $script:CachedHotFixSet) {
        if ($hf -match $anchoredKbPattern) {
            return $true
        }
    }
    try {
        $cvKey = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -Name "CurrentBuild", "UBR" -ErrorAction SilentlyContinue
        $curBuildNum = if ($cvKey -and $cvKey.CurrentBuild) { [int]$cvKey.CurrentBuild } else { $initOsBuild }
        $curUbr = if ($cvKey -and ($null -ne $cvKey.UBR)) { [int]$cvKey.UBR } else { 0 }
        $clrVer = try {
            $clrPath = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\clr.dll"
            if (Test-Path -LiteralPath $clrPath) {
                $pvRaw = (Get-Item -LiteralPath $clrPath -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                if ($pvRaw -match '(\d+\.\d+\.\d+\.\d+)') { [version]$matches[1] } else { $null }
            } else { $null }
        } catch { $null }
        if ($curBuildNum -eq 7601) {
            if ($normalizedKb -eq "KB4490628" -and $curUbr -ge 24383) { return $true }
            if ($normalizedKb -eq "KB4474419" -and $curUbr -ge 24520) { return $true }
            if ($normalizedKb -eq "KB4536952" -and $curUbr -ge 24542) { return $true }
            if ($normalizedKb -eq "KB4534310" -and $curUbr -ge 24545) { return $true }
            if ($normalizedKb -eq "KB4532941" -and $clrVer -and $clrVer -ge [version]"4.8.4121.0") { return $true }
        }
        elseif ($curBuildNum -eq 9600) {
            if ($normalizedKb -eq "KB2999226" -and ($curUbr -ge 17936 -or (Test-Path -LiteralPath "$env:windir\System32\ucrtbase.dll"))) { return $true }
            if ($normalizedKb -eq "KB5018922" -and $curUbr -ge 20623) { return $true }
            if ($normalizedKb -eq "KB5022352" -and $curUbr -ge 20773) { return $true }
            if ($normalizedKb -eq "KB5020878" -and $clrVer -and $clrVer -ge [version]"4.8.4590.0") { return $true }
            if ($normalizedKb -eq "KB5030329" -and $curUbr -ge 21614) { return $true }
            if ($normalizedKb -eq "KB5031419" -and $curUbr -ge 21620) { return $true }
            if ($normalizedKb -eq "KB5031003" -and $clrVer -and $clrVer -ge [version]"4.8.4682.0") { return $true }
        }
        elseif ($curBuildNum -eq 14393) {
            if ($normalizedKb -eq "KB5005698" -and $curUbr -ge 4648) { return $true }
            if ($normalizedKb -eq "KB5134638" -and $curUbr -ge 9773) { return $true }
            if ($normalizedKb -eq "KB5143581" -and $curUbr -ge 9784) { return $true }
            if ($normalizedKb -eq "KB5137295" -and $clrVer -and $clrVer -ge [version]"4.8.4813.0") { return $true }
        }
        elseif ($curBuildNum -eq 17763) {
            if ($normalizedKb -eq "KB5005112" -and $curUbr -ge 2114) { return $true }
            if ($normalizedKb -eq "KB5143582" -and $curUbr -ge 9625) { return $true }
            if ($normalizedKb -in @("KB5137289", "KB5139772") -and $clrVer -and $clrVer -ge [version]"4.8.4813.0") { return $true }
        }
        elseif ($curBuildNum -in @(19041, 19042, 19043, 19044, 19045)) {
            if ($normalizedKb -eq "KB5066791" -and $curUbr -ge 6456) { return $true }
            if ($normalizedKb -eq "KB5066135" -and $clrVer -and $clrVer -ge [version]"4.8.9310.0") { return $true }
        }
        elseif ($curBuildNum -eq 20348) {
            if ($normalizedKb -eq "KB5143584" -and $curUbr -ge 6019) { return $true }
            if ($normalizedKb -in @("KB5137287", "KB5139776") -and $clrVer -and $clrVer -ge [version]"4.8.4813.0") { return $true }
        }
        elseif ($curBuildNum -ge 26100) {
            if ($normalizedKb -eq "KB5043080" -and $curUbr -ge 1742) { return $true }
            if ($normalizedKb -eq "KB5143580" -and $curUbr -ge 34034) { return $true }
            if ($normalizedKb -eq "KB5143579" -and $curUbr -ge 10251) { return $true }
            if ($normalizedKb -eq "KB5137282" -and $clrVer -and $clrVer -ge [version]"4.8.9366.0") { return $true }
        }
    } catch { $null = $_ }
    return $false
}

$script:CachedCbsTimestamps = $null

function Get-SPCbsPackageInstallSummary {
    if ($null -ne $script:CachedCbsTimestamps) {
        return $script:CachedCbsTimestamps
    }
    $summary = @{
        NetFx3LatestUtc       = [datetime]::MinValue
        DotNetRollupLatestUtc = [datetime]::MinValue
        KbLatestUtc           = @{}
    }
    try {
        $cbsPkgRoot = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\Packages"
        if (Test-Path -LiteralPath $cbsPkgRoot -ErrorAction SilentlyContinue) {
            $minReasonableUtc = New-Object datetime(2015, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
            foreach ($pkgKey in (Get-ChildItem -LiteralPath $cbsPkgRoot -ErrorAction SilentlyContinue)) {
                $pName = [string]$pkgKey.PSChildName
                $isNetFx3 = ($pName -match '(?i)^Microsoft-Windows-NetFx3-(OnDemand|OC)-Package')
                $isDotNetRollup = ($pName -match '(?i)^Package_for_DotNetRollup')
                $kbHit = if ($pName -match '(?i)(KB\d{6,8})') { $matches[1].ToUpper() } else { "" }
                if (-not $isNetFx3 -and -not $isDotNetRollup -and -not $kbHit) { continue }

                $props = Get-ItemProperty -LiteralPath $pkgKey.PSPath -Name "CurrentState", "InstallTimeHigh", "InstallTimeLow" -ErrorAction SilentlyContinue
                if (-not $props -or ($props.CurrentState -notin @(80, 96, 112, 128))) { continue }
                if ($null -eq $props.InstallTimeHigh -or $null -eq $props.InstallTimeLow) { continue }
                $ft = ([int64]$props.InstallTimeHigh -shl 32) -bor ([uint32]$props.InstallTimeLow)
                if ($ft -le 0) { continue }
                $dtUtc = try { [datetime]::FromFileTimeUtc($ft) } catch { [datetime]::MinValue }
                if ($dtUtc -lt $minReasonableUtc) { continue }

                if ($isNetFx3 -and $dtUtc -gt $summary.NetFx3LatestUtc) {
                    $summary.NetFx3LatestUtc = $dtUtc
                }
                if ($isDotNetRollup -and $dtUtc -gt $summary.DotNetRollupLatestUtc) {
                    $summary.DotNetRollupLatestUtc = $dtUtc
                }
                if ($kbHit) {
                    if (-not $summary.KbLatestUtc.ContainsKey($kbHit) -or $dtUtc -gt $summary.KbLatestUtc[$kbHit]) {
                        $summary.KbLatestUtc[$kbHit] = $dtUtc
                    }
                }
            }
        }
    } catch { $null = $_ }
    $script:CachedCbsTimestamps = $summary
    return $summary
}

function Get-SPStateFlagUtc {
    param([string]$FlagPath)
    if ([string]::IsNullOrWhiteSpace($FlagPath) -or (-not (Test-Path -LiteralPath $FlagPath -ErrorAction SilentlyContinue))) {
        return [datetime]::MinValue
    }
    try {
        $raw = [System.IO.File]::ReadAllText($FlagPath, [System.Text.Encoding]::UTF8).Trim()
        $dto = [datetimeoffset]::MinValue
        if ([datetimeoffset]::TryParse($raw, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$dto)) {
            return $dto.UtcDateTime
        }
        return (Get-Item -LiteralPath $FlagPath -ErrorAction SilentlyContinue).LastWriteTimeUtc
    } catch {
        return [datetime]::MinValue
    }
}

function Test-SPUpdateNeedsReapplyAfterFeatures {
    param([string]$KbId)
    if ([string]::IsNullOrWhiteSpace($KbId)) { return $false }
    $kbNorm = if ($KbId -match '^(?i)KB') { $KbId.Trim().ToUpper() } else { "KB$($KbId.Trim().ToUpper())" }

    # Dedicated .NET 3.5 / .NET 3.5 & 4.8 / 4.8.1 rollups across all supported Windows OS versions (Win7 SP1 .. WS2025 / Win11)
    $dotNet35Rollups = @("KB5029915", "KB5020862", "KB4532945", "KB5137289", "KB5139772", "KB5066135", "KB5137287", "KB5139776", "KB5137282")
    $osRollupsWithNet35 = @("KB5143581") # WS2016 OS LCU carries .NET 3.5 payloads
    $legacyOsRollupsForAdds = @("KB5031419", "KB5143581") # WS2012R2 / WS2016 OS rollups after AD DS/DNS role install

    $isDedicatedNet35Kb = ($dotNet35Rollups -contains $kbNorm)
    $isAnyNet35Kb = ($isDedicatedNet35Kb -or ($osRollupsWithNet35 -contains $kbNorm))
    $isLegacyAddsKb = ($legacyOsRollupsForAdds -contains $kbNorm)

    if (-not $isAnyNet35Kb -and -not $isLegacyAddsKb) {
        return $false
    }

    if ($isDedicatedNet35Kb) {
        # Never mark a .NET 3.5 / 3.5&4.8 rollup as APPLIED BY SYSTEM before .NET Framework 3.5 is even enabled
        if (-not (Get-CachedWindowsFeatureInstalled -FeatureName 'Net-Framework-Core')) {
            return $true
        }
    }

    $cbsSum = Get-SPCbsPackageInstallSummary
    $kbUtc = if ($cbsSum.KbLatestUtc.ContainsKey($kbNorm)) { $cbsSum.KbLatestUtc[$kbNorm] } else { [datetime]::MinValue }
    if ($kbUtc -eq [datetime]::MinValue -and $isDedicatedNet35Kb -and $cbsSum.DotNetRollupLatestUtc -gt [datetime]::MinValue) {
        $kbUtc = $cbsSum.DotNetRollupLatestUtc
    }

    if ($isAnyNet35Kb) {
        $doneFile35 = if ($StateDir) { Join-Path $StateDir "dotnet35_reapplied_$kbNorm.done" } else { "" }
        $doneUtc35  = Get-SPStateFlagUtc -FlagPath $doneFile35
        $flagFile35 = if ($StateDir) { Join-Path $StateDir "netfx35_reapply_dotnet_cu.flag" } else { "" }
        $flagUtc35  = Get-SPStateFlagUtc -FlagPath $flagFile35

        # 1. Explicit marker written when enable-netfx35 newly enabled .NET 3.5 during this deployment
        if ($flagUtc35 -gt [datetime]::MinValue -and $doneUtc35 -lt $flagUtc35) {
            if ($kbUtc -eq [datetime]::MinValue -or $kbUtc -lt $flagUtc35.AddMinutes(-2)) {
                return $true
            }
        }

        # 2. CBS timestamp check: catches .NET 3.5 enabled after the .NET CU even outside sp-installer
        if ($isDedicatedNet35Kb -and $cbsSum.NetFx3LatestUtc -gt [datetime]::MinValue -and $kbUtc -gt [datetime]::MinValue) {
            if ($cbsSum.NetFx3LatestUtc -gt $kbUtc.AddMinutes(2) -and $doneUtc35 -lt $cbsSum.NetFx3LatestUtc) {
                return $true
            }
        }
    }

    if ($isLegacyAddsKb) {
        $doneFileAd = if ($StateDir) { Join-Path $StateDir "adds_reapplied_$kbNorm.done" } else { "" }
        $doneUtcAd  = Get-SPStateFlagUtc -FlagPath $doneFileAd
        $flagFileAd = if ($StateDir) { Join-Path $StateDir "adds_reapply_os_rollup.flag" } else { "" }
        $flagUtcAd  = Get-SPStateFlagUtc -FlagPath $flagFileAd
        if ($flagUtcAd -gt [datetime]::MinValue -and $doneUtcAd -lt $flagUtcAd) {
            if ($kbUtc -eq [datetime]::MinValue -or $kbUtc -lt $flagUtcAd.AddMinutes(-2)) {
                return $true
            }
        }
    }

    return $false
}

function Complete-SPUpdateReapplyMarker {
    param([string]$KbId)
    if ([string]::IsNullOrWhiteSpace($KbId) -or [string]::IsNullOrWhiteSpace($StateDir)) { return }
    $kbNorm = if ($KbId -match '^(?i)KB') { $KbId.Trim().ToUpper() } else { "KB$($KbId.Trim().ToUpper())" }
    $nowIso = [datetime]::UtcNow.ToString("o")
    try {
        if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
        }
        if ($kbNorm -in @("KB5029915", "KB5020862", "KB4532945", "KB5137289", "KB5139772", "KB5066135", "KB5137287", "KB5139776", "KB5137282", "KB5143581")) {
            [System.IO.File]::WriteAllText((Join-Path $StateDir "dotnet35_reapplied_$kbNorm.done"), $nowIso, [System.Text.Encoding]::UTF8)
            $flag35 = Join-Path $StateDir "netfx35_reapply_dotnet_cu.flag"
            if (Test-Path -LiteralPath $flag35 -ErrorAction SilentlyContinue) {
                Remove-Item -LiteralPath $flag35 -Force -ErrorAction SilentlyContinue
            }
        }
        if ($kbNorm -in @("KB5031419", "KB5143581")) {
            [System.IO.File]::WriteAllText((Join-Path $StateDir "adds_reapplied_$kbNorm.done"), $nowIso, [System.Text.Encoding]::UTF8)
            $flagAd = Join-Path $StateDir "adds_reapply_os_rollup.flag"
            if (Test-Path -LiteralPath $flagAd -ErrorAction SilentlyContinue) {
                Remove-Item -LiteralPath $flagAd -Force -ErrorAction SilentlyContinue
            }
        }
    } catch { $null = $_ }
    $script:CachedCbsTimestamps = $null
    $script:CachedHotFixSet = $null
}

function Invoke-SPFinalUpdateStatusAudit {
    $isPl = ($script:CurrentSelectedLanguage -like "pl*")
    try {
        $cvAud = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion" -ErrorAction SilentlyContinue
        $osProdAud = if ($cvAud -and $cvAud.ProductName) { [string]$cvAud.ProductName } else { "Windows" }
        $osBldAud  = if ($cvAud -and $cvAud.CurrentBuild) { [string]$cvAud.CurrentBuild } else { [string]$initOsBuild }
        $osUbrAud  = if ($cvAud -and ($null -ne $cvAud.UBR)) { ".$($cvAud.UBR)" } else { "" }

        $hasNet35Aud = Get-CachedWindowsFeatureInstalled -FeatureName 'Net-Framework-Core'
        $ndp4Aud = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full" -ErrorAction SilentlyContinue
        $ndp4VerAud = if ($ndp4Aud -and $ndp4Aud.Version) { [string]$ndp4Aud.Version } else { "N/A" }

        $sqlVerAud = "remote / not installed locally"
        try {
            $sqlInstAud = (Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
            if ($sqlInstAud) {
                $sqlExeAud = "$env:ProgramFiles\Microsoft SQL Server\$sqlInstAud\MSSQL\Binn\sqlservr.exe"
                if (Test-Path -LiteralPath $sqlExeAud) {
                    $sqlVerAud = (Get-Item -LiteralPath $sqlExeAud -ErrorAction SilentlyContinue).VersionInfo.ProductVersion
                } else {
                    $sqlVerAud = $sqlInstAud
                }
            }
        } catch { $null = $_ }

        $edAud = Get-ActiveSpEdition
        $spHiveAud = if ($edAud -in @("SPF2010", "SPS2010")) { "14" } elseif ($edAud -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
        $spVerAud = "N/A"
        try {
            $spDllAud = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveAud\ISAPI\Microsoft.SharePoint.dll"
            if (Test-Path -LiteralPath $spDllAud) {
                $dllVerAud = (Get-Item -LiteralPath $spDllAud -ErrorAction SilentlyContinue).VersionInfo.FileVersion
                if (-not [string]::IsNullOrWhiteSpace($dllVerAud)) { $spVerAud = $dllVerAud.Trim() }
            }
            if ($spVerAud -eq "N/A") {
                $wssRegAud = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHiveAud.0\WSS" -ErrorAction SilentlyContinue
                if ($wssRegAud -and $wssRegAud.BuildVersion) {
                    $spVerAud = [string]$wssRegAud.BuildVersion
                } else {
                    foreach ($arpAud in @(
                        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office$spHiveAud.OSERVER",
                        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office$spHiveAud.WSS"
                    )) {
                        if (Test-Path -LiteralPath $arpAud) {
                            $dvAud = (Get-ItemProperty -LiteralPath $arpAud -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
                            if ($dvAud) { $spVerAud = [string]$dvAud; break }
                        }
                    }
                }
            }
        } catch { $null = $_ }

        if ($isPl) {
            Write-InstallLog ("[UPDATE-AUDIT] Podsumowanie baz offline: OS={0} (Build {1}{2}) | .NET 3.5={3}, .NET 4.x={4} | SQL={5} | SharePoint={6} (Hive {7}, Build {8})." -f $osProdAud, $osBldAud, $osUbrAud, $hasNet35Aud, $ndp4VerAud, $sqlVerAud, $edAud, $spHiveAud, $spVerAud) "Info"
            Write-InstallLog "[UPDATE-AUDIT] Zastosowano pakiety offline z katalogu sp-installer. Komponenty instalowane po aktualizacjach OS (SQL Server, VC++, SharePoint, SSMS) moga miec dodatkowe poprawki online w Windows/Microsoft Update." "Info"
            Write-InstallLog "[UPDATE-AUDIT] Sprawdzanie dostepnosci dodatkowych aktualizacji w Windows/Microsoft Update (tylko odczyt, limit 25s)..." "Info"
        } else {
            Write-InstallLog ("[UPDATE-AUDIT] Offline baseline summary: OS={0} (Build {1}{2}) | .NET 3.5={3}, .NET 4.x={4} | SQL={5} | SharePoint={6} (Hive {7}, Build {8})." -f $osProdAud, $osBldAud, $osUbrAud, $hasNet35Aud, $ndp4VerAud, $sqlVerAud, $edAud, $spHiveAud, $spVerAud) "Info"
            Write-InstallLog "[UPDATE-AUDIT] Offline packages from the sp-installer catalog have been applied. Components installed after OS updates (SQL Server, VC++, SharePoint, SSMS) may still have additional online updates in Windows/Microsoft Update." "Info"
            Write-InstallLog "[UPDATE-AUDIT] Checking Windows/Microsoft Update for additional online updates (read-only, 25s timeout)..." "Info"
        }

        # Guard: if wuauserv is explicitly Disabled (e.g., GPO / air-gapped server), report cleanly as Info without modifying service config
        $wuSvcAud = Get-WmiObject -Class Win32_Service -Filter "Name='wuauserv'" -ErrorAction SilentlyContinue
        if ($wuSvcAud -and ([string]$wuSvcAud.StartMode -ieq "Disabled")) {
            $msgDis = if ($isPl) {
                "[UPDATE-AUDIT] Usluga Windows Update (wuauserv) jest wylaczona (Disabled) - pominieto sprawdzenie online. Przed wdrozeniem produkcyjnym uruchom Windows/Microsoft Update recznie."
            } else {
                "[UPDATE-AUDIT] Windows Update service (wuauserv) is Disabled - skipped online check. Run Windows/Microsoft Update manually before production handover."
            }
            Write-InstallLog $msgDis "Info"
            return
        }

        $tmpAudScript = Join-Path $env:TEMP ("sp_wu_audit_" + [guid]::NewGuid().ToString("N") + ".ps1")
        $tmpAudOut    = Join-Path $env:TEMP ("sp_wu_audit_" + [guid]::NewGuid().ToString("N") + ".txt")
        $wuProbeCode = @'
$ErrorActionPreference = 'Stop'
try {
    $sess = New-Object -ComObject Microsoft.Update.Session
    $searcher = $sess.CreateUpdateSearcher()
    $searcher.Online = $true
    $res = $searcher.Search("IsInstalled=0 and IsHidden=0 and Type='Software'")
    $cnt = $res.Updates.Count
    Write-Output "WU_OK|$cnt"
    $maxShow = [Math]::Min($cnt, 10)
    for ($i = 0; $i -lt $maxShow; $i++) {
        $u = $res.Updates.Item($i)
        $kbs = @()
        try {
            for ($k = 0; $k -lt $u.KBArticleIDs.Count; $k++) { $kbs += ("KB" + $u.KBArticleIDs.Item($k)) }
        } catch {}
        $kbTag = if ($kbs.Count -gt 0) { " [" + ($kbs -join ", ") + "]" } else { "" }
        Write-Output ("WU_ITEM|" + $u.Title + $kbTag)
    }
} catch {
    $msg = ($_.Exception.Message -replace "\r?\n", " ").Trim()
    Write-Output "WU_COMM_INFO|$msg"
}
'@
        try {
            [System.IO.File]::WriteAllText($tmpAudScript, $wuProbeCode, [System.Text.Encoding]::UTF8)
            $pWu = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $tmpAudScript) -WindowStyle Hidden -RedirectStandardOutput $tmpAudOut -PassThru
            $wuStart = [datetime]::Now
            $wuTimedOut = $false
            while (-not $pWu.HasExited) {
                if ((([datetime]::Now) - $wuStart).TotalSeconds -ge 25) {
                    $wuTimedOut = $true
                    try { $pWu.Kill() } catch { $null = $_ }
                    break
                }
                Wait-SPGuiResponsive -Milliseconds 200
            }

            if ($wuTimedOut) {
                $msgTo = if ($isPl) {
                    "[UPDATE-AUDIT] Przekroczono limit czasu polaczenia (25s) z Windows/Microsoft Update (serwer offline, proxy lub wolne lacze). Pominieto sprawdzenie online - przed produkcja uruchom Windows Update recznie."
                } else {
                    "[UPDATE-AUDIT] Timed out (25s) contacting Windows/Microsoft Update (offline server, proxy, or slow connection). Skipped online check - run Windows Update manually before production handover."
                }
                Write-InstallLog $msgTo "Info"
            } elseif (Test-Path -LiteralPath $tmpAudOut -ErrorAction SilentlyContinue) {
                $wuLines = @([System.IO.File]::ReadAllLines($tmpAudOut, [System.Text.Encoding]::UTF8))
                $okHeader = $wuLines | Where-Object { $_ -like "WU_OK|*" } | Select-Object -First 1
                $commLine = $wuLines | Where-Object { $_ -like "WU_COMM_INFO|*" } | Select-Object -First 1
                if ($okHeader) {
                    $pendCnt = [int](($okHeader -split '\|', 2)[1])
                    if ($pendCnt -eq 0) {
                        $msgZero = if ($isPl) {
                            "[UPDATE-AUDIT] Windows/Microsoft Update: brak dodatkowych oczekujacych aktualizacji online (0)."
                        } else {
                            "[UPDATE-AUDIT] Windows/Microsoft Update: 0 additional pending online updates found."
                        }
                        Write-InstallLog $msgZero "Success"
                    } else {
                        $msgSome = if ($isPl) {
                            "[UPDATE-AUDIT] Windows/Microsoft Update wykryl $pendCnt dodatkowych aktualizacji online (np. GDR/Security dla OS, SQL, VC++ lub SharePoint - do przegladu przed produkcja):"
                        } else {
                            "[UPDATE-AUDIT] Windows/Microsoft Update detected $pendCnt additional online update(s) (e.g. GDR/Security for OS, SQL, VC++, or SharePoint - review before production):"
                        }
                        Write-InstallLog $msgSome "Info"
                        foreach ($itemLn in ($wuLines | Where-Object { $_ -like "WU_ITEM|*" })) {
                            $titlePart = ($itemLn -split '\|', 2)[1]
                            Write-InstallLog "  -> $titlePart" "Info"
                        }
                        if ($pendCnt -gt 10) {
                            $moreMsg = if ($isPl) { "  -> ... oraz $($pendCnt - 10) kolejnych aktualizacji." } else { "  -> ... and $($pendCnt - 10) more update(s)." }
                            Write-InstallLog $moreMsg "Info"
                        }
                    }
                } else {
                    $commReason = if ($commLine) { ($commLine -split '\|', 2)[1] } else { "no response from Windows Update Agent" }
                    $msgComm = if ($isPl) {
                        "[UPDATE-AUDIT] Brak komunikacji z Windows/Microsoft Update (serwer offline, ograniczenie sieci/WSUS lub brak polaczenia: $commReason). Pominieto sprawdzenie online - przed produkcja uruchom Windows Update recznie."
                    } else {
                        "[UPDATE-AUDIT] Could not communicate with Windows/Microsoft Update (offline server, network/WSUS restriction, or unavailable endpoint: $commReason). Skipped online check - run Windows Update manually before production handover."
                    }
                    Write-InstallLog $msgComm "Info"
                }
            } else {
                $msgNoOut = if ($isPl) {
                    "[UPDATE-AUDIT] Nie uzyskano odpowiedzi z uslugi Windows Update - pominieto sprawdzenie online."
                } else {
                    "[UPDATE-AUDIT] No response received from Windows Update service - skipped online check."
                }
                Write-InstallLog $msgNoOut "Info"
            }
        } finally {
            foreach ($tfAud in @($tmpAudScript, $tmpAudOut)) {
                if (Test-Path -LiteralPath $tfAud -ErrorAction SilentlyContinue) {
                    Remove-Item -LiteralPath $tfAud -Force -ErrorAction SilentlyContinue
                }
            }
        }
    } catch {
        # Strictly Info (never Error/Warning) for any unexpected audit/communication issue
        $safeAudErr = ($_.Exception.Message -replace "\r?\n", " ").Trim()
        $msgFallback = if ($isPl) {
            "[UPDATE-AUDIT] Pominieto sprawdzenie online Windows/Microsoft Update ($safeAudErr)."
        } else {
            "[UPDATE-AUDIT] Skipped online Windows/Microsoft Update check ($safeAudErr)."
        }
        Write-InstallLog $msgFallback "Info"
    }
}

function Get-SP2013CultureHexLcid {
    param([string]$Culture)
    if ([string]::IsNullOrWhiteSpace($Culture)) { return $null }
    $cNorm = $Culture.Trim().ToLower()
    # SharePoint 2010/2013 (Hive 14-15) MSI ProductCodes use legacy Serbian CS LCIDs (081A=2074, 0C1A=3098).
    $explicitMap = @{
        "sr-latn-cs" = "081A"
        "sr-cyrl-cs" = "0C1A"
        "sr-latn-rs" = "081A"
        "sr-cyrl-rs" = "0C1A"
        "bs-latn-ba" = "141A"
        "az-latn-az" = "042C"
        "zh-cn"      = "0804"
        "zh-tw"      = "0404"
        "pt-br"      = "0416"
        "pt-pt"      = "0816"
        "nb-no"      = "0414"
        "nn-no"      = "0814"
    }
    if ($explicitMap.ContainsKey($cNorm)) { return $explicitMap[$cNorm] }
    try {
        $lcidInt = [System.Globalization.CultureInfo]::GetCultureInfo($cNorm).LCID
        if ($lcidInt -gt 0) {
            return ("{0:X4}" -f $lcidInt)
        }
    } catch { $null = $_ }
    return $null
}

function Test-SP2013CultureSp1Mark2Complete {
    param(
        [string]$Culture,
        [switch]$IncludeCoreShared
    )
    $minCoreSp1Ver = [version]"15.0.4571.1500"
    if ($IncludeCoreShared) {
        $coreSharedKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-107F-0000-1000-0000000FF1CE}"
        if (Test-Path -LiteralPath $coreSharedKey) {
            $vStr = [string](Get-ItemProperty -LiteralPath $coreSharedKey -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
            $vParsed = try { [version]$vStr } catch { $null }
            if (-not $vParsed -or $vParsed -lt $minCoreSp1Ver) { return $false }
        }
    }
    $edSp1Chk = Get-ActiveSpEdition
    $cultLowChk = if ($Culture) { $Culture.Trim().ToLower() } else { "" }
    $hasLpMark2 = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
        Test-SP2013CultureHasLpSp1Mark2 -EditionCode $edSp1Chk -Culture $cultLowChk
    } else {
        -not ($edSp1Chk -in @("SPF2013", "SPS2013") -and $cultLowChk -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
    }
    $minMuiSp1Ver = if ($hasLpMark2) { [version]"15.0.4571.1500" } else { [version]"15.0.4569.1500" }
    $hexLcid = Get-SP2013CultureHexLcid -Culture $Culture
    if ($hexLcid) {
        $muiSharedKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1080-$hexLcid-1000-0000000FF1CE}"
        if (Test-Path -LiteralPath $muiSharedKey) {
            $vStrMui = [string](Get-ItemProperty -LiteralPath $muiSharedKey -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
            $vParsedMui = try { [version]$vStrMui } catch { $null }
            if (-not $vParsedMui -or $vParsedMui -lt $minMuiSp1Ver) { return $false }
        }
    }
    return $true
}

function Get-ProgressStepState {
    param([string]$StepKey)

    if ($StepKey -like "prep-*") {
        if ($script:GUIController) {
            $prepSt = $script:GUIController.GetPrepStepState($StepKey)
            if ($prepSt) { return $prepSt }
        }
        $baseCultSt = if ($script:BaseSpLanguage) { $script:BaseSpLanguage.ToLower() } else { "en-us" }
        $cultDirSt = ConvertTo-SpCultureFolderName -Culture $baseCultSt
        $edNow = Get-ActiveSpEdition
        switch -Wildcard ($StepKey) {
            "prep-7zip"           { if (Test-Path (Resolve-InstallPath "InstallersUnpacked\7zip\7z.exe")) { return @{ Status = "ok"; Reason = "" } }; break }
            "prep-ulsviewer"      { if (Test-Path (Resolve-InstallPath "InstallersUnpacked\ulsviewer.exe")) { return @{ Status = "ok"; Reason = "" } }; break }
            "prep-sqlncli"        {
                $snacCheck = if ($edNow -in @("SPF2010", "SPS2010")) { "InstallersUnpacked\sqlncli_2008r2.msi" } else { "InstallersUnpacked\sqlncli.msi" }
                if (Test-Path (Resolve-InstallPath $snacCheck)) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-sync"           { if (Test-Path (Resolve-InstallPath "InstallersUnpacked\Synchronization.msi")) { return @{ Status = "ok"; Reason = "" } }; break }
            "prep-msipc"          { if (Test-Path (Resolve-InstallPath "InstallersUnpacked\setup_msipc.msi")) { return @{ Status = "ok"; Reason = "" } }; break }
            "prep-filterpack-2010"{ if ((Test-Path (Resolve-InstallPath "InstallersUnpacked\FilterPack.msi")) -and (Test-Path (Resolve-InstallPath "InstallersUnpacked\FilterPk.cab"))) { return @{ Status = "ok"; Reason = "" } }; break }
            "prep-sql-installer" {
                $sqlProfSt = if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
                    (Get-SPPipelineExceptionMatrix -EditionCode $edNow -OsCode $initOsCode -ModeInput $script:CurrentSelectedModeNumber).SqlProfile
                } else { $null }
                $unpDirSt = if ($sqlProfSt -and $sqlProfSt.UnpackedFolder) { $sqlProfSt.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
                if (Test-Path (Resolve-InstallPath "InstallersUnpacked\$unpDirSt\SETUP.EXE")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-sp-core"        {
                if (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\setup.exe")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-sp-sp1-mark2"   {
                if ($edNow -eq "SPS2010") {
                    if ((Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\oserversp-x-none.msp")) -or (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\wss-x-none.msp"))) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                } else {
                    if (((Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\coreserversp-x-none.msp")) -or (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\oserversp-x-none.msp"))) -and
                        ((Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\coreservermuisp-$baseCultSt.msp")) -or (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\oservermuisp-$baseCultSt.msp")))) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                }
                break
            }
            "prep-wsssetup"       {
                if (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\wsssetup.dll")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-svrsetup"       {
                if (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirSt\updates\svrsetup.dll")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-sp2010-cu-cabs" {
                if (Test-Path (Resolve-InstallPath "InstallersUnpacked\SP2010_CU_cabs\wss-x-none.msp")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-lp-sp1-mark2-*" {
                $lpC = ($StepKey -replace '^prep-lp-sp1-mark2-', '').ToLower()
                $lpFolder = if ($edNow -eq "SPS2013") { "svr_lpk_sp1_x64_$lpC" } else { "spf_lpk_sp1_x64_$lpC" }
                $hasLpMark2Now = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
                    Test-SP2013CultureHasLpSp1Mark2 -EditionCode $edNow -Culture $lpC
                } else {
                    -not ($edNow -in @("SPF2013", "SPS2013") -and $lpC -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
                }
                if (-not $hasLpMark2Now) {
                    if (Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolder\setup.exe")) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                }
                if ((Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolder\updates\wssloc-x-none.msp")) -or
                    (Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolder\updates\coreserverloc-x-none.msp")) -or
                    (Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolder\updates\coreservermuisp-$lpC.msp")) -or
                    (Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolder\updates\osmuisp-$lpC.msp"))) {
                    return @{ Status = "ok"; Reason = "" }
                }
                $lpUpdResolved = Resolve-InstallPath "InstallersUnpacked\$lpFolder\updates"
                if ($lpUpdResolved -and (Test-Path -LiteralPath $lpUpdResolved) -and @(Get-ChildItem -LiteralPath $lpUpdResolved -Filter "*.msp" -File -ErrorAction SilentlyContinue).Count -gt 0) {
                    return @{ Status = "ok"; Reason = "" }
                }
                break
            }
            "prep-lp-*" {
                $lpC = ($StepKey -replace '^prep-lp-', '').ToLower()
                $lpFolderSt = switch ($edNow) {
                    "SPF2010" { "spf2010_lpk_sp2_x64_$lpC" }
                    "SPS2010" { "sps2010_lpk_sp2_x64_$lpC" }
                    "SPS2013" { "svr_lpk_sp1_x64_$lpC" }
                    "SPS2016" { "sps2016_lpk_x64_$lpC" }
                    "SPS2019" { "sps2019_lpk_x64_$lpC" }
                    "SPSSE"   { "spsse_lpk_x64_$lpC" }
                    default   { "spf_lpk_sp1_x64_$lpC" }
                }
                if (Test-Path (Resolve-InstallPath "InstallersUnpacked\$lpFolderSt\setup.exe")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
            "prep-proofing-cabs" {
                if (Test-Path (Resolve-InstallPath "InstallersUnpacked\KB2920730_cabs\svrproof-en-us.msp")) { return @{ Status = "ok"; Reason = "" } }
                break
            }
        }
        return @{ Status = "TODO"; Reason = "" }
    }

    $saved = if ($script:ProgressState.ContainsKey($StepKey)) {
        $script:ProgressState[$StepKey]
    } else {
        $null
    }
    if ($saved -and $saved.Status -eq "skipped") {
        return $saved
    }

    if ($StepKey -like "restart-after-*") {
        if ($saved -and $saved.Status -eq "ok" -and -not (Test-PendingRebootState).IsPending) {
            return $saved
        }
        $parentId = $StepKey -replace '^restart-after-', ''
        if ($parentId -and $parentId -ne $StepKey) {
            $parentSt = Get-ProgressStepState -StepKey $parentId
            if ($parentSt -and $parentSt.Status -eq "applied_by_system" -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "applied_by_system"; Reason = $parentSt.Reason }
            }
        }
        return @{ Status = "TODO"; Reason = "" }
    }

    if ($saved -and $saved.Status -eq "ok") {
        # For reboot-check-* always dynamically verify whether conditions and no pending reboot are satisfied
        if ($StepKey -notlike "reboot-check-*") {
            $rebootNow = (Test-PendingRebootState).IsPending
            if (-not $rebootNow) {
                # After a completed reboot, verify that the package/feature is actually present in the system (protection against Windows Update rollback)
                if ($StepKey -eq "enable-netfx35" -and -not (Get-CachedWindowsFeatureInstalled -FeatureName 'Net-Framework-Core')) {
                    return @{ Status = "TODO"; Reason = ".NET 3.5 missing after reboot (rollback detected)" ; RollbackDetected = $true }
                }
                if ($StepKey -eq "install-netfx48") {
                    $rk48 = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
                    if (-not ($rk48 -and $rk48.PSObject.Properties['Release'] -and ([int]$rk48.Release -ge 528040))) {
                        return @{ Status = "TODO"; Reason = ".NET 4.8 missing after reboot (rollback detected)"; RollbackDetected = $true }
                    }
                }
                if ($StepKey -like "role-*") {
                    if (-not (Test-SPOsRolePackageInstalled -StepKey $StepKey)) {
                        return @{ Status = "TODO"; Reason = "Incomplete Windows Server role package ($StepKey)" }
                    }
                }
                if ($StepKey -match '^kb\d+$' -and $StepKey -notin @("kb2880555", "kb2920730", "kb3191564")) {
                    $kbId = $StepKey.ToUpper()
                    if (-not (Test-CachedHotFixInstalled -KbId $kbId)) {
                        return @{ Status = "TODO"; Reason = "Update $kbId was rolled back during restart (Windows Update Rollback)"; RollbackDetected = $true }
                    }
                }
                if ($StepKey -in @("sp-install", "sp-install-standalone", "sp-install-farm")) {
                    $edChk = Get-ActiveSpEdition
                    $edInfoChk = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edChk } else { $null }
                    $spHiveVer = if ($edInfoChk -and $edInfoChk.HiveVersion) { [string]$edInfoChk.HiveVersion } elseif ($edChk -in @("SPF2010", "SPS2010")) { "14" } elseif ($edChk -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
                    $hasPsCfg = Test-Path "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveVer\BIN\psconfig.exe"
                    $hasOserverArp = if ($edChk -eq "SPS2010") {
                        Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSERVER"
                    } elseif ($edChk -eq "SPS2013") {
                        Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSERVER"
                    } elseif ($edChk -in @("SPS2016", "SPS2019", "SPSSE")) {
                        Test-SPOffice16EditionInstalled -EditionCode $edChk
                    } else {
                        $true
                    }
                    if (-not ($hasPsCfg -and $hasOserverArp)) {
                        return @{ Status = "TODO"; Reason = "SharePoint is not installed" }
                    }
                    if ($edChk -in @("SPF2013", "SPS2013")) {
                        $baseCultChk = if ($script:BaseSpLanguage) { $script:BaseSpLanguage.ToLower() } else { "en-us" }
                        if (-not (Test-SP2013CultureSp1Mark2Complete -Culture $baseCultChk -IncludeCoreShared)) {
                            return @{ Status = "TODO"; Reason = "Incomplete SharePoint 2013 SP1 Mark 2 patch ($baseCultChk)" }
                        }
                    }
                }
                if ($StepKey -like "lp-install-*") {
                    $lpChkCult = ($StepKey -replace '^lp-install-', '').ToLower()
                    $edChkLp = Get-ActiveSpEdition
                    if ($edChkLp -eq "SPS2010") {
                        if (-not ((Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSERVER") -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSMui.$lpChkCult"))) {
                            return @{ Status = "TODO"; Reason = "Language Pack $lpChkCult is not installed" }
                        }
                    } elseif ($edChkLp -eq "SPF2013") {
                        $baseCultLpChk = if ($script:BaseSpLanguage) { $script:BaseSpLanguage.ToLower() } else { "en-us" }
                        if ($lpChkCult -ne $baseCultLpChk) {
                            $hexLpChk = Get-SP2013CultureHexLcid -Culture $lpChkCult
                            $hasSpfLp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.wsslpk.$lpChkCult") -or
                                        ($hexLpChk -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1119-$hexLpChk-1000-0000000FF1CE}"))
                            if (-not $hasSpfLp) {
                                return @{ Status = "TODO"; Reason = "Language Pack $lpChkCult is not installed" }
                            }
                        }
                        if (-not (Test-SP2013CultureSp1Mark2Complete -Culture $lpChkCult)) {
                            return @{ Status = "TODO"; Reason = "Incomplete Language Pack SP1 Mark 2 patch ($lpChkCult)" }
                        }
                    } elseif ($edChkLp -eq "SPS2013") {
                        $hexSpsLpChk = Get-SP2013CultureHexLcid -Culture $lpChkCult
                        $hasSpsLp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSMui.$lpChkCult") -or
                                    ($hexSpsLpChk -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1112-$hexSpsLpChk-1000-0000000FF1CE}"))
                        if (-not ((Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSERVER") -and $hasSpsLp)) {
                            return @{ Status = "TODO"; Reason = "Language Pack $lpChkCult is not installed" }
                        }
                        if (-not (Test-SP2013CultureSp1Mark2Complete -Culture $lpChkCult)) {
                            return @{ Status = "TODO"; Reason = "Incomplete Language Pack SP1 Mark 2 patch ($lpChkCult)" }
                        }
                    } elseif ($edChkLp -in @("SPS2016", "SPS2019", "SPSSE")) {
                        $lpArpCult16 = switch ($lpChkCult) {
                            "sr-cyrl-cs" { "sr-cyrl-rs" }
                            "sr-latn-cs" { "sr-latn-rs" }
                            default      { $lpChkCult }
                        }
                        $hasLp16Arp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSMui.$lpChkCult") -or
                                      (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSMui.$lpArpCult16")
                        if (-not ((Test-SPOffice16EditionInstalled -EditionCode $edChkLp) -and $hasLp16Arp)) {
                            return @{ Status = "TODO"; Reason = "Language Pack $lpChkCult is not installed" }
                        }
                    }
                }
            }
            return $saved
        }
    }

    # Dynamic system state check for automatic detection of completed stages
    switch ($StepKey) {
        "enable-netfx35" {
            if (Get-CachedWindowsFeatureInstalled -FeatureName 'Net-Framework-Core') {
                $stCode = if ($saved -and $saved.Status -eq "ok") { "ok" } else { "applied_by_system" }
                return @{ Status = $stCode; Reason = "" }
            }
        }
        "install-netfx48" {
            $regKey = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
            if ($regKey -and $regKey.PSObject.Properties['Release'] -and ([int]$regKey.Release -ge 528040)) {
                $stCode = if ($saved -and $saved.Status -eq "ok") { "ok" } elseif ($initOsBuild -ge 18362) { "applied_by_system" } else { "ok" }
                return @{ Status = $stCode; Reason = "" }
            }
        }
        "kb3191564" {
            if (($PSVersionTable.PSVersion.Major -gt 5) -or ($PSVersionTable.PSVersion.Major -eq 5 -and $PSVersionTable.PSVersion.Minor -ge 1) -or (Test-CachedHotFixInstalled -KbId "KB3191564")) {
                $stCode = if ($saved -and $saved.Status -eq "ok") { "ok" } elseif ($initOsBuild -ge 14393) { "applied_by_system" } else { "ok" }
                return @{ Status = $stCode; Reason = "" }
            }
        }
        "prereq-sqlncli" {
            if (Test-Path "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SQLNCLI11") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-odbc11" {
            if ((Test-Path "HKLM:\SOFTWARE\ODBC\ODBCINST.INI\ODBC Driver 11 for SQL Server") -or (Test-Path "$env:windir\System32\msodbcsql11.dll")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-vcredist2012" {
            if (Test-Path "$env:windir\System32\msvcr110.dll") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        { $_ -in @("prereq-vcredist-v14", "prereq-vcredist2015-2022", "prereq-vcredist2015", "prereq-vcredist2017", "prereq-vcredist2015-2019") } {
            $vcReg = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64" -ErrorAction SilentlyContinue
            if ($vcReg -and $vcReg.Installed -eq 1 -and (([int]$vcReg.Major -gt 14) -or ([int]$vcReg.Major -eq 14 -and [int]$vcReg.Minor -ge 52))) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-sqlncli-2008r2" {
            $snac10Ver = Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SQLNCLI10\CurrentVersion" -ErrorAction SilentlyContinue
            if ($snac10Ver -and $snac10Ver.Version -and ([version]$snac10Ver.Version -ge [version]"10.50.6537.0")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-sqlclr-2008r2" {
            if ((Test-Path "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SQLSysClrTypes\CurrentVersion") -or (Test-Path "$env:windir\assembly\GAC_MSIL\Microsoft.SqlServer.Types")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-adomd-2008r2" {
            if (Test-Path "$env:ProgramFiles\Microsoft.NET\ADOMD.NET\100") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-filterpack-2010" {
            if (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Filters\offfiltx.dll") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-mschart" {
            if (Test-Path "$env:windir\assembly\GAC_MSIL\System.Web.DataVisualization") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-speech-2010" {
            if ((Test-Path "$env:CommonProgramFiles\Microsoft Shared\Speech\Platform\v10.0\mssps.dll") -or
                (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Speech\v11.0\Microsoft.Speech.dll") -or
                (Test-Path "${env:CommonProgramFiles(x86)}\Microsoft Shared\Speech\v11.0\Microsoft.Speech.dll")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-sync" {
            if ((Test-Path "$env:ProgramFiles\Microsoft Sync Framework\v1.0\Runtime\x64\Synchronization.dll") -or
                (Test-Path "$env:ProgramFiles\Microsoft SDKs\Microsoft Sync Framework\v1.0\Runtime\ADO.NET\V2.0\x64\Microsoft.Synchronization.Data.dll")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-identity" {
            if (Test-Path "$env:ProgramFiles\Reference Assemblies\Microsoft\Microsoft Identity Extensions\1.0\Microsoft.IdentityModel.Extensions.dll") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-msipc" {
            if (Test-Path "$env:ProgramFiles\Active Directory Rights Management Services Client 2.1\msipc.dll") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-wcf50" {
            if (Test-Path "${env:ProgramFiles(x86)}\Microsoft WCF Data Services\5.0\bin\.NETFramework\Microsoft.Data.Services.dll") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-wcf56" {
            if ((Test-Path "${env:ProgramFiles(x86)}\Microsoft WCF Data Services\5.6\bin\.NETFramework\Microsoft.Data.Services.dll") -and
                (Test-Path "$env:windir\Microsoft.NET\assembly\GAC_MSIL\Microsoft.Data.OData")) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-appfabric" {
            if (Test-Path "$env:ProgramFiles\AppFabric 1.1 for Windows Server\DistributedCacheService.exe") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "prereq-appfabric-cu1" {
            $afDll = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\DistributedCacheService.exe"
            if (Test-Path $afDll) {
                $ver = try { [version](Get-Item $afDll).VersionInfo.FileVersion } catch { $null }
                if ($ver -and $ver -ge [version]"1.1.2106.32" -and (Test-Path (Join-Path $StateDir "prerequisites.done"))) {
                    return @{ Status = "ok"; Reason = "" }
                }
            }
        }
        "prereq-appfabric-cu7" {
            $afDll = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\DistributedCacheService.exe"
            if (Test-Path $afDll) {
                $ver = try { [version](Get-Item $afDll).VersionInfo.FileVersion } catch { $null }
                if ($ver -and $ver -ge [version]"1.1.2106.60") {
                    return @{ Status = "ok"; Reason = "" }
                }
            }
        }
        { $_ -in @("prereq-appfabric-hf", "prereq-appfabric-kb3199763", "prereq-appfabric-cu") } {
            $afDll = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\DistributedCacheService.exe"
            if (Test-Path $afDll) {
                $ver = try { [version](Get-Item $afDll).VersionInfo.FileVersion } catch { $null }
                if ($ver -and $ver -ge [version]"1.1.2106.62") {
                    return @{ Status = "ok"; Reason = "" }
                }
            }
        }
        "install-adds-environment" {
            $addsDone = Join-Path $StateDir "adds_environment.done"
            if (Test-Path $addsDone) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        { $_ -in @("sp-install", "sp-install-standalone", "sp-install-farm") } {
            $edChk = Get-ActiveSpEdition
            $edInfoChk = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edChk } else { $null }
            $spHiveVer = if ($edInfoChk -and $edInfoChk.HiveVersion) { [string]$edInfoChk.HiveVersion } elseif ($edChk -in @("SPF2010", "SPS2010")) { "14" } elseif ($edChk -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
            $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveVer\BIN\psconfig.exe"
            $hasOserverArp = if ($edChk -eq "SPS2010") {
                Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSERVER"
            } elseif ($edChk -eq "SPS2013") {
                Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSERVER"
            } elseif ($edChk -in @("SPS2016", "SPS2019", "SPSSE")) {
                Test-SPOffice16EditionInstalled -EditionCode $edChk
            } else {
                $true
            }
            if ((Test-Path $psconfigExe) -and $hasOserverArp) {
                if ($edChk -in @("SPF2013", "SPS2013")) {
                    $baseCultAuto = if ($script:BaseSpLanguage) { $script:BaseSpLanguage.ToLower() } else { "en-us" }
                    if (-not (Test-SP2013CultureSp1Mark2Complete -Culture $baseCultAuto -IncludeCoreShared)) {
                        return @{ Status = "TODO"; Reason = "Incomplete SharePoint 2013 SP1 Mark 2 patch ($baseCultAuto)" }
                    }
                }
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sql-install" {
            $sqlInstVal = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
            if ($sqlInstVal -match '^MSSQL1[2-7]\.') {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sql-upgrade" {
            $sqlInstVal = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
            $edSqlChk = Get-ActiveSpEdition
            $minUpgMajor = if ($edSqlChk -eq "SPSSE") { 15 } elseif ($edSqlChk -in @("SPS2016", "SPS2019")) { 14 } elseif ($initOsBuild -ge 14393) { 14 } else { 12 }
            if ($sqlInstVal -match '^MSSQL(\d+)\.' -and ([int]$matches[1] -ge $minUpgMajor)) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sql-cu-update" {
            $sqlInstVal = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
            $instFolder = if ($sqlInstVal) { $sqlInstVal } else { "MSSQL14.SHAREPOINT" }
            $sqlExe = "$env:ProgramFiles\Microsoft SQL Server\$instFolder\MSSQL\Binn\sqlservr.exe"
            if (Test-Path $sqlExe) {
                $v = try { [version](Get-Item $sqlExe).VersionInfo.ProductVersion } catch { $null }
                if ($v) {
                    if (($v.Major -eq 17 -and $v -ge [version]"17.0.5075.0") -or
                        ($v.Major -eq 16 -and $v -ge [version]"16.0.4335.0") -or
                        ($v.Major -eq 14 -and $v -ge [version]"14.0.3580.0") -or
                        ($v.Major -eq 13 -and $v -ge [version]"13.0.6500.0") -or
                        ($v.Major -eq 12 -and $v -ge [version]"12.0.6449.0")) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                }
            }
        }
        "sql-standalone-reg-spoof" {
            $edChk = Get-ActiveSpEdition
            $spHiveVer = if ($edChk -in @("SPF2010", "SPS2010")) { "14" } elseif ($edChk -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
            $regSp = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion" -ErrorAction SilentlyContinue
            $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveVer\BIN\psconfig.exe"
            if (($regSp -and $regSp.CurrentVersion -like "10.*") -or (Test-Path $psconfigExe)) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sql-standalone-reg-restore" {
            $edChk = Get-ActiveSpEdition
            $spHiveVer = if ($edChk -in @("SPF2010", "SPS2010")) { "14" } elseif ($edChk -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
            $regSp = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\SHAREPOINT\MSSQLServer\CurrentVersion" -ErrorAction SilentlyContinue
            $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveVer\BIN\psconfig.exe"
            if ((Test-Path $psconfigExe) -and $regSp -and ($regSp.CurrentVersion -match '^(12|13|14|15|16|17)\.')) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "ssms-install" {
            $ssmsFound = if (Get-Command Resolve-SPSsmsExecutablePath -ErrorAction SilentlyContinue) {
                -not [string]::IsNullOrWhiteSpace((Resolve-SPSsmsExecutablePath))
            } else {
                (Test-Path "${env:ProgramFiles(x86)}\Microsoft SQL Server Management Studio 20\Common7\IDE\Ssms.exe") -or
                (Test-Path "$env:ProgramFiles\Microsoft SQL Server Management Studio 20\Common7\IDE\Ssms.exe") -or
                (Test-Path "${env:ProgramFiles(x86)}\Microsoft SQL Server Management Studio 18\Common7\IDE\Ssms.exe") -or
                (Test-Path "$env:ProgramFiles\Microsoft SQL Server Management Studio 18\Common7\IDE\Ssms.exe")
            }
            if ($ssmsFound) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "ulsviewer-install" {
            if (Test-Path "C:\Program Files\ULSViewer\ulsviewer.exe") {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sp-workgroup-sddl-fix" {
            $sddlFixDone = Join-Path $StateDir "workgroup_sddl_fix.done"
            $psconfigDone = Join-Path $StateDir "psconfig.done"
            if ((Test-Path -LiteralPath $sddlFixDone) -or (Test-Path -LiteralPath $psconfigDone)) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "psconfig" {
            $psconfigDone = Join-Path $StateDir "psconfig.done"
            if (Test-Path $psconfigDone) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "sp-postconfig-verify-and-site" {
            $postCfgDone = Join-Path $StateDir "postconfig_verify.done"
            if (Test-Path -LiteralPath $postCfgDone) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-roles" {
            $edRolesChk = Get-ActiveSpEdition
            $sxsSt = if ($edRolesChk -eq "SPSSE") { @{ Status = "ok"; Reason = "" } } else { Get-ProgressStepState -StepKey "enable-netfx35" }
            $osForPkg = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } elseif ($initOsBuild -ge 26100) { "WS2025" } elseif ($initOsBuild -ge 20348) { "WS2022" } elseif ($initOsBuild -ge 17763) { "WS2019" } else { "WS2016" }
            $roleKeys = if (Get-Command Get-SPOsRolePackageDefinitions -ErrorAction SilentlyContinue) {
                @(Get-SPOsRolePackageDefinitions -OsCode $osForPkg -EditionCode $edRolesChk | ForEach-Object { [string]$_.Key })
            } else {
                @()
            }
            if (($script:CurrentSelectedModeNumber -eq "3" -or $script:CurrentSelectedMode -eq "single-server-farm") -and ($osForPkg -like "WS*") -and ($roleKeys -notcontains "role-adds-dns")) {
                $roleKeys += "role-adds-dns"
            }
            $allRolesOk = $true
            foreach ($rk in $roleKeys) {
                if ((Get-ProgressStepState -StepKey $rk).Status -notin @("ok", "applied_by_system")) {
                    $allRolesOk = $false
                    break
                }
            }
            if ($sxsSt.Status -in @("ok", "applied_by_system") -and $allRolesOk -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-net48" {
            $osForChk = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } elseif ($initOsBuild -ge 26100) { "WS2025" } elseif ($initOsBuild -ge 20348) { "WS2022" } elseif ($initOsBuild -ge 17763) { "WS2019" } else { "WS2016" }
            $osInfoChk = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $osForChk } else { $null }
            $reqKeys = if ($osInfoChk -and $osInfoChk.RebootCheckNet48Deps -and $osInfoChk.RebootCheckNet48Deps.Count -gt 0) {
                @($osInfoChk.RebootCheckNet48Deps)
            } elseif ($isWS2012R2) {
                @("reboot-check-roles", "kb5030329", "kb2999226", "kb3063843", "kb3137728", "kb3172614", "kb3179574", "kb5012170", "kb5031419", "kb5029915", "install-netfx48", "kb3191564")
            } else {
                @("reboot-check-roles", "install-netfx48")
            }
            $edNet48Chk = Get-ActiveSpEdition
            $allDone = $true
            foreach ($rk in $reqKeys) {
                if ($rk -eq "enable-netfx35" -and $edNet48Chk -eq "SPSSE") { continue }
                if ((Get-ProgressStepState -StepKey $rk).Status -notin @("ok", "applied_by_system")) { $allDone = $false; break }
            }
            if ($allDone -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-os-updates" {
            $osForChk = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } elseif ($initOsBuild -ge 26100) { "WS2025" } elseif ($initOsBuild -ge 20348) { "WS2022" } elseif ($initOsBuild -ge 17763) { "WS2019" } else { "WS2016" }
            $osInfoChk = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $osForChk } else { $null }
            $reqKeys = if ($osInfoChk -and $osInfoChk.RebootCheckOsUpdatesDeps -and $osInfoChk.RebootCheckOsUpdatesDeps.Count -gt 0) {
                @($osInfoChk.RebootCheckOsUpdatesDeps)
            } elseif ($isWS2012R2) {
                @("reboot-check-net48", "kb5031003")
            } elseif ($initOsBuild -ge 26100) {
                if ($initOsProdType -eq 1) {
                    @("reboot-check-roles", "kb5043080", "kb5143579", "kb5137282")
                } else {
                    @("reboot-check-roles", "kb5043080", "kb5143580", "kb5137282")
                }
            } elseif ($initOsBuild -ge 20348) {
                @("reboot-check-roles", "kb5143584", "kb5137287")
            } elseif ($initOsBuild -ge 19041) {
                @("reboot-check-roles", "kb5066791", "kb5066135")
            } elseif ($initOsBuild -ge 17763) {
                @("reboot-check-roles", "kb5005112", "kb5143582", "install-netfx48", "kb5137289")
            } else {
                @("reboot-check-roles", "kb5134638", "kb5143581", "install-netfx48", "kb5137295")
            }
            $edOsUpdChk = Get-ActiveSpEdition
            $allDone = $true
            foreach ($rk in $reqKeys) {
                if ($rk -eq "enable-netfx35" -and $edOsUpdChk -eq "SPSSE") { continue }
                if ((Get-ProgressStepState -StepKey $rk).Status -notin @("ok", "applied_by_system")) { $allDone = $false; break }
            }
            if ($allDone -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-prereq" {
            $edPr = Get-ActiveSpEdition
            $edInfoPr = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edPr } else { $null }
            $lastPrereqKey = if ($edInfoPr -and $edInfoPr.LastPrereqStepId) {
                [string]$edInfoPr.LastPrereqStepId
            } else {
                switch ($edPr) {
                    { $_ -in @("SPF2010", "SPS2010") } { "prereq-speech-2010" }
                    { $_ -in @("SPS2016", "SPS2019", "SPSSE") } { "prereq-vcredist-v14" }
                    default                            { "prereq-appfabric-hf" }
                }
            }
            $prSt = Get-ProgressStepState -StepKey $lastPrereqKey
            $osUpdSt = Get-ProgressStepState -StepKey "reboot-check-os-updates"
            $syncKbSt = if ($isWS2012R2 -and $edPr -notin @("SPS2019", "SPSSE")) { Get-ProgressStepState -StepKey "kb3126434" } else { @{ Status = "ok" } }
            if ($osUpdSt.Status -in @("ok", "applied_by_system") -and $prSt.Status -in @("ok", "applied_by_system") -and $syncKbSt.Status -in @("ok", "applied_by_system") -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-sp-cu" {
            $spSt = Get-ProgressStepState -StepKey "sp-install"
            $cuSt = Get-ProgressStepState -StepKey "sp-cu-update"
            if ($spSt.Status -in @("ok", "applied_by_system") -and $cuSt.Status -in @("ok", "applied_by_system") -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        "reboot-check-sql" {
            $ssmsSt = Get-ProgressStepState -StepKey "ssms-install"
            $sqlSt  = if ($script:CurrentSelectedModeNumber -in @("2", "3") -or $script:CurrentSelectedMode -in @("stand-alone", "single-server-farm")) {
                Get-ProgressStepState -StepKey "sql-cu-update"
            } else {
                @{ Status = "ok" }
            }
            if ($ssmsSt.Status -in @("ok", "applied_by_system") -and $sqlSt.Status -in @("ok", "applied_by_system") -and -not (Test-PendingRebootState).IsPending) {
                return @{ Status = "ok"; Reason = "" }
            }
        }
        default {
            if ($StepKey -like "role-*") {
                if (Test-SPOsRolePackageInstalled -StepKey $StepKey) {
                    $stCode = if ($saved -and $saved.Status -eq "ok") { "ok" } else { "applied_by_system" }
                    return @{ Status = $stCode; Reason = "" }
                }
            }
            if ($StepKey -like "lp-install-*") {
                $lpAutoCult = ($StepKey -replace '^lp-install-', '').ToLower()
                $edAutoLp = Get-ActiveSpEdition
                $hexAutoLp = Get-SP2013CultureHexLcid -Culture $lpAutoCult
                if ($edAutoLp -eq "SPF2010") {
                    $hasAutoSpf10Lp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.wsslpk.$lpAutoCult") -or
                                      ($hexAutoLp -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90140000-1119-$hexAutoLp-1000-0000000FF1CE}"))
                    if ($hasAutoSpf10Lp) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                } elseif ($edAutoLp -eq "SPS2010") {
                    if ((Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSERVER") -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSMui.$lpAutoCult")) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                } elseif ($edAutoLp -eq "SPF2013") {
                    $hasAutoSpfLp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.wsslpk.$lpAutoCult") -or
                                    ($hexAutoLp -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1119-$hexAutoLp-1000-0000000FF1CE}"))
                    if ($hasAutoSpfLp -and (Test-SP2013CultureSp1Mark2Complete -Culture $lpAutoCult)) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                } elseif ($edAutoLp -eq "SPS2013") {
                    $hasAutoSpsLp = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSMui.$lpAutoCult") -or
                                    ($hexAutoLp -and (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1112-$hexAutoLp-1000-0000000FF1CE}"))
                    if ((Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSERVER") -and $hasAutoSpsLp -and (Test-SP2013CultureSp1Mark2Complete -Culture $lpAutoCult)) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                } elseif ($edAutoLp -in @("SPS2016", "SPS2019", "SPSSE")) {
                    $lpArpAuto16 = switch ($lpAutoCult) {
                        "sr-cyrl-cs" { "sr-cyrl-rs" }
                        "sr-latn-cs" { "sr-latn-rs" }
                        default      { $lpAutoCult }
                    }
                    $hasAutoLp16 = (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSMui.$lpAutoCult") -or
                                   (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office16.OSMui.$lpArpAuto16")
                    if ((Test-SPOffice16EditionInstalled -EditionCode $edAutoLp) -and $hasAutoLp16) {
                        return @{ Status = "ok"; Reason = "" }
                    }
                }
            }
            if ($StepKey -match '^kb\d+$' -and $StepKey -notin @("kb2880555", "kb2920730")) {
                $kbId = $StepKey.ToUpper()
                if ($kbId -eq "KB3191564" -and (($PSVersionTable.PSVersion.Major -gt 5) -or ($PSVersionTable.PSVersion.Major -eq 5 -and $PSVersionTable.PSVersion.Minor -ge 1))) {
                    $stCodeWmf = if ($saved -and $saved.Status -eq "ok") { "ok" } else { "applied_by_system" }
                    return @{ Status = $stCodeWmf; Reason = "PowerShell $($PSVersionTable.PSVersion)" }
                }
                if ($kbId -in @("KB974405", "KB976462") -and $initOsBuild -gt 7601) {
                    return @{ Status = "applied_by_system"; Reason = "Built into Windows 8.1 / 10 / 11" }
                }
                if ($kbId -eq "KB976462" -and $initOsBuild -eq 7601 -and ([Environment]::OSVersion.ServicePack -match "Service Pack 1")) {
                    return @{ Status = "applied_by_system"; Reason = "Built into Windows 7 SP1" }
                }
                if ($kbId -in @("KB5043080", "KB5143579", "KB5137282") -and $initOsProdType -eq 1 -and $initOsBuild -ge 22000 -and $initOsBuild -lt 26100) {
                    return @{ Status = "applied_by_system"; Reason = "Targets Windows 11 24H2/25H2/26H2 (Build 26100+)" }
                }
                if (Test-CachedHotFixInstalled -KbId $kbId) {
                    if (Test-SPUpdateNeedsReapplyAfterFeatures -KbId $kbId) {
                        return @{ Status = "TODO"; Reason = "Re-apply required after .NET 3.5 / OS role installation" }
                    }
                    $stCode = if ($saved -and $saved.Status -eq "ok") { "ok" } else { "applied_by_system" }
                    return @{ Status = $stCode; Reason = "" }
                }
            }
        }
    }

    if ($saved -and ($StepKey -notlike "reboot-check-*" -or -not (Test-PendingRebootState).IsPending)) {
        return $saved
    }
    return @{ Status = "TODO"; Reason = "" }
}

function Update-ProgressStep {
    param(
        [string]$StepKey,
        [ValidateSet("ok", "applied_by_system", "failure", "TODO", "skipped")]
        [string]$Status,
        [string]$Reason = ""
    )

    if ($StepKey -like "kb*" -or $StepKey -eq "install-netfx48") {
        $script:CachedHotFixSet = $null
        $script:CachedCbsTimestamps = $null
    }
    if ($StepKey -eq "enable-netfx35" -or $StepKey -like "role-*") {
        $script:CachedWinFeatures = $null
        $script:CachedCbsTimestamps = $null
    }

    $script:ProgressState[$StepKey] = @{
        Status  = $Status
        Reason  = $Reason
        Updated = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    }

    try {
        $json = $script:ProgressState | ConvertTo-Json -Depth 4
        $json | Out-File -FilePath $script:ProgressStateFile -Encoding UTF8 -Force
    }
    catch { $null = $_ }

    if ($script:GUIController) {
        $script:GUIController.UpdateStepVisual($StepKey, $Status, $Reason)
        $script:GUIController.RefreshOverallProgress()
    }
}

# ==============================================================================
# 5. OPERATING SYSTEM AND IDENTITY DETECTION
# ==============================================================================
$osInfo = try { Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue } catch { $null = $_ }
$osCaption = if ($osInfo -and $osInfo.Caption) { $osInfo.Caption.Trim() } else { "Windows Server" }
$osBuild = if ($osInfo -and $osInfo.BuildNumber) { [int]$osInfo.BuildNumber } else { 9600 }
$osProdType = if ($osInfo -and $osInfo.ProductType) { [int]$osInfo.ProductType } else { $initOsProdType }
$isWS2012R2 = ($initOsCode -eq "WS2012R2" -or ($osBuild -eq 9600 -and $osProdType -ne 1))

$origUserFile = Join-Path $StateDir "original_user.txt"
$consoleUser = try { (Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue).UserName } catch { "" }
if ([string]::IsNullOrWhiteSpace($consoleUser)) {
    try {
        $curSessId = (Get-Process -Id $PID).SessionId
        $expProc = Get-CimInstance Win32_Process -Filter "Name = 'explorer.exe' AND SessionId = $curSessId" -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $expProc) {
            $expProc = Get-CimInstance Win32_Process -Filter "Name = 'explorer.exe'" -ErrorAction SilentlyContinue | Select-Object -First 1
        }
        if ($expProc) {
            $expOwner = Invoke-CimMethod -InputObject $expProc -MethodName GetOwner -ErrorAction SilentlyContinue
            if ($expOwner -and $expOwner.User) {
                $consoleUser = if ($expOwner.Domain) { "$($expOwner.Domain)\$($expOwner.User)" } else { $expOwner.User }
            }
        }
    } catch { $null = $_ }
}
if (-not [string]::IsNullOrWhiteSpace($OriginalUser) -and $OriginalUser -notlike "-*") {
    $detectedUser = $OriginalUser.Trim()
} elseif (-not [string]::IsNullOrWhiteSpace($consoleUser)) {
    $detectedUser = $consoleUser.Trim()
} else {
    $currWinUser = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
    if (-not [string]::IsNullOrWhiteSpace($currWinUser)) {
        $detectedUser = $currWinUser.Trim()
    } elseif (Test-Path $origUserFile) {
        $savedUser = try { (Get-Content $origUserFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim() } catch { "" }
        if ($savedUser -like "-*") { $savedUser = "" }
        $detectedUser = $savedUser
    } else {
        $detectedUser = "$env:USERDOMAIN\$env:USERNAME"
    }
}
if (-not [string]::IsNullOrWhiteSpace($detectedUser)) {
    $resolvedDetUser = Resolve-SPValidWindowsAccount -AccountName $detectedUser
    if (-not [string]::IsNullOrWhiteSpace($resolvedDetUser)) {
        $detectedUser = $resolvedDetUser
    } elseif (-not [string]::IsNullOrWhiteSpace($consoleUser)) {
        $resolvedConUser = Resolve-SPValidWindowsAccount -AccountName $consoleUser
        if (-not [string]::IsNullOrWhiteSpace($resolvedConUser)) {
            $detectedUser = $resolvedConUser
        }
    }
    try { $detectedUser | Out-File -FilePath $origUserFile -Encoding UTF8 -Force } catch { $null = $_ }
    if (Get-Command Save-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { $null = Save-SPInstallerSettings -StateDir $StateDir -Updates @{ OriginalUser = $detectedUser } } catch { $null = $_ }
    }
}

$builtinAdminAccount = try {
    (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value
} catch { "BUILTIN\Administrators" }

# ==============================================================================
# 5.1. CLI PRE-FLIGHT CHECK: .NET 4.8, WMF 5.1 & WINDOWS UI LANGUAGE DETECTION
# ==============================================================================
$winUiCulture = try { (Get-UICulture).Name } catch { "Unknown" }
$winCulture = try { (Get-Culture).Name } catch { "Unknown" }
$winLcid = try { (Get-UICulture).LCID } catch { 0 }
$installedLang = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "Unknown" }

$regNet48 = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
$net48Release = if ($regNet48 -and $regNet48.PSObject.Properties['Release']) { [int]$regNet48.Release } else { 0 }
$isNet48Installed = ($net48Release -ge 528040)
$psVer = $PSVersionTable.PSVersion
$isWmf51Installed = (-not $isWS2012R2) -or ($psVer.Major -gt 5) -or ($psVer.Major -eq 5 -and $psVer.Minor -ge 1)

Write-InstallLog "Detected Windows environment: OS='$osCaption' (Build $osBuild) | PS='$psVer' | UI='$winUiCulture' (LCID: $winLcid, InstalledUI: '$installedLang') | RegionalFormat='$winCulture'" "Info"

if ($isNet48Installed) {
    Update-ProgressStep -StepKey "install .NET Framework 4.8" -Status "ok" -Reason "Detected .NET 4.8 (Release $net48Release)"
}
if ($isWS2012R2 -and $isWmf51Installed) {
    Update-ProgressStep -StepKey "install KB3191564" -Status "ok" -Reason "Detected WMF 5.1 ($psVer)"
}

# ==============================================================================
# 6. EXECUTION AND HELPER FUNCTIONS
# ==============================================================================










$script:ResolvedInstallPathCache = @{}







# ------------------------------------------------------------------------------
# PRECISE DETECTION OF CAB PACKAGE BUILD (.NET 3.5 FOD)
# Reads version number directly from update.mum via expand.exe, 7-Zip, or DISM.
# ------------------------------------------------------------------------------


# ------------------------------------------------------------------------------
# SXS DIRECTORY VERIFICATION FUNCTION (CAB FILES OR UNPACKED COMPONENTS)
# ------------------------------------------------------------------------------



# ------------------------------------------------------------------------------
# MEDIA & ISO / CAB PACKAGE INGESTION (MULTI-DRIVE & ISO INGESTION)
# Scans mounted DVD drives, ISO images, or CAB files and automatically copies
# SxS packages to dedicated DL\windows-*\sxs-<Lang>\<Build> subfolders.
# ------------------------------------------------------------------------------




$LinksManifestFile = Join-Path (Join-Path $ProjectRoot "config") "links-sp-fundation-2013.json"
$files = Load-InstallerLinksManifest -Path $LinksManifestFile









# Set-SqlAliasRegistry and Get-SqlAliasRegistry are provided by scripts/modules/SPInstaller.Shell.ps1





















































# ==============================================================================
# 7. GRANULAR COMMAND-LINE INSTALLATION PHASE HANDLING (-Phase)
# ==============================================================================
if ($Phase -and $Phase -notmatch '^[1-5]$') {
    Write-InstallLog "Running direct installer phase: $Phase" "Info"
    try {
        $phaseResult = $true
        switch ($Phase) {
            "DownloadOnly" {
                $unifiedGui = Join-Path $ScriptDir "scripts\Show-SPInstallerGUI.ps1"
                if (Test-Path -LiteralPath $unifiedGui) {
                    & $unifiedGui -InitialTab "Download" -InitialLanguage $script:CurrentSelectedLanguage
                } else {
                    $phaseResult = Invoke-DownloadPrerequisites
                }
            }
            "ExtractOnly"          { $phaseResult = Invoke-ExtractPrerequisites }
            "PrerequisitesOnly"    { $phaseResult = Invoke-InstallPrerequisites }
            "SqlOnly"              { $phaseResult = Invoke-InstallSqlServer }
            "AliasOnly"            { $phaseResult = Invoke-ConfigureSqlAlias }
            "SharePointCoreOnly"   { $phaseResult = Invoke-InstallSharePointCore }
            "LangPackOnly"         { $phaseResult = Invoke-InstallLangPack }
            "KB2880555Only"        { $phaseResult = Invoke-InstallKB2880555 }
            "KB2920730Only"        { $phaseResult = Invoke-InstallKB2920730 }
            "SP1Only"              { $phaseResult = Invoke-InstallSP1 }
            "CUOnly"               { $phaseResult = Invoke-InstallCU }
            "SqlUpgradeOnly"       { $phaseResult = Invoke-UpgradeSqlServer }
            "PSConfigOnly"         { $phaseResult = Invoke-RunPSConfig }
            default {
                Write-InstallLog "Unknown installation phase: $Phase" "Error"
                exit 1
            }
        }
        if ($phaseResult -eq $false) {
            Write-InstallLog "Direct installation phase '$Phase' returned failure." "Error"
            exit 1
        }
        exit 0
    } catch {
        Write-InstallLog "Direct installation phase '$Phase' failed: $($_.Exception.Message)" "Error"
        exit 1
    }
}

# ==============================================================================
# 8. REGISTRATION AND CLEANUP OF AUTOMATIC RESUME (RUNONCE & SCHTASKS)
# ==============================================================================
$script:ResumePipelineFlagFile = Join-Path $StateDir "resume_pipeline.flag"



# ==============================================================================
# 9. UNIFIED GRAPHICAL USER INTERFACE (GUI) INITIALIZATION
# ==============================================================================
$adminRelogFile = Join-Path $StateDir "admin_relog.txt"
$hasResumePipelineFlag = ($script:ResumePipelineFlagFile -and (Test-Path -LiteralPath $script:ResumePipelineFlagFile -ErrorAction SilentlyContinue))
if (Get-Command Disable-SPBootstrapAutoLogonOnce -ErrorAction SilentlyContinue) {
    if (Disable-SPBootstrapAutoLogonOnce -StateDir $StateDir -Account $detectedUser) {
        Write-InstallLog "[SECURITY] Disabled one-time Windows AutoAdminLogon after GUI prerequisites (.NET Framework 4.8 / WMF 5.1) bootstrap restart." "Success"
    }
}
if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
    if (Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -OnlyIfArmedByInstaller) {
        Write-InstallLog "[SECURITY] Disabled one-time Windows AutoAdminLogon immediately after system startup." "Success"
    }
}

$guiScript = Join-Path $ScriptDir "scripts\Show-SPInstallerGUI.ps1"
if (-not (Test-Path $guiScript)) {
    throw "Missing GUI script file: $guiScript"
}
. $guiScript

$script:GUIController = New-SPInstallerWindow -Steps $script:AllSteps `
    -OsCaption "$osCaption (Build $osBuild)" `
    -CurrentAccount $detectedUser `
    -InitialMode $script:CurrentSelectedMode `
    -InitialLanguage $script:CurrentSelectedLanguage `
    -LogFilePath $LogFile

# Load existing state from config/state/progress.json (New-SPInstallerWindow already populated StepStatusMap for all active steps)
$script:GUIController.IsBatchUpdatingSteps = $true
$updatedAnyBatchStep = $false
try {
    foreach ($s in $script:AllSteps) {
        if (-not $s -or -not $s.Key) { continue }
        if (-not $script:GUIController.StepStatusMap.ContainsKey([string]$s.Key)) {
            $st = Get-ProgressStepState -StepKey $s.Key
            if ($st) {
                $script:GUIController.UpdateStepVisual($s.Key, $st.Status, $st.Reason, $true)
                $updatedAnyBatchStep = $true
            }
        }
    }
} finally {
    $script:GUIController.IsBatchUpdatingSteps = $false
}
if ($updatedAnyBatchStep) {
    if ($script:GUIController.GridSteps) { $script:GUIController.GridSteps.Invalidate() }
    $script:GUIController.RefreshInstallReadiness()
}
$script:GUIController.RefreshOverallProgress()

$script:WasAdminRelog = (Test-Path $adminRelogFile) -and (-not $hasResumePipelineFlag)
if (Test-Path $adminRelogFile) {
    Remove-Item -Path $adminRelogFile -Force -ErrorAction SilentlyContinue
}
$script:ShouldAutoResumePipeline = $false

if ($AutoStart -or $hasResumePipelineFlag) {
    Remove-RunOnceResume -KeepScheduledTask
    $spGuiTitleForLog = if ($script:GUIController -and $script:GUIController.SpShortTitle) { [string]$script:GUIController.SpShortTitle } else { "SharePoint" }
    if ($script:WasAdminRelog) {
        Write-InstallLog "Automatically resumed $spGuiTitleForLog Installer after re-logging into the Administrators group." "Success"
        $script:GUIController.SelectTab(0)
    } elseif ((Test-Path $InstallModeFile) -or $hasResumePipelineFlag) {
        if (-not (Test-Path $InstallModeFile) -and $script:GUIController) {
            $script:GUIController.SaveModeStateQuiet()
        }
        Write-InstallLog "Automatically resuming installation process after reboot (Mode: $script:CurrentSelectedMode, Language: $script:CurrentSelectedLanguage)." "Info"
        # Switch directly to Installation tab after reboot
        if ($script:GUIController.TabInstall) {
            $script:GUIController.TabControl.SelectedTab = $script:GUIController.TabInstall
        } else {
            $script:GUIController.SelectTab(3)
        }
        $script:ShouldAutoResumePipeline = $true
    } else {
        Write-InstallLog "Launched $spGuiTitleForLog graphical installer after .NET Framework 4.8 and WMF 5.1 installation. Select architecture mode in the 'Installation Mode & Configuration' tab." "Info"
        $script:GUIController.SelectTab(0)
    }
} elseif ($Phase -match '^[1-5]$') {
    $script:GUIController.SelectTab(([int]$Phase) - 1)
}

# ==============================================================================
# 10. MAIN EXECUTION PIPELINE (ORCHESTRATOR)
# ==============================================================================
function Invoke-RebootCheckStep {
    param(
        [string]$StepKey,
        [string]$StepName
    )
    $rebootState = Test-PendingRebootState -IncludeFileRename
    $t = if ($script:GUIController -and $script:GUIController.CurrentStrings) {
        $script:GUIController.CurrentStrings
    } elseif (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        Get-SPLanguageStrings -Culture $script:CurrentSelectedLanguage
    } else {
        $null
    }

    if (-not $rebootState.IsPending) {
        $okFmt = if ($t -and $t.RebootCheckOkLogFmt) { $t.RebootCheckOkLogFmt } else { "Pending reboot check ({0}): no Windows reboot required. Continuing installation..." }
        $okMsg = [string]::Format($okFmt, $StepKey)
        Write-InstallLog $okMsg "Success"
        $noReqReason = if ($t -and $t.RebootNotRequiredReason) { $t.RebootNotRequiredReason } else { "No reboot required" }
        return @{
            Succeeded      = $true
            RebootRequired = $false
            Reason         = $noReqReason
        }
    }

    $reasonStr = ($rebootState.Reasons -join ", ")
    $warnFmt = if ($t -and $t.RebootCheckPendingLogFmt) { $t.RebootCheckPendingLogFmt } else { "Pending Windows reboot detected ({0}: {1}). Preparing automatic installation resumption after restart..." }
    $warnMsg = try {
        [string]::Format($warnFmt, $StepKey, $reasonStr)
    } catch {
        [string]::Format($warnFmt, $reasonStr)
    }
    Write-InstallLog $warnMsg "Warning"

    $reqReasonFmt = if ($t -and $t.RebootRequiredReasonFmt) { $t.RebootRequiredReasonFmt } else { "Reboot required ({0})" }
    return @{
        Succeeded      = $true
        RebootRequired = $true
        Reason         = [string]::Format($reqReasonFmt, $reasonStr)
    }
}

function Invoke-InstallationPipeline {
    Sync-SPPipelineRuntimeStateFromGui
    if (Get-Command Test-SPLicenseOverrideAuthorized -ErrorAction SilentlyContinue) {
        $pipeEd = Get-ActiveSpEdition
        $pipeOs = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } else { "WS2016" }
        $pipeSettings = Get-SPInstallerSettings -StateDir $StateDir
        $pipeMode = if ($pipeSettings -and $pipeSettings.InstallMode) { [string]$pipeSettings.InstallMode } else { "" }
        $pipeAuth = Test-SPLicenseOverrideAuthorized -OsCode $pipeOs -EditionCode $pipeEd -ModeInput $pipeMode -StateDir $StateDir -RootPath $ScriptDir
        if (-not $pipeAuth.IsAuthorized) {
            $blockMsg = "Installation blocked due to Microsoft licensing restrictions ($pipeEd on $pipeOs, Mode '$pipeMode'). Unlocking requires manually uncommenting ALLOW_UNSUPPORTED_LICENSE_VARIANTS in config\license-override.ini."
            Write-InstallLog $blockMsg "Error"
            if ($script:GUIController) {
                $script:GUIController.IsRunning = $false
                if ($script:GUIController.StartButton) { $script:GUIController.StartButton.Enabled = $true }
            }
            return
        }
    }
    $script:GUIController.IsRunning = $true
    $script:GUIController.StartButton.Enabled = $false
    if ($script:GUIController.BtnUnlockInstallVariant) {
        $script:GUIController.BtnUnlockInstallVariant.Visible = $false
    }
    $script:GUIController.RetryButton.Visible = $false
    $script:GUIController.SkipButton.Visible = $false
    if ($script:GUIController.CancelRebootButton) {
        $script:GUIController.CancelRebootButton.Visible = $false
    }

    try {
        $staleAdminRelog = Join-Path $StateDir "admin_relog.txt"
        if (Test-Path -LiteralPath $staleAdminRelog) {
            Remove-Item -LiteralPath $staleAdminRelog -Force -ErrorAction SilentlyContinue
        }
    } catch { $null = $_ }

    if ($script:GUIController) {
        if ($script:GUIController.PSObject.Methods["SaveModeStateQuiet"]) {
            $script:GUIController.SaveModeStateQuiet()
        }
        $script:GUIController.SaveStepChecksState()
        $script:GUIController.SyncAutoLogonRegistry()
        if ($script:GUIController.StepsList -and $script:GUIController.StepsList.Count -gt 0) {
            $script:AllSteps = @($script:GUIController.StepsList)
        }
    }
    Sync-SPPipelineRuntimeStateFromGui

    for ($idx = 0; $idx -lt $script:AllSteps.Count; $idx++) {
        if ($script:GUIController -and $script:GUIController.Form -and (-not $script:GUIController.Form.Visible)) {
            Write-InstallLog "Main installer window is no longer visible - stopping installation pipeline." "Warning"
            $script:GUIController.IsRunning = $false
            return
        }
        $step = $script:AllSteps[$idx]

        if ($script:GUIController -and (-not [string]::IsNullOrWhiteSpace($script:GUIController.StopBeforeStepId)) -and ($script:GUIController.StopBeforeStepId -eq $step.Key)) {
            if ($script:ResumePipelineFlagFile -and (Test-Path -LiteralPath $script:ResumePipelineFlagFile -ErrorAction SilentlyContinue)) {
                Remove-Item -LiteralPath $script:ResumePipelineFlagFile -Force -ErrorAction SilentlyContinue
            }
            Clear-PendingRebootMarker
            Remove-RunOnceResume
            if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                $null = Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -OnlyIfArmedByInstaller
            }
            $isPlStop = ($script:CurrentSelectedLanguage -like "pl*")
            $pauseGlyph = [char]0x23F8
            $stopTitle = if ($isPlStop) { "$pauseGlyph Zatrzymano przed: $($step.Name)" } else { "$pauseGlyph Stopped before: $($step.Name)" }
            $stopDetail = if ($isPlStop) {
                "Potok instalacji zostal zatrzymany przed wykonaniem elementu '$($step.Name)' zgodnie z ustawionym znacznikiem zatrzymania."
            } else {
                "Installation pipeline was stopped before executing item '$($step.Name)' as requested by the stop marker."
            }
            Write-InstallLog $stopDetail "Warning"
            $script:GUIController.SetStopBeforeStep("")
            if ($script:GUIController.GridSteps -and $script:GUIController.GridSteps.Rows.Count -gt 0) {
                foreach ($r in $script:GUIController.GridSteps.Rows) {
                    if ($r.Tag -and ($r.Tag.Key -eq $step.Key -or $r.Tag.Id -eq $step.Key)) {
                        try {
                            $script:GUIController.GridSteps.ClearSelection()
                            $r.Selected = $true
                            $script:GUIController.GridSteps.FirstDisplayedScrollingRowIndex = [math]::Max(0, $r.Index - 2)
                        } catch { $null = $_ }
                        break
                    }
                }
            }
            $script:GUIController.IsRunning = $false
            $script:GUIController.SetCurrentTask($stopTitle, $stopDetail)
            $script:GUIController.StartButton.Text = (Get-SPUiString -Key "BtnStartResume" -Fallback "> Start / Resume Installation")
            $script:GUIController.StartButton.Enabled = $true
            $script:GUIController.DoEvents()
            return
        }

        $isForcedStep = ($script:GUIController -and (-not [string]::IsNullOrWhiteSpace($script:GUIController.ForceRunStepId)) -and ($script:GUIController.ForceRunStepId -eq $step.Key))
        if ($isForcedStep) {
            $script:GUIController.ForceRunStepId = ""
        }

        if ($script:GUIController -and (-not $script:GUIController.IsStepChecked($step.Key))) {
            Write-InstallLog (Get-SPUiString -Key "LogStageSkippedFmt" -Fallback "Stage '{0}' unchecked in list - skipping." -Args @($step.Name)) "Info"
            $curMapSt = if ($script:GUIController.StepStatusMap.ContainsKey($step.Key)) { [string]$script:GUIController.StepStatusMap[$step.Key].Status } else { "" }
            if ($curMapSt -notin @("ok", "applied_by_system", "APPLIED", "APPLIED BY SYSTEM")) {
                $script:GUIController.UpdateStepVisual($step.Key, "skipped")
            }
            continue
        }

        $st = if ($isForcedStep) {
            @{ Status = "TODO"; Reason = "" }
        } else {
            Get-ProgressStepState -StepKey $step.Key
        }

        if ((-not $isForcedStep) -and $st.Status -in @("ok", "applied_by_system", "skipped")) {
            $savedStepSt = if ($script:ProgressState.ContainsKey($step.Key)) { $script:ProgressState[$step.Key] } else { $null }
            if (($step.Key -notlike "reboot-check-*" -and $step.Key -notlike "restart-after-*") -or ($savedStepSt -and $savedStepSt.Status -in @("ok", "skipped") -and -not (Test-PendingRebootState).IsPending)) {
                if ($script:GUIController) {
                    $script:GUIController.UpdateStepVisual($step.Key, $st.Status, $st.Reason)
                }
                continue
            }
        }

        if (-not $isWS2012R2 -and $step.Category -eq "os_ws2012r2" -and $step.Key -match '^kb\d+$') {
            Update-ProgressStep -StepKey $step.Key -Status "skipped"
            continue
        }

        if ($script:GUIController) {
            if ($script:GUIController.TabInstall) {
                $script:GUIController.TabControl.SelectedTab = $script:GUIController.TabInstall
            } else {
                $script:GUIController.SelectTab(3)
            }
        }

        $isRollbackRetry = [bool]($st.RollbackDetected)
        $alreadyRetriedRollback = $false
        if ($isRollbackRetry -and $script:ProgressState.ContainsKey($step.Key)) {
            $prevSaved = $script:ProgressState[$step.Key]
            if ($prevSaved -and ($prevSaved.Reason -like "*Retried installation after rollback*" -or $prevSaved.Reason -like "*Ponowiona instalacja po rollbacku*")) {
                $alreadyRetriedRollback = $true
            }
            else {
                Write-InstallLog "WARNING: Detected Windows Update rollback during reboot for stage '$($step.Name)': $($st.Reason). Retrying installation with automatic repair..." "Warning"
            }
        }

        $script:GUIController.RetryButton.Visible = $false
        $script:GUIController.SkipButton.Visible = $false
        $script:GUIController.UserActionRequested = "None"
        $script:GUIController.UpdateStepVisual($step.Key, "active")
        $stageTitle = Get-SPUiString -Key "StageProgressTitleFmt" -Fallback "Stage {0} of {1}: {2}" -Args @(($idx + 1), $script:AllSteps.Count, $step.Name)
        $stageDetail = Get-SPUiString -Key "StageExecutingDetail" -Fallback "Executing operation..."
        $script:GUIController.SetCurrentTask($stageTitle, $stageDetail)
        Write-InstallLog (Get-SPUiString -Key "LogStageStartFmt" -Fallback ">>> STARTING STAGE: {0} ({1})" -Args @($step.Name, $step.Key)) "Cyan"

        $stepSucceeded = $false
        $stepErrorMsg = ""
        $rebootCheckOutcome = $null

        try {
            if ($alreadyRetriedRollback) {
                throw "Update '$($step.Name)' was rolled back again by Windows during restart (Rollback). Check C:\Windows\Logs\CBS\CBS.log."
            }
            switch -Wildcard ($step.Key) {
                "prep-*" {
                    if ($script:GUIController) {
                        $stepSucceeded = $script:GUIController.InvokeSinglePrepStep($step.Key)
                    } else {
                        $stepSucceeded = Invoke-ExtractPrerequisites
                    }
                }
                { $_ -like "reboot-check-*" -or $_ -like "restart-after-*" } {
                    $rebootCheckOutcome = Invoke-RebootCheckStep -StepKey $step.Key -StepName $step.Name
                    if ($step.Key -like "restart-after-*" -and ($step.Restart -in @("FORCE RESTART", "FORCED RESTART") -or $step.EffectiveRestart -in @("FORCE RESTART", "FORCED RESTART") -or $step.RebootAfter)) {
                        $rebootCheckOutcome.RebootRequired = $true
                        if ([string]::IsNullOrWhiteSpace($rebootCheckOutcome.Reason) -or $rebootCheckOutcome.Reason -eq "No reboot required") {
                            $targetStepId = if ($step.ParentStepId) { [string]$step.ParentStepId } elseif ($step.TargetStepId) { [string]$step.TargetStepId } else { ($step.Key -replace '^restart-after-', '') }
                            $rebootCheckOutcome.Reason = "Forced restart ($targetStepId)"
                        }
                    }
                    $stepSucceeded = [bool]$rebootCheckOutcome.Succeeded
                }
                "enable-netfx35" {
                    $stepSucceeded = Invoke-EnableNetFramework35
                }
                "role-*" {
                    $stepSucceeded = Invoke-SingleOsRolePackage -StepKey $step.Key
                }
                "kb5030329" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5030329-x64_06b32aeffa6994cfda89dc13c5695d518f0289d3.msu" -HotfixId "KB5030329" -Name "SSU September 2023 (KB5030329)"
                }
                "kb2999226" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB2999226-x64.msu" -HotfixId "KB2999226" -Name "Universal C Runtime (UCRT)"
                }
                "kb3063843" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB3063843-x64.msu" -HotfixId "KB3063843" -Name "WNF State Name Registrations Update (KB3063843)"
                }
                "kb3137728" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB3137728-x64.msu" -HotfixId "KB3137728" -Name "VSS API & Failover Cluster Reliability Update (KB3137728)"
                }
                "kb3172614" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB3172614-x64.msu" -HotfixId "KB3172614" -Name "July 2016 Update Rollup for Windows Server 2012 R2 (KB3172614)"
                }
                "kb3179574" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB3179574-x64.msu" -HotfixId "KB3179574" -Name "August 2016 Update Rollup for Windows Server 2012 R2 (KB3179574)"
                }
                "kb5012170" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB5012170-x64.msu" -HotfixId "KB5012170" -Name "Secure Boot DBX"
                }
                "kb5031419" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5031419-x64_45970410f6f14e2a1f17142b37536a81aff8ba01.msu" -HotfixId "KB5031419" -Name "OS Monthly Rollup October 2023"
                }
                "kb5029915" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB5029915-x64.msu" -HotfixId "KB5029915" -Name ".NET 3.5 Rollup"
                }
                "install-netfx48" {
                    $stepSucceeded = Invoke-InstallNetFramework48
                }
                "kb5031003" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB5031003-x64.msu" -HotfixId "KB5031003" -Name ".NET 4.8 Rollup (KB5031003)"
                }
                "kb3191564" {
                    if (($PSVersionTable.PSVersion.Major -gt 5) -or ($PSVersionTable.PSVersion.Major -eq 5 -and $PSVersionTable.PSVersion.Minor -ge 1)) {
                        Write-InstallLog "PowerShell $($PSVersionTable.PSVersion) (WMF 5.1) is already installed in the system." "Success"
                        $stepSucceeded = $true
                    }
                    else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "Win8.1AndW2K12R2-KB3191564-x64.msu" -HotfixId "KB3191564" -Name "Windows Management Framework 5.1 (KB3191564)"
                    }
                }
                "kb5005698" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5005698-x64.msu" -HotfixId "KB5005698" -Name "SSU WS2016 (KB5005698)"
                }
                "kb5134638" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5134638-x64_1c509c9ac726c349e6699e40467cd1f30cb6568d.msu" -HotfixId "KB5134638" -Name "2026-12 SSU WS2016 (KB5134638)"
                }
                "kb5143581" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5143581-x64_a44a2f58c9a7b0d1d7a623987553c969d24fec47.msu" -HotfixId "KB5143581" -Name "2026-12 OOB Cumulative Update WS2016 (KB5143581)"
                }
                "kb5137295" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5137295-x64-ndp48_fea0fe9da54b84c464436d8a5fe0adc6df2d1bf0.msu" -HotfixId "KB5137295" -Name "2026-12 .NET Framework 4.8 Cumulative Update WS2016 (KB5137295)"
                }
                "kb5005112" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5005112-x64.msu" -HotfixId "KB5005112" -Name "Bridge SSU WS2019 (KB5005112)"
                }
                "kb5143582" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5143582-x64_a3fdd1b89a3ac5080ad6cf1168696b93db34c5fc.msu" -HotfixId "KB5143582" -Name "2026-12 OOB Cumulative Update WS2019 (KB5143582)"
                }
                "kb5137289" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5137289-x64-ndp48_5d3b4f017d57280abb45c0854871a2cf447a75b4.msu" -HotfixId "KB5137289" -Name "2026-12 .NET Framework 3.5 & 4.8 Cumulative Update WS2019 (KB5137289 / KB5139772)"
                }
                "kb5143584" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5143584-x64_435762a5ca9b4dacca31e05e72690ae41b3b19c0.msu" -HotfixId "KB5143584" -Name "2026-12 OOB Cumulative Update WS2022 (KB5143584)"
                }
                "kb5137287" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5137287-x64-ndp48_f158b8233dc919e1e05eee762672afcd5d8b2904.msu" -HotfixId "KB5137287" -Name "2026-12 .NET Framework 3.5 & 4.8 Cumulative Update WS2022 (KB5137287)"
                }
                "kb5043080" {
                    if ($osProdType -eq 1 -and $osBuild -lt 26100) {
                        Write-InstallLog "Checkpoint update KB5043080 targets 24H2 (Build 26100+) - skipping on Build $osBuild." "Success"
                        $stepSucceeded = $true
                    } else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "windows11.0-kb5043080-x64_953449672073f8fb99badb4cc6d5d7849b9c83e8.msu" -HotfixId "KB5043080" -Name "2024-09 Checkpoint Cumulative Update 24H2 (KB5043080)"
                    }
                }
                "kb5143580" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows11.0-kb5143580-x64_bb20f6fca5282bdfa7e60318a930a73da82e53e8.msu" -HotfixId "KB5143580" -Name "2026-12 OOB Cumulative Update WS2025 (KB5143580)"
                }
                "kb5143579" {
                    if ($osProdType -eq 1 -and $osBuild -lt 26100) {
                        Write-InstallLog "Cumulative update KB5143579 targets Windows 11 24H2/25H2/26H2 (Build 26100+) - skipping on Build $osBuild." "Success"
                        $stepSucceeded = $true
                    } else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "windows11.0-kb5143579-x64_16114f4c9d6d0654c57d06cad1034f866d0f7c0a.msu" -HotfixId "KB5143579" -Name "2026-12 OOB Cumulative Update Windows 11 24H2/25H2/26H2 (KB5143579)"
                    }
                }
                "kb5137282" {
                    if ($osProdType -eq 1 -and $osBuild -lt 26100) {
                        Write-InstallLog ".NET update KB5137282 targets Windows 11 24H2/25H2/26H2 (Build 26100+) - skipping on Build $osBuild." "Success"
                        $stepSucceeded = $true
                    } else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "windows11.0-kb5137282-x64-ndp481_bbcebf76a7279994641423104869a95bfff81be6.msu" -HotfixId "KB5137282" -Name "2026-12 .NET Framework 3.5 & 4.8.1 Cumulative Update (KB5137282)"
                    }
                }
                "kb5066791" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5066791-x64_3210d264091be5effb3253d05397c4daefba44c8.msu" -HotfixId "KB5066791" -Name "2025-10 Cumulative Update Windows 10 22H2 (KB5066791)"
                }
                "kb5066135" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows10.0-kb5066135-x64-ndp48_0838b78fa58e8f54c56ed6bc4fbfc762b829a87f.msu" -HotfixId "KB5066135" -Name "2025-10 .NET Framework 3.5 & 4.8 Cumulative Update Windows 10 22H2 (KB5066135)"
                }
                "kb5018922" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5018922-x64_3aa7832b7586e11304f8fee5e09b6829b32d1833.msu" -HotfixId "KB5018922" -Name "2022-10 SSU Windows 8.1 x64 (KB5018922)"
                }
                "kb5022352" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5022352-x64_d625561eda52f6d1f768dc444b817af0650ce81f.msu" -HotfixId "KB5022352" -Name "2023-01 Monthly Rollup Windows 8.1 x64 (KB5022352)"
                }
                "kb5020862" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5020862-x64_4d67610e5283cd7f26ad801b5e37ff4401670601.msu" -HotfixId "KB5020862" -Name "2022-12 .NET Framework 3.5 Rollup Windows 8.1 x64 (KB5020862)"
                }
                "kb5020878" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows8.1-kb5020878-x64-ndp48_f9684f5aa02c3f4cd27a1ca1a55b31f720b275af.msu" -HotfixId "KB5020878" -Name "2022-12 .NET Framework 4.8 Rollup Windows 8.1 x64 (KB5020878)"
                }
                "kb4490628" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows6.1-kb4490628-x64_d3de52d6987f7c8bdc2c015dca69eac96047c76e.msu" -HotfixId "KB4490628" -Name "2019-03 Bridge SSU Windows 7 SP1 x64 (KB4490628)"
                }
                "kb4474419" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows6.1-kb4474419-v3-x64_b5614c6cea5cb4e198717789633dca16308ef79c.msu" -HotfixId "KB4474419" -Name "2019-09 SHA-2 Code Signing Update Windows 7 SP1 x64 (KB4474419)"
                }
                "kb4536952" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows6.1-kb4536952-x64_87f81056110003107fa0e0ec35a3b600ef300a14.msu" -HotfixId "KB4536952" -Name "2020-01 SSU Windows 7 SP1 x64 (KB4536952)"
                }
                "kb4534310" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows6.1-kb4534310-x64_4dc78a6eeb14e2eac1ede7381f4a93658c8e2cdc.msu" -HotfixId "KB4534310" -Name "2020-01 Monthly Rollup Windows 7 SP1 x64 (KB4534310)"
                }
                "kb4532945" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "windows6.1-kb4532945-x64_d070fb06c4c56f70e4d2e891181028fa7c35694d.msu" -HotfixId "KB4532945" -Name "2020-01 .NET Framework 3.5.1 Rollup Windows 7 SP1 x64 (KB4532945)"
                }
                "kb4532941" {
                    $stepSucceeded = Install-SingleNdpExe -ExeFile "ndp48-kb4532941-x64_3220ceb5d24711680ceb3dfef6d7847305185ea2.exe" -HotfixId "KB4532941" -Name "2020-01 .NET Framework 4.8 Rollup Windows 7 SP1 x64 (KB4532941)"
                }
                "kb974405" {
                    if ($osBuild -gt 7601) {
                        Write-InstallLog "Windows Identity Foundation 3.5 is built into Windows 8/10/11 (enabled via DISM) - skipping KB974405." "Success"
                        $stepSucceeded = $true
                    } else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "Windows6.1-KB974405-x64.msu" -HotfixId "KB974405" -Name "Windows Identity Foundation (KB974405)"
                    }
                }
                "kb976462" {
                    if ($osBuild -gt 7601) {
                        Write-InstallLog "WCF Hotfix KB976462 applies only to Windows 7 RTM (Build 7600) - skipping on newer Windows." "Success"
                        $stepSucceeded = $true
                    } elseif ($osBuild -eq 7601 -and ([Environment]::OSVersion.ServicePack -match "Service Pack 1")) {
                        Write-InstallLog "WCF Data Services update KB976462 is already built into Windows 7 SP1 (Build 7601) - skipping standalone hotfix." "Success"
                        $stepSucceeded = $true
                    } else {
                        $stepSucceeded = Install-SingleMsu -MsuFile "Windows6.1-KB976462-v2-x64.msu" -HotfixId "KB976462" -Name "WCF Data Services Hotfix (KB976462)"
                    }
                }
                "kb3126434" {
                    $stepSucceeded = Install-SingleMsu -MsuFile "Windows8.1-KB3126434-x64.msu" -HotfixId "KB3126434" -Name "Security Update for Microsoft Sync Framework (KB3126434)"
                }
                "install-adds-environment" {
                    $stepSucceeded = Invoke-InstallAdEnvironmentAndAccounts
                }
                "prereq-*" {
                    $stepSucceeded = Invoke-SinglePrerequisite -StepKey $step.Key
                }
                "sql-alias-config" {
                    $stepSucceeded = Invoke-ConfigureSqlAlias
                }
                { $_ -in @("sp-install", "sp-install-standalone", "sp-install-farm") } {
                    $stepSucceeded = Invoke-InstallSharePointCore
                }
                "lp-install-*" {
                    $cultureCode = $step.Key -replace '^lp-install-', ''
                    $stepSucceeded = Invoke-InstallSingleLangPack -Culture $cultureCode
                }
                "kb2880555" {
                    $stepSucceeded = Invoke-InstallKB2880555
                }
                "proofing-kb2920730-*" {
                    $cultureCode = $step.Key -replace '^proofing-kb2920730-', ''
                    $stepSucceeded = Invoke-InstallSingleProofingMsp -Culture $cultureCode
                }
                "kb2920730" {
                    $stepSucceeded = Invoke-InstallKB2920730
                }
                "sp1-kb2880551" {
                    $stepSucceeded = Invoke-InstallSP1
                }
                "sp-cu-update" {
                    $stepSucceeded = Invoke-InstallSpCuOnly
                }
                { $_ -in @("ssms-install", "sql-install", "sql-cu-update", "sql-optimize", "sql-standalone-reg-spoof", "sql-standalone-reg-restore", "sql-upgrade", "sql-rebuild-collation") } {
                    $stepSucceeded = Invoke-SqlStep -StepKey $step.Key
                }
                "ulsviewer-install" {
                    $stepSucceeded = Invoke-InstallUlsViewer
                }
                "env-shortcuts-psprofile" {
                    $stepSucceeded = Invoke-ConfigureSpEnvironment
                }
                "sp-workgroup-sddl-fix" {
                    $stepSucceeded = Invoke-WorkgroupSddlFix
                }
                "psconfig" {
                    $stepSucceeded = Invoke-RunPSConfig -ForceRun:$isForcedStep
                }
                "sp-postconfig-verify-and-site" {
                    $stepSucceeded = Invoke-PostConfigVerifyAndSite
                }
                default {
                    throw "Unknown or unhandled installation step key: '$($step.Key)'."
                }
            }
        }
        catch {
            $stepSucceeded = $false
            $stepErrorMsg = $_.Exception.Message
            Write-InstallLog (Get-SPUiString -Key "LogStageErrorFmt" -Fallback "ERROR at stage {0}: {1}" -Args @($step.Name, $stepErrorMsg)) "Error"
        }

        if ($stepSucceeded) {
            $stepReason = if ($rebootCheckOutcome -and $rebootCheckOutcome.Reason) {
                $rebootCheckOutcome.Reason
            } elseif ($isRollbackRetry) {
                "Retried installation after rollback"
            } else {
                ""
            }
            Update-ProgressStep -StepKey $step.Key -Status "ok" -Reason $stepReason
            Write-InstallLog (Get-SPUiString -Key "LogStageSuccessFmt" -Fallback "SUCCESS: Completed stage {0}." -Args @($step.Name)) "Success"

            $needsRebootNow = $false
            if ($rebootCheckOutcome -and $rebootCheckOutcome.RebootRequired) {
                $needsRebootNow = $true
            } elseif ($step.Key -notlike "restart-after-*" -and $step.Key -notlike "reboot-check-*") {
                $effRestartMode = if ($step.EffectiveRestart) {
                    [string]$step.EffectiveRestart
                } elseif ($script:GUIController -and $script:GUIController.PSObject.Methods['GetEffectiveStepRestartMode']) {
                    $script:GUIController.GetEffectiveStepRestartMode($step)
                } elseif ($step.RestartMode) {
                    [string]$step.RestartMode
                } elseif ($step.Restart) {
                    [string]$step.Restart
                } else {
                    "DETECT AFTER INSTALL"
                }
                $nextStepInList = if (($idx + 1) -lt $script:AllSteps.Count) { $script:AllSteps[$idx + 1] } else { $null }
                $hasFollowingDynamicRestartRow = ($nextStepInList -and $nextStepInList.Key -ieq "restart-after-$($step.Key)")

                if ($effRestartMode -eq "FORCE SKIP until NEXT") {
                    $needsRebootNow = $false
                } elseif ($effRestartMode -in @("FORCE RESTART", "FORCED RESTART")) {
                    $needsRebootNow = (-not $hasFollowingDynamicRestartRow)
                } else {
                    # DETECT AFTER INSTALL: trigger reboot if OS reports a pending reboot
                    if ((Test-PendingRebootState -IncludeFileRename).IsPending) {
                        $needsRebootNow = $true
                    }
                }
            }
            if ($needsRebootNow) {
                Clear-PendingRebootMarker
                Register-RunOnceResume
                $t = if ($script:GUIController -and $script:GUIController.CurrentStrings) {
                    $script:GUIController.CurrentStrings
                } elseif (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
                    Get-SPLanguageStrings -Culture $script:CurrentSelectedLanguage
                } else {
                    $null
                }
                if ($script:IsNetworkSource) {
                    $netShareNotice = if ($t -and $t.RebootNetworkShareNoticeLog) {
                        $t.RebootNetworkShareNoticeLog
                    } else {
                        "[NETWORK SHARE] Running from a network share - registered local resume helper that will wait for the network share after reboot and automatically launch the installer."
                    }
                    Write-InstallLog $netShareNotice "Info"
                }
                if ($script:GUIController) {
                    $script:GUIController.SyncAutoLogonRegistry()
                }
                $autoLogonEnabled = (
                    $script:GUIController -and
                    $script:GUIController.ChkAutoLogon -and
                    $script:GUIController.ChkAutoLogon.Checked -and
                    $script:GUIController.TxtAutoLogonPass -and
                    (-not [string]::IsNullOrEmpty($script:GUIController.TxtAutoLogonPass.Text))
                )
                if ($autoLogonEnabled) {
                    $script:GUIController.CancelAutoRebootRequested = $false
                    $script:GUIController.RebootButton.Visible = $true
                    if ($script:GUIController.CancelRebootButton) {
                        $script:GUIController.CancelRebootButton.Visible = $true
                    }

                    $taskCountdownFmt = if ($t -and $t.RebootAutoCountdownTaskFmt) { $t.RebootAutoCountdownTaskFmt } else { "Automatic server reboot in {0}s (AutoLogon: {1})" }
                    $detailCountdownFmt = if ($script:IsNetworkSource) {
                        if ($t -and $t.RebootNetworkShareCountdownDetailFmt) { $t.RebootNetworkShareCountdownDetailFmt } else { "Network share: after reboot the installer will wait for the share and resume automatically (Restart in {0} s)" }
                    } else {
                        if ($t -and $t.RebootAutoCountdownDetailFmt) { $t.RebootAutoCountdownDetailFmt } else { "Click 'Cancel Automatic Reboot' to abort the countdown and restart manually." }
                    }
                    $btnCancelFmt = if ($t -and $t.BtnCancelAutoRebootFmt) { $t.BtnCancelAutoRebootFmt } else { "Cancel Automatic Reboot ({0}s)" }

                    $timeoutSec = 15
                    for ($sec = $timeoutSec; $sec -ge 1; $sec--) {
                        if ($script:GUIController.CancelAutoRebootRequested -or -not $script:GUIController.Form.Visible) {
                            break
                        }
                        $pct = [int][math]::Round((($timeoutSec - $sec + 1) * 100.0) / $timeoutSec)
                        $taskText = [string]::Format($taskCountdownFmt, $sec, $script:GUIController.CurrentAccount)
                        $detailText = [string]::Format($detailCountdownFmt, $sec)
                        $script:GUIController.SetCurrentTask($taskText, $detailText)
                        $script:GUIController.SetSubProgress($pct, $taskText)
                        if ($script:GUIController.CancelRebootButton) {
                            $script:GUIController.CancelRebootButton.Text = [string]::Format($btnCancelFmt, $sec)
                        }

                        for ($tick = 0; $tick -lt 10; $tick++) {
                            if ($script:GUIController.CancelAutoRebootRequested -or -not $script:GUIController.Form.Visible) {
                                break
                            }
                            Wait-SPGuiResponsive -Milliseconds 100
                        }
                    }

                    if ($script:GUIController.CancelRebootButton) {
                        $script:GUIController.CancelRebootButton.Visible = $false
                    }

                    if ($script:GUIController.CancelAutoRebootRequested) {
                        if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                            $null = Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -OnlyIfArmedByInstaller
                        }
                        $cancelMsg = if ($t -and $t.RebootAutoCancelledLog) {
                            $t.RebootAutoCancelledLog
                        } else {
                            "Automatic reboot was cancelled by user. Click 'Restart Server Now' when ready."
                        }
                        $cancelTask = if ($t -and $t.RebootAutoCancelledTask) {
                            $t.RebootAutoCancelledTask
                        } else {
                            "Server reboot required (auto-reboot cancelled)"
                        }
                        Write-InstallLog $cancelMsg "Warning"
                        $script:GUIController.SetCurrentTask($cancelTask, $cancelMsg)
                        $script:GUIController.IsRunning = $false
                        $script:GUIController.StartButton.Enabled = $true
                        $script:GUIController.DoEvents()
                        return
                    }

                    if ($script:GUIController.Form.Visible) {
                        if ($script:GUIController.PSObject.Methods["ArmOneShotWinlogonAutoLogon"]) {
                            if ($script:GUIController.ArmOneShotWinlogonAutoLogon($false)) {
                                $script:GUIController.KeepArmedAutoLogonOnClose = $true
                                Write-InstallLog "[SECURITY] Armed one-time Windows AutoAdminLogon (AutoLogonCount=1) for '$($script:GUIController.CurrentAccount)' immediately before restart." "Info"
                            }
                        }
                        # Drain TrustedInstaller and stop UsoSvc/wuauserv/BITS right before Restart-Computer -Force
                        # so background CBS FOD Reservicing (FCAcquirerWUClient on WS2022/WS2025) cannot trap
                        # TrustedInstaller in StopPending during OS shutdown.
                        if (Get-Command Stop-SPCbsFodReservicingBeforeReboot -ErrorAction SilentlyContinue) {
                            Stop-SPCbsFodReservicingBeforeReboot -DrainTrustedInstaller
                        } elseif (Get-Command Stop-WindowsUpdateService -ErrorAction SilentlyContinue) {
                            Stop-WindowsUpdateService
                            try { & "$env:SystemRoot\System32\sc.exe" stop bits 2>&1 | Out-Null } catch { $null = $_ }
                        }
                        Write-InstallLog "Initiating automatic Windows system restart (Restart-Computer -Force)..." "Warning"
                        if ($script:InstallMutex) {
                            try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
                            try { $script:InstallMutex.Dispose() } catch { $null = $_ }
                            $script:InstallMutex = $null
                        }
                        Restart-Computer -Force
                        return
                    } else {
                        if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
                            $null = Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -OnlyIfArmedByInstaller
                        }
                        $script:GUIController.IsRunning = $false
                        Write-InstallLog "Installer window was closed during automatic reboot countdown - reboot aborted." "Warning"
                        return
                    }
                }
                else {
                    $manTitle = if ($t -and $t.RebootManualPromptTitle) { $t.RebootManualPromptTitle } else { "Server restart required" }
                    $manMsgFmt = if ($script:IsNetworkSource) {
                        if ($t -and $t.RebootNetworkShareManualPromptMsgFmt) { $t.RebootNetworkShareManualPromptMsgFmt } else { "Stage '{0}' requires a system reboot. After restart, the installer will attempt to resume automatically from the network share." }
                    } else {
                        if ($t -and $t.RebootManualPromptMsgFmt) { $t.RebootManualPromptMsgFmt } else { "Step '{0}' detected a pending reboot. Restart the server and the installer will resume automatically." }
                    }
                    $script:GUIController.SetCurrentTask(
                        $manTitle,
                        [string]::Format($manMsgFmt, $step.Name)
                    )
                    $script:GUIController.RebootButton.Visible = $true
                    $script:GUIController.IsRunning = $false
                    $script:GUIController.StartButton.Enabled = $true
                    $script:GUIController.DoEvents()
                    return
                }
            }
        }
        else {
            Update-ProgressStep -StepKey $step.Key -Status "failure" -Reason $stepErrorMsg
            $script:GUIController.RetryButton.Visible = $true
            $script:GUIController.SkipButton.Visible = $true
            $errTitle = Get-SPUiString -Key "StageErrorTitle" -Fallback "An error occurred!"
            $errDetail = Get-SPUiString -Key "StageErrorDetailFmt" -Fallback "Stage: {0}. Reason: {1}" -Args @($step.Name, $stepErrorMsg)
            $script:GUIController.SetCurrentTask($errTitle, $errDetail)

            $script:GUIController.UserActionRequested = "None"
            while ($script:GUIController.UserActionRequested -notin @("Retry", "Skip")) {
                Wait-SPGuiResponsive -Milliseconds 100
                if (-not $script:GUIController.Form.Visible) { return }
            }

            if ($script:GUIController.UserActionRequested -eq "Retry") {
                if ($script:GUIController.RetryButton) { $script:GUIController.RetryButton.Visible = $false }
                if ($script:GUIController.SkipButton) { $script:GUIController.SkipButton.Visible = $false }
                $script:GUIController.ForceRunStepId = $step.Key
                $idx--
                continue
            }
            elseif ($script:GUIController.UserActionRequested -eq "Skip") {
                if ($script:GUIController.RetryButton) { $script:GUIController.RetryButton.Visible = $false }
                if ($script:GUIController.SkipButton) { $script:GUIController.SkipButton.Visible = $false }
                Update-ProgressStep -StepKey $step.Key -Status "skipped"
                continue
            }
        }
    }

    if ($script:ResumePipelineFlagFile -and (Test-Path -LiteralPath $script:ResumePipelineFlagFile -ErrorAction SilentlyContinue)) {
        Remove-Item -LiteralPath $script:ResumePipelineFlagFile -Force -ErrorAction SilentlyContinue
    }
    Clear-PendingRebootMarker
    Remove-RunOnceResume
    # Production security guarantee: always disable Winlogon AutoAdminLogon and wipe temporary AutoLogon credentials when installation finishes
    if ($script:GUIController -and $script:GUIController.PSObject.Methods["ClearAutoLogonPassword"]) {
        $script:GUIController.ClearAutoLogonPassword($true)
        if ($script:GUIController.PSObject.Methods["UpdateAutoLogonStatusLabel"]) {
            $script:GUIController.UpdateAutoLogonStatusLabel()
        }
    }
    if (Get-Command Disable-SPWinlogonAutoLogon -ErrorAction SilentlyContinue) {
        $null = Disable-SPWinlogonAutoLogon -StateDir $StateDir -AccountName $detectedUser -ClearStateFile
    }
    Write-InstallLog "[SECURITY] Disabled Windows AutoAdminLogon and cleared temporary auto-logon credentials after installation completion." "Success"
    if (Get-Command Ensure-SPAdminDesktopShortcuts -ErrorAction SilentlyContinue) {
        try { $null = Ensure-SPAdminDesktopShortcuts -Include @("ULS", "SSMS", "IIS", "ISE", "WebRepair") } catch { $null = $_ }
    }
    if (Get-Command Initialize-SPSqlTlsAndLocalInstance -ErrorAction SilentlyContinue) {
        if (Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue) {
            try { Initialize-SPSqlTlsAndLocalInstance -EnsureRunning } catch { $null = $_ }
        }
    }
    Invoke-SPFinalUpdateStatusAudit
    $script:GUIController.IsRunning = $false
    $doneTitle = Get-SPUiString -Key "InstallerCompleteTitle" -Fallback "Installation completed successfully!"
    $doneSub = Get-SPUiString -Key "InstallerCompleteSub" -Fallback "All SharePoint 2013 deployment stages have been completed successfully."
    $doneBtn = Get-SPUiString -Key "InstallerBtnDone" -Fallback "Completed"
    $doneBanner = Get-SPUiString -Key "LogPipelineCompleteBanner" -Fallback " SHAREPOINT 2013 INSTALLATION PROCESS COMPLETED SUCCESSFULLY!"
    if ($script:GUIController -and $script:GUIController.SpShortTitle) {
        $doneSub = ($doneSub -replace 'SharePoint Foundation 2013', $script:GUIController.SpShortTitle -replace 'SharePoint 2013', $script:GUIController.SpShortTitle)
        $doneBanner = ($doneBanner -replace 'SHAREPOINT FOUNDATION 2013', $script:GUIController.SpShortTitle.ToUpperInvariant() -replace 'SHAREPOINT 2013', $script:GUIController.SpShortTitle.ToUpperInvariant())
    }
    $script:GUIController.SetCurrentTask($doneTitle, $doneSub)
    $script:GUIController.SetSubProgress(100, $doneTitle)
    $script:GUIController.StartButton.Text = $doneBtn
    $script:GUIController.StartButton.Enabled = $true
    Write-InstallLog "==========================================================" "Success"
    Write-InstallLog $doneBanner "Success"
    Write-InstallLog "==========================================================" "Success"
}

# ==============================================================================
# 11. WINDOW LAUNCH & EVENT HANDLERS
# ==============================================================================
$script:GUIController.Form.Add_Shown({
    if ($script:ShouldAutoResumePipeline) {
        $script:ShouldAutoResumePipeline = $false
        if ($script:GUIController.TabInstall) {
            $script:GUIController.TabControl.SelectedTab = $script:GUIController.TabInstall
        } else {
            $script:GUIController.SelectTab(3)
        }
        $script:GUIController.StartButton.Text = (Get-SPUiString -Key "InstallerBtnResume" -Fallback "Resuming...")
        $script:GUIController.StartButton.Enabled = $false
        $script:GUIController.DoEvents()

        $resumeTimer = New-Object System.Windows.Forms.Timer
        $resumeTimer.Interval = 350
        $resumeTimer.Add_Tick({
            param($timerObj, $e)
            $null = $e
            $timerObj.Stop()
            $timerObj.Dispose()
            Invoke-InstallationPipeline
        })
        $resumeTimer.Start()
    }
})

$script:GUIController.StartButton.Add_Click({
    $c = $script:GUIController
    $c.FlushPendingLanguageSync($true)
    $isComplete = ($c.RbComplete -and $c.RbComplete.Checked)
    $isStandalone = ($c.RbStandalone -and $c.RbStandalone.Checked)
    $isSingle = ($c.RbSingleServer -and $c.RbSingleServer.Checked)
    if (-not ($isComplete -or $isStandalone -or $isSingle)) {
        [System.Windows.Forms.MessageBox]::Show(
            "Please select the installation architecture mode first in the 'Installation Mode & Configuration' tab!",
            "Architecture Mode Required",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        $c.SelectTab(0)
        return
    }
    if ($c.PSObject.Methods["ValidateLocationFields"]) {
        if (-not $c.ValidateLocationFields()) {
            return
        }
    }
    if ($c.PSObject.Methods["EnsureLicenseOverrideAuthorized"]) {
        if (-not $c.EnsureLicenseOverrideAuthorized()) {
            return
        }
    }
    if ($c.PSObject.Methods["IsMode3PreConfigRequiredAndMissing"] -and $c.IsMode3PreConfigRequiredAndMissing()) {
        $isPlGate = ($c.CurrentLanguage -like "pl*")
        $gateTitle = if ($isPlGate) { "Wymagana wst$([char]0x0119)pna konfiguracja (Tryb 3)" } else { "Pre-Configuration Required (Mode 3)" }
        $gateMsg = if ($isPlGate) {
            "Tryb 3 (Farma pojedynczego serwera) wymaga wcze$([char]0x015B)niejszej, prawid$([char]0x0142)owej konfiguracji w Kreatorze Konfiguracji Produkt$([char]0x00F3)w (alias SQL, konta AD/SQL, bazy, port CA) przed uruchomieniem instalacji.`n`nCzy chcesz otworzy$([char]0x0107) Kreator Konfiguracji teraz?"
        } else {
            "Mode 3 (Single-Server Farm) requires completing and validating settings in the SharePoint Products Configuration Wizard (SQL alias, AD/SQL accounts, databases, CA port) before starting installation.`n`nDo you want to open the Configuration Wizard now?"
        }
        $ansPre = [System.Windows.Forms.MessageBox]::Show(
            $gateMsg,
            $gateTitle,
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        if ($ansPre -eq [System.Windows.Forms.DialogResult]::Yes) {
            $okPre = $c.OpenPreConfigWizard()
            if (-not $okPre) { return }
        } else {
            $c.SelectTab(0)
            return
        }
    }
    if ($c.PSObject.Methods["SaveModeStateQuiet"]) {
        $c.SaveModeStateQuiet()
    }
    Sync-SPPipelineRuntimeStateFromGui
    $c.RefreshInstallReadiness()
    $allCheckedPrepared = ($c.ChkAcceptEula -and $c.ChkAcceptEula.Checked) -and (-not ($c.PSObject.Methods["IsMode3PreConfigRequiredAndMissing"] -and $c.IsMode3PreConfigRequiredAndMissing()))
    if ($allCheckedPrepared -and $c.GridSteps -and $c.GridSteps.Rows.Count -gt 0) {
        foreach ($row in $c.GridSteps.Rows) {
            if ([bool]$row.Cells[0].Value -and $row.Tag -and (-not $row.Tag.IsDynamicRestart)) {
                if (-not $c.TestStepIsPrepared($row.Tag)) {
                    $allCheckedPrepared = $false
                    break
                }
            }
        }
    }
    if ((-not $c.IsInstallReady) -and (-not $allCheckedPrepared)) {
        $missingMsg = if ($c.MissingComponents -and $c.MissingComponents.Count -gt 0) {
            ($c.MissingComponents -join "`n - ")
        } else {
            "No prepared components found."
        }
        $c.ShowMessage(
            "Cannot start installation - the following required components are missing (download them in the 'Download' tab):`n`n - $missingMsg",
            "Installation Blocked",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        ) | Out-Null
        return
    }
    Invoke-InstallationPipeline
})

$script:GUIController.Form.Add_FormClosed({
    # Clean up AutoResume / resume_pipeline.flag when the user closes the window manually (i.e. not restarting)
    $keepForReboot = ($script:GUIController -and $script:GUIController.PSObject.Properties['KeepArmedAutoLogonOnClose'] -and [bool]$script:GUIController.KeepArmedAutoLogonOnClose)
    if (-not $keepForReboot) {
        if ($script:ResumePipelineFlagFile -and (Test-Path -LiteralPath $script:ResumePipelineFlagFile -ErrorAction SilentlyContinue)) {
            Remove-Item -LiteralPath $script:ResumePipelineFlagFile -Force -ErrorAction SilentlyContinue
        }
        Remove-RunOnceResume
    }
    if ($script:InstallMutex) {
        try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
        try { $script:InstallMutex.Dispose() } catch { $null = $_ }
        $script:InstallMutex = $null
    }
})

try {
    [System.Windows.Forms.Application]::Run($script:GUIController.Form)
}
finally {
    if ($script:InstallMutex) {
        try { $script:InstallMutex.ReleaseMutex() } catch { $null = $_ }
        try { $script:InstallMutex.Dispose() } catch { $null = $_ }
        $script:InstallMutex = $null
    }
}
