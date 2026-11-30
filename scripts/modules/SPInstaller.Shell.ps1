<#
.SYNOPSIS
    Desktop/Start Menu shortcuts, icon resolution, SQL client aliases, Win32 LogonUser, and local sync helpers.

.NOTES
    Module:   SPInstaller.Shell.ps1
    Encoding: UTF-8 with BOM
#>

function Ensure-SPInstallerPublicShortcuts {
    [CmdletBinding()]
    param([string]$LocalWorkRoot = "")
    $workRoot = if (-not [string]::IsNullOrWhiteSpace($LocalWorkRoot)) {
        (Remove-SPProviderPrefix -InputPath $LocalWorkRoot).TrimEnd('\')
    } else {
        Get-SPInstallerLocalWorkRoot
    }
    if ([string]::IsNullOrWhiteSpace($workRoot)) { return }

    try {
        if (-not (Test-Path -LiteralPath $workRoot -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $workRoot -Force -ErrorAction SilentlyContinue | Out-Null
        }
    } catch { $null = $_ }

    # 1. Create launcher shortcut inside C:\ProgramData\sp-install\install-sp.lnk
    $wsh = $null; $lnk = $null
    try {
        $targetScript = Join-Path $workRoot "install-sp.ps1"
        $launcherLnk = Join-Path $workRoot "install-sp.lnk"
        $legacyLnk = Join-Path $workRoot "Install_SharePoint2013.lnk"
        if (Test-Path -LiteralPath $legacyLnk -ErrorAction SilentlyContinue) {
            Remove-Item -LiteralPath $legacyLnk -Force -ErrorAction SilentlyContinue
        }
        $legacyScript = Join-Path $workRoot "Install_SharePoint2013.ps1"
        if ((Test-Path -LiteralPath $targetScript -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $legacyScript -ErrorAction SilentlyContinue)) {
            Remove-Item -LiteralPath $legacyScript -Force -ErrorAction SilentlyContinue
        }
        $psExe = if (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe" }
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut($launcherLnk)
        $lnk.TargetPath = $psExe
        $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$targetScript`""
        $lnk.WorkingDirectory = $workRoot
        $lnk.IconLocation = "$psExe,0"
        $lnk.Description = "SharePoint Unified Installer ($targetScript)"
        $lnk.Save()
    } catch { $null = $_ } finally {
        if ($null -ne $lnk) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($lnk) } catch { $null = $_ } }
        if ($null -ne $wsh) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch { $null = $_ } }
    }

    # 2. Create Public Desktop shortcut (C:\Users\Public\Desktop\sp-install.lnk) for all users
    $pubDesktop = try { [Environment]::GetFolderPath('CommonDesktopDirectory') } catch { "" }
    if ([string]::IsNullOrWhiteSpace($pubDesktop) -or -not (Test-Path -LiteralPath $pubDesktop -ErrorAction SilentlyContinue)) {
        $pubDesktop = "C:\Users\Public\Desktop"
    }
    $pubShortcutCreated = $false
    $wsh2 = $null; $dLnk = $null
    try {
        if (Test-Path -LiteralPath $pubDesktop -ErrorAction SilentlyContinue) {
            $pubLnkPath = Join-Path $pubDesktop "sp-install.lnk"
            $wsh2 = New-Object -ComObject WScript.Shell
            $dLnk = $wsh2.CreateShortcut($pubLnkPath)
            $dLnk.TargetPath = $workRoot
            $dLnk.WorkingDirectory = $workRoot
            $dLnk.IconLocation = "$env:windir\System32\shell32.dll,3"
            $dLnk.Description = "SharePoint Installer Workspace ($workRoot)"
            $dLnk.Save()
            if (Test-Path -LiteralPath $pubLnkPath -ErrorAction SilentlyContinue) {
                $pubShortcutCreated = $true
            }
        }
    } catch { $null = $_ } finally {
        if ($null -ne $dLnk) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($dLnk) } catch { $null = $_ } }
        if ($null -ne $wsh2) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh2) } catch { $null = $_ } }
    }

    # Fallback: if current user is not elevated yet and couldn't write to Public Desktop, place shortcut on current user's Desktop until elevated
    if (-not $pubShortcutCreated) {
        $wsh3 = $null; $uLnk = $null
        try {
            $userDesktop = [Environment]::GetFolderPath('Desktop')
            if (-not [string]::IsNullOrWhiteSpace($userDesktop) -and (Test-Path -LiteralPath $userDesktop -ErrorAction SilentlyContinue)) {
                $uLnkPath = Join-Path $userDesktop "sp-install.lnk"
                $wsh3 = New-Object -ComObject WScript.Shell
                $uLnk = $wsh3.CreateShortcut($uLnkPath)
                $uLnk.TargetPath = $workRoot
                $uLnk.WorkingDirectory = $workRoot
                $uLnk.IconLocation = "$env:windir\System32\shell32.dll,3"
                $uLnk.Description = "SharePoint Installer Workspace ($workRoot)"
                $uLnk.Save()
            }
        } catch { $null = $_ } finally {
            if ($null -ne $uLnk) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($uLnk) } catch { $null = $_ } }
            if ($null -ne $wsh3) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh3) } catch { $null = $_ } }
        }
    } else {
        # Remove duplicate per-user Desktop sp-install.lnk if Public Desktop sp-install.lnk exists
        try {
            $userDirs = @(Get-ChildItem -Path "C:\Users" -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne "Public" })
            foreach ($ud in $userDirs) {
                $dupLnk = Join-Path $ud.FullName "Desktop\sp-install.lnk"
                if (Test-Path -LiteralPath $dupLnk -ErrorAction SilentlyContinue) {
                    Remove-Item -LiteralPath $dupLnk -Force -ErrorAction SilentlyContinue
                }
            }
        } catch { $null = $_ }
    }
}

function New-SPNetworkInstallerShortcut {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$LocalWorkRoot,
        [Parameter(Mandatory = $false)][string]$NetworkProjectRoot = ""
    )
    if (-not [string]::IsNullOrWhiteSpace($NetworkProjectRoot)) {
        Save-SPNetworkSourceInfo -NetworkRoot $NetworkProjectRoot -LocalWorkRoot $LocalWorkRoot
    }
    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $LocalWorkRoot
}

function Initialize-SPDesktopIconHelper {
    [CmdletBinding()]
    param()
    if ([System.Management.Automation.PSTypeName]'SPDesktopIconHelper'.Type) { return $true }
    try {
        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class SPDesktopIconHelper {
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    public static extern uint ExtractIconEx(string lpszFile, int nIconIndex, IntPtr phiconLarge, IntPtr phiconSmall, uint nIcons);

    [DllImport("shell32.dll")]
    public static extern void SHChangeNotify(int wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);
}
"@ -ErrorAction Stop
        return $true
    } catch {
        return $false
    }
}

function Resolve-SPNativeProbePath {
    [CmdletBinding()]
    param([string]$FilePath)
    if ([string]::IsNullOrWhiteSpace($FilePath)) { return "" }
    $expanded = [Environment]::ExpandEnvironmentVariables($FilePath.Trim().Trim('"'))
    if (Test-Path -LiteralPath $expanded -PathType Leaf -ErrorAction SilentlyContinue) {
        return $expanded
    }
    try {
        if ([Environment]::Is64BitOperatingSystem -and (-not [Environment]::Is64BitProcess) -and $expanded -match '(?i)^([A-Z]:\\[^\\]+)\\System32\\(.+)$') {
            $sysnativeCand = "$($matches[1])\Sysnative\$($matches[2])"
            if (Test-Path -LiteralPath $sysnativeCand -PathType Leaf -ErrorAction SilentlyContinue) {
                return $sysnativeCand
            }
        }
    } catch { $null = $_ }
    return ""
}

function Test-SPIcoHasMinimumSize {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [int]$MinDimension = 32
    )
    try {
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        if ($bytes.Length -lt 22) { return $false }
        $reserved = [BitConverter]::ToUInt16($bytes, 0)
        $icoType  = [BitConverter]::ToUInt16($bytes, 2)
        $count    = [BitConverter]::ToUInt16($bytes, 4)
        if ($reserved -ne 0 -or $icoType -ne 1 -or $count -eq 0) { return $false }
        for ($i = 0; $i -lt $count; $i++) {
            $off = 6 + ($i * 16)
            if (($off + 16) -gt $bytes.Length) { break }
            $w = [int]$bytes[$off]
            $h = [int]$bytes[$off + 1]
            if ($w -eq 0) { $w = 256 }
            if ($h -eq 0) { $h = 256 }
            if ($w -ge $MinDimension -and $h -ge $MinDimension) {
                return $true
            }
        }
    } catch { $null = $_ }
    return $false
}

function Test-SPIconLocationValid {
    [CmdletBinding()]
    param(
        [string]$IconSpec,
        [int]$MinIcoSize = 0
    )
    if ([string]::IsNullOrWhiteSpace($IconSpec)) { return $false }
    $filePart = $IconSpec.Trim()
    $idx = 0
    if ($filePart -match '^(.*),\s*(-?\d+)\s*$') {
        $filePart = $matches[1].Trim().Trim('"')
        $idx = [int]$matches[2]
    } else {
        $filePart = $filePart.Trim('"')
    }
    if ([string]::IsNullOrWhiteSpace($filePart)) { return $false }
    $probe = Resolve-SPNativeProbePath -FilePath $filePart
    if ([string]::IsNullOrWhiteSpace($probe)) { return $false }

    if ($probe -match '(?i)\.ico$') {
        $effMin = if ($MinIcoSize -gt 0) { $MinIcoSize } else { 16 }
        return (Test-SPIcoHasMinimumSize -Path $probe -MinDimension $effMin)
    }

    if (Initialize-SPDesktopIconHelper) {
        try {
            $cnt = [SPDesktopIconHelper]::ExtractIconEx($probe, -1, [IntPtr]::Zero, [IntPtr]::Zero, 0)
            if ($cnt -eq 0 -or $cnt -eq [uint32]::MaxValue) { return $false }
            if ($idx -ge 0 -and ([uint32]$idx -ge $cnt)) { return $false }
            return $true
        } catch { $null = $_ }
    }
    return $true
}

function Resolve-SPShortcutIconLocation {
    [CmdletBinding()]
    param(
        [string[]]$Candidates,
        [int]$MinIcoSize = 32,
        [string]$DefaultFallback = ""
    )
    $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } elseif ($env:windir) { $env:windir } else { "C:\Windows" }
    if ([string]::IsNullOrWhiteSpace($DefaultFallback)) {
        $DefaultFallback = "$sysRoot\System32\shell32.dll,13"
    }
    foreach ($cand in @($Candidates)) {
        if ([string]::IsNullOrWhiteSpace($cand)) { continue }
        $norm = $cand.Trim()
        if ($norm -notmatch ',\s*-?\d+\s*$') {
            $norm = "$norm,0"
        }
        $filePart = ""
        $idxPart  = "0"
        if ($norm -match '^(.*),\s*(-?\d+)\s*$') {
            $filePart = [Environment]::ExpandEnvironmentVariables($matches[1].Trim().Trim('"'))
            $idxPart  = $matches[2]
        }
        if ([string]::IsNullOrWhiteSpace($filePart)) { continue }
        $cleanSpec = "$filePart,$idxPart"
        if (Test-SPIconLocationValid -IconSpec $cleanSpec -MinIcoSize $MinIcoSize) {
            return $cleanSpec
        }
    }
    return [Environment]::ExpandEnvironmentVariables($DefaultFallback)
}

function Invoke-SPNotifyShellIconRefresh {
    [CmdletBinding()]
    param()
    if (Initialize-SPDesktopIconHelper) {
        try {
            # SHCNE_ASSOCCHANGED (0x08000000), SHCNF_IDLIST (0x0000)
            [SPDesktopIconHelper]::SHChangeNotify(0x08000000, 0x0000, [IntPtr]::Zero, [IntPtr]::Zero)
        } catch { $null = $_ }
    }
}

function Get-SPPublicDesktopDirectory {
    [CmdletBinding()]
    param()
    $pubDesktop = try { [Environment]::GetFolderPath('CommonDesktopDirectory') } catch { "" }
    if ([string]::IsNullOrWhiteSpace($pubDesktop) -or (-not (Test-Path -LiteralPath $pubDesktop -ErrorAction SilentlyContinue))) {
        if (-not [string]::IsNullOrWhiteSpace($env:PUBLIC) -and (Test-Path -LiteralPath (Join-Path $env:PUBLIC "Desktop") -ErrorAction SilentlyContinue)) {
            $pubDesktop = Join-Path $env:PUBLIC "Desktop"
        } elseif (Test-Path -LiteralPath "C:\Users\Public\Desktop" -ErrorAction SilentlyContinue) {
            $pubDesktop = "C:\Users\Public\Desktop"
        } else {
            $pubDesktop = try { [Environment]::GetFolderPath('Desktop') } catch { "" }
        }
    }
    return $pubDesktop
}

function Set-SPDesktopShortcut {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Name,
        [Parameter(Mandatory = $true)][string]$TargetPath,
        [string]$Arguments = "",
        [string]$WorkingDirectory = "",
        [string]$IconLocation = "",
        [string]$Description = "",
        [string]$DesktopDir = ""
    )
    if ([string]::IsNullOrWhiteSpace($DesktopDir)) {
        $DesktopDir = Get-SPPublicDesktopDirectory
    }
    if ([string]::IsNullOrWhiteSpace($DesktopDir) -or (-not (Test-Path -LiteralPath $DesktopDir -ErrorAction SilentlyContinue))) {
        return $false
    }

    $cleanBase = $Name.Trim() -replace '(?i)\.(lnk|url)$', ''
    $lnkPath   = Join-Path $DesktopDir "$cleanBase.lnk"
    $staleUrl  = Join-Path $DesktopDir "$cleanBase.url"

    foreach ($oldPath in @($lnkPath, $staleUrl)) {
        if (Test-Path -LiteralPath $oldPath -ErrorAction SilentlyContinue) {
            try { Remove-Item -LiteralPath $oldPath -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
        }
    }

    $wsh = $null
    $lnk = $null
    try {
        $wsh = New-Object -ComObject WScript.Shell
        $lnk = $wsh.CreateShortcut($lnkPath)
        $lnk.TargetPath = $TargetPath
        if (-not [string]::IsNullOrWhiteSpace($Arguments)) {
            $lnk.Arguments = $Arguments
        }
        if (-not [string]::IsNullOrWhiteSpace($WorkingDirectory)) {
            $lnk.WorkingDirectory = $WorkingDirectory
        }
        if (-not [string]::IsNullOrWhiteSpace($IconLocation)) {
            $lnk.IconLocation = $IconLocation
        }
        if (-not [string]::IsNullOrWhiteSpace($Description)) {
            $lnk.Description = $Description
        }
        $lnk.Save()
        return (Test-Path -LiteralPath $lnkPath -ErrorAction SilentlyContinue)
    } catch {
        return $false
    } finally {
        if ($null -ne $lnk) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($lnk) } catch { $null = $_ } }
        if ($null -ne $wsh) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch { $null = $_ } }
    }
}

function Get-SPStartMenuIconLocation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$FolderFilter,
        [Parameter(Mandatory = $true)][string]$ShortcutFilter
    )
    $results = New-Object 'System.Collections.Generic.List[string]'
    try {
        $smBase = Join-Path $env:ProgramData "Microsoft\Windows\Start Menu\Programs"
        if (-not (Test-Path -LiteralPath $smBase -ErrorAction SilentlyContinue)) { return @() }
        $dirs = @(Get-ChildItem -LiteralPath $smBase -Directory -Filter $FolderFilter -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
        foreach ($d in $dirs) {
            $lnks = @(Get-ChildItem -LiteralPath $d.FullName -File -Filter $ShortcutFilter -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
            foreach ($f in $lnks) {
                $wsh = $null; $sh = $null
                try {
                    $wsh = New-Object -ComObject WScript.Shell
                    $sh = $wsh.CreateShortcut($f.FullName)
                    if ($sh) {
                        $rawIcon = [string]$sh.IconLocation
                        if (-not [string]::IsNullOrWhiteSpace($rawIcon)) {
                            if ($rawIcon -match '^,\s*(-?\d+)$' -and (-not [string]::IsNullOrWhiteSpace($sh.TargetPath))) {
                                $rawIcon = "$($sh.TargetPath),$($matches[1])"
                            }
                            if (-not [string]::IsNullOrWhiteSpace($rawIcon) -and (-not $results.Contains($rawIcon))) {
                                $results.Add($rawIcon)
                            }
                        }
                        if (-not [string]::IsNullOrWhiteSpace($sh.TargetPath)) {
                            $tSpec = "$($sh.TargetPath),0"
                            if (-not $results.Contains($tSpec)) { $results.Add($tSpec) }
                        }
                    }
                } catch { $null = $_ } finally {
                    if ($null -ne $sh)  { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sh) }  catch { $null = $_ } }
                    if ($null -ne $wsh) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch { $null = $_ } }
                }
            }
        }
    } catch { $null = $_ }
    return @($results)
}

function Resolve-SPSsmsExecutablePath {
    [CmdletBinding()]
    param()
    $pf86 = if (${env:ProgramFiles(x86)}) { ${env:ProgramFiles(x86)} } else { "C:\Program Files (x86)" }
    $pf64 = if ($env:ProgramFiles) { $env:ProgramFiles } else { "C:\Program Files" }
    $candidates = @(
        "$pf64\Microsoft SQL Server Management Studio 21\Release\Common7\IDE\SSMS.exe",
        "$pf86\Microsoft SQL Server Management Studio 21\Release\Common7\IDE\SSMS.exe",
        "$pf86\Microsoft SQL Server Management Studio 20\Common7\IDE\Ssms.exe",
        "$pf64\Microsoft SQL Server Management Studio 20\Common7\IDE\Ssms.exe",
        "$pf86\Microsoft SQL Server Management Studio 19\Common7\IDE\Ssms.exe",
        "$pf64\Microsoft SQL Server Management Studio 19\Common7\IDE\Ssms.exe",
        "$pf86\Microsoft SQL Server Management Studio 18\Common7\IDE\Ssms.exe",
        "$pf64\Microsoft SQL Server Management Studio 18\Common7\IDE\Ssms.exe",
        "$pf86\Microsoft SQL Server\140\Tools\Binn\ManagementStudio\Ssms.exe",
        "$pf86\Microsoft SQL Server\130\Tools\Binn\ManagementStudio\Ssms.exe",
        "$pf86\Microsoft SQL Server\120\Tools\Binn\ManagementStudio\Ssms.exe",
        "$pf86\Microsoft SQL Server\110\Tools\Binn\ManagementStudio\Ssms.exe"
    )
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c -PathType Leaf -ErrorAction SilentlyContinue) { return $c }
    }
    foreach ($rk in @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Ssms.exe",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Ssms.exe"
    )) {
        try {
            if (Test-Path -LiteralPath $rk -ErrorAction SilentlyContinue) {
                $val = (Get-ItemProperty -LiteralPath $rk -ErrorAction SilentlyContinue).'(default)'
                if (-not [string]::IsNullOrWhiteSpace($val)) {
                    $clean = $val.Trim().Trim('"')
                    if (Test-Path -LiteralPath $clean -PathType Leaf -ErrorAction SilentlyContinue) { return $clean }
                }
            }
        } catch { $null = $_ }
    }
    foreach ($pfRoot in (@($pf86, $pf64) | Select-Object -Unique)) {
        if (-not (Test-Path -LiteralPath $pfRoot -ErrorAction SilentlyContinue)) { continue }
        try {
            $ssmsDirs = @(Get-ChildItem -LiteralPath $pfRoot -Directory -Filter "Microsoft SQL Server Management Studio*" -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
            foreach ($sd in $ssmsDirs) {
                foreach ($rel in @("Common7\IDE\Ssms.exe", "Release\Common7\IDE\SSMS.exe")) {
                    $probe = Join-Path $sd.FullName $rel
                    if (Test-Path -LiteralPath $probe -PathType Leaf -ErrorAction SilentlyContinue) { return $probe }
                }
            }
        } catch { $null = $_ }
    }
    try {
        $smBase = Join-Path $env:ProgramData "Microsoft\Windows\Start Menu\Programs"
        if (Test-Path -LiteralPath $smBase -ErrorAction SilentlyContinue) {
            $smLnks = @(Get-ChildItem -Path $smBase -Filter "*Management Studio*.lnk" -Recurse -File -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
            foreach ($smLnk in $smLnks) {
                $wsh = $null; $sh = $null
                try {
                    $wsh = New-Object -ComObject WScript.Shell
                    $sh = $wsh.CreateShortcut($smLnk.FullName)
                    if ($sh -and (-not [string]::IsNullOrWhiteSpace($sh.TargetPath)) -and (Test-Path -LiteralPath $sh.TargetPath -PathType Leaf -ErrorAction SilentlyContinue)) {
                        return $sh.TargetPath
                    }
                } catch { $null = $_ } finally {
                    if ($null -ne $sh)  { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($sh) }  catch { $null = $_ } }
                    if ($null -ne $wsh) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wsh) } catch { $null = $_ } }
                }
            }
        }
    } catch { $null = $_ }
    return ""
}

function Resolve-SPUlsViewerExecutablePath {
    [CmdletBinding()]
    param()
    $pf64 = if ($env:ProgramFiles) { $env:ProgramFiles } else { "C:\Program Files" }
    $pf86 = if (${env:ProgramFiles(x86)}) { ${env:ProgramFiles(x86)} } else { "C:\Program Files (x86)" }
    foreach ($c in (@(
        "C:\Program Files\ULSViewer\ulsviewer.exe",
        "$pf64\ULSViewer\ulsviewer.exe",
        "$pf86\ULSViewer\ulsviewer.exe"
    ) | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $c -PathType Leaf -ErrorAction SilentlyContinue) { return $c }
    }
    return ""
}

function Ensure-SPSharePointWebDesktopShortcuts {
    [CmdletBinding()]
    param(
        [string]$CentralAdminUrl = "",
        [string]$SampleSiteUrl = "",
        [string]$DesktopDir = ""
    )
    if ([string]::IsNullOrWhiteSpace($DesktopDir)) {
        $DesktopDir = Get-SPPublicDesktopDirectory
    }
    $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } elseif ($env:windir) { $env:windir } else { "C:\Windows" }
    $commonFiles = if ($env:CommonProgramFiles) { $env:CommonProgramFiles } else { "C:\Program Files\Common Files" }
    $extBase = Join-Path $commonFiles "Microsoft Shared\Web Server Extensions"
    $explorerExe = "$sysRoot\explorer.exe"

    $smCaIcons = @(Get-SPStartMenuIconLocation -FolderFilter "Microsoft SharePoint*" -ShortcutFilter "*Central Administration*.lnk")
    $psConfigIcons = @()
    $faviconIcons  = @()
    foreach ($hv in @("16", "15", "14")) {
        $psConfigIcons += "$extBase\$hv\BIN\PSCONFIGUI.EXE,0"
        $faviconIcons  += "$extBase\$hv\TEMPLATE\IMAGES\favicon.ico,0"
    }

    $updated = $false
    $caClean = if ($CentralAdminUrl) { $CentralAdminUrl.Trim() } else { "" }
    $siteClean = if ($SampleSiteUrl) { $SampleSiteUrl.Trim() } else { "" }

    if (-not [string]::IsNullOrWhiteSpace($caClean)) {
        $caIcon = Resolve-SPShortcutIconLocation -Candidates (@($smCaIcons) + @($psConfigIcons) + @($faviconIcons) + @("$sysRoot\System32\ieframe.dll,0", "$sysRoot\System32\shell32.dll,13")) -MinIcoSize 32 -DefaultFallback "$sysRoot\System32\shell32.dll,13"
        if (Set-SPDesktopShortcut -Name "SharePoint Central Administration" -TargetPath $explorerExe -Arguments $caClean -WorkingDirectory $sysRoot -IconLocation $caIcon -Description "SharePoint Central Administration ($caClean)" -DesktopDir $DesktopDir) {
            $updated = $true
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($siteClean)) {
        $siteIcon = Resolve-SPShortcutIconLocation -Candidates (@($faviconIcons) + @($psConfigIcons) + @($smCaIcons) + @("$sysRoot\System32\shell32.dll,13")) -MinIcoSize 32 -DefaultFallback "$sysRoot\System32\shell32.dll,13"
        if (Set-SPDesktopShortcut -Name "SharePoint Sample Site" -TargetPath $explorerExe -Arguments $siteClean -WorkingDirectory $sysRoot -IconLocation $siteIcon -Description "SharePoint Sample Site ($siteClean)" -DesktopDir $DesktopDir) {
            $updated = $true
        }
    }

    if ($updated) {
        Invoke-SPNotifyShellIconRefresh
    }
    return $updated
}

function Ensure-SPAdminDesktopShortcuts {
    [CmdletBinding()]
    param(
        [string[]]$Include = @("ULS", "SSMS", "IIS", "ISE", "WebRepair"),
        [string]$DesktopDir = ""
    )
    if ([string]::IsNullOrWhiteSpace($DesktopDir)) {
        $DesktopDir = Get-SPPublicDesktopDirectory
    }
    if ([string]::IsNullOrWhiteSpace($DesktopDir) -or (-not (Test-Path -LiteralPath $DesktopDir -ErrorAction SilentlyContinue))) {
        return $false
    }

    $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } elseif ($env:windir) { $env:windir } else { "C:\Windows" }
    $sysDriveRoot = if ($env:SystemDrive) { "$env:SystemDrive\" } else { "C:\" }
    $updated = $false

    if ($Include -contains "ULS") {
        $ulsExe = Resolve-SPUlsViewerExecutablePath
        if (-not [string]::IsNullOrWhiteSpace($ulsExe)) {
            $ulsIcon = Resolve-SPShortcutIconLocation -Candidates @("$ulsExe,0", "$sysRoot\System32\shell32.dll,22") -DefaultFallback "$sysRoot\System32\shell32.dll,22"
            if (Set-SPDesktopShortcut -Name "ULS Viewer" -TargetPath $ulsExe -WorkingDirectory (Split-Path -Parent $ulsExe) -IconLocation $ulsIcon -Description "Microsoft ULS Viewer (SharePoint ULS Logs)" -DesktopDir $DesktopDir) {
                $updated = $true
            }
        }
    }

    if ($Include -contains "SSMS") {
        $ssmsExe = Resolve-SPSsmsExecutablePath
        if (-not [string]::IsNullOrWhiteSpace($ssmsExe)) {
            $smSsmsIcons = @(Get-SPStartMenuIconLocation -FolderFilter "Microsoft SQL Server Tools*" -ShortcutFilter "*Management Studio*.lnk")
            $ssmsIcon = Resolve-SPShortcutIconLocation -Candidates (@("$ssmsExe,0") + @($smSsmsIcons) + @("$sysRoot\System32\imageres.dll,109", "$sysRoot\System32\shell32.dll,21")) -DefaultFallback "$sysRoot\System32\shell32.dll,21"
            if (Set-SPDesktopShortcut -Name "SQL Server Management Studio" -TargetPath $ssmsExe -WorkingDirectory (Split-Path -Parent $ssmsExe) -IconLocation $ssmsIcon -Description "Microsoft SQL Server Management Studio" -DesktopDir $DesktopDir) {
                $updated = $true
            }
        }
    }

    if ($Include -contains "IIS") {
        $inetMgr = "$sysRoot\System32\inetsrv\InetMgr.exe"
        if (-not [string]::IsNullOrWhiteSpace((Resolve-SPNativeProbePath -FilePath $inetMgr))) {
            $iisIcon = Resolve-SPShortcutIconLocation -Candidates @("$inetMgr,0", "$sysRoot\System32\inetsrv\iisui.dll,0", "$sysRoot\System32\imageres.dll,109", "$sysRoot\System32\shell32.dll,13") -DefaultFallback "$sysRoot\System32\shell32.dll,13"
            if (Set-SPDesktopShortcut -Name "IIS Manager" -TargetPath $inetMgr -WorkingDirectory "$sysRoot\System32\inetsrv" -IconLocation $iisIcon -Description "Internet Information Services (IIS) Manager" -DesktopDir $DesktopDir) {
                $updated = $true
            }
        }
    }

    if ($Include -contains "ISE") {
        $psIse = "$sysRoot\System32\WindowsPowerShell\v1.0\powershell_ise.exe"
        if (-not [string]::IsNullOrWhiteSpace((Resolve-SPNativeProbePath -FilePath $psIse))) {
            $iseIcon = Resolve-SPShortcutIconLocation -Candidates @("$psIse,0", "$sysRoot\System32\WindowsPowerShell\v1.0\powershell.exe,0") -DefaultFallback "$sysRoot\System32\WindowsPowerShell\v1.0\powershell.exe,0"
            if (Set-SPDesktopShortcut -Name "PowerShell ISE" -TargetPath $psIse -WorkingDirectory $sysDriveRoot -IconLocation $iseIcon -Description "Windows PowerShell ISE (SharePoint Management Snap-in)" -DesktopDir $DesktopDir) {
                $updated = $true
            }
        }
    }

    if ($Include -contains "WebRepair") {
        # Repair any previously created broken URL .lnk shortcuts (white icons) on Desktop
        $caRepairUrl = ""
        $siteRepairUrl = ""
        foreach ($pair in @(
            @{ Name = "SharePoint Central Administration"; IsCa = $true },
            @{ Name = "SharePoint Sample Site"; IsCa = $false }
        )) {
            $candLnk = Join-Path $DesktopDir "$($pair.Name).lnk"
            if (-not (Test-Path -LiteralPath $candLnk -ErrorAction SilentlyContinue)) { continue }
            $wshChk = $null; $shChk = $null
            try {
                $wshChk = New-Object -ComObject WScript.Shell
                $shChk = $wshChk.CreateShortcut($candLnk)
                $tRaw = [string]$shChk.TargetPath
                $aRaw = [string]$shChk.Arguments
                $iRaw = [string]$shChk.IconLocation
                $needsRepair = ($tRaw -match '(?i)https?:[\\/]') -or ([string]::IsNullOrWhiteSpace($iRaw)) -or ($iRaw -match '^,\s*0$') -or (-not (Test-SPIconLocationValid -IconSpec $iRaw -MinIcoSize 16))
                if ($needsRepair) {
                    $foundUrl = ""
                    if ($aRaw -match '(?i)(https?://[^\s"]+)') {
                        $foundUrl = $matches[1]
                    } elseif ($tRaw -match '(?i)(https?://[^\s"]+)') {
                        $foundUrl = $matches[1]
                    } elseif ($tRaw -match '(?i)(https?):\\+(.+)$') {
                        $foundUrl = "$($matches[1])://$($matches[2] -replace '\\', '/')"
                    }
                    if (-not [string]::IsNullOrWhiteSpace($foundUrl)) {
                        if ($pair.IsCa) { $caRepairUrl = $foundUrl } else { $siteRepairUrl = $foundUrl }
                    }
                }
            } catch { $null = $_ } finally {
                if ($null -ne $shChk)  { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shChk) }  catch { $null = $_ } }
                if ($null -ne $wshChk) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wshChk) } catch { $null = $_ } }
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($caRepairUrl) -or -not [string]::IsNullOrWhiteSpace($siteRepairUrl)) {
            if (Ensure-SPSharePointWebDesktopShortcuts -CentralAdminUrl $caRepairUrl -SampleSiteUrl $siteRepairUrl -DesktopDir $DesktopDir) {
                $updated = $true
            }
        }
    }

    if ($updated) {
        Invoke-SPNotifyShellIconRefresh
    }
    return $updated
}

function Move-SPLegacyDesktopWorkRoots {
    [CmdletBinding()]
    param([string]$TargetWorkRoot = "")
    $destRoot = if (-not [string]::IsNullOrWhiteSpace($TargetWorkRoot)) {
        (Remove-SPProviderPrefix -InputPath $TargetWorkRoot).TrimEnd('\')
    } else {
        Get-SPInstallerLocalWorkRoot
    }
    if ([string]::IsNullOrWhiteSpace($destRoot)) { return }
    $isAdminMig = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) { Test-SPIsAdministrator } else { $false }
    if ((-not $isAdminMig) -and (Test-Path -LiteralPath $destRoot -ErrorAction SilentlyContinue)) { return }

    $candidateDirs = New-Object System.Collections.Generic.List[string]
    try {
        $userDirs = @(Get-ChildItem -Path "C:\Users" -Directory -ErrorAction SilentlyContinue)
        foreach ($ud in $userDirs) {
            $cand = Join-Path $ud.FullName "Desktop\sp-install"
            if ((Test-Path -LiteralPath $cand -PathType Container -ErrorAction SilentlyContinue) -and ($cand.ToLower() -ne $destRoot.ToLower())) {
                $candidateDirs.Add($cand)
            }
        }
    } catch { $null = $_ }

    foreach ($oldDir in $candidateDirs) {
        try {
            if (-not (Test-Path -LiteralPath $destRoot -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $destRoot -Force -ErrorAction SilentlyContinue | Out-Null
            }
            $copyFailed = $false
            $allItems = @(Get-ChildItem -LiteralPath $oldDir -Recurse -Force -ErrorAction SilentlyContinue)
            foreach ($it in $allItems) {
                $rel = $it.FullName.Substring($oldDir.Length).TrimStart('\')
                if ([string]::IsNullOrWhiteSpace($rel)) { continue }
                $targetPath = Join-Path $destRoot $rel
                if ($it.PSIsContainer) {
                    if (-not (Test-Path -LiteralPath $targetPath -ErrorAction SilentlyContinue)) {
                        try { New-Item -ItemType Directory -Path $targetPath -Force -ErrorAction Stop | Out-Null } catch { $copyFailed = $true }
                    }
                } else {
                    $parentDir = Split-Path -Parent $targetPath
                    if (-not (Test-Path -LiteralPath $parentDir -ErrorAction SilentlyContinue)) {
                        try { New-Item -ItemType Directory -Path $parentDir -Force -ErrorAction Stop | Out-Null } catch { $copyFailed = $true }
                    }
                    $shouldCopy = $true
                    if (Test-Path -LiteralPath $targetPath -ErrorAction SilentlyContinue) {
                        $destInfo = Get-Item -LiteralPath $targetPath -ErrorAction SilentlyContinue
                        if ($destInfo -and $destInfo.LastWriteTimeUtc -ge $it.LastWriteTimeUtc) {
                            $shouldCopy = $false
                        }
                    }
                    if ($shouldCopy) {
                        try {
                            Copy-Item -LiteralPath $it.FullName -Destination $targetPath -Force -ErrorAction Stop
                        } catch {
                            $copyFailed = $true
                            Write-Warning "[SP-INSTALLER] Could not migrate legacy file '$($it.FullName)': $($_.Exception.Message)"
                        }
                    }
                }
            }
            if (-not $copyFailed) {
                Remove-Item -LiteralPath $oldDir -Recurse -Force -ErrorAction SilentlyContinue
            } else {
                Write-Warning "[SP-INSTALLER] Legacy directory '$oldDir' preserved because one or more files could not be migrated."
            }
        } catch { $null = $_ }
    }
}

function Sync-SPInstallerLocalCopy {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$SourceRoot,
        [string]$LocalWorkRoot = "",
        [switch]$ForceCopyAll,
        [switch]$CleanOnUpdate
    )
    $cleanSource = Resolve-SPCanonicalNetworkPath -PathToResolve $SourceRoot
    $destRoot = if (-not [string]::IsNullOrWhiteSpace($LocalWorkRoot)) {
        (Remove-SPProviderPrefix -InputPath $LocalWorkRoot).TrimEnd('\')
    } else {
        Get-SPInstallerLocalWorkRoot
    }

    if ([string]::IsNullOrWhiteSpace($cleanSource) -or -not (Test-Path -LiteralPath $cleanSource -ErrorAction SilentlyContinue)) {
        return [PSCustomObject]@{
            Success        = $false
            NeedsElevation = $false
            Updated        = $false
            CopiedFiles    = 0
            LocalWorkRoot  = $destRoot
            NetworkRoot    = $cleanSource
            Version        = ""
            BuildSignature = ""
        }
    }

    $isAdminSync = if (Get-Command Test-SPIsAdministrator -ErrorAction SilentlyContinue) {
        Test-SPIsAdministrator
    } else {
        try {
            $idChk = [Security.Principal.WindowsIdentity]::GetCurrent()
            $prChk = New-Object Security.Principal.WindowsPrincipal($idChk)
            [bool]$prChk.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
        } catch { $false }
    }

    # Guard against non-elevated overwrites of an existing ACL-protected local copy (prevents 195x Access Denied spam before UAC)
    if ((-not $isAdminSync) -and (Test-Path -LiteralPath $destRoot -ErrorAction SilentlyContinue)) {
        $probeExisting = Join-Path $destRoot "install-sp.ps1"
        $canOverwriteLocal = $false
        if (Test-Path -LiteralPath $probeExisting -ErrorAction SilentlyContinue) {
            try {
                $fsProbe = [System.IO.File]::Open($probeExisting, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Write, [System.IO.FileShare]::ReadWrite)
                $fsProbe.Dispose()
                $canOverwriteLocal = $true
            } catch {
                $canOverwriteLocal = $false
            }
        } else {
            $canOverwriteLocal = Test-SPDirectoryWritable -DirectoryPath $destRoot
        }
        if (-not $canOverwriteLocal) {
            Write-Host "[SP-INSTALLER] Local workspace '$destRoot' requires Administrator privileges to update. Deferring synchronization until UAC elevation..." -ForegroundColor Cyan
            return [PSCustomObject]@{
                Success        = $false
                NeedsElevation = $true
                FailedCopies   = 0
                Updated        = $false
                CopiedFiles    = 0
                LocalWorkRoot  = $destRoot
                NetworkRoot    = $cleanSource
                Version        = ""
                BuildSignature = ""
            }
        }
    }

    # 1. Migrate any legacy Desktop\sp-install folders first (elevated only when dest exists)
    if ($isAdminSync -or (-not (Test-Path -LiteralPath $destRoot -ErrorAction SilentlyContinue))) {
        Move-SPLegacyDesktopWorkRoots -TargetWorkRoot $destRoot
    }

    $hadExistingLocal = (Test-Path -LiteralPath (Join-Path $destRoot "install-sp.ps1") -ErrorAction SilentlyContinue)

    # 2. Ensure target directory structure exists
    foreach ($sub in @("", "doc", "config", "config\languages", "config\licenses", "config\state", "config\sql", "config\spf-2010", "config\sps-2010", "config\spf-2013", "config\sps-2013", "config\sps-2016", "config\sps-2019", "config\sps-se", "scripts", "scripts\modules", "scripts\steps", "scripts\ui", "scripts\extra", "scripts\sql", "logs")) {
        $dirPath = if ([string]::IsNullOrWhiteSpace($sub)) { $destRoot } else { Join-Path $destRoot $sub }
        if (-not (Test-Path -LiteralPath $dirPath -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $dirPath -Force -ErrorAction SilentlyContinue | Out-Null
        }
    }

    $srcVerInfo = Get-SPInstallerVersionInfo -RootPath $cleanSource
    $dstVerInfo = Get-SPInstallerVersionInfo -RootPath $destRoot
    $isVersionOrSigChanged = ($srcVerInfo.Version -ne $dstVerInfo.Version) -or ($srcVerInfo.BuildSignature -ne $dstVerInfo.BuildSignature)
    $effectiveForceCopy = ($ForceCopyAll -or $isVersionOrSigChanged)
    $copiedCount = 0

    # 3. If CleanOnUpdate is explicitly requested and running elevated, run clean-local.ps1 -Force
    if ($CleanOnUpdate -and $isAdminSync) {
        try {
            $srcCleanScript = Join-Path $cleanSource "clean-local.ps1"
            $dstCleanScript = Join-Path $destRoot "clean-local.ps1"
            if (Test-Path -LiteralPath $srcCleanScript -ErrorAction SilentlyContinue) {
                if (Test-Path -LiteralPath $dstCleanScript -ErrorAction SilentlyContinue) {
                    try { [System.IO.File]::SetAttributes($dstCleanScript, [System.IO.FileAttributes]::Normal) } catch { $null = $_ }
                }
                Copy-Item -LiteralPath $srcCleanScript -Destination $dstCleanScript -Force -ErrorAction SilentlyContinue
            }
            $cleanScriptToRun = if (Test-Path -LiteralPath $dstCleanScript -ErrorAction SilentlyContinue) {
                $dstCleanScript
            } elseif (Test-Path -LiteralPath $srcCleanScript -ErrorAction SilentlyContinue) {
                $srcCleanScript
            } else {
                ""
            }
            if (-not [string]::IsNullOrWhiteSpace($cleanScriptToRun)) {
                Write-Host "[SP-INSTALLER] Executing clean-local.ps1 -Force on version update..." -ForegroundColor Cyan
                & $cleanScriptToRun -Force
            }
        } catch { $null = $_ }
    }

    # 4. Sync all project files (install-sp.ps1, clean-local.ps1, config\**, config\languages\*.json, config\licenses\**, scripts\**)
    $validRelPathsLower = @{}
    $failedCopies = 0
    $aclRepairedOnce = $false
    foreach ($relPath in $srcVerInfo.FileHashes.Keys) {
        $validRelPathsLower[$relPath.ToLower()] = $true
        $srcFile = Join-Path $cleanSource $relPath
        $dstFile = Join-Path $destRoot $relPath
        $srcHash = $srcVerInfo.FileHashes[$relPath]
        $dstHash = if ($dstVerInfo.FileHashes.ContainsKey($relPath)) { $dstVerInfo.FileHashes[$relPath] } else { "" }

        if ($effectiveForceCopy -or ($srcHash -ne $dstHash) -or -not (Test-Path -LiteralPath $dstFile -ErrorAction SilentlyContinue)) {
            $dstParent = Split-Path -Parent $dstFile
            if (-not (Test-Path -LiteralPath $dstParent -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $dstParent -Force -ErrorAction SilentlyContinue | Out-Null
            }
            if (Test-Path -LiteralPath $dstFile -ErrorAction SilentlyContinue) {
                try { [System.IO.File]::SetAttributes($dstFile, [System.IO.FileAttributes]::Normal) } catch { $null = $_ }
            }
            try {
                Copy-Item -LiteralPath $srcFile -Destination $dstFile -Force -ErrorAction Stop
                $copiedCount++
            } catch {
                $copyErr = $_
                $repairedOk = $false
                if ($isAdminSync) {
                    try {
                        if (-not $aclRepairedOnce) {
                            $aclRepairedOnce = $true
                            $null = & takeown.exe /F $destRoot /A /R /D Y 2>$null
                            $null = & icacls.exe $destRoot /grant "*S-1-5-32-544:(OI)(CI)F" /T /C /Q 2>$null
                        } else {
                            if (Test-Path -LiteralPath $dstFile -ErrorAction SilentlyContinue) {
                                $null = & takeown.exe /F $dstFile /A 2>$null
                                $null = & icacls.exe $dstFile /grant "*S-1-5-32-544:F" /Q 2>$null
                            }
                        }
                        if (Test-Path -LiteralPath $dstFile -ErrorAction SilentlyContinue) {
                            try { [System.IO.File]::SetAttributes($dstFile, [System.IO.FileAttributes]::Normal) } catch { $null = $_ }
                            Remove-Item -LiteralPath $dstFile -Force -ErrorAction SilentlyContinue
                        }
                        Copy-Item -LiteralPath $srcFile -Destination $dstFile -Force -ErrorAction Stop
                        $copiedCount++
                        $repairedOk = $true
                    } catch {
                        $copyErr = $_
                    }
                }
                if (-not $repairedOk) {
                    $failedCopies++
                    Write-Warning "[SP-INSTALLER] Could not update local file '$dstFile': $($copyErr.Exception.Message)"
                    if ((-not $isAdminSync) -and ($copyErr.Exception -is [System.UnauthorizedAccessException])) {
                        Write-Host "[SP-INSTALLER] Access denied without Administrator privileges - stopping pre-UAC sync; will retry after elevation." -ForegroundColor Yellow
                        break
                    }
                }
            }
        }
    }

    # 5. Remove any obsolete/removed files in local scripts\ or config\ (excluding config\state)
    # Guard against transient SMB hash failures: only delete a local file if it truly does not exist on the share!
    if ($failedCopies -eq 0 -and $srcVerInfo.FileHashes.Count -gt 0) {
        foreach ($localKey in $dstVerInfo.FileHashes.Keys) {
            if (-not $validRelPathsLower.ContainsKey($localKey.ToLower())) {
                $remoteCand = Join-Path $cleanSource $localKey
                if (Test-Path -LiteralPath $remoteCand -ErrorAction SilentlyContinue) {
                    continue
                }
                $staleLocalFile = Join-Path $destRoot $localKey
                if ((Test-Path -LiteralPath $staleLocalFile -ErrorAction SilentlyContinue) -and ($localKey -notmatch '(?i)^config\\state\\')) {
                    try { Remove-Item -LiteralPath $staleLocalFile -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
                }
            }
        }
    }

    if (Get-Command Clear-SPInstallerCache -ErrorAction SilentlyContinue) {
        Clear-SPInstallerCache
    } else {
        $script:CachedSPLanguagesCatalog = $null
        if ($script:CachedWindowsSystemsCatalog -is [hashtable]) { $script:CachedWindowsSystemsCatalog.Clear() }
        if ($script:CachedInstallationStepsSchema -is [hashtable]) { $script:CachedInstallationStepsSchema.Clear() }
        if ($script:CachedLinksJsonByFile -is [hashtable]) { $script:CachedLinksJsonByFile.Clear() }
        if ($script:CachedSettingsByStateDir -is [hashtable]) { $script:CachedSettingsByStateDir.Clear() }
    }

    # 6. If network DL is writable and local DL is empty, remove local DL folder (keep DL in sp-install ONLY when share is read-only)
    $netDlDir = Join-Path $cleanSource "DL"
    $localDlDir = Join-Path $destRoot "DL"
    if ((Test-Path -LiteralPath $localDlDir -ErrorAction SilentlyContinue) -and (Test-SPDirectoryWritable -DirectoryPath $netDlDir)) {
        try {
            $remFiles = @(Get-ChildItem -LiteralPath $localDlDir -File -Recurse -Force -ErrorAction SilentlyContinue)
            if ($remFiles.Count -eq 0) {
                Remove-Item -LiteralPath $localDlDir -Recurse -Force -ErrorAction SilentlyContinue
            }
        } catch { $null = $_ }
    }

    # 7. Persist network source info (only when all copies succeeded) and shortcuts
    if ($failedCopies -eq 0) {
        Save-SPNetworkSourceInfo -NetworkRoot $cleanSource -LocalWorkRoot $destRoot -Version $srcVerInfo.Version -BuildSignature $srcVerInfo.BuildSignature
    }
    Ensure-SPInstallerPublicShortcuts -LocalWorkRoot $destRoot

    # 8. Apply least-privilege ACLs (Users:RX on install root, Administrators/SYSTEM-only on config\state & runtime)
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        $pr = New-Object Security.Principal.WindowsPrincipal($id)
        if ($pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
            if (Get-Command Set-SPInstallRootSafeAcl -ErrorAction SilentlyContinue) {
                Set-SPInstallRootSafeAcl -InstallRoot $destRoot
            }
            [Environment]::SetEnvironmentVariable("SP_INSTALL_DIR", $destRoot, "Machine")
            $env:SP_INSTALL_DIR = $destRoot
        }
    } catch { $null = $_ }

    return [PSCustomObject]@{
        Success        = ($failedCopies -eq 0)
        FailedCopies   = $failedCopies
        Updated        = ($copiedCount -gt 0 -or $isVersionOrSigChanged)
        CopiedFiles    = $copiedCount
        LocalWorkRoot  = $destRoot
        NetworkRoot    = $cleanSource
        Version        = $srcVerInfo.Version
        BuildSignature = $srcVerInfo.BuildSignature
    }
}

# ==============================================================================
# CONSOLIDATED DESKTOP SHELL, SQL ALIAS REGISTRY, PLAINTEXT & WIN32 LOGON HELPERS
# ==============================================================================
function Start-DesktopShell {
    [CmdletBinding()]
    param()
    try {
        $exp = Get-Process -Name "explorer" -ErrorAction SilentlyContinue
        if (-not $exp) {
            Start-Process -FilePath "$env:windir\explorer.exe" -ErrorAction SilentlyContinue | Out-Null
            Start-Sleep -Seconds 1
        }
    } catch { $null = $_ }
}

function ConvertFrom-SPPlainTextValue {
    [CmdletBinding()]
    param($RawValue)
    if ($null -eq $RawValue) { return "" }
    if ($RawValue -isnot [string] -and $RawValue.PSObject -and $RawValue.PSObject.Properties['value'] -and $RawValue.PSObject.Properties['PSPath']) {
        return ([string]$RawValue.value)
    }
    $s = [string]$RawValue
    if ($s -match '(?is)^@\{value=(.*?);\s*PSPath=') {
        return $matches[1]
    }
    return $s
}

function Set-SqlAliasRegistry {
    [CmdletBinding()]
    param(
        [string]$AliasName,
        [string]$TargetServer
    )
    if ([string]::IsNullOrWhiteSpace($AliasName) -or [string]::IsNullOrWhiteSpace($TargetServer)) { return }
    foreach ($p in @(
        "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo"
    )) {
        if (-not (Test-Path $p)) { New-Item -Path $p -Force -ErrorAction SilentlyContinue | Out-Null }
        Set-ItemProperty -Path $p -Name $AliasName -Value "DBMSSOCN,$TargetServer" -Type String -ErrorAction SilentlyContinue
    }
    foreach ($np in @(
        "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\SuperSocketNetLib",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\SuperSocketNetLib"
    )) {
        if (-not (Test-Path $np)) { New-Item -Path $np -Force -ErrorAction SilentlyContinue | Out-Null }
        $currOrder = @((Get-ItemProperty -Path $np -Name "ProtocolOrder" -ErrorAction SilentlyContinue).ProtocolOrder | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($currOrder.Count -eq 0 -or ($currOrder -notcontains "tcp")) {
            $newOrder = @($currOrder + @("tcp") | Select-Object -Unique)
            Set-ItemProperty -Path $np -Name "ProtocolOrder" -Value $newOrder -Type MultiString -ErrorAction SilentlyContinue
        }
    }
}

function Get-SqlAliasRegistry {
    [CmdletBinding()]
    param([string]$AliasName)
    if ([string]::IsNullOrWhiteSpace($AliasName)) { return "" }
    $val = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo" -Name $AliasName -ErrorAction SilentlyContinue).$AliasName
    if (-not $val) {
        $val = (Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\MSSQLServer\Client\ConnectTo" -Name $AliasName -ErrorAction SilentlyContinue).$AliasName
    }
    if ($val -and $val -match "DBMSSOCN,(.*)") { return $matches[1] }
    return $val
}

function Resolve-SqlAliasAndTarget {
    [CmdletBinding()]
    param(
        [string]$InputText,
        [string]$CurrentMode = "3"
    )
    $defaultAlias = if ($CurrentMode -eq "1") { "sql-complete" } else { "sql-single-server-farm" }
    $trimmed = if ($InputText) { $InputText.Trim() } else { "" }
    if ($trimmed -match '^(.*?)\s*\((.*?)\)$') {
        $a = $matches[1].Trim()
        $t = $matches[2].Trim()
        return @{
            Alias  = if ($a) { $a } else { $defaultAlias }
            Target = if ($t) { $t } else { "localhost\SHAREPOINT" }
        }
    } elseif ($trimmed -in @("sql-complete", "sql-single-server-farm")) {
        $regTarget = Get-SqlAliasRegistry -AliasName $trimmed
        return @{
            Alias  = $trimmed
            Target = if (-not [string]::IsNullOrWhiteSpace($regTarget)) { $regTarget } else { "localhost\SHAREPOINT" }
        }
    } elseif (-not [string]::IsNullOrWhiteSpace($trimmed)) {
        return @{ Alias = $defaultAlias; Target = $trimmed }
    } else {
        $regTarget = Get-SqlAliasRegistry -AliasName $defaultAlias
        return @{
            Alias  = $defaultAlias
            Target = if (-not [string]::IsNullOrWhiteSpace($regTarget)) { $regTarget } else { "localhost\SHAREPOINT" }
        }
    }
}

function Get-FormattedSqlAliasText {
    [CmdletBinding()]
    param(
        [string]$Mode = "3",
        [string]$CustomInput = ""
    )
    if ($Mode -eq "2") { return "localhost\SHAREPOINT" }
    $parsed = Resolve-SqlAliasAndTarget -InputText $CustomInput -CurrentMode $Mode
    return "$($parsed.Alias) ($($parsed.Target))"
}

function Initialize-SPWin32LogonHelper {
    [CmdletBinding()]
    param()
    if (-not ([System.Management.Automation.PSTypeName]'SPWin32LogonHelper').Type) {
        $sig = @"
using System;
using System.Runtime.InteropServices;
public static class SPWin32LogonHelper {
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword,
        int dwLogonType, int dwLogonProvider, out IntPtr phToken);
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr handle);
}
"@
        Add-Type -TypeDefinition $sig -ErrorAction Stop
    }
}

function Test-SPWindowsCredentials {
    [CmdletBinding()]
    param(
        [string]$Account,
        [string]$Domain = "",
        [string]$Password = "",
        [int]$LogonType = 3,
        [switch]$FallbackLocalDomain
    )
    if ([string]::IsNullOrWhiteSpace($Account)) { return $false }
    if ($Account -match '(?i)^(NT AUTHORITY\\|BUILTIN\\)' -or $Account.EndsWith('$')) { return $true }
    $usr = $Account.Trim()
    $dom = if (-not [string]::IsNullOrWhiteSpace($Domain)) { $Domain.Trim() } else { "." }
    if ($usr -match '^([^\\]+)\\(.+)$') {
        $dom = $matches[1]
        $usr = $matches[2]
    } elseif ($usr -match '^[^@]+@[^@]+$') {
        $dom = $null
    }
    try {
        Initialize-SPWin32LogonHelper
        $domainsToTry = if ($FallbackLocalDomain -and $dom -and $dom -ne ".") { @($dom, ".") } else { @($dom) }
        foreach ($domTry in $domainsToTry) {
            $token = [IntPtr]::Zero
            $ok = [SPWin32LogonHelper]::LogonUser($usr, $domTry, $Password, $LogonType, 0, [ref]$token)
            if ($token -ne [IntPtr]::Zero) {
                $null = [SPWin32LogonHelper]::CloseHandle($token)
            }
            if ($ok) { return $true }
        }
        return $false
    } catch {
        return $false
    }
}
