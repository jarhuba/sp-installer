<#
.SYNOPSIS
    Installs, checks, or uninstalls the zero-DLL-modification SP2013 ReOpenFile compatibility shim for Windows Build 17763+.

.DESCRIPTION
    Compiles SP2013.ReOpenFileShim.dll directly from C# source using the local .NET Framework 4.x compiler,
    signs it with a local strong-name key, registers it in the .NET 4.x GAC, and wires its AppDomainManager
    into SharePoint 2013 .NET host XML configuration files (psconfig.exe.config, psconfigui.exe.config,
    OWSTIMER.EXE.config, STSADM.EXE.config, and aspnet.config for IIS w3wp.exe) without modifying ANY
    Microsoft-signed binary or signed script.

    Unlike legacy binary patching of Microsoft.SharePoint.dll, this shim:
      - Leaves Microsoft.SharePoint.dll 100% untouched (original Microsoft digital signature & Strong Name intact)
      - Does NOT disable HKLM:\SOFTWARE\Microsoft\StrongName\Verification
      - Does NOT modify code bytes in kernel32.dll or kernelbase.dll (updates only 1 IAT pointer slot in RAM)
      - Survives SharePoint Cumulative Updates automatically and uninstalls cleanly

.PARAMETER Action
    Operation to perform: Install (default), Uninstall, or Status.

.PARAMETER RestorePatchedDllIfBackupPresent
    When specified during Install, if a legacy Microsoft.SharePoint.dll.orig backup exists (from an earlier
    binary-patch run), restores the authentic Microsoft-signed DLL, removes StrongName\Verification bypass keys,
    and refreshes the NGEN image.

.PARAMETER StateDir
    Optional sp-installer state directory where Microsoft.SharePoint.dll.orig may reside.

.PARAMETER Quiet
    Suppresses non-error console output.

.EXAMPLE
    .\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Install

.EXAMPLE
    .\scripts\extra\Install-SP2013ReOpenFileShim.ps1 -Action Uninstall

.NOTES
    File Name: Install-SP2013ReOpenFileShim.ps1
    Requires:  Windows PowerShell 3.0+ (Administrator), .NET Framework 4.x
    Encoding:  UTF-8 with BOM
#>
[CmdletBinding()]
param(
    [ValidateSet("Install", "Uninstall", "Status")]
    [string]$Action = "Install",

    [switch]$RestorePatchedDllIfBackupPresent,

    [string]$StateDir = "",

    [switch]$ForceRebuild,

    [switch]$Quiet
)

$ErrorActionPreference = "Stop"

$script:ShimAsmSimpleName = "SP2013.ReOpenFileShim"
$script:ShimStdType = "SP2013.ReOpenFileShim.ReOpenFileAppDomainManager"
$script:ShimOwsTimerType = "SP2013.ReOpenFileShim.OwsTimerReOpenFileAppDomainManager"
$script:OrigOwsTimerAsm = "Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c"
$script:OrigOwsTimerType = "Microsoft.SharePoint.SPAppDomainManager"

function Write-SPReOpenShimLog {
    param(
        [string]$Message,
        [ConsoleColor]$Color = [ConsoleColor]::Gray
    )
    if (-not $Quiet) {
        Write-Host $Message -ForegroundColor $Color
    }
}

function Get-SPReOpenShimTargetConfigs {
    $hive15Bin = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\15\BIN"
    return @(
        [PSCustomObject]@{ Path = (Join-Path $hive15Bin "psconfig.exe.config");   TypeName = $script:ShimStdType;      RestoreSpDefault = $false; Required = $false },
        [PSCustomObject]@{ Path = (Join-Path $hive15Bin "psconfigui.exe.config"); TypeName = $script:ShimStdType;      RestoreSpDefault = $false; Required = $false },
        [PSCustomObject]@{ Path = (Join-Path $hive15Bin "OWSTIMER.EXE.config");   TypeName = $script:ShimOwsTimerType; RestoreSpDefault = $true;  Required = $false },
        [PSCustomObject]@{ Path = (Join-Path $hive15Bin "STSADM.EXE.config");     TypeName = $script:ShimStdType;      RestoreSpDefault = $false; Required = $false },
        [PSCustomObject]@{ Path = (Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\aspnet.config"); TypeName = $script:ShimStdType; RestoreSpDefault = $false; Required = $true }
    )
}

function Get-SPReOpenShimInstalledGacAssemblyName {
    $gacDir = Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\$($script:ShimAsmSimpleName)"
    if (-not (Test-Path -LiteralPath $gacDir)) { return "" }
    $dll = Get-ChildItem -LiteralPath $gacDir -Recurse -File -Filter "$($script:ShimAsmSimpleName).dll" -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $dll) { return "" }
    try {
        return ([System.Reflection.AssemblyName]::GetAssemblyName($dll.FullName).FullName)
    } catch {
        return ""
    }
}

function Set-SPReOpenShimConfigEntry {
    param(
        [Parameter(Mandatory = $true)][string]$ConfigPath,
        [Parameter(Mandatory = $true)][string]$AssemblyFullName,
        [Parameter(Mandatory = $true)][string]$TypeName
    )
    if (-not (Test-Path -LiteralPath $ConfigPath)) {
        return $false
    }
    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.Load($ConfigPath)

    $root = $xml.DocumentElement
    if (-not $root -or $root.Name -ne "configuration") {
        throw "Unexpected XML root in $ConfigPath"
    }

    $runtime = $root.SelectSingleNode("runtime")
    if (-not $runtime) {
        $runtime = $xml.CreateElement("runtime")
        $null = $root.AppendChild($runtime)
    }

    foreach ($tag in @("appDomainManagerAssembly", "appDomainManagerType")) {
        $existing = @($runtime.SelectNodes($tag))
        foreach ($node in $existing) {
            $null = $runtime.RemoveChild($node)
        }
    }

    $elAsm = $xml.CreateElement("appDomainManagerAssembly")
    $elAsm.SetAttribute("value", $AssemblyFullName)
    $elType = $xml.CreateElement("appDomainManagerType")
    $elType.SetAttribute("value", $TypeName)
    $null = $runtime.AppendChild($elAsm)
    $null = $runtime.AppendChild($elType)

    $xml.Save($ConfigPath)
    return $true
}

function Remove-SPReOpenShimConfigEntry {
    param(
        [Parameter(Mandatory = $true)][string]$ConfigPath,
        [bool]$RestoreOwsTimerDefault = $false
    )
    if (-not (Test-Path -LiteralPath $ConfigPath)) { return $false }

    $xml = New-Object System.Xml.XmlDocument
    $xml.PreserveWhitespace = $true
    $xml.Load($ConfigPath)
    $root = $xml.DocumentElement
    if (-not $root) { return $false }
    $runtime = $root.SelectSingleNode("runtime")
    if (-not $runtime) { return $false }

    $changed = $false
    $asmNodes = @($runtime.SelectNodes("appDomainManagerAssembly"))
    $typeNodes = @($runtime.SelectNodes("appDomainManagerType"))
    $hasOurs = $false
    foreach ($n in ($asmNodes + $typeNodes)) {
        if ($n.GetAttribute("value") -like "*$($script:ShimAsmSimpleName)*") {
            $hasOurs = $true
            break
        }
    }
    if (-not $hasOurs) { return $false }

    foreach ($n in ($asmNodes + $typeNodes)) {
        $null = $runtime.RemoveChild($n)
        $changed = $true
    }

    if ($RestoreOwsTimerDefault) {
        $elAsm = $xml.CreateElement("appDomainManagerAssembly")
        $elAsm.SetAttribute("value", $script:OrigOwsTimerAsm)
        $elType = $xml.CreateElement("appDomainManagerType")
        $elType.SetAttribute("value", $script:OrigOwsTimerType)
        $null = $runtime.AppendChild($elAsm)
        $null = $runtime.AppendChild($elType)
    }

    if ($changed) {
        $xml.Save($ConfigPath)
    }
    return $changed
}

function Restore-SPReOpenShimLegacyPatchedDll {
    param([string]$BackupDir)
    if ([string]::IsNullOrWhiteSpace($BackupDir)) { return $false }
    $origBackup = Join-Path $BackupDir "Microsoft.SharePoint.dll.orig"
    if (-not (Test-Path -LiteralPath $origBackup)) { return $false }

    $gacDll = "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL\Microsoft.SharePoint\v4.0_15.0.0.0__71e9bce111e9429c\Microsoft.SharePoint.dll"
    $isapiDll = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\ISAPI\Microsoft.SharePoint.dll"
    if (-not (Test-Path -LiteralPath $gacDll)) { return $false }

    $origSig = Get-AuthenticodeSignature -FilePath $origBackup -ErrorAction SilentlyContinue
    if (-not $origSig -or $origSig.Status -ne "Valid") {
        Write-SPReOpenShimLog "[WARN] Backup '$origBackup' does not have a valid Microsoft Authenticode signature; skipping restore." ([ConsoleColor]::Yellow)
        return $false
    }

    $gacSig = Get-AuthenticodeSignature -FilePath $gacDll -ErrorAction SilentlyContinue
    $hasSn64 = Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\StrongName\Verification\Microsoft.SharePoint,71e9bce111e9429c"
    $hasSn32 = Test-Path -LiteralPath "HKLM:\SOFTWARE\Wow6432Node\Microsoft\StrongName\Verification\Microsoft.SharePoint,71e9bce111e9429c"
    if ($gacSig -and $gacSig.Status -eq "Valid" -and (-not $hasSn64) -and (-not $hasSn32)) {
        return $false
    }

    $svcsToHold = @("SPTimerV4", "SPAdminV4", "SPTraceV4", "SPUserCodeV4", "SPSearchHostController", "OSearch15", "W3SVC", "IISADMIN")
    $wasRunning = @()
    foreach ($sn in $svcsToHold) {
        $so = Get-Service -Name $sn -ErrorAction SilentlyContinue
        if ($so -and $so.Status -eq "Running") {
            $wasRunning += $sn
            Stop-Service -Name $sn -Force -ErrorAction SilentlyContinue
        }
    }

    try {
        foreach ($target in @($gacDll, $isapiDll)) {
            if (Test-Path -LiteralPath $target) {
                Copy-Item -LiteralPath $origBackup -Destination $target -Force -ErrorAction Stop
            }
        }
        foreach ($snKey in @(
            "HKLM:\SOFTWARE\Microsoft\StrongName\Verification\Microsoft.SharePoint,71e9bce111e9429c",
            "HKLM:\SOFTWARE\Wow6432Node\Microsoft\StrongName\Verification\Microsoft.SharePoint,71e9bce111e9429c"
        )) {
            if (Test-Path -LiteralPath $snKey) {
                Remove-Item -LiteralPath $snKey -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        $ngen64 = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\ngen.exe"
        if (Test-Path -LiteralPath $ngen64) {
            $null = & $ngen64 uninstall "Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" 2>&1
            $null = & $ngen64 install "Microsoft.SharePoint, Version=15.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c" /NoDependencies 2>&1
        }
        Write-SPReOpenShimLog "[OK] Restored authentic Microsoft-signed Microsoft.SharePoint.dll and removed StrongName\Verification bypass." ([ConsoleColor]::Green)
        return $true
    } finally {
        foreach ($sn in $wasRunning) {
            Start-Service -Name $sn -ErrorAction SilentlyContinue
        }
    }
}

# ==============================================================================
# MAIN EXECUTION
# ==============================================================================
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    throw "Administrator privileges are required."
}

$here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Definition }
$srcCs = Join-Path $here "sp2013-reopenfile-shim\SP2013ReOpenFileShim.cs"
$targets = Get-SPReOpenShimTargetConfigs

if ($Action -eq "Status") {
    $gacFull = Get-SPReOpenShimInstalledGacAssemblyName
    Write-Host "==========================================================" -ForegroundColor Cyan
    Write-Host " SP2013 ReOpenFile COMPATIBILITY SHIM (ZERO-DLL-PATCH)" -ForegroundColor Cyan
    Write-Host "==========================================================" -ForegroundColor Cyan
    Write-Host "OS Build:      $([Environment]::OSVersion.Version.Build)"
    Write-Host "GAC Assembly:  $(if ($gacFull) { $gacFull } else { 'Not Installed' })"
    $gacSpDll = "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL\Microsoft.SharePoint\v4.0_15.0.0.0__71e9bce111e9429c\Microsoft.SharePoint.dll"
    if (Test-Path -LiteralPath $gacSpDll) {
        $spSig = Get-AuthenticodeSignature -FilePath $gacSpDll -ErrorAction SilentlyContinue
        Write-Host "SP DLL Sig:    $($spSig.Status) ($($spSig.SignerCertificate.Subject))"
    }
    $snBypass = (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\StrongName\Verification\Microsoft.SharePoint,71e9bce111e9429c")
    Write-Host "StrongName By: $(if ($snBypass) { 'PRESENT (legacy binary patch)' } else { 'None (100% intact)' })"
    Write-Host "Host Configs:"
    foreach ($t in $targets) {
        $exists = Test-Path -LiteralPath $t.Path
        $wired = $false
        if ($exists) {
            $raw = Get-Content -LiteralPath $t.Path -Raw -ErrorAction SilentlyContinue
            $wired = ($raw -like "*$($script:ShimAsmSimpleName)*")
        }
        Write-Host ("  - {0} : Exists={1}, Wired={2}" -f $t.Path, $exists, $wired)
    }
    exit 0
}

if ($Action -eq "Uninstall") {
    Write-SPReOpenShimLog "[UNINSTALL] Removing SP2013.ReOpenFileShim configuration and GAC assembly..." ([ConsoleColor]::Cyan)
    foreach ($t in $targets) {
        if (Remove-SPReOpenShimConfigEntry -ConfigPath $t.Path -RestoreOwsTimerDefault:$t.RestoreSpDefault) {
            Write-SPReOpenShimLog ("  [OK] Cleaned " + $t.Path) ([ConsoleColor]::Green)
        }
    }
    $gacDir = Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\$($script:ShimAsmSimpleName)"
    if (Test-Path -LiteralPath $gacDir) {
        $dllHit = Get-ChildItem -LiteralPath $gacDir -Recurse -File -Filter "$($script:ShimAsmSimpleName).dll" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($dllHit) {
            [void][System.Reflection.Assembly]::Load("System.EnterpriseServices, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a")
            $pub = New-Object System.EnterpriseServices.Internal.Publish
            try { $pub.GacRemove($dllHit.FullName) } catch { $null = $_ }
        }
        if (Test-Path -LiteralPath $gacDir) {
            Remove-Item -LiteralPath $gacDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        Write-SPReOpenShimLog "  [OK] Removed SP2013.ReOpenFileShim from .NET 4.x GAC." ([ConsoleColor]::Green)
    }
    exit 0
}

# Action == Install
if ([int][Environment]::OSVersion.Version.Build -lt 17763) {
    Write-SPReOpenShimLog "[INFO] OS Build < 17763 — ReOpenFile compatibility shim is not needed on this Windows version." ([ConsoleColor]::Yellow)
    exit 0
}

if (-not (Test-Path -LiteralPath $srcCs)) {
    throw "Shim source file not found: $srcCs"
}

if ($RestorePatchedDllIfBackupPresent -and (-not [string]::IsNullOrWhiteSpace($StateDir))) {
    $null = Restore-SPReOpenShimLegacyPatchedDll -BackupDir $StateDir
}

$existingGacAsm = if ($ForceRebuild) { "" } else { Get-SPReOpenShimInstalledGacAssemblyName }
# Automatically rebuild if SP2013ReOpenFileShim.cs declares a newer AssemblyVersion than what is in the GAC
if (-not [string]::IsNullOrWhiteSpace($existingGacAsm)) {
    $srcRawVer = Get-Content -LiteralPath $srcCs -Raw -ErrorAction SilentlyContinue
    if ($srcRawVer -match 'AssemblyVersion\("([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)"\)') {
        $wantedVer = $matches[1]
        if ($existingGacAsm -notlike "*Version=$wantedVer,*") {
            Write-SPReOpenShimLog "[INFO] Upgrading GAC shim from '$existingGacAsm' to Version=$wantedVer..." ([ConsoleColor]::Cyan)
            $ForceRebuild = $true
            $existingGacAsm = ""
        }
    }
}
$asmFullName = $existingGacAsm

if ($ForceRebuild) {
    $oldGacDir = Join-Path $env:WINDIR "Microsoft.NET\assembly\GAC_MSIL\$($script:ShimAsmSimpleName)"
    if (Test-Path -LiteralPath $oldGacDir) {
        $oldDll = Get-ChildItem -LiteralPath $oldGacDir -Recurse -File -Filter "$($script:ShimAsmSimpleName).dll" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($oldDll) {
            [void][System.Reflection.Assembly]::Load("System.EnterpriseServices, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a")
            $pubRm = New-Object System.EnterpriseServices.Internal.Publish
            try { $pubRm.GacRemove($oldDll.FullName) } catch { $null = $_ }
        }
        if (Test-Path -LiteralPath $oldGacDir) {
            Remove-Item -LiteralPath $oldGacDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

if ([string]::IsNullOrWhiteSpace($asmFullName)) {
    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("sp2013_reopen_shim_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $workDir -Force | Out-Null
    try {
        $snkPath = Join-Path $workDir "$($script:ShimAsmSimpleName).snk"
        $csp = New-Object System.Security.Cryptography.CspParameters
        $csp.KeyNumber = 2
        $rsa = New-Object System.Security.Cryptography.RSACryptoServiceProvider(1024, $csp)
        try {
            $rsa.PersistKeyInCsp = $false
            [System.IO.File]::WriteAllBytes($snkPath, $rsa.ExportCspBlob($true))
        } finally {
            $rsa.Clear()
        }

        $dllOut = Join-Path $workDir "$($script:ShimAsmSimpleName).dll"
        Write-SPReOpenShimLog "[BUILD] Compiling $($script:ShimAsmSimpleName).dll from source..." ([ConsoleColor]::Cyan)
        $provider = New-Object Microsoft.CSharp.CSharpCodeProvider
        try {
            $cp = New-Object System.CodeDom.Compiler.CompilerParameters
            $cp.GenerateExecutable = $false
            $cp.GenerateInMemory = $false
            $cp.IncludeDebugInformation = $false
            $cp.OutputAssembly = $dllOut
            $cp.CompilerOptions = "/optimize+ /keyfile:`"$snkPath`""
            $cp.ReferencedAssemblies.Add("System.dll") | Out-Null
            $res = $provider.CompileAssemblyFromFile($cp, [string[]]@($srcCs))
            if ($res.Errors.HasErrors -or (-not (Test-Path -LiteralPath $dllOut))) {
                $errs = @($res.Errors | Where-Object { -not $_.IsWarning } | ForEach-Object { $_.ToString() })
                throw ("C# compilation failed:`n" + ($errs -join "`n"))
            }
        } finally {
            $provider.Dispose()
        }

        $asmFullName = [System.Reflection.AssemblyName]::GetAssemblyName($dllOut).FullName
        [void][System.Reflection.Assembly]::Load("System.EnterpriseServices, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a")
        $pub = New-Object System.EnterpriseServices.Internal.Publish
        $pub.GacInstall($dllOut)
        Write-SPReOpenShimLog "[OK] Installed $asmFullName into .NET 4.x GAC." ([ConsoleColor]::Green)
    } finally {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
} else {
    Write-SPReOpenShimLog "[INFO] Reusing installed GAC assembly: $asmFullName" ([ConsoleColor]::Gray)
}

$wiredCount = 0
foreach ($t in $targets) {
    if (Test-Path -LiteralPath $t.Path) {
        $null = Set-SPReOpenShimConfigEntry -ConfigPath $t.Path -AssemblyFullName $asmFullName -TypeName $t.TypeName
        $wiredCount++
        Write-SPReOpenShimLog ("  [OK] Configured " + $t.Path + " -> " + $t.TypeName) ([ConsoleColor]::Green)
    } elseif ($t.Required) {
        Write-SPReOpenShimLog ("  [WARN] Required config missing: " + $t.Path) ([ConsoleColor]::Yellow)
    }
}

# Also activate immediately inside the current 64-bit PowerShell process so subsequent SharePoint calls work without restarting
try {
    [void][System.Reflection.Assembly]::Load($asmFullName)
    $null = [SP2013.ReOpenFileShim.ReOpenFileShimInstaller]::EnsureInstalled()
} catch { $null = $_ }

Write-SPReOpenShimLog "[OK] SP2013 ReOpenFile zero-DLL-patch compatibility shim installed ($wiredCount host configs updated)." ([ConsoleColor]::Green)
exit 0
