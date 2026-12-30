<#
.SYNOPSIS
    SharePoint Core, Language Packs, Proofing Tools, SP1/CU updates, PSConfig, Distributed Cache, and post-config step handlers.
.NOTES
    Module:   Steps.SharePoint.ps1 (dot-sourced by Start-SPInstallerGUI.ps1)
    Encoding: UTF-8 with BOM
#>

function Get-ClrAssemblyImageRuntimeVersion {
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return "" }
    try {
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        for ($i = 0; $i -le ($bytes.Length - 28); $i++) {
            if ($bytes[$i] -eq 0x42 -and $bytes[$i + 1] -eq 0x53 -and $bytes[$i + 2] -eq 0x4A -and $bytes[$i + 3] -eq 0x42 -and $bytes[$i + 16] -eq 0x76 -and $bytes[$i + 18] -eq 0x2E) {
                $verLen = [System.BitConverter]::ToInt32($bytes, $i + 12)
                if ($verLen -gt 0 -and $verLen -le 64 -and ($i + 16 + $verLen) -le $bytes.Length) {
                    return ([System.Text.Encoding]::ASCII.GetString($bytes, $i + 16, $verLen)).Trim([char]0)
                }
            }
        }
    } catch { $null = $_ }
    return ""
}

function Ensure-SP2010Clr2GacCompatibility {
    # On Windows 11 24H2+/25H2/26H2 and Windows Server 2025 (Build >= 26100), the OS-shipped
    # Windows-Identity-Foundation feature places CLR 4.0 (v4.0.30319) Microsoft.IdentityModel.dll
    # into the CLR 2.0 GAC (C:\Windows\assembly\GAC_MSIL), and Build >= 26200 omits PowerShell 2.0
    # (System.Management.Automation 1.0.0.0) from the CLR 2.0 GAC while keeping payloads in WinSxS.
    # SharePoint 2010 (14.0) runs on CLR 2.0 (v2.0.50727) and requires genuine CLR 2.0 assemblies in GAC_MSIL.
    $activeEdGac = Get-ActiveSpEdition
    if ($activeEdGac -notin @("SPF2010", "SPS2010")) { return $false }
    $osBuildNum = [System.Environment]::OSVersion.Version.Build
    if ($osBuildNum -lt 26100) { return $false }

    $repairedAny = $false
    try {
        $gac2Root = Join-Path $env:WINDIR "assembly\GAC_MSIL"
        $wifClr2Dll = Join-Path $gac2Root "Microsoft.IdentityModel\3.5.0.0__31bf3856ad364e35\Microsoft.IdentityModel.dll"
        if (Test-Path -LiteralPath $wifClr2Dll) {
            $wifImgRt = Get-ClrAssemblyImageRuntimeVersion -Path $wifClr2Dll
            if ($wifImgRt -like "v4.*") {
                Write-InstallLog "Detected CLR 4.0 Microsoft.IdentityModel.dll ($wifImgRt) in CLR 2.0 GAC on Build $osBuildNum. Restoring CLR 2.0 WIF compatibility..." "Info"
                $msuCandidates = @(
                    (Resolve-InstallPath "DL\prerequisities-2010\Windows6.1-KB974405-x64.msu"),
                    (Resolve-InstallPath "DL\windows-7sp1\updates\Windows6.1-KB974405-x64.msu"),
                    (Join-Path $ScriptDir "DL\prerequisities-2010\Windows6.1-KB974405-x64.msu"),
                    (Join-Path $ScriptDir "DL\windows-7sp1\updates\Windows6.1-KB974405-x64.msu")
                )
                if ($script:NetworkSourceRoot) {
                    $msuCandidates += @(
                        (Join-Path $script:NetworkSourceRoot "DL\prerequisities-2010\Windows6.1-KB974405-x64.msu"),
                        (Join-Path $script:NetworkSourceRoot "DL\windows-7sp1\updates\Windows6.1-KB974405-x64.msu")
                    )
                }
                $wifMsuPath = $msuCandidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
                if ($wifMsuPath) {
                    [void][System.Reflection.Assembly]::LoadWithPartialName("System.EnterpriseServices")
                    $pubClr4 = New-Object System.EnterpriseServices.Internal.Publish
                    foreach ($relV4 in @(
                        "Microsoft.IdentityModel\3.5.0.0__31bf3856ad364e35\Microsoft.IdentityModel.dll",
                        "Microsoft.IdentityModel.WindowsTokenService\3.5.0.0__31bf3856ad364e35\Microsoft.IdentityModel.WindowsTokenService.dll",
                        "Microsoft.IdentityModel.resources\3.5.0.0_en_31bf3856ad364e35\Microsoft.IdentityModel.resources.dll",
                        "Microsoft.IdentityModel.WindowsTokenService.resources\3.5.0.0_en_31bf3856ad364e35\Microsoft.IdentityModel.WindowsTokenService.resources.dll"
                    )) {
                        $v4Full = Join-Path $gac2Root $relV4
                        if (Test-Path -LiteralPath $v4Full) {
                            try { $pubClr4.GacInstall($v4Full) } catch { $null = $_ }
                        }
                    }
                    $tmpWifDir = Join-Path $env:TEMP ("sp2010_wif20_" + [guid]::NewGuid().ToString("N"))
                    $tmpCabDir = Join-Path $tmpWifDir "cab"
                    New-Item -ItemType Directory -Path $tmpCabDir -Force | Out-Null
                    try {
                        & "$env:WINDIR\System32\expand.exe" -F:* $wifMsuPath $tmpWifDir | Out-Null
                        $innerCab = Join-Path $tmpWifDir "Windows6.1-KB974405-x64.cab"
                        if (Test-Path -LiteralPath $innerCab) {
                            & "$env:WINDIR\System32\expand.exe" -F:* $innerCab $tmpCabDir | Out-Null
                        }
                        $srcIdm = Get-ChildItem -LiteralPath $tmpCabDir -Recurse -Filter "microsoft.identitymodel.dll" -ErrorAction SilentlyContinue | Select-Object -First 1
                        $srcWts = Get-ChildItem -LiteralPath $tmpCabDir -Recurse -Filter "microsoft.identitymodel.windowstokenservice.dll" -ErrorAction SilentlyContinue | Select-Object -First 1
                        $srcIdmRes = Get-ChildItem -LiteralPath $tmpCabDir -Recurse -Filter "microsoft.identitymodel.resources.dll" -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match "en-us" } | Select-Object -First 1
                        $srcWtsRes = Get-ChildItem -LiteralPath $tmpCabDir -Recurse -Filter "microsoft.identitymodel.windowstokenservice.resources.dll" -ErrorAction SilentlyContinue | Where-Object { $_.FullName -match "en-us" } | Select-Object -First 1
                        foreach ($wMap in @(
                            @{ Target = (Join-Path $gac2Root "Microsoft.IdentityModel\3.5.0.0__31bf3856ad364e35\Microsoft.IdentityModel.dll"); Src = if ($srcIdm) { $srcIdm.FullName } else { $null } },
                            @{ Target = (Join-Path $gac2Root "Microsoft.IdentityModel.WindowsTokenService\3.5.0.0__31bf3856ad364e35\Microsoft.IdentityModel.WindowsTokenService.dll"); Src = if ($srcWts) { $srcWts.FullName } else { $null } },
                            @{ Target = (Join-Path $gac2Root "Microsoft.IdentityModel.resources\3.5.0.0_en_31bf3856ad364e35\Microsoft.IdentityModel.resources.dll"); Src = if ($srcIdmRes) { $srcIdmRes.FullName } else { $null } },
                            @{ Target = (Join-Path $gac2Root "Microsoft.IdentityModel.WindowsTokenService.resources\3.5.0.0_en_31bf3856ad364e35\Microsoft.IdentityModel.WindowsTokenService.resources.dll"); Src = if ($srcWtsRes) { $srcWtsRes.FullName } else { $null } }
                        )) {
                            if ($wMap.Src -and (Test-Path -LiteralPath $wMap.Src)) {
                                $tDir = Split-Path -Parent $wMap.Target
                                if (-not (Test-Path -LiteralPath $tDir)) {
                                    New-Item -ItemType Directory -Path $tDir -Force | Out-Null
                                } else {
                                    & "$env:WINDIR\System32\takeown.exe" /F $tDir /A | Out-Null
                                    & "$env:WINDIR\System32\icacls.exe" $tDir /grant "*S-1-5-32-544:(F)" | Out-Null
                                }
                                if (Test-Path -LiteralPath $wMap.Target) {
                                    & "$env:WINDIR\System32\takeown.exe" /F $wMap.Target /A | Out-Null
                                    & "$env:WINDIR\System32\icacls.exe" $wMap.Target /grant "*S-1-5-32-544:(F)" | Out-Null
                                    Remove-Item -LiteralPath $wMap.Target -Force -ErrorAction Stop
                                }
                                Copy-Item -LiteralPath $wMap.Src -Destination $wMap.Target -Force -ErrorAction Stop
                                $repairedAny = $true
                            }
                        }
                        Write-InstallLog "Restored CLR 2.0 (v2.0.50727) Microsoft.IdentityModel 3.5.0.0 assemblies in GAC_MSIL (and preserved CLR 4.0 copies in Microsoft.NET GAC)." "Success"
                    } finally {
                        Remove-Item -LiteralPath $tmpWifDir -Recurse -Force -ErrorAction SilentlyContinue
                    }
                } else {
                    Write-InstallLog "Windows6.1-KB974405-x64.msu not found in DL\prerequisities-2010; cannot restore CLR 2.0 Microsoft.IdentityModel.dll." "Warning"
                }
            }
        }

        $smaClr2Dll = Join-Path $gac2Root "System.Management.Automation\1.0.0.0__31bf3856ad364e35\System.Management.Automation.dll"
        if (-not (Test-Path -LiteralPath $smaClr2Dll)) {
            $sxsPs1Dirs = @(Get-ChildItem -Path (Join-Path $env:WINDIR "WinSxS\msil_*_31bf3856ad364e35_1.0.0.0_*") -Recurse -Filter "*.dll" -ErrorAction SilentlyContinue)
            if ($sxsPs1Dirs.Count -gt 0) {
                Write-InstallLog "System.Management.Automation 1.0.0.0 missing from CLR 2.0 GAC on Build $osBuildNum. Projecting WinSxS PowerShell 2.0 CLR 2.0 assemblies..." "Info"
                if (-not ("SPWinSxSDcsExpander" -as [type])) {
                    Add-Type -TypeDefinition @"
using System;
using System.IO;
using System.Runtime.InteropServices;
public static class SPWinSxSDcsExpander {
    [DllImport("cabinet.dll", SetLastError = true)]
    static extern bool CreateDecompressor(uint Algorithm, IntPtr AllocationRoutines, out IntPtr DecompressorHandle);
    [DllImport("cabinet.dll", SetLastError = true)]
    static extern bool Decompress(IntPtr DecompressorHandle, byte[] CompressedData, IntPtr CompressedDataSize, byte[] UncompressedBuffer, IntPtr UncompressedBufferSize, out IntPtr UncompressedDataSize);
    [DllImport("cabinet.dll", SetLastError = true)]
    static extern bool CloseDecompressor(IntPtr DecompressorHandle);
    public static byte[] Expand(byte[] raw) {
        if (raw != null && raw.Length > 12 && raw[0] == 0x44 && raw[1] == 0x43 && raw[2] == 0x53 && raw[3] == 0x01) {
            uint numBlocks = BitConverter.ToUInt32(raw, 4);
            uint totalUncomp = BitConverter.ToUInt32(raw, 8);
            IntPtr hDec;
            if (!CreateDecompressor(5u | (1u << 29), IntPtr.Zero, out hDec))
                throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
            try {
                using (MemoryStream ms = new MemoryStream((int)totalUncomp)) {
                    int pos = 12;
                    for (uint i = 0; i < numBlocks; i++) {
                        uint compBlkSize = BitConverter.ToUInt32(raw, pos);
                        uint uncompBlkSize = BitConverter.ToUInt32(raw, pos + 4);
                        int payloadLen = (int)compBlkSize - 4;
                        byte[] payload = new byte[payloadLen];
                        Buffer.BlockCopy(raw, pos + 8, payload, 0, payloadLen);
                        byte[] outBuf = new byte[uncompBlkSize];
                        IntPtr actual;
                        if (!Decompress(hDec, payload, (IntPtr)payloadLen, outBuf, (IntPtr)uncompBlkSize, out actual))
                            throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                        ms.Write(outBuf, 0, (int)actual);
                        pos += 4 + (int)compBlkSize;
                    }
                    return ms.ToArray();
                }
            } finally { CloseDecompressor(hDec); }
        }
        return raw;
    }
}
"@
                }
                $projectedCount = 0
                foreach ($sxsDll in $sxsPs1Dirs) {
                    $tmpPs2 = Join-Path $env:TEMP ("sp2010_ps2_" + [guid]::NewGuid().ToString("N") + "_" + $sxsDll.Name)
                    try {
                        $rawBytes = [System.IO.File]::ReadAllBytes($sxsDll.FullName)
                        $expBytes = [SPWinSxSDcsExpander]::Expand($rawBytes)
                        [System.IO.File]::WriteAllBytes($tmpPs2, $expBytes)
                        $an = [System.Reflection.AssemblyName]::GetAssemblyName($tmpPs2)
                        $cultName = if ([string]::IsNullOrEmpty($an.CultureInfo.Name)) { "" } elseif ($an.CultureInfo.Name -ieq "en-US") { "en" } else { $an.CultureInfo.Name }
                        $pubTok = ($an.GetPublicKeyToken() | ForEach-Object { $_.ToString("x2") }) -join ""
                        $destGacDir = Join-Path $gac2Root "$($an.Name)\$($an.Version)_$($cultName)_$pubTok"
                        if (-not (Test-Path -LiteralPath $destGacDir)) {
                            New-Item -ItemType Directory -Path $destGacDir -Force | Out-Null
                        }
                        $destGacDll = Join-Path $destGacDir ($an.Name + ".dll")
                        if (-not (Test-Path -LiteralPath $destGacDll)) {
                            Copy-Item -LiteralPath $tmpPs2 -Destination $destGacDll -Force
                            $projectedCount++
                            $repairedAny = $true
                        }
                    } catch {
                        $null = $_
                    } finally {
                        Remove-Item -LiteralPath $tmpPs2 -Force -ErrorAction SilentlyContinue
                    }
                }
                Write-InstallLog "Projected $projectedCount PowerShell 2.0 (1.0.0.0) CLR 2.0 assemblies from WinSxS into GAC_MSIL." "Success"
            }
        }

        if (Test-Path -LiteralPath $smaClr2Dll) {
            foreach ($psRegMap in @(
                @{
                    RootKey = "HKLM:\SOFTWARE\Microsoft\PowerShell\1"
                    AppBase = (Join-Path $env:WINDIR "System32\WindowsPowerShell\v1.0")
                },
                @{
                    RootKey = "HKLM:\SOFTWARE\Wow6432Node\Microsoft\PowerShell\1"
                    AppBase = (Join-Path $env:WINDIR "SysWOW64\WindowsPowerShell\v1.0")
                }
            )) {
                $engKey = Join-Path $psRegMap.RootKey "PowerShellEngine"
                $curPs2Ver = (Get-ItemProperty -LiteralPath $engKey -Name "PowerShellVersion" -ErrorAction SilentlyContinue).PowerShellVersion
                if ([string]::IsNullOrWhiteSpace([string]$curPs2Ver)) {
                    if (-not (Test-Path -LiteralPath $psRegMap.RootKey)) {
                        New-Item -Path $psRegMap.RootKey -Force | Out-Null
                    }
                    New-ItemProperty -LiteralPath $psRegMap.RootKey -Name "Install" -Value 1 -PropertyType DWord -Force | Out-Null
                    if (-not (Test-Path -LiteralPath $engKey)) {
                        New-Item -Path $engKey -Force | Out-Null
                    }
                    New-ItemProperty -LiteralPath $engKey -Name "ApplicationBase" -Value $psRegMap.AppBase -PropertyType String -Force | Out-Null
                    New-ItemProperty -LiteralPath $engKey -Name "ConsoleHostAssemblyName" -Value "Microsoft.PowerShell.ConsoleHost, Version=1.0.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35, ProcessorArchitecture=msil" -PropertyType String -Force | Out-Null
                    New-ItemProperty -LiteralPath $engKey -Name "ConsoleHostModuleName" -Value (Join-Path $psRegMap.AppBase "Microsoft.PowerShell.ConsoleHost.dll") -PropertyType String -Force | Out-Null
                    New-ItemProperty -LiteralPath $engKey -Name "PowerShellVersion" -Value "2.0" -PropertyType String -Force | Out-Null
                    New-ItemProperty -LiteralPath $engKey -Name "PSCompatibleVersion" -Value "1.0, 2.0" -PropertyType String -Force | Out-Null
                    New-ItemProperty -LiteralPath $engKey -Name "RuntimeVersion" -Value "v2.0.50727" -PropertyType String -Force | Out-Null
                    $repairedAny = $true
                    Write-InstallLog "Registered PowerShell 2.0 engine compatibility metadata at $engKey on Build $osBuildNum." "Success"
                }
            }

            # Windows Server 2025 / Windows 11 24H2+ CUs stripped `-Version 2.0` CLR 2.0 launch from System32\powershell.exe.
            # Provision a permanent CBS-safe CLR 2.0 host at Hive 14 BIN\powershell20.exe (from WinSxS RTM powershell.exe,
            # expanding DCS if compressed, or compiling a minimal CLR 2.0 ConsoleShell wrapper as fallback) and update the
            # Start Menu "SharePoint 2010 Management Shell.lnk" shortcut when present.
            $hive14BinDir = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\14\BIN"
            $hive14Ps20Exe = Join-Path $hive14BinDir "powershell20.exe"
            if (Test-Path -LiteralPath $hive14BinDir -ErrorAction SilentlyContinue) {
                $nativePsTest = if (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) { Get-SPNativePowerShellExe } else { "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe" }
                $nativeClr2Ok = $false
                try {
                    $nOut = @(& $nativePsTest -Version 2.0 -NoProfile -NonInteractive -Command "[Environment]::Version.Major" 2>$null)
                    foreach ($nl in $nOut) { if (([string]$nl).Trim() -eq "2") { $nativeClr2Ok = $true; break } }
                } catch { $nativeClr2Ok = $false }

                if (-not $nativeClr2Ok) {
                    $ps20Ready = $false
                    if (Test-Path -LiteralPath $hive14Ps20Exe -ErrorAction SilentlyContinue) {
                        try {
                            $hOut = @(& $hive14Ps20Exe -Version 2.0 -NoProfile -NonInteractive -Command "[Environment]::Version.Major" 2>$null)
                            foreach ($hl in $hOut) { if (([string]$hl).Trim() -eq "2") { $ps20Ready = $true; break } }
                        } catch { $ps20Ready = $false }
                    }

                    if (-not $ps20Ready) {
                        $sxsPsDirs = @(Get-ChildItem -Path (Join-Path $env:WINDIR "WinSxS\amd64_microsoft-windows-powershell-exe_*") -ErrorAction SilentlyContinue | Sort-Object Name)
                        foreach ($sd in $sxsPsDirs) {
                            $sxsCand = Join-Path $sd.FullName "powershell.exe"
                            if (-not (Test-Path -LiteralPath $sxsCand -ErrorAction SilentlyContinue)) { continue }
                            try {
                                $rawB = [System.IO.File]::ReadAllBytes($sxsCand)
                                if ($rawB.Length -gt 12 -and $rawB[0] -eq 0x44 -and $rawB[1] -eq 0x43 -and $rawB[2] -eq 0x53 -and $rawB[3] -eq 0x01 -and ("SPWinSxSDcsExpander" -as [type])) {
                                    $rawB = [SPWinSxSDcsExpander]::Expand($rawB)
                                }
                                if ($rawB.Length -lt 4096 -or $rawB[0] -ne 0x4D -or $rawB[1] -ne 0x5A) { continue }
                                [System.IO.File]::WriteAllBytes($hive14Ps20Exe, $rawB)
                                $cOut = @(& $hive14Ps20Exe -Version 2.0 -NoProfile -NonInteractive -Command "[Environment]::Version.Major" 2>$null)
                                foreach ($cl in $cOut) { if (([string]$cl).Trim() -eq "2") { $ps20Ready = $true; break } }
                                if ($ps20Ready) {
                                    $repairedAny = $true
                                    Write-InstallLog "Provisioned CLR 2.0 PowerShell host '$hive14Ps20Exe' from WinSxS ($($sd.Name)) for SharePoint 2010 compatibility on Build $osBuildNum." "Success"
                                    break
                                } else {
                                    Remove-Item -LiteralPath $hive14Ps20Exe -Force -ErrorAction SilentlyContinue
                                }
                            } catch {
                                Remove-Item -LiteralPath $hive14Ps20Exe -Force -ErrorAction SilentlyContinue
                            }
                        }
                    }

                    if (-not $ps20Ready) {
                        $csc2 = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v2.0.50727\csc.exe"
                        $chDll = Join-Path $gac2Root "Microsoft.PowerShell.ConsoleHost\1.0.0.0__31bf3856ad364e35\Microsoft.PowerShell.ConsoleHost.dll"
                        if ((Test-Path -LiteralPath $csc2) -and (Test-Path -LiteralPath $chDll) -and (Test-Path -LiteralPath $smaClr2Dll)) {
                            $tmpCs = Join-Path $env:TEMP ("sp2010_ps20host_" + [guid]::NewGuid().ToString("N") + ".cs")
                            try {
                                $csCode = @"
using System;
using System.Collections.Generic;
using System.Management.Automation.Runspaces;
using Microsoft.PowerShell;
public static class Program {
    [STAThread]
    public static int Main(string[] args) {
        List<string> filtered = new List<string>();
        for (int i = 0; i < args.Length; i++) {
            if (string.Equals(args[i], "-Version", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) {
                i++;
                continue;
            }
            filtered.Add(args[i]);
        }
        return ConsoleShell.Start(RunspaceConfiguration.Create(), "Windows PowerShell 2.0 (SharePoint 2010 CLR 2.0 Host)", "", filtered.ToArray());
    }
}
"@
                                [System.IO.File]::WriteAllText($tmpCs, $csCode, [System.Text.Encoding]::UTF8)
                                $null = & $csc2 /nologo /platform:x64 /target:exe /out:"$hive14Ps20Exe" /reference:"$smaClr2Dll" /reference:"$chDll" "$tmpCs" 2>&1
                                if (Test-Path -LiteralPath $hive14Ps20Exe) {
                                    $cfgXmlPs2 = '<?xml version="1.0" encoding="utf-8"?><configuration><startup><supportedRuntime version="v2.0.50727" /></startup></configuration>'
                                    [System.IO.File]::WriteAllText("$hive14Ps20Exe.config", $cfgXmlPs2, (New-Object System.Text.UTF8Encoding($false)))
                                    $cOut2 = @(& $hive14Ps20Exe -Version 2.0 -NoProfile -NonInteractive -Command "[Environment]::Version.Major" 2>$null)
                                    foreach ($cl2 in $cOut2) { if (([string]$cl2).Trim() -eq "2") { $ps20Ready = $true; break } }
                                    if ($ps20Ready) {
                                        $repairedAny = $true
                                        Write-InstallLog "Compiled CLR 2.0 PowerShell host '$hive14Ps20Exe' for SharePoint 2010 compatibility on Build $osBuildNum." "Success"
                                    }
                                }
                            } catch {
                                $null = $_
                            } finally {
                                Remove-Item -LiteralPath $tmpCs -Force -ErrorAction SilentlyContinue
                            }
                        }
                    }

                    if ($ps20Ready) {
                        if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) {
                            $null = Get-SPPowerShell20Exe -ForceRefresh
                        }
                        # Update SharePoint 2010 Management Shell Start Menu shortcut to use the CLR 2.0 host
                        $mgmtLnk = Join-Path $env:ProgramData "Microsoft\Windows\Start Menu\Programs\Microsoft SharePoint 2010 Products\SharePoint 2010 Management Shell.lnk"
                        if (Test-Path -LiteralPath $mgmtLnk -ErrorAction SilentlyContinue) {
                            try {
                                $wshPs2 = New-Object -ComObject WScript.Shell
                                $scPs2 = $wshPs2.CreateShortcut($mgmtLnk)
                                if ($scPs2.TargetPath -ine $hive14Ps20Exe) {
                                    $scPs2.TargetPath = $hive14Ps20Exe
                                    if ($scPs2.Arguments -notmatch '(?i)-Version\s+2') {
                                        $scPs2.Arguments = "-Version 2.0 " + $scPs2.Arguments
                                    }
                                    $scPs2.Save()
                                    Write-InstallLog "Updated 'SharePoint 2010 Management Shell' shortcut to use CLR 2.0 host '$hive14Ps20Exe'." "Success"
                                }
                            } catch { $null = $_ }
                        }
                    }
                }
            }
        }
    } catch {
        Write-InstallLog "Warning during SharePoint 2010 CLR 2.0 GAC compatibility check: $($_.Exception.Message)" "Warning"
    }
    return $repairedAny
}

function Repair-SPS2010CoreSetupFiles {
    param(
        [Parameter(Mandatory = $true)][string]$SpCoreDir
    )
    if ([string]::IsNullOrWhiteSpace($SpCoreDir) -or -not (Test-Path -LiteralPath $SpCoreDir)) {
        return $false
    }

    $updatesDir = Join-Path $SpCoreDir "updates"
    if (-not (Test-Path -LiteralPath $updatesDir)) {
        New-Item -ItemType Directory -Path $updatesDir -Force -ErrorAction SilentlyContinue | Out-Null
    }

    # 1. Ensure SP2 svrsetup.dll (>= 14.0.7011.0) is present in updates\ and root so OS >= 6.2 uses Add-WindowsFeature instead of ServerManagerCmd.exe
    $testSvrSetupSp2 = {
        param([string]$DllPath)
        if ([string]::IsNullOrWhiteSpace($DllPath) -or -not (Test-Path -LiteralPath $DllPath)) { return $false }
        try {
            $vi = (Get-Item -LiteralPath $DllPath -ErrorAction Stop).VersionInfo
            $verStr = "$($vi.FileMajorPart).$($vi.FileMinorPart).$($vi.FileBuildPart).$($vi.FilePrivatePart)"
            return ([version]$verStr -ge [version]"14.0.7011.0")
        } catch {
            return $false
        }
    }

    $updSvrSetup  = Join-Path $updatesDir "svrsetup.dll"
    $rootSvrSetup = Join-Path $SpCoreDir "svrsetup.dll"
    if ((-not (& $testSvrSetupSp2 $updSvrSetup)) -or (-not (& $testSvrSetupSp2 $rootSvrSetup))) {
        $srcSvrSetup = $null
        if (& $testSvrSetupSp2 $updSvrSetup) {
            $srcSvrSetup = $updSvrSetup
        } else {
            $unpRoots = @($script:LocalUnpackedDir, $UnpackedDir) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
            foreach ($ur in $unpRoots) {
                $candDirs = @(Get-ChildItem -LiteralPath $ur -Directory -Filter "sps2010_lpk_sp2_x64_*" -ErrorAction SilentlyContinue)
                foreach ($cd in $candDirs) {
                    foreach ($rel in @("updates\svrsetup.dll", "svrsetup.dll")) {
                        $candDll = Join-Path $cd.FullName $rel
                        if (& $testSvrSetupSp2 $candDll) {
                            $srcSvrSetup = $candDll
                            break
                        }
                    }
                    if ($srcSvrSetup) { break }
                }
                if ($srcSvrSetup) { break }
            }
        }

        $tmpSvrDir = $null
        try {
            if (-not $srcSvrSetup) {
                $sevenZip = Resolve-InstallPath "InstallersUnpacked\7zip\7z.exe"
                if (-not (Test-Path -LiteralPath $sevenZip)) {
                    $pf7z = Join-Path $env:ProgramFiles "7-Zip\7z.exe"
                    if (Test-Path -LiteralPath $pf7z) { $sevenZip = $pf7z }
                }
                $lpSp2Exe = $null
                $sps2010DlRoot = Join-Path $DlDir "sharePointServer-2010"
                if (Test-Path -LiteralPath $sps2010DlRoot) {
                    $lpSp2Item = Get-ChildItem -LiteralPath $sps2010DlRoot -Recurse -Filter "ServerLanguagePack_SP2_*.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($lpSp2Item) { $lpSp2Exe = $lpSp2Item.FullName }
                }
                if (-not $lpSp2Exe -and (Test-Path -LiteralPath $DlDir)) {
                    $lpSp2Item2 = Get-ChildItem -LiteralPath $DlDir -Filter "ServerLanguagePack_SP2_*.exe" -File -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($lpSp2Item2) { $lpSp2Exe = $lpSp2Item2.FullName }
                }
                if ($lpSp2Exe -and (Test-Path -LiteralPath $sevenZip)) {
                    $tmpSvrDir = Join-Path $env:TEMP ("sps2010_svrsetup_" + [guid]::NewGuid().ToString("N"))
                    New-Item -ItemType Directory -Path $tmpSvrDir -Force | Out-Null
                    $extractedDll0 = Join-Path $tmpSvrDir "svrsetup.dll0"
                    $p7z = Start-Process -FilePath $sevenZip -ArgumentList "e `"$lpSp2Exe`" -o`"$tmpSvrDir`" svrsetup.dll0 -y -bso0 -bd" -WindowStyle Hidden -PassThru
                    Wait-SPProcessResponsive -Process $p7z
                    if ((-not (& $testSvrSetupSp2 $extractedDll0)) -and (Test-IsNetworkPath $lpSp2Exe)) {
                        $runLpExe = Copy-NetworkFileToLocalInstallDir -SourcePath $lpSp2Exe
                        $p7z2 = Start-Process -FilePath $sevenZip -ArgumentList "e `"$runLpExe`" -o`"$tmpSvrDir`" svrsetup.dll0 -y -bso0 -bd" -WindowStyle Hidden -PassThru
                        Wait-SPProcessResponsive -Process $p7z2
                    }
                    if (& $testSvrSetupSp2 $extractedDll0) {
                        $srcSvrSetup = $extractedDll0
                    }
                }
            }

            if ($srcSvrSetup) {
                if ($srcSvrSetup -ne $updSvrSetup) {
                    Copy-Item -LiteralPath $srcSvrSetup -Destination $updSvrSetup -Force
                }
                Copy-Item -LiteralPath $srcSvrSetup -Destination $rootSvrSetup -Force
                Write-InstallLog "Updated SPS2010 Catalyst controller (svrsetup.dll 14.0.7011.1000) in $SpCoreDir" "Info"
            }
        } catch {
            Write-InstallLog "Warning: Could not update SPS2010 svrsetup.dll: $($_.Exception.Message)" "Warning"
        } finally {
            if ($tmpSvrDir -and (Test-Path -LiteralPath $tmpSvrDir)) {
                Remove-Item -LiteralPath $tmpSvrDir -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    # 2. Guard Global\oserver.MSI against GetTickCount() primary-key collision between ProcessBranding and ArpWrite
    $null = Protect-SPOserverMsiArpTick -SpCoreDir $SpCoreDir
    return $true
}

function Protect-SPOserverMsiArpTick {
    param(
        [Parameter(Mandatory = $true)][string]$SpCoreDir
    )
    if ([string]::IsNullOrWhiteSpace($SpCoreDir) -or -not (Test-Path -LiteralPath $SpCoreDir)) {
        return $false
    }
    $oserverMsi = Join-Path $SpCoreDir "Global\oserver.MSI"
    if (-not (Test-Path -LiteralPath $oserverMsi)) {
        $oserverMsi = Join-Path $SpCoreDir "global\oserver.msi"
    }
    if (-not (Test-Path -LiteralPath $oserverMsi)) {
        return $false
    }
    $origBackup = "$oserverMsi.orig"
    if (Test-Path -LiteralPath $origBackup) {
        return $true
    }

    try {
        # Inspect InstallExecuteSequence first to determine exact ArpWrite sequence number dynamically
        $wiRo = New-Object -ComObject WindowsInstaller.Installer
        $roDb = $wiRo.OpenDatabase($oserverMsi, 0)
        $vScan = $roDb.OpenView("SELECT Action, Sequence FROM InstallExecuteSequence")
        $vScan.Execute()
        $arpSeq = -1
        $alreadyGuarded = $false
        $usedSeq = @{}
        while ($true) {
            $rec = $vScan.Fetch()
            if ($null -eq $rec) { break }
            $actName = [string]$rec.StringData(1)
            $seqVal  = [int]$rec.IntegerData(2)
            $usedSeq[$seqVal] = $true
            if ($actName -ieq "SpInstallArpTickGuard") { $alreadyGuarded = $true }
            if ($actName -in @("ArpWrite", "OcaArpWrite") -and ($arpSeq -lt 0 -or $seqVal -lt $arpSeq)) {
                $arpSeq = $seqVal
            }
            [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($rec) | Out-Null
        }
        $vScan.Close()
        foreach ($roObj in @($vScan, $roDb, $wiRo)) {
            if ($null -ne $roObj) { [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($roObj) | Out-Null }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()

        if ($alreadyGuarded -or $arpSeq -le 10) {
            return $true
        }

        $seqGuard = $arpSeq - 2
        while ($usedSeq.ContainsKey($seqGuard) -and $seqGuard -gt 5) { $seqGuard-- }
        $seqProp = $seqGuard - 1
        while ($usedSeq.ContainsKey($seqProp) -and $seqProp -gt 4) { $seqProp-- }
        if ($seqProp -le 4 -or $seqGuard -le 5) {
            return $false
        }

        Copy-Item -LiteralPath $oserverMsi -Destination $origBackup -Force

        $wi = New-Object -ComObject WindowsInstaller.Installer
        $modDb = $wi.OpenDatabase($oserverMsi, 1)

        $vCa = $modDb.OpenView("SELECT * FROM CustomAction")
        $vCa.Execute()
        $rCa = $wi.CreateRecord(4)
        $rCa.StringData(1) = "SpInstallPingProp"; $rCa.IntegerData(2) = 51; $rCa.StringData(3) = "SPINSTALL_PING"; $rCa.StringData(4) = "[System64Folder]ping.exe"
        $vCa.Modify(1, $rCa)
        $rCa.StringData(1) = "SpInstallArpTickGuard"; $rCa.IntegerData(2) = 114; $rCa.StringData(3) = "SPINSTALL_PING"; $rCa.StringData(4) = "-n 2 127.0.0.1"
        $vCa.Modify(1, $rCa)
        $vCa.Close()

        $vSeq = $modDb.OpenView("SELECT * FROM InstallExecuteSequence")
        $vSeq.Execute()
        $rSeq = $wi.CreateRecord(3)
        $rSeq.StringData(1) = "SpInstallPingProp"; $rSeq.StringData(2) = "SETUPEXE_DOARPWRITE"; $rSeq.IntegerData(3) = $seqProp
        $vSeq.Modify(1, $rSeq)
        $rSeq.StringData(1) = "SpInstallArpTickGuard"; $rSeq.StringData(2) = "SETUPEXE_DOARPWRITE"; $rSeq.IntegerData(3) = $seqGuard
        $vSeq.Modify(1, $rSeq)
        $vSeq.Close()

        $modDb.Commit()
        foreach ($comObj in @($rCa, $rSeq, $vCa, $vSeq, $modDb, $wi)) {
            if ($null -ne $comObj) { [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($comObj) | Out-Null }
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        Write-InstallLog "Applied ArpWrite tick-collision guard ($seqProp/$seqGuard before $arpSeq) to $oserverMsi" "Info"
    } catch {
        if (Test-Path -LiteralPath $origBackup) {
            Copy-Item -LiteralPath $origBackup -Destination $oserverMsi -Force -ErrorAction SilentlyContinue
            Remove-Item -LiteralPath $origBackup -Force -ErrorAction SilentlyContinue
        }
        Write-InstallLog "Warning: Could not update oserver.MSI ($oserverMsi): $($_.Exception.Message)" "Warning"
    } finally {
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
    return $true
}

function ConvertTo-SPMsiPackedGuid {
    param([string]$Guid)
    $h = ($Guid -replace "[{}\-]", "").Trim().ToUpperInvariant()
    if ($h.Length -ne 32) { return $null }
    $sb = New-Object System.Text.StringBuilder 32
    for ($i = 7; $i -ge 0; $i--) { [void]$sb.Append($h[$i]) }
    for ($i = 11; $i -ge 8; $i--) { [void]$sb.Append($h[$i]) }
    for ($i = 15; $i -ge 12; $i--) { [void]$sb.Append($h[$i]) }
    for ($i = 16; $i -lt 32; $i += 2) { [void]$sb.Append($h[$i + 1]); [void]$sb.Append($h[$i]) }
    return $sb.ToString()
}

function Remove-OrphanedSharePointMsiPackages {
    param(
        [string]$HiveVer,
        [string]$EditionCode
    )
    if ($HiveVer -notin @("14", "15")) { return }
    # Office Server / SharePoint 2010 (9014) and 2013 (9015) sub-packages exclusively use SKU IDs 0x1000..0x11FF
    # (never desktop Office 0x00xx such as ProPlus, Visio, Project, or Access Database Engine).
    $msiPattern = if ($HiveVer -eq "14") { '^\{90140000-1[01][0-9A-Fa-f]{2}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-0000000FF1CE\}$' } else { '^\{90150000-1[01][0-9A-Fa-f]{2}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-0000000FF1CE\}$' }
    $packedPattern = if ($HiveVer -eq "14") { '^00004109[0-9A-Fa-f]{2}[01]1[0-9A-Fa-f]{12}00F01FEC$' } else { '^00005109[0-9A-Fa-f]{2}[01]1[0-9A-Fa-f]{12}00F01FEC$' }

    $guidSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($uk in @(Get-ChildItem "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall" -ErrorAction SilentlyContinue)) {
        if ($uk.PSChildName -match $msiPattern) { [void]$guidSet.Add($uk.PSChildName.ToUpperInvariant()) }
    }
    foreach ($pk in @(Get-ChildItem "HKLM:\SOFTWARE\Classes\Installer\Products" -ErrorAction SilentlyContinue)) {
        if ($pk.PSChildName -match $packedPattern) {
            $unpacked = ConvertTo-SPMsiPackedGuid -Guid $pk.PSChildName
            if ($unpacked -and $unpacked.Length -eq 32) {
                $stdGuid = "{{{0}-{1}-{2}-{3}-{4}}}" -f $unpacked.Substring(0, 8), $unpacked.Substring(8, 4), $unpacked.Substring(12, 4), $unpacked.Substring(16, 4), $unpacked.Substring(20, 12)
                [void]$guidSet.Add($stdGuid)
            }
        }
    }
    if ($guidSet.Count -eq 0) { return }

    Write-InstallLog "Removing $($guidSet.Count) orphaned SharePoint MSI package(s) from a prior interrupted setup before $EditionCode installation..." "Warning"
    $forcePurgePacked = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($msiGuid in @($guidSet)) {
        $pMsi = Start-Process -FilePath "msiexec.exe" -ArgumentList @("/x", $msiGuid, "/qn", "REBOOT=ReallySuppress") -Wait -PassThru -NoNewWindow
        $packed = ConvertTo-SPMsiPackedGuid -Guid $msiGuid
        $stillRegistered = ($packed -and (Test-Path "HKLM:\SOFTWARE\Classes\Installer\Products\$packed")) -or (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$msiGuid")
        if ($stillRegistered) {
            Write-InstallLog "msiexec /x $msiGuid exited with code $($pMsi.ExitCode) (corrupted cached MSI/MST); force-purging MSI registration ($packed)..." "Warning"
            if ($packed) {
                [void]$forcePurgePacked.Add($packed)
                foreach ($regPath in @(
                    "HKLM:\SOFTWARE\Classes\Installer\Products\$packed",
                    "HKLM:\SOFTWARE\Classes\Installer\Features\$packed",
                    "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\$packed"
                )) {
                    if (Test-Path -LiteralPath $regPath) {
                        Remove-Item -LiteralPath $regPath -Recurse -Force -ErrorAction SilentlyContinue
                    }
                }
            }
            $uninstPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$msiGuid"
            if (Test-Path -LiteralPath $uninstPath) {
                Remove-Item -LiteralPath $uninstPath -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }

    if ($forcePurgePacked.Count -gt 0) {
        foreach ($upgRoot in @(
            "SOFTWARE\Classes\Installer\UpgradeCodes",
            "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UpgradeCodes",
            "SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Components"
        )) {
            $baseKey = $null
            try {
                $baseKey = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($upgRoot, $false)
                if ($baseKey) {
                    foreach ($subName in $baseKey.GetSubKeyNames()) {
                        $subKey = $null
                        try {
                            $subKey = $baseKey.OpenSubKey($subName, $false)
                            if ($subKey) {
                                foreach ($vn in $subKey.GetValueNames()) {
                                    if ($forcePurgePacked.Contains($vn)) {
                                        $wKey = $baseKey.OpenSubKey($subName, $true)
                                        if ($wKey) {
                                            try { $wKey.DeleteValue($vn, $false) } finally { $wKey.Dispose() }
                                        }
                                    }
                                }
                            }
                        } catch { $null = $_ } finally { if ($subKey) { $subKey.Dispose() } }
                    }
                }
            } catch { $null = $_ } finally { if ($baseKey) { $baseKey.Dispose() } }
        }
    }
}

function Invoke-InstallSharePointCore {
    $savedLangCore = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $baseLangFile = Join-Path $StateDir "base_sp_language.txt"
    $baseCult = if ($savedLangCore -and -not [string]::IsNullOrWhiteSpace([string]$savedLangCore.BaseSpLanguage)) {
        ([string]$savedLangCore.BaseSpLanguage).Trim().ToLower()
    } elseif (Test-Path $baseLangFile) {
        (Get-Content $baseLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToLower()
    } elseif ($script:BaseSpLanguage) {
        $script:BaseSpLanguage.ToLower()
    } else { "en-us" }
    if ([string]::IsNullOrWhiteSpace($baseCult)) { $baseCult = "en-us" }
    $cultDirName = ConvertTo-SpCultureFolderName -Culture $baseCult
    $activeEd = Get-ActiveSpEdition
    $null = Ensure-SP2010Clr2GacCompatibility

    Write-InstallLog "Main SharePoint Core installation ($activeEd - $cultDirName)..." "Info"
    $configData = @(Get-Content $InstallModeFile -ErrorAction SilentlyContinue)
    $currentModeRaw = if ($configData.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($configData[0])) { $configData[0].Trim() } else { "" }
    $currentMode = Resolve-SPEffectiveInstallMode -ModeInput $currentModeRaw -PersistIfCoerced
    $ConfigDir = "$ScriptDir\config"
    $osForCfg = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } else { "WS2016" }
    if (Get-Command Test-SPLicenseOverrideAuthorized -ErrorAction SilentlyContinue) {
        $spCoreAuth = Test-SPLicenseOverrideAuthorized -OsCode $osForCfg -EditionCode $activeEd -ModeInput $currentMode -StateDir $StateDir -RootPath $ScriptDir
        if (-not $spCoreAuth.IsAuthorized) {
            throw "Installation of $activeEd on $osForCfg (Mode $currentMode) is locked by licensing compliance guard. Manually uncomment ALLOW_UNSUPPORTED_LICENSE_VARIANTS in config\license-override.ini first."
        }
    }
    $resolvedPidKey = if (Get-Command Resolve-SPEditionProductKey -ErrorAction SilentlyContinue) {
        Resolve-SPEditionProductKey -EditionCode $activeEd -StateDir $StateDir
    } else {
        ""
    }
    $keyTier = if ($activeEd -like "SPS*") {
        $resolvedTier = "enterprise"
        $edInfoTier = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $activeEd } else { $null }
        if (-not [string]::IsNullOrWhiteSpace($resolvedPidKey) -and $edInfoTier -and $edInfoTier.TrialKeys) {
            foreach ($tk in $edInfoTier.TrialKeys) {
                if ($tk.Key -ieq $resolvedPidKey.Trim() -and $tk.Tier) {
                    $resolvedTier = $tk.Tier.Trim().ToLower()
                    break
                }
            }
        }
        $resolvedTier
    } else {
        "any"
    }
    $xmlPath = if (Get-Command Resolve-SPStepConfigFile -ErrorAction SilentlyContinue) {
        Resolve-SPStepConfigFile -StepObject "sp-install" -EditionCode $activeEd -ModeNumber $currentMode -OsCode $osForCfg -ProductKey $resolvedPidKey -KeyTier $keyTier -ProjectRoot $ScriptDir
    } else {
        $null
    }
    if ([string]::IsNullOrWhiteSpace($xmlPath) -or -not (Test-Path -LiteralPath $xmlPath)) {
        $xmlFile = switch ($currentMode) {
            "1" { "spf-2013\spf-2013-complete.xml" }
            "3" { "spf-2013\spf-2013-singleserverfarm.xml" }
            default { "spf-2013\spf-2013-standalone.xml" }
        }
        $xmlPath = Join-Path $ConfigDir $xmlFile
    } else {
        $xmlFile = $xmlPath.Substring($ConfigDir.Length).TrimStart('\', '/')
    }

    if (-not (Test-Path $xmlPath)) {
        throw "Configuration file not found: $xmlPath"
    }

    $hasSpSetup = Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\setup.exe")
    if (-not $hasSpSetup) {
        $null = Invoke-ExtractPrerequisites
    } elseif ($activeEd -in @("SPF2013", "SPS2013")) {
        $hasSpLang = Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\osrv.$baseCult\setup.xml")
        $hasSp1Mui = Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\updates\coreservermuisp-$baseCult.msp")
        if (-not $hasSpLang -or -not $hasSp1Mui) {
            $null = Invoke-ExtractPrerequisites
        }
    }

    $spSetupExe = Resolve-InstallPath "$SpFolderName\$cultDirName\setup.exe" "$SpFolderName\setup.exe"
    $spHiveVer = if ($activeEd -in @("SPF2010", "SPS2010")) { "14" } elseif ($activeEd -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
    $hasOserverCore = if ($activeEd -eq "SPS2010") {
        Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office14.OSERVER"
    } elseif ($activeEd -eq "SPS2013") {
        Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSERVER"
    } elseif ($activeEd -in @("SPS2016", "SPS2019", "SPSSE")) {
        Test-SPOffice16EditionInstalled -EditionCode $activeEd
    } else {
        $true
    }
    $isSpInstalled = (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHiveVer\BIN\psconfig.exe") -and $hasOserverCore
    if (-not $isSpInstalled) {
        if ($activeEd -in @("SPS2010", "SPS2013")) {
            # Remove any orphaned Server Language Packs left over from an interrupted run before core Trial setup runs,
            # otherwise Catalyst blocks setup with "Trial editions and licensed editions ... may not be installed on the same server."
            $ctrlSetupExe = "$env:CommonProgramFiles\Microsoft Shared\SERVER$spHiveVer\Server Setup Controller\setup.exe"
            if (Test-Path -LiteralPath $ctrlSetupExe) {
                $orphanLpKeys = @(Get-ChildItem "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall" -ErrorAction SilentlyContinue |
                    Where-Object { $_.PSChildName -like "Office$spHiveVer.OSMui.*" })
                foreach ($lpKey in $orphanLpKeys) {
                    $prodId = $lpKey.PSChildName -replace "^Office$spHiveVer\.", ""
                    $uninstXmlPath = Join-Path $env:TEMP "spinstall_uninstall_$($prodId -replace '[^a-zA-Z0-9_.-]','_').xml"
                    $uninstXml = "<Configuration Product=`"$prodId`"><Display Level=`"none`" CompletionNotice=`"no`" /><Setting Id=`"SETUP_REBOOT`" Value=`"Never`" /></Configuration>"
                    [System.IO.File]::WriteAllText($uninstXmlPath, $uninstXml, [System.Text.Encoding]::UTF8)
                    Write-InstallLog "Removing orphaned Language Pack ($prodId) prior to $activeEd core installation..." "Warning"
                    $pUninst = Start-Process -FilePath $ctrlSetupExe -ArgumentList @("/uninstall", $prodId, "/dll", "SVRSETUP.DLL", "/config", $uninstXmlPath) -Wait -PassThru -NoNewWindow
                    Write-InstallLog "Orphaned Language Pack ($prodId) removal exit code: $($pUninst.ExitCode)" "Info"
                }
            }
        }
        if ($activeEd -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) {
            Remove-OrphanedSharePointMsiPackages -HiveVer $spHiveVer -EditionCode $activeEd
        }
        if ($activeEd -eq "SPS2010" -and (Test-Path -LiteralPath $spSetupExe)) {
            $null = Repair-SPS2010CoreSetupFiles -SpCoreDir (Split-Path -Parent $spSetupExe)
        } elseif ($activeEd -eq "SPS2013" -and (Test-Path -LiteralPath $spSetupExe)) {
            $null = Protect-SPOserverMsiArpTick -SpCoreDir (Split-Path -Parent $spSetupExe)
        }
        if ($currentMode -eq "2") {
            $regScript = Join-Path $ScriptDir "scripts\Set-SPSqlStandaloneRegistry.ps1"
            if (Test-Path -LiteralPath $regScript) {
                $null = & $regScript -Action Spoof2008R2 -InstanceName "SHAREPOINT" -SpEdition $activeEd
            }
        }
        $runtimeXmlPath = $xmlPath
        $osInfoSetup = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $initOsCode } else { $null }
        $edInfoSetup = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $activeEd } else { $null }
        $isConsumerOsSetup = ($osInfoSetup -and $osInfoSetup.IsConsumer) -or ($initOsCode -in @("WIN7SP1", "WIN81", "WIN10", "WIN11", "WINCLIENT")) -or ($initOsProdType -eq 1)
        $supportsClientInstall2010 = if ($edInfoSetup -and $null -ne $edInfoSetup.SupportsAllowWindowsClientInstall) { [bool]$edInfoSetup.SupportsAllowWindowsClientInstall } else { ($activeEd -in @("SPF2010", "SPS2010")) }
        $needsClientOverride2010 = ($isConsumerOsSetup -and $supportsClientInstall2010)
        $needsClientOverride2013 = ($isConsumerOsSetup -and $activeEd -in @("SPF2013", "SPS2013"))
        $needsClientOverride = ($needsClientOverride2010 -or $needsClientOverride2013)

        $canCustInstallLoc = ($activeEd -notin @("SPF2010", "SPF2013"))
        $resolvedInstallLoc = if (Get-Command Resolve-SPEditionInstallLocation -ErrorAction SilentlyContinue) {
            Resolve-SPEditionInstallLocation -EditionCode $activeEd -StateDir $StateDir
        } elseif ($canCustInstallLoc) {
            "C:\Program Files\Microsoft Office Servers"
        } else {
            "C:\Program Files\Common Files\Microsoft Shared\Web Server Extensions\$spHiveVer"
        }
        $resolvedDataLoc = if (Get-Command Resolve-SPEditionDataLocation -ErrorAction SilentlyContinue) {
            Resolve-SPEditionDataLocation -EditionCode $activeEd -StateDir $StateDir
        } elseif ($canCustInstallLoc) {
            "C:\Program Files\Microsoft Office Servers\$spHiveVer.0\Data"
        } else {
            "C:\Program Files\Windows SharePoint Services\$spHiveVer.0\Data"
        }
        foreach ($prepTargetPath in @($(if ($canCustInstallLoc) { $resolvedInstallLoc } else { "" }), $resolvedDataLoc)) {
            if (-not [string]::IsNullOrWhiteSpace($prepTargetPath)) {
                $prepParentDir = Split-Path -Parent $prepTargetPath
                if (-not [string]::IsNullOrWhiteSpace($prepParentDir) -and -not (Test-Path -LiteralPath $prepParentDir -ErrorAction SilentlyContinue)) {
                    try { New-Item -ItemType Directory -Path $prepParentDir -Force -ErrorAction SilentlyContinue | Out-Null } catch { $null = $_ }
                }
            }
        }

        if ($true) {
            try {
                $rawXml = [System.IO.File]::ReadAllText($xmlPath, [System.Text.Encoding]::UTF8)
                $escInstLoc = [System.Security.SecurityElement]::Escape($resolvedInstallLoc)
                $escDataLoc = [System.Security.SecurityElement]::Escape($resolvedDataLoc)

                if ($canCustInstallLoc -and -not [string]::IsNullOrWhiteSpace($escInstLoc)) {
                    if ($rawXml -match '<INSTALLLOCATION\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<INSTALLLOCATION\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<INSTALLLOCATION Value=`"$escInstLoc`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(</Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "    <INSTALLLOCATION Value=`"$escInstLoc`" />`r`n$($m.Groups[1].Value)" })
                    }
                    if ($rawXml -match '<Setting\s+Id="INSTALLLOCATION"\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<Setting\s+Id="INSTALLLOCATION"\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<Setting Id=`"INSTALLLOCATION`" Value=`"$escInstLoc`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(<INSTALLLOCATION\s+Value="[^"]*"\s*/>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`n    <Setting Id=`"INSTALLLOCATION`" Value=`"$escInstLoc`" />" })
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($escDataLoc)) {
                    if ($rawXml -match '<DATAPATH\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<DATAPATH\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<DATAPATH Value=`"$escDataLoc`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(</Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "    <DATAPATH Value=`"$escDataLoc`" />`r`n$($m.Groups[1].Value)" })
                    }
                    if ($rawXml -match '<Setting\s+Id="DATAPATH"\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<Setting\s+Id="DATAPATH"\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<Setting Id=`"DATAPATH`" Value=`"$escDataLoc`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(<DATAPATH\s+Value="[^"]*"\s*/>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`n    <Setting Id=`"DATAPATH`" Value=`"$escDataLoc`" />" })
                    }
                    if ($rawXml -match '<Setting\s+Id="DATADIR"\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<Setting\s+Id="DATADIR"\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<Setting Id=`"DATADIR`" Value=`"$escDataLoc`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(</Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "    <Setting Id=`"DATADIR`" Value=`"$escDataLoc`" />`r`n$($m.Groups[1].Value)" })
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($resolvedPidKey)) {
                    $escPidKey = [System.Security.SecurityElement]::Escape($resolvedPidKey)
                    $pidBlock = if ($rawXml -match '<Package\s+Id="sserver"' -or $activeEd -in @("SPS2016", "SPS2019", "SPSSE")) {
                        "    <PIDKEY Value=`"$escPidKey`" />"
                    } else {
                        "    <Package Id=`"sserver`">`r`n        <Setting Id=`"LAUNCHEDBYSETUPEXE`" Value=`"YES`" />`r`n    </Package>`r`n    <PIDKEY Value=`"$escPidKey`" />"
                    }
                    if ($rawXml -match '<PIDKEY\s+Value="[^"]*"\s*/>') {
                        $rawXml = [regex]::Replace($rawXml, '<PIDKEY\s+Value="[^"]*"\s*/>', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "<PIDKEY Value=`"$escPidKey`" />" })
                    } else {
                        $rawXml = [regex]::Replace($rawXml, '(<Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`n$pidBlock" })
                    }
                }
                if ($activeEd -in @("SPS2010", "SPS2013")) {
                    if ($rawXml -notmatch '<Package\s+Id="PplWfe"') {
                        $pplBlock = "    <Package Id=`"PplWfe`">`r`n        <Setting Id=`"SERVICEDOMAIN.2DBD5FFD_AAA6_4300_A0F3_AD05AE0862C5`" Value=`"NT AUTHORITY`" />`r`n        <Setting Id=`"SERVICEACCOUNT.2DBD5FFD_AAA6_4300_A0F3_AD05AE0862C5`" Value=`"System`" />`r`n    </Package>"
                        $rawXml = [regex]::Replace($rawXml, '(<Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`n$pplBlock" })
                    }
                    if ($rawXml -notmatch 'Id="SETUP_REBOOT"') {
                        $rawXml = [regex]::Replace($rawXml, '(</Configuration>)', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "    <Setting Id=`"SETUP_REBOOT`" Value=`"Never`" />`r`n$($m.Groups[1].Value)" })
                    }
                }
                if ($needsClientOverride2010 -and $rawXml -notmatch 'AllowWindowsClientInstall') {
                    $rawXml = $rawXml -replace '(<Configuration>)', "`$1`r`n    <Setting Id=`"AllowWindowsClientInstall`" Value=`"True`"/>"
                }
                if ($needsClientOverride2013 -and $rawXml -notmatch '(?i)ALLOWINSTALLONWINDOWSCLIENT') {
                    $rawXml = $rawXml -replace '(<Configuration>)', "`$1`r`n    <Setting Id=`"ALLOWINSTALLONWINDOWSCLIENT`" Value=`"True`"/>"
                }
                if (-not (Test-Path -LiteralPath $StateDir)) {
                    New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $runtimeXmlPath = Join-Path $StateDir "config-active-setup.xml"
                [System.IO.File]::WriteAllText($runtimeXmlPath, $rawXml, [System.Text.Encoding]::UTF8)
                if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                    Set-SPPrivateStateFileAcl -FilePath $runtimeXmlPath
                }
                if ($canCustInstallLoc) {
                    Write-InstallLog "Configured SharePoint paths in ${runtimeXmlPath}: INSTALLLOCATION='$resolvedInstallLoc' | DATAPATH='$resolvedDataLoc'" "Info"
                } else {
                    Write-InstallLog "Configured SharePoint Search Data path in ${runtimeXmlPath}: DATAPATH='$resolvedDataLoc' (Foundation Hive: '$resolvedInstallLoc')" "Info"
                }
                if (-not [string]::IsNullOrWhiteSpace($resolvedPidKey)) {
                    Write-InstallLog "Configured SharePoint Product Key (PIDKEY: [REDACTED]) in $runtimeXmlPath" "Info"
                }
                if ($needsClientOverride2010) {
                    Write-InstallLog "Configured AllowWindowsClientInstall=True for SharePoint 2010 on consumer Windows in $runtimeXmlPath" "Info"
                }
                if ($needsClientOverride2013) {
                    Write-InstallLog "Configured ALLOWINSTALLONWINDOWSCLIENT=True for SharePoint 2013 ($activeEd) on consumer Windows in $runtimeXmlPath" "Info"
                }
            } catch {
                Write-InstallLog "Warning: Failed to generate runtime setup XML: $($_.Exception.Message)" "Warning"
                $runtimeXmlPath = $xmlPath
            }
        }
        $edInfoCore = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $activeEd } else { $null }
        $edTitleCore = if ($edInfoCore -and $edInfoCore.ShortTitle) { $edInfoCore.ShortTitle } else { $activeEd }
        $keyTagCore = if ($resolvedPidKey) { " [Trial/PIDKEY]" } else { "" }
        $labelCore = "$edTitleCore ($cultDirName)$keyTagCore ($xmlFile)"
        $coreSetupArgs = if ($activeEd -eq "SPSSE") { "/config `"$runtimeXmlPath`" /IAcceptTheLicenseTerms" } else { "/config `"$runtimeXmlPath`"" }
        try {
            Invoke-Installer $spSetupExe $coreSetupArgs "1" $labelCore
        } finally {
            if ($runtimeXmlPath -and ($runtimeXmlPath -ine $xmlPath) -and (Test-Path -LiteralPath $runtimeXmlPath -ErrorAction SilentlyContinue)) {
                Remove-Item -LiteralPath $runtimeXmlPath -Force -ErrorAction SilentlyContinue
            }
        }
        Sync-SPWssServerRoleRegistry -HiveVersion $spHiveVer -InstallMode $currentMode -EditionCode $activeEd
    } else {
        Write-InstallLog "SharePoint ($activeEd) is already installed in the system." "Success"
        Sync-SPWssServerRoleRegistry -HiveVersion $spHiveVer -InstallMode $currentMode -EditionCode $activeEd
    }
    if ($activeEd -in @("SPF2013", "SPS2013") -and (Test-Path -LiteralPath $spSetupExe)) {
        $coreUpdatesDir = Join-Path (Split-Path -Parent $spSetupExe) "updates"
        Ensure-SP2013SlipstreamUpdatesApplied -UpdatesDir $coreUpdatesDir -Culture $baseCult -EditionCode $activeEd -StepTag "1-SP1"
    }
    Stop-Process -Name "psconfigui", "PSConfig" -Force -ErrorAction SilentlyContinue
    return $true
}

function Reset-SPIdleMsiServerIfNeeded {
    param([string]$Reason = "")
    # On Windows Build >= 26100 (Windows 11 24H2-26H2 / Windows Server 2025), long-lived msiserver
    # can retain open handles on C:\Windows\Installer\*.msp files, causing an O(N^2) post-install
    # cleanup stall (Note 1: 2329 2: 32, ~1s retry per locked MSP on every subsequent msiexec exit).
    # Safely stop msiserver when idle between packages so handles are released cleanly.
    if ($initOsBuild -lt 26100) { return }
    try {
        $msiSvc = Get-Service -Name "msiserver" -ErrorAction SilentlyContinue
        if (-not $msiSvc -or $msiSvc.Status -ne "Running") { return }
        $activeClients = @(Get-WmiObject Win32_Process -Filter "Name='msiexec.exe'" -ErrorAction SilentlyContinue | Where-Object {
            $cl = [string]$_.CommandLine
            $cl -and ($cl -notmatch '(?i)\s/V(\s|$)')
        })
        if ($activeClients.Count -gt 0) { return }
        Stop-Service -Name "msiserver" -Force -ErrorAction SilentlyContinue
        $deadMsi = [datetime]::Now.AddSeconds(5)
        while ([datetime]::Now -lt $deadMsi) {
            $st = (Get-Service -Name "msiserver" -ErrorAction SilentlyContinue).Status
            if ($st -eq "Stopped") { break }
            Start-Sleep -Milliseconds 150
        }
    } catch { $null = $_ }
}

function Register-SP2013ClientLanguagePackArpEntry {
    param(
        [Parameter(Mandatory = $true)][string]$LpDir,
        [Parameter(Mandatory = $true)][string]$Culture,
        [Parameter(Mandatory = $true)][int]$Lcid,
        [Parameter(Mandatory = $true)][string]$EditionCode,
        [Parameter(Mandatory = $true)][string]$InstallLocation,
        [Parameter(Mandatory = $true)][string[]]$PackageXmlPaths
    )
    # Catalyst setup.exe passes ARPENTRY_* properties (DisplayName, ProductCodes, PackageRefs, SkuComponents, etc.)
    # into wsslpk.MSI / osmui.MSI. SharePoint's SPServerProductInfo (Central Admin -> Manage Patch Status)
    # reads HKLM\...\15.0\WSS\InstalledProducts\<RootGuid> -> Uninstall\Office15.<id> -> DisplayName + ProductCodes.
    # Populate the exact Catalyst ARP values so all Client LPs and their patches appear in Patch Status & Programs and Features.
    $cultLow = $Culture.Trim().ToLower()
    $edUpper = $EditionCode.Trim().ToUpper()
    $brandProdId = if ($edUpper -eq "SPS2013") { "1112" } else { "1119" }
    $setupDll = if ($edUpper -eq "SPS2013") { "SVRSETUP.DLL" } else { "WSSSETUP.DLL" }
    $setupIdPrefix = if ($edUpper -eq "SPS2013") { "OSMUI" } else { "WSSLPK" }
    $defaultArpId = if ($edUpper -eq "SPS2013") { "Office15.OSMui.$cultLow" } else { "Office15.wsslpk.$cultLow" }
    $sscRoot = "$env:CommonProgramFiles\Microsoft Shared\SERVER15\Server Setup Controller"

    $rootProdCode = ""
    $prodCodes = New-Object 'System.Collections.Generic.List[string]'
    $pkgRefs = New-Object 'System.Collections.Generic.List[string]'
    $skuComps = New-Object 'System.Collections.Generic.List[string]'
    $seenPc = @{}

    foreach ($xp in $PackageXmlPaths) {
        if (-not $xp -or -not (Test-Path -LiteralPath $xp)) { continue }
        try {
            [xml]$px = Get-Content -LiteralPath $xp -Raw -Encoding UTF8
            $pc = ([string]$px.Package.ProductCode).Trim()
            $pidName = ([string]$px.Package.Id).Trim()
            if (-not $pc) { continue }
            if (-not $rootProdCode -and ($pidName -match '^(?i)(wsslpk|osmui)\.' -or $pc -match '^\{90150000-111[29]-')) {
                $rootProdCode = $pc
            }
            if ((Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$pc") -and (-not $seenPc.ContainsKey($pc.ToUpper()))) {
                $seenPc[$pc.ToUpper()] = $true
                $prodCodes.Add($pc)
                if ($pidName) {
                    $pkgRefs.Add($pidName)
                    $scPath = Join-Path $sscRoot "$pidName\setup.xml"
                    if (Test-Path -LiteralPath $scPath) {
                        $skuComps.Add($scPath)
                    }
                }
            }
        } catch { $null = $_ }
    }
    if ($prodCodes.Count -eq 0) { return }

    # Resolve exact Uninstall key path from InstalledProducts\<RootGuidNoBraces> if already registered by MSI
    $arpRelPath = "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$defaultArpId"
    $instProdSub = $null
    if ($rootProdCode) {
        $rootGuidBare = $rootProdCode.Trim('{}')
        $instProdSub = "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\15.0\WSS\InstalledProducts\$rootGuidBare"
        if (Test-Path -LiteralPath $instProdSub) {
            $defVal = [string](Get-ItemProperty -LiteralPath $instProdSub -ErrorAction SilentlyContinue).'(default)'
            if (-not [string]::IsNullOrWhiteSpace($defVal)) {
                $arpRelPath = $defVal.Trim()
            }
        }
    }
    $arpKey = "HKLM:\$arpRelPath"
    if (-not (Test-Path -LiteralPath $arpKey)) {
        New-Item -Path $arpKey -Force | Out-Null
    }
    if ($instProdSub) {
        if (-not (Test-Path -LiteralPath $instProdSub)) {
            New-Item -Path $instProdSub -Force | Out-Null
        }
        Set-ItemProperty -LiteralPath $instProdSub -Name '(default)' -Value $arpRelPath -ErrorAction SilentlyContinue
        Set-ItemProperty -LiteralPath $instProdSub -Name 'ProductCodesLocation' -Value 'ProductCodes' -Type String -ErrorAction SilentlyContinue
    }

    # Resolve official localized DisplayName from signed wss.<culture>\branding.xml
    $displayName = ""
    $brandXmlPath = Join-Path $LpDir "wss.$cultLow\branding.xml"
    if (Test-Path -LiteralPath $brandXmlPath) {
        try {
            [xml]$bxml = Get-Content -LiteralPath $brandXmlPath -Raw -Encoding UTF8
            $matchProd = $bxml.SKUID.ProductNameDefaults.Product | Where-Object { $_.Id -eq $brandProdId -and $_.LCID -eq "$Lcid" } | Select-Object -First 1
            if ($matchProd -and -not [string]::IsNullOrWhiteSpace([string]$matchProd.Name)) {
                $displayName = ([string]$matchProd.Name).Trim()
            }
        } catch { $null = $_ }
    }
    if ([string]::IsNullOrWhiteSpace($displayName)) {
        $edDispBase = if ($edUpper -eq "SPS2013") { "SharePoint 2013" } else { "SharePoint Foundation 2013" }
        $displayName = "Language Pack for $edDispBase - $cultLow"
    }

    # Resolve DisplayVersion from root LP MSI (ensures 6 LIPs also have valid 15.0.4569.1506 version)
    $displayVer = ""
    if ($rootProdCode -and (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$rootProdCode")) {
        $displayVer = [string](Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$rootProdCode" -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
    }
    if ([string]::IsNullOrWhiteSpace($displayVer)) {
        $displayVer = [string](Get-ItemProperty -LiteralPath $arpKey -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
    }
    if ([string]::IsNullOrWhiteSpace($displayVer)) { $displayVer = "15.0.4569.1506" }

    Set-ItemProperty -LiteralPath $arpKey -Name 'Publisher' -Value 'Microsoft Corporation' -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'DisplayName' -Value $displayName -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'DisplayVersion' -Value $displayVer -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'InstallLocation' -Value $InstallLocation -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'DisplayIcon' -Value "$sscRoot\$setupDll,1" -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'ModifyPath' -Value "`"$sscRoot\setup.exe`" /modify $setupIdPrefix.$cultLow /dll $setupDll" -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'UninstallString' -Value "`"$sscRoot\setup.exe`" /uninstall $setupIdPrefix.$cultLow /dll $setupDll" -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'ShellUITransformLanguage' -Value $cultLow -Type String -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'VersionMajor' -Value 15 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'VersionMinor' -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'NoElevateOnModify' -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'NoModify' -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'NoRemove' -Value 0 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'NoRepair' -Value 1 -Type DWord -ErrorAction SilentlyContinue
    Set-ItemProperty -LiteralPath $arpKey -Name 'ProductCodes' -Value ([string[]]$prodCodes.ToArray()) -Type MultiString -ErrorAction SilentlyContinue
    if ($pkgRefs.Count -gt 0) {
        Set-ItemProperty -LiteralPath $arpKey -Name 'PackageRefs' -Value ([string[]]$pkgRefs.ToArray()) -Type MultiString -ErrorAction SilentlyContinue
    }
    if ($skuComps.Count -gt 0) {
        Set-ItemProperty -LiteralPath $arpKey -Name 'SkuComponents' -Value ([string[]]$skuComps.ToArray()) -Type MultiString -ErrorAction SilentlyContinue
    }
    Write-InstallLog "Registered Catalyst ARP & SharePoint Patch Status metadata for '$displayName' ($($prodCodes.Count) ProductCodes)." "Info"
}

function Reset-SP2013OsrvPerfmonProvider {
    param([string]$PreferredInstallLocation = "")
    $osrvPerfKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Perflib\_V2Providers\{23de4b5f-b724-4b36-9843-7d237f851a5f}"
    $manCandidates = New-Object 'System.Collections.Generic.List[string]'
    try {
        if (Test-Path -LiteralPath $osrvPerfKey) {
            $appId = [string](Get-ItemProperty -LiteralPath $osrvPerfKey -Name "ApplicationIdentity" -ErrorAction SilentlyContinue).ApplicationIdentity
            if (-not [string]::IsNullOrWhiteSpace($appId)) {
                $binDir = Split-Path -Parent $appId
                if ($binDir) { $manCandidates.Add((Join-Path $binDir "OSRVmanifest.man")) }
            }
        }
    } catch { $null = $_ }
    if (-not [string]::IsNullOrWhiteSpace($PreferredInstallLocation)) {
        $manCandidates.Add((Join-Path $PreferredInstallLocation "15.0\Bin\OSRVmanifest.man"))
    }
    $manCandidates.Add("C:\Program Files\Microsoft Office Servers\15.0\Bin\OSRVmanifest.man")
    $manCandidates.Add("C:\Program Files\Windows SharePoint Services\15.0\Bin\OSRVmanifest.man")

    $resolvedMan = $null
    foreach ($cand in ($manCandidates | Select-Object -Unique)) {
        if ($cand -and (Test-Path -LiteralPath $cand)) {
            $resolvedMan = $cand
            break
        }
    }
    if ((Test-Path -LiteralPath $osrvPerfKey) -and $resolvedMan) {
        Write-InstallLog "Resetting Perflib V2 provider {23de4b5f-b724-4b36-9843-7d237f851a5f} via unlodctr ($resolvedMan)..." "Info"
        & "$env:windir\System32\unlodctr.exe" "/m:$resolvedMan" >$null 2>&1
    }
    return $resolvedMan
}

function Restore-SP2013OsrvPerfmonProvider {
    param([string]$ManifestPath = "")
    $osrvPerfKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Perflib\_V2Providers\{23de4b5f-b724-4b36-9843-7d237f851a5f}"
    if (Test-Path -LiteralPath $osrvPerfKey) { return }
    $cands = @()
    if (-not [string]::IsNullOrWhiteSpace($ManifestPath)) { $cands += $ManifestPath }
    $cands += @(
        "C:\Program Files\Microsoft Office Servers\15.0\Bin\OSRVmanifest.man",
        "C:\Program Files\Windows SharePoint Services\15.0\Bin\OSRVmanifest.man"
    )
    foreach ($cand in ($cands | Select-Object -Unique)) {
        if ($cand -and (Test-Path -LiteralPath $cand)) {
            $binDir = Split-Path -Parent $cand
            & "$env:windir\System32\lodctr.exe" "/m:$cand" "$binDir" >$null 2>&1
            break
        }
    }
}

function Ensure-SP2013SlipstreamUpdatesApplied {
    param(
        [Parameter(Mandatory = $true)][string]$UpdatesDir,
        [Parameter(Mandatory = $false)][string]$Culture = "",
        [Parameter(Mandatory = $false)][string]$EditionCode = "",
        [Parameter(Mandatory = $false)][string]$StepTag = "SP1-FIX",
        [switch]$ExpectedUpdates
    )
    $edCheck = if ([string]::IsNullOrWhiteSpace($EditionCode)) { Get-ActiveSpEdition } else { $EditionCode.Trim().ToUpper() }
    if ($edCheck -notin @("SPF2013", "SPS2013")) { return }
    if (-not $UpdatesDir -or -not (Test-Path -LiteralPath $UpdatesDir)) { return }

    $minSp1Ver = [version]"15.0.4571.1500"
    $cultNorm = if ($Culture) { $Culture.Trim().ToLower() } else { "" }

    # Catalyst setup.exe treats slipstreamed .\updates\*.msp failures (such as error 1603 / 0x8007000d in
    # coreservermuisp-<culture>.msp RegisterPerfmonManifest on Windows Build >= 26100) as non-fatal warnings
    # and still exits with code 0. Verify every installed TargetProductCode and apply any unapplied SP1 MSPs.
    $allMsps = @(Get-ChildItem -LiteralPath $UpdatesDir -Filter "*.msp" -File -ErrorAction SilentlyContinue | Sort-Object @{
        Expression = {
            if ($_.Name -match '^(?i)(stssp|wsssp|oserversp)-') { 1 }
            elseif ($_.Name -match '^(?i)coreserversp-') { 2 }
            elseif ($_.Name -match '^(?i)(wsslpksp|osmuisp|serverlpk)-') { 3 }
            elseif ($_.Name -match '^(?i)wssmuisp-') { 4 }
            elseif ($_.Name -match '^(?i)coreservermuisp-') { 5 }
            elseif ($_.Name -notmatch '^(?i)svrproofsp-') { 6 }
            else { 7 }
        }
    }, Name)
    if ($allMsps.Count -eq 0) { return }

    $usedPerfResetMan = $null
    $appliedAnyMsp = $false
    try {
        foreach ($mspItem in $allMsps) {
            if ($mspItem.Name -match '^(?i)svrproofsp-([a-z0-9-]+)\.msp$') {
                $prfCult = $matches[1].ToLower()
                $hasPrfMark2 = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
                    Test-SP2013CultureHasLpSp1Mark2 -EditionCode $edCheck -Culture $prfCult
                } else {
                    -not ($edCheck -in @("SPF2013", "SPS2013") -and $prfCult -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
                }
                if (-not $hasPrfMark2) {
                    continue
                }
            }

            $companionXml = [System.IO.Path]::ChangeExtension($mspItem.FullName, ".xml")
            $targetGuids = @()
            if (Test-Path -LiteralPath $companionXml) {
                try {
                    $rawPatchXml = [System.IO.File]::ReadAllText($companionXml, [System.Text.Encoding]::UTF8)
                    $targetGuids = @([regex]::Matches($rawPatchXml, '<TargetProductCode[^>]*>\s*(\{[0-9A-Fa-f-]{36}\})\s*</TargetProductCode>') | ForEach-Object { $_.Groups[1].Value.ToUpper() } | Select-Object -Unique)
                } catch { $null = $_ }
            } elseif ($mspItem.Name -match '^(?i)coreservermuisp-([a-z0-9-]+)\.msp$') {
                $hexFallback = Get-SP2013CultureHexLcid -Culture $matches[1]
                if ($hexFallback) {
                    $targetGuids = @("{90150000-1080-$hexFallback-1000-0000000FF1CE}")
                }
            } elseif ($cultNorm -and $mspItem.Name -ieq "coreservermuisp-$cultNorm.msp") {
                $hexFallback2 = Get-SP2013CultureHexLcid -Culture $cultNorm
                if ($hexFallback2) {
                    $targetGuids = @("{90150000-1080-$hexFallback2-1000-0000000FF1CE}")
                }
            }

            foreach ($tg in $targetGuids) {
                $uninstPath = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$tg"
                if (-not (Test-Path -LiteralPath $uninstPath)) { continue }
                $props = Get-ItemProperty -LiteralPath $uninstPath -ErrorAction SilentlyContinue
                $curVerStr = if ($props) { [string]$props.DisplayVersion } else { "" }
                $curVer = try { [version]$curVerStr } catch { $null }
                if ($curVer -and $curVer -ge $minSp1Ver) { continue }

                $prodDisp = if ($props -and $props.DisplayName) { [string]$props.DisplayName } else { $tg }
                if ($ExpectedUpdates) {
                    Write-InstallLog "Applying SP1 Mark 2 patch '$($mspItem.Name)' to '$prodDisp' ($tg, current version '$curVerStr')..." "Info"
                } else {
                    Write-InstallLog "Detected unapplied SP1 Mark 2 patch '$($mspItem.Name)' on '$prodDisp' ($tg, version '$curVerStr') - applying targeted MSP..." "Warning"
                }

                # Both WSSmanifest.man ({de0807b8-...}) and OSRVmanifest.man ({23de4b5f-...}) define duplicate counterset {5ee86783-...}.
                # On Windows Build >= 26100 (Win 11 24H2-26H2 / WS2025), 32-bit lodctr.exe fails with error 13 (0x8007000d -> MSI 1603)
                # if OSRVmanifest.man is registered while registering wssmui/coreservermui manifests. Reset OSRV provider first.
                $needsPerfReset = ($mspItem.Name -match '(?i)^(coreserver|wssmui)') -or ($tg -match '^\{90150000-10(15|7F|80)-')
                if ($needsPerfReset) {
                    $manReset = Reset-SP2013OsrvPerfmonProvider
                    if ($manReset) { $usedPerfResetMan = $manReset }
                }

                $safeTag = ($tg -replace '[^0-9A-Fa-f]', '').Substring(0, 12)
                $mspLogPath = Join-Path $env:TEMP ("{0}_SP1FIX_{1}_{2}.log" -f $edCheck, ($mspItem.BaseName -replace '[^a-zA-Z0-9_.-]', '_'), $safeTag)
                $mspArgs = '/p "{0}" /n "{1}" /passive /norestart /l*v "{2}"' -f $mspItem.FullName, $tg, $mspLogPath
                if ($mspItem.Name -match '^(?i)svrproofsp-' -and $curVer -and $curVer -ge [version]"15.0.4569.1500") {
                    try {
                        Invoke-Installer "$env:windir\System32\msiexec.exe" $mspArgs $StepTag "$edCheck SP1 Mark 2 ($($mspItem.Name) -> $prodDisp)"
                    } catch {
                        if ($_.Exception.Message -match '\b(1648|1642)\b') {
                            Write-InstallLog "Skipping '$($mspItem.Name)' on integrated SP1 LIP product '$prodDisp' ($curVerStr — MSI sequence not applicable; covered by KB2920730)." "Info"
                            continue
                        }
                        throw
                    }
                } else {
                    Invoke-Installer "$env:windir\System32\msiexec.exe" $mspArgs $StepTag "$edCheck SP1 Mark 2 ($($mspItem.Name) -> $prodDisp)"
                }

                $afterProps = Get-ItemProperty -LiteralPath $uninstPath -ErrorAction SilentlyContinue
                $afterVerStr = if ($afterProps) { [string]$afterProps.DisplayVersion } else { "" }
                $afterVer = try { [version]$afterVerStr } catch { $null }
                if (-not $afterVer -or $afterVer -lt $minSp1Ver) {
                    throw "SP1 Mark 2 patch '$($mspItem.Name)' did not update '$prodDisp' ($tg) to >= $minSp1Ver (current version: '$afterVerStr')."
                }
                $appliedAnyMsp = $true
                Write-InstallLog "Verified SP1 Mark 2 version $afterVerStr on '$prodDisp' ($tg)." "Success"
            }
        }
    } finally {
        if ($usedPerfResetMan) {
            Restore-SP2013OsrvPerfmonProvider -ManifestPath $usedPerfResetMan
        }
        if ($appliedAnyMsp) {
            Reset-SPIdleMsiServerIfNeeded -Reason "Ensure-SP2013SlipstreamUpdatesApplied"
        }
    }
}

function Repair-SP2013AllMissingSp1Updates {
    $activeEd = Get-ActiveSpEdition
    if ($activeEd -notin @("SPF2013", "SPS2013")) { return }
    $savedLangSp1 = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $baseLangFile = Join-Path $StateDir "base_sp_language.txt"
    $baseCult = if ($savedLangSp1 -and -not [string]::IsNullOrWhiteSpace([string]$savedLangSp1.BaseSpLanguage)) {
        ([string]$savedLangSp1.BaseSpLanguage).Trim().ToLower()
    } elseif (Test-Path $baseLangFile) {
        (Get-Content $baseLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToLower()
    } elseif ($script:BaseSpLanguage) {
        $script:BaseSpLanguage.ToLower()
    } else { "en-us" }
    if ([string]::IsNullOrWhiteSpace($baseCult)) { $baseCult = "en-us" }
    $cultDirName = ConvertTo-SpCultureFolderName -Culture $baseCult
    $coreUpdDir = Resolve-InstallPath "$SpFolderName\$cultDirName\updates"
    if ($coreUpdDir -and (Test-Path -LiteralPath $coreUpdDir)) {
        Ensure-SP2013SlipstreamUpdatesApplied -UpdatesDir $coreUpdDir -Culture $baseCult -EditionCode $activeEd -StepTag "SP1-CORE"
    }
    $lpPrefix = if ($activeEd -eq "SPS2013") { "svr_lpk_sp1_x64_" } else { "spf_lpk_sp1_x64_" }
    $unpackedRoot = Resolve-InstallPath "InstallersUnpacked"
    if ($unpackedRoot -and (Test-Path -LiteralPath $unpackedRoot)) {
        foreach ($lpFolder in @(Get-ChildItem -LiteralPath $unpackedRoot -Directory -Filter "$lpPrefix*" -ErrorAction SilentlyContinue | Sort-Object Name)) {
            $lpCult = ($lpFolder.Name -replace "^$([regex]::Escape($lpPrefix))", "").ToLower()
            $lpUpd = Join-Path $lpFolder.FullName "updates"
            if (Test-Path -LiteralPath $lpUpd) {
                Ensure-SP2013SlipstreamUpdatesApplied -UpdatesDir $lpUpd -Culture $lpCult -EditionCode $activeEd -StepTag "SP1-LP-$lpCult"
            }
        }
    }
}

function Install-SP2013ClientLanguagePack {
    param(
        [Parameter(Mandatory = $true)][string]$LpDir,
        [Parameter(Mandatory = $true)][string]$Culture,
        [Parameter(Mandatory = $false)][string]$EditionCode = "SPF2013"
    )
    $cultLow = $Culture.Trim().ToLower()
    $edUpper = if ([string]::IsNullOrWhiteSpace($EditionCode)) { "SPF2013" } else { $EditionCode.Trim().ToUpper() }
    $lcid = if (Get-Command Get-SPEditionCultureLcid -ErrorAction SilentlyContinue) {
        Get-SPEditionCultureLcid -Culture $cultLow -EditionCode $edUpper
    } else {
        try { [System.Globalization.CultureInfo]::GetCultureInfo($cultLow).LCID } catch { 0 }
    }
    if ($lcid -le 0) {
        throw "Could not resolve LCID for Language Pack culture '$cultLow'."
    }

    # wsssetup.dll / svrsetup.dll PreCheckServerPrereqs only preserves ALLOWINSTALLONWINDOWSCLIENT for core
    # SPF2013 (0x1110) and SPS2013 (0x110D), clearing it for WSSLPK (0x1119) and OSMUI (0x1112).
    # On Windows Client, install the exact signed MSI + SP1 Mark 2 MSP chain and STSADM post-commands.
    $installLoc = if ($edUpper -eq "SPS2013") {
        if (Get-Command Resolve-SPEditionInstallLocation -ErrorAction SilentlyContinue) {
            Resolve-SPEditionInstallLocation -EditionCode "SPS2013" -StateDir $StateDir
        } else {
            "C:\Program Files\Microsoft Office Servers"
        }
    } else {
        "C:\Program Files\Windows SharePoint Services"
    }

    $effectiveLpDir = $LpDir
    $stagedLpRoot = $null
    if (Test-IsNetworkPath $LpDir) {
        $stagedLpRoot = Join-Path $env:TEMP ("sp2013_lp_stage_" + $cultLow + "_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        Write-InstallLog "Staging $edUpper Language Pack ($cultLow) locally to $stagedLpRoot..." "Info"
        Copy-Item -LiteralPath $LpDir -Destination $stagedLpRoot -Recurse -Force
        $effectiveLpDir = $stagedLpRoot
    }

    try {
        $pkgXmlPaths = New-Object 'System.Collections.Generic.List[string]'
        $seenXmlLower = @{}
        $addXmlIfPresent = {
            param([string]$PathToAdd)
            if ($PathToAdd -and (Test-Path -LiteralPath $PathToAdd)) {
                $k = $PathToAdd.ToLower()
                if (-not $seenXmlLower.ContainsKey($k)) {
                    $seenXmlLower[$k] = $true
                    $pkgXmlPaths.Add($PathToAdd)
                }
            }
        }

        $rootRel = if ($edUpper -eq "SPS2013") { "osmui.$cultLow\osmui.xml" } else { "wsslpk.$cultLow\wsslpk.xml" }
        & $addXmlIfPresent (Join-Path $effectiveLpDir $rootRel)
        & $addXmlIfPresent (Join-Path $effectiveLpDir "wss.$cultLow\wssmui.xml")
        & $addXmlIfPresent (Join-Path $effectiveLpDir "osrv.$cultLow\osrvmui.xml")

        $osrvCultDir = Join-Path $effectiveLpDir "osrv.$cultLow"
        if (Test-Path -LiteralPath $osrvCultDir) {
            foreach ($prfXml in @(Get-ChildItem -LiteralPath $osrvCultDir -Directory -Filter "svrproof.*" -ErrorAction SilentlyContinue | Sort-Object Name)) {
                & $addXmlIfPresent (Join-Path $prfXml.FullName "svrproof.xml")
            }
        }
        & $addXmlIfPresent (Join-Path $effectiveLpDir "search.$cultLow\osrchmui.xml")

        if ($edUpper -eq "SPS2013") {
            foreach ($subDir in @(Get-ChildItem -LiteralPath $effectiveLpDir -Directory -Filter "*.$cultLow" -ErrorAction SilentlyContinue | Sort-Object Name)) {
                foreach ($xmlFile in @(Get-ChildItem -LiteralPath $subDir.FullName -Filter "*.xml" -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
                    if ($xmlFile.Name -ieq "setup.xml" -or $xmlFile.Name -ieq "branding.xml") { continue }
                    try {
                        [xml]$probeXml = Get-Content -LiteralPath $xmlFile.FullName -Raw -Encoding UTF8 -ErrorAction Stop
                        if ($probeXml.Package -and $probeXml.Package.Type -ieq "MSI") {
                            & $addXmlIfPresent $xmlFile.FullName
                        }
                    } catch { $null = $_ }
                }
            }
        }

        if ($pkgXmlPaths.Count -eq 0) {
            throw "No MSI package descriptors (*.xml) found in $effectiveLpDir for culture $cultLow."
        }

        $usedClientPerfReset = $null
        foreach ($pkgXmlPath in $pkgXmlPaths) {
            [xml]$pkgXml = Get-Content -LiteralPath $pkgXmlPath -Raw -Encoding UTF8
            $pkgId = ([string]$pkgXml.Package.Id).Trim()
            $prodCode = ([string]$pkgXml.Package.ProductCode).Trim()
            $msiRel = ([string]$pkgXml.Package.Path).Trim()
            $pkgFolder = Split-Path -Parent $pkgXmlPath
            $msiPath = Join-Path $pkgFolder $msiRel
            if (-not (Test-Path -LiteralPath $msiPath)) {
                $altMsi = Get-ChildItem -LiteralPath $pkgFolder -Filter "*.msi" -File -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -ieq $msiRel } | Select-Object -First 1
                if ($altMsi) { $msiPath = $altMsi.FullName }
            }
            if (-not (Test-Path -LiteralPath $msiPath)) {
                throw "MSI package file '$msiRel' not found in $pkgFolder."
            }
            if ($prodCode -and (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$prodCode")) {
                Write-InstallLog "MSI package $pkgId ($prodCode) is already installed - skipping." "Info"
                continue
            }
            if ($pkgId -match '^(?i)(osrvmui|wssmui)' -or $prodCode -match '^\{90150000-10(15|80)-') {
                $manResetCli = Reset-SP2013OsrvPerfmonProvider -PreferredInstallLocation $installLoc
                if ($manResetCli) { $usedClientPerfReset = $manResetCli }
            }
            $featIds = @($pkgXml.Package.Feature | ForEach-Object { ([string]$_.Id).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)
            $addLocalArg = if ($featIds.Count -gt 0) { 'ADDLOCAL="{0}"' -f ($featIds -join ',') } else { 'ADDLOCAL=ALL' }
            $msiLogPath = Join-Path $env:TEMP ("{0}_LP_MSI_{1}.log" -f $edUpper, ($pkgId -replace '[^a-zA-Z0-9_.-]', '_'))
            $msiArgs = '/i "{0}" {1} LAUNCHEDBYSETUPEXE=1 SETUPEXE_DOARPWRITE=1 INSTALLLOCATION="{2}" MSIRESTARTMANAGERCONTROL=Disable /passive /norestart /l*v "{3}"' -f $msiPath, $addLocalArg, $installLoc, $msiLogPath
            Invoke-Installer "$env:windir\System32\msiexec.exe" $msiArgs "LP-$cultLow" "$edUpper Language Pack ($pkgId)"
        }

        # Apply SP1 Mark 2 (KB2880555 / KB2880554) MSP updates whose TargetProductCode is installed
        $lpUpdatesDir = Join-Path $effectiveLpDir "updates"
        if (Test-Path -LiteralPath $lpUpdatesDir) {
            Ensure-SP2013SlipstreamUpdatesApplied -UpdatesDir $lpUpdatesDir -Culture $cultLow -EditionCode $edUpper -StepTag "LP-SP1-$cultLow" -ExpectedUpdates
        }

        # Populate Catalyst ARP entry (DisplayName, ProductCodes, PackageRefs, SkuComponents) so SharePoint
        # Central Admin -> Manage Patch Status and Windows Programs & Features list the Language Pack & its patches.
        Register-SP2013ClientLanguagePackArpEntry -LpDir $effectiveLpDir -Culture $cultLow -Lcid $lcid -EditionCode $edUpper -InstallLocation $installLoc -PackageXmlPaths ($pkgXmlPaths.ToArray())

        # Run post-install STSADM commands from setup.xml
        $stsadmExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\BIN\stsadm.exe"
        if (Test-Path -LiteralPath $stsadmExe) {
            Invoke-Installer $stsadmExe "-o mergejsstrings -lcid $lcid" "LP-JS-$cultLow" "STSADM mergejsstrings (LCID $lcid)"
            Invoke-Installer $stsadmExe "updateproductinfo" "LP-INFO-$cultLow" "STSADM updateproductinfo"
        }
    } finally {
        if ($usedClientPerfReset) {
            Restore-SP2013OsrvPerfmonProvider -ManifestPath $usedClientPerfReset
        }
        Reset-SPIdleMsiServerIfNeeded -Reason "Install-SP2013ClientLanguagePack-$cultLow"
        if ($stagedLpRoot -and (Test-Path -LiteralPath $stagedLpRoot)) {
            Remove-Item -LiteralPath $stagedLpRoot -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

function Invoke-InstallSingleLangPack {
    param([Parameter(Mandatory = $true)][string]$Culture)
    $cultLow = $Culture.Trim().ToLower()
    $activeEd = Get-ActiveSpEdition
    $osForLp = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } else { "WS2016" }
    $isConsumerLpOs = ($osForLp -in @("WIN7SP1", "WIN81", "WIN10", "WIN11", "WINCLIENT")) -or ($initOsProdType -eq 1)
    $LPConfig = if ($activeEd -eq "SPF2010") {
        if ($isConsumerLpOs) {
            Join-Path $ScriptDir "config\spf-2010\spf-2010-langpack-winclient.xml"
        } else {
            Join-Path $ScriptDir "config\spf-2010\spf-2010-langpack.xml"
        }
    } elseif ($activeEd -eq "SPS2010") {
        if ($isConsumerLpOs) {
            Join-Path $ScriptDir "config\sps-2010\sps-2010-langpack-winclient.xml"
        } else {
            Join-Path $ScriptDir "config\sps-2010\sps-2010-langpack.xml"
        }
    } elseif ($activeEd -eq "SPF2013") {
        Join-Path $ScriptDir "config\spf-2013\spf-2013-langpack.xml"
    } elseif ($activeEd -eq "SPS2013") {
        Join-Path $ScriptDir "config\sps-2013\sps-2013-langpack.xml"
    } elseif ($activeEd -eq "SPS2016") {
        Join-Path $ScriptDir "config\sps-2016\sps-2016-langpack.xml"
    } elseif ($activeEd -eq "SPS2019") {
        Join-Path $ScriptDir "config\sps-2019\sps-2019-langpack.xml"
    } elseif ($activeEd -eq "SPSSE") {
        Join-Path $ScriptDir "config\sps-se\sps-se-langpack.xml"
    } elseif (Get-Command Resolve-SPStepConfigFile -ErrorAction SilentlyContinue) {
        Resolve-SPStepConfigFile -Step "lp-install-$cultLow" -EditionCode $activeEd -Mode "1" -OsCode $osForLp -ProjectRoot $ScriptDir
    } else {
        $null
    }
    if ([string]::IsNullOrWhiteSpace($LPConfig) -or -not (Test-Path -LiteralPath $LPConfig)) {
        $LPConfig = switch ($activeEd) {
            "SPS2013" { Join-Path $ScriptDir "config\sps-2013\sps-2013-langpack.xml" }
            "SPS2016" { Join-Path $ScriptDir "config\sps-2016\sps-2016-langpack.xml" }
            "SPS2019" { Join-Path $ScriptDir "config\sps-2019\sps-2019-langpack.xml" }
            "SPSSE"   { Join-Path $ScriptDir "config\sps-se\sps-se-langpack.xml" }
            default   { Join-Path $ScriptDir "config\spf-2013\spf-2013-langpack.xml" }
        }
    }
    $lpRelPath = switch ($activeEd) {
        "SPF2010" { "InstallersUnpacked\spf2010_lpk_sp2_x64_$cultLow\setup.exe" }
        "SPS2010" { "InstallersUnpacked\sps2010_lpk_sp2_x64_$cultLow\setup.exe" }
        "SPS2013" { "InstallersUnpacked\svr_lpk_sp1_x64_$cultLow\setup.exe" }
        "SPS2016" { "InstallersUnpacked\sps2016_lpk_x64_$cultLow\setup.exe" }
        "SPS2019" { "InstallersUnpacked\sps2019_lpk_x64_$cultLow\setup.exe" }
        "SPSSE"   { "InstallersUnpacked\spsse_lpk_x64_$cultLow\setup.exe" }
        default   { "InstallersUnpacked\spf_lpk_sp1_x64_$cultLow\setup.exe" }
    }
    $lpSetup = Resolve-InstallPath $lpRelPath
    $lpDir = Split-Path -Parent $lpSetup
    if (Test-Path $lpSetup) {
        Write-InstallLog "Installing SharePoint Language Pack ($activeEd - $cultLow)..." "Info"
        $hasLpMark2Inst = if (Get-Command Test-SP2013CultureHasLpSp1Mark2 -ErrorAction SilentlyContinue) {
            Test-SP2013CultureHasLpSp1Mark2 -EditionCode $activeEd -Culture $cultLow
        } else {
            -not ($activeEd -in @("SPF2013", "SPS2013") -and $cultLow -in @("az-latn-az", "bs-latn-ba", "cy-gb", "ga-ie", "mk-mk", "prs-af"))
        }
        $lpStepTitle = switch ($activeEd) {
            "SPF2010" { "SharePoint Foundation 2010 Language Pack ($cultLow — SP2 KB2687463)" }
            "SPS2010" { "SharePoint Server 2010 Language Pack ($cultLow — SP2 KB2687462)" }
            "SPF2013" { if ($hasLpMark2Inst) { "SharePoint Foundation 2013 Language Pack ($cultLow — SP1 Mark 2 KB2880555)" } else { "SharePoint Foundation 2013 Language Pack ($cultLow — SP1 LIP)" } }
            "SPS2013" { if ($hasLpMark2Inst) { "SharePoint Server 2013 Language Pack ($cultLow — SP1 Mark 2 KB2880554)" } else { "SharePoint Server 2013 Language Pack ($cultLow — SP1 LIP)" } }
            "SPS2016" { "SharePoint Server 2016 Language Pack ($cultLow)" }
            "SPS2019" { "SharePoint Server 2019 Language Pack ($cultLow)" }
            "SPSSE"   { "SharePoint Server Subscription Edition Language Pack ($cultLow)" }
            default   { "SharePoint Language Pack ($cultLow)" }
        }
        # Ensure KB3087184 wsssetup.dll / svrsetup.dll (15.0.4709.1000, required on .NET 4.6+) is present in $lpDir
        if ($activeEd -in @("SPF2013", "SPS2013") -and (-not $isConsumerLpOs)) {
            $reqSetupDllName = if ($activeEd -eq "SPS2013") { "svrsetup.dll" } else { "wsssetup.dll" }
            $curLpSetupDll   = Join-Path $lpDir $reqSetupDllName
            $curLpDllVer     = try { if (Test-Path -LiteralPath $curLpSetupDll) { [version](Get-Item -LiteralPath $curLpSetupDll).VersionInfo.FileVersion } else { $null } } catch { $null }
            if (-not $curLpDllVer -or $curLpDllVer -lt [version]"15.0.4709.1000") {
                $baseCultForDll = if ($script:BaseSpLanguage) { $script:BaseSpLanguage.ToLower() } else { "en-us" }
                $cultDirForDll  = ConvertTo-SpCultureFolderName -Culture $baseCultForDll
                $srcSetupDll    = Resolve-InstallPath "$SpFolderName\$cultDirForDll\updates\$reqSetupDllName" "$SpFolderName\en-US\updates\$reqSetupDllName"
                if ($srcSetupDll -and (Test-Path -LiteralPath $srcSetupDll)) {
                    $lpUpdEnsure = Join-Path $lpDir "updates"
                    if (-not (Test-Path -LiteralPath $lpUpdEnsure)) { New-Item -ItemType Directory -Path $lpUpdEnsure -Force -ErrorAction SilentlyContinue | Out-Null }
                    Copy-Item -LiteralPath $srcSetupDll -Destination (Join-Path $lpUpdEnsure $reqSetupDllName) -Force -ErrorAction SilentlyContinue
                    Copy-Item -LiteralPath $srcSetupDll -Destination $curLpSetupDll -Force -ErrorAction SilentlyContinue
                }
            }
        }
        $savedLangSingle = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
            try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
        } else { $null }
        $baseCultSingle = if ($savedLangSingle -and -not [string]::IsNullOrWhiteSpace([string]$savedLangSingle.BaseSpLanguage)) {
            ([string]$savedLangSingle.BaseSpLanguage).Trim().ToLower()
        } elseif ($script:BaseSpLanguage) {
            $script:BaseSpLanguage.Trim().ToLower()
        } else { "en-us" }
        if ([string]::IsNullOrWhiteSpace($baseCultSingle)) { $baseCultSingle = "en-us" }
        if ($isConsumerLpOs -and $activeEd -in @("SPF2013", "SPS2013")) {
            if ($cultLow -eq $baseCultSingle) {
                try {
                    Install-SP2013ClientLanguagePack -LpDir $lpDir -Culture $cultLow -EditionCode $activeEd
                } catch {
                    Write-InstallLog "Optional base Language Pack ($cultLow) skipped: $($_.Exception.Message)" "Warning"
                }
            } else {
                Install-SP2013ClientLanguagePack -LpDir $lpDir -Culture $cultLow -EditionCode $activeEd
            }
        } else {
            $lpAlreadyInstalled = if ($activeEd -eq "SPF2013") {
                Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.wsslpk.$cultLow"
            } elseif ($activeEd -eq "SPS2013") {
                Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.OSMui.$cultLow"
            } else {
                $false
            }
            $manResetSrvLp = $null
            try {
                if ($activeEd -in @("SPF2013", "SPS2013") -and (-not $lpAlreadyInstalled)) {
                    # osrv.<culture>\osrvmui.msi registers OSRVMANIFEST.MAN_<LCID> ({23de4b5f-b724-4b36-9843-7d237f851a5f})
                    # via lodctr.exe without unlodctr.exe; reset Perflib V2 provider first so Windows Build >= 26100 does not fail with 1603.
                    $prefLpInst = if ($activeEd -eq "SPS2013" -and (Get-Command Resolve-SPEditionInstallLocation -ErrorAction SilentlyContinue)) {
                        Resolve-SPEditionInstallLocation -EditionCode "SPS2013" -StateDir $StateDir
                    } else { "" }
                    $manResetSrvLp = Reset-SP2013OsrvPerfmonProvider -PreferredInstallLocation $prefLpInst
                }
                $lpSetupArgs = if ($activeEd -eq "SPSSE") { "/config `"$LPConfig`" /IAcceptTheLicenseTerms" } else { "/config `"$LPConfig`"" }
                if ($lpAlreadyInstalled) {
                    Write-InstallLog "Language Pack ($activeEd - $cultLow) core MSI is already registered - verifying SP1 Mark 2 patches..." "Info"
                } elseif ($cultLow -eq $baseCultSingle) {
                    Invoke-Installer $lpSetup $lpSetupArgs "LP-$cultLow" $lpStepTitle -Optional
                } else {
                    Invoke-Installer $lpSetup $lpSetupArgs "LP-$cultLow" $lpStepTitle
                }
                if ($activeEd -in @("SPF2013", "SPS2013")) {
                    $lpUpdatesDirSrv = Join-Path $lpDir "updates"
                    Ensure-SP2013SlipstreamUpdatesApplied -UpdatesDir $lpUpdatesDirSrv -Culture $cultLow -EditionCode $activeEd -StepTag "LP-SP1-$cultLow"
                }
            } finally {
                if ($manResetSrvLp) {
                    Restore-SP2013OsrvPerfmonProvider -ManifestPath $manResetSrvLp
                }
                Reset-SPIdleMsiServerIfNeeded -Reason "Invoke-InstallSingleLangPack-$cultLow"
            }
        }
        Stop-Process -Name "psconfigui", "PSConfig" -Force -ErrorAction SilentlyContinue
    } else {
        Write-InstallLog "Extracted Language Pack not found in $lpDir - skipping." "Warning"
    }
    return $true
}

function Invoke-InstallLangPack {
    Write-InstallLog "Installing SharePoint Language Packs..." "Info"
    $activeEdAllLp = Get-ActiveSpEdition
    $supLpMapAll = if (Get-Command Get-SPEditionSupportedCultures -ErrorAction SilentlyContinue) {
        (Get-SPEditionSupportedCultures -EditionCode $activeEdAllLp).SupportedCultureMap
    } else { $null }
    $savedLangLp = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $baseLangFile = Join-Path $StateDir "base_sp_language.txt"
    $baseCult = if ($savedLangLp -and -not [string]::IsNullOrWhiteSpace([string]$savedLangLp.BaseSpLanguage)) {
        ([string]$savedLangLp.BaseSpLanguage).Trim().ToLower()
    } elseif (Test-Path $baseLangFile) {
        (Get-Content $baseLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToLower()
    } elseif ($script:BaseSpLanguage) {
        $script:BaseSpLanguage.ToLower()
    } else { "en-us" }
    if ([string]::IsNullOrWhiteSpace($baseCult)) { $baseCult = "en-us" }
    $spLangsFile = Join-Path $StateDir "selected_sp_languages.txt"
    $selSpLangSet = @{}
    if ($savedLangLp -and $savedLangLp.PSObject.Properties['SelectedSpLanguages'] -and $null -ne $savedLangLp.SelectedSpLanguages) {
        foreach ($rawLangItem in @($savedLangLp.SelectedSpLanguages)) {
            $v = ([string]$rawLangItem).Trim().ToLower()
            if ($v -and $v -ne $baseCult) {
                if (-not $supLpMapAll -or $supLpMapAll.Count -eq 0 -or $supLpMapAll.ContainsKey($v)) {
                    $selSpLangSet[$v] = $true
                }
            }
        }
    } elseif (Test-Path $spLangsFile) {
        Get-Content $spLangsFile -ErrorAction SilentlyContinue | ForEach-Object {
            $v = $_.Trim().ToLower()
            if ($v -and $v -ne $baseCult) {
                if (-not $supLpMapAll -or $supLpMapAll.Count -eq 0 -or $supLpMapAll.ContainsKey($v)) {
                    $selSpLangSet[$v] = $true
                }
            }
        }
    }
    if ($selSpLangSet.Count -gt 0) {
        foreach ($c in ($selSpLangSet.Keys | Sort-Object)) {
            $null = Invoke-InstallSingleLangPack -Culture $c
        }
    } else {
        Write-InstallLog "No additional Language Packs selected for installation (base language: $baseCult)." "Info"
    }
    return $true
}

function Invoke-InstallKB2880555 {
    Write-InstallLog "KB2880555 package is integrated with Language Pack SP1 Mark 2 (updates folder)." "Success"
    return $true
}

function Invoke-InstallSingleProofingMsp {
    param([Parameter(Mandatory = $true)][string]$Culture)
    $cultLow = $Culture.Trim().ToLower()
    $mspFile = Resolve-InstallPath "InstallersUnpacked\KB2920730_cabs\svrproof-$cultLow.msp" "SharePoint_installation\UNPACKED\KB2920730_cabs\svrproof-$cultLow.msp"
    $PatchDir = Split-Path -Parent $mspFile
    if (Test-Path $mspFile) {
        $baseName = "svrproof-$cultLow"
        Invoke-Installer "$env:windir\System32\msiexec.exe" ('/p "{0}" /passive /norestart' -f $mspFile) "PRF-$cultLow" "Proofing patch $baseName.msp (KB2920730)" -Optional
        Reset-SPIdleMsiServerIfNeeded -Reason "Proofing-$cultLow"
    } else {
        Write-InstallLog "File svrproof-$cultLow.msp not found in $PatchDir - skipping." "Info"
    }
    return $true
}

function Invoke-InstallKB2920730 {
    Write-InstallLog "Installing Proofing Tools updates (KB2920730)..." "Info"
    $edForPrf = Get-ActiveSpEdition
    $savedLangPrf = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $baseLangFile = Join-Path $StateDir "base_sp_language.txt"
    $baseCult = if ($savedLangPrf -and -not [string]::IsNullOrWhiteSpace([string]$savedLangPrf.BaseSpLanguage)) {
        ([string]$savedLangPrf.BaseSpLanguage).Trim().ToLower()
    } elseif (Test-Path $baseLangFile) {
        (Get-Content $baseLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToLower()
    } elseif ($script:BaseSpLanguage) {
        $script:BaseSpLanguage.ToLower()
    } else { "en-us" }
    if ([string]::IsNullOrWhiteSpace($baseCult)) { $baseCult = "en-us" }
    $spLangsFile = Join-Path $StateDir "selected_sp_languages.txt"
    $extraLangs = @()
    if ($savedLangPrf -and $savedLangPrf.PSObject.Properties['SelectedSpLanguages'] -and $null -ne $savedLangPrf.SelectedSpLanguages) {
        foreach ($rawPrfLang in @($savedLangPrf.SelectedSpLanguages)) {
            $v = ([string]$rawPrfLang).Trim().ToLower()
            if ($v -and ($extraLangs -notcontains $v)) { $extraLangs += $v }
        }
    } elseif (Test-Path $spLangsFile) {
        Get-Content $spLangsFile -ErrorAction SilentlyContinue | ForEach-Object {
            $v = $_.Trim().ToLower()
            if ($v -and ($extraLangs -notcontains $v)) { $extraLangs += $v }
        }
    }
    $selSpLangs = if (Get-Command Get-SPRequiredProofingCultures -ErrorAction SilentlyContinue) {
        @(Get-SPRequiredProofingCultures -BaseLanguage $baseCult -SelectedLanguages $extraLangs -EditionCode $edForPrf)
    } else {
        @($baseCult, "en-us", "de-de", "es-es", "fr-fr", "ru-ru", "ar-sa") + $extraLangs | Select-Object -Unique
    }
    foreach ($c in $selSpLangs) {
        $null = Invoke-InstallSingleProofingMsp -Culture $c
    }
    return $true
}

function Invoke-InstallSP1 {
    Write-InstallLog "SharePoint Foundation 2013 SP1 Mark 2 includes integrated SP1 (build 15.0.4571.1502)." "Success"
    return $true
}

function Ensure-SP2013DocumentConversionsAppServerAck {
    try {
        foreach ($dcSub in @("LauncherSettings", "LoadBalancerSettings")) {
            $dcRegPath = "HKLM:\SOFTWARE\Microsoft\Office Server\15.0\$dcSub"
            if (Test-Path -LiteralPath $dcRegPath) {
                $curAck = (Get-ItemProperty -LiteralPath $dcRegPath -Name "AcknowledgedRunningOnAppServer" -ErrorAction SilentlyContinue).AcknowledgedRunningOnAppServer
                if ($curAck -ne 1) {
                    New-ItemProperty -LiteralPath $dcRegPath -Name "AcknowledgedRunningOnAppServer" -Value 1 -PropertyType DWord -Force -ErrorAction SilentlyContinue | Out-Null
                    Write-InstallLog "Configured Office Server 15.0 $dcSub AcknowledgedRunningOnAppServer=1 (KB5002381 compatibility)." "Info"
                }
            }
        }
    } catch { $null = $_ }
}

function Get-SP2013InstalledLipCultures {
    $lipHexMap = [ordered]@{
        "az-latn-az" = "042C"
        "bs-latn-ba" = "141A"
        "cy-gb"      = "0452"
        "ga-ie"      = "083C"
        "mk-mk"      = "042F"
        "prs-af"     = "048C"
    }
    $found = New-Object 'System.Collections.Generic.List[string]'
    foreach ($cult in $lipHexMap.Keys) {
        $hex = $lipHexMap[$cult]
        if ((Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.wsslpk.$cult") -or
            (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\Office15.osmui.$cult") -or
            (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1119-$hex-1000-0000000FF1CE}") -or
            (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1112-$hex-1000-0000000FF1CE}") -or
            (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1015-$hex-1000-0000000FF1CE}") -or
            (Test-Path -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{90150000-1080-$hex-1000-0000000FF1CE}")) {
            $found.Add($cult)
        }
    }
    return @($found)
}

function Test-SP2013NonLipSp1BaselineComplete {
    param([string]$EditionCode = "SPF2013")
    $minSp1Mark2 = [version]"15.0.4571.1500"
    $lipHexSet = @{
        "042C" = $true # az-Latn-AZ
        "141A" = $true # bs-Latn-BA
        "0452" = $true # cy-GB
        "083C" = $true # ga-IE
        "042F" = $true # mk-MK
        "048C" = $true # prs-AF
    }
    $uninstRoot = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
    $coreGuids = @(
        "{90150000-107F-0000-1000-0000000FF1CE}", # Office Server 15 Shared (CORESERVER)
        "{90150000-1014-0000-1000-0000000FF1CE}"  # SharePoint Foundation 2013 Core (WSS / STS)
    )
    if ($EditionCode -eq "SPS2013") {
        $coreGuids += "{90150000-110D-0000-1000-0000000FF1CE}" # SharePoint Server 2013 Core (OSERVER)
    }
    foreach ($cg in $coreGuids) {
        $kp = Join-Path $uninstRoot $cg
        if (Test-Path -LiteralPath $kp) {
            $dv = [string](Get-ItemProperty -LiteralPath $kp -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
            $pv = try { [version]$dv } catch { $null }
            if (-not $pv -or $pv -lt $minSp1Mark2) {
                Write-InstallLog "SP2013 core product $cg has DisplayVersion='$dv' (< 15.0.4571.1500)." "Warning"
                return $false
            }
        }
    }
    foreach ($sub in @(Get-ChildItem -LiteralPath $uninstRoot -ErrorAction SilentlyContinue)) {
        $kn = $sub.PSChildName
        if ($kn -match '^\{90150000-(1015|1080|110F|104B)-([0-9A-Fa-f]{4})-1000-0000000FF1CE\}$') {
            $hex = $matches[2].ToUpper()
            if ($lipHexSet.ContainsKey($hex)) { continue }
            $dv = [string](Get-ItemProperty -LiteralPath $sub.PSPath -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
            $pv = try { [version]$dv } catch { $null }
            if (-not $pv -or $pv -lt $minSp1Mark2) {
                Write-InstallLog "SP2013 non-LIP MUI product $kn has DisplayVersion='$dv' (< 15.0.4571.1500)." "Warning"
                return $false
            }
        }
    }
    return $true
}

function ConvertTo-MsiPackedGuid {
    param([string]$GuidString)
    if ([string]::IsNullOrWhiteSpace($GuidString)) { return $null }
    $hex = ($GuidString.Trim() -replace '[\{\}\-\s]', '').ToUpper()
    if ($hex.Length -ne 32) { return $null }
    $idxMap = @(7,6,5,4,3,2,1,0, 11,10,9,8, 15,14,13,12, 17,16, 19,18, 21,20, 23,22, 25,24, 27,26, 29,28, 31,30)
    $chars = New-Object char[] 32
    for ($i = 0; $i -lt 32; $i++) { $chars[$i] = $hex[$idxMap[$i]] }
    return (New-Object string (,$chars))
}

function Get-InstalledSharePointMsiProductCount {
    $count = 0
    $uninstRoot = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"
    foreach ($sub in @(Get-ChildItem -LiteralPath $uninstRoot -ErrorAction SilentlyContinue)) {
        if ($sub.PSChildName -match '^\{901[56]0000-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-1000-0000000FF1CE\}$') {
            $count++
        }
    }
    return $count
}

function Test-SPMsiTargetVersionMatch {
    param(
        [version]$InstalledVersion,
        [System.Xml.XmlElement]$TargetVersionNode
    )
    if (-not $TargetVersionNode -or -not $InstalledVersion) { return $true }
    $validateAttr = [string]$TargetVersionNode.GetAttribute("Validate")
    if ($validateAttr -ieq "false") { return $true }
    $tvRaw = ([string]$TargetVersionNode.InnerText).Trim()
    $tvVer = try { [version]$tvRaw } catch { $null }
    if (-not $tvVer) { return $true }

    $compType = [string]$TargetVersionNode.GetAttribute("ComparisonType")
    $compFilter = [string]$TargetVersionNode.GetAttribute("ComparisonFilter")
    $lhs = if ($compFilter -ieq "MajorMinorUpdate") {
        [version]("{0}.{1}.{2}" -f $InstalledVersion.Major, $InstalledVersion.Minor, [math]::Max(0, $InstalledVersion.Build))
    } elseif ($compFilter -ieq "MajorMinor") {
        [version]("{0}.{1}" -f $InstalledVersion.Major, $InstalledVersion.Minor)
    } else {
        $InstalledVersion
    }
    $rhs = if ($compFilter -ieq "MajorMinorUpdate") {
        [version]("{0}.{1}.{2}" -f $tvVer.Major, $tvVer.Minor, [math]::Max(0, $tvVer.Build))
    } elseif ($compFilter -ieq "MajorMinor") {
        [version]("{0}.{1}" -f $tvVer.Major, $tvVer.Minor)
    } else {
        $tvVer
    }

    switch ($compType.ToLower()) {
        "lessthan"           { return ($lhs -lt $rhs) }
        "lower"              { return ($lhs -lt $rhs) }
        "lessthanorequal"    { return ($lhs -le $rhs) }
        "lowerequal"         { return ($lhs -le $rhs) }
        "greaterthan"        { return ($lhs -gt $rhs) }
        "higher"             { return ($lhs -gt $rhs) }
        "greaterthanorequal" { return ($lhs -ge $rhs) }
        "higherequal"        { return ($lhs -ge $rhs) }
        default              { return ($lhs -eq $rhs) }
    }
}

function Test-SPMspPackageIntegrity {
    param(
        [Parameter(Mandatory = $true)][string]$MspPath,
        [long]$ExpectedBytes = 0L
    )
    if (-not (Test-Path -LiteralPath $MspPath -PathType Leaf)) {
        return [pscustomobject]@{ IsValid = $false; Reason = "FileNotFound"; ActualBytes = 0L; MsiRc = 2 }
    }
    $fi = try { Get-Item -LiteralPath $MspPath -ErrorAction Stop } catch { $null }
    if (-not $fi -or $fi.Length -lt 512) {
        $len = if ($fi) { [long]$fi.Length } else { 0L }
        return [pscustomobject]@{ IsValid = $false; Reason = "TooSmall($len)"; ActualBytes = $len; MsiRc = 1636 }
    }
    if ($ExpectedBytes -gt 0L -and $fi.Length -ne $ExpectedBytes) {
        return [pscustomobject]@{ IsValid = $false; Reason = "SizeMismatch(actual=$($fi.Length),expected=$ExpectedBytes)"; ActualBytes = [long]$fi.Length; MsiRc = 1636 }
    }
    try {
        $hdr = New-Object byte[] 8
        $fs = [System.IO.File]::Open($MspPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
        try {
            $got = $fs.Read($hdr, 0, 8)
        } finally {
            $fs.Dispose()
        }
        if ($got -lt 8 -or $hdr[0] -ne 0xD0 -or $hdr[1] -ne 0xCF -or $hdr[2] -ne 0x11 -or $hdr[3] -ne 0xE0 -or $hdr[4] -ne 0xA1 -or $hdr[5] -ne 0xB1 -or $hdr[6] -ne 0x1A -or $hdr[7] -ne 0xE1) {
            return [pscustomobject]@{ IsValid = $false; Reason = "InvalidOleHeader"; ActualBytes = [long]$fi.Length; MsiRc = 1636 }
        }
    } catch {
        return [pscustomobject]@{ IsValid = $false; Reason = "OpenReadFailed($($_.Exception.Message))"; ActualBytes = [long]$fi.Length; MsiRc = 1635 }
    }
    try {
        if (-not ("SPMspIntegrityCheck" -as [type])) {
            Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class SPMspIntegrityCheck {
    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    public static extern uint MsiOpenDatabaseW(string szDatabasePath, IntPtr szPersist, out uint phDatabase);
    [DllImport("msi.dll")]
    public static extern uint MsiCloseHandle(uint hAny);
}
"@ -ErrorAction Stop
        }
        [uint32]$hDb = 0
        $rc = [SPMspIntegrityCheck]::MsiOpenDatabaseW($MspPath, [IntPtr]32, [ref]$hDb)
        if ($hDb -ne 0) { $null = [SPMspIntegrityCheck]::MsiCloseHandle($hDb) }
        if ($rc -ne 0) {
            return [pscustomobject]@{ IsValid = $false; Reason = "MsiOpenDatabaseFailed(rc=$rc)"; ActualBytes = [long]$fi.Length; MsiRc = [int]$rc }
        }
    } catch { $null = $_ }
    return [pscustomobject]@{ IsValid = $true; Reason = "OK"; ActualBytes = [long]$fi.Length; MsiRc = 0 }
}

function Install-SPOpatchCuGranularMsps {
    param(
        [Parameter(Mandatory = $true)][string]$CuExePath,
        [Parameter(Mandatory = $true)][string]$StepNum,
        [Parameter(Mandatory = $true)][string]$Name,
        [switch]$Optional,
        [double]$ProgressMinPct = 0.0,
        [double]$ProgressMaxPct = 100.0
    )
    Write-LogStep $StepNum $Name "START"
    Write-InstallLog "[$StepNum] Extracting and evaluating individual MSP updates from '$Name' (isolated per-MSP transactions)..." "Info"

    $progSpan = [math]::Max(1.0, ($ProgressMaxPct - $ProgressMinPct))
    $setCuProg = {
        param([double]$LocalPct, [string]$StatusText)
        if ($script:GUIController) {
            $clampedLocal = [math]::Max(0.0, [math]::Min(100.0, $LocalPct))
            $mappedPct = $ProgressMinPct + ($progSpan * ($clampedLocal / 100.0))
            $script:GUIController.SetSubProgress($mappedPct, $StatusText)
        }
    }

    & $setCuProg 0.5 "[$Name] Preparing CU package..."

    $effectiveExe = $CuExePath
    $stagedFilesToClean = New-Object 'System.Collections.Generic.List[string]'
    $env:SEE_MASK_NOZONECHECKS = "1"
    $isNetCu = Test-IsNetworkPath $CuExePath

    # Prefer a clean machine-wide path (e.g. C:\ProgramData\sp-install\Temp\sp_cu_ext_*) over user-profile 8.3 %TEMP% (SP-INS~1)
    $extractBaseDir = $env:TEMP
    if ($script:LocalWorkRoot -and (Test-Path -LiteralPath $script:LocalWorkRoot)) {
        $candTemp = Join-Path $script:LocalWorkRoot "Temp"
        try {
            if (-not (Test-Path -LiteralPath $candTemp)) {
                New-Item -ItemType Directory -Path $candTemp -Force -ErrorAction Stop | Out-Null
            }
            if ((Get-Command Test-SPDirectoryWritable -ErrorAction SilentlyContinue) -and (Test-SPDirectoryWritable -DirectoryPath $candTemp)) {
                $extractBaseDir = $candTemp
            } elseif (-not (Get-Command Test-SPDirectoryWritable -ErrorAction SilentlyContinue)) {
                $extractBaseDir = $candTemp
            }
        } catch { $null = $_ }
    }
    $extractDir = Join-Path $extractBaseDir ("sp_cu_ext_" + [guid]::NewGuid().ToString("N").Substring(0, 8))

    # Resolve 7-Zip executable for fast targeted extraction (extracts only applicable MSPs instead of all 700+ languages)
    $actual7z = $null
    $cand7zList = @($script:SevenZip)
    if ($script:LocalUnpackedDir) { $cand7zList += (Join-Path $script:LocalUnpackedDir "7zip\7z.exe") }
    if ($UnpackedDir) { $cand7zList += (Join-Path $UnpackedDir "7zip\7z.exe") }
    if (Get-Command Resolve-InstallPath -ErrorAction SilentlyContinue) {
        $cand7zList += (Resolve-InstallPath "InstallersUnpacked\7zip\7z.exe")
    }
    if ($ProjectRoot) { $cand7zList += (Join-Path $ProjectRoot "DL\7zip\7z.exe") }
    $actual7z = $cand7zList | Where-Object { $_ -and (Test-Path -LiteralPath $_ -PathType Leaf) } | Select-Object -First 1

    $run7zWait = {
        param([string]$ArgsStr, [string]$StdOutFile = "", [scriptblock]$OnPoll = $null)
        $psiArgs = @{
            FilePath     = $actual7z
            ArgumentList = $ArgsStr
            WindowStyle  = "Hidden"
            PassThru     = $true
        }
        if (-not [string]::IsNullOrWhiteSpace($StdOutFile)) {
            $psiArgs["RedirectStandardOutput"] = $StdOutFile
        }
        $p7 = Start-Process @psiArgs
        try { $null = $p7.Handle } catch { $null = $_ }
        while (-not $p7.HasExited) {
            if ($OnPoll) { & $OnPoll }
            Wait-SPGuiResponsive -Milliseconds 150
        }
        try { $p7.WaitForExit() } catch { $null = $_ }
        if ($null -eq $p7.ExitCode) { return 0 }
        return [int]$p7.ExitCode
    }

    $extract7zEntries = {
        param([string]$ArchivePath, [string[]]$EntryNames, [string]$DestDir, [scriptblock]$OnPoll = $null)
        if (-not $actual7z -or -not $EntryNames -or $EntryNames.Count -eq 0) { return 1 }
        $lf = Join-Path $DestDir ("_7z_list_" + [guid]::NewGuid().ToString("N").Substring(0, 8) + ".txt")
        try {
            $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
            [System.IO.File]::WriteAllLines($lf, $EntryNames, $utf8NoBom)
            $args7 = 'e -y -aoa -scsUTF-8 -o"{0}" "{1}" "@{2}"' -f $DestDir, $ArchivePath, $lf
            return (& $run7zWait $args7 "" $OnPoll)
        } finally {
            Remove-Item -LiteralPath $lf -Force -ErrorAction SilentlyContinue
        }
    }

    $evalXmlApplicability = {
        param(
            [object[]]$XmlFiles,
            [hashtable]$MspArchiveMap,
            [bool]$RequireMspOnDisk,
            [double]$ProgStart,
            [double]$ProgEnd
        )
        $resPending = New-Object 'System.Collections.Generic.List[object]'
        $resAlready = 0
        $resSkipped = 0
        $resMissing = 0
        $xmlTotal = [math]::Max(1, $XmlFiles.Count)
        $xmlIdx = 0
        foreach ($xf in $XmlFiles) {
            $xmlIdx++
            $evalLocalPct = $ProgStart + (($ProgEnd - $ProgStart) * ($xmlIdx / [double]$xmlTotal))
            if (($xmlIdx % 25) -eq 0 -or $xmlIdx -eq $xmlTotal) {
                & $setCuProg $evalLocalPct "[$Name] Checking MSP applicability ($xmlIdx/$xmlTotal): $($xf.BaseName).msp..."
            }
            $mspPath = [System.IO.Path]::ChangeExtension($xf.FullName, ".msp")
            $mspLeaf = [System.IO.Path]::GetFileName($mspPath)
            $mspKey = $mspLeaf.ToLowerInvariant()
            $arcInfo = if ($MspArchiveMap -and $MspArchiveMap.ContainsKey($mspKey)) { $MspArchiveMap[$mspKey] } else { $null }
            if ($RequireMspOnDisk) {
                if (-not (Test-Path -LiteralPath $mspPath -PathType Leaf)) { continue }
            } elseif (-not $arcInfo) {
                continue
            }
            $xmlDoc = try { [xml](Get-Content -LiteralPath $xf.FullName -Raw -Encoding UTF8 -ErrorAction Stop) } catch { $null }
            if (-not $xmlDoc -or -not $xmlDoc.DocumentElement) { continue }
            $patchGuid = [string]$xmlDoc.DocumentElement.GetAttribute("PatchGUID")
            if ([string]::IsNullOrWhiteSpace($patchGuid)) { continue }
            $pkPatch = ConvertTo-MsiPackedGuid -GuidString $patchGuid
            if (-not $pkPatch) { continue }

            $tpNodes = @($xmlDoc.MsiPatch.TargetProduct)
            if ($tpNodes.Count -eq 0) { continue }

            $anyTargetInstalled = $false
            $anyApplicableUnapplied = $false
            $anyAlreadyApplied = $false
            $applicableTargets = @{}

            foreach ($tp in $tpNodes) {
                if (-not $tp) { continue }
                $tpc = if ($tp.TargetProductCode -is [System.Xml.XmlElement]) { [string]$tp.TargetProductCode.InnerText } else { [string]$tp.TargetProductCode }
                $tpc = $tpc.Trim()
                if ([string]::IsNullOrWhiteSpace($tpc)) { continue }
                $uninstKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\$tpc"
                if (-not (Test-Path -LiteralPath $uninstKey)) { continue }
                $anyTargetInstalled = $true

                $pkProd = ConvertTo-MsiPackedGuid -GuidString $tpc
                if ($pkProd) {
                    $patchStateKey = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Products\$pkProd\Patches\$pkPatch"
                    if ((Test-Path -LiteralPath $patchStateKey) -and (Get-ItemProperty -LiteralPath $patchStateKey -ErrorAction SilentlyContinue).State -eq 1) {
                        $anyAlreadyApplied = $true
                        continue
                    }
                }

                $instVerStr = [string](Get-ItemProperty -LiteralPath $uninstKey -Name "DisplayVersion" -ErrorAction SilentlyContinue).DisplayVersion
                $instVer = try { [version]$instVerStr.Trim() } catch { $null }
                $tvNode = if ($tp.TargetVersion -is [System.Xml.XmlElement]) { $tp.TargetVersion } else { $null }
                if (Test-SPMsiTargetVersionMatch -InstalledVersion $instVer -TargetVersionNode $tvNode) {
                    $anyApplicableUnapplied = $true
                    $applicableTargets[$tpc.ToUpper()] = $true
                }
            }

            if (-not $anyTargetInstalled) { continue }
            if ($anyApplicableUnapplied) {
                $expLen = if ($arcInfo -and $arcInfo.Size -gt 0L) { [long]$arcInfo.Size } else { 0L }
                $mspLen = if ($RequireMspOnDisk) {
                    try { [long](Get-Item -LiteralPath $mspPath -ErrorAction SilentlyContinue).Length } catch { 65536L }
                } elseif ($expLen -gt 0L) {
                    $expLen
                } else {
                    65536L
                }
                $resPending.Add([pscustomobject]@{
                    BaseName      = $xf.BaseName
                    MspName       = $mspLeaf
                    MspPath       = $mspPath
                    TargetCount   = [math]::Max(1, $applicableTargets.Count)
                    SizeBytes     = [math]::Max(65536L, $mspLen)
                    ExpectedBytes = $expLen
                    SourceArchive = if ($arcInfo) { [string]$arcInfo.Archive } else { "" }
                    ArchiveEntry  = if ($arcInfo) { [string]$arcInfo.Entry } else { $mspLeaf }
                })
            } elseif ($anyAlreadyApplied) {
                $resAlready++
            } else {
                $resSkipped++
                Write-InstallLog "[$StepNum] Skipping $($xf.BaseName).msp (installed LIP/product baseline has no matching TargetVersion in CU)." "Info"
            }
        }
        return [pscustomobject]@{
            Pending      = $resPending
            AlreadyCount = $resAlready
            SkippedCount = $resSkipped
            MissingCount = $resMissing
        }
    }

    $sortXmlFiles = {
        param([string]$DirPath)
        return @(Get-ChildItem -LiteralPath $DirPath -Filter "*.xml" -File -ErrorAction SilentlyContinue | Sort-Object @{
            Expression = {
                $bn = $_.BaseName
                if ($bn -match '^(?i)(sts|oserver|uber)-x-none$') { 1 }
                elseif ($bn -match '^(?i)wss-x-none$') { 2 }
                elseif ($bn -match '^(?i)coreserver-x-none$') { 3 }
                elseif ($bn -match '(?i)-x-none$') { 4 }
                else { 5 }
            }
        }, Name)
    }

    try {
        New-Item -ItemType Directory -Path $extractDir -Force | Out-Null

        # Discover source archive volumes (.exe + companion CABs like ubersrv_1.cab, ubersrv_2.cab)
        $srcArchives = New-Object 'System.Collections.Generic.List[string]'
        $srcArchives.Add($CuExePath)
        try {
            $cuItemSrc = Get-Item -LiteralPath $CuExePath -ErrorAction SilentlyContinue
            if ($cuItemSrc -and $cuItemSrc.BaseName -match '^(?i)(ubersrv|ubersts|uber|sts|wssloc)') {
                $cabPrefSrc = $matches[1]
                $cuSrcParent = Split-Path -Parent $CuExePath
                foreach ($cFile in @(Get-ChildItem -LiteralPath $cuSrcParent -Filter "${cabPrefSrc}*.cab" -File -ErrorAction SilentlyContinue | Sort-Object Name)) {
                    $srcArchives.Add($cFile.FullName)
                }
            }
        } catch { $null = $_ }

        $pendingMsps = $null
        $alreadyCount = 0
        $skippedBaselineCount = 0
        $usedFast7z = $false
        $mspArchiveMap = @{}

        # Fast two-pass targeted 7-Zip extraction:
        #   Pass 1: Extract only *.xml metadata (~0.5s) and index archive MSP table (~1.5s)
        #   Pass 2: Evaluate applicability against registry, then extract ONLY the needed pending MSPs (~10-25s vs 32m!)
        if ($actual7z) {
            try {
                & $setCuProg 2.0 "[$Name] Reading CU patch metadata (7-Zip fast scan)..."
                $t7zStart = [datetime]::Now
                $rcXml7 = & $run7zWait ('e -y -aoa -o"{0}" "{1}" "*.xml"' -f $extractDir, $CuExePath) "" $null
                $xmlFiles7 = & $sortXmlFiles $extractDir
                if ($xmlFiles7.Count -eq 0 -and $srcArchives.Count -gt 1) {
                    for ($ai = 1; $ai -lt $srcArchives.Count; $ai++) {
                        $null = & $run7zWait ('e -y -aoa -o"{0}" "{1}" "*.xml"' -f $extractDir, $srcArchives[$ai]) "" $null
                    }
                    $xmlFiles7 = & $sortXmlFiles $extractDir
                }

                if ($xmlFiles7.Count -gt 0 -and $rcXml7 -in @(0, 1)) {
                    & $setCuProg 5.0 "[$Name] Indexing CU archive volumes ($($srcArchives.Count))..."
                    foreach ($arc in $srcArchives) {
                        $idxOutFile = Join-Path $extractDir ("_7z_idx_" + [guid]::NewGuid().ToString("N").Substring(0, 8) + ".txt")
                        try {
                            $rcIdx = & $run7zWait ('l -slt "{0}"' -f $arc) $idxOutFile $null
                            if ($rcIdx -in @(0, 1) -and (Test-Path -LiteralPath $idxOutFile)) {
                                $curEntry = ""
                                $curSize = 0L
                                foreach ($ln in [System.IO.File]::ReadLines($idxOutFile)) {
                                    if ($ln.StartsWith("Path = ")) {
                                        if ($curEntry -and $curEntry -imatch '\.msp$') {
                                            $lfName = [System.IO.Path]::GetFileName($curEntry)
                                            $lfKey = $lfName.ToLowerInvariant()
                                            if (-not $mspArchiveMap.ContainsKey($lfKey)) {
                                                $mspArchiveMap[$lfKey] = @{ Archive = $arc; Entry = $curEntry; Size = $curSize; Leaf = $lfName }
                                            }
                                        }
                                        $curEntry = $ln.Substring(7).Trim()
                                        $curSize = 0L
                                    } elseif ($ln.StartsWith("Size = ")) {
                                        $szRaw = $ln.Substring(7).Trim()
                                        if ($szRaw -match '^\d+$') { $curSize = [long]$szRaw }
                                    }
                                }
                                if ($curEntry -and $curEntry -imatch '\.msp$') {
                                    $lfName = [System.IO.Path]::GetFileName($curEntry)
                                    $lfKey = $lfName.ToLowerInvariant()
                                    if (-not $mspArchiveMap.ContainsKey($lfKey)) {
                                        $mspArchiveMap[$lfKey] = @{ Archive = $arc; Entry = $curEntry; Size = $curSize; Leaf = $lfName }
                                    }
                                }
                            }
                        } finally {
                            Remove-Item -LiteralPath $idxOutFile -Force -ErrorAction SilentlyContinue
                        }
                    }

                    if ($mspArchiveMap.Count -gt 0) {
                        $evalRes7 = & $evalXmlApplicability $xmlFiles7 $mspArchiveMap $false 6.0 11.0
                        $pendingMsps = $evalRes7.Pending
                        $alreadyCount = $evalRes7.AlreadyCount
                        $skippedBaselineCount = $evalRes7.SkippedCount

                        if ($pendingMsps.Count -eq 0) {
                            $elQuick = [math]::Round(([datetime]::Now - $t7zStart).TotalSeconds, 1)
                            Write-InstallLog "[$StepNum] All applicable MSP patches in '$Name' are already installed ($alreadyCount applied, $skippedBaselineCount non-applicable LIP baselines skipped; verified in ${elQuick}s)." "Success"
                            & $setCuProg 100.0 "Completed: $Name"
                            Write-LogStep $StepNum $Name "END"
                            return
                        }

                        $needBytes7 = 0L
                        $byArchive = @{}
                        foreach ($pm in $pendingMsps) {
                            $needBytes7 += [long]$pm.SizeBytes
                            if (-not $byArchive.ContainsKey($pm.SourceArchive)) {
                                $byArchive[$pm.SourceArchive] = New-Object 'System.Collections.Generic.List[string]'
                            }
                            $byArchive[$pm.SourceArchive].Add($pm.ArchiveEntry)
                        }
                        $needMb7 = [math]::Round($needBytes7 / 1MB, 1)
                        Write-InstallLog "[$StepNum] Targeted 7-Zip extraction: unpacking $($pendingMsps.Count) applicable MSP patch(es) ($needMb7 MB) from $($byArchive.Count) archive volume(s) (skipping $($mspArchiveMap.Count - $pendingMsps.Count) non-applicable/already-applied MSPs)..." "Info"

                        $extExpected7 = [math]::Max(1.0, [double]$needBytes7)
                        $sw7zPoll = [System.Diagnostics.Stopwatch]::StartNew()
                        $t7zBeat = [datetime]::Now
                        $poll7z = {
                            if ($sw7zPoll.ElapsedMilliseconds -ge 300) {
                                $sw7zPoll.Restart()
                                $eb = 0L; $ef = 0
                                try {
                                    foreach ($fp in [System.IO.Directory]::EnumerateFiles($extractDir, "*.msp")) {
                                        $ef++
                                        try { $eb += ([System.IO.FileInfo]$fp).Length } catch { $null = $_ }
                                    }
                                } catch { $null = $_ }
                                $frac7 = [math]::Min(0.98, ([double]$eb / $extExpected7))
                                $curPct7 = 11.0 + (21.0 * $frac7)
                                $ebMb = [int][math]::Round($eb / 1MB, 0)
                                $elSec7 = ([datetime]::Now - $t7zStart).TotalSeconds
                                & $setCuProg $curPct7 "[$Name] Extracting applicable MSPs: $ef/$($pendingMsps.Count) ($ebMb / $([int][math]::Round($needMb7,0)) MB, $([int]$elSec7)s)..."
                                if (([datetime]::Now - $t7zBeat).TotalSeconds -ge 10 -and $ef -gt 0) {
                                    $t7zBeat = [datetime]::Now
                                    Write-InstallLog "[$StepNum] Targeted unpack '$Name': $ef/$($pendingMsps.Count) MSPs ($ebMb MB, $([int]$elSec7)s)..." "Info"
                                }
                            }
                        }

                        $allExtOk = $true
                        foreach ($arcPath in $byArchive.Keys) {
                            $entries = @($byArchive[$arcPath].ToArray())
                            $rcEx7 = & $extract7zEntries $arcPath $entries $extractDir $poll7z
                            if ($rcEx7 -notin @(0, 1)) {
                                Write-InstallLog "[$StepNum] 7-Zip extraction from '$([System.IO.Path]::GetFileName($arcPath))' exited with $rcEx7; will check integrity / fallback." "Warning"
                                $allExtOk = $false
                            }
                        }

                        # Verify integrity (size + OLE header + MsiOpenDatabaseW) of every extracted MSP
                        & $setCuProg 32.0 "[$Name] Verifying integrity of $($pendingMsps.Count) extracted MSP patch(es)..."
                        $badItems = New-Object 'System.Collections.Generic.List[object]'
                        foreach ($pm in $pendingMsps) {
                            $chk = Test-SPMspPackageIntegrity -MspPath $pm.MspPath -ExpectedBytes $pm.ExpectedBytes
                            if (-not $chk.IsValid) {
                                $badItems.Add([pscustomobject]@{ Item = $pm; Check = $chk })
                            } else {
                                $pm.SizeBytes = [math]::Max(65536L, $chk.ActualBytes)
                            }
                        }

                        # Self-heal any corrupt/missing MSP by staging its specific source archive locally and re-extracting
                        if ($badItems.Count -gt 0) {
                            Write-InstallLog "[$StepNum] Detected $($badItems.Count) MSP patch(es) failing integrity after direct extraction; re-extracting from local staged volume(s)..." "Warning"
                            $stagedArcCache = @{}
                            $stillBad = 0
                            foreach ($bi in $badItems) {
                                $pmB = $bi.Item
                                $srcArcB = $pmB.SourceArchive
                                $useArcB = $srcArcB
                                if ($isNetCu -and $srcArcB) {
                                    if (-not $stagedArcCache.ContainsKey($srcArcB)) {
                                        $locArc = Copy-NetworkFileToLocalInstallDir -SourcePath $srcArcB -SkipSidecars -ProgressMinPct ($ProgressMinPct + ($progSpan * 0.25)) -ProgressMaxPct ($ProgressMinPct + ($progSpan * 0.31))
                                        if ($locArc -and (Test-Path -LiteralPath $locArc)) {
                                            $stagedArcCache[$srcArcB] = $locArc
                                            if ($locArc -ne $srcArcB) { $stagedFilesToClean.Add($locArc) }
                                        }
                                    }
                                    if ($stagedArcCache.ContainsKey($srcArcB)) { $useArcB = $stagedArcCache[$srcArcB] }
                                }
                                Remove-Item -LiteralPath $pmB.MspPath -Force -ErrorAction SilentlyContinue
                                $null = & $extract7zEntries $useArcB @($pmB.ArchiveEntry) $extractDir $null
                                $chk2 = Test-SPMspPackageIntegrity -MspPath $pmB.MspPath -ExpectedBytes $pmB.ExpectedBytes
                                if (-not $chk2.IsValid) {
                                    Write-InstallLog "[$StepNum] MSP $($pmB.MspName) still failed integrity ($($chk2.Reason)) after local re-extract." "Warning"
                                    $stillBad++
                                } else {
                                    $pmB.SizeBytes = [math]::Max(65536L, $chk2.ActualBytes)
                                    if ($stagedArcCache.ContainsKey($srcArcB)) { $pmB.SourceArchive = $stagedArcCache[$srcArcB] }
                                }
                            }
                            if ($stillBad -eq 0) { $allExtOk = $true } else { $allExtOk = $false }
                        }

                        if ($allExtOk) {
                            $usedFast7z = $true
                            $el7zTot = [math]::Round(([datetime]::Now - $t7zStart).TotalSeconds, 1)
                            Write-InstallLog "[$StepNum] Targeted 7-Zip extraction & MSI integrity verification succeeded in ${el7zTot}s ($($pendingMsps.Count) valid MSP(s))." "Info"
                        }
                    }
                }
            } catch {
                Write-InstallLog "[$StepNum] Fast 7-Zip CU extraction failed ($($_.Exception.Message)); falling back to OPatchInstall /extract..." "Warning"
                $usedFast7z = $false
            }
        }

        # Fallback: standard OPatchInstall /extract when 7-Zip is unavailable or archive format is non-standard
        if (-not $usedFast7z) {
            if (Test-Path -LiteralPath $extractDir) {
                Remove-Item -LiteralPath $extractDir -Recurse -Force -ErrorAction SilentlyContinue
            }
            New-Item -ItemType Directory -Path $extractDir -Force | Out-Null

            if ($isNetCu) {
                $netMaxPct = $ProgressMinPct + ($progSpan * 0.12)
                $localCopy = Copy-NetworkFileToLocalInstallDir -SourcePath $CuExePath -ProgressMinPct $ProgressMinPct -ProgressMaxPct $netMaxPct
                if ($localCopy -and (Test-Path -LiteralPath $localCopy)) {
                    $effectiveExe = $localCopy
                    if ($localCopy -ne $CuExePath) { $stagedFilesToClean.Add($localCopy) }
                }
            }

            $extStartLocalPct = if ($isNetCu) { 12.0 } else { 1.0 }
            $extEndLocalPct = 28.0
            $srcTotalBytes = 0L
            try {
                $exeItem = Get-Item -LiteralPath $effectiveExe -ErrorAction SilentlyContinue
                if ($exeItem) {
                    $srcTotalBytes += [long]$exeItem.Length
                    $exeParent = Split-Path -Parent $effectiveExe
                    if ($exeItem.BaseName -match '^(?i)(ubersrv|ubersts|uber|sts|wssloc)') {
                        $cabPref = $matches[1]
                        foreach ($cFile in @(Get-ChildItem -LiteralPath $exeParent -Filter "$cabPref*.cab" -File -ErrorAction SilentlyContinue)) {
                            $srcTotalBytes += [long]$cFile.Length
                        }
                    }
                }
            } catch { $null = $_ }
            $expectedExtBytes = [math]::Max(52428800.0, ([double]$srcTotalBytes * 1.06))

            & $setCuProg $extStartLocalPct "[$Name] Extracting CU payload..."
            $tExtStart = [datetime]::Now
            $swExtScan = [System.Diagnostics.Stopwatch]::StartNew()
            $tExtLogBeat = [datetime]::Now
            $extProc = Start-Process -FilePath $effectiveExe -ArgumentList ('/extract:"{0}" /quiet' -f $extractDir) -PassThru
            try { $null = $extProc.Handle } catch { $null = $_ }
            while (-not $extProc.HasExited) {
                if ($swExtScan.ElapsedMilliseconds -ge 350) {
                    $swExtScan.Restart()
                    $extBytes = 0L
                    $extFiles = 0
                    try {
                        foreach ($fPath in [System.IO.Directory]::EnumerateFiles($extractDir)) {
                            $extFiles++
                            try { $extBytes += ([System.IO.FileInfo]$fPath).Length } catch { $null = $_ }
                        }
                    } catch { $null = $_ }
                    $elExtSec = ([datetime]::Now - $tExtStart).TotalSeconds
                    $byteFrac = [math]::Min(0.97, ([double]$extBytes / $expectedExtBytes))
                    $timeFloor = 0.12 * (1.0 - [math]::Exp(-$elExtSec / 35.0))
                    $extFrac = [math]::Max($byteFrac, $timeFloor)
                    $curExtLocal = $extStartLocalPct + (($extEndLocalPct - $extStartLocalPct) * $extFrac)
                    $extMb = [int][math]::Round($extBytes / 1MB, 0)
                    $elTagExt = if ($elExtSec -ge 60) { "$([int][math]::Floor($elExtSec / 60))m $([int]$elExtSec % 60)s" } else { "$([int]$elExtSec)s" }
                    & $setCuProg $curExtLocal "[$Name] Unpacking CU: $extMb MB ($extFiles files, $elTagExt)..."
                    if ((([datetime]::Now) - $tExtLogBeat).TotalSeconds -ge 10 -and $extFiles -gt 0) {
                        $tExtLogBeat = [datetime]::Now
                        Write-InstallLog "[$StepNum] Unpacking '$Name': $extMb MB extracted ($extFiles files, $elTagExt)..." "Info"
                    }
                }
                Wait-SPGuiResponsive -Milliseconds 200
            }
            try { $extProc.WaitForExit() } catch { $null = $_ }
            if ($extProc.ExitCode -ne 0) {
                throw "Failed to extract CU package '$Name' (exit code: $($extProc.ExitCode))."
            }
            & $setCuProg $extEndLocalPct "[$Name] Evaluating unpacked MSP patches..."

            $xmlFiles = & $sortXmlFiles $extractDir
            if ($xmlFiles.Count -eq 0) {
                Write-InstallLog "[$StepNum] Package '$Name' does not contain OPatchInstall XML metadata; running direct installer fallback..." "Warning"
                Invoke-Installer $effectiveExe "/passive /norestart PACKAGE.BYPASS.RM.CHECK=1" $StepNum $Name -Optional:$Optional -ProgressMinPct ($ProgressMinPct + ($progSpan * 0.28)) -ProgressMaxPct $ProgressMaxPct
                Write-LogStep $StepNum $Name "END"
                return
            }

            $evalResFb = & $evalXmlApplicability $xmlFiles $mspArchiveMap $true 28.0 33.0
            $pendingMsps = $evalResFb.Pending
            $alreadyCount = $evalResFb.AlreadyCount
            $skippedBaselineCount = $evalResFb.SkippedCount

            if ($pendingMsps.Count -eq 0) {
                Write-InstallLog "[$StepNum] All applicable MSP patches in '$Name' are already installed ($alreadyCount applied, $skippedBaselineCount non-applicable LIP baselines skipped)." "Success"
                & $setCuProg 100.0 "Completed: $Name"
                Write-LogStep $StepNum $Name "END"
                return
            }

            foreach ($pm in $pendingMsps) {
                $chkFb = Test-SPMspPackageIntegrity -MspPath $pm.MspPath -ExpectedBytes $pm.ExpectedBytes
                if (-not $chkFb.IsValid) {
                    Write-InstallLog "[$StepNum] Warning: unpacked MSP $($pm.MspName) failed pre-flight integrity check ($($chkFb.Reason))." "Warning"
                }
            }
        }

        $totalPending = $pendingMsps.Count
        $cumBytesBefore = New-Object 'double[]' ($totalPending + 1)
        $cumBytesBefore[0] = 0.0
        for ($pi = 0; $pi -lt $totalPending; $pi++) {
            $cumBytesBefore[$pi + 1] = $cumBytesBefore[$pi] + [double]$pendingMsps[$pi].SizeBytes
        }
        $totalPendingBytes = [math]::Max(1.0, $cumBytesBefore[$totalPending])
        $totalPendingMb = [math]::Round($totalPendingBytes / 1MB, 1)

        # Bound each multi-package MSI transaction by count (<=15), target products (<=20), AND byte payload (<=512 MB)
        # so msiserver never commits a 1.6+ GB mega-transaction that can destabilize subsequent transactions.
        $batches = New-Object 'System.Collections.Generic.List[object]'
        $curBatch = New-Object 'System.Collections.Generic.List[object]'
        $curBatchTargets = 0
        $curBatchBytes = 0L
        foreach ($pm in $pendingMsps) {
            if ($curBatch.Count -gt 0 -and (($curBatchTargets + $pm.TargetCount) -gt 20 -or $curBatch.Count -ge 15 -or ($curBatchBytes + [long]$pm.SizeBytes) -gt 536870912L)) {
                $batches.Add(@($curBatch.ToArray()))
                $curBatch = New-Object 'System.Collections.Generic.List[object]'
                $curBatchTargets = 0
                $curBatchBytes = 0L
            }
            $curBatch.Add($pm)
            $curBatchTargets += $pm.TargetCount
            $curBatchBytes += [long]$pm.SizeBytes
        }
        if ($curBatch.Count -gt 0) {
            $batches.Add(@($curBatch.ToArray()))
        }

        Write-InstallLog "[$StepNum] Applying $totalPending applicable MSP patch(es) ($totalPendingMb MB) for '$Name' across $($batches.Count) bounded MSI transaction batch(es) ($alreadyCount already applied, $skippedBaselineCount non-applicable LIP baselines skipped)..." "Info"

        $workerScriptPath = Join-Path $extractDir "_sp_msi_tx_worker.ps1"
        $workerCode = @'
param(
    [string]$ListFile,
    [string]$ProgressFile,
    [int]$BaseIndex,
    [int]$TotalCount
)
$ErrorActionPreference = "Stop"
Add-Type -TypeDefinition @"
using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;

public static class SPMsiTxBatch {
    [UnmanagedFunctionPointer(CallingConvention.StdCall, CharSet = CharSet.Unicode)]
    public delegate int InstallUiHandlerW(IntPtr pvContext, uint iMessageType, string szMessage);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    public static extern int MsiSetInternalUI(int dwUILevel, IntPtr phWnd);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    public static extern InstallUiHandlerW MsiSetExternalUIW(InstallUiHandlerW puiHandler, uint dwMessageFilter, IntPtr pvContext);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    public static extern uint MsiBeginTransactionW(string szName, uint dwTransactionAttributes, out uint phTransactionHandle, out IntPtr phChangeOfOwnerEvent);

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    public static extern uint MsiApplyPatchW(string szPatchPackage, IntPtr szInstallPackage, int eInstallType, string szCommandLine);

    [DllImport("msi.dll")]
    public static extern uint MsiEndTransaction(uint dwTransactionState);

    [DllImport("kernel32.dll")]
    public static extern bool CloseHandle(IntPtr hObject);

    private static InstallUiHandlerW _uiDelegate;
    private static string _progFile = "";
    private static int _curIdx = 0;
    private static int _totCnt = 1;
    private static string _curLeaf = "";
    private static bool _inCommit = false;
    private static long _totalTicks = 1;
    private static long _curTicks = 0;
    private static int _dir = 0;
    private static int _phase = 1;
    private static int _maxPct = 0;
    private static DateTime _lastEmit = DateTime.MinValue;
    private static readonly Regex _rxField = new Regex(@"(\d+):\s*(-?\d+)", RegexOptions.Compiled);
    private static readonly object _fileLock = new object();

    public static void AppendProgressLine(string progressFile, string line) {
        if (string.IsNullOrEmpty(progressFile) || string.IsNullOrEmpty(line)) return;
        byte[] data = Encoding.UTF8.GetBytes(line.EndsWith(Environment.NewLine) ? line : (line + Environment.NewLine));
        lock (_fileLock) {
            for (int attempt = 0; attempt < 8; attempt++) {
                try {
                    using (FileStream fs = new FileStream(progressFile, FileMode.Append, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete)) {
                        fs.Write(data, 0, data.Length);
                        fs.Flush();
                    }
                    return;
                } catch (IOException) {
                    System.Threading.Thread.Sleep(25 * (attempt + 1));
                } catch {
                    return;
                }
            }
        }
    }

    public static void InitExternalUi(string progressFile) {
        _progFile = progressFile;
        _uiDelegate = new InstallUiHandlerW(OnMsiProgress);
        MsiSetInternalUI(2, IntPtr.Zero);
        MsiSetExternalUIW(_uiDelegate, 0x0400u, IntPtr.Zero);
    }

    public static void ReleaseExternalUi() {
        try { MsiSetExternalUIW(null, 0u, IntPtr.Zero); } catch { }
    }

    public static void SetPatchContext(int gIdx, int totalCount, string leaf) {
        _inCommit = false;
        _curIdx = gIdx;
        _totCnt = totalCount;
        _curLeaf = leaf ?? "";
        _totalTicks = 1;
        _curTicks = 0;
        _dir = 0;
        _phase = 1;
        _maxPct = 0;
        _lastEmit = DateTime.MinValue;
    }

    public static void SetCommitContext() {
        _inCommit = true;
        _totalTicks = 1;
        _curTicks = 0;
        _dir = 0;
        _phase = 0;
        _maxPct = 0;
        _lastEmit = DateTime.MinValue;
    }

    private static int OnMsiProgress(IntPtr pvContext, uint iMessageType, string szMessage) {
        try {
            if ((iMessageType & 0xFF000000u) != 0x0A000000u || string.IsNullOrEmpty(szMessage)) {
                return 0;
            }
            MatchCollection mc = _rxField.Matches(szMessage);
            if (mc.Count == 0) return 0;
            int subType = -1;
            long f2 = 0, f3 = 0, f4 = 0;
            foreach (Match m in mc) {
                int k = int.Parse(m.Groups[1].Value);
                long v = long.Parse(m.Groups[2].Value);
                if (k == 1) subType = (int)v;
                else if (k == 2) f2 = v;
                else if (k == 3) f3 = v;
                else if (k == 4) f4 = v;
            }
            if (subType == 0) {
                _totalTicks = Math.Max(1L, f2);
                _dir = (int)f3;
                _phase = (int)f4;
                _curTicks = (_dir == 0) ? 0L : _totalTicks;
            } else if (subType == 3) {
                if (f2 > 0) _totalTicks = Math.Max(1L, _totalTicks + f2);
            } else if (subType == 2) {
                _curTicks = (_dir == 0) ? (_curTicks + Math.Max(0L, f2)) : Math.Max(0L, _curTicks - Math.Max(0L, f2));
                double ratio = Math.Min(1.0, Math.Max(0.0, (double)_curTicks / (double)_totalTicks));
                int pct;
                if (_inCommit) {
                    pct = (int)Math.Round(ratio * 98.0);
                } else if (_phase == 1) {
                    pct = (int)Math.Round(ratio * 28.0);
                } else {
                    pct = 28 + (int)Math.Round(ratio * 69.0);
                }
                if (pct > _maxPct) _maxPct = Math.Min(98, pct);
                DateTime now = DateTime.UtcNow;
                if ((now - _lastEmit).TotalMilliseconds >= 750 && !string.IsNullOrEmpty(_progFile)) {
                    _lastEmit = now;
                    string line = _inCommit
                        ? ("COMMIT_PROG|" + _maxPct)
                        : ("PROG|" + _curIdx + "|" + _totCnt + "|" + _curLeaf + "|" + _maxPct);
                    AppendProgressLine(_progFile, line);
                }
            }
        } catch { }
        return 0;
    }
}
"@
[SPMsiTxBatch]::InitExternalUi($ProgressFile)
$mspPaths = @(Get-Content -LiteralPath $ListFile -Encoding UTF8 | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
[uint32]$hTx = 0
[IntPtr]$hEvt = [IntPtr]::Zero
$txRes = [SPMsiTxBatch]::MsiBeginTransactionW("SPInstallerCUBatch", 0, [ref]$hTx, [ref]$hEvt)
if ($txRes -ne 0) {
    [SPMsiTxBatch]::ReleaseExternalUi()
    [SPMsiTxBatch]::AppendProgressLine($ProgressFile, "BATCH_ERR|MsiBeginTransactionW|$txRes")
    exit 1
}
$txActive = $true
$needReboot = $false
try {
    for ($i = 0; $i -lt $mspPaths.Count; $i++) {
        $mp = $mspPaths[$i].Trim()
        $leaf = [System.IO.Path]::GetFileName($mp)
        $gIdx = $BaseIndex + $i + 1
        [SPMsiTxBatch]::SetPatchContext($gIdx, $TotalCount, $leaf)
        [SPMsiTxBatch]::AppendProgressLine($ProgressFile, "START|$gIdx|$TotalCount|$leaf")
        $rc = [SPMsiTxBatch]::MsiApplyPatchW($mp, [IntPtr]::Zero, 0, "REBOOT=ReallySuppress MSIRESTARTMANAGERCONTROL=Disable MSIFASTINSTALL=7")
        if ($rc -eq 3010) {
            $needReboot = $true
        } elseif ($rc -notin @(0, 1642, 1638)) {
            [SPMsiTxBatch]::ReleaseExternalUi()
            $txActive = $false
            $null = [SPMsiTxBatch]::MsiEndTransaction(0)
            [SPMsiTxBatch]::AppendProgressLine($ProgressFile, "BATCH_ERR|$leaf|$rc")
            exit 2
        }
    }
    [SPMsiTxBatch]::SetCommitContext()
    [SPMsiTxBatch]::AppendProgressLine($ProgressFile, "COMMIT|$($mspPaths.Count)")
    $txActive = $false
    $endRc = [SPMsiTxBatch]::MsiEndTransaction(1)
    if ($endRc -eq 3010) {
        $needReboot = $true
    } elseif ($endRc -ne 0) {
        [SPMsiTxBatch]::AppendProgressLine($ProgressFile, "BATCH_ERR|MsiEndTransaction|$endRc")
        exit 3
    }
    [SPMsiTxBatch]::AppendProgressLine($ProgressFile, ("BATCH_OK|" + $(if ($needReboot) { "3010" } else { "0" })))
    exit 0
} finally {
    if ($txActive) {
        try { $null = [SPMsiTxBatch]::MsiEndTransaction(0) } catch { $null = $_ }
        $txActive = $false
    }
    [SPMsiTxBatch]::ReleaseExternalUi()
    if ($hEvt -ne [IntPtr]::Zero) {
        $null = [SPMsiTxBatch]::CloseHandle($hEvt)
    }
}
'@
        Set-Content -LiteralPath $workerScriptPath -Value $workerCode -Encoding UTF8

        $processedBase = 0
        for ($bIdx = 0; $bIdx -lt $batches.Count; $bIdx++) {
            # Give msiserver a brief settle window after committing the previous multi-package batch
            if ($bIdx -gt 0) {
                Wait-SPGuiResponsive -Milliseconds 1500
            }
            $batchItems = @($batches[$bIdx])
            $batchStartBytes = $cumBytesBefore[$processedBase]
            $batchEndBytes = $cumBytesBefore[$processedBase + $batchItems.Count]
            $batchSpanBytes = [math]::Max(1.0, ($batchEndBytes - $batchStartBytes))

            $listFile = Join-Path $extractDir ("_batch_{0}.txt" -f $bIdx)
            $progFile = Join-Path $extractDir ("_prog_{0}.txt" -f $bIdx)
            Remove-Item -LiteralPath $listFile, $progFile -Force -ErrorAction SilentlyContinue
            @($batchItems | ForEach-Object { $_.MspPath }) | Set-Content -LiteralPath $listFile -Encoding UTF8

            $wArgs = '-NoProfile -ExecutionPolicy Bypass -File "{0}" -ListFile "{1}" -ProgressFile "{2}" -BaseIndex {3} -TotalCount {4}' -f $workerScriptPath, $listFile, $progFile, $processedBase, $totalPending
            $wProc = Start-Process -FilePath "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe" -ArgumentList $wArgs -WindowStyle Hidden -PassThru
            try { $null = $wProc.Handle } catch { $null = $_ }
            $readLines = 0
            $batchResultLine = ""
            $lastCurMsp = $batchItems[0].MspName
            $lastCurIdx = $processedBase + 1
            $lastMspSubPct = 0.0
            $inBatchCommit = $false
            $lastCommitSubPct = 0.0
            $tCurMspStart = [datetime]::Now
            $tBatchBeat = [datetime]::Now
            $tConsoleMspBeat = [datetime]::Now

            while (-not $wProc.HasExited) {
                if (Test-Path -LiteralPath $progFile) {
                    $pLines = @()
                    try {
                        $fsProg = [System.IO.File]::Open($progFile, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
                        try {
                            $srProg = New-Object System.IO.StreamReader($fsProg, [System.Text.Encoding]::UTF8, $true)
                            try {
                                $rawProg = $srProg.ReadToEnd()
                                if ($rawProg) { $pLines = @($rawProg -split "\r?\n" | Where-Object { $_ -ne "" }) }
                            } finally { $srProg.Dispose() }
                        } finally { $fsProg.Dispose() }
                    } catch { $pLines = @() }
                    while ($readLines -lt $pLines.Count) {
                        $ln = $pLines[$readLines]
                        $readLines++
                        if ($ln -match '^START\|(\d+)\|(\d+)\|(.+)$') {
                            $lastCurIdx = [int]$matches[1]
                            $lastCurMsp = $matches[3]
                            $lastMspSubPct = 0.0
                            $inBatchCommit = $false
                            $tCurMspStart = [datetime]::Now
                            $tConsoleMspBeat = [datetime]::Now
                            $idx0 = [math]::Max(0, [math]::Min(($totalPending - 1), ($lastCurIdx - 1)))
                            $curMspMb = [math]::Round(($pendingMsps[$idx0].SizeBytes / 1MB), 1)
                            $relBytes = [math]::Max(0.0, ($cumBytesBefore[$idx0] - $batchStartBytes))
                            $effBytes = $batchStartBytes + ($relBytes * 0.88)
                            $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                            Write-InstallLog "[$StepNum] Installing CU patch ($lastCurIdx/$totalPending): $lastCurMsp ($curMspMb MB)..." "Info"
                            & $setCuProg $localCuPct "[$Name] ($lastCurIdx/$totalPending) $lastCurMsp ($curMspMb MB)..."
                            $tBatchBeat = [datetime]::Now
                        } elseif ($ln -match '^PROG\|(\d+)\|(\d+)\|([^|]+)\|(\d+)$') {
                            $lastCurIdx = [int]$matches[1]
                            $lastCurMsp = $matches[3]
                            $repSubPct = [double][int]$matches[4]
                            if ($repSubPct -gt $lastMspSubPct) { $lastMspSubPct = $repSubPct }
                            $idx0 = [math]::Max(0, [math]::Min(($totalPending - 1), ($lastCurIdx - 1)))
                            $curWeight = [double]$pendingMsps[$idx0].SizeBytes
                            $curMspMb = [math]::Round(($curWeight / 1MB), 1)
                            $relBytes = ($cumBytesBefore[$idx0] - $batchStartBytes) + ($curWeight * ([math]::Min(98.0, $lastMspSubPct) / 100.0))
                            $effBytes = $batchStartBytes + ($relBytes * 0.88)
                            $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                            & $setCuProg $localCuPct "[$Name] ($lastCurIdx/$totalPending) $lastCurMsp ($([int][math]::Round($lastMspSubPct))% of $curMspMb MB)..."
                            $tBatchBeat = [datetime]::Now
                        } elseif ($ln -match '^COMMIT\|(\d+)$') {
                            $inBatchCommit = $true
                            $lastCommitSubPct = 0.0
                            $tCurMspStart = [datetime]::Now
                            $endBatchIdx = $processedBase + $batchItems.Count
                            $effBytes = $batchStartBytes + ($batchSpanBytes * 0.88)
                            $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                            Write-InstallLog "[$StepNum] Committing MSI batch ($($bIdx + 1)/$($batches.Count), $($batchItems.Count) patches)..." "Info"
                            & $setCuProg $localCuPct "[$Name] Committing batch $($bIdx + 1)/$($batches.Count) ($endBatchIdx/$totalPending)..."
                            $tBatchBeat = [datetime]::Now
                        } elseif ($ln -match '^COMMIT_PROG\|(\d+)$') {
                            $inBatchCommit = $true
                            $cSub = [double][int]$matches[1]
                            if ($cSub -gt $lastCommitSubPct) { $lastCommitSubPct = $cSub }
                            $endBatchIdx = $processedBase + $batchItems.Count
                            $effBytes = $batchStartBytes + ($batchSpanBytes * (0.88 + (0.12 * ([math]::Min(99.0, $lastCommitSubPct) / 100.0))))
                            $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                            & $setCuProg $localCuPct "[$Name] Committing batch $($bIdx + 1)/$($batches.Count) ($([int][math]::Round($lastCommitSubPct))%)..."
                            $tBatchBeat = [datetime]::Now
                        } elseif ($ln -match '^BATCH_(OK|ERR)\|') {
                            $batchResultLine = $ln
                        }
                    }
                }

                $nowB = [datetime]::Now
                if (($nowB - $tBatchBeat).TotalSeconds -ge 2.5) {
                    $tBatchBeat = $nowB
                    if ($inBatchCommit) {
                        $elCommit = ($nowB - $tCurMspStart).TotalSeconds
                        $estCommit = [math]::Max($lastCommitSubPct, (92.0 * (1.0 - [math]::Exp(-$elCommit / 45.0))))
                        $effBytes = $batchStartBytes + ($batchSpanBytes * (0.88 + (0.12 * ($estCommit / 100.0))))
                        $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                        & $setCuProg $localCuPct "[$Name] Committing batch $($bIdx + 1)/$($batches.Count) ($([int][math]::Round($estCommit))%)..."
                    } else {
                        $idx0 = [math]::Max(0, [math]::Min(($totalPending - 1), ($lastCurIdx - 1)))
                        $curWeight = [double]$pendingMsps[$idx0].SizeBytes
                        $curMspMb = [math]::Round(($curWeight / 1MB), 1)
                        $elMsp = ($nowB - $tCurMspStart).TotalSeconds
                        $tauSec = [math]::Max(15.0, ($curWeight / 3145728.0))
                        $asymSub = 90.0 * (1.0 - [math]::Exp(-$elMsp / $tauSec))
                        $dispSub = [math]::Max($lastMspSubPct, $asymSub)
                        $relBytes = ($cumBytesBefore[$idx0] - $batchStartBytes) + ($curWeight * ([math]::Min(96.0, $dispSub) / 100.0))
                        $effBytes = $batchStartBytes + ($relBytes * 0.88)
                        $localCuPct = 33.0 + (66.5 * ($effBytes / $totalPendingBytes))
                        & $setCuProg $localCuPct "[$Name] ($lastCurIdx/$totalPending) $lastCurMsp ($([int][math]::Round($dispSub))% of $curMspMb MB)..."
                        if (($nowB - $tConsoleMspBeat).TotalSeconds -ge 15 -and $curMspMb -ge 25) {
                            $tConsoleMspBeat = $nowB
                            $elMspTag = if ($elMsp -ge 60) { "$([int][math]::Floor($elMsp / 60))m $([int]$elMsp % 60)s" } else { "$([int]$elMsp)s" }
                            Write-InstallLog "[$StepNum] Applying ($lastCurIdx/$totalPending) $lastCurMsp ($curMspMb MB) - $([int][math]::Round($dispSub))% ($elMspTag)..." "Info"
                        }
                    }
                }
                Wait-SPGuiResponsive -Milliseconds 250
            }
            try { $wProc.WaitForExit() } catch { $null = $_ }

            if (Test-Path -LiteralPath $progFile) {
                $pLinesFinal = @(Get-Content -LiteralPath $progFile -Encoding UTF8 -ErrorAction SilentlyContinue)
                while ($readLines -lt $pLinesFinal.Count) {
                    $ln = $pLinesFinal[$readLines]
                    $readLines++
                    if ($ln -match '^BATCH_(OK|ERR)\|') { $batchResultLine = $ln }
                }
            }

            if ($wProc.ExitCode -eq 0 -and $batchResultLine -match '^BATCH_OK\|(\d+)$') {
                if ([int]$matches[1] -eq 3010) {
                    Set-PendingRebootMarker -Reason "$Name (Batch $($bIdx + 1) ExitCode 3010)"
                    Write-InstallLog "[$StepNum] Batch $($bIdx + 1)/$($batches.Count) committed (reboot required: 3010)." "Warning"
                }
                $processedBase += $batchItems.Count
                continue
            }

            Write-InstallLog "[$StepNum] MSI multi-package batch $($bIdx + 1)/$($batches.Count) returned '$batchResultLine' (exit $($wProc.ExitCode)); retrying $($batchItems.Count) patch(es) individually..." "Warning"
            Wait-SPGuiResponsive -Milliseconds 2000

            $msiLogBaseDir = if ($LogDir -and (Test-Path -LiteralPath $LogDir)) { $LogDir } else { $extractDir }
            for ($sIdx = 0; $sIdx -lt $batchItems.Count; $sIdx++) {
                $item = $batchItems[$sIdx]
                $gSingle = $processedBase + $sIdx + 1
                $idx0s = $gSingle - 1
                $sWeight = [double]$item.SizeBytes
                $sMb = [math]::Round(($sWeight / 1MB), 1)
                $sBaseBytes = $cumBytesBefore[$idx0s]
                $localStartS = 33.0 + (66.5 * ($sBaseBytes / $totalPendingBytes))

                $activeMspPath = $item.MspPath
                $code = -1
                $lastMsiLogPath = ""
                $maxAttempts = 3

                for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
                    $preChk = Test-SPMspPackageIntegrity -MspPath $activeMspPath -ExpectedBytes $item.ExpectedBytes
                    if ((-not $preChk.IsValid) -or ($attempt -ge 2 -and $code -in @(1635, 1636))) {
                        $healDir = Join-Path $extractDir ("_retry_{0}_{1}" -f $sIdx, $attempt)
                        New-Item -ItemType Directory -Path $healDir -Force | Out-Null
                        $healedMsp = Join-Path $healDir $item.MspName
                        if ($actual7z -and $item.SourceArchive -and (Test-Path -LiteralPath $item.SourceArchive)) {
                            Write-InstallLog "[$StepNum] Self-healing $($item.MspName) (attempt $attempt, preCheck=$($preChk.Reason)): re-extracting fresh copy via 7-Zip..." "Warning"
                            $null = & $extract7zEntries $item.SourceArchive @($item.ArchiveEntry) $healDir $null
                        } elseif (Test-Path -LiteralPath $item.MspPath) {
                            Write-InstallLog "[$StepNum] Self-healing $($item.MspName) (attempt $attempt, preCheck=$($preChk.Reason)): cloning to clean retry path..." "Warning"
                            Copy-Item -LiteralPath $item.MspPath -Destination $healedMsp -Force -ErrorAction SilentlyContinue
                        }
                        if (Test-Path -LiteralPath $healedMsp -PathType Leaf) {
                            $healChk = Test-SPMspPackageIntegrity -MspPath $healedMsp -ExpectedBytes $item.ExpectedBytes
                            Write-InstallLog "[$StepNum] Self-heal check for $($item.MspName): Valid=$($healChk.IsValid) Reason=$($healChk.Reason) Size=$($healChk.ActualBytes)" "Info"
                            if ($healChk.IsValid) { $activeMspPath = $healedMsp }
                        }
                    }

                    $tryTag = if ($attempt -gt 1) { " [attempt $attempt/$maxAttempts]" } else { "" }
                    Write-InstallLog "[$StepNum] Retrying CU patch ($gSingle/$totalPending): $($item.MspName) ($sMb MB)$tryTag..." "Info"
                    & $setCuProg $localStartS "[$Name] ($gSingle/$totalPending) $($item.MspName) ($sMb MB)$tryTag..."

                    $safeLogBase = ($item.BaseName -replace '[^A-Za-z0-9._-]', '_')
                    $msiLogPath = Join-Path $msiLogBaseDir ("msi_cu_{0}_try{1}.log" -f $safeLogBase, $attempt)
                    $lastMsiLogPath = $msiLogPath
                    Remove-Item -LiteralPath $msiLogPath -Force -ErrorAction SilentlyContinue

                    $tSingleStart = [datetime]::Now
                    $swSingle = [System.Diagnostics.Stopwatch]::StartNew()
                    $msiArgs = '/p "{0}" REBOOT=ReallySuppress MSIRESTARTMANAGERCONTROL=Disable MSIFASTINSTALL=7 /qn /norestart /l*v "{1}"' -f $activeMspPath, $msiLogPath
                    $pMsi = Start-Process -FilePath "$env:windir\System32\msiexec.exe" -ArgumentList $msiArgs -PassThru
                    try { $null = $pMsi.Handle } catch { $null = $_ }
                    while (-not $pMsi.HasExited) {
                        if ($swSingle.ElapsedMilliseconds -ge 500) {
                            $swSingle.Restart()
                            $elS = ([datetime]::Now - $tSingleStart).TotalSeconds
                            $tauS = [math]::Max(15.0, ($sWeight / 3145728.0))
                            $fracS = 0.94 * (1.0 - [math]::Exp(-$elS / $tauS))
                            $curBytesS = $sBaseBytes + ($sWeight * $fracS)
                            $localCurS = 33.0 + (66.5 * ($curBytesS / $totalPendingBytes))
                            & $setCuProg $localCurS "[$Name] ($gSingle/$totalPending) $($item.MspName) ($([int][math]::Round($fracS * 100))% of $sMb MB)$tryTag..."
                        }
                        Wait-SPGuiResponsive -Milliseconds 250
                    }
                    try { $pMsi.WaitForExit() } catch { $null = $_ }
                    $code = if ($null -eq $pMsi.ExitCode) { -1 } else { [int]$pMsi.ExitCode }

                    if ($code -in @(0, 3010, 1642, 1638)) {
                        Remove-Item -LiteralPath $msiLogPath -Force -ErrorAction SilentlyContinue
                        if ($code -eq 3010) {
                            Set-PendingRebootMarker -Reason "$Name ($($item.MspName) ExitCode 3010)"
                        }
                        break
                    }

                    $postChk = Test-SPMspPackageIntegrity -MspPath $activeMspPath -ExpectedBytes $item.ExpectedBytes
                    if ($code -in @(1635, 1636, 1618) -and $attempt -lt $maxAttempts) {
                        $waitSec = 3 * $attempt
                        Write-InstallLog "[$StepNum] CU patch $($item.MspName) returned transient/open error $code (integrity=$($postChk.Reason), size=$($postChk.ActualBytes)); waiting ${waitSec}s and resetting idle Windows Installer before retry..." "Warning"
                        Wait-SPGuiResponsive -Milliseconds ($waitSec * 1000)
                        try {
                            $otherMsi = @(Get-Process -Name msiexec -ErrorAction SilentlyContinue)
                            if ($otherMsi.Count -le 1) {
                                Stop-Service -Name msiserver -ErrorAction SilentlyContinue
                                Wait-SPGuiResponsive -Milliseconds 1500
                            }
                        } catch { $null = $_ }
                        continue
                    }
                    break
                }

                if ($code -notin @(0, 3010, 1642, 1638)) {
                    if ($lastMsiLogPath -and (Test-Path -LiteralPath $lastMsiLogPath)) {
                        try {
                            $errSnips = @(Select-String -LiteralPath $lastMsiLogPath -Pattern 'Error \d+|return value 3|1635|1636|failed|MainEngineThread is returning' -ErrorAction SilentlyContinue | Select-Object -Last 6)
                            foreach ($es in $errSnips) {
                                Write-InstallLog "[$StepNum] MSI log ($($item.MspName)): $($es.Line.Trim())" "Warning"
                            }
                            Write-InstallLog "[$StepNum] Verbose MSI failure log saved at: $lastMsiLogPath" "Info"
                        } catch { $null = $_ }
                    }
                    if ($Optional) {
                        Write-InstallLog "[$StepNum] Optional CU patch $($item.MspName) returned exit code $code - continuing." "Warning"
                    } else {
                        Write-InstallLog "[$StepNum] CU patch $($item.MspName) in '$Name' failed with exit code: $code" "Error"
                        throw "CU patch $($item.MspName) in '$Name' failed with exit code: $code"
                    }
                }
            }
            $processedBase += $batchItems.Count
        }

        & $setCuProg 100.0 "Completed: $Name ($totalPending patches applied)"
        $succMsg = Get-SPUiString -Key "LogInstallerSuccessFmt" -DefaultValue "Installation of '{0}' completed successfully." -ArgsList @($Name)
        Write-InstallLog $succMsg "Success"
        Write-LogStep $StepNum $Name "END"
    } finally {
        if ($extractDir -and (Test-Path -LiteralPath $extractDir)) {
            Remove-Item -LiteralPath $extractDir -Recurse -Force -ErrorAction SilentlyContinue
        }
        foreach ($stClean in $stagedFilesToClean) {
            if ($stClean) { Remove-SPStagedNetworkFile -StagedPath $stClean }
        }
    }
}

function Install-SPOpatchCuPackage {
    param(
        [Parameter(Mandatory = $true)][string]$CuExePath,
        [Parameter(Mandatory = $true)][string]$StepNum,
        [Parameter(Mandatory = $true)][string]$Name,
        [string]$EditionCode = "",
        [switch]$Optional,
        [double]$ProgressMinPct = 0.0,
        [double]$ProgressMaxPct = 100.0
    )
    if ([string]::IsNullOrWhiteSpace($CuExePath) -or -not (Test-Path -LiteralPath $CuExePath)) {
        Write-InstallLog "File not found: $CuExePath. Skipping..." "Warning"
        return
    }
    $edUse = if ([string]::IsNullOrWhiteSpace($EditionCode)) { Get-ActiveSpEdition } else { $EditionCode.Trim().ToUpper() }
    if ($edUse -in @("SPF2013", "SPS2013")) {
        if (-not (Test-SP2013NonLipSp1BaselineComplete -EditionCode $edUse)) {
            throw "One or more SharePoint 2013 core or standard Language Pack products are below SP1 Mark 2 (15.0.4571.1502) required by $Name."
        }
        $installedLips = @(Get-SP2013InstalledLipCultures)
        if ($installedLips.Count -gt 0) {
            Write-InstallLog ("Detected SharePoint 2013 LIP language packs ({0}) at SP1 Mark 1 (15.0.4569.1506; no KB2880555 exists) with verified SP1 Mark 2 baselines on core/standard LPs." -f ($installedLips -join ", ")) "Info"
        }
    }

    $spMsiCount = Get-InstalledSharePointMsiProductCount
    Write-InstallLog "Preparing granular CU installation for '$Name' ($edUse, $spMsiCount SharePoint MSI target(s) detected)..." "Info"
    Install-SPOpatchCuGranularMsps -CuExePath $CuExePath -StepNum $StepNum -Name $Name -Optional:$Optional -ProgressMinPct $ProgressMinPct -ProgressMaxPct $ProgressMaxPct
}

function Invoke-InstallSpCuOnly {
    $activeEd = Get-ActiveSpEdition
    if ($activeEd -in @("SPF2010", "SPS2010")) {
        Write-InstallLog "Installing SharePoint 2010 Final April 2021 Security Updates (KB4504709)..." "Info"
        $sp2010Queue = New-Object 'System.Collections.Generic.List[object]'
        $wssMsp = Resolve-InstallPath "InstallersUnpacked\SP2010_CU_cabs\wss-x-none.msp"
        if (Test-Path $wssMsp) {
            $sp2010Queue.Add([pscustomobject]@{
                Path     = $wssMsp
                Step     = "CU-WSS"
                Label    = "SharePoint Foundation 2010 KB4504709 (wss-x-none.msp)"
                Optional = $false
                Bytes    = [math]::Max(65536L, [long](Get-Item -LiteralPath $wssMsp -ErrorAction SilentlyContinue).Length)
            })
        }
        $sp2010CabDir = Split-Path -Parent $wssMsp
        if (Test-Path $sp2010CabDir) {
            $muiMsps = @(Get-ChildItem -Path $sp2010CabDir -Filter "wssmui-*.msp" -File -ErrorAction SilentlyContinue | Sort-Object Name)
            foreach ($mm in $muiMsps) {
                $sp2010Queue.Add([pscustomobject]@{
                    Path     = $mm.FullName
                    Step     = "CU-$($mm.BaseName)"
                    Label    = "SharePoint 2010 MUI Update $($mm.Name) (KB4504709)"
                    Optional = $true
                    Bytes    = [math]::Max(65536L, [long]$mm.Length)
                })
            }
            if ($activeEd -eq "SPS2010") {
                foreach ($srvMspName in @("wdsrv-x-none.msp", "xlsrvwfe-x-none.msp")) {
                    $srvMsp = Join-Path $sp2010CabDir $srvMspName
                    if (Test-Path $srvMsp) {
                        $sp2010Queue.Add([pscustomobject]@{
                            Path     = $srvMsp
                            Step     = "CU-$srvMspName"
                            Label    = "SharePoint Server 2010 Update ($srvMspName)"
                            Optional = $true
                            Bytes    = [math]::Max(65536L, [long](Get-Item -LiteralPath $srvMsp -ErrorAction SilentlyContinue).Length)
                        })
                    }
                }
            }
        }
        $totBytes2010 = [double][math]::Max(1L, [long](($sp2010Queue | Measure-Object -Property Bytes -Sum).Sum))
        $doneBytes2010 = 0.0
        foreach ($qItem in $sp2010Queue) {
            $minP = ($doneBytes2010 / $totBytes2010) * 100.0
            $maxP = (($doneBytes2010 + [double]$qItem.Bytes) / $totBytes2010) * 100.0
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/p "{0}" /passive /norestart' -f $qItem.Path) $qItem.Step $qItem.Label -Optional:([bool]$qItem.Optional) -ProgressMinPct $minP -ProgressMaxPct $maxP
            $doneBytes2010 += [double]$qItem.Bytes
        }
        return $true
    }
    if ($activeEd -eq "SPS2013") {
        Repair-SP2013AllMissingSp1Updates
        Write-InstallLog "Installing SharePoint Server 2013 CU April 2023 (KB5002381 / KB5002390)..." "Info"
        $cuExe = Resolve-InstallPath "DL\$SpDlSubfolder\updates\ubersrv2013-kb5002381-fullfile-x64-glb.exe" "DL\sharePointServer-2013\updates\ubersrv2013-kb5002381-fullfile-x64-glb.exe"
        if (-not (Test-Path $cuExe)) {
            $cuExe = Resolve-InstallPath "DL\$SpDlSubfolder\updates\ubersrv2013-kb5002390-fullfile-x64-glb.exe" "DL\sharePointServer-2013\updates\ubersrv2013-kb5002390-fullfile-x64-glb.exe"
        }
        if (-not (Test-Path $cuExe)) {
            $cuExe = Resolve-InstallPath "DL\$SpDlSubfolder\updates\ubersrv2013-kb5002375-fullfile-x64-glb.exe" "DL\sharePointServer-2013\updates\ubersrv2013-kb5002375-fullfile-x64-glb.exe"
        }
        if (Test-Path $cuExe) {
            Install-SPOpatchCuPackage -CuExePath $cuExe -StepNum "5" -Name "CU April 2023 KB5002381 (15.0.5545.1000)" -EditionCode "SPS2013" -ProgressMinPct 0.0 -ProgressMaxPct 100.0
            Ensure-SP2013DocumentConversionsAppServerAck
        } else {
            Write-InstallLog "Skipped SharePoint Server 2013 CU installation (package was not downloaded)." "Info"
        }
        return $true
    }
    if ($activeEd -in @("SPS2016", "SPS2019", "SPSSE")) {
        $edSubCu = switch ($activeEd) {
            "SPS2016" { "sharePointServer-2016" }
            "SPS2019" { "sharePointServer-2019" }
            "SPSSE"   { "sharePointServer-SE" }
        }
        $cuPatterns = switch ($activeEd) {
            "SPS2016" { @(
                @{ Pattern = "sts2016-kb*-fullfile-x64-glb.exe";    Preferred = "sts2016-kb5002905-fullfile-x64-glb.exe";    Label = "SharePoint Server 2016 Core CU (August 2026 - KB5002905)" }
                @{ Pattern = "wssloc2016-kb*-fullfile-x64-glb.exe"; Preferred = "wssloc2016-kb5002906-fullfile-x64-glb.exe"; Label = "SharePoint Server 2016 Language Pack / MUI CU (August 2026 - KB5002906)" }
            ) }
            "SPS2019" { @(
                @{ Pattern = "sts2019-kb*-fullfile-x64-glb.exe";    Preferred = "sts2019-kb5002894-fullfile-x64-glb.exe";    Label = "SharePoint Server 2019 Core CU (August 2026 - KB5002894)" }
                @{ Pattern = "wssloc2019-kb*-fullfile-x64-glb.exe"; Preferred = "wssloc2019-kb5002896-fullfile-x64-glb.exe"; Label = "SharePoint Server 2019 Language Pack / MUI CU (August 2026 - KB5002896)" }
            ) }
            "SPSSE" { @(
                @{ Pattern = "uber-subscription-kb*-fullfile-x64-glb.exe";   Preferred = "uber-subscription-kb5002953-fullfile-x64-glb.exe"; Label = "SharePoint Server Subscription Edition Unified CU (December 2026 - KB5002953)"; Optional = $true; IsUnifiedUber = $true }
                @{ Pattern = "sts-subscription-kb*-fullfile-x64-glb.exe";    Preferred = ""; Label = "SharePoint Server Subscription Edition Core CU"; Optional = $true; IsSplitPart = $true }
                @{ Pattern = "wssloc-subscription-kb*-fullfile-x64-glb.exe"; Preferred = ""; Label = "SharePoint Server Subscription Edition MUI CU";  Optional = $true; IsSplitPart = $true }
            ) }
        }
        $resolvedCuQueue = New-Object 'System.Collections.Generic.List[object]'
        $missingReqSpec = $null
        $foundUnifiedUber = $false
        foreach ($cuSpec in $cuPatterns) {
            if ($foundUnifiedUber -and $cuSpec.IsSplitPart) {
                continue
            }
            $cuExeFound = $null
            if ($cuSpec.Preferred) {
                $candPref = Resolve-InstallPath "DL\$SpDlSubfolder\updates\$($cuSpec.Preferred)" "DL\$edSubCu\updates\$($cuSpec.Preferred)"
                if (Test-Path -LiteralPath $candPref) { $cuExeFound = $candPref }
            }
            if (-not $cuExeFound) {
                foreach ($updRoot in @(
                    (Resolve-InstallPath "DL\$SpDlSubfolder\updates"),
                    (Resolve-InstallPath "DL\$edSubCu\updates"),
                    (Resolve-InstallPath "DL")
                ) | Select-Object -Unique) {
                    if ($updRoot -and (Test-Path -LiteralPath $updRoot)) {
                        $matchCu = Get-ChildItem -LiteralPath $updRoot -Filter $cuSpec.Pattern -File -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 1
                        if ($matchCu) { $cuExeFound = $matchCu.FullName; break }
                    }
                }
            }
            if ($cuExeFound -and (Test-Path -LiteralPath $cuExeFound)) {
                if ($cuSpec.IsUnifiedUber) { $foundUnifiedUber = $true }
                $cuBytes = try { [math]::Max(1048576L, [long](Get-Item -LiteralPath $cuExeFound -ErrorAction SilentlyContinue).Length) } catch { 104857600L }
                $resolvedCuQueue.Add([pscustomobject]@{
                    ExePath  = $cuExeFound
                    Leaf     = Split-Path -Leaf $cuExeFound
                    Label    = $cuSpec.Label
                    Optional = [bool]$cuSpec.Optional
                    Bytes    = $cuBytes
                })
            } elseif (-not $cuSpec.Optional -and (-not $missingReqSpec)) {
                $missingReqSpec = $cuSpec
            }
        }
        if ($resolvedCuQueue.Count -eq 0) {
            Write-InstallLog "Skipped $activeEd CU installation (package was not downloaded)." "Info"
            return $true
        }
        if ($missingReqSpec) {
            throw "Missing required $($missingReqSpec.Label) ($($missingReqSpec.Preferred)) in DL\$edSubCu\updates!"
        }
        $totBytes16 = [double][math]::Max(1L, [long](($resolvedCuQueue | Measure-Object -Property Bytes -Sum).Sum))
        $doneBytes16 = 0.0
        foreach ($cuPkg in $resolvedCuQueue) {
            $minCu16 = ($doneBytes16 / $totBytes16) * 100.0
            $maxCu16 = (($doneBytes16 + [double]$cuPkg.Bytes) / $totBytes16) * 100.0
            Write-InstallLog "Installing $($cuPkg.Label) ($($cuPkg.Leaf))..." "Info"
            Install-SPOpatchCuPackage -CuExePath $cuPkg.ExePath -StepNum "5" -Name "$($cuPkg.Label) ($($cuPkg.Leaf))" -EditionCode $activeEd -Optional:([bool]$cuPkg.Optional) -ProgressMinPct $minCu16 -ProgressMaxPct $maxCu16
            $doneBytes16 += [double]$cuPkg.Bytes
        }
        return $true
    }
    Repair-SP2013AllMissingSp1Updates
    Write-InstallLog "Installing SharePoint Foundation 2013 CU April 2023 (KB5002379)..." "Info"
    $cuExe = Resolve-InstallPath "DL\$SpDlSubfolder\updates\ubersts2013-kb5002379-fullfile-x64-glb.exe" "DL\sharePointFundation-2013\updates\ubersts2013-kb5002379-fullfile-x64-glb.exe"
    if (Test-Path $cuExe) {
        Install-SPOpatchCuPackage -CuExePath $cuExe -StepNum "5" -Name "CU April 2023 KB5002379 (15.0.5545.1000)" -EditionCode "SPF2013" -ProgressMinPct 0.0 -ProgressMaxPct 100.0
    } else {
        Write-InstallLog "Skipped CU April 2023 KB5002379 installation (package was not downloaded)." "Info"
    }
    return $true
}

function Invoke-InstallUlsViewer {
    Write-LogStep "6" "Copying ULSViewer" "START"
    Write-InstallLog "Installing Microsoft ULS Viewer to C:\Program Files\ULSViewer..." "Info"
    $UlsSrc = Resolve-InstallPath "InstallersUnpacked\ulsviewer.exe" "SharePoint_installation\Unpacked\ulsviewer.exe"
    $UlsDest = "C:\Program Files\ULSViewer"
    if (Test-Path $UlsSrc) {
        if (-not (Test-Path $UlsDest)) { New-Item -ItemType Directory -Path $UlsDest -Force | Out-Null }
        Copy-Item -Path $UlsSrc -Destination "$UlsDest\ulsviewer.exe" -Force
    }
    if (Get-Command Ensure-SPAdminDesktopShortcuts -ErrorAction SilentlyContinue) {
        if (Ensure-SPAdminDesktopShortcuts -Include @("ULS")) {
            Write-InstallLog "Created Desktop shortcut for Microsoft ULS Viewer (with icon)." "Success"
        }
    }
    Write-LogStep "6" "Copying ULSViewer" "END"
    return $true
}

function Invoke-ConfigureSpEnvironment {
    Write-LogStep "7" "Creating desktop shortcuts, PS profile, and TLS 1.2" "START"
    try {
        if (Get-Command Ensure-SPAdminDesktopShortcuts -ErrorAction SilentlyContinue) {
            $null = Ensure-SPAdminDesktopShortcuts -Include @("ULS", "SSMS", "IIS", "ISE", "WebRepair")
        } else {
            $WshShell = New-Object -ComObject WScript.Shell
            $sysRoot = if ($env:SystemRoot) { $env:SystemRoot } else { "C:\Windows" }
            if (Test-Path "C:\Program Files\ULSViewer\ulsviewer.exe") {
                $s = $WshShell.CreateShortcut("$env:PUBLIC\Desktop\ULS Viewer.lnk")
                $s.TargetPath = "C:\Program Files\ULSViewer\ulsviewer.exe"
                $s.WorkingDirectory = "C:\Program Files\ULSViewer"
                $s.IconLocation = "C:\Program Files\ULSViewer\ulsviewer.exe,0"
                $s.Save()
            }
            $inetMgr = "$sysRoot\System32\inetsrv\InetMgr.exe"
            if (Test-Path $inetMgr) {
                $s = $WshShell.CreateShortcut("$env:PUBLIC\Desktop\IIS Manager.lnk")
                $s.TargetPath = $inetMgr
                $s.WorkingDirectory = "$sysRoot\System32\inetsrv"
                $s.IconLocation = "$inetMgr,0"
                $s.Save()
            }
            $psIse = "$sysRoot\System32\WindowsPowerShell\v1.0\powershell_ise.exe"
            if (Test-Path $psIse) {
                $s = $WshShell.CreateShortcut("$env:PUBLIC\Desktop\PowerShell ISE.lnk")
                $s.TargetPath = $psIse
                $s.WorkingDirectory = "$env:SystemDrive\"
                $s.IconLocation = "$psIse,0"
                $s.Save()
            }
        }
    } catch { $null = $_ }

    $PsProfile = "$env:windir\System32\WindowsPowerShell\v1.0\profile.ps1"
    $ProfileText = if (Test-Path -LiteralPath $PsProfile) { Get-Content -LiteralPath $PsProfile -Raw -ErrorAction SilentlyContinue } else { "" }
    if (-not ($ProfileText -match "Microsoft\.SharePoint\.PowerShell")) {
        Add-Content -Path $PsProfile -Value 'if ([Environment]::Version.Major -eq 2 -or (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\BIN\psconfig.exe") -or (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\16\BIN\psconfig.exe")) { if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue))) { try { Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue } catch {} } }'
    }
    if ([int][Environment]::OSVersion.Version.Build -ge 17763 -and (Test-Path "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\15\BIN\psconfig.exe") -and (-not ($ProfileText -match "SP2013\.ReOpenFileShim"))) {
        Add-Content -Path $PsProfile -Value 'if ([Environment]::Is64BitProcess -and [int][Environment]::OSVersion.Version.Build -ge 17763) { $_spShim = Get-ChildItem -Path "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL\SP2013.ReOpenFileShim" -Recurse -File -Filter "SP2013.ReOpenFileShim.dll" -ErrorAction SilentlyContinue | Select-Object -First 1; if ($_spShim) { try { [void][System.Reflection.Assembly]::Load([System.Reflection.AssemblyName]::GetAssemblyName($_spShim.FullName)); $null = [SP2013.ReOpenFileShim.ReOpenFileShimInstaller]::EnsureInstalled() } catch {} } }'
    }

    Write-InstallLog "Enforcing TLS 1.2 and configuring .NET Framework registry keys..." "Info"
    $NetPaths = @(
        "HKLM:\SOFTWARE\Microsoft\.NETFramework\v2.0.50727",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v2.0.50727",
        "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v4.0.30319"
    )
    foreach ($p in $NetPaths) {
        if (-not (Test-Path $p)) { New-Item -Path $p -Force | Out-Null }
        Set-ItemProperty -Path $p -Name "SchUseStrongCrypto" -Value 1 -Type DWord
        Set-ItemProperty -Path $p -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord
    }
    $Schannel = "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols"
    $activeEdEnvTls = Get-ActiveSpEdition
    if ($activeEdEnvTls -in @("SPF2010", "SPS2010") -and (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue)) {
        if (Repair-SPNet20MachineConfigForPs2) {
            Write-InstallLog "Registered missing <section name='uri'> in .NET 2.0 machine.config for SharePoint 2010 PowerShell 2.0 compatibility (WS2019+)." "Success"
        }
    }
    $Protocols = if ($activeEdEnvTls -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) { @("TLS 1.2", "TLS 1.1", "TLS 1.0") } else { @("TLS 1.2") }
    foreach ($prot in $Protocols) {
        $ServerPath = "$Schannel\$prot\Server"
        $ClientPath = "$Schannel\$prot\Client"
        if (-not (Test-Path $ServerPath)) { New-Item -Path $ServerPath -Force | Out-Null }
        if (-not (Test-Path $ClientPath)) { New-Item -Path $ClientPath -Force | Out-Null }
        Set-ItemProperty -Path $ServerPath -Name "Enabled" -Value 1 -Type DWord
        Set-ItemProperty -Path $ServerPath -Name "DisabledByDefault" -Value 0 -Type DWord
        Set-ItemProperty -Path $ClientPath -Name "Enabled" -Value 1 -Type DWord
        Set-ItemProperty -Path $ClientPath -Name "DisabledByDefault" -Value 0 -Type DWord
    }
    try {
        $lsaKey = "HKLM:\SYSTEM\CurrentControlSet\Control\Lsa"
        if (Test-Path -LiteralPath $lsaKey) {
            Set-ItemProperty -LiteralPath $lsaKey -Name "DisableLoopbackCheck" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
        }
        $lanmanParams = "HKLM:\SYSTEM\CurrentControlSet\Services\LanmanServer\Parameters"
        if (Test-Path -LiteralPath $lanmanParams) {
            Set-ItemProperty -LiteralPath $lanmanParams -Name "DisableStrictNameChecking" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
        }
    } catch { $null = $_ }
    Write-LogStep "7" "Creating desktop shortcuts, PS profile, and TLS 1.2" "END"
    return $true
}

function Invoke-InstallCU {
    $null = Invoke-InstallSpCuOnly
    $null = Invoke-InstallUlsViewer
    $null = Invoke-ConfigureSpEnvironment
    return $true
}

function Ensure-SPStandaloneAnalyticsShares {
    param(
        [string]$SqlServer = "localhost\SHAREPOINT",
        [string]$ConfigDb = "SharePoint_Config",
        [string]$InstallMode = "",
        [switch]$Quiet
    )
    try {
        # Only configure standalone Search Analytics local shares in Mode 2 (Stand-alone)
        $modeRawAnalytics = if (-not [string]::IsNullOrWhiteSpace($InstallMode)) { $InstallMode } else { $script:CurrentSelectedModeNumber }
        $effModeAnalytics = Resolve-SPEffectiveInstallMode -ModeInput $modeRawAnalytics
        if ($effModeAnalytics -ne "2") {
            return $false
        }
        $edSddl = Get-ActiveSpEdition
        $spHiveSddl = if ($edSddl -in @("SPF2010", "SPS2010")) { "14" } elseif ($edSddl -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
        $dataDirs = New-Object System.Collections.Generic.List[string]
        if (Get-Command Resolve-SPEditionDataLocation -ErrorAction SilentlyContinue) {
            $cfgDataSddl = (Resolve-SPEditionDataLocation -EditionCode $edSddl -StateDir $StateDir).TrimEnd('\')
            if (-not [string]::IsNullOrWhiteSpace($cfgDataSddl) -and (-not $dataDirs.Contains($cfgDataSddl))) {
                $dataDirs.Add($cfgDataSddl)
            }
        }
        foreach ($hive in @($spHiveSddl, "15", "16") | Select-Object -Unique) {
            foreach ($regPath in @(
                "HKLM:\SOFTWARE\Microsoft\Office Server\$hive.0\Search\Setup",
                "HKLM:\SOFTWARE\Microsoft\Office Server\$hive.0\Search\Global\Gathering Manager"
            )) {
                if (Test-Path -LiteralPath $regPath) {
                    $props = Get-ItemProperty -LiteralPath $regPath -ErrorAction SilentlyContinue
                    foreach ($propName in @("DataDirectory", "DefaultApplicationsPath")) {
                        $val = [string]$props.$propName
                        if (-not [string]::IsNullOrWhiteSpace($val)) {
                            $clean = $val.Trim().TrimEnd('\')
                            if ($clean -imatch '\\Applications$') {
                                $parentClean = Split-Path -Parent $clean
                                if (-not [string]::IsNullOrWhiteSpace($parentClean) -and (-not $dataDirs.Contains($parentClean))) {
                                    $dataDirs.Add($parentClean)
                                }
                            }
                            if (-not $dataDirs.Contains($clean)) {
                                $dataDirs.Add($clean)
                            }
                        }
                    }
                }
            }
            foreach ($fallback in @(
                "C:\Program Files\Windows SharePoint Services\$hive.0\Data",
                "C:\Program Files\Microsoft Office Servers\$hive.0\Data\Office Server",
                "C:\Program Files\Microsoft Office Servers\$hive.0\Data"
            )) {
                if ((Test-Path -LiteralPath $fallback) -and (-not $dataDirs.Contains($fallback))) {
                    $dataDirs.Add($fallback)
                }
            }
        }

        $primaryDataDir = if ($dataDirs.Count -gt 0) { $dataDirs[0] } else { "C:\Program Files\Windows SharePoint Services\$spHiveSddl.0\Data" }
        $discoveredAppNames = New-Object System.Collections.Generic.List[string]

        # 1. Check SPFarm.Local in-process if available (skip on SP2010 when running in CLR v4.0)
        if (-not ($spHiveSddl -eq "14" -and [Environment]::Version.Major -ge 4)) {
            try {
                $cfgDbReg = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHiveSddl.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
                if ($cfgDbReg -and $cfgDbReg.dsn) {
                    [void][System.Reflection.Assembly]::LoadWithPartialName("Microsoft.SharePoint")
                    $farm = [Microsoft.SharePoint.Administration.SPFarm]::Local
                    if ($farm) {
                        foreach ($svc in $farm.Services) {
                            $svcTypeName = $svc.GetType().FullName
                            if ($svcTypeName -like "*SearchQueryAndSiteSettingsService*" -or $svcTypeName -like "*SearchService*") {
                                foreach ($app in $svc.Applications) {
                                    $appNameProp = $app.GetType().GetProperty("ApplicationName")
                                    $appNameVal = if ($appNameProp) { [string]$appNameProp.GetValue($app, $null) } else { $app.Id.ToString() }
                                    if (-not [string]::IsNullOrWhiteSpace($appNameVal) -and (-not $discoveredAppNames.Contains($appNameVal))) {
                                        $discoveredAppNames.Add($appNameVal)
                                    }
                                }
                            }
                        }
                    }
                }
            } catch { $null = $_ }
        }

        # 2. Check SharePoint_Config* Objects table via SQL (covers both SharePoint_Config and Stand-alone SharePoint_Config_<GUID>)
        $sqlServersToTry = New-Object System.Collections.Generic.List[string]
        $candidateDbs = New-Object System.Collections.Generic.List[string]
        if (-not [string]::IsNullOrWhiteSpace($ConfigDb)) {
            $candidateDbs.Add($ConfigDb)
        }
        try {
            foreach ($hive in @($spHiveSddl, "15", "16") | Select-Object -Unique) {
                $cfgReg = Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$hive.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
                if ($cfgReg -and $cfgReg.dsn) {
                    $dsnStr = [string]$cfgReg.dsn
                    if ($dsnStr -match '(?i)Data Source=([^;]+)') {
                        $dsnSrv = $matches[1].Trim()
                        if (-not [string]::IsNullOrWhiteSpace($dsnSrv) -and (-not $sqlServersToTry.Contains($dsnSrv))) {
                            $sqlServersToTry.Add($dsnSrv)
                        }
                    }
                    if ($dsnStr -match '(?i)Initial Catalog=([^;]+)') {
                        $dsnDb = $matches[1].Trim()
                        if (-not [string]::IsNullOrWhiteSpace($dsnDb) -and (-not $candidateDbs.Contains($dsnDb))) {
                            $candidateDbs.Add($dsnDb)
                        }
                    }
                }
            }
        } catch { $null = $_ }
        if (-not [string]::IsNullOrWhiteSpace($SqlServer) -and (-not $sqlServersToTry.Contains($SqlServer))) {
            $sqlServersToTry.Add($SqlServer)
        }
        if (-not $sqlServersToTry.Contains("localhost\SHAREPOINT")) {
            $sqlServersToTry.Add("localhost\SHAREPOINT")
        }

        foreach ($srvTry in $sqlServersToTry) {
            if ($discoveredAppNames.Count -gt 0) { break }
            $conn = $null
            try {
                $connStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
                    New-SPSqlSafeConnectionString -ServerInstance $srvTry -Database "master" -ConnectTimeout 2
                } else {
                    $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                    $csb["Data Source"] = $srvTry
                    $csb["Initial Catalog"] = "master"
                    $csb["Integrated Security"] = $true
                    $csb["TrustServerCertificate"] = $true
                    $csb["Connect Timeout"] = 2
                    $csb.ConnectionString
                }
                $conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
                $conn.Open()
                $cmdDbs = $null; $rDbs = $null
                try {
                    $cmdDbs = $conn.CreateCommand()
                    $cmdDbs.CommandText = "SELECT name FROM sys.databases WHERE state_desc = 'ONLINE' AND (name LIKE 'SharePoint_Config%' OR name LIKE '%Config%')"
                    $rDbs = $cmdDbs.ExecuteReader()
                    while ($rDbs.Read()) {
                        $dbN = [string]$rDbs.GetString(0)
                        if (-not [string]::IsNullOrWhiteSpace($dbN) -and (-not $candidateDbs.Contains($dbN))) {
                            $candidateDbs.Add($dbN)
                        }
                    }
                } catch { $null = $_ } finally {
                    if ($rDbs) { try { $rDbs.Close(); $rDbs.Dispose() } catch { $null = $_ } }
                    if ($cmdDbs) { try { $cmdDbs.Dispose() } catch { $null = $_ } }
                }

                foreach ($dbTry in $candidateDbs) {
                    $cmd = $null; $r = $null
                    try {
                        $safeDb = $dbTry.Replace("]", "]]")
                        $cmd = $conn.CreateCommand()
                        $cmd.CommandText = "SELECT Id, CAST(Properties AS nvarchar(max)) AS Props FROM [$safeDb].[dbo].[Objects] WITH (NOLOCK) WHERE Properties LIKE '%SearchServiceApplication%'"
                        $r = $cmd.ExecuteReader()
                        while ($r.Read()) {
                            $propsXml = [string]$r["Props"]
                            $appName = ""
                            if ($propsXml -match 'name="m_ApplicationName"[^>]*>([^<]+)<') {
                                $appName = $matches[1].Trim()
                            }
                            if ([string]::IsNullOrWhiteSpace($appName)) {
                                $appName = $r["Id"].ToString()
                            }
                            if (-not [string]::IsNullOrWhiteSpace($appName) -and (-not $discoveredAppNames.Contains($appName))) {
                                $discoveredAppNames.Add($appName)
                            }
                        }
                    } catch { $null = $_ } finally {
                        if ($r) { try { $r.Close(); $r.Dispose() } catch { $null = $_ } }
                        if ($cmd) { try { $cmd.Dispose() } catch { $null = $_ } }
                    }
                }
            } catch { $null = $_ } finally {
                if ($conn) { try { $conn.Close(); $conn.Dispose() } catch { $null = $_ } }
            }
        }

        foreach ($appName in $discoveredAppNames) {
            $targetDir = Join-Path $primaryDataDir "Analytics_$appName"
            if (-not (Test-Path -LiteralPath $targetDir)) {
                New-Item -ItemType Directory -Path $targetDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
        }

        $analyticsDirs = New-Object System.Collections.Generic.List[System.IO.DirectoryInfo]
        $seenPaths = @{}
        foreach ($d in $dataDirs) {
            if (Test-Path -LiteralPath $d) {
                $found = @(Get-ChildItem -LiteralPath $d -Directory -Filter "Analytics_*" -ErrorAction SilentlyContinue)
                foreach ($f in $found) {
                    if (-not $seenPaths.ContainsKey($f.FullName)) {
                        $seenPaths[$f.FullName] = $true
                        $analyticsDirs.Add($f)
                    }
                }
            }
        }

        if ($analyticsDirs.Count -eq 0) { return $false }

        $adminsName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "BUILTIN\Administrators" }
        $systemName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "NT AUTHORITY\SYSTEM" }
        $netSvcName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "NT AUTHORITY\NETWORK SERVICE" }

        $sharePrincipals = New-Object System.Collections.Generic.List[string]
        foreach ($candAcc in @($adminsName, $systemName, $netSvcName, "WSS_ADMIN_WPG", "WSS_WPG")) {
            try {
                $null = (New-Object System.Security.Principal.NTAccount($candAcc)).Translate([System.Security.Principal.SecurityIdentifier])
                if (-not $sharePrincipals.Contains($candAcc)) { $sharePrincipals.Add($candAcc) }
            } catch { $null = $_ }
        }
        if ($sharePrincipals.Count -eq 0) {
            $sharePrincipals.Add($adminsName)
            $sharePrincipals.Add($systemName)
            $sharePrincipals.Add($netSvcName)
        }

        $anyCreated = $false
        foreach ($dirInfo in $analyticsDirs) {
            $shareName = $dirInfo.Name
            $fullPath = $dirInfo.FullName
            foreach ($sub in @("EventStore", "AE")) {
                $subPath = Join-Path $fullPath $sub
                if (-not (Test-Path -LiteralPath $subPath)) {
                    New-Item -ItemType Directory -Path $subPath -Force -ErrorAction SilentlyContinue | Out-Null
                }
            }

            $hasSmbCmdlets = [bool](Get-Command Get-SmbShare -ErrorAction SilentlyContinue)
            $existingShare = if ($hasSmbCmdlets) {
                Get-SmbShare -Name $shareName -ErrorAction SilentlyContinue
            } else {
                $escapedShareName = $shareName.Replace("'", "''")
                Get-WmiObject -Class Win32_Share -Filter "Name='$escapedShareName'" -ErrorAction SilentlyContinue
            }
            if (-not $existingShare) {
                try {
                    $acl = Get-Acl -LiteralPath $fullPath -ErrorAction Stop
                    $inheritFlags = [System.Security.AccessControl.InheritanceFlags]"ContainerInherit, ObjectInherit"
                    $propFlags = [System.Security.AccessControl.PropagationFlags]::None
                    foreach ($acc in $sharePrincipals) {
                        try {
                            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "FullControl", $inheritFlags, $propFlags, "Allow")
                            $acl.AddAccessRule($rule)
                        } catch { $null = $_ }
                    }
                    Set-Acl -LiteralPath $fullPath -AclObject $acl -ErrorAction SilentlyContinue
                } catch { $null = $_ }

                $shareCreatedOk = $false
                if ($hasSmbCmdlets -and (Get-Command New-SmbShare -ErrorAction SilentlyContinue)) {
                    try {
                        New-SmbShare -Name $shareName -Path $fullPath -FullAccess $sharePrincipals.ToArray() -ErrorAction Stop | Out-Null
                        $shareCreatedOk = $true
                    } catch { $shareCreatedOk = $false }
                }
                if (-not $shareCreatedOk) {
                    $grantArgs = @("share", "$shareName=$fullPath")
                    foreach ($spAcc in $sharePrincipals) {
                        $grantArgs += "/GRANT:$spAcc,FULL"
                    }
                    & "$env:windir\System32\net.exe" @grantArgs 2>&1 | Out-Null
                }
                $anyCreated = $true
                if (-not $Quiet) {
                    Write-InstallLog "Configured Search Analytics UNC share (least-privilege): \\$env:COMPUTERNAME\$shareName -> $fullPath" "Info"
                }
            }
        }
        return $anyCreated
    } catch {
        return $false
    }
}

function Repair-SP2013WindowsServer2019ReOpenFileBug {
    param([switch]$Quiet)
    try {
        $osBuild = [int][Environment]::OSVersion.Version.Build
        if ($osBuild -lt 17763) { return $true }

        # This kernel32 ReOpenFile(SECURITY_SQOS_PRESENT) issue applies ONLY to SharePoint 2013 (Hive 15) on WS2019+.
        # Never apply on SharePoint 2016/2019/SE (Hive 16).
        $edReOpen = Get-ActiveSpEdition
        if ($edReOpen -notin @("SPF2013", "SPS2013")) { return $true }
        $hiveReOpen = "15"
        $gacDll = "$env:windir\Microsoft.NET\assembly\GAC_MSIL\Microsoft.SharePoint\v4.0_${hiveReOpen}.0.0.0__71e9bce111e9429c\Microsoft.SharePoint.dll"
        if (-not (Test-Path -LiteralPath $gacDll)) { return $true }

        # Zero-DLL-modification compatibility shim (SP2013.ReOpenFileShim):
        # Installs a locally compiled .NET 4.x GAC AppDomainManager that filters the invalid
        # SECURITY_SQOS_PRESENT (0x00100000) flag via a process-local IAT pointer redirect on kernel32!ReOpenFile.
        # Leaves Microsoft.SharePoint.dll 100% untouched (original Microsoft signature & Strong Name intact)
        # and does NOT disable Strong Name verification in the registry.
        $scriptsRoot = if ($PSScriptRoot) { Split-Path -Parent $PSScriptRoot } else { Join-Path (Get-Location).Path "scripts" }
        $shimScript = Join-Path $scriptsRoot "extra\Install-SP2013ReOpenFileShim.ps1"
        if (-not (Test-Path -LiteralPath $shimScript)) {
            $altRoot = if ($script:InstallerRoot) { $script:InstallerRoot } else { Split-Path -Parent $scriptsRoot }
            $shimScript = Join-Path $altRoot "scripts\extra\Install-SP2013ReOpenFileShim.ps1"
        }
        if (-not (Test-Path -LiteralPath $shimScript)) {
            if (-not $Quiet) {
                Write-InstallLog "Warning: SP2013 ReOpenFile compatibility shim script not found at '$shimScript'." "Warning"
            }
            return $false
        }

        if (-not $Quiet) {
            Write-InstallLog "Ensuring Windows Server 2019+ zero-DLL-modification ReOpenFile compatibility shim (SP2013.ReOpenFileShim) is installed..." "Info"
        }

        $shimArgs = @{
            Action                           = "Install"
            RestorePatchedDllIfBackupPresent = $true
            Quiet                            = $true
        }
        if (-not [string]::IsNullOrWhiteSpace([string]$StateDir)) {
            $shimArgs["StateDir"] = [string]$StateDir
        }

        $shimOutput = & $shimScript @shimArgs 2>&1
        if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) {
            throw ("Install-SP2013ReOpenFileShim.ps1 exited with code $LASTEXITCODE. " + (($shimOutput | Out-String).Trim()))
        }

        $shimMarker = Join-Path $StateDir "sp${hiveReOpen}_ws2019_reopenfile_shim.done"
        if (-not [string]::IsNullOrWhiteSpace([string]$StateDir)) {
            try { Set-Content -Path $shimMarker -Value (Get-Date -Format "o") -Encoding UTF8 -Force } catch { $null = $_ }
        }
        if (-not $Quiet) {
            Write-InstallLog "Installed Windows Server 2019+ SP2013.ReOpenFileShim compatibility shim (Microsoft.SharePoint.dll untouched, Strong Name verification intact)." "Success"
        }
        return $true
    } catch {
        if (-not $Quiet) {
            Write-InstallLog "Warning applying Windows Server 2019+ SP2013.ReOpenFileShim compatibility shim: $($_.Exception.Message)" "Warning"
        }
        return $false
    }
}

function Invoke-WorkgroupSddlFix {
    Write-InstallLog "Applying Windows Server 2016+ WORKGROUP SDDL fix for SharePoint Search Analytics UNC shares..." "Info"
    try {
        $null = Repair-SP2013WindowsServer2019ReOpenFileBug
        $lanmanSvc = Get-Service -Name "LanmanServer" -ErrorAction SilentlyContinue
        if ($lanmanSvc) {
            try { Set-Service -Name "LanmanServer" -StartupType Automatic -ErrorAction SilentlyContinue } catch { $null = $_ }
            if ($lanmanSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                try { Start-Service -Name "LanmanServer" -ErrorAction SilentlyContinue } catch { $null = $_ }
            }
        }

        $edSddl = Get-ActiveSpEdition
        $spHiveSddl = if ($edSddl -in @("SPF2010", "SPS2010")) { "14" } elseif ($edSddl -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
        $searchDataDirs = New-Object System.Collections.Generic.List[string]
        if (Get-Command Resolve-SPEditionDataLocation -ErrorAction SilentlyContinue) {
            $cfgDataFix = (Resolve-SPEditionDataLocation -EditionCode $edSddl -StateDir $StateDir).TrimEnd('\')
            if (-not [string]::IsNullOrWhiteSpace($cfgDataFix)) {
                if (-not $searchDataDirs.Contains($cfgDataFix)) { $searchDataDirs.Add($cfgDataFix) }
                $cfgAppsFix = Join-Path $cfgDataFix "Applications"
                if (-not $searchDataDirs.Contains($cfgAppsFix)) { $searchDataDirs.Add($cfgAppsFix) }
            }
        }
        foreach ($regPath in @(
            "HKLM:\SOFTWARE\Microsoft\Office Server\$spHiveSddl.0\Search\Setup",
            "HKLM:\SOFTWARE\Microsoft\Office Server\$spHiveSddl.0\Search\Global\Gathering Manager"
        )) {
            if (Test-Path -LiteralPath $regPath) {
                $props = Get-ItemProperty -LiteralPath $regPath -ErrorAction SilentlyContinue
                foreach ($propName in @("DataDirectory", "DefaultApplicationsPath")) {
                    $val = [string]$props.$propName
                    if (-not [string]::IsNullOrWhiteSpace($val)) {
                        $clean = $val.Trim().TrimEnd('\')
                        if ($clean -imatch '\\Applications$') {
                            $parentClean = Split-Path -Parent $clean
                            if (-not [string]::IsNullOrWhiteSpace($parentClean) -and (-not $searchDataDirs.Contains($parentClean))) {
                                $searchDataDirs.Add($parentClean)
                            }
                        }
                        if (-not $searchDataDirs.Contains($clean)) {
                            $searchDataDirs.Add($clean)
                        }
                    }
                }
            }
        }
        foreach ($defaultDir in @(
            "C:\Program Files\Windows SharePoint Services\$spHiveSddl.0\Data",
            "C:\Program Files\Windows SharePoint Services\$spHiveSddl.0\Data\Applications",
            "C:\Program Files\Microsoft Office Servers\$spHiveSddl.0\Data"
        )) {
            if (-not $searchDataDirs.Contains($defaultDir)) {
                $searchDataDirs.Add($defaultDir)
            }
        }

        $adminsName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "BUILTIN\Administrators" }
        $systemName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "NT AUTHORITY\SYSTEM" }
        $netSvcName = try {
            (New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")).Translate([System.Security.Principal.NTAccount]).Value
        } catch { "NT AUTHORITY\NETWORK SERVICE" }

        foreach ($dirPath in $searchDataDirs) {
            try {
                if (-not (Test-Path -LiteralPath $dirPath)) {
                    New-Item -ItemType Directory -Path $dirPath -Force -ErrorAction SilentlyContinue | Out-Null
                }
                if (Test-Path -LiteralPath $dirPath) {
                    $acl = Get-Acl -LiteralPath $dirPath -ErrorAction Stop
                    $inheritFlags = [System.Security.AccessControl.InheritanceFlags]"ContainerInherit, ObjectInherit"
                    $propFlags = [System.Security.AccessControl.PropagationFlags]::None
                    foreach ($acc in @($adminsName, $systemName, $netSvcName, "WSS_ADMIN_WPG", "WSS_WPG")) {
                        try {
                            $rule = New-Object System.Security.AccessControl.FileSystemAccessRule($acc, "FullControl", $inheritFlags, $propFlags, "Allow")
                            $acl.AddAccessRule($rule)
                        } catch { $null = $_ }
                    }
                    Set-Acl -LiteralPath $dirPath -AclObject $acl -ErrorAction SilentlyContinue
                }
            } catch { $null = $_ }
        }

        $createdNow = Ensure-SPStandaloneAnalyticsShares
        if ($createdNow) {
            Write-InstallLog "Created Search Analytics UNC share(s) for existing SearchServiceApplication." "Success"
        } else {
            Write-InstallLog "Prepared Search Analytics directories, NTFS ACLs, and armed live PSConfig SDDL share monitor." "Success"
        }

        $sddlFixDone = Join-Path $StateDir "workgroup_sddl_fix.done"
        Set-Content -Path $sddlFixDone -Value (Get-Date -Format "o") -Encoding UTF8 -Force
        return $true
    } catch {
        Write-InstallLog "Failed to apply WORKGROUP SDDL fix: $($_.Exception.Message)" "Error"
        return $false
    }
}

function Ensure-SPWcfDataServices56GacRegistered {
    try {
        $wcfDir = "${env:ProgramFiles(x86)}\Microsoft WCF Data Services\5.6\bin\.NETFramework"
        if (-not (Test-Path -LiteralPath $wcfDir)) {
            $wcfDir = "$env:ProgramFiles\Microsoft WCF Data Services\5.6\bin\.NETFramework"
        }
        if (-not (Test-Path -LiteralPath $wcfDir)) { return $false }
        $coreDlls = @(
            "Microsoft.Data.Edm.dll",
            "Microsoft.Data.OData.dll",
            "Microsoft.Data.Services.dll",
            "Microsoft.Data.Services.Client.dll",
            "System.Spatial.dll"
        )
        $missingInGac = $false
        foreach ($cn in $coreDlls) {
            $asmSimple = [System.IO.Path]::GetFileNameWithoutExtension($cn)
            if (-not (Test-Path -LiteralPath "$env:windir\Microsoft.NET\assembly\GAC_MSIL\$asmSimple")) {
                $missingInGac = $true
                break
            }
        }
        if (-not $missingInGac) { return $true }
        Write-InstallLog "Registering WCF Data Services 5.6.0 (.NET 4.0) assemblies in CLR v4 GAC..." "Info"
        [void][System.Reflection.Assembly]::Load("System.EnterpriseServices, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a")
        $pub = New-Object System.EnterpriseServices.Internal.Publish
        foreach ($dllItem in @(Get-ChildItem -LiteralPath $wcfDir -Filter "*.dll" -Recurse -File -ErrorAction SilentlyContinue)) {
            if ($dllItem.Name -match '^(Microsoft\.Data\.|System\.Spatial)') {
                $pub.GacInstall($dllItem.FullName)
            }
        }
        Write-InstallLog "Registered WCF Data Services 5.6.0 assemblies in CLR v4 GAC [OK]." "Success"
        return $true
    } catch {
        Write-InstallLog "Warning registering WCF Data Services 5.6.0 in GAC: $($_.Exception.Message)" "Warning"
        return $false
    }
}

function Invoke-RunPSConfig {
    param([switch]$ForceRun)
    Write-InstallLog "Running SQL audit, SharePoint farm configuration, and database upgrade..." "Info"
    if ($script:GUIController) {
        $script:GUIController.SetSubProgress(2.0, "Auditing SQL Server connection and SharePoint farm prerequisites...")
    }
    $forceConfigWindow = $false
    if ($script:GUIController -and $script:GUIController.PSObject.Properties['OpenPsConfigWizard']) {
        $forceConfigWindow = [bool]$script:GUIController.OpenPsConfigWizard
    } else {
        $wizFlagFile = Join-Path $StateDir "open_psconfig_wizard.txt"
        if (Test-Path -LiteralPath $wizFlagFile -ErrorAction SilentlyContinue) {
            $rawFlag = (Get-Content -LiteralPath $wizFlagFile -Raw -ErrorAction SilentlyContinue)
            if ($rawFlag -and $rawFlag.Trim() -in @("1", "true", "True", "yes")) {
                $forceConfigWindow = $true
            }
        }
    }
    $null = Ensure-SPWcfDataServices56GacRegistered
    $null = Repair-SP2013WindowsServer2019ReOpenFileBug

    $config = if (Test-Path -LiteralPath $InstallModeFile) { try { [System.IO.File]::ReadAllLines($InstallModeFile, [System.Text.Encoding]::UTF8) } catch { @() } } else { @() }
    $installModeRaw = if ($config.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($config[0])) { $config[0].Trim() } else { "" }
    $installMode = Resolve-SPEffectiveInstallMode -ModeInput $installModeRaw -PersistIfCoerced
    if (Test-Path -LiteralPath $InstallModeFile) {
        $config = try { [System.IO.File]::ReadAllLines($InstallModeFile, [System.Text.Encoding]::UTF8) } catch { @() }
    }

    # Always restore genuine SQL Server version in case a previous Stand-alone run spoofed CurrentVersion=10.50.*
    $regScriptPsCfg = Join-Path $ScriptDir "scripts\Set-SPSqlStandaloneRegistry.ps1"
    if (Test-Path -LiteralPath $regScriptPsCfg) {
        try { $null = & $regScriptPsCfg -Action RestoreTrueVersion -InstanceName "SHAREPOINT" -SpEdition $edPsCfg } catch { $null = $_ }
    }

    Write-InstallLog "Verifying network parameters, ports, and SQL database engine..." "Info"
    $sqlInstance = $null

    if ($installMode -eq "2") {
        $sqlInstance = "localhost\SHAREPOINT"
        $TargetAlias = "Local instance"
        Write-InstallLog "Stand-alone mode: Using local instance $sqlInstance" "Info"
    } else {
        $TargetAlias = "sql-server"
        if ($installMode -eq "3") {
            Set-SqlAliasRegistry -AliasName "sql-server" -TargetServer "localhost\SHAREPOINT"
        }
        $AliasValue = ""
        foreach ($candAl in @("sql-server", "sql-complete", "sql-single-server-farm")) {
            $avTry = Get-SqlAliasRegistry -AliasName $candAl
            if (-not [string]::IsNullOrWhiteSpace($avTry)) {
                $AliasValue = $avTry
                break
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($AliasValue)) {
            $sqlInstance = $AliasValue
        } elseif ($installMode -eq "3") {
            $sqlInstance = "localhost\SHAREPOINT"
        }
    }

    $portDiag = Test-SharePointPortsAndFirewall -SqlHost $sqlInstance -SqlInstanceName $TargetAlias -InstallMode $installMode

    if ($installMode -eq "1" -and (-not $portDiag.SqlPortOk -or -not $sqlInstance)) {
        Write-InstallLog "Detected connection issue with SQL Server ($TargetAlias -> $sqlInstance)." "Warning"
        $sqlInstance = Resolve-SqlTargetConnection -AliasName $TargetAlias -TargetServer $(if ($sqlInstance) { $sqlInstance } else { "NO_ADDRESS" }) -InstallMode $installMode -InstallModeFilePath $InstallModeFile
    }

    if ($sqlInstance) {
        $connCheck = $null
        try {
            Initialize-SPSqlTlsAndLocalInstance -EnsureRunning
            $checkConnStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
                New-SPSqlSafeConnectionString -ServerInstance $sqlInstance -Database "master" -ConnectTimeout 5
            } else {
                $csbChk = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                $csbChk["Data Source"] = $sqlInstance
                $csbChk["Initial Catalog"] = "master"
                $csbChk["Integrated Security"] = $true
                $csbChk["Encrypt"] = $false
                $csbChk["TrustServerCertificate"] = $true
                $csbChk["Connect Timeout"] = 5
                $csbChk.ConnectionString
            }
            $connCheck = New-Object System.Data.SqlClient.SqlConnection($checkConnStr)
            $connCheck.Open()
            $staleDbs = @()
            $cmdCheck = $connCheck.CreateCommand()
            $rdr = $null
            try {
                $cmdCheck.CommandText = "SELECT name FROM sys.databases WHERE name IN ('SharePoint_Config', 'SharePoint_AdminContent') OR name LIKE 'SharePoint_Config_%' OR name LIKE 'SharePoint_AdminContent_%'"
                $rdr = $cmdCheck.ExecuteReader()
                while ($rdr.Read()) { $staleDbs += $rdr.GetString(0) }
            } finally {
                if ($rdr) { try { $rdr.Close(); $rdr.Dispose() } catch { $null = $_ } }
                if ($cmdCheck) { try { $cmdCheck.Dispose() } catch { $null = $_ } }
            }

            $edPsCfg = Get-ActiveSpEdition
            $spHivePsCfg = if ($edPsCfg -in @("SPF2010", "SPS2010")) { "14" } elseif ($edPsCfg -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
            $psConfigState = Get-ProgressStepState -StepKey "psconfig"
            $cfgDbRegCheck = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHivePsCfg.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
            if ($staleDbs.Count -gt 0 -and $psConfigState.Status -ne "ok" -and -not ($cfgDbRegCheck -and $cfgDbRegCheck.dsn)) {
                Write-InstallLog "Detected existing databases from a previous configuration attempt on '$sqlInstance': $($staleDbs -join ', ')" "Warning"
                # NEVER auto-drop databases in Mode 1 (remote/shared SQL) and NEVER drop unattended without explicit user consent!
                if ($installMode -eq "1") {
                    Write-InstallLog "Mode 1 (remote/shared SQL): automatic DROP DATABASE is disabled to protect existing farm databases. Use the Configuration Wizard to join the existing farm or clean orphaned databases manually." "Warning"
                } else {
                    $shouldDropStale = $false
                    if ([Environment]::UserInteractive) {
                        Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
                        $cleanAns = [System.Windows.Forms.MessageBox]::Show(
                            "Detected existing local SharePoint databases on '$sqlInstance':`n$($staleDbs -join ', ')`n`nDo you want to PERMANENTLY DROP these databases before creating a new farm?",
                            "Confirm DROP DATABASE",
                            [System.Windows.Forms.MessageBoxButtons]::YesNo,
                            [System.Windows.Forms.MessageBoxIcon]::Warning,
                            [System.Windows.Forms.MessageBoxDefaultButton]::Button2
                        )
                        $shouldDropStale = ($cleanAns -eq [System.Windows.Forms.DialogResult]::Yes)
                    } else {
                        Write-InstallLog "Non-interactive session: refusing to drop existing databases ($($staleDbs -join ', ')) without explicit confirmation." "Warning"
                    }
                    if ($shouldDropStale) {
                        foreach ($sdb in $staleDbs) {
                            $safeSdb = $sdb.Replace("]", "]]")
                            Write-InstallLog "Dropping incomplete database: $sdb..." "Info"
                            $dropCmd = $connCheck.CreateCommand()
                            try {
                                $dropCmd.CommandTimeout = 60
                                $dropCmd.CommandText = "IF EXISTS (SELECT 1 FROM sys.databases WHERE name = @dbName AND state_desc = 'ONLINE') BEGIN ALTER DATABASE [$safeSdb] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; END; DROP DATABASE [$safeSdb];"
                                $null = $dropCmd.Parameters.AddWithValue("@dbName", $sdb)
                                $dropCmd.ExecuteNonQuery() | Out-Null
                                Write-InstallLog "Dropped database: $sdb" "Success"
                            } finally {
                                $dropCmd.Dispose()
                            }
                        }
                    }
                }
            }

            # Apply Microsoft least-privilege SQL grants via Invoke-SPSqlScriptFileAdoNet:
            # - Mode 1 (Remote/Shared SQL): ONLY the active Setup account gets dbcreator + securityadmin (never FarmAccount/AppPool/Services/Search).
            # - Mode 3 (Local Single-Server Farm SQL): ONLY Setup/Admin accounts get local SetupAdmin; SharePoint creates Farm/AppPool/Services/Search logins automatically.
            # - Mode 2 (Stand-alone local SQL Express): NetworkService + local setup admins.
            try {
                $netSvcSid = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")
                $netSvcAccount = $netSvcSid.Translate([System.Security.Principal.NTAccount]).Value
                $curAccount = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

                $psRolePrio = @{ "ConnectOnly" = 1; "FarmRoles" = 2; "SetupAdmin" = 3 }
                $psLoginRoles = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
                $regPsRole = {
                    param([string]$Acc, [string]$Prof)
                    if ([string]::IsNullOrWhiteSpace($Acc) -or ($Acc -match '^\.\\')) { return }
                    $np = if ($psRolePrio.ContainsKey($Prof)) { $psRolePrio[$Prof] } else { 1 }
                    $cp = if ($psLoginRoles.ContainsKey($Acc)) { $psRolePrio[$psLoginRoles[$Acc]] } else { 0 }
                    if ($np -gt $cp) { $psLoginRoles[$Acc] = $Prof }
                }

                if ($installMode -eq "2") {
                    & $regPsRole $netSvcAccount "SetupAdmin"
                    & $regPsRole $curAccount "SetupAdmin"
                    if ($detectedUser) { & $regPsRole $detectedUser "SetupAdmin" }
                } elseif ($installMode -eq "3") {
                    & $regPsRole $curAccount "SetupAdmin"
                    if ($detectedUser) { & $regPsRole $detectedUser "SetupAdmin" }
                    $accCfgPathPs = Join-Path $StateDir "sp_accounts_config.json"
                    if (Test-Path -LiteralPath $accCfgPathPs) {
                        try {
                            $accObjPs = Get-Content -LiteralPath $accCfgPathPs -Raw -Encoding UTF8 | ConvertFrom-Json
                            if ($accObjPs -and $accObjPs.PSObject.Properties["InstallAccount"]) {
                                & $regPsRole ([string]$accObjPs.InstallAccount) "SetupAdmin"
                            }
                        } catch { $null = $_ }
                    }
                } else {
                    # Mode 1 (Remote/Shared SQL): strictly only the active Setup account running PSConfig (dbcreator + securityadmin)
                    $activeSetupSqlAcct = if (-not [string]::IsNullOrWhiteSpace($curAccount) -and $curAccount -notmatch '(?i)SYSTEM$|Network\s*Service|Local\s*Service') {
                        $curAccount
                    } elseif (-not [string]::IsNullOrWhiteSpace($detectedUser)) {
                        $detectedUser
                    } else { "" }
                    if (-not [string]::IsNullOrWhiteSpace($activeSetupSqlAcct)) {
                        & $regPsRole $activeSetupSqlAcct "FarmRoles"
                    }
                }

                $grantSqlFile = Join-Path $ScriptDir "scripts\sql\grant_permissions.sql"
                if (-not (Test-Path -LiteralPath $grantSqlFile)) { $grantSqlFile = Join-Path $ScriptDir "tools\sql\grant_permissions.sql" }
                if (Test-Path -LiteralPath $grantSqlFile) {
                    $msdbPubPs = if ($installMode -eq "2") { "1" } else { "0" }
                    $msdbDonePs = $false
                    foreach ($loginKey in $psLoginRoles.Keys) {
                        $curMsdbPs = if (($msdbPubPs -eq "1") -and (-not $msdbDonePs)) { $msdbDonePs = $true; "1" } else { "0" }
                        Invoke-SPSqlScriptFileAdoNet -ServerInstance $sqlInstance -SqlFilePath $grantSqlFile -Variables @{
                            SqlLogin                  = $loginKey
                            RoleProfile               = [string]$psLoginRoles[$loginKey]
                            GrantStandaloneMsdbPublic = $curMsdbPs
                        }
                    }
                }
            }
            catch { $null = $_ }
        }
        catch { $null = $_ } finally {
            if ($connCheck) { try { $connCheck.Close(); $connCheck.Dispose() } catch { $null = $_ } }
        }
    }

    $edPsCfg = Get-ActiveSpEdition
    $spHivePsCfg = if ($edPsCfg -in @("SPF2010", "SPS2010")) { "14" } elseif ($edPsCfg -in @("SPF2013", "SPS2013")) { "15" } else { "16" }
    $cfgDbReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHivePsCfg.0\Secure\ConfigDB" -ErrorAction SilentlyContinue
    $psconfigDonePath = Join-Path $StateDir "psconfig.done"
    if (-not $ForceRun -and $Phase -ne "PSConfigOnly" -and $cfgDbReg -and $cfgDbReg.dsn -and (Test-Path -LiteralPath $psconfigDonePath)) {
        Write-InstallLog "Detected active and configured SharePoint farm configuration database in ConfigDB registry." "Success"
        if ($script:GUIController) {
            $script:GUIController.SetSubProgress(100.0, "SharePoint farm configuration already verified.")
        }
        return $true
    }

    Write-InstallLog "Launching SharePoint Products Configuration Wizard..." "Info"
    $savedFarmCfgWiz = $null
    $savedFarmCfgPath = Join-Path $StateDir "sp_farm_config.json"
    if (Test-Path -LiteralPath $savedFarmCfgPath) {
        try { $savedFarmCfgWiz = Get-Content -LiteralPath $savedFarmCfgPath -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $savedFarmCfgWiz = $null }
    }
    $defaultSrv = if ($installMode -eq "1") {
        $existingComp = Get-SqlAliasRegistry -AliasName "sql-server"
        if (-not $existingComp) { $existingComp = Get-SqlAliasRegistry -AliasName "sql-complete" }
        $cTarget = if ($savedFarmCfgWiz -and $savedFarmCfgWiz.TargetServer) { [string]$savedFarmCfgWiz.TargetServer } elseif ($existingComp) { $existingComp } else { "localhost\SHAREPOINT" }
        "sql-server ($cTarget)"
    } elseif ($installMode -eq "3") {
        $t3 = if ($savedFarmCfgWiz -and $savedFarmCfgWiz.TargetServer) { [string]$savedFarmCfgWiz.TargetServer } else { "localhost\SHAREPOINT" }
        "sql-server ($t3)"
    } elseif ($sqlInstance) {
        $sqlInstance
    } else {
        "localhost\SHAREPOINT"
    }

    $domStPs = Get-SPHostDomainState
    $isDomainJoined = [bool]$domStPs.IsDomainJoined
    $curIdentity = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    $autoAccount = if (-not [string]::IsNullOrWhiteSpace($detectedUser)) {
        $detectedUser
    } elseif ($isDomainJoined) {
        $curIdentity
    } else {
        '.\Administrator'
    }

    $unwrapPsPlain = {
        param($Val)
        if ($null -eq $Val) { return "" }
        if ($Val -isnot [string] -and $Val.PSObject -and $Val.PSObject.Properties['value'] -and $Val.PSObject.Properties['PSPath']) {
            return [string]$Val.value
        }
        $sv = [string]$Val
        if ($sv -match '(?is)^@\{value=(.*?);\s*PSPath=') {
            return $matches[1]
        }
        return $sv
    }

    $testPsLooksLikePath = {
        param([string]$Val)
        if ([string]::IsNullOrWhiteSpace($Val)) { return $false }
        $tv = $Val.Trim()
        return ($tv -match '^[A-Za-z]:[\\/]' -or $tv -match '^\\\\[^\\]+\\[^\\]+' -or $tv -match '^(?i)Microsoft\.PowerShell\.Core\\FileSystem::' -or $tv -match '(?i)^@\{value=|PSPath=|PSParentPath=|PSChildName=')
    }

    $savedSettingsPs = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }

    $cfgAccount = if ($config.Count -gt 2 -and -not [string]::IsNullOrWhiteSpace($config[2]) -and $config[2] -ne '.\Administrator') {
        (& $unwrapPsPlain $config[2]).Trim()
    } elseif ($savedSettingsPs -and -not [string]::IsNullOrWhiteSpace((& $unwrapPsPlain $savedSettingsPs.FarmUser))) {
        (& $unwrapPsPlain $savedSettingsPs.FarmUser).Trim()
    } else {
        $autoAccount
    }
    $cfgPass = if ($config.Count -gt 3 -and -not [string]::IsNullOrWhiteSpace($config[3])) {
        & $unwrapPsPlain $config[3]
    } elseif ($savedSettingsPs -and -not [string]::IsNullOrWhiteSpace((& $unwrapPsPlain $savedSettingsPs.FarmPassword))) {
        & $unwrapPsPlain $savedSettingsPs.FarmPassword
    } else {
        'q1!'
    }
    $cfgPassphrase = if ($config.Count -gt 4 -and -not [string]::IsNullOrWhiteSpace($config[4])) {
        & $unwrapPsPlain $config[4]
    } elseif ($savedSettingsPs -and -not [string]::IsNullOrWhiteSpace((& $unwrapPsPlain $savedSettingsPs.FarmPassphrase))) {
        & $unwrapPsPlain $savedSettingsPs.FarmPassphrase
    } else {
        'Pa$$w0rd'
    }
    $cfgPort = 8080
    $defaultAuth = "NTLM"

    $accObjWiz = $null
    $accCfgPathWiz = Join-Path $StateDir "sp_accounts_config.json"
    if ($installMode -ne "2" -and (Test-Path -LiteralPath $accCfgPathWiz)) {
        try {
            $accObjWiz = Get-Content -LiteralPath $accCfgPathWiz -Raw -Encoding UTF8 | ConvertFrom-Json
            $accFarmW = & $unwrapPsPlain $accObjWiz.FarmAccount
            $accPassW = & $unwrapPsPlain $accObjWiz.AccountPassword
            $accPhrW  = & $unwrapPsPlain $accObjWiz.FarmPassphrase
            if (-not [string]::IsNullOrWhiteSpace($accFarmW)) { $cfgAccount = $accFarmW.Trim() }
            if (-not [string]::IsNullOrWhiteSpace($accPassW)) { $cfgPass = $accPassW }
            if (-not [string]::IsNullOrWhiteSpace($accPhrW))  { $cfgPassphrase = $accPhrW }
            if ($accObjWiz.SpAuthMode -match 'Kerberos|Negotiate') {
                $accAppW = & $unwrapPsPlain $accObjWiz.AppPoolAccount
                $accHostW = if ($accObjWiz.PSObject.Properties['SpWebHost']) { (& $unwrapPsPlain $accObjWiz.SpWebHost).Trim() } else { "" }
                $spnSharesCaHost = [string]::IsNullOrWhiteSpace($accHostW) -or (($accHostW -split '\.')[0] -ieq $env:COMPUTERNAME)
                if (-not [string]::IsNullOrWhiteSpace($accAppW) -and -not [string]::IsNullOrWhiteSpace($accFarmW) -and ($accAppW.Trim() -ine $accFarmW.Trim()) -and $spnSharesCaHost) {
                    $defaultAuth = "NTLM"
                    Write-InstallLog "Kerberos enabled for Content Web Application ('$accAppW' owns HTTP/$($env:COMPUTERNAME)); keeping Central Administration (:8080, '$accFarmW') on NTLM to prevent Kerberos SPN collision." "Info"
                } else {
                    $defaultAuth = "Negotiate"
                }
            }
        } catch { $null = $_ }
    } elseif ($installMode -eq "3" -and $isDomainJoined) {
        try {
            $accModPs = Join-Path $ScriptDir "scripts\modules\SPInstaller.Accounts.ps1"
            if (-not (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $accModPs)) {
                . $accModPs
            }
            if (Get-Command Get-SPAccountsConfiguration -ErrorAction SilentlyContinue) {
                $accObjWiz = Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3"
                if ($accObjWiz) {
                    $null = Invoke-SPProvisionAccountsAndSpns -Config $accObjWiz -StateDir $StateDir
                    $accFarmW = & $unwrapPsPlain $accObjWiz.FarmAccount
                    $accPassW = & $unwrapPsPlain $accObjWiz.AccountPassword
                    $accPhrW  = & $unwrapPsPlain $accObjWiz.FarmPassphrase
                    if (-not [string]::IsNullOrWhiteSpace($accFarmW)) { $cfgAccount = $accFarmW.Trim() }
                    if (-not [string]::IsNullOrWhiteSpace($accPassW)) { $cfgPass = $accPassW }
                    if (-not [string]::IsNullOrWhiteSpace($accPhrW))  { $cfgPassphrase = $accPhrW }
                }
            }
        } catch { $null = $_ }
    }

    # Apply pre-configured wizard values (from sp_farm_config.json) when matching the current install mode
    $defaultCfgDbWiz = "SharePoint_Config"
    $defaultAdmDbWiz = "SharePoint_AdminContent"
    if ($savedFarmCfgWiz -and (-not $savedFarmCfgWiz.InstallMode -or ([string]$savedFarmCfgWiz.InstallMode -eq $installMode))) {
        if ($savedFarmCfgWiz.PSObject.Properties['Database'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.Database)) { $defaultCfgDbWiz = ([string]$savedFarmCfgWiz.Database).Trim() }
        if ($savedFarmCfgWiz.PSObject.Properties['AdminContentDb'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.AdminContentDb)) { $defaultAdmDbWiz = ([string]$savedFarmCfgWiz.AdminContentDb).Trim() }
        if ($savedFarmCfgWiz.PSObject.Properties['Port'] -and [int]$savedFarmCfgWiz.Port -ge 1 -and [int]$savedFarmCfgWiz.Port -le 65535) { $cfgPort = [int]$savedFarmCfgWiz.Port }
        if ($savedFarmCfgWiz.PSObject.Properties['AuthMode'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.AuthMode)) { $defaultAuth = ([string]$savedFarmCfgWiz.AuthMode).Trim() }
        if ($installMode -ne "2" -and $savedFarmCfgWiz.PSObject.Properties['User'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.User) -and (-not (& $testPsLooksLikePath ([string]$savedFarmCfgWiz.User)))) {
            $cfgAccount = ([string]$savedFarmCfgWiz.User).Trim()
        }
    }

    # Defensive sanitization: never pass a folder path as password or passphrase
    if (& $testPsLooksLikePath $cfgPass) {
        Write-InstallLog "Detected a folder path inside stored farm password value; clearing invalid value before opening PSConfig." "Warning"
        $cfgPass = 'q1!'
    }
    if (& $testPsLooksLikePath $cfgPassphrase) {
        Write-InstallLog "Detected a folder path inside stored farm passphrase value; resetting to default before opening PSConfig." "Warning"
        $cfgPassphrase = 'Pa$$w0rd'
    }

    if ($installMode -in @("1", "3") -and $isDomainJoined) {
        $isInvalidFarmAcct = ($cfgAccount -eq "NT AUTHORITY\NetworkService") -or ($cfgAccount -eq ".\Administrator") -or ($cfgAccount -match '^(?:\.|' + [regex]::Escape([string]$env:COMPUTERNAME) + ')\\')
        if ($isInvalidFarmAcct) {
            if ($accObjWiz -and -not [string]::IsNullOrWhiteSpace($accObjWiz.FarmAccount)) {
                $cfgAccount = [string]$accObjWiz.FarmAccount.Trim()
            } else {
                $resolvedDomAcc = Resolve-SPValidWindowsAccount -AccountName $cfgAccount
                if (-not [string]::IsNullOrWhiteSpace($resolvedDomAcc) -and $resolvedDomAcc -notmatch ('^' + [regex]::Escape([string]$env:COMPUTERNAME) + '\\')) {
                    $cfgAccount = $resolvedDomAcc
                } elseif ($domStPs.DomainNetBios) {
                    $shortCandidate = if ($cfgAccount -match '^[^\\]+\\(.+)$' -and $cfgAccount -ne 'NT AUTHORITY\NetworkService') { $matches[1] } else { "sp-farm" }
                    $cfgAccount = "$($domStPs.DomainNetBios)\$shortCandidate"
                }
            }
        }
    }

    $configuredDataRoot = if (Get-Command Resolve-SPEditionDataLocation -ErrorAction SilentlyContinue) {
        (Resolve-SPEditionDataLocation -EditionCode (Get-ActiveSpEdition) -StateDir $StateDir).TrimEnd('\')
    } else {
        ""
    }
    $defaultDataLoc = if ($installMode -eq "2") {
        $gathReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office Server\$spHivePsCfg.0\Search\Global\Gathering Manager" -ErrorAction SilentlyContinue
        if (-not [string]::IsNullOrWhiteSpace($configuredDataRoot)) {
            if ($configuredDataRoot -imatch '\\Applications$') { $configuredDataRoot } else { Join-Path $configuredDataRoot "Applications" }
        } elseif ($gathReg -and -not [string]::IsNullOrWhiteSpace($gathReg.DefaultApplicationsPath)) {
            $gathReg.DefaultApplicationsPath
        } else {
            "C:\Program Files\Windows SharePoint Services\$spHivePsCfg.0\Data\Applications"
        }
    } else {
        $srchSetupReg = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office Server\$spHivePsCfg.0\Search\Setup" -ErrorAction SilentlyContinue
        if (-not [string]::IsNullOrWhiteSpace($configuredDataRoot)) {
            $configuredDataRoot
        } elseif ($srchSetupReg -and -not [string]::IsNullOrWhiteSpace($srchSetupReg.DataDirectory)) {
            $srchSetupReg.DataDirectory
        } else {
            "C:\Program Files\Microsoft Office Servers\$spHivePsCfg.0\Data"
        }
    }

    if ($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['DataLocation'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.DataLocation)) {
        $savedDataLocWiz = ([string]$savedFarmCfgWiz.DataLocation).Trim()
        if ($savedDataLocWiz -match '^[A-Za-z]:\\') {
            $defaultDataLoc = $savedDataLocWiz
        }
    }

    if ($installMode -ne "2") {
        $aliasToEnsure = "sql-server"
        $targetToEnsure = if ($installMode -eq "3") {
            "localhost\SHAREPOINT"
        } elseif ($sqlInstance) {
            $sqlInstance
        } else {
            $existingComp = Get-SqlAliasRegistry -AliasName "sql-server"
            if (-not $existingComp) { $existingComp = Get-SqlAliasRegistry -AliasName "sql-complete" }
            if ($existingComp) { $existingComp } else { "localhost\SHAREPOINT" }
        }
        Set-SqlAliasRegistry -AliasName $aliasToEnsure -TargetServer $targetToEnsure
    }

    $isExistingFarmNow = [bool]($cfgDbReg -and $cfgDbReg.dsn)
    $defaultMinRole = if ($spHivePsCfg -eq "16") {
        if ($installMode -eq "3") { "SingleServerFarm" } else { "Application" }
    } else {
        ""
    }

    # Ensure AppFabric PowerShell module path and all pre-PSConfig OS/WSS/SDDL/DC repairs run BEFORE
    # Show-SharePointConfigDialog opens, so 'Execute live in this window' gets the exact same protections as non-wizard CLI!
    $afPsModDirPsCfg = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\PowershellModules"
    if ((Test-Path -LiteralPath $afPsModDirPsCfg) -and ($env:PSModulePath -notlike "*$afPsModDirPsCfg*")) {
        $env:PSModulePath = "$env:PSModulePath;$afPsModDirPsCfg"
    }
    $null = Ensure-SP2010Clr2GacCompatibility
    if ($spHivePsCfg -eq "15") {
        Ensure-SP2013DocumentConversionsAppServerAck
    }
    if ($spHivePsCfg -in @("15", "16")) {
        if ([int][Environment]::OSVersion.Version.Build -le 7601) {
            $appHostCfg = "$env:windir\System32\inetsrv\config\applicationHost.config"
            $aspRegExe  = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\aspnet_regiis.exe"
            if ((Test-Path -LiteralPath $appHostCfg) -and (Test-Path -LiteralPath $aspRegExe)) {
                $rawAppHost = Get-Content -LiteralPath $appHostCfg -Raw -ErrorAction SilentlyContinue
                if ($rawAppHost -match 'System\.ServiceModel,\s*Version=3\.0\.0\.0[^>]*preCondition="managedHandler"') {
                    Write-InstallLog "[IIS 7.5] Repairing WCF v3.0/v4.0 runtimeVersion preconditions (aspnet_regiis.exe -iru, KB2015129) before PSConfig..." "Info"
                    $pAspFix = Start-Process -FilePath $aspRegExe -ArgumentList "-iru" -WindowStyle Hidden -PassThru
                    Wait-SPProcessResponsive -Process $pAspFix
                }
            }
        }
        $null = Repair-SP2013WindowsServer2019ReOpenFileBug
        $csObjPre = try { Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue } catch { $null }
        if (-not ($csObjPre -and $csObjPre.PartOfDomain)) {
            $null = Invoke-WorkgroupSddlFix
        }
    }
    $preDataRootClean = if (-not [string]::IsNullOrWhiteSpace($defaultDataLoc)) {
        ($defaultDataLoc.Trim().TrimEnd('\') -replace '(?i)\\Applications$', '')
    } else { "" }
    Sync-SPWssServerRoleRegistry -HiveVersion $spHivePsCfg -InstallMode $installMode -EditionCode $edPsCfg
    Ensure-SPDomainControllerSearchAndWpgPermissions -HiveVersion $spHivePsCfg -DataDirectory $preDataRootClean -AccountsConfig $accObjWiz -FarmAccount $cfgAccount

    $dialogResult = $null
    if ((-not $forceConfigWindow) -and $script:GUIController -and $script:GUIController.IsRunning -and $Phase -ne "PSConfigOnly") {
        $wizModAutoPath = Join-Path $ScriptDir "scripts\modules\SPInstaller.ConfigWizard.ps1"
        if (-not (Get-Command ConvertFrom-SPFarmConfigToStage2Spec -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $wizModAutoPath)) {
            try { . $wizModAutoPath } catch { $null = $_ }
        }
        $autoPostFarmCfg = $null
        if ($savedFarmCfgWiz -and (Get-Command ConvertFrom-SPFarmConfigToStage2Spec -ErrorAction SilentlyContinue)) {
            $autoPostFarmCfg = ConvertFrom-SPFarmConfigToStage2Spec `
                -FarmConfig $savedFarmCfgWiz `
                -AccountsConfig $accObjWiz `
                -InstallMode $installMode `
                -FarmAccount $cfgAccount `
                -FarmPassword $cfgPass `
                -FarmPassphrase $cfgPassphrase `
                -IsExistingFarm $isExistingFarmNow
        }
        if ($installMode -eq "2") {
            Write-InstallLog "Stand-alone mode: running automated SharePoint configuration (psconfig.exe -cmd standaloneconfig)..." "Info"
            $dialogResult = @{
                Action              = "RunCliConfig"
                EditionCode         = $edPsCfg
                InstallMode         = "2"
                FarmOperation       = "Standalone"
                IsNewFarm           = $true
                Server              = "localhost\SHAREPOINT"
                TargetServer        = "localhost\SHAREPOINT"
                Database            = "SharePoint_Config"
                AdminContentDb      = "SharePoint_AdminContent"
                User                = "NT AUTHORITY\NetworkService"
                Password            = ""
                Passphrase          = $cfgPassphrase
                AuthMode            = "NTLM"
                Port                = $cfgPort
                HostCentralAdmin    = $true
                ServerRole          = ""
                DataLocation        = $defaultDataLoc
                SkipHelpCollections = $false
                Stage2Executed      = $false
                PostFarmConfig      = $autoPostFarmCfg
            }
        } else {
            $aliasToUse = "sql-server"
            $targetToSet = if ($installMode -eq "3") {
                "localhost\SHAREPOINT"
            } elseif ($sqlInstance) {
                $sqlInstance
            } else {
                $existingComp = Get-SqlAliasRegistry -AliasName "sql-server"
                if (-not $existingComp) { $existingComp = Get-SqlAliasRegistry -AliasName "sql-complete" }
                if ($existingComp) { $existingComp } else { "localhost\SHAREPOINT" }
            }
            Set-SqlAliasRegistry -AliasName $aliasToUse -TargetServer $targetToSet
            Write-InstallLog "Mode ${installMode}: running automated SharePoint farm configuration (Server='$aliasToUse' -> '$targetToSet', Account='$cfgAccount', Auth='$defaultAuth', Port=$cfgPort)..." "Info"
            $autoSkipHelp = [bool]($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['SkipHelpCollections'] -and $savedFarmCfgWiz.SkipHelpCollections)
            $autoSkipDc   = [bool]($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['SkipRegisterAsDistributedCacheHost'] -and $savedFarmCfgWiz.SkipRegisterAsDistributedCacheHost)
            $autoHostCa   = if ($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['HostCentralAdmin'] -and $null -ne $savedFarmCfgWiz.HostCentralAdmin) { [bool]$savedFarmCfgWiz.HostCentralAdmin } else { (-not $isExistingFarmNow) }
            $autoRole     = if ($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['ServerRole'] -and -not [string]::IsNullOrWhiteSpace([string]$savedFarmCfgWiz.ServerRole)) { ([string]$savedFarmCfgWiz.ServerRole).Trim() } else { $defaultMinRole }
            $autoFarmOp   = if ($isExistingFarmNow) { "UpgradeRepair" } elseif ($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['FarmOperation'] -and ([string]$savedFarmCfgWiz.FarmOperation -eq "Connect")) { "Connect" } elseif ($savedFarmCfgWiz -and $savedFarmCfgWiz.PSObject.Properties['IsNewFarm'] -and $null -ne $savedFarmCfgWiz.IsNewFarm -and (-not [bool]$savedFarmCfgWiz.IsNewFarm)) { "Connect" } else { "Create" }
            $dialogResult = @{
                Action                             = "RunCliConfig"
                EditionCode                        = $edPsCfg
                InstallMode                        = $installMode
                FarmOperation                      = $autoFarmOp
                IsNewFarm                          = ($autoFarmOp -eq "Create")
                Server                             = $aliasToUse
                TargetServer                       = $targetToSet
                Database                           = $defaultCfgDbWiz
                AdminContentDb                     = $defaultAdmDbWiz
                User                               = $cfgAccount
                Password                           = $cfgPass
                Passphrase                         = $cfgPassphrase
                AuthMode                           = $defaultAuth
                Port                               = $cfgPort
                HostCentralAdmin                   = $autoHostCa
                ServerRole                         = $autoRole
                SkipRegisterAsDistributedCacheHost = $autoSkipDc
                DataLocation        = $defaultDataLoc
                SkipHelpCollections = $autoSkipHelp
                Stage2Executed      = $false
                PostFarmConfig      = $autoPostFarmCfg
            }
        }
    } else {
        if ($forceConfigWindow) {
            Write-InstallLog "Configuration Wizard window mode enabled: opening interactive configuration dialog pre-filled with automated settings..." "Cyan"
        }
        if ($script:GUIController) {
            $script:GUIController.SetSubProgress(5.0, "Waiting for SharePoint Configuration Wizard dialog...")
        }
        $dialogResult = Show-SharePointConfigDialog -InstallMode $installMode `
            -DefaultServer $defaultSrv `
            -DefaultDatabase $defaultCfgDbWiz `
            -DefaultAdminDb $defaultAdmDbWiz `
            -DefaultUser $cfgAccount `
            -DefaultPass $cfgPass `
            -DefaultPassphrase $cfgPassphrase `
            -DefaultAuth $defaultAuth `
            -DefaultPort $cfgPort `
            -DefaultDataLocation $defaultDataLoc `
            -UiLanguage $script:CurrentSelectedLanguage `
            -EditionCode $edPsCfg `
            -DefaultServerRole $defaultMinRole `
            -ExistingFarmDetected $isExistingFarmNow `
            -LogDir $LogDir
        if ($dialogResult -and $dialogResult.Error) {
            Write-InstallLog "SharePoint Configuration Wizard error: $($dialogResult.Error)" "Error"
        }
    }

    $afPsModDirPsCfg = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\PowershellModules"
    if ((Test-Path -LiteralPath $afPsModDirPsCfg) -and ($env:PSModulePath -notlike "*$afPsModDirPsCfg*")) {
        $env:PSModulePath = "$env:PSModulePath;$afPsModDirPsCfg"
    }

    $null = Ensure-SP2010Clr2GacCompatibility
    if ($spHivePsCfg -eq "15") {
        Ensure-SP2013DocumentConversionsAppServerAck
    }
    if ($spHivePsCfg -in @("15", "16")) {
        if ([int][Environment]::OSVersion.Version.Build -le 7601) {
            $appHostCfg = "$env:windir\System32\inetsrv\config\applicationHost.config"
            $aspRegExe  = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\aspnet_regiis.exe"
            if ((Test-Path -LiteralPath $appHostCfg) -and (Test-Path -LiteralPath $aspRegExe)) {
                $rawAppHost = Get-Content -LiteralPath $appHostCfg -Raw -ErrorAction SilentlyContinue
                if ($rawAppHost -match 'System\.ServiceModel,\s*Version=3\.0\.0\.0[^>]*preCondition="managedHandler"') {
                    Write-InstallLog "[IIS 7.5] Repairing WCF v3.0/v4.0 runtimeVersion preconditions (aspnet_regiis.exe -iru, KB2015129) before PSConfig..." "Info"
                    $pAspFix = Start-Process -FilePath $aspRegExe -ArgumentList "-iru" -WindowStyle Hidden -PassThru
                    Wait-SPProcessResponsive -Process $pAspFix
                }
            }
        }
        $null = Repair-SP2013WindowsServer2019ReOpenFileBug
        $csObjPsCfg = try { Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue } catch { $null }
        if (-not ($csObjPsCfg -and $csObjPsCfg.PartOfDomain)) {
            $null = Invoke-WorkgroupSddlFix
        }
    }

    $effPsMode = Resolve-SPEffectiveInstallMode -ModeInput $(if ($dialogResult -and $dialogResult.InstallMode) { [string]$dialogResult.InstallMode } else { $installMode }) -PersistIfCoerced
    if ($dialogResult -and $dialogResult.InstallMode -ne $effPsMode) {
        $dialogResult.InstallMode = $effPsMode
        if ($effPsMode -eq "3" -and ($dialogResult.User -eq "NT AUTHORITY\NetworkService" -or [string]::IsNullOrWhiteSpace($dialogResult.User))) {
            $dialogResult.Server = "sql-server"
            $dialogResult.TargetServer = "localhost\SHAREPOINT"
            $dialogResult.User = $cfgAccount
            $dialogResult.Password = $cfgPass
            $dialogResult.Passphrase = $cfgPassphrase
            Set-SqlAliasRegistry -AliasName "sql-server" -TargetServer "localhost\SHAREPOINT"
        }
    }

    if ($dialogResult.Action -in @("LaunchGuiWizard", "RunCliConfig")) {
        Sync-SPWssServerRoleRegistry -HiveVersion $spHivePsCfg -InstallMode $effPsMode -EditionCode $edPsCfg
        Ensure-SPDomainControllerSearchAndWpgPermissions -HiveVersion $spHivePsCfg -DataDirectory $dialogResult.DataLocation -AccountsConfig $accObjWiz -FarmAccount $dialogResult.User
    }

    if ($dialogResult.Action -eq "LaunchGuiWizard") {
        Write-InstallLog "Launching built-in SharePoint graphical wizard (psconfigui.exe)..." "Info"
        $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHivePsCfg\BIN\psconfigui.exe"
        if (-not (Test-Path $psconfigExe)) {
            $found = Get-Command "psconfigui.exe" -ErrorAction SilentlyContinue
            if ($found) { $psconfigExe = $found.Source }
            else { throw "psconfigui.exe not found at $psconfigExe or in PATH!" }
        }
        $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance
        $pscLogDir = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHivePsCfg\LOGS"
        $wizStartTime = ([datetime]::Now).AddSeconds(-3)
        if ($script:GUIController) {
            $script:GUIController.SetSubProgress(8.0, "Running Microsoft SharePoint Configuration Wizard (psconfigui.exe)...")
        }
        $proc = Start-Process -FilePath $psconfigExe -PassThru
        try { $null = $proc.Handle } catch { $null = $_ }
        $swWiz = [System.Diagnostics.Stopwatch]::StartNew()
        $maxWizPct = 8.0
        while (-not $proc.HasExited) {
            if ($swWiz.ElapsedMilliseconds -ge 900) {
                $swWiz.Restart()
                $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance -Quiet
                if ($script:GUIController -and (Test-Path -LiteralPath $pscLogDir -ErrorAction SilentlyContinue)) {
                    try {
                        $pscLog = Get-ChildItem -LiteralPath $pscLogDir -Filter "PSCDiagnostics_*.log" -File -ErrorAction SilentlyContinue |
                            Where-Object { $_.LastWriteTime -ge $wizStartTime } |
                            Sort-Object LastWriteTime -Descending |
                            Select-Object -First 1
                        if ($pscLog) {
                            $tailWiz = @(Get-Content -LiteralPath $pscLog.FullName -Tail 40 -ErrorAction SilentlyContinue)
                            for ($ti = $tailWiz.Count - 1; $ti -ge 0; $ti--) {
                                if ($tailWiz[$ti] -match '(?i)(?:task|zadani\w*)\s+(\d+)\s+(?:of|z|von|de|sur)\s+(\d+)') {
                                    $tCur = [int]$matches[1]
                                    $tTot = [math]::Max(1, [int]$matches[2])
                                    $calcW = 8.0 + (82.0 * ([math]::Min(1.0, ($tCur / [double]$tTot))))
                                    if ($calcW -gt $maxWizPct) { $maxWizPct = $calcW }
                                    $script:GUIController.SetSubProgress($maxWizPct, "psconfigui.exe - configuration task $tCur/$tTot...")
                                    break
                                }
                            }
                        }
                    } catch { $null = $_ }
                }
            }
            Wait-SPGuiResponsive -Milliseconds 300
        }
        $psconfigExitCode = $proc.ExitCode
        if ($psconfigExitCode -ne 0) {
            throw "Graphical wizard psconfigui exited with error code: $psconfigExitCode"
        }
    }
    elseif ($dialogResult.Action -eq "RunCliConfig") {
        Write-InstallLog "Starting automated PSConfig configuration..." "Info"
        $psconfigExe = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHivePsCfg\BIN\psconfig.exe"
        if (-not (Test-Path $psconfigExe)) {
            $found = Get-Command "psconfig.exe" -ErrorAction SilentlyContinue
            if ($found) { $psconfigExe = $found.Source }
            else { throw "psconfig.exe not found at $psconfigExe or in PATH!" }
        }

        if (-not [string]::IsNullOrWhiteSpace($dialogResult.DataLocation)) {
            try {
                $targetDataDir = $dialogResult.DataLocation.Trim()
                if (-not (Test-Path -LiteralPath $targetDataDir)) {
                    New-Item -ItemType Directory -Path $targetDataDir -Force -ErrorAction SilentlyContinue | Out-Null
                }
                $baseDataRootClean = if ($targetDataDir -match '(?i)^(.+?)(?:\\Office Server)?\\Applications\\?$') {
                    $matches[1].TrimEnd('\')
                } else {
                    $targetDataDir.TrimEnd('\')
                }
                $appsDataDirClean = if ($targetDataDir -imatch '\\Applications\\?$') {
                    $targetDataDir.TrimEnd('\')
                } else {
                    Join-Path $baseDataRootClean "Applications"
                }
                $wssRegPath = "HKLM:\Software\Microsoft\Shared Tools\Web Server Extensions\$spHivePsCfg.0\WSS"
                if (Test-Path -LiteralPath $wssRegPath) {
                    Set-ItemProperty -LiteralPath $wssRegPath -Name "DataPath" -Value "$baseDataRootClean\" -ErrorAction SilentlyContinue
                }
                foreach ($srchSetupPath in @(
                    "HKLM:\SOFTWARE\Microsoft\Office Server\$spHivePsCfg.0\Search\Setup",
                    "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHivePsCfg.0\Search\Setup"
                )) {
                    if (Test-Path -LiteralPath $srchSetupPath) {
                        Set-ItemProperty -LiteralPath $srchSetupPath -Name "DataDirectory" -Value $baseDataRootClean -ErrorAction SilentlyContinue
                    }
                }
                $gathMgrPath = "HKLM:\SOFTWARE\Microsoft\Office Server\$spHivePsCfg.0\Search\Global\Gathering Manager"
                if (Test-Path -LiteralPath $gathMgrPath) {
                    Set-ItemProperty -LiteralPath $gathMgrPath -Name "DefaultApplicationsPath" -Value $appsDataDirClean -ErrorAction SilentlyContinue
                }

                # Ensure <DataRoot>\Applications and <DataRoot>\Config exist (required on Windows Client where AllowWindowsClientInstall skips creating <DATADIR>\Config)
                $hiveConfigTemplateDir = "$env:CommonProgramFiles\Microsoft Shared\Web Server Extensions\$spHivePsCfg\Data\Config"
                $candidateDataRoots = New-Object System.Collections.Generic.List[string]
                if (-not [string]::IsNullOrWhiteSpace($baseDataRootClean)) { $candidateDataRoots.Add($baseDataRootClean) }
                foreach ($srchKey in @(
                    "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$spHivePsCfg.0\Search\Setup",
                    "HKLM:\SOFTWARE\Microsoft\Office Server\$spHivePsCfg.0\Search\Setup"
                )) {
                    if (Test-Path -LiteralPath $srchKey) {
                        $ddVal = [string](Get-ItemProperty -LiteralPath $srchKey -ErrorAction SilentlyContinue).DataDirectory
                        if (-not [string]::IsNullOrWhiteSpace($ddVal)) {
                            $ddClean = $ddVal.Trim().TrimEnd('\')
                            if (-not $candidateDataRoots.Contains($ddClean)) { $candidateDataRoots.Add($ddClean) }
                        }
                    }
                }
                foreach ($knownParent in @(
                    "C:\Program Files\Windows SharePoint Services\$spHivePsCfg.0",
                    "C:\Program Files\Microsoft Office Servers\$spHivePsCfg.0"
                )) {
                    if (Test-Path -LiteralPath $knownParent) {
                        $kd = Join-Path $knownParent "Data"
                        if (-not $candidateDataRoots.Contains($kd)) { $candidateDataRoots.Add($kd) }
                    }
                }
                foreach ($dataRootItem in $candidateDataRoots) {
                    try {
                        foreach ($subName in @("Applications", "Config")) {
                            $subDir = Join-Path $dataRootItem $subName
                            if (-not (Test-Path -LiteralPath $subDir)) {
                                New-Item -ItemType Directory -Path $subDir -Force -ErrorAction SilentlyContinue | Out-Null
                            }
                        }
                        $cfgSubDir = Join-Path $dataRootItem "Config"
                        if ((Test-Path -LiteralPath $hiveConfigTemplateDir) -and (Test-Path -LiteralPath $cfgSubDir) -and ($cfgSubDir.TrimEnd('\') -ine $hiveConfigTemplateDir.TrimEnd('\'))) {
                            $existingCfgFiles = @(Get-ChildItem -LiteralPath $cfgSubDir -ErrorAction SilentlyContinue | Where-Object { -not $_.PSIsContainer })
                            if ($existingCfgFiles.Count -eq 0) {
                                Copy-Item -Path (Join-Path $hiveConfigTemplateDir "*") -Destination $cfgSubDir -Recurse -Force -ErrorAction SilentlyContinue
                                Write-InstallLog "Seeded SharePoint Search Config files into: $cfgSubDir" "Info"
                            }
                        }
                    } catch { $null = $_ }
                }
                Write-InstallLog "Configured SharePoint data/index location: $targetDataDir" "Info"
            } catch {
                Write-InstallLog "Could not update SharePoint data/index directory registry key: $($_.Exception.Message)" "Warning"
            }
        }

        $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance
        Sync-SPWssServerRoleRegistry -HiveVersion $spHivePsCfg -InstallMode $effPsMode -EditionCode $edPsCfg
        Ensure-SPDomainControllerSearchAndWpgPermissions -HiveVersion $spHivePsCfg -DataDirectory $baseDataRootClean -AccountsConfig $accObjWiz -FarmAccount $dialogResult.User

        $farmOperation = if ($dialogResult.ContainsKey('FarmOperation') -and -not [string]::IsNullOrWhiteSpace([string]$dialogResult.FarmOperation)) {
            [string]$dialogResult.FarmOperation
        } elseif ($effPsMode -eq "2") {
            "Standalone"
        } elseif ($dialogResult.IsNewFarm) {
            "Create"
        } else {
            "Connect"
        }
        $hostCentralAdmin = if ($dialogResult.ContainsKey('HostCentralAdmin')) {
            [bool]$dialogResult.HostCentralAdmin
        } else {
            ($farmOperation -eq "Create")
        }
        $skipHelpCollections = [bool]($dialogResult.ContainsKey('SkipHelpCollections') -and $dialogResult.SkipHelpCollections)

        if ($farmOperation -eq "Standalone" -or $effPsMode -eq "2") {
            $psconfigArgs = @('-cmd standaloneconfig')
        } elseif ($farmOperation -eq "Disconnect") {
            Write-InstallLog "Disconnecting this server from the SharePoint farm (psconfig.exe -cmd configdb -disconnect)..." "Warning"
            $psconfigArgs = @('-cmd configdb -disconnect')
        } else {
            $chosenRole = if ($dialogResult.ContainsKey('ServerRole') -and -not [string]::IsNullOrWhiteSpace([string]$dialogResult.ServerRole)) {
                ([string]$dialogResult.ServerRole).Trim()
            } elseif ($dialogResult.InstallMode -eq "3" -or $installMode -eq "3") {
                "SingleServerFarm"
            } else {
                "Application"
            }
            $allowedMinRoles = @("Application", "ApplicationWithSearch", "Custom", "DistributedCache", "Search", "SingleServerFarm", "WebFrontEnd", "WebFrontEndWithDistributedCache")
            $safeChosenRole = if (-not [string]::IsNullOrWhiteSpace($chosenRole) -and ($allowedMinRoles -contains $chosenRole.Trim())) { $chosenRole.Trim() } else { "SingleServerFarm" }
            $minRoleArg = if ($spHivePsCfg -eq "16" -and -not [string]::IsNullOrWhiteSpace($safeChosenRole)) {
                " -localserverrole $safeChosenRole"
            } else {
                ""
            }
            $psAuthProvider = if ($dialogResult.AuthMode -match '(?i)Kerberos|Negotiate|enablekerberos') {
                "enablekerberos"
            } else {
                "onlyusentlm"
            }
            $psconfigArgs = @()
            $fmtPsCfgArg = {
                param([string]$Val)
                if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) {
                    return (ConvertTo-SPWindowsArgument -Value $Val)
                }
                $esc = [regex]::Replace([string]$Val, '(\\*)"', '$1$1\"')
                $esc = [regex]::Replace($esc, '(\\+)$', '$1$1')
                return "`"$esc`""
            }

            if ($farmOperation -eq "UpgradeRepair") {
                Write-InstallLog "Running SharePoint in-place farm upgrade / repair (-cmd upgrade -inplace b2b -wait -force)..." "Info"
                $psconfigArgs += '-cmd upgrade -inplace b2b -wait -force'
            } elseif (-not ($cfgDbReg -and $cfgDbReg.dsn)) {
                $qSrv  = & $fmtPsCfgArg ([string]$dialogResult.Server)
                $qDb   = & $fmtPsCfgArg ([string]$dialogResult.Database)
                $qUsr  = & $fmtPsCfgArg ([string]$dialogResult.User)
                $qPwd  = & $fmtPsCfgArg ([string]$dialogResult.Password)
                $qPass = & $fmtPsCfgArg ([string]$dialogResult.Passphrase)
                $qAdm  = & $fmtPsCfgArg ([string]$dialogResult.AdminContentDb)
                $dbEncArg = if ($activeEd -eq "SPSSE") { " -dbencryption Optional" } else { "" }
                $skipDcStep = [bool]($dialogResult.ContainsKey('SkipRegisterAsDistributedCacheHost') -and $dialogResult.SkipRegisterAsDistributedCacheHost)
                $skipDcArgStep = if ($skipDcStep -and ($spHivePsCfg -ne "14") -and (($spHivePsCfg -ne "16") -or ($safeChosenRole -in @("", "Custom")))) { " -skipregisterasdistributedcachehost" } else { "" }
                $configDbCmd = if ($farmOperation -eq "Create" -or $dialogResult.IsNewFarm) {
                    "-cmd configdb -create -server $qSrv -database $qDb$dbEncArg -user $qUsr -password $qPwd -passphrase $qPass -admincontentdatabase $qAdm$minRoleArg$skipDcArgStep"
                } else {
                    "-cmd configdb -connect -server $qSrv -database $qDb$dbEncArg -passphrase $qPass$minRoleArg$skipDcArgStep"
                }
                if (($farmOperation -eq "Create" -or $dialogResult.IsNewFarm) -and ($dialogResult.InstallMode -eq "3" -or $installMode -eq "3")) {
                    $sqlConnClean = $null
                    try {
                        $sqlCleanupTarget = if ($dialogResult.TargetServer) { $dialogResult.TargetServer } else { "localhost\SHAREPOINT" }
                        $connStrClean = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
                            New-SPSqlSafeConnectionString -ServerInstance $sqlCleanupTarget -Database "master" -ConnectTimeout 15
                        } else {
                            $csbCl = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                            $csbCl["Data Source"] = $sqlCleanupTarget
                            $csbCl["Initial Catalog"] = "master"
                            $csbCl["Integrated Security"] = $true
                            $csbCl["Encrypt"] = $false
                            $csbCl["TrustServerCertificate"] = $true
                            $csbCl["Connect Timeout"] = 15
                            $csbCl.ConnectionString
                        }
                        $sqlConnClean = New-Object System.Data.SqlClient.SqlConnection($connStrClean)
                        $sqlConnClean.Open()
                        $existingOrphans = New-Object System.Collections.Generic.List[string]
                        foreach ($orphanDb in @($dialogResult.Database, $dialogResult.AdminContentDb)) {
                            if ([string]::IsNullOrWhiteSpace($orphanDb)) { continue }
                            $chkCmd = $sqlConnClean.CreateCommand()
                            try {
                                $chkCmd.CommandText = "SELECT COUNT(*) FROM sys.databases WHERE name = @dbName"
                                $null = $chkCmd.Parameters.AddWithValue("@dbName", $orphanDb)
                                if ([int]$chkCmd.ExecuteScalar() -gt 0) {
                                    $existingOrphans.Add($orphanDb)
                                }
                            } finally {
                                $chkCmd.Dispose()
                            }
                        }
                        if ($existingOrphans.Count -gt 0) {
                            $confirmOrphanDrop = $false
                            if ([Environment]::UserInteractive) {
                                Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
                                $oAns = [System.Windows.Forms.MessageBox]::Show(
                                    "Target databases already exist on '$sqlCleanupTarget':`n$($existingOrphans -join ', ')`n`nDo you want to PERMANENTLY DROP these existing databases before creating the new farm?",
                                    "Confirm DROP DATABASE",
                                    [System.Windows.Forms.MessageBoxButtons]::YesNo,
                                    [System.Windows.Forms.MessageBoxIcon]::Warning,
                                    [System.Windows.Forms.MessageBoxDefaultButton]::Button2
                                )
                                $confirmOrphanDrop = ($oAns -eq [System.Windows.Forms.DialogResult]::Yes)
                            }
                            if ($confirmOrphanDrop) {
                                foreach ($orphanDb in $existingOrphans) {
                                    $safeDb = $orphanDb -replace '\]', ']]'
                                    Write-InstallLog "Removing confirmed orphaned database '$orphanDb' from '$sqlCleanupTarget' before creating new farm..." "Warning"
                                    $dropCmd = $sqlConnClean.CreateCommand()
                                    try {
                                        $dropCmd.CommandTimeout = 60
                                        $dropCmd.CommandText = "IF EXISTS (SELECT 1 FROM sys.databases WHERE name = @dbName AND state_desc = 'ONLINE') BEGIN ALTER DATABASE [$safeDb] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; END; DROP DATABASE [$safeDb];"
                                        $null = $dropCmd.Parameters.AddWithValue("@dbName", $orphanDb)
                                        $null = $dropCmd.ExecuteNonQuery()
                                    } finally {
                                        $dropCmd.Dispose()
                                    }
                                }
                            } else {
                                Write-InstallLog "Existing databases ($($existingOrphans -join ', ')) were preserved (user did not confirm DROP)." "Warning"
                            }
                        }
                    } catch {
                        Write-InstallLog "Note during pre-configdb orphan check: $($_.Exception.Message)" "Warning"
                    } finally {
                        if ($sqlConnClean) { try { $sqlConnClean.Close(); $sqlConnClean.Dispose() } catch { $null = $_ } }
                    }
                }
                $psconfigArgs += $configDbCmd
            } else {
                Write-InstallLog "ConfigDB is already registered in HKLM:\...\Secure\ConfigDB - resuming remaining PSConfig steps..." "Info"
            }

            # In Farm modes (Complete / Single-Server Farm), always run '-cmd services -install' (matching native psconfigui.exe).
            # Never pass '-provision' here: on SPS2010/SPS2013 '-cmd services -provision' attempts to provision
            # User Profile Synchronization Service before any User Profile Application exists (throwing
            # InvalidOperationException: No associated User Profile Application found), and on AD DCs can attempt
            # Search provisioning before ManagedAccount assignment. Core WSS service instances are started cleanly below.
            if (-not $skipHelpCollections) {
                $psconfigArgs += '-cmd helpcollections -installall'
            }
            $psconfigArgs += @(
                '-cmd secureresources',
                '-cmd services -install',
                '-cmd installfeatures'
            )
            if ($hostCentralAdmin) {
                $psconfigArgs += "-cmd adminvs -provision -port $($dialogResult.Port) -windowsauthprovider $psAuthProvider"
            }
            $psconfigArgs += '-cmd applicationcontent -install'
        }

        $psCmdWeights = New-Object 'double[]' $psconfigArgs.Count
        $psTotWeight = 0.0
        for ($wi = 0; $wi -lt $psconfigArgs.Count; $wi++) {
            $cnW = (($psconfigArgs[$wi] -split ' ')[1]).ToLower()
            $wVal = switch ($cnW) {
                "standaloneconfig"   { 100.0 }
                "configdb"           { 34.0 }
                "upgrade"            { 35.0 }
                "helpcollections"    { 15.0 }
                "secureresources"    { 8.0 }
                "services"           { 8.0 }
                "installfeatures"    { 12.0 }
                "adminvs"            { 15.0 }
                "applicationcontent" { 8.0 }
                default              { 10.0 }
            }
            $psCmdWeights[$wi] = $wVal
            $psTotWeight += $wVal
        }
        $psTotWeight = [math]::Max(1.0, $psTotWeight)
        $psCumWeight = 0.0

        $psStepFmt = Get-SPUiString -Key "SubStatusPsConfigStepFmt" -DefaultValue "PSConfig (step {0}/{1}): {2}..."
        for ($psIdx = 0; $psIdx -lt $psconfigArgs.Count; $psIdx++) {
            $arg = $psconfigArgs[$psIdx]
            $cmdName = ($arg -split ' ')[1]
            $stepMinPct = 6.0 + (83.0 * ($psCumWeight / $psTotWeight))
            $stepSpanPct = 83.0 * ($psCmdWeights[$psIdx] / $psTotWeight)
            for ($sddlAttempt = 1; $sddlAttempt -le 2; $sddlAttempt++) {
                $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance
                if ($cmdName -in @("secureresources", "services")) {
                    Ensure-SPDomainControllerSearchAndWpgPermissions -HiveVersion $spHivePsCfg -DataDirectory $baseDataRootClean -AccountsConfig $accObjWiz -FarmAccount $dialogResult.User
                }
                Write-InstallLog "Executing PSConfig step ($($psIdx + 1)/$($psconfigArgs.Count)): $cmdName..." "Info"
                $stepStatusMsg = try {
                    [string]::Format($psStepFmt, ($psIdx + 1), $psconfigArgs.Count, $cmdName)
                } catch {
                    try { [string]::Format($psStepFmt, $cmdName) } catch { "PSConfig ($($psIdx + 1)/$($psconfigArgs.Count)): $cmdName..." }
                }
                if ($script:GUIController) {
                    $script:GUIController.SetSubProgress($stepMinPct, $stepStatusMsg)
                }
                $OutLog = Join-Path $LogDir "PSConfig_$($cmdName)_out.log"
                $ErrLog = Join-Path $LogDir "PSConfig_$($cmdName)_err.log"
                Remove-Item -Path $OutLog, $ErrLog -Force -ErrorAction SilentlyContinue

                $tStepStart = [datetime]::Now
                $curTaskNum = 0
                $curTaskMax = 0
                $curSubPct = 0.0
                $maxIntraFrac = 0.02
                $proc = Start-Process -FilePath $psconfigExe -ArgumentList $arg -WindowStyle Hidden -RedirectStandardOutput $OutLog -RedirectStandardError $ErrLog -PassThru
                try { $null = $proc.Handle } catch { $null = $_ }
                $lastLineCount = 0
                $loopTick = 0
                while (-not $proc.HasExited) {
                    if ($script:GUIController) { $script:GUIController.DoEvents() }
                    $loopTick++
                    if (($loopTick % 3) -eq 0) {
                        $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance -Quiet
                    }
                    if (Test-Path $OutLog) {
                        $lines = @(Get-Content -Path $OutLog -ErrorAction SilentlyContinue)
                        if ($lines.Count -gt $lastLineCount) {
                            for ($li = $lastLineCount; $li -lt $lines.Count; $li++) {
                                $lText = $lines[$li].Trim()
                                if (-not [string]::IsNullOrWhiteSpace($lText)) {
                                    Write-InstallLog "[PSConfig] $lText" "Info"
                                    if ($lText -match 'task 8|sample data|evalprovision|services') {
                                        $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance -Quiet
                                    }
                                    if ($lText -match '(?i)(?:task|zadani\w*)\s+(\d+)\s+(?:of|z|von|de|sur)\s+(\d+)') {
                                        $curTaskNum = [int]$matches[1]
                                        $curTaskMax = [math]::Max(1, [int]$matches[2])
                                        $curSubPct = 0.0
                                    } elseif ($lText -match '(\d{1,3}(?:[\.,]\d+)?)\s*%') {
                                        $parsedP = 0.0
                                        if ([double]::TryParse(($matches[1] -replace ',', '.'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$parsedP)) {
                                            if ($parsedP -ge 0.0 -and $parsedP -le 100.0) { $curSubPct = $parsedP }
                                        }
                                    }
                                }
                            }
                            $lastLineCount = $lines.Count
                        }
                    }
                    if ($script:GUIController) {
                        $elPs = ([datetime]::Now - $tStepStart).TotalSeconds
                        $taskFrac = if ($curTaskMax -gt 0) {
                            [math]::Min(0.97, ((($curTaskNum - 1.0) + ($curSubPct / 100.0)) / [double]$curTaskMax))
                        } elseif ($curSubPct -gt 0) {
                            [math]::Min(0.97, ($curSubPct / 100.0))
                        } else {
                            0.0
                        }
                        $asymPs = 0.85 * (1.0 - [math]::Exp(-$elPs / 45.0))
                        $useFrac = [math]::Max($maxIntraFrac, [math]::Max($taskFrac, ($asymPs * 0.5)))
                        if ($taskFrac -gt 0) { $useFrac = [math]::Max($maxIntraFrac, $taskFrac) }
                        $maxIntraFrac = [math]::Min(0.98, $useFrac)
                        $curPsPct = $stepMinPct + ($stepSpanPct * $maxIntraFrac)
                        $taskTag = if ($curTaskMax -gt 0) { " (task $curTaskNum/$curTaskMax)" } else { "" }
                        $script:GUIController.SetSubProgress($curPsPct, ($stepStatusMsg.TrimEnd('.') + "$taskTag..."))
                    }
                    Wait-SPGuiResponsive -Milliseconds 350
                }
                $proc.WaitForExit()
                if (Test-Path $OutLog) {
                    $lines = @(Get-Content -Path $OutLog -ErrorAction SilentlyContinue)
                    if ($lines.Count -gt $lastLineCount) {
                        for ($li = $lastLineCount; $li -lt $lines.Count; $li++) {
                            $lText = $lines[$li].Trim()
                            if (-not [string]::IsNullOrWhiteSpace($lText)) {
                                Write-InstallLog "[PSConfig] $lText" "Info"
                            }
                        }
                    }
                }
                $cmdExitCode = $proc.ExitCode
                $outRaw = if (Test-Path $OutLog) { Get-Content -Path $OutLog -Raw -ErrorAction SilentlyContinue } else { "" }
                $hasSuccessBanner = ($outRaw -match "Configuration of the SharePoint Products has succeeded|Successfully completed the SharePoint Products configuration")
                $hasErrorBanner = ($outRaw -match "(?i)(parameter specified with the .* command is invalid|command is invalid or a failure has been encountered|Configuration of SharePoint Products failed|An exception of type .* was thrown)")
                if ($hasErrorBanner -or (-not $hasSuccessBanner -and ($null -eq $cmdExitCode -or $cmdExitCode -ne 0))) {
                    if ($null -eq $cmdExitCode -or $cmdExitCode -eq 0) {
                        $cmdExitCode = -1
                    }
                } elseif ($hasSuccessBanner -and ($null -eq $cmdExitCode -or [string]::IsNullOrWhiteSpace("$cmdExitCode"))) {
                    $cmdExitCode = 0
                }

                if ($null -ne $cmdExitCode -and $cmdExitCode -ne 0) {
                    $errDetails = if (Test-Path $ErrLog) { (Get-Content -Path $ErrLog -Raw -ErrorAction SilentlyContinue) } else { "" }
                    if ($sddlAttempt -eq 1 -and ("$outRaw $errDetails" -match 'sddlForm|CreateAnalyticsUNCShare|CreateShareSecurityDescriptor')) {
                        Write-InstallLog "Detected WORKGROUP SDDL share error during Search Analytics provisioning; creating UNC share and retrying PSConfig step '$cmdName'..." "Warning"
                        $null = Ensure-SPStandaloneAnalyticsShares -SqlServer $sqlInstance
                        continue
                    }
                    Write-InstallLog "PSConfig step '$cmdName' returned error code: $cmdExitCode $errDetails" "Error"
                    throw "PSConfig step '$cmdName' returned error code: $cmdExitCode"
                }
                break
            }
            $psCumWeight += $psCmdWeights[$psIdx]
            if ($script:GUIController) {
                $doneStepPct = 6.0 + (83.0 * ($psCumWeight / $psTotWeight))
                $script:GUIController.SetSubProgress($doneStepPct, "Completed PSConfig step ($($psIdx + 1)/$($psconfigArgs.Count)): $cmdName")
            }
        }
        Write-InstallLog "SharePoint farm configuration completed successfully!" "Success"
        if ($farmOperation -eq "Disconnect") {
            Remove-Item -LiteralPath (Join-Path $StateDir "psconfig.done") -Force -ErrorAction SilentlyContinue
            if ($script:GUIController) {
                $script:GUIController.SetSubProgress(100.0, "Server disconnected from SharePoint farm.")
            }
            Write-InstallLog "Server has been disconnected from the SharePoint farm." "Success"
            return $true
        }
    }
    elseif ($dialogResult.Action -eq "AlreadyExecuted") {
        Write-InstallLog "SharePoint farm configuration was executed live inside the Configuration Wizard." "Success"
        if ($dialogResult.FarmOperation -eq "Disconnect") {
            Remove-Item -LiteralPath (Join-Path $StateDir "psconfig.done") -Force -ErrorAction SilentlyContinue
            if ($script:GUIController) {
                $script:GUIController.SetSubProgress(100.0, "Server disconnected from SharePoint farm.")
            }
            Write-InstallLog "Server has been disconnected from the SharePoint farm." "Success"
            return $true
        }
        if ($script:GUIController) {
            $script:GUIController.SetSubProgress(89.0, "PSConfig completed live in Configuration Wizard; verifying farm services...")
        }
    }
    else {
        throw "SharePoint farm configuration was cancelled in the wizard."
    }

    # Verify services (including SPAdminV4 in Stand-alone mode, which psconfigui leaves stopped and Manual)
    if ($script:GUIController) {
        $script:GUIController.SetSubProgress(91.0, "Verifying SharePoint Windows services (SPTimerV4, SPAdminV4, W3SVC)...")
    }
    $targetServices = @("SPTimerV4", "SPAdminV4", "SPTraceV4", "W3SVC", "WAS")
    if (Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue) { $targetServices += "MSSQL`$SHAREPOINT" }
    foreach ($svc in $targetServices) {
        $sObj = Get-Service -Name $svc -ErrorAction SilentlyContinue
        if ($sObj) {
            try { Set-Service -Name $svc -StartupType Automatic -ErrorAction SilentlyContinue } catch { $null = $_ }
            if ($sObj.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                try { Start-Service -Name $svc -ErrorAction SilentlyContinue } catch { $null = $_ }
            }
        }
    }

    # In Farm modes, ensure core WSS Web Application & Claims to Windows Token service instances are provisioned
    # (without touching User Profile Synchronization Service, which requires a User Profile Service Application)
    if ($effPsMode -ne "2") {
        if ($script:GUIController) {
            $script:GUIController.SetSubProgress(93.5, "Ensuring core SharePoint Web Application & Claims service instances...")
        }
        if ($spHivePsCfg -eq "14" -and [Environment]::Version.Major -ge 4) {
            try {
                $ps20CoreExe = if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) { Get-SPPowerShell20Exe } else { "powershell.exe" }
                $null = & $ps20CoreExe -Version 2.0 -NoProfile -ExecutionPolicy Bypass -Command "Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue; Get-SPServiceInstance -Server `$env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object { @('SPWebServiceInstance', 'SPWindowsTokenServiceInstance') -contains `$_.GetType().Name -and @('Disabled', 'Offline') -contains [string]`$_.Status } | ForEach-Object { Start-SPServiceInstance -Identity `$_ -Confirm:`$false -ErrorAction SilentlyContinue | Out-Null }" 2>&1
            } catch { $null = $_ }
        } else {
            try {
                if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
                    Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue
                }
                if (Get-Command Get-SPServiceInstance -ErrorAction SilentlyContinue) {
                    $coreInsts = @(Get-SPServiceInstance -Server $env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object {
                        $_.GetType().Name -in @("SPWebServiceInstance", "SPWindowsTokenServiceInstance") -and @("Disabled", "Offline") -contains [string]$_.Status
                    })
                    foreach ($ci in $coreInsts) {
                        Write-InstallLog "Starting core SharePoint service instance: $($ci.TypeName)..." "Info"
                        Start-SPServiceInstance -Identity $ci -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                    }
                }
            } catch {
                Write-InstallLog "Warning starting core WSS service instances: $($_.Exception.Message)" "Warning"
            }
        }
    }

    if ($spHivePsCfg -ne "14") {
        $skipDcPostStep = [bool]($dialogResult -and $dialogResult.ContainsKey('SkipRegisterAsDistributedCacheHost') -and $dialogResult.SkipRegisterAsDistributedCacheHost)
        if ($skipDcPostStep) {
            Write-InstallLog "Skipping Distributed Cache provisioning/repair (-skipregisterasdistributedcachehost is enabled for this server)." "Info"
        } else {
            # Provision / repair Distributed Cache (or unregister disabled Stand-alone stub to prevent Event ID 2137/2138)
            if ($script:GUIController) {
                $script:GUIController.SetSubProgress(96.0, "Verifying SharePoint Distributed Cache service...")
            }
            try {
                $repairDcScriptPsCfg = Join-Path $ScriptDir "scripts\extra\Repair-SPDistributedCache.ps1"
                if (Test-Path -LiteralPath $repairDcScriptPsCfg) {
                    $null = & $repairDcScriptPsCfg -InstallMode $effPsMode
                }
            } catch {
                Write-InstallLog "Warning checking Distributed Cache after PSConfig: $($_.Exception.Message)" "Warning"
            }
        }
    }

    # Verify / upgrade SharePoint database schemas (SPContentDatabase via Upgrade-SPContentDatabase; service DBs via PSConfig B2B, never raw $db.Upgrade($true))
    if ($script:GUIController) {
        $script:GUIController.SetSubProgress(98.5, "Verifying SharePoint database schemas...")
    }
    if ($spHivePsCfg -eq "14" -and [Environment]::Version.Major -ge 4) {
        try {
            $ps20UpgExe = if (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue) { Get-SPPowerShell20Exe } else { "powershell.exe" }
            $ps20Out = & $ps20UpgExe -Version 2.0 -NoProfile -ExecutionPolicy Bypass -Command "Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue; `$needNc = @(); Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { `$_.NeedsUpgrade -eq `$true -or `$_.NeedsUpgradeIncludeChildren -eq `$true -or ([string]`$_.IsBackwardsCompatible -eq 'False') } | ForEach-Object { try { if (`$_ -is [Microsoft.SharePoint.Administration.SPContentDatabase]) { Upgrade-SPContentDatabase -Identity `$_ -Confirm:`$false -ErrorAction SilentlyContinue | Out-Null } else { `$needNc += [string]`$_.Name } } catch {} }; if (`$needNc.Count -gt 0) { Write-Output ('NONCONTENT_UPGRADE_NEEDED:' + (`$needNc -join ',')) }" 2>&1
            if (($ps20Out | ForEach-Object { [string]$_ }) -match '^NONCONTENT_UPGRADE_NEEDED:') {
                $psCfgUpg14 = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\14\BIN\psconfig.exe"
                if (Test-Path -LiteralPath $psCfgUpg14) {
                    $null = & $psCfgUpg14 -cmd upgrade -inplace b2b -wait -force 2>&1
                }
            }
        } catch { $null = $_ }
    } else {
        try {
            if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {
                Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction SilentlyContinue
            }
            $dbToUpgrade = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { $_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False') })
            foreach ($dbObj in $dbToUpgrade) {
                try {
                    if ($dbObj -is [Microsoft.SharePoint.Administration.SPContentDatabase]) {
                        Upgrade-SPContentDatabase -Identity $dbObj -Confirm:$false -ErrorAction Stop | Out-Null
                    } elseif (($dbObj.GetType().Name -eq 'StateDatabase') -and ([string]$dbObj.IsBackwardsCompatible -eq 'False') -and (Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue)) {
                        $null = Initialize-SPStateServiceDatabase -Identity $dbObj -ErrorAction SilentlyContinue
                    }
                } catch {
                    Write-InstallLog "Warning upgrading database '$($dbObj.Name)': $($_.Exception.Message)" "Warning"
                }
            }
            $nonContentRemain = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { (-not ($_ -is [Microsoft.SharePoint.Administration.SPContentDatabase])) -and ($_.NeedsUpgrade -eq $true -or $_.NeedsUpgradeIncludeChildren -eq $true -or ([string]$_.IsBackwardsCompatible -eq 'False')) })
            $nonContentUpgradable = @($nonContentRemain | Where-Object { (-not (Get-Command Test-SPDatabaseCallerSqlAccess -ErrorAction SilentlyContinue)) -or (Test-SPDatabaseCallerSqlAccess -Database $_) })
            if ($nonContentUpgradable.Count -gt 0) {
                $psCfgUpgStep = Join-Path $env:CommonProgramFiles "Microsoft Shared\Web Server Extensions\$spHivePsCfg\BIN\psconfig.exe"
                if (Test-Path -LiteralPath $psCfgUpgStep) {
                    $null = & $psCfgUpgStep -cmd upgrade -inplace b2b -wait -force 2>&1
                } elseif (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {
                    try { Upgrade-SPFarm -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { $null = $_ }
                }
            }
        } catch { $null = $_ }
    }
    # Optional Stage-2 Farm Configuration (Managed Accounts, Service Apps, Web App & Site Collection)
    if ($dialogResult -and $dialogResult.ContainsKey('PostFarmConfig') -and $dialogResult.PostFarmConfig -and $dialogResult.PostFarmConfig.RunAfterPsConfig -and (-not $dialogResult.Stage2Executed)) {
        try {
            $wizModPath = Join-Path $ScriptDir "scripts\modules\SPInstaller.ConfigWizard.ps1"
            if (-not (Get-Command Build-SPFarmConfigScript -ErrorAction SilentlyContinue) -and (Test-Path -LiteralPath $wizModPath)) {
                . $wizModPath
            }
            if (Get-Command Build-SPFarmConfigScript -ErrorAction SilentlyContinue) {
                Write-InstallLog "Running Stage-2 Farm Configuration (Managed Accounts, Service Applications, Web Application & Root Site)..." "Cyan"
                if ($script:GUIController) {
                    $script:GUIController.SetSubProgress(99.0, "Running Stage-2 Farm Configuration (Services & Site)...")
                }
                $s2Spec = $dialogResult.PostFarmConfig
                $s2Script = Build-SPFarmConfigScript -Spec $s2Spec -EditionCode $edPsCfg -HiveShort $spHivePsCfg -UseEnvironmentSecrets
                $s2Secrets = @{
                    SPWIZ_ACC_PASS        = [string]$s2Spec.AccountPassword
                    SPWIZ_APPPOOL_PASS    = [string]$s2Spec.AppPoolPassword
                    SPWIZ_SERVICES_PASS   = [string]$s2Spec.ServicesPassword
                    SPWIZ_SEARCH_PASS     = [string]$s2Spec.SearchPassword
                    SPWIZ_CRAWL_PASS      = [string]$s2Spec.CrawlPassword
                    SPWIZ_FARM_PASSPHRASE = [string]$s2Spec.FarmPassphrase
                    SPWIZ_PROJECT_ROOT    = [string]$ScriptDir
                    SPWIZ_STATE_DIR       = [string]$StateDir
                }
                $null = Invoke-SPPowerShellChildScriptLive -ScriptContent $s2Script -HiveShort $spHivePsCfg -OnLog {
                    param($m, $l)
                    Write-InstallLog "[Stage2] $m" $l
                } -OnDoEvents {
                    if ($script:GUIController) { $script:GUIController.DoEvents() }
                } -ChildEnvironment $s2Secrets
            }
        } catch {
            Write-InstallLog "Warning during Stage-2 Farm Configuration: $($_.Exception.Message)" "Warning"
        }
    }

    Set-Content -Path (Join-Path $StateDir "psconfig.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
    if ($script:GUIController) {
        $script:GUIController.SetSubProgress(100.0, "Completed: SharePoint Farm Configuration")
    }
    return $true
}

function Invoke-PostConfigVerifyAndSite {
    $verifyScript = Join-Path $ScriptDir "scripts\Invoke-SPPostConfigVerifyAndSite.ps1"
    if (-not (Test-Path -LiteralPath $verifyScript)) {
        throw "Missing post-configuration script: $verifyScript"
    }
    $curMode = if (Get-Command Resolve-SPEffectiveInstallMode -ErrorAction SilentlyContinue) {
        Resolve-SPEffectiveInstallMode -QuietLog
    } else {
        $cfg = Get-Content $InstallModeFile -ErrorAction SilentlyContinue
        if ($cfg -and $cfg.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($cfg[0])) { $cfg[0].Trim() } else { "3" }
    }
    $res = & $verifyScript -InstallMode $curMode -StateDir $StateDir -GuiController $script:GUIController -LaunchBrowser
    return [bool]$res
}
