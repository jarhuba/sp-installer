<#
.SYNOPSIS
    OS roles/features, .NET 3.5 SxS, WMF/hotfixes, and prerequisite extraction/installation step handlers.
.NOTES
    Module:   Steps.OS.ps1 (dot-sourced by Start-SPInstallerGUI.ps1)
    Encoding: UTF-8 with BOM
#>

function Stop-WindowsUpdateService {
    try {
        $svc = Get-Service -Name "wuauserv" -ErrorAction SilentlyContinue
        if ($svc -and ($svc.Status -eq 'Running' -or $svc.Status -eq 'StopPending')) {
            Write-InstallLog "Stopping Windows Update service (wuauserv)..." "Info"
            if ($svc.Status -eq 'Running') {
                & "$env:SystemRoot\System32\sc.exe" stop wuauserv 2>&1 | Out-Null
            }
            try {
                $svc.WaitForStatus('Stopped', [TimeSpan]::FromSeconds(15))
            }
            catch {
                $scEx = & "$env:SystemRoot\System32\sc.exe" queryex wuauserv 2>$null
                $pidLine = @($scEx | Where-Object { $_ -match '^\s*PID\s*:\s*(\d+)' }) | Select-Object -First 1
                if ($pidLine -and $pidLine -match '^\s*PID\s*:\s*(\d+)') {
                    $wuaPid = [int]$matches[1]
                    if ($wuaPid -gt 0) {
                        $tlCsv = & "$env:SystemRoot\System32\tasklist.exe" /SVC /FI "PID eq $wuaPid" /FO CSV /NH 2>$null
                        if ($tlCsv -match '"wuauserv"\s*$') {
                            Write-InstallLog "wuauserv stuck in StopPending (PID $wuaPid); terminating isolated service host..." "Warning"
                            & "$env:SystemRoot\System32\taskkill.exe" /F /PID $wuaPid 2>&1 | Out-Null
                            Start-Sleep -Seconds 2
                        }
                    }
                }
            }
        }
    }
    catch { $null = $_ }
}

function Stop-SPCbsFodReservicingBeforeReboot {
    [CmdletBinding()]
    param(
        [switch]$DrainTrustedInstaller
    )
    # On Windows Server 2022/2025, LCUs (e.g. KB5136487/KB5136489) trigger background CBS FOD Reservicing
    # (FCAcquirerWUClient -> wuauserv) right after FinalCommitPackagesState (wusa exit 3010).
    # Because wuauserv is Manual (Trigger-Start), TiWorker can restart wuauserv during the reboot countdown
    # and hang in WULib DownloadProgress, trapping TrustedInstaller in StopPending during OS shutdown for 15+ min.
    try {
        try { & "$env:SystemRoot\System32\sc.exe" stop UsoSvc 2>&1 | Out-Null } catch { $null = $_ }
        Stop-WindowsUpdateService
        try { & "$env:SystemRoot\System32\sc.exe" stop bits 2>&1 | Out-Null } catch { $null = $_ }

        if (-not $DrainTrustedInstaller) { return }
        if ([System.Environment]::OSVersion.Version.Build -lt 17763) { return }

        # Never interfere if an active wusa/dism servicing command is still running
        $activeSvcProcs = @(Get-Process -Name "wusa", "dism", "dismhost" -ErrorAction SilentlyContinue)
        if ($activeSvcProcs.Count -gt 0) { return }

        $tiSvc = Get-Service -Name "TrustedInstaller" -ErrorAction SilentlyContinue
        $tiProc = Get-Process -Name "TiWorker" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ((-not $tiSvc -or $tiSvc.Status -eq 'Stopped') -and (-not $tiProc)) { return }

        $readCbsTail = {
            $cbsPath = Join-Path $env:SystemRoot "Logs\CBS\CBS.log"
            if (-not (Test-Path -LiteralPath $cbsPath -ErrorAction SilentlyContinue)) { return "" }
            try {
                $fs = [System.IO.File]::Open($cbsPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                try {
                    $take = [Math]::Min(65536L, $fs.Length)
                    $fs.Seek($fs.Length - $take, [System.IO.SeekOrigin]::Begin) | Out-Null
                    $buf = New-Object byte[] $take
                    $n = $fs.Read($buf, 0, [int]$take)
                    return [System.Text.Encoding]::UTF8.GetString($buf, 0, $n)
                } finally {
                    $fs.Dispose()
                }
            } catch {
                return ""
            }
        }

        Write-InstallLog "[CBS] Draining TrustedInstaller cleanly before system restart..." "Info"
        try { & "$env:SystemRoot\System32\sc.exe" stop TrustedInstaller 2>&1 | Out-Null } catch { $null = $_ }

        $swDrain = [System.Diagnostics.Stopwatch]::StartNew()
        $lastCpu = if ($tiProc) { try { [double]$tiProc.CPU } catch { -1.0 } } else { -1.0 }
        $idleSinceSec = 0.0
        $maxWaitSec = 90.0

        while ($swDrain.Elapsed.TotalSeconds -lt $maxWaitSec) {
            Start-Sleep -Seconds 2
            $tiSvc = Get-Service -Name "TrustedInstaller" -ErrorAction SilentlyContinue
            $tiProc = Get-Process -Name "TiWorker" -ErrorAction SilentlyContinue | Select-Object -First 1
            if ((-not $tiSvc -or $tiSvc.Status -eq 'Stopped') -and (-not $tiProc)) {
                Write-InstallLog "[CBS] TrustedInstaller stopped cleanly before restart." "Success"
                return
            }

            # Keep wuauserv/bits from prolonging an active FCAcquirerWUClient download during drain
            $wuCur = Get-Service -Name "wuauserv" -ErrorAction SilentlyContinue
            if ($wuCur -and ($wuCur.Status -eq 'Running' -or $wuCur.Status -eq 'StopPending')) {
                Stop-WindowsUpdateService
                try { & "$env:SystemRoot\System32\sc.exe" stop bits 2>&1 | Out-Null } catch { $null = $_ }
            }

            $curCpu = if ($tiProc) { try { [double]$tiProc.CPU } catch { -1.0 } } else { -1.0 }
            if ($curCpu -ge 0 -and $lastCpu -ge 0 -and ([Math]::Abs($curCpu - $lastCpu) -lt 0.15)) {
                if ($idleSinceSec -eq 0.0) { $idleSinceSec = $swDrain.Elapsed.TotalSeconds }
            } else {
                $lastCpu = $curCpu
                $idleSinceSec = 0.0
            }

            $idleDur = if ($idleSinceSec -gt 0.0) { $swDrain.Elapsed.TotalSeconds - $idleSinceSec } else { 0.0 }
            $cbsTail = & $readCbsTail
            $isFodWuHang = ($cbsTail -match '(?i)FCAcquirerWUClient|WULib\s+DownloadProgress|FOD\s+Reservicing|Failed\s+to\s+get\s+WU|DownloadFromWU|Acquiring\s+.*FOD')

            if ($tiProc -and (($isFodWuHang -and $idleDur -ge 10.0) -or ($tiSvc -and $tiSvc.Status -eq 'StopPending' -and $idleDur -ge 22.0))) {
                Write-InstallLog "[CBS] TrustedInstaller is wedged in StopPending with idle TiWorker (PID $($tiProc.Id), CPU=$([math]::Round($curCpu,1))s, FodWuHang=$isFodWuHang). Terminating wedged background TiWorker before restart to prevent shutdown deadlock..." "Warning"
                try { Stop-Process -Id $tiProc.Id -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
                Start-Sleep -Seconds 3
                Stop-WindowsUpdateService
                try { & "$env:SystemRoot\System32\sc.exe" stop bits 2>&1 | Out-Null } catch { $null = $_ }
                for ($wEnd = 0; $wEnd -lt 5; $wEnd++) {
                    $tiChk = Get-Service -Name "TrustedInstaller" -ErrorAction SilentlyContinue
                    if (-not $tiChk -or $tiChk.Status -eq 'Stopped') { break }
                    Start-Sleep -Seconds 2
                }
                return
            }
        }
    }
    catch { $null = $_ }
}

function Sync-WmiLastServiceReadyForCbs {
    # Windows CBS mofinstall.dll (isWinMgmtServiceReady) compares HKLM\SOFTWARE\Microsoft\WBEM\CIMOM\LastServiceReady
    # (UTC FILETIME stored as REG_SZ) against the computed last boot time (Now - Uptime / Win32_OperatingSystem.LastBootUpTime).
    # After restoring a running VM from a snapshot or a forward clock jump, LastServiceReady becomes older than LastBootUpTime
    # even though Winmgmt is already running and healthy, causing every separate DISM/CBS step registering a MOF to stall for 200s.
    try {
        $wmiSvc = Get-Service -Name "winmgmt" -ErrorAction SilentlyContinue
        if (-not $wmiSvc -or $wmiSvc.Status -ne 'Running') { return }

        $cimKeyPath = "SOFTWARE\Microsoft\WBEM\CIMOM"
        $regView = if ([Environment]::Is64BitOperatingSystem) { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Default }
        $hklmBase = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $regView)
        if ($null -eq $hklmBase) { return }
        try {
            $regRead = $hklmBase.OpenSubKey($cimKeyPath, $false)
            if ($null -eq $regRead) { return }
            $rawVal = $null
            $valKind = [Microsoft.Win32.RegistryValueKind]::String
            try {
                $rawVal = $regRead.GetValue("LastServiceReady", $null)
                if ($null -eq $rawVal) { return }
                $valKind = $regRead.GetValueKind("LastServiceReady")
            } finally {
                $regRead.Close()
            }

            [int64]$lsrFt = 0
            if (-not [int64]::TryParse(([string]$rawVal).Trim(), [ref]$lsrFt) -or $lsrFt -le 0) { return }

            # Query WMI Win32_OperatingSystem to verify Winmgmt is genuinely responsive AND obtain current computed boot time.
            $bootUtc = $null
            try {
                if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) {
                    $osObj = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
                    if ($osObj -and $osObj.LastBootUpTime) {
                        $bootUtc = ([datetime]$osObj.LastBootUpTime).ToUniversalTime()
                    }
                } else {
                    $osObj = Get-WmiObject -Class Win32_OperatingSystem -ErrorAction Stop
                    if ($osObj -and $osObj.LastBootUpTime) {
                        $bootUtc = ([System.Management.ManagementDateTimeConverter]::ToDateTime($osObj.LastBootUpTime)).ToUniversalTime()
                    }
                }
            } catch {
                return
            }
            if ($null -eq $bootUtc) { return }

            $bootFt = $bootUtc.ToFileTimeUtc()
            $nowFt  = [datetime]::UtcNow.ToFileTimeUtc()

            if ($lsrFt -lt $bootFt -and $bootFt -le $nowFt) {
                $lagSec = [math]::Round(($bootFt - $lsrFt) / 1e7, 0)
                $regWrite = $hklmBase.OpenSubKey($cimKeyPath, $true)
                if ($null -ne $regWrite) {
                    try {
                        if ($valKind -eq [Microsoft.Win32.RegistryValueKind]::QWord) {
                            $regWrite.SetValue("LastServiceReady", [int64]$nowFt, [Microsoft.Win32.RegistryValueKind]::QWord)
                        } else {
                            $regWrite.SetValue("LastServiceReady", $nowFt.ToString([System.Globalization.CultureInfo]::InvariantCulture), $valKind)
                        }
                        Write-InstallLog "[WMI-CBS] Detected stale CIMOM LastServiceReady (${lagSec}s older than LastBootUpTime — typical after VM snapshot restore or clock sync). Refreshed to current UTC FILETIME ($nowFt) while Winmgmt is verified Running, preventing 200s mofinstall.dll stalls." "Info"
                    } finally {
                        $regWrite.Close()
                    }
                }
            }
        } finally {
            $hklmBase.Close()
        }
    } catch {
        Write-InstallLog "[WMI-CBS] Non-fatal warning checking CIMOM LastServiceReady: $($_.Exception.Message)" "Warning"
    }
}

function Copy-NetworkFileToLocalInstallDir {
    param(
        [string]$SourcePath,
        [double]$ProgressMinPct = 0.0,
        [double]$ProgressMaxPct = 100.0,
        [switch]$SkipSidecars
    )
    if ([string]::IsNullOrWhiteSpace($SourcePath) -or -not (Test-Path -LiteralPath $SourcePath)) {
        return $SourcePath
    }
    if (-not (Test-IsNetworkPath $SourcePath)) {
        return $SourcePath
    }

    $localRoot = if ($script:LocalWorkRoot) { $script:LocalWorkRoot } else { Get-InstallerLocalDesktopRoot -UserHint $detectedUser }
    $relPath = ""
    if ($script:NetworkSourceRoot -and $SourcePath.StartsWith($script:NetworkSourceRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        $relPath = $SourcePath.Substring($script:NetworkSourceRoot.Length).TrimStart('\', '/')
    }
    elseif ($ScriptDir -and $SourcePath.StartsWith($ScriptDir, [System.StringComparison]::OrdinalIgnoreCase)) {
        $relPath = $SourcePath.Substring($ScriptDir.Length).TrimStart('\', '/')
    }
    elseif ($SourcePath -match '(?i)\\(DL|InstallersUnpacked|SharePointFundation2010|SharePointServer2010|SharePointFundation2013|SharePointServer2013|SharePointServer2016|SharePointServer2019|SharePointServerSE|SharePoint2013Fundation|SharePointUnpacked)\\(.+)$') {
        $relPath = Join-Path $matches[1] $matches[2]
    }
    else {
        $relPath = Join-Path "DL" (Split-Path -Leaf $SourcePath)
    }

    # Keep DL in sp-install ONLY when the network share is read-only; if network DL is writable, stage temporary execution files in %TEMP%
    $destPath = if ($relPath -match '^(?i)DL[\\/]' -and $script:IsNetworkDlWritable) {
        Join-Path (Join-Path $env:TEMP "sp-installer-stage") (Split-Path -Leaf $SourcePath)
    } else {
        Join-Path $localRoot $relPath
    }
    $destFolder = Split-Path -Parent $destPath
    if (-not (Test-Path -LiteralPath $destFolder)) {
        New-Item -ItemType Directory -Path $destFolder -Force -ErrorAction SilentlyContinue | Out-Null
    }

    # Discover companion CAB sidecars for multi-part SharePoint CU packages (SPS2013, SPF2013, SPS2016, SPS2019, SPSSE)
    $sidecarCabs = @()
    $srcLeafMain = Split-Path -Leaf $SourcePath
    if ((-not $SkipSidecars) -and ($srcLeafMain -imatch '^(ubersrv|ubersts|uber|sts|wssloc).*\.exe$')) {
        $cabPrefix = $matches[1]
        $srcDirUb = Split-Path -Parent $SourcePath
        if (Test-Path -LiteralPath $srcDirUb) {
            $sidecarCabs = @(Get-ChildItem -LiteralPath $srcDirUb -Filter "${cabPrefix}*.cab" -File -ErrorAction SilentlyContinue | Sort-Object Name)
        }
    }

    $copyQueue = New-Object 'System.Collections.Generic.List[object]'
    $copyQueue.Add(@{ Src = $SourcePath; Dst = $destPath })
    foreach ($sc in $sidecarCabs) {
        $scDst = Join-Path $destFolder $sc.Name
        $copyQueue.Add(@{ Src = $sc.FullName; Dst = $scDst })
    }

    $totalBundleBytes = 0L
    foreach ($qItem in $copyQueue) {
        try {
            $fiQ = Get-Item -LiteralPath $qItem.Src -ErrorAction Stop
            $qItem["Len"] = [long]$fiQ.Length
            $totalBundleBytes += [long]$fiQ.Length
        } catch {
            $qItem["Len"] = 0L
        }
    }

    $pctSpan = [math]::Max(0.5, ($ProgressMaxPct - $ProgressMinPct))
    $doneBundleBytes = 0L

    for ($qIdx = 0; $qIdx -lt $copyQueue.Count; $qIdx++) {
        $curQ = $copyQueue[$qIdx]
        $curSrc = [string]$curQ.Src
        $curDst = [string]$curQ.Dst
        $srcLen = [long]$curQ.Len
        $needCopy = $true
        try {
            if (Test-Path -LiteralPath $curDst) {
                $dstInfo = Get-Item -LiteralPath $curDst -ErrorAction Stop
                if ($srcLen -gt 0 -and $srcLen -eq $dstInfo.Length) {
                    $needCopy = $false
                }
            }
        } catch { $needCopy = $true }

        if ($needCopy) {
            $leafName = Split-Path -Leaf $curDst
            Write-InstallLog "Copying package from network share to local working folder: $curDst..." "Info"
            if ($srcLen -gt 2097152 -and $script:GUIController) {
                $inFs = [System.IO.File]::Open($curSrc, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
                try {
                    $outFs = [System.IO.File]::Create($curDst)
                    try {
                        $buf = New-Object byte[] 1048576
                        $copied = 0L
                        $swUi = [System.Diagnostics.Stopwatch]::StartNew()
                        while (($read = $inFs.Read($buf, 0, $buf.Length)) -gt 0) {
                            $outFs.Write($buf, 0, $read)
                            $copied += $read
                            if ($swUi.ElapsedMilliseconds -ge 120) {
                                $swUi.Restart()
                                $frac = if ($totalBundleBytes -gt 0) { [double]($doneBundleBytes + $copied) / [double]$totalBundleBytes } else { [double]$copied / [double]$srcLen }
                                $mappedPct = $ProgressMinPct + ($pctSpan * [Math]::Min(1.0, $frac))
                                $mbDone = [Math]::Round(($doneBundleBytes + $copied) / 1MB, 1)
                                $mbTot = [Math]::Round([Math]::Max($srcLen, $totalBundleBytes) / 1MB, 1)
                                $idxPrefix = if ($copyQueue.Count -gt 1) { "($($qIdx + 1)/$($copyQueue.Count)) " } else { "" }
                                $copyMsg = Get-SPUiString -Key "SubStatusCopyLocalFmt" -DefaultValue "Local copy: {0} ({1} / {2} MB)..." -ArgsList @("$idxPrefix$leafName", $mbDone, $mbTot)
                                $script:GUIController.SetSubProgress($mappedPct, "$idxPrefix$leafName ($mbDone / $mbTot MB)", $copyMsg)
                            }
                            try { [System.Windows.Forms.Application]::DoEvents() } catch { $null = $_ }
                        }
                    } finally {
                        $outFs.Dispose()
                    }
                } finally {
                    $inFs.Dispose()
                }
            } else {
                Copy-Item -LiteralPath $curSrc -Destination $curDst -Force -ErrorAction Stop
                if ($script:GUIController) { $script:GUIController.DoEvents() }
            }
        }
        $doneBundleBytes += $srcLen
        try { Unblock-File -LiteralPath $curDst -ErrorAction SilentlyContinue } catch { $null = $_ }
    }

    if ($srcLeafMain -ieq "FilterPack.msi") {
        $srcDirFp = Split-Path -Parent $SourcePath
        foreach ($fpSidecar in @("FilterPk.cab", "files14.cat")) {
            $sideSrc = Join-Path $srcDirFp $fpSidecar
            $sideDst = Join-Path $destFolder $fpSidecar
            if ((Test-Path -LiteralPath $sideSrc) -and -not (Test-Path -LiteralPath $sideDst)) {
                Copy-Item -LiteralPath $sideSrc -Destination $sideDst -Force -ErrorAction SilentlyContinue
            }
        }
    }
    return $destPath
}

function Remove-SPStagedNetworkFile {
    param([string]$StagedPath)
    if ([string]::IsNullOrWhiteSpace($StagedPath)) { return }
    try {
        $stageDir = [System.IO.Path]::GetFullPath((Join-Path $env:TEMP "sp-installer-stage")).TrimEnd('\') + '\'
        $fullStaged = [System.IO.Path]::GetFullPath($StagedPath)
        if (-not $fullStaged.StartsWith($stageDir, [System.StringComparison]::OrdinalIgnoreCase)) { return }
        if (Test-Path -LiteralPath $fullStaged) {
            Remove-Item -LiteralPath $fullStaged -Force -ErrorAction SilentlyContinue
        }
        $leafStaged = Split-Path -Leaf $fullStaged
        $parentStaged = Split-Path -Parent $fullStaged
        if ($leafStaged -ieq "FilterPack.msi") {
            foreach ($fpSidecar in @("FilterPk.cab", "files14.cat")) {
                $sideP = Join-Path $parentStaged $fpSidecar
                if (Test-Path -LiteralPath $sideP) {
                    Remove-Item -LiteralPath $sideP -Force -ErrorAction SilentlyContinue
                }
            }
        } elseif ($leafStaged -imatch '^(ubersrv|ubersts|uber|sts|wssloc).*\.exe$' -and (Test-Path -LiteralPath $parentStaged)) {
            $cabPrefClean = $matches[1]
            Get-ChildItem -LiteralPath $parentStaged -Filter "${cabPrefClean}*.cab" -File -ErrorAction SilentlyContinue | ForEach-Object {
                Remove-Item -LiteralPath $_.FullName -Force -ErrorAction SilentlyContinue
            }
        }
    } catch { $null = $_ }
}

function Resolve-MsuPath {
    param([string]$FileName, [string]$HotfixId)
    $candPaths = @()
    if ($script:LocalDlDir -and $script:LocalDlDir -ne $DlDir) {
        $candPaths += @(
            (Join-Path $script:LocalDlDir "windows-2012r2\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2016\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2019\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2022\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2025\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-7sp1\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-81\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-10\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-11\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-client\updates\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2012r2\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2016\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2019\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2022\$FileName"),
            (Join-Path $script:LocalDlDir "windows-2025\$FileName"),
            (Join-Path $script:LocalDlDir "windows-7sp1\$FileName"),
            (Join-Path $script:LocalDlDir "windows-81\$FileName"),
            (Join-Path $script:LocalDlDir "windows-10\$FileName"),
            (Join-Path $script:LocalDlDir "windows-11\$FileName"),
            (Join-Path $script:LocalDlDir "windows-client\$FileName"),
            (Join-Path $script:LocalDlDir $FileName)
        )
    }
    $candPaths += @(
        (Join-Path $DlDir "windows-2012r2\updates\$FileName"),
        (Join-Path $DlDir "windows-2016\updates\$FileName"),
        (Join-Path $DlDir "windows-2019\updates\$FileName"),
        (Join-Path $DlDir "windows-2022\updates\$FileName"),
        (Join-Path $DlDir "windows-2025\updates\$FileName"),
        (Join-Path $DlDir "windows-7sp1\updates\$FileName"),
        (Join-Path $DlDir "windows-81\updates\$FileName"),
        (Join-Path $DlDir "windows-10\updates\$FileName"),
        (Join-Path $DlDir "windows-11\updates\$FileName"),
        (Join-Path $DlDir "windows-client\updates\$FileName"),
        (Join-Path $DlDir "windows-2012r2\$FileName"),
        (Join-Path $DlDir "windows-2016\$FileName"),
        (Join-Path $DlDir "windows-2019\$FileName"),
        (Join-Path $DlDir "windows-2022\$FileName"),
        (Join-Path $DlDir "windows-2025\$FileName"),
        (Join-Path $DlDir "windows-7sp1\$FileName"),
        (Join-Path $DlDir "windows-81\$FileName"),
        (Join-Path $DlDir "windows-10\$FileName"),
        (Join-Path $DlDir "windows-11\$FileName"),
        (Join-Path $DlDir "windows-client\$FileName"),
        (Join-Path $DlDir $FileName)
    )
    foreach ($p in $candPaths) {
        if (Test-Path $p) { return $p }
    }
    if ($HotfixId) {
        $cleanId = $HotfixId -replace '^KB', ''
        $searchDirs = @()
        if ($script:LocalDlDir -and $script:LocalDlDir -ne $DlDir) {
            $searchDirs += @(
                (Join-Path $script:LocalDlDir "windows-2012r2\updates"),
                (Join-Path $script:LocalDlDir "windows-2016\updates"),
                (Join-Path $script:LocalDlDir "windows-2019\updates"),
                (Join-Path $script:LocalDlDir "windows-2022\updates"),
                (Join-Path $script:LocalDlDir "windows-2025\updates"),
                (Join-Path $script:LocalDlDir "windows-7sp1\updates"),
                (Join-Path $script:LocalDlDir "windows-81\updates"),
                (Join-Path $script:LocalDlDir "windows-10\updates"),
                (Join-Path $script:LocalDlDir "windows-11\updates"),
                (Join-Path $script:LocalDlDir "windows-client\updates"),
                $script:LocalDlDir
            )
        }
        $searchDirs += @(
            (Join-Path $DlDir "windows-2012r2\updates"),
            (Join-Path $DlDir "windows-2016\updates"),
            (Join-Path $DlDir "windows-2019\updates"),
            (Join-Path $DlDir "windows-2022\updates"),
            (Join-Path $DlDir "windows-2025\updates"),
            (Join-Path $DlDir "windows-7sp1\updates"),
            (Join-Path $DlDir "windows-81\updates"),
            (Join-Path $DlDir "windows-10\updates"),
            (Join-Path $DlDir "windows-11\updates"),
            (Join-Path $DlDir "windows-client\updates"),
            $DlDir
        )
        foreach ($sDir in $searchDirs) {
            if (Test-Path $sDir) {
                $alt = Get-ChildItem -Path $sDir -Filter "*$cleanId*.msu" -File -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($alt) { return $alt.FullName }
            }
        }
    }
    $osInfoMsu = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $initOsCode } else { $null }
    $osSubFolder = if ($osInfoMsu -and $osInfoMsu.DlFolder) { [string]$osInfoMsu.DlFolder }
        elseif ($initOsBuild -ge 26100) { "windows-2025" }
        elseif ($initOsBuild -ge 20348) { "windows-2022" }
        elseif ($initOsBuild -ge 17763) { "windows-2019" }
        elseif ($initOsBuild -ge 14393) { "windows-2016" }
        elseif ($isWS2012R2) { "windows-2012r2" }
        else { "windows-10" }
    return (Join-Path $DlDir "$osSubFolder\updates\$FileName")
}

function Repair-Win2012R2EventProvidersForRollup {
    <#
        Fixes critical KTM transaction error in wmicmiplugin.dll (wevtcfg.cpp:1629, HR=0x80070002 -> Rollback 0x800f0922)
        during reboot after installing KB5031419 on Windows Server 2012 R2 (base image 6.3.9600.17031/17415).
        During boot phase (startupPhase 0), EventLogHandlerInstall creates new event provider keys
        within a KTM transaction (RegCreateKeyTransactedW), and then for providers containing a <channels> section
        invokes UpdateLegacyEventLogSources -> PublisherConfigReader, which opens the key NON-TRANSACTIONALLY (RegOpenKeyExW).
        For the new Microsoft-Windows-Security-Mitigations provider ({fae10392-f0af-4ac0-b8ff-9f4d920c3cdf}), the missing key
        in the committed registry prior to reboot causes error 0x80070002 and rolls back the entire KB5031419 update.
    #>
    if (-not $isWS2012R2) { return }
    try {
        $pubBase = "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WINEVT\Publishers"
        if (-not (Test-Path $pubBase)) { return }
        $providersToEnsure = @(
            @{
                Guid = "{fae10392-f0af-4ac0-b8ff-9f4d920c3cdf}"
                Name = "Microsoft-Windows-Security-Mitigations"
                Dll  = "%SystemRoot%\system32\Microsoft-Windows-System-Events.dll"
            },
            @{
                Guid = "{e02a841c-75a3-4fa7-afc8-ae09cf9b7f23}"
                Name = "Microsoft-Windows-Kernel-Audit-API-Calls"
                Dll  = "%SystemRoot%\system32\Microsoft-Windows-System-Events.dll"
            }
        )
        foreach ($prv in $providersToEnsure) {
            $keyPath = Join-Path $pubBase $prv.Guid
            $existingDefault = $null
            if (Test-Path $keyPath) {
                try { $existingDefault = (Get-Item -LiteralPath $keyPath -ErrorAction SilentlyContinue).GetValue("") } catch { $existingDefault = $null }
            }
            if (-not (Test-Path $keyPath) -or [string]::IsNullOrWhiteSpace([string]$existingDefault)) {
                Write-InstallLog "Registering WINEVT provider $($prv.Name) $($prv.Guid) (preventing error 0x800f0922 / wevtcfg.cpp:1629)..." "Info"
                $null = New-Item -Path $keyPath -Force -ErrorAction SilentlyContinue
                Set-ItemProperty -LiteralPath $keyPath -Name "(Default)" -Value $prv.Name -Force -ErrorAction SilentlyContinue
                New-ItemProperty -LiteralPath $keyPath -Name "ResourceFileName" -Value $prv.Dll -PropertyType ExpandString -Force -ErrorAction SilentlyContinue | Out-Null
                New-ItemProperty -LiteralPath $keyPath -Name "MessageFileName" -Value $prv.Dll -PropertyType ExpandString -Force -ErrorAction SilentlyContinue | Out-Null
            }
        }
    } catch {
        Write-InstallLog "Warning while preparing WINEVT Publishers keys: $($_.Exception.Message)" "Warning"
    }
}

function New-CbsLogMonitorState {
    param([string]$TaskLabel)
    $cbsPath = "$env:windir\Logs\CBS\CBS.log"
    $initOffset = 0L
    if (Test-Path -LiteralPath $cbsPath) {
        try { $initOffset = (Get-Item -LiteralPath $cbsPath -ErrorAction SilentlyContinue).Length } catch { $initOffset = 0L }
    }
    return @{
        Path           = $cbsPath
        Offset         = [long]$initOffset
        Percent        = 2
        StageMax       = 12
        StageText      = (Get-SPUiString -Key "CbsStageInit" -DefaultValue "Initializing Windows Update / CBS installer...")
        TaskLabel      = $TaskLabel
        CsiOpsCount    = 0
        StartTime      = [datetime]::Now
        LastLogTime    = [datetime]::Now
        LastTickTime   = [datetime]::Now
    }
}

function Update-CbsLogMonitor {
    param([hashtable]$State)
    if ($null -eq $State) { return }
    $cbsPath = $State.Path
    $now = [datetime]::Now
    $newMessages = New-Object 'System.Collections.Generic.List[string]'

    if (Test-Path -LiteralPath $cbsPath) {
        try {
            $fs = [System.IO.File]::Open($cbsPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
            try {
                if ($fs.Length -lt $State.Offset) {
                    $State.Offset = 0L
                }
                if ($fs.Length -gt $State.Offset) {
                    $null = $fs.Seek($State.Offset, [System.IO.SeekOrigin]::Begin)
                    $sr = New-Object System.IO.StreamReader($fs, [System.Text.Encoding]::UTF8, $true, 4096)
                    while (-not $sr.EndOfStream) {
                        $line = $sr.ReadLine()
                        if ([string]::IsNullOrWhiteSpace($line)) { continue }

                        if ($line -match 'Percent progress:\s*(\d+)') {
                            $p = [int]$matches[1]
                            if ($p -gt $State.Percent -and $p -le 99) {
                                $State.Percent = $p
                                if ($State.StageMax -lt $p) { $State.StageMax = [Math]::Min(99, $p + 5) }
                            }
                        }
                        elseif ($line -match 'External EvaluateApplicability') {
                            if ($State.Percent -lt 6) { $State.Percent = 6; $State.StageMax = 14 }
                            $State.StageText = Get-SPUiString -Key "CbsStageEval" -DefaultValue "Verifying package applicability (EvaluateApplicability)..."
                            $newMessages.Add("[CBS] Verifying update package applicability and dependencies...")
                        }
                        elseif ($line -match 'Perf:\s*Entering stage:\s*Planning') {
                            if ($State.Percent -lt 15) { $State.Percent = 15; $State.StageMax = 26 }
                            $State.StageText = Get-SPUiString -Key "CbsStagePlan" -DefaultValue "Planning CBS component changes (Planning)..."
                            $newMessages.Add("[CBS] Planning stage: analyzing component tree and manifests...")
                        }
                        elseif ($line -match 'Extracting all files from cabinet\s+([^\s\\\/]+)') {
                            $cabName = $matches[1]
                            if ($State.Percent -lt 28) { $State.Percent = 28; $State.StageMax = 44 }
                            $State.StageText = Get-SPUiString -Key "CbsStageExtractFmt" -DefaultValue "Extracting cabinet {0}..." -ArgsList @($cabName)
                            $newMessages.Add("[CBS] Extracting cabinet archive contents: $cabName...")
                        }
                        elseif ($line -match 'Perf:\s*Entering stage:\s*Resolving') {
                            if ($State.Percent -lt 45) { $State.Percent = 45; $State.StageMax = 54 }
                            $State.StageText = Get-SPUiString -Key "CbsStageResolve" -DefaultValue "Resolving package dependencies (Resolving)..."
                            $newMessages.Add("[CBS] Resolving package dependencies and WinSxS library versions...")
                        }
                        elseif ($line -match 'Perf:\s*Ready for complete Component closure') {
                            if ($State.Percent -lt 55) { $State.Percent = 55; $State.StageMax = 64 }
                            $State.StageText = Get-SPUiString -Key "CbsStageClosure" -DefaultValue "Finalizing WinSxS component closure..."
                            $newMessages.Add("[CBS] WinSxS component tree closure completed - preparing for staging...")
                        }
                        elseif ($line -match 'Perf:\s*Entering stage:\s*Staging') {
                            if ($State.Percent -lt 65) { $State.Percent = 65; $State.StageMax = 84 }
                            $State.StageText = Get-SPUiString -Key "CbsStageStaging" -DefaultValue "Staging files in WinSxS store (Staging)..."
                            $newMessages.Add("[CBS] Staging phase: copying and extracting files into WinSxS store...")
                        }
                        elseif ($line -match 'CSI\s+[0-9a-f]+\s+Performing\s+(\d+)\s+operations') {
                            $ops = [int]$matches[1]
                            $State.CsiOpsCount++
                            $calcPct = [Math]::Min(86, 65 + ($State.CsiOpsCount * 3))
                            if ($calcPct -gt $State.Percent) { $State.Percent = $calcPct; $State.StageMax = 87 }
                            $State.StageText = Get-SPUiString -Key "CbsStageCsiFmt" -DefaultValue "Executing servicing transaction #{0} ({1} ops, CSI)..." -ArgsList @($State.CsiOpsCount, $ops)
                            if ($ops -ge 5 -or $State.CsiOpsCount -le 3 -or ($State.CsiOpsCount % 3 -eq 0)) {
                                $newMessages.Add("[CSI] Performing $ops component store operations (transaction #$($State.CsiOpsCount))...")
                            }
                        }
                        elseif ($line -match 'Perf:\s*Entering stage:\s*(Install|Uninstalling)') {
                            if ($State.Percent -lt 88) { $State.Percent = 88; $State.StageMax = 94 }
                            $State.StageText = Get-SPUiString -Key "CbsStageInstall" -DefaultValue "Installing components and registering manifests..."
                            $newMessages.Add("[CBS] Installation stage: registering components and updating system configuration...")
                        }
                        elseif ($line -match 'Loading\s+(?:CMI\s+)?installer\s+DLL\s+from\s+(?:explicit\s+)?path:.*\\(mofinstall\.dll)\b') {
                            if ($State.Percent -lt 92) { $State.Percent = 92; $State.StageMax = 98 }
                            $State.StageText = Get-SPUiString -Key "CbsStageMof" -DefaultValue "Registering WMI/MOF components (mofinstall.dll)..."
                            $newMessages.Add("[CBS] Registering WMI/MOF schema components (mofinstall.dll)...")
                        }
                        elseif ($line -match 'FinalCommitPackagesState|Stage component complete') {
                            if ($State.Percent -lt 95) { $State.Percent = 95; $State.StageMax = 99 }
                            $State.StageText = Get-SPUiString -Key "CbsStageCommit" -DefaultValue "Committing package state in CBS registry..."
                            $newMessages.Add("[CBS] Committing final package state in CBS database...")
                        }
                        elseif ($line -match 'Package:\s*(Package_for_KB\d+[^\s,]*).*CurrentState:\s*\d+\s*-->\s*(\d+)') {
                            $pkgShort = $matches[1]
                            $newState = [int]$matches[2]
                            $stateDesc = switch ($newState) {
                                96  { "Staged (pending finalization on reboot)" }
                                112 { "Installed (fully installed)" }
                                default { "State code $newState" }
                            }
                            if ($State.Percent -lt 96) { $State.Percent = 96; $State.StageMax = 99 }
                            $newMessages.Add("[CBS] Package ${pkgShort}: state transition -> $stateDesc")
                        }
                        elseif ($line -match 'Error\s+.*(Failed|0x80\w+)') {
                            $errTrim = ($line -replace '^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2},\s*Error\s+', '').Trim()
                            if ($errTrim.Length -gt 160) { $errTrim = $errTrim.Substring(0, 160) + "..." }
                            $newMessages.Add("[CBS-WARN] $errTrim")
                        }
                    }
                    $State.Offset = $fs.Position
                }
            } finally {
                $fs.Dispose()
            }
        } catch { $null = $_ }
    }

    # Smoothly advance progress within the current stage if an operation (e.g., large CAB extraction) takes longer
    if (($now - $State.LastTickTime).TotalSeconds -ge 4) {
        $State.LastTickTime = $now
        if ($State.Percent -lt $State.StageMax) {
            $State.Percent = [Math]::Min($State.StageMax, $State.Percent + 1)
        }
    }

    # Emit new messages to console/log (at most 3 per cycle to keep UI responsive)
    $shown = 0
    foreach ($msg in $newMessages) {
        if ($shown -lt 3) {
            $lvl = if ($msg -like "*[CBS-WARN]*") { "Warning" } else { "Info" }
            Write-InstallLog $msg $lvl
            $shown++
            $State.LastLogTime = $now
        }
    }

    # Emit heartbeat if CBS performs a long disk operation for 12s without new log lines
    if ($shown -eq 0 -and ($now - $State.LastLogTime).TotalSeconds -ge 12) {
        $elapsed = [int]($now - $State.StartTime).TotalSeconds
        $mins = [math]::Floor($elapsed / 60)
        $secs = $elapsed % 60
        Write-InstallLog "[$($State.TaskLabel)] Progress: $($State.Percent)% - $($State.StageText) (elapsed: ${mins}m ${secs}s)" "Info"
        $State.LastLogTime = $now
    }

    if ($script:GUIController) {
        $elapsed = [int]($now - $State.StartTime).TotalSeconds
        $mins = [math]::Floor($elapsed / 60)
        $secs = $elapsed % 60
        $statusLine = "$($State.TaskLabel) [$($State.Percent)%] - $($State.StageText) (${mins}m ${secs}s)"
        $script:GUIController.SetSubProgress($State.Percent, $statusLine)
        $script:GUIController.DoEvents()
    }
}

function Install-SingleMsu {
    param(
        [string]$MsuFile,
        [string]$HotfixId,
        [string]$Name
    )
    $needsReapplyAfterFeatures = $false
    if ($HotfixId) {
        $needsReapplyAfterFeatures = Test-SPUpdateNeedsReapplyAfterFeatures -KbId $HotfixId
        if ((-not $needsReapplyAfterFeatures) -and (Test-CachedHotFixInstalled -KbId $HotfixId)) {
            Write-InstallLog "Update $HotfixId ($Name) is already installed in the system. Skipping." "Success"
            return $true
        }
        if ($needsReapplyAfterFeatures) {
            Write-InstallLog "[UPDATE-REAPPLY] Re-applying $HotfixId ($Name) because .NET Framework 3.5 or OS role features were enabled after this update was originally installed." "Info"
        }
    }

    $actualPath = Resolve-MsuPath -FileName $MsuFile -HotfixId $HotfixId
    if (-not (Test-Path $actualPath)) {
        throw "Update file not found: $actualPath"
    }

    if ($HotfixId -eq "KB5031419") {
        Repair-Win2012R2EventProvidersForRollup
    }

    # Stop .NET Runtime Optimization Services (mscorsvw.exe) to prevent 0x80070020 (ERROR_SHARING_VIOLATION / Exit code 32)
    foreach ($ngenSvc in @("clr_optimization_v4.0.30319_64", "clr_optimization_v4.0.30319_32", "clr_optimization_v2.0.50727_64", "clr_optimization_v2.0.50727_32")) {
        try {
            $sNgen = Get-Service -Name $ngenSvc -ErrorAction SilentlyContinue
            if ($sNgen -and $sNgen.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Stopped) {
                Stop-Service -Name $ngenSvc -Force -ErrorAction SilentlyContinue
            }
        } catch { $null = $_ }
    }
    Get-Process -Name "mscorsvw" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue

    Stop-WindowsUpdateService
    Sync-WmiLastServiceReadyForCbs
    Write-InstallLog "Installing update: $Name ($MsuFile)..." "Info"

    $wusaPath = $actualPath
    if (Test-IsNetworkPath $actualPath) {
        $wusaPath = Copy-NetworkFileToLocalInstallDir -SourcePath $actualPath
    }
    if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
        $msuDisplay = if ($HotfixId) { "$Name ($HotfixId)" } else { $Name }
        $null = Assert-SPPackageIntegrityBeforeUse -FilePath $wusaPath -ConfigDir (Join-Path $ScriptDir "config") -KbId $HotfixId -RequireMicrosoftSignature -ExpandMsuCabFallback -DisplayName $msuDisplay
    }

    $maxWusaAttempts = 3
    $code = -1
    for ($wusaAttempt = 1; $wusaAttempt -le $maxWusaAttempts; $wusaAttempt++) {
        $cbsMon = New-CbsLogMonitorState -TaskLabel "$Name ($HotfixId)"
        if ($script:GUIController) {
            $initWusaMsg = Get-SPUiString -Key "SubStatusInstallingFmt" -DefaultValue "Installing: {0}..." -ArgsList @($Name)
            $script:GUIController.SetSubProgress(2, $initWusaMsg)
        }
        Write-InstallLog "[WUSA] Launched wusa.exe `"$wusaPath`" /quiet /norestart - monitoring C:\Windows\Logs\CBS\CBS.log..." "Info"

        $proc = Start-Process -FilePath "$env:windir\System32\wusa.exe" -ArgumentList "`"$wusaPath`" /quiet /norestart" -PassThru
        try { $null = $proc.Handle } catch { $null = $_ }
        while (-not $proc.HasExited) {
            Update-CbsLogMonitor -State $cbsMon
            Wait-SPGuiResponsive -Milliseconds 300
        }
        Update-CbsLogMonitor -State $cbsMon
        $code = $proc.ExitCode
        $wusaReturnedAlreadyInstalled = ($code -eq 2359302)
        if (($code -in @(2359301, -2145124329)) -or ($needsReapplyAfterFeatures -and $wusaReturnedAlreadyInstalled)) {
            $tmpCabDir = Join-Path $env:TEMP ("msu_dism_" + ($HotfixId -replace '[^A-Za-z0-9]', '') + "_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
            try {
                New-Item -ItemType Directory -Path $tmpCabDir -Force -ErrorAction SilentlyContinue | Out-Null
                # Classic CAB-wrapped .msu packages (magic 'MSCF', including WS2022/WS2025 .NET Framework MSUs
                # such as KB5127687/KB5127690) fail with Exit code 50 (0x80070032 ERROR_NOT_SUPPORTED) when passed
                # directly to `dism /Online /Add-Package`. Only WIM-based UUP .msu packages (magic 'MSWIM' on
                # Win11/WS2025 24H2+) support direct online .msu servicing; CAB MSUs must be expanded to .cab first.
                $isWimMsu = $false
                try {
                    $msuHdr = New-Object byte[] 5
                    $fsMsu = [System.IO.File]::OpenRead($wusaPath)
                    try {
                        if ($fsMsu.Read($msuHdr, 0, 5) -eq 5) {
                            $isWimMsu = ([System.Text.Encoding]::ASCII.GetString($msuHdr) -eq "MSWIM")
                        }
                    } finally {
                        $fsMsu.Dispose()
                    }
                } catch { $null = $_ }

                $needCabFallback = -not ($isWimMsu -and ($initOsBuild -ge 22000))
                if (-not $needCabFallback) {
                    $dismReasonMsg = if ($needsReapplyAfterFeatures -and $wusaReturnedAlreadyInstalled) {
                        "WUSA returned Already Installed ($code) during post-.NET 3.5 / OS role re-apply for $Name - forcing DISM sub-package evaluation..."
                    } else {
                        "WUSA reported pending reboot ($code) for $Name - installing UUP .msu directly via DISM with progress monitoring..."
                    }
                    Write-InstallLog $dismReasonMsg "Info"
                    $msuLeaf = Split-Path -Leaf $wusaPath
                    $cbsMon.Percent = 10
                    $cbsMon.StageMax = 35
                    $cbsMon.StageText = "DISM Add-Package ($msuLeaf)..."
                    $dismOutFile = Join-Path $tmpCabDir "dism_stdout.log"
                    $dismProc = Start-Process -FilePath "$env:windir\System32\dism.exe" -ArgumentList "/Online /Add-Package /PackagePath:`"$wusaPath`" /NoRestart /English" -WindowStyle Hidden -RedirectStandardOutput $dismOutFile -PassThru
                    try { $null = $dismProc.Handle } catch { $null = $_ }
                    $lastDismPct = -1
                    while (-not $dismProc.HasExited) {
                        if (Test-Path -LiteralPath $dismOutFile) {
                            try {
                                $dismRaw = Get-Content -LiteralPath $dismOutFile -Raw -ErrorAction SilentlyContinue
                                if ($dismRaw) {
                                    $pctMatches = [regex]::Matches($dismRaw, '(\d{1,3})[.,]\d+%')
                                    if ($pctMatches.Count -gt 0) {
                                        $dPct = [int]$pctMatches[$pctMatches.Count - 1].Groups[1].Value
                                        if ($dPct -gt $lastDismPct) {
                                            $lastDismPct = $dPct
                                            $cbsMon.Percent = [Math]::Min(99, $dPct)
                                            $cbsMon.StageMax = [Math]::Min(99, $dPct + 4)
                                            $cbsMon.StageText = "DISM Add-Package ($msuLeaf): $dPct%"
                                            if ($dPct % 10 -eq 0 -or $dPct -eq 100) {
                                                Write-InstallLog "[DISM] Installation progress for $($msuLeaf): $dPct%" "Info"
                                                $cbsMon.LastLogTime = [datetime]::Now
                                            }
                                        }
                                    }
                                }
                            } catch { $null = $_ }
                        }
                        Update-CbsLogMonitor -State $cbsMon
                        Wait-SPGuiResponsive -Milliseconds 300
                    }
                    Update-CbsLogMonitor -State $cbsMon
                    $code = $dismProc.ExitCode
                    if ($code -in @(50, -2147024846)) {
                        Write-InstallLog "[DISM] Direct online .msu servicing returned NOT_SUPPORTED ($code) for $Name - falling back to CAB extraction..." "Warning"
                        $needCabFallback = $true
                    }
                }
                if ($needCabFallback) {
                    $dismCabMsg = if ($needsReapplyAfterFeatures -and $wusaReturnedAlreadyInstalled) {
                        "WUSA returned Already Installed ($code) during post-.NET 3.5 / OS role re-apply for $Name - forcing DISM (.cab) sub-package evaluation..."
                    } else {
                        "WUSA reported pending reboot ($code) for $Name - installing directly via DISM (.cab) with progress monitoring..."
                    }
                    Write-InstallLog $dismCabMsg "Info"
                    if ($script:GUIController) {
                        $extCabMsg = Get-SPUiString -Key "CbsStageExtractFmt" -DefaultValue "Extracting cabinet {0}..." -ArgsList @($MsuFile)
                        $script:GUIController.SetSubProgress(10, $extCabMsg)
                    }
                    Write-InstallLog "[DISM] Extracting .msu package to temporary folder: $tmpCabDir..." "Info"
                    $expProc = Start-Process -FilePath "$env:windir\System32\expand.exe" -ArgumentList "-F:*.cab `"$wusaPath`" `"$tmpCabDir`"" -WindowStyle Hidden -PassThru
                    try { $null = $expProc.Handle } catch { $null = $_ }
                    Wait-SPProcessResponsive -Process $expProc
                    $cabs = @(Get-ChildItem -Path $tmpCabDir -Filter "*.cab" -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -notmatch '(?i)(WSUSSCAN|DesktopDeployment|AggregatedMetadata)' } | Sort-Object { if ($_.Name -match '(?i)^SSU-') { 0 } else { 1 } }, Name)
                    if ($cabs.Count -gt 0) {
                        $aggCabCode = 0
                        foreach ($cab in $cabs) {
                            Write-InstallLog "[DISM] Installing extracted CAB archive: $($cab.Name)..." "Info"
                            $cbsMon.Percent = 15
                            $cbsMon.StageMax = 35
                            $cbsMon.StageText = "DISM Add-Package ($($cab.Name))..."
                            $dismOutFile = Join-Path $tmpCabDir "dism_stdout.log"
                            $dismProc = Start-Process -FilePath "$env:windir\System32\dism.exe" -ArgumentList "/Online /Add-Package /PackagePath:`"$($cab.FullName)`" /NoRestart /English" -WindowStyle Hidden -RedirectStandardOutput $dismOutFile -PassThru
                            try { $null = $dismProc.Handle } catch { $null = $_ }
                            $lastDismPct = -1
                            while (-not $dismProc.HasExited) {
                                if (Test-Path -LiteralPath $dismOutFile) {
                                    try {
                                        $dismRaw = Get-Content -LiteralPath $dismOutFile -Raw -ErrorAction SilentlyContinue
                                        if ($dismRaw) {
                                            $pctMatches = [regex]::Matches($dismRaw, '(\d{1,3})[.,]\d+%')
                                            if ($pctMatches.Count -gt 0) {
                                                $dPct = [int]$pctMatches[$pctMatches.Count - 1].Groups[1].Value
                                                if ($dPct -gt $lastDismPct) {
                                                    $lastDismPct = $dPct
                                                    $cbsMon.Percent = [Math]::Min(99, $dPct)
                                                    $cbsMon.StageMax = [Math]::Min(99, $dPct + 4)
                                                    $cbsMon.StageText = "DISM Add-Package ($($cab.Name)): $dPct%"
                                                    if ($dPct % 10 -eq 0 -or $dPct -eq 100) {
                                                        Write-InstallLog "[DISM] Installation progress for $($cab.Name): $dPct%" "Info"
                                                        $cbsMon.LastLogTime = [datetime]::Now
                                                    }
                                                }
                                            }
                                        }
                                    } catch { $null = $_ }
                                }
                                Update-CbsLogMonitor -State $cbsMon
                                Wait-SPGuiResponsive -Milliseconds 300
                            }
                            Update-CbsLogMonitor -State $cbsMon
                            $cabCode = $dismProc.ExitCode
                            if ($cabCode -eq 3010) {
                                $aggCabCode = 3010
                            } elseif ($cabCode -notin @(0, 2359302)) {
                                $aggCabCode = $cabCode
                                break
                            }
                        }
                        $code = $aggCabCode
                    }
                }
            } finally {
                if (Test-Path -LiteralPath $tmpCabDir) {
                    Remove-Item -LiteralPath $tmpCabDir -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
            if ($needsReapplyAfterFeatures -and $wusaReturnedAlreadyInstalled -and ($code -in @(-2146498530, 2148468766, 2359302))) {
                Write-InstallLog "[UPDATE-REAPPLY] CBS confirmed $HotfixId ($Name) is already applied or superseded for all enabled features (DISM Code: $code)." "Info"
                $code = 0
            }
        }

        if ($code -in @(32, -2147024864) -and $wusaAttempt -lt $maxWusaAttempts) {
            Write-InstallLog "WUSA/DISM encountered file sharing violation (Exit code: $code / 0x80070020). Stopping background .NET optimization / update locks and retrying in 5s (attempt $($wusaAttempt + 1)/$maxWusaAttempts)..." "Warning"
            Get-Process -Name "mscorsvw" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
            Stop-WindowsUpdateService
            Wait-SPGuiResponsive -Milliseconds 5000
            continue
        }
        break
    }

    if ($code -eq 3010) {
        Set-PendingRebootMarker -Reason "$Name (WUSA/DISM 3010)"
        # On WS2022/WS2025, LCUs immediately stage background FOD Reservicing (FCAcquirerWUClient -> wuauserv).
        # Stopping UsoSvc/wuauserv/BITS here and draining TrustedInstaller right before reboot prevents
        # TrustedInstaller from hanging in StopPending for 15+ min and deadlocking shutdown.
        Stop-SPCbsFodReservicingBeforeReboot
    }
    if ($code -in @(0, 3010, 2359302)) {
        Remove-SPStagedNetworkFile -StagedPath $wusaPath
        if ($script:GUIController) {
            $doneSubMsg = Get-SPUiString -Key "SubStatusCompletedCodeFmt" -DefaultValue "Completed: {0} (Code: {1})" -ArgsList @($Name, $code)
            $script:GUIController.SetSubProgress(100, $doneSubMsg)
        }
        $script:CachedHotFixSet = $null
        $script:CachedCbsTimestamps = $null
        if ($HotfixId -and $needsReapplyAfterFeatures) {
            Complete-SPUpdateReapplyMarker -KbId $HotfixId
        }
        Write-InstallLog "Installed successfully: $Name (Code: $code)." "Success"
        return $true
    }
    throw "WUSA/DISM installer error (Exit code: $code)"
}

function Install-SingleNdpExe {
    param(
        [string]$ExeFile,
        [string]$HotfixId,
        [string]$Name
    )
    if ($HotfixId -and (Test-CachedHotFixInstalled -KbId $HotfixId)) {
        Write-InstallLog "Update $HotfixId ($Name) is already installed in the system. Skipping." "Success"
        return $true
    }
    $actualExe = Get-DlFile $ExeFile
    if (-not (Test-Path -LiteralPath $actualExe)) {
        $cleanKb = $HotfixId -replace '^(?i)KB', ''
        foreach ($sDir in @((Join-Path $DlDir "windows-7sp1\updates"), (Join-Path $DlDir "windows-client\updates"), $DlDir)) {
            if (Test-Path -LiteralPath $sDir) {
                $altExe = Get-ChildItem -LiteralPath $sDir -Filter "*$cleanKb*.exe" -File -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
                if ($altExe) { $actualExe = $altExe.FullName; break }
            }
        }
    }
    if (-not (Test-Path -LiteralPath $actualExe)) {
        throw "Update file not found: $actualExe"
    }
    Get-Process -Name "mscorsvw" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Stop-WindowsUpdateService
    Write-InstallLog "Installing .NET update: $Name ($ExeFile)..." "Info"
    $runExe = $actualExe
    if (Test-IsNetworkPath $actualExe) {
        $runExe = Copy-NetworkFileToLocalInstallDir -SourcePath $actualExe -ProgressMinPct 0 -ProgressMaxPct 15
    }
    $cbsMonNdp = New-CbsLogMonitorState -TaskLabel "$Name ($HotfixId)"
    if ($script:GUIController) {
        $initMsg = Get-SPUiString -Key "SubStatusInstallingFmt" -DefaultValue "Installing: {0}..." -ArgsList @($Name)
        $script:GUIController.SetSubProgress(15, $initMsg)
    }
    $proc = Start-Process -FilePath $runExe -ArgumentList "/q /norestart" -PassThru
    try { $null = $proc.Handle } catch { $null = $_ }
    while (-not $proc.HasExited) {
        Update-CbsLogMonitor -State $cbsMonNdp
        Wait-SPGuiResponsive -Milliseconds 300
    }
    Update-CbsLogMonitor -State $cbsMonNdp
    $code = $proc.ExitCode
    if ($code -eq 3010) {
        Set-PendingRebootMarker -Reason "$Name (ExitCode 3010)"
    }
    if ($code -in @(0, 3010)) {
        Remove-SPStagedNetworkFile -StagedPath $runExe
        $script:CachedHotFixSet = $null
        if ($script:GUIController) { $script:GUIController.SetSubProgress(100, "Completed: $Name (Code: $code)") }
        Write-InstallLog "Installed successfully: $Name (Code: $code)." "Success"
        return $true
    }
    throw ".NET update installer error ($Name, Exit code: $code)"
}

function Invoke-Installer {
    param(
        [string]$FilePath,
        [string]$Arguments,
        [string]$StepNum,
        [string]$Name,
        [switch]$Optional,
        [double]$ProgressMinPct = 0.0,
        [double]$ProgressMaxPct = 100.0
    )
    if ([string]::IsNullOrWhiteSpace($FilePath) -or -not (Test-Path $FilePath)) {
        Write-InstallLog "File not found: $FilePath. Skipping..." "Warning"
        return
    }
    Write-LogStep $StepNum $Name "START"
    $instStartLog = Get-SPUiString -Key "SubStatusInstallingFmt" -DefaultValue "Installing: {0}..." -ArgsList @($Name)
    Write-InstallLog "[$StepNum] $instStartLog" "Info"
    $pSpan = [math]::Max(1.0, ($ProgressMaxPct - $ProgressMinPct))
    if ($script:GUIController) {
        $script:GUIController.SetSubProgress([math]::Max(0.5, $ProgressMinPct + ($pSpan * 0.02)), $instStartLog, $instStartLog)
    }

    $activeLogFile = $null
    $effectiveFilePath = $FilePath
    $effectiveArgs = $Arguments
    $stagedPathsToClean = @()
    $env:SEE_MASK_NOZONECHECKS = "1"
    $instWorkBasePct = $ProgressMinPct + ($pSpan * 0.04)

    try {
        if ($FilePath -match 'msiexec(\.exe)?$' -and $effectiveArgs -match '(\/[ip])\s+"([^"]+)"') {
            $switchType = $matches[1]
            $pkgPath = $matches[2]
            if ((Test-Path $pkgPath) -and (Test-IsNetworkPath $pkgPath)) {
                $copyEndPct = $ProgressMinPct + ($pSpan * 0.16)
                $localPkg = Copy-NetworkFileToLocalInstallDir -SourcePath $pkgPath -ProgressMinPct $ProgressMinPct -ProgressMaxPct $copyEndPct
                if (Test-Path $localPkg) {
                    $stagedPathsToClean += $localPkg
                    $effectiveArgs = $effectiveArgs.Replace("$switchType `"$pkgPath`"", "$switchType `"$localPkg`"")
                    $instWorkBasePct = $copyEndPct
                }
            }
        }
        if ($effectiveArgs -match '\/l\*v\s+"([^"]+)"') {
            $activeLogFile = $matches[1]
        }
        if ($FilePath -match 'msiexec(\.exe)?$' -and $effectiveArgs -match '(\/[ip])\s+' -and $effectiveArgs -notmatch '\bMSIFASTINSTALL=' -and $initOsBuild -ge 7600) {
            $effectiveArgs = "$effectiveArgs MSIFASTINSTALL=7"
        }

        $leafExe = Split-Path -Leaf $FilePath
        if ((Test-IsNetworkPath $FilePath) -and $leafExe -match '\.exe$' -and $leafExe -notmatch '^(?i)setup\.exe$') {
            $copyEndPct2 = $ProgressMinPct + ($pSpan * 0.16)
            $localExe = Copy-NetworkFileToLocalInstallDir -SourcePath $FilePath -ProgressMinPct $ProgressMinPct -ProgressMaxPct $copyEndPct2
            if (Test-Path $localExe) {
                $stagedPathsToClean += $localExe
                $effectiveFilePath = $localExe
                $instWorkBasePct = $copyEndPct2
            }
        }
        if ($leafExe -match '^(?i)(WcfDataServices|WcfDataServices56|SSMS-Setup-ENU(-18\.12\.1)?)\.exe$' -and $effectiveArgs -notmatch 'burn\.disable\.unelevate') {
            $effectiveArgs = "$effectiveArgs -burn.disable.unelevate".Trim()
        }

        $safeArgsForLog = ConvertTo-SPRedactedLogText -Text $effectiveArgs
        $launchMsg = Get-SPUiString -Key "LogInstallerLaunchingFmt" -DefaultValue "Launching process: `"{0}`" {1}" -ArgsList @($effectiveFilePath, $safeArgsForLog)
        Write-InstallLog "[$StepNum] $launchMsg" "Info"
        $startTime = [datetime]::Now
        $lastLogEmit = [datetime]::Now
        $lastDiscoveryTime = [datetime]::MinValue
        $lastStsadmCheck = [datetime]::MinValue
        $stsadmSingleThreadWatch = @{}
        $enableStsadmExitGuard = ($initOsBuild -ge 26100) -and ((Get-ActiveSpEdition) -in @("SPF2010", "SPS2010"))
        $logOffset = 0L
        $lastReportedLine = ""
        $logEventCounter = 0
        $maxSeenInnerPct = 2.0
        $isSqlInstaller = ($leafExe -imatch '^setup\.exe$' -and $effectiveFilePath -imatch 'SQL') -or ($leafExe -imatch '^SQLServer.*\.exe$')
        $expectedScaleEvents = if ($Name -imatch 'SharePoint.*(Server|Foundation)|SP CORE|SQL Server') { 85.0 } elseif ($Name -imatch 'Language Pack|SSMS') { 45.0 } else { 20.0 }
        $expectedScaleSeconds = if ($Name -imatch 'SharePoint.*(Server|Foundation)|SQL Server') { 240.0 } elseif ($Name -imatch 'Language Pack|SSMS|Hotfix|CU') { 120.0 } else { 45.0 }

        $Proc = Start-Process -FilePath $effectiveFilePath -ArgumentList $effectiveArgs -PassThru
        try { $null = $Proc.Handle } catch { $null = $_ }
        $pidMsg = Get-SPUiString -Key "LogInstallerStartedPidFmt" -DefaultValue "Process started (PID: {0}). Monitoring installation progress..." -ArgsList @($Proc.Id)
        Write-InstallLog "[$StepNum] $pidMsg" "Info"

        while (-not $Proc.HasExited) {
            $now = [datetime]::Now

            # Automatically discover active installer log file in default %TEMP% or SQL Server Setup Bootstrap\Log
            if ((-not $activeLogFile -or -not (Test-Path -LiteralPath $activeLogFile)) -and (($now - $lastDiscoveryTime).TotalSeconds -ge 2)) {
                $lastDiscoveryTime = $now
                if ($isSqlInstaller) {
                    $sqlBootRoots = @(Get-ChildItem -Path "$env:ProgramFiles\Microsoft SQL Server" -Directory -ErrorAction SilentlyContinue | ForEach-Object { Join-Path $_.FullName "Setup Bootstrap\Log" } | Where-Object { Test-Path -LiteralPath $_ })
                    foreach ($sbRoot in $sqlBootRoots) {
                        $latestSub = Get-ChildItem -LiteralPath $sbRoot -Directory -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -ge $startTime.AddSeconds(-10) } | Sort-Object LastWriteTime -Descending | Select-Object -First 1
                        if ($latestSub) {
                            $candDet = Join-Path $latestSub.FullName "Detail.txt"
                            if (Test-Path -LiteralPath $candDet) {
                                $activeLogFile = $candDet
                                $logOffset = 0L
                                Write-InstallLog "[$StepNum] Streaming SQL Server Setup log: $candDet" "Info"
                                break
                            }
                        }
                    }
                }
                if (-not $activeLogFile) {
                    $searchDirs = @($OrigTemp, $env:TEMP) | Select-Object -Unique | Where-Object { $_ -and (Test-Path -LiteralPath $_) }
                    foreach ($sDir in $searchDirs) {
                        $cand = Get-ChildItem -LiteralPath $sDir -Filter "*.log" -File -ErrorAction SilentlyContinue |
                            Where-Object { $_.LastWriteTime -ge $startTime.AddSeconds(-2) -and $_.Name -notlike "SP2013_Install_*" -and $_.Name -notlike "Verify*" -and $_.Name -notlike "sp_7zp_*" } |
                            Sort-Object LastWriteTime -Descending | Select-Object -First 1
                        if ($cand) {
                            $activeLogFile = $cand.FullName
                            $logOffset = 0L
                            $streamMsg = Get-SPUiString -Key "LogInstallerStreamFmt" -DefaultValue "Streaming installer log: {0}" -ArgsList @($cand.Name)
                            Write-InstallLog "[$StepNum] $streamMsg" "Info"
                            break
                        }
                    }
                }
            }

            # Read new lines from active installer log
            if ($activeLogFile -and (Test-Path -LiteralPath $activeLogFile)) {
                try {
                    $fs = [System.IO.File]::Open($activeLogFile, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, ([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete))
                    try {
                        if ($fs.Length -lt $logOffset) { $logOffset = 0L }
                        if ($fs.Length -gt $logOffset) {
                            if ($logOffset -eq 0L -and $fs.Length -gt 16384L) {
                                $logOffset = $fs.Length - 16384L
                            }
                            $null = $fs.Seek($logOffset, [System.IO.SeekOrigin]::Begin)
                            $sr = New-Object System.IO.StreamReader($fs, $true)
                            $interestingLines = New-Object 'System.Collections.Generic.List[string]'
                            while (-not $sr.EndOfStream) {
                                $ln = $sr.ReadLine()
                                if ([string]::IsNullOrWhiteSpace($ln)) { continue }
                                $cleanLn = ($ln -replace "`0", "").Trim()
                                if ($cleanLn.Length -lt 5) { continue }
                                if ($cleanLn -match '\b(\d{1,2}|100)\s*%') {
                                    $parsedP = [int]$matches[1]
                                    if ($parsedP -gt $maxSeenInnerPct -and $parsedP -le 98) {
                                        $maxSeenInnerPct = [double]$parsedP
                                    }
                                }
                                if ($cleanLn -match '(?i)(Action start|Instalowanie|Installing|Configuring|Launching process|Process exit code|Catalyst|Executing op:\s*(FileCopy|RegOpenKey|ServiceInstall|CustomActionSchedule|AssemblyCopy)|Applying|Setting property|Progress|Success|Error|Warning|Failed|RollBack|Reboot|Slp:\s*Running Action)') {
                                    if ($cleanLn -notmatch '^(Property\([A-Z]\):|MSI \([s|c]\)\s*\([0-9A-F:]+\):\s*(Note:\s*1:\s*22|Doing action:|Action ended))') {
                                        $interestingLines.Add($cleanLn)
                                        $logEventCounter++
                                    }
                                }
                            }
                            $logOffset = $fs.Position
                            if ($interestingLines.Count -gt 0 -and ($now - $lastLogEmit).TotalMilliseconds -ge 650) {
                                $pick = $interestingLines[$interestingLines.Count - 1]
                                if ($pick.Length -gt 140) { $pick = $pick.Substring(0, 140) + "..." }
                                if ($pick -ne $lastReportedLine) {
                                    $lastReportedLine = $pick
                                    $lastLogEmit = $now
                                    Write-InstallLog "  -> $pick" "Info"
                                    if ($script:GUIController) {
                                        $elSec = [math]::Max(1.0, ($now - $startTime).TotalSeconds)
                                        $evEst = 94.0 * (1.0 - [math]::Exp(-([double]$logEventCounter / $expectedScaleEvents)))
                                        $tmEst = 88.0 * (1.0 - [math]::Exp(-($elSec / $expectedScaleSeconds)))
                                        $innerPct = [math]::Max($maxSeenInnerPct, [math]::Max($evEst, ($tmEst * 0.75)))
                                        $maxSeenInnerPct = [math]::Min(96.0, $innerPct)
                                        $mappedWorkPct = $instWorkBasePct + (($ProgressMaxPct - $instWorkBasePct) * ($maxSeenInnerPct / 100.0))
                                        $minsL = [int][math]::Floor($elSec / 60)
                                        $secsL = [int]($elSec % 60)
                                        $tTag = if ($minsL -gt 0) { "${minsL}m ${secsL}s" } else { "${secsL}s" }
                                        $script:GUIController.SetSubProgress($mappedWorkPct, "$Name ($tTag)", $pick)
                                    }
                                }
                            }
                        }
                    } finally {
                        $fs.Dispose()
                    }
                } catch { $null = $_ }
            }

            # Guard against CLR 2.0 stsadm.exe CorExitProcess loader-lock hang on Windows Build >= 26100 during SP2010 MSI/MSP custom actions
            if ($enableStsadmExitGuard -and (($now - $lastStsadmCheck).TotalSeconds -ge 4)) {
                $lastStsadmCheck = $now
                try {
                    $liveStsadmPids = @{}
                    foreach ($stProc in @(Get-Process -Name "stsadm" -ErrorAction SilentlyContinue)) {
                        $stPid = [int]$stProc.Id
                        $liveStsadmPids[$stPid] = $true
                        $thCount = try { $stProc.Threads.Count } catch { 99 }
                        $thWait = if ($thCount -eq 1) {
                            try { $stProc.Threads[0].ThreadState -eq [System.Diagnostics.ThreadState]::Wait } catch { $false }
                        } else { $false }
                        if ($thCount -eq 1 -and $thWait) {
                            $cpuTicks = try { [long]$stProc.TotalProcessorTime.Ticks } catch { -1L }
                            if (-not $stsadmSingleThreadWatch.ContainsKey($stPid)) {
                                $stsadmSingleThreadWatch[$stPid] = @{ Since = $now; CpuTicks = $cpuTicks }
                            } else {
                                $prevWatch = $stsadmSingleThreadWatch[$stPid]
                                if ($cpuTicks -ne $prevWatch.CpuTicks) {
                                    $stsadmSingleThreadWatch[$stPid] = @{ Since = $now; CpuTicks = $cpuTicks }
                                } elseif (($now - $prevWatch.Since).TotalSeconds -ge 6) {
                                    if (-not ("SPStsadmExitHelper" -as [type])) {
                                        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class SPStsadmExitHelper {
    [DllImport("kernel32.dll")] static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, int dwProcessId);
    [DllImport("kernel32.dll")] static extern bool TerminateProcess(IntPtr hProcess, uint uExitCode);
    [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr hObject);
    public static bool CompleteZero(int pid) {
        IntPtr h = OpenProcess(0x0001, false, pid);
        if (h == IntPtr.Zero) return false;
        bool ok = TerminateProcess(h, 0);
        CloseHandle(h);
        return ok;
    }
}
"@ -ErrorAction SilentlyContinue
                                    }
                                    if ([SPStsadmExitHelper]::CompleteZero($stPid)) {
                                        Write-InstallLog "[$StepNum] Unblocked stsadm.exe (PID: $stPid) deadlocked in CLR 2.0 CorExitProcess teardown on Windows Build $initOsBuild." "Info"
                                    }
                                    $stsadmSingleThreadWatch.Remove($stPid)
                                }
                            }
                        } else {
                            $stsadmSingleThreadWatch.Remove($stPid)
                        }
                    }
                    foreach ($trackedPid in @($stsadmSingleThreadWatch.Keys)) {
                        if (-not $liveStsadmPids.ContainsKey([int]$trackedPid)) {
                            $stsadmSingleThreadWatch.Remove($trackedPid)
                        }
                    }
                } catch { $null = $_ }
            }

            # Heartbeat every 4 seconds when installer log is quiet (e.g. long SQL / MSI / MSP operations)
            if (($now - $lastLogEmit).TotalSeconds -ge 4) {
                $elapsedSec = [int]($now - $startTime).TotalSeconds
                $mins = [math]::Floor($elapsedSec / 60)
                $secs = $elapsedSec % 60
                if (($elapsedSec % 12) -lt 4) {
                    $hbLog = Get-SPUiString -Key "LogInstallerHeartbeatFmt" -DefaultValue "Installing '{0}' (elapsed: {1}m {2}s, PID: {3})..." -ArgsList @($Name, $mins, $secs, $Proc.Id)
                    Write-InstallLog "[$StepNum] $hbLog" "Info"
                }
                if ($script:GUIController) {
                    $tmEst = 92.0 * (1.0 - [math]::Exp(-([double]$elapsedSec / $expectedScaleSeconds)))
                    if ($tmEst -gt $maxSeenInnerPct) {
                        $maxSeenInnerPct = [math]::Min(96.0, $tmEst)
                    } else {
                        $maxSeenInnerPct = [math]::Min(96.0, $maxSeenInnerPct + 0.3)
                    }
                    $mappedHbPct = $instWorkBasePct + (($ProgressMaxPct - $instWorkBasePct) * ($maxSeenInnerPct / 100.0))
                    $hbUi = Get-SPUiString -Key "SubStatusInstallingElapsedFmt" -DefaultValue "Installing: {0} ({1}m {2}s)..." -ArgsList @($Name, $mins, $secs)
                    $script:GUIController.SetSubProgress($mappedHbPct, $hbUi)
                }
                $lastLogEmit = $now
            }

            Wait-SPGuiResponsive -Milliseconds 250
        }
        $ExitCode = $Proc.ExitCode

        if ($ExitCode -in @(3010, 17022)) {
            Set-PendingRebootMarker -Reason "$Name (ExitCode $ExitCode)"
            Write-InstallLog "Server restart required (Exit code: $ExitCode)." "Warning"
            if ($script:GUIController) { $script:GUIController.SetSubProgress($ProgressMaxPct, "$Name (Reboot required)") }
        }
        elseif ($ExitCode -in @(1638, 2359302, 1642, 17025, 17028, 17029)) {
            Write-InstallLog "Component '$Name' is already installed (Code $ExitCode). Skipping." "Info"
            if ($script:GUIController) { $script:GUIController.SetSubProgress($ProgressMaxPct, "$Name [OK]") }
        }
        elseif ($ExitCode -ne 0) {
            if ($ExitCode -eq -2067919934) {
                Write-InstallLog "Exit code -2067919934: SQL Server RebootRequiredCheck rule triggered." "Warning"
            }
            if ($Optional) {
                Write-InstallLog "Installer returned exit code: $ExitCode (Optional step - continuing)." "Warning"
            }
            else {
                Write-InstallLog "Installer '$Name' failed with exit code: $ExitCode" "Error"
                throw "Installer '$Name' failed with exit code: $ExitCode"
            }
        }
        else {
            $succMsg = Get-SPUiString -Key "LogInstallerSuccessFmt" -DefaultValue "Installation of '{0}' completed successfully." -ArgsList @($Name)
            Write-InstallLog $succMsg "Success"
            if ($script:GUIController) { $script:GUIController.SetSubProgress($ProgressMaxPct, "$Name [OK]") }
        }
        foreach ($stClean in $stagedPathsToClean) {
            Remove-SPStagedNetworkFile -StagedPath $stClean
        }
    }
    catch {
        if ($Optional) {
            Write-InstallLog "Installation error for ${Name}: $($_.Exception.Message) (Optional step)." "Warning"
        }
        else {
            throw
        }
    }
    Write-LogStep $StepNum $Name "END"
}

function Resolve-InstallPath {
    param([string]$RelativePath, [string]$AltRelativePath = "")
    if ([string]::IsNullOrWhiteSpace($RelativePath)) { return "" }
    $cacheKey = "$SpFolderName|$SpDlSubfolder|$RelativePath|$AltRelativePath"
    if ($script:ResolvedInstallPathCache.ContainsKey($cacheKey)) {
        $cachedVal = $script:ResolvedInstallPathCache[$cacheKey]
        if (Test-Path -LiteralPath $cachedVal -ErrorAction SilentlyContinue) {
            return $cachedVal
        }
        $null = $script:ResolvedInstallPathCache.Remove($cacheKey)
    }

    $cands = @()
    $leaf = Split-Path -Leaf $RelativePath
    if ($script:LocalWorkRoot -and $script:LocalWorkRoot -ne $ScriptDir) {
        if ($RelativePath) { $cands += Join-Path $script:LocalWorkRoot $RelativePath }
        if ($AltRelativePath) { $cands += Join-Path $script:LocalWorkRoot $AltRelativePath }
        $cands += Join-Path $script:LocalWorkRoot "InstallersUnpacked\$leaf"
        $cands += Join-Path $script:LocalWorkRoot "$SpFolderName\en-US\$leaf"
        $cands += Join-Path $script:LocalWorkRoot "$SpFolderName\$leaf"
        $cands += Join-Path $script:LocalWorkRoot "DL\$leaf"
    }
    if ($RelativePath) { $cands += Join-Path $ScriptDir $RelativePath }
    if ($AltRelativePath) { $cands += Join-Path $ScriptDir $AltRelativePath }
    if ($script:NetworkSourceRoot -and $script:NetworkSourceRoot -ne $ScriptDir) {
        if ($RelativePath) { $cands += Join-Path $script:NetworkSourceRoot $RelativePath }
        if ($AltRelativePath) { $cands += Join-Path $script:NetworkSourceRoot $AltRelativePath }
    }
    if ($RelativePath -notmatch '^(?i)(SharePoint|InstallersUnpacked)') {
        $cands += Join-Path $ScriptDir "InstallersUnpacked\$leaf"
        foreach ($dlRoot in @($script:LocalDlDir, $DlDir, (Join-Path $ScriptDir "DL")) | Where-Object { $_ } | Select-Object -Unique) {
            $cands += Join-Path $dlRoot "prerequisities-2013\$leaf"
            $cands += Join-Path $dlRoot "prerequisities-2010\$leaf"
            $cands += Join-Path $dlRoot "prerequisities-2016\$leaf"
            $cands += Join-Path $dlRoot "prerequisities-2019\$leaf"
            $cands += Join-Path $dlRoot "prerequisities-SE\$leaf"
            $cands += Join-Path $dlRoot "$SpDlSubfolder\en_US\$leaf"
            $cands += Join-Path $dlRoot "$SpDlSubfolder\pl_PL\$leaf"
            $cands += Join-Path $dlRoot "$SpDlSubfolder\updates\$leaf"
            $cands += Join-Path $dlRoot "sharePointFundation-2013\en_US\$leaf"
            $cands += Join-Path $dlRoot "sharePointFundation-2013\pl_PL\$leaf"
            $cands += Join-Path $dlRoot "sharePointFundation-2013\updates\$leaf"
            $cands += Join-Path $dlRoot "sharePointServer-2013\updates\$leaf"
            $cands += Join-Path $dlRoot "sharePointFundation-2010\en_US\$leaf"
            $cands += Join-Path $dlRoot "sharePointFundation-2010\updates\$leaf"
            $cands += Join-Path $dlRoot "sharePointServer-2010\en_US\$leaf"
            $cands += Join-Path $dlRoot "sharePointServer-2010\updates\$leaf"
            $cands += Join-Path $dlRoot "sql\$leaf"
            $cands += Join-Path $dlRoot "sql\updates\$leaf"
            $cands += Join-Path $dlRoot "tools\$leaf"
            $cands += Join-Path $dlRoot "windows-2012r2\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-2016\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-2019\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-2022\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-2025\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-7sp1\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-81\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-10\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-11\updates\$leaf"
            $cands += Join-Path $dlRoot "windows-client\updates\$leaf"
            $cands += Join-Path $dlRoot $leaf
        }
    }
    foreach ($c in $cands) {
        if (Test-Path -LiteralPath $c -ErrorAction SilentlyContinue) {
            $script:ResolvedInstallPathCache[$cacheKey] = $c
            return $c
        }
    }
    if ($RelativePath -match '^(?i)DL[\\/]' -and $script:NetworkSourceRoot) {
        return (Join-Path $script:NetworkSourceRoot $RelativePath)
    }
    return (Join-Path $ScriptDir $RelativePath)
}

function Get-DlFile {
    param([string]$FileName, [string]$SubDir = "")
    $candPaths = @()
    $subDirUnderscore = if ($SubDir) { $SubDir -replace '-', '_' } else { "" }
    if ($script:LocalDlDir -and $script:LocalDlDir -ne $DlDir) {
        if ($SubDir) {
            $candPaths += Join-Path (Join-Path $script:LocalDlDir $SubDir) $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "$SpDlSubfolder\$subDirUnderscore") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "$SpDlSubfolder\$SubDir") $FileName
        }
        if ($FileName) {
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "prerequisities-2013") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "prerequisities-2010") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "prerequisities-2016") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "prerequisities-2019") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "prerequisities-SE") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "$SpDlSubfolder\en_US") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "$SpDlSubfolder\pl_PL") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "$SpDlSubfolder\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "sql") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "sql\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "tools") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-2012r2\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-2016\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-2019\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-2022\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-2025\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-7sp1\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-81\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-10\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-11\updates") $FileName
            $candPaths += Join-Path (Join-Path $script:LocalDlDir "windows-client\updates") $FileName
            $candPaths += Join-Path $script:LocalDlDir $FileName
        }
    }
    if ($SubDir) {
        $candPaths += Join-Path (Join-Path $DlDir $SubDir) $FileName
        $candPaths += Join-Path (Join-Path $DlDir "$SpDlSubfolder\$subDirUnderscore") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "$SpDlSubfolder\$SubDir") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2013\$subDirUnderscore") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointServer-2013\$subDirUnderscore") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2010\$subDirUnderscore") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointServer-2010\$subDirUnderscore") $FileName
    }
    if ($FileName) {
        $candPaths += Join-Path (Join-Path $DlDir "prerequisities-2013") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "prerequisities-2010") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "prerequisities-2016") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "prerequisities-2019") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "prerequisities-SE") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "$SpDlSubfolder\en_US") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "$SpDlSubfolder\pl_PL") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "$SpDlSubfolder\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2013\en_US") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2013\pl_PL") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2013\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointServer-2013\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointFundation-2010\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sharePointServer-2010\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sql") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "sql\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "tools") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-2012r2\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-2016\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-2019\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-2022\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-2025\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-7sp1\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-81\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-10\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-11\updates") $FileName
        $candPaths += Join-Path (Join-Path $DlDir "windows-client\updates") $FileName
        $candPaths += Join-Path $DlDir $FileName
    }
    foreach ($cp in $candPaths) {
        if (Test-Path -LiteralPath $cp -ErrorAction SilentlyContinue) { return $cp }
    }
    if ($SubDir) {
        return (Join-Path (Join-Path $DlDir $SubDir) $FileName)
    }
    return (Join-Path $DlDir $FileName)
}

function Expand-Archive7z {
    param(
        [string]$Archive,
        [string]$DestDir,
        [string]$ExtractMode = "x",
        [string]$SpecificFile = "",
        [switch]$Recursive
    )
    $ArchiveName = if ($Archive) { Split-Path -Path $Archive -Leaf } else { "" }
    if ([string]::IsNullOrWhiteSpace($Archive) -or -not (Test-Path -Path $Archive)) { throw "Source archive file not found: $ArchiveName" }
    if (-not [string]::IsNullOrWhiteSpace($DestDir) -and -not (Test-Path -Path $DestDir)) { $null = New-Item -ItemType Directory -Path $DestDir -Force }

    Write-InstallLog "Extracting archive: $ArchiveName..." "Info"

    if ($Archive -match '\.zip$') {
        try {
            if ($ExtractMode -eq "x" -and [string]::IsNullOrWhiteSpace($SpecificFile) -and (Get-Command Expand-Archive -ErrorAction SilentlyContinue)) {
                Expand-Archive -LiteralPath $Archive -DestinationPath $DestDir -Force -ErrorAction Stop
            } else {
                Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
                $zipObj = [System.IO.Compression.ZipFile]::OpenRead($Archive)
                try {
                    $normSpec = if ($SpecificFile) { $SpecificFile.Replace('\', '/') } else { "" }
                    $specLeaf = if ($SpecificFile) { Split-Path -Leaf $SpecificFile } else { "" }
                    $totalZipEntries = [math]::Max(1, $zipObj.Entries.Count)
                    $curZipIdx = 0
                    $swZipProg = [System.Diagnostics.Stopwatch]::StartNew()
                    foreach ($entry in $zipObj.Entries) {
                        $curZipIdx++
                        if ([string]::IsNullOrWhiteSpace($entry.Name)) { continue }
                        $entryFullNorm = $entry.FullName.Replace('\', '/')
                        if ($normSpec) {
                            if ($entryFullNorm -notlike "*$normSpec" -and $entry.Name -ne $specLeaf) { continue }
                        }
                        $outPath = if ($ExtractMode -eq "e") {
                            Join-Path $DestDir $entry.Name
                        } else {
                            Join-Path $DestDir $entry.FullName
                        }
                        $outFolder = Split-Path -Parent $outPath
                        if (-not (Test-Path -LiteralPath $outFolder)) {
                            New-Item -ItemType Directory -Path $outFolder -Force | Out-Null
                        }
                        [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $outPath, $true)
                        if ($script:GUIController -and $swZipProg.ElapsedMilliseconds -ge 200) {
                            $swZipProg.Restart()
                            $zipPct = [math]::Min(99.0, (($curZipIdx * 100.0) / $totalZipEntries))
                            $script:GUIController.SetSubProgress($zipPct, "Extracting $ArchiveName ($curZipIdx/$totalZipEntries): $($entry.Name)...")
                        }
                    }
                } finally {
                    $zipObj.Dispose()
                }
            }
            if ($script:GUIController) { $script:GUIController.SetSubProgress(100.0, "Extracted: $ArchiveName") }
            Write-InstallLog "Extracted successfully (PowerShell): $ArchiveName" "Success"
            return
        } catch {
            Write-InstallLog "Warning during native ZIP extraction ($ArchiveName): $($_.Exception.Message)" "Warning"
        }
    }

    # 7-Zip flags:
    #   -aoa: overwrite all existing files without prompt
    #   -bso0: mute standard output
    #   -bsp0: mute progress stream (CLI fallback; GUI uses Run7zWithProgress with -bsp1)
    #   -bd: disable percentage indicator
    $extra7zArgs = ""
    if ($Recursive) { $extra7zArgs += " -r" }
    if ($SpecificFile -ne "") { $extra7zArgs += " `"$SpecificFile`"" }
    $argString = "$ExtractMode `"$Archive`" -o`"$DestDir`" -aoa -bso0 -bsp0 -bd$extra7zArgs"

    # Dynamic 7-Zip engine lookup
    $7zCandidates = @($script:SevenZip)
    if ($script:LocalUnpackedDir) { $7zCandidates += (Join-Path $script:LocalUnpackedDir "7zip\7z.exe") }
    $7zCandidates += (Join-Path $UnpackedDir "7zip\7z.exe")
    $actual7z = $7zCandidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

    if (-not $actual7z) {
        $7zInst = Get-DlFile "7z2603-x64.exe"
        if ($7zInst -and (Test-Path $7zInst)) {
            $isRoNet = $script:IsNetworkSource -and (-not (Test-SPDirectoryWritable -DirectoryPath $ScriptDir))
            $target7zDir = Join-Path ($(if ($isRoNet) { $script:LocalUnpackedDir } else { $UnpackedDir })) "7zip"
            if (-not (Test-Path $target7zDir)) { New-Item -ItemType Directory -Path $target7zDir -Force | Out-Null }
            $run7zInst = if (Test-IsNetworkPath $7zInst) { Copy-NetworkFileToLocalInstallDir -SourcePath $7zInst } else { $7zInst }
            $p7z = Start-Process -FilePath $run7zInst -ArgumentList "/S /D=`"$target7zDir`"" -WindowStyle Hidden -PassThru
            Wait-SPProcessResponsive -Process $p7z
            if ($p7z.ExitCode -eq 0 -and (Test-Path (Join-Path $target7zDir "7z.exe"))) {
                $actual7z = Join-Path $target7zDir "7z.exe"
                $script:SevenZip = $actual7z
            }
        }
    }

    if (-not $actual7z) { throw "7-Zip engine not found in InstallersUnpacked\7zip and 7z2603-x64.exe not found in DL!" }

    if ($script:GUIController -and $script:GUIController.PSObject.Methods['Run7zWithProgress']) {
        $exitCode7z = $script:GUIController.Run7zWithProgress($actual7z, $ExtractMode, $Archive, $DestDir, $extra7zArgs.Trim(), "Extracting $ArchiveName", 0.0, 99.0)
        if ($exitCode7z -eq 0) {
            $script:GUIController.SetSubProgress(100.0, "Extracted: $ArchiveName")
            Write-InstallLog "Extracted successfully: $ArchiveName" "Success"
            return
        } else {
            Write-InstallLog "Error extracting $ArchiveName (7-Zip exit code: $exitCode7z)" "Error"
            throw "Error extracting $ArchiveName (7-Zip exit code: $exitCode7z)"
        }
    }

    $proc = Start-Process -FilePath $actual7z -ArgumentList $argString -WindowStyle Hidden -PassThru
    Wait-SPProcessResponsive -Process $proc
    if ($proc.ExitCode -eq 0) {
        Write-InstallLog "Extracted successfully: $ArchiveName" "Success"
    }
    else {
        Write-InstallLog "Error extracting $ArchiveName (7-Zip exit code: $($proc.ExitCode))" "Error"
        throw "Error extracting $ArchiveName (7-Zip exit code: $($proc.ExitCode))"
    }
}

function Expand-NativeInstaller {
    param(
        [string]$SourceExe,
        [string]$DestDir,
        [string]$Arguments,
        [string]$StepName = ""
    )
    $ExeName = if ($SourceExe) { Split-Path -Path $SourceExe -Leaf } else { "" }
    if ($StepName) {
        Write-InstallLog "[$StepName] Native extraction: $ExeName..." "Info"
    }
    else {
        Write-InstallLog "Native extraction: $ExeName..." "Info"
    }
    if ([string]::IsNullOrWhiteSpace($SourceExe) -or -not (Test-Path -Path $SourceExe)) { throw "Executable file not found: $ExeName!" }

    # Clean destination directory before native extraction to ensure fresh files
    if (-not [string]::IsNullOrWhiteSpace($DestDir) -and (Test-Path -Path $DestDir)) { Remove-Item -Path $DestDir -Recurse -Force -ErrorAction SilentlyContinue }
    $null = New-Item -ItemType Directory -Path $DestDir -Force

    $env:SEE_MASK_NOZONECHECKS = "1"
    $effectiveExe = $SourceExe
    $stagedExe = $null
    if (Test-IsNetworkPath $SourceExe) {
        $effectiveExe = Copy-NetworkFileToLocalInstallDir -SourcePath $SourceExe -ProgressMinPct 0.0 -ProgressMaxPct 15.0
        if ($effectiveExe -and $effectiveExe -ne $SourceExe) { $stagedExe = $effectiveExe }
    }

    try {
        $proc = $null
        $lastNativeErr = $null
        for ($tryNative = 1; $tryNative -le 3; $tryNative++) {
            try {
                # Special handling for arguments using "./" (e.g. MSIPC)
                if ($Arguments -match "\`"\./\`"") {
                    $proc = Start-Process -FilePath $effectiveExe -ArgumentList $Arguments -WorkingDirectory $DestDir -WindowStyle Hidden -PassThru -ErrorAction Stop
                }
                else {
                    $proc = Start-Process -FilePath $effectiveExe -ArgumentList $Arguments -WindowStyle Hidden -PassThru -ErrorAction Stop
                }
                $lastNativeErr = $null
                break
            } catch {
                $lastNativeErr = $_
                if ($tryNative -lt 3) { Start-Sleep -Milliseconds (1500 * $tryNative) }
            }
        }
        if ($null -ne $lastNativeErr) { throw $lastNativeErr }
        if ($script:GUIController -and $script:GUIController.PSObject.Methods['WaitExtractWithProgress']) {
            $script:GUIController.WaitExtractWithProgress($proc, $DestDir, $effectiveExe, "Extracting $ExeName", 1.3, 15.0, 99.0)
        } else {
            Wait-SPProcessResponsive -Process $proc
        }

        if ($proc.ExitCode -eq 0) {
            if ($script:GUIController) { $script:GUIController.SetSubProgress(100.0, "Extracted: $ExeName") }
            Write-InstallLog "Native installer extracted successfully: $ExeName" "Success"
        }
        else {
            Write-InstallLog "Error extracting $ExeName (Installer exit code: $($proc.ExitCode))" "Error"
            throw "Error extracting $ExeName (Installer exit code: $($proc.ExitCode))"
        }
    } finally {
        if ($stagedExe) { Remove-SPStagedNetworkFile -StagedPath $stagedExe }
    }
}

function Start-DownloadWithProgress {
    param(
        [string]$Url,
        [string]$OutFile,
        $WebProxy
    )
    $request = [System.Net.WebRequest]::Create($Url)
    $request.Method = "GET"
    $request.Timeout = 120000
    $request.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"

    if ($null -ne $WebProxy) {
        $request.Proxy = $WebProxy
    }
    else {
        $request.Proxy = $null
    }

    $response = $null
    $responseStream = $null
    $targetStream = $null
    $fileName = Split-Path $OutFile -Leaf

    try {
        $response = $request.GetResponse()
        $totalLength = $response.ContentLength
        $responseStream = $response.GetResponseStream()
        $targetStream = [System.IO.File]::Create($OutFile)

        $buffer = New-Object byte[] 65536 # 64KB buffer
        $read = 0
        $downloaded = 0
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()

        do {
            $read = $responseStream.Read($buffer, 0, $buffer.Length)
            if ($read -gt 0) {
                $targetStream.Write($buffer, 0, $read)
                $downloaded += $read

                if ($stopwatch.ElapsedMilliseconds -ge 300) {
                    $stopwatch.Restart()
                    if ($totalLength -gt 0) {
                        $pct = [math]::Round(($downloaded / $totalLength) * 100, 1)
                        $dlMB = [math]::Round($downloaded / 1MB, 2)
                        $totMB = [math]::Round($totalLength / 1MB, 2)
                        if ($script:GUIController) {
                            $script:GUIController.SetSubProgress([int]$pct, "Downloading: $fileName ($pct% | $dlMB MB of $totMB MB)")
                            $script:GUIController.DoEvents()
                        }
                    }
                    else {
                        $dlMB = [math]::Round($downloaded / 1MB, 2)
                        if ($script:GUIController) {
                            $script:GUIController.SetSubProgressMarquee("Downloaded: $dlMB MB ($fileName)...")
                            $script:GUIController.DoEvents()
                        }
                    }
                }
            }
        } while ($read -gt 0)
    }
    finally {
        if ($targetStream) {
            try { $targetStream.Flush() } catch { $null = $_ }
            $targetStream.Close()
            $targetStream.Dispose()
        }
        if ($responseStream) { $responseStream.Close(); $responseStream.Dispose() }
        if ($response) { $response.Close() }
    }
}

function Get-AvailableDriveRoots {
    $allRoots = @()
    try {
        $allRoots += [System.IO.DriveInfo]::GetDrives() | Where-Object { $_.IsReady } | ForEach-Object { $_.RootDirectory.FullName }
    }
    catch { $null = $_ }
    try {
        $allRoots += Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Root
    }
    catch { $null = $_ }
    foreach ($letter in [char[]]([int][char]'D'..[int][char]'Z')) {
        $candidateRoot = "$($letter):\"
        if (Test-Path -Path $candidateRoot) {
            $allRoots += $candidateRoot
        }
    }
    return @($allRoots | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object -Unique)
}

function Get-SxSCabBuild {
    param(
        [string]$CabPath
    )

    if ([string]::IsNullOrWhiteSpace($CabPath) -or -not (Test-Path -Path $CabPath)) { return $null }

    # 1. From file name if it contains an explicit build number
    $leaf = Split-Path -Leaf $CabPath
    if ($leaf -match '(?:\.|\b|_|-)(9600|14393|17763|20348|26100)\b') {
        return [int]$matches[1]
    }
    if ($leaf -match '~amd64~~(?:\d+\.){2}(\d+)') {
        return [int]$matches[1]
    }

    # 2. Read update.mum inside CAB via expand.exe (built into Windows, fast, 100% native)
    if (Get-Command "expand.exe" -ErrorAction SilentlyContinue) {
        $tempMumDir = Join-Path ([System.IO.Path]::GetTempPath()) ("mum_" + [System.Guid]::NewGuid().ToString("N"))
        try {
            $null = New-Item -ItemType Directory -Path $tempMumDir -Force
            $null = Start-Process -FilePath "expand.exe" -ArgumentList "`"$CabPath`" -F:update.mum `"$tempMumDir`"" -Wait -WindowStyle Hidden -PassThru
            $mumFile = Join-Path $tempMumDir "update.mum"
            if (Test-Path -Path $mumFile) {
                $mumText = Get-Content -Path $mumFile -Raw -ErrorAction SilentlyContinue
                if ($mumText -match 'version="(?:\d+\.){2}(\d+)\.') {
                    return [int]$matches[1]
                }
            }
        }
        catch { $null = $_ }
        finally {
            Remove-Item -Path $tempMumDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    # 3. Direct read from update.mum via 7-Zip engine (if available)
    $full7z = Resolve-InstallPath "InstallersUnpacked\7zip\7z.exe"
    $full7zLegacy = Join-Path $ProjectRoot "DL\7zip\7z.exe"
    $sevenZipCmd = if ($full7z -and (Test-Path -Path $full7z)) { $full7z } elseif (Test-Path -Path $full7zLegacy) { $full7zLegacy } else { (Get-Command "7z.exe" -ErrorAction SilentlyContinue).Source }
    if ($sevenZipCmd) {
        try {
            $mumOut = & $sevenZipCmd e "$CabPath" "update.mum" -so 2>$null
            if ($mumOut) {
                $mumText = $mumOut -join "`n"
                if ($mumText -match 'version="(?:\d+\.){2}(\d+)\.') {
                    return [int]$matches[1]
                }
            }
            $list7z = & $sevenZipCmd l "$CabPath" 2>$null
            if ($list7z) {
                $lText = $list7z -join "`n"
                if ($lText -match '~amd64~~(?:\d+\.){2}(\d+)') {
                    return [int]$matches[1]
                }
                elseif ($lText -match '(?:\.|\b|_)(14393|9600|17763|20348|26100)(?:\.|\b|_)') {
                    return [int]$matches[1]
                }
            }
        }
        catch { $null = $_ }
    }

    # 4. Read package identity via DISM
    if (Get-Command "dism.exe" -ErrorAction SilentlyContinue) {
        try {
            $dismOut = & dism.exe /English /Get-PackageInfo /PackagePath:"$CabPath" 2>$null
            if ($dismOut) {
                $dText = $dismOut -join "`n"
                if ($dText -match '~amd64~~(?:\d+\.){2}(\d+)') {
                    return [int]$matches[1]
                }
                elseif ($dText -match '(?:\d+\.){2}(\d+)\.\d+') {
                    return [int]$matches[1]
                }
            }
        }
        catch { $null = $_ }
    }

# 5. Parent folder convention (e.g. DL\windows-2016 -> 14393, DL\windows-2012r2 -> 9600)
    $parent = Split-Path -Parent $CabPath
    if ($CabPath -match '(?i)windows-2016|WS2016|14393' -or $parent -match '(?i)WS2016|2016') { return 14393 }
    if ($CabPath -match '(?i)windows-2012r2|WS2012R2|9600' -or $parent -match '(?i)WS2012R2|2012R2') { return 9600 }
    if ($CabPath -match '(?i)windows-2019|WS2019|17763' -or $parent -match '(?i)WS2019|2019') { return 17763 }
    if ($CabPath -match '(?i)windows-2022|WS2022|20348' -or $parent -match '(?i)WS2022|2022') { return 20348 }
    if ($CabPath -match '(?i)windows-2025|WS2025|26100' -or $parent -match '(?i)WS2025|2025') { return 26100 }

    return $null
}

function Get-DriveOsBuild {
    param(
        [string]$Path
    )

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -Path $Path)) { return $null }

    # Determine whether the passed path is a drive root (e.g. E: or E:\) or a project subfolder
    $driveRoot = $null
    $targetDir = $Path
    if ($Path -match '^[A-Za-z]:\\?$') {
        $driveRoot = if ($Path.EndsWith('\')) { $Path } else { "$Path\" }
        $targetDir = $driveRoot
    }
    elseif ($Path -match '^([A-Za-z]:\\)') {
        $driveRoot = $matches[1]
        $targetDir = $Path
    }

    # 1. Check files directly in $targetDir (for project folders DL\sxs\... or sources\sxs)
    if (Test-Path -Path $targetDir) {
        $cabs = @(Get-ChildItem -Path $targetDir -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)netfx3.*\.cab$' })
        foreach ($c in $cabs) {
            $cBuild = Get-SxSCabBuild -CabPath $c.FullName
            if ($cBuild) { return $cBuild }
        }

        # B) Check unpacked components and folders
        $items = @(Get-ChildItem -Path $targetDir -Filter "*netfx3*" -Recurse -ErrorAction SilentlyContinue)
        foreach ($it in $items) {
            if ($it.Name -match '(?:\.|\b|_|-)(9600|14393|17763|19041|19044|19045|20348|22000|22621|22631|26100)(?:\.|\b|_|-)') { return [int]$matches[1] }
            if ($it.Name -match '(?i)(?:^|[\._~-])10\.0\.(\d{5})') { return [int]$matches[1] }
            if ($it.Name -match '(?i)(?:^|[\._~-])6\.3') { return 9600 }
            if ($it.Extension -in @(".dll", ".exe")) {
                try {
                    $vi = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($it.FullName)
                    if ($vi -and $vi.FileBuildPart -in @(9600, 14393, 17763, 19041, 19044, 19045, 20348, 22000, 22621, 22631, 26100)) {
                        return [int]$vi.FileBuildPart
                    }
                }
                catch { $null = $_ }
            }
        }
    }

    # 2. Check installation media (driveRoot or targetDir if no driveRoot)
    $checkRoots = @()
    if ($driveRoot) { $checkRoots += $driveRoot }
    if ($targetDir -ne $driveRoot) { $checkRoots += $targetDir }

    foreach ($r in $checkRoots) {
        # A) Verify Volume Label - often contains 2016 / 14393 / 2012 / 9600
        try {
            $dInfo = New-Object System.IO.DriveInfo($r)
            if ($dInfo -and $dInfo.VolumeLabel) {
                if ($dInfo.VolumeLabel -match '(?i)(?:^|[^\d])(14393|2016)(?:[^\d]|$)') { return 14393 }
                if ($dInfo.VolumeLabel -match '(?i)(?:^|[^\d])(9600|2012)(?:[^\d]|$)') { return 9600 }
                if ($dInfo.VolumeLabel -match '(?i)(?:^|[^\d])(17763|2019)(?:[^\d]|$)') { return 17763 }
                if ($dInfo.VolumeLabel -match '(?i)(?:^|[^\d])(20348|2022)(?:[^\d]|$)') { return 20348 }
                if ($dInfo.VolumeLabel -match '(?i)(?:^|[^\d])(26100|2025)(?:[^\d]|$)') { return 26100 }
            }
        }
        catch { $null = $_ }

        # B) Check FileVersion / ProductVersion of key binaries
        $binaryCandidates = @(
            (Join-Path $r "setup.exe"),
            (Join-Path $r "sources\setup.exe"),
            (Join-Path $r "sources\spwizimg.dll"),
            (Join-Path $r "sources\autorun.dll"),
            (Join-Path $r "bootmgr"),
            (Join-Path $r "boot\boot.sdi")
        )
        foreach ($bin in $binaryCandidates) {
            if (Test-Path -Path $bin) {
                try {
                    $vi = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($bin)
                    if ($vi) {
                        if ($vi.FileBuildPart -in @(9600, 14393, 17763, 20348, 26100)) {
                            return [int]$vi.FileBuildPart
                        }
                        if ($vi.ProductBuildPart -in @(9600, 14393, 17763, 20348, 26100)) {
                            return [int]$vi.ProductBuildPart
                        }
                        $verStr = "$($vi.FileVersion) $($vi.ProductVersion)"
                        if ($verStr -match '(?:\.|\b)(9600|14393|17763|20348|26100)\b') {
                            return [int]$matches[1]
                        }
                    }
                }
                catch { $null = $_ }
            }
        }

        # C) Check sources\cversion.ini
        $cver = Join-Path $r "sources\cversion.ini"
        if (Test-Path -Path $cver) {
            try {
                $cText = Get-Content -Path $cver -Raw -ErrorAction SilentlyContinue
                if ($cText -match '(?i)(?:MinNum|Build)\s*=\s*(9600|14393|17763|20348|26100)') {
                    return [int]$matches[1]
                }
            }
            catch { $null = $_ }
        }

        # D) Check sources\idwbinfo.txt
        $idwb = Join-Path $r "sources\idwbinfo.txt"
        if (Test-Path -Path $idwb) {
            try {
                $idText = Get-Content -Path $idwb -Raw -ErrorAction SilentlyContinue
                if ($idText -match '(?i)(?:^|\.)(9600|14393|17763|20348|26100)(?:\.|$|\r|\n)') {
                    return [int]$matches[1]
                }
            }
            catch { $null = $_ }
        }

        # E) Check Get-WindowsImage from sources\install.wim / install.esd
        $wimPath = Join-Path $r "sources\install.wim"
        if (-not (Test-Path -Path $wimPath)) { $wimPath = Join-Path $r "sources\install.esd" }
        if (Test-Path -Path $wimPath) {
            try {
                if (Get-Command Get-WindowsImage -ErrorAction SilentlyContinue) {
                    $img = Get-WindowsImage -ImagePath $wimPath -ErrorAction SilentlyContinue | Select-Object -First 1
                    if ($img -and $img.Version -and ($img.Version -match '^\d+\.\d+\.(\d+)')) {
                        $wBuild = [int]$matches[1]
                        if ($wBuild -in @(9600, 14393, 17763, 20348, 26100)) { return $wBuild }
                    }
                }
            }
            catch { $null = $_ }
        }

        # F) Check contents of sources\sxs directory
        $sDir = Join-Path $r "sources\sxs"
        if (Test-Path -Path $sDir) {
            $cabs = @(Get-ChildItem -Path $sDir -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)netfx3.*\.cab$' })
            foreach ($c in $cabs) {
                $cBuild = Get-SxSCabBuild -CabPath $c.FullName
                if ($cBuild) { return $cBuild }
            }
            $sItems = @(Get-ChildItem -Path $sDir -Filter "*netfx3*" -Recurse -ErrorAction SilentlyContinue)
            foreach ($it in $sItems) {
                if ($it.Name -match '(?:\.|\b|_|-)(9600|14393|17763|20348|26100)(?:\.|\b|_|-)') { return [int]$matches[1] }
                if ($it.Name -match '(?i)(?:^|[\._~-])6\.3') { return 9600 }
                if ($it.Name -match '(?i)(?:^|[\._~-])10\.0') { return 14393 }
            }
        }
    }

    return $null
}

function Get-SxSSubfolderNameFromPath {
    param(
        [string]$SourcePath,
        [int]$DefaultOsBuild = 9600
    )
    $shortBld = switch ($DefaultOsBuild) {
        9600  { "9600.17415" }
        14393 { "14393.0" }
        17763 { "17763.1" }
        20348 { "20348.1" }
        26100 { "26100.1" }
        default { "$DefaultOsBuild.0" }
    }
    $langs = @()
    $isCab = $false

    if ($SourcePath -and (Test-Path -LiteralPath $SourcePath -ErrorAction SilentlyContinue)) {
        $item = Get-Item -LiteralPath $SourcePath -ErrorAction SilentlyContinue
        if ($item -and -not $item.PSIsContainer -and $item.Name -match '\.cab$') {
            $isCab = $true
            try {
                $fsCab = [System.IO.File]::Open($item.FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                $rLen = [int][Math]::Min([int64]65536, $fsCab.Length)
                $bCab = New-Object byte[] $rLen
                $null = $fsCab.Read($bCab, 0, $rLen)
                $fsCab.Dispose()
                $txtCab = [System.Text.Encoding]::GetEncoding("iso-8859-1").GetString($bCab)
                $mCab = [regex]::Matches($txtCab, '(?<![0-9\.])(?:10\.0|6\.3)\.((?:9600|14393|17763|20348|26100)\.\d+)(?![0-9\.])')
                if ($mCab.Count -gt 0) { $shortBld = $mCab[0].Groups[1].Value }
            } catch { $null = $_ }
        } else {
            $dirs = @(Get-ChildItem -LiteralPath $SourcePath -Directory -ErrorAction SilentlyContinue)
            $blds = @()
            foreach ($dn in $dirs.Name) {
                if ($dn -match '_(?:\d+\.\d+\.)((?:9600|14393|17763|20348|26100)\.\d+)_') {
                    $blds += $matches[1]
                }
                if ($dn -match '\.resources_.*_([a-zA-Z]{2}-[a-zA-Z]{2})_[0-9a-f]{16}$') {
                    $parts = $matches[1].Split('-')
                    $langs += "$($parts[0].ToLower())-$($parts[1].ToUpper())"
                }
            }
            $uBlds = @($blds | Select-Object -Unique | Sort-Object -Descending)
            if ($uBlds.Count -gt 0) {
                # Standard WS2012R2 Update 3 ISO has 9600.16384 in WinSxS dir names; check setup.exe/idwbinfo on parent drive if available
                $shortBld = if ($uBlds[0] -eq "9600.16384") { "9600.17415" } else { $uBlds[0] }
            }
            $langs = @($langs | Select-Object -Unique | Sort-Object)
        }
    }

    $langStr = if ($isCab -or $langs.Count -eq 0) { "neutral" } else { $langs -join "+" }
    $safeLang = $langStr -replace '[^a-zA-Z0-9\._\+\-]', '_'
    $safeBld  = $shortBld -replace '[^a-zA-Z0-9\._\+\-]', '_'
    return "sxs-${safeLang}\${safeBld}"
}

function Test-IsMatchingSxSDirectory {
    param(
        [string]$DirPath,
        [int]$ExpectedBuild,
        [string]$ExpectedHash = $null
    )

    if (-not (Test-Path -Path $DirPath)) {
        return @{ IsValid = $false; Reason = "NotFound" }
    }

    # Check $DirPath, its sxs-<Lang> subdirectories, and sxs-<Lang>\<Build> subdirectories
    $dirsToScan = @($DirPath)
    $subFolders = @(Get-ChildItem -LiteralPath $DirPath -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notmatch '^(?i)(amd64_|x86_|wow64_|msil_|updates$)' } |
        Sort-Object Name -Descending)
    foreach ($sf in $subFolders) {
        $dirsToScan = @($sf.FullName) + $dirsToScan
        $nestedFolders = @(Get-ChildItem -LiteralPath $sf.FullName -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -notmatch '^(?i)(amd64_|x86_|wow64_|msil_)' } |
            Sort-Object Name -Descending)
        foreach ($nf in $nestedFolders) {
            $dirsToScan = @($nf.FullName) + $dirsToScan
        }
    }

    foreach ($scanDir in ($dirsToScan | Select-Object -Unique)) {
        # 1. Check CAB files in directory
        $cabs = @(Get-ChildItem -Path $scanDir -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)netfx3.*\.cab$' })
        if ($cabs.Count -gt 0) {
            foreach ($c in $cabs) {
                $check = Test-IsMatchingSxSCab -CabPath $c.FullName -ExpectedBuild $ExpectedBuild -ExpectedHash $ExpectedHash
                if ($check.IsMatch) {
                    return @{ IsValid = $true; Cab = $c; EffectiveDir = $scanDir; Reason = "ValidCab"; IsUpdated = $check.IsUpdated; Hash = $check.Hash }
                }
            }
        }

        # 2. Check unpacked SxS files / subfolders
        $winSxsDirs = @(Get-ChildItem -Path $scanDir -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(?i)(amd64_|x86_|wow64_|msil_)' })
        if ($winSxsDirs.Count -ge 100) {
            $detectedBuild = Get-DriveOsBuild -Path $scanDir
            if ($detectedBuild -and ($detectedBuild -eq $ExpectedBuild)) {
                return @{ IsValid = $true; EffectiveDir = $scanDir; Reason = "ValidUnpacked"; DetectedBuild = $detectedBuild }
            }
            if ($ExpectedBuild -eq 9600 -and ($winSxsDirs | Where-Object { $_.Name -match '9600|6\.3' })) {
                return @{ IsValid = $true; EffectiveDir = $scanDir; Reason = "ValidUnpacked"; DetectedBuild = 9600 }
            }
            if ($ExpectedBuild -eq 14393 -and ($winSxsDirs | Where-Object { $_.Name -match '14393|10\.0' })) {
                return @{ IsValid = $true; EffectiveDir = $scanDir; Reason = "ValidUnpacked"; DetectedBuild = 14393 }
            }
            if ($ExpectedBuild -eq 20348 -and ($winSxsDirs | Where-Object { $_.Name -match '20348' })) {
                return @{ IsValid = $true; EffectiveDir = $scanDir; Reason = "ValidUnpacked"; DetectedBuild = 20348 }
            }
            if ($ExpectedBuild -eq 26100 -and ($winSxsDirs | Where-Object { $_.Name -match '26100' })) {
                return @{ IsValid = $true; EffectiveDir = $scanDir; Reason = "ValidUnpacked"; DetectedBuild = 26100 }
            }
        }
    }

    return @{ IsValid = $false; Reason = "Empty" }
}

function Test-IsMatchingSxSCab {
    param(
        [string]$CabPath,
        [int]$ExpectedBuild,
        [string]$ExpectedHash,
        [string]$DriveRoot,
        [int]$KnownBuild = $null
    )

    if (-not (Test-Path -Path $CabPath)) {
        return @{ IsMatch = $false; Reason = "FileNotFound" }
    }

    # 1. Check SHA256 checksum (reference RTM package)
    $actualHash = (Get-FileHash -Path $CabPath -Algorithm SHA256 -ErrorAction SilentlyContinue).Hash
    if (-not $actualHash -and (Get-Command Get-FileSha256 -ErrorAction SilentlyContinue)) {
        $actualHash = Get-FileSha256 -FilePath $CabPath
    }
    if ($ExpectedHash -and ($actualHash -eq $ExpectedHash)) {
        return @{ IsMatch = $true; Reason = "HashMatched"; Hash = $actualHash; IsUpdated = $false }
    }

    # For WS2019 (Build 17763), disable copying from ISO media (2019 is download-only)
    if ($DriveRoot -and ($ExpectedBuild -eq 17763)) {
        return @{ IsMatch = $false; Reason = "WS2019DownloadOnly"; Hash = $actualHash }
    }

    # 2. If build was already determined from source media (KnownBuild or DriveRoot)
    if ($KnownBuild -and ($KnownBuild -in @(9600, 14393, 17763, 20348, 26100))) {
        if ($ExpectedBuild -and ($KnownBuild -eq $ExpectedBuild)) {
            return @{ IsMatch = $true; Reason = "KnownBuildMatched"; DetectedBuild = $KnownBuild; Hash = $actualHash; IsUpdated = $true }
        }
        else {
            return @{ IsMatch = $false; Reason = "BuildMismatch"; DetectedBuild = $KnownBuild; Hash = $actualHash }
        }
    }

    if ($DriveRoot) {
        $driveBuild = Get-DriveOsBuild -Path $DriveRoot
        if ($driveBuild -and ($driveBuild -in @(9600, 14393, 17763, 20348, 26100))) {
            if ($ExpectedBuild -and ($driveBuild -eq $ExpectedBuild)) {
                return @{ IsMatch = $true; Reason = "DriveBuildMatched"; DetectedBuild = $driveBuild; Hash = $actualHash; IsUpdated = $true }
            }
            else {
                return @{ IsMatch = $false; Reason = "BuildMismatch"; DetectedBuild = $driveBuild; Hash = $actualHash }
            }
        }
    }

    # 3. Verify build version directly from inside CAB package
    $detectedBuild = Get-SxSCabBuild -CabPath $CabPath
    if ($detectedBuild) {
        if ($ExpectedBuild -and ($detectedBuild -eq $ExpectedBuild)) {
            return @{ IsMatch = $true; Reason = "BuildMatched"; DetectedBuild = $detectedBuild; Hash = $actualHash; IsUpdated = $true }
        }
        else {
            return @{ IsMatch = $false; Reason = "BuildMismatch"; DetectedBuild = $detectedBuild; Hash = $actualHash }
        }
    }

    # 4. Verify Microsoft digital signature (fallback, offline-tolerant)
    $isMsSigned = $false
    if (Get-Command Get-AuthenticodeSignature -ErrorAction SilentlyContinue) {
        $sig = Get-AuthenticodeSignature -FilePath $CabPath -ErrorAction SilentlyContinue
        $isMsSigned = ($sig -and ($sig.SignerCertificate -and $sig.SignerCertificate.Subject -match 'Microsoft'))
    }
    if ($isMsSigned) {
        $parentFolder = Split-Path -Parent $CabPath
        if ($ExpectedBuild -eq 9600 -and ($parentFolder -match '(?i)WS2012R2|2012R2|9600')) {
            return @{ IsMatch = $true; Reason = "SignedWS2012Matched"; Hash = $actualHash; IsUpdated = $true }
        }
        if ($ExpectedBuild -eq 14393 -and ($parentFolder -match '(?i)WS2016|2016|14393')) {
            return @{ IsMatch = $true; Reason = "SignedWS2016Matched"; Hash = $actualHash; IsUpdated = $true }
        }
        if ($ExpectedBuild -eq 20348 -and ($parentFolder -match '(?i)WS2022|2022|20348')) {
            return @{ IsMatch = $true; Reason = "SignedWS2022Matched"; Hash = $actualHash; IsUpdated = $true }
        }
        if ($ExpectedBuild -eq 26100 -and ($parentFolder -match '(?i)WS2025|2025|26100')) {
            return @{ IsMatch = $true; Reason = "SignedWS2025Matched"; Hash = $actualHash; IsUpdated = $true }
        }
    }

    return @{ IsMatch = $false; Reason = "BuildUnknown"; Hash = $actualHash }
}

function Sync-SingleSxSDrive {
    param(
        [string]$DriveRoot,
        [array]$SxSItems
    )

    $copiedCount = 0
    if (-not (Test-Path -Path $DriveRoot)) { return 0 }

    # Check sources\sxs path or whether the folder itself is already an sxs source directory
    $isoSxs = Join-Path $DriveRoot "sources\sxs"
    if (-not (Test-Path -Path $isoSxs)) {
        if ((Split-Path -Leaf $DriveRoot) -ieq "sxs") {
            $isoSxs = $DriveRoot
        }
        elseif (Test-Path -Path (Join-Path $DriveRoot "*netfx3*")) {
            $isoSxs = $DriveRoot
        }
    }

    # If media does not have sources\sxs directory, skip silently (e.g. system partition C:\)
    if (-not (Test-Path -Path $isoSxs)) { return 0 }

    # Detect source media build (9600, 14393, 17763, 20348, 26100)
    $detectedDriveBuild = Get-DriveOsBuild -Path $DriveRoot
    if (-not $detectedDriveBuild) {
        $detectedDriveBuild = Get-DriveOsBuild -Path $isoSxs
    }

    $buildDesc = switch ($detectedDriveBuild) {
        9600 { "Windows Server 2012 R2 (Build 9600)" }
        14393 { "Windows Server 2016 (Build 14393)" }
        17763 { "Windows Server 2019 (Build 17763)" }
        20348 { "Windows Server 2022 (Build 20348)" }
        26100 { "Windows Server 2025 (Build 26100)" }
        default { if ($detectedDriveBuild) { "Build $detectedDriveBuild" } else { "Unrecognized build" } }
    }

    Write-InstallLog "Drive $DriveRoot : $buildDesc (sources\sxs present)" "Info"

    # WS2019 (Build 17763) is downloaded from the internet only
    if ($detectedDriveBuild -eq 17763) {
        Write-InstallLog "Windows Server 2019: skipping drive $DriveRoot (downloaded from internet only)." "Info"
        return 0
    }

    # Process CAB files from media
    $cabCandidates = @(Get-ChildItem -Path $isoSxs -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '(?i)netfx3.*\.cab$' })
    if ($cabCandidates.Count -gt 0) {
        foreach ($cand in $cabCandidates) {
            foreach ($sItem in $SxSItems) {
                # If media build is known and does not match target package, skip
                if ($detectedDriveBuild -and ($sItem.OSBuild -ne $detectedDriveBuild)) { continue }

                $subName = Get-SxSSubfolderNameFromPath -SourcePath $cand.FullName -DefaultOsBuild $sItem.OSBuild
                $osRootRel = if ($sItem.Dir -match '^(?i)(DL\\windows-[^\\]+)') { $matches[1] } else { Split-Path -Parent $sItem.Dir }
                if (-not $osRootRel -or $osRootRel -eq "DL") { $osRootRel = $sItem.Dir }
                $subRelDir = Join-Path $osRootRel $subName

                $baseDir = if ($script:NetworkSourceRoot -and (Test-Path -LiteralPath $script:NetworkSourceRoot -ErrorAction SilentlyContinue)) { $script:NetworkSourceRoot } elseif ($ProjectRoot) { $ProjectRoot } else { $PWD.Path }
                $shareFolder = Join-Path $baseDir $subRelDir
                $shareStatus = Test-IsMatchingSxSDirectory -DirPath $shareFolder -ExpectedBuild $sItem.OSBuild -ExpectedHash $sItem.Hash
                if ($shareStatus.IsValid) {
                    Write-InstallLog "[SXS] Package for $($sItem.Name) is already valid in $subRelDir." "Info"
                    continue
                }

                $writeBaseDir = if ($script:NetworkSourceRoot -and $script:IsNetworkDlWritable) { $script:NetworkSourceRoot } else { $ScriptDir }
                $tFolder = Join-Path $writeBaseDir $subRelDir
                $targetStatus = if ($tFolder -eq $shareFolder) { $shareStatus } else { Test-IsMatchingSxSDirectory -DirPath $tFolder -ExpectedBuild $sItem.OSBuild -ExpectedHash $sItem.Hash }

                if (-not $targetStatus.IsValid) {
                    $check = Test-IsMatchingSxSCab -CabPath $cand.FullName -ExpectedBuild $sItem.OSBuild -ExpectedHash $sItem.Hash -DriveRoot $DriveRoot -KnownBuild $detectedDriveBuild
                    if ($check.IsMatch) {
                        $statusMsg = if ($check.IsUpdated) { "updated official package" } else { "reference RTM package" }
                        Write-InstallLog "[SXS] Detected $statusMsg for $($sItem.Name) on drive $DriveRoot. Copying to $subRelDir..." "Info"
                        if (-not (Test-Path -Path $tFolder)) { $null = New-Item -ItemType Directory -Path $tFolder -Force }
                        $tDest = Join-Path $tFolder $cand.Name
                        Copy-Item -Path $cand.FullName -Destination $tDest -Force
                        if ($sItem.File -and ($sItem.File -ne $cand.Name)) {
                            $altDest = Join-Path $tFolder $sItem.File
                            if (-not (Test-Path -Path $altDest)) {
                                Copy-Item -Path $cand.FullName -Destination $altDest -Force
                            }
                        }
                        Write-InstallLog "[SXS] Copied package $($cand.Name) to $subRelDir." "Success"
                        $copiedCount++
                    }
                }
                else {
                    Write-InstallLog "[SXS] Package for $($sItem.Name) is already valid in $subRelDir." "Info"
                }
            }
        }
    }
    else {
        # No CAB files - check if media has unpacked SxS components directory (*netfx3*)
        $unpacked = @(Get-ChildItem -Path $isoSxs -Filter "*netfx3*" -ErrorAction SilentlyContinue)
        if ($unpacked.Count -gt 0) {
            foreach ($sItem in $SxSItems) {
                # Strict media build match is required for unpacked sources
                if (-not $detectedDriveBuild -or ($sItem.OSBuild -ne $detectedDriveBuild)) { continue }

                $subName = Get-SxSSubfolderNameFromPath -SourcePath $isoSxs -DefaultOsBuild $sItem.OSBuild
                $osRootRel = if ($sItem.Dir -match '^(?i)(DL\\windows-[^\\]+)') { $matches[1] } else { Split-Path -Parent $sItem.Dir }
                if (-not $osRootRel -or $osRootRel -eq "DL") { $osRootRel = $sItem.Dir }
                $subRelDir = Join-Path $osRootRel $subName

                $baseDir = if ($script:NetworkSourceRoot -and (Test-Path -LiteralPath $script:NetworkSourceRoot -ErrorAction SilentlyContinue)) { $script:NetworkSourceRoot } elseif ($ProjectRoot) { $ProjectRoot } else { $PWD.Path }
                $shareFolder = Join-Path $baseDir $subRelDir
                $shareStatus = Test-IsMatchingSxSDirectory -DirPath $shareFolder -ExpectedBuild $sItem.OSBuild -ExpectedHash $sItem.Hash
                if ($shareStatus.IsValid) {
                    Write-InstallLog "[SXS] SxS source ($subName) for $($sItem.Name) is already valid in $subRelDir." "Info"
                    continue
                }

                $writeBaseDir = if ($script:NetworkSourceRoot -and $script:IsNetworkDlWritable) { $script:NetworkSourceRoot } else { $ScriptDir }
                $tFolder = Join-Path $writeBaseDir $subRelDir
                $targetStatus = if ($tFolder -eq $shareFolder) { $shareStatus } else { Test-IsMatchingSxSDirectory -DirPath $tFolder -ExpectedBuild $sItem.OSBuild -ExpectedHash $sItem.Hash }

                if (-not $targetStatus.IsValid) {
                    Write-InstallLog "[SXS] Detected media with unpacked SxS source ($subName) for $($sItem.Name) on $DriveRoot. Copying to $subRelDir..." "Info"
                    if (-not (Test-Path -Path $tFolder)) { $null = New-Item -ItemType Directory -Path $tFolder -Force }
                    Copy-Item -Path (Join-Path $isoSxs "*") -Destination $tFolder -Recurse -Force
                    Write-InstallLog "[SXS] Copied SxS source to $subRelDir." "Success"
                    $copiedCount++
                }
                else {
                    Write-InstallLog "[SXS] SxS source ($subName) for $($sItem.Name) is already valid in $subRelDir." "Info"
                }
            }
        }
    }
    return $copiedCount
}

function Sync-MountedSxSDrives {
    param(
        [array]$SxSItems
    )

    $driveRoots = Get-AvailableDriveRoots
    Write-InstallLog "Detected system drives/media: $($driveRoots -join ', ')" "Info"

    $copiedTotal = 0
    foreach ($dRoot in $driveRoots) {
        $copiedTotal += Sync-SingleSxSDrive -DriveRoot $dRoot -SxSItems $SxSItems
    }
    return $copiedTotal
}

function Load-InstallerLinksManifest {
    param([string]$Path, [string]$EditionCode = "SPF2013")
    $cfgDir = if ($Path -and (Test-Path -LiteralPath $Path -PathType Container)) { $Path } elseif ($Path) { Split-Path -Parent $Path } else { Join-Path $ProjectRoot "config" }
    try {
        $raw = if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
            Get-SPLinksManifestItems -ConfigDir $cfgDir -EditionCode $EditionCode -IncludeAllEditions
        } elseif ($Path -and (Test-Path -LiteralPath $Path -PathType Leaf)) {
            $parsed = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
            if ($parsed.PSObject.Properties['items']) { @($parsed.items) } else { @($parsed) }
        } else {
            @()
        }
        $catalog = New-Object System.Collections.Generic.List[object]
        foreach ($it in $raw) {
            $destDir = if (Get-Command Get-SPExpectedDlRelativeDir -ErrorAction SilentlyContinue) {
                Get-SPExpectedDlRelativeDir -Item $it -DefaultEditionSubfolder $SpDlSubfolder
            } else {
                $cat = $it.category
                $fn = $it.downloadFileName
                $cult = if ($it.cultureCodes -and $it.cultureCodes.Count -gt 0) { $it.cultureCodes[0] } elseif ($it.culture) { [string]$it.culture } else { "en-US" }
                $cultDir = (ConvertTo-SpCultureFolderName -Culture $cult) -replace '-', '_'
                switch ($cat) {
                    { $_ -in @("preliminary_tools", "diagnostic_tools") } { "DL\tools" }
                    "prereq-SP_2010" { "DL\prerequisities-2010" }
                    "prereq-SP_2013" { "DL\prerequisities-2013" }
                    "prereq-SP_2016" { "DL\prerequisities-2016" }
                    "prereq-SP_2019" { "DL\prerequisities-2019" }
                    "prereq-SP_SE"   { "DL\prerequisities-SE" }
                    "sharepoint_prerequisites" { "DL\prerequisities-2013" }
                    "sharepoint_core" {
                        if ($cult -ieq "universal" -or $fn -match "^(wsssetup|svrsetup)") { "DL\$SpDlSubfolder\updates" }
                        else { "DL\$SpDlSubfolder\$cultDir" }
                    }
                    "sharepoint_language_packs" { "DL\$SpDlSubfolder\$cultDir" }
                    "proofing_tools" { "DL\$SpDlSubfolder\$cultDir" }
                    { $_ -in @("sharepoint_cu", "sharepoint_cumulative_updates") } { "DL\$SpDlSubfolder\updates" }
                    "sql_server" {
                        if ($fn -match "^(SQLEXPR|SSMS-Setup|SQLServer20(16|17|19|22|25).*\.iso$)") { "DL\sql" } else { "DL\sql\updates" }
                    }
                    { $_ -in @("windows_server_2012r2", "windows_updates_2012r2") } {
                        if ($it.id -eq "ws2012r2-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-2012r2\sxs-neutral\9600.17415" }
                        else { "DL\windows-2012r2\updates" }
                    }
                    { $_ -in @("windows_server_2016", "windows_updates_2016") } {
                        if ($it.id -eq "ws2016-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-2016\sxs-neutral\14393.0" }
                        else { "DL\windows-2016\updates" }
                    }
                    { $_ -in @("windows_server_2019", "windows_updates_2019") } {
                        if ($it.id -eq "ws2019-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-2019\sxs-neutral\17763.1" }
                        else { "DL\windows-2019\updates" }
                    }
                    { $_ -in @("windows_server_2022", "windows_updates_2022") } {
                        if ($it.id -eq "ws2022-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-2022\sxs-neutral\20348.1" }
                        else { "DL\windows-2022\updates" }
                    }
                    { $_ -in @("windows_server_2025", "windows_updates_2025") } {
                        if ($it.id -eq "ws2025-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-2025\sxs-neutral\26100.1" }
                        else { "DL\windows-2025\updates" }
                    }
                    "windows_client_win7sp1" {
                        if ($it.id -eq "win7sp1-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-7sp1\sxs-neutral\7601" }
                        else { "DL\windows-7sp1\updates" }
                    }
                    "windows_client_win81" {
                        if ($it.id -eq "win81-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-81\sxs-neutral\9600" }
                        else { "DL\windows-81\updates" }
                    }
                    { $_ -in @("windows_client_win10", "windows_client_sp2010", "windows_updates_client") } {
                        if ($it.id -in @("win10-netfx35-sxs", "winclient-netfx35-sxs") -or $fn -match "netfx3-ondemand") { "DL\windows-10\sxs-neutral\19045.1" }
                        else { "DL\windows-10\updates" }
                    }
                    "windows_client_win11" {
                        if ($it.id -eq "win11-netfx35-sxs" -or $fn -match "netfx3-ondemand") { "DL\windows-11\sxs-neutral\26100.1" }
                        else { "DL\windows-11\updates" }
                    }
                    default { "DL\tools" }
                }
            }

            $catalog.Add([PSCustomObject]@{
                Id                   = $it.id
                Name                 = $it.displayName
                Category             = $it.category
                CategoryOrder        = [int]$it.categoryOrder
                File                 = $it.downloadFileName
                Dir                  = $destDir
                Url                  = $it.downloadUrl
                Hash                 = $it.sha256
                KB                   = $it.kb
                Build                = $it.build
                Lcid                 = $it.sharepointLcid
                CultureCodes         = @(if ($it.cultureCodes) { $it.cultureCodes } elseif ($it.culture) { $it.culture })
                UnpackedSizeBytes    = if ($null -ne $it.unpackedSizeBytes) { [int64]$it.unpackedSizeBytes } else { 0L }
                UnpackedSizeMb       = if ($null -ne $it.unpackedSizeMb) { [double]$it.unpackedSizeMb } else { 0.0 }
                UnpackedSizeDisplay  = $it.unpackedSizeDisplay
                InstalledSizeBytes   = if ($null -ne $it.installedSizeBytes) { [int64]$it.installedSizeBytes } else { 0L }
                InstalledSizeMb      = if ($null -ne $it.installedSizeMb) { [double]$it.installedSizeMb } else { 0.0 }
                InstalledSizeDisplay = $it.installedSizeDisplay
                StandaloneOnly       = ($it.id -match "^sql2008r2")
                IsSxS                = ($it.category -match "^windows_(server|updates|client)" -and [string]::IsNullOrWhiteSpace($it.downloadUrl))
                IsOSUpdate           = ($it.category -match "^windows_(server|updates|client)")
                OSBuild              = switch -Regex ($it.category) {
                    "2012r2$"  { 9600 }
                    "2016$"    { 14393 }
                    "2019$"    { 17763 }
                    "2022$"    { 20348 }
                    "2025$"    { 26100 }
                    "win7sp1$" { 7601 }
                    "win81$"   { 9600 }
                    "win10$"   { 19045 }
                    "win11$"   { 26100 }
                    default    { 0 }
                }
            })
        }
        return $catalog.ToArray()
    }
    catch {
        Write-Warning "Failed to read links-*.json manifests: $($_.Exception.Message)"
        return @()
    }
}

function Invoke-DownloadPrerequisites {
    param(
        [ValidateSet('Auto', 'WS2012R2', 'WS2016', 'WS2019', 'WS2022', 'WS2025', 'WIN7SP1', 'WIN81', 'WIN10', 'WIN11', 'All')]
        [string]$TargetOS = 'Auto'
    )

    $detectedOsCode = if ($initOsCode) { $initOsCode }
    elseif ($osCaption -match "2012\s*R2" -or $osBuild -eq 9600) { 'WS2012R2' }
    elseif ($osCaption -match "2016" -or $osBuild -eq 14393) { 'WS2016' }
    elseif ($osCaption -match "2019" -or $osBuild -eq 17763) { 'WS2019' }
    else { 'WS2012R2' }
    $effectiveTargetOS = if ($TargetOS -and $TargetOS -ne 'Auto') { $TargetOS } else { $detectedOsCode }

    $doneMarker = Join-Path $StateDir "download_prerequisites.done"
    $hasSp = Test-Path (Get-DlFile "sharepoint.exe")
    $hasNet48 = Test-Path (Get-DlFile "NDP48-x86-x64-AllOS-ENU.exe")
    $has7z = Test-Path (Get-DlFile "7z2603-x64.exe")

    # If prerequisites were already downloaded, skip re-running
    if ((Test-Path $doneMarker) -and $hasSp -and $hasNet48 -and $has7z) {
        Write-InstallLog "All required prerequisites have already been downloaded and verified." "Success"
        return $true
    }

    # If prerequisites were not downloaded yet, open the unified GUI directly on the Download tab
    $unifiedGui = Join-Path $ScriptDir "scripts\Show-SPInstallerGUI.ps1"
    if (-not (Test-Path $unifiedGui) -and $PSScriptRoot) {
        $unifiedGui = Join-Path (Split-Path -Parent $PSScriptRoot) "Show-SPInstallerGUI.ps1"
    }

    if ((-not $script:GUIController) -and (Test-Path $unifiedGui)) {
        Write-InstallLog "Missing downloaded installer components detected. Launching unified installer GUI on Download tab..." "Info"
        $archArg = if ($script:CurrentSelectedModeNumber) { $script:CurrentSelectedModeNumber } else { "3" }
        $langArg = if ($script:CurrentSelectedLanguage) { $script:CurrentSelectedLanguage } else { "en-US" }
        $dlArgList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $unifiedGui, "-InitialTab", "Download", "-InitialMode", $archArg, "-InitialLanguage", $langArg, "-AutoStart")
        $null = Start-Process -FilePath (Get-SPNativePowerShellExe) -ArgumentList $dlArgList -Wait -PassThru

        # Verify state after download window closes
        $hasSpAfter = Test-Path (Get-DlFile "sharepoint.exe")
        $hasNet48After = Test-Path (Get-DlFile "NDP48-x86-x64-AllOS-ENU.exe")
        $has7zAfter = Test-Path (Get-DlFile "7z2603-x64.exe")
        $doneAfter = Test-Path $doneMarker

        if ($doneAfter -or ($hasSpAfter -and $hasNet48After -and $has7zAfter)) {
            if (-not (Test-Path $doneMarker)) {
                Set-Content -Path $doneMarker -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
            }

            $syncedModeDl = ""
            if (Test-Path $InstallModeFile) {
                try {
                    $cfg = @(Get-Content $InstallModeFile -ErrorAction SilentlyContinue)
                    if ($cfg.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($cfg[0])) { $syncedModeDl = $cfg[0].Trim() }
                } catch { $null = $_ }
            }
            if ([string]::IsNullOrWhiteSpace($syncedModeDl) -and (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue)) {
                try {
                    $stDl = Get-SPInstallerSettings -StateDir $StateDir
                    if ($stDl -and -not [string]::IsNullOrWhiteSpace([string]$stDl.InstallMode)) { $syncedModeDl = ([string]$stDl.InstallMode).Trim() }
                } catch { $null = $_ }
            }
            if (-not [string]::IsNullOrWhiteSpace($syncedModeDl)) {
                $script:CurrentSelectedModeNumber = $syncedModeDl
                $script:CurrentSelectedMode = switch ($syncedModeDl) {
                    "1" { "complete" }
                    "2" { "stand-alone" }
                    "3" { "single-server-farm" }
                    default { "single-server-farm" }
                }
                Write-InstallLog "Synchronized architecture mode ($script:CurrentSelectedMode) from unified Download GUI." "Success"
            }
            if (Test-Path $script:InstallLanguageFile) {
                try {
                    $l = (Get-Content $script:InstallLanguageFile -ErrorAction SilentlyContinue | Select-Object -First 1).Trim()
                    if ($l) {
                        $script:CurrentSelectedLanguage = $l
                        Write-InstallLog "Synchronized UI language ($script:CurrentSelectedLanguage) from unified Download GUI." "Success"
                    }
                } catch { $null = $_ }
            }

            Write-InstallLog "Component download via unified GUI completed successfully." "Success"
            return $true
        }
        else {
            throw "Unified download window was closed before required files finished downloading."
        }
    }

    Write-InstallLog "Starting component download and verification..." "Info"
    if ($script:GUIController) {
        $script:GUIController.SetSubProgressMarquee("Verifying checksums and downloading files...")
    }

    $globalProxy = $null
    try {
        $testReq = [System.Net.WebRequest]::Create("https://go.microsoft.com")
        $testReq.Timeout = 3000
        $testRes = $testReq.GetResponse()
        $testRes.Close()
    }
    catch {
        $globalProxy = [System.Net.WebRequest]::GetSystemWebProxy()
        $globalProxy.Credentials = [System.Net.CredentialCache]::DefaultCredentials
    }

    Write-InstallLog "Target OS for installer package: $effectiveTargetOS" "Info"

    # Multi-Drive Ingestion from SxS sources
    $sxsItemsToSync = $files | Where-Object { $_.PSObject.Properties['IsSxS'] -and $_.IsSxS -and $_.OSBuild -ne 17763 }
    $syncedCount = Sync-MountedSxSDrives -SxSItems $sxsItemsToSync
    if ($syncedCount -gt 0) {
        Write-InstallLog "Synchronized $syncedCount SxS packages from mounted media." "Success"
    }

    $total = $files.Count
    $index = 0
    $allSuccess = $true
    $failedItems = New-Object System.Collections.Generic.List[string]
    $writeRoot = if ($script:NetworkSourceRoot -and $script:IsNetworkDlWritable) { $script:NetworkSourceRoot } else { $ScriptDir }

    foreach ($item in $files) {
        $index++
        $isForThisTarget = ($effectiveTargetOS -eq 'All') -or (-not $item.PSObject.Properties['OSBuild']) -or ($item.OSBuild -eq 0) -or ($item.OSBuild -eq $osBuild)
        if (-not $isForThisTarget -and $item.PSObject.Properties['IsOSUpdate'] -and $item.IsOSUpdate) {
            continue
        }

        # SQL Server 2008 R2 SP3 is required only in Stand-alone mode (2) to upgrade embedded database
        if ($item.PSObject.Properties['StandaloneOnly'] -and $item.StandaloneOnly) {
            $curMode = if (Get-Command Resolve-SPEffectiveInstallMode -ErrorAction SilentlyContinue) {
                Resolve-SPEffectiveInstallMode -QuietLog
            } elseif (Test-Path $InstallModeFile) {
                $m = @(Get-Content $InstallModeFile -ErrorAction SilentlyContinue)
                if ($m.Count -gt 0) { $m[0].Trim() } else { "" }
            } else { "" }
            if ($curMode -and $curMode -ne "2") {
                continue
            }
        }

        $relItemPath = Join-Path $item.Dir $item.File
        $existingPath = Resolve-InstallPath $relItemPath

        if ($script:GUIController) {
            $script:GUIController.SetCurrentTask("Downloading ($index of $total): $($item.Name)", "File: $($item.File)")
            $pctOverall = [int][math]::Round(($index / $total) * 100)
            $script:GUIController.SetSubProgress($pctOverall, "Processing file $index of $total ($pctOverall%)")
            $script:GUIController.DoEvents()
        }

        # For SxS packages also check sxs-<Lang>\<Build> subfolders in DL\windows-*
        if ($item.PSObject.Properties['IsSxS'] -and $item.IsSxS) {
            $osSxsRel = if ($item.Dir -match '^(?i)(DL\\windows-[^\\]+)') { $matches[1] } else { Split-Path -Parent $item.Dir }
            if (-not $osSxsRel -or $osSxsRel -eq "DL") { $osSxsRel = $item.Dir }
            $sxsDirCheck = Test-IsMatchingSxSDirectory -DirPath (Resolve-InstallPath $osSxsRel) -ExpectedBuild $item.OSBuild -ExpectedHash $item.Hash
            if ($sxsDirCheck.IsValid) {
                $effSub = Split-Path -Leaf $sxsDirCheck.EffectiveDir
                Write-InstallLog "SxS package for $($item.Name) is already available in subfolder '$effSub'." "Success"
                continue
            }
        }

        # Fast check for file presence and non-zero size without slow SHA256 recalculation
        if (Test-Path $existingPath) {
            $fInfo = Get-Item -Path $existingPath -ErrorAction SilentlyContinue
            if ($fInfo -and $fInfo.Length -gt 0) {
                Write-InstallLog "File $($item.File) is already downloaded and complete ($([math]::Round($fInfo.Length / 1MB, 2)) MB). Skipping SHA256 re-verification." "Success"
                continue
            }
        }

        $destDir = Join-Path $writeRoot $item.Dir
        if (-not (Test-Path $destDir)) { New-Item -ItemType Directory -Path $destDir -Force | Out-Null }
        $destPath = Join-Path $destDir $item.File

        # Download
        if (-not $item.Url) {
            if ($item.PSObject.Properties['IsSxS'] -and $item.IsSxS) {
                Write-InstallLog "SxS package for $($item.Name) must be provided from DVD/ISO media." "Warning"
            }
            continue
        }

        $maxRetries = 3
        $attempt = 1
        $success = $false

        while ($attempt -le $maxRetries -and -not $success) {
            Write-InstallLog "Downloading [$attempt/$maxRetries]: $($item.File)..." "Info"
            try {
                Start-DownloadWithProgress -Url $item.Url -OutFile $destPath -WebProxy $globalProxy
                if (-not [string]::IsNullOrWhiteSpace($item.Hash)) {
                    $newHash = (Get-FileHash -Path $destPath -Algorithm SHA256).Hash
                    if ($newHash -eq $item.Hash) {
                        Write-InstallLog "Downloaded and verified: $($item.File) (SHA256 OK)." "Success"
                        $success = $true
                    }
                    else {
                        Write-InstallLog "SHA256 mismatch for $($item.File)! Expected $($item.Hash), got $newHash" "Error"
                        Remove-Item $destPath -Force -ErrorAction SilentlyContinue
                    }
                }
                else {
                    $success = $true
                }
            }
            catch {
                Write-InstallLog "Error downloading $($item.File): $($_.Exception.Message)" "Warning"
                if (Test-Path $destPath) { Remove-Item $destPath -Force -ErrorAction SilentlyContinue }
            }

            if (-not $success) {
                Start-Sleep -Seconds 2
            }
            $attempt++
        }

        if (-not $success) {
            if ($item.PSObject.Properties['Optional'] -and $item.Optional) {
                Write-InstallLog "Failed to download optional package $($item.Name)." "Warning"
            }
            else {
                $allSuccess = $false
                $failedItems.Add($item.Name)
            }
        }
    }

    if ($allSuccess) {
        Set-Content -Path (Join-Path $StateDir "download_prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
        Write-InstallLog "All required installer files have been downloaded and verified successfully." "Success"
        return $true
    }
    throw "Failed to download the following files: $($failedItems -join ', ')"
}

function Invoke-ExtractPrerequisites {
    Write-InstallLog "Extracting installation packages..." "Info"
    $savedLangEx = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $baseLangFile = Join-Path $StateDir "base_sp_language.txt"
    $baseCult = if ($savedLangEx -and -not [string]::IsNullOrWhiteSpace([string]$savedLangEx.BaseSpLanguage)) {
        ([string]$savedLangEx.BaseSpLanguage).Trim().ToLower()
    } elseif (Test-Path $baseLangFile) {
        (Get-Content $baseLangFile -Raw -Encoding UTF8 -ErrorAction SilentlyContinue).Trim().ToLower()
    } elseif ($script:BaseSpLanguage) {
        $script:BaseSpLanguage.ToLower()
    } else { "en-us" }
    if ([string]::IsNullOrWhiteSpace($baseCult)) { $baseCult = "en-us" }
    $cultDirName = ConvertTo-SpCultureFolderName -Culture $baseCult
    $activeEdEx = Get-ActiveSpEdition
    $spExeName = if ($activeEdEx -eq "SPS2013") {
        if ($baseCult -eq "en-us") { "officeserver.img" } else { "officeserver_$baseCult.img" }
    } else {
        if ($baseCult -eq "en-us") { "sharepoint.exe" } else { "sharepoint_sp1_$baseCult.exe" }
    }
    $sp1ExeName = if ($activeEdEx -eq "SPS2013") {
        "officeserversp2013-kb2880552-fullfile-x64-$baseCult.exe"
    } else {
        "sharepointsp2013-kb2880551-fullfile-x64-$baseCult.exe"
    }
    $needsLocalSql = ($script:CurrentSelectedMode -in @("stand-alone", "single-server-farm")) -or ($script:CurrentSelectedModeNumber -in @("2", "3"))
    $sqlProfEx = if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
        (Get-SPPipelineExceptionMatrix -EditionCode $activeEdEx -OsCode $initOsCode -ModeInput $script:CurrentSelectedModeNumber).SqlProfile
    } else { $null }
    $sqlUnpFolderEx = if ($sqlProfEx -and $sqlProfEx.UnpackedFolder) { $sqlProfEx.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
    $sqlDlFileEx    = if ($sqlProfEx -and $sqlProfEx.DownloadFileName) { $sqlProfEx.DownloadFileName } else { "SQLEXPRADV_2017_x64_ENU.exe" }
    $hasExtractedFiles = (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\setup.exe")) -and (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\osrv.$baseCult\setup.xml")) -and (Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\updates\coreservermuisp-$baseCult.msp")) -and (Test-Path (Resolve-InstallPath "InstallersUnpacked\setup_msipc.msi")) -and ((-not $needsLocalSql) -or (Test-Path (Resolve-InstallPath "InstallersUnpacked\$sqlUnpFolderEx\SETUP.EXE")))

    if ($hasExtractedFiles) {
        Write-InstallLog "SharePoint ($cultDirName) and InstallersUnpacked installation files are already extracted." "Success"
        $accCfgFileEarly = Join-Path $StateDir "sp_accounts_config.json"
        if (($script:CurrentSelectedMode -eq "single-server-farm" -or $script:CurrentSelectedModeNumber -eq "3") -and (-not (Test-Path -LiteralPath $accCfgFileEarly))) {
            if ((Test-Path -LiteralPath (Join-Path $StateDir "adds_environment.done")) -or ($script:GUIController -and $script:GUIController.IsRunning)) {
                try {
                    $accScriptAuto = Join-Path $ScriptDir "scripts\Show-SPAccountsKerberosGUI.ps1"
                    if (Test-Path -LiteralPath $accScriptAuto) {
                        . $accScriptAuto
                        $autoAccCfg = Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3"
                        if ($autoAccCfg) {
                            [System.IO.File]::WriteAllText($accCfgFileEarly, ($autoAccCfg | ConvertTo-Json -Depth 5), [System.Text.Encoding]::UTF8)
                        }
                    }
                } catch { $null = $_ }
            } elseif ($script:GUIController -and ($script:GUIController.PSObject.Methods['OpenAccountsKerberosDialog'])) {
                $script:GUIController.OpenAccountsKerberosDialog()
            } else {
                $accScriptEarly = Join-Path $ScriptDir "scripts\Show-SPAccountsKerberosGUI.ps1"
                if (Test-Path -LiteralPath $accScriptEarly) {
                    . $accScriptEarly
                    if (Get-Command Show-SPAccountsKerberosDialog -ErrorAction SilentlyContinue) {
                        $null = Show-SPAccountsKerberosDialog -InstallMode "3" -UiLanguage $script:CurrentSelectedLanguage
                    }
                }
            }
        }
        return $true
    }

    $isReadOnlyNet = $script:IsNetworkSource -and (-not (Test-SPDirectoryWritable -DirectoryPath $ScriptDir))
    $targetSpRootDir = if ($isReadOnlyNet) { $script:LocalSpDir } else { $SpDir }
    $targetSpDir = Join-Path $targetSpRootDir $cultDirName
    $targetUnpackedDir = if ($isReadOnlyNet) { $script:LocalUnpackedDir } else { $UnpackedDir }

    # Bootstrap 7-Zip into InstallersUnpacked\7zip directly via PowerShell from 7z2603-x64.exe
    $SevenZipInstaller = Get-DlFile "7z2603-x64.exe"
    $SevenZipFullDir = Join-Path $targetUnpackedDir "7zip"
    $SevenZipExe = Resolve-InstallPath "InstallersUnpacked\7zip\7z.exe"

    if (-not (Test-Path $SevenZipExe)) {
        Write-InstallLog "Extracting full 7-Zip version to InstallersUnpacked\7zip..." "Info"
        if (-not $SevenZipInstaller -or -not (Test-Path $SevenZipInstaller)) { throw "Missing 7-Zip installer (7z2603-x64.exe) in $DlDir!" }
        if (-not (Test-Path $SevenZipFullDir)) { New-Item -ItemType Directory -Path $SevenZipFullDir -Force | Out-Null }
        $run7zInst = if (Test-IsNetworkPath $SevenZipInstaller) { Copy-NetworkFileToLocalInstallDir -SourcePath $SevenZipInstaller } else { $SevenZipInstaller }
        $proc7z = Start-Process -FilePath $run7zInst -ArgumentList "/S /D=`"$SevenZipFullDir`"" -WindowStyle Hidden -PassThru
        Wait-SPProcessResponsive -Process $proc7z
        $SevenZipExe = Join-Path $SevenZipFullDir "7z.exe"
        if ($proc7z.ExitCode -ne 0 -or -not (Test-Path $SevenZipExe)) {
            throw "Failed to extract full 7-Zip to InstallersUnpacked\7zip (Code: $($proc7z.ExitCode))!"
        }
        $script:SevenZip = $SevenZipExe
    }

    # STEP 2: sharepoint.exe / sharepoint_sp1_<cult>.exe -> <SpFolderName>\<Culture>\
    $hasSpSetup = Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\setup.exe")
    $hasSpLang = Test-Path (Resolve-InstallPath "$SpFolderName\$cultDirName\osrv.$baseCult\setup.xml")
    if (-not $hasSpSetup -or -not $hasSpLang) {
        if (-not (Test-Path -LiteralPath $targetSpDir)) {
            New-Item -ItemType Directory -Path $targetSpDir -Force | Out-Null
        }
        Write-InstallLog "Extracting $spExeName ($cultDirName) to $SpFolderName\$cultDirName..." "Info"
        $spExe = Get-DlFile $spExeName
        if ($spExe -match '\.(img|iso)$') {
            Expand-Archive7z -Archive $spExe -DestDir $targetSpDir -ExtractMode "x"
        } else {
            Expand-NativeInstaller -SourceExe $spExe -DestDir $targetSpDir -Arguments "/extract:`"$targetSpDir`" /quiet"
        }
    }

    # STEP 3: sharepointsp2013-kb2880551-<cult> / officeserversp2013-kb2880552-<cult> and wsssetup.dll / svrsetup.dll -> <SpFolderName>\<Culture>\updates
    $setupDllName = if ($activeEdEx -eq "SPS2013") { "svrsetup.dll" } else { "wsssetup.dll" }
    $setupZipName = if ($activeEdEx -eq "SPS2013") { "svrsetup_15-0-4709-1000_x64.zip" } else { "wsssetup_15-0-4709-1000_x64.zip" }
    $existingSpUpdatesWss = Resolve-InstallPath "$SpFolderName\$cultDirName\updates\$setupDllName"
    $existingSp1Mui = Resolve-InstallPath "$SpFolderName\$cultDirName\updates\coreservermuisp-$baseCult.msp"
    if (-not (Test-Path $existingSpUpdatesWss) -or -not (Test-Path $existingSp1Mui)) {
        Write-InstallLog "Preparing updates folder ($sp1ExeName) and $setupDllName for SharePoint installer ($cultDirName)..." "Info"
        $SpUpdatesDir = Join-Path $targetSpDir "updates"
        $spSp1 = Get-DlFile $sp1ExeName
        Expand-Archive7z -Archive $spSp1 -DestDir $SpUpdatesDir -ExtractMode "x"
        $wssZip = Get-DlFile $setupZipName
        Expand-Archive7z -Archive $wssZip -DestDir $SpUpdatesDir -ExtractMode "e" -SpecificFile $setupDllName
        Copy-Item -Path (Join-Path $SpUpdatesDir $setupDllName) -Destination (Join-Path $targetSpDir $setupDllName) -Force -ErrorAction SilentlyContinue
    }
    $SpUpdatesDir = Split-Path -Parent (Resolve-InstallPath "$SpFolderName\$cultDirName\updates\$setupDllName")

    # STEP 4: KB2920730 proofing CABs (for all language versions in DL\<Culture>\2013F)
    Write-InstallLog "Extracting CAB patches for KB2920730..." "Info"
    $CabDestDir = Join-Path $targetUnpackedDir "KB2920730_cabs"
    $cabsSourceDirs = @($DlDir)
    if ($script:LocalDlDir -and $script:LocalDlDir -ne $DlDir) { $cabsSourceDirs += $script:LocalDlDir }
    foreach ($cRoot in ($cabsSourceDirs | Select-Object -Unique)) {
        if (Test-Path $cRoot) {
            $CabSourceFiles = @(Get-ChildItem -Path $cRoot -Filter "svrproof-*.cab" -Recurse -File -ErrorAction SilentlyContinue | Sort-Object Name)
            foreach ($cabFile in $CabSourceFiles) {
                $cleanCabBase = $cabFile.BaseName -replace '_[0-9a-fA-F]{40}$', ''
                $expectedMsp = Resolve-InstallPath ("InstallersUnpacked\KB2920730_cabs\" + ($cleanCabBase + ".msp"))
                if (-not (Test-Path $expectedMsp)) {
                    Expand-Archive7z -Archive $cabFile.FullName -DestDir $CabDestDir -ExtractMode "e"
                }
            }
        }
    }

    # STEP 5: SharePoint Language Packs and SP1 Mark 2 (matching selected GUI languages or all downloaded)
    Write-InstallLog "Extracting SharePoint 2013 Language Packs and SP1 Mark 2..." "Info"
    $spLangsFile = Join-Path $StateDir "selected_sp_languages.txt"
    $selSpLangSet = @{}
    if ($savedLangEx -and $savedLangEx.PSObject.Properties['SelectedSpLanguages'] -and $null -ne $savedLangEx.SelectedSpLanguages) {
        foreach ($rawExLang in @($savedLangEx.SelectedSpLanguages)) {
            $v = ([string]$rawExLang).Trim().ToLower()
            if ($v) { $selSpLangSet[$v] = $true }
        }
    } elseif (Test-Path $spLangsFile) {
        Get-Content $spLangsFile -ErrorAction SilentlyContinue | ForEach-Object {
            $v = $_.Trim().ToLower()
            if ($v) { $selSpLangSet[$v] = $true }
        }
    }
    $dlSearchRoots = @($DlDir)
    if ($script:LocalDlDir -and (Test-Path $script:LocalDlDir) -and $script:LocalDlDir -ne $DlDir) {
        $dlSearchRoots += $script:LocalDlDir
    }
    if ($activeEdEx -in @("SPS2016", "SPS2019", "SPSSE")) {
        $lpPat16 = switch ($activeEdEx) {
            "SPS2016" { "serverlanguagepack2016_*" }
            "SPS2019" { "serverlanguagepack2019_*" }
            "SPSSE"   { "serverlanguagepackSE_*" }
        }
        $lpPref16 = switch ($activeEdEx) {
            "SPS2016" { "sps2016_lpk_x64_" }
            "SPS2019" { "sps2019_lpk_x64_" }
            "SPSSE"   { "spsse_lpk_x64_" }
        }
        $lpFiles16 = @(foreach ($r in ($dlSearchRoots | Select-Object -Unique)) { Get-ChildItem -Path $r -Filter $lpPat16 -Recurse -File -ErrorAction SilentlyContinue })
        foreach ($lpFile16 in $lpFiles16) {
            $cultCode16 = ""
            if ($lpFile16.BaseName -match '_([a-zA-Z0-9-]+)$') { $cultCode16 = $matches[1].ToLower() }
            if ($selSpLangSet.Count -gt 0 -and $cultCode16 -and -not $selSpLangSet.ContainsKey($cultCode16)) { continue }
            $folder16 = "$lpPref16$cultCode16"
            if (Test-Path (Resolve-InstallPath "InstallersUnpacked\$folder16\setup.exe")) { continue }
            $dest16 = Join-Path $targetUnpackedDir $folder16
            Write-InstallLog "Extracting $activeEdEx Language Pack ($cultCode16) to $dest16..." "Info"
            if ($lpFile16.Extension -match '^\.(iso|img)$') {
                Expand-Archive7z -Archive $lpFile16.FullName -DestDir $dest16 -ExtractMode "x"
            } else {
                Expand-NativeInstaller -SourceExe $lpFile16.FullName -DestDir $dest16 -Arguments "/extract:`"$dest16`" /quiet"
            }
        }
    } else {
        $lpFilterPattern = if ($activeEdEx -eq "SPS2013") { "svr_lpk_*.img" } else { "spf_lpk_*.img" }
        $lpImgFiles = @(foreach ($r in ($dlSearchRoots | Select-Object -Unique)) { Get-ChildItem -Path $r -Filter $lpFilterPattern -Recurse -File -ErrorAction SilentlyContinue })
        if ($lpImgFiles.Count -eq 0) {
            Write-InstallLog "No Language Pack .img files found in DL folder (skipping)." "Info"
        } else {
            foreach ($lpImg in $lpImgFiles) {
                $baseName = $lpImg.BaseName
                $cultCode = ""
                if ($baseName -match 'x64_(.+)$') { $cultCode = $matches[1].ToLower() }
                if ($selSpLangSet.Count -gt 0 -and $cultCode -and -not $selSpLangSet.ContainsKey($cultCode)) {
                    continue
                }
                $existingPackSetup = Resolve-InstallPath ("InstallersUnpacked\" + $baseName.ToLower() + "\setup.exe")
                if (Test-Path $existingPackSetup) { continue }
                $destPack = Join-Path $targetUnpackedDir ($baseName.ToLower())
                Write-InstallLog "Extracting Language Pack $baseName..." "Info"
                Expand-Archive7z -Archive $lpImg.FullName -DestDir $destPack -ExtractMode "x"

                # Find matching SP1 Mark 2 update (KB2880555 for SPF2013 / KB2880554 for SPS2013)
                $lpUpdFile = $null
                if ($cultCode) {
                    $updPatterns = if ($activeEdEx -eq "SPS2013") { @("*kb2880554*$cultCode*.exe", "*kb2880556*$cultCode*.exe") } else { @("*kb2880555*$cultCode*.exe") }
                    foreach ($uPat in $updPatterns) {
                        $lpUpdFile = @(foreach ($r in ($dlSearchRoots | Select-Object -Unique)) { Get-ChildItem -Path $r -Filter $uPat -Recurse -File -ErrorAction SilentlyContinue }) | Select-Object -First 1
                        if ($lpUpdFile) { break }
                    }
                }
                $lpPackUpdates = Join-Path $destPack "updates"
                if (-not (Test-Path $lpPackUpdates)) { New-Item -ItemType Directory -Path $lpPackUpdates -Force | Out-Null }
                if ($lpUpdFile) {
                    Write-InstallLog "Extracting SP1 Mark 2 update ($($lpUpdFile.Name)) to updates folder..." "Info"
                    Expand-Archive7z -Archive $lpUpdFile.FullName -DestDir $lpPackUpdates -ExtractMode "x"
                }

                # Inject wsssetup.dll / svrsetup.dll
                $wssDllSource = Resolve-InstallPath "$SpFolderName\$cultDirName\updates\$setupDllName" "$SpFolderName\en-US\updates\$setupDllName"
                if (Test-Path $wssDllSource) {
                    Copy-Item -Path $wssDllSource -Destination (Join-Path $lpPackUpdates $setupDllName) -Force -ErrorAction SilentlyContinue
                    Copy-Item -Path $wssDllSource -Destination (Join-Path $destPack $setupDllName) -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    # STEP 6: Microsoft Sync Framework
    if (-not (Test-Path (Resolve-InstallPath "InstallersUnpacked\Synchronization.msi"))) {
        Write-InstallLog "Extracting Synchronization.msi..." "Info"
        $syncZip = Get-DlFile "SyncSetup_en.x64.zip"
        Expand-Archive7z -Archive $syncZip -DestDir $targetUnpackedDir -ExtractMode "e" -SpecificFile "Microsoft Sync Framework\Synchronization.msi"
    }

    # STEP 7: MSIPC Client
    if (-not (Test-Path (Resolve-InstallPath "InstallersUnpacked\setup_msipc.msi"))) {
        Write-InstallLog "Extracting setup_msipc.msi..." "Info"
        $msipcDir = Join-Path $targetUnpackedDir "msipc_temp"
        $msipcExe = Get-DlFile "setup_msipc_x64.exe"
        Expand-NativeInstaller -SourceExe $msipcExe -DestDir $msipcDir -Arguments "/extract `"./`" /quiet"
        Move-Item -Path (Join-Path $msipcDir "setup_msipc.msi") -Destination (Join-Path $targetUnpackedDir "setup_msipc.msi") -Force
        Remove-Item -Path $msipcDir -Recurse -Force -ErrorAction SilentlyContinue
    }

    # STEP 8: SQL Server Native Client
    if ($activeEdEx -in @("SPF2010", "SPS2010")) {
        if (-not (Test-Path (Resolve-InstallPath "InstallersUnpacked\sqlncli_2008r2.msi"))) {
            Write-InstallLog "Extracting sqlncli_2008r2.msi (TLS 1.2)..." "Info"
            $sqlSnac08 = Get-DlFile "sqlserver2008r2-kb4057113-x64_7b9e28a50fd475fa74e90d2c10c02ff5aa34087f.exe"
            if ($sqlSnac08 -and (Test-Path $sqlSnac08)) {
                $snac08Temp = Join-Path $targetUnpackedDir "snac08_temp"
                New-Item -ItemType Directory -Path $snac08Temp -Force | Out-Null
                Expand-Archive7z -Archive $sqlSnac08 -DestDir $snac08Temp -ExtractMode "e" -SpecificFile "1033_enu_lp\x64\setup\x64\sqlncli.msi"
                if (Test-Path (Join-Path $snac08Temp "sqlncli.msi")) {
                    Move-Item -LiteralPath (Join-Path $snac08Temp "sqlncli.msi") -Destination (Join-Path $targetUnpackedDir "sqlncli_2008r2.msi") -Force
                }
                Remove-Item -Path $snac08Temp -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    } else {
        if (-not (Test-Path (Resolve-InstallPath "InstallersUnpacked\sqlncli.msi"))) {
            Write-InstallLog "Extracting sqlncli.msi..." "Info"
            $sqlSnac = Get-DlFile "sqlserver2012-kb4583465-x64_c6e5ea14425fed26b885ab6b70aba8622817fd8c.exe"
            Expand-Archive7z -Archive $sqlSnac -DestDir $targetUnpackedDir -ExtractMode "e" -SpecificFile "1033_enu_lp\x64\setup\x64\sqlncli.msi"
        }
    }

    # STEP 9: SQL Server (2017 / 2022 Express or Full ISO, only for local SQL installation in Mode 2 and 3; unpacked into InstallersUnpacked)
    if ($needsLocalSql) {
        $sqlSourceExe = Get-DlFile $sqlDlFileEx
        $sqlDestDir = Join-Path $targetUnpackedDir $sqlUnpFolderEx
        if ($sqlSourceExe -and (Test-Path $sqlSourceExe) -and -not (Test-Path (Resolve-InstallPath "InstallersUnpacked\$sqlUnpFolderEx\SETUP.EXE"))) {
            Write-InstallLog "Extracting $sqlDlFileEx to InstallersUnpacked\$sqlUnpFolderEx..." "Info"
            if ($sqlDlFileEx -match '\.iso$') {
                Expand-Archive7z -Archive $sqlSourceExe -DestDir $sqlDestDir -ExtractMode "x"
            } else {
                Expand-NativeInstaller -SourceExe $sqlSourceExe -DestDir $sqlDestDir -Arguments "/q /x:`"$sqlDestDir`""
            }
        }
    }

    # Remove any legacy SSMS copy from InstallersUnpacked (SSMS installs directly from DL\SSMS-Setup-ENU.exe)
    if (-not $isReadOnlyNet) {
        $legacySsmsCopy = Join-Path $targetUnpackedDir "SSMS-Setup-ENU.exe"
        if (Test-Path $legacySsmsCopy) {
            Remove-Item -LiteralPath $legacySsmsCopy -Force -ErrorAction SilentlyContinue
        }
    }

    # STEP 10: ULSViewer
    if (-not (Test-Path (Resolve-InstallPath "InstallersUnpacked\ULSViewer.exe"))) {
        $ulsZip = Get-DlFile "ulsviewer.zip"
        if ($ulsZip -and (Test-Path $ulsZip)) {
            Expand-Archive7z -Archive $ulsZip -DestDir $targetUnpackedDir -ExtractMode "e"
        }
    }

    # STEP 10.5: Clean DL of any items outside links-*.json catalog (local only)
    $isDlOnNetwork = if (Get-Command Test-SPIsNetworkPath -ErrorAction SilentlyContinue) { Test-SPIsNetworkPath -PathToCheck $DlDir } else { ([string]$DlDir).StartsWith("\\") }
    if (-not $script:IsNetworkSource -and (-not $isDlOnNetwork) -and (Get-Command Remove-SPNonCatalogItemsFromDl -ErrorAction SilentlyContinue)) {
        try {
            $catJson = if (Get-Command Get-SPLinksManifestItems -ErrorAction SilentlyContinue) {
                Get-SPLinksManifestItems -ConfigDir (Join-Path $ScriptDir "config") -IncludeAllEditions
            } else { @() }
            if ($catJson -and $catJson.Count -gt 0) {
                $null = Remove-SPNonCatalogItemsFromDl -DlDir $DlDir -CatalogItems @($catJson)
            }
        } catch { $null = $_ }
    }

    # STEP 11: Unblock all files
    Write-InstallLog "Unblocking downloaded and extracted files (Unblock-File)..." "Info"
    $unblockTarget = if ($script:IsNetworkSource) { $script:LocalWorkRoot } else { $ScriptDir }
    if ($unblockTarget -and (Test-Path $unblockTarget)) {
        Get-ChildItem -Path $unblockTarget -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
    }
    Set-Content -Path (Join-Path $StateDir "prepare_prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
    Write-InstallLog "Extraction completed successfully." "Success"
    $accCfgFileEnd = Join-Path $StateDir "sp_accounts_config.json"
    if (($script:CurrentSelectedMode -eq "single-server-farm" -or $script:CurrentSelectedModeNumber -eq "3") -and (-not (Test-Path -LiteralPath $accCfgFileEnd))) {
        if ((Test-Path -LiteralPath (Join-Path $StateDir "adds_environment.done")) -or ($script:GUIController -and $script:GUIController.IsRunning)) {
            try {
                $accScriptAutoEnd = Join-Path $ScriptDir "scripts\Show-SPAccountsKerberosGUI.ps1"
                if (Test-Path -LiteralPath $accScriptAutoEnd) {
                    . $accScriptAutoEnd
                    $autoAccCfgEnd = Get-SPAccountsConfiguration -RootPath $ScriptDir -Mode "3"
                    if ($autoAccCfgEnd) {
                        [System.IO.File]::WriteAllText($accCfgFileEnd, ($autoAccCfgEnd | ConvertTo-Json -Depth 5), [System.Text.Encoding]::UTF8)
                    }
                }
            } catch { $null = $_ }
        } elseif ($script:GUIController -and ($script:GUIController.PSObject.Methods['OpenAccountsKerberosDialog'])) {
            $script:GUIController.OpenAccountsKerberosDialog()
        } else {
            $accScriptEnd = Join-Path $ScriptDir "scripts\Show-SPAccountsKerberosGUI.ps1"
            if (Test-Path -LiteralPath $accScriptEnd) {
                . $accScriptEnd
                if (Get-Command Show-SPAccountsKerberosDialog -ErrorAction SilentlyContinue) {
                    $null = Show-SPAccountsKerberosDialog -InstallMode "3" -UiLanguage $script:CurrentSelectedLanguage
                }
            }
        }
    }
    return $true
}

function Invoke-EnableNetFramework35 {
    if (Get-CachedWindowsFeatureInstalled -FeatureName 'Net-Framework-Core') {
        Write-InstallLog ".NET Framework 3.5 is already enabled in the system." "Success"
        return $true
    }

    Stop-WindowsUpdateService
    Sync-WmiLastServiceReadyForCbs

    $osBuild35 = if ($initOsBuild) { [int]$initOsBuild } else { try { [int](Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue).BuildNumber } catch { 9600 } }
    $hostOsFolder = if ($initOsCode) {
        $initOsCode
    } else {
        if ($osBuild35 -eq 9600) { "WS2012R2" }
        elseif ($osBuild35 -eq 14393) { "WS2016" }
        elseif ($osBuild35 -ge 26100) { "WS2025" }
        elseif ($osBuild35 -ge 20348) { "WS2022" }
        elseif ($osBuild35 -ge 17763) { "WS2019" }
        else { "WS2012R2" }
    }
    $osInfo35 = if (Get-Command Get-SPOsInfo -ErrorAction SilentlyContinue) { Get-SPOsInfo -OsCode $hostOsFolder } else { $null }
    $sxsProf35 = if ($osInfo35 -and $osInfo35.SxsProfile) { $osInfo35.SxsProfile } else { $null }
    $winDlFolder = if ($osInfo35 -and $osInfo35.DlFolder) {
        [string]$osInfo35.DlFolder
    } else {
        switch ($hostOsFolder) {
            "WS2012R2"  { "windows-2012r2" }
            "WS2016"    { "windows-2016" }
            "WS2019"    { "windows-2019" }
            "WS2022"    { "windows-2022" }
            "WS2025"    { "windows-2025" }
            "WIN7SP1"   { "windows-7sp1" }
            "WIN81"     { "windows-81" }
            "WIN10"     { "windows-10" }
            "WIN11"     { "windows-11" }
            "WINCLIENT" { "windows-10" }
            default     { "windows-2012r2" }
        }
    }
    $fallbackFolders35 = if ($osInfo35 -and $osInfo35.FallbackDlFolders) { @($osInfo35.FallbackDlFolders) } else { @() }

    $hostUiLang = try { [System.Globalization.CultureInfo]::InstalledUICulture.Name } catch { "en-US" }
    $customSxsFile = Join-Path $StateDir "sxs_path.txt"
    $customSxs = if (Test-Path $customSxsFile) { (Get-Content $customSxsFile -Raw).Trim() } else { "" }
    $sxsCandidates = @()
    # Put primary share/project DlDir first so any newly added languages in DL\windows-*\sxs-<Lang>\<Build> are synced to LocalDlDir
    $osSxsRoots = @()
    foreach ($df35 in (@($winDlFolder) + $fallbackFolders35 | Where-Object { $_ } | Select-Object -Unique)) {
        $osSxsRoots += (Join-Path $DlDir $df35)
        if ($script:LocalDlDir -and $script:LocalDlDir -ne $DlDir) {
            $osSxsRoots += (Join-Path $script:LocalDlDir $df35)
        }
    }
    foreach ($osRoot in ($osSxsRoots | Select-Object -Unique)) {
        if (Test-Path -LiteralPath $osRoot -ErrorAction SilentlyContinue) {
            $subDirs = @(Get-ChildItem -LiteralPath $osRoot -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -notmatch '^(?i)(amd64_|x86_|wow64_|msil_|updates$)' } |
                Sort-Object Name -Descending)
            foreach ($sd in $subDirs) {
                $nestedDirs = @(Get-ChildItem -LiteralPath $sd.FullName -Directory -ErrorAction SilentlyContinue |
                    Where-Object { $_.Name -notmatch '^(?i)(amd64_|x86_|wow64_|msil_)' } |
                    Sort-Object Name -Descending)
                foreach ($nd in $nestedDirs) {
                    $sxsCandidates += $nd.FullName
                }
                $sxsCandidates += $sd.FullName
            }
        }
        $sxsCandidates += $osRoot
    }
    if ($customSxs -and (Test-Path $customSxs)) {
        # Ignore customSxs if it explicitly points to another OS's windows-* subfolder
        if ($customSxs -notmatch '(?i)\\(windows-2012r2|windows-2016|windows-2019|windows-2022|windows-2025|windows-7sp1|windows-81|windows-10|windows-11|WS2012R2|WS2016|WS2019|WS2022|WS2025|WIN7SP1|WIN81|WIN10|WIN11)(\\|$)' -or $customSxs -match "(?i)\\($winDlFolder|$hostOsFolder|windows-client)(\\|$)") {
            $sxsCandidates += $customSxs
        }
    }
    foreach ($d in (Get-AvailableDriveRoots)) {
        $sxsCandidates += (Join-Path $d "sources\sxs\$hostOsFolder")
        $sxsCandidates += (Join-Path $d "sources\sxs")
    }

    $inspectSxsCandidate = {
        param([string]$CandidatePath)
        if (-not (Test-Path -LiteralPath $CandidatePath -ErrorAction SilentlyContinue)) { return $null }
        $effDir = $CandidatePath
        $subSxs = Join-Path $CandidatePath "sources\sxs"
        if (Test-Path -LiteralPath $subSxs -ErrorAction SilentlyContinue) {
            $effDir = $subSxs
        }
        $folderLeaf = Split-Path -Leaf $effDir
        $parentDir  = Split-Path -Parent $effDir
        $parentLeaf = if ($parentDir) { Split-Path -Leaf $parentDir } else { "" }
        $subLabel   = if ($parentLeaf -match '^sxs-') { "$parentLeaf\$folderLeaf" } else { $folderLeaf }
        $cabs = @(Get-ChildItem -LiteralPath $effDir -Filter "*netfx3*.cab" -File -ErrorAction SilentlyContinue)
        if ($cabs.Count -gt 0) {
            $cabBuild = ""
            try {
                $fsCab = [System.IO.File]::Open($cabs[0].FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
                $rLen = [int][Math]::Min([int64]65536, $fsCab.Length)
                $bCab = New-Object byte[] $rLen
                $null = $fsCab.Read($bCab, 0, $rLen)
                $fsCab.Dispose()
                $txtCab = [System.Text.Encoding]::GetEncoding("iso-8859-1").GetString($bCab)
                $mCab = [regex]::Matches($txtCab, '(?<![0-9\.])(10\.0\.(?:10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.\d+|6\.3\.9600\.\d+|6\.1\.7601\.\d+)(?![0-9\.])')
                if ($mCab.Count -gt 0) { $cabBuild = $mCab[0].Groups[1].Value }
            } catch { $null = $_ }
            return [pscustomobject]@{
                Path          = $effDir
                SubfolderName = $subLabel
                Valid         = $true
                IsCab         = $true
                Build         = if ($cabBuild) { $cabBuild } else { "CAB" }
                Languages     = @("Neutral (All)")
                HasHostLang   = $true
                DirCount      = 0
            }
        }
        $dirs = @(Get-ChildItem -LiteralPath $effDir -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^(?i)(amd64_|x86_|wow64_|msil_)' })
        if ($dirs.Count -lt 100) { return $null }
        $langs = @()
        $builds = @()
        foreach ($dn in $dirs.Name) {
            if ($dn -match '_(\d+\.\d+\.(?:7601|9600|10240|14393|15063|16299|17134|17763|18362|18363|1904[1-5]|20348|22000|22621|22631|22635|26100|26200|26300)\.\d+)_') {
                $builds += $matches[1]
            }
            if ($dn -match '\.resources_.*_([a-z]{2}-[a-z]{2})_[0-9a-f]{16}$') {
                $parts = $matches[1].Split('-')
                $langs += "$($parts[0].ToLower())-$($parts[1].ToUpper())"
            }
        }
        $uLangs = @($langs | Select-Object -Unique | Sort-Object)
        $uBuilds = @($builds | Select-Object -Unique | Sort-Object -Descending)
        $metaFile = Join-Path $effDir "sxs_metadata.json"
        if (Test-Path -LiteralPath $metaFile -ErrorAction SilentlyContinue) {
            try {
                $metaObj = Get-Content -LiteralPath $metaFile -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($metaObj.Builds) {
                    $uBuilds = @((@($metaObj.Builds) + $uBuilds) | Select-Object -Unique)
                }
                if ($metaObj.Languages) {
                    $uLangs = @((@($metaObj.Languages) + $uLangs) | Select-Object -Unique | Sort-Object)
                }
            } catch { $null = $_ }
        }
        $fShortBld = ""
        $fLangRaw  = ""
        if ($parentLeaf -match '^sxs-([a-zA-Z0-9\+\-_]+)$' -and $folderLeaf -match '^(\d+\.\d+)$') {
            $fLangRaw  = $matches[1]
            $fShortBld = $folderLeaf
        } elseif ($folderLeaf -match '^(\d+\.\d+)_([a-zA-Z0-9\+\-]+)$') {
            $fShortBld = $matches[1]
            $fLangRaw  = $matches[2]
        }
        if ($fShortBld) {
            $fFullBld = if ($fShortBld -match '^7601\.') { "6.1.$fShortBld" } elseif ($fShortBld -match '^9600\.') { "6.3.$fShortBld" } else { "10.0.$fShortBld" }
            if ($uBuilds -notcontains $fFullBld) {
                $uBuilds = @($fFullBld) + $uBuilds
            }
        }
        if ($fLangRaw -and $fLangRaw -notmatch '^(?i)neutral$') {
            foreach ($fl in ($fLangRaw -split '\+')) {
                if ($fl -match '^([a-zA-Z]{2})[-_]([a-zA-Z]{2})$') {
                    $normFl = "$($matches[1].ToLower())-$($matches[2].ToUpper())"
                    if ($uLangs -notcontains $normFl) { $uLangs += $normFl }
                }
            }
        }
        $hasHost = ($uLangs -contains $hostUiLang)
        return [pscustomobject]@{
            Path          = $effDir
            SubfolderName = $subLabel
            Valid         = ($dirs.Count -ge 500)
            IsCab         = $false
            Build         = if ($uBuilds.Count -gt 0) { $uBuilds[0] } else { "Unknown" }
            Languages     = $uLangs
            HasHostLang   = $hasHost
            DirCount      = $dirs.Count
        }
    }

    $inspectedList = @()
    foreach ($cand in ($sxsCandidates | Select-Object -Unique)) {
        $info = & $inspectSxsCandidate $cand
        if ($info -and $info.Valid) {
            $compat35 = if (Get-Command Test-SPSxsBuildCompatibility -ErrorAction SilentlyContinue) {
                Test-SPSxsBuildCompatibility -OsCode $hostOsFolder -SxsBuild $info.Build -HostOsBuild $osBuild35 -CheckHostBuild
            } else {
                [PSCustomObject]@{ IsCompatible = $true; Reason = "" }
            }
            $info | Add-Member -NotePropertyName IsBuildCompatible -NotePropertyValue ([bool]$compat35.IsCompatible) -Force
            $info | Add-Member -NotePropertyName BuildMismatchReason -NotePropertyValue ([string]$compat35.Reason) -Force
            $inspectedList += $info
        }
    }
    $compatibleList = @($inspectedList | Where-Object { $_.IsBuildCompatible })
    if ($compatibleList.Count -eq 0 -and $inspectedList.Count -gt 0) {
        $mismatchInfo = $inspectedList[0]
        $errMsg = "[SXS] Build mismatch! SxS package in '$($mismatchInfo.Path)' has build '$($mismatchInfo.Build)', which is incompatible with host OS $hostOsFolder (Build $osBuild35): $($mismatchInfo.BuildMismatchReason)"
        Write-InstallLog $errMsg "Error"
        throw $errMsg
    }
    # Prefer compatible candidate that has the host OS UI language
    $bestSxsInfo = $compatibleList | Where-Object { $_.HasHostLang } | Select-Object -First 1
    if (-not $bestSxsInfo) {
        $bestSxsInfo = $compatibleList | Select-Object -First 1
    }
    $validSxs = if ($bestSxsInfo) { $bestSxsInfo.Path } else { $null }
    if ($bestSxsInfo) {
        $langStr = if ($bestSxsInfo.Languages.Count -gt 0) { $bestSxsInfo.Languages -join ", " } else { "None" }
        Write-InstallLog "[SXS] Detected SxS source ($winDlFolder): Path='$validSxs' | Subfolder='$($bestSxsInfo.SubfolderName)' | Build=$($bestSxsInfo.Build) | Languages=[$langStr] | Directories=$($bestSxsInfo.DirCount)" "Info"
        if (-not $bestSxsInfo.HasHostLang) {
            Write-InstallLog "[SXS] WARNING: SxS source '$validSxs' has languages [$langStr], but is missing the Windows UI language ($hostUiLang)! .NET 3.5 installation may fail with error 0x800f081f." "Warning"
        }
    } elseif ($sxsProf35 -and [string]$sxsProf35.sxsMode -eq "builtIn") {
        Write-InstallLog "[SXS] $hostOsFolder includes .NET Framework 3.5.1 in the base WinSxS store; enabling NetFx3 without external /Source." "Info"
    }

    $installedNet35 = $false
    if ($validSxs -and (Test-IsNetworkPath $validSxs)) {
        try {
            $subLeaf = Split-Path -Leaf $validSxs
            $parentDir = Split-Path -Parent $validSxs
            $parentLeaf = if ($parentDir) { Split-Path -Leaf $parentDir } else { "" }
            $relSub = if ($parentLeaf -match '^sxs-') {
                "$winDlFolder\$parentLeaf\$subLeaf"
            } elseif ($subLeaf -and $subLeaf -notmatch '^(?i)(windows-2012r2|windows-2016|windows-2019|windows-2022|windows-2025|windows-7sp1|windows-81|windows-10|windows-11|windows-client|WS2012R2|WS2016|WS2019|WS2022|WS2025|WIN7SP1|WIN81|WIN10|WIN11|sxs)$') {
                "$winDlFolder\$subLeaf"
            } else {
                "$winDlFolder\sxs-neutral"
            }
            $localSxs = if ($script:LocalDlDir -and -not (Test-IsNetworkPath $script:LocalDlDir)) {
                Join-Path $script:LocalDlDir $relSub
            } elseif ($ScriptDir -and -not (Test-IsNetworkPath $ScriptDir)) {
                Join-Path $ScriptDir "DL\$relSub"
            } else {
                Join-Path $env:TEMP ("sxs_" + ($relSub -replace '\\', '_'))
            }
            if (-not (Test-Path $localSxs)) { New-Item -ItemType Directory -Path $localSxs -Force | Out-Null }
            Write-InstallLog "Synchronizing SxS source files from network share to local directory: $localSxs..." "Info"
            $pRobo = Start-Process -FilePath "robocopy.exe" -ArgumentList "`"$validSxs`" `"$localSxs`" /E /XO /MT:16 /R:2 /W:1 /NFL /NDL /NJH /NJS" -WindowStyle Hidden -PassThru
            try { $null = $pRobo.Handle } catch { $null = $_ }
            Wait-SPProcessResponsive -Process $pRobo
            if ($pRobo.ExitCode -ge 8) {
                Copy-Item -Path (Join-Path $validSxs "*") -Destination $localSxs -Recurse -Force -ErrorAction Stop
            }
            $validSxs = $localSxs
        } catch {
            Write-InstallLog "Failed to copy SxS locally: $($_.Exception.Message)" "Warning"
        }
    }
    $task35Label = Get-SPUiString -Key "SubTaskEnableNet35" -Fallback "Enabling .NET Framework 3.5"
    if ($validSxs) {
        try {
            Write-InstallLog "Enabling .NET 3.5 via DISM (/LimitAccess) from source: $validSxs..." "Info"
            $cbsMon35 = New-CbsLogMonitorState -TaskLabel $task35Label
            $dismOut35 = Join-Path $env:TEMP ("dism_net35_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + ".log")
            $dismArgs = "/Online /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:`"$validSxs`" /NoRestart /English"
            $pDism = Start-Process -FilePath "dism.exe" -ArgumentList $dismArgs -RedirectStandardOutput $dismOut35 -PassThru -WindowStyle Hidden
            try { $null = $pDism.Handle } catch { $null = $_ }
            $lastPct35 = -1
            while (-not $pDism.HasExited) {
                if (Test-Path -LiteralPath $dismOut35) {
                    try {
                        $raw35 = Get-Content -LiteralPath $dismOut35 -Raw -ErrorAction SilentlyContinue
                        if ($raw35) {
                            $m35 = [regex]::Matches($raw35, '(\d{1,3})[.,]\d+%')
                            if ($m35.Count -gt 0) {
                                $curPct = [int]$m35[$m35.Count - 1].Groups[1].Value
                                if ($curPct -gt $lastPct35) {
                                    $lastPct35 = $curPct
                                    $cbsMon35.Percent = [Math]::Min(99, $curPct)
                                    $cbsMon35.StageMax = [Math]::Min(99, $curPct + 4)
                                    $cbsMon35.StageText = "DISM Enable-Feature NetFx3: $curPct%"
                                    if ($curPct % 10 -eq 0 -or $curPct -eq 100) {
                                        Write-InstallLog "[DISM] Enabling .NET Framework 3.5: $curPct%" "Info"
                                        $cbsMon35.LastLogTime = [datetime]::Now
                                    }
                                }
                            }
                        }
                    } catch { $null = $_ }
                }
                Update-CbsLogMonitor -State $cbsMon35
                Wait-SPGuiResponsive -Milliseconds 250
            }
            try { $pDism.WaitForExit() } catch { $null = $_ }
            Update-CbsLogMonitor -State $cbsMon35
            $finalRaw35 = if (Test-Path -LiteralPath $dismOut35) { Get-Content -LiteralPath $dismOut35 -Raw -ErrorAction SilentlyContinue } else { "" }
            Remove-Item -LiteralPath $dismOut35 -Force -ErrorAction SilentlyContinue
            $dism35Code = $pDism.ExitCode
            if ($null -eq $dism35Code -and $finalRaw35 -match '(?i)The operation completed successfully') {
                $dism35Code = if ($finalRaw35 -match '(?i)restart this computer') { 3010 } else { 0 }
            }
            if ($dism35Code -eq 3010) {
                Set-PendingRebootMarker -Reason ".NET Framework 3.5 (DISM 3010)"
            }
            if ($null -ne $dism35Code -and $dism35Code -in @(0, 3010)) {
                $done35Fmt = Get-SPUiString -Key "SubStatusCompletedCodeFmt" -Fallback "Completed: {0} (Code: {1})"
                if ($script:GUIController) { $script:GUIController.SetSubProgress(100, [string]::Format($done35Fmt, ".NET Framework 3.5", $dism35Code)) }
                $installedNet35 = $true
            }
        }
        catch {
            Write-InstallLog "DISM with source ${validSxs}: $($_.Exception.Message)" "Warning"
        }
    }
    $resolvedNetFxKbs = @()
    if (-not $installedNet35 -and $validSxs) {
        try {
            $cbsLogPath35 = Join-Path $env:WINDIR "Logs\CBS\CBS.log"
            if (Test-Path -LiteralPath $cbsLogPath35) {
                $cbsTail35 = Get-Content -LiteralPath $cbsLogPath35 -Tail 5000 -ErrorAction SilentlyContinue
                $kbSet35 = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                foreach ($cbsLn in @($cbsTail35)) {
                    if ($cbsLn -match 'watchlist planning:\s*Package[^\r\n]*?(KB\d{6,8})[^\r\n]*?current state:\s*Resolved' -or
                        $cbsLn -match 'Failed to (?:find|get)[^\r\n]*?Package[^\r\n]*?(KB\d{6,8})') {
                        [void]$kbSet35.Add($matches[1].ToUpperInvariant())
                    }
                }
                $resolvedNetFxKbs = @($kbSet35)
            }
            if ($resolvedNetFxKbs.Count -gt 0) {
                Write-InstallLog "[SXS] Detected payload-less .NET 3.5 update package(s) in CBS ($($resolvedNetFxKbs -join ', ')). Checking local update repository for CAB payloads..." "Info"
                $updSearchDirs = @(
                    (Resolve-InstallPath "DL\$winDlFolder\updates"),
                    (Join-Path $ScriptDir "DL\$winDlFolder\updates")
                )
                if ($script:LocalDlDir) { $updSearchDirs += (Join-Path $script:LocalDlDir "$winDlFolder\updates") }
                if ($script:NetworkSourceRoot) { $updSearchDirs += (Join-Path $script:NetworkSourceRoot "DL\$winDlFolder\updates") }
                $updSearchDirs = @($updSearchDirs | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique)

                $tmpKbOverlayRoot = Join-Path $env:TEMP ("netfx3_kb_sxs_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
                $extraSourceArgs = @()
                try {
                    foreach ($kbId35 in $resolvedNetFxKbs) {
                        $kbPkgFile = $null
                        foreach ($uDir35 in $updSearchDirs) {
                            $kbPkgFile = Get-ChildItem -LiteralPath $uDir35 -File -ErrorAction SilentlyContinue |
                                Where-Object { $_.Name -match "(?i)\b$([regex]::Escape($kbId35))\b" -and $_.Extension -in @('.msu', '.cab') } |
                                Select-Object -First 1
                            if ($kbPkgFile) { break }
                        }
                        if ($kbPkgFile) {
                            Write-InstallLog "[SXS] Expanding local update payload $($kbPkgFile.Name) for $kbId35..." "Info"
                            $kbWorkDir = Join-Path $tmpKbOverlayRoot $kbId35
                            $kbCabDir = Join-Path $kbWorkDir "cab"
                            New-Item -ItemType Directory -Path $kbCabDir -Force | Out-Null
                            if ($kbPkgFile.Extension -ieq ".msu") {
                                & "$env:WINDIR\System32\expand.exe" -F:* $kbPkgFile.FullName $kbWorkDir | Out-Null
                                $innerKbCab = Get-ChildItem -LiteralPath $kbWorkDir -Filter "*.cab" -File -ErrorAction SilentlyContinue |
                                    Where-Object { $_.Name -notmatch '(?i)WSUSSCAN' } |
                                    Sort-Object Length -Descending |
                                    Select-Object -First 1
                                if ($innerKbCab) {
                                    & "$env:WINDIR\System32\expand.exe" -F:* $innerKbCab.FullName $kbCabDir | Out-Null
                                }
                            } else {
                                & "$env:WINDIR\System32\expand.exe" -F:* $kbPkgFile.FullName $kbCabDir | Out-Null
                            }
                            if (@(Get-ChildItem -LiteralPath $kbCabDir -ErrorAction SilentlyContinue).Count -gt 0) {
                                $extraSourceArgs += "/Source:`"$kbCabDir`""
                            }
                        }
                    }
                    if ($extraSourceArgs.Count -gt 0) {
                        Write-InstallLog "[SXS] Re-running DISM NetFx3 enable with supplemental KB source(s) ($($extraSourceArgs.Count))..." "Info"
                        $cbsMon35Kb = New-CbsLogMonitorState -TaskLabel "$task35Label (KB SxS)"
                        $dismKbArgs = "/Online /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:`"$validSxs`" " + ($extraSourceArgs -join " ") + " /NoRestart /English"
                        $pDismKb = Start-Process -FilePath "dism.exe" -ArgumentList $dismKbArgs -PassThru -WindowStyle Hidden
                        while (-not $pDismKb.HasExited) {
                            Update-CbsLogMonitor -State $cbsMon35Kb
                            Wait-SPGuiResponsive -Milliseconds 250
                        }
                        Update-CbsLogMonitor -State $cbsMon35Kb
                        if ($pDismKb.ExitCode -eq 3010) {
                            Set-PendingRebootMarker -Reason ".NET Framework 3.5 (DISM KB SxS 3010)"
                        }
                        if ($pDismKb.ExitCode -in @(0, 3010)) {
                            $installedNet35 = $true
                        }
                    }
                } finally {
                    Remove-Item -LiteralPath $tmpKbOverlayRoot -Recurse -Force -ErrorAction SilentlyContinue
                }
            }
        } catch {
            Write-InstallLog "[SXS] Supplemental KB SxS recovery warning: $($_.Exception.Message)" "Warning"
        }
    }
    if (-not $installedNet35) {
        try {
            Write-InstallLog "Enabling .NET 3.5 (standard DISM installation)..." "Info"
            $cbsMon35Std = New-CbsLogMonitorState -TaskLabel $task35Label
            $wuaStartedFor35 = $false
            try {
                $wuaSvc35 = Get-Service -Name "wuauserv" -ErrorAction SilentlyContinue
                if ($wuaSvc35 -and $wuaSvc35.Status -ne 'Running') {
                    Start-Service -Name "wuauserv" -ErrorAction SilentlyContinue
                    $wuaStartedFor35 = $true
                }
            } catch { $null = $_ }
            $dismArgs = if ($osBuild35 -le 7601) {
                "/Online /Enable-Feature /FeatureName:NetFx3 /NoRestart /English"
            } elseif ($validSxs) {
                "/Online /Enable-Feature /FeatureName:NetFx3 /All /Source:`"$validSxs`" /NoRestart /English"
            } else {
                "/Online /Enable-Feature /FeatureName:NetFx3 /All /NoRestart /English"
            }
            $pDism = Start-Process -FilePath "dism.exe" -ArgumentList $dismArgs -PassThru -WindowStyle Hidden
            while (-not $pDism.HasExited) {
                Update-CbsLogMonitor -State $cbsMon35Std
                Wait-SPGuiResponsive -Milliseconds 250
            }
            Update-CbsLogMonitor -State $cbsMon35Std
            if ($wuaStartedFor35) {
                Stop-WindowsUpdateService
            }
            if ($pDism.ExitCode -eq 3010) {
                Set-PendingRebootMarker -Reason ".NET Framework 3.5 (DISM 3010)"
            }
            if ($pDism.ExitCode -in @(0, 3010)) {
                $installedNet35 = $true
            }
        }
        catch {
            Write-InstallLog "DISM standard .NET 3.5 enable failed: $($_.Exception.Message)" "Warning"
        }
    }
    if (-not $installedNet35 -and $validSxs -and $resolvedNetFxKbs.Count -gt 0) {
        try {
            Write-InstallLog "[SXS] Applying offline KB3005628 recovery for payload-less .NET 3.5 update(s): $($resolvedNetFxKbs -join ', ')..." "Warning"
            $pkgOut35 = & "$env:WINDIR\System32\dism.exe" /Online /Get-Packages /English 2>$null
            $removedAny35 = $false
            foreach ($kbIdRem in $resolvedNetFxKbs) {
                foreach ($pkgLn in @($pkgOut35)) {
                    if ($pkgLn -match 'Package Identity\s*:\s*(Package_for_' + [regex]::Escape($kbIdRem) + '~[^\s]+)' -and $pkgLn -notmatch '(?i)RollupFix') {
                        $pkgIdentRem = $matches[1].Trim()
                        Write-InstallLog "[SXS] Removing payload-less .NET 3.5 update package $pkgIdentRem to unblock NetFx3 staging..." "Info"
                        $pRem35 = Start-Process -FilePath "dism.exe" -ArgumentList "/Online /Remove-Package /PackageName:$pkgIdentRem /NoRestart /English" -PassThru -WindowStyle Hidden
                        Wait-SPProcessResponsive -Process $pRem35
                        if ($pRem35.ExitCode -in @(0, 3010)) {
                            $removedAny35 = $true
                            if ($pRem35.ExitCode -eq 3010) {
                                Set-PendingRebootMarker -Reason "Removed blocking NetFx3 update $kbIdRem (3010)"
                            }
                        }
                    }
                }
            }
            if ($removedAny35) {
                $cbsMon35Retry = New-CbsLogMonitorState -TaskLabel $task35Label
                $pDismRetry35 = Start-Process -FilePath "dism.exe" -ArgumentList "/Online /Enable-Feature /FeatureName:NetFx3 /All /LimitAccess /Source:`"$validSxs`" /NoRestart /English" -PassThru -WindowStyle Hidden
                while (-not $pDismRetry35.HasExited) {
                    Update-CbsLogMonitor -State $cbsMon35Retry
                    Wait-SPGuiResponsive -Milliseconds 250
                }
                Update-CbsLogMonitor -State $cbsMon35Retry
                if ($pDismRetry35.ExitCode -eq 3010) {
                    Set-PendingRebootMarker -Reason ".NET Framework 3.5 (DISM post-KB3005628 3010)"
                }
                if ($pDismRetry35.ExitCode -in @(0, 3010)) {
                    $installedNet35 = $true
                }
            }
        } catch {
            Write-InstallLog "[SXS] Offline KB3005628 recovery failed: $($_.Exception.Message)" "Warning"
        }
    }
    if (-not $installedNet35 -and (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue)) {
        Write-InstallLog "Enabling .NET 3.5 via out-of-process Install-WindowsFeature..." "Info"
        $cbsMon35Wf = New-CbsLogMonitorState -TaskLabel $task35Label
        $srcPart = if ($validSxs) { "-Source '$($validSxs -replace "'","''")'" } else { "" }
        $psCmd35 = "`$res = Install-WindowsFeature -Name 'Net-Framework-Core' $srcPart -IncludeManagementTools -ErrorAction Stop; if (-not `$res.Success) { exit 1 }; if (`$res.RestartNeeded -eq 'Yes') { exit 3010 }; exit 0"
        $pFeat35 = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", $psCmd35) -WindowStyle Hidden -PassThru
        while (-not $pFeat35.HasExited) {
            Update-CbsLogMonitor -State $cbsMon35Wf
            Wait-SPGuiResponsive -Milliseconds 250
        }
        Update-CbsLogMonitor -State $cbsMon35Wf
        if ($pFeat35.ExitCode -eq 3010) {
            Set-PendingRebootMarker -Reason ".NET Framework 3.5 (RestartNeeded)"
        }
        if ($pFeat35.ExitCode -in @(0, 3010)) {
            $installedNet35 = $true
        }
    }

    if ($installedNet35) {
        try {
            if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
                New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            [System.IO.File]::WriteAllText((Join-Path $StateDir "netfx35_reapply_dotnet_cu.flag"), [datetime]::UtcNow.ToString("o"), [System.Text.Encoding]::UTF8)
        } catch { $null = $_ }
        $script:CachedWinFeatures = $null
        $script:CachedHotFixSet = $null
        $script:CachedCbsTimestamps = $null
        if ($script:GUIController) { $script:GUIController.SetSubProgress(100.0, "Completed: $task35Label") }
        Write-InstallLog "Successfully enabled .NET Framework 3.5 feature (flagged .NET 3.5 update verification/re-apply)." "Success"
        return $true
    }
    throw "Failed to enable .NET Framework 3.5 feature."
}

function Invoke-InstallNetFramework48 {
    $regKey = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction SilentlyContinue
    $ndpRelease = if ($regKey -and ($regKey.PSObject.Properties['Release'])) { [int]$regKey.Release } else { 0 }
    if ($ndpRelease -ge 528040) {
        Write-InstallLog ".NET Framework 4.8 is already installed in the system." "Success"
        return $true
    }

    if ($isWS2012R2) {
        $msuNet48 = Resolve-MsuPath -FileName "Windows8.1-KB4486105-x64.msu" -HotfixId "KB4486105"
        if (Test-Path $msuNet48) {
            return (Install-SingleMsu -MsuFile "Windows8.1-KB4486105-x64.msu" -HotfixId "KB4486105" -Name ".NET Framework 4.8 (KB4486105)")
        }
    }

    $exeNet48 = Get-DlFile "NDP48-x86-x64-AllOS-ENU.exe"
    if (Test-Path $exeNet48) {
        Write-InstallLog "Installing .NET Framework 4.8 (NDP48)..." "Info"
        $ndp48Label = ".NET Framework 4.8 (NDP48)"
        $runNet48 = $exeNet48
        $basePct48 = 2.0
        if (Test-IsNetworkPath $exeNet48) {
            $runNet48 = Copy-NetworkFileToLocalInstallDir -SourcePath $exeNet48 -ProgressMinPct 0.0 -ProgressMaxPct 15.0
            $basePct48 = 15.0
        }
        $cbsMon48 = New-CbsLogMonitorState -TaskLabel $ndp48Label
        $t48Start = [datetime]::Now
        $sw48 = [System.Diagnostics.Stopwatch]::StartNew()
        $procNet = Start-Process -FilePath $runNet48 -ArgumentList "/q /norestart" -PassThru
        try { $null = $procNet.Handle } catch { $null = $_ }
        while (-not $procNet.HasExited) {
            Update-CbsLogMonitor -State $cbsMon48
            if ($script:GUIController -and $cbsMon48.Percent -le 0 -and $sw48.ElapsedMilliseconds -ge 500) {
                $sw48.Restart()
                $el48 = ([datetime]::Now - $t48Start).TotalSeconds
                $asym48 = $basePct48 + ((96.0 - $basePct48) * (1.0 - [math]::Exp(-$el48 / 120.0)))
                $elTag48 = if ($el48 -ge 60) { "$([int][math]::Floor($el48 / 60))m $([int]$el48 % 60)s" } else { "$([int]$el48)s" }
                $script:GUIController.SetSubProgress($asym48, "Installing $ndp48Label ($elTag48)...")
            }
            Wait-SPGuiResponsive -Milliseconds 250
        }
        Update-CbsLogMonitor -State $cbsMon48
        if ($procNet.ExitCode -eq 3010) {
            Set-PendingRebootMarker -Reason ".NET Framework 4.8 (ExitCode 3010)"
        }
        if ($procNet.ExitCode -in @(0, 3010)) {
            Remove-SPStagedNetworkFile -StagedPath $runNet48
            if ($script:GUIController) { $script:GUIController.SetSubProgress(100.0, "Completed: $ndp48Label (Code: $($procNet.ExitCode))") }
            Write-InstallLog "Installed .NET Framework 4.8 (Code: $($procNet.ExitCode))." "Success"
            return $true
        }
        throw ".NET Framework 4.8 installer error code: $($procNet.ExitCode)"
    }
    throw "Missing .NET Framework 4.8 installer (Windows8.1-KB4486105-x64.msu or NDP48-x86-x64-AllOS-ENU.exe)."
}

function Invoke-SingleOsRolePackage {
    param([Parameter(Mandatory = $true)][string]$StepKey)
    Stop-WindowsUpdateService
    Sync-WmiLastServiceReadyForCbs

    if ($StepKey -eq "role-adds-dns") {
        $domStPkg = Get-SPHostDomainState
        $adFeatures = if ($domStPkg.IsDomainJoined -and (-not $domStPkg.IsDomainController)) {
            @('RSAT-AD-Tools', 'RSAT-AD-PowerShell', 'RSAT-ADDS')
        } else {
            @('AD-Domain-Services', 'DNS', 'RSAT-AD-Tools', 'RSAT-AD-PowerShell', 'RSAT-ADDS', 'RSAT-DNS-Server')
        }
        if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
            $missingAd = @(Get-WindowsFeature -Name $adFeatures -ErrorAction SilentlyContinue | Where-Object { -not $_.Installed })
            if ($missingAd.Count -eq 0) {
                Write-InstallLog "Active Directory / RSAT roles and features ($($adFeatures -join ', ')) are already installed." "Success"
                return $true
            }
            Write-InstallLog "Installing Active Directory / RSAT roles and features: $($missingAd.Name -join ', ')..." "Info"
            $taskAdLabel = "AD DS, DNS & RSAT Roles"
            $cbsMonAd = New-CbsLogMonitorState -TaskLabel $taskAdLabel
            $missingAdCsv = ($missingAd.Name | ForEach-Object { "'$_'" }) -join ','
            $psCmdAd = "`$res = Install-WindowsFeature -Name @($missingAdCsv) -IncludeManagementTools -ErrorAction Stop; if (-not `$res.Success) { exit 1 }; if (`$res.RestartNeeded -eq 'Yes') { exit 3010 }; exit 0"
            $pFeatAd = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", $psCmdAd) -WindowStyle Hidden -PassThru
            while (-not $pFeatAd.HasExited) {
                Update-CbsLogMonitor -State $cbsMonAd
                Wait-SPGuiResponsive -Milliseconds 250
            }
            Update-CbsLogMonitor -State $cbsMonAd
            if ($pFeatAd.ExitCode -eq 3010) {
                Set-PendingRebootMarker -Reason "AD DS / DNS / RSAT Roles (RestartNeeded)"
            }
            elseif ($pFeatAd.ExitCode -ne 0) {
                throw "Failed to install AD-Domain-Services / DNS / RSAT roles (ExitCode: $($pFeatAd.ExitCode))."
            }
            $script:CachedWinFeatures = $null
            $script:CachedHotFixSet = $null
            $script:CachedCbsTimestamps = $null
            if ($initOsBuild -le 14393) {
                try {
                    if (-not (Test-Path -LiteralPath $StateDir -ErrorAction SilentlyContinue)) {
                        New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
                    }
                    [System.IO.File]::WriteAllText((Join-Path $StateDir "adds_reapply_os_rollup.flag"), [datetime]::UtcNow.ToString("o"), [System.Text.Encoding]::UTF8)
                } catch { $null = $_ }
            }
            if ($script:GUIController) { $script:GUIController.SetSubProgress(100, "Completed: $taskAdLabel") }
            Write-InstallLog "Installed Active Directory Domain Services (AD DS), DNS Server, and RSAT tools." "Success"
        }
        return $true
    }

    $targetOsKey = if ($script:PipelineTargetOs) { $script:PipelineTargetOs } elseif ($initOsCode) { $initOsCode } elseif ($initOsBuild -ge 26100) { 'WS2025' } elseif ($initOsBuild -ge 20348) { 'WS2022' } elseif ($isWS2019) { 'WS2019' } elseif ($isWS2016) { 'WS2016' } else { 'WS2012R2' }
    $pkg = $null
    if (Get-Command Get-SPOsRolePackageDefinitions -ErrorAction SilentlyContinue) {
        $pkg = @(Get-SPOsRolePackageDefinitions -OsCode $targetOsKey -EditionCode (Get-ActiveSpEdition) | Where-Object { $_.Key -eq $StepKey }) | Select-Object -First 1
    }
    if (-not $pkg) {
        Write-InstallLog "Role package definition '$StepKey' is not applicable to $targetOsKey. Skipping." "Info"
        return $true
    }

    $pkgTitle = if ($script:CurrentSelectedLanguage -like "pl*") { $pkg.NamePl } else { $pkg.NameEn }
    $roles = @($pkg.WindowsFeatures)
    $dismFeatures = @($pkg.DismFeatures)

    if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
        $featuresCheck = Get-WindowsFeature -Name $roles -ErrorAction SilentlyContinue
        $missingRoles = @($featuresCheck | Where-Object { -not $_.Installed })
        if ($missingRoles.Count -eq 0) {
            Write-InstallLog "Role package '$pkgTitle' ($($roles -join ', ')) is already installed." "Success"
            return $true
        }
        Write-InstallLog "Installing role package '$pkgTitle' - missing features ($($missingRoles.Count)): $($missingRoles.Name -join ', ')..." "Info"
    } else {
        Write-InstallLog "Installing role package '$pkgTitle' via DISM..." "Info"
    }

    $cbsMonPkg = New-CbsLogMonitorState -TaskLabel $pkgTitle
    $dismPkgCode = $null
    if ($dismFeatures.Count -gt 0) {
        $dismPkgOut = Join-Path $env:TEMP ("dism_" + ($StepKey -replace '[^a-zA-Z0-9_-]', '_') + "_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + ".log")
        $dismCommonTail = if ($initOsBuild -le 7601) { @("/NoRestart", "/English") } else { @("/All", "/NoRestart", "/English") }
        $dismArgs = @("/Online", "/Enable-Feature") + ($dismFeatures | ForEach-Object { "/FeatureName:$_" }) + $dismCommonTail
        Write-InstallLog "[DISM] Enabling $($dismFeatures.Count) features for '$pkgTitle': $($dismFeatures -join ', ')..." "Info"
        $procDism = Start-Process -FilePath "dism.exe" -ArgumentList $dismArgs -RedirectStandardOutput $dismPkgOut -WindowStyle Hidden -PassThru
        $lastPctPkg = -1
        while (-not $procDism.HasExited) {
            if (Test-Path -LiteralPath $dismPkgOut) {
                try {
                    $rawPkg = Get-Content -LiteralPath $dismPkgOut -Raw -ErrorAction SilentlyContinue
                    if ($rawPkg) {
                        $mPkg = [regex]::Matches($rawPkg, '(\d{1,3})[.,]\d+%')
                        if ($mPkg.Count -gt 0) {
                            $curPct = [int]$mPkg[$mPkg.Count - 1].Groups[1].Value
                            if ($curPct -gt $lastPctPkg) {
                                $lastPctPkg = $curPct
                                $cbsMonPkg.Percent = [Math]::Min(99, $curPct)
                                $cbsMonPkg.StageMax = [Math]::Min(99, $curPct + 4)
                                $cbsMonPkg.StageText = "DISM ($pkgTitle): $curPct%"
                                if ($curPct % 20 -eq 0 -or $curPct -eq 100) {
                                    Write-InstallLog "[DISM] $pkgTitle progress: $curPct%" "Info"
                                    $cbsMonPkg.LastLogTime = [datetime]::Now
                                }
                            }
                        }
                    }
                } catch { $null = $_ }
            }
            Update-CbsLogMonitor -State $cbsMonPkg
            Wait-SPGuiResponsive -Milliseconds 250
        }
        try { $procDism.WaitForExit() } catch { $null = $_ }
        Update-CbsLogMonitor -State $cbsMonPkg
        $finalRawPkg = if (Test-Path -LiteralPath $dismPkgOut) { Get-Content -LiteralPath $dismPkgOut -Raw -ErrorAction SilentlyContinue } else { "" }
        Remove-Item -LiteralPath $dismPkgOut -Force -ErrorAction SilentlyContinue
        $dismPkgCode = $procDism.ExitCode
        if ($null -eq $dismPkgCode -and $finalRawPkg -match '(?i)The operation completed successfully') {
            $dismPkgCode = if ($finalRawPkg -match '(?i)restart this computer') { 3010 } else { 0 }
        }

        if ($dismPkgCode -eq 3010) {
            Set-PendingRebootMarker -Reason "$pkgTitle (DISM 3010)"
        }
        if ($null -ne $dismPkgCode -and $dismPkgCode -in @(0, 3010)) {
            if ($initOsBuild -le 7601 -and (Get-ActiveSpEdition) -notin @("SPF2010", "SPS2010")) {
                $fx4Dir = "$env:windir\Microsoft.NET\Framework64\v4.0.30319"
                if ($StepKey -eq "role-iis-appdev" -and (Test-Path -LiteralPath "$fx4Dir\aspnet_regiis.exe")) {
                    Write-InstallLog "[IIS 7.5] Registering ASP.NET v4.0 (aspnet_regiis.exe -i -enable) on Windows 7 SP1..." "Info"
                    $pAsp = Start-Process -FilePath "$fx4Dir\aspnet_regiis.exe" -ArgumentList "-i -enable" -WindowStyle Hidden -PassThru
                    Wait-SPProcessResponsive -Process $pAsp
                }
                elseif ($StepKey -eq "role-wcf-activation") {
                    if (Test-Path -LiteralPath "$fx4Dir\ServiceModelReg.exe") {
                        Write-InstallLog "[IIS 7.5] Registering WCF v4.0 activation handlers (ServiceModelReg.exe -ia) on Windows 7 SP1..." "Info"
                        $pWcf = Start-Process -FilePath "$fx4Dir\ServiceModelReg.exe" -ArgumentList "-ia" -WindowStyle Hidden -PassThru
                        Wait-SPProcessResponsive -Process $pWcf
                    }
                    if (Test-Path -LiteralPath "$fx4Dir\aspnet_regiis.exe") {
                        Write-InstallLog "[IIS 7.5] Repairing WCF v3.0/v4.0 runtimeVersion preconditions (aspnet_regiis.exe -iru, KB2015129) on Windows 7 SP1..." "Info"
                        $pAspIru = Start-Process -FilePath "$fx4Dir\aspnet_regiis.exe" -ArgumentList "-iru" -WindowStyle Hidden -PassThru
                        Wait-SPProcessResponsive -Process $pAspIru
                    }
                }
            }
            $doneFmt = Get-SPUiString -Key "SubStatusCompletedCodeFmt" -Fallback "Completed: {0} (Code: {1})"
            if ($script:GUIController) { $script:GUIController.SetSubProgress(100, [string]::Format($doneFmt, $pkgTitle, $dismPkgCode)) }
            $script:CachedWinFeatures = $null
            Write-InstallLog "Installed role package '$pkgTitle' via DISM (Code: $dismPkgCode)." "Success"
            return $true
        }
        Write-InstallLog "[DISM] dism.exe exited with code $dismPkgCode for '$pkgTitle'. Falling back to Install-WindowsFeature..." "Warning"
    }

    if (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue) {
        $featuresCheck = Get-WindowsFeature -Name $roles -ErrorAction SilentlyContinue
        $missingRoles = @($featuresCheck | Where-Object { -not $_.Installed })
        if ($missingRoles.Count -gt 0) {
            $missingCsv = ($missingRoles.Name | ForEach-Object { "'$_'" }) -join ','
            Write-InstallLog "Installing missing features for '$pkgTitle' via Install-WindowsFeature: $($missingRoles.Name -join ', ')..." "Info"
            $psCmd = "`$res = Install-WindowsFeature -Name @($missingCsv) -IncludeManagementTools -ErrorAction Stop; if (-not `$res.Success) { exit 1 }; if (`$res.RestartNeeded -eq 'Yes') { exit 3010 }; exit 0"
            $pFeat = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", $psCmd) -WindowStyle Hidden -PassThru
            while (-not $pFeat.HasExited) {
                Update-CbsLogMonitor -State $cbsMonPkg
                Wait-SPGuiResponsive -Milliseconds 250
            }
            try { $pFeat.WaitForExit() } catch { $null = $_ }
            if ($pFeat.ExitCode -eq 3010) {
                Set-PendingRebootMarker -Reason "$pkgTitle (RestartNeeded)"
            }
            elseif ($null -ne $pFeat.ExitCode -and $pFeat.ExitCode -ne 0) {
                throw "Failed to install role package '$pkgTitle' (ExitCode: $($pFeat.ExitCode))."
            }
        }
        $script:CachedWinFeatures = $null
        if ($script:GUIController) { $script:GUIController.SetSubProgress(100, "Completed: $pkgTitle") }
        Write-InstallLog "Installed role package '$pkgTitle' successfully." "Success"
    } elseif ($null -ne $dismPkgCode -and $dismPkgCode -notin @(0, 3010)) {
        throw "Failed to install role package '$pkgTitle' via DISM (ExitCode: $dismPkgCode)."
    }
    return $true
}

function Invoke-InstallRolesAndFeatures {
    Stop-WindowsUpdateService
    Sync-WmiLastServiceReadyForCbs
    Write-InstallLog "Installing IIS, WAS, WCF, Application Server, and Media Foundation roles and features..." "Info"
    $roles = @()
    if ($isWS2012R2) {
        $roles += @(
            'Application-Server', 'AS-NET-Framework', 'AS-WAS-Support', 'AS-TCP-Port-Sharing',
            'AS-Web-Support', 'AS-Named-Pipes', 'AS-HTTP-Activation', 'AS-TCP-Activation'
        )
    }
    $roles += @(
        'Web-Server', 'Web-WebServer',
        'Web-Common-Http', 'Web-Static-Content', 'Web-Default-Doc', 'Web-Dir-Browsing',
        'Web-Http-Errors', 'Web-Http-Redirect', 'Web-App-Dev', 'Web-Asp-Net', 'Web-Asp-Net45', 'Web-Net-Ext',
        'Web-Net-Ext45', 'Web-ISAPI-Ext', 'Web-ISAPI-Filter', 'Web-Health',
        'Web-Http-Logging', 'Web-Log-Libraries', 'Web-Request-Monitor', 'Web-Http-Tracing',
        'Web-Security', 'Web-Basic-Auth', 'Web-Windows-Auth', 'Web-Filtering',
        'Web-Digest-Auth', 'Web-Client-Auth', 'Web-Cert-Auth', 'Web-Url-Auth', 'Web-IP-Security',
        'Web-Performance', 'Web-Stat-Compression', 'Web-Dyn-Compression',
        'Web-Mgmt-Tools', 'Web-Mgmt-Console', 'Web-Scripting-Tools', 'Web-Mgmt-Compat', 'Web-Metabase',
        'WAS', 'WAS-Process-Model', 'WAS-NET-Environment', 'WAS-Config-APIs',
        'Windows-Identity-Foundation', 'Server-Media-Foundation',
        'NET-WCF-HTTP-Activation45', 'NET-WCF-TCP-Activation45', 'NET-WCF-Pipe-Activation45'
    )
    $dismFeatures = @()
    if ($isWS2012R2) {
        $dismFeatures += @(
            'Application-Server', 'AS-NET-Framework', 'Application-Server-WAS-Support',
            'Application-Server-TCP-Port-Sharing', 'Application-Server-WebServer-Support',
            'Application-Server-Pipe-Activation', 'Application-Server-HTTP-Activation',
            'Application-Server-TCP-Activation'
        )
    }
    $dismFeatures += @(
        'ServerMediaFoundation',
        'IIS-WebServerRole', 'IIS-WebServer', 'IIS-CommonHttpFeatures', 'IIS-StaticContent',
        'IIS-DefaultDocument', 'IIS-DirectoryBrowsing', 'IIS-HttpErrors', 'IIS-HttpRedirect',
        'IIS-ApplicationDevelopment', 'IIS-ASPNET', 'IIS-ASPNET45', 'IIS-NetFxExtensibility',
        'IIS-NetFxExtensibility45', 'IIS-ISAPIExtensions', 'IIS-ISAPIFilter',
        'IIS-HealthAndDiagnostics', 'IIS-HttpLogging', 'IIS-LoggingLibraries',
        'IIS-RequestMonitor', 'IIS-HttpTracing', 'IIS-Security', 'IIS-BasicAuthentication',
        'IIS-WindowsAuthentication', 'IIS-RequestFiltering', 'IIS-DigestAuthentication',
        'IIS-ClientCertificateMappingAuthentication', 'IIS-IISCertificateMappingAuthentication',
        'IIS-URLAuthorization', 'IIS-IPSecurity', 'IIS-Performance', 'IIS-HttpCompressionStatic',
        'IIS-HttpCompressionDynamic', 'IIS-WebServerManagementTools', 'IIS-ManagementConsole',
        'IIS-ManagementScriptingTools', 'IIS-IIS6ManagementCompatibility', 'IIS-Metabase',
        'IIS-WMICompatibility', 'IIS-LegacyScripts', 'IIS-LegacySnapIn',
        'WAS-WindowsActivationService', 'WAS-ProcessModel', 'WAS-NetFxEnvironment',
        'WAS-ConfigurationAPI', 'Windows-Identity-Foundation', 'WCF-HTTP-Activation45',
        'WCF-TCP-Activation45', 'WCF-Pipe-Activation45', 'WCF-HTTP-Activation',
        'WCF-NonHTTP-Activation'
    )
    if (Get-Command Get-WindowsFeature -ErrorAction SilentlyContinue) {
        $featuresCheck = Get-WindowsFeature -Name $roles -ErrorAction SilentlyContinue
        $missingRoles = @($featuresCheck | Where-Object { -not $_.Installed })
        if ($missingRoles.Count -eq 0) {
            Write-InstallLog "All required IIS/WAS/WCF/Application-Server roles and features are already installed." "Success"
            return $true
        }
        Write-InstallLog "Installing missing roles ($($missingRoles.Count)): $($missingRoles.Name -join ', ')..." "Info"
    }

    $taskRolesLabel = Get-SPUiString -Key "SubTaskInstallRoles" -Fallback "Installing IIS/WAS/WCF/AppServer roles"
    $cbsMonRoles = New-CbsLogMonitorState -TaskLabel $taskRolesLabel
    $dismRolesOut = Join-Path $env:TEMP ("dism_roles_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + ".log")
    $dismArgs = @("/Online", "/Enable-Feature") + ($dismFeatures | ForEach-Object { "/FeatureName:$_" }) + @("/All", "/NoRestart", "/English")
    Write-InstallLog "[DISM] Running dism.exe /Online /Enable-Feature for $($dismFeatures.Count) server features..." "Info"
    $procDism = Start-Process -FilePath "dism.exe" -ArgumentList $dismArgs -RedirectStandardOutput $dismRolesOut -WindowStyle Hidden -PassThru
    $lastPctRoles = -1
    while (-not $procDism.HasExited) {
        if (Test-Path -LiteralPath $dismRolesOut) {
            try {
                $rawRoles = Get-Content -LiteralPath $dismRolesOut -Raw -ErrorAction SilentlyContinue
                if ($rawRoles) {
                    $mRoles = [regex]::Matches($rawRoles, '(\d{1,3})[.,]\d+%')
                    if ($mRoles.Count -gt 0) {
                        $curPct = [int]$mRoles[$mRoles.Count - 1].Groups[1].Value
                        if ($curPct -gt $lastPctRoles) {
                            $lastPctRoles = $curPct
                            $cbsMonRoles.Percent = [Math]::Min(99, $curPct)
                            $cbsMonRoles.StageMax = [Math]::Min(99, $curPct + 4)
                            $cbsMonRoles.StageText = "DISM Enable-Feature (IIS/WAS/WCF/AppServer): $curPct%"
                            if ($curPct % 10 -eq 0 -or $curPct -eq 100) {
                                Write-InstallLog "[DISM] IIS/WAS/WCF/AppServer roles installation progress: $curPct%" "Info"
                                $cbsMonRoles.LastLogTime = [datetime]::Now
                            }
                        }
                    }
                }
            } catch { $null = $_ }
        }
        Update-CbsLogMonitor -State $cbsMonRoles
        Wait-SPGuiResponsive -Milliseconds 250
    }
    try { $procDism.WaitForExit() } catch { $null = $_ }
    Update-CbsLogMonitor -State $cbsMonRoles
    Remove-Item -LiteralPath $dismRolesOut -Force -ErrorAction SilentlyContinue

    if ($procDism.ExitCode -eq 3010) {
        Set-PendingRebootMarker -Reason "IIS/WAS/WCF/AppServer Roles (DISM 3010)"
    }
    if ($procDism.ExitCode -in @(0, 3010)) {
        $doneRolesFmt = Get-SPUiString -Key "SubStatusCompletedCodeFmt" -Fallback "Completed: {0} (Code: {1})"
        if ($script:GUIController) { $script:GUIController.SetSubProgress(100, [string]::Format($doneRolesFmt, $taskRolesLabel, $procDism.ExitCode)) }
        $script:CachedWinFeatures = $null
        Write-InstallLog "Installed all required Windows Server roles and features via DISM (Code: $($procDism.ExitCode))." "Success"
        return $true
    }
    Write-InstallLog "[DISM] dism.exe exited with code $($procDism.ExitCode). Checking remaining roles..." "Warning"
    if (Get-Command Install-WindowsFeature -ErrorAction SilentlyContinue) {
        $featuresCheck = Get-WindowsFeature -Name $roles -ErrorAction SilentlyContinue
        $missingRoles = @($featuresCheck | Where-Object { -not $_.Installed })
        if ($missingRoles.Count -gt 0) {
            $missingCsv = ($missingRoles.Name | ForEach-Object { "'$_'" }) -join ','
            Write-InstallLog "Installing remaining missing roles via out-of-process Install-WindowsFeature: $($missingRoles.Name -join ', ')..." "Info"
            $psCmd = "`$res = Install-WindowsFeature -Name @($missingCsv) -IncludeManagementTools -ErrorAction Stop; if (-not `$res.Success) { exit 1 }; if (`$res.RestartNeeded -eq 'Yes') { exit 3010 }; exit 0"
            $pFeat = Start-Process -FilePath "powershell.exe" -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", $psCmd) -WindowStyle Hidden -PassThru
            while (-not $pFeat.HasExited) {
                Update-CbsLogMonitor -State $cbsMonRoles
                Wait-SPGuiResponsive -Milliseconds 250
            }
            try { $pFeat.WaitForExit() } catch { $null = $_ }
            if ($pFeat.ExitCode -eq 3010) {
                Set-PendingRebootMarker -Reason "IIS/WAS/WCF/AppServer Roles (RestartNeeded)"
            }
            elseif ($pFeat.ExitCode -ne 0) {
                throw "Failed to install all IIS/WAS/WCF/AppServer roles (ExitCode: $($pFeat.ExitCode))."
            }
        }
        $script:CachedWinFeatures = $null
        Write-InstallLog "Installed all required Windows Server roles and features." "Success"
    }
    return $true
}

function Invoke-SinglePrerequisite {
    param([Parameter(Mandatory = $true)][string]$StepKey)
    $activeEd = Get-ActiveSpEdition
    $prereqDir = switch ($activeEd) {
        { $_ -in @("SPF2010", "SPS2010") } { "DL\prerequisities-2010" }
        { $_ -in @("SPF2013", "SPS2013") } { "DL\prerequisities-2013" }
        "SPS2016"                          { "DL\prerequisities-2016" }
        "SPS2019"                          { "DL\prerequisities-2019" }
        "SPSSE"                            { "DL\prerequisities-SE" }
        default                            { "DL\prerequisities-2013" }
    }
    switch ($StepKey) {
        "prereq-sqlncli" {
            $sqlncliFile = Resolve-InstallPath "InstallersUnpacked\sqlncli.msi" "SharePoint_installation\UNPACKED\sqlncli.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" IACCEPTSQLNCLILICENSETERMS=YES ADDLOCAL=SQL_SNAC_CORE,SQL_SNAC_SDK /passive /norestart' -f $sqlncliFile) "1" "SQL Server 2012 Native Client 11.4.7507.2"
        }
        "prereq-odbc11" {
            $odbc11 = Resolve-InstallPath "$prereqDir\msodbcsql_11_x64.msi" "DL\prerequisities-2016\msodbcsql_11_x64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" IACCEPTMSODBCSQLLICENSETERMS=YES /passive /norestart' -f $odbc11) "1.1" "Microsoft ODBC Driver 11 for SQL Server (x64)"
        }
        "prereq-sqlncli-2008r2" {
            $sqlncli08 = Resolve-InstallPath "InstallersUnpacked\sqlncli_2008r2.msi" "DL\prerequisities-2010\sqlncli_2008r2_sp3_x64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" IACCEPTSQLNCLILICENSETERMS=YES ADDLOCAL=ALL /passive /norestart' -f $sqlncli08) "1" "SQL Server 2008 R2 SP3 Native Client 10.53.6560.0 (TLS 1.2)"
        }
        "prereq-sqlclr-2008r2" {
            $sqlclr08 = Resolve-InstallPath "DL\prerequisities-2010\SQLSysClrTypes.msi" "DL\prerequisities-2010\SQLSysClrTypes_2008r2_sp3_x64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $sqlclr08) "1.1" "Microsoft System CLR Types for SQL Server 2008 R2 SP3 (x64)"
        }
        "prereq-adomd-2008r2" {
            $adomd08 = Resolve-InstallPath "DL\prerequisities-2010\SQLSERVER2008_ASADOMD10.msi" "DL\prerequisities-2010\SQLSERVER2008_ASADOMD10_sp3_x64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $adomd08) "1.2" "Microsoft SQL Server 2008 R2 SP3 ADOMD.NET (x64)"
        }
        "prereq-sync" {
            $syncFile = Resolve-InstallPath "InstallersUnpacked\Synchronization.msi" "SharePoint_installation\UNPACKED\Synchronization.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $syncFile) "2" "Microsoft Sync Framework Runtime v1.0 SP1"
        }
        "prereq-filterpack-2010" {
            $fpMsi = Resolve-InstallPath "InstallersUnpacked\FilterPack.msi" "DL\prerequisities-2010\FilterPack.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $fpMsi) "3" "Microsoft Office 2010 Filter Packs (x64)"
        }
        "prereq-mschart" {
            $mschartExe = Resolve-InstallPath "DL\prerequisities-2010\MSChart.exe" "DL\MSChart.exe"
            Invoke-Installer $mschartExe "/q /norestart" "4" "Microsoft Chart Controls for .NET Framework 3.5"
        }
        "prereq-speech-2010" {
            $speechMsi = Resolve-InstallPath "DL\prerequisities-2010\SpeechPlatformRuntime.msi" "DL\prerequisities-2010\SpeechPlatformRuntime_x64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $speechMsi) "5" "Microsoft Server Speech Platform Runtime v11.0 (x64)"
            Set-Content -Path (Join-Path $StateDir "prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
        }
        "prereq-identity" {
            $identMsi = Resolve-InstallPath "$prereqDir\MicrosoftIdentityExtensions-64.msi" "DL\prerequisities-2013\MicrosoftIdentityExtensions-64.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $identMsi) "3" "Microsoft Identity Extensions"
        }
        "prereq-msipc" {
            $msipcMsi = Resolve-InstallPath "InstallersUnpacked\setup_msipc.msi" "SharePoint_installation\UNPACKED\setup_msipc.msi"
            Invoke-Installer "$env:windir\System32\msiexec.exe" ('/i "{0}" /passive /norestart' -f $msipcMsi) "4" "MSIPC Client 2.1"
        }
        "prereq-wcf50" {
            $wcf50 = Resolve-InstallPath "$prereqDir\WcfDataServices.exe" "DL\prerequisities-2013\WcfDataServices.exe"
            Invoke-Installer $wcf50 "/passive /norestart" "5" "WCF Data Services 5.0"
        }
        "prereq-wcf56" {
            $wcf56 = Resolve-InstallPath "$prereqDir\WcfDataServices56.exe" "DL\prerequisities-2013\WcfDataServices56.exe"
            Invoke-Installer $wcf56 "/passive /norestart" "6" "WCF Data Services 5.6"
            Ensure-SPWcfDataServices56GacRegistered
        }
        "prereq-appfabric" {
            $appFabricExe = Resolve-InstallPath "$prereqDir\WindowsServerAppFabricSetup_x64.exe" "DL\prerequisities-2013\WindowsServerAppFabricSetup_x64.exe"
            Invoke-Installer $appFabricExe "/i CacheClient,CachingService,CacheAdmin /gac" "7" "Windows Server AppFabric 1.1 RTM"
        }
        "prereq-appfabric-cu1" {
            $afCu1 = Resolve-InstallPath "$prereqDir\AppFabric1.1-RTM-KB2671763-x64-ENU.exe" "DL\prerequisities-2013\AppFabric1.1-RTM-KB2671763-x64-ENU.exe"
            Invoke-Installer $afCu1 "/passive /norestart" "8" "AppFabric 1.1 CU1 (KB2671763)"
        }
        "prereq-appfabric-cu7" {
            $afCu7 = Resolve-InstallPath "$prereqDir\AppFabric-KB3092423-x64-ENU.exe" "DL\prerequisities-2013\AppFabric-KB3092423-x64-ENU.exe"
            Invoke-Installer $afCu7 "/passive /norestart" "9" "AppFabric 1.1 CU7 (KB3092423)"
        }
        { $_ -in @("prereq-appfabric-hf", "prereq-appfabric-kb3199763", "prereq-appfabric-cu") } {
            $afHf = Resolve-InstallPath "$prereqDir\AppFabric-KB3199763-x64-ENU.exe" "DL\prerequisities-2013\AppFabric-KB3199763-x64-ENU.exe"
            Invoke-Installer $afHf "/passive /norestart" "10" "AppFabric 1.1 Hotfix (KB3199763)"
            if ($activeEd -in @("SPF2013", "SPS2013")) {
                Set-Content -Path (Join-Path $StateDir "prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
            }
        }
        "prereq-vcredist2012" {
            $vc2012 = Resolve-InstallPath "$prereqDir\vcredist_2012_x64.exe" "DL\prerequisities-2016\vcredist_2012_x64.exe"
            Invoke-Installer $vc2012 "/install /passive /norestart" "11" "Visual C++ Redistributable 2012 Update 4 (x64)"
        }
        { $_ -in @("prereq-vcredist-v14", "prereq-vcredist2015-2022", "prereq-vcredist2015", "prereq-vcredist2017", "prereq-vcredist2015-2019") } {
            $vc14 = Resolve-InstallPath "$prereqDir\vc_redist.v14.x64.exe" "DL\prerequisities-SE\vc_redist.v14.x64.exe"
            if (-not $vc14 -or (-not (Test-Path -LiteralPath $vc14))) {
                $vc14 = Resolve-InstallPath "DL\prerequisities-2019\vc_redist.v14.x64.exe" "DL\prerequisities-2016\vc_redist.v14.x64.exe"
            }
            $vcStepNum = if ($activeEd -eq "SPSSE") { "1" } else { "12" }
            Invoke-Installer $vc14 "/install /passive /norestart" $vcStepNum "Visual C++ v14 Redistributable (2015-2026, x64 - 14.52.37029)"
            Set-Content -Path (Join-Path $StateDir "prerequisites.done") -Value (Get-Date -Format 'yyyy-MM-dd HH:mm:ss') -Force -Encoding UTF8
        }
    }
    return $true
}

function Invoke-InstallPrerequisites {
    Write-InstallLog "Installing SharePoint prerequisites..." "Info"
    $activeEd = Get-ActiveSpEdition
    $prereqKeys = switch ($activeEd) {
        { $_ -in @("SPF2010", "SPS2010") } {
            @(
                "prereq-sqlncli-2008r2", "prereq-sqlclr-2008r2", "prereq-adomd-2008r2",
                "prereq-sync", "prereq-filterpack-2010", "prereq-mschart", "prereq-speech-2010"
            )
        }
        "SPS2016" {
            @(
                "prereq-sqlncli", "prereq-odbc11", "prereq-sync", "prereq-identity", "prereq-msipc",
                "prereq-wcf56", "prereq-appfabric", "prereq-appfabric-cu7", "prereq-appfabric-kb3199763",
                "prereq-vcredist2012", "prereq-vcredist-v14"
            )
        }
        "SPS2019" {
            @(
                "prereq-sqlncli", "prereq-sync", "prereq-identity", "prereq-msipc",
                "prereq-wcf56", "prereq-appfabric", "prereq-appfabric-cu7", "prereq-appfabric-kb3199763",
                "prereq-vcredist2012", "prereq-vcredist-v14"
            )
        }
        "SPSSE" {
            @(
                "prereq-vcredist-v14"
            )
        }
        default {
            @(
                "prereq-sqlncli", "prereq-sync", "prereq-identity", "prereq-msipc",
                "prereq-wcf50", "prereq-wcf56", "prereq-appfabric",
                "prereq-appfabric-cu1", "prereq-appfabric-cu7", "prereq-appfabric-kb3199763"
            )
        }
    }
    foreach ($pk in $prereqKeys) {
        $null = Invoke-SinglePrerequisite -StepKey $pk
    }
    return $true
}

function Clear-PendingRebootFlags {
    Write-InstallLog "Clearing temporary file-rename reboot flags in registry (PendingFileRenameOperations, UpdateExeVolatile)..." "Info"
    try {
        $smKey = Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -ErrorAction SilentlyContinue
        $hasPfro = $false
        if ($smKey) {
            if ($smKey.PSObject.Properties['PendingFileRenameOperations'] -and @($smKey.PendingFileRenameOperations | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0) {
                $hasPfro = $true
            }
            if ($smKey.PSObject.Properties['PendingFileRenameOperations2'] -and @($smKey.PendingFileRenameOperations2 | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) }).Count -gt 0) {
                $hasPfro = $true
            }
        }
        $updKey = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Updates" -ErrorAction SilentlyContinue
        if ($updKey -and $updKey.PSObject.Properties['UpdateExeVolatile'] -and $updKey.UpdateExeVolatile -ne 0) {
            $hasPfro = $true
        }
        if ($hasPfro) {
            Set-PendingRebootMarker -Reason "PendingFileRenameOperations"
        }
    } catch { $null = $_ }
    Remove-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -Name "PendingFileRenameOperations" -ErrorAction SilentlyContinue
    Remove-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -Name "PendingFileRenameOperations2" -ErrorAction SilentlyContinue
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\Updates") {
        Remove-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Updates" -Name "UpdateExeVolatile" -ErrorAction SilentlyContinue
    }
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\ServerManager\CurrentRebootAttempts") {
        Remove-Item -Path "HKLM:\SOFTWARE\Microsoft\ServerManager\CurrentRebootAttempts" -Recurse -Force -ErrorAction SilentlyContinue
    }
}
