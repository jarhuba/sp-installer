<#
.SYNOPSIS
    Backend engine for the SharePoint Configuration Wizard (Live PSConfig runner, PSCDiagnostics error analyzer,
    Stage-2 Farm Configuration generator/runner, CU/PU Upgrade & Maintenance tools, and SQL Orphan DB cleaner).

.NOTES
    File Name: SPInstaller.ConfigWizard.ps1
    Requires:  PowerShell 5.1+, .NET Framework 4.8
    Encoding:  UTF-8 with BOM
#>

function Find-SPPsConfigExecutable {
    param(
        [string]$HiveShort = "15",
        [switch]$GuiWizard
    )
    $exeName = if ($GuiWizard) { "psconfigui.exe" } else { "psconfig.exe" }
    $commonFiles = if ($env:CommonProgramFiles) { $env:CommonProgramFiles } else { "C:\Program Files\Common Files" }
    $candidates = New-Object System.Collections.Generic.List[string]
    foreach ($hv in (@($HiveShort, "16", "15", "14") | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique)) {
        try {
            $locVal = (Get-ItemProperty -LiteralPath "HKLM:\SOFTWARE\Microsoft\Shared Tools\Web Server Extensions\$hv.0" -Name "Location" -ErrorAction SilentlyContinue).Location
            if (-not [string]::IsNullOrWhiteSpace($locVal)) {
                $regCand = Join-Path ($locVal.TrimEnd('\')) "BIN\$exeName"
                if (-not $candidates.Contains($regCand)) { $candidates.Add($regCand) }
            }
        } catch { $null = $_ }
        $p = Join-Path $commonFiles "Microsoft Shared\Web Server Extensions\$hv\BIN\$exeName"
        if (-not $candidates.Contains($p)) { $candidates.Add($p) }
    }
    foreach ($c in $candidates) {
        if (Test-Path -LiteralPath $c -ErrorAction SilentlyContinue) {
            $binDir = Split-Path -Parent $c
            $hiveRoot = Split-Path -Parent $binDir
            return [PSCustomObject]@{
                Found   = $true
                ExePath = $c
                LogsDir = (Join-Path $hiveRoot "LOGS")
                Hive    = (Split-Path -Leaf $hiveRoot)
            }
        }
    }
    $cmd = Get-Command $exeName -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source) {
        $binDir = Split-Path -Parent $cmd.Source
        $hiveRoot = Split-Path -Parent $binDir
        return [PSCustomObject]@{
            Found   = $true
            ExePath = $cmd.Source
            LogsDir = (Join-Path $hiveRoot "LOGS")
            Hive    = $HiveShort
        }
    }
    return [PSCustomObject]@{
        Found   = $false
        ExePath = ""
        LogsDir = (Join-Path $commonFiles "Microsoft Shared\Web Server Extensions\$HiveShort\LOGS")
        Hive    = $HiveShort
    }
}

function Build-SPPsConfigStepSequence {
    param(
        [Parameter(Mandatory = $true)][hashtable]$Config,
        [bool]$UseMinRole = $false
    )
    $steps = New-Object System.Collections.Generic.List[object]
    $op = if ($Config.FarmOperation) { [string]$Config.FarmOperation } elseif ($Config.InstallMode -eq "2") { "Standalone" } elseif ($Config.IsNewFarm) { "Create" } else { "Connect" }
    $authArg = if ($Config.AuthMode -match '(?i)Kerberos|Negotiate|enablekerberos') { "enablekerberos" } else { "onlyusentlm" }
    $allowedMinRoles = @("Application", "ApplicationWithSearch", "Custom", "DistributedCache", "Search", "SingleServerFarm", "WebFrontEnd", "WebFrontEndWithDistributedCache")
    $rawRole = if ($Config.ServerRole) { ([string]$Config.ServerRole).Trim() } else { "" }
    $safeRole = if ($allowedMinRoles -contains $rawRole) { $rawRole } else { "" }
    $roleArg = if ($UseMinRole -and -not [string]::IsNullOrWhiteSpace($safeRole)) { " -localserverrole $safeRole" } else { "" }
    $edCodeCfg = if ($Config.EditionCode) { ([string]$Config.EditionCode).Trim().ToUpperInvariant() } else { "" }
    $rawDbEnc = if ($Config.DbEncryption) { ([string]$Config.DbEncryption).Trim() } else { "" }
    $allowedDbEnc = @("Optional", "Mandatory", "Strict")
    $safeDbEnc = if ($allowedDbEnc -contains $rawDbEnc) { $rawDbEnc } elseif ($edCodeCfg -eq "SPSSE") { "Optional" } else { "" }
    $dbEncArg = if (-not [string]::IsNullOrWhiteSpace($safeDbEnc)) { " -dbencryption $safeDbEnc" } else { "" }
    $skipHelp = [bool]$Config.SkipHelpCollections
    $hostCa = if ($Config.ContainsKey('HostCentralAdmin')) { [bool]$Config.HostCentralAdmin } else { ($op -eq "Create") }
    $portVal = if ($Config.Port -and [int]$Config.Port -ge 1 -and [int]$Config.Port -le 65535) { [int]$Config.Port } else { 8080 }

    $escArg = {
        param([string]$v)
        if (Get-Command ConvertTo-SPWindowsArgument -ErrorAction SilentlyContinue) {
            return (ConvertTo-SPWindowsArgument -Value ([string]$v))
        }
        if ($null -eq $v -or $v.Length -eq 0) { return '""' }
        $esc = [regex]::Replace([string]$v, '(\\*)"', '$1$1\"')
        $esc = [regex]::Replace($esc, '(\\+)$', '$1$1')
        return "`"$esc`""
    }

    switch ($op) {
        "Standalone" {
            $steps.Add([PSCustomObject]@{
                Name       = "standaloneconfig"
                Args       = "-cmd standaloneconfig"
                MaskedArgs = "-cmd standaloneconfig"
                Weight     = 100.0
            })
        }
        "Disconnect" {
            $steps.Add([PSCustomObject]@{
                Name       = "configdb"
                Args       = "-cmd configdb -disconnect"
                MaskedArgs = "-cmd configdb -disconnect"
                Weight     = 100.0
            })
        }
        "UpgradeRepair" {
            $steps.Add([PSCustomObject]@{ Name = "upgrade"; Args = "-cmd upgrade -inplace b2b -wait -force"; MaskedArgs = "-cmd upgrade -inplace b2b -wait -force"; Weight = 36.0 })
            if (-not $skipHelp) {
                $steps.Add([PSCustomObject]@{ Name = "helpcollections"; Args = "-cmd helpcollections -installall"; MaskedArgs = "-cmd helpcollections -installall"; Weight = 15.0 })
            }
            $steps.Add([PSCustomObject]@{ Name = "secureresources"; Args = "-cmd secureresources"; MaskedArgs = "-cmd secureresources"; Weight = 9.0 })
            $steps.Add([PSCustomObject]@{ Name = "services"; Args = "-cmd services -install"; MaskedArgs = "-cmd services -install"; Weight = 9.0 })
            $steps.Add([PSCustomObject]@{ Name = "installfeatures"; Args = "-cmd installfeatures"; MaskedArgs = "-cmd installfeatures"; Weight = 13.0 })
            if ($hostCa) {
                $caArgs = "-cmd adminvs -provision -port $portVal -windowsauthprovider $authArg"
                $steps.Add([PSCustomObject]@{ Name = "adminvs"; Args = $caArgs; MaskedArgs = $caArgs; Weight = 10.0 })
            }
            $steps.Add([PSCustomObject]@{ Name = "applicationcontent"; Args = "-cmd applicationcontent -install"; MaskedArgs = "-cmd applicationcontent -install"; Weight = 8.0 })
        }
        "Connect" {
            $srvE = & $escArg $Config.Server
            $dbE  = & $escArg $Config.Database
            $phrE = & $escArg $Config.Passphrase
            # psconfig.exe -cmd configdb -connect forbids -user / -password (ParameterException: -user requires -create);
            # farm credentials are stored in SharePoint_Config and unlocked via -passphrase.
            $steps.Add([PSCustomObject]@{
                Name       = "configdb"
                Args       = "-cmd configdb -connect -server $srvE -database $dbE$dbEncArg -passphrase $phrE$roleArg"
                MaskedArgs = "-cmd configdb -connect -server $srvE -database $dbE$dbEncArg -passphrase `"********`"$roleArg"
                Weight     = 34.0
            })
            if (-not $skipHelp) {
                $steps.Add([PSCustomObject]@{ Name = "helpcollections"; Args = "-cmd helpcollections -installall"; MaskedArgs = "-cmd helpcollections -installall"; Weight = 15.0 })
            }
            $steps.Add([PSCustomObject]@{ Name = "secureresources"; Args = "-cmd secureresources"; MaskedArgs = "-cmd secureresources"; Weight = 9.0 })
            $steps.Add([PSCustomObject]@{ Name = "services"; Args = "-cmd services -install"; MaskedArgs = "-cmd services -install"; Weight = 9.0 })
            $steps.Add([PSCustomObject]@{ Name = "installfeatures"; Args = "-cmd installfeatures"; MaskedArgs = "-cmd installfeatures"; Weight = 13.0 })
            if ($hostCa) {
                $caArgs = "-cmd adminvs -provision -port $portVal -windowsauthprovider $authArg"
                $steps.Add([PSCustomObject]@{ Name = "adminvs"; Args = $caArgs; MaskedArgs = $caArgs; Weight = 12.0 })
            }
            $steps.Add([PSCustomObject]@{ Name = "applicationcontent"; Args = "-cmd applicationcontent -install"; MaskedArgs = "-cmd applicationcontent -install"; Weight = 8.0 })
        }
        default {
            $srvE = & $escArg $Config.Server
            $dbE  = & $escArg $Config.Database
            $admE = & $escArg $Config.AdminContentDb
            $usrE = & $escArg $Config.User
            $pwdE = & $escArg $Config.Password
            $phrE = & $escArg $Config.Passphrase
            $steps.Add([PSCustomObject]@{
                Name       = "configdb"
                Args       = "-cmd configdb -create -server $srvE -database $dbE$dbEncArg -user $usrE -password $pwdE -passphrase $phrE -admincontentdatabase $admE$roleArg"
                MaskedArgs = "-cmd configdb -create -server $srvE -database $dbE$dbEncArg -user $usrE -password `"********`" -passphrase `"********`" -admincontentdatabase $admE$roleArg"
                Weight     = 34.0
            })
            if (-not $skipHelp) {
                $steps.Add([PSCustomObject]@{ Name = "helpcollections"; Args = "-cmd helpcollections -installall"; MaskedArgs = "-cmd helpcollections -installall"; Weight = 15.0 })
            }
            $steps.Add([PSCustomObject]@{ Name = "secureresources"; Args = "-cmd secureresources"; MaskedArgs = "-cmd secureresources"; Weight = 8.0 })
            $steps.Add([PSCustomObject]@{ Name = "services"; Args = "-cmd services -install"; MaskedArgs = "-cmd services -install"; Weight = 8.0 })
            $steps.Add([PSCustomObject]@{ Name = "installfeatures"; Args = "-cmd installfeatures"; MaskedArgs = "-cmd installfeatures"; Weight = 12.0 })
            $caArgs = "-cmd adminvs -provision -port $portVal -windowsauthprovider $authArg"
            $steps.Add([PSCustomObject]@{ Name = "adminvs"; Args = $caArgs; MaskedArgs = $caArgs; Weight = 15.0 })
            $steps.Add([PSCustomObject]@{ Name = "applicationcontent"; Args = "-cmd applicationcontent -install"; MaskedArgs = "-cmd applicationcontent -install"; Weight = 8.0 })
        }
    }
    return ,$steps.ToArray()
}

function Invoke-SPPsConfigSequenceLive {
    param(
        [Parameter(Mandatory = $true)][string]$PsConfigExe,
        [Parameter(Mandatory = $true)][object[]]$Steps,
        [string]$LogDir = "",
        [scriptblock]$OnLog = $null,
        [scriptblock]$OnProgress = $null,
        [scriptblock]$OnDoEvents = $null,
        [hashtable]$CancelState = $null,
        [scriptblock]$OnPollTick = $null,
        [scriptblock]$OnSddlWorkgroupRetry = $null
    )
    $emitLog = {
        param([string]$Msg, [string]$Level = "Info")
        if ($OnLog) { & $OnLog $Msg $Level }
    }
    $emitProg = {
        param([double]$Pct, [string]$Status)
        if ($OnProgress) { & $OnProgress $Pct $Status }
    }

    if (-not (Test-Path -LiteralPath $PsConfigExe -ErrorAction SilentlyContinue)) {
        $errMsg = "psconfig.exe not found at: $PsConfigExe"
        & $emitLog $errMsg "Error"
        return [PSCustomObject]@{ Success = $false; ExitCode = -1; FailedStep = "init"; ErrorMessage = $errMsg; LogFiles = @() }
    }

    $workLogDir = if (-not [string]::IsNullOrWhiteSpace($LogDir)) { $LogDir } else { Join-Path $env:TEMP "sp-installer-psconfig" }
    if (-not (Test-Path -LiteralPath $workLogDir)) {
        $null = New-Item -ItemType Directory -Path $workLogDir -Force -ErrorAction SilentlyContinue
    }

    $totWeight = 0.0
    foreach ($s in $Steps) { $totWeight += [double]$s.Weight }
    $totWeight = [math]::Max(1.0, $totWeight)
    $cumWeight = 0.0
    $createdLogs = New-Object System.Collections.Generic.List[string]

    for ($i = 0; $i -lt $Steps.Count; $i++) {
        if ($CancelState -and $CancelState.Requested) {
            & $emitLog "[STOP] Execution cancelled by user." "Warning"
            return [PSCustomObject]@{ Success = $false; ExitCode = -2; FailedStep = $Steps[$i].Name; ErrorMessage = "Cancelled by user."; LogFiles = $createdLogs.ToArray() }
        }
        $step = $Steps[$i]
        $stepNum = $i + 1
        $stepMinPct = 100.0 * ($cumWeight / $totWeight)
        $stepSpanPct = 100.0 * ([double]$step.Weight / $totWeight)

        $maxAttempts = if ($OnSddlWorkgroupRetry) { 2 } else { 1 }
        $stepSucceeded = $false
        $lastExitCode = -1
        for ($sddlAttempt = 1; $sddlAttempt -le $maxAttempts; $sddlAttempt++) {
            if ($OnPollTick) { try { & $OnPollTick } catch { $null = $_ } }
            $attLabel = if ($sddlAttempt -gt 1) { " (retry $sddlAttempt/$maxAttempts)" } else { "" }
            & $emitLog ("[{0}/{1}] psconfig.exe {2}{3}" -f $stepNum, $Steps.Count, $step.MaskedArgs, $attLabel) "Cyan"
            & $emitProg $stepMinPct ("Step {0}/{1}: {2}{3}..." -f $stepNum, $Steps.Count, $step.Name, $attLabel)

            $outLog = Join-Path $workLogDir ("PSConfig_{0}_{1}_out.log" -f $stepNum, $step.Name)
            $errLog = Join-Path $workLogDir ("PSConfig_{0}_{1}_err.log" -f $stepNum, $step.Name)
            Remove-Item -LiteralPath $outLog, $errLog -Force -ErrorAction SilentlyContinue
            if (-not $createdLogs.Contains($outLog)) { $createdLogs.Add($outLog) }
            if (-not $createdLogs.Contains($errLog)) { $createdLogs.Add($errLog) }

            $proc = $null
            try {
                $proc = Start-Process -FilePath $PsConfigExe -ArgumentList $step.Args -WindowStyle Hidden -RedirectStandardOutput $outLog -RedirectStandardError $errLog -PassThru
                $null = $proc.Handle
            } catch {
                $eMsg = "Failed to start psconfig.exe: $($_.Exception.Message)"
                & $emitLog $eMsg "Error"
                return [PSCustomObject]@{ Success = $false; ExitCode = -1; FailedStep = $step.Name; ErrorMessage = $eMsg; LogFiles = $createdLogs.ToArray() }
            }

            $lastCount = 0
            $curTask = 0
            $maxTask = 0
            $curSub = 0.0
            $maxIntra = 0.02
            $tStart = [datetime]::Now
            $loopTick = 0

            while (-not $proc.HasExited) {
                if ($OnDoEvents) { & $OnDoEvents }
                $loopTick++
                if ($OnPollTick -and (($loopTick % 2) -eq 0)) {
                    try { & $OnPollTick } catch { $null = $_ }
                }
                if ($CancelState -and $CancelState.Requested) {
                    try {
                        if (-not $proc.HasExited) {
                            $proc.Kill()
                            $null = $proc.WaitForExit(5000)
                        }
                    } catch {}
                    & $emitLog "[STOP] Terminated running psconfig.exe process on user request." "Warning"
                    return [PSCustomObject]@{ Success = $false; ExitCode = -2; FailedStep = $step.Name; ErrorMessage = "Cancelled by user."; LogFiles = $createdLogs.ToArray() }
                }
                if (Test-Path -LiteralPath $outLog) {
                    $lines = @(Get-Content -LiteralPath $outLog -ErrorAction SilentlyContinue)
                    if ($lines.Count -gt $lastCount) {
                        for ($li = $lastCount; $li -lt $lines.Count; $li++) {
                            $lt = $lines[$li].Trim()
                            if (-not [string]::IsNullOrWhiteSpace($lt)) {
                                $lvl = if ($lt -match '(?i)(error|failed|exception|invalid|fatal)') { "Error" }
                                       elseif ($lt -match '(?i)(successfully|succeeded)') { "Success" }
                                       elseif ($lt -match '(?i)(warning)') { "Warning" }
                                       else { "Info" }
                                & $emitLog "  $lt" $lvl
                                if ($OnPollTick -and ($lt -match '(?i)(task 8|sample data|evalprovision|services)')) {
                                    try { & $OnPollTick } catch { $null = $_ }
                                }
                                if ($lt -match '(?i)(?:task|zadani\w*)\s+(\d+)\s+(?:of|z|von|de|sur)\s+(\d+)') {
                                    $curTask = [int]$matches[1]
                                    $maxTask = [math]::Max(1, [int]$matches[2])
                                    $curSub = 0.0
                                } elseif ($lt -match '(\d{1,3}(?:[\.,]\d+)?)\s*%') {
                                    $pVal = 0.0
                                    if ([double]::TryParse(($matches[1] -replace ',', '.'), [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$pVal)) {
                                        if ($pVal -ge 0.0 -and $pVal -le 100.0) { $curSub = $pVal }
                                    }
                                }
                            }
                        }
                        $lastCount = $lines.Count
                    }
                }
                $el = ([datetime]::Now - $tStart).TotalSeconds
                $tFrac = if ($maxTask -gt 0) {
                    [math]::Min(0.97, ((($curTask - 1.0) + ($curSub / 100.0)) / [double]$maxTask))
                } elseif ($curSub -gt 0) {
                    [math]::Min(0.97, ($curSub / 100.0))
                } else { 0.0 }
                $asym = 0.80 * (1.0 - [math]::Exp(-$el / 40.0))
                $useFrac = if ($tFrac -gt 0) { [math]::Max($maxIntra, $tFrac) } else { [math]::Max($maxIntra, $asym * 0.5) }
                $maxIntra = [math]::Min(0.98, $useFrac)
                $tTag = if ($maxTask -gt 0) { " (task $curTask/$maxTask)" } else { "" }
                & $emitProg ($stepMinPct + ($stepSpanPct * $maxIntra)) ("Step {0}/{1}: {2}{3}..." -f $stepNum, $Steps.Count, $step.Name, $tTag)
                Start-Sleep -Milliseconds 250
            }

            $proc.WaitForExit()
            if (Test-Path -LiteralPath $outLog) {
                $lines = @(Get-Content -LiteralPath $outLog -ErrorAction SilentlyContinue)
                if ($lines.Count -gt $lastCount) {
                    for ($li = $lastCount; $li -lt $lines.Count; $li++) {
                        $lt = $lines[$li].Trim()
                        if (-not [string]::IsNullOrWhiteSpace($lt)) {
                            $lvl = if ($lt -match '(?i)(error|failed|exception|invalid|fatal)') { "Error" }
                                   elseif ($lt -match '(?i)(successfully|succeeded)') { "Success" }
                                   else { "Info" }
                            & $emitLog "  $lt" $lvl
                        }
                    }
                }
            }
            $outRaw = if (Test-Path -LiteralPath $outLog) { Get-Content -LiteralPath $outLog -Raw -ErrorAction SilentlyContinue } else { "" }
            $errRaw = if (Test-Path -LiteralPath $errLog) { Get-Content -LiteralPath $errLog -Raw -ErrorAction SilentlyContinue } else { "" }
            if (-not [string]::IsNullOrWhiteSpace($errRaw)) {
                foreach ($elLine in ($errRaw -split "`r?`n")) {
                    if (-not [string]::IsNullOrWhiteSpace($elLine)) { & $emitLog "  [STDERR] $($elLine.Trim())" "Error" }
                }
            }

            $exitCode = $proc.ExitCode
            $hasSuccess = ($outRaw -match '(?i)Configuration of the SharePoint Products has succeeded|Successfully completed the SharePoint Products configuration|Konfiguracja produkt\w+ SharePoint zako\w+ si\w+ pomy\w+lnie')
            $hasErr = ($outRaw -match '(?i)(parameter specified with the .* command is invalid|command is invalid or a failure has been encountered|Configuration of SharePoint Products failed|An exception of type .* was thrown|Konfiguracja produkt\w+ SharePoint nie powiod\w+a si\w+)')
            if ($hasErr) {
                if ($null -eq $exitCode -or $exitCode -eq 0) { $exitCode = -1 }
            } elseif ($null -eq $exitCode -or [string]::IsNullOrWhiteSpace("$exitCode")) {
                $exitCode = if ($hasSuccess) { 0 } else { -1 }
            }
            $lastExitCode = $exitCode

            if ($exitCode -eq 0) {
                $stepSucceeded = $true
                break
            }

            if ($sddlAttempt -eq 1 -and $OnSddlWorkgroupRetry) {
                $sddlHit = ("$outRaw $errRaw" -match '(?i)(sddlForm|CreateAnalyticsUNCShare|CreateShareSecurityDescriptor|invalid sid or a sid that cannot be)')
                if (-not $sddlHit) {
                    try {
                        $pscBinDir = Split-Path -Parent $PsConfigExe
                        $pscLogsDir = Join-Path (Split-Path -Parent $pscBinDir) "LOGS"
                        $latestPsc = Get-ChildItem -LiteralPath $pscLogsDir -Filter "PSCDiagnostics*.log" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
                        if ($latestPsc -and $latestPsc.LastWriteTime -ge $tStart.AddSeconds(-5)) {
                            $pscTail = (Get-Content -LiteralPath $latestPsc.FullName -Tail 250 -ErrorAction SilentlyContinue) -join "`n"
                            if ($pscTail -match '(?i)(sddlForm|CreateAnalyticsUNCShare|CreateShareSecurityDescriptor)') {
                                $sddlHit = $true
                            }
                        }
                    } catch { $null = $_ }
                }
                if ($sddlHit) {
                    & $emitLog "[AUTO-FIX] Detected Workgroup SDDL Search Analytics share error (sddlForm) — creating local Analytics_* UNC share and retrying PSConfig step '$($step.Name)'..." "Warning"
                    try { & $OnSddlWorkgroupRetry } catch { $null = $_ }
                    continue
                }
            }
            break
        }

        if (-not $stepSucceeded) {
            $failMsg = "PSConfig step '$($step.Name)' failed with exit code $lastExitCode."
            & $emitLog "[FAIL] $failMsg" "Error"
            return [PSCustomObject]@{ Success = $false; ExitCode = $lastExitCode; FailedStep = $step.Name; ErrorMessage = $failMsg; LogFiles = $createdLogs.ToArray() }
        }

        $cumWeight += [double]$step.Weight
        & $emitProg (100.0 * ($cumWeight / $totWeight)) ("Completed step {0}/{1}: {2}" -f $stepNum, $Steps.Count, $step.Name)
        & $emitLog ("[OK] Step {0}/{1} ({2}) succeeded." -f $stepNum, $Steps.Count, $step.Name) "Success"
    }

    & $emitProg 100.0 "All PSConfig steps completed successfully."
    return [PSCustomObject]@{ Success = $true; ExitCode = 0; FailedStep = ""; ErrorMessage = ""; LogFiles = $createdLogs.ToArray() }
}

function Get-SPPsConfigDiagnosticReport {
    param(
        [string]$HiveShort = "15",
        [string]$InstallerLogDir = "",
        [string]$UiLanguage = "en-US"
    )
    $isPl = ($UiLanguage -like "pl*")
    $commonFiles = if ($env:CommonProgramFiles) { $env:CommonProgramFiles } else { "C:\Program Files\Common Files" }
    $searchDirs = New-Object System.Collections.Generic.List[string]
    foreach ($hv in @($HiveShort, "16", "15", "14")) {
        if ([string]::IsNullOrWhiteSpace($hv)) { continue }
        $ld = Join-Path $commonFiles "Microsoft Shared\Web Server Extensions\$hv\LOGS"
        if ((Test-Path -LiteralPath $ld -ErrorAction SilentlyContinue) -and (-not $searchDirs.Contains($ld))) {
            $searchDirs.Add($ld)
        }
    }

    $latestPscLog = $null
    $allPscFiles = New-Object System.Collections.Generic.List[object]
    foreach ($sd in $searchDirs) {
        $found = @(Get-ChildItem -LiteralPath $sd -Filter "PSCDiagnostics_*.log" -File -ErrorAction SilentlyContinue)
        foreach ($f in $found) { $allPscFiles.Add($f) }
    }
    if ($allPscFiles.Count -gt 0) {
        $latestPscLog = $allPscFiles | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    }

    $extraLogs = New-Object System.Collections.Generic.List[object]
    if (-not [string]::IsNullOrWhiteSpace($InstallerLogDir) -and (Test-Path -LiteralPath $InstallerLogDir -ErrorAction SilentlyContinue)) {
        $instPsLogs = @(Get-ChildItem -LiteralPath $InstallerLogDir -Filter "PSConfig_*.log" -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 4)
        foreach ($il in $instPsLogs) { $extraLogs.Add($il) }
    }

    $errorLines = New-Object System.Collections.Generic.List[string]
    $combinedText = ""
    $analyzedFiles = New-Object System.Collections.Generic.List[string]

    if ($latestPscLog) {
        $analyzedFiles.Add($latestPscLog.FullName)
        try {
            $tailLines = @(Get-Content -LiteralPath $latestPscLog.FullName -Tail 600 -ErrorAction SilentlyContinue)
            $combinedText += ($tailLines -join "`n") + "`n"
            foreach ($tl in $tailLines) {
                if ($tl -match '(?i)\b(ERR|FATAL)\b|An exception of type|Exception:|Failed to |Task \w+ has failed|The configuration of SharePoint Products failed|Additional exception information') {
                    $trimmed = $tl.Trim()
                    if ($trimmed.Length -gt 240) { $trimmed = $trimmed.Substring(0, 240) + "..." }
                    if (-not $errorLines.Contains($trimmed)) {
                        $errorLines.Add($trimmed)
                    }
                }
            }
        } catch {}
    }

    foreach ($el in $extraLogs) {
        $analyzedFiles.Add($el.FullName)
        try {
            $eLines = @(Get-Content -LiteralPath $el.FullName -Tail 150 -ErrorAction SilentlyContinue)
            $combinedText += ($eLines -join "`n") + "`n"
            foreach ($line in $eLines) {
                if ($line -match '(?i)(An exception|failed|error|invalid|cannot|denied)') {
                    $tr = $line.Trim()
                    if ($tr.Length -gt 240) { $tr = $tr.Substring(0, 240) + "..." }
                    $taggedErrLine = "[$(Split-Path -Leaf $el.FullName)] $tr"
                    if (-not $errorLines.Contains($taggedErrLine)) {
                        $errorLines.Add($taggedErrLine)
                    }
                }
            }
        } catch {}
    }

    $rules = @(
        @{
            Id = "SQL_PERMS"
            Pattern = '(?i)(CREATE DATABASE permission denied|Login failed for user|cannot open database|dbcreator|securityadmin|SqlException.*permission|Cannot connect to database master)'
            TitleEn = "SQL Server permissions or connectivity error"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d uprawnie$([char]0x0144) lub po$([char]0x0142)$([char]0x0105)czenia z SQL Server"
            FixEn   = "Verify that the setup/farm account has 'dbcreator' and 'securityadmin' roles on SQL Server and that TCP/IP + SQL alias (cliconfg) are reachable."
            FixPl   = "Sprawd$([char]0x017A), czy konto instalacyjne/farmy ma role 'dbcreator' i 'securityadmin' na SQL Server oraz czy dzia$([char]0x0142)a TCP/IP i alias SQL (cliconfg)."
        },
        @{
            Id = "DB_EXISTS"
            Pattern = '(?i)(database .* already exists|SharePoint_Config.*already exists|Cannot create database .* because it already exists|configuration database already exists)'
            TitleEn = "Orphaned SharePoint database already exists on SQL Server"
            TitlePl = "Na SQL Server istniej$([char]0x0105) ju$([char]0x017C) osierocone bazy SharePoint"
            FixEn   = "Open Tab 4 ('Repair, CU Upgrade & Cleanup') -> 'Scan SQL Server' -> select orphaned SharePoint_Config / SharePoint_AdminContent databases and drop them before retrying."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 4 ('Naprawa, Upgrade CU i Czyszczenie') -> 'Skanuj SQL Server' -> zaznacz osierocone bazy SharePoint_Config / SharePoint_AdminContent i usu$([char]0x0144) je przed ponown$([char]0x0105) pr$([char]0x00F3)b$([char]0x0105)."
        },
        @{
            Id = "SDDL_WORKGROUP"
            Pattern = '(?i)(sddlForm|CreateAnalyticsUNCShare|CreateShareSecurityDescriptor|Analytics_)'
            TitleEn = "Workgroup SDDL / Search Analytics UNC share error"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d uprawnie$([char]0x0144) SDDL dla udzia$([char]0x0142)u Search Analytics w grupie roboczej"
            FixEn   = "Ensure local Analytics share permissions are initialized or switch to Single-Server Farm (Mode 3) with AD DS."
            FixPl   = "Upewnij si$([char]0x0119), $([char]0x017C)e udzia$([char]0x0142)y lokalne Search Analytics s$([char]0x0105) utworzone lub u$([char]0x017C)yj trybu Single-Server Farm (Tryb 3) z AD DS."
        },
        @{
            Id = "REOPENFILE_STALE_NGEN"
            Pattern = '(?i)(_catalogs/masterpage/minimal\.master|SPCoordinatedStreamBufferOnFile|0x81070906|ab1a9)'
            TitleEn = "Windows Server 2019+ SPKernel32.ReOpenFile / stale NGEN native image (Microsoft.SharePoint.ni.dll)"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d Windows Server 2019+ SPKernel32.ReOpenFile / nieaktualny obraz NGEN (Microsoft.SharePoint.ni.dll)"
            FixEn   = "Purge stale Microsoft.SharePoint.ni.dll under C:\Windows\assembly\NativeImages_v4.0.30319_64\Microsoft.SharePoint, rebuild via ngen.exe (after patching Microsoft.SharePoint.dll), drop orphaned Config/AdminContent DBs on Tab 4, and re-run PSConfig."
            FixPl   = "Usu$([char]0x0144) nieaktualny obraz NGEN Microsoft.SharePoint.ni.dll z C:\Windows\assembly\NativeImages_v4.0.30319_64\Microsoft.SharePoint, odbuduj go przez ngen.exe (po patchu Microsoft.SharePoint.dll), usu$([char]0x0144) osierocone bazy na zak$([char]0x0142)adce 4 i pon$([char]0x00F3)w PSConfig."
        },
        @{
            Id = "DISTRIBUTED_CACHE"
            Pattern = '(?i)(AppFabric|SPDistributedCache|CacheHost|ERRCA0017|DistributedCacheService|cacheHostInfo is null)'
            TitleEn = "AppFabric / Distributed Cache cluster failure"
            TitlePl = "Problem z us$([char]0x0142)ug$([char]0x0105) AppFabric / Distributed Cache"
            FixEn   = "Open Tab 4 and run 'Repair Distributed Cache' (rebuilds AppFabric host registration, firewall ports 22233-22236, and cluster config)."
            FixPl   = "Otw$([char]0x00F3)rz zak$([char]0x0142)adk$([char]0x0119) 4 i kliknij 'Napraw Distributed Cache' (odbuduje rejestracj$([char]0x0119) hosta AppFabric, regu$([char]0x0142)y zapory 22233-22236 i konfiguracj$([char]0x0119) klastra)."
        },
        @{
            Id = "DC_LOCALSERVICE"
            Pattern = '(?i)(LocalService.*Domain Controller|stand-alone.*domain controller|cannot use local accounts on a domain controller|WSS_ADMIN_WPG|Access is denied)'
            TitleEn = "Domain Controller / local account or WSS_ADMIN_WPG access restriction"
            TitlePl = "Ograniczenie Kontrolera Domeny / konta lokalnego lub grupy WSS_ADMIN_WPG"
            FixEn   = "Do not use Stand-alone mode or local accounts on an AD Domain Controller. Use a domain farm account (DOMAIN\\sp-farm) in Single-Server Farm / Complete mode."
            FixPl   = "Nie u$([char]0x017C)ywaj trybu Stand-alone ani kont lokalnych na Kontrolerze Domeny. U$([char]0x017C)yj konta domenowego (DOMENA\\sp-farm) w trybie Farmy."
        },
        @{
            Id = "KERBEROS_SPN"
            Pattern = '(?i)(Cannot generate SSPI context|Target Principal Name|Kerberos|KRB_AP_ERR|LoopbackCheck)'
            TitleEn = "Kerberos / SPN or LoopbackCheck authentication failure"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d uwierzytelniania Kerberos / SPN lub LoopbackCheck"
            FixEn   = "Check SQL/HTTP SPNs in Active Directory (Accounts & Kerberos/NTLM dialog) or switch CA Authentication temporarily to NTLM."
            FixPl   = "Zweryfikuj wpisy SPN (SQL/HTTP) w Active Directory (okno Konta i Kerberos/NTLM) lub prze$([char]0x0142)$([char]0x0105)cz tymczasowo autentykacj$([char]0x0119) CA na NTLM."
        },
        @{
            Id = "PASSPHRASE"
            Pattern = '(?i)(passphrase.*not meet|invalid passphrase|passphrase.*complex|wrong passphrase|Unable to validate the passphrase)'
            TitleEn = "Farm Passphrase complexity or mismatch error"
            TitlePl = "Nieprawid$([char]0x0142)owy lub niezgodny Passphrase farmy"
            FixEn   = "Passphrase must be at least 8 characters with 3 of 4 classes (uppercase, lowercase, digit, symbol). When joining an existing farm, it must match the farm passphrase."
            FixPl   = "Passphrase musi mie$([char]0x0107) min. 8 znak$([char]0x00F3)w i 3 z 4 klas (A-Z, a-z, 0-9, !@#). Przy do$([char]0x0142)$([char]0x0105)czaniu musi by$([char]0x0107) identyczny z has$([char]0x0142)em farmy."
        },
        @{
            Id = "CU_UPGRADE_NEEDED"
            Pattern = '(?i)(requires upgrade|backwards compatibility|product version|missing patch|not backwards compatible|upgrade.*required)'
            TitleEn = "SharePoint patch / CU version mismatch — B2B upgrade required"
            TitlePl = "Niezgodno$([char]0x015B)$([char]0x0107) wersji poprawek CU/PU — wymagany Upgrade B2B"
            FixEn   = "Open Tab 4 -> 'Run CU/PU Upgrade (PSConfig B2B + DB)' or ensure the same SharePoint Cumulative Update is installed on all farm servers."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 4 -> 'Uruchom Upgrade po CU/PU (PSConfig B2B + DB)' i upewnij si$([char]0x0119), $([char]0x017C)e wszystkie serwery maj$([char]0x0105) ten sam poziom CU."
        },
        @{
            Id = "CONFIG_CACHE"
            Pattern = '(?i)(SPUpdatedConcurrencyException|cache\.ini|InvalidObject|SPPersistedObject|concurrency)'
            TitleEn = "SharePoint Configuration Cache corruption / concurrency conflict"
            TitlePl = "Uszkodzenie SharePoint Configuration Cache lub konflikt wsp$([char]0x00F3)$([char]0x0142)bie$([char]0x017C)no$([char]0x015B)ci"
            FixEn   = "Open Tab 4 -> click 'Clear Config Cache' (stops SPTimerV4, clears XML cache, resets cache.ini to 1, restarts SPTimerV4) and re-run PSConfig."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 4 -> kliknij 'Wyczy$([char]0x015B)$([char]0x0107) Config Cache' (czy$([char]0x015B)ci XML i resetuje cache.ini do 1) oraz pon$([char]0x00F3)w PSConfig."
        },
        @{
            Id = "UPS_PROVISION"
            Pattern = '(?i)(User Profile Application|ProfileSynchronizationService|No associated User Profile)'
            TitleEn = "User Profile Synchronization Service provisioning error"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d uruchamiania User Profile Synchronization Service"
            FixEn   = "Ensure PSConfig runs '-cmd services -install' (not '-provision') before a User Profile Service Application exists."
            FixPl   = "Upewnij si$([char]0x0119), $([char]0x017C)e PSConfig uruchamia '-cmd services -install' zamiast '-provision' przed utworzeniem aplikacji User Profile."
        },
        @{
            Id = "WCF_IIS"
            Pattern = '(?i)(System\.ServiceModel|aspnet_regiis|500\.19|applicationHost\.config|IIS.*W3SVC)'
            TitleEn = "IIS / WCF .NET handler registration error"
            TitlePl = "B$([char]0x0142)$([char]0x0105)d konfiguracji IIS / WCF (.NET)"
            FixEn   = "Run 'Repair Services & Proxies' on Tab 4 and verify W3SVC/WAS + .NET 4.x WCF HTTP Activation features."
            FixPl   = "Uruchom 'Napraw us$([char]0x0142)ugi i Proxy' w zak$([char]0x0142)adce 4 oraz sprawd$([char]0x017A) us$([char]0x0142)ugi W3SVC/WAS i funkcje WCF HTTP Activation."
        },
        @{
            Id = "INVALID_CLI"
            Pattern = '(?i)(ParameterException|parameter specified with the .* command is invalid|command is invalid or a failure has been encountered)'
            TitleEn = "Invalid PSConfig command-line parameter (exit code -1)"
            TitlePl = "Nieprawid$([char]0x0142)owy parametr wiersza polece$([char]0x0144) PSConfig (kod -1)"
            FixEn   = "Verify that no field contains stray quotes/paths (especially password/passphrase) and that -localserverrole is only used on SharePoint 2016/2019/SE."
            FixPl   = "Sprawd$([char]0x017A), czy pola nie zawieraj$([char]0x0105) b$([char]0x0142)$([char]0x0119)dnych znak$([char]0x00F3)w/cudzys$([char]0x0142)ow$([char]0x00F3)w/ście$([char]0x017C)ek oraz czy -localserverrole jest u$([char]0x017C)ywany wy$([char]0x0142)$([char]0x0105)cznie w SP 2016/2019/SE."
        }
    )

    $matchesFound = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rules) {
        if ($combinedText -match $r.Pattern) {
            $matchesFound.Add([PSCustomObject]@{
                Id    = $r.Id
                Title = if ($isPl) { $r.TitlePl } else { $r.TitleEn }
                Fix   = if ($isPl) { $r.FixPl } else { $r.FixEn }
            })
        }
    }

    $sb = New-Object System.Text.StringBuilder
    if (-not $latestPscLog -and $extraLogs.Count -eq 0) {
        $noLogTxt = if ($isPl) {
            "Nie znaleziono plik$([char]0x00F3)w PSCDiagnostics_*.log ani PSConfig_*.log w: $($searchDirs -join ', ')"
        } else {
            "No PSCDiagnostics_*.log or PSConfig_*.log files found in: $($searchDirs -join ', ')"
        }
        $null = $sb.AppendLine($noLogTxt)
    } else {
        if ($latestPscLog) {
            $null = $sb.AppendLine(("PSCDiagnostics: {0} ({1:yyyy-MM-dd HH:mm:ss}, {2} KB)" -f $latestPscLog.FullName, $latestPscLog.LastWriteTime, [math]::Round($latestPscLog.Length / 1KB, 1)))
        }
        if ($matchesFound.Count -gt 0) {
            $hdrD = if ($isPl) { "=== ROZPOZNANE PRZYCZYNY I ZALECENIA ===" } else { "=== DETECTED ROOT CAUSES & REMEDIATIONS ===" }
            $null = $sb.AppendLine("")
            $null = $sb.AppendLine($hdrD)
            foreach ($m in $matchesFound) {
                $null = $sb.AppendLine(" * [$($m.Id)] $($m.Title)")
                $null = $sb.AppendLine("   -> $($m.Fix)")
            }
        } else {
            $noMatchTxt = if ($isPl) {
                "Nie wykryto znanych sygnatur b$([char]0x0142)$([char]0x0119)d$([char]0x00F3)w w ostatnich logach."
            } else {
                "No known error signatures matched in recent logs."
            }
            $null = $sb.AppendLine($noMatchTxt)
        }
        if ($errorLines.Count -gt 0) {
            $hdrE = if ($isPl) { "=== OSTATNIE LINIE ERR / EXCEPTION ===" } else { "=== LATEST ERR / EXCEPTION LINES ===" }
            $null = $sb.AppendLine("")
            $null = $sb.AppendLine($hdrE)
            $startIdx = [math]::Max(0, $errorLines.Count - 12)
            for ($ei = $startIdx; $ei -lt $errorLines.Count; $ei++) {
                $null = $sb.AppendLine("  " + $errorLines[$ei])
            }
        }
    }

    return [PSCustomObject]@{
        LatestPscLogPath = if ($latestPscLog) { $latestPscLog.FullName } else { "" }
        AnalyzedFiles    = $analyzedFiles.ToArray()
        Findings         = $matchesFound.ToArray()
        ErrorLines       = $errorLines.ToArray()
        ReportText       = $sb.ToString()
    }
}

# ==============================================================================
# STAGE 2: FARM CONFIGURATION WIZARD ENGINE (Managed Accounts, Service Apps, Web App & Site)
# ==============================================================================
function Build-SPFarmConfigScript {
    param(
        [Parameter(Mandatory = $true)][hashtable]$Spec,
        [string]$EditionCode = "SPS2013",
        [string]$HiveShort = "15",
        [switch]$UseEnvironmentSecrets
    )
    $sq = {
        param([string]$s)
        if ($null -eq $s) { return "''" }
        # Strip NUL/CR/LF from single-line identifiers and double single quotes for safe PowerShell literal embedding
        $clean = ([string]$s).Replace(([string][char]0), "").Replace("`r", " ").Replace("`n", " ")
        return "'" + ($clean -replace "'", "''") + "'"
    }

    $isFoundation = ($EditionCode -in @("SPF2010", "SPF2013"))
    $dbPrefix = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.DbPrefix)) { ([string]$Spec.DbPrefix).Trim() } else { "SP_" }
    $svcPoolName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.ServiceAppPoolName)) { ([string]$Spec.ServiceAppPoolName).Trim() } else { "SharePoint Web Services Default" }
    $svcAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.ServicesAccount)) { ([string]$Spec.ServicesAccount).Trim() } else { ([string]$Spec.FarmAccount).Trim() }
    $appPoolAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.AppPoolAccount)) { ([string]$Spec.AppPoolAccount).Trim() } else { $svcAccount }
    $searchAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SearchAccount)) { ([string]$Spec.SearchAccount).Trim() } else { $svcAccount }
    $crawlAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.CrawlAccount)) { ([string]$Spec.CrawlAccount).Trim() } else { "" }
    $accPass = [string]$Spec.AccountPassword

    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine("# ==============================================================================")
    $null = $sb.AppendLine("# SharePoint Stage-2 Farm Configuration Script (Generated by sp-installer)")
    $null = $sb.AppendLine("# Edition: $($EditionCode -replace '[\r\n]','') (Hive $($HiveShort -replace '[\r\n]','')) | DB Prefix: $($dbPrefix -replace '[\r\n]','')")
    $null = $sb.AppendLine("# ==============================================================================")
    $null = $sb.AppendLine('$ErrorActionPreference = "Continue"')
    $null = $sb.AppendLine('$script:Stage2ErrorCount = 0')
    $null = $sb.AppendLine('function Wait-SPServiceInstanceOnline {')
    $null = $sb.AppendLine('    param($Instance, [int]$TimeoutSeconds = 90)')
    $null = $sb.AppendLine('    if (-not $Instance) { return }')
    $null = $sb.AppendLine('    $deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)')
    $null = $sb.AppendLine('    while ([DateTime]::UtcNow -lt $deadline) {')
    $null = $sb.AppendLine('        $cur = Get-SPServiceInstance -Identity $Instance.Id -ErrorAction SilentlyContinue')
    $null = $sb.AppendLine('        if ($cur -and ([string]$cur.Status -eq "Online")) { return }')
    $null = $sb.AppendLine('        Start-Sleep -Seconds 3')
    $null = $sb.AppendLine('    }')
    $null = $sb.AppendLine('}')
    if ($HiveShort -eq "15") {
        $null = $sb.AppendLine('if ([int][Environment]::OSVersion.Version.Build -ge 17763) {')
        $null = $sb.AppendLine('    $_spShimDll = Get-ChildItem -Path "$env:WINDIR\Microsoft.NET\assembly\GAC_MSIL\SP2013.ReOpenFileShim" -Recurse -File -Filter "SP2013.ReOpenFileShim.dll" -ErrorAction SilentlyContinue | Select-Object -First 1')
        $null = $sb.AppendLine('    if ($_spShimDll) { try { [void][System.Reflection.Assembly]::Load([System.Reflection.AssemblyName]::GetAssemblyName($_spShimDll.FullName)); $null = [SP2013.ReOpenFileShim.ReOpenFileShimInstaller]::EnsureInstalled() } catch {} }')
        $null = $sb.AppendLine('}')
    }
    $null = $sb.AppendLine('if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name "Microsoft.SharePoint.PowerShell" -ErrorAction SilentlyContinue))) {')
    $null = $sb.AppendLine('    Add-PSSnapin "Microsoft.SharePoint.PowerShell" -ErrorAction Stop')
    $null = $sb.AppendLine('}')
    $null = $sb.AppendLine('Write-Output "[INFO] Connected to SharePoint Farm: $((Get-SPFarm).Name) (Build $((Get-SPFarm).BuildVersion))"')
    $null = $sb.AppendLine("")

    # 1. Managed Accounts (note: Search Crawler sp-crawl is intentionally NOT registered as a Managed Account)
    $managedList = New-Object System.Collections.Generic.List[string]
    if ($Spec.RegisterAppPoolAccount -and -not [string]::IsNullOrWhiteSpace($appPoolAccount) -and $appPoolAccount -notmatch '(?i)Network\s*Service') {
        if (-not $managedList.Contains($appPoolAccount)) { $managedList.Add($appPoolAccount) }
    }
    if ($Spec.RegisterServicesAccount -and -not [string]::IsNullOrWhiteSpace($svcAccount) -and $svcAccount -notmatch '(?i)Network\s*Service') {
        if (-not $managedList.Contains($svcAccount)) { $managedList.Add($svcAccount) }
    }
    if (($Spec.RegisterSearchAccount -or $Spec.SvcSearch) -and -not [string]::IsNullOrWhiteSpace($searchAccount) -and $searchAccount -notmatch '(?i)Network\s*Service') {
        if (-not $managedList.Contains($searchAccount)) { $managedList.Add($searchAccount) }
    }
    if ($Spec.RegisterFarmAccount -and -not [string]::IsNullOrWhiteSpace([string]$Spec.FarmAccount) -and ([string]$Spec.FarmAccount) -notmatch '(?i)Network\s*Service') {
        $fa = ([string]$Spec.FarmAccount).Trim()
        if (-not $managedList.Contains($fa)) { $managedList.Add($fa) }
    }

    if ($UseEnvironmentSecrets) {
        $null = $sb.AppendLine('$rawAccPass = [string]$env:SPWIZ_ACC_PASS')
        $null = $sb.AppendLine('$rawFarmPassphrase = [string]$env:SPWIZ_FARM_PASSPHRASE')
    } else {
        $null = $sb.AppendLine('$rawAccPass = if ($env:SPWIZ_ACC_PASS) { [string]$env:SPWIZ_ACC_PASS } else { ' + (& $sq $accPass) + ' }')
        $null = $sb.AppendLine('$rawFarmPassphrase = if ($env:SPWIZ_FARM_PASSPHRASE) { [string]$env:SPWIZ_FARM_PASSPHRASE } else { ' + (& $sq ([string]$Spec.FarmPassphrase)) + ' }')
    }
    $null = $sb.AppendLine('$secAccPass = $null')
    $null = $sb.AppendLine('if (-not [string]::IsNullOrEmpty($rawAccPass)) { $secAccPass = ConvertTo-SecureString $rawAccPass -AsPlainText -Force }')

    if ($managedList.Count -gt 0) {
        $null = $sb.AppendLine("# --- 1. REGISTER MANAGED ACCOUNTS ---")
        foreach ($ma in $managedList) {
            $maQ = & $sq $ma
            $null = $sb.AppendLine("try {")
            $null = $sb.AppendLine("    `$existingMa = Get-SPManagedAccount -Identity $maQ -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("    if (-not `$existingMa) {")
            $null = $sb.AppendLine("        if (`$null -eq `$secAccPass) { throw 'Service account password is empty.' }")
            $null = $sb.AppendLine("        `$credMa = New-Object System.Management.Automation.PSCredential($maQ, `$secAccPass)")
            $null = $sb.AppendLine("        `$null = New-SPManagedAccount -Credential `$credMa -ErrorAction Stop")
            $null = $sb.AppendLine("        Write-Output ('[OK] Registered Managed Account: ' + $maQ)")
            $null = $sb.AppendLine("    } else {")
            $null = $sb.AppendLine("        Write-Output ('[INFO] Managed Account already registered: ' + $maQ)")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Managed Account ' + $maQ + ' : ' + `$_.Exception.Message) }")
        }
        $null = $sb.AppendLine("")
    }

    # Ensure Service Application Pool exists if any Service Application is selected
    $anySvc = [bool]($Spec.SvcState -or $Spec.SvcUsage -or $Spec.SvcManagedMetadata -or $Spec.SvcSecureStore -or $Spec.SvcBdc -or $Spec.SvcUserProfile -or $Spec.SvcAppManagement -or $Spec.SvcSearch)
    if ($anySvc) {
        $svcPoolQ = & $sq $svcPoolName
        $null = $sb.AppendLine("# --- 2. SERVICE APPLICATION POOL ---")
        $null = $sb.AppendLine("`$svcPool = Get-SPServiceApplicationPool -Identity $svcPoolQ -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("if (-not `$svcPool) {")
        $null = $sb.AppendLine("    `$svcPoolAcct = Get-SPManagedAccount -Identity $(& $sq $svcAccount) -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (-not `$svcPoolAcct) { `$svcPoolAcct = Get-SPManagedAccount | Select-Object -First 1 }")
        $null = $sb.AppendLine("    if (`$svcPoolAcct) {")
        $null = $sb.AppendLine("        `$svcPool = New-SPServiceApplicationPool -Name $svcPoolQ -Account `$svcPoolAcct -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        Write-Output ('[OK] Created Service Application Pool: ' + $svcPoolQ)")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("}")
        $null = $sb.AppendLine("")
    }

    # 2A. State Service (SharePoint Server only)
    if ($Spec.SvcState -and (-not $isFoundation)) {
        $dbNameQ = & $sq "${dbPrefix}StateService"
        $null = $sb.AppendLine("# --- SERVICE: State Service ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPStateServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        if (-not (Get-SPStateServiceApplication -ErrorAction SilentlyContinue)) {")
        $null = $sb.AppendLine("            `$stDb = New-SPStateServiceDatabase -Name $dbNameQ")
        $null = $sb.AppendLine("            `$stApp = New-SPStateServiceApplication -Name 'State Service' -Database `$stDb")
        $null = $sb.AppendLine("            `$null = New-SPStateServiceApplicationProxy -Name 'State Service Proxy' -ServiceApplication `$stApp -DefaultProxyGroup")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned State Service (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] State Service already exists.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] State Service: ' + `$_.Exception.Message) }")
    }

    # 2B. Usage and Health Data Collection
    if ($Spec.SvcUsage) {
        $dbNameQ = & $sq "${dbPrefix}UsageAndHealth"
        $null = $sb.AppendLine("# --- SERVICE: Usage and Health Data Collection ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (-not (Get-SPUsageApplication -ErrorAction SilentlyContinue)) {")
        $null = $sb.AppendLine("        `$null = New-SPUsageApplication -Name 'Usage and Health Data Collection' -DatabaseName $dbNameQ")
        $null = $sb.AppendLine("        Write-Output ('[OK] Provisioned Usage and Health Data Collection (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] Usage and Health Data Collection already exists.' }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Usage Service: ' + `$_.Exception.Message) }")
    }

    # 2C. Managed Metadata Service (SPS)
    if ($Spec.SvcManagedMetadata -and (-not $isFoundation)) {
        $dbNameQ = & $sq "${dbPrefix}ManagedMetadata"
        $null = $sb.AppendLine("# --- SERVICE: Managed Metadata Service ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPMetadataServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$mmInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -like '*Managed Metadata*' -or `$_.GetType().Name -like '*Metadata*' } | Select-Object -First 1")
        $null = $sb.AppendLine("        if (`$mmInst -and `$mmInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$mmInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$mmInst }")
        $null = $sb.AppendLine("        if (-not (Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*Managed Metadata*' -or `$_.TypeName -like '*Managed Metadata*' -or `$_.GetType().Name -like '*Metadata*' })) {")
        $null = $sb.AppendLine("            `$mmApp = New-SPMetadataServiceApplication -Name 'Managed Metadata Service' -ApplicationPool `$svcPool -DatabaseName $dbNameQ")
        $null = $sb.AppendLine("            `$null = New-SPMetadataServiceApplicationProxy -Name 'Managed Metadata Service Proxy' -ServiceApplication `$mmApp -DefaultProxyGroup")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned Managed Metadata Service (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] Managed Metadata Service already exists.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Managed Metadata: ' + `$_.Exception.Message) }")
    }

    # 2D. Secure Store Service (SPS)
    if ($Spec.SvcSecureStore -and (-not $isFoundation)) {
        $dbNameQ = & $sq "${dbPrefix}SecureStore"
        $null = $sb.AppendLine("# --- SERVICE: Secure Store Service ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPSecureStoreServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$ssInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -like '*Secure Store*' -or `$_.GetType().Name -like '*SecureStore*' } | Select-Object -First 1")
        $null = $sb.AppendLine("        if (`$ssInst -and `$ssInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$ssInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$ssInst }")
        $null = $sb.AppendLine("        if (-not (Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*Secure Store*' -or `$_.TypeName -like '*Secure Store*' -or `$_.GetType().Name -like '*SecureStore*' })) {")
        $null = $sb.AppendLine("            `$ssApp = New-SPSecureStoreServiceApplication -Name 'Secure Store Service' -ApplicationPool `$svcPool -DatabaseName $dbNameQ -AuditingEnabled:`$false")
        $null = $sb.AppendLine("            `$ssProxy = New-SPSecureStoreServiceApplicationProxy -Name 'Secure Store Service Proxy' -ServiceApplication `$ssApp -DefaultProxyGroup")
        $null = $sb.AppendLine("            if ((-not [string]::IsNullOrEmpty(`$rawFarmPassphrase)) -and (Get-Command Update-SPSecureStoreApplicationServerKey -ErrorAction SilentlyContinue)) {")
        $null = $sb.AppendLine("                `$null = Update-SPSecureStoreApplicationServerKey -Passphrase `$rawFarmPassphrase -ServiceApplicationProxy `$ssProxy -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned Secure Store Service (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] Secure Store Service already exists.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Secure Store: ' + `$_.Exception.Message) }")
    }

    # 2E. Business Data Connectivity (BDC)
    if ($Spec.SvcBdc) {
        $dbNameQ = & $sq "${dbPrefix}BDC"
        $null = $sb.AppendLine("# --- SERVICE: Business Data Connectivity (BDC) ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPBusinessDataCatalogServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$bdcInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -like '*Business Data Connectivity*' -or `$_.GetType().Name -like '*Bdc*' } | Select-Object -First 1")
        $null = $sb.AppendLine("        if (`$bdcInst -and `$bdcInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$bdcInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$bdcInst }")
        $null = $sb.AppendLine("        if (-not (Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*Business Data Connectivity*' -or `$_.TypeName -like '*Business Data Connectivity*' -or `$_.GetType().Name -like '*Bdc*' })) {")
        $null = $sb.AppendLine("            `$null = New-SPBusinessDataCatalogServiceApplication -Name 'Business Data Connectivity Service' -ApplicationPool `$svcPool -DatabaseName $dbNameQ")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned Business Data Connectivity Service (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] BDC Service already exists.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] BDC Service: ' + `$_.Exception.Message) }")
    }

    # 2F. User Profile Service Application (SPS)
    if ($Spec.SvcUserProfile -and (-not $isFoundation)) {
        $pDbQ = & $sq "${dbPrefix}Profile"
        $sDbQ = & $sq "${dbPrefix}Sync"
        $socDbQ = & $sq "${dbPrefix}Social"
        $null = $sb.AppendLine("# --- SERVICE: User Profile Service Application ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPProfileServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$upInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -eq 'User Profile Service' -or `$_.GetType().Name -eq 'UserProfileServiceInstance' } | Select-Object -First 1")
        $null = $sb.AppendLine("        if (`$upInst -and `$upInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$upInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$upInst }")
        $null = $sb.AppendLine("        if (-not (Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*User Profile*' -or `$_.TypeName -like '*User Profile*' -or `$_.GetType().Name -like '*UserProfile*' })) {")
        $null = $sb.AppendLine("            `$upApp = New-SPProfileServiceApplication -Name 'User Profile Service Application' -ApplicationPool `$svcPool -ProfileDBName $pDbQ -SocialDBName $socDbQ -ProfileSyncDBName $sDbQ")
        $null = $sb.AppendLine("            `$null = New-SPProfileServiceApplicationProxy -Name 'User Profile Service Proxy' -ServiceApplication `$upApp -DefaultProxyGroup")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned User Profile Service Application (DBs: ' + $pDbQ + ', ' + $sDbQ + ', ' + $socDbQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] User Profile Service already exists.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] User Profile Service: ' + `$_.Exception.Message) }")
    }

    # 2G. App Management & Subscription Settings Service (SP 2013 / 2016 / 2019 / SE)
    if ($Spec.SvcAppManagement -and $HiveShort -ne "14") {
        $appDbQ = & $sq "${dbPrefix}AppManagement"
        $subDbQ = & $sq "${dbPrefix}SubscriptionSettings"
        $null = $sb.AppendLine("# --- SERVICE: App Management & Subscription Settings ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$amInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -like '*App Management*' -or `$_.GetType().Name -like '*AppManagement*' } | Select-Object -First 1")
        $null = $sb.AppendLine("    if (`$amInst -and `$amInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$amInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$amInst }")
        $null = $sb.AppendLine("    `$amApp = Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*App Management*' -or `$_.TypeName -like '*App Management*' -or `$_.GetType().Name -like '*AppManagement*' } | Select-Object -First 1")
        $null = $sb.AppendLine("    if ((Get-Command New-SPAppManagementServiceApplication -ErrorAction SilentlyContinue) -and -not `$amApp) {")
        $null = $sb.AppendLine("        `$amApp = New-SPAppManagementServiceApplication -Name 'App Management Service' -ApplicationPool `$svcPool -DatabaseName $appDbQ")
        $null = $sb.AppendLine("        Write-Output ('[OK] Provisioned App Management Service (DB: ' + $appDbQ + ')')")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    if (`$amApp -and (Get-Command New-SPAppManagementServiceApplicationProxy -ErrorAction SilentlyContinue) -and -not (Get-SPServiceApplicationProxy | Where-Object { `$_.GetType().Name -like '*AppManagement*' })) {")
        $null = $sb.AppendLine("        `$amProxy = New-SPAppManagementServiceApplicationProxy -Name 'App Management Service Proxy' -ServiceApplication `$amApp")
        $null = $sb.AppendLine("        if (`$amProxy) { try { Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$amProxy -ErrorAction SilentlyContinue } catch {} }")
        $null = $sb.AppendLine("        Write-Output '[OK] Provisioned App Management Service Proxy.'")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    `$subInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.TypeName -like '*Subscription Settings*' -or `$_.GetType().Name -like '*SubscriptionSettings*' } | Select-Object -First 1")
        $null = $sb.AppendLine("    if (`$subInst -and `$subInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$subInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$subInst }")
        $null = $sb.AppendLine("    `$ss2App = Get-SPServiceApplication | Where-Object { `$_.DisplayName -like '*Subscription Settings*' -or `$_.TypeName -like '*Subscription Settings*' -or `$_.GetType().Name -like '*SubscriptionSettings*' } | Select-Object -First 1")
        $null = $sb.AppendLine("    if ((Get-Command New-SPSubscriptionSettingsServiceApplication -ErrorAction SilentlyContinue) -and -not `$ss2App) {")
        $null = $sb.AppendLine("        `$ss2App = New-SPSubscriptionSettingsServiceApplication -Name 'Subscription Settings Service' -ApplicationPool `$svcPool -DatabaseName $subDbQ")
        $null = $sb.AppendLine("        Write-Output ('[OK] Provisioned Subscription Settings Service (DB: ' + $subDbQ + ')')")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    if (`$ss2App -and (Get-Command New-SPSubscriptionSettingsServiceApplicationProxy -ErrorAction SilentlyContinue) -and -not (Get-SPServiceApplicationProxy | Where-Object { `$_.GetType().Name -like '*SubscriptionSettings*' })) {")
        $null = $sb.AppendLine("        `$ss2Proxy = New-SPSubscriptionSettingsServiceApplicationProxy -ServiceApplication `$ss2App")
        $null = $sb.AppendLine("        if (`$ss2Proxy) { try { Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$ss2Proxy -ErrorAction SilentlyContinue } catch {} }")
        $null = $sb.AppendLine("        Write-Output '[OK] Provisioned Subscription Settings Service Proxy.'")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] App Management / Subscription Settings: ' + `$_.Exception.Message) }")
    }

    # 2H. Search Service (SPF2010 native SPSearch4 via stsadm -o spsearch; SP2013+ / SPS2010 Enterprise Search Service Application)
    if ($Spec.SvcSearch) {
        $srchDbQ = & $sq "${dbPrefix}Search"
        $srchPoolNameQ = & $sq "SharePoint Search Service Pool"
        $srchAccQ = & $sq $searchAccount
        if ($isFoundation -and $HiveShort -eq "14") {
            $crawlEff14 = if (-not [string]::IsNullOrWhiteSpace($crawlAccount) -and $crawlAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') { $crawlAccount } else { $searchAccount }
            $crawl14Q = & $sq $crawlEff14
            $null = $sb.AppendLine("# --- SERVICE: SharePoint Foundation 2010 Search (SPSearch4) ---")
            $null = $sb.AppendLine("try {")
            $null = $sb.AppendLine("    `$stsadm14 = Join-Path `$env:CommonProgramFiles 'Microsoft Shared\Web Server Extensions\14\BIN\stsadm.exe'")
            $null = $sb.AppendLine("    if (-not (Test-Path -LiteralPath `$stsadm14)) { throw ('stsadm.exe (Hive 14) not found at ' + `$stsadm14) }")
            $null = $sb.AppendLine("    `$sqlSrvSrch14 = (Get-SPDatabase | Select-Object -First 1).Server.Name")
            $null = $sb.AppendLine("    `$spSrchArgs = @('-o', 'spsearch', '-action', 'start', '-databaseserver', `$sqlSrvSrch14, '-databasename', $srchDbQ)")
            $null = $sb.AppendLine("    if ((-not [string]::IsNullOrEmpty($srchAccQ)) -and ($srchAccQ -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') -and (-not [string]::IsNullOrEmpty(`$rawAccPass))) {")
            $null = $sb.AppendLine("        `$spSrchArgs += @('-farmserviceaccount', $srchAccQ, '-farmservicepassword', `$rawAccPass)")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("    if ((-not [string]::IsNullOrEmpty($crawl14Q)) -and ($crawl14Q -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') -and (-not [string]::IsNullOrEmpty(`$rawAccPass))) {")
            $null = $sb.AppendLine("        `$spSrchArgs += @('-farmcontentaccessaccount', $crawl14Q, '-farmcontentaccesspassword', `$rawAccPass)")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("    `$spSrchOut = (& `$stsadm14 @spSrchArgs 2>&1) | ForEach-Object { [string]`$_ }")
            $null = $sb.AppendLine("    `$spSrchRc = `$LASTEXITCODE")
            $null = $sb.AppendLine("    if (`$spSrchRc -ne 0) { throw ('stsadm -o spsearch -action start failed (exit ' + `$spSrchRc + '): ' + (`$spSrchOut -join ' ')) }")
            $null = $sb.AppendLine("    Write-Output ('[OK] Started SharePoint Foundation 2010 Search (SPSearch4, DB: ' + $srchDbQ + ', Service: ' + $srchAccQ + ', Crawl: ' + $crawl14Q + ')')")
            $null = $sb.AppendLine("    `$spSrchInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.GetType().Name -eq 'SPSearchServiceInstance' } | Select-Object -First 1")
            $null = $sb.AppendLine("    if (`$spSrchInst) {")
            $null = $sb.AppendLine("        if (`$spSrchInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$spSrchInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$spSrchInst -TimeoutSeconds 180 }")
            $null = $sb.AppendLine("        `$spSrchInst = Get-SPServiceInstance -Identity `$spSrchInst.Id -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("    `$existingContentWas14 = @(Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { -not `$_.IsAdministrationWebApplication })")
            $null = $sb.AppendLine("    foreach (`$wa14 in `$existingContentWas14) {")
            $null = $sb.AppendLine("        if (-not `$wa14) { continue }")
            $null = $sb.AppendLine("        try {")
            $null = $sb.AppendLine("            if ((-not [string]::IsNullOrEmpty($crawl14Q)) -and ($crawl14Q -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$')) {")
            $null = $sb.AppendLine("                `$cPol14 = if (`$wa14.UseClaimsAuthentication -and (Get-Command New-SPClaimsPrincipal -ErrorAction SilentlyContinue)) { (New-SPClaimsPrincipal -Identity $crawl14Q -IdentityType WindowsSamAccountName).ToEncodedString() } else { $crawl14Q }")
            $null = $sb.AppendLine("                if (-not (`$wa14.Policies | Where-Object { `$_.UserName -ieq `$cPol14 -or `$_.UserName -ieq $crawl14Q })) {")
            $null = $sb.AppendLine("                    `$fr14 = `$wa14.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullRead)")
            $null = $sb.AppendLine("                    if (`$fr14) { `$cp14 = `$wa14.Policies.Add(`$cPol14, 'SharePoint Foundation Search Crawler'); `$cp14.PolicyRoleBindings.Add(`$fr14); `$wa14.Update(); Write-Output ('[OK] Granted Full Read Web Application policy on ' + `$wa14.Url + ' to: ' + $crawl14Q) }")
            $null = $sb.AppendLine("                }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] SPF2010 crawler policy (' + `$wa14.Url + '): ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("        if (`$spSrchInst) {")
            $null = $sb.AppendLine("            foreach (`$cdb14 in @(`$wa14.ContentDatabases)) {")
            $null = $sb.AppendLine("                try {")
            $null = $sb.AppendLine("                    `$cdb14.SearchServiceInstance = `$spSrchInst")
            $null = $sb.AppendLine("                    `$cdb14.Update()")
            $null = $sb.AppendLine("                    Write-Output ('[OK] Assigned Content Database ' + `$cdb14.Name + ' to Search Server: ' + `$env:COMPUTERNAME)")
            $null = $sb.AppendLine("                } catch { Write-Output ('[WARN] Assigning Content DB ' + `$cdb14.Name + ' to Search: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("    try { `$null = & `$stsadm14 -o spsearch -action fullcrawlschedule -schedule 'every 15 minutes between 0 and 59' 2>&1 } catch {}")
            $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] SharePoint Foundation 2010 Search (SPSearch4): ' + `$_.Exception.Message) }")
        } else {
        $null = $sb.AppendLine("# --- SERVICE: Search Service Application ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$srchMa = Get-SPManagedAccount -Identity $srchAccQ -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (`$srchMa -and (Get-Command Get-SPEnterpriseSearchService -ErrorAction SilentlyContinue)) {")
        $null = $sb.AppendLine("        try {")
        $null = $sb.AppendLine("            `$srchSvcObj = Get-SPEnterpriseSearchService -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("            `$curSrchId = if (`$srchSvcObj -and `$srchSvcObj.ProcessIdentity) { if (`$srchSvcObj.ProcessIdentity -is [string]) { `$srchSvcObj.ProcessIdentity } else { [string]`$srchSvcObj.ProcessIdentity.Username } } else { '' }")
        $null = $sb.AppendLine("            if (`$srchSvcObj -and (`$curSrchId -ine `$srchMa.Username)) {")
        $null = $sb.AppendLine("                if ((Get-Command Set-SPEnterpriseSearchService -ErrorAction SilentlyContinue) -and (`$null -ne `$secAccPass)) {")
        $null = $sb.AppendLine("                    `$null = Set-SPEnterpriseSearchService -Identity `$srchSvcObj -ServiceAccount `$srchMa.Username -ServicePassword `$secAccPass -ErrorAction Stop")
        $null = $sb.AppendLine("                    Write-Output ('[OK] Configured Search Service process identity via Set-SPEnterpriseSearchService: ' + $srchAccQ)")
        $null = $sb.AppendLine("                } elseif (`$srchSvcObj.ProcessIdentity -and (`$srchSvcObj.ProcessIdentity -isnot [string])) {")
        $null = $sb.AppendLine("                    `$srchSvcObj.ProcessIdentity.CurrentIdentityType = [Microsoft.SharePoint.Administration.IdentityType]::SpecificUser")
        $null = $sb.AppendLine("                    `$srchSvcObj.ProcessIdentity.ManagedAccount = `$srchMa")
        $null = $sb.AppendLine("                    `$srchSvcObj.ProcessIdentity.Update()")
        $null = $sb.AppendLine("                    try { `$srchSvcObj.ProcessIdentity.Deploy() } catch {}")
        $null = $sb.AppendLine("                    Write-Output ('[OK] Configured Search Service process identity: ' + $srchAccQ)")
        $null = $sb.AppendLine("                }")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] Search Service process identity note: ' + `$_.Exception.Message) }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    `$srchPool = Get-SPServiceApplicationPool -Identity $srchPoolNameQ -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (-not `$srchPool -and `$srchMa) {")
        $null = $sb.AppendLine("        `$srchPool = New-SPServiceApplicationPool -Name $srchPoolNameQ -Account `$srchMa -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        if (`$srchPool) { Write-Output ('[OK] Created dedicated Search Service Application Pool on ' + $srchAccQ) }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    if (-not `$srchPool) { `$srchPool = `$svcPool }")
        if ($HiveShort -ne "14") {
            # Ensure Search Gathering Manager DefaultApplicationsPath & writable TempPath exist for non-admin Search Service account (prevents Event 1313 / 0x80070660 & mssdmn 0x80070057)
            $null = $sb.AppendLine("    try {")
            $null = $sb.AppendLine("        `$srchGmReg = 'HKLM:\SOFTWARE\Microsoft\Office Server\$HiveShort.0\Search\Global\Gathering Manager'")
            $null = $sb.AppendLine("        `$srchSetupReg = 'HKLM:\SOFTWARE\Microsoft\Office Server\$HiveShort.0\Search\Setup'")
            $null = $sb.AppendLine("        if (Test-Path -LiteralPath `$srchGmReg) {")
            $null = $sb.AppendLine("            `$gmProps = Get-ItemProperty -LiteralPath `$srchGmReg -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("            `$defApps = if (`$gmProps -and `$gmProps.DefaultApplicationsPath) { [string]`$gmProps.DefaultApplicationsPath } else { '' }")
            $null = $sb.AppendLine("            if ([string]::IsNullOrWhiteSpace(`$defApps) -and (Test-Path -LiteralPath `$srchSetupReg)) {")
            $null = $sb.AppendLine("                `$ddReg = (Get-ItemProperty -LiteralPath `$srchSetupReg -Name 'DataDirectory' -ErrorAction SilentlyContinue).DataDirectory")
            $null = $sb.AppendLine("                if (-not [string]::IsNullOrWhiteSpace([string]`$ddReg)) { `$defApps = Join-Path (([string]`$ddReg).TrimEnd('\')) 'Applications' }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("            if (-not [string]::IsNullOrWhiteSpace(`$defApps)) {")
            $null = $sb.AppendLine("                `$srchTmpDir = Join-Path (`$defApps.TrimEnd('\')) 'SearchTemp'")
            $null = $sb.AppendLine("                foreach (`$sDir in @(`$defApps, `$srchTmpDir)) {")
            $null = $sb.AppendLine("                    if (-not (Test-Path -LiteralPath `$sDir)) { New-Item -ItemType Directory -Path `$sDir -Force -ErrorAction SilentlyContinue | Out-Null }")
            $null = $sb.AppendLine("                    & icacls.exe `$sDir /grant 'WSS_WPG:(OI)(CI)(F)' /Q 2>&1 | Out-Null")
            $null = $sb.AppendLine("                    if ((-not [string]::IsNullOrWhiteSpace($srchAccQ)) -and ($srchAccQ -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$')) { & icacls.exe `$sDir /grant ($srchAccQ + ':(OI)(CI)(F)') /Q 2>&1 | Out-Null }")
            $null = $sb.AppendLine("                }")
            $null = $sb.AppendLine("                Set-ItemProperty -LiteralPath `$srchGmReg -Name 'DefaultApplicationsPath' -Value `$defApps -Type String -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("                Set-ItemProperty -LiteralPath `$srchGmReg -Name 'TempPath' -Value `$srchTmpDir -Type String -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("    } catch { Write-Output ('[WARN] Search TempPath/ACL prep note: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("    `$shcInst = Get-SPServiceInstance -Server `$env:COMPUTERNAME | Where-Object { `$_.GetType().Name -eq 'SearchRuntimeServiceInstance' -or `$_.TypeName -like '*Search Host Controller*' } | Select-Object -First 1")
            $null = $sb.AppendLine("    if (`$shcInst -and `$shcInst.Status -ne 'Online') { Start-SPServiceInstance -Identity `$shcInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$shcInst -TimeoutSeconds 180 }")
            $null = $sb.AppendLine("    if (Get-Command Get-SPEnterpriseSearchQueryAndSiteSettingsServiceInstance -ErrorAction SilentlyContinue) {")
            $null = $sb.AppendLine("        `$sqInst = Get-SPEnterpriseSearchQueryAndSiteSettingsServiceInstance -Local -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("        if (`$sqInst -and `$sqInst.Status -ne 'Online') { Start-SPEnterpriseSearchQueryAndSiteSettingsServiceInstance -Identity `$sqInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$sqInst -TimeoutSeconds 120 }")
            $null = $sb.AppendLine("    }")
        }
        $null = $sb.AppendLine("    `$srchInst = Get-SPEnterpriseSearchServiceInstance -Local -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (`$srchInst -and `$srchInst.Status -ne 'Online') { Start-SPEnterpriseSearchServiceInstance -Identity `$srchInst | Out-Null; Wait-SPServiceInstanceOnline -Instance `$srchInst -TimeoutSeconds 180 }")
        $null = $sb.AppendLine("    `$sApp = Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue | Select-Object -First 1")
        $null = $sb.AppendLine("    if (-not `$sApp) {")
        if ($isFoundation -and $HiveShort -ne "14") {
            # SharePoint Foundation 2013 blocks New-SPEnterpriseSearchServiceApplication cmdlet (Enterprise CAL check),
            # while SearchService.CreateApplication() + Provision() + CreateProxy() provisions Search Foundation natively!
            $null = $sb.AppendLine("        `$ssObj = Get-SPEnterpriseSearchService -ErrorAction Stop")
            $null = $sb.AppendLine("        `$sqlSrvSrch = (Get-SPDatabase | Select-Object -First 1).Server.Name")
            $null = $sb.AppendLine("        `$dbOptNone = [Microsoft.SharePoint.Administration.SPDatabaseParameterOptions]::None")
            $null = $sb.AppendLine("        `$admDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters($srchDbQ, `$sqlSrvSrch, `$null, `$null, `$null, `$dbOptNone)")
            $null = $sb.AppendLine("        `$propDbP  = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters((${srchDbQ} + '_PropertyStore'), `$sqlSrvSrch, `$null, `$null, `$null, `$dbOptNone)")
            $null = $sb.AppendLine("        `$crawlDbP = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters((${srchDbQ} + '_CrawlStore'), `$sqlSrvSrch, `$null, `$null, `$null, `$dbOptNone)")
            $null = $sb.AppendLine("        `$anaDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters((${srchDbQ} + '_AnalyticsReportingStore'), `$sqlSrvSrch, `$null, `$null, `$null, `$dbOptNone)")
            $null = $sb.AppendLine("        `$lnkDbP   = [Microsoft.SharePoint.Administration.SPDatabaseParameters]::CreateParameters((${srchDbQ} + '_LinksStore'), `$sqlSrvSrch, `$null, `$null, `$null, `$dbOptNone)")
            $null = $sb.AppendLine("        `$sApp = `$ssObj.CreateApplication('Search Service Application', `$admDbP, `$propDbP, `$crawlDbP, `$anaDbP, `$lnkDbP, `$srchPool, `$srchPool)")
            $null = $sb.AppendLine("        `$sApp.Provision()")
            $null = $sb.AppendLine("        `$sProxy = `$ssObj.CreateProxy('Search Service Application Proxy', `$sApp)")
            $null = $sb.AppendLine("        `$sProxy.Provision()")
            $null = $sb.AppendLine("        if (`$sProxy) { try { Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$sProxy -ErrorAction SilentlyContinue } catch {} }")
        } else {
            $null = $sb.AppendLine("        if (Get-Command New-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue) {")
            $null = $sb.AppendLine("            `$sApp = New-SPEnterpriseSearchServiceApplication -Name 'Search Service Application' -ApplicationPool `$srchPool -DatabaseName $srchDbQ")
            $null = $sb.AppendLine("            `$sProxy = New-SPEnterpriseSearchServiceApplicationProxy -Name 'Search Service Application Proxy' -SearchApplication `$sApp")
            $null = $sb.AppendLine("            if (`$sProxy) { try { Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$sProxy -ErrorAction SilentlyContinue } catch {} }")
            $null = $sb.AppendLine("        }")
        }
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] Search Service Application already exists.' }")
        $null = $sb.AppendLine("    if (`$sApp) {")
        if ($HiveShort -ne "14") {
            if ($isFoundation) {
                $null = $sb.AppendLine("        try {")
                $null = $sb.AppendLine("            `$curComps = if (`$sApp.ActiveTopology) { [int]`$sApp.ActiveTopology.ComponentCount } else { 0 }")
                $null = $sb.AppendLine("            `$activeComps = 0")
                $null = $sb.AppendLine("            try { `$activeComps = @((Get-SPEnterpriseSearchStatus -SearchApplication `$sApp -ErrorAction Stop) | Where-Object { `$_.State -eq 'Active' }).Count } catch {}")
                $null = $sb.AppendLine("            if (`$curComps -lt 6 -or `$activeComps -eq 0) {")
                $null = $sb.AppendLine("                `$bfSrch = [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::NonPublic -bor [System.Reflection.BindingFlags]::Public")
                $null = $sb.AppendLine("                if (`$curComps -gt 0 -and `$activeComps -eq 0) {")
                $null = $sb.AppendLine("                    `$mReset = `$sApp.GetType().GetMethod('ResetTopology', `$bfSrch)")
                $null = $sb.AppendLine("                    if (`$mReset) { `$null = `$mReset.Invoke(`$sApp, @()); `$sApp = Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue | Select-Object -First 1 }")
                $null = $sb.AppendLine("                }")
                $null = $sb.AppendLine("                `$srchInst = Get-SPEnterpriseSearchServiceInstance -Local -ErrorAction SilentlyContinue")
                $null = $sb.AppendLine("                if (`$srchInst -and [string]::IsNullOrWhiteSpace([string]`$srchInst.DefaultIndexLocation)) {")
                $null = $sb.AppendLine("                    `$idxFallback = 'C:\Program Files\Microsoft Office Servers\15.0\Data\Office Server\Applications'")
                $null = $sb.AppendLine("                    if (-not (Test-Path -LiteralPath `$idxFallback)) { New-Item -ItemType Directory -Path `$idxFallback -Force -ErrorAction SilentlyContinue | Out-Null }")
                $null = $sb.AppendLine("                    `$srchInst.DefaultIndexLocation = `$idxFallback")
                $null = $sb.AppendLine("                    `$srchInst.Update()")
                $null = $sb.AppendLine("                    `$srchInst = Get-SPEnterpriseSearchServiceInstance -Local -ErrorAction SilentlyContinue")
                $null = $sb.AppendLine("                }")
                $null = $sb.AppendLine("                `$mInitDef = `$sApp.GetType().GetMethod('InitDefaultTopology', `$bfSrch)")
                $null = $sb.AppendLine("                if (`$mInitDef -and `$srchInst) {")
                $null = $sb.AppendLine("                    `$null = `$mInitDef.Invoke(`$sApp, @(`$srchInst.PSObject.BaseObject))")
                $null = $sb.AppendLine("                    Write-Output '[OK] Initialized SharePoint Foundation 2013 default single-server Search Topology (6 components) via InitDefaultTopology.'")
                $null = $sb.AppendLine("                } else {")
                $null = $sb.AppendLine("                    `$mActDef = `$sApp.GetType().GetMethod('ActivateDefaultSearchTopology', `$bfSrch)")
                $null = $sb.AppendLine("                    if (`$mActDef) { `$null = `$mActDef.Invoke(`$sApp, @([string]`$env:COMPUTERNAME)) }")
                $null = $sb.AppendLine("                    Write-Output '[OK] Activated SharePoint Foundation 2013 default single-server Search Topology (6 components).'")
                $null = $sb.AppendLine("                }")
                $null = $sb.AppendLine("            } else { Write-Output ('[INFO] Active Search Topology already has ' + `$curComps + ' components (' + `$activeComps + ' Active).') }")
                $null = $sb.AppendLine("            `$srchReadyDeadline = [DateTime]::UtcNow.AddSeconds(240)")
                $null = $sb.AppendLine("            while ([DateTime]::UtcNow -lt `$srchReadyDeadline) {")
                $null = $sb.AppendLine("                try {")
                $null = $sb.AppendLine("                    `$stList = @(Get-SPEnterpriseSearchStatus -SearchApplication `$sApp -ErrorAction Stop)")
                $null = $sb.AppendLine("                    if ((@(`$stList | Where-Object { `$_.State -eq 'Active' -and `$_.Name -notlike 'Cell:*' -and `$_.Name -notlike 'Partition:*' }).Count) -ge 6) { break }")
                $null = $sb.AppendLine("                } catch {}")
                $null = $sb.AppendLine("                Start-Sleep -Seconds 5")
                $null = $sb.AppendLine("            }")
                $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] Foundation Search Topology activation note: ' + `$_.Exception.Message) }")
            } else {
                $null = $sb.AppendLine("        if (`$srchInst -and (Get-Command New-SPEnterpriseSearchTopology -ErrorAction SilentlyContinue)) {")
                $null = $sb.AppendLine("            try {")
                $null = $sb.AppendLine("                `$curActiveTopo = Get-SPEnterpriseSearchTopology -SearchApplication `$sApp -Active -ErrorAction SilentlyContinue")
                $null = $sb.AppendLine("                `$curComps = if (`$curActiveTopo) { @(Get-SPEnterpriseSearchComponent -SearchTopology `$curActiveTopo -ErrorAction SilentlyContinue) } else { @() }")
                $null = $sb.AppendLine("                if (`$curComps.Count -lt 6) {")
                $null = $sb.AppendLine("                    `$newTopo = New-SPEnterpriseSearchTopology -SearchApplication `$sApp")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchAdminComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchCrawlComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchContentProcessingComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchAnalyticsProcessingComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchQueryProcessingComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst")
                $null = $sb.AppendLine("                    `$null = New-SPEnterpriseSearchIndexComponent -SearchTopology `$newTopo -SearchServiceInstance `$srchInst -IndexPartition 0")
                $null = $sb.AppendLine("                    Set-SPEnterpriseSearchTopology -Identity `$newTopo -ErrorAction Stop")
                $null = $sb.AppendLine("                    Write-Output '[OK] Activated single-server SharePoint Search Topology (6 components).'")
                $null = $sb.AppendLine("                } else { Write-Output ('[INFO] Active Search Topology already has ' + `$curComps.Count + ' components.') }")
                $null = $sb.AppendLine("                `$srchReadyDeadline = [DateTime]::UtcNow.AddSeconds(240)")
                $null = $sb.AppendLine("                while ([DateTime]::UtcNow -lt `$srchReadyDeadline) {")
                $null = $sb.AppendLine("                    try {")
                $null = $sb.AppendLine("                        `$stList = @(Get-SPEnterpriseSearchStatus -SearchApplication `$sApp -ErrorAction Stop)")
                $null = $sb.AppendLine("                        if ((@(`$stList | Where-Object { `$_.State -eq 'Active' -and `$_.Name -notlike 'Cell:*' -and `$_.Name -notlike 'Partition:*' }).Count) -ge 6) { break }")
                $null = $sb.AppendLine("                    } catch {}")
                $null = $sb.AppendLine("                    Start-Sleep -Seconds 5")
                $null = $sb.AppendLine("                }")
                $null = $sb.AppendLine("            } catch { Write-Output ('[WARN] Search Topology activation note: ' + `$_.Exception.Message) }")
                $null = $sb.AppendLine("        }")
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($crawlAccount) -and $crawlAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
            $crawlQ = & $sq $crawlAccount
            $null = $sb.AppendLine("        if (`$null -ne `$secAccPass) {")
            $null = $sb.AppendLine("            try {")
            $null = $sb.AppendLine("                `$null = Set-SPEnterpriseSearchServiceApplication -Identity `$sApp -DefaultContentAccessAccountName $crawlQ -DefaultContentAccessAccountPassword `$secAccPass -ErrorAction Stop")
            $null = $sb.AppendLine("                Write-Output ('[OK] Configured Search Default Content Access (Crawler) Account: ' + $crawlQ)")
            $null = $sb.AppendLine("            } catch { Write-Output ('[WARN] Search Crawler account config: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("        }")
            # Multi-server farm support: if content Web Applications already exist (created on WFE before Search server joined),
            # grant Full Read Web App policy to the crawler account and register their URLs in the Search Content Source.
            $null = $sb.AppendLine("        try {")
            $null = $sb.AppendLine("            `$existingContentWas = @(Get-SPWebApplication -ErrorAction SilentlyContinue | Where-Object { -not `$_.IsAdministrationWebApplication })")
            $null = $sb.AppendLine("            `$localCsMulti = Get-SPEnterpriseSearchCrawlContentSource -SearchApplication `$sApp -ErrorAction SilentlyContinue | Where-Object { `$_.Type -eq 'SharePoint' } | Select-Object -First 1")
            $null = $sb.AppendLine("            foreach (`$waExisting in `$existingContentWas) {")
            $null = $sb.AppendLine("                if (-not `$waExisting) { continue }")
            $null = $sb.AppendLine("                try {")
            $null = $sb.AppendLine("                    `$cPolId = if (`$waExisting.UseClaimsAuthentication -and (Get-Command New-SPClaimsPrincipal -ErrorAction SilentlyContinue)) { (New-SPClaimsPrincipal -Identity $crawlQ -IdentityType WindowsSamAccountName).ToEncodedString() } else { $crawlQ }")
            $null = $sb.AppendLine("                    if (-not (`$waExisting.Policies | Where-Object { `$_.UserName -ieq `$cPolId -or `$_.UserName -ieq $crawlQ })) {")
            $null = $sb.AppendLine("                        `$frR = `$waExisting.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullRead)")
            $null = $sb.AppendLine("                        if (`$frR) { `$cp2 = `$waExisting.Policies.Add(`$cPolId, 'SharePoint Search Crawler'); `$cp2.PolicyRoleBindings.Add(`$frR); `$waExisting.Update(); Write-Output ('[OK] Granted Full Read Web Application policy on ' + `$waExisting.Url + ' to: ' + $crawlQ) }")
            $null = $sb.AppendLine("                    }")
            $null = $sb.AppendLine("                } catch { Write-Output ('[WARN] Existing WebApp crawler policy (' + `$waExisting.Url + '): ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("                if (`$localCsMulti -and -not [string]::IsNullOrEmpty(([string]`$waExisting.Url).Trim())) {")
            $null = $sb.AppendLine("                    try {")
            $null = $sb.AppendLine("                        `$waUriM = New-Object System.Uri([string]`$waExisting.Url)")
            $null = $sb.AppendLine("                        `$hasAddrM = `$false")
            $null = $sb.AppendLine("                        foreach (`$saM in `$localCsMulti.StartAddresses) { if (`$saM.AbsoluteUri.TrimEnd('/') -ieq `$waUriM.AbsoluteUri.TrimEnd('/')) { `$hasAddrM = `$true; break } }")
            $null = $sb.AppendLine("                        if (-not `$hasAddrM) { `$localCsMulti.StartAddresses.Add(`$waUriM); `$localCsMulti.Update(); Write-Output ('[OK] Added existing Web Application URL to Search Content Source: ' + `$waUriM.AbsoluteUri) }")
            $null = $sb.AppendLine("                    } catch { Write-Output ('[WARN] Search Content Source URL (' + `$waExisting.Url + '): ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("                }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] Multi-server Search content registration note: ' + `$_.Exception.Message) }")
        }
        $null = $sb.AppendLine("        Write-Output ('[OK] Provisioned Search Service Application (DB: ' + $srchDbQ + ')')")
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] Search Service Application cmdlet unavailable.' }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Search Service: ' + `$_.Exception.Message) }")
        }
    }

    # 3. First Web Application & Root Site Collection
    if ($Spec.CreateWebApp) {
        $waName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppName)) { ([string]$Spec.WebAppName).Trim() } else { "SharePoint - 80" }
        $waPort = if ($Spec.WebAppPort -and [int]$Spec.WebAppPort -ge 1 -and [int]$Spec.WebAppPort -le 65535) { [int]$Spec.WebAppPort } else { 80 }
        $waHost = if ($Spec.WebAppHostHeader) { ([string]$Spec.WebAppHostHeader).Trim() } else { "" }
        $waProto = if ($Spec.WebAppUseHttps) { "https" } else { "http" }
        $waContentDb = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppContentDb)) { ([string]$Spec.WebAppContentDb).Trim() } else { "WSS_Content" }
        $waPoolName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppPoolName)) { ([string]$Spec.WebAppPoolName).Trim() } else { $waName }
        $waAuth = if ($Spec.WebAppAuth) { [string]$Spec.WebAppAuth } else { "ClaimsNTLM" }

        $siteTitle = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SiteTitle)) { ([string]$Spec.SiteTitle).Trim() } else { "SharePoint Intranet" }
        $siteOwner1 = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SitePrimaryAdmin)) { ([string]$Spec.SitePrimaryAdmin).Trim() } else { try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" } }
        $siteOwner2 = if ($Spec.SiteSecondaryAdmin) { ([string]$Spec.SiteSecondaryAdmin).Trim() } else { "" }
        $siteLcid = if ($Spec.SiteLcid -and [int]$Spec.SiteLcid -gt 0) { [int]$Spec.SiteLcid } else { 1033 }
        $siteTpl = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SiteTemplate)) { ([string]$Spec.SiteTemplate).Trim() } else { "STS#0" }

        $urlPortPart = if (($waProto -eq "http" -and $waPort -eq 80) -or ($waProto -eq "https" -and $waPort -eq 443)) { "" } else { ":$waPort" }
        $waContentDbQ = & $sq $waContentDb
        $siteTplQ = & $sq $siteTpl

        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3. WEB APPLICATION & ROOT SITE COLLECTION ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$targetHost = $(if (-not [string]::IsNullOrWhiteSpace($waHost)) { & $sq $waHost } else { '$env:COMPUTERNAME' })")
        $null = $sb.AppendLine("    `$waUrl = '${waProto}://' + `$targetHost + '${urlPortPart}'")
        $null = $sb.AppendLine("    `$existingWa = Get-SPWebApplication `$waUrl -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (-not `$existingWa) {")
        $null = $sb.AppendLine("        `$waAcct = Get-SPManagedAccount -Identity $(& $sq $appPoolAccount) -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        if (-not `$waAcct) { `$waAcct = Get-SPManagedAccount | Select-Object -First 1 }")
        $null = $sb.AppendLine("        `$waParams = @{")
        $null = $sb.AppendLine("            Name                   = $(& $sq $waName)")
        $null = $sb.AppendLine("            ApplicationPool        = $(& $sq $waPoolName)")
        $null = $sb.AppendLine("            ApplicationPoolAccount = `$waAcct")
        $null = $sb.AppendLine("            Port                   = $waPort")
        $null = $sb.AppendLine("            DatabaseName           = $waContentDbQ")
        $null = $sb.AppendLine("            URL                    = `$waUrl")
        $null = $sb.AppendLine("        }")
        if (-not [string]::IsNullOrWhiteSpace($waHost)) {
            $null = $sb.AppendLine("        `$waParams['HostHeader'] = $(& $sq $waHost)")
        }
        if ($Spec.WebAppUseHttps) {
            $null = $sb.AppendLine("        `$waParams['SecureSocketsLayer'] = `$true")
        }
        if ($waAuth -eq "ClaimsKerberos") {
            $null = $sb.AppendLine("        `$waParams['AuthenticationProvider'] = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos:`$false")
        } elseif ($waAuth -eq "ClaimsNTLM") {
            $null = $sb.AppendLine("        `$waParams['AuthenticationProvider'] = New-SPAuthenticationProvider -UseWindowsIntegratedAuthentication -DisableKerberos")
        }
        $null = $sb.AppendLine("        `$existingWa = New-SPWebApplication @waParams -ErrorAction Stop")
        $null = $sb.AppendLine("        Write-Output ('[OK] Created Web Application: ' + `$waUrl + ' (Content DB: ' + $waContentDbQ + ')')")
        $null = $sb.AppendLine("    } else {")
        $null = $sb.AppendLine("        Write-Output ('[INFO] Web Application already exists: ' + `$waUrl)")
        $null = $sb.AppendLine("    }")
        if (-not [string]::IsNullOrWhiteSpace($crawlAccount) -and $crawlAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') {
            $crawlWaQ = & $sq $crawlAccount
            $null = $sb.AppendLine("    if (`$existingWa) {")
            $null = $sb.AppendLine("        try {")
            $null = $sb.AppendLine("            `$crawlPolId = if (`$existingWa.UseClaimsAuthentication -and (Get-Command New-SPClaimsPrincipal -ErrorAction SilentlyContinue)) { (New-SPClaimsPrincipal -Identity $crawlWaQ -IdentityType WindowsSamAccountName).ToEncodedString() } else { $crawlWaQ }")
            $null = $sb.AppendLine("            if (-not (`$existingWa.Policies | Where-Object { `$_.UserName -ieq `$crawlPolId -or `$_.UserName -ieq $crawlWaQ })) {")
            $null = $sb.AppendLine("                `$frRole = `$existingWa.PolicyRoles.GetSpecialRole([Microsoft.SharePoint.Administration.SPPolicyRoleType]::FullRead)")
            $null = $sb.AppendLine("                if (`$frRole) { `$cp = `$existingWa.Policies.Add(`$crawlPolId, 'SharePoint Search Crawler'); `$cp.PolicyRoleBindings.Add(`$frRole); `$existingWa.Update(); Write-Output ('[OK] Granted Full Read Web Application policy to Search Crawler: ' + $crawlWaQ) }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] Crawler Full Read policy: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("    }")
        }
        $null = $sb.AppendLine("    `$existingSite = Get-SPSite `$waUrl -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("    if (-not `$existingSite) {")
        $null = $sb.AppendLine("        `$siteParams = @{")
        $null = $sb.AppendLine("            Url        = `$waUrl")
        $null = $sb.AppendLine("            Name       = $(& $sq $siteTitle)")
        $null = $sb.AppendLine("            OwnerAlias = $(& $sq $siteOwner1)")
        $null = $sb.AppendLine("            Language   = $siteLcid")
        $null = $sb.AppendLine("            Template   = $siteTplQ")
        $null = $sb.AppendLine("        }")
        if (-not [string]::IsNullOrWhiteSpace($siteOwner2)) {
            $null = $sb.AppendLine("        `$siteParams['SecondaryOwnerAlias'] = $(& $sq $siteOwner2)")
        }
        $null = $sb.AppendLine("        `$null = New-SPSite @siteParams -ErrorAction Stop")
        $null = $sb.AppendLine("        Write-Output ('[OK] Created Root Site Collection: ' + `$waUrl + ' (Template: ' + $siteTplQ + ', LCID: $siteLcid)')")
        $null = $sb.AppendLine("    } else {")
        $null = $sb.AppendLine("        Write-Output ('[INFO] Root Site Collection already exists: ' + `$waUrl)")
        $null = $sb.AppendLine("    }")
        if ([string]::IsNullOrWhiteSpace($waHost)) {
            $null = $sb.AppendLine("    if (`$existingWa) {")
            $null = $sb.AppendLine("        try {")
            $null = $sb.AppendLine("            `$csAam = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("            if (`$csAam -and `$csAam.PartOfDomain -and -not [string]::IsNullOrEmpty(([string]`$csAam.Domain).Trim())) {")
            $null = $sb.AppendLine("                `$fqdnUrl = '${waProto}://' + `$env:COMPUTERNAME.ToLower() + '.' + ([string]`$csAam.Domain).Trim().ToLower() + '${urlPortPart}'")
            $null = $sb.AppendLine("                if (-not (Get-SPAlternateURL -WebApplication `$existingWa -ErrorAction SilentlyContinue | Where-Object { `$_.IncomingUrl -ieq `$fqdnUrl })) {")
            $null = $sb.AppendLine("                    `$null = New-SPAlternateURL -WebApplication `$existingWa -Url `$fqdnUrl -Zone Default -Internal -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("                    Write-Output ('[OK] Added FQDN Default-Zone Internal Alternate Access Mapping: ' + `$fqdnUrl)")
            $null = $sb.AppendLine("                }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] FQDN AAM note: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("    }")
        }
        $null = $sb.AppendLine("    if (Get-Command Get-SPEnterpriseSearchCrawlContentSource -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        try {")
        $null = $sb.AppendLine("            `$sAppCs = Get-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue | Select-Object -First 1")
        $null = $sb.AppendLine("            if (`$sAppCs) {")
        $null = $sb.AppendLine("                `$localCs = Get-SPEnterpriseSearchCrawlContentSource -SearchApplication `$sAppCs -ErrorAction SilentlyContinue | Where-Object { `$_.Type -eq 'SharePoint' } | Select-Object -First 1")
        $null = $sb.AppendLine("                if (`$localCs) {")
        $null = $sb.AppendLine("                    `$normWaUri = New-Object System.Uri(`$waUrl)")
        $null = $sb.AppendLine("                    `$hasAddr = `$false")
        $null = $sb.AppendLine("                    foreach (`$sa in `$localCs.StartAddresses) { if (`$sa.AbsoluteUri.TrimEnd('/') -ieq `$normWaUri.AbsoluteUri.TrimEnd('/')) { `$hasAddr = `$true; break } }")
        $null = $sb.AppendLine("                    if (-not `$hasAddr) {")
        $null = $sb.AppendLine("                        `$localCs.StartAddresses.Add(`$normWaUri)")
        $null = $sb.AppendLine("                        `$localCs.Update()")
        $null = $sb.AppendLine("                        Write-Output ('[OK] Added Web Application URL to Search Content Source: ' + `$normWaUri.AbsoluteUri)")
        $null = $sb.AppendLine("                    }")
        $null = $sb.AppendLine("                }")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("        } catch { Write-Output ('[WARN] Search Content Source start address note: ' + `$_.Exception.Message) }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] WebApp/Site: ' + `$_.Exception.Message) }")
    }

    $null = $sb.AppendLine("")
    $null = $sb.AppendLine('if ($script:Stage2ErrorCount -gt 0) {')
    $null = $sb.AppendLine('    Write-Output "[ERROR] Stage-2 Farm Configuration finished with $($script:Stage2ErrorCount) error(s)."')
    $null = $sb.AppendLine('    exit 1')
    $null = $sb.AppendLine('}')
    $null = $sb.AppendLine('Write-Output "[OK] Stage-2 Farm Configuration finished."')
    $null = $sb.AppendLine('exit 0')
    return $sb.ToString()
}

function Invoke-SPPowerShellChildScriptLive {
    param(
        [Parameter(Mandatory = $true)][string]$ScriptContent,
        [string]$HiveShort = "15",
        [scriptblock]$OnLog = $null,
        [scriptblock]$OnDoEvents = $null,
        [hashtable]$CancelState = $null,
        [hashtable]$ChildEnvironment = $null
    )
    $emitLog = {
        param([string]$Msg, [string]$Level = "Info")
        if ($OnLog) { & $OnLog $Msg $Level }
    }
    $runDir = if (Get-Command Get-SPRuntimeDirectory -ErrorAction SilentlyContinue) {
        Get-SPRuntimeDirectory
    } else {
        $candRt = Join-Path $(if ($env:ProgramData) { $env:ProgramData } else { "C:\ProgramData" }) "sp-install\runtime"
        if (-not (Test-Path -LiteralPath $candRt -ErrorAction SilentlyContinue)) {
            New-Item -ItemType Directory -Path $candRt -Force -ErrorAction SilentlyContinue | Out-Null
        }
        $candRt
    }
    if (Get-Command Set-SPDirectoryAdminOnlyAcl -ErrorAction SilentlyContinue) {
        Set-SPDirectoryAdminOnlyAcl -DirectoryPath $runDir
    }
    $tmpPs1 = Join-Path $runDir ("sp_wiz_run_" + [Guid]::NewGuid().ToString("N") + ".ps1")
    $outLog = $tmpPs1 + ".out.log"
    $errLog = $tmpPs1 + ".err.log"
    $prevEnv = @{}
    try {
        [System.IO.File]::WriteAllText($tmpPs1, $ScriptContent, (New-Object System.Text.UTF8Encoding($true)))
        if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
            Set-SPPrivateStateFileAcl -FilePath $tmpPs1
        }
        if ($ChildEnvironment) {
            foreach ($ek in $ChildEnvironment.Keys) {
                $prevEnv[$ek] = [Environment]::GetEnvironmentVariable([string]$ek, "Process")
                [Environment]::SetEnvironmentVariable([string]$ek, [string]$ChildEnvironment[$ek], "Process")
            }
        }
        if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4 -and (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue)) {
            $null = Repair-SPNet20MachineConfigForPs2
        }
        $psExe = if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4 -and (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue)) {
            Get-SPPowerShell20Exe
        } elseif (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) {
            Get-SPNativePowerShellExe
        } else {
            "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe"
        }
        if (-not (Test-Path -LiteralPath $psExe)) { $psExe = "powershell.exe" }
        $argStr = if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4) {
            "-Version 2.0 -NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$tmpPs1`""
        } else {
            "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$tmpPs1`""
        }
        $proc = Start-Process -FilePath $psExe -ArgumentList $argStr -WindowStyle Hidden -RedirectStandardOutput $outLog -RedirectStandardError $errLog -PassThru
        $null = $proc.Handle
        $lastCnt = 0
        while (-not $proc.HasExited) {
            if ($OnDoEvents) { & $OnDoEvents }
            if ($CancelState -and $CancelState.Requested) {
                try {
                    if (-not $proc.HasExited) {
                        $proc.Kill()
                        $null = $proc.WaitForExit(5000)
                    }
                } catch {}
                & $emitLog "[STOP] Subprocess terminated by user." "Warning"
                return [PSCustomObject]@{ Success = $false; ExitCode = -2 }
            }
            if (Test-Path -LiteralPath $outLog) {
                $lines = @(Get-Content -LiteralPath $outLog -ErrorAction SilentlyContinue)
                if ($lines.Count -gt $lastCnt) {
                    for ($i = $lastCnt; $i -lt $lines.Count; $i++) {
                        $t = $lines[$i].Trim()
                        if (-not [string]::IsNullOrWhiteSpace($t)) {
                            $lvl = if ($t -match '^\[ERROR\]') { "Error" } elseif ($t -match '^\[WARN\]') { "Warning" } elseif ($t -match '^\[OK\]') { "Success" } else { "Info" }
                            & $emitLog $t $lvl
                        }
                    }
                    $lastCnt = $lines.Count
                }
            }
            Start-Sleep -Milliseconds 220
        }
        $proc.WaitForExit()
        if (Test-Path -LiteralPath $outLog) {
            $lines = @(Get-Content -LiteralPath $outLog -ErrorAction SilentlyContinue)
            if ($lines.Count -gt $lastCnt) {
                for ($i = $lastCnt; $i -lt $lines.Count; $i++) {
                    $t = $lines[$i].Trim()
                    if (-not [string]::IsNullOrWhiteSpace($t)) {
                        $lvl = if ($t -match '^\[ERROR\]') { "Error" } elseif ($t -match '^\[WARN\]') { "Warning" } elseif ($t -match '^\[OK\]') { "Success" } else { "Info" }
                        & $emitLog $t $lvl
                    }
                }
            }
        }
        if (Test-Path -LiteralPath $errLog) {
            $errText = Get-Content -LiteralPath $errLog -Raw -ErrorAction SilentlyContinue
            if (-not [string]::IsNullOrWhiteSpace($errText)) {
                foreach ($el in ($errText -split "`r?`n")) {
                    if (-not [string]::IsNullOrWhiteSpace($el)) { & $emitLog "[STDERR] $($el.Trim())" "Error" }
                }
            }
        }
        return [PSCustomObject]@{ Success = ($proc.ExitCode -eq 0); ExitCode = $proc.ExitCode }
    } catch {
        & $emitLog "[ERROR] $($_.Exception.Message)" "Error"
        return [PSCustomObject]@{ Success = $false; ExitCode = -1 }
    } finally {
        foreach ($ek in $prevEnv.Keys) {
            try { [Environment]::SetEnvironmentVariable([string]$ek, $prevEnv[$ek], "Process") } catch {}
        }
        Remove-Item -LiteralPath $tmpPs1, $outLog, $errLog -Force -ErrorAction SilentlyContinue
    }
}

# ==============================================================================
# STAGE 3: MAINTENANCE, CU/PU UPGRADE & ORPHAN SQL DATABASE CLEANUP ENGINE
# ==============================================================================
function Get-SPFarmMaintenanceStatus {
    param([string]$HiveShort = "15")
    $servicesList = New-Object System.Collections.Generic.List[object]
    foreach ($sn in @("SPTimerV4", "SPAdminV4", "SPTraceV4", "W3SVC", "WAS", "AppFabricCachingService", "MSSQL`$SHAREPOINT")) {
        $svc = Get-Service -Name $sn -ErrorAction SilentlyContinue
        if ($svc) {
            $servicesList.Add([PSCustomObject]@{
                Name   = $svc.Name
                Status = [string]$svc.Status
            })
        }
    }

    # PowerShell 2.0 / CLR 2.0 compatible probe (required for SharePoint 2010 Hive 14)
    $probeCode = @'
$ErrorActionPreference = 'Stop'
if (-not (Get-Command Get-SPFarm -ErrorAction SilentlyContinue) -and (-not (Get-PSSnapin -Name 'Microsoft.SharePoint.PowerShell' -ErrorAction SilentlyContinue))) {
    Add-PSSnapin 'Microsoft.SharePoint.PowerShell' -ErrorAction Stop
}
$farm = Get-SPFarm
$prod = try { Get-SPProduct -Local } catch { $null }
$prodStatus = if ($prod) { ($prod.Servers | Select-Object -First 1).Status } else { "Unknown" }
if (-not $prodStatus -and $prod) { $prodStatus = [string]$prod.InstallationStatus }
$dbs = New-Object System.Collections.ArrayList
foreach ($dbObj in @(Get-SPDatabase | Sort-Object Name)) {
    $null = $dbs.Add(@{
        Name         = [string]$dbObj.Name
        Type         = [string]$dbObj.Type
        Version      = [string]$dbObj.Version
        NeedsUpgrade = [bool]$dbObj.NeedsUpgrade
        Status       = [string]$dbObj.Status
    })
}
$payload = @{
    Connected     = $true
    FarmName      = [string]$farm.Name
    BuildVersion  = [string]$farm.BuildVersion
    FarmNeedsUpg  = [bool]$farm.NeedsUpgrade
    ProductStatus = [string]$prodStatus
    Databases     = $dbs.ToArray()
}
if (Get-Command ConvertTo-Json -ErrorAction SilentlyContinue) {
    $payload | ConvertTo-Json -Depth 4
} else {
    Add-Type -AssemblyName System.Web.Extensions -ErrorAction Stop
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = 67108864
    $ser.Serialize($payload)
}
'@

    $probeDir = if (Get-Command Get-SPRuntimeDirectory -ErrorAction SilentlyContinue) { Get-SPRuntimeDirectory } else { $env:TEMP }
    $tmpProbe = Join-Path $probeDir ("sp_probe_" + [Guid]::NewGuid().ToString("N") + ".ps1")
    $farmData = $null
    $probeErr = ""
    try {
        [System.IO.File]::WriteAllText($tmpProbe, $probeCode, (New-Object System.Text.UTF8Encoding($true)))
        if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
            Set-SPPrivateStateFileAcl -FilePath $tmpProbe
        }
        if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4 -and (Get-Command Repair-SPNet20MachineConfigForPs2 -ErrorAction SilentlyContinue)) {
            $null = Repair-SPNet20MachineConfigForPs2
        }
        $psExe = if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4 -and (Get-Command Get-SPPowerShell20Exe -ErrorAction SilentlyContinue)) {
            Get-SPPowerShell20Exe
        } elseif (Get-Command Get-SPNativePowerShellExe -ErrorAction SilentlyContinue) {
            Get-SPNativePowerShellExe
        } else {
            "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe"
        }
        if (-not (Test-Path -LiteralPath $psExe)) { $psExe = "powershell.exe" }
        $argsList = if ($HiveShort -eq "14" -and [Environment]::Version.Major -ge 4) {
            @("-Version", "2.0", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $tmpProbe)
        } else {
            @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $tmpProbe)
        }
        $rawOut = (& $psExe @argsList 2>&1 | Out-String).Trim()
        if ($rawOut -match '(?s)(\{.*\})') {
            $farmData = $matches[1] | ConvertFrom-Json
        } else {
            $probeErr = $rawOut
        }
    } catch {
        $probeErr = $_.Exception.Message
    } finally {
        Remove-Item -LiteralPath $tmpProbe -Force -ErrorAction SilentlyContinue
    }

    return [PSCustomObject]@{
        FarmConnected = [bool]($farmData -and $farmData.Connected)
        FarmName      = if ($farmData) { [string]$farmData.FarmName } else { "" }
        BuildVersion  = if ($farmData) { [string]$farmData.BuildVersion } else { "" }
        FarmNeedsUpg  = if ($farmData) { [bool]$farmData.FarmNeedsUpg } else { $false }
        ProductStatus = if ($farmData) { [string]$farmData.ProductStatus } else { "" }
        Databases     = if ($farmData -and $farmData.Databases) { @($farmData.Databases) } else { @() }
        Services      = $servicesList.ToArray()
        ErrorMessage  = $probeErr
    }
}

function Get-SPSqlSharePointDatabases {
    param(
        [Parameter(Mandatory = $true)][string]$TargetServer,
        [string]$ActiveConfigDbName = "",
        [string[]]$ActiveFarmDatabaseNames = @()
    )
    $list = New-Object System.Collections.Generic.List[object]
    $errMsg = ""
    $conn = $null
    $activeDbSet = New-Object "System.Collections.Generic.HashSet[string]" ([System.StringComparer]::OrdinalIgnoreCase)
    if (-not [string]::IsNullOrWhiteSpace($ActiveConfigDbName)) { $null = $activeDbSet.Add($ActiveConfigDbName.Trim()) }
    foreach ($af in @($ActiveFarmDatabaseNames)) {
        if (-not [string]::IsNullOrWhiteSpace($af)) { $null = $activeDbSet.Add($af.Trim()) }
    }
    try {
        $cs = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
            New-SPSqlSafeConnectionString -ServerInstance $TargetServer -Database "master" -ConnectTimeout 6
        } else {
            $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $csb["Data Source"] = $TargetServer
            $csb["Initial Catalog"] = "master"
            $csb["Integrated Security"] = $true
            $csb["Encrypt"] = $false
            $csb["TrustServerCertificate"] = $true
            $csb["Connect Timeout"] = 6
            $csb.ConnectionString
        }
        $conn = New-Object System.Data.SqlClient.SqlConnection($cs)
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $rdr = $null
        try {
            $cmd.CommandTimeout = 10
            $cmd.CommandText = @"
SELECT
    d.name,
    d.state_desc,
    d.create_date,
    CAST(ISNULL(SUM(CAST(mf.size AS BIGINT)) * 8.0 / 1024.0, 0) AS DECIMAL(12,1)) AS size_mb
FROM sys.databases d
LEFT JOIN sys.master_files mf ON d.database_id = mf.database_id
WHERE d.database_id > 4
  AND (
      d.name LIKE N'SharePoint[_]%'
      OR d.name LIKE N'WSS[_]%'
      OR d.name LIKE N'SP[_]%'
      OR d.name LIKE N'StateService%'
      OR d.name LIKE N'Search[_]Service[_]Application%'
      OR d.name LIKE N'Bdc[_]Service%'
      OR d.name LIKE N'Managed[_]Metadata%'
      OR d.name LIKE N'ManagedMetadata%'
      OR d.name LIKE N'Secure[_]Store%'
      OR d.name LIKE N'SecureStore%'
      OR d.name LIKE N'AppManagement%'
      OR d.name LIKE N'AppMng%'
      OR d.name LIKE N'SubscriptionSettings%'
      OR d.name LIKE N'User Profile%'
      OR d.name LIKE N'Profile DB%'
      OR d.name LIKE N'Social DB%'
      OR d.name LIKE N'Sync DB%'
      OR d.name LIKE N'UsageAndHealth%'
      OR d.name LIKE N'WordAutomation%'
  )
GROUP BY d.name, d.state_desc, d.create_date
ORDER BY d.name
"@
            $rdr = $cmd.ExecuteReader()
            while ($rdr.Read()) {
                $dbName = [string]$rdr["name"]
                $isActiveCfg = (-not [string]::IsNullOrWhiteSpace($ActiveConfigDbName) -and ($dbName -ieq $ActiveConfigDbName))
                $isActiveAny = $activeDbSet.Contains($dbName)
                $list.Add([PSCustomObject]@{
                    Name             = $dbName
                    StateDesc        = [string]$rdr["state_desc"]
                    CreateDate       = ([datetime]$rdr["create_date"]).ToString("yyyy-MM-dd HH:mm")
                    SizeMB           = [string]$rdr["size_mb"]
                    IsActiveConfigDb = ($isActiveCfg -or $isActiveAny)
                })
            }
        } finally {
            if ($rdr) { try { $rdr.Close(); $rdr.Dispose() } catch {} }
            if ($cmd) { try { $cmd.Dispose() } catch {} }
        }
    } catch {
        $errMsg = $_.Exception.Message
    } finally {
        if ($conn) {
            try { if ($conn.State -ne [System.Data.ConnectionState]::Closed) { $conn.Close() } } catch {}
            try { $conn.Dispose() } catch {}
        }
    }
    return [PSCustomObject]@{
        Success      = [string]::IsNullOrWhiteSpace($errMsg)
        Databases    = $list.ToArray()
        ErrorMessage = $errMsg
    }
}

function Remove-SPSqlOrphanDatabases {
    param(
        [Parameter(Mandatory = $true)][string]$TargetServer,
        [Parameter(Mandatory = $true)][string[]]$DatabaseNames,
        [string]$ProtectedConfigDbName = "",
        [string[]]$ProtectedDatabaseNames = @(),
        [scriptblock]$OnLog = $null
    )
    $emitLog = {
        param([string]$Msg, [string]$Level = "Info")
        if ($OnLog) { & $OnLog $Msg $Level }
    }
    $protectedSet = New-Object "System.Collections.Generic.HashSet[string]" ([System.StringComparer]::OrdinalIgnoreCase)
    if (-not [string]::IsNullOrWhiteSpace($ProtectedConfigDbName)) { $null = $protectedSet.Add($ProtectedConfigDbName.Trim()) }
    foreach ($pd in @($ProtectedDatabaseNames)) {
        if (-not [string]::IsNullOrWhiteSpace($pd)) { $null = $protectedSet.Add($pd.Trim()) }
    }
    $dropped = New-Object System.Collections.Generic.List[string]
    $failed  = New-Object System.Collections.Generic.List[string]
    $conn = $null
    try {
        $cs = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
            New-SPSqlSafeConnectionString -ServerInstance $TargetServer -Database "master" -ConnectTimeout 10
        } else {
            $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $csb["Data Source"] = $TargetServer
            $csb["Initial Catalog"] = "master"
            $csb["Integrated Security"] = $true
            $csb["Encrypt"] = $false
            $csb["TrustServerCertificate"] = $true
            $csb["Connect Timeout"] = 10
            $csb.ConnectionString
        }
        $conn = New-Object System.Data.SqlClient.SqlConnection($cs)
        $conn.Open()
        foreach ($db in $DatabaseNames) {
            if ([string]::IsNullOrWhiteSpace($db)) { continue }
            if ($protectedSet.Contains($db.Trim())) {
                & $emitLog "[SKIP] Refused to drop active farm database: $db (disconnect/dismount first!)" "Warning"
                $failed.Add($db)
                continue
            }
            $safeDb = $db -replace '\]', ']]'
            $cmd = $null
            try {
                $cmd = $conn.CreateCommand()
                $cmd.CommandTimeout = 60
                # Handle OFFLINE/SUSPECT/EMERGENCY databases safely before SET SINGLE_USER
                $cmd.CommandText = "IF EXISTS (SELECT 1 FROM sys.databases WHERE name = @dbName AND state_desc = 'ONLINE') BEGIN ALTER DATABASE [$safeDb] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; END; DROP DATABASE [$safeDb];"
                $null = $cmd.Parameters.AddWithValue("@dbName", $db)
                $null = $cmd.ExecuteNonQuery()
                $dropped.Add($db)
                & $emitLog "[OK] Dropped SQL database: $db" "Success"
            } catch {
                $failed.Add($db)
                & $emitLog "[ERROR] Failed to drop '$db': $($_.Exception.Message)" "Error"
            } finally {
                if ($cmd) { try { $cmd.Dispose() } catch {} }
            }
        }
    } catch {
        & $emitLog "[ERROR] SQL connection failed: $($_.Exception.Message)" "Error"
    } finally {
        if ($conn) {
            try { if ($conn.State -ne [System.Data.ConnectionState]::Closed) { $conn.Close() } } catch {}
            try { $conn.Dispose() } catch {}
        }
    }
    return [PSCustomObject]@{
        Dropped = $dropped.ToArray()
        Failed  = $failed.ToArray()
    }
}
