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
    $skipDistCache = [bool]($Config.ContainsKey('SkipRegisterAsDistributedCacheHost') -and $Config.SkipRegisterAsDistributedCacheHost)
    $skipDcArg = if ($skipDistCache -and ($op -in @("Create", "Connect")) -and ($edCodeCfg -notin @("SPF2010", "SPS2010")) -and ((-not $UseMinRole) -or ($safeRole -in @("", "Custom")))) { " -skipregisterasdistributedcachehost" } else { "" }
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
                Args       = "-cmd configdb -connect -server $srvE -database $dbE$dbEncArg -passphrase $phrE$roleArg$skipDcArg"
                MaskedArgs = "-cmd configdb -connect -server $srvE -database $dbE$dbEncArg -passphrase `"********`"$roleArg$skipDcArg"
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
                Args       = "-cmd configdb -create -server $srvE -database $dbE$dbEncArg -user $usrE -password $pwdE -passphrase $phrE -admincontentdatabase $admE$roleArg$skipDcArg"
                MaskedArgs = "-cmd configdb -create -server $srvE -database $dbE$dbEncArg -user $usrE -password `"********`" -passphrase `"********`" -admincontentdatabase $admE$roleArg$skipDcArg"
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
            FixEn   = "Open Tab 3 ('Repair, CU Upgrade & Cleanup') -> 'Scan SQL Server' -> select orphaned SharePoint_Config / SharePoint_AdminContent databases and drop them before retrying."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 3 ('Naprawa, Upgrade CU i Czyszczenie') -> 'Skanuj SQL Server' -> zaznacz osierocone bazy SharePoint_Config / SharePoint_AdminContent i usu$([char]0x0144) je przed ponown$([char]0x0105) pr$([char]0x00F3)b$([char]0x0105)."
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
            FixEn   = "Purge stale Microsoft.SharePoint.ni.dll under C:\Windows\assembly\NativeImages_v4.0.30319_64\Microsoft.SharePoint, rebuild via ngen.exe (after patching Microsoft.SharePoint.dll), drop orphaned Config/AdminContent DBs on Tab 3, and re-run PSConfig."
            FixPl   = "Usu$([char]0x0144) nieaktualny obraz NGEN Microsoft.SharePoint.ni.dll z C:\Windows\assembly\NativeImages_v4.0.30319_64\Microsoft.SharePoint, odbuduj go przez ngen.exe (po patchu Microsoft.SharePoint.dll), usu$([char]0x0144) osierocone bazy na zak$([char]0x0142)adce 3 i pon$([char]0x00F3)w PSConfig."
        },
        @{
            Id = "DISTRIBUTED_CACHE"
            Pattern = '(?i)(AppFabric|SPDistributedCache|CacheHost|ERRCA0017|DistributedCacheService|cacheHostInfo is null)'
            TitleEn = "AppFabric / Distributed Cache cluster failure"
            TitlePl = "Problem z us$([char]0x0142)ug$([char]0x0105) AppFabric / Distributed Cache"
            FixEn   = "Open Tab 3 and run 'Repair Distributed Cache' (rebuilds AppFabric host registration, firewall ports 22233-22236, and cluster config)."
            FixPl   = "Otw$([char]0x00F3)rz zak$([char]0x0142)adk$([char]0x0119) 3 i kliknij 'Napraw Distributed Cache' (odbuduje rejestracj$([char]0x0119) hosta AppFabric, regu$([char]0x0142)y zapory 22233-22236 i konfiguracj$([char]0x0119) klastra)."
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
            FixEn   = "Open Tab 3 -> 'Run CU/PU Upgrade (PSConfig B2B + DB)' or ensure the same SharePoint Cumulative Update is installed on all farm servers."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 3 -> 'Uruchom Upgrade po CU/PU (PSConfig B2B + DB)' i upewnij si$([char]0x0119), $([char]0x017C)e wszystkie serwery maj$([char]0x0105) ten sam poziom CU."
        },
        @{
            Id = "CONFIG_CACHE"
            Pattern = '(?i)(SPUpdatedConcurrencyException|cache\.ini|InvalidObject|SPPersistedObject|concurrency)'
            TitleEn = "SharePoint Configuration Cache corruption / concurrency conflict"
            TitlePl = "Uszkodzenie SharePoint Configuration Cache lub konflikt wsp$([char]0x00F3)$([char]0x0142)bie$([char]0x017C)no$([char]0x015B)ci"
            FixEn   = "Open Tab 3 -> click 'Clear Config Cache' (stops SPTimerV4, clears XML cache, resets cache.ini to 1, restarts SPTimerV4) and re-run PSConfig."
            FixPl   = "Przejd$([char]0x017A) do zak$([char]0x0142)adki 3 -> kliknij 'Wyczy$([char]0x015B)$([char]0x0107) Config Cache' (czy$([char]0x015B)ci XML i resetuje cache.ini do 1) oraz pon$([char]0x00F3)w PSConfig."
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
            FixEn   = "Run 'Repair Services & Proxies' on Tab 3 and verify W3SVC/WAS + .NET 4.x WCF HTTP Activation features."
            FixPl   = "Uruchom 'Napraw us$([char]0x0142)ugi i Proxy' w zak$([char]0x0142)adce 3 oraz sprawd$([char]0x017A) us$([char]0x0142)ugi W3SVC/WAS i funkcje WCF HTTP Activation."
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
    $rawDisplayPrefix = if ($Spec.ContainsKey('RawPrefix') -and $null -ne $Spec.RawPrefix) {
        ([string]$Spec.RawPrefix).Trim()
    } elseif ($Spec.ContainsKey('DbPrefix') -and $null -ne $Spec.DbPrefix) {
        ([string]$Spec.DbPrefix).Trim()
    } else {
        "SP-"
    }
    $rawDbPrefix = if ($Spec.ContainsKey('DbPrefix') -and $null -ne $Spec.DbPrefix) {
        ([string]$Spec.DbPrefix).Trim()
    } elseif ($Spec.ContainsKey('RawPrefix') -and $null -ne $Spec.RawPrefix) {
        ([string]$Spec.RawPrefix).Trim()
    } else {
        "SP_"
    }
    $dbPrefix = ($rawDbPrefix -replace '-', '_')
    $svcPoolName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.ServiceAppPoolName)) {
        ([string]$Spec.ServiceAppPoolName).Trim()
    } else {
        "${rawDisplayPrefix}SharePoint Web Services Default"
    }
    $svcAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.ServicesAccount)) { ([string]$Spec.ServicesAccount).Trim() } else { ([string]$Spec.FarmAccount).Trim() }
    $appPoolAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.AppPoolAccount)) { ([string]$Spec.AppPoolAccount).Trim() } else { $svcAccount }
    $searchAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SearchAccount)) { ([string]$Spec.SearchAccount).Trim() } else { $svcAccount }
    $crawlAccount = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.CrawlAccount)) { ([string]$Spec.CrawlAccount).Trim() } else { "" }
    $accPass = [string]$Spec.AccountPassword
    $useSepPass = ($Spec.ContainsKey('UseSeparatePasswords') -and [bool]$Spec.UseSeparatePasswords)
    $appPoolPass  = if ($Spec.ContainsKey('AppPoolPassword')  -and (-not [string]::IsNullOrEmpty([string]$Spec.AppPoolPassword))  -and ($useSepPass -or (-not $Spec.ContainsKey('UseSeparatePasswords')))) { [string]$Spec.AppPoolPassword }  else { "" }
    $servicesPass = if ($Spec.ContainsKey('ServicesPassword') -and (-not [string]::IsNullOrEmpty([string]$Spec.ServicesPassword)) -and ($useSepPass -or (-not $Spec.ContainsKey('UseSeparatePasswords')))) { [string]$Spec.ServicesPassword } else { "" }
    $searchPass   = if ($Spec.ContainsKey('SearchPassword')   -and (-not [string]::IsNullOrEmpty([string]$Spec.SearchPassword))   -and ($useSepPass -or (-not $Spec.ContainsKey('UseSeparatePasswords')))) { [string]$Spec.SearchPassword }   else { "" }
    $crawlPass    = if ($Spec.ContainsKey('CrawlPassword')    -and (-not [string]::IsNullOrEmpty([string]$Spec.CrawlPassword))    -and ($useSepPass -or (-not $Spec.ContainsKey('UseSeparatePasswords')))) { [string]$Spec.CrawlPassword }    else { "" }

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
    $managedEntries = New-Object System.Collections.Generic.List[hashtable]
    $seenManaged = @{}
    $addManagedEntry = {
        param([string]$AcctName, [string]$PassVarName)
        if ([string]::IsNullOrWhiteSpace($AcctName) -or $AcctName -match '(?i)Network\s*Service') { return }
        $keyLower = $AcctName.Trim().ToLowerInvariant()
        if (-not $seenManaged.ContainsKey($keyLower)) {
            $seenManaged[$keyLower] = $true
            $managedEntries.Add(@{ Account = $AcctName.Trim(); PassVar = $PassVarName })
        }
    }
    if ($Spec.RegisterAppPoolAccount)  { & $addManagedEntry $appPoolAccount '$secAppPoolPass' }
    if ($Spec.RegisterServicesAccount) { & $addManagedEntry $svcAccount     '$secServicesPass' }
    if ($Spec.RegisterSearchAccount -or $Spec.SvcSearch) { & $addManagedEntry $searchAccount '$secSearchPass' }
    if ($Spec.RegisterFarmAccount)     { & $addManagedEntry ([string]$Spec.FarmAccount) '$secAccPass' }

    if ($UseEnvironmentSecrets) {
        $null = $sb.AppendLine('$rawAccPass = [string]$env:SPWIZ_ACC_PASS')
        $null = $sb.AppendLine('$rawAppPoolPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_APPPOOL_PASS)) { [string]$env:SPWIZ_APPPOOL_PASS } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawServicesPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_SERVICES_PASS)) { [string]$env:SPWIZ_SERVICES_PASS } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawSearchPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_SEARCH_PASS)) { [string]$env:SPWIZ_SEARCH_PASS } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawCrawlPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_CRAWL_PASS)) { [string]$env:SPWIZ_CRAWL_PASS } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawFarmPassphrase = [string]$env:SPWIZ_FARM_PASSPHRASE')
    } else {
        $null = $sb.AppendLine('$rawAccPass = if ($env:SPWIZ_ACC_PASS) { [string]$env:SPWIZ_ACC_PASS } else { ' + (& $sq $accPass) + ' }')
        $null = $sb.AppendLine('$rawAppPoolPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_APPPOOL_PASS)) { [string]$env:SPWIZ_APPPOOL_PASS } elseif (-not [string]::IsNullOrEmpty(' + (& $sq $appPoolPass) + ')) { ' + (& $sq $appPoolPass) + ' } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawServicesPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_SERVICES_PASS)) { [string]$env:SPWIZ_SERVICES_PASS } elseif (-not [string]::IsNullOrEmpty(' + (& $sq $servicesPass) + ')) { ' + (& $sq $servicesPass) + ' } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawSearchPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_SEARCH_PASS)) { [string]$env:SPWIZ_SEARCH_PASS } elseif (-not [string]::IsNullOrEmpty(' + (& $sq $searchPass) + ')) { ' + (& $sq $searchPass) + ' } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawCrawlPass = if (-not [string]::IsNullOrEmpty([string]$env:SPWIZ_CRAWL_PASS)) { [string]$env:SPWIZ_CRAWL_PASS } elseif (-not [string]::IsNullOrEmpty(' + (& $sq $crawlPass) + ')) { ' + (& $sq $crawlPass) + ' } else { $rawAccPass }')
        $null = $sb.AppendLine('$rawFarmPassphrase = if ($env:SPWIZ_FARM_PASSPHRASE) { [string]$env:SPWIZ_FARM_PASSPHRASE } else { ' + (& $sq ([string]$Spec.FarmPassphrase)) + ' }')
    }
    $null = $sb.AppendLine('$secAccPass = $null')
    $null = $sb.AppendLine('if (-not [string]::IsNullOrEmpty($rawAccPass)) { $secAccPass = ConvertTo-SecureString $rawAccPass -AsPlainText -Force }')
    $null = $sb.AppendLine('$secAppPoolPass = if (-not [string]::IsNullOrEmpty($rawAppPoolPass)) { ConvertTo-SecureString $rawAppPoolPass -AsPlainText -Force } else { $secAccPass }')
    $null = $sb.AppendLine('$secServicesPass = if (-not [string]::IsNullOrEmpty($rawServicesPass)) { ConvertTo-SecureString $rawServicesPass -AsPlainText -Force } else { $secAccPass }')
    $null = $sb.AppendLine('$secSearchPass = if (-not [string]::IsNullOrEmpty($rawSearchPass)) { ConvertTo-SecureString $rawSearchPass -AsPlainText -Force } else { $secAccPass }')
    $null = $sb.AppendLine('$secCrawlPass = if (-not [string]::IsNullOrEmpty($rawCrawlPass)) { ConvertTo-SecureString $rawCrawlPass -AsPlainText -Force } else { $secAccPass }')

    if ($managedEntries.Count -gt 0) {
        $null = $sb.AppendLine("# --- 1. REGISTER MANAGED ACCOUNTS ---")
        foreach ($me in $managedEntries) {
            $maQ = & $sq $me.Account
            $pv  = $me.PassVar
            $null = $sb.AppendLine("try {")
            $null = $sb.AppendLine("    `$existingMa = Get-SPManagedAccount -Identity $maQ -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("    if (-not `$existingMa) {")
            $null = $sb.AppendLine("        if (`$null -eq $pv) { throw 'Service account password is empty.' }")
            $null = $sb.AppendLine("        `$credMa = New-Object System.Management.Automation.PSCredential($maQ, $pv)")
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

    # 2A. State Service (SharePoint Server 2010–SE and SharePoint Foundation 2013)
    if ($Spec.SvcState -and ((-not $isFoundation) -or ($HiveShort -ne "14"))) {
        $dbNameQ = & $sq "${dbPrefix}StateService"
        $null = $sb.AppendLine("# --- SERVICE: State Service ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command New-SPStateServiceApplication -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$stApp = Get-SPStateServiceApplication -ErrorAction SilentlyContinue | Select-Object -First 1")
        $null = $sb.AppendLine("        if (-not `$stApp) {")
        $null = $sb.AppendLine("            `$stApp = New-SPStateServiceApplication -Name 'State Service'")
        $null = $sb.AppendLine("            `$stDb = New-SPStateServiceDatabase -Name $dbNameQ -ServiceApplication `$stApp")
        $null = $sb.AppendLine("            `$null = New-SPStateServiceApplicationProxy -Name 'State Service Proxy' -ServiceApplication `$stApp -DefaultProxyGroup")
        $null = $sb.AppendLine("            try {")
        $null = $sb.AppendLine("                `$farmDefAcctSt = (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount")
        $null = $sb.AppendLine("                if (`$farmDefAcctSt -and (-not [string]::IsNullOrEmpty([string]`$farmDefAcctSt.Name)) -and `$stDb.PSObject.Methods['GrantAccessToProcessIdentity']) {")
        $null = $sb.AppendLine("                    `$stDb.GrantAccessToProcessIdentity([string]`$farmDefAcctSt.Name)")
        $null = $sb.AppendLine("                }")
        $null = $sb.AppendLine("            } catch {}")
        $null = $sb.AppendLine("            if ((Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue) -and (`$stDb.NeedsUpgrade -eq `$true -or ([string]`$stDb.IsBackwardsCompatible -eq 'False'))) {")
        $null = $sb.AppendLine("                try { `$null = Initialize-SPStateServiceDatabase -Identity `$stDb -ErrorAction SilentlyContinue } catch {}")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("            Write-Output ('[OK] Provisioned State Service (DB: ' + $dbNameQ + ')')")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] State Service already exists.' }")
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] State Service cmdlet unavailable on this SharePoint SKU.' }")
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
        $null = $sb.AppendLine("    # Known SP2013/2016 bug: New-SPUsageApplication creates SPUsageApplicationProxy in Disabled/Stopped state until Provision() is called")
        $null = $sb.AppendLine("    `$uProxies = @(Get-SPServiceApplicationProxy -ErrorAction SilentlyContinue | Where-Object { `$_.GetType().Name -eq 'SPUsageApplicationProxy' -or `$_.TypeName -like '*Usage and Health*' })")
        $null = $sb.AppendLine("    foreach (`$uPrx in `$uProxies) {")
        $null = $sb.AppendLine("        if ([string]`$uPrx.Status -ne 'Online') {")
        $null = $sb.AppendLine("            `$uPrx.Provision()")
        $null = $sb.AppendLine("            Write-Output '[OK] Provisioned Usage and Health Data Collection Proxy (Status: Online).'")
        $null = $sb.AppendLine("        }")
        $null = $sb.AppendLine("        try {")
        $null = $sb.AppendLine("            `$defPgU = Get-SPServiceApplicationProxyGroup -Default -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("            if (`$defPgU -and (-not (`$defPgU.Proxies | Where-Object { `$_.Id -eq `$uPrx.Id }))) {")
        $null = $sb.AppendLine("                `$null = Add-SPServiceApplicationProxyGroupMember -Identity `$defPgU -Member `$uPrx -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("        } catch {}")
        $null = $sb.AppendLine("    }")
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

    # 2D. Secure Store Service (SharePoint Server 2010–SE and SharePoint Foundation 2013)
    if ($Spec.SvcSecureStore -and ((-not $isFoundation) -or ($HiveShort -ne "14"))) {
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
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] Secure Store Service cmdlet unavailable on this SharePoint SKU.' }")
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
        $null = $sb.AppendLine("        if (`$amProxy) { try { `$null = Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$amProxy -ErrorAction SilentlyContinue } catch {} }")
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
        $null = $sb.AppendLine("        if (`$ss2Proxy) { try { `$null = Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$ss2Proxy -ErrorAction SilentlyContinue } catch {} }")
        $null = $sb.AppendLine("        Write-Output '[OK] Provisioned Subscription Settings Service Proxy.'")
        $null = $sb.AppendLine("    }")
        $cfgAppDom = if ($Spec.ContainsKey('ConfigureAppDomain') -and $null -ne $Spec.ConfigureAppDomain) { [bool]$Spec.ConfigureAppDomain } else { $true }
        if ($cfgAppDom) {
            $appDomVal = if ($Spec.ContainsKey('AppDomain') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.AppDomain)) { ([string]$Spec.AppDomain).Trim() } else { "" }
            $appPfxVal = if ($Spec.ContainsKey('AppPrefix') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.AppPrefix)) { ([string]$Spec.AppPrefix).Trim() } else { "app" }
            $appDomQ = & $sq $appDomVal
            $appPfxQ = & $sq $appPfxVal
            $null = $sb.AppendLine("    try {")
            $null = $sb.AppendLine("        `$effAppDom = $appDomQ")
            $null = $sb.AppendLine("        if ([string]::IsNullOrEmpty(`$effAppDom)) {")
            $null = $sb.AppendLine("            `$csAppD = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("            if (`$csAppD -and `$csAppD.PartOfDomain -and (-not [string]::IsNullOrEmpty(([string]`$csAppD.Domain).Trim()))) { `$effAppDom = 'apps.' + ([string]`$csAppD.Domain).Trim().ToLower() }")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("        if ((-not [string]::IsNullOrEmpty(`$effAppDom)) -and (Get-Command Set-SPAppDomain -ErrorAction SilentlyContinue)) {")
            $null = $sb.AppendLine("            `$curAppDom = try { [string](Get-SPAppDomain -ErrorAction SilentlyContinue) } catch { '' }")
            $null = $sb.AppendLine("            if ([string]::IsNullOrEmpty(`$curAppDom)) {")
            $null = $sb.AppendLine("                `$null = Set-SPAppDomain -AppDomain `$effAppDom -Confirm:`$false -ErrorAction Stop")
            $null = $sb.AppendLine("                Write-Output ('[OK] Configured SharePoint App Domain: ' + `$effAppDom + ' (note: add wildcard DNS *.' + `$effAppDom + ' -> WFE IP before opening Add-ins).')")
            $null = $sb.AppendLine("            } else { Write-Output ('[INFO] SharePoint App Domain already configured: ' + `$curAppDom) }")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("        if ((-not [string]::IsNullOrEmpty($appPfxQ)) -and (Get-Command Set-SPAppSiteSubscriptionName -ErrorAction SilentlyContinue)) {")
            $null = $sb.AppendLine("            `$null = Set-SPAppSiteSubscriptionName -Name $appPfxQ -Confirm:`$false -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("            Write-Output ('[OK] Configured SharePoint App Prefix: ' + $appPfxQ)")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("    } catch { Write-Output ('[WARN] SharePoint App Domain configuration note: ' + `$_.Exception.Message) }")
        }
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] App Management / Subscription Settings: ' + `$_.Exception.Message) }")
    }

    # 2H. Search Service (SPF2010 native SPSearch4 via stsadm -o spsearch; SP2013+ / SPS2010 Enterprise Search Service Application)
    if ($Spec.SvcSearch) {
        $srchDbQ = & $sq "${dbPrefix}Search"
        $srchPoolNameQ = & $sq "${rawDisplayPrefix}SharePoint Search Service Pool"
        $srchAccQ = & $sq $searchAccount
        if ($isFoundation -and $HiveShort -eq "14") {
            $useDedicatedCrawl14 = (-not [string]::IsNullOrWhiteSpace($crawlAccount) -and $crawlAccount -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$')
            $crawlEff14 = if ($useDedicatedCrawl14) { $crawlAccount } else { $searchAccount }
            $crawl14PassVar = if ($useDedicatedCrawl14) { '$rawCrawlPass' } else { '$rawSearchPass' }
            $crawl14Q = & $sq $crawlEff14
            $null = $sb.AppendLine("# --- SERVICE: SharePoint Foundation 2010 Search (SPSearch4) ---")
            $null = $sb.AppendLine("try {")
            $null = $sb.AppendLine("    `$stsadm14 = Join-Path `$env:CommonProgramFiles 'Microsoft Shared\Web Server Extensions\14\BIN\stsadm.exe'")
            $null = $sb.AppendLine("    if (-not (Test-Path -LiteralPath `$stsadm14)) { throw ('stsadm.exe (Hive 14) not found at ' + `$stsadm14) }")
            $null = $sb.AppendLine("    `$sqlSrvSrch14 = (Get-SPDatabase | Select-Object -First 1).Server.Name")
            $null = $sb.AppendLine("    `$spSrchArgs = @('-o', 'spsearch', '-action', 'start', '-databaseserver', `$sqlSrvSrch14, '-databasename', $srchDbQ)")
            $null = $sb.AppendLine("    if ((-not [string]::IsNullOrEmpty($srchAccQ)) -and ($srchAccQ -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') -and (-not [string]::IsNullOrEmpty(`$rawSearchPass))) {")
            $null = $sb.AppendLine("        `$spSrchArgs += @('-farmserviceaccount', $srchAccQ, '-farmservicepassword', `$rawSearchPass)")
            $null = $sb.AppendLine("    }")
            $null = $sb.AppendLine("    if ((-not [string]::IsNullOrEmpty($crawl14Q)) -and ($crawl14Q -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$') -and (-not [string]::IsNullOrEmpty($crawl14PassVar))) {")
            $null = $sb.AppendLine("        `$spSrchArgs += @('-farmcontentaccessaccount', $crawl14Q, '-farmcontentaccesspassword', $crawl14PassVar)")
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
        $null = $sb.AppendLine("                if ((Get-Command Set-SPEnterpriseSearchService -ErrorAction SilentlyContinue) -and (`$null -ne `$secSearchPass)) {")
        $null = $sb.AppendLine("                    `$null = Set-SPEnterpriseSearchService -Identity `$srchSvcObj -ServiceAccount `$srchMa.Username -ServicePassword `$secSearchPass -ErrorAction Stop")
        $null = $sb.AppendLine("                    Write-Output ('[OK] Configured Search Service process identity via Set-SPEnterpriseSearchService: ' + $srchAccQ)")
        $null = $sb.AppendLine("                    # Let OWSTIMER finish any async SearchRuntimeServiceInstance identity update before starting Search Host Controller (prevents SPUpdatedConcurrencyException leaving SHC stuck in Provisioning)")
        $null = $sb.AppendLine("                    Start-Sleep -Seconds 5")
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
            $null = $sb.AppendLine("    if (`$shcInst -and `$shcInst.Status -ne 'Online') {")
            $null = $sb.AppendLine("        Start-SPServiceInstance -Identity `$shcInst | Out-Null")
            $null = $sb.AppendLine("        Wait-SPServiceInstanceOnline -Instance `$shcInst -TimeoutSeconds 180")
            $null = $sb.AppendLine("        `$shcChk = Get-SPServiceInstance -Identity `$shcInst.Id -ErrorAction SilentlyContinue")
            $null = $sb.AppendLine("        if (`$shcChk -and ([string]`$shcChk.Status -eq 'Provisioning')) {")
            $null = $sb.AppendLine("            `$shcJobs = @(Get-SPTimerJob -ErrorAction SilentlyContinue | Where-Object { `$_.Name -like ('*' + `$shcChk.Id + '*') })")
            $null = $sb.AppendLine("            if (`$shcJobs.Count -eq 0) {")
            $null = $sb.AppendLine("                Write-Output '[INFO] Search Host Controller Service stuck in Provisioning with no active timer job (update conflict) - running synchronous Provision()...'")
            $null = $sb.AppendLine("                try { `$shcChk.Provision() } catch { Write-Output ('[WARN] Search Host Controller synchronous Provision() note: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("            }")
            $null = $sb.AppendLine("        }")
            $null = $sb.AppendLine("    }")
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
            $null = $sb.AppendLine("        if (`$sProxy) { try { `$null = Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$sProxy -ErrorAction SilentlyContinue } catch {} }")
        } else {
            $null = $sb.AppendLine("        if (Get-Command New-SPEnterpriseSearchServiceApplication -ErrorAction SilentlyContinue) {")
            $null = $sb.AppendLine("            `$sApp = New-SPEnterpriseSearchServiceApplication -Name 'Search Service Application' -ApplicationPool `$srchPool -DatabaseName $srchDbQ")
            $null = $sb.AppendLine("            `$sProxy = New-SPEnterpriseSearchServiceApplicationProxy -Name 'Search Service Application Proxy' -SearchApplication `$sApp")
            $null = $sb.AppendLine("            if (`$sProxy) { try { `$null = Add-SPServiceApplicationProxyGroupMember -Identity (Get-SPServiceApplicationProxyGroup -Default) -Member `$sProxy -ErrorAction SilentlyContinue } catch {} }")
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
            $null = $sb.AppendLine("        if (`$null -ne `$secCrawlPass) {")
            $null = $sb.AppendLine("            try {")
            $null = $sb.AppendLine("                `$null = Set-SPEnterpriseSearchServiceApplication -Identity `$sApp -DefaultContentAccessAccountName $crawlQ -DefaultContentAccessAccountPassword `$secCrawlPass -ErrorAction Stop")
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
        $cfgSearchSched = if ($Spec.ContainsKey('ConfigureSearchSchedule') -and $null -ne $Spec.ConfigureSearchSchedule) { [bool]$Spec.ConfigureSearchSchedule } else { $true }
        if ($cfgSearchSched -and $HiveShort -ne "14") {
            $incMins = 30
            if ($Spec.ContainsKey('SearchIncIntervalMinutes') -and $null -ne $Spec.SearchIncIntervalMinutes) {
                $imTry = 0
                if ([int]::TryParse([string]$Spec.SearchIncIntervalMinutes, [ref]$imTry) -and $imTry -ge 5 -and $imTry -le 1440) { $incMins = $imTry }
            }
            $allowedDays = @("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
            $fullDay = if ($Spec.ContainsKey('SearchFullDayOfWeek') -and ($allowedDays -contains [string]$Spec.SearchFullDayOfWeek)) { [string]$Spec.SearchFullDayOfWeek } else { "Sunday" }
            $fullHr = 2
            if ($Spec.ContainsKey('SearchFullHour') -and $null -ne $Spec.SearchFullHour) {
                $fhTry = -1
                if ([int]::TryParse([string]$Spec.SearchFullHour, [ref]$fhTry) -and $fhTry -ge 0 -and $fhTry -le 23) { $fullHr = $fhTry }
            }
            $fullDayQ = & $sq $fullDay
            $null = $sb.AppendLine("        if (Get-Command Set-SPEnterpriseSearchCrawlContentSource -ErrorAction SilentlyContinue) {")
            $null = $sb.AppendLine("            try {")
            $null = $sb.AppendLine("                `$localCsSch = Get-SPEnterpriseSearchCrawlContentSource -SearchApplication `$sApp -ErrorAction SilentlyContinue | Where-Object { `$_.Type -eq 'SharePoint' } | Select-Object -First 1")
            $null = $sb.AppendLine("                if (`$localCsSch) {")
            $null = $sb.AppendLine("                    `$incStartDt  = (Get-Date).Date")
            $null = $sb.AppendLine("                    `$fullStartDt = (Get-Date).Date.AddHours($fullHr)")
            $null = $sb.AppendLine("                    `$null = Set-SPEnterpriseSearchCrawlContentSource -Identity `$localCsSch -ScheduleType Incremental -DailyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleStartDateTime `$incStartDt -CrawlScheduleRepeatInterval $incMins -CrawlScheduleRepeatDuration 1440 -Confirm:`$false -ErrorAction Stop")
            $null = $sb.AppendLine("                    `$null = Set-SPEnterpriseSearchCrawlContentSource -Identity `$localCsSch -ScheduleType Full -WeeklyCrawlSchedule -CrawlScheduleRunEveryInterval 1 -CrawlScheduleDaysOfWeek $fullDayQ -CrawlScheduleStartDateTime `$fullStartDt -Confirm:`$false -ErrorAction Stop")
            $null = $sb.AppendLine("                    Write-Output ('[OK] Configured Search Crawl schedule (Incremental: every $incMins min; Full: ' + $fullDayQ + ' ${fullHr}:00).')")
            $null = $sb.AppendLine("                }")
            $null = $sb.AppendLine("            } catch { Write-Output ('[WARN] Search Crawl schedule note: ' + `$_.Exception.Message) }")
            $null = $sb.AppendLine("        }")
        }
        $null = $sb.AppendLine("        Write-Output ('[OK] Provisioned Search Service Application (DB: ' + $srchDbQ + ')')")
        $null = $sb.AppendLine("    } else { Write-Output '[INFO] Search Service Application cmdlet unavailable.' }")
        $null = $sb.AppendLine("} catch { `$script:Stage2ErrorCount++; Write-Output ('[ERROR] Search Service: ' + `$_.Exception.Message) }")
        }
    }

    # 3. First Web Application & Root Site Collection
    if ($Spec.CreateWebApp) {
        $waName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppName)) { ([string]$Spec.WebAppName).Trim() } elseif (-not [string]::IsNullOrWhiteSpace($rawDisplayPrefix)) { "${rawDisplayPrefix}SharePoint" } else { "SharePoint" }
        $waPort = if ($Spec.WebAppPort -and [int]$Spec.WebAppPort -ge 1 -and [int]$Spec.WebAppPort -le 65535) { [int]$Spec.WebAppPort } else { 80 }
        $waHost = if ($Spec.WebAppHostHeader) { ([string]$Spec.WebAppHostHeader).Trim() } else { "" }
        $waProto = if ($Spec.WebAppUseHttps) { "https" } else { "http" }
        $waContentDb = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppContentDb)) { ([string]$Spec.WebAppContentDb).Trim() } else { "${dbPrefix}WSS_Content_Root" }
        $waPoolName = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.WebAppPoolName)) { ([string]$Spec.WebAppPoolName).Trim() } else { $waName }
        $waAuth = if ($Spec.WebAppAuth) { [string]$Spec.WebAppAuth } else { "ClaimsNTLM" }

        $siteTitle = if (-not [string]::IsNullOrWhiteSpace([string]$Spec.SiteTitle)) { ([string]$Spec.SiteTitle).Trim() } elseif (-not [string]::IsNullOrWhiteSpace($rawDisplayPrefix)) { "${rawDisplayPrefix}SharePoint Intranet" } else { "SharePoint Intranet" }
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

    $cfgUlsLimits = if ($Spec.ContainsKey('ConfigureUlsLimits') -and $null -ne $Spec.ConfigureUlsLimits) { [bool]$Spec.ConfigureUlsLimits } else { $true }
    if ($cfgUlsLimits) {
        $ulsDays = 7
        if ($Spec.ContainsKey('UlsDaysToKeep') -and $null -ne $Spec.UlsDaysToKeep) { $dT = 0; if ([int]::TryParse([string]$Spec.UlsDaysToKeep, [ref]$dT) -and $dT -ge 1 -and $dT -le 365) { $ulsDays = $dT } }
        $ulsGb = 5
        if ($Spec.ContainsKey('UlsMaxDiskGB') -and $null -ne $Spec.UlsMaxDiskGB) { $gT = 0; if ([int]::TryParse([string]$Spec.UlsMaxDiskGB, [ref]$gT) -and $gT -ge 1 -and $gT -le 1000) { $ulsGb = $gT } }
        $usageGb = 5
        if ($Spec.ContainsKey('UsageMaxDiskGB') -and $null -ne $Spec.UsageMaxDiskGB) { $uT = 0; if ([int]::TryParse([string]$Spec.UsageMaxDiskGB, [ref]$uT) -and $uT -ge 1 -and $uT -le 1000) { $usageGb = $uT } }
        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3B. ULS & USAGE LOG RETENTION LIMITS ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command Set-SPDiagnosticConfig -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$null = Set-SPDiagnosticConfig -DaysToKeepLogs $ulsDays -LogMaxDiskSpaceUsageEnabled -LogDiskSpaceUsageGB $ulsGb -EventLogFloodProtectionEnabled -ErrorAction Stop")
        $null = $sb.AppendLine("        Write-Output '[OK] Configured ULS log limits (DaysToKeepLogs=$ulsDays, MaxDiskSpace=$ulsGb GB, FloodProtection=On).'")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    if (Get-Command Set-SPUsageService -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$null = Set-SPUsageService -UsageLogMaxSpaceGB $usageGb -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        Write-Output '[OK] Configured Usage & Health log limit (UsageLogMaxSpaceGB=$usageGb GB).'")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { Write-Output ('[WARN] ULS/Usage log limits note: ' + `$_.Exception.Message) }")
    }

    $skipDcSpec = [bool]($Spec.ContainsKey('SkipRegisterAsDistributedCacheHost') -and $Spec.SkipRegisterAsDistributedCacheHost)
    $cfgDcSize = if ($Spec.ContainsKey('ConfigureDistributedCacheSize') -and $null -ne $Spec.ConfigureDistributedCacheSize) { [bool]$Spec.ConfigureDistributedCacheSize } else { ($HiveShort -ne "14") }
    if ($cfgDcSize -and ($HiveShort -ne "14") -and (-not $skipDcSpec)) {
        $dcSizeMb = 512
        if ($Spec.ContainsKey('DistributedCacheSizeMB') -and $null -ne $Spec.DistributedCacheSizeMB) {
            $dcT = 0
            if ([int]::TryParse([string]$Spec.DistributedCacheSizeMB, [ref]$dcT) -and $dcT -ge 256 -and $dcT -le 16384) { $dcSizeMb = $dcT }
        }
        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3C. DISTRIBUTED CACHE MEMORY ALLOCATION (Update-SPDistributedCacheSize) ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    if (Get-Command Update-SPDistributedCacheSize -ErrorAction SilentlyContinue) {")
        $null = $sb.AppendLine("        `$dcInstS2 = Get-SPServiceInstance -Server `$env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object { `$_.GetType().Name -eq 'SPDistributedCacheServiceInstance' } | Select-Object -First 1")
        $null = $sb.AppendLine("        if (`$dcInstS2 -and ([string]`$dcInstS2.Status -eq 'Online')) {")
        $null = $sb.AppendLine("            `$totRamMb = try { [int][Math]::Floor((Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue).TotalPhysicalMemory / 1MB) } catch { 8192 }")
        $null = $sb.AppendLine("            `$maxSafeDcMb = [Math]::Max(256, [Math]::Min(16384, [int][Math]::Floor(`$totRamMb * 0.40)))")
        $null = $sb.AppendLine("            `$effDcMb = [Math]::Max(256, [Math]::Min($dcSizeMb, `$maxSafeDcMb))")
        $null = $sb.AppendLine("            `$curDcMb = 0")
        $null = $sb.AppendLine("            try {")
        $null = $sb.AppendLine("                Import-Module DistributedCacheAdministration -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("                Use-CacheCluster -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("                `$hFqdnDc = try { [System.Net.Dns]::GetHostEntry(`$env:COMPUTERNAME).HostName } catch { `$env:COMPUTERNAME }")
        $null = $sb.AppendLine("                `$hCfgDc = Get-CacheHostConfig -ComputerName `$hFqdnDc -CachePort 22233 -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("                if (`$hCfgDc -and `$hCfgDc.Size) { `$curDcMb = [int]`$hCfgDc.Size }")
        $null = $sb.AppendLine("            } catch {}")
        $null = $sb.AppendLine("            if (`$curDcMb -ne `$effDcMb) {")
        $null = $sb.AppendLine("                # Pause >1s so Update-SPDistributedCacheSize opens a fresh timestamped DCacheAdministration*.log instead of colliding with Get-CacheHostConfig's open log handle (avoids AppFabric Console Sink debug flood)")
        $null = $sb.AppendLine("                Start-Sleep -Milliseconds 1500")
        $null = $sb.AppendLine("                `$null = Update-SPDistributedCacheSize -CacheSizeInMB `$effDcMb -ErrorAction Stop")
        $null = $sb.AppendLine("                try { `$afS2 = Get-Service -Name 'AppFabricCachingService' -ErrorAction SilentlyContinue; if (`$afS2 -and `$afS2.Status -ne 'Running') { Start-Service -Name 'AppFabricCachingService' -ErrorAction SilentlyContinue } } catch {}")
        $null = $sb.AppendLine("                Write-Output ('[OK] Configured Distributed Cache memory allocation: ' + `$effDcMb + ' MB (Host RAM: ' + `$totRamMb + ' MB).')")
        $null = $sb.AppendLine("            } else {")
        $null = $sb.AppendLine("                Write-Output ('[INFO] Distributed Cache memory allocation already at ' + `$effDcMb + ' MB.')")
        $null = $sb.AppendLine("            }")
        $null = $sb.AppendLine("        } else { Write-Output '[INFO] Distributed Cache instance is not Online on this server - skipping cache size tuning.' }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { Write-Output ('[WARN] Distributed Cache size tuning note: ' + `$_.Exception.Message) }")
    }

    $smtpSrvVal = if ($Spec.ContainsKey('SmtpServer') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SmtpServer)) { ([string]$Spec.SmtpServer).Trim() } else { "" }
    if (-not [string]::IsNullOrWhiteSpace($smtpSrvVal)) {
        $smtpFromVal  = if ($Spec.ContainsKey('SmtpFromAddress') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SmtpFromAddress)) { ([string]$Spec.SmtpFromAddress).Trim() } else { "" }
        $smtpReplyVal = if ($Spec.ContainsKey('SmtpReplyToAddress') -and -not [string]::IsNullOrWhiteSpace([string]$Spec.SmtpReplyToAddress)) { ([string]$Spec.SmtpReplyToAddress).Trim() } else { "" }
        $smtpSrvQ   = & $sq $smtpSrvVal
        $smtpFromQ  = & $sq $smtpFromVal
        $smtpReplyQ = & $sq $smtpReplyVal
        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3D. OUTGOING E-MAIL (SMTP) ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$effSmtpFrom = $smtpFromQ")
        $null = $sb.AppendLine("    if ([string]::IsNullOrEmpty(`$effSmtpFrom)) {")
        $null = $sb.AppendLine("        `$csSmtp = Get-WmiObject Win32_ComputerSystem -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        `$domSmtp = if (`$csSmtp -and `$csSmtp.PartOfDomain -and (-not [string]::IsNullOrEmpty(([string]`$csSmtp.Domain).Trim()))) { ([string]`$csSmtp.Domain).Trim().ToLower() } else { 'local.lan' }")
        $null = $sb.AppendLine("        `$effSmtpFrom = 'sharepoint@' + `$domSmtp")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    `$effSmtpReply = if (-not [string]::IsNullOrEmpty($smtpReplyQ)) { $smtpReplyQ } else { `$effSmtpFrom }")
        $null = $sb.AppendLine("    `$webSvcSmtp = [Microsoft.SharePoint.Administration.SPWebService]::ContentService")
        $null = $sb.AppendLine("    if (`$webSvcSmtp) {")
        $null = $sb.AppendLine("        `$webSvcSmtp.UpdateMailSettings($smtpSrvQ, `$effSmtpFrom, `$effSmtpReply, 65001)")
        $null = $sb.AppendLine("        Write-Output ('[OK] Configured SharePoint Outgoing Email (SMTP: ' + $smtpSrvQ + ', From: ' + `$effSmtpFrom + ', UTF-8).')")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { Write-Output ('[WARN] Outgoing Email (SMTP) note: ' + `$_.Exception.Message) }")
    }

    if ($HiveShort -ne "14") {
        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3E-MUI. CENTRAL ADMINISTRATION MULTILINGUAL USER INTERFACE (MUI) ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$caWaMui = Get-SPWebApplication -IncludeCentralAdministration -ErrorAction SilentlyContinue | Where-Object { `$_.IsAdministrationWebApplication } | Select-Object -First 1")
        $null = $sb.AppendLine("    if (`$caWaMui -and `$caWaMui.Url) {")
        $null = $sb.AppendLine("        `$caSiteMui = Get-SPSite -Identity ([string]`$caWaMui.Url) -ErrorAction SilentlyContinue")
        $null = $sb.AppendLine("        if (`$caSiteMui) {")
        $null = $sb.AppendLine("            try {")
        $null = $sb.AppendLine("                `$caWebMui = `$caSiteMui.RootWeb")
        $null = $sb.AppendLine("                if (`$caWebMui) {")
        $null = $sb.AppendLine("                    try {")
        $null = $sb.AppendLine("                        `$fmMui = if (`$farm -and `$farm.BuildVersion) { [int]`$farm.BuildVersion.Major } else { 15 }")
        $null = $sb.AppendLine("                        `$lpsMui = @([Microsoft.SharePoint.SPLanguageSettings]::GetGlobalInstalledLanguages(`$fmMui))")
        $null = $sb.AppendLine("                        `$muiUpd = `$false")
        $null = $sb.AppendLine("                        if (`$lpsMui.Count -gt 1 -and (-not `$caWebMui.IsMultilingual)) { `$caWebMui.IsMultilingual = `$true; `$muiUpd = `$true }")
        $null = $sb.AppendLine("                        `$curLcids = @([int]`$caWebMui.Language)")
        $null = $sb.AppendLine("                        foreach (`$scM in @(`$caWebMui.SupportedUICultures)) { if (`$scM -and `$scM.LCID) { `$curLcids += [int]`$scM.LCID } }")
        $null = $sb.AppendLine("                        `$addedMui = @()")
        $null = $sb.AppendLine("                        foreach (`$lpM in `$lpsMui) {")
        $null = $sb.AppendLine("                            if (`$lpM -and `$lpM.LCID -and (`$curLcids -notcontains [int]`$lpM.LCID)) {")
        $null = $sb.AppendLine("                                try { `$ciM = [System.Globalization.CultureInfo]::GetCultureInfo([int]`$lpM.LCID); `$caWebMui.AddSupportedUICulture(`$ciM); `$addedMui += `$ciM.Name; `$muiUpd = `$true } catch {}")
        $null = $sb.AppendLine("                            }")
        $null = $sb.AppendLine("                        }")
        $null = $sb.AppendLine("                        if (`$muiUpd) {")
        $null = $sb.AppendLine("                            `$caWebMui.Update()")
        $null = $sb.AppendLine("                            Write-Output ('[OK] Enabled Central Administration MUI (added UI cultures: ' + (`$addedMui -join ', ') + ').')")
        $null = $sb.AppendLine("                        }")
        $null = $sb.AppendLine("                    } finally { `$caWebMui.Dispose() }")
        $null = $sb.AppendLine("                }")
        $null = $sb.AppendLine("            } finally { `$caSiteMui.Dispose() }")
        $null = $sb.AppendLine("        }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { Write-Output ('[WARN] Central Administration MUI note: ' + `$_.Exception.Message) }")
    }

    $installAdminWsp = if ($Spec.ContainsKey('InstallAdminExtensionsWsp') -and $null -ne $Spec.InstallAdminExtensionsWsp) { [bool]$Spec.InstallAdminExtensionsWsp } else { ($HiveShort -ne "14") }
    if ($installAdminWsp -and ($HiveShort -ne "14")) {
        $null = $sb.AppendLine("")
        $null = $sb.AppendLine("# --- 3E. CENTRAL ADMINISTRATION EXTENSIONS (.WSP: Site+ContentDB & Foundation Services) ---")
        $null = $sb.AppendLine("try {")
        $null = $sb.AppendLine("    `$wspDeployScript = ''")
        $null = $sb.AppendLine("    `$wspRoots = @()")
        $null = $sb.AppendLine("    if (-not [string]::IsNullOrWhiteSpace([string]`$env:SPWIZ_PROJECT_ROOT)) { `$wspRoots += [string]`$env:SPWIZ_PROJECT_ROOT }")
        $null = $sb.AppendLine("    `$wspRoots += (Join-Path `$(if (`$env:ProgramData) { `$env:ProgramData } else { 'C:\ProgramData' }) 'sp-install')")
        $null = $sb.AppendLine("    foreach (`$wr in (`$wspRoots | Select-Object -Unique)) {")
        $null = $sb.AppendLine("        `$candWsp = Join-Path `$wr 'scripts\solutions\SPAdminExtensions\Deploy-SPAdminExtensionsWsp.ps1'")
        $null = $sb.AppendLine("        if (Test-Path -LiteralPath `$candWsp -PathType Leaf -ErrorAction SilentlyContinue) { `$wspDeployScript = `$candWsp; break }")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    if (-not [string]::IsNullOrWhiteSpace(`$wspDeployScript)) {")
        $null = $sb.AppendLine("        `$wspStateDir = if (-not [string]::IsNullOrWhiteSpace([string]`$env:SPWIZ_STATE_DIR)) { [string]`$env:SPWIZ_STATE_DIR } else { '' }")
        $null = $sb.AppendLine("        `$wspRes = & `$wspDeployScript -StateDir `$wspStateDir")
        $null = $sb.AppendLine("        if (`$wspRes) { Write-Output '[OK] Deployed Central Administration Extensions (SPAdminExtensions.wsp: Site+ContentDB & Foundation Services).' }")
        $null = $sb.AppendLine("        else { Write-Output '[WARN] SPAdminExtensions.wsp deployment returned False.' }")
        $null = $sb.AppendLine("    } else {")
        $null = $sb.AppendLine("        Write-Output '[WARN] Deploy-SPAdminExtensionsWsp.ps1 not found under installer root - skipping Central Administration .wsp.'")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("} catch { Write-Output ('[WARN] Central Administration Extensions (.wsp) note: ' + `$_.Exception.Message) }")
    }

    $null = $sb.AppendLine("")
    $null = $sb.AppendLine("# --- 4. POST-PROVISIONING DATABASE ACCESS, SCHEMA VERIFICATION & B2B UPGRADE ---")
    $null = $sb.AppendLine("# SecureStore & BDC databases are created by SharePoint under the Farm Account (dbo), locking out the Setup Account")
    $null = $sb.AppendLine("# in least-privilege SQL setups (dbcreator+securityadmin). Granting db_owner on those farm-owned DBs to the Setup Account")
    $null = $sb.AppendLine("# via Farm Account impersonation prevents false NeedsUpgrade=True, Event 3760, and future CU PSConfig failures.")
    $null = $sb.AppendLine("try {")
    $null = $sb.AppendLine("    function Test-SPStage2CallerDbAccess {")
    $null = $sb.AppendLine("        param(`$DbObj)")
    $null = $sb.AppendLine("        if (-not `$DbObj) { return `$true }")
    $null = $sb.AppendLine("        `$ds = try { [string]`$DbObj.NormalizedDataSource } catch { '' }")
    $null = $sb.AppendLine("        if ([string]::IsNullOrEmpty(`$ds)) { `$ds = try { [string]`$DbObj.Server.Name } catch { '' } }")
    $null = $sb.AppendLine("        `$dn = [string]`$DbObj.Name")
    $null = $sb.AppendLine("        if ([string]::IsNullOrEmpty(`$ds) -or [string]::IsNullOrEmpty(`$dn)) { return `$true }")
    $null = $sb.AppendLine("        `$c = `$null")
    $null = $sb.AppendLine("        try {")
    $null = $sb.AppendLine("            `$csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder")
    $null = $sb.AppendLine("            `$csb['Data Source'] = `$ds")
    $null = $sb.AppendLine("            `$csb['Initial Catalog'] = `$dn")
    $null = $sb.AppendLine("            `$csb['Integrated Security'] = `$true")
    $null = $sb.AppendLine("            `$csb['Connect Timeout'] = 5")
    $null = $sb.AppendLine("            `$csb['Pooling'] = `$false")
    $null = $sb.AppendLine("            `$c = New-Object System.Data.SqlClient.SqlConnection(`$csb.ConnectionString)")
    $null = $sb.AppendLine("            `$c.Open()")
    $null = $sb.AppendLine("            return `$true")
    $null = $sb.AppendLine("        } catch { return `$false }")
    $null = $sb.AppendLine("        finally { if (`$c) { try { `$c.Close(); `$c.Dispose() } catch {} } }")
    $null = $sb.AppendLine("    }")
    $null = $sb.AppendLine("    `$curCallerS2 = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { '' }")
    $null = $sb.AppendLine("    `$farmAcctS2  = try { [string](Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount.Name } catch { '' }")
    $null = $sb.AppendLine("    `$inaccessibleInit = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { -not (Test-SPStage2CallerDbAccess -DbObj `$_) })")
    $null = $sb.AppendLine("    if (`$inaccessibleInit.Count -gt 0 -and (-not [string]::IsNullOrEmpty(`$curCallerS2)) -and (-not [string]::IsNullOrEmpty(`$farmAcctS2)) -and (-not [string]::IsNullOrEmpty(`$rawAccPass)) -and (`$farmAcctS2 -ine `$curCallerS2) -and (`$farmAcctS2 -notmatch '(?i)Network\s*Service|Local\s*Service|SYSTEM$')) {")
    $null = $sb.AppendLine("        if (-not ('SPStage2SqlLogonHelper' -as [type])) {")
    $null = $sb.AppendLine("            `$s2LogonCs = @'")
    $null = $sb.AppendLine("using System;")
    $null = $sb.AppendLine("using System.Runtime.InteropServices;")
    $null = $sb.AppendLine("public static class SPStage2SqlLogonHelper {")
    $null = $sb.AppendLine("    [DllImport(""advapi32.dll"", SetLastError = true, CharSet = CharSet.Unicode)]")
    $null = $sb.AppendLine("    public static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword, int dwLogonType, int dwLogonProvider, out IntPtr phToken);")
    $null = $sb.AppendLine("    [DllImport(""kernel32.dll"", SetLastError = true)]")
    $null = $sb.AppendLine("    public static extern bool CloseHandle(IntPtr hObject);")
    $null = $sb.AppendLine("}")
    $null = $sb.AppendLine("'@")
    $null = $sb.AppendLine("            Add-Type -TypeDefinition `$s2LogonCs -ErrorAction SilentlyContinue")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("        if ('SPStage2SqlLogonHelper' -as [type]) {")
    $null = $sb.AppendLine("            `$uDomS2 = `$null; `$uUsrS2 = `$farmAcctS2")
    $null = $sb.AppendLine("            if (`$farmAcctS2 -match '^(.*?)\\(.*)$') { `$uDomS2 = `$matches[1]; `$uUsrS2 = `$matches[2]; if (`$uDomS2 -eq '.') { `$uDomS2 = `$env:COMPUTERNAME } }")
    $null = $sb.AppendLine("            elseif (`$farmAcctS2 -match '@') { `$uDomS2 = `$null; `$uUsrS2 = `$farmAcctS2 }")
    $null = $sb.AppendLine("            `$grantSqlS2 = @'")
    $null = $sb.AppendLine("IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = @acct)")
    $null = $sb.AppendLine("BEGIN")
    $null = $sb.AppendLine("    DECLARE @sqlU nvarchar(max) = N'CREATE USER ' + QUOTENAME(@acct) + N' FOR LOGIN ' + QUOTENAME(@acct) + N';';")
    $null = $sb.AppendLine("    EXEC sp_executesql @sqlU;")
    $null = $sb.AppendLine("END;")
    $null = $sb.AppendLine("IF ISNULL(IS_ROLEMEMBER(N'db_owner', @acct), 0) = 0")
    $null = $sb.AppendLine("BEGIN")
    $null = $sb.AppendLine("    DECLARE @sqlR nvarchar(max) = CASE WHEN CAST(SERVERPROPERTY('ProductMajorVersion') AS int) >= 11")
    $null = $sb.AppendLine("        THEN N'ALTER ROLE [db_owner] ADD MEMBER ' + QUOTENAME(@acct) + N';'")
    $null = $sb.AppendLine("        ELSE N'EXEC sp_addrolemember N''db_owner'', ' + QUOTENAME(@acct, CHAR(39)) + N';'")
    $null = $sb.AppendLine("    END;")
    $null = $sb.AppendLine("    EXEC sp_executesql @sqlR;")
    $null = $sb.AppendLine("END;")
    $null = $sb.AppendLine("'@")
    $null = $sb.AppendLine("            `$anyGrantedS2 = `$false")
    $null = $sb.AppendLine("            foreach (`$lkDb in `$inaccessibleInit) {")
    $null = $sb.AppendLine("                `$dsLk = try { [string]`$lkDb.NormalizedDataSource } catch { '' }")
    $null = $sb.AppendLine("                if ([string]::IsNullOrEmpty(`$dsLk)) { `$dsLk = try { [string]`$lkDb.Server.Name } catch { '' } }")
    $null = $sb.AppendLine("                `$grantedThis = `$false")
    $null = $sb.AppendLine("                foreach (`$la in @(@{ Type = 9; Provider = 3 }, @{ Type = 2; Provider = 0 })) {")
    $null = $sb.AppendLine("                    `$hTok = [IntPtr]::Zero; `$idImp = `$null; `$ctxImp = `$null; `$cImp = `$null")
    $null = $sb.AppendLine("                    try {")
    $null = $sb.AppendLine("                        if ([SPStage2SqlLogonHelper]::LogonUser(`$uUsrS2, `$uDomS2, `$rawAccPass, `$la.Type, `$la.Provider, [ref]`$hTok) -and `$hTok -ne [IntPtr]::Zero) {")
    $null = $sb.AppendLine("                            `$idImp = New-Object System.Security.Principal.WindowsIdentity(`$hTok)")
    $null = $sb.AppendLine("                            `$ctxImp = `$idImp.Impersonate()")
    $null = $sb.AppendLine("                            `$csbG = New-Object System.Data.SqlClient.SqlConnectionStringBuilder")
    $null = $sb.AppendLine("                            `$csbG['Data Source'] = `$dsLk; `$csbG['Initial Catalog'] = [string]`$lkDb.Name; `$csbG['Integrated Security'] = `$true; `$csbG['Connect Timeout'] = 10; `$csbG['Pooling'] = `$false")
    $null = $sb.AppendLine("                            `$cImp = New-Object System.Data.SqlClient.SqlConnection(`$csbG.ConnectionString)")
    $null = $sb.AppendLine("                            `$cImp.Open()")
    $null = $sb.AppendLine("                            `$cmdG = `$cImp.CreateCommand()")
    $null = $sb.AppendLine("                            `$cmdG.CommandText = `$grantSqlS2")
    $null = $sb.AppendLine("                            `$null = `$cmdG.Parameters.AddWithValue('@acct', `$curCallerS2)")
    $null = $sb.AppendLine("                            `$null = `$cmdG.ExecuteNonQuery()")
    $null = $sb.AppendLine("                            `$cmdG.Dispose()")
    $null = $sb.AppendLine("                            `$grantedThis = `$true; `$anyGrantedS2 = `$true")
    $null = $sb.AppendLine("                            Write-Output ('[OK] Granted db_owner on farm-owned database ' + `$lkDb.Name + ' to Setup Account ' + `$curCallerS2 + ' (via ' + `$farmAcctS2 + ').')")
    $null = $sb.AppendLine("                            break")
    $null = $sb.AppendLine("                        }")
    $null = $sb.AppendLine("                    } catch { } finally {")
    $null = $sb.AppendLine("                        if (`$cImp) { try { `$cImp.Close(); `$cImp.Dispose() } catch {} }")
    $null = $sb.AppendLine("                        if (`$ctxImp) { try { `$ctxImp.Undo(); `$ctxImp.Dispose() } catch {} }")
    $null = $sb.AppendLine("                        if (`$idImp) { try { `$idImp.Dispose() } catch {} }")
    $null = $sb.AppendLine("                        if (`$hTok -ne [IntPtr]::Zero) { try { `$null = [SPStage2SqlLogonHelper]::CloseHandle(`$hTok) } catch {} }")
    $null = $sb.AppendLine("                    }")
    $null = $sb.AppendLine("                }")
    $null = $sb.AppendLine("            }")
    $null = $sb.AppendLine("            if (`$anyGrantedS2) { try { [System.Data.SqlClient.SqlConnection]::ClearAllPools() } catch {} }")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("    }")
    $null = $sb.AppendLine("    `$pendingDbs = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { `$_.NeedsUpgrade -eq `$true -or `$_.NeedsUpgradeIncludeChildren -eq `$true -or ([string]`$_.IsBackwardsCompatible -eq 'False') })")
    $null = $sb.AppendLine("    if (`$pendingDbs.Count -gt 0) {")
    $null = $sb.AppendLine("        foreach (`$pDb in `$pendingDbs) {")
    $null = $sb.AppendLine("            if ((`$pDb -is [Microsoft.SharePoint.Administration.SPContentDatabase]) -and (Get-Command Upgrade-SPContentDatabase -ErrorAction SilentlyContinue)) {")
    $null = $sb.AppendLine("                Write-Output ('[INFO] Upgrading content database schema: ' + `$pDb.Name + '...')")
    $null = $sb.AppendLine("                try { Upgrade-SPContentDatabase -Identity `$pDb -Confirm:`$false -ErrorAction Stop | Out-Null; Write-Output ('[OK] Upgraded content database: ' + `$pDb.Name) } catch { Write-Output ('[WARN] Content DB upgrade (' + `$pDb.Name + '): ' + `$_.Exception.Message) }")
    $null = $sb.AppendLine("            } elseif (`$pDb.GetType().Name -eq 'StateDatabase') {")
    $null = $sb.AppendLine("                try {")
    $null = $sb.AppendLine("                    `$farmAcctDb = (Get-SPFarm -ErrorAction SilentlyContinue).DefaultServiceAccount")
    $null = $sb.AppendLine("                    if (`$farmAcctDb -and (-not [string]::IsNullOrEmpty([string]`$farmAcctDb.Name)) -and `$pDb.PSObject.Methods['GrantAccessToProcessIdentity']) { `$pDb.GrantAccessToProcessIdentity([string]`$farmAcctDb.Name) }")
    $null = $sb.AppendLine("                } catch {}")
    $null = $sb.AppendLine("                if (([string]`$pDb.IsBackwardsCompatible -eq 'False') -and (Get-Command Initialize-SPStateServiceDatabase -ErrorAction SilentlyContinue)) {")
    $null = $sb.AppendLine("                    try { `$null = Initialize-SPStateServiceDatabase -Identity `$pDb -ErrorAction SilentlyContinue } catch {}")
    $null = $sb.AppendLine("                }")
    $null = $sb.AppendLine("            }")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("        `$nonContentNeedUpg = @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { (-not (`$_ -is [Microsoft.SharePoint.Administration.SPContentDatabase])) -and (`$_.NeedsUpgrade -eq `$true -or `$_.NeedsUpgradeIncludeChildren -eq `$true -or ([string]`$_.IsBackwardsCompatible -eq 'False')) })")
    $null = $sb.AppendLine("        `$upgradableNcS2 = @(); `$lockedNcS2 = @()")
    $null = $sb.AppendLine("        foreach (`$ncItem in `$nonContentNeedUpg) {")
    $null = $sb.AppendLine("            if (Test-SPStage2CallerDbAccess -DbObj `$ncItem) { `$upgradableNcS2 += `$ncItem } else { `$lockedNcS2 += `$ncItem }")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("        if (`$lockedNcS2.Count -gt 0) {")
    $null = $sb.AppendLine("            `$lkList = ((`$lockedNcS2 | ForEach-Object { [string]`$_.Name }) -join ', ')")
    $null = $sb.AppendLine("            Write-Output ('[WARN] Skipping PSConfig B2B for farm-owned DB(s) not yet openable by ' + `$curCallerS2 + ': ' + `$lkList + '. Grant db_owner on SQL before running future CU PSConfig.')")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("        if (`$upgradableNcS2.Count -gt 0) {")
    $null = $sb.AppendLine("            `$dbNameList = ((`$upgradableNcS2 | ForEach-Object { [string]`$_.Name }) -join ', ')")
    $null = $sb.AppendLine("            Write-Output ('[INFO] Service database(s) require build-to-build schema upgrade: ' + `$dbNameList)")
    $null = $sb.AppendLine("            `$psCfgPathS2 = Join-Path `$env:CommonProgramFiles 'Microsoft Shared\Web Server Extensions\$HiveShort\BIN\psconfig.exe'")
    $null = $sb.AppendLine("            if (Test-Path -LiteralPath `$psCfgPathS2) {")
    $null = $sb.AppendLine("                Write-Output '[INFO] Running psconfig.exe -cmd upgrade -inplace b2b -wait -force to upgrade service database schemas...'")
    $null = $sb.AppendLine("                `$psCfgUpgOut = (& `$psCfgPathS2 -cmd upgrade -inplace b2b -wait -force 2>&1) | ForEach-Object { [string]`$_ }")
    $null = $sb.AppendLine("                `$psCfgUpgRc = `$LASTEXITCODE")
    $null = $sb.AppendLine("                if (`$psCfgUpgRc -eq 0) {")
    $null = $sb.AppendLine("                    Write-Output '[OK] PSConfig B2B database schema upgrade completed cleanly.'")
    $null = $sb.AppendLine("                } else {")
    $null = $sb.AppendLine("                    Write-Output ('[WARN] PSConfig B2B upgrade exited with code ' + `$psCfgUpgRc + '.')")
    $null = $sb.AppendLine("                    if (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {")
    $null = $sb.AppendLine("                        try { Upgrade-SPFarm -Confirm:`$false -ErrorAction SilentlyContinue | Out-Null } catch {}")
    $null = $sb.AppendLine("                    }")
    $null = $sb.AppendLine("                }")
    $null = $sb.AppendLine("                try {")
    $null = $sb.AppendLine("                    Import-Module WebAdministration -ErrorAction SilentlyContinue")
    $null = $sb.AppendLine("                    foreach (`$apS2 in @(Get-ChildItem IIS:\AppPools -ErrorAction SilentlyContinue | Where-Object { `$_.Name -match '(?i)SharePoint|SecurityTokenService' -and `$_.state -ne 'Started' })) { try { Start-WebAppPool -Name `$apS2.Name -ErrorAction SilentlyContinue } catch {} }")
    $null = $sb.AppendLine("                    foreach (`$wsS2 in @(Get-ChildItem IIS:\Sites -ErrorAction SilentlyContinue | Where-Object { `$_.Name -match '(?i)SharePoint' -and `$_.state -ne 'Started' })) { try { Start-Website -Name `$wsS2.Name -ErrorAction SilentlyContinue } catch {} }")
    $null = $sb.AppendLine("                } catch {}")
    $null = $sb.AppendLine("            } elseif (Get-Command Upgrade-SPFarm -ErrorAction SilentlyContinue) {")
    $null = $sb.AppendLine("                Write-Output '[INFO] Running Upgrade-SPFarm to upgrade service database schemas...'")
    $null = $sb.AppendLine("                try { Upgrade-SPFarm -Confirm:`$false -ErrorAction Stop | Out-Null; Write-Output '[OK] Upgrade-SPFarm completed.' } catch { Write-Output ('[WARN] Upgrade-SPFarm: ' + `$_.Exception.Message) }")
    $null = $sb.AppendLine("            }")
    $null = $sb.AppendLine("            foreach (`$stRem in @(Get-SPDatabase -ErrorAction SilentlyContinue | Where-Object { `$_.GetType().Name -eq 'StateDatabase' -and ([string]`$_.IsBackwardsCompatible -eq 'False') })) {")
    $null = $sb.AppendLine("                try { `$stRem.Provision(); Write-Output ('[OK] Re-provisioned StateDatabase schema: ' + `$stRem.Name) } catch { Write-Output ('[WARN] StateDatabase Provision (' + `$stRem.Name + '): ' + `$_.Exception.Message) }")
    $null = $sb.AppendLine("            }")
    $null = $sb.AppendLine("        }")
    $null = $sb.AppendLine("    }")
    $null = $sb.AppendLine("} catch { Write-Output ('[WARN] Post-provisioning DB upgrade check: ' + `$_.Exception.Message) }")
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
        NeedsUpgrade = [bool]($dbObj.NeedsUpgrade -or $dbObj.NeedsUpgradeIncludeChildren -or ([string]$dbObj.IsBackwardsCompatible -eq 'False'))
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

function ConvertFrom-SPFarmConfigToStage2Spec {
    param(
        $FarmConfig,
        $AccountsConfig = $null,
        [string]$InstallMode = "1",
        [string]$FarmAccount = "",
        [string]$FarmPassword = "",
        [string]$FarmPassphrase = "",
        [bool]$IsExistingFarm = $false,
        [switch]$AllowExistingFarm
    )
    if (-not $FarmConfig) { return $null }
    if ($IsExistingFarm -and (-not $AllowExistingFarm)) { return $null }
    if ($FarmConfig.PSObject.Properties['InstallMode'] -and -not [string]::IsNullOrWhiteSpace([string]$FarmConfig.InstallMode) -and ([string]$FarmConfig.InstallMode -ne [string]$InstallMode)) {
        return $null
    }
    if (-not ($FarmConfig.PSObject.Properties['Stage2'] -and $FarmConfig.Stage2)) {
        return $null
    }
    $s2 = $FarmConfig.Stage2
    $runAuto = if ($s2.PSObject.Properties['RunAfterPsConfig'] -and $null -ne $s2.RunAfterPsConfig) { [bool]$s2.RunAfterPsConfig } else { ($InstallMode -ne "2") }
    if (-not $runAuto) { return $null }

    $getStrProp = {
        param($Obj, [string]$Name, [string]$DefaultVal = "")
        if ($Obj -and $Obj.PSObject.Properties[$Name] -and $null -ne $Obj.$Name) {
            return ([string]$Obj.$Name)
        }
        return $DefaultVal
    }
    $getBoolProp = {
        param($Obj, [string]$Name, [bool]$DefaultVal = $false)
        if ($Obj -and $Obj.PSObject.Properties[$Name] -and $null -ne $Obj.$Name) {
            return [bool]$Obj.$Name
        }
        return $DefaultVal
    }

    $rawPrefix = ""
    if ($s2.PSObject.Properties['RawPrefix'] -and $null -ne $s2.RawPrefix) {
        $rawPrefix = ([string]$s2.RawPrefix).Trim()
    } elseif ($FarmConfig.PSObject.Properties['DbPrefix'] -and $null -ne $FarmConfig.DbPrefix) {
        $rawPrefix = ([string]$FarmConfig.DbPrefix).Trim()
    } elseif ($FarmConfig.PSObject.Properties['Database'] -and ([string]$FarmConfig.Database) -match '^(.+_)Config$' -and ([string]$FarmConfig.Database) -ine 'SharePoint_Config') {
        $rawPrefix = $matches[1]
    }
    $dbPrefix = if ($s2.PSObject.Properties['DbPrefix'] -and $null -ne $s2.DbPrefix) {
        (([string]$s2.DbPrefix).Trim()) -replace '-', '_'
    } else {
        ($rawPrefix -replace '-', '_')
    }

    $effFarmAcct = if (-not [string]::IsNullOrWhiteSpace($FarmAccount)) { $FarmAccount.Trim() } else { (& $getStrProp $FarmConfig 'User' '').Trim() }
    $useSinglePw = (& $getBoolProp $s2 'UseSinglePassword' $false) -or (& $getBoolProp $AccountsConfig 'UseSinglePassword' $false)
    $resolvePw = {
        param([string]$PropName)
        if ($useSinglePw) { return [string]$FarmPassword }
        $vAcc = & $getStrProp $AccountsConfig $PropName ''
        if (-not [string]::IsNullOrEmpty($vAcc)) { return $vAcc }
        return [string]$FarmPassword
    }

    $waNameVal = (& $getStrProp $s2 'WebAppName' '').Trim()
    $waPoolVal = (& $getStrProp $s2 'WebAppPoolName' '').Trim()
    if ([string]::IsNullOrWhiteSpace($waPoolVal)) { $waPoolVal = $waNameVal }
    $waPortVal = 80
    if ($s2.PSObject.Properties['WebAppPort'] -and $null -ne $s2.WebAppPort) {
        $pTry = 0
        if ([int]::TryParse([string]$s2.WebAppPort, [ref]$pTry) -and $pTry -ge 1 -and $pTry -le 65535) { $waPortVal = $pTry }
    }
    $siteLcidVal = 1033
    if ($s2.PSObject.Properties['SiteLcid'] -and $null -ne $s2.SiteLcid) {
        $lTry = 0
        if ([int]::TryParse([string]$s2.SiteLcid, [ref]$lTry) -and $lTry -gt 0) { $siteLcidVal = $lTry }
    }

    $appPoolAcct = (& $getStrProp $s2 'AppPoolAccount' '').Trim()
    if ([string]::IsNullOrWhiteSpace($appPoolAcct)) { $appPoolAcct = (& $getStrProp $AccountsConfig 'AppPoolAccount' '').Trim() }
    if ([string]::IsNullOrWhiteSpace($appPoolAcct)) { $appPoolAcct = $effFarmAcct }

    $svcAcct = (& $getStrProp $s2 'ServicesAccount' '').Trim()
    if ([string]::IsNullOrWhiteSpace($svcAcct)) { $svcAcct = (& $getStrProp $AccountsConfig 'ServicesAccount' '').Trim() }
    if ([string]::IsNullOrWhiteSpace($svcAcct)) { $svcAcct = $effFarmAcct }

    $srchAcct = (& $getStrProp $s2 'SearchAccount' '').Trim()
    if ([string]::IsNullOrWhiteSpace($srchAcct)) { $srchAcct = (& $getStrProp $AccountsConfig 'SearchAccount' '').Trim() }
    if ([string]::IsNullOrWhiteSpace($srchAcct)) { $srchAcct = $svcAcct }

    $crawlAcct = (& $getStrProp $s2 'CrawlAccount' '').Trim()
    if ([string]::IsNullOrWhiteSpace($crawlAcct)) { $crawlAcct = (& $getStrProp $AccountsConfig 'CrawlAccount' '').Trim() }

    $getIntProp = {
        param($Obj, [string]$Name, [int]$DefaultVal)
        if ($Obj -and $Obj.PSObject.Properties[$Name] -and $null -ne $Obj.$Name) {
            $vI = 0
            if ([int]::TryParse([string]$Obj.$Name, [ref]$vI)) { return $vI }
        }
        return $DefaultVal
    }
    $skipDcCfg = (& $getBoolProp $FarmConfig 'SkipRegisterAsDistributedCacheHost' $false) -or (& $getBoolProp $s2 'SkipRegisterAsDistributedCacheHost' $false)

    return @{
        RunAfterPsConfig                   = $true
        SkipRegisterAsDistributedCacheHost = $skipDcCfg
        FarmAccount             = $effFarmAcct
        AppPoolAccount          = $appPoolAcct
        ServicesAccount         = $svcAcct
        SearchAccount           = $srchAcct
        CrawlAccount            = $crawlAcct
        AccountPassword         = [string]$FarmPassword
        AppPoolPassword         = (& $resolvePw 'AppPoolPassword')
        ServicesPassword        = (& $resolvePw 'ServicesPassword')
        SearchPassword          = (& $resolvePw 'SearchPassword')
        CrawlPassword           = (& $resolvePw 'CrawlPassword')
        FarmPassphrase          = [string]$FarmPassphrase
        RegisterAppPoolAccount  = (& $getBoolProp $s2 'RegisterAppPoolAccount' ($InstallMode -ne "2"))
        RegisterServicesAccount = (& $getBoolProp $s2 'RegisterServicesAccount' ($InstallMode -ne "2"))
        RegisterSearchAccount   = (& $getBoolProp $s2 'RegisterSearchAccount' ($InstallMode -ne "2"))
        RegisterFarmAccount     = (& $getBoolProp $s2 'RegisterFarmAccount' $false)
        UseSinglePassword       = $useSinglePw
        UseSeparatePasswords    = (-not $useSinglePw)
        DbPrefix                = $dbPrefix
        RawPrefix               = $rawPrefix
        ServiceAppPoolName      = (& $getStrProp $s2 'ServiceAppPoolName' '').Trim()
        SvcState                = (& $getBoolProp $s2 'SvcState' $false)
        SvcUsage                = (& $getBoolProp $s2 'SvcUsage' $false)
        SvcManagedMetadata      = (& $getBoolProp $s2 'SvcManagedMetadata' $false)
        SvcSecureStore          = (& $getBoolProp $s2 'SvcSecureStore' $false)
        SvcBdc                  = (& $getBoolProp $s2 'SvcBdc' $false)
        SvcUserProfile          = (& $getBoolProp $s2 'SvcUserProfile' $false)
        SvcAppManagement        = (& $getBoolProp $s2 'SvcAppManagement' $false)
        SvcSearch               = (& $getBoolProp $s2 'SvcSearch' $false)
        ConfigureUlsLimits            = (& $getBoolProp $s2 'ConfigureUlsLimits' $true)
        UlsDaysToKeep                 = (& $getIntProp $s2 'UlsDaysToKeep' 7)
        UlsMaxDiskGB                  = (& $getIntProp $s2 'UlsMaxDiskGB' 5)
        UsageMaxDiskGB                = (& $getIntProp $s2 'UsageMaxDiskGB' 5)
        ConfigureDistributedCacheSize = (& $getBoolProp $s2 'ConfigureDistributedCacheSize' $true)
        DistributedCacheSizeMB        = (& $getIntProp $s2 'DistributedCacheSizeMB' 512)
        ConfigureSearchSchedule       = (& $getBoolProp $s2 'ConfigureSearchSchedule' $true)
        SearchIncIntervalMinutes      = (& $getIntProp $s2 'SearchIncIntervalMinutes' 30)
        SearchFullDayOfWeek           = (& $getStrProp $s2 'SearchFullDayOfWeek' 'Sunday').Trim()
        SearchFullHour                = (& $getIntProp $s2 'SearchFullHour' 2)
        ConfigureAppDomain            = (& $getBoolProp $s2 'ConfigureAppDomain' $true)
        AppDomain                     = (& $getStrProp $s2 'AppDomain' '').Trim()
        AppPrefix                     = (& $getStrProp $s2 'AppPrefix' 'app').Trim()
        SmtpServer                    = (& $getStrProp $s2 'SmtpServer' '').Trim()
        SmtpFromAddress               = (& $getStrProp $s2 'SmtpFromAddress' '').Trim()
        SmtpReplyToAddress            = (& $getStrProp $s2 'SmtpReplyToAddress' '').Trim()
        InstallAdminExtensionsWsp     = (& $getBoolProp $s2 'InstallAdminExtensionsWsp' ($true -and (-not ($FarmConfig.PSObject.Properties['FarmOperation'] -and ([string]$FarmConfig.FarmOperation -eq 'Connect')))))
        CreateWebApp            = (& $getBoolProp $s2 'CreateWebApp' $true)
        WebAppName              = $waNameVal
        WebAppPort              = $waPortVal
        WebAppUseHttps          = (& $getBoolProp $s2 'WebAppUseHttps' $false)
        WebAppHostHeader        = (& $getStrProp $s2 'WebAppHostHeader' '').Trim()
        WebAppAuth              = $(if (-not [string]::IsNullOrWhiteSpace((& $getStrProp $s2 'WebAppAuth' '').Trim())) { (& $getStrProp $s2 'WebAppAuth' '').Trim() } else { "ClaimsNTLM" })
        WebAppContentDb         = (& $getStrProp $s2 'WebAppContentDb' '').Trim()
        WebAppPoolName          = $waPoolVal
        SiteTitle               = (& $getStrProp $s2 'SiteTitle' '').Trim()
        SitePrimaryAdmin        = (& $getStrProp $s2 'SitePrimaryAdmin' '').Trim()
        SiteSecondaryAdmin      = (& $getStrProp $s2 'SiteSecondaryAdmin' '').Trim()
        SiteTemplate            = $(if (-not [string]::IsNullOrWhiteSpace((& $getStrProp $s2 'SiteTemplate' '').Trim())) { (& $getStrProp $s2 'SiteTemplate' '').Trim() } else { "STS#0" })
        SiteLcid                = $siteLcidVal
    }
}

function Resolve-SPPostConfigWebAppConfig {
    param(
        $FarmConfig = $null,
        [string]$InstallMode = "3",
        [string]$SpAuthMode = "NTLM",
        [string]$ComputerName = "",
        [string]$ActiveConfigDbName = ""
    )
    $compVal = if (-not [string]::IsNullOrWhiteSpace($ComputerName)) { $ComputerName.Trim() } elseif (-not [string]::IsNullOrWhiteSpace($env:COMPUTERNAME)) { $env:COMPUTERNAME.Trim() } else { "localhost" }
    $compLower = $compVal.ToLowerInvariant()

    $matchedCfg = $null
    if ($FarmConfig) {
        $cfgMode = if ($FarmConfig.PSObject.Properties['InstallMode'] -and $null -ne $FarmConfig.InstallMode) { ([string]$FarmConfig.InstallMode).Trim() } else { "" }
        if ([string]::IsNullOrWhiteSpace($cfgMode) -or ($cfgMode -eq [string]$InstallMode)) {
            $matchedCfg = $FarmConfig
        }
    }

    $s2 = if ($matchedCfg -and $matchedCfg.PSObject.Properties['Stage2'] -and $matchedCfg.Stage2) { $matchedCfg.Stage2 } else { $null }
    $configDbName = if ($matchedCfg -and $matchedCfg.PSObject.Properties['Database'] -and -not [string]::IsNullOrWhiteSpace([string]$matchedCfg.Database)) {
        ([string]$matchedCfg.Database).Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($ActiveConfigDbName)) {
        $ActiveConfigDbName.Trim()
    } else { "" }
    $adminDbName  = if ($matchedCfg -and $matchedCfg.PSObject.Properties['AdminContentDb'] -and -not [string]::IsNullOrWhiteSpace([string]$matchedCfg.AdminContentDb)) { ([string]$matchedCfg.AdminContentDb).Trim() } else { "" }

    $rawPrefix = ""
    if ($s2 -and $s2.PSObject.Properties['RawPrefix'] -and $null -ne $s2.RawPrefix) {
        $rawPrefix = ([string]$s2.RawPrefix).Trim()
    } elseif ($matchedCfg -and $matchedCfg.PSObject.Properties['DbPrefix'] -and $null -ne $matchedCfg.DbPrefix) {
        $rawPrefix = ([string]$matchedCfg.DbPrefix).Trim()
    } elseif ($configDbName -match '^(.+_)Config$' -and $configDbName -ine 'SharePoint_Config') {
        $rawPrefix = $matches[1]
    } elseif (-not [string]::IsNullOrWhiteSpace($ActiveConfigDbName) -and $ActiveConfigDbName.Trim() -match '^(.+_)Config$' -and $ActiveConfigDbName.Trim() -ine 'SharePoint_Config') {
        $rawPrefix = $matches[1]
    }
    $sqlPrefix = if ($s2 -and $s2.PSObject.Properties['DbPrefix'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.DbPrefix)) {
        (([string]$s2.DbPrefix).Trim()) -replace '-', '_'
    } else {
        ($rawPrefix -replace '-', '_')
    }

    $createWebApp = if ($s2 -and $s2.PSObject.Properties['CreateWebApp'] -and $null -ne $s2.CreateWebApp) {
        [bool]$s2.CreateWebApp
    } else {
        $true
    }

    $waName = if ($s2 -and $s2.PSObject.Properties['WebAppName'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppName)) {
        ([string]$s2.WebAppName).Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($rawPrefix)) {
        "${rawPrefix}SharePoint"
    } else {
        "SharePoint - 80"
    }

    $appPoolName = if ($s2 -and $s2.PSObject.Properties['WebAppPoolName'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppPoolName)) {
        ([string]$s2.WebAppPoolName).Trim()
    } elseif ($s2 -and $s2.PSObject.Properties['WebAppName'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppName)) {
        ([string]$s2.WebAppName).Trim()
    } else {
        $waName
    }

    $contentDbName = if ($s2 -and $s2.PSObject.Properties['WebAppContentDb'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppContentDb)) {
        ([string]$s2.WebAppContentDb).Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($sqlPrefix)) {
        "${sqlPrefix}WSS_Content_Root"
    } else {
        "WSS_Content"
    }

    $waPort = 80
    if ($s2 -and $s2.PSObject.Properties['WebAppPort'] -and $null -ne $s2.WebAppPort) {
        $pParsed = 0
        if ([int]::TryParse([string]$s2.WebAppPort, [ref]$pParsed) -and $pParsed -ge 1 -and $pParsed -le 65535) {
            $waPort = $pParsed
        }
    }
    $waUseHttps = if ($s2 -and $s2.PSObject.Properties['WebAppUseHttps'] -and $null -ne $s2.WebAppUseHttps) { [bool]$s2.WebAppUseHttps } else { $false }
    $waHost = if ($s2 -and $s2.PSObject.Properties['WebAppHostHeader'] -and $null -ne $s2.WebAppHostHeader) { ([string]$s2.WebAppHostHeader).Trim() } else { "" }

    $waProto = if ($waUseHttps) { "https" } else { "http" }
    $waUrlHost = if (-not [string]::IsNullOrWhiteSpace($waHost)) { $waHost } else { $compLower }
    $waPortSuffix = if (($waProto -eq "http" -and $waPort -eq 80) -or ($waProto -eq "https" -and $waPort -eq 443)) { "" } else { ":$waPort" }
    $waUrl = "${waProto}://${waUrlHost}${waPortSuffix}"

    $waAuth = if ($s2 -and $s2.PSObject.Properties['WebAppAuth'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.WebAppAuth)) {
        ([string]$s2.WebAppAuth).Trim()
    } elseif ($InstallMode -ne "2" -and ($SpAuthMode -match 'Kerberos|Negotiate')) {
        "ClaimsKerberos"
    } else {
        "ClaimsNTLM"
    }
    if ($InstallMode -eq "2" -and $waAuth -eq "ClaimsKerberos") { $waAuth = "ClaimsNTLM" }

    $appPoolAccount = if ($InstallMode -ne "2" -and $s2 -and $s2.PSObject.Properties['AppPoolAccount'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.AppPoolAccount)) {
        ([string]$s2.AppPoolAccount).Trim()
    } else {
        ""
    }

    $siteTitle = if ($s2 -and $s2.PSObject.Properties['SiteTitle'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.SiteTitle)) {
        ([string]$s2.SiteTitle).Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace($rawPrefix)) {
        "${rawPrefix}SharePoint Intranet"
    } else {
        "$compVal - SharePoint Team Site"
    }

    $sitePrimaryAdmin = if ($s2 -and $s2.PSObject.Properties['SitePrimaryAdmin'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.SitePrimaryAdmin) -and ([string]$s2.SitePrimaryAdmin -notmatch '(?i)^NT AUTHORITY\\NetworkService$')) {
        ([string]$s2.SitePrimaryAdmin).Trim()
    } else {
        ""
    }

    $hasExplicitSecAdmin = ($null -ne $s2) -and ($null -ne $s2.PSObject.Properties['SiteSecondaryAdmin'])
    $siteSecondaryAdmin = if ($hasExplicitSecAdmin -and -not [string]::IsNullOrWhiteSpace([string]$s2.SiteSecondaryAdmin)) {
        ([string]$s2.SiteSecondaryAdmin).Trim()
    } else {
        ""
    }

    $siteTemplate = if ($s2 -and $s2.PSObject.Properties['SiteTemplate'] -and -not [string]::IsNullOrWhiteSpace([string]$s2.SiteTemplate)) {
        ([string]$s2.SiteTemplate).Trim()
    } else {
        "STS#0"
    }

    $siteLcid = 0
    if ($s2 -and $s2.PSObject.Properties['SiteLcid'] -and $null -ne $s2.SiteLcid) {
        $lParsed = 0
        if ([int]::TryParse([string]$s2.SiteLcid, [ref]$lParsed) -and $lParsed -gt 0) { $siteLcid = $lParsed }
    }

    $caPort = 8080
    if ($matchedCfg -and $matchedCfg.PSObject.Properties['Port'] -and $null -ne $matchedCfg.Port) {
        $cpTry = 0
        if ([int]::TryParse([string]$matchedCfg.Port, [ref]$cpTry) -and $cpTry -ge 1 -and $cpTry -le 65535) { $caPort = $cpTry }
    }
    $caAuth = if ($matchedCfg -and $matchedCfg.PSObject.Properties['AuthMode'] -and ([string]$matchedCfg.AuthMode -match 'Kerberos|Negotiate')) { "Negotiate" } else { "NTLM" }

    $hasCustomWebApp = (-not $createWebApp) -or ($contentDbName -ine "WSS_Content") -or ($waName -ine "SharePoint - 80") -or ($waPort -ne 80) -or $waUseHttps -or (-not [string]::IsNullOrWhiteSpace($waHost))

    return [PSCustomObject]@{
        HasFarmConfig             = ($null -ne $matchedCfg)
        HasStage2                 = ($null -ne $s2)
        HasCustomWebAppConfig     = $hasCustomWebApp
        ConfigDbName              = $configDbName
        AdminContentDbName        = $adminDbName
        RawPrefix                 = $rawPrefix
        SqlPrefix                 = $sqlPrefix
        CreateWebApp              = $createWebApp
        WebAppName                = $waName
        AppPoolName               = $appPoolName
        ContentDbName             = $contentDbName
        Port                      = $waPort
        UseHttps                  = $waUseHttps
        HostHeader                = $waHost
        WebAppUrl                 = $waUrl
        WebAppAuth                = $waAuth
        AppPoolAccount            = $appPoolAccount
        SiteTitle                 = $siteTitle
        SitePrimaryAdmin          = $sitePrimaryAdmin
        SiteSecondaryAdmin        = $siteSecondaryAdmin
        HasExplicitSecondaryAdmin = $hasExplicitSecAdmin
        SiteTemplate              = $siteTemplate
        SiteLcid                  = $siteLcid
        CaPort                    = $caPort
        CaAuth                    = $caAuth
    }
}

function Test-SPDatabaseCallerSqlAccess {
    [CmdletBinding()]
    param(
        $Database = $null,
        [string]$DataSource = "",
        [string]$DatabaseName = "",
        [int]$TimeoutSeconds = 5
    )
    if ($Database) {
        if ([string]::IsNullOrEmpty($DataSource)) {
            $DataSource = try { [string]$Database.NormalizedDataSource } catch { "" }
            if ([string]::IsNullOrEmpty($DataSource)) {
                $DataSource = try { [string]$Database.Server.Name } catch { "" }
            }
        }
        if ([string]::IsNullOrEmpty($DatabaseName)) {
            $DatabaseName = [string]$Database.Name
        }
    }
    if ([string]::IsNullOrEmpty($DataSource) -or [string]::IsNullOrEmpty($DatabaseName)) {
        return $true
    }
    $conn = $null
    try {
        $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $csb["Data Source"] = $DataSource
        $csb["Initial Catalog"] = $DatabaseName
        $csb["Integrated Security"] = $true
        $csb["Connect Timeout"] = $TimeoutSeconds
        $csb["Pooling"] = $false
        $conn = New-Object System.Data.SqlClient.SqlConnection($csb.ConnectionString)
        $conn.Open()
        return $true
    } catch {
        return $false
    } finally {
        if ($conn) { try { $conn.Close(); $conn.Dispose() } catch { $null = $_ } }
    }
}

function Grant-SPSetupAccountFarmDbAccess {
    [CmdletBinding()]
    param(
        $Database = $null,
        [string]$DataSource = "",
        [string]$DatabaseName = "",
        [string]$SetupAccount = "",
        [string]$FarmAccount = "",
        [string]$FarmPassword = "",
        [int]$TimeoutSeconds = 10
    )
    if ($Database) {
        if ([string]::IsNullOrEmpty($DataSource)) {
            $DataSource = try { [string]$Database.NormalizedDataSource } catch { "" }
            if ([string]::IsNullOrEmpty($DataSource)) {
                $DataSource = try { [string]$Database.Server.Name } catch { "" }
            }
        }
        if ([string]::IsNullOrEmpty($DatabaseName)) {
            $DatabaseName = [string]$Database.Name
        }
    }
    if ([string]::IsNullOrEmpty($SetupAccount)) {
        $SetupAccount = try { [System.Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "" }
    }
    if ([string]::IsNullOrEmpty($DataSource) -or [string]::IsNullOrEmpty($DatabaseName) -or [string]::IsNullOrEmpty($SetupAccount)) {
        return [PSCustomObject]@{ Success = $false; Changed = $false; Database = $DatabaseName; Message = "Missing DataSource, DatabaseName, or SetupAccount." }
    }
    if (Test-SPDatabaseCallerSqlAccess -DataSource $DataSource -DatabaseName $DatabaseName -TimeoutSeconds 5) {
        return [PSCustomObject]@{ Success = $true; Changed = $false; Database = $DatabaseName; Message = "Setup account '$SetupAccount' already has SQL access to '$DatabaseName'." }
    }
    if ([string]::IsNullOrEmpty($FarmAccount) -or [string]::IsNullOrEmpty($FarmPassword) -or ($FarmAccount -ieq $SetupAccount) -or ($FarmAccount -match '(?i)Network\s*Service|Local\s*Service|SYSTEM$')) {
        return [PSCustomObject]@{ Success = $false; Changed = $false; Database = $DatabaseName; Message = "Farm account credentials unavailable to grant db_owner on '$DatabaseName' to '$SetupAccount'." }
    }

    if (-not ('SPDbGrantLogonHelper' -as [type])) {
        $pinvokeSrc = @'
using System;
using System.Runtime.InteropServices;
public static class SPDbGrantLogonHelper {
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    public static extern bool LogonUser(string lpszUsername, string lpszDomain, string lpszPassword, int dwLogonType, int dwLogonProvider, out IntPtr phToken);
    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr hObject);
}
'@
        Add-Type -TypeDefinition $pinvokeSrc -ErrorAction SilentlyContinue
    }
    if (-not ('SPDbGrantLogonHelper' -as [type])) {
        return [PSCustomObject]@{ Success = $false; Changed = $false; Database = $DatabaseName; Message = "Win32 LogonUser helper unavailable." }
    }

    $uDom = $null
    $uUsr = $FarmAccount
    if ($FarmAccount -match '^(.*?)\\(.*)$') {
        $uDom = $matches[1]
        $uUsr = $matches[2]
        if ($uDom -eq '.') { $uDom = $env:COMPUTERNAME }
    } elseif ($FarmAccount -match '@') {
        $uDom = $null
        $uUsr = $FarmAccount
    }

    $grantSql = @'
IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = @acct)
BEGIN
    DECLARE @sqlU nvarchar(max) = N'CREATE USER ' + QUOTENAME(@acct) + N' FOR LOGIN ' + QUOTENAME(@acct) + N';';
    EXEC sp_executesql @sqlU;
END;
IF ISNULL(IS_ROLEMEMBER(N'db_owner', @acct), 0) = 0
BEGIN
    DECLARE @sqlR nvarchar(max) = CASE WHEN CAST(SERVERPROPERTY('ProductMajorVersion') AS int) >= 11
        THEN N'ALTER ROLE [db_owner] ADD MEMBER ' + QUOTENAME(@acct) + N';'
        ELSE N'EXEC sp_addrolemember N''db_owner'', ' + QUOTENAME(@acct, CHAR(39)) + N';'
    END;
    EXEC sp_executesql @sqlR;
END;
'@

    $lastErr = ""
    foreach ($la in @(@{ Type = 9; Provider = 3 }, @{ Type = 2; Provider = 0 })) {
        $hTok = [IntPtr]::Zero
        $idImp = $null
        $ctxImp = $null
        $conn = $null
        try {
            if (-not ([SPDbGrantLogonHelper]::LogonUser($uUsr, $uDom, $FarmPassword, $la.Type, $la.Provider, [ref]$hTok)) -or $hTok -eq [IntPtr]::Zero) {
                $lastErr = "LogonUser(type=$($la.Type)) failed for '$FarmAccount'."
                continue
            }
            $idImp = New-Object System.Security.Principal.WindowsIdentity($hTok)
            $ctxImp = $idImp.Impersonate()
            $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $csb["Data Source"] = $DataSource
            $csb["Initial Catalog"] = $DatabaseName
            $csb["Integrated Security"] = $true
            $csb["Connect Timeout"] = $TimeoutSeconds
            $csb["Pooling"] = $false
            $conn = New-Object System.Data.SqlClient.SqlConnection($csb.ConnectionString)
            $conn.Open()
            $cmd = $conn.CreateCommand()
            $cmd.CommandTimeout = 15
            $cmd.CommandText = $grantSql
            $null = $cmd.Parameters.AddWithValue('@acct', $SetupAccount)
            $null = $cmd.ExecuteNonQuery()
            $cmd.Dispose()
            try { [System.Data.SqlClient.SqlConnection]::ClearAllPools() } catch { $null = $_ }
            return [PSCustomObject]@{ Success = $true; Changed = $true; Database = $DatabaseName; Message = "Granted db_owner on '$DatabaseName' to '$SetupAccount' via '$FarmAccount'." }
        } catch {
            $lastErr = $_.Exception.Message
        } finally {
            if ($conn)   { try { $conn.Close(); $conn.Dispose() } catch { $null = $_ } }
            if ($ctxImp) { try { $ctxImp.Undo(); $ctxImp.Dispose() } catch { $null = $_ } }
            if ($idImp)  { try { $idImp.Dispose() } catch { $null = $_ } }
            if ($hTok -ne [IntPtr]::Zero) { try { $null = [SPDbGrantLogonHelper]::CloseHandle($hTok) } catch { $null = $_ } }
        }
    }
    return [PSCustomObject]@{ Success = $false; Changed = $false; Database = $DatabaseName; Message = "Could not grant db_owner on '$DatabaseName' to '$SetupAccount': $lastErr" }
}
