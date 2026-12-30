<#
.SYNOPSIS
    SQL Server installation, TLS/instance initialization, optimization, firewall/port checks, alias, and upgrade step handlers.
.NOTES
    Module:   Steps.SQL.ps1 (dot-sourced by Start-SPInstallerGUI.ps1)
    Encoding: UTF-8 with BOM
#>

function Initialize-SPSqlTlsAndLocalInstance {
    param(
        [switch]$EnsureRunning,
        [switch]$RestartIfConfigChanged
    )
    try {
        $netPaths = @(
            "HKLM:\SOFTWARE\Microsoft\.NETFramework\v2.0.50727",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v2.0.50727",
            "HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319",
            "HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v4.0.30319"
        )
        foreach ($np in $netPaths) {
            if (-not (Test-Path -LiteralPath $np)) {
                New-Item -Path $np -Force -ErrorAction SilentlyContinue | Out-Null
            }
            Set-ItemProperty -LiteralPath $np -Name "SchUseStrongCrypto" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
            Set-ItemProperty -LiteralPath $np -Name "SystemDefaultTlsVersions" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
        }
        $activeEdTls = Get-ActiveSpEdition
        $tlsProtsLocal = if ($activeEdTls -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) { @("TLS 1.2", "TLS 1.1", "TLS 1.0") } else { @("TLS 1.2") }
        $schannelBase = "HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols"
        foreach ($prot in $tlsProtsLocal) {
            foreach ($role in @("Server", "Client")) {
                $rolePath = "$schannelBase\$prot\$role"
                if (-not (Test-Path -LiteralPath $rolePath)) {
                    New-Item -Path $rolePath -Force -ErrorAction SilentlyContinue | Out-Null
                }
                Set-ItemProperty -LiteralPath $rolePath -Name "Enabled" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                Set-ItemProperty -LiteralPath $rolePath -Name "DisabledByDefault" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
            }
        }
    } catch { $null = $_ }

    try {
        [System.AppContext]::SetSwitch("Switch.System.Net.DontEnableSchUseStrongCrypto", $false)
        [System.AppContext]::SetSwitch("Switch.System.Net.DontEnableSystemDefaultTlsVersions", $false)
    } catch { $null = $_ }
    try {
        $activeEdTlsSp = Get-ActiveSpEdition
        if ($activeEdTlsSp -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013")) {
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 -bor [System.Net.SecurityProtocolType]::Tls11 -bor [System.Net.SecurityProtocolType]::Tls
        } else {
            [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
        }
    } catch { $null = $_ }

    $needSqlRestart = $false
    try {
        $isLocalDcForSql = $false
        if (Get-Command Get-SPHostDomainState -ErrorAction SilentlyContinue) {
            try { $isLocalDcForSql = [bool](Get-SPHostDomainState).IsDomainController } catch { $isLocalDcForSql = $false }
        }
        foreach ($svcName in @("MSSQL`$SHAREPOINT", "SQLBrowser", "MSSQLFDLauncher`$SHAREPOINT", "SQLAgent`$SHAREPOINT")) {
            $svcRegPath = "HKLM:\SYSTEM\CurrentControlSet\Services\$svcName"
            if (Test-Path -LiteralPath $svcRegPath) {
                $svcObjName = [string](Get-ItemProperty -LiteralPath $svcRegPath -Name "ObjectName" -ErrorAction SilentlyContinue).ObjectName
                $usesDomainOrGmsaAcct = ($svcObjName -match '\\') -and ($svcObjName -notmatch '^(?i)(NT AUTHORITY|NT SERVICE|LocalSystem|\.)')
                if ($isLocalDcForSql -and $usesDomainOrGmsaAcct -and $svcName -in @("MSSQL`$SHAREPOINT", "SQLAgent`$SHAREPOINT")) {
                    # On a Domain Controller, SQL services running under domain/gMSA accounts must wait for NTDS, Netlogon,
                    # and KdsSvc (for gMSA, prevents WS2012R2 SCM/LSASS deadlock KB4294429 and boot-time Event ID 7038/7000).
                    if ($svcObjName.EndsWith('$')) {
                        $kdsSvcInit = Get-Service -Name "KdsSvc" -ErrorAction SilentlyContinue
                        if ($kdsSvcInit) {
                            $kdsDepsSql = New-Object 'System.Collections.Generic.List[string]'
                            foreach ($kdSql in @("RpcSs", "NTDS", "Netlogon", "DNS", "Kdc")) {
                                if (Get-Service -Name $kdSql -ErrorAction SilentlyContinue) { $kdsDepsSql.Add($kdSql) }
                            }
                            $kdsDepStrSql = ($kdsDepsSql -join "/")
                            if (-not [string]::IsNullOrWhiteSpace($kdsDepStrSql)) {
                                & sc.exe config KdsSvc start= auto depend= $kdsDepStrSql 2>&1 | Out-Null
                            } else {
                                & sc.exe config KdsSvc start= auto 2>&1 | Out-Null
                            }
                            & sc.exe failure KdsSvc reset= 86400 actions= restart/5000/restart/10000/restart/30000 2>&1 | Out-Null
                            if ($kdsSvcInit.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                                try { Start-Service -Name "KdsSvc" -ErrorAction SilentlyContinue } catch { $null = $_ }
                            }
                        }
                    }
                    $curDeps = @((Get-ItemProperty -LiteralPath $svcRegPath -Name "DependOnService" -ErrorAction SilentlyContinue).DependOnService | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
                    $newDeps = New-Object 'System.Collections.Generic.List[string]'
                    foreach ($d in $curDeps) { $newDeps.Add([string]$d) }
                    $reqDepList = if ($svcObjName.EndsWith('$')) { @("NTDS", "Netlogon", "KdsSvc") } else { @("NTDS", "Netlogon") }
                    foreach ($reqDep in $reqDepList) {
                        if ((Get-Service -Name $reqDep -ErrorAction SilentlyContinue) -and ($newDeps -notcontains $reqDep)) {
                            $newDeps.Add($reqDep)
                        }
                    }
                    if ($newDeps.Count -gt $curDeps.Count) {
                        Set-ItemProperty -LiteralPath $svcRegPath -Name "DependOnService" -Value ([string[]]$newDeps.ToArray()) -Type MultiString -Force -ErrorAction SilentlyContinue
                    }
                    & sc.exe failure $svcName reset= 86400 actions= restart/5000/restart/10000/restart/30000 2>&1 | Out-Null
                    $curDelayed = (Get-ItemProperty -LiteralPath $svcRegPath -Name "DelayedAutostart" -ErrorAction SilentlyContinue).DelayedAutostart
                    if ($null -ne $curDelayed -and [int]$curDelayed -ne 0) {
                        Set-ItemProperty -LiteralPath $svcRegPath -Name "DelayedAutostart" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
                    }
                } else {
                    $curDelayed = (Get-ItemProperty -LiteralPath $svcRegPath -Name "DelayedAutostart" -ErrorAction SilentlyContinue).DelayedAutostart
                    if ($null -ne $curDelayed -and [int]$curDelayed -ne 0) {
                        Set-ItemProperty -LiteralPath $svcRegPath -Name "DelayedAutostart" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
                    }
                }
            }
        }
        foreach ($autoSvc in @("SQLBrowser", "MSSQL`$SHAREPOINT")) {
            if (Get-Service -Name $autoSvc -ErrorAction SilentlyContinue) {
                Set-Service -Name $autoSvc -StartupType Automatic -ErrorAction SilentlyContinue
            }
        }

        $sqlInstOpt = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
        if ($sqlInstOpt) {
            $ssNetOpt = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\$sqlInstOpt\MSSQLServer\SuperSocketNetLib"
            if (Test-Path -LiteralPath $ssNetOpt) {
                $curForceEnc = (Get-ItemProperty -LiteralPath $ssNetOpt -Name "ForceEncryption" -ErrorAction SilentlyContinue).ForceEncryption
                if ($null -eq $curForceEnc -or [int]$curForceEnc -ne 0) {
                    Set-ItemProperty -LiteralPath $ssNetOpt -Name "ForceEncryption" -Value 0 -Type DWord -Force -ErrorAction SilentlyContinue
                    $needSqlRestart = $true
                }
                foreach ($protoName in @("Tcp", "Np")) {
                    $protoKey = Join-Path $ssNetOpt $protoName
                    if (Test-Path -LiteralPath $protoKey) {
                        $curEn = (Get-ItemProperty -LiteralPath $protoKey -Name "Enabled" -ErrorAction SilentlyContinue).Enabled
                        if ($null -eq $curEn -or [int]$curEn -ne 1) {
                            Set-ItemProperty -LiteralPath $protoKey -Name "Enabled" -Value 1 -Type DWord -Force -ErrorAction SilentlyContinue
                            $needSqlRestart = $true
                        }
                    }
                }
                $ipAllKey = Join-Path $ssNetOpt "Tcp\IPAll"
                $defaultSqlSvc = Get-Service -Name "MSSQLSERVER" -ErrorAction SilentlyContinue
                if ((Test-Path -LiteralPath $ipAllKey) -and (-not $defaultSqlSvc)) {
                    $curTcpPort = [string](Get-ItemProperty -LiteralPath $ipAllKey -Name "TcpPort" -ErrorAction SilentlyContinue).TcpPort
                    $curDynPort = [string](Get-ItemProperty -LiteralPath $ipAllKey -Name "TcpDynamicPorts" -ErrorAction SilentlyContinue).TcpDynamicPorts
                    if ($curTcpPort -ne "1433" -or (-not [string]::IsNullOrWhiteSpace($curDynPort))) {
                        Set-ItemProperty -LiteralPath $ipAllKey -Name "TcpDynamicPorts" -Value "" -Type String -Force -ErrorAction SilentlyContinue
                        Set-ItemProperty -LiteralPath $ipAllKey -Name "TcpPort" -Value "1433" -Type String -Force -ErrorAction SilentlyContinue
                        $needSqlRestart = $true
                    }
                }
            }
        }
    } catch { $null = $_ }

    if ($EnsureRunning) {
        try {
            $browserSvc = Get-Service -Name "SQLBrowser" -ErrorAction SilentlyContinue
            if ($browserSvc -and $browserSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                Start-Service -Name "SQLBrowser" -ErrorAction SilentlyContinue
            }
            $sqlSvc = Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue
            if ($sqlSvc) {
                if ($sqlSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                    Write-InstallLog "SQL Server service (MSSQL`$SHAREPOINT) is currently $($sqlSvc.Status) - starting service and waiting for database engine readiness..." "Info"
                    if ($script:GUIController) {
                        $script:GUIController.SetSubProgressMarquee("Starting SQL Server (SHAREPOINT) service...")
                    }
                    try { Start-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue } catch { $null = $_ }
                    $waitStart = Get-Date
                    while (((Get-Date) - $waitStart).TotalSeconds -lt 90) {
                        $sqlSvc = Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue
                        if ($sqlSvc -and $sqlSvc.Status -eq [System.ServiceProcess.ServiceControllerStatus]::Running) {
                            break
                        }
                        if ($sqlSvc -and $sqlSvc.Status -eq [System.ServiceProcess.ServiceControllerStatus]::Stopped) {
                            try { Start-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue } catch { $null = $_ }
                        }
                        Wait-SPGuiResponsive -Milliseconds 1000
                    }
                    Wait-SPGuiResponsive -Milliseconds 2000
                } elseif ($needSqlRestart -and $RestartIfConfigChanged) {
                    Write-InstallLog "Restarting SQL Server service (MSSQL`$SHAREPOINT) to apply network protocol and port settings..." "Info"
                    try { Restart-Service -Name "MSSQL`$SHAREPOINT" -Force -ErrorAction SilentlyContinue } catch { $null = $_ }
                    Wait-SPGuiResponsive -Milliseconds 3000
                }
            }
        } catch { $null = $_ }
    }
}

function Invoke-SPSqlScriptFileAdoNet {
    param(
        [string]$ServerInstance = "localhost\SHAREPOINT",
        [string]$SqlFilePath,
        [hashtable]$Variables = @{}
    )
    if ([string]::IsNullOrWhiteSpace($SqlFilePath) -or -not (Test-Path -LiteralPath $SqlFilePath)) {
        return
    }
    Initialize-SPSqlTlsAndLocalInstance -EnsureRunning

    $rawSql = [System.IO.File]::ReadAllText($SqlFilePath, [System.Text.Encoding]::UTF8)
    foreach ($kv in $Variables.GetEnumerator()) {
        $cleanVal = ([string]$kv.Value).Replace(([string][char]0), "")
        $escapedVal = $cleanVal.Replace("'", "''")
        $rawSql = $rawSql.Replace("`$($($kv.Key))", $escapedVal)
    }
    $batches = @($rawSql -split '(?im)^\s*GO\s*;?\s*$')

    $isLocalSharePointInstance = ($ServerInstance -imatch '^(localhost|\.|127\.0\.0\.1|' + [regex]::Escape($env:COMPUTERNAME) + ')\\SHAREPOINT$')
    $candidateServers = New-Object System.Collections.Generic.List[string]
    if ($isLocalSharePointInstance) {
        $candidateServers.Add('np:\\.\pipe\MSSQL$SHAREPOINT\sql\query')
        $candidateServers.Add('lpc:localhost\SHAREPOINT')
        $candidateServers.Add($ServerInstance)
        $candidateServers.Add("$env:COMPUTERNAME\SHAREPOINT")
        $candidateServers.Add('tcp:127.0.0.1,1433')
    } else {
        $candidateServers.Add($ServerInstance)
    }

    $conn = $null
    $lastOpenErr = $null
    $maxAttempts = 12
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        foreach ($srvCandidate in $candidateServers) {
            $connStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
                New-SPSqlSafeConnectionString -ServerInstance $srvCandidate -Database "master" -ConnectTimeout 15
            } else {
                $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                $csb["Data Source"] = $srvCandidate
                $csb["Initial Catalog"] = "master"
                $csb["Integrated Security"] = $true
                $csb["Encrypt"] = $false
                $csb["TrustServerCertificate"] = $true
                $csb["Connect Timeout"] = 15
                $csb.ConnectionString
            }
            $tryConn = New-Object System.Data.SqlClient.SqlConnection($connStr)
            try {
                $tryConn.Open()
                $conn = $tryConn
                break
            } catch {
                $lastOpenErr = $_
                try { $tryConn.Dispose() } catch { $null = $_ }
            }
        }
        if ($null -ne $conn) {
            break
        }
        if ($isLocalSharePointInstance) {
            if ($attempt -eq 4 -or $attempt -eq 8) {
                Write-InstallLog "Waiting for local SQL Server (SHAREPOINT) pre-login / recovery readiness (attempt $attempt/$maxAttempts): $($lastOpenErr.Exception.Message)" "Warning"
                try {
                    $svcCheck = Get-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue
                    if ($svcCheck) {
                        if ($svcCheck.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                            Start-Service -Name "MSSQL`$SHAREPOINT" -ErrorAction SilentlyContinue
                        } elseif ($attempt -eq 4) {
                            Restart-Service -Name "MSSQL`$SHAREPOINT" -Force -ErrorAction SilentlyContinue
                        }
                    }
                } catch { $null = $_ }
            }
        }
        Wait-SPGuiResponsive -Milliseconds 3000
    }

    if ($null -eq $conn) {
        if ($lastOpenErr) { throw $lastOpenErr }
        throw "Could not open SQL connection to $ServerInstance."
    }

    try {
        foreach ($batch in $batches) {
            $trimmed = $batch.Trim()
            if ([string]::IsNullOrWhiteSpace($trimmed)) { continue }
            $cmd = $conn.CreateCommand()
            $cmd.CommandTimeout = 60
            $cmd.CommandText = $trimmed
            try {
                $null = $cmd.ExecuteNonQuery()
            } catch {
                Write-InstallLog "SQL batch note ($(Split-Path $SqlFilePath -Leaf)): $($_.Exception.Message)" "Warning"
            } finally {
                $cmd.Dispose()
            }
        }
    } finally {
        $conn.Close()
        $conn.Dispose()
    }
}

function Optimize-SqlServer {
    param([string]$SqlCmdPath = "")
    $activeEd = Get-ActiveSpEdition
    $osForSql = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } else { "WS2016" }
    $curModeOptRaw = if (Test-Path $InstallModeFile) {
        $cfgOpt = Get-Content $InstallModeFile -ErrorAction SilentlyContinue
        if ($cfgOpt -and $cfgOpt.Count -gt 0) { $cfgOpt[0].Trim() } else { $script:CurrentSelectedModeNumber }
    } else {
        $script:CurrentSelectedModeNumber
    }
    $curModeOpt = Resolve-SPEffectiveInstallMode -ModeInput $curModeOptRaw -PersistIfCoerced

    $optSqlFile = if (Get-Command Resolve-SPStepConfigFile -ErrorAction SilentlyContinue) {
        Resolve-SPStepConfigFile -StepObject "sql-optimize" -EditionCode $activeEd -ModeNumber $curModeOpt -OsCode $osForSql -ProjectRoot $ScriptDir
    } else {
        ""
    }
    if ([string]::IsNullOrWhiteSpace($optSqlFile) -or -not (Test-Path -LiteralPath $optSqlFile)) {
        Write-InstallLog "No SQL optimization configuration file assigned for Mode $curModeOpt / $activeEd ($osForSql) - skipping SQL optimization." "Info"
        return
    }

    $sqlToolsDir = Join-Path $ScriptDir "scripts\sql"
    if (-not (Test-Path $sqlToolsDir)) { $sqlToolsDir = Join-Path $ScriptDir "scripts" }

    Initialize-SPSqlTlsAndLocalInstance -EnsureRunning -RestartIfConfigChanged

    Write-InstallLog "Applying SQL optimization profile '$(Split-Path $optSqlFile -Leaf)' ($activeEd / Mode $curModeOpt)..." "Info"
    Invoke-SPSqlScriptFileAdoNet -ServerInstance "localhost\SHAREPOINT" -SqlFilePath $optSqlFile

    Write-InstallLog "Configuring TempDB (file symmetry)..." "Info"
    $tempDbSqlFile = Join-Path $sqlToolsDir "configure_tempdb.sql"
    Invoke-SPSqlScriptFileAdoNet -ServerInstance "localhost\SHAREPOINT" -SqlFilePath $tempDbSqlFile

    Write-InstallLog "Configuring least-privilege SQL permissions for local SQL administrators and SharePoint service accounts..." "Info"
    $netSvcSid = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")
    $netSvcAccount = try { $netSvcSid.Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
    $sysSid = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-18")
    $sysAccount = try { $sysSid.Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\SYSTEM" }
    $admSid = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-32-544")
    $admGroup = try { $admSid.Translate([System.Security.Principal.NTAccount]).Value } catch { "BUILTIN\Administrators" }
    $curAccount = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

    # Map each login to its highest required least-privilege role profile:
    # SetupAdmin  (local Mode 2/3 setup admins only) > FarmRoles (securityadmin+dbcreator) > ConnectOnly (login only)
    $rolePriority = @{ "ConnectOnly" = 1; "FarmRoles" = 2; "SetupAdmin" = 3 }
    $loginRoleMap = [System.Collections.Specialized.CollectionsUtil]::CreateCaseInsensitiveHashtable()
    $registerSqlRole = {
        param([string]$AccountName, [string]$Profile)
        if ([string]::IsNullOrWhiteSpace($AccountName) -or ($AccountName -match '^\.\\')) { return }
        $validLogin = Resolve-SPValidWindowsAccount -AccountName $AccountName
        if ([string]::IsNullOrWhiteSpace($validLogin)) { $validLogin = $AccountName.Trim() }
        if ([string]::IsNullOrWhiteSpace($validLogin)) { return }
        $newPrio = if ($rolePriority.ContainsKey($Profile)) { $rolePriority[$Profile] } else { 1 }
        $curPrio = if ($loginRoleMap.ContainsKey($validLogin)) { $rolePriority[$loginRoleMap[$validLogin]] } else { 0 }
        if ($newPrio -gt $curPrio) {
            $loginRoleMap[$validLogin] = $Profile
        }
    }

    & $registerSqlRole $sysAccount "SetupAdmin"
    & $registerSqlRole $admGroup "SetupAdmin"
    & $registerSqlRole $curAccount "SetupAdmin"
    if ($curModeOpt -eq "2") {
        & $registerSqlRole $netSvcAccount "SetupAdmin"
    }
    if ($detectedUser) {
        & $registerSqlRole $detectedUser "SetupAdmin"
    }

    # Microsoft least privilege: grant local SetupAdmin only to the Setup/Install account;
    # SharePoint itself automatically creates SQL logins & DB roles for Farm, AppPool, Services & Search when provisioned.
    $accCfgPathSql = Join-Path $StateDir "sp_accounts_config.json"
    if ($curModeOpt -ne "2" -and (Test-Path -LiteralPath $accCfgPathSql)) {
        try {
            $accObjSql = Get-Content -LiteralPath $accCfgPathSql -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($accObjSql.PSObject.Properties["InstallAccount"]) {
                $instRole = if ($curModeOpt -eq "3") { "SetupAdmin" } else { "FarmRoles" }
                & $registerSqlRole ([string]$accObjSql.InstallAccount) $instRole
            }
        } catch { $null = $_ }
    }

    $grantMsdbPubFlag = if ($curModeOpt -eq "2") { "1" } else { "0" }
    $grantSqlFile = Join-Path $sqlToolsDir "grant_permissions.sql"
    $msdbFlagApplied = $false
    foreach ($loginKey in $loginRoleMap.Keys) {
        $profName = [string]$loginRoleMap[$loginKey]
        $curMsdbFlag = if (($grantMsdbPubFlag -eq "1") -and (-not $msdbFlagApplied)) { $msdbFlagApplied = $true; "1" } else { "0" }
        Invoke-SPSqlScriptFileAdoNet -ServerInstance "localhost\SHAREPOINT" -SqlFilePath $grantSqlFile -Variables @{
            SqlLogin                  = $loginKey
            RoleProfile               = $profName
            GrantStandaloneMsdbPublic = $curMsdbFlag
        }
    }
}

function Test-TcpPort {
    param(
        [string]$ComputerName,
        [int]$Port,
        [int]$TimeoutMs = 2500
    )
    try {
        $tcp = New-Object System.Net.Sockets.TcpClient
        $iar = $tcp.BeginConnect($ComputerName, $Port, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($TimeoutMs, $false)) {
            $tcp.Close()
            return $false
        }
        $tcp.EndConnect($iar)
        $tcp.Close()
        return $true
    }
    catch {
        return $false
    }
}

function Test-UdpPort1434 {
    param(
        [string]$ComputerName,
        [int]$TimeoutMs = 2000
    )
    try {
        $udp = New-Object System.Net.Sockets.UdpClient
        $udp.Client.ReceiveTimeout = $TimeoutMs
        $udp.Connect($ComputerName, 1434)
        $packet = [byte[]]@(0x02) # SSERVPKT query instances
        $udp.Send($packet, $packet.Length) | Out-Null
        $remoteEp = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
        $received = $udp.Receive([ref]$remoteEp)
        $udp.Close()
        return ($received -and $received.Length -gt 0)
    }
    catch {
        return $false
    }
}

function Test-SqlConnectionEndpoint {
    param(
        [string]$ServerOrAlias,
        [int]$TimeoutSec = 10
    )
    $conn = $null
    $cmd = $null
    $reader = $null
    try {
        Initialize-SPSqlTlsAndLocalInstance
        $connStr = if (Get-Command New-SPSqlSafeConnectionString -ErrorAction SilentlyContinue) {
            New-SPSqlSafeConnectionString -DataSource $ServerOrAlias -ConnectTimeout $TimeoutSec
        } else {
            $csb = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $csb.DataSource = $ServerOrAlias
            $csb.IntegratedSecurity = $true
            $csb.Encrypt = $false
            $csb.TrustServerCertificate = $true
            $csb.ConnectTimeout = $TimeoutSec
            $csb.ConnectionString
        }
        $conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
        $conn.Open()
        $sqlToolsDir = Join-Path $ScriptDir "scripts\sql"
        if (-not (Test-Path -LiteralPath $sqlToolsDir)) { $sqlToolsDir = Join-Path $ScriptDir "tools\sql" }
        $chkSqlFile = Join-Path $sqlToolsDir "check_permissions.sql"
        $cmd = $conn.CreateCommand()
        if (Test-Path -LiteralPath $chkSqlFile) {
            $cmd.CommandText = ((Get-Content -LiteralPath $chkSqlFile -Raw -Encoding UTF8) -split '(?m)^\s*GO\s*$') -join ';'
        } else {
            $cmd.CommandText = "SELECT SYSTEM_USER AS CurrentLogin, ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS IsSysAdmin, ISNULL(IS_SRVROLEMEMBER('securityadmin'), 0) AS IsSecurityAdmin, ISNULL(IS_SRVROLEMEMBER('dbcreator'), 0) AS IsDbCreator;"
        }
        $reader = $cmd.ExecuteReader()
        $isSa = $false; $isSec = $false; $isDbc = $false; $login = ""
        if ($reader.Read()) {
            $isSa = ([int]$reader["IsSysAdmin"] -eq 1)
            $isSec = ([int]$reader["IsSecurityAdmin"] -eq 1)
            $isDbc = ([int]$reader["IsDbCreator"] -eq 1)
            $login = [string]$reader["CurrentLogin"]
        }

        $hasFullRights = $isSa -or ($isSec -and $isDbc)
        return @{
            Success         = $true
            HasRights       = $hasFullRights
            IsSysAdmin      = $isSa
            IsSecurityAdmin = $isSec
            IsDbCreator     = $isDbc
            CurrentLogin    = $login
            Message         = if ($hasFullRights) { "Connection succeeded! Login '$login' has farm database permissions (sysadmin/dbcreator/securityadmin)." } else { "Connection succeeded (login '$login'), but dbcreator/securityadmin roles are missing." }
        }
    }
    catch {
        return @{ Success = $false; HasRights = $false; Message = $_.Exception.Message }
    }
    finally {
        if ($reader) { try { $reader.Close(); $reader.Dispose() } catch { $null = $_ } }
        if ($cmd) { try { $cmd.Dispose() } catch { $null = $_ } }
        if ($conn) { try { $conn.Close(); $conn.Dispose() } catch { $null = $_ } }
    }
}

function Enable-SharePointFirewallRule {
    try {
        $hasNetSec = Get-Command New-NetFirewallRule -ErrorAction SilentlyContinue
        $rules = @(
            @{ Name = "SharePoint-CentralAdmin-8080"; Port = "8080"; Desc = "SharePoint Central Administration" },
            @{ Name = "SharePoint-DistributedCache-22233-22236"; Port = "22233,22234,22235,22236"; Desc = "AppFabric Distributed Cache" },
            @{ Name = "SharePoint-WebServices-32843-32845"; Port = "32843,32844,32845"; Desc = "SharePoint Web Services STS WCF" },
            @{ Name = "SharePoint-WebApps-80-443"; Port = "80,443"; Desc = "SharePoint Web Applications" },
            @{ Name = "SharePoint-NetTcp-808"; Port = "808"; Desc = "SharePoint Net.Tcp Port Sharing" },
            @{ Name = "SharePoint-Search-16500-16519"; Port = "16500-16519"; Desc = "SharePoint Search NodeRunner" }
        )
        foreach ($r in $rules) {
            if ($hasNetSec) {
                $existing = Get-NetFirewallRule -Name $r.Name -ErrorAction SilentlyContinue
                if (-not $existing) {
                    New-NetFirewallRule -Name $r.Name -DisplayName $r.Desc -Direction Inbound -LocalPort ($r.Port -split ',') -Protocol TCP -Action Allow -ErrorAction SilentlyContinue | Out-Null
                }
            }
            else {
                netsh advfirewall firewall add rule name="$($r.Desc)" dir=in action=allow protocol=TCP localport="$($r.Port)" | Out-Null
            }
        }
        # AppFabric Distributed Cache requires ICMPv4 Echo Request (Ping) for node health checks on WS2016+ VMs
        & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ICMPv4-In" >$null 2>&1
        & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-In" dir=in action=allow protocol=icmpv4:8,any profile=any >$null 2>&1
        & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ICMPv4-Out" >$null 2>&1
        & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ICMPv4-Out" dir=out action=allow protocol=icmpv4:8,any profile=any >$null 2>&1
        $afExeFw = "$env:ProgramFiles\AppFabric 1.1 for Windows Server\DistributedCacheService.exe"
        if (Test-Path -LiteralPath $afExeFw) {
            & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ServiceExe-In" >$null 2>&1
            & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ServiceExe-In" dir=in action=allow program="$afExeFw" profile=any >$null 2>&1
            & netsh.exe advfirewall firewall delete rule name="SharePoint-AppFabric-ServiceExe-Out" >$null 2>&1
            & netsh.exe advfirewall firewall add rule name="SharePoint-AppFabric-ServiceExe-Out" dir=out action=allow program="$afExeFw" profile=any >$null 2>&1
        }
        Write-InstallLog "Windows Firewall rules for SharePoint services have been verified." "Success"
    }
    catch {
        Write-InstallLog "Failed to verify Windows Firewall rules: $($_.Exception.Message)" "Warning"
    }
}

function Test-SharePointPortsAndFirewall {
    param(
        [string]$SqlHost,
        [string]$SqlInstanceName,
        [string]$InstallMode
    )
    $modeText = if ($InstallMode) { " (Mode $InstallMode)" } else { "" }
    Write-InstallLog "Running network port and SharePoint farm service diagnostics$modeText..." "Info"

    $results = @{
        SqlPortOk = $true
    }

    # 1. SQL Server
    if ($InstallMode -in @("2", "3") -and ($SqlHost -imatch '^(localhost|\.|127\.0\.0\.1|' + [regex]::Escape($env:COMPUTERNAME) + ')(\\SHAREPOINT)?$' -or [string]::IsNullOrWhiteSpace($SqlHost))) {
        Initialize-SPSqlTlsAndLocalInstance -EnsureRunning
        $svcSql = Get-Service -Name "MSSQL`$SHAREPOINT", "MSSQLSERVER" -ErrorAction SilentlyContinue | Where-Object { $_.Status -eq 'Running' } | Select-Object -First 1
        $sqlRunning = ($null -ne $svcSql)
        $results.SqlPortOk = $sqlRunning
        if ($sqlRunning) {
            Write-InstallLog "SQL Server (SHAREPOINT) - service status: Running [OK]." "Success"
        } else {
            Write-InstallLog "SQL Server (SHAREPOINT) - service is not running!" "Error"
        }
    }
    elseif ($SqlHost) {
        $cleanHost = ($SqlHost -split '\\')[0]
        $sql1433 = Test-TcpPort -ComputerName $cleanHost -Port 1433 -TimeoutMs 2500
        $results.SqlPortOk = $sql1433
        $sqlDesc = if ($SqlInstanceName -and $SqlInstanceName -notin @("BEZ ALIASU", "NO ALIAS")) { "SQL Server ($SqlInstanceName)" } else { "SQL Server Engine" }
        if ($sql1433) {
            Write-InstallLog "Port 1433 TCP ($sqlDesc on $cleanHost): Open [OK]." "Success"
        } else {
            Write-InstallLog "Port 1433 TCP ($sqlDesc on $cleanHost): No response / blocked!" "Error"
        }

        # SQL Browser 1434 UDP
        if ($SqlHost -like "*\*" -and $cleanHost -notin @("localhost", "127.0.0.1", $env:COMPUTERNAME)) {
            $sql1434 = Test-UdpPort1434 -ComputerName $cleanHost -TimeoutMs 2000
            if ($sql1434) {
                Write-InstallLog "Port 1434 UDP (SQL Browser on $cleanHost): Open [OK]." "Success"
            } else {
                Write-InstallLog "Port 1434 UDP (SQL Browser on $cleanHost): No response (warning)." "Warning"
            }
        }
    }

    # 2. Active Directory Domain Controller (AD)
    $domainName = $null
    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue
        if ($cs -and $cs.PartOfDomain -and $cs.Domain) { $domainName = $cs.Domain }
    }
    catch { $null = $_ }

    if ($domainName) {
        $ldapOk = Test-TcpPort -ComputerName $domainName -Port 389 -TimeoutMs 2000
        $kerbOk = Test-TcpPort -ComputerName $domainName -Port 88 -TimeoutMs 2000
        if ($ldapOk) {
            Write-InstallLog "Active Directory LDAP (Port 389 on $domainName): Open [OK]." "Success"
        } else {
            Write-InstallLog "Active Directory LDAP (Port 389 on $domainName): No response." "Warning"
        }
        if ($kerbOk) {
            Write-InstallLog "Kerberos Auth (Port 88 on $domainName): Open [OK]." "Success"
        } else {
            Write-InstallLog "Kerberos Auth (Port 88 on $domainName): No response." "Warning"
        }
    }

    # 3. Central Administration port (8080)
    $listeners = @()
    try {
        $listeners = [System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners()
    }
    catch { $null = $_ }
    $port8080InUse = $null -ne ($listeners | Where-Object { $_.Port -eq 8080 })
    if (-not $port8080InUse) {
        Write-InstallLog "Port 8080 TCP (Central Administration): Free [OK]." "Success"
    } else {
        Write-InstallLog "Port 8080 TCP: Currently in use by another process." "Warning"
    }

    # 4. Verify and automatically ensure Windows Firewall rules
    Enable-SharePointFirewallRule
    return $results
}

function Resolve-SqlTargetConnection {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'InstallModeFilePath')]
    param(
        [string]$AliasName,
        [string]$TargetServer,
        [string]$InstallMode,
        [string]$InstallModeFilePath
    )

    $currentTarget = $TargetServer

    while ($true) {
        $hostOnly = ($currentTarget -split '\\')[0]
        $tcpOk = $true
        if ($InstallMode -eq "1" -and $currentTarget -notin @("BRAK_ADRESU", "NO_ADDRESS") -and -not [string]::IsNullOrWhiteSpace($currentTarget)) {
            Write-InstallLog "Checking connection to SQL Server: $currentTarget (alias '$AliasName')..." "Info"
            $tcpOk = Test-TcpPort -ComputerName $hostOnly -Port 1433 -TimeoutMs 3000
        }

        # Test SQL connection via ADO.NET
        $sqlTest = Test-SqlConnectionEndpoint -ServerOrAlias $AliasName -TimeoutSec 7

        if ($tcpOk -and $sqlTest.Success -and $sqlTest.HasRights) {
            Write-InstallLog "Connection to SQL database engine succeeded! $($sqlTest.Message)" "Success"
            return $currentTarget
        }
        elseif ($tcpOk -and ($sqlTest.Success -or ($sqlTest.Message -match "Login failed|user|SSPI|auth|uprawnien|zalogowania|missing"))) {
            Write-InstallLog "SQL engine detected, but an installer account permission issue occurred: $($sqlTest.Message)" "Warning"
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $ans = [System.Windows.Forms.MessageBox]::Show(
                "SQL Server ($AliasName) was detected, but there is an issue with the installer account permissions:`n`n$($sqlTest.Message)`n`nDo you want to continue anyway (Yes) or abort the installation (No)?",
                "SQL Server Permissions",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
                Write-InstallLog "Continuing with current SQL address (ensure dbcreator and securityadmin roles are granted before PSConfig)." "Warning"
                return $currentTarget
            } else {
                throw "Missing required SQL database permissions: $($sqlTest.Message)"
            }
        }
        else {
            Add-Type -AssemblyName System.Windows.Forms -ErrorAction SilentlyContinue
            $errDetail = if (-not $tcpOk) { "No response on TCP port 1433 (host unreachable or port blocked by firewall)." } else { $sqlTest.Message }
            Write-InstallLog "SQL database server connection error: $errDetail" "Error"
            $res = [System.Windows.Forms.MessageBox]::Show(
                "Failed to establish connection to the SQL database server!`n`nAlias: $AliasName`nTarget server: $currentTarget`nReason: $errDetail`n`nDo you want to retry the connection (Yes) or abort the installation (No)?",
                "SQL Connection Error",
                [System.Windows.Forms.MessageBoxButtons]::YesNo,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
            if ($res -eq [System.Windows.Forms.DialogResult]::Yes) {
                continue
            }
            else {
                throw "Failed to connect to SQL Server ($currentTarget). Reason: $errDetail"
            }
        }
    }
}

function Invoke-SqlStep {
    param([Parameter(Mandatory = $true)][string]$StepKey)
    $activeEd = Get-ActiveSpEdition
    $osForSql = if ($script:GUIController -and $script:GUIController.DetectedOsCode) { [string]$script:GUIController.DetectedOsCode } elseif ($initOsCode) { $initOsCode } elseif ($isWS2012R2) { "WS2012R2" } else { "WS2016" }
    $curModeSqlRaw = if (Test-Path $InstallModeFile) {
        $cfgSql = Get-Content $InstallModeFile -ErrorAction SilentlyContinue
        if ($cfgSql -and $cfgSql.Count -gt 0) { $cfgSql[0].Trim() } else { $script:CurrentSelectedModeNumber }
    } else {
        $script:CurrentSelectedModeNumber
    }
    $curModeSql = Resolve-SPEffectiveInstallMode -ModeInput $curModeSqlRaw -PersistIfCoerced
    $sqlProf = if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
        (Get-SPPipelineExceptionMatrix -EditionCode $activeEd -OsCode $osForSql -ModeInput $curModeSql).SqlProfile
    } else {
        $null
    }

    switch ($StepKey) {
        "sql-install" {
            $iniPath = if (Get-Command Resolve-SPStepConfigFile -ErrorAction SilentlyContinue) {
                Resolve-SPStepConfigFile -StepObject "sql-install" -EditionCode $activeEd -ModeNumber $curModeSql -OsCode $osForSql -ProjectRoot $ScriptDir
            } else {
                ""
            }
            if ([string]::IsNullOrWhiteSpace($iniPath) -or -not (Test-Path -LiteralPath $iniPath)) {
                Write-InstallLog "No SQL Setup configuration file assigned for Mode $curModeSql / $activeEd ($osForSql) - skipping local SQL installation." "Info"
                return $true
            }

            $unpFolder = if ($sqlProf -and $sqlProf.UnpackedFolder) { $sqlProf.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
            $sqlStepLabel = if ($sqlProf -and $sqlProf.StepNameEn) { $sqlProf.StepNameEn } else { "SQL Server 2017 (SHAREPOINT)" }
            $SqlSetup = Resolve-InstallPath "InstallersUnpacked\$unpFolder\SETUP.EXE"

            $netSvcSid = New-Object System.Security.Principal.SecurityIdentifier("S-1-5-20")
            $netSvcAccount = try { $netSvcSid.Translate([System.Security.Principal.NTAccount]).Value } catch { "NT AUTHORITY\NETWORK SERVICE" }
            # Least-privilege SQLSYSADMINACCOUNTS: ONLY BUILTIN\Administrators, detected setup user,
            # local InstallAccount (in Mode 3), and NETWORK SERVICE (ONLY in Mode 2 Stand-alone).
            # Never grant SQL sysadmin to AppPool, Services, Search, or Farm accounts!
            $rawAdminsList = @($builtinAdminAccount)
            if ($curModeSql -eq "2") {
                $rawAdminsList += $netSvcAccount
            }
            if ($detectedUser -and ($rawAdminsList -notcontains $detectedUser)) {
                $rawAdminsList += $detectedUser
            }
            $accObjSql = $null
            $accCfgPathSql = Join-Path $StateDir "sp_accounts_config.json"
            if (Test-Path -LiteralPath $accCfgPathSql) {
                try {
                    $accObjSql = Get-Content -LiteralPath $accCfgPathSql -Raw -Encoding UTF8 | ConvertFrom-Json
                    if ($curModeSql -eq "3" -and $accObjSql -and $accObjSql.PSObject.Properties["InstallAccount"]) {
                        $valAcc = [string]$accObjSql.InstallAccount
                        if (-not [string]::IsNullOrWhiteSpace($valAcc) -and ($valAcc -notmatch '^\.\\') -and ($rawAdminsList -notcontains $valAcc)) {
                            $rawAdminsList += $valAcc
                        }
                    }
                } catch { $null = $_ }
            }
            $sysAdminsList = @()
            foreach ($candAdm in $rawAdminsList) {
                $validAdm = Resolve-SPValidWindowsAccount -AccountName $candAdm
                if (-not [string]::IsNullOrWhiteSpace($validAdm) -and ($sysAdminsList -notcontains $validAdm)) {
                    $sysAdminsList += $validAdm
                }
            }
            $sysAdminsFormatted = ($sysAdminsList | Select-Object -Unique | ForEach-Object { "`"$_`"" }) -join " "

            $sqlSvcAcctToSet = $netSvcAccount
            $sqlSvcPwdToSet  = ""
            $agtSvcAcctToSet = $netSvcAccount
            $agtSvcPwdToSet  = ""
            if ($curModeSql -eq "3" -and $accObjSql -and ($accObjSql.SqlAuthMode -match 'Kerberos' -or [bool]$accObjSql.UseSqlGmsa) -and (Get-SPHostDomainState).IsDomainJoined) {
                $candEng = Resolve-SPValidWindowsAccount -AccountName ([string]$accObjSql.SqlEngineAccount)
                $candAgt = Resolve-SPValidWindowsAccount -AccountName ([string]$accObjSql.SqlAgentAccount)
                if ($candEng -and ($candEng.EndsWith('$') -or -not [string]::IsNullOrWhiteSpace([string]$accObjSql.AccountPassword))) {
                    $sqlSvcAcctToSet = $candEng
                    if (-not $candEng.EndsWith('$')) { $sqlSvcPwdToSet = [string]$accObjSql.AccountPassword }
                }
                if ($candAgt -and ($candAgt.EndsWith('$') -or -not [string]::IsNullOrWhiteSpace([string]$accObjSql.AccountPassword))) {
                    $agtSvcAcctToSet = $candAgt
                    if (-not $candAgt.EndsWith('$')) { $agtSvcPwdToSet = [string]$accObjSql.AccountPassword }
                }
            }

            if ($sqlSvcAcctToSet.EndsWith('$') -or $agtSvcAcctToSet.EndsWith('$')) {
                # Prevent WS2012R2 DC SCM/LSASS Trigger-Start deadlock (KB4294429) during SQL Setup SqlEngineDBStartConfigAction
                foreach ($preSvcName in @("NTDS", "Netlogon", "DNS", "Kdc", "KeyIso", "KdsSvc")) {
                    $preSvc = Get-Service -Name $preSvcName -ErrorAction SilentlyContinue
                    if ($preSvc) {
                        if ($preSvcName -eq "KdsSvc") {
                            $kdsDepsPre = New-Object 'System.Collections.Generic.List[string]'
                            foreach ($kdPre in @("RpcSs", "NTDS", "Netlogon", "DNS", "Kdc")) {
                                if (Get-Service -Name $kdPre -ErrorAction SilentlyContinue) { $kdsDepsPre.Add($kdPre) }
                            }
                            $kdsDepStrPre = ($kdsDepsPre -join "/")
                            if (-not [string]::IsNullOrWhiteSpace($kdsDepStrPre)) {
                                & sc.exe config KdsSvc start= auto depend= $kdsDepStrPre 2>&1 | Out-Null
                            } else {
                                & sc.exe config KdsSvc start= auto 2>&1 | Out-Null
                            }
                            & sc.exe failure KdsSvc reset= 86400 actions= restart/5000/restart/10000/restart/30000 2>&1 | Out-Null
                        }
                        if ($preSvc.Status -ne [System.ServiceProcess.ServiceControllerStatus]::Running) {
                            Write-InstallLog "Starting prerequisite service '$preSvcName' before SQL Server gMSA installation..." "Info"
                            try { Start-Service -Name $preSvcName -ErrorAction SilentlyContinue } catch { $null = $_ }
                        }
                    }
                }
            }

            # Use MatchEvaluator so passwords/accounts containing '$' (e.g., gMSA 'DOM\svc-sql$' or 'P@ss$1') are never corrupted by regex group substitution
            $rawIni = [System.IO.File]::ReadAllText($iniPath, [System.Text.Encoding]::UTF8)
            $rawIni = [regex]::Replace($rawIni, '(?m)^SQLSVCACCOUNT=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "SQLSVCACCOUNT=`"$sqlSvcAcctToSet`"" })
            if (-not [string]::IsNullOrEmpty($sqlSvcPwdToSet)) {
                $escSqlPwd = $sqlSvcPwdToSet.Replace('"', '""')
                if ($rawIni -match '(?m)^SQLSVCPASSWORD=') {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^SQLSVCPASSWORD=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "SQLSVCPASSWORD=`"$escSqlPwd`"" })
                } else {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^(SQLSVCACCOUNT=.*)$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`nSQLSVCPASSWORD=`"$escSqlPwd`"" })
                }
            }
            $rawIni = [regex]::Replace($rawIni, '(?m)^AGTSVCACCOUNT=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "AGTSVCACCOUNT=`"$agtSvcAcctToSet`"" })
            if (-not [string]::IsNullOrEmpty($agtSvcPwdToSet) -and ($rawIni -match '(?m)^AGTSVCACCOUNT=')) {
                $escAgtPwd = $agtSvcPwdToSet.Replace('"', '""')
                if ($rawIni -match '(?m)^AGTSVCPASSWORD=') {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^AGTSVCPASSWORD=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "AGTSVCPASSWORD=`"$escAgtPwd`"" })
                } else {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^(AGTSVCACCOUNT=.*)$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`nAGTSVCPASSWORD=`"$escAgtPwd`"" })
                }
            }
            if (-not [string]::IsNullOrWhiteSpace($sysAdminsFormatted)) {
                if ($rawIni -match '(?m)^SQLSYSADMINACCOUNTS=') {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^SQLSYSADMINACCOUNTS=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "SQLSYSADMINACCOUNTS=$sysAdminsFormatted" })
                } elseif ($sqlProf -and $sqlProf.SqlTier -eq "Full" -and $rawIni -match '(?m)^ADDCURRENTUSERASSQLADMIN=') {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^ADDCURRENTUSERASSQLADMIN=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "SQLSYSADMINACCOUNTS=$sysAdminsFormatted" })
                } else {
                    $rawIni = [regex]::Replace($rawIni, '(\[OPTIONS\])', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`nSQLSYSADMINACCOUNTS=$sysAdminsFormatted" })
                }
            }

            if ($sqlProf -and $sqlProf.RequiresProductKey) {
                $resolvedSqlPid = if (Get-Command Resolve-SPSqlProductKey -ErrorAction SilentlyContinue) {
                    Resolve-SPSqlProductKey -EditionCode $activeEd -StateDir $StateDir -OsCode $osForSql -ModeNumber $curModeSql
                } else {
                    "22222-00000-00000-00000-00000"
                }
                $preserveEmbeddedDefaultPid = $false
                if ($sqlProf.SqlTier -eq "Full" -and [int]$sqlProf.SqlMajorVersion -le 12) {
                    if ($resolvedSqlPid -in @("22222-00000-00000-00000-00000", "33333-00000-00000-00000-00000")) {
                        $resolvedSqlPid = "00000-00000-00000-00000-00000"
                    }
                    if ($resolvedSqlPid -eq "00000-00000-00000-00000-00000" -and (-not [string]::IsNullOrWhiteSpace($SqlSetup))) {
                        $sqlMediaRoot = Split-Path -Parent $SqlSetup
                        $defaultSetupIni = Join-Path $sqlMediaRoot "x64\DefaultSetup.ini"
                        if (Test-Path -LiteralPath $defaultSetupIni -ErrorAction SilentlyContinue) {
                            $defIniRaw = [System.IO.File]::ReadAllText($defaultSetupIni, [System.Text.Encoding]::Default)
                            if ($defIniRaw -match '(?mi)^\s*PID\s*=\s*"?[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}-[A-Z0-9]{5}"?') {
                                $preserveEmbeddedDefaultPid = $true
                            }
                        }
                    }
                }
                if ($preserveEmbeddedDefaultPid) {
                    $rawIni = [regex]::Replace($rawIni, '(?m)^PID=.*\r?\n?', '')
                    Write-InstallLog "Preserving embedded SQL Server Product Key from media x64\DefaultSetup.ini." "Info"
                } elseif (-not [string]::IsNullOrWhiteSpace($resolvedSqlPid)) {
                    if ($rawIni -match '(?m)^PID=') {
                        $rawIni = [regex]::Replace($rawIni, '(?m)^PID=.*$', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "PID=`"$resolvedSqlPid`"" })
                    } else {
                        $rawIni = [regex]::Replace($rawIni, '(\[OPTIONS\])', [System.Text.RegularExpressions.MatchEvaluator]{ param($m) "$($m.Groups[1].Value)`r`nPID=`"$resolvedSqlPid`"" })
                    }
                    Write-InstallLog "Configured SQL Server Product Key (PID: [REDACTED]) in runtime setup configuration." "Info"
                }
            }

            $safeTempDbCount = [Math]::Min(4, [Math]::Max(1, [Environment]::ProcessorCount))
            if ($rawIni -match '(?m)^SQLTEMPDBFILECOUNT=') {
                $rawIni = [regex]::Replace($rawIni, '(?m)^SQLTEMPDBFILECOUNT=.*$', "SQLTEMPDBFILECOUNT=`"$safeTempDbCount`"")
            }

            if (-not (Test-Path -LiteralPath $StateDir)) {
                New-Item -ItemType Directory -Path $StateDir -Force -ErrorAction SilentlyContinue | Out-Null
            }
            $runtimeIniPath = Join-Path $StateDir "sql-active-setup.ini"
            # SQL Server SETUP.EXE (Chainer) parses ConfigurationFile.ini using the system ANSI code page (Encoding.Default),
            # not UTF-8; writing UTF-8 corrupts localized non-ASCII Windows account names (e.g. localized NetworkService).
            [System.IO.File]::WriteAllText($runtimeIniPath, $rawIni, [System.Text.Encoding]::Default)
            if (Get-Command Set-SPPrivateStateFileAcl -ErrorAction SilentlyContinue) {
                Set-SPPrivateStateFileAcl -FilePath $runtimeIniPath
            }

            $iniLeaf = Split-Path $iniPath -Leaf
            $SqlArgs = "/ConfigurationFile=`"$runtimeIniPath`" /IACCEPTSQLSERVERLICENSETERMS"
            if ($sqlProf -and [int]$sqlProf.SqlMajorVersion -le 12) {
                $SqlArgs = "$SqlArgs /SkipRules=RebootRequiredCheck"
            }
            if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                $null = Assert-SPPackageIntegrityBeforeUse -FilePath $SqlSetup -RequireMicrosoftSignature -DisplayName "$sqlStepLabel (SETUP.EXE)"
            }
            try {
                Invoke-Installer $SqlSetup $SqlArgs "SQL-INST" "$sqlStepLabel [$iniLeaf]"
            } finally {
                if (Test-Path -LiteralPath $runtimeIniPath -ErrorAction SilentlyContinue) {
                    Remove-Item -LiteralPath $runtimeIniPath -Force -ErrorAction SilentlyContinue
                }
            }
            Stop-Service -Name "SQLTELEMETRY`$SHAREPOINT", "SQLTELEMETRY" -ErrorAction SilentlyContinue
            Set-Service -Name "SQLTELEMETRY`$SHAREPOINT" -StartupType Disabled -ErrorAction SilentlyContinue
            Initialize-SPSqlTlsAndLocalInstance
        }
        "sql-upgrade" {
            $sqlInstVal = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
            $activeEdSql = Get-ActiveSpEdition
            $targetUpgMajor = if ($sqlProf -and $sqlProf.PSObject.Properties['TargetSqlMajor'] -and $sqlProf.TargetSqlMajor) {
                [int]$sqlProf.TargetSqlMajor
            } elseif ($sqlProf -and $sqlProf.UnpackedFolder -match '2025') { 17 }
            elseif ($sqlProf -and $sqlProf.UnpackedFolder -match '2022') { 16 }
            elseif ($sqlProf -and $sqlProf.UnpackedFolder -match '2019') { 15 }
            elseif ($sqlProf -and $sqlProf.UnpackedFolder -match '2017') { 14 }
            elseif ($activeEdSql -eq "SPSSE") { 15 }
            elseif ($activeEdSql -in @("SPS2016", "SPS2019") -or $initOsBuild -ge 14393) { 14 }
            else { 12 }
            $curSqlMajor = if ($sqlInstVal -match '^MSSQL(\d+)\.') { [int]$matches[1] } else { 0 }
            if ($curSqlMajor -lt $targetUpgMajor) {
                $unpFolder = if ($sqlProf -and $sqlProf.UnpackedFolder) { $sqlProf.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
                $SqlSetup = Resolve-InstallPath "InstallersUnpacked\$unpFolder\SETUP.EXE"
                if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                    $null = Assert-SPPackageIntegrityBeforeUse -FilePath $SqlSetup -RequireMicrosoftSignature -DisplayName "SQL Server Upgrade ($unpFolder)"
                }
                Invoke-Installer $SqlSetup "/QS /ACTION=Upgrade /INSTANCENAME=SHAREPOINT /IACCEPTSQLSERVERLICENSETERMS /SkipRules=RebootRequiredCheck" "5.2" "Upgrade to SQL Server ($unpFolder)"
                Stop-Service -Name "SQLTELEMETRY`$SHAREPOINT" -ErrorAction SilentlyContinue
                Set-Service -Name "SQLTELEMETRY`$SHAREPOINT" -StartupType Disabled -ErrorAction SilentlyContinue
            } else {
                Write-InstallLog "SHAREPOINT instance is already at or above target major version ($sqlInstVal >= MSSQL$targetUpgMajor)." "Success"
            }
        }
        "sql-cu-update" {
            $updFileName = if ($sqlProf -and $sqlProf.UpdateFileName) { $sqlProf.UpdateFileName } else { "SQLServer2017-KB5136062-x64.exe" }
            $updStepName = if ($sqlProf -and $sqlProf.UpdateStepNameEn) { $sqlProf.UpdateStepNameEn } else { "Hotfix KB5136062 (SQL 2017 CU31 GDR)" }
            $SqlPatch = Resolve-InstallPath "DL\sql\updates\$updFileName" "DL\sql\$updFileName"
            if ((Test-Path -LiteralPath $SqlPatch) -and (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue)) {
                $null = Assert-SPPackageIntegrityBeforeUse -FilePath $SqlPatch -ConfigDir (Join-Path $ScriptDir "config") -RequireMicrosoftSignature -DisplayName $updStepName
            }
            $SqlPatchArgs = "/qs /IAcceptSQLServerLicenseTerms /Action=Patch /AllInstances /SkipRules=RebootRequiredCheck"
            Invoke-Installer $SqlPatch $SqlPatchArgs "5.3" $updStepName
            Initialize-SPSqlTlsAndLocalInstance
        }
        "sql-rebuild-collation" {
            $unpFolder = if ($sqlProf -and $sqlProf.UnpackedFolder) { $sqlProf.UnpackedFolder } else { "SQLEXPR_2017_x64_ENU" }
            $SqlSetup = Resolve-InstallPath "InstallersUnpacked\$unpFolder\SETUP.EXE"
            if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                $null = Assert-SPPackageIntegrityBeforeUse -FilePath $SqlSetup -RequireMicrosoftSignature -DisplayName "SQL Server Rebuild ($unpFolder)"
            }
            Invoke-Installer $SqlSetup "/QS /ACTION=RebuildDatabase /INSTANCENAME=SHAREPOINT /SQLSYSADMINACCOUNTS=`"$builtinAdminAccount`" /SQLCOLLATION=Latin1_General_CI_AS_KS_WS /IACCEPTSQLSERVERLICENSETERMS /SkipRules=RebootRequiredCheck" "5.4" "Rebuild system databases (Collation Latin1_General_CI_AS_KS_WS)"
        }
        "sql-optimize" {
            Stop-Service -Name "SQLTELEMETRY`$SHAREPOINT" -ErrorAction SilentlyContinue
            Set-Service -Name "SQLTELEMETRY`$SHAREPOINT" -StartupType Disabled -ErrorAction SilentlyContinue
            Optimize-SqlServer
        }
        "sql-standalone-reg-spoof" {
            $regScript = Join-Path $ScriptDir "scripts\Set-SPSqlStandaloneRegistry.ps1"
            if (Test-Path -LiteralPath $regScript) {
                $edForSpoof = Get-ActiveSpEdition
                Write-InstallLog "Executing Set-SPSqlStandaloneRegistry.ps1 -Action Spoof2008R2 -SpEdition $edForSpoof..." "Info"
                $resObj = & $regScript -Action Spoof2008R2 -InstanceName "SHAREPOINT" -SpEdition $edForSpoof -PassThru
                Write-InstallLog "SHAREPOINT registry spoof active: CurrentVersion = $($resObj.CurrentVersion) (Original saved: $($resObj.OriginalCurrentVersion))." "Success"
            } else {
                throw "Script not found: $regScript"
            }
        }
        "sql-standalone-reg-restore" {
            $regScript = Join-Path $ScriptDir "scripts\Set-SPSqlStandaloneRegistry.ps1"
            if (Test-Path -LiteralPath $regScript) {
                $edForRestore = Get-ActiveSpEdition
                Write-InstallLog "Executing Set-SPSqlStandaloneRegistry.ps1 -Action RestoreTrueVersion -SpEdition $edForRestore..." "Info"
                $resObj = & $regScript -Action RestoreTrueVersion -InstanceName "SHAREPOINT" -SpEdition $edForRestore -PassThru
                Write-InstallLog "SHAREPOINT registry restored: CurrentVersion = $($resObj.CurrentVersion)." "Success"
            } else {
                throw "Script not found: $regScript"
            }
        }
        "ssms-install" {
            $useLegacySsms18 = ($osForSql -in @("WIN7SP1", "WIN81", "WS2012R2"))
            $ssmsFileName = if ($useLegacySsms18) { "SSMS-Setup-ENU-18.12.1.exe" } else { "SSMS-Setup-ENU.exe" }
            $ssmsLabel    = if ($useLegacySsms18) { "SQL Server Management Studio 18.12.1 (SSMS)" } else { "SQL Server Management Studio 20.2.1 (SSMS)" }
            $ssmsSetup = Resolve-InstallPath "DL\sql\$ssmsFileName" "DL\$ssmsFileName"
            if (Test-Path $ssmsSetup) {
                if (Get-Command Assert-SPPackageIntegrityBeforeUse -ErrorAction SilentlyContinue) {
                    $null = Assert-SPPackageIntegrityBeforeUse -FilePath $ssmsSetup -ConfigDir (Join-Path $ScriptDir "config") -RequireMicrosoftSignature -DisplayName $ssmsLabel
                }
                Write-InstallLog "Installing $ssmsLabel..." "Info"
                Invoke-Installer $ssmsSetup "/Install /Passive /Norestart" "5.5" $ssmsLabel -Optional
            } else {
                Write-InstallLog "$ssmsFileName is not present in DL - skipping SSMS installation." "Info"
            }
            if (Get-Command Ensure-SPAdminDesktopShortcuts -ErrorAction SilentlyContinue) {
                if (Ensure-SPAdminDesktopShortcuts -Include @("SSMS")) {
                    Write-InstallLog "Created Desktop shortcut for SQL Server Management Studio (with icon)." "Success"
                }
            }
        }
    }
    return $true
}

function Invoke-InstallSqlServer {
    Write-InstallLog "Installing local SQL Server database engine and updates..." "Info"
    $null = Invoke-SqlStep -StepKey "sql-install"
    $null = Invoke-SqlStep -StepKey "sql-cu-update"
    $null = Invoke-SqlStep -StepKey "sql-optimize"
    return $true
}

function Invoke-ConfigureSqlAlias {
    Write-InstallLog "Configuring SQL Client alias..." "Info"
    $config = @(Get-Content $InstallModeFile -ErrorAction SilentlyContinue)
    $stAlias = if (Get-Command Get-SPInstallerSettings -ErrorAction SilentlyContinue) {
        try { Get-SPInstallerSettings -StateDir $StateDir } catch { $null }
    } else { $null }
    $rawAliasMode = if ($config.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($config[0])) { $config[0].Trim() } else { "" }
    $currentInstallMode = if (Get-Command Resolve-SPEffectiveInstallMode -ErrorAction SilentlyContinue) {
        Resolve-SPEffectiveInstallMode -ModeInput $rawAliasMode -QuietLog
    } elseif (-not [string]::IsNullOrWhiteSpace($rawAliasMode)) {
        $rawAliasMode
    } elseif ($stAlias -and -not [string]::IsNullOrWhiteSpace([string]$stAlias.InstallMode)) {
        ([string]$stAlias.InstallMode).Trim()
    } else { "3" }
    $currentFarmName = if ($config.Count -gt 1 -and -not [string]::IsNullOrWhiteSpace($config[1])) {
        $config[1].Trim()
    } elseif ($stAlias -and -not [string]::IsNullOrWhiteSpace([string]$stAlias.SqlServer)) {
        ([string]$stAlias.SqlServer).Trim()
    } else { "NONE" }

    if ($currentInstallMode -in @("1", "3")) {
        $AliasName = "sql-server"
        $knownAliases = @("sql-server", "sql-complete", "sql-single-server-farm")
        $cleanedFarmName = if ($currentFarmName -match '^(.*?)\s*\((.*?)\)$') { $matches[2].Trim() } else { $currentFarmName }
        $AliasTarget = if ($currentInstallMode -eq "1") {
            if (-not [string]::IsNullOrWhiteSpace($cleanedFarmName) -and ($cleanedFarmName -ine "NONE") -and ($cleanedFarmName -notin $knownAliases)) {
                $cleanedFarmName
            } else {
                $foundReg = ""
                foreach ($anCand in $knownAliases) {
                    $rvCand = Get-SqlAliasRegistry -AliasName $anCand
                    if (-not [string]::IsNullOrWhiteSpace($rvCand) -and ($rvCand -notin $knownAliases)) {
                        $foundReg = $rvCand
                        break
                    }
                }
                if ($foundReg) { $foundReg } else { "" }
            }
        } else {
            "localhost\SHAREPOINT"
        }

        if ($currentInstallMode -eq "1" -and [string]::IsNullOrWhiteSpace($AliasTarget)) {
            Write-InstallLog "Mode 1 (Complete): remote SQL Server target has not been pre-configured yet. Configure the 'sql-server' alias and test SQL communication inside the SharePoint Configuration Wizard." "Info"
            return $true
        }

        Write-InstallLog "Creating SQL alias: '$AliasName' -> '$AliasTarget' (TCP/IP DBMSSOCN)..." "Info"
        Set-SqlAliasRegistry -AliasName $AliasName -TargetServer $AliasTarget
        Write-InstallLog "Alias '$AliasName' has been configured in the 32/64-bit registry." "Success"

        if ($currentInstallMode -eq "1" -and $AliasTarget -ne "localhost\SHAREPOINT") {
            $null = Resolve-SqlTargetConnection -AliasName $AliasName -TargetServer $AliasTarget -InstallMode $currentInstallMode -InstallModeFilePath $InstallModeFile
        }
    } else {
        Write-InstallLog "Stand-alone mode: skipping SQL alias creation." "Info"
    }
    return $true
}

function Invoke-UpgradeSqlServer {
    $configData = @(Get-Content $InstallModeFile -ErrorAction SilentlyContinue)
    $rawUpgMode = if ($configData.Count -gt 0 -and -not [string]::IsNullOrWhiteSpace($configData[0])) { $configData[0].Trim() } else { "" }
    $currentMode = if (Get-Command Resolve-SPEffectiveInstallMode -ErrorAction SilentlyContinue) {
        Resolve-SPEffectiveInstallMode -ModeInput $rawUpgMode -QuietLog
    } elseif (-not [string]::IsNullOrWhiteSpace($rawUpgMode)) {
        $rawUpgMode
    } else { "2" }

    $sqlInstVal = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL" -ErrorAction SilentlyContinue).SHAREPOINT
    if ($currentMode -eq "2" -and $sqlInstVal -notmatch '^MSSQL1[3-7]\.') {
        $null = Invoke-SqlStep -StepKey "sql-upgrade"
        $null = Invoke-SqlStep -StepKey "sql-cu-update"
        $null = Invoke-SqlStep -StepKey "sql-rebuild-collation"
        $null = Invoke-SqlStep -StepKey "sql-optimize"
    }
    $null = Invoke-SqlStep -StepKey "ssms-install"
    return $true
}
