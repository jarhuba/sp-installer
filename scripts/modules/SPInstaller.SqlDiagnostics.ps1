<#
.SYNOPSIS
    SQL Server connectivity, alias verification, engine diagnostics, and automated remediation module.

.DESCRIPTION
    Provides diagnostic probes and automated remediation routines for SharePoint (2010 / 2013 / 2016 / 2019 / SE)
    SQL Server backends. Verifies TCP connectivity, cliconfg.exe 32-bit/64-bit SQL aliases,
    SQL Server version, Compatibility Level on the model database, Legacy Cardinality Estimation,
    Parameter Sensitive Plan Optimization (PSPO), MAXDOP, Cost Threshold for Parallelism,
    memory limits, TempDB file layout, and Setup/Farm account server roles.

.NOTES
    Module:   SPInstaller.SqlDiagnostics.ps1
    Requires: PowerShell 2.0+ (CLI) / 5.1+ (.NET Framework 4.8 for WPF GUI)
#>

$_spSqlDiagDir = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }
if (-not (Get-Command Initialize-SPWin32LogonHelper -ErrorAction SilentlyContinue)) {
    $_spShellMod = Join-Path $_spSqlDiagDir "SPInstaller.Shell.ps1"
    if (Test-Path -LiteralPath $_spShellMod) {
        . $_spShellMod
    }
}
if (Get-Command Initialize-SPWin32LogonHelper -ErrorAction SilentlyContinue) {
    try { Initialize-SPWin32LogonHelper } catch { $null = $_ }
}

function Resolve-SPSqlInstanceTcpPort {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$HostName,
        [string]$InstanceName = "",
        [bool]$IsLocal = $false,
        [string]$AliasValue = "",
        [int]$ExplicitPort = 0
    )
    if ($ExplicitPort -gt 0 -and $ExplicitPort -le 65535) { return $ExplicitPort }
    if (-not [string]::IsNullOrWhiteSpace($AliasValue) -and $AliasValue -match ',(\d{1,5})\s*$') {
        $p = [int]$matches[1]
        if ($p -gt 0 -and $p -le 65535) { return $p }
    }
    if ([string]::IsNullOrWhiteSpace($InstanceName) -or $InstanceName -ieq "MSSQLSERVER") {
        return 1433
    }
    # 1. Local registry check for named instance TCP port / dynamic port
    if ($IsLocal) {
        try {
            $instMap = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\Instance Names\SQL"
            $instId = $null
            if (Test-Path -LiteralPath $instMap) {
                $prop = Get-ItemProperty -LiteralPath $instMap -Name $InstanceName -ErrorAction SilentlyContinue
                if ($prop -and $prop.PSObject.Properties[$InstanceName]) { $instId = [string]$prop.$InstanceName }
            }
            if ($instId) {
                $ipAllPath = "HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server\$instId\MSSQLServer\SuperSocketNetLib\Tcp\IPAll"
                if (Test-Path -LiteralPath $ipAllPath) {
                    $ipAll = Get-ItemProperty -LiteralPath $ipAllPath -ErrorAction SilentlyContinue
                    foreach ($propName in @("TcpPort", "TcpDynamicPorts")) {
                        if ($ipAll -and $ipAll.PSObject.Properties[$propName]) {
                            $rawPort = ([string]$ipAll.$propName).Trim()
                            if ($rawPort -match '(\d{1,5})') {
                                $p = [int]$matches[1]
                                if ($p -gt 0 -and $p -le 65535) { return $p }
                            }
                        }
                    }
                }
            }
        } catch { $null = $_ }
    }
    # 2. SQL Server Browser UDP 1434 CLNT_UCAST_INST query (0x04 + ASCII instance + 0x00)
    $udp = $null
    try {
        $udp = New-Object System.Net.Sockets.UdpClient
        $udp.Client.ReceiveTimeout = 1200
        $udp.Client.SendTimeout = 1200
        $nameBytes = [System.Text.Encoding]::ASCII.GetBytes($InstanceName)
        $req = New-Object byte[] ($nameBytes.Length + 2)
        $req[0] = 0x04
        [Array]::Copy($nameBytes, 0, $req, 1, $nameBytes.Length)
        $req[$req.Length - 1] = 0x00
        $null = $udp.Send($req, $req.Length, $HostName, 1434)
        $remoteEp = New-Object System.Net.IPEndPoint([System.Net.IPAddress]::Any, 0)
        $resp = $udp.Receive([ref]$remoteEp)
        if ($resp -and $resp.Length -gt 3) {
            $respStr = [System.Text.Encoding]::ASCII.GetString($resp, 3, $resp.Length - 3)
            if ($respStr -match '(?i)(?:^|;)tcp;(\d{1,5})(?:;|$)') {
                $p = [int]$matches[1]
                if ($p -gt 0 -and $p -le 65535) { return $p }
            }
        }
    } catch { $null = $_ } finally {
        if ($udp) { try { $udp.Close() } catch { $null = $_ } }
    }
    return 1433
}

function Get-SPSqlMajorVersionName {
    [CmdletBinding()]
    param([string]$ProductVersion)
    if ([string]::IsNullOrWhiteSpace($ProductVersion)) { return "SQL Server" }
    if ($ProductVersion -match '^10\.50\.') { return "SQL Server 2008 R2" }
    if ($ProductVersion -match '^10\.0\.')  { return "SQL Server 2008" }
    if ($ProductVersion -match '^11\.')     { return "SQL Server 2012" }
    if ($ProductVersion -match '^12\.')     { return "SQL Server 2014" }
    if ($ProductVersion -match '^13\.')     { return "SQL Server 2016" }
    if ($ProductVersion -match '^14\.')     { return "SQL Server 2017" }
    if ($ProductVersion -match '^15\.')     { return "SQL Server 2019" }
    if ($ProductVersion -match '^16\.')     { return "SQL Server 2022" }
    if ($ProductVersion -match '^17\.')     { return "SQL Server 2025" }
    return "SQL Server ($ProductVersion)"
}

function Get-SPSqlCompatibilityName {
    [CmdletBinding()]
    param([int]$Level)
    switch ($Level) {
        100 { return "100 (SQL Server 2008 R2)" }
        110 { return "110 (SQL Server 2012)" }
        120 { return "120 (SQL Server 2014)" }
        130 { return "130 (SQL Server 2016)" }
        140 { return "140 (SQL Server 2017)" }
        150 { return "150 (SQL Server 2019)" }
        160 { return "160 (SQL Server 2022)" }
        170 { return "170 (SQL Server 2025)" }
        0   { return "-" }
        default { return "$Level" }
    }
}

function New-SPSqlSafeConnectionString {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '')]
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [Alias("DataSource", "Server")]
        [string]$ServerInstance,
        [Alias("SqlUsername", "User", "UserId")]
        [string]$LoginUser = "",
        [Alias("SqlPasswordPlain", "Password")]
        [string]$LoginPassword = "",
        [Alias("ConnectTimeout", "Timeout")]
        [int]$TimeoutSeconds = 5,
        [Alias("Database", "Catalog")]
        [string]$InitialCatalog = "",
        [string]$AuthMode = "",
        [bool]$DisablePooling = $false
    )
    $builder = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    $builder["Data Source"] = $ServerInstance
    $builder["Connect Timeout"] = [Math]::Max(1, $TimeoutSeconds)
    $builder["TrustServerCertificate"] = $true
    if ($DisablePooling) {
        $builder["Pooling"] = $false
    }
    if (-not [string]::IsNullOrWhiteSpace($InitialCatalog)) {
        $builder["Initial Catalog"] = $InitialCatalog
    }
    $useSqlAuth = ($AuthMode -ine "Windows") -and (-not [string]::IsNullOrWhiteSpace($LoginUser)) -and (-not [string]::IsNullOrWhiteSpace($LoginPassword)) -and ($LoginUser -notmatch '\\|@')
    if ($useSqlAuth) {
        $builder["Integrated Security"] = $false
        $builder["User ID"] = $LoginUser
        $builder["Password"] = $LoginPassword
    } else {
        $builder["Integrated Security"] = $true
    }
    return $builder.ConnectionString
}

function Invoke-SqlWithCredentials {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ServerInstance,
        [string]$LoginUser = "",
        [string]$LoginPassword = "",
        [Parameter(Mandatory = $true)]
        [string]$Query,
        [int]$TimeoutSeconds = 5
    )
    $useWinImp = (-not [string]::IsNullOrWhiteSpace($LoginUser)) -and (-not [string]::IsNullOrWhiteSpace($LoginPassword)) -and ($LoginUser -match '\\|@')

    $logonAttempts = if ($useWinImp) {
        @(
            @{ Type = 2; Provider = 0 },
            @{ Type = 9; Provider = 3 }
        )
    } else {
        @(
            @{ Type = 0; Provider = 0 }
        )
    }

    $lastEx = $null
    foreach ($la in $logonAttempts) {
        $impersonation = $null
        $identity = $null
        $token = [IntPtr]::Zero
        try {
            if ($la.Type -gt 0) {
                $uDom = $null
                $uAcc = $LoginUser
                if ($LoginUser -match '^(.*?)\\(.*)$') {
                    $uDom = $matches[1]; $uAcc = $matches[2]
                    if ($uDom -eq ".") { $uDom = $env:COMPUTERNAME }
                } elseif ($LoginUser -match '@') {
                    # Win32 LogonUser requires full UPN in lpszUsername and NULL in lpszDomain
                    $uAcc = $LoginUser
                    $uDom = $null
                }
                $loggedOn = [SPWin32LogonHelper]::LogonUser($uAcc, $uDom, $LoginPassword, $la.Type, $la.Provider, [ref]$token)
                if (-not $loggedOn -or $token -eq [IntPtr]::Zero) {
                    throw "Windows LogonUser (type $($la.Type)) failed for account '$LoginUser'."
                }
                $identity = New-Object System.Security.Principal.WindowsIdentity($token)
                $impersonation = $identity.Impersonate()
            }

            # Disable ADO.NET pooling whenever executing under an impersonated token (especially LOGON32_LOGON_NEW_CREDENTIALS)
            $connStr = New-SPSqlSafeConnectionString `
                -ServerInstance $ServerInstance `
                -LoginUser $(if ($useWinImp) { "" } else { $LoginUser }) `
                -LoginPassword $(if ($useWinImp) { "" } else { $LoginPassword }) `
                -TimeoutSeconds $TimeoutSeconds `
                -DisablePooling ($la.Type -gt 0)

            $conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
            $cmd = $null
            $da = $null
            $conn.Open()
            try {
                $cmd = $conn.CreateCommand()
                $cmd.CommandTimeout = 15
                $cmd.CommandText = $Query
                $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
                $dt = New-Object System.Data.DataTable
                $null = $da.Fill($dt)
                return ,$dt
            } finally {
                if ($da) { $da.Dispose() }
                if ($cmd) { $cmd.Dispose() }
                $conn.Close()
                $conn.Dispose()
            }
        } catch {
            $lastEx = $_
        } finally {
            if ($impersonation) { $impersonation.Undo(); $impersonation.Dispose() }
            if ($identity) { $identity.Dispose() }
            if ($token -ne [IntPtr]::Zero) { [SPWin32LogonHelper]::CloseHandle($token) | Out-Null }
        }
    }
    if ($lastEx) { throw $lastEx }
}

function Invoke-SPSqlServerRemediation {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ServerInstance,
        [string]$EditionCode = "SPF2013",
        [string]$AdminUser = "",
        [string]$AdminPassword = "",
        [string]$SetupAccountToGrant = "",
        [string]$FarmAccountToCreate = "",
        [bool]$GrantSetupRoles = $true,
        [bool]$CreateFarmLogin = $false,
        [bool]$OptimizeSqlParams = $true
    )

    $edNorm = if ([string]::IsNullOrWhiteSpace($EditionCode)) { "SPF2013" } else { $EditionCode.Trim().ToUpper() }
    $reqCompat = switch ($edNorm) {
        { $_ -in @("SPF2010", "SPS2010") } { 100 }
        { $_ -in @("SPF2013", "SPS2013") } { 120 }
        "SPS2016"                          { 130 }
        "SPS2019"                          { 150 }
        "SPSSE"                            { 150 }
        default                            { 120 }
    }
    $reqLegacyCe = ($edNorm -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013"))
    $reqPspoOff  = ($edNorm -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013", "SPS2016"))

    $setupRaw = if (-not [string]::IsNullOrWhiteSpace($SetupAccountToGrant)) { $SetupAccountToGrant.Trim() } else { "" }
    $safeSetupId  = if ($setupRaw) { $setupRaw.Replace("]", "]]") } else { "" }
    $safeSetupLit = if ($setupRaw) { $setupRaw.Replace("'", "''") } else { "" }

    $farmRaw = if (-not [string]::IsNullOrWhiteSpace($FarmAccountToCreate) -and $FarmAccountToCreate -notmatch '(?i)Network\s*Service') {
        $FarmAccountToCreate.Trim()
    } else {
        ""
    }
    $safeFarmId  = if ($farmRaw) { $farmRaw.Replace("]", "]]") } else { "" }
    $safeFarmLit = if ($farmRaw) { $farmRaw.Replace("'", "''") } else { "" }

    $tsql = @"
IF ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) = 0 AND ISNULL(IS_SRVROLEMEMBER('securityadmin'), 0) = 0
BEGIN
    DECLARE @curLogin NVARCHAR(256) = SYSTEM_USER;
    RAISERROR(N'Account (%s) does not have sysadmin or securityadmin role on SQL Server.', 16, 1, @curLogin);
    RETURN;
END
DECLARE @srvMajor INT = CAST(PARSENAME(CAST(SERVERPROPERTY('ProductVersion') AS NVARCHAR(128)), 4) AS INT);
"@

    if ($GrantSetupRoles -and $safeSetupId) {
        $safeSetupIdInDyn = $safeSetupId.Replace("'", "''")
        $tsql += @"

IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE UPPER(name) = UPPER(N'$safeSetupLit'))
BEGIN
    CREATE LOGIN [$safeSetupId] FROM WINDOWS WITH DEFAULT_DATABASE = [master];
END
ALTER LOGIN [$safeSetupId] ENABLE;

IF ISNULL(IS_SRVROLEMEMBER('dbcreator', N'$safeSetupLit'), 0) = 0
BEGIN
    IF @srvMajor >= 11
        EXEC(N'ALTER SERVER ROLE [dbcreator] ADD MEMBER [$safeSetupIdInDyn];');
    ELSE
        EXEC sp_addsrvrolemember @loginame = N'$safeSetupLit', @rolename = N'dbcreator';
END

IF ISNULL(IS_SRVROLEMEMBER('securityadmin', N'$safeSetupLit'), 0) = 0
BEGIN
    IF @srvMajor >= 11
        EXEC(N'ALTER SERVER ROLE [securityadmin] ADD MEMBER [$safeSetupIdInDyn];');
    ELSE
        EXEC sp_addsrvrolemember @loginame = N'$safeSetupLit', @rolename = N'securityadmin';
END
"@
    }

    if ($CreateFarmLogin -and $safeFarmId) {
        $tsql += @"

IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE UPPER(name) = UPPER(N'$safeFarmLit'))
BEGIN
    BEGIN TRY
        CREATE LOGIN [$safeFarmId] FROM WINDOWS WITH DEFAULT_DATABASE = [master];
        ALTER LOGIN [$safeFarmId] ENABLE;
    END TRY
    BEGIN CATCH
    END CATCH
END
"@
    }

    if ($OptimizeSqlParams) {
        $legacyCeVal = if ($reqLegacyCe) { "ON" } else { "OFF" }
        $pspoSqlBlock = if ($reqPspoOff) {
@"

    IF @srvMajor >= 16
    BEGIN
        BEGIN TRY
            IF HAS_DBACCESS(N'model') = 1
            BEGIN
                DECLARE @sqlPspoModel NVARCHAR(512) = N'USE [model]; IF EXISTS (SELECT 1 FROM sys.database_scoped_configurations WHERE name = ''PARAMETER_SENSITIVE_PLAN_OPTIMIZATION'') ALTER DATABASE SCOPED CONFIGURATION SET PARAMETER_SENSITIVE_PLAN_OPTIMIZATION = OFF;';
                EXEC sp_executesql @sqlPspoModel;
            END
        END TRY
        BEGIN CATCH
        END CATCH
    END
"@
        } else { "" }
        $tsql += @"

IF ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) = 1
BEGIN
    EXEC sp_configure 'show advanced options', 1;
    RECONFIGURE WITH OVERRIDE;
    EXEC sp_configure 'max degree of parallelism', 1;
    RECONFIGURE WITH OVERRIDE;
    IF ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1538), 5) < 25
    BEGIN
        EXEC sp_configure 'cost threshold for parallelism', 25;
        RECONFIGURE WITH OVERRIDE;
    END
    EXEC sp_configure 'clr enabled', 1;
    RECONFIGURE WITH OVERRIDE;
    EXEC sp_configure 'show advanced options', 0;
    RECONFIGURE WITH OVERRIDE;

    DECLARE @targetCompat INT = $reqCompat;
    IF @srvMajor = 10 AND @targetCompat > 100 SET @targetCompat = 100;
    IF @srvMajor = 11 AND @targetCompat > 110 SET @targetCompat = 110;
    IF @srvMajor = 12 AND @targetCompat > 120 SET @targetCompat = 120;
    IF @srvMajor = 13 AND @targetCompat > 130 SET @targetCompat = 130;
    IF @srvMajor = 14 AND @targetCompat > 140 SET @targetCompat = 140;
    IF @srvMajor = 15 AND @targetCompat > 150 SET @targetCompat = 150;
    IF @srvMajor = 16 AND @targetCompat > 160 SET @targetCompat = 160;
    IF @srvMajor = 17 AND @targetCompat > 170 SET @targetCompat = 170;

    IF (SELECT compatibility_level FROM sys.databases WHERE database_id = 3) <> @targetCompat
    BEGIN
        DECLARE @sqlModel NVARCHAR(256) = N'ALTER DATABASE [model] SET COMPATIBILITY_LEVEL = ' + CAST(@targetCompat AS NVARCHAR(10)) + N';';
        EXEC sp_executesql @sqlModel;
    END

    -- Keep [msdb] at its native SQL Server compatibility level; SharePoint databases inherit from [model] only.

    IF @srvMajor >= 13
    BEGIN
        BEGIN TRY
            IF HAS_DBACCESS(N'model') = 1
            BEGIN
                DECLARE @sqlCeModel NVARCHAR(256) = N'USE [model]; ALTER DATABASE SCOPED CONFIGURATION SET LEGACY_CARDINALITY_ESTIMATION = $legacyCeVal;';
                EXEC sp_executesql @sqlCeModel;
            END
        END TRY
        BEGIN CATCH
        END CATCH
    END$pspoSqlBlock
END
"@
    }

    $tsql += @"

SELECT SYSTEM_USER AS ExecutedBy;
"@

    return (Invoke-SqlWithCredentials -ServerInstance $ServerInstance -LoginUser $AdminUser -LoginPassword $AdminPassword -Query $tsql -TimeoutSeconds 8)
}

function Invoke-SPDatabaseDiagnosticProbe {
    [CmdletBinding()]
    param(
        [string]$TargetServer = "localhost\SHAREPOINT",
        [string]$AliasName = "",
        [string]$ModeNumber = "1",
        [string]$EditionCode = "SPF2013",
        [string]$SetupAccount = "",
        [string]$FarmAccount = "",
        [string]$FarmPassword = "",
        [string]$AdminUser = "",
        [string]$AdminPassword = "",
        [string]$Language = "en-US",
        [scriptblock]$OnStepProgress = $null
    )

    if (-not (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue)) {
        $catMod = Join-Path $(if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }) "SPInstaller.Catalog.ps1"
        if (Test-Path -LiteralPath $catMod) { . $catMod }
    }

    $t   = Get-SPLanguageStrings -Culture $Language
    $tEn = Get-SPLanguageStrings -Culture "en-US"
    $tPl = if ($Language -like "pl*") { $t } else { Get-SPLanguageStrings -Culture "pl-PL" }
    $isPl = ($Language -like "pl*")
    $edNorm = if ([string]::IsNullOrWhiteSpace($EditionCode)) { "SPF2013" } else { $EditionCode.Trim().ToUpper() }
    $sqlTargetProf = if (Get-Command Get-SPPipelineExceptionMatrix -ErrorAction SilentlyContinue) {
        (Get-SPPipelineExceptionMatrix -EditionCode $edNorm -OsCode "WS2016" -ModeInput $ModeNumber).SqlProfile
    } else {
        $null
    }
    $reqModelCompat  = if ($sqlTargetProf) { [int]$sqlTargetProf.RequiredModelCompatLevel } else { 120 }
    $allowedCompat   = if ($sqlTargetProf -and $sqlTargetProf.AllowedModelCompatLevels) { @($sqlTargetProf.AllowedModelCompatLevels) } else { @(110, 120) }
    $reqLegacyCe     = if ($sqlTargetProf) { [bool]$sqlTargetProf.RequiresLegacyCE } else { $true }
    $reqPspoOff      = ($edNorm -in @("SPF2010", "SPS2010", "SPF2013", "SPS2013", "SPS2016"))
    $minSupportedSql = if ($sqlTargetProf) { [int]$sqlTargetProf.MinSupportedSqlMajor } else { 10 }
    $isServerSp      = ($edNorm -in @("SPS2010", "SPS2013", "SPS2016", "SPS2019", "SPSSE"))

    if ([string]::IsNullOrWhiteSpace($SetupAccount)) {
        $SetupAccount = try { [Security.Principal.WindowsIdentity]::GetCurrent().Name } catch { "$env:USERDOMAIN\$env:USERNAME" }
    }

    $res = [ordered]@{
        Timestamp                   = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        Language                    = $Language
        ModeNumber                  = $ModeNumber
        EditionCode                 = $edNorm
        ModeName                    = $(switch ($ModeNumber) { "1" { $t.SqlDiagPillMode1 } "2" { $t.SqlDiagPillMode2 } "3" { $t.SqlDiagPillMode3 } default { "[M$ModeNumber]" } })
        ModeNamePl                  = $(switch ($ModeNumber) { "1" { $tPl.SqlDiagPillMode1 } "2" { $tPl.SqlDiagPillMode2 } "3" { $tPl.SqlDiagPillMode3 } default { "[M$ModeNumber]" } })
        ModeNameEn                  = $(switch ($ModeNumber) { "1" { $tEn.SqlDiagPillMode1 } "2" { $tEn.SqlDiagPillMode2 } "3" { $tEn.SqlDiagPillMode3 } default { "[M$ModeNumber]" } })
        LocalHostName               = $env:COMPUTERNAME
        LocalDomain                 = $(try {
            if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) { (Get-CimInstance Win32_ComputerSystem -ErrorAction Stop).Domain }
            else { (Get-WmiObject Win32_ComputerSystem -ErrorAction Stop).Domain }
        } catch { $env:USERDOMAIN })
        LocalIPs                    = @()
        TargetServer                = $TargetServer
        TargetHost                  = ""
        TargetInstance              = ""
        TargetPort                  = 1433
        TargetIPs                   = @()
        IsSameServer                = $false
        AliasName                   = $AliasName
        Alias64Value                = ""
        Alias32Value                = ""
        AliasConfiguredOk           = $false
        TcpReachable                = $false
        LocalSqlServices            = @()
        LocalSqlInstalled           = $false
        LocalSqlRunning             = $false
        SqlConnected                = $false
        SqlConnectedVia             = ""
        SqlConnectedLogin           = ""
        SqlServerActualName         = ""
        SqlProductVersion           = ""
        SqlMajorNumber              = 0
        SqlProductName              = ""
        SqlProductLevel             = ""
        SqlEdition                  = ""
        SqlEngineEdition            = 0
        SqlVersionSupportedOk       = $true
        SqlEditionTierOk            = $true
        SqlCollation                = ""
        SqlCollationOk              = $true
        IsFullTextInstalled         = 0
        FullTextOk                  = $true
        ModelCompatLevel            = 0
        ModelCompatName             = "-"
        RequiredModelCompatLevel    = $reqModelCompat
        ModelCompatOk               = $false
        MsdbCompatLevel             = 0
        ModelLegacyCe               = -1
        LegacyCeRequired            = $reqLegacyCe
        LegacyCeOk                  = $true
        ModelPspo                   = -1
        PspoRequiredOff             = $reqPspoOff
        PspoOk                      = $true
        MaxDop                      = -1
        MaxDopOk                    = $false
        CostThresholdParallelism    = -1
        CostThresholdOk             = $true
        ClrEnabled                  = -1
        ClrEnabledOk                = $true
        MaxServerMemoryMB           = -1
        MinServerMemoryMB           = -1
        TempDbFileCount             = 0
        TempDbGrowthDesc            = "-"
        SetupAccount                = $SetupAccount
        SetupHasSqlLogin            = $false
        SetupLoginDisabled          = $false
        SetupIsSysAdmin             = $false
        SetupIsDbCreator            = $false
        SetupIsSecurityAdmin        = $false
        SetupRightsOk               = $false
        FarmAccount                 = $FarmAccount
        FarmHasSqlLogin             = $false
        FarmRoles                   = @()
        SqlError                    = ""
        NeedsAccountProvision       = $false
        NeedsSqlConfigOptimization  = $false
        EngineRows                  = @()
        AccountRows                 = @()
        OverallStatus               = "FAIL"
        SummaryText                 = ""
        SummaryTextPl               = ""
        SummaryTextEn               = ""
    }

    # --- STEP 1: Network, IP & SQL Alias ---
    if ($OnStepProgress) {
        & $OnStepProgress 1 $t.SqlDiagProgressStep1
    }

    try {
        $localAddrs = [System.Net.Dns]::GetHostAddresses($env:COMPUTERNAME) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork -and $_.IPAddressToString -ne "127.0.0.1" } | ForEach-Object { $_.IPAddressToString }
        $res.LocalIPs = @($localAddrs | Select-Object -Unique)
    } catch {
        $res.LocalIPs = @("127.0.0.1")
    }

    $cleanTarget = ($TargetServer -replace '^(?i)tcp:\s*', '').Trim()
    $explicitPort = 0
    if ($cleanTarget -match '^(.*?),(\d+)$') {
        $cleanTarget = $matches[1].Trim()
        $explicitPort = [int]$matches[2]
    }
    $parts = $cleanTarget -split '\\', 2
    $hostPart = $parts[0].Trim()
    $namedInstanceRaw = if ($parts.Count -gt 1 -and -not [string]::IsNullOrWhiteSpace($parts[1])) { $parts[1].Trim() } else { "" }
    $res.TargetInstance = if ($namedInstanceRaw) { $namedInstanceRaw } else { [string]$t.SqlDiagDefaultInst }
    $res.TargetHost = $hostPart

    $isLocal = ($hostPart -in @("localhost", "127.0.0.1", ".", "(local)", $env:COMPUTERNAME)) -or ($hostPart -ieq "$($env:COMPUTERNAME).$($res.LocalDomain)")
    if (-not $isLocal) {
        try {
            $remAddrs = [System.Net.Dns]::GetHostAddresses($hostPart) | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork } | ForEach-Object { $_.IPAddressToString }
            $res.TargetIPs = @($remAddrs | Select-Object -Unique)
            foreach ($rip in $res.TargetIPs) {
                if ($rip -eq "127.0.0.1" -or $rip -in $res.LocalIPs) { $isLocal = $true }
            }
        } catch {
            $res.TargetIPs = @()
        }
    } else {
        $res.TargetIPs = if ($res.LocalIPs.Count -gt 0) { $res.LocalIPs } else { @("127.0.0.1") }
    }
    $res.IsSameServer = $isLocal

    if (-not [string]::IsNullOrWhiteSpace($AliasName)) {
        $reg64 = "HKLM:\SOFTWARE\Microsoft\MSSQLServer\Client\ConnectTo"
        $reg32 = "HKLM:\SOFTWARE\Wow6432Node\Microsoft\MSSQLServer\Client\ConnectTo"
        try { $res.Alias64Value = [string](Get-ItemProperty -Path $reg64 -Name $AliasName -ErrorAction SilentlyContinue).$AliasName } catch { $null = $_ }
        try { $res.Alias32Value = [string](Get-ItemProperty -Path $reg32 -Name $AliasName -ErrorAction SilentlyContinue).$AliasName } catch { $null = $_ }
        $res.AliasConfiguredOk = (-not [string]::IsNullOrWhiteSpace($res.Alias64Value)) -and (-not [string]::IsNullOrWhiteSpace($res.Alias32Value))
    } else {
        $res.AliasConfiguredOk = $true
    }

    $res.TargetPort = Resolve-SPSqlInstanceTcpPort `
        -HostName $hostPart `
        -InstanceName $namedInstanceRaw `
        -IsLocal $isLocal `
        -AliasValue ([string]$res.Alias64Value) `
        -ExplicitPort $explicitPort

    $tcp = $null
    try {
        $tcp = New-Object System.Net.Sockets.TcpClient
        $iar = $tcp.BeginConnect($hostPart, $res.TargetPort, $null, $null)
        if ($iar.AsyncWaitHandle.WaitOne(2000, $false)) {
            $tcp.EndConnect($iar)
            $res.TcpReachable = $true
        }
    } catch {
        $res.TcpReachable = $false
    } finally {
        if ($tcp) { try { $tcp.Close() } catch { $null = $_ } }
    }

    if ($res.IsSameServer) {
        $svcs = @(Get-Service -Name "MSSQL`$SHAREPOINT", "MSSQLSERVER", "MSSQL`$*", "SQLBrowser" -ErrorAction SilentlyContinue | Select-Object -Unique Name, Status)
        $res.LocalSqlServices = $svcs
        $engineSvcs = @($svcs | Where-Object { $_.Name -eq "MSSQLSERVER" -or $_.Name -like "MSSQL`$*" })
        $res.LocalSqlInstalled = ($engineSvcs.Count -gt 0)
        $res.LocalSqlRunning = (($engineSvcs | Where-Object { $_.Status -eq 'Running' }).Count -gt 0)
    }

    # --- STEP 2 & 3: SQL Engine Parameters & Accounts ---
    if ($OnStepProgress) {
        & $OnStepProgress 2 $t.SqlDiagProgressStep2
    }

    $safeSetupSql = $res.SetupAccount.Replace("'", "''")
    $safeFarmSql = if (-not [string]::IsNullOrWhiteSpace($res.FarmAccount)) { $res.FarmAccount.Replace("'", "''") } else { "" }

    # Guard [model].sys.database_scoped_configurations with HAS_DBACCESS(N'model') + sp_executesql
    # so least-privilege dbcreator + securityadmin accounts never trigger Msg 916 on [model]!
    $tsqlProbe = @"
DECLARE @legacyCe INT = -1;
DECLARE @pspo INT = -1;
IF OBJECT_ID('sys.database_scoped_configurations') IS NOT NULL AND HAS_DBACCESS(N'model') = 1
BEGIN
    BEGIN TRY
        EXEC sp_executesql
            N'SELECT TOP 1 @ceOut = CAST(value AS INT) FROM [model].sys.database_scoped_configurations WHERE name = ''LEGACY_CARDINALITY_ESTIMATION''; SELECT TOP 1 @pspoOut = CAST(value AS INT) FROM [model].sys.database_scoped_configurations WHERE name = ''PARAMETER_SENSITIVE_PLAN_OPTIMIZATION'';',
            N'@ceOut INT OUTPUT, @pspoOut INT OUTPUT',
            @ceOut = @legacyCe OUTPUT,
            @pspoOut = @pspo OUTPUT;
    END TRY
    BEGIN CATCH
    END CATCH
END
SELECT
    SYSTEM_USER AS ConnectedLogin,
    @@SERVERNAME AS SqlServerName,
    CAST(SERVERPROPERTY('ProductVersion') AS NVARCHAR(128)) AS ProductVersion,
    CAST(SERVERPROPERTY('ProductLevel') AS NVARCHAR(64)) AS ProductLevel,
    CAST(SERVERPROPERTY('Edition') AS NVARCHAR(128)) AS Edition,
    ISNULL(CAST(SERVERPROPERTY('EngineEdition') AS INT), 0) AS EngineEdition,
    ISNULL(CAST(SERVERPROPERTY('IsFullTextInstalled') AS INT), 0) AS IsFullTextInstalled,
    CAST(SERVERPROPERTY('Collation') AS NVARCHAR(128)) AS ServerCollation,
    ISNULL((SELECT compatibility_level FROM sys.databases WHERE database_id = 3), 0) AS ModelCompatLevel,
    ISNULL((SELECT compatibility_level FROM sys.databases WHERE database_id = 4), 0) AS MsdbCompatLevel,
    @legacyCe AS ModelLegacyCe,
    @pspo AS ModelPspo,
    ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1539), -1) AS MaxDop,
    ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1538), -1) AS CostThreshold,
    ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1562), -1) AS ClrEnabled,
    ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1544), -1) AS MaxMemMB,
    ISNULL((SELECT CAST(value_in_use AS INT) FROM sys.configurations WHERE configuration_id = 1543), -1) AS MinMemMB,
    ISNULL((SELECT COUNT(1) FROM sys.master_files WHERE database_id = 2 AND type = 0), 0) AS TempDbFiles,
    IS_SRVROLEMEMBER('sysadmin') AS CurIsSysAdmin,
    IS_SRVROLEMEMBER('securityadmin') AS CurIsSecurityAdmin,
    IS_SRVROLEMEMBER('dbcreator') AS CurIsDbCreator,
    (SELECT COUNT(1) FROM sys.server_principals WHERE UPPER(name) = UPPER(N'$safeSetupSql')) AS SetupLoginCount,
    ISNULL((SELECT TOP 1 is_disabled FROM sys.server_principals WHERE UPPER(name) = UPPER(N'$safeSetupSql')), 0) AS SetupIsDisabled,
    ISNULL(IS_SRVROLEMEMBER('sysadmin', N'$safeSetupSql'), 0) AS SetupSysAdmin,
    ISNULL(IS_SRVROLEMEMBER('securityadmin', N'$safeSetupSql'), 0) AS SetupSecAdmin,
    ISNULL(IS_SRVROLEMEMBER('dbcreator', N'$safeSetupSql'), 0) AS SetupDbCreator,
    (SELECT COUNT(1) FROM sys.server_principals WHERE N'$safeFarmSql' <> N'' AND UPPER(name) = UPPER(N'$safeFarmSql')) AS FarmLoginCount,
    ISNULL(IS_SRVROLEMEMBER('sysadmin', N'$safeFarmSql'), 0) AS FarmSysAdmin,
    ISNULL(IS_SRVROLEMEMBER('securityadmin', N'$safeFarmSql'), 0) AS FarmSecAdmin,
    ISNULL(IS_SRVROLEMEMBER('dbcreator', N'$safeFarmSql'), 0) AS FarmDbCreator
"@

    $endpoints = if (-not [string]::IsNullOrWhiteSpace($AliasName)) {
        @($AliasName, $TargetServer) | Select-Object -Unique
    } else {
        @($TargetServer)
    }

    $authAttempts = @(
        @{ Name = "CurrentSession"; User = ""; Pass = "" }
    )
    if (-not [string]::IsNullOrWhiteSpace($AdminUser) -and -not [string]::IsNullOrWhiteSpace($AdminPassword)) {
        $authAttempts += @{ Name = "AdminAccount"; User = $AdminUser; Pass = $AdminPassword }
    }
    $isProbeDomainJoined = try {
        if (Get-Command Get-CimInstance -ErrorAction SilentlyContinue) { [bool](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).PartOfDomain }
        else { [bool](Get-WmiObject -Class Win32_ComputerSystem -ErrorAction Stop).PartOfDomain }
    } catch { $false }
    $isPlannedPreAdFarm = ($ModeNumber -eq "3" -and (-not $isProbeDomainJoined) -and -not [string]::IsNullOrWhiteSpace($FarmAccount) -and ($FarmAccount -match '^([^\\]+)\\') -and ($matches[1] -ne '.') -and ($matches[1] -ine $env:COMPUTERNAME))
    if (-not [string]::IsNullOrWhiteSpace($FarmAccount) -and -not [string]::IsNullOrWhiteSpace($FarmPassword) -and $FarmAccount -notmatch '(?i)Network\s*Service' -and (-not $isPlannedPreAdFarm)) {
        $authAttempts += @{ Name = "FarmAccount"; User = $FarmAccount; Pass = $FarmPassword }
    }

    $failedAuthKeys = @{}
    foreach ($ep in $endpoints) {
        if ($res.SqlConnected) { break }
        foreach ($att in $authAttempts) {
            if ($res.SqlConnected) { break }
            $attKey = "$($att.Name)|$($att.User)"
            if ($att.User -and $failedAuthKeys.ContainsKey($attKey)) { continue }
            try {
                $dt = Invoke-SqlWithCredentials -ServerInstance $ep -LoginUser $att.User -LoginPassword $att.Pass -Query $tsqlProbe -TimeoutSeconds 5
                if ($dt -and $dt.Rows.Count -gt 0) {
                    $row = $dt.Rows[0]
                    $res.SqlConnected = $true
                    $res.SqlConnectedVia = $ep
                    $res.SqlConnectedLogin = [string]$row["ConnectedLogin"]
                    $res.SqlServerActualName = [string]$row["SqlServerName"]
                    $res.SqlProductVersion = [string]$row["ProductVersion"]
                    $res.SqlProductLevel = [string]$row["ProductLevel"]
                    $res.SqlEdition = [string]$row["Edition"]
                    $res.SqlEngineEdition = [int]$row["EngineEdition"]
                    $res.IsFullTextInstalled = [int]$row["IsFullTextInstalled"]
                    $res.SqlCollation = [string]$row["ServerCollation"]
                    $res.SqlProductName = Get-SPSqlMajorVersionName -ProductVersion $res.SqlProductVersion
                    if ($res.SqlProductVersion -match '^(\d+)\.') {
                        $res.SqlMajorNumber = [int]$matches[1]
                    }

                    $res.SqlVersionSupportedOk = ($res.SqlMajorNumber -ge $minSupportedSql)
                    $isExpressDetected = ($res.SqlEngineEdition -eq 4 -or $res.SqlEdition -match '(?i)Express')
                    $res.SqlEditionTierOk = (-not ($isExpressDetected -and ($isServerSp -or $ModeNumber -eq "1")))
                    $res.FullTextOk = ($res.IsFullTextInstalled -eq 1)
                    $res.SqlCollationOk = ($res.SqlCollation -match '(?i)^Latin1_General(?:_100)?_CI_AS_KS_WS$')

                    $res.ModelCompatLevel = [int]$row["ModelCompatLevel"]
                    $res.ModelCompatName = Get-SPSqlCompatibilityName -Level $res.ModelCompatLevel
                    $res.MsdbCompatLevel = [int]$row["MsdbCompatLevel"]
                    $res.ModelLegacyCe = [int]$row["ModelLegacyCe"]
                    $res.ModelPspo = [int]$row["ModelPspo"]

                    $maxNativeCompat = switch ($res.SqlMajorNumber) {
                        10 { 100 }
                        11 { 110 }
                        12 { 120 }
                        13 { 130 }
                        14 { 140 }
                        15 { 150 }
                        16 { 160 }
                        17 { 170 }
                        default { 120 }
                    }
                    $effReqCompat = [Math]::Min($reqModelCompat, $maxNativeCompat)
                    $res.RequiredModelCompatLevel = $effReqCompat
                    $res.ModelCompatOk = ($res.ModelCompatLevel -in $allowedCompat) -or ($res.ModelCompatLevel -eq $effReqCompat)

                    if ($res.SqlMajorNumber -ge 13 -and $reqLegacyCe) {
                        # When ModelLegacyCe is -1 (model DB unreadable by non-sysadmin), treat as unverifiable rather than hard fail
                        $res.LegacyCeOk = ($res.ModelLegacyCe -eq 1 -or $res.ModelLegacyCe -eq -1)
                    } else {
                        $res.LegacyCeOk = $true
                    }

                    if ($res.SqlMajorNumber -ge 16 -and $reqPspoOff) {
                        $res.PspoOk = ($res.ModelPspo -le 0)
                    } else {
                        $res.PspoOk = $true
                    }

                    $res.MaxDop = [int]$row["MaxDop"]
                    $res.MaxDopOk = ($res.MaxDop -eq 1)
                    $res.CostThresholdParallelism = [int]$row["CostThreshold"]
                    $res.CostThresholdOk = ($res.CostThresholdParallelism -ge 25)
                    $res.ClrEnabled = [int]$row["ClrEnabled"]
                    $res.ClrEnabledOk = ($res.ClrEnabled -eq 1)
                    $res.MaxServerMemoryMB = [int]$row["MaxMemMB"]
                    $res.MinServerMemoryMB = [int]$row["MinMemMB"]
                    $res.TempDbFileCount = [int]$row["TempDbFiles"]

                    $setupMatchedConnected = ($res.SqlConnectedLogin -ieq $res.SetupAccount)
                    $res.SetupHasSqlLogin = ([int]$row["SetupLoginCount"] -gt 0) -or $setupMatchedConnected
                    $res.SetupLoginDisabled = ([bool]$row["SetupIsDisabled"])
                    $res.SetupIsSysAdmin = ([int]$row["SetupSysAdmin"] -eq 1) -or ($setupMatchedConnected -and ([int]$row["CurIsSysAdmin"] -eq 1))
                    $res.SetupIsSecurityAdmin = ([int]$row["SetupSecAdmin"] -eq 1) -or ($setupMatchedConnected -and ([int]$row["CurIsSecurityAdmin"] -eq 1)) -or $res.SetupIsSysAdmin
                    $res.SetupIsDbCreator = ([int]$row["SetupDbCreator"] -eq 1) -or ($setupMatchedConnected -and ([int]$row["CurIsDbCreator"] -eq 1)) -or $res.SetupIsSysAdmin
                    $res.SetupRightsOk = ($res.SetupIsSysAdmin -or ($res.SetupIsSecurityAdmin -and $res.SetupIsDbCreator)) -and (-not $res.SetupLoginDisabled)

                    $res.FarmHasSqlLogin = ([int]$row["FarmLoginCount"] -gt 0)
                    $fRoles = @()
                    if ([int]$row["FarmSysAdmin"] -eq 1) { $fRoles += "sysadmin" }
                    if ([int]$row["FarmDbCreator"] -eq 1) { $fRoles += "dbcreator" }
                    if ([int]$row["FarmSecAdmin"] -eq 1) { $fRoles += "securityadmin" }
                    if ($res.FarmHasSqlLogin -and $fRoles.Count -eq 0) { $fRoles += "public" }
                    $res.FarmRoles = $fRoles

                    $res.NeedsSqlConfigOptimization = (-not $res.ModelCompatOk) -or (-not $res.MaxDopOk) -or (-not $res.LegacyCeOk) -or (-not $res.PspoOk) -or (-not $res.ClrEnabledOk) -or (-not $res.CostThresholdOk) -or (-not $res.SqlCollationOk) -or (-not $res.FullTextOk)
                }
            } catch {
                $errTxt = [string]$_.Exception.Message
                if ($att.User -and ($errTxt -match '(?i)LogonUser|Login failed|18456|password|untrusted domain')) {
                    $failedAuthKeys[$attKey] = $true
                }
                if ([string]::IsNullOrWhiteSpace($res.SqlError)) {
                    $res.SqlError = $errTxt
                }
            }
        }
    }

    if ($OnStepProgress) {
        & $OnStepProgress 3 $t.SqlDiagProgressStep3
    }

    # --- Build Engine Parameter Rows (adapted to detected SQL Server version & selected SharePoint edition) ---
    $engineRows = @()
    $locVal = if ($res.IsSameServer) {
        [string]::Format($t.SqlDiagValSameServerFmt, $res.LocalHostName, ($res.LocalIPs -join ', '))
    } else {
        [string]::Format($t.SqlDiagValRemoteServerFmt, $res.TargetHost, ($res.TargetIPs -join ', '), $res.LocalHostName, ($res.LocalIPs -join ', '))
    }
    $engineRows += [pscustomobject]@{
        Badge         = [string]$t.SqlDiagBadgeNet
        BadgeBg       = "#E0F2FE"
        BadgeFg       = "#0369A1"
        Parameter     = [string]$t.SqlDiagParamTopology
        CurrentValue  = $locVal
        RequiredValue = [string]::Format($t.SqlDiagReqTcpOpenFmt, $res.TargetPort)
        Status        = $(if ($res.TcpReachable -or $res.SqlConnected -or ($res.IsSameServer -and $ModeNumber -in @("2", "3"))) { "OK" } else { "FAIL" })
    }

    $aliasVal = if ($res.AliasName) {
        "$($res.AliasName)  ->  $($res.Alias64Value)"
    } else {
        [string]::Format($t.SqlDiagValAliasDirectFmt, $res.TargetServer)
    }
    $engineRows += [pscustomobject]@{
        Badge         = "ALIAS"
        BadgeBg       = "#EEF2FF"
        BadgeFg       = "#3730A3"
        Parameter     = [string]$t.SqlDiagParamAlias
        CurrentValue  = $aliasVal
        RequiredValue = $(if ($res.AliasName) { "DBMSSOCN,$($res.TargetServer)" } else { [string]$t.SqlDiagReqAliasNoneMode2 })
        Status        = $(if ($res.AliasConfiguredOk) { "OK" } else { "WARN" })
    }

    if ($res.SqlConnected) {
        $verFull = "$($res.SqlProductName) $($res.SqlProductLevel) - Build $($res.SqlProductVersion) ($($res.SqlEdition))"
        $reqVerDesc = switch ($edNorm) {
            { $_ -in @("SPF2010", "SPS2010") } { "SQL 2008 SP1+ .. 2025 (model=100)" }
            { $_ -in @("SPF2013", "SPS2013") } { "SQL 2008 R2 SP1+ .. 2025 (model=120)" }
            "SPS2016"                          { "SQL 2012 SP4 / 2014 SP1+ .. 2025 (model=130)" }
            "SPS2019"                          { "SQL Server 2016 / 2017 / 2019 / 2022 / 2025 (model=150)" }
            "SPSSE"                            { "SQL Server 2019 / 2022 / 2025 (Full SQL, model=150/160)" }
            default                            { "SQL Server 2012 SP1+ .. 2025" }
        }
        $verStatus = if (-not $res.SqlVersionSupportedOk) { "FAIL" } elseif (-not $res.SqlEditionTierOk) { "WARN" } else { "OK" }
        $engineRows += [pscustomobject]@{
            Badge         = [string]$t.SqlDiagBadgeEngine
            BadgeBg       = "#FEF3C7"
            BadgeFg       = "#B45309"
            Parameter     = "$($t.SqlDiagParamVersion) [$edNorm]"
            CurrentValue  = $verFull
            RequiredValue = $reqVerDesc
            Status        = $verStatus
        }

        $reqCompatName = Get-SPSqlCompatibilityName -Level $res.RequiredModelCompatLevel
        $modelDesc = "$($res.ModelCompatName)"
        $engineRows += [pscustomobject]@{
            Badge         = "MODEL"
            BadgeBg       = "#CCFBF1"
            BadgeFg       = "#0F766E"
            Parameter     = [string]$t.SqlDiagParamModel
            CurrentValue  = $modelDesc
            RequiredValue = $reqCompatName
            Status        = $(if ($res.ModelCompatOk) { "OK" } else { "WARN" })
        }

        if ($res.SqlMajorNumber -ge 13) {
            $ceCurr = if ($res.ModelLegacyCe -eq 1) { "ON (1) - Legacy CE v70" } elseif ($res.ModelLegacyCe -eq 0) { "OFF (0) - Modern CE v120+" } else { "- (requires model DB access)" }
            $ceReq  = if ($reqLegacyCe) {
                if ($isPl) { "ON (1) wymagane dla $edNorm na $($res.SqlProductName)" } else { "ON (1) required for $edNorm on $($res.SqlProductName)" }
            } else {
                if ($isPl) { "OFF (0) zalecane dla $edNorm" } else { "OFF (0) recommended for $edNorm" }
            }
            $engineRows += [pscustomobject]@{
                Badge         = "LEGACY CE"
                BadgeBg       = "#E0E7FF"
                BadgeFg       = "#3730A3"
                Parameter     = "LEGACY_CARDINALITY_ESTIMATION (model)"
                CurrentValue  = $ceCurr
                RequiredValue = $ceReq
                Status        = $(if ($res.ModelLegacyCe -eq -1) { "INFO" } elseif ($res.LegacyCeOk) { "OK" } else { "WARN" })
            }
        }

        if ($res.SqlMajorNumber -ge 16) {
            $pspoCurr = if ($res.ModelPspo -eq 0) { "OFF (0)" } elseif ($res.ModelPspo -eq 1) { "ON (1)" } else { "- (requires model DB access)" }
            $pspoReq  = if ($reqPspoOff) {
                if ($isPl) { "OFF (0) wymagane dla $edNorm na $($res.SqlProductName)" } else { "OFF (0) required for $edNorm on $($res.SqlProductName)" }
            } else {
                if ($isPl) { "OFF (0) / ON (1) wspierane dla $edNorm" } else { "OFF (0) / ON (1) supported for $edNorm" }
            }
            $engineRows += [pscustomobject]@{
                Badge         = "PSPO"
                BadgeBg       = "#E0E7FF"
                BadgeFg       = "#3730A3"
                Parameter     = "PARAMETER_SENSITIVE_PLAN_OPTIMIZATION (model)"
                CurrentValue  = $pspoCurr
                RequiredValue = $pspoReq
                Status        = $(if ($res.ModelPspo -eq -1) { "INFO" } elseif ($res.PspoOk) { "OK" } else { "WARN" })
            }
        }

        $maxDopDesc = if ($res.MaxDop -eq 1) {
            [string]$t.SqlDiagValMaxDop1
        } elseif ($res.MaxDop -eq 0) {
            [string]$t.SqlDiagValMaxDop0
        } else {
            "$($res.MaxDop)"
        }
        $engineRows += [pscustomobject]@{
            Badge         = "MAXDOP"
            BadgeBg       = "#F3E8FF"
            BadgeFg       = "#6B21A8"
            Parameter     = "Max Degree of Parallelism (MAXDOP)"
            CurrentValue  = $maxDopDesc
            RequiredValue = [string]$t.SqlDiagReqMaxDop1
            Status        = $(if ($res.MaxDopOk) { "OK" } else { "WARN" })
        }

        $costDesc = if ($res.CostThresholdParallelism -ge 0) {
            "$($res.CostThresholdParallelism)  |  clr enabled = $($res.ClrEnabled)"
        } else { "-" }
        $engineRows += [pscustomobject]@{
            Badge         = [string]$t.SqlDiagBadgeCost
            BadgeBg       = "#F3E8FF"
            BadgeFg       = "#6B21A8"
            Parameter     = "Cost Threshold (>=25) & CLR Enabled"
            CurrentValue  = $costDesc
            RequiredValue = "Cost >= 25, clr enabled = 1"
            Status        = $(if ($res.CostThresholdOk -and $res.ClrEnabledOk) { "OK" } else { "WARN" })
        }

        $ftText = if ($res.IsFullTextInstalled -eq 1) { "Full-Text: OK" } else { "Full-Text: MISSING" }
        $engineRows += [pscustomobject]@{
            Badge         = "COLL/FT"
            BadgeBg       = "#F1F5F9"
            BadgeFg       = "#334155"
            Parameter     = $(if ($isPl) { "Collation i Full-Text Search" } else { "Collation & Full-Text Search" })
            CurrentValue  = "$($res.SqlCollation)  |  $ftText"
            RequiredValue = "Latin1_General_CI_AS_KS_WS + Full-Text"
            Status        = $(if ($res.FullTextOk -and $res.SqlCollationOk) { "OK" } else { "WARN" })
        }

        $memDesc = if ($res.MaxServerMemoryMB -ge 2147483647 -or $res.MaxServerMemoryMB -le 0) {
            [string]::Format($t.SqlDiagValRamUnlimFmt, $res.TempDbFileCount)
        } else {
            [string]::Format($t.SqlDiagValRamLimFmt, $res.MaxServerMemoryMB, $res.MinServerMemoryMB, $res.TempDbFileCount)
        }
        $engineRows += [pscustomobject]@{
            Badge         = "RAM / DB"
            BadgeBg       = "#F1F5F9"
            BadgeFg       = "#334155"
            Parameter     = [string]$t.SqlDiagParamRamTempDb
            CurrentValue  = $memDesc
            RequiredValue = [string]$t.SqlDiagReqRamTempDb
            Status        = $(if ($res.MaxServerMemoryMB -lt 2147483647 -and $res.MaxServerMemoryMB -gt 0) { "OK" } else { "INFO" })
        }
    }
    elseif ($res.IsSameServer) {
        $svcTxt = if ($res.LocalSqlServices.Count -gt 0) {
            ($res.LocalSqlServices | ForEach-Object { "$($_.Name): $($_.Status)" }) -join ", "
        } else {
            [string]$t.SqlDiagValNoLocalSvc
        }
        $engineRows += [pscustomobject]@{
            Badge         = [string]$t.SqlDiagBadgeService
            BadgeBg       = "#F1F5F9"
            BadgeFg       = "#334155"
            Parameter     = [string]$t.SqlDiagParamLocalSvc
            CurrentValue  = $svcTxt
            RequiredValue = $(if ($ModeNumber -in @("2", "3")) { [string]$t.SqlDiagReqSqlWillInstall } else { [string]$t.SqlDiagReqRunningMssql })
            Status        = $(if ($ModeNumber -in @("2", "3")) { "INFO" } else { "FAIL" })
        }
    }
    else {
        $engineRows += [pscustomobject]@{
            Badge         = [string]$t.SqlDiagBadgeConnect
            BadgeBg       = "#FEE2E2"
            BadgeFg       = "#B91C1C"
            Parameter     = [string]$t.SqlDiagParamEngineConn
            CurrentValue  = $(if ($res.TcpReachable) { [string]::Format($t.SqlDiagValLoginRejectedFmt, $res.SetupAccount) } else { [string]::Format($t.SqlDiagValNoTcpRespFmt, $res.TargetPort) })
            RequiredValue = [string]$t.SqlDiagReqAdoNet
            Status        = "FAIL"
        }
    }
    $res.EngineRows = $engineRows

    # --- Build Account Rows (exclusively on SQL Server, from config/languages/*.json) ---
    $accountRows = @()
    $loginStatusVal = if ($res.SqlConnected) {
        if ($res.SetupHasSqlLogin -and -not $res.SetupLoginDisabled) {
            [string]$t.SqlDiagValLoginActive
        } elseif ($res.SetupHasSqlLogin -and $res.SetupLoginDisabled) {
            [string]$t.SqlDiagValLoginDisabled
        } else {
            [string]$t.SqlDiagValLoginMissing
        }
    } elseif ($res.TcpReachable) {
        [string]$t.SqlDiagValLoginRejected
    } else {
        [string]$t.SqlDiagValNotConnected
    }

    $accountRows += [pscustomobject]@{
        Badge         = "LOGIN"
        BadgeBg       = "#E0F2FE"
        BadgeFg       = "#0369A1"
        Account       = $res.SetupAccount
        CheckItem     = [string]$t.SqlDiagChkSetupLogin
        CurrentValue  = $loginStatusVal
        RequiredValue = [string]$t.SqlDiagReqWinLogin
        Status        = $(if ($res.SetupHasSqlLogin -and -not $res.SetupLoginDisabled) { "OK" } else { "FAIL" })
    }

    $dbcVal = if ($res.SetupIsDbCreator) {
        if ($res.SetupIsSysAdmin) {
            [string]$t.SqlDiagValRoleSysAdmin
        } else {
            [string]::Format($t.SqlDiagValRoleGrantedFmt, "dbcreator")
        }
    } else {
        [string]$t.SqlDiagValRoleMissing
    }
    $accountRows += [pscustomobject]@{
        Badge         = [string]$t.SqlDiagBadgeRole
        BadgeBg       = "#EEF2FF"
        BadgeFg       = "#3730A3"
        Account       = $res.SetupAccount
        CheckItem     = [string]$t.SqlDiagChkSetupDbCreator
        CurrentValue  = $dbcVal
        RequiredValue = [string]$t.SqlDiagReqDbCreator
        Status        = $(if ($res.SetupIsDbCreator) { "OK" } else { "FAIL" })
    }

    $secVal = if ($res.SetupIsSecurityAdmin) {
        if ($res.SetupIsSysAdmin) {
            [string]$t.SqlDiagValRoleSysAdmin
        } else {
            [string]::Format($t.SqlDiagValRoleGrantedFmt, "securityadmin")
        }
    } else {
        [string]$t.SqlDiagValRoleMissing
    }
    $accountRows += [pscustomobject]@{
        Badge         = [string]$t.SqlDiagBadgeRole
        BadgeBg       = "#EEF2FF"
        BadgeFg       = "#3730A3"
        Account       = $res.SetupAccount
        CheckItem     = [string]$t.SqlDiagChkSetupSecAdmin
        CurrentValue  = $secVal
        RequiredValue = [string]$t.SqlDiagReqSecAdmin
        Status        = $(if ($res.SetupIsSecurityAdmin) { "OK" } else { "FAIL" })
    }

    $farmAccDisp = if (-not [string]::IsNullOrWhiteSpace($res.FarmAccount)) { $res.FarmAccount } else { [string]$t.SqlDiagValNotSpecified }
    $farmSqlVal = if ([string]::IsNullOrWhiteSpace($res.FarmAccount)) {
        [string]$t.SqlDiagValFarmNotSpec
    } elseif ($res.FarmHasSqlLogin) {
        [string]::Format($t.SqlDiagValFarmCreatedFmt, ($res.FarmRoles -join ', '))
    } else {
        [string]$t.SqlDiagValFarmAutoProv
    }
    $accountRows += [pscustomobject]@{
        Badge         = [string]$t.SqlDiagBadgeFarm
        BadgeBg       = "#CCFBF1"
        BadgeFg       = "#0F766E"
        Account       = $farmAccDisp
        CheckItem     = [string]$t.SqlDiagChkFarmLogin
        CurrentValue  = $farmSqlVal
        RequiredValue = "db_owner / SharePoint_Shell_Access"
        Status        = $(if ($res.FarmHasSqlLogin) { "OK" } else { "INFO" })
    }
    $res.AccountRows = $accountRows

    if ($OnStepProgress) {
        & $OnStepProgress 4 $t.SqlDiagProgressStep4
    }

    $aliasDisp = if ($AliasName) { "$AliasName ($TargetServer)" } else { $TargetServer }

    if ($res.SqlConnected -and ((-not $res.SqlVersionSupportedOk) -or (-not $res.SqlEditionTierOk))) {
        $res.OverallStatus = "FAIL"
        $res.NeedsAccountProvision = (-not $res.SetupRightsOk)
        $reasonPl = if (-not $res.SqlVersionSupportedOk) {
            "Nieobslugiwana wersja SQL Server ($($res.SqlProductName) $($res.SqlProductVersion)) dla edycji $edNorm."
        } else {
            "Wykryto SQL Server Express ($($res.SqlEdition)), ktory nie jest wspierany dla edycji $edNorm / Trybu $ModeNumber."
        }
        $reasonEn = if (-not $res.SqlVersionSupportedOk) {
            "Unsupported SQL Server version ($($res.SqlProductName) $($res.SqlProductVersion)) for edition $edNorm."
        } else {
            "Detected SQL Server Express ($($res.SqlEdition)), which is not supported for edition $edNorm / Mode $ModeNumber."
        }
        $res.SummaryText   = if ($isPl) { $reasonPl } else { $reasonEn }
        $res.SummaryTextPl = $reasonPl
        $res.SummaryTextEn = $reasonEn
    }
    elseif ($res.SqlConnected -and $res.SetupRightsOk) {
        $res.OverallStatus = if ($res.NeedsSqlConfigOptimization) { "WARN_SQL_PARAMS" } else { "OK" }
        $res.NeedsAccountProvision = $false
        $compatInfo = "model=$($res.ModelCompatLevel), MAXDOP=$($res.MaxDop)"
        $extraWarnPl = ""
        $extraWarnEn = ""
        if (-not $res.SqlCollationOk) {
            $extraWarnPl += " [!] Collation=$($res.SqlCollation) (wymagane Latin1_General_CI_AS_KS_WS)."
            $extraWarnEn += " [!] Collation=$($res.SqlCollation) (required Latin1_General_CI_AS_KS_WS)."
        }
        if (-not $res.FullTextOk) {
            $extraWarnPl += " [!] Brak komponentu Full-Text Search."
            $extraWarnEn += " [!] Full-Text Search feature is missing."
        }
        $res.SummaryText   = [string]::Format($t.SqlDiagSummaryOkFmt,   $res.SqlProductName, $res.SqlProductLevel, $res.SqlProductVersion, $aliasDisp, $res.SetupAccount, $compatInfo) + $(if ($isPl) { $extraWarnPl } else { $extraWarnEn })
        $res.SummaryTextPl = [string]::Format($tPl.SqlDiagSummaryOkFmt, $res.SqlProductName, $res.SqlProductLevel, $res.SqlProductVersion, $aliasDisp, $res.SetupAccount, $compatInfo) + $extraWarnPl
        $res.SummaryTextEn = [string]::Format($tEn.SqlDiagSummaryOkFmt, $res.SqlProductName, $res.SqlProductLevel, $res.SqlProductVersion, $aliasDisp, $res.SetupAccount, $compatInfo) + $extraWarnEn
    }
    elseif ($res.SqlConnected -and -not $res.SetupRightsOk) {
        $res.OverallStatus = "WARN_MISSING_ROLES"
        $res.NeedsAccountProvision = $true
        $res.SummaryText   = [string]::Format($t.SqlDiagSummaryMissingRolesFmt,   $res.SqlProductName, $aliasDisp, $res.SetupAccount)
        $res.SummaryTextPl = [string]::Format($tPl.SqlDiagSummaryMissingRolesFmt, $res.SqlProductName, $aliasDisp, $res.SetupAccount)
        $res.SummaryTextEn = [string]::Format($tEn.SqlDiagSummaryMissingRolesFmt, $res.SqlProductName, $aliasDisp, $res.SetupAccount)
    }
    elseif (-not $res.SqlConnected -and $res.TcpReachable) {
        $res.OverallStatus = "WARN_MISSING_ROLES"
        $res.NeedsAccountProvision = $true
        $res.SummaryText   = [string]::Format($t.SqlDiagSummaryNoLoginFmt,   $aliasDisp, $res.TargetPort, $res.SetupAccount)
        $res.SummaryTextPl = [string]::Format($tPl.SqlDiagSummaryNoLoginFmt, $aliasDisp, $res.TargetPort, $res.SetupAccount)
        $res.SummaryTextEn = [string]::Format($tEn.SqlDiagSummaryNoLoginFmt, $aliasDisp, $res.TargetPort, $res.SetupAccount)
    }
    elseif ($res.IsSameServer -and -not $res.LocalSqlInstalled -and ($ModeNumber -in @("2", "3"))) {
        $res.OverallStatus = "WARN_LOCAL_NOT_INSTALLED_YET"
        $res.NeedsAccountProvision = $false
        $res.SummaryText   = [string]::Format($t.SqlDiagSummaryLocalWillInstallFmt,   $TargetServer)
        $res.SummaryTextPl = [string]::Format($tPl.SqlDiagSummaryLocalWillInstallFmt, $TargetServer)
        $res.SummaryTextEn = [string]::Format($tEn.SqlDiagSummaryLocalWillInstallFmt, $TargetServer)
    }
    else {
        $res.OverallStatus = "FAIL"
        $res.NeedsAccountProvision = $false
        $tcpSt   = if ($res.TcpReachable) { $t.SqlDiagTcpOpen }   else { $t.SqlDiagTcpNoResp }
        $tcpStPl = if ($res.TcpReachable) { $tPl.SqlDiagTcpOpen } else { $tPl.SqlDiagTcpNoResp }
        $tcpStEn = if ($res.TcpReachable) { $tEn.SqlDiagTcpOpen } else { $tEn.SqlDiagTcpNoResp }
        $res.SummaryText   = [string]::Format($t.SqlDiagSummaryFailFmt,   $aliasDisp, $res.TargetPort, $tcpSt)
        $res.SummaryTextPl = [string]::Format($tPl.SqlDiagSummaryFailFmt, $aliasDisp, $res.TargetPort, $tcpStPl)
        $res.SummaryTextEn = [string]::Format($tEn.SqlDiagSummaryFailFmt, $aliasDisp, $res.TargetPort, $tcpStEn)
    }

    return [pscustomobject]$res
}
