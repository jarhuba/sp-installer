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

function Get-SPSqlUserDatabasesInventory {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ServerInstance,
        [string]$LoginUser = "",
        [string]$LoginPassword = "",
        [int]$TimeoutSeconds = 8
    )

    $tsqlDbInv = @"
SET NOCOUNT ON;
DECLARE @dbSummary TABLE (
    DbName NVARCHAR(128),
    OwnerName NVARCHAR(256),
    CompatLevel INT,
    StateDesc NVARCHAR(60),
    CreateDateStr NVARCHAR(32),
    SizeMB DECIMAL(18,1),
    HasAccess BIT,
    IsSharePointDb BIT,
    DetectedKind NVARCHAR(32),
    DbOwners NVARCHAR(MAX),
    ShellAccess NVARCHAR(MAX),
    SpDataAccess NVARCHAR(MAX),
    AppPools NVARCHAR(MAX),
    OtherSpRoles NVARCHAR(MAX)
);

INSERT INTO @dbSummary (DbName, OwnerName, CompatLevel, StateDesc, CreateDateStr, SizeMB, HasAccess, IsSharePointDb, DetectedKind)
SELECT TOP 100
    d.name,
    COALESCE(SUSER_SNAME(d.owner_sid), sp.name, N'-'),
    ISNULL(d.compatibility_level, 0),
    ISNULL(d.state_desc, N''),
    CONVERT(NVARCHAR(19), d.create_date, 120),
    ISNULL((SELECT CAST(SUM(CAST(mf.size AS BIGINT)) * 8.0 / 1024.0 AS DECIMAL(18,1)) FROM sys.master_files mf WHERE mf.database_id = d.database_id), 0),
    CASE WHEN d.state = 0 AND HAS_DBACCESS(d.name) = 1 THEN 1 ELSE 0 END,
    0,
    N'OTHER'
FROM sys.databases d
LEFT JOIN sys.server_principals sp ON d.owner_sid = sp.sid
WHERE d.database_id > 4
ORDER BY d.name;

DECLARE @curDb NVARCHAR(128);
DECLARE @hasAcc BIT;
DECLARE @dynSql NVARCHAR(MAX);
DECLARE @qDb NVARCHAR(260);
DECLARE @vIsSp BIT, @vKind NVARCHAR(32), @vDbOwners NVARCHAR(MAX), @vShell NVARCHAR(MAX), @vDataAcc NVARCHAR(MAX), @vAppPools NVARCHAR(MAX), @vOtherSp NVARCHAR(MAX);

DECLARE cur_dbs CURSOR LOCAL FAST_FORWARD FOR
    SELECT DbName, HasAccess FROM @dbSummary;
OPEN cur_dbs;
FETCH NEXT FROM cur_dbs INTO @curDb, @hasAcc;
WHILE @@FETCH_STATUS = 0
BEGIN
    IF @hasAcc = 1
    BEGIN
        SET @vIsSp = 0; SET @vKind = N'OTHER';
        SET @vDbOwners = N''; SET @vShell = N''; SET @vDataAcc = N''; SET @vAppPools = N''; SET @vOtherSp = N'';
        BEGIN TRY
            SET @qDb = QUOTENAME(@curDb);
            SET @dynSql = N'
                SELECT
                    @pIsSp = CASE WHEN EXISTS (
                        SELECT 1 FROM ' + @qDb + N'.sys.database_principals
                        WHERE type = ''R'' AND name IN (N''WSS_Content_Application_Pools'', N''SPDataAccess'', N''SharePoint_Shell_Access'', N''SPSearchDBAdmin'', N''SPReadOnly'')
                    ) OR EXISTS (
                        SELECT 1 FROM ' + @qDb + N'.sys.tables
                        WHERE name IN (N''Objects'', N''Versions'', N''AllDocs'', N''MSSConfiguration'')
                    ) THEN 1 ELSE 0 END,
                    @pKind = CASE
                        WHEN EXISTS (SELECT 1 FROM ' + @qDb + N'.sys.tables WHERE name = N''Objects'')
                             AND EXISTS (SELECT 1 FROM ' + @qDb + N'.sys.tables WHERE name = N''Dependencies'') THEN N''CONFIG''
                        WHEN EXISTS (SELECT 1 FROM ' + @qDb + N'.sys.tables WHERE name = N''AllDocs'') THEN N''CONTENT''
                        WHEN EXISTS (SELECT 1 FROM ' + @qDb + N'.sys.tables WHERE name = N''MSSConfiguration'') THEN N''SEARCH''
                        WHEN EXISTS (SELECT 1 FROM ' + @qDb + N'.sys.database_principals WHERE type = ''R'' AND name IN (N''SPDataAccess'', N''SharePoint_Shell_Access'', N''SPSearchDBAdmin'')) THEN N''SERVICE''
                        ELSE N''OTHER''
                    END;

                SELECT @pDbOwners = STUFF((
                    SELECT N'', '' + ISNULL(SUSER_SNAME(m.sid), m.name)
                    FROM ' + @qDb + N'.sys.database_role_members drm
                    JOIN ' + @qDb + N'.sys.database_principals r ON drm.role_principal_id = r.principal_id
                    JOIN ' + @qDb + N'.sys.database_principals m ON drm.member_principal_id = m.principal_id
                    WHERE r.name = N''db_owner'' AND m.name <> N''dbo''
                    ORDER BY m.name
                    FOR XML PATH(''''), TYPE).value(''.'', ''NVARCHAR(MAX)''), 1, 2, N'''');

                SELECT @pShell = STUFF((
                    SELECT N'', '' + ISNULL(SUSER_SNAME(m.sid), m.name)
                    FROM ' + @qDb + N'.sys.database_role_members drm
                    JOIN ' + @qDb + N'.sys.database_principals r ON drm.role_principal_id = r.principal_id
                    JOIN ' + @qDb + N'.sys.database_principals m ON drm.member_principal_id = m.principal_id
                    WHERE r.name = N''SharePoint_Shell_Access''
                    ORDER BY m.name
                    FOR XML PATH(''''), TYPE).value(''.'', ''NVARCHAR(MAX)''), 1, 2, N'''');

                SELECT @pDataAcc = STUFF((
                    SELECT N'', '' + ISNULL(SUSER_SNAME(m.sid), m.name)
                    FROM ' + @qDb + N'.sys.database_role_members drm
                    JOIN ' + @qDb + N'.sys.database_principals r ON drm.role_principal_id = r.principal_id
                    JOIN ' + @qDb + N'.sys.database_principals m ON drm.member_principal_id = m.principal_id
                    WHERE r.name = N''SPDataAccess''
                    ORDER BY m.name
                    FOR XML PATH(''''), TYPE).value(''.'', ''NVARCHAR(MAX)''), 1, 2, N'''');

                SELECT @pAppPools = STUFF((
                    SELECT N'', '' + ISNULL(SUSER_SNAME(m.sid), m.name)
                    FROM ' + @qDb + N'.sys.database_role_members drm
                    JOIN ' + @qDb + N'.sys.database_principals r ON drm.role_principal_id = r.principal_id
                    JOIN ' + @qDb + N'.sys.database_principals m ON drm.member_principal_id = m.principal_id
                    WHERE r.name = N''WSS_Content_Application_Pools''
                    ORDER BY m.name
                    FOR XML PATH(''''), TYPE).value(''.'', ''NVARCHAR(MAX)''), 1, 2, N'''');

                SELECT @pOtherSp = STUFF((
                    SELECT N'', '' + r.name + N''='' + ISNULL(SUSER_SNAME(m.sid), m.name)
                    FROM ' + @qDb + N'.sys.database_role_members drm
                    JOIN ' + @qDb + N'.sys.database_principals r ON drm.role_principal_id = r.principal_id
                    JOIN ' + @qDb + N'.sys.database_principals m ON drm.member_principal_id = m.principal_id
                    WHERE r.name IN (N''SPSearchDBAdmin'', N''SPReadOnly'', N''WSS_Admin_WPG'', N''WSS_WPG'')
                    ORDER BY r.name, m.name
                    FOR XML PATH(''''), TYPE).value(''.'', ''NVARCHAR(MAX)''), 1, 2, N'''');
            ';
            EXEC sp_executesql @dynSql,
                N'@pIsSp BIT OUTPUT, @pKind NVARCHAR(32) OUTPUT, @pDbOwners NVARCHAR(MAX) OUTPUT, @pShell NVARCHAR(MAX) OUTPUT, @pDataAcc NVARCHAR(MAX) OUTPUT, @pAppPools NVARCHAR(MAX) OUTPUT, @pOtherSp NVARCHAR(MAX) OUTPUT',
                @pIsSp = @vIsSp OUTPUT, @pKind = @vKind OUTPUT, @pDbOwners = @vDbOwners OUTPUT, @pShell = @vShell OUTPUT, @pDataAcc = @vDataAcc OUTPUT, @pAppPools = @vAppPools OUTPUT, @pOtherSp = @vOtherSp OUTPUT;

            UPDATE @dbSummary
            SET IsSharePointDb = ISNULL(@vIsSp, 0),
                DetectedKind   = ISNULL(@vKind, N'OTHER'),
                DbOwners       = ISNULL(@vDbOwners, N''),
                ShellAccess    = ISNULL(@vShell, N''),
                SpDataAccess   = ISNULL(@vDataAcc, N''),
                AppPools       = ISNULL(@vAppPools, N''),
                OtherSpRoles   = ISNULL(@vOtherSp, N'')
            WHERE DbName = @curDb;
        END TRY
        BEGIN CATCH
        END CATCH
    END
    FETCH NEXT FROM cur_dbs INTO @curDb, @hasAcc;
END
CLOSE cur_dbs;
DEALLOCATE cur_dbs;

SELECT * FROM @dbSummary ORDER BY IsSharePointDb DESC, DbName ASC;
"@

    $items = New-Object 'System.Collections.Generic.List[object]'
    try {
        $dt = Invoke-SqlWithCredentials -ServerInstance $ServerInstance -LoginUser $LoginUser -LoginPassword $LoginPassword -Query $tsqlDbInv -TimeoutSeconds $TimeoutSeconds
        if ($dt -and $dt.Rows.Count -gt 0) {
            foreach ($r in $dt.Rows) {
                $dbName   = [string]$r["DbName"]
                $owner    = if ($r["OwnerName"] -is [DBNull] -or [string]::IsNullOrWhiteSpace([string]$r["OwnerName"])) { "-" } else { ([string]$r["OwnerName"]).Trim() }
                $compat   = if ($r["CompatLevel"] -is [DBNull]) { 0 } else { [int]$r["CompatLevel"] }
                $state    = if ($r["StateDesc"] -is [DBNull]) { "" } else { [string]$r["StateDesc"] }
                $cDate    = if ($r["CreateDateStr"] -is [DBNull]) { "" } else { [string]$r["CreateDateStr"] }
                $sizeMb   = if ($r["SizeMB"] -is [DBNull]) { 0.0 } else { [double]$r["SizeMB"] }
                $hasAcc   = if ($r["HasAccess"] -is [DBNull]) { $false } else { [bool]$r["HasAccess"] }
                $isSp     = if ($r["IsSharePointDb"] -is [DBNull]) { $false } else { [bool]$r["IsSharePointDb"] }
                $kind     = if ($r["DetectedKind"] -is [DBNull] -or [string]::IsNullOrWhiteSpace([string]$r["DetectedKind"])) { "OTHER" } else { ([string]$r["DetectedKind"]).Trim().ToUpper() }
                $dbOwners = if ($r["DbOwners"] -is [DBNull]) { "" } else { ([string]$r["DbOwners"]).Trim() }
                $shellAcc = if ($r["ShellAccess"] -is [DBNull]) { "" } else { ([string]$r["ShellAccess"]).Trim() }
                $spData   = if ($r["SpDataAccess"] -is [DBNull]) { "" } else { ([string]$r["SpDataAccess"]).Trim() }
                $appPools = if ($r["AppPools"] -is [DBNull]) { "" } else { ([string]$r["AppPools"]).Trim() }
                $otherSp  = if ($r["OtherSpRoles"] -is [DBNull]) { "" } else { ([string]$r["OtherSpRoles"]).Trim() }

                if ($kind -eq "CONTENT" -and $dbName -match '(?i)AdminContent') {
                    $kind = "ADMIN"
                } elseif (-not $hasAcc) {
                    if ($dbName -match '(?i)AdminContent') { $kind = "ADMIN"; $isSp = $true }
                    elseif ($dbName -match '(?i)(?:^|_)Config(?:$|_)') { $kind = "CONFIG"; $isSp = $true }
                    elseif ($dbName -match '(?i)(?:WSS_Content|Content)') { $kind = "CONTENT"; $isSp = $true }
                    elseif ($dbName -match '(?i)Search') { $kind = "SEARCH"; $isSp = $true }
                    elseif ($dbName -match '(?i)(?:SharePoint|SP_|StateService|UsageAndHealth|ManagedMetadata|SecureStore|Bdc|Profile|Subscription|AppMng|SessionState)') { $kind = "SERVICE"; $isSp = $true }
                }

                $items.Add([pscustomobject]@{
                    DbName         = $dbName
                    OwnerName      = $owner
                    CompatLevel    = $compat
                    StateDesc      = $state
                    CreateDate     = $cDate
                    SizeMB         = $sizeMb
                    HasAccess      = $hasAcc
                    IsSharePointDb = $isSp
                    DetectedKind   = $kind
                    DbOwners       = $dbOwners
                    ShellAccess    = $shellAcc
                    SpDataAccess   = $spData
                    AppPools       = $appPools
                    OtherSpRoles   = $otherSp
                })
            }
        }
    } catch { $null = $_ }
    return @($items.ToArray())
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
        [string]$FarmOperation = "",
        [string]$ConfigDbName = "",
        [string]$AdminDbName = "",
        [int]$CentralAdminPort = 0,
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
        FarmOperation               = $FarmOperation
        ConfigDbName                = $ConfigDbName
        AdminDbName                 = $AdminDbName
        ConfigDbExists              = $false
        AdminDbExists               = $false
        CentralAdminPort            = $CentralAdminPort
        CentralAdminPortChecked     = $false
        CentralAdminPortFree        = $true
        FarmWindowsLogonChecked     = $false
        FarmWindowsLogonOk          = $false
        UserDatabases               = @()
        SqlError                    = ""
        NeedsAccountProvision       = $false
        NeedsSqlConfigOptimization  = $false
        EngineRows                  = @()
        AccountRows                 = @()
        DatabaseRows                = @()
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
    $connectedAuthUser = ""
    $connectedAuthPass = ""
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
                    $connectedAuthUser = $att.User
                    $connectedAuthPass = $att.Pass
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

    # If CurrentSession connected as a non-sysadmin login (so HAS_DBACCESS('model') = 0 left ModelLegacyCe/ModelPspo at -1)
    # and explicit AdminUser/AdminPassword were supplied, perform a read-only lookup on [model] using Admin credentials.
    if ($res.SqlConnected -and $res.SqlMajorNumber -ge 13 -and ($res.ModelLegacyCe -eq -1 -or ($res.SqlMajorNumber -ge 16 -and $res.ModelPspo -eq -1)) -and (-not [string]::IsNullOrWhiteSpace($AdminUser)) -and (-not [string]::IsNullOrWhiteSpace($AdminPassword))) {
        $tsqlModelScoped = @"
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
SELECT @legacyCe AS ModelLegacyCe, @pspo AS ModelPspo;
"@
        try {
            $epModel = if (-not [string]::IsNullOrWhiteSpace($res.SqlConnectedVia)) { $res.SqlConnectedVia } else { $TargetServer }
            $dtScoped = Invoke-SqlWithCredentials -ServerInstance $epModel -LoginUser $AdminUser -LoginPassword $AdminPassword -Query $tsqlModelScoped -TimeoutSeconds 5
            if ($dtScoped -and $dtScoped.Rows.Count -gt 0) {
                $scRow = $dtScoped.Rows[0]
                if ([int]$scRow["ModelLegacyCe"] -ne -1) { $res.ModelLegacyCe = [int]$scRow["ModelLegacyCe"] }
                if ([int]$scRow["ModelPspo"] -ne -1)     { $res.ModelPspo     = [int]$scRow["ModelPspo"] }
                if ($res.SqlMajorNumber -ge 13 -and $reqLegacyCe) {
                    $res.LegacyCeOk = ($res.ModelLegacyCe -eq 1 -or $res.ModelLegacyCe -eq -1)
                } else {
                    $res.LegacyCeOk = $true
                }
                if ($res.SqlMajorNumber -ge 16 -and $reqPspoOff) {
                    $res.PspoOk = ($res.ModelPspo -le 0)
                } else {
                    $res.PspoOk = $true
                }
                $res.NeedsSqlConfigOptimization = (-not $res.ModelCompatOk) -or (-not $res.MaxDopOk) -or (-not $res.LegacyCeOk) -or (-not $res.PspoOk) -or (-not $res.ClrEnabledOk) -or (-not $res.CostThresholdOk) -or (-not $res.SqlCollationOk) -or (-not $res.FullTextOk)
            }
        } catch { $null = $_ }
    }

    if ($OnStepProgress) {
        & $OnStepProgress 3 $t.SqlDiagProgressStep3
    }

    # --- Inspect existing user databases on SQL Server (Owner + Farm/SharePoint DB roles) ---
    if ($res.SqlConnected) {
        $epInv = if (-not [string]::IsNullOrWhiteSpace($res.SqlConnectedVia)) { $res.SqlConnectedVia } else { $TargetServer }
        $dbInv = @(Get-SPSqlUserDatabasesInventory -ServerInstance $epInv -LoginUser $connectedAuthUser -LoginPassword $connectedAuthPass -TimeoutSeconds 8)
        $anyNoAccess = (@($dbInv | Where-Object { -not $_.HasAccess }).Count -gt 0)
        if ($anyNoAccess -and (-not [string]::IsNullOrWhiteSpace($AdminUser)) -and (-not [string]::IsNullOrWhiteSpace($AdminPassword)) -and ($AdminUser -ine $connectedAuthUser)) {
            $dbInvAdmin = @(Get-SPSqlUserDatabasesInventory -ServerInstance $epInv -LoginUser $AdminUser -LoginPassword $AdminPassword -TimeoutSeconds 8)
            if ($dbInvAdmin.Count -gt 0) {
                $dbInv = $dbInvAdmin
            }
        }
        $res.UserDatabases = $dbInv
        if (-not [string]::IsNullOrWhiteSpace($ConfigDbName)) {
            $res.ConfigDbExists = (@($dbInv | Where-Object { $_.DbName -ieq $ConfigDbName }).Count -gt 0)
        }
        if (-not [string]::IsNullOrWhiteSpace($AdminDbName)) {
            $res.AdminDbExists = (@($dbInv | Where-Object { $_.DbName -ieq $AdminDbName }).Count -gt 0)
        }
    }

    # --- Optional Farm Configuration Wizard pre-flight checks (Farm Windows logon & CA TCP port) ---
    if ($FarmOperation -in @("Create", "Connect") -and (-not [string]::IsNullOrWhiteSpace($FarmAccount)) -and ($FarmAccount -notmatch '(?i)Network\s*Service')) {
        if (-not [string]::IsNullOrWhiteSpace($FarmPassword) -and (Get-Command Test-SPWindowsCredentials -ErrorAction SilentlyContinue)) {
            $res.FarmWindowsLogonChecked = $true
            try {
                $res.FarmWindowsLogonOk = [bool](Test-SPWindowsCredentials -Account $FarmAccount -Password $FarmPassword -LogonType 3)
            } catch {
                $res.FarmWindowsLogonOk = $false
            }
        }
    }
    if ($CentralAdminPort -ge 1 -and $CentralAdminPort -le 65535) {
        $res.CentralAdminPortChecked = $true
        $caListener = $null
        try {
            $caListener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Any, $CentralAdminPort)
            $caListener.Start()
            $res.CentralAdminPortFree = $true
        } catch {
            $res.CentralAdminPortFree = $false
        } finally {
            if ($caListener) { try { $caListener.Stop() } catch { $null = $_ } }
        }
    }

    $builtRows = Build-SPSqlDiagnosticRows -ProbeResult ([pscustomobject]$res) -Language $Language
    $res.EngineRows   = @($builtRows.EngineRows)
    $res.AccountRows  = @($builtRows.AccountRows)
    $res.DatabaseRows = @($builtRows.DatabaseRows)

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
        $compatInfo = "model=$($res.ModelCompatLevel), MAXDOP=$($res.MaxDop)"
        $extraWarnPl = ""
        $extraWarnEn = ""
        $hasFarmFail = $false
        $hasFarmWarn = $false
        if (-not $res.SqlCollationOk) {
            $extraWarnPl += " [!] Collation=$($res.SqlCollation) (wymagane Latin1_General_CI_AS_KS_WS)."
            $extraWarnEn += " [!] Collation=$($res.SqlCollation) (required Latin1_General_CI_AS_KS_WS)."
        }
        if (-not $res.FullTextOk) {
            $extraWarnPl += " [!] Brak komponentu Full-Text Search."
            $extraWarnEn += " [!] Full-Text Search feature is missing."
        }
        if ($FarmOperation -eq "Connect" -and (-not [string]::IsNullOrWhiteSpace($ConfigDbName)) -and (-not $res.ConfigDbExists)) {
            $hasFarmFail = $true
            $extraWarnPl += " [X] Brak bazy '$ConfigDbName' na SQL (dołączenie do farmy)."
            $extraWarnEn += " [X] ConfigDB '$ConfigDbName' not found on SQL (join farm)."
        } elseif ($FarmOperation -eq "Create" -and ($res.ConfigDbExists -or $res.AdminDbExists)) {
            $hasFarmWarn = $true
            $confList = @()
            if ($res.ConfigDbExists) { $confList += $ConfigDbName }
            if ($res.AdminDbExists)  { $confList += $AdminDbName }
            $extraWarnPl += " [!] Konflikt nazw baz na SQL: $($confList -join ', ') (zobacz zakładkę 2)."
            $extraWarnEn += " [!] Existing DB name conflict on SQL: $($confList -join ', ') (see Tab 2)."
        }
        if ($res.FarmWindowsLogonChecked -and (-not $res.FarmWindowsLogonOk)) {
            $hasFarmWarn = $true
            $extraWarnPl += " [!] Logowanie AD/Windows konta farmy '$($res.FarmAccount)' nie powiodło się."
            $extraWarnEn += " [!] AD/Windows logon check failed for farm account '$($res.FarmAccount)'."
        }
        if ($res.CentralAdminPortChecked -and (-not $res.CentralAdminPortFree)) {
            $hasFarmWarn = $true
            $extraWarnPl += " [!] Port CA TCP $CentralAdminPort jest zajęty."
            $extraWarnEn += " [!] CA TCP port $CentralAdminPort is in use."
        }

        $res.OverallStatus = if ($hasFarmFail) {
            "FAIL"
        } elseif ($res.NeedsSqlConfigOptimization) {
            "WARN_SQL_PARAMS"
        } elseif ($hasFarmWarn) {
            "WARN_FARM_PREFLIGHT"
        } else {
            "OK"
        }
        $res.NeedsAccountProvision = $false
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

function Get-SPSqlDiagnosticStatusInfo {
    [CmdletBinding()]
    param(
        [string]$Status = "INFO",
        [string]$Language = "en-US"
    )
    if (-not (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue)) {
        $catMod = Join-Path $(if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }) "SPInstaller.Catalog.ps1"
        if (Test-Path -LiteralPath $catMod) { . $catMod }
    }
    $t = if (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        Get-SPLanguageStrings -Culture $Language
    } else { $null }
    $isPl = ($Language -like "pl*")

    $getStr = {
        param([string]$Key, [string]$FallbackEn, [string]$FallbackPl)
        if ($t -and $t.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$t.$Key)) {
            return [string]$t.$Key
        }
        if ($isPl) { return $FallbackPl }
        return $FallbackEn
    }

    switch ($Status) {
        "OK" {
            return @{
                Status  = "OK"
                Text    = (& $getStr "SqlDiagStatusOk" "✓ OK" "✓ OK")
                Bg      = "#DCFCE7"
                Fg      = "#166534"
                Verdict = $(if ($isPl) {
                    "Ustawienie jest poprawne — nie wymaga żadnej zmiany."
                } else {
                    "Setting meets SharePoint requirements — no change needed."
                })
            }
        }
        "OK_AUTO" {
            return @{
                Status  = "OK_AUTO"
                Text    = (& $getStr "SqlDiagStatusOkAuto" "✓ OK (auto)" "✓ OK (auto)")
                Bg      = "#CCFBF1"
                Fg      = "#0F766E"
                Verdict = $(if ($isPl) {
                    "Ustawienie jest w porządku — nie wymaga ręcznej zmiany (zostanie utworzone/zainstalowane automatycznie)."
                } else {
                    "OK as-is — no manual change required (provisioned/installed automatically)."
                })
            }
        }
        "OK_OPT" {
            return @{
                Status  = "OK_OPT"
                Text    = (& $getStr "SqlDiagStatusOkOpt" "✓ OK (opt.)" "✓ OK (opc.)")
                Bg      = "#E0F2FE"
                Fg      = "#0369A1"
                Verdict = $(if ($isPl) {
                    "Ustawienie jest akceptowalne i nie blokuje instalacji — optymalizacja wydajnościowa jest opcjonalna."
                } else {
                    "OK to proceed — works as-is and does not block SharePoint setup; performance tuning is optional."
                })
            }
        }
        "CHECK" {
            return @{
                Status  = "CHECK"
                Text    = (& $getStr "SqlDiagStatusCheck" "? CHECK" "? SPRAWDŹ")
                Bg      = "#F3E8FF"
                Fg      = "#6B21A8"
                Verdict = $(if ($isPl) {
                    "Nie można odczytać bieżącym kontem (wymaga dostępu sysadmin do bazy [model]) — podaj login sysadmin poniżej, aby sprawdzić lub zastosować."
                } else {
                    "Cannot verify with current login (requires sysadmin access to [model] DB) — enter sysadmin credentials below to verify or apply."
                })
            }
        }
        "WARN" {
            return @{
                Status  = "WARN"
                Text    = (& $getStr "SqlDiagStatusWarn" "⚠ WARN" "⚠ UWAGA")
                Bg      = "#FEF3C7"
                Fg      = "#B45309"
                Verdict = $(if ($isPl) {
                    "Wykryto niezgodność lub zalecaną zmianę — sprawdź sekcję działania poniżej."
                } else {
                    "Adjustment recommended or required — see the action details below."
                })
            }
        }
        "FAIL" {
            return @{
                Status  = "FAIL"
                Text    = (& $getStr "SqlDiagStatusFail" "✕ FAIL" "✕ BRAK")
                Bg      = "#FEE2E2"
                Fg      = "#B91C1C"
                Verdict = $(if ($isPl) {
                    "Wymaganie niespełnione — należy poprawić przed instalacją/konfiguracją SharePoint."
                } else {
                    "Requirement not met — must be resolved before SharePoint setup/configuration."
                })
            }
        }
        default {
            return @{
                Status  = "INFO"
                Text    = (& $getStr "SqlDiagStatusInfo" "ℹ INFO" "ℹ INFO")
                Bg      = "#E2E8F0"
                Fg      = "#334155"
                Verdict = $(if ($isPl) {
                    "Informacja diagnostyczna — brak wymaganej natychmiastowej zmiany."
                } else {
                    "Diagnostic information — no immediate action required."
                })
            }
        }
    }
}

function Build-SPSqlDiagnosticRows {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $ProbeResult,
        [string]$Language = "en-US"
    )

    if (-not (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue)) {
        $catMod = Join-Path $(if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }) "SPInstaller.Catalog.ps1"
        if (Test-Path -LiteralPath $catMod) { . $catMod }
    }

    $t    = Get-SPLanguageStrings -Culture $Language
    $isPl = ($Language -like "pl*")
    $res  = $ProbeResult
    $edNorm = if ($res.EditionCode) { ([string]$res.EditionCode).Trim().ToUpper() } else { "SPF2013" }
    $modeNum = if ($res.ModeNumber) { [string]$res.ModeNumber } else { "1" }
    $reqLegacyCe = [bool]$res.LegacyCeRequired
    $reqPspoOff  = [bool]$res.PspoRequiredOff
    $edInfo = if (Get-Command Get-SPEditionInfo -ErrorAction SilentlyContinue) { Get-SPEditionInfo -EditionCode $edNorm } else { $null }
    $edShort = if ($edInfo -and $edInfo.ShortTitle) { [string]$edInfo.ShortTitle } else { "SharePoint 2013" }

    # --- Build Engine Parameter Rows (adapted to detected SQL Server version & selected SharePoint edition) ---
    $engineRows = @()
    $locVal = if ($res.IsSameServer) {
        [string]::Format($t.SqlDiagValSameServerFmt, $res.LocalHostName, ($res.LocalIPs -join ', '))
    } else {
        [string]::Format($t.SqlDiagValRemoteServerFmt, $res.TargetHost, ($res.TargetIPs -join ', '), $res.LocalHostName, ($res.LocalIPs -join ', '))
    }
    $engineRows += [pscustomobject]@{
        RowKey           = "Topology"
        TableKind        = "Engine"
        ManagedByApply   = "NONE"
        CompareSignature = "LOCAL=$($res.IsSameServer)|TCP=$($res.TcpReachable)|PORT=$($res.TargetPort)|CONN=$($res.SqlConnected)"
        Badge            = [string]$t.SqlDiagBadgeNet
        BadgeBg          = "#E0F2FE"
        BadgeFg          = "#0369A1"
        Parameter        = [string]$t.SqlDiagParamTopology
        CurrentValue     = $locVal
        RequiredValue    = [string]::Format($t.SqlDiagReqTcpOpenFmt, $res.TargetPort)
        Status           = $(if ($res.TcpReachable -or $res.SqlConnected -or ($res.IsSameServer -and $modeNum -in @("2", "3"))) { "OK" } else { "FAIL" })
    }

    $aliasVal = if ($res.AliasName) {
        "$($res.AliasName)  ->  $($res.Alias64Value)"
    } else {
        [string]::Format($t.SqlDiagValAliasDirectFmt, $res.TargetServer)
    }
    $engineRows += [pscustomobject]@{
        RowKey           = "Alias"
        TableKind        = "Engine"
        ManagedByApply   = "NONE"
        CompareSignature = "ALIAS=$($res.AliasName)|64=$($res.Alias64Value)|32=$($res.Alias32Value)|OK=$($res.AliasConfiguredOk)"
        Badge            = "ALIAS"
        BadgeBg          = "#EEF2FF"
        BadgeFg          = "#3730A3"
        Parameter        = [string]$t.SqlDiagParamAlias
        CurrentValue     = $aliasVal
        RequiredValue    = $(if ($res.AliasName) { "DBMSSOCN,$($res.TargetServer)" } else { [string]$t.SqlDiagReqAliasNoneMode2 })
        Status           = $(if ($res.AliasConfiguredOk) { "OK" } else { "WARN" })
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
            RowKey           = "Version"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "VER=$($res.SqlProductVersion)|LVL=$($res.SqlProductLevel)|ED=$($res.SqlEdition)|OK=$($res.SqlVersionSupportedOk)|TIER=$($res.SqlEditionTierOk)"
            Badge            = [string]$t.SqlDiagBadgeEngine
            BadgeBg          = "#FEF3C7"
            BadgeFg          = "#B45309"
            Parameter        = "$($t.SqlDiagParamVersion) [$edNorm]"
            CurrentValue     = $verFull
            RequiredValue    = $reqVerDesc
            Status           = $verStatus
        }

        $reqCompatName = Get-SPSqlCompatibilityName -Level $res.RequiredModelCompatLevel
        $modelDesc = "$($res.ModelCompatName)"
        $engineRows += [pscustomobject]@{
            RowKey           = "ModelCompat"
            TableKind        = "Engine"
            ManagedByApply   = "OPTIMIZE"
            CompareSignature = "MODEL=$($res.ModelCompatLevel)"
            Badge            = "MODEL"
            BadgeBg          = "#CCFBF1"
            BadgeFg          = "#0F766E"
            Parameter        = [string]$t.SqlDiagParamModel
            CurrentValue     = $modelDesc
            RequiredValue    = $reqCompatName
            Status           = $(if ($res.ModelCompatOk) { "OK" } else { "WARN" })
        }

        if ($res.SqlMajorNumber -ge 13) {
            $ceCurr = if ($res.ModelLegacyCe -eq 1) {
                "ON (1) - Legacy CE v70"
            } elseif ($res.ModelLegacyCe -eq 0) {
                "OFF (0) - Modern CE v120+"
            } else {
                if ($isPl) { "- (wymaga dostępu do bazy model / sysadmin)" } else { "- (requires model DB access / sysadmin)" }
            }
            $ceReq  = if ($reqLegacyCe) {
                if ($isPl) { "ON (1) wymagane dla $edNorm na $($res.SqlProductName)" } else { "ON (1) required for $edNorm on $($res.SqlProductName)" }
            } else {
                if ($isPl) { "OFF (0) zalecane dla $edNorm" } else { "OFF (0) recommended for $edNorm" }
            }
            $engineRows += [pscustomobject]@{
                RowKey           = "LegacyCe"
                TableKind        = "Engine"
                ManagedByApply   = "OPTIMIZE"
                CompareSignature = "LEGACYCE=$($res.ModelLegacyCe)"
                Badge            = "LEGACY CE"
                BadgeBg          = "#E0E7FF"
                BadgeFg          = "#3730A3"
                Parameter        = "LEGACY_CARDINALITY_ESTIMATION (model)"
                CurrentValue     = $ceCurr
                RequiredValue    = $ceReq
                Status           = $(if ($res.ModelLegacyCe -eq -1) { "CHECK" } elseif ($res.LegacyCeOk) { "OK" } else { "WARN" })
            }
        }

        if ($res.SqlMajorNumber -ge 16) {
            $pspoCurr = if ($res.ModelPspo -eq 0) {
                "OFF (0)"
            } elseif ($res.ModelPspo -eq 1) {
                "ON (1)"
            } else {
                if ($isPl) { "- (wymaga dostępu do bazy model / sysadmin)" } else { "- (requires model DB access / sysadmin)" }
            }
            $pspoReq  = if ($reqPspoOff) {
                if ($isPl) { "OFF (0) wymagane dla $edNorm na $($res.SqlProductName)" } else { "OFF (0) required for $edNorm on $($res.SqlProductName)" }
            } else {
                if ($isPl) { "OFF (0) / ON (1) wspierane dla $edNorm" } else { "OFF (0) / ON (1) supported for $edNorm" }
            }
            $engineRows += [pscustomobject]@{
                RowKey           = "Pspo"
                TableKind        = "Engine"
                ManagedByApply   = $(if ($reqPspoOff) { "OPTIMIZE" } else { "NONE" })
                CompareSignature = "PSPO=$($res.ModelPspo)"
                Badge            = "PSPO"
                BadgeBg          = "#E0E7FF"
                BadgeFg          = "#3730A3"
                Parameter        = "PARAMETER_SENSITIVE_PLAN_OPTIMIZATION (model)"
                CurrentValue     = $pspoCurr
                RequiredValue    = $pspoReq
                Status           = $(if ($res.ModelPspo -eq -1) { "CHECK" } elseif ($res.PspoOk) { "OK" } else { "WARN" })
            }
        }

        $maxDopDesc = if ($res.MaxDop -eq 1) {
            [string]$t.SqlDiagValMaxDop1
        } elseif ($res.MaxDop -eq 0) {
            [string]$t.SqlDiagValMaxDop0
        } else {
            "$($res.MaxDop)"
        }
        $reqMaxDopText = ([string]$t.SqlDiagReqMaxDop1) -replace 'SharePoint 2013', $edShort
        $engineRows += [pscustomobject]@{
            RowKey           = "MaxDop"
            TableKind        = "Engine"
            ManagedByApply   = "OPTIMIZE"
            CompareSignature = "MAXDOP=$($res.MaxDop)"
            Badge            = "MAXDOP"
            BadgeBg          = "#F3E8FF"
            BadgeFg          = "#6B21A8"
            Parameter        = "Max Degree of Parallelism (MAXDOP)"
            CurrentValue     = $maxDopDesc
            RequiredValue    = $reqMaxDopText
            Status           = $(if ($res.MaxDopOk) { "OK" } else { "WARN" })
        }

        $costDesc = if ($res.CostThresholdParallelism -ge 0) {
            "$($res.CostThresholdParallelism)  |  clr enabled = $($res.ClrEnabled)"
        } else { "-" }
        $engineRows += [pscustomobject]@{
            RowKey           = "CostClr"
            TableKind        = "Engine"
            ManagedByApply   = "OPTIMIZE"
            CompareSignature = "COST=$($res.CostThresholdParallelism)|CLR=$($res.ClrEnabled)"
            Badge            = [string]$t.SqlDiagBadgeCost
            BadgeBg          = "#F3E8FF"
            BadgeFg          = "#6B21A8"
            Parameter        = "Cost Threshold (>=25) & CLR Enabled"
            CurrentValue     = $costDesc
            RequiredValue    = "Cost >= 25, clr enabled = 1"
            Status           = $(if ($res.CostThresholdOk -and $res.ClrEnabledOk) { "OK" } else { "WARN" })
        }

        $ftText = if ($res.IsFullTextInstalled -eq 1) {
            "Full-Text: OK"
        } elseif ($isPl) {
            "Full-Text: BRAK"
        } else {
            "Full-Text: MISSING"
        }
        $engineRows += [pscustomobject]@{
            RowKey           = "CollationFullText"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "COLL=$($res.SqlCollation)|FT=$($res.IsFullTextInstalled)"
            Badge            = "COLL/FT"
            BadgeBg          = "#F1F5F9"
            BadgeFg          = "#334155"
            Parameter        = $(if ($isPl) { "Collation i Full-Text Search" } else { "Collation & Full-Text Search" })
            CurrentValue     = "$($res.SqlCollation)  |  $ftText"
            RequiredValue    = "Latin1_General_CI_AS_KS_WS + Full-Text"
            Status           = $(if ($res.FullTextOk -and $res.SqlCollationOk) { "OK" } else { "WARN" })
        }

        $memDesc = if ($res.MaxServerMemoryMB -ge 2147483647 -or $res.MaxServerMemoryMB -le 0) {
            [string]::Format($t.SqlDiagValRamUnlimFmt, $res.TempDbFileCount)
        } else {
            [string]::Format($t.SqlDiagValRamLimFmt, $res.MaxServerMemoryMB, $res.MinServerMemoryMB, $res.TempDbFileCount)
        }
        $ramCapped = ($res.MaxServerMemoryMB -lt 2147483647 -and $res.MaxServerMemoryMB -gt 0)
        $tempDbOk  = ($res.TempDbFileCount -ge 2)
        $engineRows += [pscustomobject]@{
            RowKey           = "RamTempDb"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "MAXMEM=$($res.MaxServerMemoryMB)|MINMEM=$($res.MinServerMemoryMB)|TEMPDB=$($res.TempDbFileCount)"
            Badge            = "RAM / DB"
            BadgeBg          = "#F1F5F9"
            BadgeFg          = "#334155"
            Parameter        = [string]$t.SqlDiagParamRamTempDb
            CurrentValue     = $memDesc
            RequiredValue    = [string]$t.SqlDiagReqRamTempDb
            Status           = $(if ($ramCapped -and $tempDbOk) { "OK" } else { "OK_OPT" })
        }
    }
    elseif ($res.IsSameServer) {
        $svcList = @($res.LocalSqlServices)
        $svcTxt = if ($svcList.Count -gt 0) {
            ($svcList | ForEach-Object { "$($_.Name): $($_.Status)" }) -join ", "
        } else {
            [string]$t.SqlDiagValNoLocalSvc
        }
        $svcSig = if ($svcList.Count -gt 0) {
            ($svcList | ForEach-Object { "$($_.Name)=$($_.Status)" }) -join ";"
        } else { "NONE" }
        $engineRows += [pscustomobject]@{
            RowKey           = "LocalSqlService"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "LOCALSQL=$($res.LocalSqlInstalled)|RUN=$($res.LocalSqlRunning)|SVC=$svcSig"
            Badge            = [string]$t.SqlDiagBadgeService
            BadgeBg          = "#F1F5F9"
            BadgeFg          = "#334155"
            Parameter        = [string]$t.SqlDiagParamLocalSvc
            CurrentValue     = $svcTxt
            RequiredValue    = $(if ($modeNum -in @("2", "3")) { [string]$t.SqlDiagReqSqlWillInstall } else { [string]$t.SqlDiagReqRunningMssql })
            Status           = $(if ($modeNum -in @("2", "3")) { "OK_AUTO" } else { "FAIL" })
        }
    }
    else {
        $engineRows += [pscustomobject]@{
            RowKey           = "EngineConnection"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "TCP=$($res.TcpReachable)|CONN=$($res.SqlConnected)"
            Badge            = [string]$t.SqlDiagBadgeConnect
            BadgeBg          = "#FEE2E2"
            BadgeFg          = "#B91C1C"
            Parameter        = [string]$t.SqlDiagParamEngineConn
            CurrentValue     = $(if ($res.TcpReachable) { [string]::Format($t.SqlDiagValLoginRejectedFmt, $res.SetupAccount) } else { [string]::Format($t.SqlDiagValNoTcpRespFmt, $res.TargetPort) })
            RequiredValue    = [string]$t.SqlDiagReqAdoNet
            Status           = "FAIL"
        }
    }

    # --- Optional Wizard Context rows in Table 1: Target Farm DBs & Central Admin TCP port ---
    $farmOpVal = if ($res.PSObject.Properties['FarmOperation'] -and $res.FarmOperation) { [string]$res.FarmOperation } else { "" }
    $cfgDbVal  = if ($res.PSObject.Properties['ConfigDbName'] -and $res.ConfigDbName) { [string]$res.ConfigDbName } else { "" }
    $admDbVal  = if ($res.PSObject.Properties['AdminDbName'] -and $res.AdminDbName) { [string]$res.AdminDbName } else { "" }
    $caPortVal = if ($res.PSObject.Properties['CentralAdminPort']) { [int]$res.CentralAdminPort } else { 0 }
    $userDbs   = if ($res.PSObject.Properties['UserDatabases'] -and $res.UserDatabases) { @($res.UserDatabases) } else { @() }

    if ($res.SqlConnected -and (-not [string]::IsNullOrWhiteSpace($cfgDbVal) -or -not [string]::IsNullOrWhiteSpace($admDbVal))) {
        $cfgHit = if ($cfgDbVal) { @($userDbs | Where-Object { $_.DbName -ieq $cfgDbVal }) | Select-Object -First 1 } else { $null }
        $admHit = if ($admDbVal) { @($userDbs | Where-Object { $_.DbName -ieq $admDbVal }) | Select-Object -First 1 } else { $null }
        $cfgExists = ($null -ne $cfgHit) -or ($res.PSObject.Properties['ConfigDbExists'] -and [bool]$res.ConfigDbExists)
        $admExists = ($null -ne $admHit) -or ($res.PSObject.Properties['AdminDbExists'] -and [bool]$res.AdminDbExists)
        $spDbCnt = @($userDbs | Where-Object { $_.IsSharePointDb }).Count

        $dbRowSt = "OK"
        $dbCurrDesc = ""
        $dbReqDesc = ""
        if ($farmOpVal -eq "Connect") {
            if ($cfgExists) {
                $dbRowSt = "OK"
                $ownTxt = if ($cfgHit -and $cfgHit.OwnerName) { $cfgHit.OwnerName } else { "-" }
                $dbCurrDesc = if ($isPl) {
                    "Znaleziono '$cfgDbVal' (właściciel: $ownTxt) | Wszystkich baz: $($userDbs.Count)"
                } else {
                    "Found '$cfgDbVal' (owner: $ownTxt) | Total user DBs: $($userDbs.Count)"
                }
            } else {
                $dbRowSt = "FAIL"
                $dbCurrDesc = if ($isPl) {
                    "Brak bazy konfiguracyjnej '$cfgDbVal' na SQL! (Wykryto baz: $($userDbs.Count))"
                } else {
                    "Config DB '$cfgDbVal' not found on SQL! (User DBs detected: $($userDbs.Count))"
                }
            }
            $dbReqDesc = if ($isPl) { "Istniejąca baza ConfigDB (dołączenie do farmy)" } else { "Existing ConfigDB (join farm)" }
        } elseif ($farmOpVal -eq "Create") {
            $conflicts = @()
            if ($cfgExists) { $conflicts += $cfgDbVal }
            if ($admExists) { $conflicts += $admDbVal }
            if ($conflicts.Count -gt 0) {
                $dbRowSt = "WARN"
                $dbCurrDesc = if ($isPl) {
                    "Konflikt — już istnieje: $($conflicts -join ', ') (wszystkich baz: $($userDbs.Count))"
                } else {
                    "Conflict — already exists: $($conflicts -join ', ') (total user DBs: $($userDbs.Count))"
                }
            } else {
                $dbRowSt = "OK"
                $dbCurrDesc = if ($isPl) {
                    "Nazwy '$cfgDbVal' / '$admDbVal' są wolne (innych baz na SQL: $($userDbs.Count), SP: $spDbCnt)"
                } else {
                    "Names '$cfgDbVal' / '$admDbVal' are free (other DBs on SQL: $($userDbs.Count), SP: $spDbCnt)"
                }
            }
            $dbReqDesc = if ($isPl) { "Wolne nazwy baz dla nowej farmy" } else { "Unused DB names for new farm" }
        } else {
            $dbRowSt = "OK"
            $dbCurrDesc = if ($isPl) {
                "Baza '$cfgDbVal': $(if ($cfgExists) { 'istnieje' } else { 'brak' }) | Baz użytkownika na SQL: $($userDbs.Count)"
            } else {
                "DB '$cfgDbVal': $(if ($cfgExists) { 'exists' } else { 'absent' }) | User DBs on SQL: $($userDbs.Count)"
            }
            $dbReqDesc = if ($isPl) { "Zgodne z wybraną operacją farmy" } else { "Matches selected farm operation" }
        }

        $engineRows += [pscustomobject]@{
            RowKey           = "TargetFarmDbs"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "OP=$farmOpVal|CFG=${cfgDbVal}:$cfgExists|ADM=${admDbVal}:$admExists|CNT=$($userDbs.Count)"
            Badge            = "FARM DB"
            BadgeBg          = "#FEF3C7"
            BadgeFg          = "#B45309"
            Parameter        = $(if ($isPl) { "Docelowe bazy farmy (Config / Admin)" } else { "Target Farm Databases (Config / Admin)" })
            CurrentValue     = $dbCurrDesc
            RequiredValue    = $dbReqDesc
            Status           = $dbRowSt
        }
    }

    if ($caPortVal -ge 1 -and $caPortVal -le 65535 -and $res.PSObject.Properties['CentralAdminPortChecked'] -and [bool]$res.CentralAdminPortChecked) {
        $caFree = [bool]$res.CentralAdminPortFree
        $engineRows += [pscustomobject]@{
            RowKey           = "CentralAdminPort"
            TableKind        = "Engine"
            ManagedByApply   = "NONE"
            CompareSignature = "CAPORT=$caPortVal|FREE=$caFree"
            Badge            = "CA PORT"
            BadgeBg          = "#E0F2FE"
            BadgeFg          = "#0369A1"
            Parameter        = $(if ($isPl) { "Port TCP Centralnej Administracji" } else { "Central Administration TCP Port" })
            CurrentValue     = $(if ($caFree) {
                if ($isPl) { "TCP $caPortVal — wolny" } else { "TCP $caPortVal — available" }
            } else {
                if ($isPl) { "TCP $caPortVal — ZAJĘTY przez inną usługę!" } else { "TCP $caPortVal — IN USE by another service!" }
            })
            RequiredValue    = $(if ($isPl) { "Wolny port TCP (1024–32767)" } else { "Free TCP port (1024–32767)" })
            Status           = $(if ($caFree) { "OK" } else { "WARN" })
        }
    }

    # --- Build Account Rows (exclusively on SQL Server, from config/languages/*.json) ---
    $accountRows = @()
    $connLoginTag = if ($res.SqlConnected -and -not [string]::IsNullOrWhiteSpace([string]$res.SqlConnectedLogin)) {
        if ($isPl) { " (sesja SQL: $($res.SqlConnectedLogin))" } else { " (SQL session: $($res.SqlConnectedLogin))" }
    } else { "" }
    $loginStatusVal = if ($res.SqlConnected) {
        if ($res.SetupHasSqlLogin -and -not $res.SetupLoginDisabled) {
            "$([string]$t.SqlDiagValLoginActive)$connLoginTag"
        } elseif ($res.SetupHasSqlLogin -and $res.SetupLoginDisabled) {
            [string]$t.SqlDiagValLoginDisabled
        } else {
            "$([string]$t.SqlDiagValLoginMissing)$connLoginTag"
        }
    } elseif ($res.TcpReachable) {
        [string]$t.SqlDiagValLoginRejected
    } else {
        [string]$t.SqlDiagValNotConnected
    }

    $accountRows += [pscustomobject]@{
        RowKey           = "SetupLogin"
        TableKind        = "Account"
        ManagedByApply   = "GRANT_SETUP"
        CompareSignature = "CONN=$($res.SqlConnected)|HAS=$($res.SetupHasSqlLogin)|DIS=$($res.SetupLoginDisabled)"
        Badge            = "LOGIN"
        BadgeBg          = "#E0F2FE"
        BadgeFg          = "#0369A1"
        Account          = $res.SetupAccount
        CheckItem        = [string]$t.SqlDiagChkSetupLogin
        CurrentValue     = $loginStatusVal
        RequiredValue    = [string]$t.SqlDiagReqWinLogin
        Status           = $(if ($res.SetupHasSqlLogin -and -not $res.SetupLoginDisabled) { "OK" } else { "FAIL" })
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
        RowKey           = "SetupDbCreator"
        TableKind        = "Account"
        ManagedByApply   = "GRANT_SETUP"
        CompareSignature = "CONN=$($res.SqlConnected)|DBC=$($res.SetupIsDbCreator)|SA=$($res.SetupIsSysAdmin)"
        Badge            = [string]$t.SqlDiagBadgeRole
        BadgeBg          = "#EEF2FF"
        BadgeFg          = "#3730A3"
        Account          = $res.SetupAccount
        CheckItem        = [string]$t.SqlDiagChkSetupDbCreator
        CurrentValue     = $dbcVal
        RequiredValue    = [string]$t.SqlDiagReqDbCreator
        Status           = $(if ($res.SetupIsDbCreator) { "OK" } else { "FAIL" })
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
        RowKey           = "SetupSecAdmin"
        TableKind        = "Account"
        ManagedByApply   = "GRANT_SETUP"
        CompareSignature = "CONN=$($res.SqlConnected)|SEC=$($res.SetupIsSecurityAdmin)|SA=$($res.SetupIsSysAdmin)"
        Badge            = [string]$t.SqlDiagBadgeRole
        BadgeBg          = "#EEF2FF"
        BadgeFg          = "#3730A3"
        Account          = $res.SetupAccount
        CheckItem        = [string]$t.SqlDiagChkSetupSecAdmin
        CurrentValue     = $secVal
        RequiredValue    = [string]$t.SqlDiagReqSecAdmin
        Status           = $(if ($res.SetupIsSecurityAdmin) { "OK" } else { "FAIL" })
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
        RowKey           = "FarmLogin"
        TableKind        = "Account"
        ManagedByApply   = "NONE"
        CompareSignature = "ACC=$($res.FarmAccount)|HAS=$($res.FarmHasSqlLogin)|ROLES=$(@($res.FarmRoles) -join ',')"
        Badge            = [string]$t.SqlDiagBadgeFarm
        BadgeBg          = "#CCFBF1"
        BadgeFg          = "#0F766E"
        Account          = $farmAccDisp
        CheckItem        = [string]$t.SqlDiagChkFarmLogin
        CurrentValue     = $farmSqlVal
        RequiredValue    = "db_owner / SharePoint_Shell_Access"
        Status           = $(if ($res.FarmHasSqlLogin) { "OK" } else { "OK_AUTO" })
    }

    if ($farmOpVal -in @("Create", "Connect") -and (-not [string]::IsNullOrWhiteSpace($res.FarmAccount)) -and ($res.FarmAccount -notmatch '(?i)Network\s*Service')) {
        $winChecked = ($res.PSObject.Properties['FarmWindowsLogonChecked'] -and [bool]$res.FarmWindowsLogonChecked)
        $winOk      = ($res.PSObject.Properties['FarmWindowsLogonOk'] -and [bool]$res.FarmWindowsLogonOk)
        $winVal = if ($winChecked) {
            if ($winOk) {
                if ($isPl) { "OK — konto AD/Windows istnieje i hasło poprawne" } else { "OK — AD/Windows account exists & password valid" }
            } else {
                if ($isPl) { "Niepowodzenie logowania (konto jeszcze nie utworzone w AD lub błędne hasło)" } else { "Logon failed (account not yet created in AD or wrong password)" }
            }
        } else {
            if ($isPl) { "Nie sprawdzono (brak hasła w polu 'Hasło konta farmy')" } else { "Not tested (Farm Account password field is empty)" }
        }
        $winSt = if ($winChecked -and $winOk) { "OK" } elseif ($winChecked) { "WARN" } else { "CHECK" }
        $accountRows += [pscustomobject]@{
            RowKey           = "FarmWindowsLogon"
            TableKind        = "Account"
            ManagedByApply   = "NONE"
            CompareSignature = "WINLOGON=$($res.FarmAccount)|CHK=$winChecked|OK=$winOk"
            Badge            = "AD / WIN"
            BadgeBg          = "#FEF3C7"
            BadgeFg          = "#B45309"
            Account          = $res.FarmAccount
            CheckItem        = $(if ($isPl) { "Konto farmy — Logowanie AD / Windows" } else { "Farm Account — AD / Windows Logon" })
            CurrentValue     = $winVal
            RequiredValue    = $(if ($isPl) { "Istniejące konto domenowe + poprawne hasło (do PSConfig)" } else { "Existing domain account + valid password (for PSConfig)" })
            Status           = $winSt
        }
    }

    # --- Build Existing User Databases Rows (Tab 2: Owner + Inferred Farm/SharePoint Accounts) ---
    $databaseRows = @()
    if ($farmOpVal -eq "Connect" -and $res.SqlConnected -and (-not [string]::IsNullOrWhiteSpace($cfgDbVal))) {
        $hasTargetCfg = (@($userDbs | Where-Object { $_.DbName -ieq $cfgDbVal }).Count -gt 0)
        if (-not $hasTargetCfg) {
            $databaseRows += [pscustomobject]@{
                RowKey              = "DbMissing:$cfgDbVal"
                TableKind           = "Database"
                ManagedByApply      = "NONE"
                CompareSignature    = "MISSING_CFG=$cfgDbVal"
                Badge               = "CONFIG DB"
                BadgeBg             = "#FEE2E2"
                BadgeFg             = "#B91C1C"
                DbName              = $cfgDbVal
                OwnerName           = "-"
                FarmAccountsSummary = $(if ($isPl) { "Docelowa baza konfiguracyjna nie istnieje na tym serwerze SQL" } else { "Target configuration DB was not found on this SQL Server" })
                CompatSize          = "-"
                CreateDate          = "-"
                StateDesc           = "MISSING"
                CompatLevel         = 0
                SizeMB              = 0
                HasAccess           = $false
                IsSharePointDb      = $true
                DetectedKind        = "CONFIG_MISSING"
                DbOwners            = ""
                ShellAccess         = ""
                SpDataAccess        = ""
                AppPools            = ""
                OtherSpRoles        = ""
                IsTargetConflict    = $false
                IsTargetMatch       = $false
                CurrentValue        = $(if ($isPl) { "Brak na SQL" } else { "Not found on SQL" })
                RequiredValue       = $cfgDbVal
                Status              = "FAIL"
            }
        }
    }

    foreach ($db in $userDbs) {
        $kindUp = if ($db.DetectedKind) { ([string]$db.DetectedKind).ToUpper() } else { "OTHER" }
        $dbBadge = switch ($kindUp) {
            "CONFIG"  { "CONFIG DB" }
            "ADMIN"   { "ADMIN DB" }
            "CONTENT" { "CONTENT" }
            "SEARCH"  { "SEARCH" }
            "SERVICE" { "SVC DB" }
            default   { "SQL DB" }
        }
        $dbBadgeBg = switch ($kindUp) {
            "CONFIG"  { "#DBEAFE" }
            "ADMIN"   { "#E0E7FF" }
            "CONTENT" { "#CCFBF1" }
            "SEARCH"  { "#F3E8FF" }
            "SERVICE" { "#FEF3C7" }
            default   { "#F1F5F9" }
        }
        $dbBadgeFg = switch ($kindUp) {
            "CONFIG"  { "#1E40AF" }
            "ADMIN"   { "#3730A3" }
            "CONTENT" { "#0F766E" }
            "SEARCH"  { "#6B21A8" }
            "SERVICE" { "#B45309" }
            default   { "#334155" }
        }

        # Group inferred accounts by principal name so table cell stays clean and readable
        $acctRolesMap = [ordered]@{}
        $addAcctRole = {
            param([string]$Csv, [string]$RoleLabel)
            if ([string]::IsNullOrWhiteSpace($Csv)) { return }
            foreach ($tok in ($Csv -split ',')) {
                $pName = $tok.Trim()
                if ([string]::IsNullOrWhiteSpace($pName)) { continue }
                if (-not $acctRolesMap.Contains($pName)) {
                    $acctRolesMap[$pName] = New-Object 'System.Collections.Generic.List[string]'
                }
                if (-not $acctRolesMap[$pName].Contains($RoleLabel)) {
                    $acctRolesMap[$pName].Add($RoleLabel)
                }
            }
        }
        & $addAcctRole ([string]$db.DbOwners)     "db_owner"
        & $addAcctRole ([string]$db.ShellAccess)  "Shell"
        & $addAcctRole ([string]$db.SpDataAccess) "SPData"
        & $addAcctRole ([string]$db.AppPools)     "AppPool"

        $farmSummaryParts = New-Object 'System.Collections.Generic.List[string]'
        foreach ($pk in $acctRolesMap.Keys) {
            $rList = ($acctRolesMap[$pk] -join ', ')
            $farmSummaryParts.Add("$pk ($rList)")
        }
        $farmSummary = if (-not [bool]$db.HasAccess) {
            if ($isPl) { "- (brak dostępu do bazy — podaj sysadmin)" } else { "- (no DB access — provide sysadmin)" }
        } elseif ($farmSummaryParts.Count -gt 0) {
            ($farmSummaryParts -join " | ")
        } else {
            if ($isPl) { "Tylko właściciel (dbo)" } else { "Owner (dbo) only" }
        }

        $isMatchCfg = (-not [string]::IsNullOrWhiteSpace($cfgDbVal)) -and ($db.DbName -ieq $cfgDbVal)
        $isMatchAdm = (-not [string]::IsNullOrWhiteSpace($admDbVal)) -and ($db.DbName -ieq $admDbVal)
        $isConflict = ($farmOpVal -eq "Create") -and ($isMatchCfg -or $isMatchAdm)
        $isJoinTarget = ($farmOpVal -eq "Connect") -and $isMatchCfg

        $dbStatus = if ($isConflict) {
            "WARN"
        } elseif ($isJoinTarget) {
            "OK"
        } elseif ((-not [bool]$db.HasAccess) -and ($isMatchCfg -or $isMatchAdm)) {
            "CHECK"
        } else {
            "OK_OPT"
        }

        $sizeDisp = if ([double]$db.SizeMB -gt 0) {
            "$($db.CompatLevel)  |  $([Math]::Round([double]$db.SizeMB, 1)) MB"
        } else {
            "$($db.CompatLevel)"
        }

        $databaseRows += [pscustomobject]@{
            RowKey              = "Db:$($db.DbName)"
            TableKind           = "Database"
            ManagedByApply      = "NONE"
            CompareSignature    = "DB=$($db.DbName)|OWN=$($db.OwnerName)|COMPAT=$($db.CompatLevel)|ACC=$($db.HasAccess)|ROLES=$farmSummary"
            Badge               = $dbBadge
            BadgeBg             = $dbBadgeBg
            BadgeFg             = $dbBadgeFg
            DbName              = [string]$db.DbName
            OwnerName           = [string]$db.OwnerName
            FarmAccountsSummary = $farmSummary
            CompatSize          = $sizeDisp
            CreateDate          = [string]$db.CreateDate
            StateDesc           = [string]$db.StateDesc
            CompatLevel         = [int]$db.CompatLevel
            SizeMB              = [double]$db.SizeMB
            HasAccess           = [bool]$db.HasAccess
            IsSharePointDb      = [bool]$db.IsSharePointDb
            DetectedKind        = $kindUp
            DbOwners            = [string]$db.DbOwners
            ShellAccess         = [string]$db.ShellAccess
            SpDataAccess        = [string]$db.SpDataAccess
            AppPools            = [string]$db.AppPools
            OtherSpRoles        = [string]$db.OtherSpRoles
            IsTargetConflict    = $isConflict
            IsTargetMatch       = $isJoinTarget
            CurrentValue        = "$($db.OwnerName) | $farmSummary"
            RequiredValue       = ""
            Status              = $dbStatus
        }
    }

    return [pscustomobject]@{
        EngineRows   = $engineRows
        AccountRows  = $accountRows
        DatabaseRows = $databaseRows
    }
}

function Format-SPSqlDiagnosticRowToolTip {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Row,
        [Parameter(Mandatory = $true)]
        $ProbeResult,
        $PreApplyRow = $null,
        $PreApplyProbeResult = $null,
        [bool]$ApplyExecuted = $false,
        $LastApplyMeta = $null,
        [string]$Language = "en-US"
    )

    if (-not (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue)) {
        $catMod = Join-Path $(if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent $MyInvocation.MyCommand.Path }) "SPInstaller.Catalog.ps1"
        if (Test-Path -LiteralPath $catMod) { . $catMod }
    }

    $t = if (Get-Command Get-SPLanguageStrings -ErrorAction SilentlyContinue) {
        Get-SPLanguageStrings -Culture $Language
    } else { $null }
    $isPl = ($Language -like "pl*")

    $getStr = {
        param([string]$Key, [string]$FallbackEn, [string]$FallbackPl)
        if ($t -and $t.PSObject.Properties[$Key] -and -not [string]::IsNullOrWhiteSpace([string]$t.$Key)) {
            return [string]$t.$Key
        }
        if ($isPl) { return $FallbackPl }
        return $FallbackEn
    }

    $curStInfo = Get-SPSqlDiagnosticStatusInfo -Status $Row.Status -Language $Language
    $rowTitle = if ($Row.PSObject.Properties['Parameter'] -and $Row.Parameter) {
        [string]$Row.Parameter
    } elseif ($Row.PSObject.Properties['DbName'] -and $Row.DbName) {
        [string]$Row.DbName
    } elseif ($Row.PSObject.Properties['CheckItem'] -and $Row.CheckItem) {
        if ($Row.PSObject.Properties['Account'] -and $Row.Account) {
            "$($Row.CheckItem) ($($Row.Account))"
        } else {
            [string]$Row.CheckItem
        }
    } else {
        [string]$Row.RowKey
    }

    $edNorm = if ($ProbeResult.EditionCode) { ([string]$ProbeResult.EditionCode).Trim().ToUpper() } else { "SPF2013" }
    $modeNum = if ($ProbeResult.ModeNumber) { [string]$ProbeResult.ModeNumber } else { "1" }
    $reqCompat = if ($ProbeResult.RequiredModelCompatLevel) { [int]$ProbeResult.RequiredModelCompatLevel } else { 120 }
    $reqLegacyCe = [bool]$ProbeResult.LegacyCeRequired
    $reqPspoOff  = [bool]$ProbeResult.PspoRequiredOff
    $managed = if ($Row.PSObject.Properties['ManagedByApply']) { [string]$Row.ManagedByApply } else { "NONE" }

    # --- Change detection against PreApplyRow ---
    $wasChanged = $false
    $changeKind = "NOT_RUN"
    $preValDisp = ""
    $preStBadge = ""
    $preStatusCode = ""

    if ($ApplyExecuted) {
        if ($PreApplyRow) {
            $preStInfo = Get-SPSqlDiagnosticStatusInfo -Status $PreApplyRow.Status -Language $Language
            $preValDisp = [string]$PreApplyRow.CurrentValue
            $preStBadge = [string]$preStInfo.Text
            $preStatusCode = [string]$PreApplyRow.Status

            $wasUnreadableBefore = (($Row.RowKey -eq "LegacyCe" -and $PreApplyProbeResult -and [int]$PreApplyProbeResult.ModelLegacyCe -eq -1 -and [int]$ProbeResult.ModelLegacyCe -ne -1) -or
                                    ($Row.RowKey -eq "Pspo" -and $PreApplyProbeResult -and [int]$PreApplyProbeResult.ModelPspo -eq -1 -and [int]$ProbeResult.ModelPspo -ne -1))

            if ($wasUnreadableBefore) {
                $wasChanged = $false
                $changeKind = "NOW_VERIFIED"
            } elseif ($PreApplyRow.CompareSignature -ne $Row.CompareSignature) {
                $wasChanged = $true
                $changeKind = "CHANGED"
            } elseif ($managed -eq "NONE") {
                $wasChanged = $false
                $changeKind = "NOT_MANAGED"
            } else {
                $wasChanged = $false
                $changeKind = "UNCHANGED"
            }
        } else {
            $preStatusCode = "NONE"
            if ($PreApplyProbeResult -and (-not $PreApplyProbeResult.SqlConnected) -and $ProbeResult.SqlConnected) {
                $preValDisp = if ($isPl) { "Brak połączenia z SQL przed 'Zastosuj na SQL'" } else { "Not connected to SQL before 'Apply on SQL'" }
                $preStBadge = (Get-SPSqlDiagnosticStatusInfo -Status "FAIL" -Language $Language).Text
                $changeKind = if ($managed -eq "NONE") { "NOT_MANAGED" } else { "PRE_DISCONNECTED" }
            } else {
                $preValDisp = [string]$Row.CurrentValue
                $preStBadge = [string]$curStInfo.Text
                $changeKind = if ($managed -eq "NONE") { "NOT_MANAGED" } else { "UNCHANGED" }
            }
        }
    } else {
        $preValDisp = [string]$Row.CurrentValue
        $preStBadge = [string]$curStInfo.Text
        $preStatusCode = [string]$Row.Status
    }

    # --- Per-row description, Apply effect & possible values ---
    $descText = ""
    $applyHint = ""
    $possibleValues = @()
    $rowVerdictOverride = ""

    switch ($Row.RowKey) {
        "Topology" {
            if ($isPl) {
                $descText = "Sprawdza lokalizację serwera SQL (lokalny vs zdalny), adresy IPv4 oraz osiągalność portu TCP ($($ProbeResult.TargetPort))."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — zależy od sieci, zapory Windows Firewall i uruchomienia usługi SQL Server."
                $possibleValues = @(
                    "Ten sam serwer / Zdalny serwer z otwartym portem TCP $($ProbeResult.TargetPort) — ✓ OK",
                    "Lokalny serwer przed instalacją SQL (Tryb 2 lub 3) — ✓ OK (instalator zainstaluje lokalny SQL)",
                    "Brak odpowiedzi TCP (blokada Firewall, wyłączony TCP/IP lub zatrzymany SQL) — ✕ BRAK"
                )
            } else {
                $descText = "Checks whether SQL Server is local or remote, resolves IPv4 addresses, and tests TCP connectivity on port $($ProbeResult.TargetPort)."
                $applyHint = "Not modified by 'Apply on SQL' — depends on network routing, Windows Firewall, TCP/IP protocol, and SQL Server service state."
                $possibleValues = @(
                    "Same server / Remote server with TCP port $($ProbeResult.TargetPort) open — ✓ OK",
                    "Local server before SQL install (Mode 2 or 3) — ✓ OK (installer will deploy local SQL)",
                    "TCP unreachable (Firewall blocked, TCP/IP disabled, or SQL stopped) — ✕ FAIL"
                )
            }
        }
        "Alias" {
            $a64 = if ($ProbeResult.Alias64Value) { [string]$ProbeResult.Alias64Value } else { "-" }
            $a32 = if ($ProbeResult.Alias32Value) { [string]$ProbeResult.Alias32Value } else { "-" }
            if ($isPl) {
                $descText = "Sprawdza wpisy aliasu SQL Client (cliconfg.exe) w rejestrze 64-bit i 32-bit. Alias ułatwia przeniesienie baz SharePoint na inny serwer SQL bez przebudowy farmy."
                if ($ProbeResult.AliasName) { $descText += "`nWykryto w rejestrze: 64-bit = $a64 | 32-bit = $a32" }
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — to ustawienie po stronie hosta SharePoint (instalator tworzy alias automatycznie)."
                $possibleValues = @(
                    "Skonfigurowany alias 64-bit i 32-bit (DBMSSOCN,serwer[,port]) — ✓ OK (zalecane dla farmy)",
                    "Połączenie bezpośrednie bez aliasu (np. Tryb 2 Stand-alone) — ✓ OK",
                    "Brak wpisu 64-bit lub 32-bit dla podanego aliasu — ⚠ UWAGA (utwórz oba wpisy w cliconfg.exe)"
                )
            } else {
                $descText = "Verifies 64-bit and 32-bit SQL Client alias entries (cliconfg.exe) in Windows Registry. Using an alias allows migrating SharePoint databases to a new SQL host without rebuilding the farm."
                if ($ProbeResult.AliasName) { $descText += "`nDetected registry values: 64-bit = $a64 | 32-bit = $a32" }
                $applyHint = "Not modified by 'Apply on SQL' — client-side registry setting on the SharePoint server (configured automatically by the installer)."
                $possibleValues = @(
                    "Both 64-bit and 32-bit aliases configured (DBMSSOCN,server[,port]) — ✓ OK (farm best practice)",
                    "Direct connection without alias (e.g. Mode 2 Stand-alone) — ✓ OK",
                    "Missing 64-bit or 32-bit entry for specified alias — ⚠ WARN (configure both via cliconfg.exe)"
                )
            }
        }
        "Version" {
            if ($isPl) {
                $descText = "Weryfikuje wersję główną silnika SQL Server, poziom poprawek (SP/CU) oraz edycję (Standard, Enterprise, Developer, Evaluation, Express) pod kątem wymagań $edNorm (Tryb $modeNum)."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — wynika z zainstalowanej instancji SQL Server."
                $possibleValues = @(
                    "Wspierana wersja SQL + pełna edycja (Standard / Enterprise / Developer / Evaluation) — ✓ OK",
                    "SQL Server Express (limit bazy 10 GB) — dopuszczalny w SharePoint Foundation (Tryb 2/3); ⚠ UWAGA w SharePoint Server lub Trybie 1",
                    "Zbyt stara wersja SQL Server poniżej minimum dla $edNorm — ✕ BRAK"
                )
            } else {
                $descText = "Verifies SQL Server major version, service pack/CU level, and edition (Standard, Enterprise, Developer, Evaluation, Express) against $edNorm (Mode $modeNum) requirements."
                $applyHint = "Not modified by 'Apply on SQL' — determined by the installed SQL Server instance."
                $possibleValues = @(
                    "Supported SQL version + Full edition (Standard / Enterprise / Developer / Evaluation) — ✓ OK",
                    "SQL Server Express (10 GB DB cap) — allowed for SharePoint Foundation (Mode 2/3); ⚠ WARN for SharePoint Server or Mode 1",
                    "Unsupported / too-old SQL Server version for $edNorm — ✕ FAIL"
                )
            }
        }
        "ModelCompat" {
            $msdbLvl = if ($ProbeResult.MsdbCompatLevel) { [int]$ProbeResult.MsdbCompatLevel } else { 0 }
            if ($isPl) {
                $descText = "Poziom zgodności bazy wzorcowej [model]. Każda nowa baza tworzona przez SharePoint dziedziczy poziom zgodności z [model] (baza [msdb] celowo zachowuje natywny poziom: $msdbLvl)."
                $applyHint = "Ustawiane automatycznie na poziom $reqCompat przez 'Zastosuj na SQL' (gdy zaznaczona opcja optymalizacji SQL i konto ma sysadmin)."
                $possibleValues = @(
                    "100 (SQL 2008/R2) — wymagane dla SharePoint 2010",
                    "110 (SQL 2012) / 120 (SQL 2014) — docelowo 120 dla SharePoint 2013",
                    "130 (SQL 2016) — docelowo dla SharePoint 2016",
                    "140 (SQL 2017) / 150 (SQL 2019) / 160 (SQL 2022) — docelowo 150/160 dla SharePoint 2019 / SE",
                    "170 (SQL 2025) — zbyt wysoki dla starszych edycji SharePoint (⚠ UWAGA; obniż [model] do $reqCompat)"
                )
            } else {
                $descText = "Compatibility level of the [model] template database. Every new database created by SharePoint inherits [model]'s compatibility level ([msdb] intentionally remains at native level: $msdbLvl)."
                $applyHint = "Set automatically to level $reqCompat by 'Apply on SQL' (when SQL optimization is checked and login has sysadmin)."
                $possibleValues = @(
                    "100 (SQL 2008/R2) — required for SharePoint 2010",
                    "110 (SQL 2012) / 120 (SQL 2014) — target 120 for SharePoint 2013",
                    "130 (SQL 2016) — target for SharePoint 2016",
                    "140 (SQL 2017) / 150 (SQL 2019) / 160 (SQL 2022) — target 150/160 for SharePoint 2019 / SE",
                    "170 (SQL 2025) — too high for older SharePoint editions (⚠ WARN; lower [model] to $reqCompat)"
                )
            }
        }
        "LegacyCe" {
            $ceTarget = if ($reqLegacyCe) { "ON (1)" } else { "OFF (0)" }
            if ($isPl) {
                $descText = "Konfiguracja bazy [model] (SQL 2016+) określająca, czy nowe bazy SharePoint używają klasycznego estymatora kardynalności (v70) czy nowego (v120+)."
                $applyHint = "Ustawiane automatycznie na $ceTarget na bazie [model] przez 'Zastosuj na SQL' (gdy zaznaczona opcja optymalizacji SQL i konto ma sysadmin)."
                $possibleValues = @(
                    "ON (1) — Legacy CE v70: wymagane dla SP 2010 / SP 2013 na SQL 2016+ (zapobiega regresjom planów zapytań)",
                    "OFF (0) — Modern CE v120+: domyślne na SQL 2016+; zalecane dla SP 2016 / SP 2019 / SP SE",
                    "- (brak dostępu do [model]) — ? SPRAWDŹ (bieżący login nie ma roli sysadmin; podaj login sysadmin poniżej)"
                )
            } else {
                $descText = "Database-scoped setting on [model] (SQL 2016+) controlling whether new SharePoint databases use Legacy Cardinality Estimation (v70) or Modern CE (v120+)."
                $applyHint = "Set automatically to $ceTarget on [model] by 'Apply on SQL' (when SQL optimization is checked and login has sysadmin)."
                $possibleValues = @(
                    "ON (1) — Legacy CE v70: required for SP 2010 / SP 2013 on SQL 2016+ (prevents severe query plan regressions)",
                    "OFF (0) — Modern CE v120+: SQL 2016+ default; recommended for SP 2016 / SP 2019 / SP SE",
                    "- (no access to [model]) — ? CHECK (current login lacks sysadmin; provide sysadmin credentials below)"
                )
            }
        }
        "Pspo" {
            if ($isPl) {
                $descText = "Konfiguracja bazy [model] (SQL 2022+) generująca wiele planów wykonania dla zapytań wrażliwych na parametry (Parameter Sensitive Plan Optimization)."
                $applyHint = if ($reqPspoOff) {
                    "Ustawiane automatycznie na OFF (0) na bazie [model] przez 'Zastosuj na SQL' dla $edNorm (gdy zaznaczona optymalizacja SQL i konto ma sysadmin)."
                } else {
                    "Niezmieniane przez 'Zastosuj na SQL' dla $edNorm — obie wartości OFF (0) i ON (1) są wspierane."
                }
                $possibleValues = @(
                    "OFF (0) — wymagane dla SP 2010 / 2013 / 2016 na SQL 2022+ (stabilność planów); wspierane także w SP 2019 / SE",
                    "ON (1) — domyślne na SQL 2022+; ✓ OK dla SP 2019 / SE, ⚠ UWAGA dla SP 2010 / 2013 / 2016",
                    "- (brak dostępu do [model]) — ? SPRAWDŹ (wymagane konto sysadmin do odczytu z bazy [model])"
                )
            } else {
                $descText = "Database-scoped configuration on [model] (SQL 2022+) that caches multiple execution plans for parameter-sensitive queries."
                $applyHint = if ($reqPspoOff) {
                    "Set automatically to OFF (0) on [model] by 'Apply on SQL' for $edNorm (when SQL optimization is checked and login has sysadmin)."
                } else {
                    "Not modified by 'Apply on SQL' for $edNorm — both OFF (0) and ON (1) are supported."
                }
                $possibleValues = @(
                    "OFF (0) — required for SP 2010 / 2013 / 2016 on SQL 2022+ (plan stability); also supported on SP 2019 / SE",
                    "ON (1) — SQL 2022+ default; ✓ OK for SP 2019 / SE, ⚠ WARN for SP 2010 / 2013 / 2016",
                    "- (no access to [model]) — ? CHECK (requires sysadmin credentials to read [model])"
                )
            }
        }
        "MaxDop" {
            if ($isPl) {
                $descText = "Maksymalna liczba rdzeni CPU używanych równolegle przez pojedyncze zapytanie SQL. Microsoft wymaga MAXDOP = 1 dla wszystkich wersji SharePoint (zapobiega blokadom i oczekiwaniom CXPACKET)."
                $applyHint = "Ustawiane automatycznie na 1 (sp_configure 'max degree of parallelism', 1) przez 'Zastosuj na SQL' (gdy zaznaczona optymalizacja SQL i konto ma sysadmin)."
                $possibleValues = @(
                    "1 — ✓ OK (wymagane dla SharePoint — jednowątkowe wykonywanie zapytań)",
                    "0 — ⚠ UWAGA (domyślne ustawienie SQL — wszystkie rdzenie CPU, niewspierane dla SharePoint)",
                    "2..N — ⚠ UWAGA (częściowe zrównoleglanie — również niewspierane dla SharePoint)"
                )
            } else {
                $descText = "Maximum number of CPU cores SQL Server may use for a single query. Microsoft requires MAXDOP = 1 for all SharePoint versions to prevent CXPACKET waits and deadlocks."
                $applyHint = "Set automatically to 1 (sp_configure 'max degree of parallelism', 1) by 'Apply on SQL' (when SQL optimization is checked and login has sysadmin)."
                $possibleValues = @(
                    "1 — ✓ OK (mandatory for SharePoint — single-threaded query execution)",
                    "0 — ⚠ WARN (SQL Server default — unlimited CPU cores, unsupported for SharePoint)",
                    "2..N — ⚠ WARN (limited parallelism — also unsupported for SharePoint)"
                )
            }
        }
        "CostClr" {
            if ($isPl) {
                $descText = "Sprawdza dwa ustawienia instancji SQL: próg kosztu zrównoleglania (cost threshold for parallelism >= 25) oraz obsługę SQL CLR (clr enabled = 1, wymaganą przez komponenty SharePoint)."
                $applyHint = "Przez 'Zastosuj na SQL' ustawiane na cost threshold = 25 (tylko jeśli < 25; wyższe wartości są zachowywane) oraz clr enabled = 1 (wymaga sysadmin)."
                $possibleValues = @(
                    "Cost Threshold: 5 (domyślne SQL — ⚠ UWAGA), 25..50+ (✓ OK — zalecana wartość; przy MAXDOP=1 zapytania i tak idą jednowątkowo)",
                    "clr enabled = 1 — ✓ OK (włączone — wymagane dla procedur CLR SharePoint)",
                    "clr enabled = 0 — ⚠ UWAGA (wyłączone — wartość domyślna świeżej instalacji SQL)"
                )
            } else {
                $descText = "Checks two SQL Server instance options: cost threshold for parallelism (>= 25) and SQL CLR integration (clr enabled = 1, required by SharePoint features)."
                $applyHint = "Set by 'Apply on SQL' to cost threshold = 25 (only if currently < 25; higher values are kept) and clr enabled = 1 (requires sysadmin)."
                $possibleValues = @(
                    "Cost Threshold: 5 (SQL default — ⚠ WARN), 25..50+ (✓ OK — best practice; with MAXDOP=1 queries still execute serially)",
                    "clr enabled = 1 — ✓ OK (enabled — required for SharePoint CLR routines)",
                    "clr enabled = 0 — ⚠ WARN (disabled — default on a fresh SQL installation)"
                )
            }
        }
        "CollationFullText" {
            if ($isPl) {
                $descText = "Sprawdza sortowanie (Collation) instancji SQL Server oraz obecność komponentu Full-Text Search."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — oba parametry wybiera się w instalatorze SQL Server (zmiana collation instancji wymaga jej przebudowy)."
                $possibleValues = @(
                    "Latin1_General_CI_AS_KS_WS lub Latin1_General_100_CI_AS_KS_WS + Full-Text OK — ✓ OK (pełna zgodność z bazami SharePoint i TempDB)",
                    "Inne collation instancji (np. SQL_Latin1_General_CP1_CI_AS, Polish_CI_AS) — ⚠ UWAGA (SharePoint i tak tworzy własne bazy z Latin1_General_CI_AS_KS_WS, zwykle działa)",
                    "Full-Text: BRAK — ⚠ UWAGA (doinstaluj funkcję Full-Text Search przez instalator SQL Server)"
                )
            } else {
                $descText = "Checks SQL Server instance collation and whether the Full-Text Search feature is installed."
                $applyHint = "Not modified by 'Apply on SQL' — both are configured during SQL Server Setup (changing instance collation requires rebuilding SQL Server)."
                $possibleValues = @(
                    "Latin1_General_CI_AS_KS_WS or Latin1_General_100_CI_AS_KS_WS + Full-Text OK — ✓ OK (matches SharePoint DBs and prevents TempDB conflicts)",
                    "Other instance collation (e.g. SQL_Latin1_General_CP1_CI_AS) — ⚠ WARN (SharePoint still creates its own DBs with Latin1_General_CI_AS_KS_WS, usually works)",
                    "Full-Text: MISSING — ⚠ WARN (add Full-Text Search feature via SQL Server Setup)"
                )
            }
        }
        "RamTempDb" {
            $ramCapped = ($ProbeResult.MaxServerMemoryMB -lt 2147483647 -and $ProbeResult.MaxServerMemoryMB -gt 0)
            $tempDbOk  = ($ProbeResult.TempDbFileCount -ge 2)
            if ($isPl) {
                $descText = "Limit pamięci RAM dla SQL Server (max/min server memory) oraz liczba plików danych bazy TempDB."
                if (-not $ramCapped -or -not $tempDbOk) {
                    $rowVerdictOverride = "✓ OK (opc.) — Ustawienie jest akceptowalne i NIE wymaga zmiany do instalacji SharePoint; ustawienie limitu RAM i plików TempDB to opcjonalna optymalizacja wydajności."
                }
                $applyHint = "Celowo NIEZMIENIANE przez 'Zastosuj na SQL' (aby nie zakłócić innych baz na zdalnym SQL). W Trybie 2 i 3 instalator automatycznie ustawia limit RAM i symetryczne pliki TempDB w kroku optymalizacji SQL (sql-optimize)."
                $possibleValues = @(
                    "Max RAM = 2147483647 MB (domyślne bez limitu) — ✓ OK (opc.): działa, ale na serwerze współdzielonym z SharePoint SQL może zająć większość RAM",
                    "Max RAM < 2147483647 MB (np. 4096–16384 MB) — ✓ OK (zalecane ok. 50–65% RAM, zostawiając min. 2–4 GB dla OS i SharePoint)",
                    "TempDB: 1 plik — ✓ OK (opc.) (możliwa rywalizacja pod obciążeniem); 2–8 równych plików — ✓ OK (zalecane do liczby rdzeni CPU, maks. 8)"
                )
            } else {
                $descText = "SQL Server memory limits (max/min server memory) and the number of TempDB data files."
                if (-not $ramCapped -or -not $tempDbOk) {
                    $rowVerdictOverride = "✓ OK (opt.) — Acceptable as-is and does NOT need to be changed to install SharePoint; setting a RAM cap and extra TempDB files is optional performance tuning."
                }
                $applyHint = "Intentionally NOT modified by 'Apply on SQL' (avoids disrupting other workloads on remote/shared SQL). In Modes 2 & 3, the installer configures both RAM limit and symmetrical TempDB files automatically during the sql-optimize step."
                $possibleValues = @(
                    "Max RAM = 2147483647 MB (SQL default, unlimited) — ✓ OK (opt.): works as-is, though on a shared host SQL can starve SharePoint/OS RAM",
                    "Max RAM < 2147483647 MB (e.g. 4096–16384 MB) — ✓ OK (recommended ~50–65% of RAM, reserving >= 2–4 GB for Windows & SharePoint)",
                    "TempDB: 1 file — ✓ OK (opt.) (allocation contention under load); 2–8 equal-sized files — ✓ OK (recommended up to CPU count, max 8)"
                )
            }
        }
        "LocalSqlService" {
            if ($isPl) {
                $descText = "Stan lokalnych usług SQL Server (MSSQL`$SHAREPOINT, MSSQLSERVER, SQLBrowser) na bieżącym serwerze."
                if ($modeNum -in @("2", "3")) {
                    $rowVerdictOverride = "✓ OK (auto) — Brak lokalnego SQL jest normalny przed instalacją w Trybie $modeNum; instalator zainstaluje i skonfiguruje SQL automatycznie."
                }
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — wymaga już zainstalowanej i uruchomionej usługi SQL Server."
                $possibleValues = @(
                    "Brak zainstalowanych usług SQL w Trybie 2 lub 3 — ✓ OK (auto) (zostanie zainstalowane automatycznie)",
                    "Usługa Running — gotowa do połączenia (sprawdź port TCP i uprawnienia logowania)",
                    "Usługa Stopped lub brak w Trybie 1 (Complete) — ✕ BRAK (uruchom usługę lub wskaż zewnętrzny SQL)"
                )
            } else {
                $descText = "State of local Windows SQL Server services (MSSQL`$SHAREPOINT, MSSQLSERVER, SQLBrowser) on this host."
                if ($modeNum -in @("2", "3")) {
                    $rowVerdictOverride = "✓ OK (auto) — Not having local SQL installed yet is expected in Mode $modeNum; the installer will deploy and configure it automatically."
                }
                $applyHint = "Not modified by 'Apply on SQL' — requires an already-installed, running SQL Server service."
                $possibleValues = @(
                    "No local SQL services yet in Mode 2 or 3 — ✓ OK (auto) (installed automatically by sp-installer)",
                    "Service Running — ready for connection (verify TCP port and login rights)",
                    "Service Stopped or missing in Mode 1 (Complete) — ✕ FAIL (start service or point to remote SQL)"
                )
            }
        }
        "EngineConnection" {
            if ($isPl) {
                $descText = "Test połączenia ADO.NET ze zdalnym silnikiem SQL Server."
                $applyHint = if ($ProbeResult.TcpReachable) {
                    "Port TCP odpowiada, ale odrzucono logowanie. Wpisz poniżej konto SQL z rolą sysadmin i kliknij 'Zastosuj na SQL', aby utworzyć login dla konta instalacyjnego."
                } else {
                    "Niezmieniane przez 'Zastosuj na SQL' — najpierw udrożnij połączenie TCP/Firewall i uruchom SQL Server."
                }
                $possibleValues = @(
                    "Połączenie ADO.NET nawiązane — ✓ OK (pojawi się pełna lista parametrów silnika SQL)",
                    "Port TCP otwarty, ale odrzucono login — ✕ BRAK (utwórz login przez 'Zastosuj na SQL' podając dane sysadmina)",
                    "Brak odpowiedzi na porcie TCP — ✕ BRAK (zapora sieciowa, błędny host/instancja lub zatrzymany SQL)"
                )
            } else {
                $descText = "ADO.NET connectivity test to the remote SQL Server instance."
                $applyHint = if ($ProbeResult.TcpReachable) {
                    "TCP port is reachable, but authentication was rejected. Enter SQL sysadmin credentials below and click 'Apply on SQL' to create the Setup Account login."
                } else {
                    "Not modified by 'Apply on SQL' — fix network/firewall connectivity and ensure SQL Server is running first."
                }
                $possibleValues = @(
                    "ADO.NET connected — ✓ OK (displays full SQL engine parameter list)",
                    "TCP open, login rejected — ✕ FAIL (enter SQL sysadmin credentials below and click 'Apply on SQL')",
                    "No response on TCP port — ✕ FAIL (firewall blocked, wrong host/instance, or SQL stopped)"
                )
            }
        }
        "SetupLogin" {
            if ($isPl) {
                $descText = "Weryfikuje, czy konto instalacyjne Windows ($($ProbeResult.SetupAccount)) posiada aktywny login na serwerze SQL (uprawnienie CONNECT SQL)."
                $applyHint = "Tworzone i włączane automatycznie (CREATE / ALTER LOGIN ... ENABLE) przez 'Zastosuj na SQL' (gdy zaznaczone 'Dodaj konto...' i konto admina ma sysadmin lub securityadmin)."
                $possibleValues = @(
                    "Aktywny (CONNECT SQL) — ✓ OK",
                    "Konto wyłączone (DISABLED) — ✕ BRAK (wymaga ALTER LOGIN ... ENABLE)",
                    "Brak loginu / Odrzucona autoryzacja — ✕ BRAK (wymaga utworzenia loginu Windows na SQL)"
                )
            } else {
                $descText = "Checks whether the Windows Setup Account ($($ProbeResult.SetupAccount)) has an active login on SQL Server (CONNECT SQL)."
                $applyHint = "Created and/or enabled automatically (CREATE / ALTER LOGIN ... ENABLE) by 'Apply on SQL' (when 'Grant account' is checked and admin has sysadmin or securityadmin)."
                $possibleValues = @(
                    "Active (CONNECT SQL) — ✓ OK",
                    "Login disabled (DISABLED) — ✕ FAIL (requires ALTER LOGIN ... ENABLE)",
                    "Missing login / Authentication rejected — ✕ FAIL (requires creating Windows login on SQL)"
                )
            }
        }
        "SetupDbCreator" {
            if ($isPl) {
                $descText = "Rola serwera [dbcreator] dla konta instalacyjnego ($($ProbeResult.SetupAccount)) jest wymagana przez SharePoint do tworzenia baz SharePoint_Config, AdminContent, Content i baz usług."
                $applyHint = "Nadawana automatycznie (ALTER SERVER ROLE [dbcreator] ADD MEMBER) przez 'Zastosuj na SQL' (gdy zaznaczone 'Dodaj konto...' i admin ma sysadmin/securityadmin)."
                $possibleValues = @(
                    "Nadana [dbcreator] — ✓ OK (zalecane minimalne uprawnienia)",
                    "Nadana (oraz sysadmin) — ✓ OK (rola sysadmin zawiera dbcreator)",
                    "Brak roli — ✕ BRAK (tworzenie farmy SharePoint zakończy się błędem)"
                )
            } else {
                $descText = "The [dbcreator] fixed server role for the Setup Account ($($ProbeResult.SetupAccount)) is required by SharePoint to create SharePoint_Config, AdminContent, content, and service DBs."
                $applyHint = "Granted automatically (ALTER SERVER ROLE [dbcreator] ADD MEMBER) by 'Apply on SQL' (when 'Grant account' is checked and admin has sysadmin/securityadmin)."
                $possibleValues = @(
                    "Granted [dbcreator] — ✓ OK (recommended least privilege)",
                    "Granted (plus sysadmin) — ✓ OK (sysadmin implicitly includes dbcreator)",
                    "Missing role — ✕ FAIL (SharePoint farm creation will fail)"
                )
            }
        }
        "SetupSecAdmin" {
            if ($isPl) {
                $descText = "Rola serwera [securityadmin] dla konta instalacyjnego ($($ProbeResult.SetupAccount)) pozwala kreatorowi SharePoint tworzyć loginy i nadawać uprawnienia kontom farmy oraz pul aplikacji."
                $applyHint = "Nadawana automatycznie (ALTER SERVER ROLE [securityadmin] ADD MEMBER) przez 'Zastosuj na SQL' (gdy zaznaczone 'Dodaj konto...' i admin ma sysadmin/securityadmin)."
                $possibleValues = @(
                    "Nadana [securityadmin] — ✓ OK (zalecane minimalne uprawnienia)",
                    "Nadana (oraz sysadmin) — ✓ OK (rola sysadmin zawiera securityadmin)",
                    "Brak roli — ✕ BRAK (kreator PSConfig nie będzie mógł nadać uprawnień kontu farmy)"
                )
            } else {
                $descText = "The [securityadmin] fixed server role for the Setup Account ($($ProbeResult.SetupAccount)) allows SharePoint Setup/PSConfig to provision SQL logins and permissions for farm and app pool accounts."
                $applyHint = "Granted automatically (ALTER SERVER ROLE [securityadmin] ADD MEMBER) by 'Apply on SQL' (when 'Grant account' is checked and admin has sysadmin/securityadmin)."
                $possibleValues = @(
                    "Granted [securityadmin] — ✓ OK (recommended least privilege)",
                    "Granted (plus sysadmin) — ✓ OK (sysadmin implicitly includes securityadmin)",
                    "Missing role — ✕ FAIL (PSConfig cannot grant permissions to the Farm Account)"
                )
            }
        }
        "FarmLogin" {
            if ($isPl) {
                $descText = "Konto usługowe farmy SharePoint (Database Access Account) dla bazy konfiguracyjnej, Centralnej Administracji i usługi Timer."
                if (-not $ProbeResult.FarmHasSqlLogin) {
                    $rowVerdictOverride = "✓ OK (auto) — Ustawienie jest w porządku i NIE wymaga ręcznej zmiany; kreator konfiguracji SharePoint (PSConfig) tworzy ten login i nadaje role db_owner / SharePoint_Shell_Access automatycznie."
                }
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — zgodnie z zasadą najmniejszych uprawnień Microsoft, login konta farmy (rola public na serwerze + db_owner na bazach farmy) tworzy automatycznie sam SharePoint (PSConfig)."
                $possibleValues = @(
                    "Brak na SQL — ✓ OK (auto) (zalecany stan przed utworzeniem farmy; kreator SP utworzy login automatycznie)",
                    "Utworzony na SQL (Role: public) — ✓ OK (minimalne uprawnienia na istniejącej farmie; PSConfig dodaje db_owner i SharePoint_Shell_Access na bazach farmy)",
                    "Utworzony na SQL (Role: dbcreator / securityadmin / sysadmin) — ⚠ (w produkcji konto farmy nie powinno posiadać ról serwerowych)",
                    "Nie wskazano — ✓ OK (auto) (normalne w Trybie 2 Stand-alone lub przed konfiguracją konta farmy)"
                )
            } else {
                $descText = "SharePoint Farm Service Account (Database Access Account) used by Central Administration, the configuration DB, and the Timer service."
                if (-not $ProbeResult.FarmHasSqlLogin) {
                    $rowVerdictOverride = "✓ OK (auto) — OK as-is and requires NO manual change; SharePoint Configuration Wizard (PSConfig) automatically creates this login and assigns db_owner / SharePoint_Shell_Access."
                }
                $applyHint = "Not modified by 'Apply on SQL' — per Microsoft least-privilege guidelines, SharePoint (PSConfig) automatically creates the Farm Account SQL login (public server role + db_owner on farm DBs)."
                $possibleValues = @(
                    "Not created yet — ✓ OK (auto) (recommended state before farm creation; SP wizard creates it automatically)",
                    "Created on SQL (Roles: public) — ✓ OK (least privilege on an existing farm; PSConfig grants db_owner & SharePoint_Shell_Access on farm DBs)",
                    "Created on SQL (Roles: dbcreator / securityadmin / sysadmin) — ⚠ (in production the Farm Account should not hold server-level roles)",
                    "Not specified — ✓ OK (auto) (normal in Mode 2 Stand-alone or before selecting a farm account)"
                )
            }
        }
        "TargetFarmDbs" {
            if ($isPl) {
                $descText = "Sprawdza istnienie docelowej bazy konfiguracyjnej i bazy administracyjnej na serwerze SQL względem wybranej operacji (Utwórz nową farmę vs Dołącz do istniejącej farmy). Pełna lista baz wraz z właścicielami i wykrytymi kontami farmy znajduje się w zakładce '2. Bazy na SQL'."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — nazwy baz zmienisz w Kreatorze Konfiguracji Farmy (a osierocone bazy usuniesz w zakładce 4 Kreatora)."
                $possibleValues = @(
                    "Nowa farma (Create): nazwy ConfigDB i AdminContentDB wolne — ✓ OK",
                    "Nowa farma (Create): baza o tej nazwie już istnieje — ⚠ UWAGA (zmień nazwę/prefiks albo usuń starą bazę)",
                    "Dołączanie do farmy (Connect): baza ConfigDB znaleziona — ✓ OK (sprawdź właściciela i konto farmy w zakładce '2. Bazy na SQL')",
                    "Dołączanie do farmy (Connect): brak ConfigDB — ✕ BRAK (sprawdź nazwę bazy i serwer SQL)"
                )
            } else {
                $descText = "Checks whether the target Configuration DB and Admin Content DB already exist on SQL Server relative to the selected farm operation (Create New Farm vs Join Existing Farm). See tab '2. Existing Databases' for owners and inferred farm accounts."
                $applyHint = "Not modified by 'Apply on SQL' — adjust DB names in the Farm Configuration Wizard (or clean orphaned DBs in Wizard Tab 4)."
                $possibleValues = @(
                    "Create New Farm: target ConfigDB & AdminContentDB names are free — ✓ OK",
                    "Create New Farm: DB name already exists on SQL — ⚠ WARN (pick another name/prefix or drop orphan DB)",
                    "Join Existing Farm (Connect): ConfigDB found — ✓ OK (check owner & farm accounts on tab '2. Existing Databases')",
                    "Join Existing Farm (Connect): ConfigDB missing — ✕ FAIL (verify DB name and SQL instance)"
                )
            }
        }
        "CentralAdminPort" {
            if ($isPl) {
                $descText = "Weryfikuje, czy wybrany port TCP witryny SharePoint Central Administration nie jest zajęty przez inną witrynę IIS lub usługę na tym serwerze."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — jeśli port jest zajęty, wybierz inny numer portu w Kreatorze Konfiguracji Farmy."
                $possibleValues = @(
                    "Port wolny (1024–32767) — ✓ OK",
                    "Port zajęty przez inną aplikację/IIS — ⚠ UWAGA (wybierz inny numer portu, aby uniknąć konfliktu wiązania IIS)"
                )
            } else {
                $descText = "Checks whether the chosen SharePoint Central Administration TCP port is currently free on this server."
                $applyHint = "Not modified by 'Apply on SQL' — if in use, choose a different port number in the Farm Configuration Wizard."
                $possibleValues = @(
                    "Port available (1024–32767) — ✓ OK",
                    "Port already in use — ⚠ WARN (pick another port to avoid IIS binding conflicts)"
                )
            }
        }
        "FarmWindowsLogon" {
            if ($isPl) {
                $descText = "Testuje logowanie Windows/AD (LogonUser) dla konta wpisanego jako Konto Farmy ($($ProbeResult.FarmAccount)). Ten test jest NIEZALEŻNY od połączenia z SQL Server — połączenie z SQL w tym oknie wykonuje konto instalacyjne ($($ProbeResult.SetupAccount))."
                $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — konto farmy tworzy się w Active Directory (np. przyciskiem 'Konta & Kerberos' w sp-installer lub w ADUC)."
                $possibleValues = @(
                    "Konto istnieje w AD i hasło poprawne — ✓ OK (gotowe do uruchomienia PSConfig)",
                    "Niepowodzenie logowania — ⚠ UWAGA (konto nie zostało jeszcze utworzone w AD albo wpisano błędne hasło; samo połączenie SQL kontem instalacyjnym może być w tym czasie ✓ OK)",
                    "Nie sprawdzono — ? SPRAWDŹ (wpisz hasło konta farmy w Kreatorze, aby przetestować logowanie)"
                )
            } else {
                $descText = "Tests Windows/AD logon (LogonUser) for the Farm Account ($($ProbeResult.FarmAccount)). This check is SEPARATE from the SQL Server connection — SQL diagnostics connect using the Setup Account ($($ProbeResult.SetupAccount))."
                $applyHint = "Not modified by 'Apply on SQL' — create the Farm Account in Active Directory (via 'Accounts & Kerberos' in sp-installer or ADUC)."
                $possibleValues = @(
                    "Account exists in AD & password valid — ✓ OK (ready for PSConfig)",
                    "Logon failed — ⚠ WARN (account not yet created in AD or wrong password; SQL connection as Setup Account may still be ✓ OK)",
                    "Not tested — ? CHECK (enter Farm Account password in the Wizard to verify logon)"
                )
            }
        }
        default {
            if ($Row.PSObject.Properties['TableKind'] -and $Row.TableKind -eq "Database") {
                $ownDisp = if ($Row.OwnerName) { [string]$Row.OwnerName } else { "-" }
                $compatDisp = if ($Row.CompatLevel -gt 0) { Get-SPSqlCompatibilityName -Level ([int]$Row.CompatLevel) } else { "-" }
                $szDisp = if ([double]$Row.SizeMB -gt 0) { "$([Math]::Round([double]$Row.SizeMB, 1)) MB" } else { "-" }
                $cDateDisp = if ($Row.CreateDate) { [string]$Row.CreateDate } else { "-" }
                $stDescDisp = if ($Row.StateDesc) { [string]$Row.StateDesc } else { "-" }

                if ($Row.DetectedKind -eq "CONFIG_MISSING") {
                    if ($isPl) {
                        $rowVerdictOverride = "✕ BRAK — Wybrano dołączanie do farmy (Connect), ale baza konfiguracyjna '$($Row.DbName)' nie istnieje na tym serwerze SQL."
                        $descText = "Sprawdź poniżej inne wykryte bazy CONFIG DB (oraz ich właścicieli i konta farmy) albo zweryfikuj nazwę bazy konfiguracyjnej i serwer SQL."
                        $applyHint = "Niezmieniane przez 'Zastosuj na SQL' — popraw nazwę bazy konfiguracyjnej lub wybierz tworzenie nowej farmy."
                    } else {
                        $rowVerdictOverride = "✕ FAIL — Join Existing Farm (Connect) is selected, but Configuration DB '$($Row.DbName)' was not found on this SQL Server."
                        $descText = "Check other CONFIG DB entries below (along with their owners and inferred farm accounts) or verify the target database name and SQL instance."
                        $applyHint = "Not modified by 'Apply on SQL' — correct the Configuration DB name or switch to Create New Farm."
                    }
                } else {
                    if ($isPl) {
                        if ($Row.IsTargetConflict) {
                            $rowVerdictOverride = "⚠ UWAGA — Konflikt nazwy! Wybrano utworzenie nowej farmy, a baza '$($Row.DbName)' już istnieje na tym serwerze SQL."
                        } elseif ($Row.IsTargetMatch) {
                            $rowVerdictOverride = "✓ OK — Znaleziono docelową bazę konfiguracyjną do dołączenia do farmy."
                        } else {
                            $rowVerdictOverride = "✓ OK (opc.) — Istniejąca baza na tym serwerze SQL (informacyjnie — nie blokuje instalacji, o ile nowa farma używa innych nazw baz)."
                        }
                        $sbDb = New-Object System.Text.StringBuilder
                        $null = $sbDb.AppendLine("Właściciel bazy (owner_sid / konto instalacyjne): $ownDisp")
                        $null = $sbDb.AppendLine("Poziom zgodności: $compatDisp  |  Rozmiar: $szDisp  |  Stan: $stDescDisp")
                        $null = $sbDb.AppendLine("Data utworzenia: $cDateDisp")
                        $null = $sbDb.AppendLine("")
                        if ([bool]$Row.HasAccess) {
                            $null = $sbDb.AppendLine("Wykryte konta na podstawie ról w bazie:")
                            $null = $sbDb.AppendLine("• db_owner (zwykle konto farmy): $(if ($Row.DbOwners) { $Row.DbOwners } else { '(tylko dbo)' })")
                            $null = $sbDb.AppendLine("• SharePoint_Shell_Access: $(if ($Row.ShellAccess) { $Row.ShellAccess } else { '-' })")
                            $null = $sbDb.AppendLine("• SPDataAccess: $(if ($Row.SpDataAccess) { $Row.SpDataAccess } else { '-' })")
                            $null = $sbDb.AppendLine("• WSS_Content_Application_Pools: $(if ($Row.AppPools) { $Row.AppPools } else { '-' })")
                            if ($Row.OtherSpRoles) { $null = $sbDb.AppendLine("• Inne role SP: $($Row.OtherSpRoles)") }
                        } else {
                            $null = $sbDb.AppendLine("Role wewnętrzne bazy: brak dostępu bieżącego konta ($($ProbeResult.SetupAccount)) do tej bazy — wpisz poniżej konto z rolą sysadmin i kliknij 'Odśwież test SQL', aby odczytać przypisane konta farmy.")
                        }
                        $descText = $sbDb.ToString().TrimEnd()
                        $applyHint = "Widok wyłącznie informacyjny (tylko do odczytu) — 'Zastosuj na SQL' nie modyfikuje ani nie usuwa istniejących baz użytkownika."
                        $possibleValues = @(
                            "Właściciel (owner_sid) — w SharePoint to zazwyczaj konto instalacyjne, które utworzyło farmę (np. sp-installer, sp14-installer)",
                            "Role db_owner / SharePoint_Shell_Access / SPDataAccess — wskazują konto farmy (np. sp-farm) i konta usługowe przypisane do tej farmy",
                            "WSS_Content_Application_Pools — wskazuje konto puli aplikacji webowej (np. sp-apppool)"
                        )
                    } else {
                        if ($Row.IsTargetConflict) {
                            $rowVerdictOverride = "⚠ WARN — Name conflict! Create New Farm is selected, but database '$($Row.DbName)' already exists on this SQL Server."
                        } elseif ($Row.IsTargetMatch) {
                            $rowVerdictOverride = "✓ OK — Target Configuration DB found for joining the existing farm."
                        } else {
                            $rowVerdictOverride = "✓ OK (opt.) — Existing database on this SQL Server (informational — does not block creating a new farm with distinct DB names)."
                        }
                        $sbDb = New-Object System.Text.StringBuilder
                        $null = $sbDb.AppendLine("Database Owner (owner_sid / typical Setup Account): $ownDisp")
                        $null = $sbDb.AppendLine("Compatibility: $compatDisp  |  Size: $szDisp  |  State: $stDescDisp")
                        $null = $sbDb.AppendLine("Created: $cDateDisp")
                        $null = $sbDb.AppendLine("")
                        if ([bool]$Row.HasAccess) {
                            $null = $sbDb.AppendLine("Detected accounts from database role memberships:")
                            $null = $sbDb.AppendLine("• db_owner (typical Farm Account): $(if ($Row.DbOwners) { $Row.DbOwners } else { '(dbo only)' })")
                            $null = $sbDb.AppendLine("• SharePoint_Shell_Access: $(if ($Row.ShellAccess) { $Row.ShellAccess } else { '-' })")
                            $null = $sbDb.AppendLine("• SPDataAccess: $(if ($Row.SpDataAccess) { $Row.SpDataAccess } else { '-' })")
                            $null = $sbDb.AppendLine("• WSS_Content_Application_Pools: $(if ($Row.AppPools) { $Row.AppPools } else { '-' })")
                            if ($Row.OtherSpRoles) { $null = $sbDb.AppendLine("• Other SP roles: $($Row.OtherSpRoles)") }
                        } else {
                            $null = $sbDb.AppendLine("Internal DB roles: current login ($($ProbeResult.SetupAccount)) lacks access to inspect this DB — enter SQL sysadmin credentials below and click 'Refresh SQL Test' to read its Farm/AppPool accounts.")
                        }
                        $descText = $sbDb.ToString().TrimEnd()
                        $applyHint = "Read-only inventory view — 'Apply on SQL' never alters or drops existing user databases."
                        $possibleValues = @(
                            "Owner (owner_sid) — in SharePoint this is typically the Setup Account that created the farm (e.g. sp-installer, sp14-installer)",
                            "db_owner / SharePoint_Shell_Access / SPDataAccess — identifies the Farm Account (e.g. sp-farm) and service accounts for that farm",
                            "WSS_Content_Application_Pools — identifies the web application pool account (e.g. sp-apppool)"
                        )
                    }
                }
            }
        }
    }

    # --- Build localized section labels ---
    $lblAssess    = & $getStr "SqlDiagTipSecAssessment"   "Assessment"                "Ocena"
    $lblBefore    = & $getStr "SqlDiagTipSecBefore"       "Before 'Apply on SQL'"     "Stan przed 'Zastosuj na SQL'"
    $lblCurrent   = & $getStr "SqlDiagTipSecCurrent"      "Current value"             "Aktualna wartość"
    $lblApply     = & $getStr "SqlDiagTipSecApplyEffect"  "'Apply on SQL' action"     "Działanie 'Zastosuj na SQL'"
    $lblPossible  = & $getStr "SqlDiagTipSecPossible"     "Other possible values"     "Inne możliwe wartości"
    $lblChanged   = & $getStr "SqlDiagTipStateChanged"    "CHANGED by 'Apply on SQL'" "ZMIENIONO przez 'Zastosuj na SQL'"
    $lblUnchanged = & $getStr "SqlDiagTipStateUnchanged"  "Unchanged (value remained the same)" "Bez zmian (wartość pozostała taka sama)"
    $lblNotRun    = & $getStr "SqlDiagTipStateNotRun"     "Not executed yet in this session (initial state)" "Nie uruchomiono jeszcze w tej sesji (stan początkowy)"
    $lblNotMgd    = & $getStr "SqlDiagTipStateNotManaged" "Not modified by 'Apply on SQL'" "Niezmieniane przez 'Zastosuj na SQL'"

    $verdictLine = if (-not [string]::IsNullOrWhiteSpace($rowVerdictOverride)) {
        $rowVerdictOverride
    } else {
        "$($curStInfo.Text) — $($curStInfo.Verdict)"
    }

    $lines = New-Object 'System.Collections.Generic.List[string]'
    $lines.Add("[$($Row.Badge)] $rowTitle")
    $lines.Add("────────────────────────────────────────")
    $lines.Add("${lblAssess}: $verdictLine")
    if (-not [string]::IsNullOrWhiteSpace($descText)) {
        $lines.Add("")
        $lines.Add($descText)
    }

    $lines.Add("")
    if (-not $ApplyExecuted) {
        $lines.Add("${lblBefore}: $($Row.CurrentValue) [$($curStInfo.Text)]")
        $lines.Add("${lblApply}: $lblNotRun")
        if (-not [string]::IsNullOrWhiteSpace($applyHint)) {
            $lines.Add("→ $applyHint")
        }
    } else {
        $extraNote = ""
        if ($changeKind -eq "CHANGED") {
            $stateText = "★ $lblChanged"
        } elseif ($changeKind -eq "NOT_MANAGED") {
            $stateText = $lblNotMgd
        } elseif ($changeKind -eq "NOW_VERIFIED") {
            $stateText = if ($isPl) {
                "Odczytano po 'Zastosuj na SQL' (przed uruchomieniem brak dostępu do [model])"
            } else {
                "Verified after 'Apply on SQL' (previously unreadable without [model] access)"
            }
        } elseif ($changeKind -eq "PRE_DISCONNECTED") {
            $stateText = if ($isPl) {
                "Połączono po 'Zastosuj na SQL' (wcześniej brak dostępu do instancji)"
            } else {
                "Connected after 'Apply on SQL' (instance was unreachable/rejected before)"
            }
        } else {
            $stateText = $lblUnchanged
            if ($LastApplyMeta) {
                if ($managed -eq "OPTIMIZE" -and (-not [bool]$LastApplyMeta.OptimizeSql)) {
                    $extraNote = if ($isPl) {
                        "(opcja optymalizacji SQL była odznaczona)"
                    } else {
                        "(SQL optimization checkbox was unchecked)"
                    }
                } elseif ($managed -in @("GRANT_SETUP", "GRANT_FARM") -and (-not [bool]$LastApplyMeta.GrantSetup)) {
                    $extraNote = if ($isPl) {
                        "(opcja nadawania uprawnień konta była odznaczona)"
                    } else {
                        "(Grant setup account checkbox was unchecked)"
                    }
                } elseif ($managed -eq "OPTIMIZE" -and [bool]$LastApplyMeta.OptimizeSql -and $Row.Status -in @("WARN", "FAIL")) {
                    $extraNote = if ($isPl) {
                        "(zmiana parametrów silnika wymaga roli sysadmin)"
                    } else {
                        "(modifying SQL engine parameters requires sysadmin role)"
                    }
                }
            }
        }

        $stateFull = if ($extraNote) { "$stateText $extraNote" } else { $stateText }
        $lines.Add("${lblApply}: $stateFull")
        $lines.Add("${lblBefore}: $preValDisp [$preStBadge]")
        $lines.Add("${lblCurrent}: $($Row.CurrentValue) [$($curStInfo.Text)]")
        if ($changeKind -eq "NOT_MANAGED" -and -not [string]::IsNullOrWhiteSpace($applyHint)) {
            $lines.Add("→ $applyHint")
        }
    }

    if ($possibleValues.Count -gt 0) {
        $lines.Add("")
        $lines.Add("${lblPossible}:")
        foreach ($pv in $possibleValues) {
            $lines.Add("• $pv")
        }
    }

    return [pscustomobject]@{
        ToolTip           = ($lines -join "`n")
        WasChangedByApply = $wasChanged
        ChangeKind        = $changeKind
        PreValue          = $preValDisp
        PreStatus         = $preStatusCode
    }
}
