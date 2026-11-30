-- =============================================================================
-- Grant Least-Privilege SharePoint SQL Server Roles to a Windows Account
-- =============================================================================
-- Parameters:
--   SqlLogin                  : Windows account (e.g. DOMAIN\sp-farm)
--   RoleProfile               : SetupAdmin  = sysadmin + securityadmin + dbcreator + VIEW SERVER STATE (local setup admin only)
--                               FarmRoles   = securityadmin + dbcreator + VIEW SERVER STATE (SharePoint install/farm accounts, default)
--                               ConnectOnly = CREATE LOGIN only (AppPool, Services, Search - zero server roles)
--   GrantStandaloneMsdbPublic : 1 = grant msdb SQL Agent EXEC to [public] (ONLY Mode 2 Express Stand-alone)
--                               0 = do NOT grant [public] msdb EXEC (default; Mode 1 & Mode 3)
-- Usage:
--   sqlcmd.exe -S localhost\SHAREPOINT -E -v SqlLogin="DOMAIN\account" RoleProfile="FarmRoles" GrantStandaloneMsdbPublic="0" -i grant_permissions.sql
-- =============================================================================

USE [master];
GO

DECLARE @loginName sysname = N'$(SqlLogin)';
DECLARE @roleProfile NVARCHAR(32) = N'$(RoleProfile)';
IF @roleProfile = N'$' + N'(RoleProfile)' OR LEN(LTRIM(RTRIM(@roleProfile))) = 0
    SET @roleProfile = N'FarmRoles';

IF @loginName = N'$' + N'(SqlLogin)' OR LEN(LTRIM(RTRIM(@loginName))) = 0
BEGIN
    RAISERROR(N'SqlLogin parameter is required.', 16, 1);
    RETURN;
END

DECLARE @loginSid VARBINARY(85) = SUSER_SID(@loginName);
IF @loginSid IS NULL
BEGIN
    RAISERROR(N'Windows account could not be resolved by SQL Server (SUSER_SID returned NULL): %s', 16, 1, @loginName);
    RETURN;
END

BEGIN TRY
    IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE sid = @loginSid OR UPPER(name) = UPPER(@loginName))
    BEGIN
        DECLARE @sqlCreateLogin NVARCHAR(512) = N'CREATE LOGIN [' + REPLACE(@loginName, N']', N']]') + N'] FROM WINDOWS WITH DEFAULT_DATABASE = [master];';
        EXEC sp_executesql @sqlCreateLogin;
    END

    DECLARE @actualLogin sysname;
    SELECT TOP 1 @actualLogin = name FROM sys.server_principals WHERE sid = @loginSid OR UPPER(name) = UPPER(@loginName);

    IF @actualLogin IS NOT NULL
    BEGIN
        DECLARE @qLogin NVARCHAR(300) = N'[' + REPLACE(@actualLogin, N']', N']]') + N']';

        IF UPPER(@roleProfile) = N'SETUPADMIN'
        BEGIN
            BEGIN TRY
                EXEC(N'ALTER SERVER ROLE [sysadmin] ADD MEMBER ' + @qLogin + N';');
            END TRY
            BEGIN CATCH
                EXEC sp_addsrvrolemember @actualLogin, N'sysadmin';
            END CATCH;
        END

        IF UPPER(@roleProfile) IN (N'SETUPADMIN', N'FARMROLES')
        BEGIN
            BEGIN TRY
                EXEC(N'ALTER SERVER ROLE [securityadmin] ADD MEMBER ' + @qLogin + N';');
            END TRY
            BEGIN CATCH
                EXEC sp_addsrvrolemember @actualLogin, N'securityadmin';
            END CATCH;

            BEGIN TRY
                EXEC(N'ALTER SERVER ROLE [dbcreator] ADD MEMBER ' + @qLogin + N';');
            END TRY
            BEGIN CATCH
                EXEC sp_addsrvrolemember @actualLogin, N'dbcreator';
            END CATCH;

            EXEC(N'GRANT VIEW SERVER STATE TO ' + @qLogin + N';');
        END
        ELSE IF UPPER(@roleProfile) <> N'CONNECTONLY'
        BEGIN
            RAISERROR(N'Unsupported RoleProfile value: %s (expected SetupAdmin, FarmRoles, or ConnectOnly).', 16, 1, @roleProfile);
        END
    END
END TRY
BEGIN CATCH
    DECLARE @errMsg NVARCHAR(4000) = ERROR_MESSAGE();
    DECLARE @errSev INT = ERROR_SEVERITY();
    DECLARE @errState INT = ERROR_STATE();
    RAISERROR(@errMsg, @errSev, @errState);
END CATCH;
GO

USE [msdb];
GO

DECLARE @grantMsdbPublic NVARCHAR(8) = N'$(GrantStandaloneMsdbPublic)';
IF @grantMsdbPublic = N'$' + N'(GrantStandaloneMsdbPublic)' OR LEN(LTRIM(RTRIM(@grantMsdbPublic))) = 0
    SET @grantMsdbPublic = N'0';

-- Replicate dbwrap.exe (SqlExpressWrapperHack.GrantExecRights) ONLY for SharePoint Stand-alone Mode 2 Express
IF @grantMsdbPublic = N'1'
BEGIN
    BEGIN TRY
        GRANT EXEC ON dbo.sp_add_job TO [public];
        GRANT EXEC ON dbo.sp_add_jobstep TO [public];
        GRANT EXEC ON dbo.sp_update_job TO [public];
        GRANT EXEC ON dbo.sp_add_jobschedule TO [public];
        GRANT EXEC ON dbo.sp_add_jobserver TO [public];
        GRANT EXEC ON dbo.sp_start_job TO [public];
        GRANT EXEC ON dbo.sp_delete_job TO [public];
    END TRY
    BEGIN CATCH
        DECLARE @msdbErr NVARCHAR(4000) = ERROR_MESSAGE();
        RAISERROR(N'msdb standalone grant failed: %s', 16, 1, @msdbErr);
    END CATCH;
END
GO
