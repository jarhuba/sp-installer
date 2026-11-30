-- =============================================================================
-- Check SharePoint Permissions on SQL Server
-- =============================================================================
-- Usage:
--   sqlcmd.exe -S localhost\SHAREPOINT -E -i check_permissions.sql
-- =============================================================================

SET NOCOUNT ON;
SELECT 
    ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS IsSysAdmin,
    ISNULL(IS_SRVROLEMEMBER('securityadmin'), 0) AS IsSecurityAdmin,
    ISNULL(IS_SRVROLEMEMBER('dbcreator'), 0) AS IsDbCreator,
    SUSER_SNAME() AS CurrentLogin,
    CAST(SERVERPROPERTY('Collation') AS NVARCHAR(128)) AS ServerCollation;
GO
