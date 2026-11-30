-- ============================================================================
-- @ProfileId: $(ProfileId)
-- @SharePointEdition: $(SharePointEdition)
-- @TargetMode: $(TargetMode)
-- @SqlTier: $(SqlTier)
-- @ModelCompatLevel: $(ModelCompatLevel)
-- @RequiresLegacyCE: $(RequiresLegacyCE)
-- @MaxMemoryCapMB: $(MaxMemoryCapMB)
-- @GrantStandaloneMsdbPublic: $(GrantStandaloneMsdbPublic)
-- Description: $(Description)
-- Generated from: config/sql/opt-sharepoint-template.sql
-- ============================================================================
USE [master];
GO

SET NOCOUNT ON;

EXEC sp_configure 'show advanced options', 1;
RECONFIGURE WITH OVERRIDE;
GO

DECLARE @TotalRamMB BIGINT = 4096;
DECLARE @ReserveMB BIGINT = 2048;
DECLARE @CapMB INT = $(MaxMemoryCapMB);
DECLARE @TargetMaxMemMB INT = 2048;

IF OBJECT_ID('sys.dm_os_sys_memory') IS NOT NULL
BEGIN
    SELECT @TotalRamMB = CAST(total_physical_memory_kb / 1024 AS BIGINT)
    FROM sys.dm_os_sys_memory;
END;

SET @ReserveMB = CASE
    WHEN (@TotalRamMB * 35 / 100) > 2048 THEN (@TotalRamMB * 35 / 100)
    ELSE 2048
END;
SET @TargetMaxMemMB = CAST(@TotalRamMB - @ReserveMB AS INT);
IF @TargetMaxMemMB < 1024 SET @TargetMaxMemMB = 1024;
IF @TargetMaxMemMB > @CapMB SET @TargetMaxMemMB = @CapMB;

EXEC sp_configure 'max degree of parallelism', 1;
EXEC sp_configure 'cost threshold for parallelism', $(CostThreshold);
EXEC sp_configure 'clr enabled', 1;
EXEC sp_configure 'optimize for ad hoc workloads', 1;
EXEC sp_configure 'max server memory (MB)', @TargetMaxMemMB;
IF CAST(SERVERPROPERTY('EngineEdition') AS INT) <> 4
BEGIN
    EXEC sp_configure 'backup compression default', 1;
END;
RECONFIGURE WITH OVERRIDE;
GO

-- Configure [model] compatibility level (clamped to SQL Server supported range) and file growth
DECLARE @SrvMajor INT = CAST(PARSENAME(CAST(SERVERPROPERTY('ProductVersion') AS VARCHAR(128)), 4) AS INT);
DECLARE @TargetCompat INT = $(ModelCompatLevel);
DECLARE @MinSupportedCompat INT = CASE WHEN @SrvMajor >= 17 THEN 130 WHEN @SrvMajor >= 16 THEN 120 WHEN @SrvMajor >= 15 THEN 100 ELSE 100 END;
DECLARE @MaxSupportedCompat INT = @SrvMajor * 10;
IF @TargetCompat < @MinSupportedCompat SET @TargetCompat = @MinSupportedCompat;
IF @TargetCompat > @MaxSupportedCompat SET @TargetCompat = @MaxSupportedCompat;

DECLARE @Sql NVARCHAR(MAX);
SET @Sql = N'ALTER DATABASE [model] SET COMPATIBILITY_LEVEL = ' + CAST(@TargetCompat AS NVARCHAR(10)) + N';';
EXEC sp_executesql @Sql;

-- Keep [msdb] at its native SQL Server compatibility level; SharePoint databases inherit from [model] only.

-- Dynamically configure [model] data and log file growth using actual logical names from sys.master_files
DECLARE @ModelLogicalName SYSNAME;
DECLARE cur_model CURSOR LOCAL FAST_FORWARD FOR
    SELECT [name] FROM sys.master_files WHERE database_id = 3 ORDER BY file_id ASC;
OPEN cur_model;
FETCH NEXT FROM cur_model INTO @ModelLogicalName;
WHILE @@FETCH_STATUS = 0
BEGIN
    SET @Sql = N'ALTER DATABASE [model] MODIFY FILE (NAME = N''' + REPLACE(@ModelLogicalName, N'''', N'''''') + N''', FILEGROWTH = $(ModelFileGrowthMB)MB);';
    EXEC sp_executesql @Sql;
    FETCH NEXT FROM cur_model INTO @ModelLogicalName;
END;
CLOSE cur_model;
DEALLOCATE cur_model;
GO

USE [model];
GO
IF OBJECT_ID('sys.database_scoped_configurations') IS NOT NULL
BEGIN
    BEGIN TRY
        EXEC(N'ALTER DATABASE SCOPED CONFIGURATION SET LEGACY_CARDINALITY_ESTIMATION = $(LegacyCeSetting);');
    END TRY
    BEGIN CATCH
    END CATCH;
    IF EXISTS (SELECT 1 FROM sys.database_scoped_configurations WHERE [name] = N'PARAMETER_SENSITIVE_PLAN_OPTIMIZATION')
    BEGIN
        BEGIN TRY
            EXEC(N'ALTER DATABASE SCOPED CONFIGURATION SET PARAMETER_SENSITIVE_PLAN_OPTIMIZATION = OFF;');
        END TRY
        BEGIN CATCH
        END CATCH;
    END;
END;
GO

USE [msdb];
GO
-- Stand-alone (Mode 2) ONLY: allow local SharePoint timer/SQL Agent queries; NEVER granted in Farm modes (Mode 1 / Mode 3)
IF $(GrantStandaloneMsdbPublic) = 1
BEGIN
    GRANT EXECUTE ON dbo.sp_add_job TO [public];
    GRANT EXECUTE ON dbo.sp_add_jobstep TO [public];
    GRANT EXECUTE ON dbo.sp_update_job TO [public];
    GRANT EXECUTE ON dbo.sp_add_jobschedule TO [public];
    GRANT EXECUTE ON dbo.sp_add_jobserver TO [public];
    GRANT EXECUTE ON dbo.sp_start_job TO [public];
    GRANT EXECUTE ON dbo.sp_delete_job TO [public];
    GRANT SELECT ON dbo.sysjobs TO [public];
    GRANT SELECT ON dbo.sysjobsteps TO [public];
    GRANT SELECT ON dbo.sysjobhistory TO [public];
    GRANT SELECT ON dbo.sysjobschedules TO [public];
END;
GO

USE [master];
GO
EXEC sp_configure 'show advanced options', 0;
RECONFIGURE WITH OVERRIDE;
GO
