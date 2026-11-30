-- =============================================================================
-- TempDB Symmetrical Configuration for SharePoint
-- =============================================================================
-- Usage:
--   sqlcmd.exe -S localhost\SHAREPOINT -E -i configure_tempdb.sql
--
-- Behavior:
--   - Dynamically chooses target TempDB data file count based on logical CPU
--     count (2 for Express or <=2 vCPU, 4 for 4-7 vCPU, 8 for >=8 vCPU).
--   - Resizes ALL existing TempDB data files symmetrically to MAX(64MB, largest
--     current data file) with 64MB FILEGROWTH.
--   - Adds missing TempDB data files (tempdev2..tempdevN) in the primary
--     TempDB directory with identical initial size and 64MB FILEGROWTH.
--   - Configures the TempDB transaction log to >=64MB with 64MB FILEGROWTH.
--   - Surfaces any ALTER DATABASE failure instead of swallowing exceptions.
-- =============================================================================

USE [master];
GO

SET NOCOUNT ON;

DECLARE @CpuCount INT = 2;
DECLARE @EngineEdition INT = CAST(SERVERPROPERTY('EngineEdition') AS INT);
DECLARE @TargetFileCount INT = 2;
DECLARE @CurrentDataFileCount INT = 0;
DECLARE @MaxCurrentPages INT = 0;
DECLARE @TargetSizeMB INT = 64;
DECLARE @TargetSizePages INT = 8192;
DECLARE @BaseDir NVARCHAR(4000);
DECLARE @ErrMsg NVARCHAR(4000);
DECLARE @ErrSev INT;
DECLARE @ErrState INT;

SELECT @CpuCount = cpu_count FROM sys.dm_os_sys_info;

IF @EngineEdition = 4 -- SQL Server Express
    SET @TargetFileCount = 2;
ELSE IF @CpuCount >= 8
    SET @TargetFileCount = 8;
ELSE IF @CpuCount >= 4
    SET @TargetFileCount = 4;
ELSE
    SET @TargetFileCount = 2;

SELECT
    @CurrentDataFileCount = COUNT(1),
    @MaxCurrentPages = ISNULL(MAX([size]), 0)
FROM sys.master_files
WHERE database_id = 2 AND [type] = 0;

IF (@MaxCurrentPages / 128) > @TargetSizeMB
    SET @TargetSizeMB = (@MaxCurrentPages / 128);

SET @TargetSizePages = @TargetSizeMB * 128;

SELECT TOP 1
    @BaseDir = SUBSTRING(physical_name, 1, LEN(physical_name) - CHARINDEX(N'\', REVERSE(physical_name)))
FROM sys.master_files
WHERE database_id = 2 AND [type] = 0
ORDER BY file_id ASC;

-- 1. Resize ALL existing TempDB data files symmetrically and set 64MB FILEGROWTH
DECLARE @LogicalName SYSNAME;
DECLARE @CurrentPages INT;
DECLARE @Sql NVARCHAR(MAX);

DECLARE cur_data CURSOR LOCAL FAST_FORWARD FOR
    SELECT [name], [size]
    FROM sys.master_files
    WHERE database_id = 2 AND [type] = 0
    ORDER BY file_id ASC;

OPEN cur_data;
FETCH NEXT FROM cur_data INTO @LogicalName, @CurrentPages;
WHILE @@FETCH_STATUS = 0
BEGIN
    BEGIN TRY
        IF @CurrentPages < @TargetSizePages
            SET @Sql = N'ALTER DATABASE [tempdb] MODIFY FILE (NAME = N''' + REPLACE(@LogicalName, N'''', N'''''') + N''', SIZE = ' + CAST(@TargetSizeMB AS NVARCHAR(20)) + N'MB, FILEGROWTH = 64MB)';
        ELSE
            SET @Sql = N'ALTER DATABASE [tempdb] MODIFY FILE (NAME = N''' + REPLACE(@LogicalName, N'''', N'''''') + N''', FILEGROWTH = 64MB)';
        EXEC sp_executesql @Sql;
    END TRY
    BEGIN CATCH
        CLOSE cur_data;
        DEALLOCATE cur_data;
        SELECT @ErrMsg = ERROR_MESSAGE(), @ErrSev = ERROR_SEVERITY(), @ErrState = ERROR_STATE();
        RAISERROR(N'TempDB data file modify failed (%s): %s', @ErrSev, @ErrState, @LogicalName, @ErrMsg);
        RETURN;
    END CATCH;
    FETCH NEXT FROM cur_data INTO @LogicalName, @CurrentPages;
END;
CLOSE cur_data;
DEALLOCATE cur_data;

-- 2. Add missing symmetrical TempDB data files until @TargetFileCount is reached
DECLARE @NextIndex INT = 2;
DECLARE @NewLogicalName SYSNAME;
DECLARE @NewPhysicalPath NVARCHAR(4000);

WHILE @CurrentDataFileCount < @TargetFileCount AND @BaseDir IS NOT NULL
BEGIN
    SET @NewLogicalName = N'tempdev' + CAST(@NextIndex AS NVARCHAR(10));
    SET @NewPhysicalPath = @BaseDir + N'\' + @NewLogicalName + N'.ndf';

    IF NOT EXISTS (
        SELECT 1
        FROM sys.master_files
        WHERE database_id = 2
          AND ([name] = @NewLogicalName OR physical_name = @NewPhysicalPath)
    )
    BEGIN
        BEGIN TRY
            SET @Sql = N'ALTER DATABASE [tempdb] ADD FILE (NAME = N''' + REPLACE(@NewLogicalName, N'''', N'''''')
                     + N''', FILENAME = N''' + REPLACE(@NewPhysicalPath, N'''', N'''''')
                     + N''', SIZE = ' + CAST(@TargetSizeMB AS NVARCHAR(20))
                     + N'MB, FILEGROWTH = 64MB)';
            EXEC sp_executesql @Sql;
            SET @CurrentDataFileCount = @CurrentDataFileCount + 1;
        END TRY
        BEGIN CATCH
            SELECT @ErrMsg = ERROR_MESSAGE(), @ErrSev = ERROR_SEVERITY(), @ErrState = ERROR_STATE();
            RAISERROR(N'TempDB ADD FILE failed (%s): %s', @ErrSev, @ErrState, @NewLogicalName, @ErrMsg);
            RETURN;
        END CATCH;
    END;

    SET @NextIndex = @NextIndex + 1;
    IF @NextIndex > 32 BREAK; -- Safety guard
END;

-- 3. Configure TempDB log file(s) (>=64MB initial size, 64MB FILEGROWTH)
DECLARE cur_log CURSOR LOCAL FAST_FORWARD FOR
    SELECT [name], [size]
    FROM sys.master_files
    WHERE database_id = 2 AND [type] = 1
    ORDER BY file_id ASC;

OPEN cur_log;
FETCH NEXT FROM cur_log INTO @LogicalName, @CurrentPages;
WHILE @@FETCH_STATUS = 0
BEGIN
    BEGIN TRY
        IF @CurrentPages < 8192
            SET @Sql = N'ALTER DATABASE [tempdb] MODIFY FILE (NAME = N''' + REPLACE(@LogicalName, N'''', N'''''') + N''', SIZE = 64MB, FILEGROWTH = 64MB)';
        ELSE
            SET @Sql = N'ALTER DATABASE [tempdb] MODIFY FILE (NAME = N''' + REPLACE(@LogicalName, N'''', N'''''') + N''', FILEGROWTH = 64MB)';
        EXEC sp_executesql @Sql;
    END TRY
    BEGIN CATCH
        CLOSE cur_log;
        DEALLOCATE cur_log;
        SELECT @ErrMsg = ERROR_MESSAGE(), @ErrSev = ERROR_SEVERITY(), @ErrState = ERROR_STATE();
        RAISERROR(N'TempDB log file modify failed (%s): %s', @ErrSev, @ErrState, @LogicalName, @ErrMsg);
        RETURN;
    END CATCH;
    FETCH NEXT FROM cur_log INTO @LogicalName, @CurrentPages;
END;
CLOSE cur_log;
DEALLOCATE cur_log;
GO
