-- SQL Server 2012+ / SSMS. Authorized DBA only.
-- LIST: find the already logged-in Smile BO session (not the SSMS session).
-- START: set @SmileSPID and run immediately before ONE normal receipt in Smile BO.
-- FINISH: run immediately after closing the receipt; click XML result and save locally.
-- CANCEL: discard capture. No user-table writes; creates/drops only a temporary
-- server-scoped Extended Events session. Do NOT capture a login or other users.
-- Keep results private: SQL statements can contain confidential business data.
USE [SMILE_BO];
SET NOCOUNT ON;
DECLARE @Mode varchar(10) = 'LIST';  -- LIST / START / FINISH / CANCEL
DECLARE @SmileSPID int = 0;         -- replace with the exact native session ID
DECLARE @dbid int = DB_ID();
IF DB_NAME()<>N'SMILE_BO' THROW 50001,'Wrong database.',1;
IF @Mode='LIST'
BEGIN
    SELECT s.session_id,s.host_name,s.program_name,s.host_process_id,s.login_time,
           s.status,DB_NAME(s.database_id) AS current_db
    FROM sys.dm_exec_sessions s
    WHERE s.is_user_process=1 AND s.session_id<>@@SPID AND s.database_id=@dbid
    ORDER BY s.host_name,s.program_name,s.session_id;
    RETURN;
END;
IF @SmileSPID<51 OR @SmileSPID=@@SPID THROW 50002,'Select the native Smile session, not this SQL window.',1;
IF @Mode NOT IN ('START','FINISH','CANCEL') THROW 50003,'Invalid mode.',1;
DECLARE @name sysname=N'SmileAuto_Receiving_'+CONVERT(varchar(12),@SmileSPID);
DECLARE @q nvarchar(max), @pred nvarchar(300);
IF @Mode='START'
BEGIN
    IF NOT EXISTS(SELECT 1 FROM sys.dm_exec_sessions WHERE session_id=@SmileSPID AND is_user_process=1 AND database_id=@dbid)
        THROW 50004,'Smile session missing or wrong database.',1;
    IF EXISTS(SELECT 1 FROM sys.server_event_sessions WHERE name=@name)
        THROW 50005,'Capture already exists; FINISH or CANCEL it first.',1;
    SET @pred=N' WHERE ([sqlserver].[session_id]=('+CONVERT(varchar(12),@SmileSPID)+N') AND [sqlserver].[database_id]=('+CONVERT(varchar(12),@dbid)+N'))';
    SET @q=N'CREATE EVENT SESSION '+QUOTENAME(@name)+N' ON SERVER '
        +N'ADD EVENT sqlserver.sql_statement_completed(ACTION(sqlserver.session_id,sqlserver.database_id)'+@pred+N'),'
        +N'ADD EVENT sqlserver.sp_statement_completed(ACTION(sqlserver.session_id,sqlserver.database_id)'+@pred+N'),'
        +N'ADD EVENT sqlserver.rpc_completed(ACTION(sqlserver.session_id,sqlserver.database_id)'+@pred+N'),'
        +N'ADD EVENT sqlserver.sql_batch_completed(ACTION(sqlserver.session_id,sqlserver.database_id)'+@pred+N') '
        +N'ADD TARGET package0.ring_buffer(SET max_memory=1024) '
        +N'WITH(MAX_MEMORY=2048 KB,EVENT_RETENTION_MODE=ALLOW_SINGLE_EVENT_LOSS,MAX_DISPATCH_LATENCY=1 SECONDS,STARTUP_STATE=OFF)';
    EXEC sys.sp_executesql @q;
    BEGIN TRY
        SET @q=N'ALTER EVENT SESSION '+QUOTENAME(@name)+N' ON SERVER STATE=START';
        EXEC sys.sp_executesql @q;
    END TRY
    BEGIN CATCH
        SET @q=N'DROP EVENT SESSION '+QUOTENAME(@name)+N' ON SERVER';
        EXEC sys.sp_executesql @q;
        THROW;
    END CATCH;
    SELECT 'CAPTURE STARTED' AS Result,@SmileSPID AS SmileSPID,@name AS CaptureName;
    RETURN;
END;
IF NOT EXISTS(SELECT 1 FROM sys.server_event_sessions WHERE name=@name)
    THROW 50006,'Capture not found.',1;
IF @Mode='FINISH'
BEGIN
    WAITFOR DELAY '00:00:02';
    DECLARE @xml xml, @dropped bigint;
    SELECT @xml=TRY_CONVERT(xml,t.target_data),@dropped=s.dropped_event_count
    FROM sys.dm_xe_sessions s JOIN sys.dm_xe_session_targets t ON t.event_session_address=s.address
    WHERE s.name=@name AND t.target_name='ring_buffer';
    IF @xml IS NULL THROW 50007,'Capture data unavailable; CANCEL to clean up.',1;
    SELECT @SmileSPID AS SmileSPID,@dropped AS DroppedEvents,
        @xml.value('(/RingBufferTarget/@truncated)[1]','int') AS Truncated,
        @xml AS CaptureXml;
END;
IF EXISTS(SELECT 1 FROM sys.dm_xe_sessions WHERE name=@name)
BEGIN
    SET @q=N'ALTER EVENT SESSION '+QUOTENAME(@name)+N' ON SERVER STATE=STOP';
    EXEC sys.sp_executesql @q;
END;
SET @q=N'DROP EVENT SESSION '+QUOTENAME(@name)+N' ON SERVER';
EXEC sys.sp_executesql @q;
SELECT 'CAPTURE REMOVED' AS Result;
