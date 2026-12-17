-- Read-only metadata discovery. No passwords, rows from user tables, or procedure definitions.
SET NOCOUNT ON;
IF DB_NAME() <> N'SMILE_BO' BEGIN RAISERROR('Select SMILE_BO first.',16,1); RETURN; END;
SELECT s.name AS SchemaName,o.name AS ObjectName,o.type_desc,c.name AS ColumnName,t.name AS DataType,c.max_length
FROM sys.objects o JOIN sys.schemas s ON s.schema_id=o.schema_id
LEFT JOIN sys.columns c ON c.object_id=o.object_id
LEFT JOIN sys.types t ON t.user_type_id=c.user_type_id
WHERE o.is_ms_shipped=0 AND (LOWER(o.name) LIKE '%user%' OR LOWER(o.name) LIKE '%login%' OR LOWER(o.name) LIKE '%auth%' OR LOWER(o.name) LIKE '%permission%' OR LOWER(o.name) LIKE '%security%' OR LOWER(c.name) LIKE '%password%' OR LOWER(c.name) LIKE '%passwd%' OR LOWER(c.name) LIKE '%pwd%' OR LOWER(c.name) LIKE '%login%')
ORDER BY s.name,o.name,c.column_id;
SELECT s.name AS SchemaName,o.name AS ObjectName,p.name AS ParameterName,t.name AS DataType,p.max_length,p.is_output
FROM sys.objects o JOIN sys.schemas s ON s.schema_id=o.schema_id
LEFT JOIN sys.parameters p ON p.object_id=o.object_id LEFT JOIN sys.types t ON t.user_type_id=p.user_type_id
WHERE o.type IN ('P','FN','IF','TF') AND o.is_ms_shipped=0 AND (LOWER(o.name) LIKE '%user%' OR LOWER(o.name) LIKE '%login%' OR LOWER(o.name) LIKE '%auth%' OR LOWER(o.name) LIKE '%permission%' OR LOWER(o.name) LIKE '%security%')
ORDER BY s.name,o.name,p.parameter_id;
