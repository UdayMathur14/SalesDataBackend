/*
  Removes only the obsolete CUSTOMER_CODE column and its dependent
  indexes/constraints. Safe to run more than once.
*/
SET NOCOUNT ON;
SET XACT_ABORT ON;

BEGIN TRY
    BEGIN TRANSACTION;

    DECLARE @Targets TABLE (SchemaName sysname, TableName sysname);
    INSERT INTO @Targets (SchemaName, TableName)
    VALUES
        (N'dbo', N'TBL_EXISTING_CUSTOMER'),
        (N'dbo', N'TBL_PROSPECT_CUSTOMER_CLEAN'),
        (N'dbo', N'TBL_PROSPECT_CUSTOMER_BLOCKED');

    DECLARE @SchemaName sysname;
    DECLARE @TableName sysname;
    DECLARE @ObjectId int;
    DECLARE @Sql nvarchar(max);

    DECLARE target_cursor CURSOR LOCAL FAST_FORWARD FOR
        SELECT SchemaName, TableName FROM @Targets;

    OPEN target_cursor;
    FETCH NEXT FROM target_cursor INTO @SchemaName, @TableName;

    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @ObjectId = OBJECT_ID(QUOTENAME(@SchemaName) + N'.' + QUOTENAME(@TableName));

        IF @ObjectId IS NOT NULL
           AND COL_LENGTH(@SchemaName + N'.' + @TableName, N'CUSTOMER_CODE') IS NOT NULL
        BEGIN
            SET @Sql = N'';
            SELECT @Sql += N'ALTER TABLE ' + QUOTENAME(@SchemaName) + N'.' + QUOTENAME(@TableName)
                + N' DROP CONSTRAINT ' + QUOTENAME(dc.name) + N';'
            FROM sys.default_constraints dc
            INNER JOIN sys.columns c
                ON c.object_id = dc.parent_object_id
               AND c.column_id = dc.parent_column_id
            WHERE dc.parent_object_id = @ObjectId
              AND c.name = N'CUSTOMER_CODE';
            IF @Sql <> N'' EXEC sys.sp_executesql @Sql;

            SET @Sql = N'';
            SELECT @Sql += N'ALTER TABLE ' + QUOTENAME(@SchemaName) + N'.' + QUOTENAME(@TableName)
                + N' DROP CONSTRAINT ' + QUOTENAME(kc.name) + N';'
            FROM sys.key_constraints kc
            INNER JOIN sys.index_columns ic
                ON ic.object_id = kc.parent_object_id
               AND ic.index_id = kc.unique_index_id
            INNER JOIN sys.columns c
                ON c.object_id = ic.object_id
               AND c.column_id = ic.column_id
            WHERE kc.parent_object_id = @ObjectId
              AND c.name = N'CUSTOMER_CODE';
            IF @Sql <> N'' EXEC sys.sp_executesql @Sql;

            SET @Sql = N'';
            SELECT @Sql += N'DROP INDEX ' + QUOTENAME(i.name) + N' ON '
                + QUOTENAME(@SchemaName) + N'.' + QUOTENAME(@TableName) + N';'
            FROM sys.indexes i
            INNER JOIN sys.index_columns ic
                ON ic.object_id = i.object_id
               AND ic.index_id = i.index_id
            INNER JOIN sys.columns c
                ON c.object_id = ic.object_id
               AND c.column_id = ic.column_id
            WHERE i.object_id = @ObjectId
              AND c.name = N'CUSTOMER_CODE'
              AND i.is_primary_key = 0
              AND i.is_unique_constraint = 0;
            IF @Sql <> N'' EXEC sys.sp_executesql @Sql;

            SET @Sql = N'ALTER TABLE ' + QUOTENAME(@SchemaName) + N'.' + QUOTENAME(@TableName)
                + N' DROP COLUMN [CUSTOMER_CODE];';
            EXEC sys.sp_executesql @Sql;
        END;

        FETCH NEXT FROM target_cursor INTO @SchemaName, @TableName;
    END;

    CLOSE target_cursor;
    DEALLOCATE target_cursor;
    COMMIT TRANSACTION;
END TRY
BEGIN CATCH
    IF CURSOR_STATUS('local', 'target_cursor') >= 0
    BEGIN
        CLOSE target_cursor;
        DEALLOCATE target_cursor;
    END;
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    THROW;
END CATCH;
