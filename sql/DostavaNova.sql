SET NOCOUNT ON;
-- Cer IT 4.21.0: novi nacin dostave (tHE_SetDelMet) - Sifarnici - Nacini dostave. Jedan INSERT, bez transakcije.
-- Upisuju se poznate kolone + obavezne kolone bez podrazumijevane vrijednosti, da upis ne zavisi od verzije Pantheona.
-- Parametri: @code, @name, @transport, @atena, @active, @dry (1 = samo provjera)
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max);
SET @code = LTRIM(RTRIM(ISNULL(@code, '')));
SET @name = LTRIM(RTRIM(ISNULL(@name, '')));
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));
IF @code = '' OR LEN(@code) > 2 SET @err = N'Šifra mora imati 1 ili 2 znaka.';
ELSE IF @name = '' SET @err = N'Upiši naziv.';
ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @code)
    SET @err = N'Šifra "' + @code + N'" već postoji: ' + ISNULL((SELECT TOP 1 acName FROM dbo.tHE_SetDelMet WHERE acDelivery = @code), '') + N'.';
DECLARE @same varchar(200) = (SELECT TOP 1 acDelivery FROM dbo.tHE_SetDelMet WHERE acName = @name ORDER BY acDelivery);

IF @err IS NULL AND @dry = 0
BEGIN
    BEGIN TRY
        DECLARE @known TABLE (c sysname PRIMARY KEY, v nvarchar(200));
        INSERT INTO @known (c, v) VALUES
            ('acDelivery', '@code'), ('acName', '@name'), ('acTransport', 'CASE WHEN @transport = 1 THEN ''T'' ELSE ''F'' END'),
            ('acATActive', 'CASE WHEN @atena = 1 THEN ''T'' ELSE ''F'' END'), ('acActive', 'CASE WHEN @active = 1 THEN ''T'' ELSE ''F'' END'),
            ('adTimeIns', 'GETDATE()'), ('anUserIns', '@uid'), ('adTimeChg', 'GETDATE()'), ('anUserChg', '@uid');
        DECLARE @cols nvarchar(max), @vals nvarchar(max);
        SELECT @cols = STRING_AGG(CAST(QUOTENAME(c.name) AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY c.column_id),
               @vals = STRING_AGG(CAST(COALESCE(k.v,
                           CASE WHEN TYPE_NAME(c.system_type_id) IN ('tinyint', 'smallint', 'int', 'bigint') AND (c.name = 'anQId' OR uq.u = 1) THEN N'(SELECT ISNULL(MAX(z.' + QUOTENAME(c.name) + N'), 0) + 1 FROM dbo.tHE_SetDelMet z)' END,
                           CASE WHEN TYPE_NAME(c.system_type_id) IN ('bit', 'tinyint', 'smallint', 'int', 'bigint', 'decimal', 'numeric', 'money', 'smallmoney', 'float', 'real') THEN '0'
                                WHEN TYPE_NAME(c.system_type_id) IN ('datetime', 'smalldatetime', 'date', 'datetime2', 'datetimeoffset') THEN 'GETDATE()'
                                WHEN TYPE_NAME(c.system_type_id) IN ('varbinary', 'binary', 'image') THEN '0x'
                                WHEN TYPE_NAME(c.system_type_id) = 'uniqueidentifier' THEN 'NEWID()'
                                ELSE '''''' END) AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY c.column_id)
        FROM sys.columns c
            LEFT JOIN @known k ON k.c = c.name
                OUTER APPLY (SELECT TOP 1 1 AS u FROM sys.index_columns ic JOIN sys.indexes ix ON ix.object_id = ic.object_id AND ix.index_id = ic.index_id
                             WHERE ic.object_id = c.object_id AND ic.column_id = c.column_id AND ix.is_unique = 1) uq  -- 3.48.0: jedinstvena brojcana / anQId = najveca + 1
        WHERE c.object_id = OBJECT_ID('dbo.tHE_SetDelMet') AND c.is_identity = 0 AND c.is_computed = 0
          AND TYPE_NAME(c.system_type_id) NOT IN ('timestamp', 'rowversion')
          AND (k.c IS NOT NULL OR (c.is_nullable = 0 AND c.default_object_id = 0));
        SET @sql = N'INSERT INTO dbo.tHE_SetDelMet (' + @cols + N') VALUES (' + @vals + N');';
        EXEC sp_executesql @sql, N'@code varchar(2), @name varchar(100), @transport bit, @atena bit, @active bit, @uid int',
            @code, @name, @transport, @atena, @active, @uid;
        IF NOT EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @code) SET @err = N'Način dostave nije upisan.';
    END TRY
    BEGIN CATCH
        SET @err = N'Upis nije uspio: ' + ERROR_MESSAGE();
    END CATCH
END
SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, @code AS Sifra, ISNULL(@same, '') AS IstiNaziv, DB_NAME() AS Baza;
