SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 4.21.0: brisanje nacina dostave (tHE_SetDelMet). Bez transakcije.
-- Brise se SAMO nacin koji se nigdje ne koristi: sve tabele (osim _Undo) sa kolonom sifre dostave (ac...Delivery, 2+ znaka: dokumenti,
-- narudzbe, subjekti, vrste subjekata...) i sve kolone koje stranim kljucem pokazuju na sifarnik. Ostali se deaktiviraju.
-- @dry = 1: samo provjera veza. Parametri: @code, @dry
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @n int, @i int, @obj nvarchar(300), @cond nvarchar(max);
DECLARE @chk TABLE (Rb int IDENTITY(1, 1), Stavka nvarchar(300), Broj int);
DECLARE @t TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Cond nvarchar(max));
DECLARE @row nvarchar(1000) = (SELECT TOP 1 CONCAT('naziv=', acName, '; transport=', acTransport, '; atena=', acATActive, '; aktivan=', acActive) FROM dbo.tHE_SetDelMet WHERE acDelivery = @code);
IF LTRIM(RTRIM(ISNULL(@code, ''))) = '' SET @err = N'Način dostave bez šifre se ne briše (Pantheon ga koristi kao "nije izabrano").';
ELSE IF @row IS NULL SET @err = N'Način dostave "' + @code + N'" ne postoji.';
IF @err IS NULL
BEGIN
    INSERT INTO @t (Obj, Cond)
    SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name),
           STRING_AGG(CAST(QUOTENAME(c.name) + N' = @s' AS nvarchar(max)), N' OR ')
    FROM sys.tables t
        JOIN sys.columns c ON c.object_id = t.object_id
    WHERE t.is_ms_shipped = 0 AND t.name NOT LIKE '%[_]Undo' AND t.object_id <> OBJECT_ID('dbo.tHE_SetDelMet')
      AND TYPE_NAME(c.system_type_id) IN ('varchar', 'char', 'nvarchar', 'nchar')
      AND ((c.name LIKE 'ac%Delivery' AND c.max_length >= 2)
           OR EXISTS (SELECT 1 FROM sys.foreign_key_columns f WHERE f.parent_object_id = c.object_id AND f.parent_column_id = c.column_id
                                                                AND f.referenced_object_id = OBJECT_ID('dbo.tHE_SetDelMet')))
    GROUP BY t.schema_id, t.name;
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @t), 0)
    BEGIN
        SELECT @obj = Obj, @cond = Cond FROM @t WHERE Rb = @i;
        SET @n = 0;
        BEGIN TRY
            SET @sql = N'SELECT @n = COUNT(*) FROM (SELECT TOP 1000 1 AS x FROM ' + @obj + N' WHERE ' + @cond + N') z;';
            EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @code, @n OUTPUT;
        END TRY
        BEGIN CATCH SET @n = -1; END CATCH
        IF @n <> 0 INSERT INTO @chk (Stavka, Broj) VALUES (REPLACE(REPLACE(REPLACE(@obj, N'[dbo].', N''), N'[', N''), N']', N''), @n);
        SET @i += 1;
    END
    IF EXISTS (SELECT 1 FROM @chk) SET @err = N'Način dostave se koristi - ne briše se. Deaktiviraj ga: stari dokumenti ostaju ispravni, a na nove se više ne bira.';
    ELSE IF @dry = 0
    BEGIN
        BEGIN TRY
            DELETE FROM dbo.tHE_SetDelMet WHERE acDelivery = @code;
            IF EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @code) SET @err = N'Način dostave nije obrisan.';
        END TRY
        BEGIN CATCH
            SET @err = N'Brisanje nije uspjelo: ' + ERROR_MESSAGE();
        END CATCH
    END
END
SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@row, N'') AS Podaci, DB_NAME() AS Baza;
SELECT Stavka, Broj FROM @chk ORDER BY CASE WHEN Broj < 0 THEN 1 ELSE 0 END, Broj DESC, Stavka;
