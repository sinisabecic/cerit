SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.48.0: brisanje kontakt osobe (tHE_SetSubjContact) - Sifarnici - Kontakt osobe - Obrisi. Bez transakcije.
-- Ne brise se kontakt osoba sa prijavom (korisnik Pantheona - brise se u Korisnici) ni osoba na koju stranim kljucem pokazuje
-- neka druga tabela. Brisu se njene adrese / telefoni (tHE_SetSubjContactAddress) pa ona. @dry = 1: samo provjera.
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @n int, @i int, @obj nvarchar(300), @cond nvarchar(max);
DECLARE @chk TABLE (Rb int IDENTITY(1, 1), Stavka nvarchar(300), Broj int);
DECLARE @subj varchar(30), @no int, @login sysname, @name nvarchar(300);
SELECT @subj = acSubject, @no = anNo, @login = acUserId, @name = LTRIM(RTRIM(ISNULL(acName, N'') + N' ' + ISNULL(acSurname, N'')))
FROM dbo.tHE_SetSubjContact WHERE anUserID = @id;
DECLARE @addr int = (SELECT COUNT(*) FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj AND anNo = @no);
IF @subj IS NULL SET @err = N'Kontakt osoba Id ' + CAST(@id AS nvarchar(10)) + N' ne postoji.';
ELSE IF @login IS NOT NULL SET @err = N'Kontakt osoba je korisnik Pantheona (prijava ' + @login + N') - briše se u Šifarnici - Korisnici (ili deaktivira).';
ELSE
BEGIN
    DECLARE @fk TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Cond nvarchar(max));
    INSERT INTO @fk (Obj, Cond)
    SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name),
           STRING_AGG(CAST(N'p.' + QUOTENAME(pc.name) + N' = c.' + QUOTENAME(rc.name) AS nvarchar(max)), N' AND ')
    FROM sys.foreign_keys f
        JOIN sys.foreign_key_columns k ON k.constraint_object_id = f.object_id
        JOIN sys.tables t ON t.object_id = f.parent_object_id
        JOIN sys.columns pc ON pc.object_id = k.parent_object_id AND pc.column_id = k.parent_column_id
        JOIN sys.columns rc ON rc.object_id = k.referenced_object_id AND rc.column_id = k.referenced_column_id
    WHERE f.referenced_object_id = OBJECT_ID('dbo.tHE_SetSubjContact') AND f.parent_object_id <> f.referenced_object_id
      AND f.parent_object_id <> ISNULL(OBJECT_ID('dbo.tHE_SetSubjContactAddress'), 0)
    GROUP BY f.object_id, t.schema_id, t.name;
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @fk), 0)
    BEGIN
        SELECT @obj = Obj, @cond = Cond FROM @fk WHERE Rb = @i;
        SET @n = 0;
        BEGIN TRY
            SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' p JOIN dbo.tHE_SetSubjContact c ON ' + @cond + N' WHERE c.anUserID = @id;';
            EXEC sp_executesql @sql, N'@id int, @n int OUTPUT', @id, @n OUTPUT;
        END TRY
        BEGIN CATCH SET @n = -1; END CATCH
        IF @n <> 0 INSERT INTO @chk (Stavka, Broj) VALUES (@obj, @n);
        SET @i += 1;
    END
    IF EXISTS (SELECT 1 FROM @chk) SET @err = N'Na kontakt osobu pokazuju drugi podaci u bazi - ne briše se. Deaktiviraj je (Aktivna = NE).';
END

IF @err IS NULL AND @dry = 0
BEGIN
    BEGIN TRY
        IF @addr > 0 DELETE FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj AND anNo = @no;
        DELETE FROM dbo.tHE_SetSubjContact WHERE anUserID = @id AND acUserId IS NULL;
        IF @@ROWCOUNT <> 1 THROW 50001, 'Kontakt osoba nije obrisana.', 1;
    END TRY
    BEGIN CATCH
        SET @err = N'Brisanje nije uspjelo: ' + ERROR_MESSAGE();
    END CATCH
END

SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@name, N'') AS Ime,
       ISNULL(@subj, '') AS Subjekat, @no AS Rb, ISNULL(@addr, 0) AS Adresa, DB_NAME() AS Baza;
SELECT Stavka, Broj FROM @chk ORDER BY Rb;
