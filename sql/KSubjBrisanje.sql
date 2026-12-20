SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.48.0: brisanje kupca / subjekta (tHE_SetSubj) - Sifarnici - Kupci - Obrisi. Bez transakcije.
-- Brise se SAMO subjekat na koji ne pokazuje nista drugo u bazi: pretrazuju se sve tabele (osim _Undo) i sve kolone
-- sa sifrom subjekta (tekst 30-60 znakova, naziv ac...): dokumenti, stavke, zalihe, cijene, artikli, drugi subjekti...
-- Kontakt osobe tog subjekta (bez prijave) se brisu zajedno sa njim; subjekat sa korisnikom Pantheona se ne brise.
-- Dnevnici (tabele ...Log, ...LogEvents) i selekcije (tPA_Selection...) se ne gledaju: zapis u dnevniku ne smeta brisanju.
-- Subjekat sa istorijom se samo deaktivira (Aktivan = NE). @dry = 1: samo podaci za potvrdu (bez pretrage veza).
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @n int, @i int, @obj nvarchar(300), @cond nvarchar(max);
DECLARE @chk TABLE (Rb int IDENTITY(1, 1), Stavka nvarchar(300), Broj int);
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(200), Status varchar(10), Poruka nvarchar(2000));
DECLARE @name nvarchar(255) = (SELECT TOP 1 ISNULL(acName2, '') FROM dbo.tHE_SetSubj WHERE acSubject = @subj);
DECLARE @cnt int = (SELECT COUNT(*) FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj);
DECLARE @users nvarchar(1000) = (SELECT STRING_AGG(CAST(acUserId AS nvarchar(max)), N', ') FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND acUserId IS NOT NULL);
DECLARE @addr int = (SELECT COUNT(*) FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj);
IF @name IS NULL SET @err = N'Subjekat "' + ISNULL(@subj, '') + N'" ne postoji.';
ELSE IF @users IS NOT NULL SET @err = N'Subjekat ima korisnika Pantheona (' + @users + N') - korisnik se briše u Šifarnici - Korisnici (ili deaktivira).';

IF @err IS NULL AND @dry = 0
BEGIN
    -- veze: sve tabele sa redovima, kolone ac... tekst 30-60 znakova; svoje tabele (subjekat, njegove kontakt osobe i adrese) bez svojih redova
    DECLARE @t TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Cond nvarchar(max));
    INSERT INTO @t (Obj, Cond)
    SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name),
           CASE WHEN t.name IN ('tHE_SetSubj', 'tHE_SetSubjContact', 'tHE_SetSubjContactAddress') THEN N'acSubject <> @s AND (' ELSE N'(' END +
           STRING_AGG(CAST(QUOTENAME(c.name) + N' = @s' AS nvarchar(max)), N' OR ') + N')'
    FROM sys.tables t
        JOIN sys.columns c ON c.object_id = t.object_id
    WHERE t.is_ms_shipped = 0 AND t.name NOT LIKE '%[_]Undo' AND c.name LIKE 'ac%' AND c.is_computed = 0
      AND t.name COLLATE Latin1_General_CS_AS NOT LIKE '%Log' AND t.name COLLATE Latin1_General_CS_AS NOT LIKE '%LogEvents' AND t.name NOT LIKE 'tPA[_]Selection%'
      AND TYPE_NAME(c.system_type_id) IN ('varchar', 'char', 'nvarchar', 'nchar')
      AND (CASE WHEN TYPE_NAME(c.system_type_id) IN ('nvarchar', 'nchar') THEN c.max_length / 2 ELSE c.max_length END) BETWEEN 30 AND 60
      AND EXISTS (SELECT 1 FROM sys.partitions p WHERE p.object_id = t.object_id AND p.index_id IN (0, 1) AND p.rows > 0)
    GROUP BY t.object_id, t.schema_id, t.name;
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @t), 0)
    BEGIN
        SELECT @obj = Obj, @cond = Cond FROM @t WHERE Rb = @i;
        SET @n = 0;
        BEGIN TRY
            SET @sql = N'SELECT @n = COUNT(*) FROM (SELECT TOP 100 1 AS x FROM ' + @obj + N' WHERE ' + @cond + N') z;';
            EXEC sp_executesql @sql, N'@s varchar(30), @n int OUTPUT', @subj, @n OUTPUT;
        END TRY
        BEGIN CATCH SET @n = -1; END CATCH
        IF @n <> 0 INSERT INTO @chk (Stavka, Broj) VALUES (@obj, @n);
        SET @i += 1;
    END
    IF EXISTS (SELECT 1 FROM @chk)
        SET @err = N'Na subjekat pokazuju drugi podaci u bazi - ne briše se. Deaktiviraj ga (Aktivan = NE): istorija ostaje ispravna.';
    ELSE
    BEGIN
        BEGIN TRY
            IF @addr > 0 DELETE FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj;
            IF @cnt > 0 DELETE FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND acUserId IS NULL;
            DELETE FROM dbo.tHE_SetSubj WHERE acSubject = @subj;
            IF @@ROWCOUNT <> 1 THROW 50001, 'Subjekat nije obrisan.', 1;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Subjekat', 'OK', N'Obrisan' + CASE WHEN @cnt > 0 THEN N', sa ' + CAST(@cnt AS nvarchar(10)) + N' kontakt osoba' ELSE N'' END + N'.');
        END TRY
        BEGIN CATCH
            SET @err = N'Brisanje nije uspjelo: ' + ERROR_MESSAGE();
        END CATCH
    END
END

SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@name, N'') AS Naziv,
       ISNULL(@cnt, 0) AS KontaktOsoba, ISNULL(@addr, 0) AS Adresa, DB_NAME() AS Baza;
SELECT Stavka, Broj FROM @chk ORDER BY Rb;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
