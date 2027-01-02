SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 4.22.0: nova sifra nacina dostave (tHE_SetDelMet.acDelivery) - Sifarnici - Nacini dostave. Bez transakcije.
-- Isti postupak kao KSubjSifra.sql (sifra kupca). Veze: strani kljucevi na tHE_SetDelMet(acDelivery), Pantheonova mapa veza
-- (tPA_SysRef) i kolone acDelivery / acSuppDelivery (2 znaka) koje nisu ni u jednom od ta dva spiska.
--   1) Jedan UPDATE sifre u tHE_SetDelMet: kaskadne veze i Pantheonovi trigeri rade u istoj naredbi - sve ili nista.
--   2) Veze koje baza ne mijenja sama: svaka svojim UPDATE-om; ako neki ne uspije, sve se vraca na staru sifru.
--   3) Na kraju provjera: veze u kojima je ostala stara sifra.
-- Odbija se: veza bez kaskade sa redovima ove sifre, nova sifra koja vec postoji ili je vec na nekom zapisu. _Undo se ne dira.
-- @old = sadasnja sifra, @newN = nova (nvarchar - provjera znakova), @dry = 1: samo provjera, bez izmjena.
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @i int, @n int, @m int, @o int;
DECLARE @obj nvarchar(300), @tab sysname, @col sysname, @cond nvarchar(400), @fail nvarchar(2000) = NULL;
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(300), Status varchar(10), Poruka nvarchar(2000));
DECLARE @info TABLE (Rb int IDENTITY(1, 1), Stavka nvarchar(1000), Broj int);
DECLARE @ref TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Tab sysname, Col sysname, Nacin varchar(12), Izvor nvarchar(300), Cond nvarchar(400),
                    Redova int, RedovaNovo int, Vlastiti int, Napomena nvarchar(1000), Status varchar(10), Poruka nvarchar(1000));
DECLARE @fk TABLE (Tab sysname, Col sysname, Nacin varchar(12), Rang int, Izvor nvarchar(300), Obj nvarchar(300));
DECLARE @sr TABLE (Tab nvarchar(300), Col nvarchar(600), Kask varchar(10), Cond nvarchar(600));

SET @old = ISNULL(@old, '');
SET @newN = LTRIM(RTRIM(ISNULL(@newN, N'')));
DECLARE @nw varchar(60) = CAST(@newN AS varchar(60));
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));
DECLARE @name nvarchar(255);
SELECT @name = ISNULL(acName, N'') FROM dbo.tHE_SetDelMet WHERE acDelivery = @old;
DECLARE @exName nvarchar(255) = (SELECT TOP 1 ISNULL(acName, N'') FROM dbo.tHE_SetDelMet WHERE acDelivery = @nw);
DECLARE @insteadOf bit = CASE WHEN EXISTS (SELECT 1 FROM sys.triggers tr JOIN sys.trigger_events te ON te.object_id = tr.object_id
                                           WHERE tr.parent_id = OBJECT_ID('dbo.tHE_SetDelMet') AND tr.is_instead_of_trigger = 1 AND tr.is_disabled = 0
                                             AND te.type_desc = 'UPDATE') THEN 1 ELSE 0 END;

IF LTRIM(RTRIM(@old)) = '' SET @err = N'Način dostave bez šifre se ne mijenja (Pantheon ga koristi kao "nije izabrano").';
ELSE IF @name IS NULL SET @err = N'Način dostave "' + @old + N'" ne postoji.';
ELSE IF @newN = N'' SET @err = N'Upiši novu šifru.';
ELSE IF LEN(@newN) > 2 SET @err = N'Šifra načina dostave može imati najviše 2 znaka (upisano ' + CAST(LEN(@newN) AS nvarchar(10)) + N').';
ELSE IF CAST(@nw AS nvarchar(60)) COLLATE Latin1_General_BIN2 <> @newN COLLATE Latin1_General_BIN2
    SET @err = N'Nova šifra ima znak koji baza ne može da upiše (kodna strana baze) - promijeni ga.';
ELSE IF PATINDEX(N'%[<>''":/\|?*' + NCHAR(9) + NCHAR(10) + NCHAR(13) + N']%', @newN) > 0
    SET @err = N'Šifra ne smije imati znakove < > '' " : / \ | ? * ni tab / novi red.';
ELSE IF CAST(@nw AS varbinary(60)) = CAST(@old AS varbinary(60)) SET @err = N'Nova šifra je ista kao sadašnja.';
ELSE IF @nw = @old SET @err = N'Nova šifra se razlikuje samo po velikim / malim slovima (ili kvačicama) - baza takve šifre smatra istim, pa se ta promjena ne radi.';
ELSE IF @exName IS NOT NULL SET @err = N'Šifra "' + @newN + N'" već postoji (' + @exName + N').';

-- ---------- veze ----------
IF @err IS NULL
BEGIN
    -- 1) strani kljucevi na tHE_SetDelMet(acDelivery); vise kljuceva na istoj koloni: vazi najstroziji
    INSERT INTO @fk (Tab, Col, Nacin, Rang, Izvor, Obj)
    SELECT t.name, pc.name,
           CASE WHEN f.is_disabled = 1 AND t.name LIKE '%[_]Undo' THEN 'ISTORIJA' WHEN f.is_disabled = 1 THEN 'RUCNO' WHEN f.parent_object_id = f.referenced_object_id THEN 'SAM'
                WHEN f.update_referential_action = 1 THEN 'KASKADA' WHEN f.update_referential_action IN (2, 3) THEN 'NULA' ELSE 'BLOK' END,
           CASE WHEN f.is_disabled = 1 THEN 1 WHEN f.parent_object_id = f.referenced_object_id THEN 3 WHEN f.update_referential_action = 1 THEN 0
                WHEN f.update_referential_action IN (2, 3) THEN 5 ELSE 4 END,
           N'strani ključ ' + f.name + CASE WHEN f.is_disabled = 1 THEN N' (isključen)' WHEN f.update_referential_action = 1 THEN N' (kaskadna izmjena)'
                                            WHEN f.update_referential_action IN (2, 3) THEN N' (pri izmjeni briše vezu)' ELSE N'' END,
           QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name)
    FROM sys.foreign_keys f
        JOIN sys.foreign_key_columns k ON k.constraint_object_id = f.object_id
        JOIN sys.tables t ON t.object_id = f.parent_object_id
        JOIN sys.columns pc ON pc.object_id = k.parent_object_id AND pc.column_id = k.parent_column_id
        JOIN sys.columns rc ON rc.object_id = k.referenced_object_id AND rc.column_id = k.referenced_column_id
    WHERE f.referenced_object_id = OBJECT_ID('dbo.tHE_SetDelMet') AND rc.name = 'acDelivery'
      AND NOT EXISTS (SELECT 1 FROM sys.foreign_key_columns k2 WHERE k2.constraint_object_id = f.object_id AND k2.constraint_column_id > 1);
    INSERT INTO @ref (Obj, Tab, Col, Nacin, Izvor)
    SELECT x.Obj, x.Tab, x.Col, x.Nacin, x.Izvor
    FROM (SELECT Obj, Tab, Col, Nacin, Izvor, ROW_NUMBER() OVER (PARTITION BY Tab, Col ORDER BY Rang DESC) AS rn FROM @fk) x
    WHERE x.rn = 1;

    -- 2) Pantheonova mapa veza (tPA_SysRef): veze koje nisu strani kljuc u bazi
    IF OBJECT_ID('dbo.tPA_SysRef', 'U') IS NOT NULL
    BEGIN TRY
        INSERT INTO @sr (Tab, Col, Kask, Cond)
        EXEC sp_executesql N'SELECT DISTINCT LTRIM(RTRIM(r.acDetailTable)), LTRIM(RTRIM(r.acDetailField)), LTRIM(RTRIM(ISNULL(r.acRefCascadeUpdate, ''''))),
                                    NULLIF(LTRIM(RTRIM(ISNULL(r.acDetailWhere, ''''))), '''')
                             FROM dbo.tPA_SysRef r
                             WHERE LTRIM(RTRIM(r.acMasterTable)) IN (''tHE_SetDelMet'', ''dbo.tHE_SetDelMet'', ''[dbo].[tHE_SetDelMet]'')
                               AND LTRIM(RTRIM(r.acMasterField)) IN (''acDelivery'', ''[acDelivery]'')';
        UPDATE @sr SET Tab = REPLACE(REPLACE(CASE WHEN Tab LIKE 'dbo.%' THEN SUBSTRING(Tab, 5, 300) WHEN Tab LIKE '[[]dbo].%' THEN SUBSTRING(Tab, 7, 300) ELSE Tab END, '[', ''), ']', ''),
                       Col = REPLACE(REPLACE(Col, '[', ''), ']', '');
        INSERT INTO @ref (Obj, Tab, Col, Nacin, Izvor, Cond, Napomena)
        SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name), t.name, c.name,
               CASE WHEN s.Cond LIKE '%;%' OR s.Cond LIKE '%--%' OR s.Cond LIKE '%/*%' THEN 'NE'
                    WHEN s.Kask IN ('T', 'D', '1', 'Y') THEN 'PANTHEON' ELSE 'NE' END,
               N'Pantheonova mapa veza (tPA_SysRef)' + CASE WHEN s.Kask IN ('T', 'D', '1', 'Y') THEN N'' ELSE N', bez kaskadne izmjene' END,
               CASE WHEN s.Cond LIKE '%;%' OR s.Cond LIKE '%--%' OR s.Cond LIKE '%/*%' THEN NULL ELSE s.Cond END,
               CASE WHEN s.Cond LIKE '%;%' OR s.Cond LIKE '%--%' OR s.Cond LIKE '%/*%' THEN N'uslov veze nije prihvaćen: ' + LEFT(s.Cond, 200) END
        FROM @sr s
            JOIN sys.tables t ON t.name = s.Tab AND t.schema_id = SCHEMA_ID('dbo')
            JOIN sys.columns c ON c.object_id = t.object_id AND c.name = s.Col
        WHERE s.Col NOT LIKE '%,%' AND t.name NOT LIKE '%[_]Undo'
          AND NOT (t.name = 'tHE_SetDelMet' AND c.name = 'acDelivery')
          AND TYPE_NAME(c.system_type_id) IN ('varchar', 'char', 'nvarchar', 'nchar')
          AND NOT EXISTS (SELECT 1 FROM @ref x WHERE x.Tab = t.name AND x.Col = c.name);
    END TRY
    BEGIN CATCH
        INSERT INTO @info (Stavka, Broj) VALUES (N'Pantheonova mapa veza (tPA_SysRef) nije pročitana: ' + ERROR_MESSAGE(), -1);
    END CATCH

    -- 2a) ostale kolone sifre dostave, po nazivu (bez svojih tabela sa prefiksom _ - one su samo informacija)
    INSERT INTO @ref (Obj, Tab, Col, Nacin, Izvor)
    SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name), t.name, c.name, 'KOLONA', N'kolona šifre dostave (bez veze u bazi)'
    FROM sys.tables t JOIN sys.columns c ON c.object_id = t.object_id
    WHERE t.is_ms_shipped = 0 AND t.schema_id = SCHEMA_ID('dbo') AND t.name NOT LIKE '[_]%' AND t.name NOT LIKE '%[_]Undo' AND t.name <> 'tHE_SetDelMet'
      AND c.name IN ('acDelivery', 'acSuppDelivery') AND c.is_computed = 0
      AND TYPE_NAME(c.system_type_id) IN ('varchar', 'char') AND c.max_length = 2
      AND NOT EXISTS (SELECT 1 FROM @ref x WHERE x.Tab = t.name AND x.Col = c.name);

    -- 3) koliko redova ima staru (i novu) sifru; Vlastiti: veza sifarnika na samog sebe
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @ref), 0)
    BEGIN
        SELECT @obj = Obj, @tab = Tab, @col = Col, @cond = Cond FROM @ref WHERE Rb = @i;
        SET @n = NULL; SET @m = NULL; SET @o = 0;
        BEGIN TRY
            IF NOT EXISTS (SELECT 1 FROM sys.partitions p WHERE p.object_id = OBJECT_ID(@obj) AND p.index_id IN (0, 1) AND p.rows > 0)
                SELECT @n = 0, @m = 0;
            ELSE
            BEGIN
                SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WITH (NOLOCK) WHERE ' + QUOTENAME(@col) + N' = @s'
                         + CASE WHEN @tab = 'tHE_SetDelMet' THEN N' AND acDelivery <> @s' ELSE N'' END + ISNULL(N' AND (' + @cond + N')', N'') + N';';
                EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @old, @n OUTPUT;
                -- nova sifra u veze koje baza ne cuva (strani kljuc bi takve redove odbio)
                SET @m = 0;
                IF (SELECT Nacin FROM @ref WHERE Rb = @i) IN ('PANTHEON', 'RUCNO', 'KOLONA', 'NE')
                BEGIN
                    SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WITH (NOLOCK) WHERE ' + QUOTENAME(@col) + N' = @s' + ISNULL(N' AND (' + @cond + N')', N'') + N';';
                    EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @nw, @m OUTPUT;
                END
                IF @tab = 'tHE_SetDelMet'
                BEGIN
                    SET @sql = N'SELECT @n = COUNT(*) FROM dbo.tHE_SetDelMet WHERE acDelivery = @s AND ' + QUOTENAME(@col) + N' = @s;';
                    EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @old, @o OUTPUT;
                END
            END
            UPDATE @ref SET Redova = @n, RedovaNovo = @m, Vlastiti = @o WHERE Rb = @i;
        END TRY
        BEGIN CATCH
            SET @fail = ERROR_MESSAGE();
            -- uslov iz Pantheonove mape se ne moze primijeniti: bez uslova - ako nema redova sa starom sifrom, veza ne smeta
            IF @cond IS NOT NULL
            BEGIN TRY
                SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WITH (NOLOCK) WHERE ' + QUOTENAME(@col) + N' = @s;';
                EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @old, @n OUTPUT;
                UPDATE @ref SET Nacin = 'NE', Cond = NULL, Redova = @n, RedovaNovo = 0, Vlastiti = 0,
                                Napomena = CASE WHEN @n > 0 THEN N'uslov veze iz Pantheonove mape se ne može primijeniti (' + @fail + N')' END
                WHERE Rb = @i;
                SET @fail = NULL;
            END TRY
            BEGIN CATCH
            END CATCH
            IF @fail IS NOT NULL UPDATE @ref SET Redova = -1, RedovaNovo = -1, Vlastiti = 0, Napomena = N'nije provjereno: ' + @fail WHERE Rb = @i;
            SET @fail = NULL;
        END CATCH
        SET @i += 1;
    END

    -- 4) sta sprecava promjenu
    UPDATE @ref SET Napomena = N'veza bez kaskadne izmjene: SQL Server ne dozvoljava promjenu šifre dok ovi redovi pokazuju na nju'
    WHERE Nacin = 'BLOK' AND Redova > 0 AND @insteadOf = 0;
    UPDATE @ref SET Napomena = N'drugi načini dostave pokazuju na ovaj - promijeni ih prvo u Pantheonu'
    WHERE Nacin = 'SAM' AND Redova > 0 AND @insteadOf = 0;
    UPDATE @ref SET Napomena = ISNULL(Napomena, N'Pantheonova mapa veza: veza se ne mijenja kaskadno')
    WHERE Nacin = 'NE' AND Redova > 0;
    UPDATE @ref SET Napomena = N'strani ključ bi pri promjeni šifre obrisao vezu (SET NULL / SET DEFAULT) - šifru promijeni u Pantheonu'
    WHERE Nacin = 'NULA' AND Redova > 0;
    UPDATE @ref SET Napomena = N'istorija izmjena (_Undo) - ostaje stara šifra, Cer IT je ne mijenja'
    WHERE Nacin = 'ISTORIJA' AND Redova > 0;
    UPDATE @ref SET Napomena = ISNULL(Napomena + N'; ', N'') + N'već postoje redovi sa novom šifrom (' + CAST(RedovaNovo AS nvarchar(10)) + N') - spojili bi se sa ovim načinom dostave'
    WHERE RedovaNovo > 0;
    IF EXISTS (SELECT 1 FROM @ref WHERE (Nacin IN ('BLOK', 'SAM') AND Redova > 0 AND @insteadOf = 0) OR (Nacin IN ('NE', 'NULA') AND Redova > 0)
                                        OR RedovaNovo > 0 OR (Redova < 0 AND Nacin <> 'ISTORIJA'))
        SET @err = N'Šifra se ne može promijeniti iz Cer IT-a - razlozi su u spisku veza. Ništa nije mijenjano.';

    -- 5) samo informacija (ne mijenja se): svoje tabele (prefiks _) sa istom sifrom
    DECLARE @own TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Col sysname);
    INSERT INTO @own (Obj, Col)
    SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name), c.name
    FROM sys.tables t JOIN sys.columns c ON c.object_id = t.object_id
    WHERE t.is_ms_shipped = 0 AND t.name LIKE '[_]%' AND t.name NOT LIKE '%[_]Undo'
      AND TYPE_NAME(c.system_type_id) IN ('varchar', 'char', 'nvarchar', 'nchar')
      AND c.name IN ('acDelivery', 'acSuppDelivery')
      AND NOT EXISTS (SELECT 1 FROM @ref x WHERE x.Tab = t.name AND x.Col = c.name);
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @own), 0)
    BEGIN
        SELECT @obj = Obj, @col = Col FROM @own WHERE Rb = @i;
        BEGIN TRY
            SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WITH (NOLOCK) WHERE ' + QUOTENAME(@col) + N' = @s;';
            EXEC sp_executesql @sql, N'@s nvarchar(2), @n int OUTPUT', CAST(@old AS nvarchar(30)), @n OUTPUT;
            IF @n > 0 INSERT INTO @info (Stavka, Broj) VALUES (N'Svoja tabela ' + @obj + N' (kolona ' + @col + N') - ne mijenja se', @n);
        END TRY
        BEGIN CATCH END CATCH
        SET @i += 1;
    END
END

-- ---------- promjena ----------
DECLARE @renamed bit = 0;
IF @err IS NULL AND @dry = 0
BEGIN
    -- 1) sifra u tHE_SetDelMet (i kolone ovog reda koje pokazuju na njega samog, npr. platilac = on sam): jedna naredba
    DECLARE @set nvarchar(max) = N'acDelivery = @nw';
    SELECT @set = @set + ISNULL(N', ' + STRING_AGG(CAST(QUOTENAME(Col) + N' = CASE WHEN ' + QUOTENAME(Col) + N' = @old THEN @nw ELSE ' + QUOTENAME(Col) + N' END' AS nvarchar(max)), N', '), N'')
    FROM @ref WHERE Tab = 'tHE_SetDelMet' AND Vlastiti > 0 AND Nacin IN ('SAM', 'BLOK', 'KASKADA');
    IF COL_LENGTH('dbo.tHE_SetDelMet', 'adTimeChg') IS NOT NULL SET @set += N', adTimeChg = GETDATE()';
    IF COL_LENGTH('dbo.tHE_SetDelMet', 'anUserChg') IS NOT NULL SET @set += N', anUserChg = ISNULL(@uid, anUserChg)';
    BEGIN TRY
        SET @sql = N'UPDATE dbo.tHE_SetDelMet SET ' + @set + N' WHERE acDelivery = @old;';
        EXEC sp_executesql @sql, N'@old varchar(2), @nw varchar(30), @uid int', @old, @nw, @uid;
        -- provjera po stanju u bazi (ne po broju redova - triger na tabeli moze da ga promijeni)
        IF EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @nw) AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @old)
        BEGIN
            SET @renamed = 1;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Šifra u šifarniku načina dostave (i veze sa kaskadnom izmjenom)', 'OK', @old + N' -> ' + @nw);
        END
        ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @old) AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetDelMet WHERE acDelivery = @nw)
            SET @err = N'Šifra nije promijenjena - baza nije prihvatila izmjenu (npr. triger na šifarniku načina dostave). Ništa nije izmijenjeno; šifru promijeni u Pantheonu.';
        ELSE
            SET @err = N'PAŽNJA - neočekivano stanje poslije izmjene: provjeri načine dostave "' + @old + N'" i "' + @nw + N'" u Pantheonu.';
    END TRY
    BEGIN CATCH
        SET @err = N'Šifra nije promijenjena - ništa nije izmijenjeno. SQL Server: ' + ERROR_MESSAGE();
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Šifra u šifarniku načina dostave', 'GRESKA', ERROR_MESSAGE());
    END CATCH

    -- 2) veze u kojima je i dalje stara sifra (baza ih nije promijenila sama): svaka svojim UPDATE-om
    IF @err IS NULL
    BEGIN
        SET @i = 1;
        WHILE @fail IS NULL AND @i <= ISNULL((SELECT MAX(Rb) FROM @ref), 0)
        BEGIN
            SET @obj = NULL;
            SELECT @obj = Obj, @col = Col, @cond = Cond FROM @ref WHERE Rb = @i AND Nacin IN ('PANTHEON', 'RUCNO', 'KOLONA');
            IF @obj IS NOT NULL
            BEGIN TRY
                SET @sql = N'UPDATE ' + @obj + N' SET ' + QUOTENAME(@col) + N' = @nw WHERE ' + QUOTENAME(@col) + N' = @old' + ISNULL(N' AND (' + @cond + N')', N'') + N'; SELECT @n = @@ROWCOUNT;';
                EXEC sp_executesql @sql, N'@old varchar(2), @nw varchar(2), @n int OUTPUT', @old, @nw, @n OUTPUT;
                IF @n > 0
                BEGIN
                    UPDATE @ref SET Status = 'OK', Poruka = CAST(@n AS nvarchar(10)) + N' redova promijenjeno posebno' WHERE Rb = @i;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza ' + @obj + N'.' + @col, 'OK', CAST(@n AS nvarchar(10)) + N' redova');
                END
            END TRY
            BEGIN CATCH
                SET @fail = ERROR_MESSAGE();
                UPDATE @ref SET Status = 'GRESKA', Poruka = @fail WHERE Rb = @i;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza ' + @obj + N'.' + @col, 'GRESKA', @fail);
            END CATCH
            SET @i += 1;
        END
        -- 3) nije uspjelo: vracanje - posebno promijenjene veze, pa sifra (kaskadne veze se vrate same)
        IF @fail IS NOT NULL
        BEGIN
            DECLARE @back nvarchar(2000) = NULL;
            SET @i = ISNULL((SELECT MAX(Rb) FROM @ref), 0);
            WHILE @i >= 1
            BEGIN
                SET @obj = NULL;
                SELECT @obj = Obj, @col = Col, @cond = Cond FROM @ref WHERE Rb = @i AND Status = 'OK';
                IF @obj IS NOT NULL
                BEGIN TRY
                    SET @sql = N'UPDATE ' + @obj + N' SET ' + QUOTENAME(@col) + N' = @old WHERE ' + QUOTENAME(@col) + N' = @nw' + ISNULL(N' AND (' + @cond + N')', N'') + N';';
                    EXEC sp_executesql @sql, N'@old varchar(2), @nw varchar(30)', @old, @nw;
                    UPDATE @ref SET Status = 'VRACENO' WHERE Rb = @i;
                END TRY
                BEGIN CATCH
                    SET @back = ISNULL(@back + N'; ', N'') + @obj + N'.' + @col + N': ' + ERROR_MESSAGE();
                END CATCH
                SET @i -= 1;
            END
            BEGIN TRY
                SET @set = N'acDelivery = @old';
                SELECT @set = @set + ISNULL(N', ' + STRING_AGG(CAST(QUOTENAME(Col) + N' = CASE WHEN ' + QUOTENAME(Col) + N' = @nw THEN @old ELSE ' + QUOTENAME(Col) + N' END' AS nvarchar(max)), N', '), N'')
                FROM @ref WHERE Tab = 'tHE_SetDelMet' AND Vlastiti > 0 AND Nacin IN ('SAM', 'BLOK', 'KASKADA');
                SET @sql = N'UPDATE dbo.tHE_SetDelMet SET ' + @set + N' WHERE acDelivery = @nw;';
                EXEC sp_executesql @sql, N'@old varchar(2), @nw varchar(30)', @old, @nw;
                SET @renamed = 0;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje stare šifre', 'OK', @nw + N' -> ' + @old);
            END TRY
            BEGIN CATCH
                SET @back = ISNULL(@back + N'; ', N'') + N'šifra: ' + ERROR_MESSAGE();
            END CATCH
            SET @err = N'Promjena nije uspjela (' + @fail + N').' +
                       CASE WHEN @back IS NULL THEN N' Sve je vraćeno na staru šifru "' + @old + N'".'
                            ELSE N' PAŽNJA - vraćanje nije potpuno: ' + @back + N'. Provjeri šifre "' + @old + N'" i "' + @nw + N'" u Pantheonu.' END;
        END
    END

    -- 4) provjera: veze u kojima je ostala stara sifra
    IF @err IS NULL AND @renamed = 1
    BEGIN
        SET @i = 1;
        WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @ref), 0)
        BEGIN
            SET @obj = NULL;
            SELECT @obj = Obj, @col = Col, @cond = Cond, @tab = Tab FROM @ref WHERE Rb = @i AND Nacin <> 'ISTORIJA';
            IF @obj IS NOT NULL
            BEGIN TRY
                SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WITH (NOLOCK) WHERE ' + QUOTENAME(@col) + N' = @s' + ISNULL(N' AND (' + @cond + N')', N'') + N';';
                EXEC sp_executesql @sql, N'@s varchar(2), @n int OUTPUT', @old, @n OUTPUT;
                IF @n > 0 INSERT INTO @info (Stavka, Broj) VALUES (N'Poslije promjene je u ' + @obj + N' (kolona ' + @col + N') ostala stara šifra', @n);
            END TRY
            BEGIN CATCH END CATCH
            SET @i += 1;
        END
        -- da li je Pantheon (njegov triger) zabiljezio promjenu kljuca - samo informacija, Cer IT tu ne upisuje
        IF OBJECT_ID('dbo.tPA_PrimaryKeyStringChanges', 'U') IS NOT NULL
        BEGIN TRY
            SET @n = 0;
            EXEC sp_executesql N'SELECT @n = COUNT(*) FROM dbo.tPA_PrimaryKeyStringChanges WHERE acTableName LIKE ''%tHE[_]SetDelMet%'' AND acOldKey = @o AND acNewKey = @w AND adCreated >= DATEADD(MINUTE, -10, GETDATE());',
                               N'@o varchar(30), @w varchar(2), @n int OUTPUT', @old, @nw, @n OUTPUT;
            IF @n > 0 INSERT INTO @info (Stavka, Broj) VALUES (N'Pantheon je zabilježio promjenu šifre (tPA_PrimaryKeyStringChanges)', @n);
        END TRY
        BEGIN CATCH END CATCH
    END
END

SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@name, N'') AS Naziv,
       @old AS Stara, ISNULL(CAST(@nw AS nvarchar(60)), N'') AS Nova, @renamed AS Promijenjeno, 
       (SELECT COUNT(*) FROM @ref) AS Veza, (SELECT COUNT(*) FROM @ref WHERE Redova > 0) AS VezaSaRedovima,
       ISNULL((SELECT SUM(CAST(Redova AS bigint)) FROM @ref WHERE Redova > 0), 0) + ISNULL((SELECT SUM(CAST(Vlastiti AS bigint)) FROM @ref WHERE Vlastiti > 0), 0) AS Redova,
       @insteadOf AS InsteadOf, DB_NAME() AS Baza;
SELECT Tab AS Tabela, Col AS Kolona, Nacin, Izvor, ISNULL(Redova, 0) AS Redova, ISNULL(RedovaNovo, 0) AS RedovaNovo, ISNULL(Vlastiti, 0) AS Vlastiti, ISNULL(Napomena, N'') AS Napomena, ISNULL(Status, '') AS Status, ISNULL(Poruka, N'') AS Poruka
FROM @ref
WHERE Redova <> 0 OR RedovaNovo <> 0 OR Vlastiti <> 0 OR Napomena IS NOT NULL OR Status IS NOT NULL
ORDER BY CASE WHEN Napomena IS NOT NULL THEN 0 ELSE 1 END, Redova DESC, Tab, Col;
SELECT Stavka, Broj FROM @info ORDER BY Rb;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
