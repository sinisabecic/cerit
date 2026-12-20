SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.46.0: brisanje korisnika Pantheona (Sifarnici - Korisnici - Obrisi). Bez transakcije.
-- Brise se SAMO korisnik bez istorije: nije referent / nije unio ni mijenjao dokumente (tHE_Move, tHE_Order), nije
-- komercijalista kupaca, nije trenutno prijavljen, nije korisnik koji radi u Cer IT-u, i na njegovu kontakt osobu ne
-- pokazuje nijedna druga tabela (strani kljucevi). Korisnik sa istorijom se samo deaktivira (istorija dokumenata ostaje citljiva).
-- Redoslijed: 1) kontakt osoba (sa adresama / telefonima te osobe) - ako ne uspije, nista drugo nije promijenjeno (osim prava
-- u tabeli koja bi imala strani kljuc na kontakt osobu - te se brisu prije nje); 2) prava i licna podesavanja tog korisnika
-- (tPA_UserAutho, grupe, sabloni, *UserSecurity...) - da novi korisnik sa istim Id-em ne naslijedi prava; 3) korisnik baze;
-- 4) SQL login (ako nije administrator servera, nema otvorenu sesiju i ne koristi se u drugoj bazi).
-- @id = anUserID, @login = acUserId (oba moraju odgovarati), @dropLogin = 1: i SQL login, @dry = 1: samo provjera.
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(200), Status varchar(10), Poruka nvarchar(2000));
DECLARE @chk TABLE (Rb int IDENTITY(1, 1), Stavka nvarchar(200), Broj int);
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @n int, @i int;
DECLARE @subj varchar(30), @no int, @name nvarchar(300);
SELECT @subj = c.acSubject, @no = c.anNo, @name = LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N'')))
FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @id AND c.acUserId = @login;
IF @subj IS NULL SET @err = N'Korisnik Id ' + CAST(@id AS nvarchar(10)) + N' (' + ISNULL(@login, N'') + N') ne postoji u Pantheonu.';
ELSE IF @login = SUSER_SNAME() SET @err = N'To je tvoj nalog - ne može se obrisati iz Cer IT-a.';

-- tabele sa pravima i licnim podesavanjima korisnika (kolona anUserId / anprincipal_id); grupne (*UserGroup*) i _Undo se ne diraju.
-- Fk = 1: tabela ima strani kljuc na tHE_SetSubjContact - brise se prije kontakt osobe.
DECLARE @t TABLE (Rb int IDENTITY(1, 1), Obj nvarchar(300), Col sysname, Fk bit, ObjId int);
INSERT INTO @t (Obj, Col, Fk, ObjId)
SELECT QUOTENAME(SCHEMA_NAME(t.schema_id)) + N'.' + QUOTENAME(t.name), c.name,
       CASE WHEN EXISTS (SELECT 1 FROM sys.foreign_keys f WHERE f.parent_object_id = t.object_id AND f.referenced_object_id = OBJECT_ID('dbo.tHE_SetSubjContact')) THEN 1 ELSE 0 END,
       t.object_id
FROM sys.tables t
    JOIN sys.columns c ON c.object_id = t.object_id AND c.name IN ('anUserId', 'anprincipal_id')
WHERE t.is_ms_shipped = 0 AND t.name NOT LIKE '%[_]Undo'
  AND (t.name IN ('tPA_UserAutho', '_tPA_UserAutho_MN', 'tPA_LinkUserUserGroup', 'tPA_UserRoles', 'tPA_UserPrsnSett', 'tPA_SysUserMenu', 'tPA_UserTemplate', 'tPA_UserTemplateTreeView')
       OR ((t.name LIKE '%UserSecurity' OR t.name LIKE '%UserSecurity[_]MN') AND t.name NOT LIKE '%UserGroup%'));

IF @err IS NULL
BEGIN
    -- istorija (do 1000 po stavci, dovoljno za odluku)
    INSERT INTO @chk (Stavka, Broj) SELECT N'Dokumenti (referent)', COUNT(*) FROM (SELECT TOP 1000 1 AS x FROM dbo.tHE_Move WHERE anClerk = @id) z;
    INSERT INTO @chk (Stavka, Broj) SELECT N'Dokumenti koje je unio ili mijenjao', COUNT(*) FROM (SELECT TOP 1000 1 AS x FROM dbo.tHE_Move WHERE anUserIns = @id OR anUserChg = @id) z;
    INSERT INTO @chk (Stavka, Broj) SELECT N'Narudžbenice (referent, unio ili mijenjao)', COUNT(*) FROM (SELECT TOP 1000 1 AS x FROM dbo.tHE_Order WHERE anClerk = @id OR anUserIns = @id OR anUserChg = @id) z;
    INSERT INTO @chk (Stavka, Broj) SELECT N'Kupci kojima je komercijalista', COUNT(*) FROM dbo.tHE_SetSubj WHERE anClerk = @id;
    BEGIN TRY
        INSERT INTO @chk (Stavka, Broj) SELECT N'Otvorene sesije (prijavljen je)', COUNT(*) FROM sys.dm_exec_sessions WHERE is_user_process = 1 AND login_name = @login;
    END TRY
    BEGIN CATCH END CATCH
    -- druge tabele koje stranim kljucem pokazuju na ovu kontakt osobu (osim adresa / telefona te osobe)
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
      AND f.parent_object_id NOT IN (SELECT ObjId FROM @t)
    GROUP BY f.object_id, t.schema_id, t.name;
    DECLARE @obj nvarchar(300), @cond nvarchar(max);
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
        IF @n <> 0 INSERT INTO @chk (Stavka, Broj) VALUES (N'Veza: ' + @obj, @n);
        SET @i += 1;
    END
    IF EXISTS (SELECT 1 FROM @chk WHERE Broj <> 0)
        SET @err = N'Korisnik ima istoriju ili veze u bazi - ne briše se. Deaktiviraj ga (Aktivan = NE): istorija dokumenata ostaje čitljiva.';
END

-- informacije za potvrdu
DECLARE @loginEx bit = CASE WHEN EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @login) THEN 1 ELSE 0 END;
DECLARE @userEx bit = CASE WHEN EXISTS (SELECT 1 FROM sys.database_principals WHERE name = @login AND type IN ('S', 'U', 'G')) THEN 1 ELSE 0 END;
DECLARE @sysadm bit = CASE WHEN @loginEx = 1 AND ISNULL(IS_SRVROLEMEMBER('sysadmin', @login), 0) = 1 THEN 1 ELSE 0 END;
DECLARE @otherDb nvarchar(2000) = N'';
IF @loginEx = 1
BEGIN
    DECLARE @sid varbinary(85) = (SELECT sid FROM sys.server_principals WHERE name = @login);
    DECLARE @dbs TABLE (Rb int IDENTITY(1, 1), Db sysname);
    INSERT INTO @dbs (Db) SELECT name FROM sys.databases WHERE name <> DB_NAME() AND state = 0 AND HAS_DBACCESS(name) = 1 AND database_id > 4;
    DECLARE @j int = 1, @db sysname;
    WHILE @j <= ISNULL((SELECT MAX(Rb) FROM @dbs), 0)
    BEGIN
        SET @db = (SELECT Db FROM @dbs WHERE Rb = @j);
        SET @n = 0;
        BEGIN TRY
            SET @sql = N'SELECT @n = COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.database_principals WHERE sid = @sid;';
            EXEC sp_executesql @sql, N'@sid varbinary(85), @n int OUTPUT', @sid, @n OUTPUT;
        END TRY
        BEGIN CATCH SET @n = 0; END CATCH
        IF @n > 0 SET @otherDb += CASE WHEN @otherDb = N'' THEN N'' ELSE N', ' END + @db;
        SET @j += 1;
    END
END
DECLARE @canUser bit = CASE WHEN ISNULL(HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY USER'), 0) = 1 THEN 1 ELSE 0 END;
DECLARE @canLogin bit = CASE WHEN ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) = 1 THEN 1 ELSE 0 END;
DECLARE @addr int = (SELECT COUNT(*) FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj AND anNo = @no);
DECLARE @ownSchema int = (SELECT COUNT(*) FROM sys.schemas s JOIN sys.database_principals d ON d.principal_id = s.principal_id WHERE d.name = @login);

IF @err IS NOT NULL OR @dry = 1
BEGIN
    SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@name, N'') AS Ime,
           ISNULL(@subj, '') AS Subjekat, @no AS KontaktNo, @addr AS Adresa, @loginEx AS LoginPostoji, @userEx AS KorisnikBazePostoji,
           @sysadm AS Sysadmin, @otherDb AS DrugeBaze, @canUser AS PravoKorisnik, @canLogin AS PravoLogin, @ownSchema AS Seme,
           DB_NAME() AS Baza, @@SERVERNAME AS Server;
    SELECT Stavka, Broj FROM @chk WHERE Broj <> 0 ORDER BY Rb;
    SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
    RETURN;
END

-- ---------- 1) prava u tabelama sa stranim kljucem na kontakt osobu (ako ih ima), 2) kontakt osoba, 3) ostala prava ----------
DECLARE @fail bit = 0, @tn nvarchar(300), @tc sysname, @tot int = 0, @tabs int = 0, @terr nvarchar(2000) = N'';
SET @i = 1;
WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @t WHERE Fk = 1), 0)
BEGIN
    SELECT @tn = Obj, @tc = Col FROM @t WHERE Rb = @i AND Fk = 1;
    IF @@ROWCOUNT = 1
    BEGIN
        BEGIN TRY
            SET @sql = N'DELETE FROM ' + @tn + N' WHERE ' + QUOTENAME(@tc) + N' = @id; SET @n = @@ROWCOUNT;';
            SET @n = 0;
            EXEC sp_executesql @sql, N'@id int, @n int OUTPUT', @id, @n OUTPUT;
            IF @n > 0 BEGIN SET @tot += @n; SET @tabs += 1; END
        END TRY
        BEGIN CATCH SET @terr += CASE WHEN @terr = N'' THEN N'' ELSE N' | ' END + @tn + N': ' + ERROR_MESSAGE(); END CATCH
    END
    SET @i += 1;
END
BEGIN TRY
    IF @addr > 0 DELETE FROM dbo.tHE_SetSubjContactAddress WHERE acSubject = @subj AND anNo = @no;
    DELETE FROM dbo.tHE_SetSubjContact WHERE anUserID = @id AND acUserId = @login;
    IF @@ROWCOUNT <> 1 THROW 50001, 'Red korisnika nije obrisan (nije pronađen).', 1;
    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pantheon', 'OK', N'Korisnik obrisan (kontakt osoba ' + CAST(@no AS nvarchar(10)) + N' subjekta ' + @subj +
        CASE WHEN @addr > 0 THEN N', sa ' + CAST(@addr AS nvarchar(10)) + N' adresa / telefona' ELSE N'' END + N').');
END TRY
BEGIN CATCH
    SET @fail = 1;
    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pantheon', 'GRESKA', ERROR_MESSAGE() + N' Korisnik nije obrisan.');
END CATCH

IF @fail = 0
BEGIN
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @t), 0)
    BEGIN
        SELECT @tn = Obj, @tc = Col FROM @t WHERE Rb = @i AND Fk = 0;
        IF @@ROWCOUNT = 1
        BEGIN
            BEGIN TRY
                SET @sql = N'DELETE FROM ' + @tn + N' WHERE ' + QUOTENAME(@tc) + N' = @id; SET @n = @@ROWCOUNT;';
                SET @n = 0;
                EXEC sp_executesql @sql, N'@id int, @n int OUTPUT', @id, @n OUTPUT;
                IF @n > 0 BEGIN SET @tot += @n; SET @tabs += 1; END
            END TRY
            BEGIN CATCH SET @terr += CASE WHEN @terr = N'' THEN N'' ELSE N' | ' END + @tn + N': ' + ERROR_MESSAGE(); END CATCH
        END
        SET @i += 1;
    END
    BEGIN TRY
        DELETE FROM dbo.tPA_UserSetting WHERE acUserId = @login;
        SET @n = @@ROWCOUNT; IF @n > 0 BEGIN SET @tot += @n; SET @tabs += 1; END
    END TRY
    BEGIN CATCH SET @terr += CASE WHEN @terr = N'' THEN N'' ELSE N' | ' END + N'tPA_UserSetting: ' + ERROR_MESSAGE(); END CATCH
END
IF @fail = 0 OR @tot > 0 OR @terr <> N''
INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Prava i podešavanja', CASE WHEN @terr = N'' THEN 'OK' ELSE 'GRESKA' END,
    N'Obrisano redova: ' + CAST(@tot AS nvarchar(10)) + N' u ' + CAST(@tabs AS nvarchar(10)) + N' tabela.' + CASE WHEN @terr = N'' THEN N'' ELSE N' Greške: ' + @terr END);

IF @fail = 0
BEGIN
    -- ---------- 3) korisnik baze ----------
    IF @userEx = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Ne postoji.');
    ELSE IF @canUser = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'PRESKOCENO', N'Nemaš pravo ALTER ANY USER - ostaje.');
    ELSE IF @ownSchema > 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'PRESKOCENO', N'Vlasnik je šeme u bazi - ostaje (ukloni ga u SSMS-u).');
    ELSE
    BEGIN
        BEGIN TRY
            SET @sql = N'DROP USER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Obrisan.');
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'GRESKA', ERROR_MESSAGE()); END CATCH
    END

    -- ---------- 4) SQL login ----------
    IF @dropLogin = 0 OR @loginEx = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'OK', CASE WHEN @loginEx = 0 THEN N'Ne postoji.' ELSE N'Ostaje (izabrano).' END);
    ELSE IF @sysadm = 1 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'PRESKOCENO', N'Administrator servera (sysadmin) - ostaje.');
    ELSE IF @otherDb <> N'' INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'PRESKOCENO', N'Koristi se i u bazi: ' + @otherDb + N' - ostaje.');
    ELSE IF @canLogin = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'PRESKOCENO', N'Nemaš pravo ALTER ANY LOGIN - ostaje.');
    ELSE IF EXISTS (SELECT 1 FROM sys.dm_exec_sessions WHERE login_name = @login) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'PRESKOCENO', N'Login ima otvorenu sesiju - ostaje.');
    ELSE
    BEGIN
        BEGIN TRY
            SET @sql = N'DROP LOGIN ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'OK', N'Obrisan.');
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
END

SELECT CASE WHEN @fail = 0 THEN 'OK' ELSE 'GRESKA' END AS Status,
       ISNULL((SELECT TOP 1 Poruka FROM @r WHERE Status = 'GRESKA' ORDER BY Rb), N'') AS Poruka, ISNULL(@name, N'') AS Ime,
       ISNULL(@subj, '') AS Subjekat, @no AS KontaktNo, @addr AS Adresa, @loginEx AS LoginPostoji, @userEx AS KorisnikBazePostoji,
       @sysadm AS Sysadmin, @otherDb AS DrugeBaze, @canUser AS PravoKorisnik, @canLogin AS PravoLogin, @ownSchema AS Seme,
       DB_NAME() AS Baza, @@SERVERNAME AS Server;
SELECT Stavka, Broj FROM @chk WHERE Broj <> 0 ORDER BY Rb;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
