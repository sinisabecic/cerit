SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.48.0: SQL prijava za pristup Pantheonu (Sifarnici - SQL prijave): nova ili izmjena postojece. Po uzoru na upite
-- korisnika (ALTER LOGIN ... WITH PASSWORD, DEFAULT_DATABASE, CHECK_POLICY / CHECK_EXPIRATION = OFF; CREATE USER;
-- ALTER ROLE [uloga] ADD / DROP MEMBER [korisnik]; ALTER SERVER ROLE [sysadmin] ADD MEMBER [prijava]), uz:
--  * bez BEGIN / COMMIT TRANSACTION; sve provjere su prije bilo kakve izmjene; koraci su nezavisni (greska u jednom ne
--    zaustavlja ostale) - osim nove prijave: ako login ili korisnik baze ne uspiju, ponisti se ono sto je napravljeno;
--  * nova prijava: CREATE LOGIN (ALTER LOGIN radi samo za postojecu); baza = izabrana, bez USE;
--  * ALTER LOGIN samo za ono sto se stvarno mijenja; prvo CHECK_EXPIRATION pa CHECK_POLICY; zakljucana prijava se uz
--    novu lozinku otkljuca;
--  * korisnik baze istog imena vezan za drugi login (npr. poslije vracanja baze) se poveze sa ovom prijavom;
--  * uloge: tacno one koje su oznacene (@dbAdd / @dbDrop u bazi, @srvAdd / @srvDrop na serveru) - DROP MEMBER se izvrsava
--    na ulozi iz koje se korisnik uklanja (ALTER ROLE [db_datawriter] DROP MEMBER [korisnik]);
--  * clanstvo se provjerava direktno u katalogu (sys.database_role_members / sys.server_role_members), kao i kvacice;
--  * svoj nalog: ne moze se iskljuciti, ni ukloniti iz sysadmin / db_owner.
--  * 3.49.0: veza sa korisnikom Pantheona (dbo._CerIT_Prijave, SETUP_-_Cer_IT_prijave.sql): @pantSet = 1 -> @pantId > 0
--    poveze, 0 ukloni vezu; izmjene iz Cer IT-a sa ovom prijavom se upisuju na tog korisnika (anUserChg).
-- Parametri: @login, @new, @setPwd, @pwd, @defdb, @policy, @expir, @mkUser, @enabled, @dbAdd, @dbDrop, @srvAdd, @srvDrop
-- (xml <r><i>uloga</i></r>), @pantSet, @pantId, @dry (1 = samo provjera)
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(200), Status varchar(10), Poruka nvarchar(2000));
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @fail bit = 0, @madeLogin bit = 0, @madeUser bit = 0, @i int, @n sysname;
DECLARE @dbA TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @dbD TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @srA TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @srD TABLE (Rb int IDENTITY(1, 1), n sysname);
INSERT INTO @dbA (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @dbAdd.nodes('/r/i') x(i);
INSERT INTO @dbD (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @dbDrop.nodes('/r/i') x(i);
INSERT INTO @srA (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @srvAdd.nodes('/r/i') x(i);
INSERT INTO @srD (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @srvDrop.nodes('/r/i') x(i);
SET @login = LTRIM(RTRIM(ISNULL(@login, N'')));
SET @defdb = LTRIM(RTRIM(ISNULL(@defdb, N'')));
IF @defdb = N'' SET @defdb = DB_NAME();
IF @expir = 1 SET @policy = 1;                                   -- istek lozinke radi samo uz pravila lozinke
DECLARE @ex bit = 0, @type char(1) = NULL, @off bit = 0, @locked bit = 0, @sid varbinary(85) = NULL, @curDb sysname = NULL;
SELECT @ex = 1, @type = sp.type, @off = sp.is_disabled, @sid = sp.sid, @curDb = sp.default_database_name
FROM sys.server_principals sp WHERE sp.name = @login AND sp.type IN ('S', 'U', 'G');
DECLARE @curPol bit = 0, @curExp bit = 0;
SELECT @curPol = is_policy_checked, @curExp = is_expiration_checked FROM sys.sql_logins WHERE name = @login;
IF @type = 'S' AND CAST(LOGINPROPERTY(@login, 'IsLocked') AS int) = 1 SET @locked = 1;
DECLARE @dbUser sysname = (SELECT TOP 1 name FROM sys.database_principals WHERE sid = @sid AND type IN ('S', 'U', 'G'));
DECLARE @sameName sysname = NULL;
SELECT @sameName = name FROM sys.database_principals WHERE name = @login AND type IN ('S', 'U', 'G');
DECLARE @dbRoles bit = CASE WHEN EXISTS (SELECT 1 FROM @dbA) OR EXISTS (SELECT 1 FROM @dbD) THEN 1 ELSE 0 END;
DECLARE @srvRoles bit = CASE WHEN EXISTS (SELECT 1 FROM @srA) OR EXISTS (SELECT 1 FROM @srD) THEN 1 ELSE 0 END;
DECLARE @badDb nvarchar(400) = (SELECT STRING_AGG(n, N', ') FROM (SELECT n FROM @dbA UNION SELECT n FROM @dbD) z
                                WHERE NOT EXISTS (SELECT 1 FROM sys.database_principals p WHERE p.name = z.n AND p.type = 'R'));
DECLARE @badSrv nvarchar(400) = (SELECT STRING_AGG(n, N', ') FROM (SELECT n FROM @srA UNION SELECT n FROM @srD) z
                                 WHERE NOT EXISTS (SELECT 1 FROM sys.server_principals p WHERE p.name COLLATE DATABASE_DEFAULT = z.n AND p.type = 'R'));

IF @login = N'' SET @err = N'Upiši naziv SQL prijave (login).';
ELSE IF @new = 1 AND (LEN(@login) > 128 OR @login LIKE N'%[\/[]%' OR @login LIKE N'%]%' OR @login LIKE N'% %' OR @login LIKE N'%;%' OR @login LIKE N'%''%' OR @login LIKE N'%"%')
    SET @err = N'Naziv prijave ne smije imati razmak ni znakove \ / [ ] ; '' ".';
ELSE IF @new = 1 AND EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @login)
    SET @err = N'Prijava "' + @login + N'" već postoji na serveru - otvori je iz tabele (Uredi).';
ELSE IF @new = 0 AND @ex = 0 SET @err = N'Prijava "' + @login + N'" ne postoji na serveru.';
ELSE IF ISNULL(@type, 'S') <> 'S' AND @setPwd = 1 SET @err = N'Windows prijava nema lozinku na SQL Serveru.';
-- 3.48.2: korisnik Pantheona - Pantheon na serveru cuva lozinku sifrovanu svojim (tajnim) algoritmom: lozinka postavljena
-- ovdje radi u Cer IT-u / SSMS-u, ali ne u Pantheonu (i obrnuto). Lozinka se mijenja samo u Pantheonu.
ELSE IF @setPwd = 1 AND ISNULL(@pwd, N'') <> N'' AND EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE acUserId = @login)
    SET @err = N'"' + @login + N'" je korisnik Pantheona - lozinka mu se mijenja samo u Pantheonu. Pantheon lozinku na SQL Serveru čuva šifrovanu svojim algoritmom, pa lozinka postavljena ovdje ne bi radila u Pantheonu. Za Cer IT koristi Windows prijavu ili posebnu SQL prijavu (npr. ' + @login + N'.CERIT).';
ELSE IF NOT EXISTS (SELECT 1 FROM sys.databases WHERE name = @defdb AND state = 0) SET @err = N'Baza "' + @defdb + N'" ne postoji ili nije dostupna.';
ELSE IF @badDb IS NOT NULL SET @err = N'Uloga u bazi ne postoji: ' + @badDb + N'.';
ELSE IF @badSrv IS NOT NULL SET @err = N'Serverska uloga ne postoji: ' + @badSrv + N'.';
ELSE IF @login = SUSER_SNAME() AND @enabled = 0 SET @err = N'To je tvoj nalog - ne može se isključiti iz Cer IT-a.';
ELSE IF @login = SUSER_SNAME() AND EXISTS (SELECT 1 FROM @srD WHERE n = N'sysadmin') SET @err = N'Tvoj nalog se ne može ukloniti iz sysadmin iz Cer IT-a (ostao bi bez prava na server).';
ELSE IF @login = SUSER_SNAME() AND EXISTS (SELECT 1 FROM @dbD WHERE n = N'db_owner') SET @err = N'Tvoj nalog se ne može ukloniti iz db_owner iz Cer IT-a.';
-- 3.51.0: korisnik Pantheona ostaje bar u jednoj od uloga PAUserRole / PAAdminRole (da prijava u Pantheon ne prestane da radi)
ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE acUserId = @login)
     AND EXISTS (SELECT 1 FROM @dbD WHERE n IN (N'PAUserRole', N'PAAdminRole'))
     AND NOT EXISTS (SELECT 1 FROM @dbA WHERE n IN (N'PAUserRole', N'PAAdminRole'))
     AND NOT EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id
                         JOIN sys.database_principals up ON up.principal_id = m.member_principal_id
                     WHERE up.name = @dbUser AND rp.name IN (N'PAUserRole', N'PAAdminRole') AND NOT EXISTS (SELECT 1 FROM @dbD d WHERE d.n = rp.name))
    SET @err = N'"' + @login + N'" je korisnik Pantheona - mora ostati član PAUserRole ili PAAdminRole, inače prijava u Pantheon ne bi radila. Korisnika isključuje Šifarnici - Korisnici - Deaktiviraj.';
ELSE IF ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) <> 1 AND @login <> SUSER_SNAME()
    SET @err = N'Tvoj nalog nema pravo da pravi i mijenja SQL prijave (ALTER ANY LOGIN) - prijavi se nalogom administratora SQL Servera.';
ELSE IF @srvRoles = 1 AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) <> 1 AND ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY SERVER ROLE'), 0) <> 1
    SET @err = N'Serverske uloge mijenja samo administrator servera (sysadmin).';
ELSE IF EXISTS (SELECT 1 FROM @srA WHERE n = N'sysadmin') AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) <> 1
    SET @err = N'U sysadmin može da doda samo član uloge sysadmin.';
ELSE IF (@mkUser = 1 OR @dbRoles = 1) AND @dbUser IS NULL AND @sameName IS NULL AND ISNULL(HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY USER'), 0) <> 1
    SET @err = N'Tvoj nalog nema pravo da pravi korisnike baze (ALTER ANY USER).';
ELSE IF @dbRoles = 1 AND @dbUser IS NULL AND @mkUser = 0 AND @sameName IS NULL
    SET @err = N'Uloge u bazi se dodjeljuju korisniku baze - uključi "Korisnik u bazi".';
-- 3.49.0: veza sa korisnikom Pantheona
DECLARE @vezaTab bit = CASE WHEN OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NULL THEN 0 ELSE 1 END;
DECLARE @samId int = (SELECT TOP 1 anUserID FROM dbo.tHE_SetSubjContact WHERE acUserId = @login);
SET @pantId = ISNULL(@pantId, 0);
IF @err IS NULL AND @pantSet = 1
BEGIN
    IF @vezaTab = 0 SET @err = N'Za vezu sa korisnikom Pantheona prvo pokreni SETUP_-_Cer_IT_prijave.sql u bazi ' + DB_NAME() + N' (jednom).';
    ELSE IF @pantId > 0 AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE anUserID = @pantId AND acUserId IS NOT NULL)
        SET @err = N'Korisnik Pantheona Id ' + CAST(@pantId AS nvarchar(10)) + N' ne postoji.';
    ELSE IF @pantId > 0 AND @samId IS NOT NULL
        SET @err = N'"' + @login + N'" je i sama korisnik Pantheona - izmjene se upisuju na nju, veza nije potrebna.';
END

IF @err IS NOT NULL OR @dry = 1
BEGIN
    SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, @ex AS Postoji, ISNULL(@type, 'S') AS Tip,
           @off AS Iskljucen, @locked AS Zakljucan, ISNULL(@dbUser, N'') AS KorisnikBaze,
           CAST(CASE WHEN @dbUser IS NULL AND @sameName IS NOT NULL THEN 1 ELSE 0 END AS bit) AS PovezujeKorisnika, @defdb AS Baza, DB_NAME() AS OvaBaza;
    SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
    RETURN;
END

-- ---------- 1) login ----------
IF @new = 1
BEGIN
    BEGIN TRY
        SET @sql = N'CREATE LOGIN ' + QUOTENAME(@login) + N' WITH PASSWORD = N' + QUOTENAME(ISNULL(@pwd, N''), '''') + N', DEFAULT_DATABASE = ' + QUOTENAME(@defdb) +
                   CASE WHEN @policy = 1 THEN N', CHECK_POLICY = ON, CHECK_EXPIRATION = ' + CASE WHEN @expir = 1 THEN N'ON' ELSE N'OFF' END
                        ELSE N', CHECK_EXPIRATION = OFF, CHECK_POLICY = OFF' END + N';';
        EXEC sp_executesql @sql;
        SET @madeLogin = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL prijava', 'OK', N'Napravljena' + CASE WHEN ISNULL(@pwd, N'') = N'' THEN N' (bez lozinke).' ELSE N' (sa lozinkom).' END);
    END TRY
    BEGIN CATCH
        SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL prijava', 'GRESKA', ERROR_MESSAGE());
    END CATCH
END
ELSE
BEGIN
    IF ISNULL(@curDb, N'') <> @defdb
    BEGIN
        BEGIN TRY
            SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + N' WITH DEFAULT_DATABASE = ' + QUOTENAME(@defdb) + N';'; EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Podrazumijevana baza', 'OK', @defdb + N'.');
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Podrazumijevana baza', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
    IF @type = 'S' AND (@curPol <> @policy OR @curExp <> @expir)
    BEGIN
        BEGIN TRY
            SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + N' WITH ' +
                       CASE WHEN @policy = 1 THEN N'CHECK_POLICY = ON, CHECK_EXPIRATION = ' + CASE WHEN @expir = 1 THEN N'ON' ELSE N'OFF' END
                            ELSE N'CHECK_EXPIRATION = OFF, CHECK_POLICY = OFF' END + N';';
            EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pravila lozinke', 'OK', CASE WHEN @policy = 1 THEN N'Uključena' ELSE N'Isključena' END + CASE WHEN @expir = 1 THEN N', lozinka ističe.' ELSE N', lozinka ne ističe.' END);
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pravila lozinke', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
    IF @setPwd = 1
    BEGIN
        BEGIN TRY
            SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + N' WITH PASSWORD = N' + QUOTENAME(ISNULL(@pwd, N''), '''') + CASE WHEN @locked = 1 THEN N' UNLOCK' ELSE N'' END + N';';
            EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Lozinka', 'OK', CASE WHEN ISNULL(@pwd, N'') = N'' THEN N'Postavljena prazna lozinka (bez lozinke).' ELSE N'Promijenjena.' END + CASE WHEN @locked = 1 THEN N' Prijava je otključana.' ELSE N'' END);
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Lozinka', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
END
IF @fail = 0 AND ((@enabled = 1 AND @off = 1) OR (@enabled = 0 AND (@off = 0 OR @new = 1)))
BEGIN
    BEGIN TRY
        SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + CASE WHEN @enabled = 1 THEN N' ENABLE;' ELSE N' DISABLE;' END; EXEC sp_executesql @sql;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uključena', 'OK', CASE WHEN @enabled = 1 THEN N'Prijava je uključena.' ELSE N'Prijava je isključena.' END);
    END TRY
    BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uključena', 'GRESKA', ERROR_MESSAGE()); END CATCH
END

-- ---------- 2) korisnik u ovoj bazi ----------
IF @fail = 0 AND (@mkUser = 1 OR @dbRoles = 1) AND @dbUser IS NULL
BEGIN
    BEGIN TRY
        IF @sameName IS NOT NULL
        BEGIN
            SET @sql = N'ALTER USER ' + QUOTENAME(@sameName) + N' WITH LOGIN = ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
            SET @dbUser = @sameName;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Postojeći korisnik ' + @sameName + N' je povezan sa ovom prijavom.');
        END
        ELSE
        BEGIN
            SET @sql = N'CREATE USER ' + QUOTENAME(@login) + N' FOR LOGIN ' + QUOTENAME(@login) + CASE WHEN ISNULL(@type, 'S') = 'G' THEN N'' ELSE N' WITH DEFAULT_SCHEMA = [dbo]' END + N';';
            EXEC sp_executesql @sql;
            SET @dbUser = @login; SET @madeUser = 1;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Napravljen.');
        END
    END TRY
    BEGIN CATCH
        IF @new = 1 SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'GRESKA', ERROR_MESSAGE());
    END CATCH
END

-- ---------- 3) uloge u bazi (svaka posebno) ----------
IF @fail = 0 AND @dbUser IS NOT NULL
BEGIN
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @dbA), 0)
    BEGIN
        SET @n = (SELECT n FROM @dbA WHERE Rb = @i);
        BEGIN TRY
            IF EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id JOIN sys.database_principals up ON up.principal_id = m.member_principal_id WHERE rp.name = @n AND up.name = @dbUser) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'OK', N'Već je član.');
            ELSE
            BEGIN
                SET @sql = N'ALTER ROLE ' + QUOTENAME(@n) + N' ADD MEMBER ' + QUOTENAME(@dbUser) + N';'; EXEC sp_executesql @sql;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'OK', N'Dodat.');
            END
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
        SET @i += 1;
    END
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @dbD), 0)
    BEGIN
        SET @n = (SELECT n FROM @dbD WHERE Rb = @i);
        BEGIN TRY
            IF NOT EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id JOIN sys.database_principals up ON up.principal_id = m.member_principal_id WHERE rp.name = @n AND up.name = @dbUser) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'OK', N'Nije bio član.');
            ELSE
            BEGIN
                SET @sql = N'ALTER ROLE ' + QUOTENAME(@n) + N' DROP MEMBER ' + QUOTENAME(@dbUser) + N';'; EXEC sp_executesql @sql;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'OK', N'Uklonjen.');
            END
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga u bazi ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
        SET @i += 1;
    END
END
ELSE IF @fail = 0 AND @dbRoles = 1
    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloge u bazi', 'GRESKA', N'Nema korisnika u bazi - uloge nisu promijenjene.');

-- ---------- 4) uloge na serveru ----------
IF @fail = 0
BEGIN
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @srA), 0)
    BEGIN
        SET @n = (SELECT n FROM @srA WHERE Rb = @i);
        BEGIN TRY
            IF EXISTS (SELECT 1 FROM sys.server_role_members m JOIN sys.server_principals rp ON rp.principal_id = m.role_principal_id JOIN sys.server_principals lp ON lp.principal_id = m.member_principal_id WHERE rp.name = @n AND lp.name = @login) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'OK', N'Već je član.');
            ELSE
            BEGIN
                SET @sql = N'ALTER SERVER ROLE ' + QUOTENAME(@n) + N' ADD MEMBER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'OK', N'Dodat.');
            END
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
        SET @i += 1;
    END
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @srD), 0)
    BEGIN
        SET @n = (SELECT n FROM @srD WHERE Rb = @i);
        BEGIN TRY
            IF NOT EXISTS (SELECT 1 FROM sys.server_role_members m JOIN sys.server_principals rp ON rp.principal_id = m.role_principal_id JOIN sys.server_principals lp ON lp.principal_id = m.member_principal_id WHERE rp.name = @n AND lp.name = @login) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'OK', N'Nije bio član.');
            ELSE
            BEGIN
                SET @sql = N'ALTER SERVER ROLE ' + QUOTENAME(@n) + N' DROP MEMBER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'OK', N'Uklonjen.');
            END
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga na serveru ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
        SET @i += 1;
    END
END

-- 3.49.0: veza sa korisnikom Pantheona (samo kad je prijava napravljena / postoji)
IF @fail = 0 AND @pantSet = 1
BEGIN
    BEGIN TRY
        DECLARE @oldId int = (SELECT TOP 1 anUserID FROM dbo._CerIT_Prijave WHERE acLogin = @login);
        DECLARE @pantTxt nvarchar(400) = ISNULL((SELECT TOP 1 c.acUserId + N' - ' + LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N'')))
                                                 FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @pantId), N'');
        IF @pantId > 0
        BEGIN
            IF @oldId IS NULL INSERT INTO dbo._CerIT_Prijave (acLogin, anUserID, acUserIns) VALUES (@login, @pantId, SUSER_SNAME());
            ELSE IF @oldId <> @pantId UPDATE dbo._CerIT_Prijave SET anUserID = @pantId, adTimeChg = GETDATE(), acUserChg = SUSER_SNAME() WHERE acLogin = @login;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik Pantheona (evidencija izmjena)', 'OK',
                CASE WHEN @oldId = @pantId THEN N'Bez promjene (' + @pantTxt + N').' ELSE N'Povezana sa ' + @pantTxt + N'.' END);
        END
        ELSE IF @oldId IS NOT NULL
        BEGIN
            DELETE FROM dbo._CerIT_Prijave WHERE acLogin = @login;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik Pantheona (evidencija izmjena)', 'OK', N'Veza uklonjena.');
        END
    END TRY
    BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik Pantheona (evidencija izmjena)', 'GRESKA', ERROR_MESSAGE()); END CATCH
END

-- nova prijava koja nije uspjela (login / korisnik baze): ukloni sto je ovaj upit napravio
IF @fail = 1 AND @new = 1
BEGIN
    IF @madeUser = 1
    BEGIN
        BEGIN TRY SET @sql = N'DROP USER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql; INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'OK', N'Korisnik baze uklonjen.'); END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'GRESKA', N'Korisnik baze nije uklonjen: ' + ERROR_MESSAGE()); END CATCH
    END
    IF @madeLogin = 1
    BEGIN
        BEGIN TRY SET @sql = N'DROP LOGIN ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql; INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'OK', N'SQL prijava uklonjena.'); END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'GRESKA', N'SQL prijava nije uklonjena: ' + ERROR_MESSAGE()); END CATCH
    END
END
IF NOT EXISTS (SELECT 1 FROM @r) INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Izmjene', 'OK', N'Ništa nije promijenjeno (sve je već bilo tako).');

SELECT CASE WHEN @fail = 1 THEN 'GRESKA' WHEN EXISTS (SELECT 1 FROM @r WHERE Status = 'GRESKA') THEN 'DJELIMICNO' ELSE 'OK' END AS Status,
       ISNULL((SELECT TOP 1 Poruka FROM @r WHERE Status = 'GRESKA' ORDER BY Rb), N'') AS Poruka,
       @ex AS Postoji, ISNULL(@type, 'S') AS Tip, @off AS Iskljucen, @locked AS Zakljucan, ISNULL(@dbUser, N'') AS KorisnikBaze,
       CAST(0 AS bit) AS PovezujeKorisnika, @defdb AS Baza, DB_NAME() AS OvaBaza;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
