SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.51.0: uloge u bazi / na serveru za vise SQL prijava odjednom (Sifarnici - SQL prijave - Opcije / desni klik).
-- Bez transakcije; svaka izmjena posebno (greska jedne ne zaustavlja ostale).
-- !! Mijenja SAMO clanstvo u ulogama: ALTER ROLE / ALTER SERVER ROLE ... ADD / DROP MEMBER (i CREATE USER kad prijava nema
-- !! korisnika u ovoj bazi, a dodaje joj se uloga u bazi). ALTER LOGIN se NE izvrsava: lozinka, pravila / istek lozinke,
-- !! podrazumijevana baza i ukljucenost prijave ostaju netaknuti (lozinku korisnika Pantheona mijenja samo Pantheon).
-- Zastite (preskace se, uz objasnjenje): korisnik Pantheona ostaje bar u jednoj od uloga PAUserRole / PAAdminRole (da prijava
-- u Pantheon ne prestane da radi); svoj nalog se ne uklanja iz sysadmin ni db_owner.
-- Parametri: @logins, @dbAdd, @dbDrop, @srvAdd, @srvDrop (xml <r><i>..</i></r>), @dry (1 = samo plan izmjena)
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @i int, @k int, @n sysname, @login nvarchar(128), @sid varbinary(85),
        @pid int, @type char(1), @dbUser sysname, @pant bit, @self bit, @keepPa bit, @same sysname, @chg int;
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Prijava nvarchar(128), Korak nvarchar(200), Status varchar(12), Poruka nvarchar(2000));
DECLARE @L TABLE (Rb int IDENTITY(1, 1), Login nvarchar(128) COLLATE DATABASE_DEFAULT);
DECLARE @dbA TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @dbD TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @srA TABLE (Rb int IDENTITY(1, 1), n sysname);
DECLARE @srD TABLE (Rb int IDENTITY(1, 1), n sysname);
INSERT INTO @L (Login) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @logins.nodes('/r/i') x(i);
INSERT INTO @dbA (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @dbAdd.nodes('/r/i') x(i);
INSERT INTO @dbD (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @dbDrop.nodes('/r/i') x(i);
INSERT INTO @srA (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @srvAdd.nodes('/r/i') x(i);
INSERT INTO @srD (n) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @srvDrop.nodes('/r/i') x(i);
DECLARE @dbRoles bit = CASE WHEN EXISTS (SELECT 1 FROM @dbA) OR EXISTS (SELECT 1 FROM @dbD) THEN 1 ELSE 0 END;
DECLARE @srvRoles bit = CASE WHEN EXISTS (SELECT 1 FROM @srA) OR EXISTS (SELECT 1 FROM @srD) THEN 1 ELSE 0 END;
DECLARE @badDb nvarchar(400) = (SELECT STRING_AGG(n, N', ') FROM (SELECT n FROM @dbA UNION SELECT n FROM @dbD) z
                                WHERE NOT EXISTS (SELECT 1 FROM sys.database_principals p WHERE p.name = z.n AND p.type = 'R'));
DECLARE @badSrv nvarchar(400) = (SELECT STRING_AGG(n, N', ') FROM (SELECT n FROM @srA UNION SELECT n FROM @srD) z
                                 WHERE NOT EXISTS (SELECT 1 FROM sys.server_principals p WHERE p.name COLLATE DATABASE_DEFAULT = z.n AND p.type = 'R'));

IF NOT EXISTS (SELECT 1 FROM @L) SET @err = N'Označi prijave u tabeli.';
ELSE IF @dbRoles = 0 AND @srvRoles = 0 SET @err = N'Nije izabrana nijedna izmjena uloga.';
ELSE IF @badDb IS NOT NULL SET @err = N'Uloga u bazi ne postoji: ' + @badDb + N'.';
ELSE IF @badSrv IS NOT NULL SET @err = N'Serverska uloga ne postoji: ' + @badSrv + N'.';
ELSE IF @srvRoles = 1 AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) <> 1 AND ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY SERVER ROLE'), 0) <> 1
    SET @err = N'Serverske uloge mijenja samo administrator servera (sysadmin).';
ELSE IF EXISTS (SELECT 1 FROM @srA WHERE n = N'sysadmin') AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) <> 1
    SET @err = N'U sysadmin može da doda samo član uloge sysadmin.';

IF @err IS NULL
BEGIN
    SET @i = 1;
    WHILE @i <= (SELECT MAX(Rb) FROM @L)
    BEGIN
        SELECT @login = Login FROM @L WHERE Rb = @i;
        SET @sid = NULL; SET @pid = NULL; SET @type = NULL; SET @dbUser = NULL; SET @same = NULL; SET @chg = 0;
        SELECT @sid = sid, @pid = principal_id, @type = type FROM sys.server_principals WHERE name = @login AND type IN ('S', 'U', 'G');
        SET @self = CASE WHEN @login = SUSER_SNAME() OR @login = ORIGINAL_LOGIN() THEN 1 ELSE 0 END;
        SET @pant = CASE WHEN EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE acUserId = @login) THEN 1 ELSE 0 END;
        IF @sid IS NULL
            INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Prijava', 'GRESKA', N'Ne postoji na serveru.');
        ELSE
        BEGIN
            SELECT TOP 1 @dbUser = name FROM sys.database_principals WHERE sid = @sid AND type IN ('S', 'U', 'G');
            -- ---------- uloge u bazi ----------
            IF @dbRoles = 1 AND @dbUser IS NULL AND EXISTS (SELECT 1 FROM @dbA)
            BEGIN
                SELECT @same = name FROM sys.database_principals WHERE name = @login AND type IN ('S', 'U', 'G');
                IF @dry = 1
                    INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Korisnik baze ' + DB_NAME(), 'PLAN',
                        CASE WHEN @same IS NOT NULL THEN N'postojeći korisnik ' + @same + N' se povezuje sa prijavom' ELSE N'pravi se (nema ga)' END);
                ELSE
                    BEGIN TRY
                        IF @same IS NOT NULL
                        BEGIN
                            SET @sql = N'ALTER USER ' + QUOTENAME(@same) + N' WITH LOGIN = ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
                            SET @dbUser = @same;
                        END
                        ELSE
                        BEGIN
                            SET @sql = N'CREATE USER ' + QUOTENAME(@login) + N' FOR LOGIN ' + QUOTENAME(@login) + CASE WHEN @type = 'G' THEN N'' ELSE N' WITH DEFAULT_SCHEMA = [dbo]' END + N';';
                            EXEC sp_executesql @sql;
                            SET @dbUser = @login;
                        END
                        INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Korisnik baze ' + DB_NAME(), 'OK', N'Napravljen / povezan: ' + @dbUser + N'.');
                    END TRY
                    BEGIN CATCH INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Korisnik baze ' + DB_NAME(), 'GRESKA', ERROR_MESSAGE()); END CATCH
                IF @dry = 1 SET @dbUser = ISNULL(@same, @login);              -- plan: uloge se dodaju tom korisniku
            END
            IF @dbRoles = 1 AND (@dbUser IS NOT NULL)
            BEGIN
                -- korisnik Pantheona ostaje bar u PAUserRole ili PAAdminRole (poslije izmjene)
                SET @keepPa = CASE WHEN @pant = 0 THEN 1
                                   WHEN EXISTS (SELECT 1 FROM @dbA WHERE n IN (N'PAUserRole', N'PAAdminRole')) THEN 1
                                   WHEN EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id
                                                    JOIN sys.database_principals up ON up.principal_id = m.member_principal_id
                                                WHERE up.name = @dbUser AND rp.name IN (N'PAUserRole', N'PAAdminRole') AND NOT EXISTS (SELECT 1 FROM @dbD d WHERE d.n = rp.name)) THEN 1
                                   ELSE 0 END;
                SET @k = 1;
                WHILE @k <= ISNULL((SELECT MAX(Rb) FROM @dbA), 0)
                BEGIN
                    SET @n = (SELECT n FROM @dbA WHERE Rb = @k);
                    IF NOT EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id
                                       JOIN sys.database_principals up ON up.principal_id = m.member_principal_id WHERE rp.name = @n AND up.name = @dbUser)
                    BEGIN
                        SET @chg += 1;
                        IF @dry = 1 INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'PLAN', N'dodaje se');
                        ELSE
                            BEGIN TRY
                                SET @sql = N'ALTER ROLE ' + QUOTENAME(@n) + N' ADD MEMBER ' + QUOTENAME(@dbUser) + N';'; EXEC sp_executesql @sql;
                                INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'OK', N'Dodat.');
                            END TRY
                            BEGIN CATCH INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
                    END
                    SET @k += 1;
                END
                SET @k = 1;
                WHILE @k <= ISNULL((SELECT MAX(Rb) FROM @dbD), 0)
                BEGIN
                    SET @n = (SELECT n FROM @dbD WHERE Rb = @k);
                    IF EXISTS (SELECT 1 FROM sys.database_role_members m JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id
                                   JOIN sys.database_principals up ON up.principal_id = m.member_principal_id WHERE rp.name = @n AND up.name = @dbUser)
                    BEGIN
                        IF @self = 1 AND @n = N'db_owner'
                            INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'PRESKOCENO', N'Tvoj nalog se ne uklanja iz db_owner.');
                        ELSE IF @keepPa = 0 AND @n IN (N'PAUserRole', N'PAAdminRole')
                            INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'PRESKOCENO',
                                N'Korisnik Pantheona ostaje u ' + @n + N' - bez PAUserRole i PAAdminRole prijava u Pantheon ne bi radila (korisnika isključuje Korisnici - Deaktiviraj).');
                        ELSE
                        BEGIN
                            SET @chg += 1;
                            IF @dry = 1 INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'PLAN', N'uklanja se');
                            ELSE
                                BEGIN TRY
                                    SET @sql = N'ALTER ROLE ' + QUOTENAME(@n) + N' DROP MEMBER ' + QUOTENAME(@dbUser) + N';'; EXEC sp_executesql @sql;
                                    INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'OK', N'Uklonjen.');
                                END TRY
                                BEGIN CATCH INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga u bazi ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
                        END
                    END
                    SET @k += 1;
                END
            END
            -- ---------- uloge na serveru (clan je prijava) ----------
            IF @srvRoles = 1
            BEGIN
                SET @k = 1;
                WHILE @k <= ISNULL((SELECT MAX(Rb) FROM @srA), 0)
                BEGIN
                    SET @n = (SELECT n FROM @srA WHERE Rb = @k);
                    IF NOT EXISTS (SELECT 1 FROM sys.server_role_members m JOIN sys.server_principals rp ON rp.principal_id = m.role_principal_id
                                   WHERE rp.name COLLATE DATABASE_DEFAULT = @n AND m.member_principal_id = @pid)
                    BEGIN
                        SET @chg += 1;
                        IF @dry = 1 INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'PLAN', N'dodaje se');
                        ELSE
                            BEGIN TRY
                                SET @sql = N'ALTER SERVER ROLE ' + QUOTENAME(@n) + N' ADD MEMBER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
                                INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'OK', N'Dodat.');
                            END TRY
                            BEGIN CATCH INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
                    END
                    SET @k += 1;
                END
                SET @k = 1;
                WHILE @k <= ISNULL((SELECT MAX(Rb) FROM @srD), 0)
                BEGIN
                    SET @n = (SELECT n FROM @srD WHERE Rb = @k);
                    IF EXISTS (SELECT 1 FROM sys.server_role_members m JOIN sys.server_principals rp ON rp.principal_id = m.role_principal_id
                               WHERE rp.name COLLATE DATABASE_DEFAULT = @n AND m.member_principal_id = @pid)
                    BEGIN
                        IF @self = 1 AND @n = N'sysadmin'
                            INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'PRESKOCENO', N'Tvoj nalog se ne uklanja iz sysadmin (ostao bi bez prava na server).');
                        ELSE
                        BEGIN
                            SET @chg += 1;
                            IF @dry = 1 INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'PLAN', N'uklanja se');
                            ELSE
                                BEGIN TRY
                                    SET @sql = N'ALTER SERVER ROLE ' + QUOTENAME(@n) + N' DROP MEMBER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
                                    INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'OK', N'Uklonjen.');
                                END TRY
                                BEGIN CATCH INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloga na serveru ' + @n, 'GRESKA', ERROR_MESSAGE()); END CATCH
                        END
                    END
                    SET @k += 1;
                END
            END
            IF @chg = 0 AND NOT EXISTS (SELECT 1 FROM @r WHERE Prijava = @login)
                INSERT INTO @r (Prijava, Korak, Status, Poruka) VALUES (@login, N'Uloge', 'BEZ', N'Bez promjene (već je tako).');
        END
        SET @i += 1;
    END
END

SELECT CASE WHEN @err IS NOT NULL THEN 'GRESKA'
            WHEN EXISTS (SELECT 1 FROM @r WHERE Status = 'GRESKA') THEN CASE WHEN EXISTS (SELECT 1 FROM @r WHERE Status IN ('OK', 'PLAN')) THEN 'DJELIMICNO' ELSE 'GRESKA' END
            ELSE 'OK' END AS Status,
       ISNULL(@err, N'') AS Poruka, DB_NAME() AS Baza, @@SERVERNAME AS Server,
       (SELECT COUNT(*) FROM @r WHERE Status IN ('OK', 'PLAN')) AS Izmjena,
       (SELECT COUNT(*) FROM @r WHERE Status = 'PRESKOCENO') AS Preskoceno,
       (SELECT COUNT(*) FROM @r WHERE Status = 'GRESKA') AS Gresaka,
       (SELECT COUNT(*) FROM @L) AS Prijava;
SELECT Rb, Prijava, Korak, Status, Poruka FROM @r ORDER BY Rb;
