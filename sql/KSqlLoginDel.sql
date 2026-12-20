SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.50.0: brisanje SQL prijave (login) - Sifarnici - SQL prijave - Obrisi. Bez transakcije; svaki korak posebno.
-- Ne brise se: svoja prijava, sa, korisnik Pantheona (u ovoj ili drugoj bazi - brise se u Sifarnici - Korisnici, sa loginom),
-- prijava koja je trenutno prijavljena (sesije), vlasnik baze, vlasnik SQL Agent posla. Bez prava ALTER ANY LOGIN se ne brise.
-- Redoslijed: 1. DROP LOGIN (ako ne uspije - nista drugo se ne dira), 2. @users = 1: DROP USER korisnika ove prijave u bazama
-- (trazi se po SID-u; korisnik koji je vlasnik seme ostaje), 3. veza sa korisnikom Pantheona (dbo._CerIT_Prijave).
-- Parametri: @login, @users (1 = i korisnici u bazama), @dry (1 = samo provjera i podaci za potvrdu)
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max), @n int, @i int, @db sysname, @u sysname;
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(200), Status varchar(10), Poruka nvarchar(2000));
DECLARE @dbu TABLE (Rb int IDENTITY(1, 1), Db sysname, Korisnik sysname, Seme int, Pantheon int);
SET @login = LTRIM(RTRIM(ISNULL(@login, N'')));
DECLARE @sid varbinary(85), @type char(1), @pid int, @sysadm bit = 0;
SELECT @sid = sid, @type = type, @pid = principal_id FROM sys.server_principals
WHERE name = @login AND type IN ('S', 'U', 'G') AND name NOT LIKE '##%' AND name NOT LIKE 'NT SERVICE\%' AND name NOT LIKE 'NT AUTHORITY\%';
IF @sid IS NOT NULL SET @sysadm = CASE WHEN ISNULL(IS_SRVROLEMEMBER('sysadmin', @login), 0) = 1 THEN 1 ELSE 0 END;

-- korisnici ove prijave u bazama (po SID-u): ime, seme u vlasnistvu, korisnik Pantheona u toj bazi
IF @sid IS NOT NULL
BEGIN
    DECLARE @dbs TABLE (Rb int IDENTITY(1, 1), Db sysname);
    INSERT INTO @dbs (Db) SELECT name FROM sys.databases WHERE state = 0 AND HAS_DBACCESS(name) = 1 AND database_id > 4
                          ORDER BY CASE WHEN name = DB_NAME() THEN 0 ELSE 1 END, name;
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @dbs), 0)
    BEGIN
        SET @db = (SELECT Db FROM @dbs WHERE Rb = @i);
        SET @u = NULL; SET @n = 0;
        BEGIN TRY
            SET @sql = N'SELECT TOP 1 @u = d.name, @n = (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.schemas s WHERE s.principal_id = d.principal_id)
                         FROM ' + QUOTENAME(@db) + N'.sys.database_principals d WHERE d.sid = @sid AND d.type IN (''S'', ''U'', ''G'');';
            EXEC sp_executesql @sql, N'@sid varbinary(85), @u sysname OUTPUT, @n int OUTPUT', @sid, @u OUTPUT, @n OUTPUT;
            IF @u IS NOT NULL
            BEGIN
                DECLARE @p int = 0;
                SET @sql = N'IF OBJECT_ID(N''' + REPLACE(QUOTENAME(@db), N'''', N'''''') + N'.dbo.tHE_SetSubjContact'', ''U'') IS NOT NULL
                                 SELECT @p = COUNT(*) FROM ' + QUOTENAME(@db) + N'.dbo.tHE_SetSubjContact WHERE acUserId = @l;';
                BEGIN TRY EXEC sp_executesql @sql, N'@l nvarchar(128), @p int OUTPUT', @login, @p OUTPUT; END TRY BEGIN CATCH SET @p = 0; END CATCH
                INSERT INTO @dbu (Db, Korisnik, Seme, Pantheon) VALUES (@db, @u, @n, @p);
            END
        END TRY
        BEGIN CATCH END CATCH
        SET @i += 1;
    END
END
DECLARE @pantDb nvarchar(1000) = (SELECT STRING_AGG(CAST(Db AS nvarchar(max)), N', ') FROM @dbu WHERE Pantheon > 0);
DECLARE @sess int = (SELECT COUNT(*) FROM sys.dm_exec_sessions WHERE login_name = @login);
DECLARE @ownDb nvarchar(1000) = (SELECT STRING_AGG(CAST(name AS nvarchar(max)), N', ') FROM sys.databases WHERE owner_sid = @sid);
DECLARE @jobs nvarchar(1000) = NULL;
IF @sid IS NOT NULL
    BEGIN TRY
        SET @sql = N'SELECT @j = STRING_AGG(CAST(name AS nvarchar(max)), N'', '') FROM msdb.dbo.sysjobs WHERE owner_sid = @sid;';
        EXEC sp_executesql @sql, N'@sid varbinary(85), @j nvarchar(1000) OUTPUT', @sid, @jobs OUTPUT;
    END TRY
    BEGIN CATCH SET @jobs = NULL; END CATCH
DECLARE @vezaTxt nvarchar(400) = N'';
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL
BEGIN
    DECLARE @veza TABLE (anUserID int);
    INSERT INTO @veza (anUserID) SELECT anUserID FROM dbo._CerIT_Prijave WHERE acLogin = @login;
    SELECT TOP 1 @vezaTxt = c.acUserId + N' - ' + LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N'')))
    FROM @veza v JOIN dbo.tHE_SetSubjContact c ON c.anUserID = v.anUserID;
    IF @vezaTxt = N'' AND EXISTS (SELECT 1 FROM @veza) SET @vezaTxt = N'(korisnik Pantheona ne postoji)';
END

IF @login = N'' SET @err = N'Izaberi prijavu.';
ELSE IF @sid IS NULL SET @err = N'Prijava "' + @login + N'" ne postoji (ili je sistemska).';
ELSE IF @login = SUSER_SNAME() OR @login = ORIGINAL_LOGIN() SET @err = N'To je prijava sa kojom upravo radiš - ne može se obrisati.';
ELSE IF @pid = 1 OR @login = N'sa' SET @err = N'Prijava sa se ne briše (ako treba, isključi je u formi prijave).';
ELSE IF @pantDb IS NOT NULL SET @err = N'"' + @login + N'" je korisnik Pantheona (baza ' + @pantDb + N') - briše se u Šifarnici - Korisnici (Obriši, uz SQL login) ili se deaktivira.';
ELSE IF ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) = 0 SET @err = N'Nemaš pravo ALTER ANY LOGIN (brisanje prijava).';
ELSE IF @sysadm = 1 AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) = 0 SET @err = N'Prijava je administrator servera (sysadmin) - briše je samo član sysadmin.';
ELSE IF @sess > 0 SET @err = N'Prijava je trenutno prijavljena (' + CAST(@sess AS nvarchar(10)) + N' sesija) - odjavi je u modulu Sesije, pa obriši.';
ELSE IF @ownDb IS NOT NULL SET @err = N'Prijava je vlasnik baze: ' + @ownDb + N' - prvo promijeni vlasnika (ALTER AUTHORIZATION ON DATABASE).';
ELSE IF @jobs IS NOT NULL SET @err = N'Prijava je vlasnik SQL Agent poslova: ' + @jobs + N' - prvo promijeni vlasnika posla.';

IF @err IS NULL AND @dry = 0
BEGIN
    -- 1. prijava
    BEGIN TRY
        SET @sql = N'DROP LOGIN ' + QUOTENAME(@login) + N';';
        EXEC sp_executesql @sql;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL prijava', 'OK', N'Obrisana.');
    END TRY
    BEGIN CATCH
        SET @err = N'Prijava nije obrisana: ' + ERROR_MESSAGE();
    END CATCH
    -- 2. korisnici u bazama (tek kad je prijava obrisana)
    IF @err IS NULL
    BEGIN
        SET @i = 1;
        WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @dbu), 0)
        BEGIN
            SELECT @db = Db, @u = Korisnik, @n = Seme FROM @dbu WHERE Rb = @i;
            IF @users = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'OK', N'Ostaje (izabrano): ' + @u + N'.');
            ELSE IF @n > 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'GRESKA', N'Ostaje: ' + @u + N' je vlasnik šeme (' + CAST(@n AS nvarchar(10)) + N').');
            ELSE
            BEGIN
                BEGIN TRY
                    SET @sql = N'DROP USER ' + QUOTENAME(@u) + N';';
                    DECLARE @exec nvarchar(400) = QUOTENAME(@db) + N'.sys.sp_executesql';
                    EXEC @exec @sql;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'OK', N'Obrisan: ' + @u + N'.');
                END TRY
                BEGIN CATCH
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'GRESKA', @u + N': ' + ERROR_MESSAGE());
                END CATCH
            END
            SET @i += 1;
        END
        -- 3. veza sa korisnikom Pantheona
        IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL
            BEGIN TRY
                DELETE FROM dbo._CerIT_Prijave WHERE acLogin = @login;
                IF @@ROWCOUNT > 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza sa korisnikom Pantheona', 'OK', N'Uklonjena.');
            END TRY
            BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza sa korisnikom Pantheona', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
END

SELECT CASE WHEN @err IS NOT NULL THEN 'GRESKA' WHEN EXISTS (SELECT 1 FROM @r WHERE Status <> 'OK') THEN 'DJELIMICNO' ELSE 'OK' END AS Status,
       ISNULL(@err, N'') AS Poruka, @login AS Login,
       CASE @type WHEN 'S' THEN 'SQL' WHEN 'U' THEN 'Windows' WHEN 'G' THEN 'Windows grupa' ELSE '' END AS Tip,
       @sysadm AS Sysadmin, @vezaTxt AS Veza, DB_NAME() AS Baza, @@SERVERNAME AS Server,
       ISNULL((SELECT STRING_AGG(CAST(Db + N' (' + Korisnik + CASE WHEN Seme > 0 THEN N', vlasnik šeme' ELSE N'' END + N')' AS nvarchar(max)), N', ')
               WITHIN GROUP (ORDER BY Rb) FROM @dbu), N'') AS Baze,
       (SELECT COUNT(*) FROM @dbu) AS BrojBaza;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
