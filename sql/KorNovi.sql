SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.46.0: novi korisnik Pantheona (Sifarnici - Korisnici - Novi korisnik). Po uzoru na skriptu korisnika, uz ispravke:
--  * bez BEGIN / COMMIT TRANSACTION (pravilo za sve upite Cer IT-a): sve provjere su PRIJE bilo kakve izmjene, a ako neki
--    korak ne uspije, ponisti se ono sto je ovaj upit vec napravio (login / korisnik baze);
--  * login i korisnik baze se prave tek poslije provjera (ranije su ostajali i kad upis u Pantheon ne uspije);
--  * baza = DB_NAME() (ne fiksno [CEROVO]), bez USE;
--  * tPA_User je view nad tHE_SetSubjContact (acUserId IS NOT NULL): korisnik se upisuje SAMO u tHE_SetSubjContact
--    (upis i u view i u tabelu je pravio dvostruk / konfliktan red);
--  * korisnik je UVIJEK kontakt osoba 1 svog subjekta (anNo = 1, redni broj osobe u subjektu - nije Id korisnika):
--    nema je -> upisuje se; postoji bez prijave -> dobija prijavu (zadrzava svoj anUserID); postoji SA prijavom -> greska
--    (ranije bi UPDATE "preoteo" kontakt 1 drugog korisnika i promijenio mu anUserID);
--  * anUserIns / anUserChg = korisnik koji radi u Cer IT-u (ranije fiksno 7685);
--  * novi Id se ne poklapa sa Id-em ranije obrisanog korisnika koji jos ima prava ili arhivu (tPA_UserAutho,
--    tPA_LinkUserUserGroup, tPA_UserArh) - da novi korisnik ne naslijedi tudja prava.
-- @dry = 1: samo provjere i podaci za potvrdu (nista se ne mijenja).
-- Parametri: @login, @subj, @ime, @prezime, @title, @dept, @funkcija, @jezik, @role, @pwd, @dry
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(120), Status varchar(10), Poruka nvarchar(2000));
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max);
SET @login = LTRIM(RTRIM(ISNULL(@login, N'')));
SET @subj = LTRIM(RTRIM(ISNULL(@subj, '')));
SET @dept = LTRIM(RTRIM(ISNULL(@dept, '')));
SET @ime = LTRIM(RTRIM(ISNULL(@ime, N'')));
SET @prezime = LTRIM(RTRIM(ISNULL(@prezime, N'')));
SET @title = LTRIM(RTRIM(ISNULL(@title, N'')));
SET @pwd = N'';   -- 3.48.2: SQL login korisnika Pantheona se pravi bez lozinke - lozinku postavlja Pantheon (cuva je sifrovanu)
SET @funkcija = LTRIM(RTRIM(ISNULL(@funkcija, N'')));
SET @jezik = LTRIM(RTRIM(ISNULL(@jezik, '')));
IF @title = N'' SET @title = @subj;
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @loginEx bit = CASE WHEN EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @login) THEN 1 ELSE 0 END;
DECLARE @userEx bit = CASE WHEN EXISTS (SELECT 1 FROM sys.database_principals WHERE name = @login) THEN 1 ELSE 0 END;
DECLARE @loginOff bit = ISNULL((SELECT TOP 1 CAST(is_disabled AS int) FROM sys.server_principals WHERE name = @login), 0);
DECLARE @subjName nvarchar(255) = (SELECT TOP 1 ISNULL(acName2, '') FROM dbo.tHE_SetSubj WHERE acSubject = @subj);      -- NULL = subjekat ne postoji
-- kontakt osoba 1 subjekta (korisnik je uvijek anNo = 1)
DECLARE @c1Ex bit = 0, @c1Login sysname = NULL, @c1Id int = NULL, @c1Name nvarchar(300) = N'';
SELECT @c1Ex = 1, @c1Login = NULLIF(LTRIM(RTRIM(acUserId)), N''), @c1Id = anUserID, @c1Name = LTRIM(RTRIM(ISNULL(acName, N'') + N' ' + ISNULL(acSurname, N'')))
FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND anNo = 1;

-- ---------- provjere (nista se ne mijenja) ----------
IF @login = N'' SET @err = N'Upiši korisničko ime.';
ELSE IF LEN(@login) > 30 SET @err = N'Korisničko ime može imati najviše 30 znakova.';
ELSE IF @login LIKE N'%[\/[]%' OR @login LIKE N'%]%' OR @login LIKE N'% %' OR @login LIKE N'%;%' OR @login LIKE N'%''%' OR @login LIKE N'%"%'
    SET @err = N'Korisničko ime ne smije imati razmak ni znakove \ / [ ] ; '' ".';
ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE acUserId = @login)
    SET @err = N'Korisnik "' + @login + N'" već postoji u Pantheonu.';
ELSE IF @ime = N'' OR @prezime = N'' SET @err = N'Upiši ime i prezime.';
ELSE IF @subj = '' OR @subjName IS NULL SET @err = N'Subjekat "' + @subj + N'" ne postoji u šifarniku subjekata (tHE_SetSubj).';
ELSE IF @dept <> '' AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @dept AND acDept = 'T')
    SET @err = N'Odjeljenje "' + @dept + N'" ne postoji (subjekat sa oznakom odjeljenje).';
ELSE IF @c1Ex = 1 AND @c1Login IS NOT NULL
    SET @err = N'Subjekat "' + @subj + N'" već ima korisnika: kontakt osoba 1 ' + @c1Name + N' (prijava ' + @c1Login + N'). Novi korisnik treba svoj subjekat.';
ELSE IF NOT EXISTS (SELECT 1 FROM sys.database_principals WHERE name = @role AND type = 'R')
    SET @err = N'Uloga "' + ISNULL(@role, N'') + N'" ne postoji u bazi ' + DB_NAME() + N'.';
ELSE IF @loginEx = 0 AND ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) <> 1
    SET @err = N'Tvoj nalog nema pravo da pravi SQL login (ALTER ANY LOGIN) - prijavi se nalogom administratora SQL Servera.';
ELSE IF @userEx = 0 AND ISNULL(HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY USER'), 0) <> 1
    SET @err = N'Tvoj nalog nema pravo da pravi korisnike baze (ALTER ANY USER).';
ELSE IF ISNULL(HAS_PERMS_BY_NAME(@role, 'ROLE', 'ALTER'), 0) <> 1 AND ISNULL(IS_ROLEMEMBER('db_owner'), 0) <> 1 AND ISNULL(IS_ROLEMEMBER('db_securityadmin'), 0) <> 1
    SET @err = N'Tvoj nalog nema pravo da dodaje članove uloge ' + @role + N'.';
ELSE IF @userEx = 1 AND @loginEx = 1 AND NOT EXISTS (SELECT 1 FROM sys.database_principals d JOIN sys.server_principals s ON s.sid = d.sid WHERE d.name = @login AND s.name = @login)
    SET @err = N'U bazi već postoji korisnik "' + @login + N'" vezan za drugi SQL login - provjeri u SSMS-u (Security - Users).';
ELSE IF @userEx = 1 AND @loginEx = 0
    SET @err = N'U bazi postoji korisnik "' + @login + N'" bez SQL logina (siroče) - ukloni ga ili poveži u SSMS-u, pa pokušaj ponovo.';

-- novi Id: sljedeci posle najveceg, a da nema zaostalih prava / arhive ranije obrisanog korisnika
DECLARE @id int = (SELECT ISNULL(MAX(anUserID), 0) + 1 FROM dbo.tHE_SetSubjContact);
DECLARE @guard int = 0;
WHILE @guard < 1000 AND (EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE anUserID = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_UserAutho WHERE anUserId = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_LinkUserUserGroup WHERE anUserId = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_UserArh WHERE anUserId = @id))
BEGIN
    SET @id += 1; SET @guard += 1;
END

IF @c1Ex = 1 SET @id = @c1Id;                -- postojeca kontakt osoba 1 zadrzava svoj anUserID
IF @err IS NOT NULL OR @dry = 1
BEGIN
    SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, @id AS Id,
           1 AS KontaktNo, CAST(CASE WHEN @c1Ex = 0 THEN 1 ELSE 0 END AS bit) AS NoviKontakt, @c1Name AS KontaktIme,
           @loginEx AS LoginPostoji, @loginOff AS LoginIskljucen, @userEx AS KorisnikBazePostoji, ISNULL(@subjName, N'') AS SubjekatNaziv,
           DB_NAME() AS Baza, @@SERVERNAME AS Server;
    SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
    RETURN;
END

-- ---------- izmjene: login -> korisnik baze -> uloga -> Pantheon (kontakt osoba sa prijavom) ----------
DECLARE @madeLogin bit = 0, @madeUser bit = 0, @fail bit = 0;
IF @loginEx = 0
BEGIN
    BEGIN TRY
        SET @sql = N'CREATE LOGIN ' + QUOTENAME(@login) + N' WITH PASSWORD = N' + QUOTENAME(ISNULL(@pwd, N''), '''') +
                   N', DEFAULT_DATABASE = ' + QUOTENAME(DB_NAME()) + N', CHECK_POLICY = OFF, CHECK_EXPIRATION = OFF;';
        EXEC sp_executesql @sql;
        SET @madeLogin = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'OK', N'Napravljen' + CASE WHEN ISNULL(@pwd, N'') = N'' THEN N' (bez lozinke).' ELSE N' (sa lozinkom).' END);
    END TRY
    BEGIN CATCH
        SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'GRESKA', ERROR_MESSAGE());
    END CATCH
END
ELSE INSERT INTO @r (Korak, Status, Poruka) VALUES (N'SQL login', 'OK', N'Već postoji - koristi se postojeći (lozinka se ne mijenja)' + CASE WHEN @loginOff = 1 THEN N'; login je ISKLJUČEN.' ELSE N'.' END);

IF @fail = 0 AND @userEx = 0
BEGIN
    BEGIN TRY
        SET @sql = N'CREATE USER ' + QUOTENAME(@login) + N' FOR LOGIN ' + QUOTENAME(@login) + N' WITH DEFAULT_SCHEMA = [dbo];';
        EXEC sp_executesql @sql;
        SET @madeUser = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Napravljen.');
    END TRY
    BEGIN CATCH
        SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'GRESKA', ERROR_MESSAGE());
    END CATCH
END
ELSE IF @fail = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik baze ' + DB_NAME(), 'OK', N'Već postoji.');

IF @fail = 0
BEGIN
    BEGIN TRY
        IF ISNULL(IS_ROLEMEMBER(@role, @login), 0) = 1
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga ' + @role, 'OK', N'Već je član.');
        ELSE
        BEGIN
            SET @sql = N'ALTER ROLE ' + QUOTENAME(@role) + N' ADD MEMBER ' + QUOTENAME(@login) + N';';
            EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga ' + @role, 'OK', N'Dodat u ulogu.');
        END
    END TRY
    BEGIN CATCH
        SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Uloga ' + @role, 'GRESKA', ERROR_MESSAGE());
    END CATCH
END

IF @fail = 0
BEGIN
    BEGIN TRY
        IF @c1Ex = 0
        BEGIN
            -- nova kontakt osoba: kolone koje upit zna + obavezne kolone bez podrazumijevane vrijednosti (prazno / 0), da upis
            -- ne zavisi od verzije Pantheona; identity i izracunate kolone se preskacu
            DECLARE @known TABLE (c sysname PRIMARY KEY, v nvarchar(200));
            INSERT INTO @known (c, v) VALUES
                ('acSubject', '@subj'), ('anNo', '1'), ('acActive', '''T'''), ('acName', '@ime'), ('acSurname', '@prezime'),
                ('acUserId', '@login'), ('acPassword', ''''''), ('anUserID', '@id'), ('acDept', '@dept'), ('acTitle', '@title'),
                ('acFunction', 'NULLIF(@funkcija, N'''')'), ('acLangID', 'NULLIF(@jezik, '''')'), ('adTimeIns', 'GETDATE()'),
                ('anUserIns', '@uid'), ('adTimeChg', 'GETDATE()'), ('anUserChg', '@uid');
            DECLARE @cols nvarchar(max), @vals nvarchar(max);
            SELECT @cols = STRING_AGG(CAST(QUOTENAME(c.name) AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY c.column_id),
                   @vals = STRING_AGG(CAST(COALESCE(k.v,
                               CASE WHEN TYPE_NAME(c.system_type_id) IN ('tinyint', 'smallint', 'int', 'bigint') AND (c.name = 'anQId' OR uq.u = 1) THEN N'(SELECT ISNULL(MAX(z.' + QUOTENAME(c.name) + N'), 0) + 1 FROM dbo.tHE_SetSubjContact z)' END,
                               CASE WHEN TYPE_NAME(c.system_type_id) IN ('bit', 'tinyint', 'smallint', 'int', 'bigint', 'decimal', 'numeric', 'money', 'smallmoney', 'float', 'real') THEN '0'
                                    WHEN TYPE_NAME(c.system_type_id) IN ('datetime', 'smalldatetime', 'date', 'datetime2', 'datetimeoffset') THEN 'GETDATE()'
                                    WHEN TYPE_NAME(c.system_type_id) IN ('varbinary', 'binary', 'image') THEN '0x'
                                    WHEN TYPE_NAME(c.system_type_id) = 'uniqueidentifier' THEN 'NEWID()'
                                    ELSE '''''' END) AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY c.column_id)
            FROM sys.columns c
                LEFT JOIN @known k ON k.c = c.name
                OUTER APPLY (SELECT TOP 1 1 AS u FROM sys.index_columns ic JOIN sys.indexes ix ON ix.object_id = ic.object_id AND ix.index_id = ic.index_id
                             WHERE ic.object_id = c.object_id AND ic.column_id = c.column_id AND ix.is_unique = 1) uq  -- 3.48.0: jedinstvena brojcana / anQId = najveca + 1
            WHERE c.object_id = OBJECT_ID('dbo.tHE_SetSubjContact') AND c.is_identity = 0 AND c.is_computed = 0
              AND TYPE_NAME(c.system_type_id) NOT IN ('timestamp', 'rowversion')
              AND (k.c IS NOT NULL OR (c.is_nullable = 0 AND c.default_object_id = 0));
            SET @sql = N'INSERT INTO dbo.tHE_SetSubjContact (' + @cols + N') VALUES (' + @vals + N');';
            EXEC sp_executesql @sql,
                N'@subj varchar(30), @ime nvarchar(256), @prezime nvarchar(256), @login sysname, @id int, @dept varchar(30), @title nvarchar(555), @funkcija nvarchar(256), @jezik varchar(2), @uid int',
                @subj, @ime, @prezime, @login, @id, @dept, @title, @funkcija, @jezik, @uid;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pantheon', 'OK', N'Korisnik upisan: Id ' + CAST(@id AS nvarchar(10)) + N', kontakt osoba 1 subjekta ' + @subj + N'.');
        END
        ELSE
        BEGIN
            UPDATE dbo.tHE_SetSubjContact
            SET acUserId = @login, acActive = 'T', acName = @ime, acSurname = @prezime, acDept = @dept,
                acFunction = ISNULL(NULLIF(@funkcija, N''), acFunction), acLangID = ISNULL(NULLIF(@jezik, ''), acLangID),
                acPassword = ISNULL(acPassword, ''), adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg)
            WHERE acSubject = @subj AND anNo = 1 AND (acUserId IS NULL OR LTRIM(RTRIM(acUserId)) = N'');
            IF @@ROWCOUNT <> 1 THROW 50001, 'Kontakt osoba 1 nije pronađena (ili je u međuvremenu dobila prijavu).', 1;
            SET @id = (SELECT anUserID FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND anNo = 1);
            -- 3.48.1: acTitle je u nekim bazama izracunata kolona (Pantheon je sam sastavlja) - upisuje se samo ako nije,
            -- kroz dinamicki upit (staticki UPDATE izracunate kolone rusi cijeli upit vec pri prevodjenju, i pri provjeri)
            IF ISNULL(COLUMNPROPERTY(OBJECT_ID('dbo.tHE_SetSubjContact'), 'acTitle', 'IsComputed'), 1) = 0 AND @title <> N''
                EXEC sp_executesql N'UPDATE dbo.tHE_SetSubjContact SET acTitle = @t WHERE anUserID = @i;', N'@t nvarchar(555), @i int', @title, @id;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pantheon', 'OK', N'Prijava dodata postojećoj kontakt osobi 1 subjekta ' + @subj + N' (Id ' + CAST(@id AS nvarchar(10)) + N').');
        END
    END TRY
    BEGIN CATCH
        SET @fail = 1;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Pantheon', 'GRESKA', ERROR_MESSAGE());
    END CATCH
END

-- neuspjeh: ukloni ono sto je ovaj upit napravio (korisnik baze, login)
IF @fail = 1
BEGIN
    IF @madeUser = 1
    BEGIN
        BEGIN TRY
            SET @sql = N'DROP USER ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'OK', N'Korisnik baze uklonjen.');
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'GRESKA', N'Korisnik baze nije uklonjen: ' + ERROR_MESSAGE()); END CATCH
    END
    IF @madeLogin = 1
    BEGIN
        BEGIN TRY
            SET @sql = N'DROP LOGIN ' + QUOTENAME(@login) + N';'; EXEC sp_executesql @sql;
            INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'OK', N'SQL login uklonjen.');
        END TRY
        BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Poništavanje', 'GRESKA', N'SQL login nije uklonjen: ' + ERROR_MESSAGE()); END CATCH
    END
END

SELECT CASE WHEN @fail = 0 THEN 'OK' ELSE 'GRESKA' END AS Status,
       ISNULL((SELECT TOP 1 Poruka FROM @r WHERE Status = 'GRESKA' ORDER BY Rb), N'') AS Poruka, @id AS Id,
       1 AS KontaktNo, CAST(CASE WHEN @c1Ex = 0 THEN 1 ELSE 0 END AS bit) AS NoviKontakt, @c1Name AS KontaktIme,
       @loginEx AS LoginPostoji, @loginOff AS LoginIskljucen, @userEx AS KorisnikBazePostoji, ISNULL(@subjName, N'') AS SubjekatNaziv,
       DB_NAME() AS Baza, @@SERVERNAME AS Server;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
