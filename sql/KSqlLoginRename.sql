SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.56.0: promjena naziva SQL prijave (Sifarnici - SQL prijave - polje Prijava (login)). ALTER LOGIN ... WITH NAME:
-- lozinka, SID, uloge na serveru, vlasnistva i prava ostaju (vezani su za prijavu, ne za naziv). Bez transakcije.
-- 3.57.0: i KORISNIK PANTHEONA (SQL prijave, ili Korisnici - Korisnicko ime - Promijeni): uz prijavu dobija novo korisnicko
-- ime i u Pantheonu. U svakoj bazi gdje je korisnik (tHE_SetSubjContact.acUserId) mijenja se naziv u svim tabelama sa
-- kolonom acUserId / acUserIdRLS (korisnik, licna podesavanja tPA_UserSetting, prava *UserSecurity...), samo redovi tog
-- korisnika (gdje tabela ima anUserId - samo njegov Id). _Undo tabele (istorija izmjena) i tabele Cer IT-a se ne diraju.
-- LOZINKA SE NE DIRA (ni ALTER LOGIN ... PASSWORD ni acPassword).
-- Uslovi za korisnika Pantheona: nije prijavljen (nema sesiju), novi naziv nije ni u jednoj od tih tabela (ostaci ranije
-- obrisanog korisnika), samo slova a-z, brojevi i . _ - @ (dio kolona je varchar), pravo izmjene svih tabela i korisnika baza.
-- Ako neki korak ne uspije, sve uradjeno se vraca na staro obrnutim redom (bez transakcije) i prijavi se svaki korak.
-- 3.57.0: i SVOJA prijava (sa kojom radi Cer IT - Cer IT poslije nastavlja novim nazivom); korisnici i u bazama master i msdb;
-- sema istog naziva kao korisnik (pravi je sp_adduser): ako je prazna - nova sema novog naziva (vlasnik korisnik),
-- podrazumijevana sema prelazi na nju, stara se brise; sema sa objektima / pravima ostaje (radi kao i prije).
-- Ne preimenuje se: Windows prijava, sa, ni u naziv koji je vec korisnik Pantheona.
-- Redoslijed: 1. ALTER LOGIN [staro] WITH NAME = [novo] (ako ne uspije - nista drugo se ne dira), 2. korisnik ove prijave u
-- bazama (po SID-u) koji se zove kao prijava (@users = 1; korisniku Pantheona uvijek), 3. korisnik Pantheona (tHE_SetSubjContact
-- pa ostale tabele), 4. seme (nije presudno - greska ne vraca ostalo), 5. veza sa korisnikom Pantheona (dbo._CerIT_Prijave.acLogin).
-- Parametri: @login (sadasnji naziv), @newName (novi naziv), @users (1 = i korisnici u bazama), @dry (1 = samo provjera)
DECLARE @err nvarchar(2000) = NULL, @fail nvarchar(2000) = NULL, @sql nvarchar(max), @i int, @db sysname, @u sysname, @n int, @p int, @z int,
        @pid2 int, @exec nvarchar(400), @obj nvarchar(300), @tbl sysname, @col sysname, @idc sysname, @uid int, @cu int, @rv int = 0, @lst nvarchar(2000),
        @upid int, @dsch sysname, @sch int, @schObj int, @schNew int, @schDef int, @schPerm int, @st int, @msg nvarchar(2000);
DECLARE @r TABLE (Rb int IDENTITY(1, 1), Korak nvarchar(200), Status varchar(10), Poruka nvarchar(2000));
DECLARE @dbu TABLE (Rb int IDENTITY(1, 1), Db sysname, Korisnik sysname, PantOld int, PantNew int, Zauzeto int, PantId int NULL, PravoUser int,
                    Uradjeno bit NOT NULL DEFAULT 0,
                    DefSema sysname NULL, SemaId int NULL, SemaObj int NULL, SemaNova int NULL, SemaDef int NULL, SemaPerm int NULL);   -- 3.57.0: sema istog naziva
-- 3.57.0: tabele Pantheona sa korisnickim imenom (po bazi); Seq = redoslijed izmjene, Redova = redovi tog korisnika,
-- Zauzeto = redovi koji vec imaju novi naziv, Duzina = najvise znakova u koloni, Pravo = UPDATE
DECLARE @tg TABLE (Rb int IDENTITY(1, 1), Seq int NULL, Db sysname, DbRb int, Obj nvarchar(300), Tbl sysname, Col sysname, IdCol sysname NULL,
                   Uid int NULL, Ord int, Duzina int, Pravo int, Redova int NULL, Zauzeto int NULL, Uradjeno bit NOT NULL DEFAULT 0, Izmijenjeno int NULL);
SET @login = LTRIM(RTRIM(ISNULL(@login, N'')));
SET @newName = LTRIM(RTRIM(ISNULL(@newName, N'')));
DECLARE @sid varbinary(85), @type char(1), @pid int, @sysadm bit = 0;
SELECT @sid = sid, @type = type, @pid = principal_id FROM sys.server_principals
WHERE name = @login AND type IN ('S', 'U', 'G') AND name NOT LIKE '##%' AND name NOT LIKE 'NT SERVICE\%' AND name NOT LIKE 'NT AUTHORITY\%';
IF @sid IS NOT NULL SET @sysadm = CASE WHEN ISNULL(IS_SRVROLEMEMBER('sysadmin', @login), 0) = 1 THEN 1 ELSE 0 END;

-- korisnici ove prijave u bazama (po SID-u); korisnik Pantheona sa starim / novim nazivom; novi naziv vec zauzet u bazi
IF @sid IS NOT NULL
BEGIN
    DECLARE @dbs TABLE (Rb int IDENTITY(1, 1), Db sysname);
    INSERT INTO @dbs (Db) SELECT name FROM sys.databases WHERE state = 0 AND HAS_DBACCESS(name) = 1 AND database_id NOT IN (2, 3)   -- 3.57.0: i master, msdb
                          ORDER BY CASE WHEN name = DB_NAME() THEN 0 ELSE 1 END, name;
    SET @i = 1;
    WHILE @i <= ISNULL((SELECT MAX(Rb) FROM @dbs), 0)
    BEGIN
        SET @db = (SELECT Db FROM @dbs WHERE Rb = @i);
        SET @u = NULL; SET @z = 0; SET @pid2 = NULL; SET @upid = NULL; SET @dsch = NULL; SET @sch = NULL; SET @schObj = 0; SET @schNew = 0; SET @schDef = 0; SET @schPerm = 0;
        BEGIN TRY
            SET @sql = N'SELECT TOP 1 @u = d.name, @upid = d.principal_id, @dsch = d.default_schema_name FROM ' + QUOTENAME(@db) + N'.sys.database_principals d WHERE d.sid = @sid AND d.type IN (''S'', ''U'', ''G'');
                         SELECT @z = COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.database_principals d WHERE d.name = @nn AND (d.sid IS NULL OR d.sid <> @sid);
                         SELECT @sch = s.schema_id FROM ' + QUOTENAME(@db) + N'.sys.schemas s WHERE s.name = @u AND s.principal_id = @upid;
                         IF @sch IS NOT NULL
                             SELECT @schObj = (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.objects o WHERE o.schema_id = @sch)
                                            + (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.types t WHERE t.schema_id = @sch AND t.is_user_defined = 1)
                                            + (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.xml_schema_collections x WHERE x.schema_id = @sch),
                                    @schNew = (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.schemas s WHERE s.name = @nn),
                                    @schDef = (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.database_principals d WHERE d.default_schema_name = @u AND d.principal_id <> @upid),
                                    @schPerm = (SELECT COUNT(*) FROM ' + QUOTENAME(@db) + N'.sys.database_permissions p WHERE p.class = 3 AND p.major_id = @sch);';
            EXEC sp_executesql @sql, N'@sid varbinary(85), @nn sysname, @u sysname OUTPUT, @z int OUTPUT, @upid int OUTPUT, @dsch sysname OUTPUT, @sch int OUTPUT,
                                       @schObj int OUTPUT, @schNew int OUTPUT, @schDef int OUTPUT, @schPerm int OUTPUT',
                               @sid, @newName, @u OUTPUT, @z OUTPUT, @upid OUTPUT, @dsch OUTPUT, @sch OUTPUT, @schObj OUTPUT, @schNew OUTPUT, @schDef OUTPUT, @schPerm OUTPUT;
            SET @p = 0; SET @n = 0;
            -- 3.57.0: @n bez reda samog korisnika (promjena samo velikih / malih slova), @pid2 = Id korisnika Pantheona u toj bazi
            SET @sql = N'IF OBJECT_ID(N''' + REPLACE(QUOTENAME(@db), N'''', N'''''') + N'.dbo.tHE_SetSubjContact'', ''U'') IS NOT NULL
                             SELECT @p = SUM(CASE WHEN acUserId = @l THEN 1 ELSE 0 END),
                                    @n = SUM(CASE WHEN acUserId = @nn AND NOT (acUserId = @l) THEN 1 ELSE 0 END),
                                    @pid2 = MIN(CASE WHEN acUserId = @l THEN anUserID END)
                             FROM ' + QUOTENAME(@db) + N'.dbo.tHE_SetSubjContact WHERE acUserId IN (@l, @nn);';
            BEGIN TRY EXEC sp_executesql @sql, N'@l nvarchar(128), @nn nvarchar(128), @p int OUTPUT, @n int OUTPUT, @pid2 int OUTPUT', @login, @newName, @p OUTPUT, @n OUTPUT, @pid2 OUTPUT; END TRY
            BEGIN CATCH SET @p = 0; SET @n = 0; SET @pid2 = NULL; END CATCH
            IF @u IS NOT NULL OR ISNULL(@p, 0) > 0 OR ISNULL(@n, 0) > 0
                INSERT INTO @dbu (Db, Korisnik, PantOld, PantNew, Zauzeto, PantId, PravoUser, DefSema, SemaId, SemaObj, SemaNova, SemaDef, SemaPerm)
                VALUES (@db, ISNULL(@u, N''), ISNULL(@p, 0), ISNULL(@n, 0), ISNULL(@z, 0), @pid2, ISNULL(HAS_PERMS_BY_NAME(@db, 'DATABASE', 'ALTER ANY USER'), 0),
                        @dsch, @sch, ISNULL(@schObj, 0), ISNULL(@schNew, 0), ISNULL(@schDef, 0), ISNULL(@schPerm, 0));
        END TRY
        BEGIN CATCH END CATCH
        SET @i += 1;
    END
END
DECLARE @isPant bit = CASE WHEN EXISTS (SELECT 1 FROM @dbu WHERE PantOld > 0) THEN 1 ELSE 0 END;
DECLARE @pantNew nvarchar(1000) = (SELECT STRING_AGG(CAST(Db AS nvarchar(max)), N', ') FROM @dbu WHERE PantNew > 0);
DECLARE @pantBaze nvarchar(1000) = (SELECT STRING_AGG(CAST(Db + N' (Id ' + ISNULL(CAST(PantId AS nvarchar(12)), N'?') + N')' AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY Rb)
                                    FROM @dbu WHERE PantOld > 0);
IF @isPant = 1 SET @users = 1;                                       -- korisniku Pantheona se korisnik u bazi uvijek preimenuje
-- 3.57.0: svoja prijava (Cer IT radi sa njom) se moze preimenovati; njene sesije Cer IT-a sa ovog racunara se ne broje
DECLARE @self bit = CASE WHEN @login <> N'' AND (@login = SUSER_SNAME() OR @login = ORIGINAL_LOGIN()) THEN 1 ELSE 0 END;
DECLARE @sess int = (SELECT COUNT(*) FROM sys.dm_exec_sessions WHERE login_name = @login AND session_id <> @@SPID
                     AND NOT (@self = 1 AND ISNULL(program_name, N'') = N'CerIT' AND ISNULL(host_name, N'') = ISNULL(HOST_NAME(), N'')));
DECLARE @vezaTxt nvarchar(400) = N'';
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL
    SELECT TOP 1 @vezaTxt = ISNULL(c.acUserId + N' - ' + LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))), N'(korisnik Pantheona ne postoji)')
    FROM dbo._CerIT_Prijave v LEFT JOIN dbo.tHE_SetSubjContact c ON c.anUserID = v.anUserID
    WHERE v.acLogin = @login;
DECLARE @cerUid int = NULL;                                          -- ko mijenja (anUserChg u tHE_SetSubjContact ove baze)
IF OBJECT_ID('dbo.tPA_User') IS NOT NULL
    SET @cerUid = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));

IF @login = N'' SET @err = N'Izaberi prijavu.';
ELSE IF @sid IS NULL SET @err = N'Prijava "' + @login + N'" ne postoji (ili je sistemska).';
ELSE IF @type <> 'S' SET @err = N'"' + @login + N'" je Windows prijava - njen naziv je naziv Windows naloga i ne mijenja se na SQL Serveru.';
ELSE IF @newName = N'' SET @err = N'Upiši novi naziv prijave.';
ELSE IF @newName = @login COLLATE Latin1_General_BIN SET @err = N'Novi naziv je isti kao sadašnji.';
ELSE IF LEN(@newName) > 128 OR @newName LIKE N'%[\/[]%' OR @newName LIKE N'%]%' OR @newName LIKE N'% %' OR @newName LIKE N'%;%' OR @newName LIKE N'%''%' OR @newName LIKE N'%"%' OR @newName LIKE N'##%'
    SET @err = N'Novi naziv ne smije imati razmak ni znakove \ / [ ] ; '' ".';
ELSE IF EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @newName AND principal_id <> @pid)
    SET @err = N'Prijava (ili uloga) "' + @newName + N'" već postoji na serveru.';
ELSE IF @pid = 1 OR @login = N'sa' SET @err = N'Prijava sa se ne preimenuje.';
ELSE IF @pantNew IS NOT NULL
    SET @err = N'"' + @newName + N'" je već korisničko ime drugog korisnika Pantheona (baza ' + @pantNew + N'). Izaberi drugi naziv.';
ELSE IF ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) = 0 SET @err = N'Nemaš pravo ALTER ANY LOGIN (izmjena prijava) - prijavi se nalogom administratora SQL Servera.';
ELSE IF @sysadm = 1 AND ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) = 0 SET @err = N'Prijava je administrator servera (sysadmin) - preimenuje je samo član sysadmin.';
-- 3.57.0: korisnik Pantheona
ELSE IF @isPant = 1 AND @newName COLLATE Latin1_General_BIN LIKE N'%[^A-Za-z0-9_.@-]%' COLLATE Latin1_General_BIN
    SET @err = N'Korisničko ime korisnika Pantheona: samo slova bez kvačica (A-Z, a-z), brojevi i . _ - @ (Pantheon ga čuva i u kolonama bez naših slova).';
ELSE IF @isPant = 1 AND LEN(@newName) > 30 SET @err = N'Korisničko ime korisnika Pantheona: najviše 30 znakova.';
ELSE IF @isPant = 1 AND @sess > 0
    SET @err = N'"' + @login + N'" je sada prijavljen (' + CAST(@sess AS nvarchar(12)) + N' sesija' + CASE WHEN @self = 1 THEN N' osim Cer IT-a na ovom računaru' ELSE N'' END
             + N'). Prvo ga odjavi (Sesije - Odjavi označene korisnike) i neka ne radi u Pantheonu dok se ime ne promijeni.';
ELSE IF @isPant = 1 AND EXISTS (SELECT 1 FROM @dbu WHERE PantOld > 1)
    SET @err = N'U bazi ' + (SELECT TOP 1 Db FROM @dbu WHERE PantOld > 1) + N' ima više korisnika Pantheona sa imenom "' + @login + N'" - provjeri Korisnike.';
ELSE IF @isPant = 1 AND EXISTS (SELECT 1 FROM @dbu WHERE Korisnik = @login AND Zauzeto > 0)
    SET @err = N'U bazi ' + (SELECT TOP 1 Db FROM @dbu WHERE Korisnik = @login AND Zauzeto > 0) + N' već postoji korisnik baze "' + @newName + N'" - izaberi drugi naziv.';
ELSE IF @isPant = 1 AND EXISTS (SELECT 1 FROM @dbu WHERE Korisnik = @login AND PravoUser = 0)
    SET @err = N'Nemaš pravo ALTER ANY USER u bazi ' + (SELECT TOP 1 Db FROM @dbu WHERE Korisnik = @login AND PravoUser = 0) + N' - prijavi se nalogom administratora.';

-- 3.57.0: tabele Pantheona sa korisnickim imenom (u svakoj bazi gdje je korisnik Pantheona) i broj redova
IF @err IS NULL AND @isPant = 1
BEGIN
    SET @i = 1;
    WHILE @err IS NULL AND @i <= ISNULL((SELECT MAX(Rb) FROM @dbu), 0)
    BEGIN
        SET @db = NULL;
        SELECT @db = Db, @pid2 = PantId FROM @dbu WHERE Rb = @i AND PantOld = 1;
        IF @db IS NOT NULL
        BEGIN
            BEGIN TRY
                SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                SET @sql = N'SELECT @db, @dbRb, QUOTENAME(SCHEMA_NAME(t.schema_id)) + N''.'' + QUOTENAME(t.name), t.name, c.name,
                        (SELECT TOP 1 i.name FROM sys.columns i WHERE i.object_id = t.object_id AND LOWER(i.name) = N''anuserid'' AND i.system_type_id = 56),
                        @uid,
                        CASE WHEN t.name = N''tHE_SetSubjContact'' AND SCHEMA_NAME(t.schema_id) = N''dbo'' THEN 0 WHEN LOWER(c.name) = N''acuserid'' THEN 1 ELSE 2 END,
                        CASE WHEN c.max_length = -1 THEN 4000 WHEN TYPE_NAME(c.system_type_id) IN (N''nchar'', N''nvarchar'') THEN c.max_length / 2 ELSE c.max_length END,
                        ISNULL(HAS_PERMS_BY_NAME(QUOTENAME(SCHEMA_NAME(t.schema_id)) + N''.'' + QUOTENAME(t.name), N''OBJECT'', N''UPDATE''), 0)
                    FROM sys.tables t JOIN sys.columns c ON c.object_id = t.object_id
                    WHERE t.is_ms_shipped = 0 AND t.temporal_type <> 1 AND t.name NOT LIKE N''%[_]Undo'' AND t.name NOT LIKE N''[_]CerIT[_]%''
                      AND LOWER(c.name) IN (N''acuserid'', N''acuseridrls'') AND c.is_computed = 0
                      AND TYPE_NAME(c.system_type_id) IN (N''char'', N''varchar'', N''nchar'', N''nvarchar'');';
                INSERT INTO @tg (Db, DbRb, Obj, Tbl, Col, IdCol, Uid, Ord, Duzina, Pravo)
                EXEC @exec @sql, N'@db sysname, @dbRb int, @uid int', @db, @i, @pid2;
            END TRY
            BEGIN CATCH SET @err = N'Tabele Pantheona u bazi ' + @db + N' se ne mogu pročitati: ' + ERROR_MESSAGE(); END CATCH
        END
        SET @i += 1;
    END
    SET @i = 1;
    WHILE @err IS NULL AND @i <= ISNULL((SELECT MAX(Rb) FROM @tg), 0)
    BEGIN
        SELECT @db = Db, @obj = Obj, @col = Col, @idc = IdCol, @uid = Uid FROM @tg WHERE Rb = @i;
        SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
        SET @sql = N'SELECT @n = COUNT(*) FROM ' + @obj + N' WHERE ' + QUOTENAME(@col) + N' = @l' + CASE WHEN @idc IS NULL THEN N'' ELSE N' AND ' + QUOTENAME(@idc) + N' = @id' END + N';
                     SELECT @z = COUNT(*) FROM ' + @obj + N' WHERE ' + QUOTENAME(@col) + N' = @nn AND NOT (' + QUOTENAME(@col) + N' = @l'
                     + CASE WHEN @idc IS NULL THEN N'' ELSE N' AND ISNULL(' + QUOTENAME(@idc) + N', -2147483648) = @id' END + N');';
        BEGIN TRY
            SET @n = 0; SET @z = 0;
            EXEC @exec @sql, N'@l nvarchar(128), @nn nvarchar(128), @id int, @n int OUTPUT, @z int OUTPUT', @login, @newName, @uid, @n OUTPUT, @z OUTPUT;
            UPDATE @tg SET Redova = @n, Zauzeto = @z WHERE Rb = @i;
        END TRY
        BEGIN CATCH SET @err = N'Tabela ' + @db + N'.' + @obj + N' se ne može pročitati: ' + ERROR_MESSAGE(); END CATCH
        SET @i += 1;
    END
    IF @err IS NULL
    BEGIN
        SET @lst = (SELECT STRING_AGG(CAST(Db + N'.' + Tbl AS nvarchar(max)), N', ') FROM @tg WHERE Redova > 0 AND Pravo = 0);
        IF @lst IS NOT NULL SET @err = N'Nemaš pravo izmjene (UPDATE) tabela: ' + @lst + N' - prijavi se nalogom administratora.';
    END
    IF @err IS NULL
    BEGIN
        SET @lst = (SELECT STRING_AGG(CAST(Db + N'.' + Tbl + N'.' + Col + N' (' + CAST(Zauzeto AS nvarchar(12)) + N')' AS nvarchar(max)), N', ') FROM @tg WHERE Zauzeto > 0);
        IF @lst IS NOT NULL
            SET @err = N'Naziv "' + @newName + N'" već postoji u tabelama Pantheona (ostaci ranije obrisanog ili preimenovanog korisnika): ' + @lst + N'. Izaberi drugi naziv.';
    END
    IF @err IS NULL
    BEGIN
        SET @lst = (SELECT STRING_AGG(CAST(Db + N'.' + Tbl + N'.' + Col + N' (' + CAST(Duzina AS nvarchar(12)) + N')' AS nvarchar(max)), N', ') FROM @tg WHERE Redova > 0 AND Duzina < LEN(@newName));
        IF @lst IS NOT NULL SET @err = N'Novi naziv je predug za kolone (najviše znakova): ' + @lst + N'.';
    END
    IF @err IS NULL AND EXISTS (SELECT 1 FROM @dbu d WHERE d.PantOld > 0 AND NOT EXISTS (SELECT 1 FROM @tg t WHERE t.Db = d.Db AND t.Ord = 0 AND t.Redova = 1))
        SET @err = N'Korisnik Pantheona "' + @login + N'" nije pronađen u tHE_SetSubjContact (baza ' + (SELECT TOP 1 d.Db FROM @dbu d WHERE d.PantOld > 0) + N').';
    -- redoslijed izmjene: po bazi, prvo korisnik (tHE_SetSubjContact), pa ostale acUserId, pa prava (acUserIdRLS)
    ;WITH x AS (SELECT Seq, ROW_NUMBER() OVER (ORDER BY DbRb, Ord, Tbl, Col) AS n FROM @tg WHERE Redova > 0) UPDATE x SET Seq = n;
END
-- pregled izmjena u Pantheonu (za potvrdu): po bazi - tabele sa acUserId i ukupno prava (acUserIdRLS)
DECLARE @podaci nvarchar(max) = N'', @brTab int = 0, @brRed int = 0;
SELECT @brTab = COUNT(*), @brRed = ISNULL(SUM(Redova), 0) FROM @tg WHERE Redova > 0;
SELECT @podaci = STRING_AGG(CAST(x.Txt AS nvarchar(max)), NCHAR(13) + NCHAR(10)) WITHIN GROUP (ORDER BY x.DbRb)
FROM (SELECT g.DbRb, g.Db + N': '
             + ISNULL((SELECT STRING_AGG(CAST(t.Tbl + N' ' + FORMAT(t.Redova, N'N0', N'de-DE') AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY t.Ord, t.Tbl)
                       FROM @tg t WHERE t.Db = g.Db AND t.Redova > 0 AND LOWER(t.Col) = N'acuserid'), N'')
             + ISNULL((SELECT N', prava (acUserIdRLS) ' + FORMAT(SUM(t.Redova), N'N0', N'de-DE') + N' u ' + CAST(COUNT(*) AS nvarchar(12)) + N' tabela'
                       FROM @tg t WHERE t.Db = g.Db AND t.Redova > 0 AND LOWER(t.Col) <> N'acuserid' HAVING COUNT(*) > 0), N'') AS Txt
      FROM (SELECT DISTINCT Db, DbRb FROM @tg) g) x;

IF @err IS NULL AND @dry = 0
BEGIN
    -- 1. naziv prijave (lozinka se ne dira)
    BEGIN TRY
        SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + N' WITH NAME = ' + QUOTENAME(@newName) + N';';
        EXEC sp_executesql @sql;
        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Naziv prijave', 'OK', @login + N' -> ' + @newName + N' (lozinka, uloge i prava su ostali isti).');
    END TRY
    BEGIN CATCH
        SET @err = N'Naziv nije promijenjen: ' + ERROR_MESSAGE();
    END CATCH
    IF @err IS NULL
    BEGIN
        -- 2. korisnici u bazama (tek kad je prijava preimenovana): samo korisnik koji se zove kao prijava
        SET @i = 1;
        WHILE @fail IS NULL AND @i <= ISNULL((SELECT MAX(Rb) FROM @dbu), 0)
        BEGIN
            SELECT @db = Db, @u = Korisnik, @z = Zauzeto FROM @dbu WHERE Rb = @i;
            IF @u = N'' BEGIN SET @i += 1; CONTINUE; END
            IF @users = 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'OK', N'Ostaje ' + @u + N' (izabrano).');
            ELSE IF @u <> @login INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'OK', N'Ostaje ' + @u + N' (naziv nije isti kao prijava).');
            ELSE IF @z > 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'GRESKA', N'Ostaje ' + @u + N': u bazi već postoji korisnik ' + @newName + N'.');
            ELSE
            BEGIN
                BEGIN TRY
                    SET @sql = N'ALTER USER ' + QUOTENAME(@u) + N' WITH NAME = ' + QUOTENAME(@newName) + N';';
                    SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                    EXEC @exec @sql;
                    UPDATE @dbu SET Uradjeno = 1 WHERE Rb = @i;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'OK', @u + N' -> ' + @newName + N'.');
                END TRY
                BEGIN CATCH
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik u bazi ' + @db, 'GRESKA', @u + N': ' + ERROR_MESSAGE());
                    IF @isPant = 1 SET @fail = N'korisnik u bazi ' + @db + N': ' + ERROR_MESSAGE();
                END CATCH
            END
            SET @i += 1;
        END
        -- 3. korisnik Pantheona: tHE_SetSubjContact, pa licna podesavanja i prava (samo redovi tog korisnika)
        IF @fail IS NULL AND @isPant = 1
        BEGIN
            SET @i = 1;
            WHILE @fail IS NULL AND @i <= ISNULL((SELECT MAX(Seq) FROM @tg), 0)
            BEGIN
                SELECT @db = Db, @obj = Obj, @tbl = Tbl, @col = Col, @idc = IdCol, @uid = Uid FROM @tg WHERE Seq = @i;
                SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                SET @cu = CASE WHEN @db = DB_NAME() THEN @cerUid END;
                SET @sql = N'UPDATE ' + @obj + N' SET ' + QUOTENAME(@col) + N' = @nn'
                         + CASE WHEN @tbl = N'tHE_SetSubjContact' THEN N', adTimeChg = GETDATE(), anUserChg = ISNULL(@cu, ISNULL((SELECT TOP 1 x.anUserID FROM dbo.tHE_SetSubjContact x WHERE x.acUserId = SUSER_SNAME()), anUserChg))' ELSE N'' END
                         + N' WHERE ' + QUOTENAME(@col) + N' = @l' + CASE WHEN @idc IS NULL THEN N'' ELSE N' AND ' + QUOTENAME(@idc) + N' = @id' END + N';
                         SET @n = @@ROWCOUNT;';
                BEGIN TRY
                    SET @n = 0;
                    EXEC @exec @sql, N'@l nvarchar(128), @nn nvarchar(128), @id int, @cu int, @n int OUTPUT', @login, @newName, @uid, @cu, @n OUTPUT;
                    UPDATE @tg SET Uradjeno = 1, Izmijenjeno = @n WHERE Seq = @i;
                END TRY
                BEGIN CATCH
                    SET @fail = N'korisnik Pantheona, ' + @db + N'.' + @tbl + N'.' + @col + N': ' + ERROR_MESSAGE();
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Korisnik Pantheona u bazi ' + @db, 'GRESKA', @tbl + N'.' + @col + N': ' + ERROR_MESSAGE());
                END CATCH
                SET @i += 1;
            END
            IF @fail IS NULL
                INSERT INTO @r (Korak, Status, Poruka)
                SELECT N'Korisnik Pantheona u bazi ' + t.Db, 'OK',
                       N'Id ' + CAST(MIN(t.Uid) AS nvarchar(12)) + N': ' + @login + N' -> ' + @newName + N'; izmijenjeno ' + FORMAT(SUM(ISNULL(t.Izmijenjeno, 0)), N'N0', N'de-DE')
                       + N' redova u ' + CAST(COUNT(*) AS nvarchar(12)) + N' tabela (korisnik, lična podešavanja, prava).'
                FROM @tg t WHERE t.Uradjeno = 1 GROUP BY t.Db, t.DbRb ORDER BY t.DbRb;
        END
        -- nije uspjelo (korisnik Pantheona): sve uradjeno se vraca obrnutim redom - podaci, korisnici u bazama, naziv prijave
        IF @fail IS NOT NULL
        BEGIN
            SET @i = (SELECT MAX(Seq) FROM @tg WHERE Uradjeno = 1);
            WHILE @i IS NOT NULL
            BEGIN
                SELECT @db = Db, @obj = Obj, @tbl = Tbl, @col = Col, @idc = IdCol, @uid = Uid FROM @tg WHERE Seq = @i;
                SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                SET @sql = N'UPDATE ' + @obj + N' SET ' + QUOTENAME(@col) + N' = @l WHERE ' + QUOTENAME(@col) + N' = @nn'
                         + CASE WHEN @idc IS NULL THEN N'' ELSE N' AND ' + QUOTENAME(@idc) + N' = @id' END + N';';
                BEGIN TRY
                    EXEC @exec @sql, N'@l nvarchar(128), @nn nvarchar(128), @id int', @login, @newName, @uid;
                END TRY
                BEGIN CATCH
                    SET @rv += 1;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: ' + @db + N'.' + @tbl + N'.' + @col, 'GRESKA',
                                                                   ERROR_MESSAGE() + N' - vrati ručno "' + @newName + N'" u "' + @login + N'".');
                END CATCH
                SET @i = (SELECT MAX(Seq) FROM @tg WHERE Uradjeno = 1 AND Seq < @i);
            END
            IF EXISTS (SELECT 1 FROM @tg WHERE Uradjeno = 1) AND @rv = 0
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: korisnik Pantheona', 'OK', N'Podaci Pantheona su vraćeni na "' + @login + N'".');
            SET @i = (SELECT MAX(Rb) FROM @dbu WHERE Uradjeno = 1);
            WHILE @i IS NOT NULL
            BEGIN
                SET @db = (SELECT Db FROM @dbu WHERE Rb = @i);
                BEGIN TRY
                    SET @sql = N'ALTER USER ' + QUOTENAME(@newName) + N' WITH NAME = ' + QUOTENAME(@login) + N';';
                    SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                    EXEC @exec @sql;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: korisnik u bazi ' + @db, 'OK', @newName + N' -> ' + @login + N'.');
                END TRY
                BEGIN CATCH
                    SET @rv += 1;
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: korisnik u bazi ' + @db, 'GRESKA', ERROR_MESSAGE());
                END CATCH
                SET @i = (SELECT MAX(Rb) FROM @dbu WHERE Uradjeno = 1 AND Rb < @i);
            END
            BEGIN TRY
                SET @sql = N'ALTER LOGIN ' + QUOTENAME(@newName) + N' WITH NAME = ' + QUOTENAME(@login) + N';';
                EXEC sp_executesql @sql;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: naziv prijave', 'OK', @newName + N' -> ' + @login + N'.');
            END TRY
            BEGIN CATCH
                SET @rv += 1;
                INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Vraćanje: naziv prijave', 'GRESKA', ERROR_MESSAGE());
            END CATCH
            SET @err = LEFT(N'Novi naziv nije sačuvan (' + @fail + N'). '
                            + CASE WHEN @rv = 0 THEN N'Sve što je bilo promijenjeno je vraćeno na staro - korisnik radi kao i prije.'
                                   ELSE N'PAŽNJA: ' + CAST(@rv AS nvarchar(12)) + N' korak(a) se nije mogao vratiti - vidi korake i vrati ih ručno.' END, 2000);
        END
        -- 4. sema istog naziva kao korisnik (u bazama gdje je korisnik preimenovan) - kao u rucnoj skripti: CREATE SCHEMA [novo]
        --    AUTHORIZATION [novo], podrazumijevana sema korisnika -> [novo] (ako je bila stara), DROP SCHEMA [staro]. Samo prazna sema
        --    bez prava i koja nije podrazumijevana drugim korisnicima; ostale ostaju (vlasnik je isti korisnik - radi kao i prije).
        --    Nije presudno: greska vraca samo ovaj korak (nova sema se brise, podrazumijevana se vraca).
        IF @fail IS NULL
        BEGIN
            SET @i = (SELECT MIN(Rb) FROM @dbu WHERE Uradjeno = 1 AND SemaId IS NOT NULL);
            WHILE @i IS NOT NULL
            BEGIN
                SELECT @db = Db, @u = Korisnik, @dsch = DefSema, @schObj = SemaObj, @schNew = SemaNova, @schDef = SemaDef, @schPerm = SemaPerm FROM @dbu WHERE Rb = @i;
                SET @exec = QUOTENAME(@db) + N'.sys.sp_executesql';
                IF @schObj > 0 OR @schNew > 0 OR @schDef > 0 OR @schPerm > 0
                    INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Šema u bazi ' + @db, 'OK', N'Ostaje [' + @u + N'] ('
                        + CASE WHEN @schObj > 0 THEN N'ima objekata: ' + CAST(@schObj AS nvarchar(12)) WHEN @schNew > 0 THEN N'šema [' + @newName + N'] već postoji'
                               WHEN @schDef > 0 THEN N'podrazumijevana je i drugim korisnicima' ELSE N'ima dodijeljena prava' END
                        + N') - vlasnik je i dalje ovaj korisnik, radi kao i prije.');
                ELSE
                BEGIN
                    SET @st = 0;
                    BEGIN TRY
                        SET @sql = N'CREATE SCHEMA ' + QUOTENAME(@newName) + N' AUTHORIZATION ' + QUOTENAME(@newName) + N';';
                        EXEC @exec @sql; SET @st = 1;
                        IF @dsch = @u
                        BEGIN
                            SET @sql = N'ALTER USER ' + QUOTENAME(@newName) + N' WITH DEFAULT_SCHEMA = ' + QUOTENAME(@newName) + N';';
                            EXEC @exec @sql; SET @st = 2;
                        END
                        SET @sql = N'DROP SCHEMA ' + QUOTENAME(@u) + N';';
                        EXEC @exec @sql; SET @st = 3;
                        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Šema u bazi ' + @db, 'OK', N'[' + @u + N'] -> [' + @newName + N'] (prazna'
                                                                       + CASE WHEN @dsch = @u THEN N'; podrazumijevana šema korisnika' ELSE N'' END + N').');
                    END TRY
                    BEGIN CATCH
                        SET @msg = ERROR_MESSAGE();
                        IF @st >= 2 BEGIN BEGIN TRY SET @sql = N'ALTER USER ' + QUOTENAME(@newName) + N' WITH DEFAULT_SCHEMA = ' + QUOTENAME(@u) + N';'; EXEC @exec @sql; END TRY BEGIN CATCH END CATCH END
                        IF @st >= 1 BEGIN BEGIN TRY SET @sql = N'DROP SCHEMA ' + QUOTENAME(@newName) + N';'; EXEC @exec @sql; END TRY BEGIN CATCH END CATCH END
                        INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Šema u bazi ' + @db, 'GRESKA', N'Ostaje [' + @u + N']: ' + @msg);
                    END CATCH
                END
                SET @i = (SELECT MIN(Rb) FROM @dbu WHERE Uradjeno = 1 AND SemaId IS NOT NULL AND Rb > @i);
            END
        END
        -- 5. veza sa korisnikom Pantheona (evidencija izmjena iz Cer IT-a)
        IF @fail IS NULL AND OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL
            BEGIN TRY
                UPDATE dbo._CerIT_Prijave SET acLogin = @newName, adTimeChg = GETDATE(), acUserChg = SUSER_SNAME() WHERE acLogin = @login;
                IF @@ROWCOUNT > 0 INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza sa korisnikom Pantheona', 'OK', N'Prenesena na novi naziv.');
            END TRY
            BEGIN CATCH INSERT INTO @r (Korak, Status, Poruka) VALUES (N'Veza sa korisnikom Pantheona', 'GRESKA', ERROR_MESSAGE()); END CATCH
    END
END

SELECT CASE WHEN @err IS NOT NULL THEN 'GRESKA' WHEN EXISTS (SELECT 1 FROM @r WHERE Status <> 'OK') THEN 'DJELIMICNO' ELSE 'OK' END AS Status,
       ISNULL(@err, N'') AS Poruka, @login AS Login, @newName AS NoviNaziv,
       CASE @type WHEN 'S' THEN 'SQL' WHEN 'U' THEN 'Windows' WHEN 'G' THEN 'Windows grupa' ELSE '' END AS Tip,
       @sysadm AS Sysadmin, @sess AS Sesija, @vezaTxt AS Veza, DB_NAME() AS Baza, @@SERVERNAME AS Server,
       ISNULL((SELECT STRING_AGG(CAST(Db + N' (' + Korisnik + CASE WHEN Korisnik <> @login THEN N', ostaje' WHEN Zauzeto > 0 THEN N', novi naziv zauzet' ELSE N'' END + N')' AS nvarchar(max)), N', ')
               WITHIN GROUP (ORDER BY Rb) FROM @dbu WHERE Korisnik <> N''), N'') AS Baze,
       (SELECT COUNT(*) FROM @dbu WHERE Korisnik = @login AND Zauzeto = 0) AS BrojBaza,
       @isPant AS Pantheon, ISNULL(@pantBaze, N'') AS PantheonBaze, ISNULL(@podaci, N'') AS PantheonPodaci, @brTab AS PantheonTabela, @brRed AS PantheonRedova,
       @self AS Svoja,
       ISNULL((SELECT STRING_AGG(CAST(Db + N': [' + Korisnik + N'] ' + CASE WHEN SemaObj > 0 THEN N'ostaje (ima objekata: ' + CAST(SemaObj AS nvarchar(12)) + N')'
                                                                       WHEN SemaNova > 0 THEN N'ostaje (šema [' + @newName + N'] već postoji)'
                                                                       WHEN SemaDef > 0 OR SemaPerm > 0 THEN N'ostaje (koriste je drugi korisnici / prava)'
                                                                       ELSE N'-> [' + @newName + N']' + CASE WHEN DefSema = Korisnik THEN N' (i podrazumijevana)' ELSE N'' END END AS nvarchar(max)), N'; ')
               WITHIN GROUP (ORDER BY Rb) FROM @dbu WHERE Korisnik = @login AND Zauzeto = 0 AND SemaId IS NOT NULL AND @users = 1), N'') AS Seme;
SELECT Rb, Korak, Status, Poruka FROM @r ORDER BY Rb;
