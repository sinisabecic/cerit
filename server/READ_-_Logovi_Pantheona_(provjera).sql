-- * [READ] - Logovi Pantheona: provjera strukture   (priprema za Cer IT - sekcija Logovi)
-- ? Skripta SAMO CITA (SELECT) - nista ne mijenja, bez transakcija. Velike tabele se ne prolaze cijele (zadnji dani / TOP).
-- ? Traje do oko 1 minut. Citanje je bez zakljucavanja (NOLOCK), pa ne smeta korisnicima u Pantheonu.
-- ! Pokreni u Pantheon bazi (CEROVO). Zatim u SSMS-u kartica Messages: Ctrl+A, Ctrl+C i posalji tekst.
-- ! Tekst sadrzi primjere iz logova (korisnici, racunari, nazivi formi i dokumenata). Lozinke se ne citaju.

SET NOCOUNT ON;

IF OBJECT_ID('tempdb..#o') IS NOT NULL DROP TABLE #o;
CREATE TABLE #o (n int IDENTITY(1, 1) PRIMARY KEY, t nvarchar(max));
DECLARE @sql nvarchar(max), @tab sysname, @base sysname, @cols nvarchar(max), @ord nvarchar(max), @pick nvarchar(max), @def nvarchar(max), @i int;

-- ======================================================================================================== A. baza
INSERT INTO #o (t) VALUES (N'=== A. Baza ===');
INSERT INTO #o (t)
SELECT N'Baza: ' + DB_NAME() + N'  |  SQL Server ' + CAST(SERVERPROPERTY('ProductVersion') AS nvarchar(30)) + N' ' + CAST(SERVERPROPERTY('Edition') AS nvarchar(80)) +
       N'  |  compatibility level ' + CAST(compatibility_level AS nvarchar(10)) + N'  |  ' + CONVERT(nvarchar(19), GETDATE(), 120)
FROM sys.databases WHERE name = DB_NAME();
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t) SELECT TOP 1 N''Pantheon: '' + ISNULL(RTRIM(acVersion), N''?'') + N''  build '' + ISNULL(CAST(anBuildNo AS nvarchar(20)), N''?'') FROM dbo.tPA_SysParamSys;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! tPA_SysParamSys: ' + ERROR_MESSAGE()); END CATCH
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t) SELECT TOP 1 N''Dnevnik dogadjaja (acSysLogEventsEnabled): '' + ISNULL(acSysLogEventsEnabled, N''(prazno)'') + N''  |  GDPR log: '' + ISNULL(acLogGDPR, N''?'') FROM dbo.tPA_SysParam;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! tPA_SysParam: ' + ERROR_MESSAGE()); END CATCH

-- ======================================================================================================== B. tabele logova
INSERT INTO #o (t) VALUES (N''), (N'=== B. Tabele logova (redova, indeksi) ===');
INSERT INTO #o (t)
SELECT o.name + N'  -  ' + FORMAT(ISNULL(p.r, 0), 'N0') + N' redova' +
       ISNULL(N'  |  indeksi: ' + STUFF((
           SELECT N'; ' + ISNULL(i.name, N'(heap)') + N' ' + i.type_desc COLLATE DATABASE_DEFAULT + N' (' + ISNULL(STUFF((
               SELECT N',' + c.name + CASE WHEN ic.is_descending_key = 1 THEN N' DESC' ELSE N'' END
               FROM sys.index_columns ic JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
               WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 0
               ORDER BY ic.key_ordinal FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, N''), N'') + N')'
           FROM sys.indexes i WHERE i.object_id = o.object_id ORDER BY i.index_id FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, N''), N'')
FROM sys.objects o
    OUTER APPLY (SELECT SUM(ps.row_count) AS r FROM sys.dm_db_partition_stats ps WHERE ps.object_id = o.object_id AND ps.index_id IN (0, 1)) p
WHERE o.type = 'U' AND (o.name LIKE N'%log%' OR o.name LIKE N'%hist%' OR o.name LIKE N'tPA_PrimaryKey%Deletes' OR o.name LIKE N'tPA_PrimaryKey%Changes')
  AND o.name NOT LIKE N'%[_]Undo' AND o.name NOT LIKE N'%Logins%'
ORDER BY ISNULL(p.r, 0) DESC;

-- ======================================================================================================== C. Undo (istorija izmjena)
INSERT INTO #o (t) VALUES (N''), (N'=== C. _Undo tabele: redova, kolone kojih nema u osnovnoj tabeli, klasterovani indeks ===');
DECLARE cu CURSOR LOCAL FAST_FORWARD FOR
    SELECT o.name FROM sys.objects o WHERE o.type = 'U' AND o.name LIKE N'%[_]Undo' ORDER BY o.name;
OPEN cu; FETCH NEXT FROM cu INTO @tab;
WHILE @@FETCH_STATUS = 0
BEGIN
    SET @base = LEFT(@tab, LEN(@tab) - 5);
    INSERT INTO #o (t)
    SELECT @tab + N'  -  ' + FORMAT(ISNULL((SELECT SUM(ps.row_count) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND ps.index_id IN (0, 1)), 0), 'N0') + N' redova' +
           N'  |  osnovna: ' + CASE WHEN OBJECT_ID(N'dbo.' + QUOTENAME(@base), 'U') IS NULL THEN N'(nema)' ELSE @base END +
           N'  |  dodatne kolone: ' + ISNULL(STUFF((
               SELECT N', ' + c.name + N' ' + t.name + CASE WHEN t.name IN ('varchar', 'nvarchar', 'char', 'nchar', 'varbinary') THEN N'(' + CASE WHEN c.max_length = -1 THEN N'max' ELSE CAST(c.max_length AS nvarchar(10)) END + N')' ELSE N'' END
               FROM sys.columns c JOIN sys.types t ON t.user_type_id = c.user_type_id
               WHERE c.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab))
                 AND NOT EXISTS (SELECT 1 FROM sys.columns b WHERE b.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@base)) AND b.name = c.name)
               ORDER BY c.column_id FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, N''), N'(nema)') +
           N'  |  klasterovani: ' + ISNULL((
               SELECT i.name + N' (' + STUFF((
                   SELECT N',' + c.name + CASE WHEN ic.is_descending_key = 1 THEN N' DESC' ELSE N'' END
                   FROM sys.index_columns ic JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
                   WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 0
                   ORDER BY ic.key_ordinal FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, N'') + N')'
               FROM sys.indexes i WHERE i.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND i.index_id = 1), N'(heap)') +
           N'  |  ostali indeksi: ' + ISNULL(STUFF((
               SELECT N'; ' + i.name FROM sys.indexes i WHERE i.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND i.index_id > 1
               ORDER BY i.index_id FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, N''), N'(nema)');
    FETCH NEXT FROM cu INTO @tab;
END
CLOSE cu; DEALLOCATE cu;

-- koje tabele / kolone Pantheon prati (Nastavitve dnevnika sprememb): tPA_SysTableStr.acIsUndo
INSERT INTO #o (t) VALUES (N''), (N'--- C2. Pracene tabele (tPA_SysTableStr.acIsUndo = T): tabela - broj pracenih kolona ---');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT t.acTableName + N'' - '' + CAST(COUNT(*) AS nvarchar(10))
        FROM dbo.tPA_SysTableStr s WITH (NOLOCK) JOIN dbo.tPA_SysTables t WITH (NOLOCK) ON t.anId = s.anTable_Id
        WHERE s.acIsUndo = ''T''
        GROUP BY t.acTableName ORDER BY t.acTableName;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

-- okidaci koji pisu u _Undo (pocetak definicije: kako se pune vrijeme, korisnik i vrsta izmjene)
INSERT INTO #o (t) VALUES (N''), (N'--- C3. Okidaci (trigger) na tHE_Move, tHE_SetSubj, tHE_MoveItem koji pisu u _Undo (prvih 3500 znakova) ---');
INSERT INTO #o (t)
SELECT TOP 4 N'### ' + OBJECT_NAME(tr.parent_id) + N'.' + tr.name + N' (' + CASE WHEN tr.is_disabled = 1 THEN N'iskljucen' ELSE N'ukljucen' END + N')' + NCHAR(13) + NCHAR(10) +
       LEFT(ISNULL(OBJECT_DEFINITION(tr.object_id), N'(definicija nije dostupna - sifrovano ili nema prava)'), 3500)
FROM sys.triggers tr
WHERE tr.parent_id IN (OBJECT_ID(N'dbo.tHE_Move'), OBJECT_ID(N'dbo.tHE_SetSubj'), OBJECT_ID(N'dbo.tHE_MoveItem'))
  AND ISNULL(OBJECT_DEFINITION(tr.object_id), N'') LIKE N'%[_]Undo%'
ORDER BY CASE OBJECT_NAME(tr.parent_id) WHEN N'tHE_Move' THEN 1 WHEN N'tHE_SetSubj' THEN 2 ELSE 3 END, tr.name;

-- primjeri: zadnja 3 reda (po klasterovanom kljucu), samo kljucne i dodatne kolone
INSERT INTO #o (t) VALUES (N''), (N'--- C4. Primjeri iz _Undo (zadnja 3 reda; kljucne + dodatne kolone) ---');
DECLARE cs CURSOR LOCAL FAST_FORWARD FOR
    SELECT v.n FROM (VALUES (N'tHE_Move_UNDO', 1), (N'tHE_MoveItem_Undo', 2), (N'tHE_SetSubj_Undo', 3), (N'tHE_SetSubjContact_Undo', 4), (N'tPA_UserAutho_Undo', 5)) v(n, s)
    WHERE OBJECT_ID(N'dbo.' + QUOTENAME(v.n), 'U') IS NOT NULL ORDER BY v.s;
OPEN cs; FETCH NEXT FROM cs INTO @tab;
WHILE @@FETCH_STATUS = 0
BEGIN
    SET @base = LEFT(@tab, LEN(@tab) - 5);
    -- kolone: dodatne (nema ih u osnovnoj) + kljucne iz osnovne (acKey, anNo, acSubject, acIdent, anUserId, acFunction, anQId)
    SELECT @pick = (
        SELECT N' + N''; ' + c.name + N'='' + ISNULL(LEFT(CONVERT(nvarchar(max), ' + QUOTENAME(c.name) +
               CASE WHEN t.name IN ('datetime', 'smalldatetime', 'datetime2') THEN N', 121' ELSE N'' END + N'), 120), N''NULL'')'
        FROM sys.columns c JOIN sys.types t ON t.user_type_id = c.user_type_id
        WHERE c.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND t.name NOT IN ('varbinary', 'image', 'xml', 'timestamp', 'sql_variant')
          AND (c.name IN (N'acKey', N'anNo', N'acSubject', N'acIdent', N'anUserId', N'anUserID', N'acFunction', N'anQId', N'acDocType', N'adTimeChg', N'anUserChg', N'adTimeIns', N'anUserIns')
               OR NOT EXISTS (SELECT 1 FROM sys.columns b WHERE b.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@base)) AND b.name = c.name))
        ORDER BY c.column_id FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)');
    SELECT @ord = STUFF((
        SELECT N', ' + QUOTENAME(c.name) + N' DESC'
        FROM sys.index_columns ic JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
        WHERE ic.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND ic.index_id = 1 AND ic.is_included_column = 0
        ORDER BY ic.key_ordinal FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, N'');
    IF @ord IS NULL AND ISNULL((SELECT SUM(ps.row_count) FROM sys.dm_db_partition_stats ps WHERE ps.object_id = OBJECT_ID(N'dbo.' + QUOTENAME(@tab)) AND ps.index_id IN (0, 1)), 0) > 2000000
        INSERT INTO #o (t) VALUES (@tab + N': heap sa vise od 2 miliona redova - primjer se preskace (bez sortiranja cijele tabele)');
    ELSE IF @pick IS NULL
        INSERT INTO #o (t) VALUES (@tab + N': nema kolona za prikaz');
    ELSE
    BEGIN
        SET @sql = N'INSERT INTO #o (t) SELECT TOP 3 N''' + @tab + N':''' + @pick + N' FROM dbo.' + QUOTENAME(@tab) + N' WITH (NOLOCK)' +
                   ISNULL(N' ORDER BY ' + @ord, N'') + N';';
        BEGIN TRY EXEC sp_executesql @sql; END TRY
        BEGIN CATCH INSERT INTO #o (t) VALUES (@tab + N': ! ' + ERROR_MESSAGE()); END CATCH
    END
    FETCH NEXT FROM cs INTO @tab;
END
CLOSE cs; DEALLOCATE cs;

-- ======================================================================================================== D. tPA_SysLog
INSERT INTO #o (t) VALUES (N''), (N'=== D. tPA_SysLog (sistemski log) - zadnjih 30 dana: acAppl | acType | broj | zadnji put | primjer acSetOf / acValue ===');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT ISNULL(acAppl, N''-'') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' + CAST(COUNT(*) AS nvarchar(12)) + N'' | '' + CONVERT(nvarchar(16), MAX(adTime), 120) +
               N'' | '' + ISNULL(MAX(acSetOf), N'''') + N'' | '' + ISNULL(MAX(LEFT(REPLACE(REPLACE(CONVERT(nvarchar(max), acValue), NCHAR(13), N'' ''), NCHAR(10), N'' ''), 160)), N'''')
        FROM dbo.tPA_SysLog WITH (NOLOCK)
        WHERE adTime >= DATEADD(DAY, -30, GETDATE())
        GROUP BY acAppl, acType ORDER BY COUNT(*) DESC;
        INSERT INTO #o (t) VALUES (N''-- zadnjih 12 redova: adTime | anUserId | acAppl | acType | anHelpContext | acSetOf | acHostName | acValue'');
        INSERT INTO #o (t)
        SELECT TOP 12 CONVERT(nvarchar(19), adTime, 120) + N'' | '' + CAST(anUserId AS nvarchar(10)) + N'' | '' + ISNULL(acAppl, N''-'') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' +
               ISNULL(CAST(anHelpContext AS nvarchar(10)), N''-'') + N'' | '' + ISNULL(acSetOf, N'''') + N'' | '' + ISNULL(acHostName, N'''') + N'' | '' +
               ISNULL(LEFT(REPLACE(REPLACE(CONVERT(nvarchar(max), acValue), NCHAR(13), N'' ''), NCHAR(10), N'' ''), 200), N'''')
        FROM dbo.tPA_SysLog WITH (NOLOCK) WHERE adTime >= DATEADD(DAY, -3, GETDATE()) ORDER BY adTime DESC;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

-- ======================================================================================================== E. tPA_sysLogEvents
INSERT INTO #o (t) VALUES (N''), (N'=== E. tPA_sysLogEvents (dnevnik dogadjaja) - zadnja 2 dana ===');
INSERT INTO #o (t) VALUES (N'-- acAppl | acType | acEventDescr | broj | primjer: acCaption | acClassName | acDocType | acNavigatorValue | acDatasetName | acAutorization | anRecords | acValue | acParams');
BEGIN TRY
    EXEC sp_executesql N'
        SELECT acAppl, acType, acEventDescr, acCaption, acClassName, acDocType, acNavigatorValue, acDatasetName, acAutorization, anRecords,
               LEFT(REPLACE(REPLACE(CONVERT(nvarchar(max), acValue), NCHAR(13), N'' ''), NCHAR(10), N'' ''), 140) AS v,
               LEFT(REPLACE(REPLACE(CONVERT(nvarchar(max), acParams), NCHAR(13), N'' ''), NCHAR(10), N'' ''), 140) AS p,
               adTime, anUserId, acHostName, acTreeListSelValue, acGroup, acOwnerName
        INTO #ev
        FROM dbo.tPA_sysLogEvents WITH (NOLOCK)
        WHERE adTime >= DATEADD(DAY, -2, GETDATE());
        INSERT INTO #o (t)
        SELECT ISNULL(acAppl, N''-'') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' + ISNULL(acEventDescr, N''-'') + N'' | '' + CAST(COUNT(*) AS nvarchar(12)) + N'' | '' +
               ISNULL(MAX(acCaption), N'''') + N'' | '' + ISNULL(MAX(acClassName), N'''') + N'' | '' + ISNULL(MAX(acDocType), N'''') + N'' | '' + ISNULL(MAX(acNavigatorValue), N'''') + N'' | '' +
               ISNULL(MAX(acDatasetName), N'''') + N'' | '' + ISNULL(MAX(acAutorization), N'''') + N'' | '' + ISNULL(CAST(MAX(anRecords) AS nvarchar(12)), N'''') + N'' | '' +
               ISNULL(MAX(v), N'''') + N'' | '' + ISNULL(MAX(p), N'''')
        FROM #ev GROUP BY acAppl, acType, acEventDescr ORDER BY COUNT(*) DESC;
        INSERT INTO #o (t) VALUES (N''-- zadnjih 25 dogadjaja: adTime | anUserId | acHostName | acType | acEventDescr | acCaption | acClassName | acDocType | acNavigatorValue | acTreeListSelValue | acDatasetName | acOwnerName | acGroup | anRecords | acValue | acParams'');
        INSERT INTO #o (t)
        SELECT TOP 25 CONVERT(nvarchar(19), adTime, 120) + N'' | '' + ISNULL(CAST(anUserId AS nvarchar(10)), N''-'') + N'' | '' + ISNULL(acHostName, N'''') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' +
               ISNULL(acEventDescr, N'''') + N'' | '' + ISNULL(acCaption, N'''') + N'' | '' + ISNULL(acClassName, N'''') + N'' | '' + ISNULL(acDocType, N'''') + N'' | '' +
               ISNULL(acNavigatorValue, N'''') + N'' | '' + ISNULL(acTreeListSelValue, N'''') + N'' | '' + ISNULL(acDatasetName, N'''') + N'' | '' + ISNULL(acOwnerName, N'''') + N'' | '' +
               ISNULL(LEFT(CONVERT(nvarchar(max), acGroup), 80), N'''') + N'' | '' + ISNULL(CAST(anRecords AS nvarchar(12)), N'''') + N'' | '' + ISNULL(v, N'''') + N'' | '' + ISNULL(p, N'''')
        FROM #ev ORDER BY adTime DESC;
        DROP TABLE #ev;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

-- ======================================================================================================== F. tPA_ReportLog (stampa)
INSERT INTO #o (t) VALUES (N''), (N'=== F. tPA_ReportLog (stampa / ispis) - zadnjih 7 dana: acType | acReport | naziv ispisa | broj | primjer acParameters | acObjectName | acQIds ===');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT TOP 40 ISNULL(l.acType, N''-'') + N'' | '' + l.acReport + N'' | '' + ISNULL(MAX(r.acName), N''?'') + N'' | '' + CAST(COUNT(*) AS nvarchar(12)) + N'' | '' +
               ISNULL(MAX(l.acParameters), N'''') + N'' | '' + ISNULL(MAX(l.acObjectName), N'''') + N'' | '' + ISNULL(MAX(LEFT(CONVERT(nvarchar(max), l.acQIds), 80)), N'''')
        FROM dbo.tPA_ReportLog l WITH (NOLOCK)
            LEFT JOIN dbo.tPA_Reports r WITH (NOLOCK) ON r.acReport = l.acReport
        WHERE l.adTime >= DATEADD(DAY, -7, GETDATE())
        GROUP BY l.acType, l.acReport ORDER BY COUNT(*) DESC;
        INSERT INTO #o (t) VALUES (N''-- zadnjih 8: adTime | anUserId | acHostName | acType | acReport | acParameters | acObjectName | acQIds'');
        INSERT INTO #o (t)
        SELECT TOP 8 CONVERT(nvarchar(19), adTime, 120) + N'' | '' + CAST(anUserId AS nvarchar(10)) + N'' | '' + ISNULL(acHostName, N'''') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' +
               acReport + N'' | '' + ISNULL(acParameters, N'''') + N'' | '' + ISNULL(acObjectName, N'''') + N'' | '' + ISNULL(LEFT(CONVERT(nvarchar(max), acQIds), 80), N'''')
        FROM dbo.tPA_ReportLog WITH (NOLOCK) WHERE adTime >= DATEADD(DAY, -2, GETDATE()) ORDER BY adTime DESC;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

-- ======================================================================================================== G. tPA_ReportMailLog
INSERT INTO #o (t) VALUES (N''), (N'=== G. tPA_ReportMailLog (ispisi poslati mejlom) - zadnjih 5: adTime | acReport | acType | acTo | acSubject | acAttachments ===');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT TOP 5 CONVERT(nvarchar(19), adTime, 120) + N'' | '' + ISNULL(acReport, N'''') + N'' | '' + ISNULL(acType, N'''') + N'' | '' + ISNULL(LEFT(acTo, 60), N'''') + N'' | '' +
               ISNULL(LEFT(acSubject, 100), N'''') + N'' | '' + ISNULL(LEFT(acAttachments, 100), N'''')
        FROM dbo.tPA_ReportMailLog WITH (NOLOCK) WHERE adTime >= DATEADD(DAY, -7, GETDATE()) ORDER BY adTime DESC;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

-- ======================================================================================================== H. tPA_log, _tPA_Log_MN
INSERT INTO #o (t) VALUES (N''), (N'=== H. tPA_log / _tPA_Log_MN: tabela | acType | acName | broj | zadnji put | primjer acValue ===');
DECLARE @lt TABLE (n sysname);
INSERT INTO @lt (n) VALUES (N'tPA_log'), (N'_tPA_Log_MN');
DECLARE cl CURSOR LOCAL FAST_FORWARD FOR SELECT n FROM @lt WHERE OBJECT_ID(N'dbo.' + QUOTENAME(n), 'U') IS NOT NULL;
OPEN cl; FETCH NEXT FROM cl INTO @tab;
WHILE @@FETCH_STATUS = 0
BEGIN
    SET @sql = N'INSERT INTO #o (t)
        SELECT TOP 30 N''' + @tab + N' | '' + ISNULL(acType, N''-'') + N'' | '' + ISNULL(acName, N''-'') + N'' | '' + CAST(COUNT(*) AS nvarchar(12)) + N'' | '' +
               CONVERT(nvarchar(16), MAX(adTimeIns), 120) + N'' | '' + ISNULL(MAX(LEFT(REPLACE(REPLACE(acValue, CHAR(13), '' ''), CHAR(10), '' ''), 200)), N'''')
        FROM dbo.' + QUOTENAME(@tab) + N' WITH (NOLOCK) GROUP BY acType, acName ORDER BY MAX(adTimeIns) DESC;
        INSERT INTO #o (t)
        SELECT TOP 6 N''  zadnji: '' + CONVERT(nvarchar(19), adTimeIns, 120) + N'' | '' + ISNULL(CAST(anUserIns AS nvarchar(10)), N''-'') + N'' | '' + ISNULL(acType, N''-'') + N'' | '' +
               ISNULL(acName, N''-'') + N'' | '' + ISNULL(CAST(anId AS nvarchar(20)), N''-'') + N'' | '' + ISNULL(acUserIP, N'''') + N'' | '' + ISNULL(LEFT(REPLACE(REPLACE(acValue, CHAR(13), '' ''), CHAR(10), '' ''), 300), N'''')
        FROM dbo.' + QUOTENAME(@tab) + N' WITH (NOLOCK) ORDER BY adTimeIns DESC;';
    BEGIN TRY EXEC sp_executesql @sql; END TRY
    BEGIN CATCH INSERT INTO #o (t) VALUES (@tab + N': ! ' + ERROR_MESSAGE()); END CATCH
    FETCH NEXT FROM cl INTO @tab;
END
CLOSE cl; DEALLOCATE cl;

-- ======================================================================================================== I. ostalo
INSERT INTO #o (t) VALUES (N''), (N'=== I. tPA_SysExclusiveLog (iskljucive operacije) - zadnjih 30 dana: acOperation | acObject | broj | zadnji put ===');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT TOP 20 ISNULL(acOperation, N''-'') + N'' | '' + ISNULL(acObject, N''-'') + N'' | '' + CAST(COUNT(*) AS nvarchar(12)) + N'' | '' + CONVERT(nvarchar(16), MAX(adTimeBegin), 120)
        FROM dbo.tPA_SysExclusiveLog WITH (NOLOCK) WHERE adTimeBegin >= DATEADD(DAY, -30, GETDATE())
        GROUP BY acOperation, acObject ORDER BY COUNT(*) DESC;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

INSERT INTO #o (t) VALUES (N''), (N'=== J. Primjer korisnika (ime i prezime) ===');
BEGIN TRY
    EXEC sp_executesql N'INSERT INTO #o (t)
        SELECT TOP 3 CAST(anUserID AS nvarchar(10)) + N'' | '' + ISNULL(acUserId, N'''') + N'' | '' + ISNULL(acName, N'''') + N'' | '' + ISNULL(acSurname, N'''')
        FROM dbo.tHE_SetSubjContact WITH (NOLOCK) WHERE acUserId IS NOT NULL ORDER BY adTimeChg DESC;';
END TRY BEGIN CATCH INSERT INTO #o (t) VALUES (N'  ! ' + ERROR_MESSAGE()); END CATCH

INSERT INTO #o (t) VALUES (N''), (N'=== KRAJ ===');

-- ispis (kartica Messages)
DECLARE @line nvarchar(max);
DECLARE cp CURSOR LOCAL FAST_FORWARD FOR SELECT t FROM #o ORDER BY n;
OPEN cp; FETCH NEXT FROM cp INTO @line;
WHILE @@FETCH_STATUS = 0
BEGIN
    SET @i = 1;
    WHILE @i <= LEN(ISNULL(@line, N'')) OR (@i = 1 AND ISNULL(@line, N'') = N'')
    BEGIN
        PRINT SUBSTRING(ISNULL(@line, N''), @i, 3900);
        SET @i += 3900;
    END
    FETCH NEXT FROM cp INTO @line;
END
CLOSE cp; DEALLOCATE cp;
DROP TABLE #o;
