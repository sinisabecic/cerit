SET NOCOUNT ON;
-- Cer IT 3.47.0: nova kontakt osoba subjekta (tHE_SetSubjContact) - Sifarnici - Kontakt osobe. Jedan INSERT, bez transakcije.
-- Kontakt osoba 1 subjekta je preduslov za korisnika Pantheona (korisnik je uvijek anNo = 1; prijavu joj daje Novi korisnik).
-- Id (anUserID) = sljedeci slobodan, a da nema zaostalih prava / arhive obrisanog korisnika (kao kod novog korisnika).
-- Upisuju se poznate kolone + obavezne kolone bez podrazumijevane vrijednosti (prazno / 0), da upis ne zavisi od verzije Pantheona.
-- Parametri: @subj, @no (redni broj; NULL = sljedeci), @ime, @prezime, @title, @dept, @funkcija, @active, @dry
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max);
SET @subj = LTRIM(RTRIM(ISNULL(@subj, '')));
SET @ime = LTRIM(RTRIM(ISNULL(@ime, N'')));
SET @prezime = LTRIM(RTRIM(ISNULL(@prezime, N'')));
SET @title = LTRIM(RTRIM(ISNULL(@title, N'')));
SET @dept = LTRIM(RTRIM(ISNULL(@dept, '')));
SET @funkcija = LTRIM(RTRIM(ISNULL(@funkcija, N'')));
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @subjName nvarchar(255) = (SELECT TOP 1 ISNULL(acName2, '') FROM dbo.tHE_SetSubj WHERE acSubject = @subj);
IF @no IS NULL SET @no = ISNULL((SELECT MAX(anNo) FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj), 0) + 1;

IF @subj = '' OR @subjName IS NULL SET @err = N'Subjekat "' + @subj + N'" ne postoji u šifarniku subjekata (tHE_SetSubj).';
ELSE IF @ime = N'' OR @prezime = N'' SET @err = N'Upiši ime i prezime.';
ELSE IF @no < 1 SET @err = N'Redni broj mora biti 1 ili veći.';
ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND anNo = @no)
    SET @err = N'Subjekat "' + @subj + N'" već ima kontakt osobu ' + CAST(@no AS nvarchar(10)) + N': ' +
               ISNULL((SELECT TOP 1 LTRIM(RTRIM(ISNULL(acName, N'') + N' ' + ISNULL(acSurname, N''))) FROM dbo.tHE_SetSubjContact WHERE acSubject = @subj AND anNo = @no), N'') + N'.';
ELSE IF @dept <> '' AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @dept AND acDept = 'T')
    SET @err = N'Odjeljenje "' + @dept + N'" ne postoji (subjekat sa oznakom odjeljenje).';

DECLARE @id int = (SELECT ISNULL(MAX(anUserID), 0) + 1 FROM dbo.tHE_SetSubjContact);
DECLARE @guard int = 0;
WHILE @guard < 1000 AND (EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact WHERE anUserID = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_UserAutho WHERE anUserId = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_LinkUserUserGroup WHERE anUserId = @id)
                         OR EXISTS (SELECT 1 FROM dbo.tPA_UserArh WHERE anUserId = @id))
BEGIN
    SET @id += 1; SET @guard += 1;
END

IF @err IS NULL AND @dry = 0
BEGIN
    BEGIN TRY
        DECLARE @known TABLE (c sysname PRIMARY KEY, v nvarchar(200));
        INSERT INTO @known (c, v) VALUES
            ('acSubject', '@subj'), ('anNo', '@no'), ('acActive', 'CASE WHEN @active = 1 THEN ''T'' ELSE ''F'' END'), ('acName', '@ime'),
            ('acSurname', '@prezime'), ('anUserID', '@id'), ('acDept', '@dept'), ('acTitle', 'NULLIF(@title, N'''')'),
            ('acFunction', 'NULLIF(@funkcija, N'''')'), ('adTimeIns', 'GETDATE()'), ('anUserIns', '@uid'), ('adTimeChg', 'GETDATE()'), ('anUserChg', '@uid');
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
            N'@subj varchar(30), @no int, @active bit, @ime nvarchar(256), @prezime nvarchar(256), @id int, @dept varchar(30), @title nvarchar(555), @funkcija nvarchar(256), @uid int',
            @subj, @no, @active, @ime, @prezime, @id, @dept, @title, @funkcija, @uid;
    END TRY
    BEGIN CATCH
        SET @err = N'Upis nije uspio: ' + ERROR_MESSAGE();
    END CATCH
END

SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, @id AS Id, @no AS Rb,
       ISNULL(@subjName, N'') AS SubjekatNaziv, DB_NAME() AS Baza;
