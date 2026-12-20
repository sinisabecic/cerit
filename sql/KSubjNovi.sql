SET NOCOUNT ON;
-- Cer IT 3.48.0: novi kupac / subjekat (tHE_SetSubj) - Sifarnici - Kupci - Novi kupac. Jedan INSERT, bez transakcije.
-- Upisuju se polja iz prozora; obavezne kolone (NOT NULL) bez podrazumijevane vrijednosti i obavezne kolone sa stranim
-- kljucem (valuta, nacin placanja, vrsta subjekta...) se preuzimaju od izabranog uzora (postojeci subjekat), da vrijednosti
-- budu ispravne za Pantheon; ostale kolone ostaju prazne / podrazumijevane. Jedinstvene brojcane kolone (npr. anQId bez
-- podrazumijevane vrijednosti) i anQId bez podrazumijevane vrijednosti = najveca + 1. Oznake vrste (kupac, dobavljac, fizicko lice) su iz prozora, ostale = F.
-- Parametri: @subj, @naziv, @naziv2, @adresa, @post, @country, @pib, @mb, @phone, @buyer, @supplier, @natural, @active, @tpl, @dry
DECLARE @err nvarchar(2000) = NULL, @sql nvarchar(max);
SET @subj = LTRIM(RTRIM(ISNULL(@subj, '')));
SET @naziv = LTRIM(RTRIM(ISNULL(@naziv, '')));
SET @naziv2 = LTRIM(RTRIM(ISNULL(@naziv2, '')));
SET @adresa = LTRIM(RTRIM(ISNULL(@adresa, '')));
SET @post = LTRIM(RTRIM(ISNULL(@post, '')));
SET @country = LTRIM(RTRIM(ISNULL(@country, '')));
SET @pib = LTRIM(RTRIM(ISNULL(@pib, '')));
SET @mb = LTRIM(RTRIM(ISNULL(@mb, '')));
SET @phone = LTRIM(RTRIM(ISNULL(@phone, '')));
SET @tpl = LTRIM(RTRIM(ISNULL(@tpl, '')));
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @tplName nvarchar(255) = (SELECT TOP 1 ISNULL(acName2, '') FROM dbo.tHE_SetSubj WHERE acSubject = @tpl);

IF @subj = '' SET @err = N'Upiši šifru subjekta.';
ELSE IF LEN(@subj) > 30 SET @err = N'Šifra subjekta može imati najviše 30 znakova.';
ELSE IF EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @subj) SET @err = N'Subjekat "' + @subj + N'" već postoji.';
ELSE IF @naziv = '' SET @err = N'Upiši naziv.';
ELSE IF @tplName IS NULL SET @err = N'Uzor "' + @tpl + N'" ne postoji - izaberi postojećeg kupca kao uzor.';
ELSE IF @post <> '' AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetPostCode WHERE acPost = @post) SET @err = N'Pošta "' + @post + N'" ne postoji u šifarniku pošta.';
ELSE IF @country <> '' AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetCountry WHERE acCountry = @country) SET @err = N'Država "' + @country + N'" ne postoji u šifarniku država.';

-- kolone: poznate (iz prozora) + obavezne od uzora
DECLARE @known TABLE (c sysname PRIMARY KEY, v nvarchar(400));
INSERT INTO @known (c, v) VALUES
    ('acSubject', '@subj'), ('acName2', '@naziv'), ('acName3', 'NULLIF(@naziv2, '''')'), ('acAddress', '@adresa'),
    ('acPost', 'CASE WHEN @post = '''' THEN t.acPost ELSE @post END'), ('acCountry', 'CASE WHEN @country = '''' THEN t.acCountry ELSE @country END'),
    ('acCode', '@pib'), ('acRegNo', '@mb'), ('acPhone', 'NULLIF(@phone, '''')'),
    ('acBuyer', 'CASE WHEN @buyer = 1 THEN ''T'' ELSE ''F'' END'), ('acSupplier', 'CASE WHEN @supplier = 1 THEN ''T'' ELSE ''F'' END'),
    ('acNaturalPerson', 'CASE WHEN @natural = 1 THEN ''T'' ELSE ''F'' END'), ('acActive', 'CASE WHEN @active = 1 THEN ''T'' ELSE ''F'' END'),
    ('acBank', '''F'''), ('acMunicipality', '''F'''), ('acLocComm', '''F'''), ('acWarehouse', '''F'''), ('acWorker', '''F'''), ('acUser', '''F'''),
    ('acDept', '''F'''), ('acSchool', '''F'''), ('acInstitution', '''F'''),
    ('adTimeIns', 'GETDATE()'), ('anUserIns', '@uid'), ('adTimeChg', 'GETDATE()'), ('anUserChg', '@uid');
DECLARE @cols nvarchar(max), @vals nvarchar(max), @copied nvarchar(max);
SELECT @cols = STRING_AGG(CAST(QUOTENAME(x.name) AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY x.column_id),
       @vals = STRING_AGG(CAST(x.v AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY x.column_id),
       @copied = STRING_AGG(CASE WHEN x.kind = 'tpl' THEN CAST(x.name AS nvarchar(max)) END, N', ') WITHIN GROUP (ORDER BY x.column_id)
FROM (
    SELECT c.name, c.column_id,
           CASE WHEN k.c IS NOT NULL THEN 'known' WHEN uq.u = 1 OR (c.name = 'anQId' AND c.default_object_id = 0) THEN 'max' ELSE 'tpl' END AS kind,
           CASE WHEN k.c IS NOT NULL THEN k.v
                WHEN uq.u = 1 OR (c.name = 'anQId' AND c.default_object_id = 0) THEN N'(SELECT ISNULL(MAX(z.' + QUOTENAME(c.name) + N'), 0) + 1 FROM dbo.tHE_SetSubj z)'
                ELSE N't.' + QUOTENAME(c.name) END AS v
    FROM sys.columns c
        LEFT JOIN @known k ON k.c = c.name
        OUTER APPLY (SELECT TOP 1 1 AS u FROM sys.index_columns ic JOIN sys.indexes ix ON ix.object_id = ic.object_id AND ix.index_id = ic.index_id
                     WHERE ic.object_id = c.object_id AND ic.column_id = c.column_id AND ix.is_unique = 1
                       AND TYPE_NAME(c.system_type_id) IN ('tinyint', 'smallint', 'int', 'bigint')) uq
        OUTER APPLY (SELECT TOP 1 1 AS f FROM sys.foreign_key_columns fk WHERE fk.parent_object_id = c.object_id AND fk.parent_column_id = c.column_id) fk
    WHERE c.object_id = OBJECT_ID('dbo.tHE_SetSubj') AND c.is_identity = 0 AND c.is_computed = 0
      AND TYPE_NAME(c.system_type_id) NOT IN ('timestamp', 'rowversion')
      AND (k.c IS NOT NULL OR (c.is_nullable = 0 AND (c.default_object_id = 0 OR (fk.f = 1 AND uq.u IS NULL))))
) x;

IF @err IS NULL AND @dry = 0
BEGIN
    BEGIN TRY
        SET @sql = N'INSERT INTO dbo.tHE_SetSubj (' + @cols + N') SELECT ' + @vals + N' FROM dbo.tHE_SetSubj t WHERE t.acSubject = @tpl;';
        EXEC sp_executesql @sql,
            N'@subj varchar(30), @naziv varchar(255), @naziv2 varchar(255), @adresa varchar(256), @post varchar(13), @country varchar(60), @pib varchar(20), @mb varchar(20), @phone varchar(20), @buyer bit, @supplier bit, @natural bit, @active bit, @uid int, @tpl varchar(30)',
            @subj, @naziv, @naziv2, @adresa, @post, @country, @pib, @mb, @phone, @buyer, @supplier, @natural, @active, @uid, @tpl;
        IF NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @subj) SET @err = N'Subjekat nije upisan (uzor nije pronađen).';
    END TRY
    BEGIN CATCH
        SET @err = N'Upis nije uspio: ' + ERROR_MESSAGE();
    END CATCH
END

SELECT CASE WHEN @err IS NULL THEN 'OK' ELSE 'GRESKA' END AS Status, ISNULL(@err, N'') AS Poruka, ISNULL(@tplName, N'') AS UzorNaziv,
       ISNULL(@copied, N'') AS OdUzora,
       ISNULL((SELECT TOP 1 acPost FROM dbo.tHE_SetSubj WHERE acSubject = @tpl), '') AS UzorPosta,
       ISNULL((SELECT TOP 1 acCountry FROM dbo.tHE_SetSubj WHERE acSubject = @tpl), '') AS UzorDrzava, DB_NAME() AS Baza;
