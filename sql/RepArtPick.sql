SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;            -- pretraga: ne ceka zakljucane redove i ne blokira Pantheon
-- Cer IT 3.58.0: izbor artikala za izvjestaj Prati artikal. Samo citanje.
--   @lst (XML /r/i) = spisak identa (sacuvano pravilo ili zalijepljen spisak): vraca bas te artikle, ostali uslovi ne vaze;
--   inace pretraga kao Ctrl+K: tacan ident / sifra / barkod (@qv), ident pocinje sa (@qp), naziv sadrzi sve rijeci (@t1..@t4,
--   bez obzira na velika slova i kvacice); opciono samo klasifikacije (@cle tacne, @clp obrasci sa %) i samo aktivni (@akt).
-- Zaliha = zbir objekata @skl (prazno = svi objekti). Cijena = cijena sa PDV iz sifarnika artikla. @top = najvise redova.
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> '';
DECLARE @l TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @l (i)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @lst.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> '';
DECLARE @lm bit = CASE WHEN EXISTS (SELECT 1 FROM @l) THEN 1 ELSE 0 END;
DECLARE @ce TABLE (c varchar(60) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @ce (c)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) <> '';
DECLARE @cp TABLE (c varchar(60) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @cp (c)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @clp.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) <> '';
DECLARE @kf bit = CASE WHEN EXISTS (SELECT 1 FROM @ce) OR EXISTS (SELECT 1 FROM @cp) THEN 1 ELSE 0 END;
DECLARE @bc TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
IF @lm = 0 AND @qv IS NOT NULL AND LEN(@qv) BETWEEN 3 AND 30
    INSERT INTO @bc (i)
    SELECT DISTINCT TOP (50) b.acIdent FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acCode = @qv AND b.acIdent IS NOT NULL;
IF @lm = 1
    INSERT INTO @bc (i)                                                  -- spisak: i barkodovi i sifre
    SELECT DISTINCT b.acIdent FROM dbo.tHE_SetItemExtItemSubj b
    WHERE b.acCode IN (SELECT i FROM @l) AND b.acIdent IS NOT NULL AND NOT EXISTS (SELECT 1 FROM @bc x WHERE x.i = b.acIdent);

SELECT TOP (@top)
    CAST(0 AS bit)                                                 AS Oznaci,
    si.acIdent                                                     AS Ident,
    ISNULL(si.acName, '')                                          AS Naziv,
    LTRIM(RTRIM(ISNULL(si.acClassif, '')))                         AS Klasifikacija,
    ISNULL(si.acUM, '')                                            AS JM,
    CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END            AS Aktivan,
    CASE WHEN si.acWebShopItem = 'T' THEN 'DA' ELSE 'NE' END       AS Webshop,
    CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int)               AS SlikaB,
    CAST(ISNULL(z.Zaliha, 0) AS decimal(19, 4))                    AS Zaliha,
    CAST(NULLIF(si.anSalePrice, 0) AS decimal(19, 2))              AS Cijena
FROM dbo.tHE_SetItem si
    CROSS APPLY (SELECT CASE WHEN @lm = 1 THEN 0
                             WHEN si.acIdent = @qv THEN 0
                             WHEN si.acCode = @qv OR si.acIdent IN (SELECT i FROM @bc) THEN 1
                             WHEN si.acIdent LIKE @qp THEN 2
                             ELSE 3 END AS Rang,
                        CAST(si.acName AS nvarchar(200)) COLLATE Latin1_General_CI_AI AS N) x
    OUTER APPLY (SELECT SUM(s.anStock) AS Zaliha FROM dbo.tHE_Stock s
                 WHERE s.acIdent = si.acIdent AND (NOT EXISTS (SELECT 1 FROM @w) OR s.acWarehouse IN (SELECT w FROM @w))) z
WHERE (@lm = 1 AND (si.acIdent IN (SELECT i FROM @l) OR si.acCode IN (SELECT i FROM @l) OR si.acIdent IN (SELECT i FROM @bc)))
   OR (@lm = 0
       AND ((@qv IS NOT NULL AND (si.acIdent = @qv OR si.acCode = @qv))
            OR si.acIdent IN (SELECT i FROM @bc)
            OR (@qp IS NOT NULL AND si.acIdent LIKE @qp)
            OR (@t1 IS NOT NULL AND x.N LIKE @t1 COLLATE Latin1_General_CI_AI
                AND (@t2 IS NULL OR x.N LIKE @t2 COLLATE Latin1_General_CI_AI)
                AND (@t3 IS NULL OR x.N LIKE @t3 COLLATE Latin1_General_CI_AI)
                AND (@t4 IS NULL OR x.N LIKE @t4 COLLATE Latin1_General_CI_AI))
            OR (@qv IS NULL AND @qp IS NULL AND @t1 IS NULL AND @kf = 1))
       AND (@kf = 0 OR si.acClassif IN (SELECT c FROM @ce) OR EXISTS (SELECT 1 FROM @cp p WHERE si.acClassif LIKE p.c))
       AND (@akt = 0 OR si.acActive = 'T'))
ORDER BY x.Rang, CASE WHEN si.acActive = 'T' THEN 0 ELSE 1 END, si.acIdent
OPTION (RECOMPILE);

-- identi iz spiska kojih nema u sifarniku (ni kao sifra ni kao barkod)
SELECT l.i AS Ident
FROM @l l
WHERE NOT EXISTS (SELECT 1 FROM dbo.tHE_SetItem si WHERE si.acIdent = l.i OR si.acCode = l.i)
  AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acCode = l.i)
ORDER BY l.i;
