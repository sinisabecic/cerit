SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;            -- pretraga dok se kuca: ne ceka zakljucane redove i ne blokira Pantheon
-- Cer IT 3.56.0: pretraga cijele aplikacije (Ctrl+K) - pretraga u bazi dok se kuca. Samo citanje. Uvijek tri rezultata:
--   0) artikli (@art = 1): tacan ident / sifra / barkod (@qv), ident pocinje sa (@qp), naziv sadrzi sve rijeci (@t1..@t4,
--      bez obzira na velika slova i kvacice)
--   1) dokumenti (@doc = 1) i 2) narudzbenice (@ord = 1) po broju: tacan kljuc (@dkey, indeks), kljuc pocinje sa (@dpat,
--      indeks), broj sadrzi (@dview - cita cijelu tabelu, samo kad je izabrana vrsta pretrage Dokumenti / Narudzbenice)
-- @top = najvise redova po rezultatu
-- 3.59.0: @ids (xml <r><i n="1">ident</i>...</r>) = spisak ID-eva (zalijepljen u polje pretrage): rezultat 0 su artikli sa tim
--   identom (ili sifrom), redom kao u spisku, sa kolonama Trazeno (ID iz spiska) i Pos (mjesto u spisku); bez @top (najvise 2000)
-- 3.60.0: @dids (xml <r><i n="1">ident</i>...</r>) = identi uz vrstu Dokumenti / Narudzbenice: dokumenti (narudzbenice) na
--   kojima je bar jedan od tih artikala, najnoviji prvi (bilo kad), poslije tacnog broja dokumenta
DECLARE @bc TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
IF @art = 1 AND @qv IS NOT NULL AND LEN(@qv) BETWEEN 3 AND 30
    INSERT INTO @bc (i)
    SELECT DISTINCT TOP (50) b.acIdent FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acCode = @qv AND b.acIdent IS NOT NULL;

DECLARE @il TABLE (n int PRIMARY KEY, i varchar(30) COLLATE DATABASE_DEFAULT);
DECLARE @hit TABLE (n int PRIMARY KEY, id varchar(30) COLLATE DATABASE_DEFAULT);
IF @art = 1 AND @ids IS NOT NULL
BEGIN
    INSERT INTO @il (n, i)
    SELECT TOP (2000) x.v.value('@n', 'int'), LTRIM(RTRIM(x.v.value('.', 'varchar(30)')))
    FROM @ids.nodes('/r/i') x(v)
    WHERE x.v.value('@n', 'int') IS NOT NULL;
    INSERT INTO @hit (n, id)
    SELECT l.n, si.acIdent FROM @il l JOIN dbo.tHE_SetItem si ON si.acIdent = l.i;
    INSERT INTO @hit (n, id)
    SELECT l.n, MIN(si.acIdent) FROM @il l JOIN dbo.tHE_SetItem si ON si.acCode = l.i
    WHERE NOT EXISTS (SELECT 1 FROM @hit h WHERE h.n = l.n)
    GROUP BY l.n;
    SELECT
        si.acIdent                                                 AS Ident,
        si.acName                                                  AS Naziv,
        si.acClassif                                               AS Klasifikacija,
        CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END        AS Aktivan,
        si.acCode                                                  AS Sifra,
        l.i                                                        AS Trazeno,
        l.n                                                        AS Pos
    FROM @hit h
        JOIN @il l ON l.n = h.n
        JOIN dbo.tHE_SetItem si ON si.acIdent = h.id
    ORDER BY h.n;
END
ELSE
SELECT TOP (@top)
    si.acIdent                                                     AS Ident,
    si.acName                                                      AS Naziv,
    si.acClassif                                                   AS Klasifikacija,
    CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END            AS Aktivan,
    si.acCode                                                      AS Sifra
FROM dbo.tHE_SetItem si
    CROSS APPLY (SELECT CASE WHEN si.acIdent = @qv THEN 0
                             WHEN si.acCode = @qv OR si.acIdent IN (SELECT i FROM @bc) THEN 1
                             WHEN si.acIdent LIKE @qp THEN 2
                             ELSE 3 END AS Rang,
                        CAST(si.acName AS nvarchar(200)) COLLATE Latin1_General_CI_AI AS N) x
WHERE @art = 1
  AND ((@qv IS NOT NULL AND (si.acIdent = @qv OR si.acCode = @qv))
       OR si.acIdent IN (SELECT i FROM @bc)
       OR (@qp IS NOT NULL AND si.acIdent LIKE @qp)
       OR (@t1 IS NOT NULL AND x.N LIKE @t1 COLLATE Latin1_General_CI_AI
           AND (@t2 IS NULL OR x.N LIKE @t2 COLLATE Latin1_General_CI_AI)
           AND (@t3 IS NULL OR x.N LIKE @t3 COLLATE Latin1_General_CI_AI)
           AND (@t4 IS NULL OR x.N LIKE @t4 COLLATE Latin1_General_CI_AI)))
ORDER BY x.Rang, CASE WHEN si.acActive = 'T' THEN 0 ELSE 1 END, si.acIdent
OPTION (RECOMPILE);

-- dokumenti (tHE_Move)
DECLARE @d TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, r int);
IF @doc = 1 AND @dkey IS NOT NULL
    INSERT INTO @d (k, r) SELECT m.acKey, 0 FROM dbo.tHE_Move m WHERE m.acKey = @dkey;
IF @doc = 1 AND @dpat IS NOT NULL
    INSERT INTO @d (k, r)
    SELECT TOP (@top) m.acKey, 1 FROM dbo.tHE_Move m
    WHERE m.acKey LIKE @dpat AND NOT EXISTS (SELECT 1 FROM @d x WHERE x.k = m.acKey)
    ORDER BY m.acKey DESC
    OPTION (RECOMPILE);
IF @doc = 1 AND @dids IS NOT NULL
    INSERT INTO @d (k, r)
    SELECT TOP (@top) x.acKey, 1
    FROM (SELECT mi.acKey, MAX(m.adDate) AS Datum
          FROM dbo.tHE_MoveItem mi
              JOIN dbo.tHE_Move m ON m.acKey = mi.acKey
          WHERE mi.acIdent IN (SELECT LTRIM(RTRIM(i.v.value('.', 'varchar(30)'))) FROM @dids.nodes('/r/i') i(v))
          GROUP BY mi.acKey) x
    WHERE NOT EXISTS (SELECT 1 FROM @d z WHERE z.k = x.acKey)
    ORDER BY x.Datum DESC, x.acKey DESC
    OPTION (RECOMPILE);
IF @doc = 1 AND @dview IS NOT NULL
    INSERT INTO @d (k, r)
    SELECT TOP (@top) m.acKey, 2 FROM dbo.tHE_Move m
    WHERE m.acKeyView LIKE @dview AND NOT EXISTS (SELECT 1 FROM @d x WHERE x.k = m.acKey)
    ORDER BY m.adDate DESC, m.acKey DESC
    OPTION (RECOMPILE);
SELECT TOP (@top)
    m.acKey                                                        AS Kljuc,
    ISNULL(m.acKeyView, m.acKey)                                   AS Broj,
    m.acDocType                                                    AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    m.adDate                                                       AS Datum,
    m.acReceiver                                                   AS Kupac,
    m.anForPay                                                     AS Iznos
FROM @d d
    JOIN dbo.tHE_Move m ON m.acKey = d.k
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
ORDER BY d.r, m.adDate DESC, m.acKey DESC;

-- narudzbenice (tHE_Order)
DECLARE @o TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, r int);
IF @ord = 1 AND @dkey IS NOT NULL
    INSERT INTO @o (k, r) SELECT o.acKey, 0 FROM dbo.tHE_Order o WHERE o.acKey = @dkey;
IF @ord = 1 AND @dpat IS NOT NULL
    INSERT INTO @o (k, r)
    SELECT TOP (@top) o.acKey, 1 FROM dbo.tHE_Order o
    WHERE o.acKey LIKE @dpat AND NOT EXISTS (SELECT 1 FROM @o x WHERE x.k = o.acKey)
    ORDER BY o.acKey DESC
    OPTION (RECOMPILE);
IF @ord = 1 AND @dids IS NOT NULL
    INSERT INTO @o (k, r)
    SELECT TOP (@top) x.acKey, 1
    FROM (SELECT oi.acKey, MAX(o.adDate) AS Datum
          FROM dbo.tHE_OrderItem oi
              JOIN dbo.tHE_Order o ON o.acKey = oi.acKey
          WHERE oi.acIdent IN (SELECT LTRIM(RTRIM(i.v.value('.', 'varchar(30)'))) FROM @dids.nodes('/r/i') i(v))
          GROUP BY oi.acKey) x
    WHERE NOT EXISTS (SELECT 1 FROM @o z WHERE z.k = x.acKey)
    ORDER BY x.Datum DESC, x.acKey DESC
    OPTION (RECOMPILE);
IF @ord = 1 AND @dview IS NOT NULL
    INSERT INTO @o (k, r)
    SELECT TOP (@top) o.acKey, 2 FROM dbo.tHE_Order o
    WHERE o.acKeyView LIKE @dview AND NOT EXISTS (SELECT 1 FROM @o x WHERE x.k = o.acKey)
    ORDER BY o.adDate DESC, o.acKey DESC
    OPTION (RECOMPILE);
SELECT TOP (@top)
    o.acKey                                                        AS Kljuc,
    ISNULL(o.acKeyView, o.acKey)                                   AS Broj,
    o.acDocType                                                    AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    o.adDate                                                       AS Datum,
    o.acReceiver                                                   AS Kupac,
    o.anForPay                                                     AS Iznos
FROM @o d
    JOIN dbo.tHE_Order o ON o.acKey = d.k
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = o.acDocType
ORDER BY d.r, o.adDate DESC, o.acKey DESC;
