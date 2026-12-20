SET NOCOUNT ON;
DECLARE @t0 datetime2 = SYSDATETIME(), @t1 datetime2, @t2 datetime2, @t3 datetime2;
-- Brojevi iz aplikacije: @keys = tacni acKey (indeks), @views = tacni kako su upisani, @keypat / @viewpat = obrasci sa %.
-- Atribut p = redni broj u polju "Brojevi": rezultat se slaze redom kojim su brojevi upisani.
-- (XML metode nisu dozvoljene u GROUP BY: vrijednosti idu prvo u pomocnu tabelu @x, pa se tu uklanjaju duplikati)
DECLARE @x TABLE (v varchar(40) COLLATE DATABASE_DEFAULT, pos int);
DECLARE @k TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
INSERT INTO @x (v, pos) SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))), ISNULL(x.i.value('@p', 'int'), 0) FROM @keys.nodes('/r/i') x(i);
INSERT INTO @k (k, pos) SELECT v, MIN(pos) FROM @x WHERE v <> '' GROUP BY v;
DELETE FROM @x;
DECLARE @kv TABLE (k varchar(20) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
INSERT INTO @x (v, pos) SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))), ISNULL(x.i.value('@p', 'int'), 0) FROM @views.nodes('/r/i') x(i);
INSERT INTO @kv (k, pos) SELECT v, MIN(pos) FROM @x WHERE v <> '' GROUP BY v;
DELETE FROM @x;
DECLARE @kp TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
INSERT INTO @x (v, pos) SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))), ISNULL(x.i.value('@p', 'int'), 0) FROM @keypat.nodes('/r/i') x(i);
INSERT INTO @kp (p, pos) SELECT v, MIN(pos) FROM @x WHERE v <> '' GROUP BY v;
DELETE FROM @x;
DECLARE @vp TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
INSERT INTO @x (v, pos) SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))), ISNULL(x.i.value('@p', 'int'), 0) FROM @viewpat.nodes('/r/i') x(i);
INSERT INTO @vp (p, pos) SELECT v, MIN(pos) FROM @x WHERE v <> '' GROUP BY v;

-- 1) brojevi -> kljucevi (sa rednim brojem). acKeyView (cita cijelu tabelu) samo ako tacan broj nije nadjen po acKey
--    ili za obrazac koji se ne moze pretvoriti u acKey.
DECLARE @mk TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
IF @nk > 0
BEGIN
    INSERT INTO @mk (k, pos) SELECT m.acKey, MIN(k.pos) FROM dbo.tHE_Move m JOIN @k k ON k.k = m.acKey GROUP BY m.acKey;
    IF (SELECT COUNT(*) FROM @mk) < (SELECT COUNT(*) FROM @kv)
        INSERT INTO @mk (k, pos)
        SELECT m.acKey, MIN(v.pos) FROM dbo.tHE_Move m JOIN @kv v ON v.k = m.acKeyView
        WHERE NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = m.acKey)
        GROUP BY m.acKey;
    DECLARE @p varchar(40), @pp int;
    DECLARE pc CURSOR LOCAL FAST_FORWARD FOR SELECT p, pos FROM @kp ORDER BY pos;
    OPEN pc;
    FETCH NEXT FROM pc INTO @p, @pp;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        INSERT INTO @mk (k, pos)
        SELECT m.acKey, @pp FROM dbo.tHE_Move m
        WHERE m.acKey LIKE @p AND NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = m.acKey)
        OPTION (RECOMPILE);
        FETCH NEXT FROM pc INTO @p, @pp;
    END
    CLOSE pc;
    DEALLOCATE pc;
    IF EXISTS (SELECT 1 FROM @vp)
        INSERT INTO @mk (k, pos)
        SELECT m.acKey, MIN(v.pos) FROM dbo.tHE_Move m JOIN @vp v ON m.acKeyView LIKE v.p
        WHERE NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = m.acKey)
        GROUP BY m.acKey;
END
DECLARE @v TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @v (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @types.nodes('/r/i') x(i);
-- identi artikala: tacni (@id) i obrasci sa % (@ip); dokument mora imati bar jednu takvu stavku
DECLARE @id TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @id (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @idents.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @ip TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @ip (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @identpat.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';
DECLARE @ni int = (SELECT COUNT(*) FROM @id) + (SELECT COUNT(*) FROM @ip);
-- vrste nivelacije (promjena cijene): za njih se uz trazeni artikal prikazuje stara / nova cijena
DECLARE @niv TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
IF @ni > 0
    INSERT INTO @niv (v)
    SELECT dt.acDocType FROM dbo.tPA_SetDocType dt
    WHERE UPPER(dt.acName) LIKE '%PROMJEN%CIJEN%' OR UPPER(dt.acName) LIKE '%PROMEN%CEN%' OR UPPER(dt.acName) LIKE '%NIVELAC%';
-- tip dokumenta po nazivu vrste (jedno mjesto za filter i kolonu Tip). Prenos ima prednost: svaka vrsta ciji naziv
-- sadrzi PRENOS je Prenos; zatim Nivelacija (promjena cijene), pa Popis (inventura / popis).
DECLARE @dtt TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY, Tip varchar(20));
INSERT INTO @dtt (v, Tip)
SELECT dt.acDocType,
       CASE WHEN UPPER(dt.acName) LIKE '%PRENOS%' THEN 'Prenos'
            WHEN UPPER(dt.acName) LIKE '%PROMJEN%CIJEN%' OR UPPER(dt.acName) LIKE '%PROMEN%CEN%' OR UPPER(dt.acName) LIKE '%NIVELAC%' THEN 'Nivelacija'
            WHEN UPPER(dt.acName) LIKE '%INVENTAR%' OR UPPER(dt.acName) LIKE '%POPIS%' THEN 'Popis'
            ELSE '' END
FROM dbo.tPA_SetDocType dt;
-- odgovorna osoba (tHE_Move.anClerk = korisnik): korisnicko ime ili ime i prezime sadrzi tekst (kvacice i velika slova svejedno)
DECLARE @oo TABLE (u int PRIMARY KEY);
IF @odg IS NOT NULL
    INSERT INTO @oo (u)
    SELECT x.anUserId FROM dbo.tPA_User x
    WHERE x.acUserId COLLATE Latin1_General_CI_AI LIKE @odg COLLATE Latin1_General_CI_AI
    UNION
    SELECT c.anUserID FROM dbo.tHE_SetSubjContact c
    WHERE c.anUserID IS NOT NULL
      AND ((LTRIM(RTRIM(c.acName)) + N' ' + LTRIM(RTRIM(c.acSurname))) COLLATE Latin1_General_CI_AI LIKE @odg COLLATE Latin1_General_CI_AI
           OR (LTRIM(RTRIM(c.acSurname)) + N' ' + LTRIM(RTRIM(c.acName))) COLLATE Latin1_General_CI_AI LIKE @odg COLLATE Latin1_General_CI_AI);
SET @t1 = SYSDATETIME();

-- 2) filteri -> dokumenti. Odmah se uzimaju i kolone za prikaz, da se velika tabela tHE_Move ne cita dva puta.
IF OBJECT_ID('tempdb..#r') IS NOT NULL DROP TABLE #r;
SELECT
    m.acKey         AS k,
    m.acKeyView     AS Broj,
    m.acDocType     AS Vrsta,
    m.adDate        AS Datum,
    m.adDateInv     AS DatumFakture,
    m.acReceiver    AS Kupac,
    m.acIssuer      AS Objekat,
    m.anForPay      AS ZaPlacanje,
    m.acPosted      AS Posted,
    m.acFiskPrintNo AS Fisk,
    m.anClerk       AS Clerk,
    ISNULL((SELECT x.pos FROM @mk x WHERE x.k = m.acKey), 0) AS Poz
INTO #r
FROM dbo.tHE_Move m
WHERE (@nk = 0 OR m.acKey IN (SELECT k FROM @mk))
  AND (@od IS NULL OR m.adDate >= @od)
  AND (@do IS NULL OR m.adDate < DATEADD(DAY, 1, @do))
  AND (@kupac IS NULL OR m.acReceiver LIKE @kupac)
  AND (@objekat IS NULL OR m.acIssuer LIKE @objekat)
  AND (@nv = 0 OR m.acDocType IN (SELECT v FROM @v))
  AND (@tip IS NULL OR m.acDocType IN (SELECT v FROM @dtt WHERE Tip = @tip))
  AND (@odg IS NULL OR m.anClerk IN (SELECT u FROM @oo))
  AND (@grupa = 0
       OR (@grupa = 1 AND m.acDocType IN ('3000', '3001', '3002', '3003', '3004', '3005', '3006', '3007', '3008', '3009',
                                          '300A', '300C', '3011', '3071', '3081', '3090', '3091', '3092', '3093', '3094',
                                          '3095', '3096'))
       OR (@grupa = 2 AND m.acDocType IN ('32C1', '3100', '3110', '3111', '3121', '3131', '3141', '3142', '3151', '3161',
                                          '3162', '3163', '3164', '3165', '3166', '3167', '3168', '3169', '316A', '316B',
                                          '316C', '3170', '3171', '3172', '3175', '3181', '3191', '3192', '3193', '3194',
                                          '3195', '3196', '31A1', '31C2')))
  AND (@nt IS NULL OR EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi WHERE mi.acKey = m.acKey AND mi.acCostDrv LIKE @nt))
  AND (@bezNT = 0 OR EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi WHERE mi.acKey = m.acKey AND ISNULL(mi.acCostDrv, '') = ''))
  AND (@ni = 0 OR EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi
                          WHERE mi.acKey = m.acKey
                            AND (mi.acIdent IN (SELECT i FROM @id) OR EXISTS (SELECT 1 FROM @ip p WHERE mi.acIdent LIKE p.p))))
OPTION (RECOMPILE);
SET @t2 = SYSDATETIME();

-- 3) stavke i nosioci troska za pronadjene dokumente, skupno (jedan prolaz kroz stavke, ne upit po dokumentu)
IF OBJECT_ID('tempdb..#it') IS NOT NULL DROP TABLE #it;
SELECT mi.acKey AS k, COUNT(*) AS Stavki, SUM(CASE WHEN ISNULL(mi.acCostDrv, '') = '' THEN 1 ELSE 0 END) AS BezNT
INTO #it
FROM #r r
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = r.k
GROUP BY mi.acKey;
IF OBJECT_ID('tempdb..#nt') IS NOT NULL DROP TABLE #nt;
SELECT d.acKey AS k, STRING_AGG(d.acCostDrv, ', ') WITHIN GROUP (ORDER BY d.acCostDrv) AS Nosioci
INTO #nt
FROM (SELECT DISTINCT mi.acKey, mi.acCostDrv
      FROM #r r
          JOIN dbo.tHE_MoveItem mi ON mi.acKey = r.k
      WHERE ISNULL(mi.acCostDrv, '') <> '') d
GROUP BY d.acKey;
-- artikli dokumenta u jednoj celiji: "ident | naziv | kolicina JM", svaki u svom redu (samo kad je kolona Proizvodi prikazana)
IF OBJECT_ID('tempdb..#pr') IS NOT NULL DROP TABLE #pr;
CREATE TABLE #pr (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, Proizvodi nvarchar(max));
IF @proizvodi = 1
    INSERT INTO #pr (k, Proizvodi)
    SELECT mi.acKey,
           STRING_AGG(CAST(LTRIM(RTRIM(mi.acIdent)) + ' | ' + LTRIM(RTRIM(ISNULL(mi.acName, ''))) + ' | '
                           -- kolicina bez nepotrebnih nula: 1, 2.5, 0.125
                           + REPLACE(RTRIM(REPLACE(REPLACE(RTRIM(REPLACE(CAST(CAST(mi.anQty AS decimal(19, 3)) AS varchar(40)), '0', ' ')), ' ', '0'), '.', ' ')), ' ', '.')
                           + ' ' + LTRIM(RTRIM(ISNULL(mi.acUM, ''))) AS nvarchar(max)), NCHAR(10)) WITHIN GROUP (ORDER BY mi.anNo)
    FROM #r r
        JOIN dbo.tHE_MoveItem mi ON mi.acKey = r.k
    GROUP BY mi.acKey;
-- trazeni artikli na pronadjenim dokumentima: stavke (ident | naziv | kolicina | cijena / rabat, kod nivelacije stara -> nova cijena)
-- i brojevi za tabelu kad je na dokumentu tacno jedna takva stavka
IF OBJECT_ID('tempdb..#ai') IS NOT NULL DROP TABLE #ai;
CREATE TABLE #ai (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, Artikli nvarchar(max), Nadjeno int,
                  Kol float NULL, Cijena float NULL, Rabat float NULL, Vrijednost float NULL, StaraC float NULL, NovaC float NULL, ProcC float NULL);
IF @ni > 0
    INSERT INTO #ai (k, Artikli, Nadjeno, Kol, Cijena, Rabat, Vrijednost, StaraC, NovaC, ProcC)
    SELECT a.k,
           STRING_AGG(CAST(a.Txt AS nvarchar(max)), NCHAR(10)) WITHIN GROUP (ORDER BY a.anNo),
           COUNT(*),
           CASE WHEN COUNT(*) = 1 THEN MAX(a.Kol) END, CASE WHEN COUNT(*) = 1 THEN MAX(a.Cijena) END,
           CASE WHEN COUNT(*) = 1 THEN MAX(a.Rabat) END, CASE WHEN COUNT(*) = 1 THEN MAX(a.Vrijednost) END,
           CASE WHEN COUNT(*) = 1 THEN MAX(a.StaraC) END, CASE WHEN COUNT(*) = 1 THEN MAX(a.NovaC) END,
           CASE WHEN COUNT(*) = 1 THEN MAX(a.ProcC) END
    FROM (SELECT mi.acKey AS k, mi.anNo,
                 CAST(mi.anQty AS float) AS Kol, CAST(mi.anPrice AS float) AS Cijena, CAST(mi.anRebate AS float) AS Rabat,
                 CAST(mi.anPVVATBase AS float) AS Vrijednost,
                 CAST(cp.anWSPrice AS float) AS StaraC, CAST(cp.anRTPrice AS float) AS NovaC, CAST(cp.anBeatShareProcP AS float) AS ProcC,
                 LTRIM(RTRIM(mi.acIdent)) + ' | ' + LTRIM(RTRIM(ISNULL(mi.acName, ''))) + ' | '
                 + CAST(CAST(mi.anQty AS decimal(38, 3)) AS varchar(50)) + ' ' + LTRIM(RTRIM(ISNULL(mi.acUM, '')))
                 + CASE WHEN cp.acKey IS NOT NULL
                        THEN ' | cijena sa PDV ' + CAST(CAST(cp.anWSPrice AS decimal(38, 4)) AS varchar(50)) + ' -> '
                             + CAST(CAST(cp.anRTPrice AS decimal(38, 4)) AS varchar(50))
                        ELSE ' | cijena ' + CAST(CAST(mi.anPrice AS decimal(38, 4)) AS varchar(50))
                             + ' | rabat ' + CAST(CAST(mi.anRebate AS decimal(38, 2)) AS varchar(50)) + ' %' END AS Txt
          FROM #r r
              JOIN dbo.tHE_MoveItem mi ON mi.acKey = r.k
              LEFT JOIN dbo.vHE_MoveItemChgPrice cp ON r.Vrsta IN (SELECT v FROM @niv) AND cp.acKey = mi.acKey AND cp.anNo = mi.anNo
          WHERE mi.acIdent IN (SELECT i FROM @id) OR EXISTS (SELECT 1 FROM @ip p WHERE mi.acIdent LIKE p.p)) a
    GROUP BY a.k;
SET @t3 = SYSDATETIME();

-- 4) prikaz
SELECT
    CAST(0 AS bit)                                                 AS Oznaci,
    r.k                                                            AS Kljuc,
    ISNULL(r.Broj, r.k)                                            AS Broj,
    r.Vrsta                                                        AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    ISNULL(tt.Tip, '')                                             AS Tip,
    r.Datum                                                        AS Datum,
    r.DatumFakture                                                 AS DatumFakture,
    r.Kupac                                                        AS Kupac,
    r.Objekat                                                      AS Objekat,
    r.ZaPlacanje                                                   AS ZaPlacanje,
    ISNULL(it.Stavki, 0)                                           AS Stavki,
    ISNULL(it.BezNT, 0)                                            AS BezNT,
    ISNULL(nt.Nosioci, '')                                         AS Nosioci,
    CASE WHEN r.Posted = 'T' THEN 'DA' ELSE '' END                 AS Proknjizen,
    CASE WHEN ISNULL(r.Fisk, '') <> '' THEN 'DA' ELSE '' END       AS Fiskalizovan,
    u.acUserId                                                     AS OdgovornaOsoba,
    ISNULL(pr.Proizvodi, N'')                                      AS Proizvodi,
    REPLACE(ISNULL(pr.Proizvodi, N''), NCHAR(10), N'   •   ')        AS ProizvodiKratko,
    ISNULL(ai.Artikli, N'')                                        AS TrazeniArtikli,
    REPLACE(ISNULL(ai.Artikli, N''), NCHAR(10), N'   •   ')          AS TrazeniKratko,
    ISNULL(ai.Nadjeno, 0)                                          AS ArtNadjeno,
    ai.Kol                                                         AS ArtKol,
    ai.Cijena                                                      AS ArtCijena,
    ai.Rabat                                                       AS ArtRabat,
    ai.Vrijednost                                                  AS ArtVrijednost,
    ai.StaraC                                                      AS ArtStara,
    ai.NovaC                                                       AS ArtNova,
    ai.ProcC                                                       AS ArtProc
FROM #r r
    LEFT JOIN #it it ON it.k = r.k
    LEFT JOIN #nt nt ON nt.k = r.k
    LEFT JOIN #pr pr ON pr.k = r.k
    LEFT JOIN #ai ai ON ai.k = r.k
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = r.Vrsta
    LEFT JOIN @dtt tt ON tt.v = r.Vrsta
    LEFT JOIN (SELECT x.anUserId, MIN(x.acUserId) AS acUserId
               FROM dbo.tPA_User x
               WHERE x.anUserId IN (SELECT DISTINCT Clerk FROM #r)
               GROUP BY x.anUserId) u ON u.anUserId = r.Clerk
-- po brojevima: redom kojim su upisani (obrazac sa %: po broju dokumenta); inace najnoviji prvi
ORDER BY CASE WHEN @nk > 0 THEN r.Poz ELSE 0 END, CASE WHEN @nk > 0 THEN r.k END, r.Datum DESC, r.k DESC;

-- trajanje po koracima (ms), za prikaz u statusnoj liniji
SELECT DATEDIFF(MILLISECOND, @t0, @t1) AS Brojevi, DATEDIFF(MILLISECOND, @t1, @t2) AS Filteri,
       DATEDIFF(MILLISECOND, @t2, @t3) AS Stavke, DATEDIFF(MILLISECOND, @t3, SYSDATETIME()) AS Prikaz;

DROP TABLE #r;
DROP TABLE #it;
DROP TABLE #nt;
DROP TABLE #pr;
DROP TABLE #ai;
