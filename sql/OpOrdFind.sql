SET NOCOUNT ON;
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
    INSERT INTO @mk (k, pos) SELECT o.acKey, MIN(k.pos) FROM dbo.tHE_Order o JOIN @k k ON k.k = o.acKey GROUP BY o.acKey;
    IF (SELECT COUNT(*) FROM @mk) < (SELECT COUNT(*) FROM @kv)
        INSERT INTO @mk (k, pos)
        SELECT o.acKey, MIN(v.pos) FROM dbo.tHE_Order o JOIN @kv v ON v.k = o.acKeyView
        WHERE NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = o.acKey)
        GROUP BY o.acKey;
    DECLARE @p varchar(40), @pp int;
    DECLARE pc CURSOR LOCAL FAST_FORWARD FOR SELECT p, pos FROM @kp ORDER BY pos;
    OPEN pc;
    FETCH NEXT FROM pc INTO @p, @pp;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        INSERT INTO @mk (k, pos)
        SELECT o.acKey, @pp FROM dbo.tHE_Order o
        WHERE o.acKey LIKE @p AND NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = o.acKey)
        OPTION (RECOMPILE);
        FETCH NEXT FROM pc INTO @p, @pp;
    END
    CLOSE pc;
    DEALLOCATE pc;
    IF EXISTS (SELECT 1 FROM @vp)
        INSERT INTO @mk (k, pos)
        SELECT o.acKey, MIN(v.pos) FROM dbo.tHE_Order o JOIN @vp v ON o.acKeyView LIKE v.p
        WHERE NOT EXISTS (SELECT 1 FROM @mk x WHERE x.k = o.acKey)
        GROUP BY o.acKey;
END
DECLARE @v TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @v (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @types.nodes('/r/i') x(i);
DECLARE @vt TABLE (p varchar(20) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @vt (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(20)'))) FROM @typepat.nodes('/r/i') x(i);


-- 3.56.0: identi artikala (@idents tacni, @identpat obrasci sa %) - narudzbenica ima bar jednu takvu stavku (tHE_OrderItem).
-- Tacni identi se traze spajanjem (indeks na acIdent, ako postoji), obrasci posebno.
DECLARE @id TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @id (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @idents.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @ip TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @ip (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @identpat.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';
DECLARE @ni int = (SELECT COUNT(*) FROM @id) + (SELECT COUNT(*) FROM @ip);
DECLARE @ik TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY);
IF EXISTS (SELECT 1 FROM @id)
    INSERT INTO @ik (k)
    SELECT DISTINCT oi.acKey FROM dbo.tHE_OrderItem oi JOIN @id i ON i.i = oi.acIdent;
IF EXISTS (SELECT 1 FROM @ip)
    INSERT INTO @ik (k)
    SELECT DISTINCT oi.acKey FROM dbo.tHE_OrderItem oi JOIN @ip p ON oi.acIdent LIKE p.p
    WHERE NOT EXISTS (SELECT 1 FROM @ik x WHERE x.k = oi.acKey);

DECLARE @r TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, pos int);
INSERT INTO @r (k, pos)
SELECT o.acKey, ISNULL((SELECT x.pos FROM @mk x WHERE x.k = o.acKey), 0)
FROM dbo.tHE_Order o
WHERE (@nk = 0 OR o.acKey IN (SELECT k FROM @mk))
  AND (@od IS NULL OR o.adDate >= @od)
  AND (@do IS NULL OR o.adDate < DATEADD(DAY, 1, @do))
  AND (@kupac IS NULL OR o.acReceiver LIKE @kupac)
  AND (@skl IS NULL OR o.acWarehouse LIKE @skl)
  AND (@nv = 0 OR o.acDocType IN (SELECT v FROM @v) OR EXISTS (SELECT 1 FROM @vt t WHERE o.acDocType LIKE t.p))
  AND (@ni = 0 OR o.acKey IN (SELECT k FROM @ik))
OPTION (RECOMPILE);

-- trazeni artikli na pronadjenim narudzbenicama: "ident | naziv | kolicina JM | cijena | rabat" (kolicina kad je jedna stavka)
DECLARE @ai TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, Artikli nvarchar(max), Nadjeno int, Kol float NULL);
IF @ni > 0
    INSERT INTO @ai (k, Artikli, Nadjeno, Kol)
    SELECT a.k, STRING_AGG(CAST(a.Txt AS nvarchar(max)), NCHAR(10)) WITHIN GROUP (ORDER BY a.anNo), COUNT(*),
           CASE WHEN COUNT(*) = 1 THEN MAX(a.Kol) END
    FROM (SELECT oi.acKey AS k, oi.anNo, CAST(oi.anQty AS float) AS Kol,
                 LTRIM(RTRIM(oi.acIdent)) + ' | ' + LTRIM(RTRIM(ISNULL(oi.acName, ''))) + ' | '
                 + CAST(CAST(oi.anQty AS decimal(38, 3)) AS varchar(50)) + ' ' + LTRIM(RTRIM(ISNULL(oi.acUM, '')))
                 + ' | cijena ' + CAST(CAST(oi.anPrice AS decimal(38, 4)) AS varchar(50))
                 + ' | rabat ' + CAST(CAST(oi.anRebate AS decimal(38, 2)) AS varchar(50)) + ' %' AS Txt
          FROM @r r
              JOIN dbo.tHE_OrderItem oi ON oi.acKey = r.k
          WHERE oi.acIdent IN (SELECT i FROM @id) OR EXISTS (SELECT 1 FROM @ip p WHERE oi.acIdent LIKE p.p)) a
    GROUP BY a.k;

SELECT
    CAST(0 AS bit)                                                 AS Oznaci,
    o.acKey                                                        AS Kljuc,
    ISNULL(o.acKeyView, o.acKey)                                   AS Broj,
    o.acDocType                                                    AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    o.adDate                                                       AS Datum,
    o.acReceiver                                                   AS Kupac,
    o.acConsignee                                                  AS Primalac,
    o.acWarehouse                                                  AS Skladiste,
    o.anForPay                                                     AS ZaPlacanje,
    o.acStatus                                                     AS Status,
    CASE WHEN o.acFinished = 'T' THEN 'DA' ELSE '' END             AS Zavrsena,
    ISNULL(it.Stavki, 0)                                           AS Stavki,
    u.acUserId                                                     AS OdgovornaOsoba,
    ISNULL(ai.Artikli, N'')                                        AS TrazeniArtikli,
    REPLACE(ISNULL(ai.Artikli, N''), NCHAR(10), N'   •   ')          AS TrazeniKratko,
    ISNULL(ai.Nadjeno, 0)                                          AS ArtNadjeno,
    ai.Kol                                                         AS ArtKol
FROM @r r
    JOIN dbo.tHE_Order o ON o.acKey = r.k
    LEFT JOIN @ai ai ON ai.k = r.k
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = o.acDocType
    OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = o.anClerk) u
    OUTER APPLY (SELECT COUNT(*) AS Stavki FROM dbo.tHE_OrderItem oi WHERE oi.acKey = o.acKey) it
ORDER BY CASE WHEN @nk > 0 THEN r.pos ELSE 0 END, CASE WHEN @nk > 0 THEN o.acKey END, o.adDate DESC, o.acKey DESC;
