SET NOCOUNT ON;
DECLARE @dt TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @dt (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i);
DECLARE @it TABLE (v varchar(3) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @it (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(3)'))) FROM @vrsteId.nodes('/r/i') x(i);
DECLARE @nit int = (SELECT COUNT(*) FROM @it);
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @il TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);                   -- 3.61.0: izabrani artikli
INSERT INTO @il (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @idl.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @nil int = (SELECT COUNT(*) FROM @il);
-- 4.10.0: prvi red = ukupno, ostali = po objektu (izgled po gradovima)
SELECT ISNULL(LTRIM(RTRIM(m.acIssuer)), '') AS Objekat, COUNT(DISTINCT m.acKey) AS Dokumenata, COUNT(*) AS Stavki, CAST(ISNULL(SUM(CASE WHEN ABS(mi.anPVVATBase) < 1e11 THEN mi.anPVVATBase ELSE 0 END), 0) AS decimal(28, 2)) AS Vrijednost,
       CAST(ISNULL(SUM(CASE WHEN ABS(mi.anPVForPay) < 1e11 THEN mi.anPVForPay ELSE 0 END), 0) AS decimal(28, 6)) AS SaPDV,
       CAST(ISNULL(SUM(CASE WHEN ABS(mi.anPVVATBase) < 1e11 THEN mi.anPVVATBase ELSE 0 END), 0) AS decimal(28, 6)) AS BezPDV
FROM dbo.tHE_Move m
    JOIN @dt d ON d.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = m.acReceiver
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject, MIN(x.acUserId) AS acUserId FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = m.anClerk
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 4.4.0: Fiskalizovan DA (prodato = racun sa fiskalnim brojem)
  AND (@nit = 0 OR si.acSetOfItem IN (SELECT v FROM @it))
  AND (@ident = '' OR mi.acIdent LIKE @ident)
  AND (@nil = 0 OR mi.acIdent IN (SELECT i FROM @il))
  AND (@naziv = '' OR mi.acName LIKE @naziv)
  AND (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@klas2 = '' OR si.acClassif2 LIKE @klas2)
  AND (@kupac = '' OR m.acReceiver LIKE @kupac OR s.acName2 LIKE @kupac)
  AND (@dob = '' OR si.acSupplier LIKE @dob)
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
  AND (@odj = '' OR m.acDept LIKE @odj)
  AND (@nos = '' OR mi.acCostDrv LIKE @nos
       OR EXISTS (SELECT 1 FROM dbo.tHE_CostDrv cdn WHERE cdn.acCostDrv = mi.acCostDrv AND cdn.acName LIKE N'%' + @nos + N'%'))
  AND (@odg = '' OR u.acSubject LIKE @odg OR u.acUserId LIKE @odg)
  AND (@np = '' OR m.acPayMethod LIKE @np)
  AND (@pref = 0 OR (@pref = 1 AND mi.anQty > 0) OR (@pref = 2 AND mi.anQty < 0))
GROUP BY GROUPING SETS ((), (m.acIssuer))
ORDER BY GROUPING(m.acIssuer) DESC
OPTION (RECOMPILE);
