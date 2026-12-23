SET NOCOUNT ON;
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @vr TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @vr (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) <> '';
SELECT COUNT(DISTINCT m.acKey) AS Dokumenata, CAST(ISNULL(SUM(CASE WHEN ABS(mi.anPVForPay) < 1e11 THEN mi.anPVForPay ELSE 0 END), 0) AS decimal(28, 2)) AS SaPDV,
       COUNT(DISTINCT mi.acIdent) AS Artikala, (SELECT COUNT(*) FROM @vr) AS Vrsta
FROM dbo.tHE_Move m
    JOIN @vr vr ON vr.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 4.4.0: Fiskalizovan DA (prodato = racun sa fiskalnim brojem)
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
  AND (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@nid = 0
       OR mi.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ide.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @idp.nodes('/r/i') y(i) WHERE mi.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(40)')))))
OPTION (RECOMPILE);
