SET NOCOUNT ON;
-- Prodaja po artiklu - artikli BEZ prodaje u periodu (isto kao na serveru, Posalji-Izvjestaje.ps1 1.13.0): broj artikala i sa zalihom
DECLARE @obj TABLE (o varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @obj (o) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @objekti.nodes('/r/i') x(i);
DECLARE @nobj int = (SELECT COUNT(*) FROM @obj);
DECLARE @skl TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @skl (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @sklad.nodes('/r/i') x(i);
DECLARE @nskl int = (SELECT COUNT(*) FROM @skl);
DECLARE @vr TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @vr (v) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) FROM @vrste.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(4)'))) <> '';

IF OBJECT_ID('tempdb..#p') IS NOT NULL DROP TABLE #p;
SELECT DISTINCT mi.acIdent
INTO #p
FROM dbo.tHE_Move m
    JOIN @vr vr ON vr.v = m.acDocType
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
WHERE m.adDate >= @od AND m.adDate < @do
  AND (@fisk = 0 OR ISNULL(m.acFiskPrintNo, '') <> '')                    -- 4.4.0: Fiskalizovan DA (prodato = racun sa fiskalnim brojem)
  AND (@nobj = 0 OR m.acIssuer IN (SELECT o FROM @obj))
OPTION (RECOMPILE);
CREATE CLUSTERED INDEX IX_p ON #p (acIdent);

SELECT COUNT(*) AS Artikala, ISNULL(SUM(CASE WHEN ISNULL(z.Zaliha, 0) > 0 THEN 1 ELSE 0 END), 0) AS SaZalihom,
       (SELECT COUNT(*) FROM #p) AS Prodatih
FROM dbo.tHE_SetItem si
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha
               FROM dbo.tHE_Stock s
               WHERE @nskl = 0 OR s.acWarehouse IN (SELECT w FROM @skl)
               GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
WHERE (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@nid = 0
       OR si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ide.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @idp.nodes('/r/i') y(i) WHERE si.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(40)')))))
  AND (@akt = 0 OR si.acActive = 'T')
  AND (@saZal = 0 OR ISNULL(z.Zaliha, 0) > 0)
  AND NOT EXISTS (SELECT 1 FROM #p p WHERE p.acIdent = si.acIdent)
OPTION (RECOMPILE);
DROP TABLE #p;
