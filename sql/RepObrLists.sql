SET NOCOUNT ON;
SELECT CAST(0 AS bit) AS Prikazi, dt.acDocType AS Kod, ISNULL(dt.acName, '') AS Naziv, dt.acDocType + '  ' + ISNULL(dt.acName, '') AS Tekst
FROM dbo.tPA_SetDocType dt WHERE dt.acDocType LIKE '3%' ORDER BY dt.acDocType;
SELECT CAST(0 AS bit) AS Prikazi, it.acSetOfItem AS Kod, ISNULL(it.acName, '') AS Naziv, it.acSetOfItem + '  ' + ISNULL(it.acName, '') AS Tekst
FROM dbo.tHE_SetItemType it ORDER BY it.acSetOfItem;
-- 3.68.0: svi nosioci troska (padajuci spisak u kriterijumima obracuna)
SELECT LTRIM(RTRIM(cd.acCostDrv)) AS Kod, ISNULL(LTRIM(RTRIM(cd.acName)), N'') AS Naziv
FROM dbo.tHE_CostDrv cd WHERE LTRIM(RTRIM(ISNULL(cd.acCostDrv, ''))) <> '' ORDER BY cd.acCostDrv;
