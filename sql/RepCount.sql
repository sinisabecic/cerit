SET NOCOUNT ON;
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
SELECT COUNT(*) AS Artikala, ISNULL(SUM(CASE WHEN ISNULL(z.Zaliha, 0) > 0 THEN 1 ELSE 0 END), 0) AS SaZalihom,
       ISNULL(SUM(CASE WHEN (@uslov = 1 AND ISNULL(z.Zaliha, 0) >= @vr) OR (@uslov = 2 AND ISNULL(z.Zaliha, 0) <= @vr)
                            OR (@uslov = 3 AND ROUND(ISNULL(z.Zaliha, 0), 4) = @vr) THEN 1 ELSE 0 END), 0) AS PoUslovu
FROM dbo.tHE_SetItem si
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha FROM dbo.tHE_Stock s
               WHERE s.acWarehouse IN (SELECT w FROM @w) GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
WHERE (si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@aktivni = 0 OR si.acActive = 'T')
  AND (@webshop = 0 OR si.acWebShopItem = 'T')
  AND (@zakljucani = 0 OR si.anMaxRebate = 0)
OPTION (RECOMPILE);
