SET NOCOUNT ON;
IF NOT EXISTS (SELECT 1 FROM dbo.tHE_CostDrv WHERE acCostDrv = @nt) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @k TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @k (k) SELECT DISTINCT x.i.value('.', 'char(13)') FROM @keys.nodes('/r/i') x(i);
UPDATE mi
SET mi.acCostDrv = @nt
FROM dbo.tHE_MoveItem mi
    JOIN @k k ON k.k = mi.acKey
WHERE ISNULL(mi.acCostDrv, '') <> @nt
  AND (@samoPrazne = 0 OR ISNULL(mi.acCostDrv, '') = '');
SELECT @@ROWCOUNT AS Izmijenjeno;
