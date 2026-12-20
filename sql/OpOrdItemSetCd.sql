SET NOCOUNT ON;
IF NOT EXISTS (SELECT 1 FROM dbo.tHE_CostDrv WHERE acCostDrv = @nt) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
UPDATE oi
SET oi.acCostDrv = @nt
FROM dbo.tHE_OrderItem oi
WHERE oi.acKey = @key
  AND oi.anQId IN (SELECT x.i.value('.', 'int') FROM @ids.nodes('/r/i') x(i))
  AND ISNULL(oi.acCostDrv, '') <> @nt;
SELECT @@ROWCOUNT AS Izmijenjeno;
