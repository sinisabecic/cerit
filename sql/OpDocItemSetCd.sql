SET NOCOUNT ON;
IF NOT EXISTS (SELECT 1 FROM dbo.tHE_CostDrv WHERE acCostDrv = @nt) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
UPDATE mi
SET mi.acCostDrv = @nt
FROM dbo.tHE_MoveItem mi
WHERE mi.acKey = @key
  AND mi.anQId IN (SELECT x.i.value('.', 'int') FROM @ids.nodes('/r/i') x(i))
  AND ISNULL(mi.acCostDrv, '') <> @nt;
SELECT @@ROWCOUNT AS Izmijenjeno;
