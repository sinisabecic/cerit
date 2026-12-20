SET NOCOUNT ON;
IF NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @kupac) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @k TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @k (k) SELECT DISTINCT x.i.value('.', 'char(13)') FROM @keys.nodes('/r/i') x(i);
UPDATE o
SET o.acReceiver  = @kupac,
    o.acConsignee = CASE WHEN @iPrimalac = 1 THEN @kupac ELSE o.acConsignee END
FROM dbo.tHE_Order o
    JOIN @k k ON k.k = o.acKey
WHERE o.acReceiver <> @kupac OR (@iPrimalac = 1 AND o.acConsignee <> @kupac);
SELECT @@ROWCOUNT AS Izmijenjeno;
