SET NOCOUNT ON;
IF NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @kupac) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @k TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @k (k) SELECT DISTINCT x.i.value('.', 'char(13)') FROM @keys.nodes('/r/i') x(i);
UPDATE m
SET m.acReceiver = @kupac
FROM dbo.tHE_Move m
    JOIN @k k ON k.k = m.acKey
WHERE m.acReceiver <> @kupac;
SELECT @@ROWCOUNT AS Izmijenjeno;
