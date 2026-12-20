SET NOCOUNT ON;
-- Brend (atribut) oznacenim artiklima. 3.45.0: acType je UVIJEK 1 (i kod izmjene i kod dodavanja) - inace se brend ne vidi
-- u Pantheonu i na webshopu. Postojeci red sa istom vrijednoscu, a drugim acType, se takodje ispravi (racuna se kao izmjena).
DECLARE @att int = (SELECT TOP 1 anQid FROM dbo._atributi_sifarnik WHERE acName = 'Brend');
IF @att IS NULL BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @t TABLE (acIdent varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (acIdent) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i);
DECLARE @n int = 0;

UPDATE ai
SET ai.acValue = @val,
    ai.acType = 1
FROM dbo._atributi_identi ai
    JOIN @t t ON t.acIdent = ai.acIdent
WHERE ai.anQidAtributa = @att
  AND (ISNULL(CAST(ai.acValue AS nvarchar(200)), N'') <> @val
       OR ISNULL(CAST(ai.acType AS varchar(10)), '') <> '1');
SET @n = @@ROWCOUNT;

IF @val <> N''
BEGIN
    INSERT INTO dbo._atributi_identi (acIdent, acType, anQidAtributa, acValue)
    SELECT si.acIdent, 1, @att, @val
    FROM dbo.tHE_SetItem si
        JOIN @t t ON t.acIdent = si.acIdent
    WHERE NOT EXISTS (SELECT 1 FROM dbo._atributi_identi ai WHERE ai.acIdent = si.acIdent AND ai.anQidAtributa = @att);
    SET @n = @n + @@ROWCOUNT;
END
SELECT @n AS Izmijenjeno;
