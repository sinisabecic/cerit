SET NOCOUNT ON;
-- atribut sa vrijednoscu iz izbora (Outlet: DA / prazno; 3.62.0 Akcija: DA / NE) - @attName = naziv atributa u sifarniku
DECLARE @att int = (SELECT TOP 1 anQid FROM dbo._atributi_sifarnik WHERE acName = @attName);
IF @att IS NULL BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @t TABLE (acIdent varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (acIdent) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i);
DECLARE @n int = 0;

UPDATE ai
SET ai.acValue = @val
FROM dbo._atributi_identi ai
    JOIN @t t ON t.acIdent = ai.acIdent
WHERE ai.anQidAtributa = @att
  AND ISNULL(ai.acValue, N'') <> @val;
SET @n = @@ROWCOUNT;

IF @val <> N''                                          -- artiklima bez atributa se dodaje (prazno = samo izmjena postojecih)
BEGIN
    INSERT INTO dbo._atributi_identi (acIdent, acType, anQidAtributa, acValue)
    SELECT si.acIdent, 1, @att, @val
    FROM dbo.tHE_SetItem si
        JOIN @t t ON t.acIdent = si.acIdent
    WHERE NOT EXISTS (SELECT 1 FROM dbo._atributi_identi ai WHERE ai.acIdent = si.acIdent AND ai.anQidAtributa = @att);
    SET @n = @n + @@ROWCOUNT;
END

SELECT @n AS Izmijenjeno;
