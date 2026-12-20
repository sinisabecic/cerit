SET NOCOUNT ON;
-- Cer IT 3.65.0: bilo koji atribut artikla (@att = anQid iz _atributi_sifarnik) oznacenim artiklima, vrijednost po izboru (@val).
-- Postojeci redovi tog atributa dobiju novu vrijednost; artiklima bez atributa se dodaje red (samo kad vrijednost nije prazna);
-- prazno = vrijednost postaje prazna (red ostaje). acType novog reda = kao kod vecine postojecih redova tog atributa (inace 1).
-- Brend, Outlet i Akcija imaju svoje izmjene (OpArtBrand.sql - acType 1, OpArtOutlet.sql). Vraca broj izmijenjenih, -1 = nema atributa.
IF NOT EXISTS (SELECT 1 FROM dbo._atributi_sifarnik WHERE anQid = @att) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @t TABLE (acIdent varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (acIdent) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i);
DECLARE @n int = 0;

UPDATE ai
SET ai.acValue = @val
FROM dbo._atributi_identi ai
    JOIN @t t ON t.acIdent = ai.acIdent
WHERE ai.anQidAtributa = @att
  AND ISNULL(CAST(ai.acValue AS nvarchar(400)), N'') <> @val;
SET @n = @@ROWCOUNT;

IF @val <> N''
BEGIN
    INSERT INTO dbo._atributi_identi (acIdent, acType, anQidAtributa, acValue)
    SELECT si.acIdent,
           ISNULL((SELECT TOP 1 x.acType FROM dbo._atributi_identi x
                   WHERE x.anQidAtributa = @att AND x.acType IS NOT NULL
                   GROUP BY x.acType ORDER BY COUNT(*) DESC), 1),
           @att, @val
    FROM dbo.tHE_SetItem si
        JOIN @t t ON t.acIdent = si.acIdent
    WHERE NOT EXISTS (SELECT 1 FROM dbo._atributi_identi ai WHERE ai.acIdent = si.acIdent AND ai.anQidAtributa = @att);
    SET @n = @n + @@ROWCOUNT;
END

SELECT @n AS Izmijenjeno;
