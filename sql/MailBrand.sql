SET NOCOUNT ON;
-- Brend (atribut artikla) za artikle iz tabele - Posalji na e-mail, Kolona: Brend (Cer IT 3.30.0)
DECLARE @i TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @i (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i);

SELECT
    ai.acIdent,
    MAX(CAST(ai.acValue AS nvarchar(200))) AS Brend
FROM dbo._atributi_identi ai
    INNER JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
    INNER JOIN @i t ON t.i = ai.acIdent
WHERE a.acName = 'Brend'
GROUP BY ai.acIdent;
