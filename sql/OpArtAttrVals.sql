SET NOCOUNT ON;
-- Cer IT 3.64.0: vrijednosti izabranih atributa (@atr = anQid) za artikle iz tabele (@ids) - kolone atributa u tabeli Artikli
DECLARE @i TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @i (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> '';
DECLARE @a TABLE (q int PRIMARY KEY);
INSERT INTO @a (q) SELECT DISTINCT x.q.value('.', 'int') FROM @atr.nodes('/r/i') x(q);
SELECT LTRIM(RTRIM(ai.acIdent)) AS Ident, ai.anQidAtributa AS Q,
       MAX(LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(400))))) AS V
FROM dbo._atributi_identi ai
    INNER JOIN @i t ON t.i = ai.acIdent
    INNER JOIN @a a ON a.q = ai.anQidAtributa
GROUP BY ai.acIdent, ai.anQidAtributa
OPTION (RECOMPILE);
