SET NOCOUNT ON;
-- Cer IT 3.64.0: atributi koji se koriste za artikle (Operacije - Artikli - Kolone - Atributi): naziv i broj artikala sa atributom
SELECT a.anQid AS Q,
       MAX(LTRIM(RTRIM(CAST(a.acName AS nvarchar(200))))) AS Naziv,
       COUNT(DISTINCT ai.acIdent) AS Artikala
FROM dbo._atributi_sifarnik a
    INNER JOIN dbo._atributi_identi ai ON ai.anQidAtributa = a.anQid
GROUP BY a.anQid
ORDER BY Naziv;
