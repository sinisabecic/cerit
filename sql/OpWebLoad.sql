SET NOCOUNT ON;
DECLARE @t TABLE (acIdent varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (acIdent)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i);
-- obrasci sa % (npr. 6270%): svi artikli cije ID odgovara
INSERT INTO @t (acIdent)
SELECT si.acIdent
FROM dbo.tHE_SetItem si
WHERE EXISTS (SELECT 1 FROM @idpat.nodes('/r/i') y(i) WHERE si.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(100)'))))
  AND NOT EXISTS (SELECT 1 FROM @t t WHERE t.acIdent = si.acIdent);

SELECT
    CAST(1 AS bit)                                                 AS Oznaci,
    si.acIdent                                                     AS Ident,
    si.acName                                                      AS Naziv,
    si.acClassif                                                   AS Klasifikacija,
    si.acFieldSA                                                   AS Proizvodjac,
    ISNULL(si.acWebShopItem, '')                                   AS WebKod,
    CASE WHEN si.acWebShopItem = 'T' THEN 'DA' ELSE 'NE' END       AS Webshop,
    CASE WHEN si.acWebShopItem = 'T' THEN 'on' ELSE '' END         AS Boja,
    CASE WHEN si.acShowAtena = 'T' THEN 'DA' ELSE 'NE' END         AS Atena,
    CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END            AS Aktivan
FROM @t t
    JOIN dbo.tHE_SetItem si ON si.acIdent = t.acIdent
ORDER BY si.acIdent;

SELECT t.acIdent AS Ident
FROM @t t
WHERE NOT EXISTS (SELECT 1 FROM dbo.tHE_SetItem si WHERE si.acIdent = t.acIdent)
ORDER BY t.acIdent;
