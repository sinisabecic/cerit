SET NOCOUNT ON;
SELECT CAST(0 AS bit) AS Prikazi, dt.acDocType AS Kod, ISNULL(dt.acName, '') AS Naziv, dt.acDocType + '  ' + ISNULL(dt.acName, '') AS Tekst
FROM dbo.tPA_SetDocType dt WHERE dt.acDocType LIKE '3%' ORDER BY dt.acDocType;
SELECT CAST(0 AS bit) AS Prikazi, it.acSetOfItem AS Kod, ISNULL(it.acName, '') AS Naziv, it.acSetOfItem + '  ' + ISNULL(it.acName, '') AS Tekst
FROM dbo.tHE_SetItemType it ORDER BY it.acSetOfItem;
