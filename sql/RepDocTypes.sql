SET NOCOUNT ON;
-- Sve vrste dokumenata za izbor u pravilu prodaje (podrazumijevane - veleprodaja i maloprodaja - oznacava aplikacija)
SELECT CAST(0 AS bit) AS Prikazi, CAST(0 AS bit) AS Podraz, dt.acDocType AS Kod, ISNULL(dt.acName, '') AS Naziv,
       dt.acDocType + '  ' + ISNULL(dt.acName, '') AS Tekst
FROM dbo.tPA_SetDocType dt
ORDER BY dt.acDocType;
