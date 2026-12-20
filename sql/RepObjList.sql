SET NOCOUNT ON;
-- Objekti (skladista) za izbor u pravilima izvjestaja: Zalihe, Prodaja, Obracun (Cer IT 3.31.0)
SELECT
    LTRIM(RTRIM(s.acSubject)) AS Sifra,
    LTRIM(RTRIM(ISNULL(s.acName2, N''))) AS Naziv,
    CAST(CASE WHEN s.acActive = 'T' THEN 1 ELSE 0 END AS bit) AS Aktivan
FROM dbo.tHE_SetSubj s
WHERE s.acWarehouse = 'T'
ORDER BY s.acSubject;
