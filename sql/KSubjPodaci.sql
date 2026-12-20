SET NOCOUNT ON;
-- Cer IT 3.48.0: podaci za prozor Novi kupac (samo citanje): podrazumijevani uzor (zadnji uneseni aktivni kupac) i najcesca drzava kupaca
SELECT TOP 1 s.acSubject AS Uzor, ISNULL(s.acName2, '') AS UzorNaziv
FROM dbo.tHE_SetSubj s
WHERE s.acBuyer = 'T' AND s.acActive = 'T'
ORDER BY s.adTimeIns DESC;
SELECT TOP 1 s.acCountry AS Drzava
FROM dbo.tHE_SetSubj s
WHERE s.acBuyer = 'T' AND ISNULL(s.acCountry, '') <> ''
GROUP BY s.acCountry
ORDER BY COUNT(*) DESC;
