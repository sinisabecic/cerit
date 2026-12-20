SET NOCOUNT ON;
-- Cer IT 3.46.0: podaci za prozor Novi korisnik - najcesci jezik aktivnih korisnika i uloge Pantheona u bazi (samo citanje)
SELECT TOP 1 ISNULL(c.acLangID, '') AS Jezik
FROM dbo.tHE_SetSubjContact c
WHERE c.acUserId IS NOT NULL AND c.acActive = 'T'
GROUP BY c.acLangID
ORDER BY COUNT(*) DESC;
SELECT p.name AS Uloga
FROM sys.database_principals p
WHERE p.type = 'R' AND p.name LIKE 'PA%Role'
ORDER BY CASE p.name WHEN 'PAUserRole' THEN 0 WHEN 'PAAdminRole' THEN 1 ELSE 2 END, p.name;
-- 3.48.1: Naziv (acTitle) je izracunata kolona (sastavlja ga Pantheon) -> polje se ne prikazuje
SELECT CAST(ISNULL(COLUMNPROPERTY(OBJECT_ID('dbo.tHE_SetSubjContact'), 'acTitle', 'IsComputed'), 0) AS bit) AS NazivIzracunat;
