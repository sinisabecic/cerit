-- * [DELETE] - Cer IT: brisanje tabela Problemi i rješenja i Kontakti
-- ! BRIŠE SVE ZAPISE iz modula Problemi i rješenja i Kontakti - ne može se poništiti.
-- ! Prije brisanja napravi izvoz u Excel iz Cer IT-a (dugme Izvoz u Excel u svakom modulu) ako ti podaci trebaju.

-- * [READ] Šta će biti obrisano
SELECT 'dbo._CerIT_Problemi' AS Tabela, COUNT(*) AS Zapisa FROM dbo._CerIT_Problemi
UNION ALL
SELECT 'dbo._CerIT_Kontakti', COUNT(*) FROM dbo._CerIT_Kontakti;
GO

-- * [DELETE] Brisanje tabela
IF OBJECT_ID('dbo._CerIT_Problemi', 'U') IS NOT NULL DROP TABLE dbo._CerIT_Problemi;
IF OBJECT_ID('dbo._CerIT_Kontakti', 'U') IS NOT NULL DROP TABLE dbo._CerIT_Kontakti;
