SET NOCOUNT ON;
-- Fajl verzije za azuriranje: @vrsta = 'exe' (CerIT.exe) ili 'ps1' (CerIT.ps1)
SELECT acVerzija AS Verzija,
       CASE WHEN @vrsta = 'exe' THEN bExe ELSE bPs1 END AS Fajl,
       CASE WHEN @vrsta = 'exe' THEN acExeSha ELSE acPs1Sha END AS Sha
FROM dbo._CerIT_Verzije
WHERE anId = @id;
