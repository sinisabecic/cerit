SET NOCOUNT ON;
-- Provjera nove verzije (bez fajlova). @moja = broj verzije koja radi (3.18.0 -> 3018000).
IF OBJECT_ID('dbo._CerIT_Verzije', 'U') IS NULL
BEGIN
    SELECT CAST(0 AS bit) AS Postoji;
    RETURN;
END
SELECT CAST(1 AS bit) AS Postoji;
-- najnovija objavljena verzija
SELECT TOP 1 anId AS Id, acVerzija AS Verzija, anVerzijaBroj AS Broj, adDatum AS Datum, ISNULL(acObjavio, N'') AS Objavio,
       acNapomene AS Napomene, anObavezna AS Obavezna, acSetup AS Setup,
       ISNULL(DATALENGTH(bExe), 0) AS VelExe, ISNULL(DATALENGTH(bPs1), 0) AS VelPs1
FROM dbo._CerIT_Verzije
ORDER BY anVerzijaBroj DESC;
-- najnovija obavezna verzija (ako je novija od @moja, rad sa starom verzijom nije dozvoljen)
SELECT ISNULL(MAX(anVerzijaBroj), 0) AS ObaveznaBroj FROM dbo._CerIT_Verzije WHERE anObavezna = 1;
-- sve verzije novije od @moja (sta je novo, i ako je preskoceno vise verzija)
SELECT acVerzija AS Verzija, adDatum AS Datum, acNapomene AS Napomene, acSetup AS Setup
FROM dbo._CerIT_Verzije
WHERE anVerzijaBroj > @moja
ORDER BY anVerzijaBroj DESC;
