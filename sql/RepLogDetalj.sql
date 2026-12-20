SET NOCOUNT ON;
-- Cer IT 3.54.0: jedno slanje (Operacije - Izvjestaji - Zadnja slanja, dvoklik).
-- 0) red iz dbo._Izvjestaji_Log i trenutno pravilo; 1) postoji li dbo._Izvjestaji_LogDetalji; 2) detalji (0 ili 1 red);
-- 3) zadnja slanja istog izvjestaja (isto pravilo, a bez pravila - isti naziv).
DECLARE @pr int, @naziv nvarchar(400);
SELECT @pr = anPravilo, @naziv = acNaziv FROM dbo._Izvjestaji_Log WHERE anId = @id;
SELECT
    l.anId                                         AS Id,
    l.adVrijeme                                    AS Vrijeme,
    l.anPravilo                                    AS PraviloId,
    ISNULL(l.acNaziv, N'')                         AS Naziv,
    ISNULL(l.acPrimaoci, N'')                      AS Primaoci,
    l.anArtikala                                   AS Artikala,
    ISNULL(l.acStatus, N'')                        AS Status,
    ISNULL(l.acPoruka, N'')                        AS Poruka,
    CAST(ISNULL(l.anRucno, 0) AS bit)              AS Rucno,
    CAST(CASE WHEN p.anId IS NULL THEN 0 ELSE 1 END AS bit) AS PraviloPostoji,
    ISNULL(p.acNaziv, N'')                         AS PraviloNaziv
FROM dbo._Izvjestaji_Log l
    LEFT JOIN dbo._Izvjestaji_Pravila p ON p.anId = l.anPravilo
WHERE l.anId = @id;
SELECT CAST(CASE WHEN OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NULL THEN 0 ELSE 1 END AS bit) AS TabelaDetalja;
IF OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT acVrsta AS Vrsta, acTip AS Tip, acParametri AS Snimak, acNaslov AS Naslov, acPrimaoci AS Za, acCc AS Cc, acBcc AS Bcc,
                                acTekst AS Tekst, acPrilogNaziv AS PrilogNaziv, anPrilogBajtova AS PrilogBajtova, acPrilog AS Prilog,
                                adPrilogUklonjen AS PrilogUklonjen, acFaza AS Faza, acGreska AS Greska, anTrajanjeMs AS TrajanjeMs,
                                acRacunar AS Racunar, acVerzija AS Verzija, acKorisnik AS Korisnik, acNapomena AS Napomena
                         FROM dbo._Izvjestaji_LogDetalji WHERE anLogId = @id;', N'@id int', @id = @id;
ELSE
    SELECT CAST(NULL AS nvarchar(20)) AS Vrsta WHERE 1 = 0;
SELECT TOP 15
    h.anId                                         AS Id,
    h.adVrijeme                                    AS Vrijeme,
    ISNULL(h.acStatus, N'')                        AS Status,
    h.anArtikala                                   AS Artikala,
    CAST(ISNULL(h.anRucno, 0) AS bit)              AS Rucno
FROM dbo._Izvjestaji_Log h
WHERE (@pr IS NOT NULL AND h.anPravilo = @pr)
   OR (@pr IS NULL AND h.anPravilo IS NULL AND h.acNaziv = @naziv)
ORDER BY h.anId DESC;
