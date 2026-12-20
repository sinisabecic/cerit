SET NOCOUNT ON;
SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED;
-- Cer IT 3.58.0: Provjeri praćenje (izvjestaj Prati artikal). Samo citanje.
-- Koliko artikala prati pravilo (izabrani @ids + iz klasifikacija @cle / @clp, uz Samo aktivni / Samo webshop za klasifikacije),
-- koliko ih je na zalihi u objektima @skl, bez slike, i stanje pracenja pravila @pr (kad su tabele praćenja napravljene).
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w)
SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> '';
DECLARE @a TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY, izbor bit NOT NULL);
INSERT INTO @a (i, izbor)
SELECT si.acIdent, 1 FROM dbo.tHE_SetItem si
WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i));
INSERT INTO @a (i, izbor)
SELECT si.acIdent, 0 FROM dbo.tHE_SetItem si
WHERE (si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@akt = 0 OR si.acActive = 'T')
  AND (@web = 0 OR si.acWebShopItem = 'T')
  AND NOT EXISTS (SELECT 1 FROM @a a WHERE a.i = si.acIdent);

DECLARE @tab bit = CASE WHEN OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NOT NULL AND OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NOT NULL THEN 1 ELSE 0 END;
DECLARE @poc datetime = NULL, @prov datetime = NULL, @nArt int = NULL, @nSnap int = NULL;
IF @tab = 1 AND @pr > 0
BEGIN
    SELECT @poc = o.adPocetak, @prov = o.adProvjera, @nArt = o.anArtikala FROM dbo._Izvjestaji_PracenjeOznake o WHERE o.anPravilo = @pr;
    SELECT @nSnap = COUNT(DISTINCT p.acIdent) FROM dbo._Izvjestaji_Pracenje p WHERE p.anPravilo = @pr;
END

-- 0) pregled
SELECT
    (SELECT COUNT(*) FROM @a WHERE izbor = 1)                                  AS Izabrano,
    (SELECT COUNT(*) FROM @a WHERE izbor = 0)                                  AS IzKlasifikacija,
    (SELECT COUNT(*) FROM @a)                                                  AS Ukupno,
    (SELECT COUNT(*) FROM @a a
     WHERE EXISTS (SELECT 1 FROM dbo.tHE_Stock s
                   WHERE s.acIdent = a.i AND s.anStock > 0 AND (NOT EXISTS (SELECT 1 FROM @w) OR s.acWarehouse IN (SELECT w FROM @w)))) AS NaZalihi,
    (SELECT COUNT(*) FROM @a a JOIN dbo.tHE_SetItem si ON si.acIdent = a.i
     WHERE si.acPicture IS NULL OR DATALENGTH(si.acPicture) = 0)              AS BezSlike,
    (SELECT COUNT(*) FROM @a a JOIN dbo.tHE_SetItem si ON si.acIdent = a.i
     WHERE si.acActive IS NULL OR si.acActive <> 'T')                          AS Neaktivnih,
    @tab                                                                       AS Tabele,
    @poc                                                                       AS Pocetak,
    @prov                                                                      AS Provjera,
    @nArt                                                                      AS SnimakArtikala,
    @nSnap                                                                     AS SnimakIdenta;

-- 1) izabrani identi kojih nema u sifarniku
SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) AS Ident
FROM @ids.nodes('/r/i') x(i)
WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) <> ''
  AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetItem si WHERE si.acIdent = LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))));
