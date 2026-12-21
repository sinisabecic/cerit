SET NOCOUNT ON;
SELECT CAST(1 AS bit) AS Postoji,
       CAST(CASE WHEN OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NULL THEN 0 ELSE 1 END AS bit) AS Tipovi,
       CAST(CASE WHEN COL_LENGTH('dbo._Izvjestaji_Tipovi', 'anSkriven') IS NULL THEN 0 ELSE 1 END AS bit) AS TipoviSkriven,
       CAST(CASE WHEN OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NOT NULL AND OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NOT NULL
                 THEN 1 ELSE 0 END AS bit) AS Pracenje,                      -- 3.58.0: tabele za Prati artikal (SETUP - Cer IT pracenje artikala)
       CAST(CASE WHEN OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NULL THEN 0 ELSE 1 END AS bit) AS Sektori;      -- 3.68.0: SETUP - Cer IT sektori
SELECT
    CAST(0 AS bit)                                         AS Oznaci,
    p.anId                                                 AS Id,
    p.acNaziv                                              AS Naziv,
    p.acKlasifikacije                                      AS Klasifikacije,
    p.acPrimaoci                                           AS Primaoci,
    p.acDani                                               AS DaniMaska,
    CAST('' AS nvarchar(60))                               AS Dani,
    p.acVrijeme                                            AS Vrijeme,
    p.anSamoAktivni                                        AS SamoAktivniBit,
    p.anSamoSaZalihom                                      AS SamoSaZalihomBit,
    p.anUkljuceno                                          AS UkljucenoBit,
    CASE WHEN p.anSamoSaZalihom = 1 THEN 'DA' ELSE '' END  AS SamoSaZalihom,
    p.anSamoWebshop                                        AS SamoWebshopBit,
    CASE WHEN p.anSamoWebshop = 1 THEN 'DA' ELSE '' END    AS SamoWebshop,
    ISNULL(p.acKolone, N'')                                AS KoloneKljucevi,
    ISNULL(p.acPrefiks, N'')                               AS Prefiks,
    p.acTip                                                AS Tip,
    ISNULL(p.acParametri, N'')                             AS Parametri,
    CAST(N'' AS nvarchar(60))                              AS TipNaziv,
    CAST(N'' AS nvarchar(20))                              AS TipBoja,
    CAST(N'' AS nvarchar(4))                               AS TipIkona,
    CAST(N'' AS nvarchar(400))                             AS Detalji,
    CAST(N'' AS nvarchar(400))                             AS Kolone,
    CASE WHEN p.anUkljuceno = 1 THEN 'DA' ELSE 'NE' END    AS Ukljuceno,
    CASE WHEN p.anUkljuceno = 1 THEN 'on' ELSE '' END      AS Boja,
    p.adZadnjeSlanje                                       AS ZadnjeSlanje,
    ISNULL(l.acStatus, '')                                 AS ZadnjiStatus
FROM dbo._Izvjestaji_Pravila p
    OUTER APPLY (SELECT TOP 1 x.acStatus FROM dbo._Izvjestaji_Log x WHERE x.anPravilo = p.anId ORDER BY x.anId DESC) l
ORDER BY p.acNaziv;
SELECT TOP 200
    l.anId                                                 AS LogId,          -- 3.54.0: dvoklik = Detalji slanja
    l.adVrijeme                                            AS Vrijeme,
    l.acNaziv                                              AS Pravilo,
    l.acPrimaoci                                           AS Primaoci,
    l.anArtikala                                           AS Artikala,
    l.acStatus                                             AS Status,
    CASE WHEN l.anRucno = 1 THEN 'ručno' ELSE 'raspored' END AS Nacin,
    l.acPoruka                                             AS Poruka
FROM dbo._Izvjestaji_Log l
ORDER BY l.anId DESC;
SELECT TOP 1 * FROM dbo._Izvjestaji_Postavke ORDER BY anId;
-- nazivi, ikonice i boje tipova po izboru (Cer IT 3.30.0; tabelu pravi SETUP - Cer IT tipovi izvjestaja);
-- vlastiti tipovi (SQL:<naziv>) i obrisani ugradjeni tipovi (anSkriven, Cer IT 3.31.0)
IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo._Izvjestaji_Tipovi', 'anSkriven') IS NOT NULL
        EXEC sp_executesql N'SELECT acKljuc AS Kljuc, ISNULL(acNaziv, N'''') AS Naziv, anIkona AS Ikona, ISNULL(acBoja, '''') AS Boja, CAST(ISNULL(anSkriven, 0) AS bit) AS Skriven FROM dbo._Izvjestaji_Tipovi;';
    ELSE
        EXEC sp_executesql N'SELECT acKljuc AS Kljuc, ISNULL(acNaziv, N'''') AS Naziv, anIkona AS Ikona, ISNULL(acBoja, '''') AS Boja, CAST(0 AS bit) AS Skriven FROM dbo._Izvjestaji_Tipovi;';
END
ELSE
    SELECT
        CAST(NULL AS nvarchar(100)) AS Kljuc,
        CAST(NULL AS nvarchar(60)) AS Naziv,
        CAST(NULL AS int) AS Ikona,
        CAST(NULL AS varchar(9)) AS Boja,
        CAST(NULL AS bit) AS Skriven
    WHERE 1 = 0;
-- 3.68.0: sektori - obiljezje izvjestaja (tabelu pravi SETUP - Cer IT sektori; bez nje ugradjeni sektori)
IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT acKljuc AS Kljuc, acNaziv AS Naziv, acBoja AS Boja, ISNULL(acSvijetla, '''') AS Svijetla, acIkona AS Ikona, ISNULL(acRijeci, N'''') AS Rijeci, anRedoslijed AS Redoslijed, anAktivan AS Aktivan FROM dbo._Izvjestaji_Sektori ORDER BY anRedoslijed, acNaziv;';
ELSE
    SELECT CAST(NULL AS varchar(30)) AS Kljuc WHERE 1 = 0;
