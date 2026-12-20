-- * [SETUP] - Cer IT: tipovi izvještaja - naziv, ikonica i boja bedža, vlastiti i obrisani tipovi   (za Cer IT 3.30 i novije)
-- ? U Cer IT-u (Operacije - Izvještaji - Tipovi izvještaja...) se za svaki tip izvještaja može promijeniti naziv,
-- ? ikonica i boja bedža. Izmjene važe za sve korisnike, pa se čuvaju u ovoj tabeli; Posalji-Izvjestaje.ps1 (1.17.0)
-- ? koristi izmijenjeni naziv tipa i u tekstu mejla. Cer IT 3.32: svi ugrađeni tipovi imaju red (puni naziv, ikonica, boja).
-- ? Ključ: kod tipa (ZALIHE, PROD_OBJEKAT, PROD_KORISNIK, PROD_KUPAC, PROD_ARTIKAL, OBRACUN, SQL, PRATI) ili
-- ? SQL:<naziv vlastitog tipa> za vlastiti tip: postoji i bez pravila, pa se bira pri novom izvještaju i u pravilu.
-- ? Cer IT 3.31: obrisan ugrađeni tip (anSkriven = 1) se ne nudi za nove izvještaje; vlastiti tip se briše (samo bez pravila).
-- ? Cer IT 3.32: vlastiti naziv tipa mogu imati pravila svih tipova (prodaja, zalihe, obračun, vlastiti upit); korak 2 upisuje
-- ? ugrađene tipove koji još nemaju red (postojeći redovi, npr. preimenovan tip, ostaju kakvi jesu).
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO).
-- ! Može se pokrenuti i ponovo: postojeća tabela i podaci ostaju netaknuti (za Cer IT 3.31 dodaje kolonu anSkriven,
-- ! za Cer IT 3.32 upisuje ugrađene tipove kojih nema u tabeli).
-- ! Ne dira nijednu Pantheon tabelu ni pravila izvještaja.


-- =====================================================================
-- 1. Nazivi, ikonice i boje tipova izvještaja
-- =====================================================================
IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._Izvjestaji_Tipovi (
        acKljuc    nvarchar(100)  NOT NULL PRIMARY KEY,               -- kod tipa ili SQL:<naziv vlastitog tipa>
        acNaziv    nvarchar(60)   NULL,                               -- NULL = podrazumijevani naziv
        anIkona    int            NULL,                               -- znak ikonice (Segoe Fluent Icons), NULL = podrazumijevana
        acBoja     varchar(9)     NULL,                               -- #RRGGBB, NULL = podrazumijevana
        anSkriven  bit            NULL,                               -- 1 = obrisan ugrađeni tip (ne nudi se za nove izvještaje)
        adTimeChg  datetime       NOT NULL DEFAULT (GETDATE()),
        acUserChg  nvarchar(128)  NULL                                -- ko je zadnji mijenjao (Cer IT)
    );
END
GO

-- 1b. Cer IT 3.31: obrisani ugrađeni tipovi (tabela napravljena sa SETUP-om za Cer IT 3.30)
IF COL_LENGTH('dbo._Izvjestaji_Tipovi', 'anSkriven') IS NULL
    ALTER TABLE dbo._Izvjestaji_Tipovi ADD anSkriven bit NULL;
GO


-- =====================================================================
-- 2. Cer IT 3.32: ugrađeni tipovi u tabeli (dopuna praznih polja, upis tipova kojih nema)
-- =====================================================================
DECLARE @ugr TABLE (acKljuc nvarchar(100) NOT NULL PRIMARY KEY, acNaziv nvarchar(60) NOT NULL, anIkona int NOT NULL, acBoja varchar(9) NOT NULL);
INSERT INTO @ugr (acKljuc, acNaziv, anIkona, acBoja)
VALUES
    (N'ZALIHE',        N'Artikli i zalihe',        59320, '#C77C12'),
    (N'PROD_OBJEKAT',  N'Prodaja po objektu',      59161, '#1D9E75'),
    (N'PROD_KORISNIK', N'Prodaja po korisniku',    59259, '#7F77DD'),
    (N'PROD_KUPAC',    N'Prodaja po kupcu',        59158, '#378ADD'),
    (N'OBRACUN',       N'Obračun izdatih računa',  59897, '#C2185B'),
    (N'PROD_ARTIKAL',  N'Prodaja po artiklu',      59645, '#D85A30'),
    (N'SQL',           N'Vlastiti upit (SQL)',     59715, '#5B6B7F'),
    (N'PRATI',         N'Prati artikal',           59536, '#0F7B8A');      -- Cer IT 3.58

-- postojeći red ugrađenog tipa (npr. samo promijenjena boja): prazna polja dobijaju podrazumijevanu vrijednost
UPDATE t
SET t.acNaziv = ISNULL(NULLIF(t.acNaziv, N''), u.acNaziv),
    t.anIkona = ISNULL(NULLIF(t.anIkona, 0), u.anIkona),
    t.acBoja = ISNULL(NULLIF(t.acBoja, ''), u.acBoja),
    t.anSkriven = ISNULL(t.anSkriven, 0)
FROM dbo._Izvjestaji_Tipovi t
    JOIN @ugr u ON u.acKljuc = t.acKljuc
WHERE t.acNaziv IS NULL OR t.acNaziv = N'' OR t.anIkona IS NULL OR t.anIkona = 0 OR t.acBoja IS NULL OR t.acBoja = '' OR t.anSkriven IS NULL;

-- ugrađeni tipovi kojih nema u tabeli
INSERT INTO dbo._Izvjestaji_Tipovi (acKljuc, acNaziv, anIkona, acBoja, anSkriven, acUserChg)
SELECT u.acKljuc, u.acNaziv, u.anIkona, u.acBoja, 0, N'SETUP'
FROM @ugr u
WHERE NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Tipovi t WHERE t.acKljuc = u.acKljuc);
GO


-- * [READ] Provjera
SELECT acKljuc AS Kljuc, acNaziv AS Naziv, anIkona AS Ikona, acBoja AS Boja, anSkriven AS Obrisan, adTimeChg AS Izmijenjeno, acUserChg AS Izmijenio
FROM dbo._Izvjestaji_Tipovi
ORDER BY acKljuc;
GO
