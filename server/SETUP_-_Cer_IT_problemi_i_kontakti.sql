-- * [SETUP] - Cer IT: tabele za Probleme i rješenja i Kontakte   (za Cer IT 3.16 i novije)
-- ? Cer IT od verzije 3.16 čuva module Problemi i rješenja i Kontakti u bazi (umjesto lokalnih JSON fajlova
-- ? i rezervnih kopija). Svaki zapis pamti ko ga je i kada dodao i zadnji mijenjao (Windows korisnik iz Cer IT-a).
-- ? anVerzija (rowversion) štiti od istovremene izmjene istog zapisa sa dva računara: Cer IT tada pita šta da radi.
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO).
-- ! Može se pokrenuti i ponovo: postojeće tabele i podaci ostaju netaknuti.
-- ! Podatke iz Cer IT 3.14 / 3.15 (problemi.json, kontakti.json) aplikacija sama ponudi da prenese pri prvom otvaranju modula.


-- =====================================================================
-- 1. Problemi i rješenja
-- =====================================================================
IF OBJECT_ID('dbo._CerIT_Problemi', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_Problemi (
        anId         int IDENTITY(1,1) NOT NULL PRIMARY KEY,           -- broj problema (Br.)
        acOblast     nvarchar(200)  NOT NULL DEFAULT (N''),            -- aplikacija / oblast (APP)
        acProblem    nvarchar(max)  NOT NULL,
        acRjesenje   nvarchar(max)  NOT NULL DEFAULT (N''),
        acStatus     nvarchar(40)   NOT NULL DEFAULT (N'Riješeno'),    -- Riješeno / Djelimično / Otvoreno
        acZastavica  nvarchar(40)   NOT NULL DEFAULT (N''),            -- '' / Važno / Prati / Provjereno
        adTimeIns    datetime       NOT NULL DEFAULT (GETDATE()),
        acUserIns    nvarchar(128)  NULL,                              -- Windows korisnik (Cer IT)
        adTimeChg    datetime       NULL,
        acUserChg    nvarchar(128)  NULL,
        anVerzija    rowversion     NOT NULL                           -- zaštita od istovremene izmjene
    );
END
GO


-- =====================================================================
-- 2. Kontakti
-- =====================================================================
IF OBJECT_ID('dbo._CerIT_Kontakti', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_Kontakti (
        anId          int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        acIme         nvarchar(200)  NOT NULL,                         -- ime i prezime
        acMobilni     nvarchar(50)   NOT NULL DEFAULT (N''),           -- +382 67 123 456
        acFiksni      nvarchar(50)   NOT NULL DEFAULT (N''),
        acEmail       nvarchar(200)  NOT NULL DEFAULT (N''),
        acOdjeljenje  nvarchar(100)  NOT NULL DEFAULT (N''),
        acFunkcija    nvarchar(100)  NOT NULL DEFAULT (N''),
        acPaket       nvarchar(100)  NOT NULL DEFAULT (N''),           -- naziv pretplate
        acStatus      nvarchar(40)   NOT NULL DEFAULT (N'Aktivan'),    -- Aktivan / Provjeriti / Ne radi / Ugasiti / Slobodan broj / Penzija
        acNapomena    nvarchar(max)  NOT NULL DEFAULT (N''),
        adTimeIns     datetime       NOT NULL DEFAULT (GETDATE()),
        acUserIns     nvarchar(128)  NULL,
        adTimeChg     datetime       NULL,
        acUserChg     nvarchar(128)  NULL,
        anVerzija     rowversion     NOT NULL
    );
END
GO


-- =====================================================================
-- 3. Kontakti: isti mobilni broj ne može imati dva kontakta (od Cer IT 3.17)
-- =====================================================================
-- ? acMobilniKljuc = broj bez razmaka i znakova (+382 67 123 456 -> 38267123456); kontakt bez broja dobija #Id, pa ne smeta.
-- ? Jedinstveni indeks nad tom kolonom: baza sama odbija drugi kontakt sa istim brojem (i sa dva računara u isto vrijeme).
IF COL_LENGTH('dbo._CerIT_Kontakti', 'acMobilniKljuc') IS NULL
    ALTER TABLE dbo._CerIT_Kontakti ADD acMobilniKljuc AS (
        CASE WHEN REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(acMobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'') = N''
             THEN N'#' + CONVERT(nvarchar(12), anId)
             ELSE REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(acMobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'') END) PERSISTED;
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo._CerIT_Kontakti') AND name = 'UX__CerIT_Kontakti_Mobilni')
BEGIN
    IF EXISTS (SELECT 1 FROM dbo._CerIT_Kontakti GROUP BY acMobilniKljuc HAVING COUNT(*) > 1)
    BEGIN
        -- ! Postojeći duplikati: indeks se ne može napraviti dok se ne riješe (obriši ili ispravi broj u Cer IT-u, pa ponovo SETUP)
        SELECT N'Jedinstveni indeks NIJE napravljen - ovi brojevi imaju više kontakata.' AS Upozorenje, k.anId, k.acIme, k.acMobilni
        FROM dbo._CerIT_Kontakti k
        WHERE k.acMobilniKljuc IN (SELECT acMobilniKljuc FROM dbo._CerIT_Kontakti GROUP BY acMobilniKljuc HAVING COUNT(*) > 1)
        ORDER BY k.acMobilniKljuc, k.anId;
    END
    ELSE
    BEGIN
        CREATE UNIQUE INDEX UX__CerIT_Kontakti_Mobilni ON dbo._CerIT_Kontakti (acMobilniKljuc);
    END
END
GO


-- =====================================================================
-- Provjera
-- =====================================================================
SELECT 'dbo._CerIT_Problemi' AS Tabela, COUNT(*) AS Zapisa FROM dbo._CerIT_Problemi
UNION ALL
SELECT 'dbo._CerIT_Kontakti', COUNT(*) FROM dbo._CerIT_Kontakti;
SELECT CASE WHEN EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo._CerIT_Kontakti') AND name = 'UX__CerIT_Kontakti_Mobilni')
            THEN 'DA' ELSE 'NE - vidi upozorenje iznad' END AS [Jedinstven mobilni broj];
