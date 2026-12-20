-- * [DELETE] - Cer IT: brisanje tabele tipova izvještaja (nazivi, ikonice i boje bedževa po izboru)
-- ! Tipovi izvještaja se vraćaju na podrazumijevane nazive, ikonice i boje (u Cer IT-u i u tekstu mejla).
-- ! Pravila izvještaja, log slanja i nazivi vlastitih tipova (u pravilima) ostaju.

-- * [READ] Šta će biti obrisano
IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NOT NULL
    SELECT 'dbo._Izvjestaji_Tipovi' AS Tabela, COUNT(*) AS Zapisa FROM dbo._Izvjestaji_Tipovi;
GO

-- * [DELETE] Brisanje tabele
IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NOT NULL DROP TABLE dbo._Izvjestaji_Tipovi;
GO
