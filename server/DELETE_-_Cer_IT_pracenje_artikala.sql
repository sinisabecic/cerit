-- * [DELETE] - Cer IT: brisanje tabela praćenja artikala (snimak stanja i oznake izvještaja "Prati artikal")
-- ! Pravila "Prati artikal" ostaju, ali server ih ne šalje dok se ponovo ne pokrene SETUP - Cer IT pracenje artikala.sql;
-- ! poslije toga prvi izvještaj svakog pravila je ponovo početno stanje.
-- ! Ostala pravila izvještaja, log slanja i Pantheon tabele ostaju netaknuti.

-- * [READ] Šta će biti obrisano
IF OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NOT NULL
    SELECT 'dbo._Izvjestaji_Pracenje' AS Tabela, COUNT(*) AS Zapisa FROM dbo._Izvjestaji_Pracenje;
IF OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NOT NULL
    SELECT 'dbo._Izvjestaji_PracenjeOznake' AS Tabela, COUNT(*) AS Zapisa FROM dbo._Izvjestaji_PracenjeOznake;
GO

-- * [DELETE] Brisanje tabela
IF OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NOT NULL DROP TABLE dbo._Izvjestaji_Pracenje;
IF OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NOT NULL DROP TABLE dbo._Izvjestaji_PracenjeOznake;
GO
