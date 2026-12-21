-- * [DELETE] - Cer IT: brisanje tabele sektora (obilježje izvještaja)
-- ! Sektori se vraćaju na ugrađene (Vodovod, Struja, Mašine i alat, Drvni sektor, Keramika i sanitarije, Home & Decor, Rasvjeta).
-- ! Pravila izvještaja sa sektorom koji nije ugrađen (dodat u Cer IT-u) šalju se bez znaka sektora. Pravila i log slanja ostaju.

-- * [READ] Šta će biti obrisano
IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NOT NULL
    SELECT 'dbo._Izvjestaji_Sektori' AS Tabela, COUNT(*) AS Zapisa FROM dbo._Izvjestaji_Sektori;
GO

-- * [DELETE] Brisanje tabele
IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NOT NULL DROP TABLE dbo._Izvjestaji_Sektori;
GO
