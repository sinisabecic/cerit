-- * [DELETE] - Cer IT: brisanje detalja slanja izvjestaja
-- ! Brise dbo._Izvjestaji_LogDetalji (tekst mejlova, prilozi, greske) - ne moze se ponistiti. Osnovni log
-- ! (dbo._Izvjestaji_Log) i pravila ostaju; Cer IT za stara slanja tada prikazuje samo osnovne podatke.
-- ! Kolona dbo._Izvjestaji_Postavke.anDanaPriloga ostaje (ne smeta).

-- * [READ] Sta ce biti obrisano
IF OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NOT NULL
    SELECT 'dbo._Izvjestaji_LogDetalji' AS Tabela, COUNT(*) AS Zapisa, CAST(SUM(DATALENGTH(acPrilog)) / 1048576.0 AS decimal(12, 1)) AS PriloziMB
    FROM dbo._Izvjestaji_LogDetalji;
GO

-- * [DELETE] Brisanje tabele
IF OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NOT NULL DROP TABLE dbo._Izvjestaji_LogDetalji;
