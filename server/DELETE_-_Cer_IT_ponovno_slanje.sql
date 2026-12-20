-- * [DELETE] - Cer IT: uklanjanje dugmeta "Ponovo mi pošalji izvještaj"
-- ! Brise kolone podesavanja iz dbo._Izvjestaji_Postavke - dugme vise nije u mejlovima, a skripta ne cita sanduce.
-- ! Zahtjevi i log slanja ostaju. Kljuc za potpis (ponovi.kljuc pored skripte na serveru) se moze obrisati rucno.
-- ! Bez transakcija.

-- * [READ] Sta ce biti obrisano
SELECT c.name AS Kolona
FROM sys.columns c
WHERE c.object_id = OBJECT_ID('dbo._Izvjestaji_Postavke')
  AND c.name IN ('anPonovi', 'acImapServer', 'anImapPort', 'anImapSsl', 'acImapKorisnik', 'anPonoviMin', 'adPonoviKrug', 'acPonoviKrug');
GO

-- * [DELETE] Brisanje kolona
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'anPonovi') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN anPonovi;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'acImapServer') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN acImapServer;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'anImapPort') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN anImapPort;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'anImapSsl') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN anImapSsl;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'acImapKorisnik') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN acImapKorisnik;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'anPonoviMin') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN anPonoviMin;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'adPonoviKrug') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN adPonoviKrug;
GO
IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'acPonoviKrug') IS NOT NULL ALTER TABLE dbo._Izvjestaji_Postavke DROP COLUMN acPonoviKrug;
GO
