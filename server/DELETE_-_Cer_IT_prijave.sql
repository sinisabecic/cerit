-- * [DELETE] - Cer IT: brisanje veza SQL prijava sa korisnicima Pantheona
-- ! Brise sve veze (dbo._CerIT_Prijave) - ne moze se ponistiti. Prijave i korisnici Pantheona ostaju netaknuti; poslije
-- ! brisanja izmjene iz Cer IT-a sa prijavom koja nije korisnik Pantheona opet nemaju korisnika u anUserChg.

-- * [READ] Sta ce biti obrisano
SELECT 'dbo._CerIT_Prijave' AS Tabela, COUNT(*) AS Zapisa FROM dbo._CerIT_Prijave;
GO

-- * [DELETE] Brisanje tabele
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL DROP TABLE dbo._CerIT_Prijave;
