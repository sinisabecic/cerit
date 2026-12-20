-- * [SETUP] - Cer IT: detalji slanja izvjestaja   (za Cer IT 3.54 i Posalji-Izvjestaje.ps1 1.25.0 i novije)
-- ? U Cer IT-u, Operacije - Izvjestaji - Zadnja slanja: dvoklik na red otvara sve o tom slanju - naslov, primaoce (i kopije),
-- ? tekst mejla kako ga vidi primalac, prilog (i podatke iz njega), snimak pravila u trenutku slanja, gdje je i zasto stalo
-- ? kad je greska, trajanje i ko je trazio rucno slanje. Skripta na serveru to upisuje u dbo._Izvjestaji_LogDetalji
-- ? (jedan red za svaki red u dbo._Izvjestaji_Log). Bez ove tabele sve radi kao do sad (samo osnovni log).
-- ? Prilog i tekst mejla (sa slikama potpisa) se cuvaju dbo._Izvjestaji_Postavke.anDanaPriloga dana (prazno = 60; 0 = prilozi
-- ? se ne cuvaju), pa ih skripta na serveru brise; naslov, primaoci, greska i ostalo ostaju. Promjena, npr. 90 dana:
-- ?     UPDATE dbo._Izvjestaji_Postavke SET anDanaPriloga = 90;
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO), poslije SETUP - Izvjestaji komercijalistima.sql.
-- ! Moze se pokrenuti i ponovo: postojeca tabela i podaci ostaju netaknuti. Bez transakcija.


IF OBJECT_ID('dbo._Izvjestaji_Log', 'U') IS NULL
    RAISERROR('Tabela dbo._Izvjestaji_Log ne postoji - prvo pokreni SETUP - Izvjestaji komercijalistima.sql.', 16, 1);
GO

IF OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NULL AND OBJECT_ID('dbo._Izvjestaji_Log', 'U') IS NOT NULL
BEGIN
    CREATE TABLE dbo._Izvjestaji_LogDetalji (
        anLogId           int             NOT NULL PRIMARY KEY,          -- dbo._Izvjestaji_Log.anId
        adVrijeme         datetime        NOT NULL DEFAULT (GETDATE()),
        acVrsta           nvarchar(20)    NULL,                          -- RASPORED, RUCNO (Posalji odmah), EMAIL (Posalji na e-mail), TEST
        acTip             nvarchar(60)    NULL,                          -- tip izvjestaja (ZALIHE, OBRACUN, PROD_..., SQL), TABELA, TEST
        acParametri       nvarchar(max)   NULL,                          -- snimak pravila u trenutku slanja (JSON)
        acNaslov          nvarchar(500)   NULL,
        acPrimaoci        nvarchar(2000)  NULL,
        acCc              nvarchar(2000)  NULL,
        acBcc             nvarchar(2000)  NULL,
        acTekst           nvarchar(max)   NULL,                          -- tekst mejla (HTML) sa potpisom i napomenom; brise se sa prilogom
        acPrilogNaziv     nvarchar(260)   NULL,
        anPrilogBajtova   bigint          NULL,
        acPrilog          varbinary(max)  NULL,                          -- prilog (vise priloga = .zip); brise se poslije anDanaPriloga dana
        adPrilogUklonjen  datetime        NULL,                          -- kad su prilog i tekst mejla uklonjeni (anDanaPriloga)
        acFaza            nvarchar(30)    NULL,                          -- POSLATO, PRESKOCENO, IZVJESTAJ (stalo pri pravljenju), MEJL (stalo pri slanju)
        acGreska          nvarchar(max)   NULL,                          -- puna greska i mjesto u skripti
        anTrajanjeMs      int             NULL,
        acRacunar         nvarchar(128)   NULL,
        acVerzija         nvarchar(20)    NULL,                          -- verzija Posalji-Izvjestaje.ps1
        acKorisnik        nvarchar(128)   NULL,                          -- ko je trazio (rucno slanje, e-mail iz Cer IT-a)
        acNapomena        nvarchar(500)   NULL
    );
    CREATE INDEX IX__Izvjestaji_LogDetalji_adVrijeme ON dbo._Izvjestaji_LogDetalji (adVrijeme);
END
GO

IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'anDanaPriloga') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD anDanaPriloga int NULL;      -- prazno = 60 dana
GO


-- * [READ] Provjera
SELECT CASE WHEN OBJECT_ID('dbo._Izvjestaji_LogDetalji', 'U') IS NULL THEN 'NE' ELSE 'DA' END AS TabelaDetalja,
       (SELECT COUNT(*) FROM dbo._Izvjestaji_Log) AS RedovaULogu;
SELECT TOP 1 anDanaPriloga AS DanaPriloga FROM dbo._Izvjestaji_Postavke ORDER BY anId;      -- prazno = 60 dana
