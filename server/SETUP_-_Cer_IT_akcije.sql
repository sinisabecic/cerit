-- * [SETUP] - Cer IT: dokumenti akcija (uvoz, uklanjanje i vraćanje akcijskih popusta)   (za Cer IT 3.25 i novije)
-- ? Cer IT od verzije 3.25 svaki uvoz akcija iz Excela, svako uklanjanje akcijskih popusta i svako vraćanje upisuje
-- ? kao jedan dokument: zaglavlje (ko, kada, objekti, fajl ili kriterijum) i stavke (artikal + objekat, vrijednosti
-- ? kolone Akcijski popust prije i poslije). Ti dokumenti se vide u Operacije - Cijene i akcije zajedno sa nivelacijama
-- ? iz Pantheona, a svaki se može vratiti na stanje prije (umjesto lokalnih rezervnih kopija na računaru).
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO).
-- ! Može se pokrenuti i ponovo: postojeće tabele i podaci ostaju netaknuti.
-- ! Ne dira nijednu Pantheon tabelu; cijene (tHE_SetItemPriceForWrh) mijenja samo Cer IT, na zahtjev korisnika.


-- =====================================================================
-- 1. Zaglavlje dokumenta
-- =====================================================================
IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_Akcije (
        anId        int IDENTITY(1,1) NOT NULL PRIMARY KEY,           -- broj dokumenta (u Cer IT-u: CI-<broj>)
        acVrsta     nvarchar(20)   NOT NULL,                          -- Uvoz / Uklanjanje / Vraćanje
        adVrijeme   datetime       NOT NULL DEFAULT (GETDATE()),
        acKorisnik  nvarchar(128)  NULL,                              -- Windows korisnik (Cer IT)
        acLogin     nvarchar(128)  NULL,                              -- prijava u bazu
        acOpis      nvarchar(500)  NOT NULL DEFAULT (N''),            -- fajl uvoza ili kriterijum uklanjanja
        acObjekti   nvarchar(max)  NOT NULL DEFAULT (N''),
        anStavki    int            NOT NULL DEFAULT (0),
        anVezaId    int            NULL,                              -- Vraćanje: koji dokument je vraćen; vraćeni dokument: dokument vraćanja
        adVraceno   datetime       NULL,                              -- kada je ovaj dokument vraćen
        acVratio    nvarchar(128)  NULL                               -- ko ga je vratio
    );
END
GO


-- =====================================================================
-- 2. Stavke: artikal + objekat, kolona Akcijski popust prije i poslije
-- =====================================================================
IF OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_AkcijeStavke (
        anId             bigint IDENTITY(1,1) NOT NULL PRIMARY KEY,
        anAkcija         int            NOT NULL,                     -- dbo._CerIT_Akcije.anId
        acIdent          varchar(16)    NOT NULL,
        acObjekat        varchar(30)    NOT NULL,                     -- tHE_SetItemPriceForWrh.acWarehouse
        anPopustPrije    decimal(8,4)   NULL,                         -- prije izmjene
        adOdPrije        datetime       NULL,
        adDoPrije        datetime       NULL,
        anCijenaPrije    decimal(19,6)  NULL,                         -- cijena sa popustom (anDiscountPrice)
        anCijenaRTPrije  decimal(19,6)  NULL,                         -- cijena sa popustom bez PDV (anDiscountPriceRT)
        anPopust         decimal(8,4)   NULL,                         -- upisano
        adOd             datetime       NULL,
        adDo             datetime       NULL,
        anCijena         decimal(19,6)  NULL,
        anCijenaRT       decimal(19,6)  NULL,
        CONSTRAINT FK__CerIT_AkcijeStavke_Akcija FOREIGN KEY (anAkcija) REFERENCES dbo._CerIT_Akcije (anId) ON DELETE CASCADE
    );
    CREATE INDEX IX__CerIT_AkcijeStavke_Akcija ON dbo._CerIT_AkcijeStavke (anAkcija);
    CREATE INDEX IX__CerIT_AkcijeStavke_Ident ON dbo._CerIT_AkcijeStavke (acIdent, acObjekat);
END
GO


-- =====================================================================
-- Provjera
-- =====================================================================
SELECT 'dbo._CerIT_Akcije' AS Tabela, COUNT(*) AS Zapisa FROM dbo._CerIT_Akcije
UNION ALL
SELECT 'dbo._CerIT_AkcijeStavke', COUNT(*) FROM dbo._CerIT_AkcijeStavke;
