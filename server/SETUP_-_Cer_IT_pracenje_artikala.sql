-- * [SETUP] - Cer IT: Prati artikal - snimak stanja i oznake za izvještaj "Prati artikal"   (za Cer IT 3.58 i Posalji-Izvjestaje.ps1 1.26.0)
-- ? Izvještaj "Prati artikal" (Operacije - Izvještaji komercijalistima) šalje promjene izabranih artikala i artikala iz
-- ? klasifikacija: prodaja, ulaz na zalihu, narudžbe, promjena zalihe, cijene, akcije i izmjene artikla.
-- ? Promjene se računaju od prethodnog poslatog izvještaja, pa server poslije svakog slanja upisuje:
-- ?   dbo._Izvjestaji_Pracenje        - snimak stanja po pravilu i artiklu (acObjekat '' = artikal; ostalo = objekat):
-- ?                                     zaliha, cijena sa / bez PDV, akcijski popust i trajanje, naziv, klasifikacija,
-- ?                                     aktivan, webshop, zaključana cijena, veličina slike;
-- ?   dbo._Izvjestaji_PracenjeOznake  - po pravilu: zadnja obrađena stavka dokumenta (tHE_MoveItem.anQId) i narudžbenice
-- ?                                     (tHE_OrderItem.anQId), vrijeme zadnje provjere i početka praćenja.
-- ? Pregled, -DryRun i slanje na drugu adresu ne mijenjaju ove tabele. Brisanje pravila u Cer IT-u briše i njegovo praćenje.
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO).
-- ! Može se pokrenuti i ponovo: postojeće tabele i podaci ostaju netaknuti.
-- ! Ne dira nijednu Pantheon tabelu ni postojeća pravila izvještaja.


-- =====================================================================
-- 1. Snimak stanja artikala u praćenju
-- =====================================================================
IF OBJECT_ID('dbo._Izvjestaji_Pracenje', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._Izvjestaji_Pracenje (
        anPravilo     int             NOT NULL,                        -- dbo._Izvjestaji_Pravila.anId
        acIdent       varchar(30)     NOT NULL,                        -- artikal
        acObjekat     varchar(30)     NOT NULL DEFAULT (''),           -- '' = artikal (zbir zalihe, šifarnik), inače objekat
        anZaliha      decimal(19, 6)  NULL,
        anCijenaSa    decimal(19, 4)  NULL,                            -- cijena sa PDV
        anCijenaBez   decimal(19, 4)  NULL,                            -- cijena bez PDV
        anPopust      decimal(9, 4)   NULL,                            -- akcijski popust %
        adPopustOd    date            NULL,
        adPopustDo    date            NULL,
        acNaziv       nvarchar(200)   NULL,                            -- samo red artikla (acObjekat '')
        acKlasif      varchar(60)     NULL,
        acAktivan     char(1)         NULL,
        acWebshop     char(1)         NULL,
        anZakljucana  bit             NULL,
        anSlikaB      int             NULL,                            -- veličina slike u bajtovima (0 = bez slike)
        adTimeChg     datetime        NOT NULL DEFAULT (GETDATE()),
        CONSTRAINT PK__Izvjestaji_Pracenje PRIMARY KEY (anPravilo, acIdent, acObjekat)
    );
END
GO


-- =====================================================================
-- 2. Oznake (do koje stavke su dokumenti i narudžbenice već poslati)
-- =====================================================================
IF OBJECT_ID('dbo._Izvjestaji_PracenjeOznake', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._Izvjestaji_PracenjeOznake (
        anPravilo     int             NOT NULL PRIMARY KEY,            -- dbo._Izvjestaji_Pravila.anId
        anMoveQId     int             NULL,                            -- zadnja obrađena stavka dokumenta (tHE_MoveItem.anQId)
        anOrderQId    int             NULL,                            -- zadnja obrađena stavka narudžbenice (tHE_OrderItem.anQId)
        adProvjera    datetime        NULL,                            -- vrijeme stanja u zadnjem poslatom izvještaju
        adPocetak     datetime        NULL,                            -- početak praćenja (prvi poslati izvještaj)
        anArtikala    int             NULL,                            -- broj artikala u praćenju
        adTimeChg     datetime        NOT NULL DEFAULT (GETDATE())
    );
END
GO


-- =====================================================================
-- 3. Tip izvještaja u tabeli tipova (ako postoji - SETUP - Cer IT tipovi izvjestaja)
-- =====================================================================
IF OBJECT_ID('dbo._Izvjestaji_Tipovi', 'U') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Tipovi WHERE acKljuc = N'PRATI')
    INSERT INTO dbo._Izvjestaji_Tipovi (acKljuc, acNaziv, anIkona, acBoja, anSkriven, acUserChg)
    VALUES (N'PRATI', N'Prati artikal', 59536, '#0F7B8A', 0, N'SETUP');
GO


-- * [READ] Provjera
SELECT 'dbo._Izvjestaji_Pracenje' AS Tabela, COUNT(*) AS Zapisa FROM dbo._Izvjestaji_Pracenje
UNION ALL
SELECT 'dbo._Izvjestaji_PracenjeOznake', COUNT(*) FROM dbo._Izvjestaji_PracenjeOznake;
GO
