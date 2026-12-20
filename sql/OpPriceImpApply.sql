SET NOCOUNT ON;
-- Uvoz akcija: popust i period (i po izboru cijene sa popustom) na postojecim cijenama izabranih objekata.
-- Jedna naredba UPDATE (bez transakcije); prethodne vrijednosti se vracaju (OUTPUT ... INTO - radi i kad tabela ima trigere)
-- i upisuju kao dokument Cer IT-a (dbo._CerIT_Akcije, vrsta Uvoz) - iz njega se uvoz moze vratiti.
-- Mijenjaju se SAMO kolone Akcijski popust (anDiscount, adDiscountBegin, adDiscountEnd), po izboru cijene sa popustom,
-- adTimeChg i anUserChg. Cijena 3 (anWSPrice2) se nikad ne upisuje; ako je nesto drugo (npr. triger) promijeni, vraca se.
-- @preracun = 1: anDiscountPrice = MP sa PDV x (1 - popust / 100), anDiscountPriceRT = MP bez PDV x (1 - popust / 100)
-- @login = korisnicko ime prijave; ako postoji u tPA_User, upisuje se kao anUserChg (inace anUserChg ostaje)
-- @korisnik = Windows korisnik (Cer IT), @opis = naziv Excel fajla
DECLARE @t TABLE (Poz int, Ident varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY, Popust decimal(8, 4), Od datetime, Do datetime);
INSERT INTO @t (Poz, Ident, Popust, Od, Do)
SELECT x.i.value('(Poz/text())[1]', 'int'), LTRIM(RTRIM(x.i.value('(Ident/text())[1]', 'varchar(16)'))),
       x.i.value('(Popust/text())[1]', 'decimal(8, 4)'), x.i.value('(Od/text())[1]', 'datetime'), x.i.value('(Do/text())[1]', 'datetime')
FROM @x.nodes('/r/i') x(i);
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT x.i.value('.', 'varchar(30)') FROM @wh.nodes('/r/i') x(i);
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = @login));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @old TABLE (Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT, Popust decimal(8, 4), Od datetime, Do datetime,
                    Cijena decimal(19, 6), CijenaRT decimal(19, 6), C3 float, C3P float,
                    NPopust decimal(8, 4), NOd datetime, NDo datetime, NCijena decimal(19, 6), NCijenaRT decimal(19, 6), PRIMARY KEY (Ident, Objekat));
UPDATE p
SET anDiscount = t.Popust, adDiscountBegin = t.Od, adDiscountEnd = t.Do,
    anDiscountPrice   = CASE WHEN @preracun = 1 THEN CONVERT(decimal(19, 6), ROUND(p.anSalePrice * (1 - t.Popust / 100), 2)) ELSE p.anDiscountPrice END,
    anDiscountPriceRT = CASE WHEN @preracun = 1 THEN CONVERT(decimal(19, 6), p.anRTPrice * (1 - t.Popust / 100)) ELSE p.anDiscountPriceRT END,
    adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, p.anUserChg)
OUTPUT deleted.acIdent, deleted.acWarehouse, deleted.anDiscount, deleted.adDiscountBegin, deleted.adDiscountEnd, deleted.anDiscountPrice, deleted.anDiscountPriceRT,
       deleted.anWSPrice2, deleted.anWSPrice2P,
       inserted.anDiscount, inserted.adDiscountBegin, inserted.adDiscountEnd, inserted.anDiscountPrice, inserted.anDiscountPriceRT
    INTO @old (Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT, C3, C3P, NPopust, NOd, NDo, NCijena, NCijenaRT)
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @t t ON t.Ident = p.acIdent
    JOIN @w w ON w.w = p.acWarehouse
WHERE NOT (p.anDiscount = t.Popust AND ISNULL(p.adDiscountBegin, '19000101') = t.Od AND ISNULL(p.adDiscountEnd, '19000101') = t.Do)
   OR @preracun = 1;

-- Cijena 3 (anWSPrice2) se ne smije promijeniti uvozom akcija: ako ju je bilo sta promijenilo (npr. triger), odmah se vraca
UPDATE p
SET anWSPrice2 = o.C3, anWSPrice2P = o.C3P
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @old o ON o.Ident = p.acIdent AND o.Objekat = p.acWarehouse
WHERE p.anWSPrice2 <> o.C3 OR p.anWSPrice2P <> o.C3P;
DECLARE @c3 int = @@ROWCOUNT;
DECLARE @c3ost int = (SELECT COUNT(*) FROM dbo.tHE_SetItemPriceForWrh p JOIN @old o ON o.Ident = p.acIdent AND o.Objekat = p.acWarehouse
                      WHERE p.anWSPrice2 <> o.C3 OR p.anWSPrice2P <> o.C3P);

-- dokument Cer IT-a (za pregled i vracanje). Bez tabela (SETUP nije pokrenut) aplikacija cuva prethodne vrijednosti lokalno.
DECLARE @docId int = NULL, @logErr nvarchar(4000) = NULL;
IF EXISTS (SELECT 1 FROM @old)
BEGIN
    IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL AND OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL
    BEGIN
    BEGIN TRY
        INSERT INTO dbo._CerIT_Akcije (acVrsta, acKorisnik, acLogin, acOpis, acObjekti, anStavki)
        VALUES (N'Uvoz', @korisnik, @login, ISNULL(@opis, N''),
                ISNULL((SELECT STRING_AGG(CAST(x.Objekat AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY x.Objekat) FROM (SELECT DISTINCT Objekat FROM @old) x), N''),
                (SELECT COUNT(*) FROM @old));
        SET @docId = CAST(SCOPE_IDENTITY() AS int);
        INSERT INTO dbo._CerIT_AkcijeStavke (anAkcija, acIdent, acObjekat, anPopustPrije, adOdPrije, adDoPrije, anCijenaPrije, anCijenaRTPrije,
                                             anPopust, adOd, adDo, anCijena, anCijenaRT)
        SELECT @docId, o.Ident, o.Objekat, o.Popust, o.Od, o.Do, o.Cijena, o.CijenaRT, o.NPopust, o.NOd, o.NDo, o.NCijena, o.NCijenaRT
        FROM @old o;
    END TRY
    BEGIN CATCH
        SET @logErr = ERROR_MESSAGE();
    END CATCH
    END
    ELSE
        SET @logErr = N'nema tabela dbo._CerIT_Akcije (SETUP_-_Cer_IT_akcije.sql nije pokrenut)';
END
SELECT (SELECT COUNT(*) FROM @old) AS Upisano, @docId AS DokumentId, @logErr AS GreskaDnevnika, @c3 AS Cijena3Vraceno, @c3ost AS Cijena3Ostalo;
-- prethodne vrijednosti (aplikacija ih cuva lokalno samo ako dokument nije upisan)
SELECT Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT FROM @old ORDER BY Ident, Objekat;
