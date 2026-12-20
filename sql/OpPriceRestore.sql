SET NOCOUNT ON;
-- Vracanje zadnjeg uvoza akcija: prethodne vrijednosti iz rezervne kopije (po identu i objektu). Jedna naredba UPDATE.
DECLARE @r TABLE (Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT, Popust decimal(8, 4), Od datetime, Do datetime,
                  Cijena decimal(19, 6), CijenaRT decimal(19, 6), PRIMARY KEY (Ident, Objekat));
INSERT INTO @r (Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT)
SELECT x.i.value('(Ident/text())[1]', 'varchar(16)'), x.i.value('(Objekat/text())[1]', 'varchar(30)'), x.i.value('(Popust/text())[1]', 'decimal(8, 4)'),
       x.i.value('(Od/text())[1]', 'datetime'), x.i.value('(Do/text())[1]', 'datetime'),
       x.i.value('(Cijena/text())[1]', 'decimal(19, 6)'), x.i.value('(CijenaRT/text())[1]', 'decimal(19, 6)')
FROM @x.nodes('/r/i') x(i);
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = @login));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @c TABLE (Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT, C3 float, C3P float, PRIMARY KEY (Ident, Objekat));
UPDATE p
SET anDiscount = r.Popust, adDiscountBegin = r.Od, adDiscountEnd = r.Do, anDiscountPrice = r.Cijena, anDiscountPriceRT = r.CijenaRT,
    adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, p.anUserChg)
OUTPUT deleted.acIdent, deleted.acWarehouse, deleted.anWSPrice2, deleted.anWSPrice2P INTO @c (Ident, Objekat, C3, C3P)
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @r r ON r.Ident = p.acIdent AND r.Objekat = p.acWarehouse;
DECLARE @n int = @@ROWCOUNT;
-- Cijena 3 (anWSPrice2) se ne mijenja: ako ju je bilo sta promijenilo (npr. triger), odmah se vraca
UPDATE p SET anWSPrice2 = c.C3, anWSPrice2P = c.C3P
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @c c ON c.Ident = p.acIdent AND c.Objekat = p.acWarehouse
WHERE p.anWSPrice2 <> c.C3 OR p.anWSPrice2P <> c.C3P;
SELECT @n AS Vraceno;
