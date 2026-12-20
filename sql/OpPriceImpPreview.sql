SET NOCOUNT ON;
-- Pregled uvoza akcija (bez upisa): svaki red iz Excela x svaki izabrani objekat.
-- Stanje: izmjena / bez promjene / nema cijene u objektu / nepoznat ident
DECLARE @t TABLE (Poz int, Ident varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY, Popust decimal(8, 4), Od datetime, Do datetime);
INSERT INTO @t (Poz, Ident, Popust, Od, Do)
SELECT x.i.value('(Poz/text())[1]', 'int'), LTRIM(RTRIM(x.i.value('(Ident/text())[1]', 'varchar(16)'))),
       x.i.value('(Popust/text())[1]', 'decimal(8, 4)'), x.i.value('(Od/text())[1]', 'datetime'), x.i.value('(Do/text())[1]', 'datetime')
FROM @x.nodes('/r/i') x(i);
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT x.i.value('.', 'varchar(30)') FROM @wh.nodes('/r/i') x(i);

SELECT t.Poz, t.Ident, ISNULL(si.acName, '') AS Naziv, w.w AS Objekat,
       CASE WHEN si.acIdent IS NULL THEN 'nepoznat ident'
            WHEN p.acIdent IS NULL THEN 'nema cijene u objektu'
            WHEN p.anDiscount = t.Popust AND ISNULL(p.adDiscountBegin, '19000101') = t.Od AND ISNULL(p.adDiscountEnd, '19000101') = t.Do THEN 'bez promjene'
            ELSE 'izmjena' END                                     AS Stanje,
       p.anDiscount AS PopustStaro, t.Popust AS PopustNovo,
       p.adDiscountBegin AS OdStaro, t.Od AS OdNovo, p.adDiscountEnd AS DoStaro, t.Do AS DoNovo,
       p.anSalePrice AS MpSaPdv, p.anDiscountPrice AS CijenaPopustStaro,
       CONVERT(decimal(19, 2), p.anSalePrice * (1 - t.Popust / 100))  AS CijenaPopustNovo,
       p.anWSPrice2 AS Cijena3                                         -- Cijena 3: samo za prikaz, uvoz je nikad ne mijenja
FROM @t t
    CROSS JOIN @w w
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = t.Ident
    LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = t.Ident AND p.acWarehouse = w.w
ORDER BY t.Poz, w.w;
