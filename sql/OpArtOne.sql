SET NOCOUNT ON;
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
-- objekti u zbiru zaliha (Artikli - Zaliha iz objekata, 3.41.0); @zsve = 1: svi
DECLARE @wz TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @wz (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @sklz.nodes('/r/i') x(i);

SELECT si.acIdent, si.acName, si.acClassif, si.acUM, si.acSupplier, si.acCode, si.acActive, si.acWebShopItem,
       si.adTimeIns, si.adTimeChg, si.acDescr, si.acDescrRTF, si.acTechProcedure, si.acTechProcedureRTF,
       si.acFieldSA, si.acFieldSB, si.acFieldSC, si.acFieldSD, si.acFieldSE,
       si.acFieldSF, si.acFieldSG, si.acFieldSH, si.acFieldSI, si.acFieldSJ, si.acPicture,
       ISNULL(ui.acUserId, '') AS UserIns, ISNULL(ui.acSubject, '') AS UserInsName,
       ISNULL(uc.acUserId, '') AS UserChg, ISNULL(uc.acSubject, '') AS UserChgName
FROM dbo.tHE_SetItem si
    OUTER APPLY (SELECT TOP 1 x.acUserId, x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = si.anUserIns) ui
    OUTER APPLY (SELECT TOP 1 x.acUserId, x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = si.anUserChg) uc
WHERE si.acIdent = @id;

SELECT b.acCode AS Barkod FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acIdent = @id ORDER BY b.acCode;

SELECT a.anQid AS Id, a.acName AS Naziv, ISNULL(a.acNote, '') AS Napomena,
       ISNULL(CAST(v.acValue AS nvarchar(max)), N'') AS Vrijednost
FROM dbo._atributi_sifarnik a
    OUTER APPLY (SELECT TOP 1 x.acValue FROM dbo._atributi_identi x
                 WHERE x.acIdent = @id AND x.anQidAtributa = a.anQid ORDER BY x.anQid) v
ORDER BY a.acName;

SELECT s.acWarehouse AS Skladiste, ss.acName2 AS NazivSkladista,
       s.anMinStock AS MinZaliha, s.anOptStock AS OptZaliha, s.anMaxStock AS MaksZaliha,
       s.anStock AS Zaliha, s.anValue AS Vrijednost, s.anReserved AS Rezervisano,
       s.anStock - s.anReserved AS Preostala, s.anLastPrice AS ZadnjaCijena,
       CASE WHEN @zsve = 1 OR s.acWarehouse IN (SELECT w FROM @wz) THEN 'DA' ELSE '' END AS UZbiru,
       CASE WHEN @zsve = 1 OR s.acWarehouse IN (SELECT w FROM @wz) THEN 'on' ELSE '' END AS Boja
FROM dbo.tHE_Stock s
    LEFT JOIN dbo.tHE_SetSubj ss ON ss.acSubject = s.acWarehouse
WHERE s.acIdent = @id
ORDER BY s.acWarehouse;

-- kalkulacija: kupovina i prodaja iz sifarnika identa
SELECT si.anPriceSupp, si.acPurchCurr, si.anRebate, si.anBuyRebate2, si.anBuyRebate3, si.anPrice, si.acVATCodeReceive, si.anVATReceive,
       si.anTransport, si.anDuty, si.anDirectCost, si.anFixPriceDiff, si.anBuyPrice, si.anProdPrice,
       si.acCurrency, si.acFormula, si.acFormulaRT, si.acVATCode, si.anVAT, si.anExcise, si.anSalePrice, si.anMinMargin, si.anMaxRebate,
       si.anDiscount, si.anDiscountPrice, si.anDiscountPriceRT, si.adDiscountBegin, si.adDiscountEnd,
       si.anRTPrice, si.anRTPriceP, si.anWSPrice, si.anWSPriceP, si.anWSPrice2, si.anWSPrice2P, si.anPrStPrice, si.anPrStPriceP
FROM dbo.tHE_SetItem si
WHERE si.acIdent = @id;

-- kalkulacija: cijene po skladistima (tHE_SetItemPriceForWrh spojena sa sifarnikom identa)
SELECT p.acWarehouse AS Skladiste, p.acFormula AS Formula, p.acCurrency AS Valuta,
       CAST(p.anSalePrice AS float) AS SaPDV, p.anRTPriceP AS MarzaBez, p.anRTPrice AS BezPDV, CAST(p.anBuyPrice AS float) AS NabCijena,
       p.anWSPriceP AS MinMarza, p.anWSPrice AS MinCijena, p.anWSPrice2P AS Marza3, p.anWSPrice2 AS Cijena3,
       p.anPrStPriceP AS SastMarza, p.anPrStPrice AS SastCijena,
       CAST(p.anDiscount AS float) AS Popust, p.adDiscountBegin AS AkcijaOd, p.adDiscountEnd AS AkcijaDo,
       CAST(p.anDiscountPrice AS float) AS AkcCijena, CAST(p.anDiscountPriceRT AS float) AS AkcMP,
       CASE WHEN (p.anDiscount <> 0 OR p.anDiscountPrice > 0 OR p.anDiscountPriceRT > 0)
                 AND (p.adDiscountBegin IS NULL OR p.adDiscountBegin < DATEADD(DAY, 1, CAST(GETDATE() AS date)))
                 AND (p.adDiscountEnd IS NULL OR p.adDiscountEnd >= CAST(GETDATE() AS date)) THEN 'DA' ELSE '' END AS AkcijaSada,
       CASE WHEN (p.anDiscount <> 0 OR p.anDiscountPrice > 0 OR p.anDiscountPriceRT > 0)
                 AND (p.adDiscountBegin IS NULL OR p.adDiscountBegin < DATEADD(DAY, 1, CAST(GETDATE() AS date)))
                 AND (p.adDiscountEnd IS NULL OR p.adDiscountEnd >= CAST(GETDATE() AS date)) THEN 'on' ELSE '' END AS Boja,
       CASE WHEN p.acWarehouse IN (SELECT w FROM @w) THEN 'DA' ELSE '' END AS UZbiru,
       p.adTimeChg AS Izmijenjeno, ISNULL(uc.acUserId, '') AS Izmijenio
FROM dbo.tHE_SetItemPriceForWrh p
    INNER JOIN dbo.tHE_SetItem si ON si.acIdent = p.acIdent
    OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = p.anUserChg) uc
WHERE p.acIdent = @id
ORDER BY p.acWarehouse;
