SET NOCOUNT ON;
-- Cijene i akcije po objektima (tHE_SetItemPriceForWrh, ~1,3 mil. redova; kljuc acIdent + acWarehouse). Najvise @top + 1 redova.
-- @ids  = XML lista tacnih identa (prazno = svi); @idpat = obrazac sa % (LIKE); @naziv = naziv artikla sadrzi (LIKE)
-- @wh   = XML lista objekata (prazno = svi)
-- @rab  = 0 svi, 1 zakljucan (tHE_SetItem.anMaxRebate = 0), 2 otkljucan (-1), 3 ogranicen rabat (> 0)
-- @kor  = korisnik koji je cijenu unio ili zadnji mijenjao (korisnicko ime ili ime i prezime; LIKE)
-- @pop  = 0 svi, 1 sa popustom (anDiscount <> 0), 2 popust vazi danas, 3 bez popusta
-- @od / @do = pocetak popusta (adDiscountBegin) od @od, kraj popusta (adDiscountEnd) do @do (ukljucujuci taj dan)
DECLARE @tIds TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tIds (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @nIds int = (SELECT COUNT(*) FROM @tIds);
DECLARE @tWh TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tWh (w) SELECT DISTINCT x.i.value('.', 'varchar(30)') FROM @wh.nodes('/r/i') x(i);
DECLARE @nWh int = (SELECT COUNT(*) FROM @tWh);
DECLARE @uu TABLE (u int PRIMARY KEY);
IF @kor IS NOT NULL
    INSERT INTO @uu (u)
    SELECT x.anUserId FROM dbo.tPA_User x
    WHERE x.acUserId COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI
    UNION
    SELECT c.anUserID FROM dbo.tHE_SetSubjContact c
    WHERE c.anUserID IS NOT NULL
      AND ((LTRIM(RTRIM(c.acName)) + N' ' + LTRIM(RTRIM(c.acSurname))) COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI
           OR (LTRIM(RTRIM(c.acSurname)) + N' ' + LTRIM(RTRIM(c.acName))) COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI);
DECLARE @danas date = CAST(GETDATE() AS date);

SELECT TOP (@top + 1)
    CAST(0 AS bit)                                                 AS Oznaci,
    p.acIdent + '|' + p.acWarehouse                                AS Kljuc,
    p.acIdent                                                      AS Ident,
    si.acName                                                      AS Naziv,
    p.acWarehouse                                                  AS Objekat,
    CASE WHEN si.anMaxRebate = -1 THEN 'otključan' WHEN si.anMaxRebate = 0 THEN 'zaključan'
         ELSE 'ograničen ' + CONVERT(varchar(20), CONVERT(decimal(18, 2), si.anMaxRebate)) END AS Rabat,
    p.anDiscount                                                   AS Popust,
    p.adDiscountBegin                                              AS PopustOd,
    p.adDiscountEnd                                                AS PopustDo,
    CASE WHEN p.anDiscount <> 0 AND @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN 'DA' ELSE '' END AS VaziDanas,
    p.anSalePrice                                                  AS MpSaPdv,
    p.anDiscountPrice                                              AS CijenaPopust,
    p.anRTPrice                                                    AS MpBezPdv,
    p.anDiscountPriceRT                                            AS CijenaPopustRT,
    p.anWSPrice                                                    AS Vp,
    p.anPrStPrice                                                  AS StaraCijena,
    p.adTimeChg                                                    AS Izmijenjen,
    ISNULL(uc.acUserId, '')                                        AS Izmijenio,
    -- ostale kolone tabele (kvacica Sve kolone)
    p.anRTPriceP                                                   AS MpProc,
    p.anWSPriceP                                                   AS VpProc,
    p.anWSPrice2                                                   AS Vp2,
    p.anWSPrice2P                                                  AS Vp2Proc,
    p.anPrStPriceP                                                 AS StaraProc,
    p.anBuyPrice                                                   AS Nabavna,
    p.acFormula                                                    AS Formula,
    p.acCurrency                                                   AS Valuta,
    p.adTimeIns                                                    AS Unesen,
    ISNULL(ui.acUserId, '')                                        AS Unio,
    p.anQId                                                        AS QId,
    si.anMaxRebate                                                 AS MaxRabat
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN dbo.tHE_SetItem si ON si.acIdent = p.acIdent
    OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = p.anUserChg) uc
    OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = p.anUserIns) ui
WHERE (@nIds = 0 OR p.acIdent IN (SELECT i FROM @tIds))
  AND (@idpat IS NULL OR p.acIdent LIKE @idpat)
  AND (@naziv IS NULL OR si.acName LIKE @naziv)
  AND (@nWh = 0 OR p.acWarehouse IN (SELECT w FROM @tWh))
  AND (@rab = 0 OR (@rab = 1 AND si.anMaxRebate = 0) OR (@rab = 2 AND si.anMaxRebate = -1) OR (@rab = 3 AND si.anMaxRebate > 0))
  AND (@kor IS NULL OR p.anUserChg IN (SELECT u FROM @uu) OR p.anUserIns IN (SELECT u FROM @uu))
  AND (@pop = 0
       OR (@pop = 1 AND p.anDiscount <> 0)
       OR (@pop = 2 AND p.anDiscount <> 0 AND @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date))
       OR (@pop = 3 AND p.anDiscount = 0))
  AND (@od IS NULL OR p.adDiscountBegin >= @od)
  AND (@do IS NULL OR p.adDiscountEnd < DATEADD(day, 1, @do))
ORDER BY p.acIdent, p.acWarehouse
OPTION (RECOMPILE);
