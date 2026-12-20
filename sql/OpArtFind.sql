SET NOCOUNT ON;
-- objekti (skladista) za cijene u objektima (Podesavanja - Objekti za zalihe)
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
-- objekti cije se zalihe sabiraju u koloni Zaliha (Artikli - Zaliha iz objekata, 3.41.0); @zsve = 1: svi objekti
DECLARE @wz TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @wz (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @sklz.nodes('/r/i') x(i);

SELECT
    CAST(0 AS bit)                                                 AS Oznaci,
    si.acIdent                                                     AS Ident,
    si.acName                                                      AS Naziv,
    si.acClassif                                                   AS Klasifikacija,
    si.acFieldSA                                                   AS Proizvodjac,
    ISNULL(br.acValue, N'')                                        AS Brend,
    CASE WHEN si.acWebShopItem = 'T' THEN 'DA' ELSE 'NE' END       AS Webshop,
    CASE WHEN si.acWebShopItem = 'T' THEN 'on' ELSE '' END         AS Boja,
    CASE WHEN si.acShowAtena = 'T' THEN 'DA' ELSE 'NE' END         AS Atena,
    ISNULL(ot.acValue, N'')                                        AS Outlet,
    ISNULL(atk.acValue, N'')                                       AS Akcija,
    CASE WHEN si.anMaxRebate = -1 THEN 'otključana'
         WHEN si.anMaxRebate = 0  THEN 'zaključana'
         ELSE CONVERT(varchar(20), si.anMaxRebate) END             AS Cijena,
    CASE WHEN si.acActive = 'T' THEN 'DA' ELSE 'NE' END            AS Aktivan,
    ISNULL(z.Zaliha, 0)                                            AS Zaliha,
    -- cijena u objektima (poslije nivelacija); ako objekat nema svoju cijenu - cijena iz sifarnika.
    -- Cer IT 3.33.0: aktivni akcijski popust (anDiscount > 0, adDiscountEnd danas ili kasnije) umanjuje cijenu; redovna je StaraCijena
    CASE WHEN ac.Popust IS NULL THEN ac.RedSa ELSE ROUND(ac.RedSa * (1 - ac.Popust / 100), 2) END   AS OsnovnaCijena,      -- cijena SA PDV
    CASE WHEN ac.Popust IS NULL THEN ac.RedBez ELSE ROUND(ac.RedBez * (1 - ac.Popust / 100), 4) END AS CijenaBezPDV,       -- cijena BEZ PDV
    CASE WHEN ac.Popust IS NULL THEN NULL ELSE ac.RedSa END       AS StaraCijena,
    CASE WHEN ac.Popust IS NULL THEN NULL ELSE ac.RedBez END      AS StaraCijenaBez,
    CAST(ac.Popust AS decimal(9, 2))                               AS AkcPopust,
    ac.Do                                                          AS AkcDo,
    CASE WHEN ac.Popust IS NULL THEN '' ELSE 'on' END              AS AkcBoja,
    CASE WHEN ac.Popust IS NULL THEN NULL
         ELSE N'Akcijski popust ' + REPLACE(REPLACE(CONVERT(varchar(30), CAST(ac.Popust AS decimal(9, 2))), '.00', ''), '.', ',') + N' %'
              + N'  ·  traje do ' + CONVERT(varchar(10), ac.Do, 104)
              + CASE WHEN ac.Dana <= 0 THEN N' (danas je zadnji dan)'
                     WHEN ac.Dana % 10 = 1 AND ac.Dana % 100 <> 11 THEN N' (još ' + CONVERT(varchar(10), ac.Dana) + N' dan)'
                     ELSE N' (još ' + CONVERT(varchar(10), ac.Dana) + N' dana)' END
              + CASE WHEN ac.ObjAkc IS NOT NULL AND ac.ObjAkc < ac.ObjUk
                     THEN N'  ·  u ' + CONVERT(varchar(10), ac.ObjAkc) + N' od ' + CONVERT(varchar(10), ac.ObjUk) + N' objekata' ELSE N'' END
              + N'  ·  redovna cijena ' + CONVERT(varchar(30), CAST(ac.RedSa AS decimal(19, 2)))
    END                                                            AS AkcInfo,
    CASE WHEN pw.Razlicitih > 1 THEN 'DA' ELSE '' END              AS CijeneRazlicite,
    si.anSalePrice                                                 AS CijenaSifSa,
    si.anRTPrice                                                   AS CijenaSifBez,
    -- 3.49.0: marza % prodajne cijene bez PDV (anRTPriceP, kao u Pantheonu: Kalkulacija - Prodajna bez PDV - Marza %) -
    -- iz objekata (uz cijenu koja je u najvise objekata), bez cijene u objektima iz sifarnika artikla
    CAST(ISNULL(pw.Marza, si.anRTPriceP) AS decimal(19, 2))        AS Marza,
    si.adTimeIns                                                   AS Unesen,
    si.acSupplier                                                  AS Dobavljac,
    si.acCode                                                      AS SifraDob,
    ISNULL(bc.acCode, '')                                          AS Barkod,
    si.anDimWidth                                                  AS Sirina,
    si.anDimDepth                                                  AS Dubina,
    si.anDimHeight                                                 AS Visina,
    si.anDimWeight                                                 AS NetoTezina,
    si.anDimWeightBrutto                                           AS BrutoTezina,
    si.acUM                                                        AS JM,
    si.acUMDim2                                                    AS JMPojed,
    si.anUMToUM2                                                   AS KolPak,
    si.acUM2                                                       AS JMZbirna,
    si.acFieldSB                                                   AS Uvoznik,
    si.acFieldSC                                                   AS ZemljaPorijekla,
    si.acFieldSD                                                   AS Sastav,
    CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS int)               AS SlikaB__EXTRA__
FROM dbo.tHE_SetItem si
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha
               FROM dbo.tHE_Stock s
               WHERE @zsve = 1 OR s.acWarehouse IN (SELECT w FROM @wz)
               GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(100))) AS acValue
               FROM dbo._atributi_identi ai
                   JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Outlet'
               GROUP BY ai.acIdent) ot ON ot.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(100))) AS acValue      -- 3.62.0: atribut Akcija (DA / NE)
               FROM dbo._atributi_identi ai
                   JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Akcija'
               GROUP BY ai.acIdent) atk ON atk.acIdent = si.acIdent
    LEFT JOIN (SELECT ai.acIdent, MAX(CAST(ai.acValue AS nvarchar(200))) AS acValue
               FROM dbo._atributi_identi ai
                   JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
               WHERE a.acName = 'Brend'
               GROUP BY ai.acIdent) br ON br.acIdent = si.acIdent
    LEFT JOIN (SELECT b.acIdent, MIN(b.acCode) AS acCode
               FROM dbo.tHE_SetItemExtItemSubj b
               GROUP BY b.acIdent) bc ON bc.acIdent = si.acIdent
    LEFT JOIN (SELECT x.acIdent, x.anSalePrice AS CijenaSa, x.anRTPrice AS CijenaBez, x.Razlicitih, x.ObjUk, x.Marza
               FROM (SELECT p.acIdent, p.anSalePrice, p.anRTPrice, MAX(p.anRTPriceP) AS Marza,
                            ROW_NUMBER() OVER (PARTITION BY p.acIdent ORDER BY COUNT(*) DESC, p.anSalePrice DESC) AS rn,
                            COUNT(*) OVER (PARTITION BY p.acIdent) AS Razlicitih,
                            SUM(COUNT(*)) OVER (PARTITION BY p.acIdent) AS ObjUk
                     FROM dbo.tHE_SetItemPriceForWrh p
                     WHERE p.acWarehouse IN (SELECT w FROM @w) AND p.anSalePrice <> 0
                     GROUP BY p.acIdent, p.anSalePrice, p.anRTPrice) x
               WHERE x.rn = 1) pw ON pw.acIdent = si.acIdent
    -- aktivni akcijski popust u objektima (3.33.0): popust > 0, kraj (adDiscountEnd) danas ili kasnije, pocetak prosao (ili prazan);
    -- vise razlicitih: onaj koji je u najvise objekata
    LEFT JOIN (SELECT y.acIdent, y.Popust, y.Do, y.Objekata
               FROM (SELECT p.acIdent, CAST(p.anDiscount AS decimal(9, 4)) AS Popust, CAST(p.adDiscountEnd AS date) AS Do, COUNT(*) AS Objekata,
                            ROW_NUMBER() OVER (PARTITION BY p.acIdent
                                               ORDER BY COUNT(*) DESC, CAST(p.anDiscount AS decimal(9, 4)) DESC, CAST(p.adDiscountEnd AS date) DESC) AS rn
                     FROM dbo.tHE_SetItemPriceForWrh p
                     WHERE p.acWarehouse IN (SELECT w FROM @w) AND p.anSalePrice <> 0
                       AND p.anDiscount > 0 AND p.anDiscount < 100
                       AND p.adDiscountEnd IS NOT NULL AND CAST(p.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                       AND (p.adDiscountBegin IS NULL OR CAST(p.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                     GROUP BY p.acIdent, CAST(p.anDiscount AS decimal(9, 4)), CAST(p.adDiscountEnd AS date)) y
               WHERE y.rn = 1) ak ON ak.acIdent = si.acIdent
    -- redovna cijena i popust koji vazi: iz objekata, a bez cijena u objektima iz sifarnika artikla
    OUTER APPLY (SELECT r.RedSa, r.RedBez, r.Popust, r.Do, DATEDIFF(DAY, CAST(GETDATE() AS date), r.Do) AS Dana, r.ObjAkc, r.ObjUk
                 FROM (SELECT ISNULL(pw.CijenaSa, si.anSalePrice) AS RedSa, ISNULL(pw.CijenaBez, si.anRTPrice) AS RedBez,
                              CASE WHEN pw.acIdent IS NOT NULL THEN ak.Popust
                                   WHEN si.anDiscount > 0 AND si.anDiscount < 100 AND si.adDiscountEnd IS NOT NULL
                                        AND CAST(si.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                                        AND (si.adDiscountBegin IS NULL OR CAST(si.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                                   THEN CAST(si.anDiscount AS decimal(9, 4)) END AS Popust,
                              CASE WHEN pw.acIdent IS NOT NULL THEN ak.Do
                                   WHEN si.anDiscount > 0 AND si.anDiscount < 100 AND si.adDiscountEnd IS NOT NULL
                                        AND CAST(si.adDiscountEnd AS date) >= CAST(GETDATE() AS date)
                                        AND (si.adDiscountBegin IS NULL OR CAST(si.adDiscountBegin AS date) <= CAST(GETDATE() AS date))
                                   THEN CAST(si.adDiscountEnd AS date) END AS Do,
                              CASE WHEN pw.acIdent IS NOT NULL THEN ak.Objekata END AS ObjAkc,
                              pw.ObjUk) r) ac
WHERE (@q IS NULL OR si.acIdent LIKE @q OR si.acName LIKE @q OR si.acCode LIKE @q
       OR EXISTS (SELECT 1 FROM dbo.tHE_SetItemExtItemSubj b WHERE b.acIdent = si.acIdent AND b.acCode LIKE @q))
  AND (@ncl = 0
       OR si.acClassif IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @clp.nodes('/r/i') y(i) WHERE si.acClassif LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(60)')))))
  AND (@pr IS NULL OR si.acFieldSA LIKE @pr)
  AND (@br IS NULL OR br.acValue LIKE @br)
  AND (@web = 0 OR (@web = 1 AND si.acWebShopItem = 'T') OR (@web = 2 AND ISNULL(si.acWebShopItem, '') <> 'T'))
  AND (@akt = 0 OR (@akt = 1 AND si.acActive = 'T') OR (@akt = 2 AND ISNULL(si.acActive, '') <> 'T'))
  AND (@zal = 0 OR (@zal = 1 AND ISNULL(z.Zaliha, 0) > 0) OR (@zal = 2 AND ISNULL(z.Zaliha, 0) <= 0))
  -- cijena: 1 = zakljucana (maks. rabat 0), 2 = otkljucana (-1), 3 = ogranicen rabat (> 0)
  AND (@zak = 0 OR (@zak = 1 AND si.anMaxRebate = 0) OR (@zak = 2 AND si.anMaxRebate = -1) OR (@zak = 3 AND si.anMaxRebate > 0))
  AND (@nids = 0
       OR si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i))
       OR EXISTS (SELECT 1 FROM @idpat.nodes('/r/i') y(i) WHERE si.acIdent LIKE LTRIM(RTRIM(y.i.value('.', 'varchar(100)')))))
ORDER BY si.acIdent
OPTION (RECOMPILE);
