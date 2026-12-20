SET NOCOUNT ON;
-- Cijene i akcije - stavke jednog dokumenta i stanje akcijskog popusta tih artikala SADA u objektu (tHE_SetItemPriceForWrh)
-- @izvor = 'N' nivelacija iz Pantheona (@key = acKey) ili 'C' dokument Cer IT-a (@id = dbo._CerIT_Akcije.anId)
DECLARE @danas date = CAST(GETDATE() AS date);
IF @izvor = 'N'
BEGIN
    DECLARE @obj varchar(30) = (SELECT TOP 1 LTRIM(RTRIM(CASE WHEN LTRIM(RTRIM(ISNULL(m.acReceiver, ''))) <> '' THEN m.acReceiver ELSE m.acIssuer END))
                                FROM dbo.tHE_Move m WHERE m.acKey = @key);
    SELECT
        CAST(0 AS bit)                                                 AS Oznaci,
        LTRIM(RTRIM(mi.acIdent)) + '|' + ISNULL(@obj, '') + '|' + CONVERT(varchar(12), mi.anNo) AS Kljuc,
        mi.anNo                                                        AS RedBr,
        mi.acIdent                                                     AS Ident,
        ISNULL(si.acName, mi.acName)                                   AS Naziv,
        ISNULL(si.acClassif, '')                                       AS Klasifikacija,
        ISNULL(@obj, '')                                               AS Objekat,
        cp.anWSPrice                                                   AS StaraCijena,      -- kao u prozoru nivelacije: stara / nova sa PDV
        cp.anRTPrice                                                   AS NovaCijena,
        cp.anBeatShareProcP                                            AS PromjenaProc,
        CAST(NULL AS decimal(8, 4))                                    AS PopustPrije,
        CAST(NULL AS datetime)                                         AS OdPrije,
        CAST(NULL AS datetime)                                         AS DoPrije,
        CAST(NULL AS decimal(8, 4))                                    AS PopustUpisan,
        CAST(NULL AS datetime)                                         AS OdUpisan,
        CAST(NULL AS datetime)                                         AS DoUpisan,
        CAST('' AS varchar(2))                                         AS IzmijenjenoPoslije,
        p.anDiscount                                                   AS PopustSada,
        p.adDiscountBegin                                              AS OdSada,
        p.adDiscountEnd                                                AS DoSada,
        CASE WHEN p.acIdent IS NULL THEN N'nema cijene u objektu'
             WHEN p.anDiscount = 0 THEN N''
             WHEN @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN N'važi'
             WHEN CAST(p.adDiscountEnd AS date) < @danas THEN N'istekao'
             WHEN CAST(p.adDiscountBegin AS date) > @danas THEN N'počinje ' + CONVERT(nvarchar(10), p.adDiscountBegin, 104)
             ELSE N'bez perioda' END                                    AS StanjePopusta,
        p.anSalePrice                                                  AS MpSaPdv,
        p.anDiscountPrice                                              AS SaPopustom,
        p.anWSPrice2                                                   AS Cijena3
    FROM dbo.tHE_MoveItem mi
        LEFT JOIN dbo.vHE_MoveItemChgPrice cp ON cp.acKey = mi.acKey AND cp.anNo = mi.anNo
        LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
        LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = mi.acIdent AND p.acWarehouse = @obj
    WHERE mi.acKey = @key
    ORDER BY mi.anNo;
END
ELSE IF OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL
BEGIN
    SELECT
        CAST(0 AS bit)                                                 AS Oznaci,
        LTRIM(RTRIM(s.acIdent)) + '|' + LTRIM(RTRIM(s.acObjekat)) + '|' + CONVERT(varchar(20), s.anId) AS Kljuc,
        CAST(ROW_NUMBER() OVER (ORDER BY s.anId) AS int)               AS RedBr,
        s.acIdent                                                      AS Ident,
        ISNULL(si.acName, '')                                          AS Naziv,
        ISNULL(si.acClassif, '')                                       AS Klasifikacija,
        s.acObjekat                                                    AS Objekat,
        CAST(NULL AS float)                                            AS StaraCijena,
        CAST(NULL AS float)                                            AS NovaCijena,
        CAST(NULL AS float)                                            AS PromjenaProc,
        s.anPopustPrije                                                AS PopustPrije,
        s.adOdPrije                                                    AS OdPrije,
        s.adDoPrije                                                    AS DoPrije,
        s.anPopust                                                     AS PopustUpisan,
        s.adOd                                                         AS OdUpisan,
        s.adDo                                                         AS DoUpisan,
        -- DA = kolona Akcijski popust je poslije ovog dokumenta mijenjana (u Pantheonu ili drugim dokumentom)
        CASE WHEN p.acIdent IS NULL THEN ''
             WHEN p.anDiscount = ISNULL(s.anPopust, 0)
              AND ISNULL(p.adDiscountBegin, '19000101') = ISNULL(s.adOd, '19000101')
              AND ISNULL(p.adDiscountEnd, '19000101') = ISNULL(s.adDo, '19000101') THEN '' ELSE 'DA' END AS IzmijenjenoPoslije,
        p.anDiscount                                                   AS PopustSada,
        p.adDiscountBegin                                              AS OdSada,
        p.adDiscountEnd                                                AS DoSada,
        CASE WHEN p.acIdent IS NULL THEN N'nema cijene u objektu'
             WHEN p.anDiscount = 0 THEN N''
             WHEN @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN N'važi'
             WHEN CAST(p.adDiscountEnd AS date) < @danas THEN N'istekao'
             WHEN CAST(p.adDiscountBegin AS date) > @danas THEN N'počinje ' + CONVERT(nvarchar(10), p.adDiscountBegin, 104)
             ELSE N'bez perioda' END                                    AS StanjePopusta,
        p.anSalePrice                                                  AS MpSaPdv,
        p.anDiscountPrice                                              AS SaPopustom,
        p.anWSPrice2                                                   AS Cijena3
    FROM dbo._CerIT_AkcijeStavke s
        LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = s.acIdent
        LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = s.acIdent AND p.acWarehouse = s.acObjekat
    WHERE s.anAkcija = @id
    ORDER BY s.anId;
END
