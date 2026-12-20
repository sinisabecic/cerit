SET NOCOUNT ON;
SELECT
    m.acKey                                                        AS Kljuc,
    ISNULL(m.acKeyView, m.acKey)                                   AS Broj,
    m.acDocType                                                    AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    m.adDate                                                       AS Datum,
    m.adDateInv                                                    AS DatumFakture,
    m.acReceiver                                                   AS Kupac,
    s.acName2                                                      AS KupacNaziv,
    m.acIssuer                                                     AS Objekat,
    m.anForPay                                                     AS ZaPlacanje,
    CASE WHEN m.acPosted = 'T' THEN 'DA' ELSE '' END               AS Proknjizen,
    CASE WHEN ISNULL(m.acFiskPrintNo, '') <> '' THEN 'DA' ELSE '' END AS Fiskalizovan,
    u.acUserId                                                     AS OdgovornaOsoba,
    u.acSubject                                                    AS OdgovornaOsobaIme,
    -- isto kao u OpDocFind.sql: Prenos (naziv sadrzi PRENOS), Nivelacija, Popis
    CASE WHEN UPPER(dt.acName) LIKE '%PRENOS%' THEN 'Prenos'
         WHEN UPPER(dt.acName) LIKE '%PROMJEN%CIJEN%' OR UPPER(dt.acName) LIKE '%PROMEN%CEN%' OR UPPER(dt.acName) LIKE '%NIVELAC%' THEN 'Nivelacija'
         WHEN UPPER(dt.acName) LIKE '%INVENTAR%' OR UPPER(dt.acName) LIKE '%POPIS%' THEN 'Popis' ELSE '' END AS Tip,
    m.acDept                                                       AS Odjeljenje,
    m.adDateDoc1                                                   AS OnlineOd,
    m.adDateDoc2                                                   AS OnlineDo,
    m.acVerifyStatus                                               AS StatusNiv,
    ISNULL(m.acDoc1, '')                                           AS ZapisnikBr,
    ISNULL(m.acDoc2, '')                                           AS PopisBr,
    ISNULL(sk.acName2, '')                                         AS ObjekatNaziv,
    ISNULL(rf.acUserId, '')                                        AS Referent,
    ISNULL(rf.acSubject, '')                                       AS ReferentIme,
    ISNULL(CAST(m.acNote AS nvarchar(max)), N'')                   AS Napomena
FROM dbo.tHE_Move m
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = m.acReceiver
    OUTER APPLY (SELECT TOP 1 x.acUserId, x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = m.anClerk) u
    OUTER APPLY (SELECT TOP 1 x.acUserId, x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = m.anNoteClerk) rf
    LEFT JOIN dbo.tHE_SetSubj sk ON sk.acSubject = m.acIssuer
WHERE m.acKey = @key;

SELECT
    CAST(1 AS bit)          AS Oznaci,
    mi.anQId                AS Id,
    mi.anNo                 AS RedBr,
    mi.acIdent              AS Ident,
    mi.acName               AS Naziv,
    mi.anQty                AS Kolicina,
    mi.acUM                 AS JM,
    mi.acCostDrv            AS Nosilac,
    cd.acName               AS NosilacNaziv,
    mi.acDept               AS Odjeljenje,
    -- nivelacija (promjena cijene): kolone kao u Pantheonu (view vHE_MoveItemChgPrice)
    cp.anWSPrice                                                           AS StaraSaPDV,
    cp.anRTPrice                                                           AS NovaSaPDV,
    cp.anRebate                                                            AS RazlikaSaPDV,
    cp.anBeatShareProcP                                                    AS ProcSaPDV,
    cp.anMargin                                                            AS MarzaSaPDV,
    cp.anSalePrice                                                         AS StaraBezPDV,
    cp.anRTPriceP                                                          AS NovaBezPDV,
    cp.anDiffPriceRT                                                       AS RazlikaBezPDV,
    cp.anProcDiffRT                                                        AS ProcBezPDV,
    cp.anMarginRT                                                          AS MarzaBezPDV,
    -- popis (inventar): kolone kao u Pantheonu
    CAST(mi.anQty AS float)                                                AS Inventar,
    CAST(ISNULL(mi.anStockQty, 0) AS float)                                AS Stanje,
    CAST(mi.anQty - ISNULL(mi.anStockQty, 0) AS float)                     AS Razlika,
    CAST(mi.anStockPrice AS float)                                         AS CijenaVrij,
    CAST(mi.anSalePrice AS float)                                          AS ProdajnaC,
    CAST(mi.anRTPrice AS float)                                            AS MPC,
    CAST(ISNULL(mi.anStockValue, 0) AS float)                              AS VrijSkl,
    CAST(ISNULL(mi.anReserved, 0) AS float)                                AS Rezerv,
    CAST(ISNULL(mi.anStockQty, 0) - ISNULL(mi.anReserved, 0) AS float)     AS Slobodne
FROM dbo.tHE_MoveItem mi
    LEFT JOIN dbo.vHE_MoveItemChgPrice cp ON cp.acKey = mi.acKey AND cp.anNo = mi.anNo
    LEFT JOIN dbo.tHE_CostDrv cd ON cd.acCostDrv = mi.acCostDrv
WHERE mi.acKey = @key
ORDER BY mi.anNo;
