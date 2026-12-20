SET NOCOUNT ON;
SELECT
    o.acKey                                                        AS Kljuc,
    ISNULL(o.acKeyView, o.acKey)                                   AS Broj,
    o.acDocType                                                    AS Vrsta,
    dt.acName                                                      AS VrstaNaziv,
    o.adDate                                                       AS Datum,
    o.acReceiver                                                   AS Kupac,
    s.acName2                                                      AS KupacNaziv,
    o.acConsignee                                                  AS Primalac,
    s2.acName2                                                     AS PrimalacNaziv,
    o.acWarehouse                                                  AS Skladiste,
    o.anForPay                                                     AS ZaPlacanje,
    o.acStatus                                                     AS Status,
    CASE WHEN o.acFinished = 'T' THEN 'DA' ELSE '' END             AS Zavrsena,
    u.acUserId                                                     AS OdgovornaOsoba
FROM dbo.tHE_Order o
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = o.acDocType
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = o.acReceiver
    LEFT JOIN dbo.tHE_SetSubj s2 ON s2.acSubject = o.acConsignee
    OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = o.anClerk) u
WHERE o.acKey = @key;

SELECT
    CAST(1 AS bit)          AS Oznaci,
    oi.anQId                AS Id,
    oi.anNo                 AS RedBr,
    oi.acIdent              AS Ident,
    oi.acName               AS Naziv,
    oi.anQty                AS Kolicina,
    oi.acUM                 AS JM,
    oi.anPrice              AS Cijena,
    oi.acCostDrv            AS Nosilac,
    cd.acName               AS NosilacNaziv
FROM dbo.tHE_OrderItem oi
    LEFT JOIN dbo.tHE_CostDrv cd ON cd.acCostDrv = oi.acCostDrv
WHERE oi.acKey = @key
ORDER BY oi.anNo;
