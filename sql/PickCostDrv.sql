SELECT TOP 300
    c.acCostDrv             AS Sifra,
    c.acName                AS Naziv,
    c.acClassif             AS Klasifikacija,
    c.acStatus              AS Status,
    c.acDept                AS Odjeljenje
FROM dbo.tHE_CostDrv c
WHERE (@q IS NULL OR c.acCostDrv LIKE @q OR c.acName LIKE @q)
ORDER BY c.acCostDrv;
