SET NOCOUNT ON;
-- Objekti (skladista) u kojima postoje cijene, sa brojem artikala - za filter i uvoz akcija
SELECT p.acWarehouse AS Objekat, COUNT(*) AS Artikala
FROM dbo.tHE_SetItemPriceForWrh p
GROUP BY p.acWarehouse
ORDER BY p.acWarehouse;
