SET NOCOUNT ON;
-- Cer IT 4.21.0: gdje se nacin dostave koristi (samo citanje) - prozor stavke, kartica Koriscenje
SELECT (SELECT COUNT(*) FROM dbo.tHE_Move m WHERE m.acDelivery = @key)                                  AS Dokumenata,
       (SELECT MAX(m.adDate) FROM dbo.tHE_Move m WHERE m.acDelivery = @key)                             AS ZadnjiDok,
       (SELECT COUNT(*) FROM dbo.tHE_Order o WHERE o.acDelivery = @key)                                 AS Narudzbi,
       (SELECT MAX(o.adDate) FROM dbo.tHE_Order o WHERE o.acDelivery = @key)                            AS ZadnjaNar,
       (SELECT COUNT(*) FROM dbo.tHE_SetSubj s WHERE s.acDelivery = @key AND s.acBuyer = 'T')           AS Kupaca,
       (SELECT COUNT(*) FROM dbo.tHE_SetSubj s WHERE s.acSuppDelivery = @key AND s.acSupplier = 'T')    AS Dobavljaca;
