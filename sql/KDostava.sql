SET NOCOUNT ON;
-- Cer IT 4.21.0: Sifarnici - Nacini dostave (tHE_SetDelMet). ATENA = web prodavnica Datalaba (acATActive).
SELECT
    CAST(0 AS bit)                                              AS Oznaci,
    d.acDelivery                                                AS Sifra,
    ISNULL(d.acName, '')                                        AS Naziv,
    CASE ISNULL(d.acTransport, 'F') WHEN 'T' THEN 'DA' WHEN 'F' THEN 'NE' WHEN '' THEN 'NE' ELSE d.acTransport END AS Transport,
    CASE ISNULL(d.acATActive, 'F') WHEN 'T' THEN 'DA' WHEN 'F' THEN 'NE' WHEN '' THEN 'NE' ELSE d.acATActive END AS Atena,
    CASE WHEN d.acActive = 'T' THEN 'DA' ELSE 'NE' END          AS Aktivan,
    d.adTimeIns                                                 AS Unesen,
    ISNULL(ui.acSubject, '')                                    AS UnioKo,
    d.adTimeChg                                                 AS Izmijenjen,
    ISNULL(uc.acSubject, '')                                    AS IzmijenioKo,
    UPPER(CONCAT(d.acDelivery, ' ', d.acName))                  AS Trazi
FROM dbo.tHE_SetDelMet d
    OUTER APPLY (SELECT TOP 1 x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = d.anUserIns) ui
    OUTER APPLY (SELECT TOP 1 x.acSubject FROM dbo.tPA_User x WHERE x.anUserId = d.anUserChg) uc
WHERE (@key IS NULL OR d.acDelivery = @key)
ORDER BY d.acDelivery;
