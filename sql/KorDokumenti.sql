SET NOCOUNT ON;
-- Dokumenti korisnika po nosiocu troska na stavkama. @key = anUserID, @god = godina (0 = sve godine).
-- Dokument se prikazuje JEDNOM (EXISTS nad stavkama), bez obzira na to koliko stavki ima sa tim nosiocem.
__NOSIOCI__
DECLARE @od datetime = CASE WHEN @god > 0 THEN DATEFROMPARTS(@god, 1, 1) END;
DECLARE @do datetime = CASE WHEN @god > 0 THEN DATEFROMPARTS(@god + 1, 1, 1) END;
IF OBJECT_ID('tempdb..#kd') IS NOT NULL DROP TABLE #kd;
CREATE TABLE #kd (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, d datetime, ti datetime);
IF EXISTS (SELECT 1 FROM @nt)
    INSERT INTO #kd (k, d, ti)
    SELECT TOP (10001) m.acKey, m.adDate, m.adTimeIns
    FROM dbo.tHE_Move m
    WHERE (@od IS NULL OR (m.adDate >= @od AND m.adDate < @do))
      AND EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi JOIN @nt n ON n.c = mi.acCostDrv WHERE mi.acKey = m.acKey)
    ORDER BY m.adDate DESC, m.adTimeIns DESC, m.acKey DESC;

SELECT
    m.acKey                                                        AS k,
    m.acKeyView                                                    AS Broj,
    m.acDocType                                                    AS Vrsta,
    ISNULL(dt.acName, '')                                          AS VrstaNaziv,
    m.adDate                                                       AS Datum,
    m.acReceiver                                                   AS Kupac,
    ISNULL(s.acName2, '')                                          AS KupacNaziv,
    m.acIssuer                                                     AS Objekat,
    m.anForPay                                                     AS ZaPlacanje,
    CAST(st.SaNosiocem AS varchar(10)) + ' / ' + CAST(st.Stavki AS varchar(10)) AS Stavke
FROM #kd kd
    JOIN dbo.tHE_Move m ON m.acKey = kd.k
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = m.acReceiver
    OUTER APPLY (SELECT COUNT(*) AS Stavki, SUM(CASE WHEN n.c IS NOT NULL THEN 1 ELSE 0 END) AS SaNosiocem
                 FROM dbo.tHE_MoveItem mi LEFT JOIN @nt n ON n.c = mi.acCostDrv
                 WHERE mi.acKey = m.acKey) st
ORDER BY kd.d DESC, kd.ti DESC, kd.k DESC;

SELECT (SELECT STRING_AGG(CAST(c AS varchar(max)), ', ') WITHIN GROUP (ORDER BY c) FROM @nt) AS Nosioci,
       (SELECT COUNT(*) FROM @nt) AS NosiocaBroj, @ntPo AS NosiociPo, ISNULL(@kIme, '') AS Ime;
DROP TABLE #kd;
