SET NOCOUNT ON;
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);
SELECT
    CAST(0 AS bit)                                              AS Oznaci,
    s.acSubject                                                 AS Sifra,
    ISNULL(s.acName2, '')                                       AS Naziv,
    ISNULL(s.acName3, '')                                       AS Naziv2,
    s.acAddress                                                 AS Adresa,
    s.acPost                                                    AS Posta,
    s.acCountry                                                 AS Drzava,
    s.acCode                                                    AS PIB,
    s.acRegNo                                                   AS MaticniBroj,
    LTRIM(RTRIM(ISNULL(s.acPhone, '')))                         AS Telefon,
    LTRIM(RTRIM(ISNULL(s.acFax, '')))                           AS Fax,
    CASE WHEN s.acRetail = 'T' THEN 'DA' ELSE 'NE' END          AS Maloprodaja,
    CASE WHEN s.acStockInMinus = 'T' THEN 'DA' ELSE 'NE' END    AS RadUMinusu,
    CASE WHEN w.w IS NOT NULL THEN 'DA' ELSE '' END             AS UZalihama,
    ISNULL(z.Artikala, 0)                                       AS Artikala,
    ISNULL(z.Kolicina, CAST(0 AS float))                        AS Kolicina,
    ISNULL(z.Vrijednost, CAST(0 AS float))                      AS Vrijednost,
    ISNULL(s.acFiscalNo, '')                                    AS FiskalniBroj,
    ISNULL(s.acGLN, '')                                         AS GLN,
    ISNULL(s.acCostDrv, '')                                     AS NosilacTroska,
    s.anWarehouseCapacity                                       AS Kapacitet,
    CASE WHEN s.acActive = 'T' THEN 'DA' ELSE 'NE' END          AS Aktivan,
    CASE WHEN s.acWebShopSubject = 'T' THEN 'DA' ELSE 'NE' END  AS Webshop,
    LEFT(ISNULL(s.acNote, ''), 2000)                            AS Napomena,
    s.adTimeIns                                                 AS Unesen,
    s.adTimeChg                                                 AS Izmijenjen,
    UPPER(CONCAT(s.acSubject, ' ', s.acName2, ' ', s.acName3, ' ', s.acAddress, ' ', s.acPost, ' ', s.acCode, ' ', s.acRegNo)) AS Trazi
FROM dbo.tHE_SetSubj s
    LEFT JOIN @w w ON w.w = s.acSubject
    LEFT JOIN (SELECT st.acWarehouse, COUNT(*) AS Artikala, ROUND(SUM(CAST(st.anStock AS float)), 3) AS Kolicina,
                      ROUND(SUM(CAST(st.anValue AS float)), 2) AS Vrijednost
               FROM dbo.tHE_Stock st
               WHERE st.anStock <> 0
               GROUP BY st.acWarehouse) z ON z.acWarehouse = s.acSubject
WHERE s.acWarehouse = 'T' AND (@key IS NULL OR s.acSubject = @key)
ORDER BY s.acSubject;
