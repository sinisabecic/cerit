SET NOCOUNT ON;
SELECT
    CAST(0 AS bit)                                              AS Oznaci,
    s.acSubject                                                 AS Sifra,
    ISNULL(s.acName2, '')                                       AS Naziv,
    ISNULL(s.acName3, '')                                       AS Naziv2,
    s.acAddress                                                 AS Adresa,
    s.acPost                                                    AS Posta,
    s.acCountry                                                 AS Drzava,
    s.acCode                                                    AS PIB,
    s.acVATCodePrefix                                           AS PDVPrefiks,
    s.acRegNo                                                   AS MaticniBroj,
    LTRIM(RTRIM(ISNULL(s.acPhone, '')))                         AS Telefon,
    LTRIM(RTRIM(ISNULL(s.acFax, '')))                           AS Fax,
    ISNULL(s.acHTTPPath, '')                                    AS Web,
    s.anDaysForPayment                                          AS DaniPlacanja,
    s.anLimit                                                   AS Limit,
    s.anRebate                                                  AS Rabat,
    s.anMaxRebate                                               AS MaksRabat,
    s.acCurrency                                                AS Valuta,
    s.acPayMethod                                               AS NacinPlacanja,
    ISNULL(s.acPriceRate, '')                                   AS CjenovniRazred,
    ISNULL(u.acSubject, '')                                     AS Komercijalista,
    CASE WHEN s.acNaturalPerson = 'T' THEN 'DA' ELSE 'NE' END   AS FizickoLice,
    CASE WHEN s.acSupplier = 'T' THEN 'DA' ELSE 'NE' END        AS Dobavljac,
    CASE WHEN s.acActive = 'T' THEN 'DA' ELSE 'NE' END          AS Aktivan,
    CASE WHEN s.acWebShopSubject = 'T' THEN 'DA' ELSE 'NE' END  AS Webshop,
    LEFT(ISNULL(s.acNote, ''), 2000)                            AS Napomena,
    s.adTimeIns                                                 AS Unesen,
    s.adTimeChg                                                 AS Izmijenjen,
    UPPER(CONCAT(s.acSubject, ' ', s.acName2, ' ', s.acName3, ' ', s.acAddress, ' ', s.acPost, ' ', s.acCode, ' ', s.acRegNo, ' ', s.acPhone)) AS Trazi
FROM dbo.tHE_SetSubj s
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = s.anClerk
WHERE s.acBuyer = 'T' AND (@key IS NULL OR s.acSubject = @key)
ORDER BY s.acSubject;
