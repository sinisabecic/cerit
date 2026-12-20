SET NOCOUNT ON;
SELECT
    CAST(0 AS bit)                                              AS Oznaci,
    u.anUserId                                                  AS Id,
    u.acUserId                                                  AS KorisnickoIme,
    ISNULL(u.acSubject, '')                                     AS ImePrezime,
    ISNULL(c.acName, N'')                                       AS Ime,
    ISNULL(c.acSurname, N'')                                    AS Prezime,
    ISNULL(c.acSubject, '')                                     AS Subjekat,
    ISNULL(u.acCerPub, '')                                      AS KodOperatera,
    ISNULL(u.acDept, '')                                        AS Odjeljenje,
    ISNULL(c.acFunction, N'')                                   AS Funkcija,
    CASE WHEN u.acActive = 'T' THEN 'DA' ELSE 'NE' END          AS Aktivan,
    CASE WHEN u.acWeb = 'T' THEN 'DA' ELSE 'NE' END             AS Web,
    ISNULL(u.acProfile, '')                                     AS Profil,
    c.anUserGroup                                               AS Grupa,
    ISNULL(u.acLangId, '')                                      AS Jezik,
    c.anMaxRebate                                               AS MaksRabat,
    ISNULL(c.acCode, '')                                        AS Sifra,
    ISNULL(c.acWebUserID, '')                                   AS WebKorisnik,
    u.adTimeIns                                                 AS Unesen,
    u.adTimeChg                                                 AS Izmijenjen,
    UPPER(CONCAT(u.anUserId, ' ', u.acUserId, ' ', u.acSubject, ' ', c.acName, ' ', c.acSurname, ' ', u.acCerPub, ' ', u.acDept, ' ', c.acFunction)) AS Trazi
FROM dbo.tPA_User u
    LEFT JOIN dbo.tHE_SetSubjContact c ON c.anUserID = u.anUserId
WHERE (@key IS NULL OR u.anUserId = @key)
ORDER BY u.acUserId;
