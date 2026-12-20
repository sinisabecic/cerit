SET NOCOUNT ON;
-- Cer IT 3.47.0: Sifarnici - Kontakt osobe (tHE_SetSubjContact). Korisnik Pantheona je kontakt osoba sa prijavom
-- (acUserId); kontakt osoba 1 subjekta je preduslov za korisnika. Telefon / e-mail iz vHE_SetSubjContacts (samo prikaz).
SELECT
    CAST(0 AS bit)                                              AS Oznaci,
    c.anUserID                                                  AS Id,
    c.acSubject                                                 AS Subjekat,
    ISNULL(s.acName2, '')                                       AS NazivSubjekta,
    c.anNo                                                      AS Rb,
    ISNULL(c.acName, N'')                                       AS Ime,
    ISNULL(c.acSurname, N'')                                    AS Prezime,
    LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) AS ImePrezime,
    ISNULL(c.acFunction, N'')                                   AS Funkcija,
    ISNULL(c.acDept, '')                                        AS Odjeljenje,
    ISNULL(c.acTitle, N'')                                      AS Naziv,
    ISNULL(v.acPhone, '')                                       AS Telefon,
    ISNULL(v.acEmail, '')                                       AS Email,
    ISNULL(c.acUserId, N'')                                     AS Prijava,
    CASE WHEN c.acUserId IS NOT NULL THEN 'DA' ELSE 'NE' END    AS Korisnik,
    CASE WHEN c.acActive = 'T' THEN 'DA' ELSE 'NE' END          AS Aktivan,
    c.adTimeIns                                                 AS Unesen,
    c.adTimeChg                                                 AS Izmijenjen,
    UPPER(CONCAT(c.anUserID, ' ', c.acSubject, ' ', s.acName2, ' ', c.acName, ' ', c.acSurname, ' ', c.acFunction, ' ', c.acDept, ' ', c.acUserId, ' ', v.acPhone, ' ', v.acEmail)) AS Trazi
FROM dbo.tHE_SetSubjContact c
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = c.acSubject
    OUTER APPLY (SELECT TOP 1 x.acPhone, x.acEmail FROM dbo.vHE_SetSubjContacts x WHERE x.anUserID = c.anUserID) v
WHERE (@key IS NULL OR c.anUserID = @key)
ORDER BY c.acSubject, c.anNo;
