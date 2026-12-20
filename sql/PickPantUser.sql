SELECT TOP 300
    CAST(c.anUserID AS varchar(10))                                         AS Id,
    c.acUserId                                                              AS Korisnik,
    LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N'')))  AS ImePrezime,
    c.acSubject                                                             AS Subjekat,
    ISNULL(c.acDept, '')                                                    AS Odjeljenje,
    CASE WHEN c.acActive = 'T' THEN 'DA' ELSE 'NE' END                      AS Aktivan
FROM dbo.tHE_SetSubjContact c
WHERE c.acUserId IS NOT NULL
  AND (@q IS NULL OR c.acUserId LIKE @q OR c.acName LIKE @q OR c.acSurname LIKE @q OR (c.acName + N' ' + c.acSurname) LIKE @q
       OR CAST(c.anUserID AS varchar(10)) LIKE @q)
ORDER BY CASE WHEN c.acActive = 'T' THEN 0 ELSE 1 END, c.acUserId;
