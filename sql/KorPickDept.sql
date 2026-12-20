SELECT TOP 300
    s.acSubject                                         AS Sifra,
    s.acName2                                           AS Naziv,
    CASE WHEN s.acActive = 'T' THEN 'DA' ELSE 'NE' END  AS Aktivan
FROM dbo.tHE_SetSubj s
WHERE s.acDept = 'T' AND (@q IS NULL OR s.acSubject LIKE @q OR s.acName2 LIKE @q)
ORDER BY CASE WHEN s.acActive = 'T' THEN 0 ELSE 1 END, s.acSubject;
