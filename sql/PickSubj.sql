SELECT TOP 300
    s.acSubject             AS Sifra,
    s.acName2               AS Naziv,
    s.acAddress             AS Adresa,
    s.acPost                AS Posta,
    s.acCode                AS PoreskiBroj,
    s.acRegNo               AS MaticniBroj,
    CASE WHEN s.acBuyer = 'T' THEN 'DA' ELSE '' END   AS Kupac,
    CASE WHEN s.acActive = 'T' THEN 'DA' ELSE 'NE' END AS Aktivan
FROM dbo.tHE_SetSubj s
WHERE (@q IS NULL OR s.acSubject LIKE @q OR s.acName2 LIKE @q OR s.acCode LIKE @q OR s.acRegNo LIKE @q)
ORDER BY CASE WHEN s.acActive = 'T' THEN 0 ELSE 1 END, CASE WHEN s.acBuyer = 'T' THEN 0 ELSE 1 END, s.acSubject;
