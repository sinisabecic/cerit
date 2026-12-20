SET NOCOUNT ON;
-- Cer IT 3.49.0: vrijednosti za padajuci meni izmjene na stranici Artikli (V = vrijednost, T = tekst u meniju)
--  @kind = 'brend'  - brendovi koji se koriste (atribut Brend)
--  @kind = 'proizv' - proizvodjaci koji se koriste (acFieldSA - polje po zelji Proizvodjac)
--  @kind = 'dob'    - subjekti dobavljaci (aktivni, acSupplier = T) i svi koji su vec primarni dobavljaci artikala
--  @kind = 'atr'    - 3.65.0: vrijednosti koje se koriste za atribut @q (anQid) - bilo koji atribut artikla
IF @kind = 'atr'
    SELECT DISTINCT LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) AS V, LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) AS T
    FROM dbo._atributi_identi ai
    WHERE ai.anQidAtributa = @q AND ai.acValue IS NOT NULL AND LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) <> N''
    ORDER BY 1;
ELSE IF @kind = 'brend'
    SELECT DISTINCT LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) AS V, LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) AS T
    FROM dbo._atributi_identi ai
        JOIN dbo._atributi_sifarnik a ON a.anQid = ai.anQidAtributa
    WHERE a.acName = 'Brend' AND ai.acValue IS NOT NULL AND LTRIM(RTRIM(CAST(ai.acValue AS nvarchar(200)))) <> N''
    ORDER BY 1;
ELSE IF @kind = 'proizv'
    SELECT DISTINCT LTRIM(RTRIM(si.acFieldSA)) AS V, LTRIM(RTRIM(si.acFieldSA)) AS T
    FROM dbo.tHE_SetItem si
    WHERE LTRIM(RTRIM(ISNULL(si.acFieldSA, ''))) <> ''
    ORDER BY 1;
ELSE IF @kind = 'dob'
    SELECT s.acSubject AS V,
           CASE WHEN LTRIM(RTRIM(ISNULL(s.acName2, ''))) IN ('', LTRIM(RTRIM(s.acSubject))) THEN LTRIM(RTRIM(s.acSubject))
                ELSE LTRIM(RTRIM(s.acSubject)) + '  ·  ' + LTRIM(RTRIM(s.acName2)) END AS T
    FROM dbo.tHE_SetSubj s
    WHERE (s.acSupplier = 'T' AND s.acActive = 'T')
       OR EXISTS (SELECT 1 FROM dbo.tHE_SetItem si WHERE si.acSupplier = s.acSubject)
    ORDER BY s.acSubject;
