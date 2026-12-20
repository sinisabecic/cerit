SET NOCOUNT ON;
-- Primarni dobavljac (sifarnik artikala) za artikle iz tabele - Posalji na e-mail / Izvoz, Kolona: Primarni dobavljac (Cer IT 3.32.0)
DECLARE @i TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @i (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i);

SELECT
    si.acIdent,
    CAST(CASE WHEN LTRIM(RTRIM(ISNULL(si.acSupplier, ''))) = '' THEN N''
              ELSE LTRIM(RTRIM(si.acSupplier)) + ISNULL(N' - ' + NULLIF(LTRIM(RTRIM(s.acName2)), N''), N'') END AS nvarchar(300)) AS Dobavljac
FROM dbo.tHE_SetItem si
    INNER JOIN @i t ON t.i = si.acIdent
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = si.acSupplier;
