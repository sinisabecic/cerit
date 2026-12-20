SET NOCOUNT ON;
-- Zaliha artikala iz tabele po objektima (objekti iz Podesavanja - SkladistaZaliha), samo gdje zaliha nije 0
-- Posalji na e-mail, Kolona: Objekti (Cer IT 3.30.0)
DECLARE @i TABLE (i varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @i (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @ids.nodes('/r/i') x(i);
DECLARE @w TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @w (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @skl.nodes('/r/i') x(i);

SELECT
    s.acIdent,
    CAST(LTRIM(RTRIM(s.acWarehouse))
         + CASE WHEN LTRIM(RTRIM(ISNULL(ss.acName2, N''))) <> N'' THEN N' - ' + LTRIM(RTRIM(ss.acName2)) ELSE N'' END AS nvarchar(200)) AS Objekat,
    s.anStock AS Zaliha
FROM dbo.tHE_Stock s
    INNER JOIN @i t ON t.i = s.acIdent
    INNER JOIN @w w ON w.w = s.acWarehouse
    LEFT JOIN dbo.tHE_SetSubj ss ON ss.acSubject = s.acWarehouse
WHERE s.anStock <> 0
ORDER BY s.acIdent, s.acWarehouse;
