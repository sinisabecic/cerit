SET NOCOUNT ON;
-- [READ] Spisak ID-eva (polje Samo ovi ID-evi - Prosiri - Provjeri u bazi): za svaki ID iz spiska ident kako je upisan u
-- sifarniku artikala (tHE_SetItem.acIdent) ili NULL ako takav artikal ne postoji. @ids = XML <r><i>..</i></r> (tacni ID-evi).
DECLARE @t TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
SELECT t.i AS Ident, RTRIM(si.acIdent) AS Pravi
FROM @t t
LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = t.i;
