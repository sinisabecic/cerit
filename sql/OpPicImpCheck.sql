SET NOCOUNT ON;
-- [READ] Uvoz slika (3.44.0): artikli za identa iz naziva fajlova - ident kako je u sifarniku, naziv i velicina trenutne slike.
-- @ids = XML <r><i>..</i></r> (najvise 16 znakova - provjereno prije upita). Pravi = NULL: artikal ne postoji.
DECLARE @t TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @t (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
SELECT t.i AS Ident, RTRIM(si.acIdent) AS Pravi, si.acName AS Naziv, CAST(ISNULL(DATALENGTH(si.acPicture), 0) AS bigint) AS Bajtova
FROM @t t
LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = t.i;
