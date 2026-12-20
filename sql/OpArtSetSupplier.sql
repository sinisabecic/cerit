SET NOCOUNT ON;
-- Cer IT 3.49.0: primarni dobavljac (tHE_SetItem.acSupplier) za artikle iz spiska. Dobavljac mora postojati u tHE_SetSubj
-- (-1 = ne postoji); prazno = bez dobavljaca. Preskacu se artikli koji ga vec imaju. Uz izmjenu i datum / korisnik izmjene.
-- Dobavljaceva sifra artikla (acCode) se ne mijenja.
SET @val = LTRIM(RTRIM(ISNULL(@val, '')));
IF @val <> '' AND NOT EXISTS (SELECT 1 FROM dbo.tHE_SetSubj WHERE acSubject = @val) BEGIN SELECT -1 AS Izmijenjeno; RETURN; END
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));
UPDATE si
SET si.acSupplier = @val,
    si.adTimeChg = GETDATE(),
    si.anUserChg = ISNULL(@uid, si.anUserChg)
FROM dbo.tHE_SetItem si
WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i))
  AND ISNULL(si.acSupplier, '') <> @val;
SELECT @@ROWCOUNT AS Izmijenjeno;
