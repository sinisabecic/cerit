SET NOCOUNT ON;
-- 3.49.0: i datum / korisnik izmjene (adTimeChg / anUserChg - READ - Log izmjena.sql): korisnik Pantheona prijave ili povezani
-- korisnik (Sifarnici - SQL prijave); nepoznat korisnik = anUserChg ostaje kakav je bio
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));
UPDATE si
SET si.__COL__ = @val,
    si.adTimeChg = GETDATE(),
    si.anUserChg = ISNULL(@uid, si.anUserChg)
FROM dbo.tHE_SetItem si
WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i))
  AND (si.__COL__ IS NULL OR si.__COL__ <> @val);
SELECT @@ROWCOUNT AS Izmijenjeno;
