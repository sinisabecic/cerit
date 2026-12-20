SET NOCOUNT ON;
-- Cer IT 3.49.0: tekstualna kolona tHE_SetItem za artikle iz spiska (__COL__ = acFieldSA - Proizvodjac; nikad korisnicki tekst).
-- Prazna vrijednost = ukloni (NULL). Preskacu se artikli koji vec imaju tu vrijednost. Uz izmjenu i datum / korisnik izmjene.
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));
SET @val = LTRIM(RTRIM(ISNULL(@val, '')));
UPDATE si
SET si.__COL__ = NULLIF(@val, ''),
    si.adTimeChg = GETDATE(),
    si.anUserChg = ISNULL(@uid, si.anUserChg)
FROM dbo.tHE_SetItem si
WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i))
  AND ISNULL(si.__COL__, '') <> @val;
SELECT @@ROWCOUNT AS Izmijenjeno;
