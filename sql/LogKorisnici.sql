SET NOCOUNT ON;
-- Cer IT 3.55.0: Operacije - Logovi. Imena korisnika (ko je sta uradio): sve kontakt osobe iz tHE_SetSubjContact (anUserID je
-- Id koji Pantheon pise u logove, anUserIns / anUserChg i _dl_UserCh), JeKorisnik = 1 za one sa prijavom (acUserId).
-- Lozinka i ostali osjetljivi podaci se ne citaju.
SELECT c.anUserID                                   AS Id,
       LTRIM(RTRIM(ISNULL(c.acUserId, N'')))        AS Login,
       LTRIM(RTRIM(ISNULL(c.acName, N'')))          AS Ime,
       LTRIM(RTRIM(ISNULL(c.acSurname, N'')))       AS Prezime,
       LTRIM(RTRIM(ISNULL(c.acSubject, N'')))       AS Subjekat,
       ISNULL(c.acActive, '')                       AS Aktivan,
       CASE WHEN LTRIM(RTRIM(ISNULL(c.acUserId, N''))) = N'' THEN 0 ELSE 1 END AS JeKorisnik
FROM dbo.tHE_SetSubjContact c WITH (NOLOCK);
