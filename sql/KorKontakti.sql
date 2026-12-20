SET NOCOUNT ON;
-- Cer IT 3.46.1: kontakt osoba 1 izabranog subjekta (korisnik je uvijek anNo = 1) i naziv subjekta (samo citanje)
SELECT c.anNo AS Rb, LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) AS Ime, ISNULL(c.acUserId, N'') AS Prijava
FROM dbo.tHE_SetSubjContact c
WHERE c.acSubject = @subj AND c.anNo = 1;
SELECT TOP 1 ISNULL(s.acName2, '') AS Naziv
FROM dbo.tHE_SetSubj s
WHERE s.acSubject = @subj;
