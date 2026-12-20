SET NOCOUNT ON;
-- Cer IT 3.49.0: korisnik Pantheona za evidenciju izmjena prijave sa kojom se radi (pri prijavi u Cer IT, samo citanje):
-- veza iz dbo._CerIT_Prijave (SETUP_-_Cer_IT_prijave.sql) ili prijava koja je i sama korisnik Pantheona.
DECLARE @id int = NULL, @izvor varchar(10) = '';
DECLARE @veza TABLE (anUserID int);
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL
    INSERT INTO @veza (anUserID) SELECT TOP 1 anUserID FROM dbo._CerIT_Prijave WHERE acLogin = SUSER_SNAME();
SELECT TOP 1 @id = v.anUserID, @izvor = 'veza'
FROM @veza v WHERE EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = v.anUserID AND c.acUserId IS NOT NULL);
IF @id IS NULL SELECT TOP 1 @id = c.anUserID, @izvor = 'prijava' FROM dbo.tHE_SetSubjContact c WHERE c.acUserId = SUSER_SNAME();
SELECT @id AS Id, @izvor AS Izvor, SUSER_SNAME() AS Prijava,
       ISNULL((SELECT TOP 1 c.acUserId FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @id), N'') AS Korisnik,
       ISNULL((SELECT TOP 1 LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @id), N'') AS ImePrezime;
