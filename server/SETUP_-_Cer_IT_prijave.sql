-- * [SETUP] - Cer IT: veza SQL prijave sa korisnikom Pantheona   (za Cer IT 3.49 i novije)
-- ? Prijava na SQL Server koja nije korisnik Pantheona (npr. ADMIN - samo SQL autentifikacija, administrator) se u
-- ? Cer IT-u (Sifarnici - SQL prijave) moze povezati sa korisnikom Pantheona (npr. MARKO). Kad se tom prijavom radi u
-- ? Cer IT-u, izmjene koje Cer IT upisuje (artikli: naziv, Webshop, Aktivan, Proizvodjac, Primarni dobavljac...; kupci,
-- ? korisnici, cijene) dobijaju korisnika Pantheona u anUserChg / anUserIns (kao READ - Log izmjena.sql), a ne prazno.
-- ? Jedan red = jedna prijava; jedna prijava moze biti povezana sa jednim korisnikom Pantheona.
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO).
-- ! Moze se pokrenuti i ponovo: postojeca tabela i veze ostaju netaknuti.


IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_Prijave (
        acLogin      nvarchar(128)  NOT NULL PRIMARY KEY,             -- SQL prijava (sys.server_principals.name), npr. ADMIN
        anUserID     int            NOT NULL,                         -- korisnik Pantheona (tHE_SetSubjContact.anUserID = tPA_User.anUserId)
        adTimeIns    datetime       NOT NULL DEFAULT (GETDATE()),
        acUserIns    nvarchar(128)  NULL,                             -- prijava koja je vezu napravila
        adTimeChg    datetime       NULL,
        acUserChg    nvarchar(128)  NULL
    );
END
GO


-- * [READ] Provjera
SELECT v.acLogin AS Prijava, v.anUserID AS PantheonId, c.acUserId AS PantheonKorisnik,
       LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) AS ImePrezime, v.adTimeIns AS Povezano, v.acUserIns AS Povezao
FROM dbo._CerIT_Prijave v
    LEFT JOIN dbo.tHE_SetSubjContact c ON c.anUserID = v.anUserID
ORDER BY v.acLogin;
