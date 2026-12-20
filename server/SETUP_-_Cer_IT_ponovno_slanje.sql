-- * [SETUP] - Cer IT: dugme "Ponovo mi pošalji izvještaj" u mejlu   (za Cer IT 3.60.0 i Posalji-Izvjestaje.ps1 1.27.0 i novije)
-- ? U mejlu izvjestaja je dugme: otvara novu poruku na adresu posiljaoca izvjestaja (nalog sa koga se salju izvjestaji) sa oznakom
-- ? pravila u naslovu. Primalac samo posalje poruku; skripta na serveru u svakom krugu procita nove takve poruke iz tog
-- ? sanduceta (IMAP), provjeri oznaku i da je posiljalac primalac pravila, i posalje mu osvjezen izvjestaj (samo njemu).
-- ? Ova skripta dodaje kolone podesavanja u dbo._Izvjestaji_Postavke (sve iskljuceno dok se ne ukljuci u Cer IT-u:
-- ? Operacije - Izvjestaji - Podesavanja slanja). Bez ovih kolona sve radi kao do sad, bez dugmeta.
-- ?     anPonovi       1 = dugme u mejlovima i citanje zahtjeva (0 / prazno = iskljuceno)
-- ?     acImapServer   IMAP server (prazno = isti kao SMTP server)
-- ?     anImapPort     port (prazno = 993 uz SSL, 143 bez)
-- ?     anImapSsl      1 = SSL (993), 2 = STARTTLS (143), 0 = bez sifrovanja (prazno = SSL)
-- ?     acImapKorisnik korisnicko ime (prazno = isto kao za SMTP; lozinka je ista - Posalji-Izvjestaje.ps1 -SetPassword)
-- ?     anPonoviMin    isti primalac i izvjestaj najvise jednom u toliko minuta (prazno = 10)
-- ?     adPonoviKrug / acPonoviKrug   zadnja provjera sanduceta i rezultat (upisuje skripta)
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO). Moze se pokrenuti i ponovo: postojece kolone ostaju. Bez transakcija.


IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NULL
    RAISERROR('Tabela dbo._Izvjestaji_Postavke ne postoji - prvo pokreni SETUP - Izvjestaji komercijalistima.sql.', 16, 1);
GO

IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'anPonovi') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD anPonovi bit NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'acImapServer') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD acImapServer nvarchar(200) NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'anImapPort') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD anImapPort int NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'anImapSsl') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD anImapSsl tinyint NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'acImapKorisnik') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD acImapKorisnik nvarchar(200) NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'anPonoviMin') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD anPonoviMin int NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'adPonoviKrug') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD adPonoviKrug datetime NULL;
GO
IF OBJECT_ID('dbo._Izvjestaji_Postavke', 'U') IS NOT NULL AND COL_LENGTH('dbo._Izvjestaji_Postavke', 'acPonoviKrug') IS NULL
    ALTER TABLE dbo._Izvjestaji_Postavke ADD acPonoviKrug nvarchar(400) NULL;
GO


-- * [READ] Provjera
SELECT TOP 1 anPonovi AS Ukljuceno, acImapServer AS ImapServer, anImapPort AS ImapPort, anImapSsl AS ImapSsl, acImapKorisnik AS ImapKorisnik,
       anPonoviMin AS MinutaIzmedju, adPonoviKrug AS ZadnjaProvjera, acPonoviKrug AS Rezultat
FROM dbo._Izvjestaji_Postavke
ORDER BY anId;
