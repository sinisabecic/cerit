-- * [SETUP] - Cer IT: ažuriranje aplikacije iz baze   (za Cer IT 3.19 i novije)
-- ? Programer objavljuje novu verziju iz Cer IT-a (Podešavanja - Verzija i ažuriranje - Objavi novu verziju): u ovu tabelu
-- ? se upisuju CerIT.exe i / ili CerIT.ps1, sa SHA-256 otiskom i opisom šta je novo. Cer IT pri prijavi i svaka 3 sata
-- ? provjerava da li postoji novija verzija, nudi ažuriranje, provjerava SHA-256 i sam zamjenjuje svoj fajl.
-- ? Kanal ne izlazi iz mreže firme i koristi istu prijavu kao aplikacija. config.ini se nikad ne šalje ni ne mijenja.
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi (CEROVO). Može se pokrenuti i ponovo: tabela i verzije ostaju.

IF OBJECT_ID('dbo._CerIT_Verzije', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._CerIT_Verzije (
        anId           int IDENTITY(1,1) NOT NULL PRIMARY KEY,
        acVerzija      varchar(20)     NOT NULL,                     -- npr. 3.19.0
        anVerzijaBroj  bigint          NOT NULL,                     -- 3019000 - za poređenje verzija
        adDatum        datetime        NOT NULL DEFAULT (GETDATE()), -- kada je objavljena
        acObjavio      nvarchar(128)   NULL,                         -- Windows korisnik koji je objavio
        acNapomene     nvarchar(max)   NOT NULL DEFAULT (N''),       -- šta je novo (prikazuje se korisniku)
        anObavezna     bit             NOT NULL DEFAULT (0),         -- 1 = starije verzije moraju ažurirati prije rada
        acSetup        nvarchar(400)   NOT NULL DEFAULT (N''),       -- SETUP skripta koju verzija traži na serveru (informacija)
        bExe           varbinary(max)  NULL,                         -- CerIT.exe (zadnjih 10 verzija; starije samo podaci)
        acExeSha       char(64)        NULL,
        bPs1           varbinary(max)  NULL,                         -- CerIT.ps1
        acPs1Sha       char(64)        NULL
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo._CerIT_Verzije') AND name = 'UX__CerIT_Verzije_Verzija')
    CREATE UNIQUE INDEX UX__CerIT_Verzije_Verzija ON dbo._CerIT_Verzije (acVerzija);
GO

-- * [READ] Provjera: objavljene verzije
SELECT acVerzija AS Verzija, adDatum AS Objavljena, acObjavio AS Objavio, anObavezna AS Obavezna,
       DATALENGTH(bExe) AS ExeBajta, DATALENGTH(bPs1) AS Ps1Bajta
FROM dbo._CerIT_Verzije
ORDER BY anVerzijaBroj DESC;
