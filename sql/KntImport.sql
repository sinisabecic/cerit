SET NOCOUNT ON;
SET ARITHABORT ON;      -- tabela ima indeks nad izracunatom kolonom (jedinstven mobilni broj)
-- Uvoz kontakata iz Excela. KLJUC JE MOBILNI BROJ (samo cifre, Cifre): broja nema = novi kontakt; broj postoji = dopuna tog
-- kontakta (neprazna vrijednost zamjenjuje postojecu, prazna ne mijenja nista). @azuriraj = 0: postojeci se ne diraju.
-- Novi kontakt se upisuje samo ako tog broja jos nema ni u jednom zapisu - broj se nikad ne duplira.
DECLARE @t TABLE (Poz int, Cifre nvarchar(50), Mobilni nvarchar(50), Ime nvarchar(200), Email nvarchar(200), Funkcija nvarchar(100),
                  Odjeljenje nvarchar(100), Paket nvarchar(100), Status nvarchar(40), Napomena nvarchar(max));
INSERT INTO @t (Poz, Cifre, Mobilni, Ime, Email, Funkcija, Odjeljenje, Paket, Status, Napomena)
SELECT x.i.value('(Poz/text())[1]', 'int'),
       ISNULL(x.i.value('(Cifre/text())[1]', 'nvarchar(50)'), N''),
       ISNULL(x.i.value('(Mobilni/text())[1]', 'nvarchar(50)'), N''),
       ISNULL(x.i.value('(Ime/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Email/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Funkcija/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Odjeljenje/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Paket/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Status/text())[1]', 'nvarchar(40)'), N''),
       ISNULL(x.i.value('(Napomena/text())[1]', 'nvarchar(max)'), N'')
FROM @x.nodes('/r/i') x(i);
-- isti broj vise puta: ostaje prvi red (aplikacija vec salje bez ponavljanja; ovo je zastita)
DELETE d FROM @t d WHERE d.Cifre = N'' OR EXISTS (SELECT 1 FROM @t p WHERE p.Cifre = d.Cifre AND p.Poz < d.Poz);
DECLARE @upd int = 0, @ins int = 0;
IF @azuriraj = 1
BEGIN
    UPDATE k
    SET acIme = CASE WHEN x.Ime <> N'' THEN x.Ime ELSE k.acIme END,
        acEmail = CASE WHEN x.Email <> N'' THEN x.Email ELSE k.acEmail END,
        acFunkcija = CASE WHEN x.Funkcija <> N'' THEN x.Funkcija ELSE k.acFunkcija END,
        acOdjeljenje = CASE WHEN x.Odjeljenje <> N'' THEN x.Odjeljenje ELSE k.acOdjeljenje END,
        acPaket = CASE WHEN x.Paket <> N'' THEN x.Paket ELSE k.acPaket END,
        acStatus = CASE WHEN x.Status <> N'' THEN x.Status ELSE k.acStatus END,
        acNapomena = CASE WHEN x.Napomena <> N'' THEN x.Napomena ELSE k.acNapomena END,
        adTimeChg = GETDATE(), acUserChg = @user
    FROM dbo._CerIT_Kontakti k
        JOIN @t x ON x.Cifre = REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(k.acMobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'')
    WHERE (x.Ime <> N'' AND x.Ime COLLATE Latin1_General_BIN2 <> k.acIme COLLATE Latin1_General_BIN2)
       OR (x.Email <> N'' AND x.Email COLLATE Latin1_General_BIN2 <> k.acEmail COLLATE Latin1_General_BIN2)
       OR (x.Funkcija <> N'' AND x.Funkcija COLLATE Latin1_General_BIN2 <> k.acFunkcija COLLATE Latin1_General_BIN2)
       OR (x.Odjeljenje <> N'' AND x.Odjeljenje COLLATE Latin1_General_BIN2 <> k.acOdjeljenje COLLATE Latin1_General_BIN2)
       OR (x.Paket <> N'' AND x.Paket COLLATE Latin1_General_BIN2 <> k.acPaket COLLATE Latin1_General_BIN2)
       OR (x.Status <> N'' AND x.Status COLLATE Latin1_General_BIN2 <> k.acStatus COLLATE Latin1_General_BIN2)
       OR (x.Napomena <> N'' AND x.Napomena COLLATE Latin1_General_BIN2 <> k.acNapomena COLLATE Latin1_General_BIN2);
    SET @upd = @@ROWCOUNT;
END
INSERT INTO dbo._CerIT_Kontakti (acIme, acMobilni, acEmail, acFunkcija, acOdjeljenje, acPaket, acStatus, acNapomena, adTimeIns, acUserIns, adTimeChg, acUserChg)
SELECT x.Ime, x.Mobilni, x.Email, x.Funkcija, x.Odjeljenje, x.Paket, ISNULL(NULLIF(x.Status, N''), N'Aktivan'), x.Napomena, GETDATE(), @user, GETDATE(), @user
FROM @t x
WHERE x.Ime <> N''
  AND NOT EXISTS (SELECT 1 FROM dbo._CerIT_Kontakti k WHERE REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(k.acMobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'') = x.Cifre)
ORDER BY x.Poz;
SET @ins = @@ROWCOUNT;
SELECT @ins AS Dodato, @upd AS Izmijenjeno;
