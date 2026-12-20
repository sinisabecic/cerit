SET NOCOUNT ON;
SET ARITHABORT ON;      -- Kontakti imaju indeks nad izracunatom kolonom
-- Upis vise kontakata odjednom (uvoz iz Excela, prenos starih JSON podataka). @zadrziBr = 1: zadrzavaju se stari brojevi (Id).
DECLARE @t TABLE (Poz int, Id int, Ime nvarchar(200), Mobilni nvarchar(50), Fiksni nvarchar(50), Email nvarchar(200), Odjeljenje nvarchar(100),
                  Funkcija nvarchar(100), Paket nvarchar(100), Status nvarchar(40), Napomena nvarchar(max), Dodato datetime, Izmijenjeno datetime);
INSERT INTO @t (Poz, Id, Ime, Mobilni, Fiksni, Email, Odjeljenje, Funkcija, Paket, Status, Napomena, Dodato, Izmijenjeno)
SELECT x.i.value('(Poz/text())[1]', 'int'),
       x.i.value('(Id/text())[1]', 'int'),
       ISNULL(x.i.value('(Ime/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Mobilni/text())[1]', 'nvarchar(50)'), N''),
       ISNULL(x.i.value('(Fiksni/text())[1]', 'nvarchar(50)'), N''),
       ISNULL(x.i.value('(Email/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Odjeljenje/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Funkcija/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Paket/text())[1]', 'nvarchar(100)'), N''),
       ISNULL(x.i.value('(Status/text())[1]', 'nvarchar(40)'), N'Aktivan'),
       ISNULL(x.i.value('(Napomena/text())[1]', 'nvarchar(max)'), N''),
       x.i.value('(Dodato/text())[1]', 'datetime'),
       x.i.value('(Izmijenjeno/text())[1]', 'datetime')
FROM @x.nodes('/r/i') x(i);
DECLARE @n int = 0;
IF @zadrziBr = 1
BEGIN
    SET IDENTITY_INSERT dbo._CerIT_Kontakti ON;
    INSERT INTO dbo._CerIT_Kontakti (anId, acIme, acMobilni, acFiksni, acEmail, acOdjeljenje, acFunkcija, acPaket, acStatus, acNapomena,
                                     adTimeIns, acUserIns, adTimeChg, acUserChg)
    SELECT Id, Ime, Mobilni, Fiksni, Email, Odjeljenje, Funkcija, Paket, Status, Napomena,
           ISNULL(Dodato, GETDATE()), @user, ISNULL(Izmijenjeno, GETDATE()), @user
    FROM @t ORDER BY Id;
    SET @n = @@ROWCOUNT;
    SET IDENTITY_INSERT dbo._CerIT_Kontakti OFF;
END
ELSE
BEGIN
    INSERT INTO dbo._CerIT_Kontakti (acIme, acMobilni, acFiksni, acEmail, acOdjeljenje, acFunkcija, acPaket, acStatus, acNapomena,
                                     adTimeIns, acUserIns, adTimeChg, acUserChg)
    SELECT Ime, Mobilni, Fiksni, Email, Odjeljenje, Funkcija, Paket, Status, Napomena, GETDATE(), @user, GETDATE(), @user
    FROM @t ORDER BY Poz;
    SET @n = @@ROWCOUNT;
END
SELECT @n AS Upisano;
