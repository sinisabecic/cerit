SET NOCOUNT ON;
SET ARITHABORT ON;      -- tabela ima indeks nad izracunatom kolonom (jedinstven mobilni broj)
-- Novi (@id NULL) ili izmjena (@id + @ver). Rezultat: 1 = sacuvano, 2 = u medjuvremenu izmijenjen, 3 = u medjuvremenu obrisan,
-- 4 = taj mobilni broj vec ima drugi kontakt (@drugi) - nista se ne upisuje.
DECLARE @r int = 1, @drugi nvarchar(200) = NULL;
DECLARE @cifre nvarchar(50) = REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(@mobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'');
IF @cifre <> N''
    SELECT TOP 1 @drugi = acIme FROM dbo._CerIT_Kontakti
    WHERE (@id IS NULL OR anId <> @id) AND REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(REPLACE(acMobilni, N' ', N''), N'+', N''), N'-', N''), N'/', N''), N'(', N''), N')', N''), N'.', N'') = @cifre
    ORDER BY anId;
IF @drugi IS NOT NULL
    SET @r = 4
ELSE IF @id IS NULL
BEGIN
    INSERT INTO dbo._CerIT_Kontakti (acIme, acMobilni, acFiksni, acEmail, acOdjeljenje, acFunkcija, acPaket, acStatus, acNapomena,
                                     adTimeIns, acUserIns, adTimeChg, acUserChg)
    VALUES (@ime, @mobilni, @fiksni, @email, @odjeljenje, @funkcija, @paket, @status, @napomena, GETDATE(), @user, GETDATE(), @user);
    SET @id = CAST(SCOPE_IDENTITY() AS int);
END
ELSE
BEGIN
    UPDATE dbo._CerIT_Kontakti
    SET acIme = @ime, acMobilni = @mobilni, acFiksni = @fiksni, acEmail = @email, acOdjeljenje = @odjeljenje, acFunkcija = @funkcija,
        acPaket = @paket, acStatus = @status, acNapomena = @napomena, adTimeChg = GETDATE(), acUserChg = @user
    WHERE anId = @id AND CAST(anVerzija AS bigint) = @ver;
    IF @@ROWCOUNT = 0
        SET @r = CASE WHEN EXISTS (SELECT 1 FROM dbo._CerIT_Kontakti WHERE anId = @id) THEN 2 ELSE 3 END;
END
SELECT @r AS Rezultat, @id AS Id, @drugi AS Drugi;
