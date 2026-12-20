SET NOCOUNT ON;
-- Objava verzije (programer). Rezultat: 1 = objavljeno, 2 = ta verzija vec postoji (@zamijeni = 1 je zamjenjuje).
-- Fajlovi se cuvaju za zadnjih 10 verzija (vracanje na prethodnu); starijima ostaju samo podaci o verziji.
DECLARE @id int = (SELECT anId FROM dbo._CerIT_Verzije WHERE acVerzija = @verzija);
IF @id IS NOT NULL AND @zamijeni = 0
BEGIN
    SELECT 2 AS Rezultat, @id AS Id;
    RETURN;
END
IF @id IS NULL
BEGIN
    INSERT INTO dbo._CerIT_Verzije (acVerzija, anVerzijaBroj, adDatum, acObjavio, acNapomene, anObavezna, acSetup, bExe, acExeSha, bPs1, acPs1Sha)
    VALUES (@verzija, @broj, GETDATE(), @objavio, @napomene, @obavezna, @setup, @exe, @exeSha, @ps1, @ps1Sha);
    SET @id = CAST(SCOPE_IDENTITY() AS int);
END
ELSE
BEGIN
    UPDATE dbo._CerIT_Verzije
    SET anVerzijaBroj = @broj, adDatum = GETDATE(), acObjavio = @objavio, acNapomene = @napomene, anObavezna = @obavezna, acSetup = @setup,
        bExe = @exe, acExeSha = @exeSha, bPs1 = @ps1, acPs1Sha = @ps1Sha
    WHERE anId = @id;
END
UPDATE dbo._CerIT_Verzije
SET bExe = NULL, bPs1 = NULL
WHERE (bExe IS NOT NULL OR bPs1 IS NOT NULL)
  AND anVerzijaBroj < (SELECT MIN(x.anVerzijaBroj) FROM (SELECT TOP 10 anVerzijaBroj FROM dbo._CerIT_Verzije ORDER BY anVerzijaBroj DESC) x);
SELECT 1 AS Rezultat, @id AS Id;
