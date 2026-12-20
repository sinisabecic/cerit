SET NOCOUNT ON;
-- Novi (@id NULL) ili izmjena (@id + @ver). Rezultat: 1 = sacuvano, 2 = zapis je u medjuvremenu izmijenjen (drugi racunar),
-- 3 = zapis je u medjuvremenu obrisan. Poslije toga ide trenutno stanje zapisa (PrbSelect).
DECLARE @r int = 1;
IF @id IS NULL
BEGIN
    INSERT INTO dbo._CerIT_Problemi (acOblast, acProblem, acRjesenje, acStatus, acZastavica, adTimeIns, acUserIns, adTimeChg, acUserChg)
    VALUES (@oblast, @problem, @rjesenje, @status, @zastavica, GETDATE(), @user, GETDATE(), @user);
    SET @id = CAST(SCOPE_IDENTITY() AS int);
END
ELSE
BEGIN
    UPDATE dbo._CerIT_Problemi
    SET acOblast = @oblast, acProblem = @problem, acRjesenje = @rjesenje, acStatus = @status, acZastavica = @zastavica,
        adTimeChg = GETDATE(), acUserChg = @user
    WHERE anId = @id AND CAST(anVerzija AS bigint) = @ver;
    IF @@ROWCOUNT = 0
        SET @r = CASE WHEN EXISTS (SELECT 1 FROM dbo._CerIT_Problemi WHERE anId = @id) THEN 2 ELSE 3 END;
END
SELECT @r AS Rezultat, @id AS Id;
