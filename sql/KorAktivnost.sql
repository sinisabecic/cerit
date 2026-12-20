SET NOCOUNT ON;
SET XACT_ABORT OFF;
-- Cer IT 3.46.0: aktiviraj / deaktiviraj korisnike Pantheona (Sifarnici - Korisnici). Bez transakcije, korisnik po korisnik.
-- @ids = <r><i>anUserID</i>...</r>, @on = 1 aktiviraj / 0 deaktiviraj, @sqlLogin = 1: i SQL login (ENABLE / DISABLE).
-- SQL login se ne dira: za korisnika koji radi u Cer IT-u (svoj nalog), za clanove sysadmin uloge i bez prava ALTER ANY LOGIN.
DECLARE @k TABLE (id int PRIMARY KEY);
INSERT INTO @k (id) SELECT DISTINCT x.i.value('.', 'int') FROM @ids.nodes('/r/i') x(i);
DECLARE @r TABLE (Id int, Korisnik nvarchar(300), Pantheon nvarchar(300), SqlLogin nvarchar(500));
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @canLogin bit = CASE WHEN ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) = 1 THEN 1 ELSE 0 END;
DECLARE @id int, @login sysname, @name nvarchar(300), @act char(1), @p nvarchar(300), @s nvarchar(500), @sql nvarchar(max);
DECLARE @want char(1) = CASE WHEN @on = 1 THEN 'T' ELSE 'F' END;
WHILE 1 = 1
BEGIN
    SET @id = (SELECT MIN(id) FROM @k);
    IF @id IS NULL BREAK;
    DELETE FROM @k WHERE id = @id;
    SELECT @login = c.acUserId, @act = c.acActive,
           @name = LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) + N' (' + ISNULL(c.acUserId, N'') + N')'
    FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @id AND c.acUserId IS NOT NULL;
    IF @@ROWCOUNT = 0 BEGIN INSERT INTO @r VALUES (@id, N'Id ' + CAST(@id AS nvarchar(10)), N'nije korisnik Pantheona - preskočeno', N''); CONTINUE; END
    IF @login = SUSER_SNAME() AND @on = 0 BEGIN INSERT INTO @r VALUES (@id, @name, N'tvoj nalog - ne može se deaktivirati iz Cer IT-a', N''); CONTINUE; END
    SET @p = NULL; SET @s = N'';
    BEGIN TRY
        IF ISNULL(@act, '') = @want SET @p = CASE WHEN @on = 1 THEN N'već aktivan' ELSE N'već neaktivan' END;
        ELSE
        BEGIN
            UPDATE dbo.tHE_SetSubjContact SET acActive = @want, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg)
            WHERE anUserID = @id AND acUserId = @login;
            SET @p = CASE WHEN @on = 1 THEN N'aktiviran' ELSE N'deaktiviran' END;
        END
    END TRY
    BEGIN CATCH SET @p = N'GREŠKA: ' + ERROR_MESSAGE(); END CATCH
    IF @sqlLogin = 1
    BEGIN
        IF NOT EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @login) SET @s = N'nema SQL logina';
        ELSE IF @login = SUSER_SNAME() SET @s = N'tvoj nalog - ne dira se';
        ELSE IF ISNULL(IS_SRVROLEMEMBER('sysadmin', @login), 0) = 1 SET @s = N'administrator servera (sysadmin) - ne dira se';
        ELSE IF @canLogin = 0 SET @s = N'nemaš pravo ALTER ANY LOGIN - nije promijenjen';
        ELSE IF EXISTS (SELECT 1 FROM sys.server_principals WHERE name = @login AND is_disabled = CASE WHEN @on = 1 THEN 0 ELSE 1 END)
            SET @s = CASE WHEN @on = 1 THEN N'već uključen' ELSE N'već isključen' END;
        ELSE
        BEGIN
            BEGIN TRY
                SET @sql = N'ALTER LOGIN ' + QUOTENAME(@login) + CASE WHEN @on = 1 THEN N' ENABLE;' ELSE N' DISABLE;' END;
                EXEC sp_executesql @sql;
                SET @s = CASE WHEN @on = 1 THEN N'uključen' ELSE N'isključen' END;
            END TRY
            BEGIN CATCH SET @s = N'GREŠKA: ' + ERROR_MESSAGE(); END CATCH
        END
    END
    INSERT INTO @r VALUES (@id, @name, @p, @s);
END
SELECT Id, Korisnik, Pantheon, SqlLogin FROM @r ORDER BY Korisnik;
