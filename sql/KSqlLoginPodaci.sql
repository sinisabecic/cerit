SET NOCOUNT ON;
-- Cer IT 3.48.0: podaci za formu SQL prijava (samo citanje): baze na serveru; sve uloge u ovoj bazi i na serveru sa
-- clanstvom prijave @login (prazno = nova prijava); prava trenutnog naloga.
DECLARE @dbu int = (SELECT TOP 1 d.principal_id FROM sys.database_principals d JOIN sys.server_principals s ON s.sid = d.sid
                    WHERE s.name = @login AND d.type IN ('S', 'U', 'G'));
SELECT name AS Baza FROM sys.databases WHERE state = 0 AND database_id > 4 ORDER BY CASE WHEN name = DB_NAME() THEN 0 ELSE 1 END, name;
SELECT p.name AS Uloga,
       CAST(CASE WHEN EXISTS (SELECT 1 FROM sys.database_role_members m WHERE m.role_principal_id = p.principal_id AND m.member_principal_id = @dbu) THEN 1 ELSE 0 END AS bit) AS Clan
FROM sys.database_principals p
WHERE p.type = 'R' AND p.name <> 'public'
ORDER BY CASE p.name WHEN 'PAUserRole' THEN 0 WHEN 'PAAdminRole' THEN 1 WHEN 'db_owner' THEN 2 ELSE 3 END, p.name;
SELECT r.name AS Uloga,
       CAST(CASE WHEN EXISTS (SELECT 1 FROM sys.server_role_members m JOIN sys.server_principals s ON s.principal_id = m.member_principal_id
                              WHERE m.role_principal_id = r.principal_id AND s.name = @login) THEN 1 ELSE 0 END AS bit) AS Clan
FROM sys.server_principals r
WHERE r.type = 'R' AND r.name <> 'public' AND r.name NOT LIKE '##%'
ORDER BY CASE r.name WHEN 'sysadmin' THEN 0 ELSE 1 END, r.name;
DECLARE @veza TABLE (anUserID int);
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL INSERT INTO @veza (anUserID) SELECT anUserID FROM dbo._CerIT_Prijave WHERE acLogin = @login;
DECLARE @vezaId int = (SELECT TOP 1 anUserID FROM @veza);
SELECT DB_NAME() AS Baza, @@SERVERNAME AS Server, SUSER_SNAME() AS Ja,
       CAST(ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY LOGIN'), 0) AS bit) AS PravoLogin,
       CAST(ISNULL(HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY USER'), 0) AS bit) AS PravoKorisnik,
       CAST(ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS bit) AS JaSysadmin,
       -- 3.49.0: veza sa korisnikom Pantheona (evidencija izmjena): tabela postoji, povezani korisnik, prijava je i sama korisnik
       CAST(CASE WHEN OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NULL THEN 0 ELSE 1 END AS bit) AS VezaTabela,
       @vezaId AS VezaId,
       ISNULL((SELECT TOP 1 c.acUserId + N' - ' + LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))) + N' (Id ' + CAST(c.anUserID AS nvarchar(10)) + N')'
               FROM dbo.tHE_SetSubjContact c WHERE c.anUserID = @vezaId), N'') AS VezaKorisnik,
       (SELECT TOP 1 c.anUserID FROM dbo.tHE_SetSubjContact c WHERE c.acUserId = @login AND @login <> N'') AS SamId;
