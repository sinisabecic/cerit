SET NOCOUNT ON;
-- Cer IT 3.51.0: podaci za izmjenu uloga vise SQL prijava odjednom (Sifarnici - SQL prijave - Opcije / desni klik). Samo citanje.
-- @logins (xml <r><i>prijava</i></r>). t0: uloge u ovoj bazi + koliko izabranih prijava je clan (direktno); t1: uloge na
-- serveru + isto; t2: izabrane prijave (korisnik u bazi, korisnik Pantheona, sysadmin); t3: prava trenutnog naloga.
DECLARE @L TABLE (Login nvarchar(128) COLLATE DATABASE_DEFAULT PRIMARY KEY, Sid varbinary(85), Tip char(1), Pid int, DbUid int, DbUser sysname NULL);
INSERT INTO @L (Login) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'nvarchar(128)'))) FROM @logins.nodes('/r/i') x(i);
UPDATE l SET Sid = sp.sid, Tip = sp.type, Pid = sp.principal_id
FROM @L l JOIN sys.server_principals sp ON sp.name COLLATE DATABASE_DEFAULT = l.Login AND sp.type IN ('S', 'U', 'G');
UPDATE l SET DbUid = dp.principal_id, DbUser = dp.name
FROM @L l JOIN sys.database_principals dp ON dp.sid = l.Sid AND dp.type IN ('S', 'U', 'G');
SELECT p.name AS Uloga,
       (SELECT COUNT(*) FROM @L l JOIN sys.database_role_members m ON m.member_principal_id = l.DbUid AND m.role_principal_id = p.principal_id) AS Clanova
FROM sys.database_principals p
WHERE p.type = 'R' AND p.name <> 'public'
ORDER BY CASE p.name WHEN 'PAUserRole' THEN 0 WHEN 'PAAdminRole' THEN 1 WHEN 'db_owner' THEN 2 ELSE 3 END, p.name;
SELECT r.name AS Uloga,
       (SELECT COUNT(*) FROM @L l JOIN sys.server_role_members m ON m.member_principal_id = l.Pid AND m.role_principal_id = r.principal_id) AS Clanova
FROM sys.server_principals r
WHERE r.type = 'R' AND r.name <> 'public' AND r.name NOT LIKE '##%'
ORDER BY CASE r.name WHEN 'sysadmin' THEN 0 ELSE 1 END, r.name;
SELECT l.Login, CASE l.Tip WHEN 'S' THEN 'SQL' WHEN 'U' THEN 'Windows' WHEN 'G' THEN 'Windows grupa' ELSE '' END AS Tip,
       CAST(CASE WHEN l.Sid IS NULL THEN 0 ELSE 1 END AS bit) AS Postoji, ISNULL(l.DbUser, N'') AS KorisnikBaze,
       CAST(CASE WHEN EXISTS (SELECT 1 FROM dbo.tHE_SetSubjContact c WHERE c.acUserId = l.Login) THEN 1 ELSE 0 END AS bit) AS Pantheon,
       CAST(ISNULL(IS_SRVROLEMEMBER('sysadmin', l.Login), 0) AS bit) AS Sysadmin
FROM @L l ORDER BY l.Login;
SELECT DB_NAME() AS Baza, @@SERVERNAME AS Server, SUSER_SNAME() AS Ja,
       CAST(ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) AS bit) AS JaSysadmin,
       CAST(CASE WHEN ISNULL(IS_SRVROLEMEMBER('sysadmin'), 0) = 1 OR ISNULL(HAS_PERMS_BY_NAME(NULL, NULL, 'ALTER ANY SERVER ROLE'), 0) = 1 THEN 1 ELSE 0 END AS bit) AS PravoServer,
       CAST(ISNULL(HAS_PERMS_BY_NAME(DB_NAME(), 'DATABASE', 'ALTER ANY USER'), 0) AS bit) AS PravoKorisnik;
