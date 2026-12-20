SET NOCOUNT ON;
-- Cer IT 3.47.0: Sifarnici - SQL prijave: prijave na SQL Server (sys.server_principals) - tip, ukljucena, podrazumijevana
-- baza, pravila / istek lozinke, prijava BEZ lozinke (PWDCOMPARE - samo uz pravo CONTROL SERVER, inace "?"), zakljucana,
-- korisnik u ovoj bazi i njegove uloge, administrator servera, korisnik Pantheona sa tim loginom. Samo citanje.
-- Bez sistemskih prijava (##...##, NT SERVICE\, NT AUTHORITY\). COLLATE DATABASE_DEFAULT: kolacija servera i baze mogu da se razlikuju.
-- 3.49.0: veze prijava sa korisnicima Pantheona (dbo._CerIT_Prijave, ako je SETUP_-_Cer_IT_prijave.sql pokrenut)
DECLARE @veza TABLE (acLogin nvarchar(128) COLLATE DATABASE_DEFAULT PRIMARY KEY, anUserID int);
IF OBJECT_ID('dbo._CerIT_Prijave', 'U') IS NOT NULL INSERT INTO @veza (acLogin, anUserID) SELECT acLogin, anUserID FROM dbo._CerIT_Prijave;
SELECT
    CAST(0 AS bit)                                                              AS Oznaci,
    sp.name COLLATE DATABASE_DEFAULT                                            AS Login,
    CASE sp.type WHEN 'S' THEN 'SQL' WHEN 'U' THEN 'Windows' WHEN 'G' THEN 'Windows grupa' ELSE sp.type_desc COLLATE DATABASE_DEFAULT END AS Tip,
    CASE WHEN sp.is_disabled = 1 THEN 'NE' ELSE 'DA' END                        AS Aktivan,
    ISNULL(sp.default_database_name COLLATE DATABASE_DEFAULT, '')               AS PodrazumijevanaBaza,
    CASE WHEN sp.type <> 'S' THEN '' WHEN sl.is_policy_checked = 1 THEN 'DA' ELSE 'NE' END     AS PravilaLozinke,
    CASE WHEN sp.type <> 'S' THEN '' WHEN sl.is_expiration_checked = 1 THEN 'DA' ELSE 'NE' END AS IstekLozinke,
    CASE WHEN sp.type <> 'S' THEN '' WHEN sl.password_hash IS NULL THEN '?'
         WHEN PWDCOMPARE(N'', sl.password_hash) = 1 THEN 'DA' ELSE 'NE' END     AS BezLozinke,
    CASE WHEN sp.type <> 'S' THEN '' WHEN CAST(LOGINPROPERTY(sp.name, 'IsLocked') AS int) = 1 THEN 'DA' ELSE 'NE' END AS Zakljucan,
    CASE WHEN sp.type = 'S' THEN CAST(LOGINPROPERTY(sp.name, 'PasswordLastSetTime') AS datetime) END AS LozinkaPostavljena,
    CASE WHEN ISNULL(IS_SRVROLEMEMBER('sysadmin', sp.name), 0) = 1 THEN 'DA' ELSE 'NE' END     AS Sysadmin,
    ISNULL(dp.name, '')                                                         AS KorisnikBaze,
    ISNULL(r.Uloge, '')                                                         AS Uloge,
    c.anUserID                                                                  AS PantheonId,
    ISNULL(LTRIM(RTRIM(ISNULL(c.acName, N'') + N' ' + ISNULL(c.acSurname, N''))), N'') AS PantheonKorisnik,
    CASE WHEN c.anUserID IS NULL THEN '' WHEN c.acActive = 'T' THEN 'DA' ELSE 'NE' END AS PantheonAktivan,
    CASE WHEN c.anUserID IS NOT NULL THEN c.acUserId + N' (prijava)'
         WHEN vc.anUserID IS NOT NULL THEN vc.acUserId + N' (povezana)' ELSE N'' END AS Evidencija,
    sp.create_date                                                              AS Kreiran,
    sp.modify_date                                                              AS Izmijenjen,
    UPPER(CONCAT(sp.name COLLATE DATABASE_DEFAULT, ' ', sp.type_desc COLLATE DATABASE_DEFAULT, ' ', sp.default_database_name COLLATE DATABASE_DEFAULT, ' ', dp.name, ' ', r.Uloge, ' ', c.acName, ' ', c.acSurname, ' ', vc.acUserId)) AS Trazi
FROM sys.server_principals sp
    LEFT JOIN sys.sql_logins sl ON sl.principal_id = sp.principal_id
    LEFT JOIN sys.database_principals dp ON dp.sid = sp.sid AND dp.type IN ('S', 'U', 'G')
    OUTER APPLY (SELECT STRING_AGG(CAST(rp.name AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY rp.name) AS Uloge
                 FROM sys.database_role_members m
                     JOIN sys.database_principals rp ON rp.principal_id = m.role_principal_id
                 WHERE m.member_principal_id = dp.principal_id) r
    OUTER APPLY (SELECT TOP 1 x.anUserID, x.acName, x.acSurname, x.acActive, x.acUserId FROM dbo.tHE_SetSubjContact x WHERE x.acUserId = sp.name COLLATE DATABASE_DEFAULT) c
    OUTER APPLY (SELECT TOP 1 x.anUserID, x.acUserId FROM @veza v JOIN dbo.tHE_SetSubjContact x ON x.anUserID = v.anUserID
                 WHERE v.acLogin = sp.name COLLATE DATABASE_DEFAULT) vc
WHERE sp.type IN ('S', 'U', 'G') AND sp.name NOT LIKE '##%' AND sp.name NOT LIKE 'NT SERVICE\%' AND sp.name NOT LIKE 'NT AUTHORITY\%'
  AND (@key IS NULL OR sp.name = @key)
ORDER BY CASE WHEN sp.type = 'S' THEN 0 ELSE 1 END, sp.name;
