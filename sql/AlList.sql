SET NOCOUNT ON;
WITH m AS (
    SELECT
        s.anQId,
        LTRIM(RTRIM(s.acUserId))                                                AS Racunar,
        s.axData.value('(/Items/Item[@Id="Autologoff"])[1]', 'nvarchar(20)')    AS Vrijednost,
        s.adTimeChg
    FROM dbo.tPA_UserSetting s
    WHERE s.acType = 'M'
      AND s.acKey = 'Program'
),
lg AS (
    SELECT
        l.acHostName,
        l.anUserId,
        l.adTime,
        ROW_NUMBER() OVER (PARTITION BY l.acHostName ORDER BY l.adTime DESC, l.anQId DESC) AS rn
    FROM dbo.tPA_SysLog l
    WHERE l.adTime >= DATEADD(DAY, -90, GETDATE())
      AND l.acHostName IN (SELECT Racunar FROM m)
),
ses AS (
    SELECT DISTINCT LTRIM(RTRIM(x.host_name)) AS host_name, x.login_name
    FROM sys.dm_exec_sessions x
    WHERE x.is_user_process = 1
      AND x.database_id = DB_ID()
      AND x.program_name LIKE '%Pantheon%'
      AND ISNULL(x.host_name, '') <> ''
)
SELECT
    CAST(0 AS bit)                              AS Oznaci,
    m.anQId                                     AS ID,
    m.Racunar,
    ISNULL(TRY_CAST(m.Vrijednost AS int), 0)    AS Minuta,
    u.acUserId                                  AS ZadnjiKorisnik,
    u.acSubject                                 AS ZadnjiIme,
    g.adTime                                    AS ZadnjeVidjen,
    o.login_name                                AS Otvoren,
    m.adTimeChg                                 AS Izmijenjeno
FROM m
    LEFT JOIN lg g ON g.acHostName = m.Racunar AND g.rn = 1
    OUTER APPLY (SELECT TOP 1 t.acUserId, t.acSubject FROM dbo.tPA_User t WHERE t.anUserId = g.anUserId) u
    OUTER APPLY (
        SELECT TOP 1 x.login_name
        FROM ses x
        WHERE m.Racunar = x.host_name
           OR (    LEN(m.Racunar) > LEN(x.host_name)
               AND LEFT(m.Racunar, LEN(x.host_name)) = x.host_name
               AND SUBSTRING(m.Racunar, LEN(x.host_name) + 1, 128) NOT LIKE '%[^0-9]%')
        ORDER BY x.login_name
    ) o
ORDER BY m.Racunar;
