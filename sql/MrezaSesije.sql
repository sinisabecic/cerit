-- Racunari na mrezi (4.18.0): sa kojih adresa su sada otvorene sesije na ovom serveru, naziv racunara i korisnik Pantheona.
-- Samo citanje. Za tudje sesije treba VIEW SERVER STATE (kao i za Sesije i odjava). Kod: 36-Mreza.ps1.
SELECT DISTINCT
       c.client_net_address                         AS Ip,
       ISNULL(s.host_name, N'')                     AS Racunar,
       ISNULL(u.acSubject, N'')                     AS Korisnik
FROM sys.dm_exec_sessions s
    JOIN sys.dm_exec_connections c ON c.session_id = s.session_id
    OUTER APPLY (SELECT TOP 1 LTRIM(RTRIM(t.acSubject)) AS acSubject FROM dbo.tPA_User t WITH (NOLOCK) WHERE t.acUserId = s.login_name) u
WHERE s.is_user_process = 1
  AND c.client_net_address LIKE '%.%.%.%';
