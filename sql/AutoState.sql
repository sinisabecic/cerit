SET NOCOUNT ON;
IF OBJECT_ID('dbo._AutoKill_Postavke', 'U') IS NULL
   OR OBJECT_ID('dbo._AutoKill_Korisnici', 'U') IS NULL
   OR OBJECT_ID('dbo._AutoKill_Log', 'U') IS NULL
BEGIN
    SELECT CAST(0 AS bit) AS Instalirano;
    RETURN;
END

DECLARE @jobStanje int = NULL, @agent nvarchar(60) = NULL;   -- job: NULL = nepoznato, -1 = ne postoji, 0 = iskljucen, 1 = ukljucen
BEGIN TRY
    SET @jobStanje = ISNULL((SELECT TOP 1 CAST(j.enabled AS int) FROM msdb.dbo.sysjobs j WHERE j.name = @job), -1);
END TRY
BEGIN CATCH
    SET @jobStanje = NULL;
END CATCH
BEGIN TRY
    SELECT TOP 1 @agent = status_desc FROM sys.dm_server_services WHERE servicename LIKE N'SQL Server Agent%';
END TRY
BEGIN CATCH
    SET @agent = NULL;
END CATCH

SELECT
    CAST(1 AS bit)                                AS Instalirano,
    p.anAktivno                                   AS Glavni,
    p.anMinutaNeaktivnosti                        AS Minuta,
    CONVERT(char(5), p.adVrijemeOd, 108)          AS VrijemeOd,
    CONVERT(char(5), p.adVrijemeDo, 108)          AS VrijemeDo,
    CAST(CASE WHEN CAST(GETDATE() AS time(0)) BETWEEN p.adVrijemeOd AND p.adVrijemeDo
              THEN 1 ELSE 0 END AS bit)           AS UPeriodu,
    @jobStanje                                    AS JobStanje,
    @agent                                        AS Agent,
    CAST(SERVERPROPERTY('EngineEdition') AS int)  AS Edicija,
    (SELECT COUNT(DISTINCT u.acUserId)
       FROM dbo.tPA_User u
            JOIN dbo._AutoKill_Korisnici k ON k.anUserId = u.anUserId
      WHERE k.anAktivno = 1)                      AS Ukljuceno,
    (SELECT COUNT(DISTINCT u.acUserId) FROM dbo.tPA_User u) AS Ukupno,
    (SELECT COUNT(DISTINCT l.acLogin)
       FROM dbo._AutoKill_Log l
      WHERE l.adVrijeme >= CAST(CAST(GETDATE() AS date) AS datetime)
        AND l.acRezultat = N'OK')                 AS Danas
FROM dbo._AutoKill_Postavke p
WHERE p.anId = 1;

SELECT DISTINCT LOWER(u.acUserId) AS Korisnik
FROM dbo.tPA_User u
    JOIN dbo._AutoKill_Korisnici k ON k.anUserId = u.anUserId
WHERE k.anAktivno = 1;

SELECT TOP 12 l.adVrijeme, l.acLogin, l.acHost, l.anMinutaNeaktivan, l.acRezultat
FROM dbo._AutoKill_Log l
ORDER BY l.anQid DESC;
