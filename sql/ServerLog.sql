SET NOCOUNT ON;
IF OBJECT_ID('dbo._AutoKill_Log', 'U') IS NULL
BEGIN
    SELECT CAST(1 AS bit) AS NijeInstalirano;
    RETURN;
END

SELECT
    l.adVrijeme              AS Vrijeme,
    l.acLogin                AS Korisnik,
    u.acSubject              AS ImePrezime,
    l.acHost                 AS Racunar,
    l.acAplikacija           AS Aplikacija,
    l.anSpid                 AS Sesija,
    l.anMinutaNeaktivan      AS Neaktivan,
    l.adZadnjaAktivnost      AS ZadnjaAktivnost,
    l.acRezultat             AS Rezultat
FROM dbo._AutoKill_Log l
    OUTER APPLY (SELECT TOP 1 t.acSubject FROM dbo.tPA_User t WHERE t.acUserId = l.acLogin) u
WHERE l.adVrijeme >= CAST(CAST(GETDATE() AS date) AS datetime)
ORDER BY l.adVrijeme DESC, l.anQid DESC;
