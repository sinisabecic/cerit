SET NOCOUNT ON;
DECLARE @n int = 0;

UPDATE k
SET k.anAktivno = @val, k.adTimeChg = GETDATE(), k.acUserChg = @who
FROM dbo._AutoKill_Korisnici k
WHERE k.anAktivno <> @val
  AND (@val = 0 OR NOT EXISTS (SELECT 1 FROM dbo.tPA_User u WHERE u.anUserId = k.anUserId AND u.acUserId = @self));
SET @n = @@ROWCOUNT;

IF @val = 1
BEGIN
    INSERT INTO dbo._AutoKill_Korisnici (anUserId, anAktivno, adTimeChg, acUserChg)
    SELECT u.anUserId, 1, GETDATE(), @who
    FROM dbo.tPA_User u
    WHERE u.acUserId <> @self
      AND NOT EXISTS (SELECT 1 FROM dbo._AutoKill_Korisnici k WHERE k.anUserId = u.anUserId);
    SET @n = @n + @@ROWCOUNT;
END

SELECT @n AS Izmijenjeno;
