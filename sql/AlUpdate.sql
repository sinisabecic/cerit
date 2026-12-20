SET NOCOUNT ON;
DECLARE @n int = 0;

UPDATE dbo.tPA_UserSetting
SET axData.modify('replace value of (/Items/Item[@Id="Autologoff"]/text())[1] with sql:variable("@val")'),
    adTimeChg = GETDATE()
WHERE acType = 'M' AND acKey = 'Program' AND anQId IN (__IDS__)
  AND axData.exist('/Items/Item[@Id="Autologoff"]/text()') = 1;
SET @n = @@ROWCOUNT;

UPDATE dbo.tPA_UserSetting
SET axData.modify('insert text {sql:variable("@val")} into (/Items/Item[@Id="Autologoff"])[1]'),
    adTimeChg = GETDATE()
WHERE acType = 'M' AND acKey = 'Program' AND anQId IN (__IDS__)
  AND axData.exist('/Items/Item[@Id="Autologoff"]') = 1
  AND axData.exist('/Items/Item[@Id="Autologoff"]/text()') = 0;
SET @n = @n + @@ROWCOUNT;

UPDATE dbo.tPA_UserSetting
SET axData.modify('insert <Item Id="Autologoff">{sql:variable("@val")}</Item> as last into (/Items)[1]'),
    adTimeChg = GETDATE()
WHERE acType = 'M' AND acKey = 'Program' AND anQId IN (__IDS__)
  AND axData.exist('/Items') = 1
  AND axData.exist('/Items/Item[@Id="Autologoff"]') = 0;
SET @n = @n + @@ROWCOUNT;

SELECT @n AS Izmijenjeno;
