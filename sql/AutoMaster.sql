UPDATE dbo._AutoKill_Postavke
SET anAktivno = @val, adTimeChg = GETDATE(), acUserChg = @who
WHERE anId = 1;
