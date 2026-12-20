UPDATE dbo._AutoKill_Postavke
SET anMinutaNeaktivnosti = @min, adVrijemeOd = @od, adVrijemeDo = @do,
    adTimeChg = GETDATE(), acUserChg = @who
WHERE anId = 1;
