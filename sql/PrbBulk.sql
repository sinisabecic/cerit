SET NOCOUNT ON;
-- Upis vise zapisa odjednom (uvoz iz Excela, prenos starih JSON podataka). @x = <r><i><Poz/><Oblast/>...</i></r>
-- @zadrziBr = 1: zadrzavaju se brojevi (Id) iz starih podataka (samo za prenos u praznu tabelu).
DECLARE @t TABLE (Poz int, Id int, Oblast nvarchar(200), Problem nvarchar(max), Rjesenje nvarchar(max), Status nvarchar(40),
                  Zastavica nvarchar(40), Dodato datetime, Izmijenjeno datetime, Autor nvarchar(128));
INSERT INTO @t (Poz, Id, Oblast, Problem, Rjesenje, Status, Zastavica, Dodato, Izmijenjeno, Autor)
SELECT x.i.value('(Poz/text())[1]', 'int'),
       x.i.value('(Id/text())[1]', 'int'),
       ISNULL(x.i.value('(Oblast/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Problem/text())[1]', 'nvarchar(max)'), N''),
       ISNULL(x.i.value('(Rjesenje/text())[1]', 'nvarchar(max)'), N''),
       ISNULL(x.i.value('(Status/text())[1]', 'nvarchar(40)'), N'Riješeno'),
       ISNULL(x.i.value('(Zastavica/text())[1]', 'nvarchar(40)'), N''),
       x.i.value('(Dodato/text())[1]', 'datetime'),
       x.i.value('(Izmijenjeno/text())[1]', 'datetime'),
       x.i.value('(Autor/text())[1]', 'nvarchar(128)')
FROM @x.nodes('/r/i') x(i);
DECLARE @n int = 0;
IF @zadrziBr = 1
BEGIN
    SET IDENTITY_INSERT dbo._CerIT_Problemi ON;
    INSERT INTO dbo._CerIT_Problemi (anId, acOblast, acProblem, acRjesenje, acStatus, acZastavica, adTimeIns, acUserIns, adTimeChg, acUserChg)
    SELECT Id, Oblast, Problem, Rjesenje, Status, Zastavica, ISNULL(Dodato, GETDATE()), ISNULL(NULLIF(Autor, N''), @user), ISNULL(Izmijenjeno, GETDATE()), @user
    FROM @t ORDER BY Id;
    SET @n = @@ROWCOUNT;
    SET IDENTITY_INSERT dbo._CerIT_Problemi OFF;
END
ELSE
BEGIN
    INSERT INTO dbo._CerIT_Problemi (acOblast, acProblem, acRjesenje, acStatus, acZastavica, adTimeIns, acUserIns, adTimeChg, acUserChg)
    SELECT Oblast, Problem, Rjesenje, Status, Zastavica, GETDATE(), @user, GETDATE(), @user
    FROM @t ORDER BY Poz;
    SET @n = @@ROWCOUNT;
END
SELECT @n AS Upisano;
