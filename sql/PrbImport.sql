SET NOCOUNT ON;
-- Uvoz problema iz Excela. Id = postojeci problem koji se dopunjuje (neprazna vrijednost zamjenjuje postojecu, prazna ne
-- mijenja nista); bez Id = novi problem. Koji je red novi, a koji dopuna, odredjuje aplikacija (broj u koloni A ili ista
-- oblast i problem), pa se problem ne duplira.
DECLARE @t TABLE (Poz int, Id int, Oblast nvarchar(200), Problem nvarchar(max), Rjesenje nvarchar(max), Status nvarchar(40));
INSERT INTO @t (Poz, Id, Oblast, Problem, Rjesenje, Status)
SELECT x.i.value('(Poz/text())[1]', 'int'),
       x.i.value('(Id/text())[1]', 'int'),
       ISNULL(x.i.value('(Oblast/text())[1]', 'nvarchar(200)'), N''),
       ISNULL(x.i.value('(Problem/text())[1]', 'nvarchar(max)'), N''),
       ISNULL(x.i.value('(Rjesenje/text())[1]', 'nvarchar(max)'), N''),
       ISNULL(x.i.value('(Status/text())[1]', 'nvarchar(40)'), N'')
FROM @x.nodes('/r/i') x(i);
DECLARE @upd int = 0, @ins int = 0;
UPDATE p
SET acOblast = CASE WHEN x.Oblast <> N'' THEN x.Oblast ELSE p.acOblast END,
        acProblem = CASE WHEN x.Problem <> N'' THEN x.Problem ELSE p.acProblem END,
        acRjesenje = CASE WHEN x.Rjesenje <> N'' THEN x.Rjesenje ELSE p.acRjesenje END,
    adTimeChg = GETDATE(), acUserChg = @user
FROM dbo._CerIT_Problemi p
    JOIN @t x ON x.Id = p.anId
WHERE (x.Oblast <> N'' AND x.Oblast COLLATE Latin1_General_BIN2 <> p.acOblast COLLATE Latin1_General_BIN2)
       OR (x.Problem <> N'' AND x.Problem COLLATE Latin1_General_BIN2 <> p.acProblem COLLATE Latin1_General_BIN2)
       OR (x.Rjesenje <> N'' AND x.Rjesenje COLLATE Latin1_General_BIN2 <> p.acRjesenje COLLATE Latin1_General_BIN2);
SET @upd = @@ROWCOUNT;
INSERT INTO dbo._CerIT_Problemi (acOblast, acProblem, acRjesenje, acStatus, acZastavica, adTimeIns, acUserIns, adTimeChg, acUserChg)
SELECT x.Oblast, x.Problem, x.Rjesenje, CASE WHEN x.Status <> N'' THEN x.Status WHEN x.Rjesenje <> N'' THEN N'Riješeno' ELSE N'Otvoreno' END,
       N'', GETDATE(), @user, GETDATE(), @user
FROM @t x
WHERE x.Id IS NULL AND x.Problem <> N''
ORDER BY x.Poz;
SET @ins = @@ROWCOUNT;
SELECT @ins AS Dodato, @upd AS Izmijenjeno;
