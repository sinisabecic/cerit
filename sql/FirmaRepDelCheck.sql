SET NOCOUNT ON;
-- Cer IT 4.6.0: provjera prije brisanja oblika ispisa (samo citanje). Za svaku sifru iz @k (xml /r/i): sta Pantheon dozvoljava
-- (anCanDelete, anDefault), veze sa vrstama i prava (brisu se zajedno sa oblikom), Pantheonov meni izvjestaja (tPA_SysReport...)
-- i ostale reference iz tPA_SysRef i stranih kljuceva (ako imaju redova - oblik se ne brise). Dnevnici stampe se ne diraju.
IF OBJECT_ID('tempdb..#cerK') IS NOT NULL DROP TABLE #cerK;
IF OBJECT_ID('tempdb..#cerR') IS NOT NULL DROP TABLE #cerR;
CREATE TABLE #cerK (Sifra varchar(3) COLLATE DATABASE_DEFAULT NOT NULL PRIMARY KEY, QId int NULL);
CREATE TABLE #cerR (Sifra varchar(3) COLLATE DATABASE_DEFAULT NOT NULL, Izvor nvarchar(300) COLLATE DATABASE_DEFAULT NOT NULL, Broj int NOT NULL);
INSERT INTO #cerK (Sifra, QId)
SELECT r.acReport, r.anQId FROM dbo.tPA_Reports r
WHERE r.acReport IN (SELECT x.i.value('.', 'varchar(3)') FROM @k.nodes('/r/i') x(i));
IF OBJECT_ID('dbo.tPA_ReportDocType', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'VEZA', COUNT(*) FROM dbo.tPA_ReportDocType d JOIN #cerK k ON k.Sifra = d.acReport GROUP BY k.Sifra;
IF OBJECT_ID('dbo.tPA_ReportsUserSecurity', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'KORISNICI', COUNT(*) FROM dbo.tPA_ReportsUserSecurity s JOIN #cerK k ON k.QId = s.anReportId GROUP BY k.Sifra;
IF OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'GRUPE', COUNT(*) FROM dbo.tPA_ReportsUserGroupSecurity s JOIN #cerK k ON k.QId = s.anReportId GROUP BY k.Sifra;
IF OBJECT_ID('dbo.tPA_SysReport', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'MENI', COUNT(*) FROM dbo.tPA_SysReport s JOIN #cerK k ON k.Sifra = s.acReport GROUP BY k.Sifra;
IF OBJECT_ID('dbo.tPA_SysReportObject', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'MENI', COUNT(*) FROM dbo.tPA_SysReportObject s JOIN #cerK k ON k.Sifra = s.acReport GROUP BY k.Sifra;
IF OBJECT_ID('dbo.tPA_SysReportOrg', 'U') IS NOT NULL
    INSERT INTO #cerR SELECT k.Sifra, N'MENI', COUNT(*) FROM dbo.tPA_SysReportOrg s JOIN #cerK k ON k.Sifra = s.acReport GROUP BY k.Sifra;
-- ostale reference: Pantheonov registar veza (tPA_SysRef) i strani kljucevi na tPA_Reports (jedna kolona; acReport ili anQId)
DECLARE @refs TABLE (Tbl sysname NOT NULL, Col sysname NOT NULL, MCol sysname NOT NULL);
IF OBJECT_ID('dbo.tPA_SysRef', 'U') IS NOT NULL
    INSERT INTO @refs (Tbl, Col, MCol)
    SELECT DISTINCT s.acDetailTable, s.acDetailField, s.acMasterField FROM dbo.tPA_SysRef s
    WHERE s.acMasterTable = 'tPA_Reports' AND CHARINDEX(',', s.acDetailField) = 0 AND CHARINDEX(',', s.acMasterField) = 0;
INSERT INTO @refs (Tbl, Col, MCol)
SELECT OBJECT_NAME(fk.parent_object_id), pc.name, rc.name
FROM sys.foreign_keys fk
JOIN sys.foreign_key_columns fc ON fc.constraint_object_id = fk.object_id
JOIN sys.columns pc ON pc.object_id = fc.parent_object_id AND pc.column_id = fc.parent_column_id
JOIN sys.columns rc ON rc.object_id = fc.referenced_object_id AND rc.column_id = fc.referenced_column_id
WHERE fk.referenced_object_id = OBJECT_ID('dbo.tPA_Reports')
  AND (SELECT COUNT(*) FROM sys.foreign_key_columns z WHERE z.constraint_object_id = fk.object_id) = 1;
DECLARE @tb sysname, @cl sysname, @mc sysname, @s nvarchar(max);
DECLARE cerRef CURSOR LOCAL FAST_FORWARD FOR
    SELECT DISTINCT Tbl, Col, MCol FROM @refs
    WHERE Tbl NOT IN ('tPA_Reports', 'tPA_ReportDocType', 'tPA_ReportsUserSecurity', 'tPA_ReportsUserGroupSecurity', 'tPA_ReportLog', 'tPA_ReportMailLog',
                      'tPA_SysReport', 'tPA_SysReportObject', 'tPA_SysReportOrg')
      AND MCol IN ('acReport', 'anQId');
OPEN cerRef;
FETCH NEXT FROM cerRef INTO @tb, @cl, @mc;
WHILE @@FETCH_STATUS = 0
BEGIN
    IF OBJECT_ID(N'dbo.' + QUOTENAME(@tb), 'U') IS NOT NULL AND COL_LENGTH(N'dbo.' + QUOTENAME(@tb), @cl) IS NOT NULL
    BEGIN
        SET @s = N'INSERT INTO #cerR SELECT k.Sifra, N''' + REPLACE(@tb + N'.' + @cl, N'''', N'''''') + N''', COUNT(*) FROM dbo.' + QUOTENAME(@tb) +
                 N' t JOIN #cerK k ON t.' + QUOTENAME(@cl) + N' = k.' + CASE WHEN @mc = 'anQId' THEN N'QId' ELSE N'Sifra' END + N' GROUP BY k.Sifra;';
        BEGIN TRY
            EXEC sp_executesql @s;
        END TRY
        BEGIN CATCH
            INSERT INTO #cerR VALUES ('???', LEFT(@tb + N'.' + @cl + N': ' + ERROR_MESSAGE(), 300), 0);
        END CATCH
    END
    FETCH NEXT FROM cerRef INTO @tb, @cl, @mc;
END
CLOSE cerRef;
DEALLOCATE cerRef;
SELECT r.acReport AS Sifra, ISNULL(r.acName, '') AS Naziv, r.anQId AS QId, CAST(r.anCanDelete AS int) AS MozeBrisanje, CAST(r.anDefault AS int) AS Podrazumijevani,
       ISNULL(r.acActive, '') AS Aktivan,
       ISNULL((SELECT SUM(x.Broj) FROM #cerR x WHERE x.Sifra = r.acReport AND x.Izvor = N'VEZA'), 0) AS VezaVrsta,
       ISNULL((SELECT SUM(x.Broj) FROM #cerR x WHERE x.Sifra = r.acReport AND x.Izvor = N'KORISNICI'), 0) AS PravaKorisnika,
       ISNULL((SELECT SUM(x.Broj) FROM #cerR x WHERE x.Sifra = r.acReport AND x.Izvor = N'GRUPE'), 0) AS PravaGrupa,
       ISNULL((SELECT SUM(x.Broj) FROM #cerR x WHERE x.Sifra = r.acReport AND x.Izvor = N'MENI'), 0) AS Meni
FROM dbo.tPA_Reports r JOIN #cerK k ON k.Sifra = r.acReport
ORDER BY r.acReport;
SELECT Sifra, Izvor, Broj FROM #cerR
WHERE Izvor NOT IN (N'VEZA', N'KORISNICI', N'GRUPE', N'MENI') AND (Broj > 0 OR Sifra = '???')
ORDER BY Sifra, Izvor;
DROP TABLE #cerR;
DROP TABLE #cerK;
