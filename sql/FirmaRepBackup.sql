SET NOCOUNT ON;
-- Cer IT 4.6.0: rezervna kopija oblika prije brisanja - cijeli red iz tPA_Reports, veze sa vrstama dokumenata, prava korisnika i grupa.
-- Uvijek 4 rezultata istim redom (tabela koje nema = prazan rezultat). Iz kopije se oblik vraca dugmetom Ucitaj iz fajla u Pantheon.
DECLARE @q int = NULL;
SELECT @q = anQId FROM dbo.tPA_Reports WHERE acReport = @k;
SELECT r.* FROM dbo.tPA_Reports r WHERE r.acReport = @k;
IF OBJECT_ID('dbo.tPA_ReportDocType', 'U') IS NOT NULL SELECT d.* FROM dbo.tPA_ReportDocType d WHERE d.acReport = @k;
ELSE SELECT CAST(NULL AS varchar(3)) AS acReport WHERE 1 = 0;
IF OBJECT_ID('dbo.tPA_ReportsUserSecurity', 'U') IS NOT NULL SELECT s.* FROM dbo.tPA_ReportsUserSecurity s WHERE s.anReportId = @q;
ELSE SELECT CAST(NULL AS int) AS anReportId WHERE 1 = 0;
IF OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity', 'U') IS NOT NULL SELECT g.* FROM dbo.tPA_ReportsUserGroupSecurity g WHERE g.anReportId = @q;
ELSE SELECT CAST(NULL AS int) AS anReportId WHERE 1 = 0;
