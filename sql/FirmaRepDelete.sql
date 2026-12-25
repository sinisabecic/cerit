SET NOCOUNT ON;
-- Cer IT 4.6.0: brisanje jednog oblika ispisa. Bez transakcije - svaki korak za sebe; uslovi su ponovo u WHERE (Pantheon dozvoljava
-- brisanje, oblik nije podrazumijevani). Redom: prava korisnika, prava grupa, veze sa vrstama, pa red oblika. Ako red oblika ne
-- bude obrisan, Cer IT vraca veze i prava iz rezervne kopije napravljene prije ovoga. Dnevnici stampe (tPA_ReportLog) ostaju.
-- 4.7.0: @f = 1 - korisnik je posebno potvrdio brisanje zasticenog oblika (anCanDelete = 0); podrazumijevani se ni tada ne brise.
DECLARE @q int = NULL, @nv int = 0, @nu int = 0, @ng int = 0, @nr int = 0;
SELECT @q = anQId FROM dbo.tPA_Reports WHERE acReport = @k AND (anCanDelete = 1 OR @f = 1) AND anDefault = 0;
IF @q IS NULL
BEGIN
    SELECT -1 AS Oblik, 0 AS Veze, 0 AS Korisnici, 0 AS Grupe;
    RETURN;
END
IF OBJECT_ID('dbo.tPA_ReportsUserSecurity', 'U') IS NOT NULL
BEGIN
    DELETE FROM dbo.tPA_ReportsUserSecurity WHERE anReportId = @q;
    SET @nu = @@ROWCOUNT;
END
IF OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity', 'U') IS NOT NULL
BEGIN
    DELETE FROM dbo.tPA_ReportsUserGroupSecurity WHERE anReportId = @q;
    SET @ng = @@ROWCOUNT;
END
IF OBJECT_ID('dbo.tPA_ReportDocType', 'U') IS NOT NULL
BEGIN
    DELETE FROM dbo.tPA_ReportDocType WHERE acReport = @k;
    SET @nv = @@ROWCOUNT;
END
DELETE FROM dbo.tPA_Reports WHERE acReport = @k AND anQId = @q AND (anCanDelete = 1 OR @f = 1) AND anDefault = 0;
SET @nr = @@ROWCOUNT;
SELECT @nr AS Oblik, @nv AS Veze, @nu AS Korisnici, @ng AS Grupe;
