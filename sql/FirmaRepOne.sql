SET NOCOUNT ON;
-- Cer IT 4.4.0: jedan oblik ispisa za pregled i uredjivanje (samo citanje) + sve sifre oblika (prijedlog slobodne sifre za kopiju).
-- Veze sa vrstama dokumenata i prava se broje samo ako tabele postoje (dinamicki, da upit radi i bez njih).
DECLARE @q int = NULL, @nv int = NULL, @nu int = NULL, @ng int = NULL;
SELECT @q = anQId FROM dbo.tPA_Reports WHERE acReport = @k;
IF OBJECT_ID('dbo.tPA_ReportDocType', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT @n = COUNT(*) FROM dbo.tPA_ReportDocType WHERE acReport = @k;', N'@n int OUTPUT, @k varchar(3)', @n = @nv OUTPUT, @k = @k;
IF OBJECT_ID('dbo.tPA_ReportsUserSecurity', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT @n = COUNT(*) FROM dbo.tPA_ReportsUserSecurity WHERE anReportId = @q;', N'@n int OUTPUT, @q int', @n = @nu OUTPUT, @q = @q;
IF OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT @n = COUNT(*) FROM dbo.tPA_ReportsUserGroupSecurity WHERE anReportId = @q;', N'@n int OUTPUT, @q int', @n = @ng OUTPUT, @q = @q;
SELECT r.acReport AS Sifra, ISNULL(r.acName, '') AS Naziv, ISNULL(r.acFormName, '') AS Forma, ISNULL(CAST(r.acDocTypes AS varchar(4000)), '') AS Vrste,
       ISNULL(r.acActive, '') AS Aktivan, CAST(r.anCanEdit AS int) AS MozeIzmjena, CAST(r.anCanDesign AS int) AS MozeDizajn, CAST(r.anCanCopy AS int) AS MozeKopija,
       CAST(r.anDefault AS int) AS Podrazumijevani, r.anQId AS QId, r.adTimeChg AS Izmijenjen, r.acReportData AS Podaci,
       @nv AS VezaVrsta, @nu AS PravaKorisnika, @ng AS PravaGrupa
FROM dbo.tPA_Reports r
WHERE r.acReport = @k;
SELECT r.acReport AS Sifra FROM dbo.tPA_Reports r;
