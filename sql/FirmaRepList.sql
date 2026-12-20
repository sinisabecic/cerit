SET NOCOUNT ON;
SELECT CAST(0 AS bit) AS Oznaci, r.acReport AS Sifra, ISNULL(r.acName, '') AS Naziv, ISNULL(r.acFormName, '') AS Forma,
       ISNULL(CAST(r.acDocTypes AS varchar(4000)), '') AS Vrste, ISNULL(r.acActive, '') AS Aktivan,
       CAST(ISNULL(DATALENGTH(r.acReportData), 0) / 1024.0 AS decimal(19, 1)) AS KB, r.adTimeChg AS Izmijenjen,
       CAST('' AS varchar(40)) AS Format, CAST('' AS varchar(5)) AS LogoKomp, CAST('' AS varchar(5)) AS Prilagodjeni,
       CAST('' AS varchar(5)) AS Tekstovi, CAST(NULL AS int) AS Slike
FROM dbo.tPA_Reports r
WHERE @q = '' OR r.acReport LIKE @q OR r.acName LIKE @q OR r.acFormName LIKE @q OR CAST(r.acDocTypes AS varchar(max)) LIKE @q
ORDER BY r.acReport;
