SET NOCOUNT ON;
-- 4.8.2: @m = 0 - jedan tekst (@q) u sifri, nazivu, formi i vrstama; @m = 1 - vise pojmova odjednom (ILI): tacne sifre (@k),
-- pocetak sifre (@p, LIKE) i tekst (@t, LIKE)
SELECT CAST(0 AS bit) AS Oznaci, r.acReport AS Sifra, ISNULL(r.acName, '') AS Naziv, ISNULL(r.acFormName, '') AS Forma,
       ISNULL(CAST(r.acDocTypes AS varchar(4000)), '') AS Vrste, ISNULL(r.acActive, '') AS Aktivan,
       CAST(ISNULL(DATALENGTH(r.acReportData), 0) / 1024.0 AS decimal(19, 1)) AS KB, r.adTimeChg AS Izmijenjen,
       CAST('' AS varchar(40)) AS Format, CAST('' AS varchar(5)) AS LogoKomp, CAST('' AS varchar(5)) AS Prilagodjeni,
       CAST('' AS varchar(5)) AS Tekstovi, CAST(NULL AS int) AS Slike,
       CAST(NULL AS int) AS Stampa, CAST('' AS varchar(max)) AS StampaInfo
FROM dbo.tPA_Reports r
WHERE (@m = 0 AND (ISNULL(@q, '') = '' OR r.acReport LIKE @q OR r.acName LIKE @q OR r.acFormName LIKE @q OR CAST(r.acDocTypes AS varchar(max)) LIKE @q))
   OR (@m = 1 AND (r.acReport IN (SELECT x.i.value('.', 'varchar(3)') FROM @k.nodes('/r/i') x(i))
                   OR EXISTS (SELECT 1 FROM @p.nodes('/r/i') x(i) WHERE r.acReport LIKE x.i.value('.', 'varchar(20)'))
                   OR EXISTS (SELECT 1 FROM @t.nodes('/r/i') x(i) WHERE r.acName LIKE x.i.value('.', 'varchar(120)')
                              OR r.acFormName LIKE x.i.value('.', 'varchar(120)') OR CAST(r.acDocTypes AS varchar(max)) LIKE x.i.value('.', 'varchar(120)'))))
ORDER BY r.acReport;
