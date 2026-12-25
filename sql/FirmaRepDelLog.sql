SET NOCOUNT ON;
-- Cer IT 4.6.0: koliko je puta oblik stampan i kada zadnji put (tPA_ReportLog, samo citanje, bez cekanja na zakljucane redove).
-- Samo informacija u potvrdi brisanja: ako upit traje predugo, potvrda ide bez toga.
SELECT l.acReport AS Sifra, COUNT(*) AS Stampi, MAX(l.adTime) AS Zadnja
FROM dbo.tPA_ReportLog l WITH (NOLOCK)
WHERE l.acReport IN (SELECT x.i.value('.', 'varchar(3)') FROM @k.nodes('/r/i') x(i))
GROUP BY l.acReport;
