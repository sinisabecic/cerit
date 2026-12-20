SET NOCOUNT ON;
SET ARITHABORT ON;      -- Kontakti imaju indeks nad izracunatom kolonom
-- Brisanje oznacenih zapisa (Problemi i rjesenja / Kontakti). __TABELA__ zamjenjuje aplikacija (fiksan naziv, ne unos korisnika).
DELETE FROM __TABELA__ WHERE anId IN (SELECT x.i.value('.', 'int') FROM @ids.nodes('/r/i') x(i));
SELECT @@ROWCOUNT AS Obrisano;
