-- * [READ] - Neispravne nabavne (zalihe) cijene na stavkama izlaznih dokumenata   (provjera za zaradu / RUC u izvještajima)
-- ? Skripta SAMO CITA (SELECT) - nista ne mijenja, bez transakcija. Citanje bez zakljucavanja (NOLOCK).
-- ? Isto pravilo kao Posalji-Izvjestaje.ps1 1.35.0 (Cer IT 3.69.0): nabavna cijena stavke (tHE_MoveItem.anStockPrice) je
-- ? neispravna ako je negativna, ako je 1.000.000.000 ili veca, ako je nabavna vrijednost stavke (kolicina x cijena) veca od
-- ? 50 x vrijednost stavke bez PDV, ili ako stavka bez prodajne vrijednosti (0) ima vise od 100.000 nabavne. Za takve stavke
-- ? izvjestaji racunaju zaradu 0 i to pisu u napomeni mejla. Uzrok je obicno prosjecna cijena zaliha koja "eksplodira" kad
-- ? zaliha padne na vrlo malu kolicinu (npr. 0,0001) a vrijednost zalihe ostane - u Pantheonu se ispravlja preracunom zaliha.
-- ! Pokreni u Pantheon bazi (CEROVO). Period i vrste dokumenata se mijenjaju u koraku 0.

SET NOCOUNT ON;

-- =====================================================================
-- 0. Period i vrste dokumenata (izlazni dokumenti: vrste koje pocinju sa 3)
-- =====================================================================
DECLARE @od date = DATEFROMPARTS(YEAR(GETDATE()), 1, 1);          -- od (ukljucujuci)
DECLARE @do date = DATEADD(DAY, 1, CAST(GETDATE() AS date));       -- do (ne ukljucujuci) = sutra
DECLARE @vrsta varchar(10) = '3%';                                 -- obrazac vrste dokumenta (npr. '3%' ili '3005')

IF OBJECT_ID('tempdb..#n') IS NOT NULL DROP TABLE #n;
SELECT m.acKey, m.acKeyView, m.acDocType, CAST(m.adDate AS date) AS Datum, m.acIssuer, mi.anNo, mi.acIdent,
       ISNULL(mi.acName, N'') AS Naziv, mi.anQty, mi.anStockPrice, ISNULL(mi.anPVVATBase, 0) AS BezPDV,
       mi.anQty * mi.anStockPrice AS NabavnaStavke
INTO #n
FROM dbo.tHE_Move m WITH (NOLOCK)
    JOIN dbo.tHE_MoveItem mi WITH (NOLOCK) ON mi.acKey = m.acKey
WHERE m.adDate >= @od AND m.adDate < @do
  AND m.acDocType LIKE @vrsta
  AND ISNULL(mi.anStockPrice, 0) <> 0
  AND (mi.anStockPrice < 0 OR mi.anStockPrice >= 1e9 OR ABS(mi.anQty * mi.anStockPrice) >= 1e12
       OR (ABS(ISNULL(mi.anPVVATBase, 0)) >= 0.01 AND ABS(mi.anQty * mi.anStockPrice) > 50 * ABS(mi.anPVVATBase))
       OR (ABS(ISNULL(mi.anPVVATBase, 0)) < 0.01 AND ABS(mi.anQty * mi.anStockPrice) > 100000));


-- =====================================================================
-- 1. Ukupno
-- =====================================================================
-- * [READ] Koliko stavki ima neispravnu nabavnu cijenu u periodu
SELECT COUNT(*) AS Stavki, COUNT(DISTINCT acKey) AS Dokumenata, COUNT(DISTINCT acIdent) AS Artikala,
       CAST(SUM(BezPDV) AS decimal(19, 2)) AS VrijednostBezPDV,
       STR(SUM(NabavnaStavke), 30, 2) AS NabavnaPoPantheonu
FROM #n;


-- =====================================================================
-- 2. Po artiklu (sa trenutnom prosjecnom cijenom zaliha)
-- =====================================================================
-- * [READ] Artikli sa neispravnom nabavnom cijenom: koliko stavki, najveca cijena, trenutna zaliha i prosjecna cijena zaliha
SELECT n.acIdent AS Ident, MAX(n.Naziv) AS Naziv, COUNT(*) AS Stavki,
       STR(MAX(n.anStockPrice), 30, 4) AS NajvecaNabavnaCijena,
       CAST(SUM(n.BezPDV) AS decimal(19, 2)) AS VrijednostBezPDV,
       CAST(MAX(st.Zaliha) AS decimal(19, 6)) AS ZalihaSada,
       STR(MAX(st.Prosjek), 30, 4) AS ProsjecnaCijenaZalihaSada,
       MIN(n.Datum) AS PrviDatum, MAX(n.Datum) AS ZadnjiDatum
FROM #n n
    OUTER APPLY (SELECT SUM(s.anStock) AS Zaliha,
                        CASE WHEN SUM(s.anStock) <> 0 THEN SUM(s.anValue) / SUM(s.anStock) END AS Prosjek
                 FROM dbo.tHE_Stock s WITH (NOLOCK) WHERE s.acIdent = n.acIdent) st
GROUP BY n.acIdent
ORDER BY MAX(n.anStockPrice) DESC;


-- =====================================================================
-- 3. Stavke (najvise 500, najveca nabavna cijena prva)
-- =====================================================================
-- * [READ] Stavke sa neispravnom nabavnom cijenom
SELECT TOP (500) n.acKeyView AS Dokument, n.acDocType AS Vrsta, n.Datum, n.acIssuer AS Objekat, n.anNo AS Stavka,
       n.acIdent AS Ident, n.Naziv, CAST(n.anQty AS decimal(19, 3)) AS Kolicina,
       STR(n.anStockPrice, 30, 4) AS NabavnaCijena, CAST(n.BezPDV AS decimal(19, 2)) AS VrijednostBezPDV,
       STR(n.NabavnaStavke, 30, 2) AS NabavnaVrijednost
FROM #n n
ORDER BY ABS(n.anStockPrice) DESC;

DROP TABLE #n;
