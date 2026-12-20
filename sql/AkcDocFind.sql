SET NOCOUNT ON;
-- Cijene i akcije - DOKUMENTI: nivelacije iz Pantheona (vrste "Promjena cijene") i dokumenti Cer IT-a (uvoz, uklanjanje
-- i vracanje akcijskih popusta; dbo._CerIT_Akcije). Uz svaki dokument: broj stavki i stanje akcijskog popusta tih
-- artikala SADA u objektu (tHE_SetItemPriceForWrh). Najvise @top + 1 dokumenata.
-- @izvor = 0 svi, 1 nivelacije, 2 Cer IT
-- @od / @do = datum dokumenta (ukljucujuci @do)
-- @wh   = XML lista objekata (prazno = svi); nivelacija: objekat dokumenta, Cer IT: objekat bilo koje stavke
-- @ids / @idpat = dokument sadrzi artikal (tacni identi / obrasci sa %); @klas = klasifikacija artikla (obrasci LIKE)
-- @kor  = korisnik koji je unio dokument ili odgovorna osoba (Cer IT: Windows korisnik ili prijava) - sadrzi
-- @broj = broj dokumenta sadrzi (LIKE)
-- @pop  = 0 svi, 1 bar jedan artikal ima popust sada, 2 popust vazi danas, 3 popust istekao, 4 nijedan artikal nema popust
DECLARE @danas date = CAST(GETDATE() AS date);
DECLARE @cap int = @top * 5 + 1;            -- najvise dokumenata po izvoru prije filtera @pop
DECLARE @tIds TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tIds (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @tPat TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tPat (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @idpat.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';
DECLARE @nId int = (SELECT COUNT(*) FROM @tIds) + (SELECT COUNT(*) FROM @tPat);
DECLARE @tKl TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tKl (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @klas.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';
DECLARE @nKl int = (SELECT COUNT(*) FROM @tKl);
DECLARE @tWh TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tWh (w) SELECT DISTINCT x.i.value('.', 'varchar(30)') FROM @wh.nodes('/r/i') x(i);
DECLARE @nWh int = (SELECT COUNT(*) FROM @tWh);
DECLARE @uu TABLE (u int PRIMARY KEY);
IF @kor IS NOT NULL
    INSERT INTO @uu (u)
    SELECT x.anUserId FROM dbo.tPA_User x
    WHERE x.acUserId COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI
    UNION
    SELECT c.anUserID FROM dbo.tHE_SetSubjContact c
    WHERE c.anUserID IS NOT NULL
      AND ((LTRIM(RTRIM(c.acName)) + N' ' + LTRIM(RTRIM(c.acSurname))) COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI
           OR (LTRIM(RTRIM(c.acSurname)) + N' ' + LTRIM(RTRIM(c.acName))) COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI);
-- vrste nivelacije (promjena cijene) - isto kao u Dokumentima; naziv sa PRENOS je prenos, ne nivelacija
DECLARE @niv TABLE (v char(4) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @niv (v)
SELECT dt.acDocType FROM dbo.tPA_SetDocType dt
WHERE (UPPER(dt.acName) LIKE '%PROMJEN%CIJEN%' OR UPPER(dt.acName) LIKE '%PROMEN%CEN%' OR UPPER(dt.acName) LIKE '%NIVELAC%')
  AND UPPER(dt.acName) NOT LIKE '%PRENOS%';
DECLARE @cerit bit = CASE WHEN OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL AND OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL THEN 1 ELSE 0 END;

IF OBJECT_ID('tempdb..#d') IS NOT NULL DROP TABLE #d;
CREATE TABLE #d (Kljuc varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY, Izvor char(1), DocKey char(13) COLLATE DATABASE_DEFAULT NULL, AkcId int NULL,
                 Vrsta nvarchar(20), Broj nvarchar(30), Datum datetime, Objekti nvarchar(max), PeriodOd datetime NULL, PeriodDo datetime NULL,
                 Korisnik nvarchar(128), Opis nvarchar(500), Status nvarchar(200), Vracen bit, VezaId int NULL);
IF OBJECT_ID('tempdb..#s') IS NOT NULL DROP TABLE #s;
CREATE TABLE #s (Kljuc varchar(30) COLLATE DATABASE_DEFAULT, Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT,
                 Promjena float NULL, PopUpisan decimal(8, 4) NULL);

-- 1) nivelacije iz Pantheona (objekat je u polju kupca; ako je prazno - izdavalac)
IF @izvor IN (0, 1)
BEGIN
    INSERT INTO #d (Kljuc, Izvor, DocKey, AkcId, Vrsta, Broj, Datum, Objekti, PeriodOd, PeriodDo, Korisnik, Opis, Status, Vracen, VezaId)
    SELECT TOP (@cap)
        'N|' + m.acKey, 'N', m.acKey, NULL, N'Nivelacija', ISNULL(m.acKeyView, m.acKey), m.adDate, o.Obj, m.adDateDoc1, m.adDateDoc2,
        ISNULL(ui.acUserId, ISNULL(uc.acUserId, '')),
        LEFT(LTRIM(RTRIM(ISNULL(CAST(m.acNote AS nvarchar(max)), N''))), 500),
        LTRIM(CASE WHEN m.acVerifyStatus = 'P' THEN N'potvrđen' ELSE N'nije potvrđen' END + CASE WHEN m.acPosted = 'T' THEN N', proknjižen' ELSE N'' END),
        0, NULL
    FROM dbo.tHE_Move m
        CROSS APPLY (SELECT LTRIM(RTRIM(CASE WHEN LTRIM(RTRIM(ISNULL(m.acReceiver, ''))) <> '' THEN m.acReceiver ELSE m.acIssuer END)) AS Obj) o
        OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = m.anUserIns) ui
        OUTER APPLY (SELECT TOP 1 x.acUserId FROM dbo.tPA_User x WHERE x.anUserId = m.anClerk) uc
    WHERE m.acDocType IN (SELECT v FROM @niv)
      AND (@od IS NULL OR m.adDate >= @od)
      AND (@do IS NULL OR m.adDate < DATEADD(day, 1, @do))
      AND (@nWh = 0 OR o.Obj IN (SELECT w FROM @tWh))
      AND (@broj IS NULL OR m.acKeyView LIKE @broj OR m.acKey LIKE @broj)
      AND (@kor IS NULL OR m.anUserIns IN (SELECT u FROM @uu) OR m.anClerk IN (SELECT u FROM @uu))
      AND (@nId = 0 OR EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi
                               WHERE mi.acKey = m.acKey
                                 AND (mi.acIdent IN (SELECT i FROM @tIds) OR EXISTS (SELECT 1 FROM @tPat t WHERE mi.acIdent LIKE t.p))))
      AND (@nKl = 0 OR EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
                               WHERE mi.acKey = m.acKey AND EXISTS (SELECT 1 FROM @tKl k WHERE si.acClassif LIKE k.p)))
    ORDER BY m.adDate DESC, m.acKey DESC
    OPTION (RECOMPILE);

    INSERT INTO #s (Kljuc, Ident, Objekat, Promjena, PopUpisan)
    SELECT d.Kljuc, mi.acIdent, d.Objekti, cp.anBeatShareProcP, NULL
    FROM #d d
        JOIN dbo.tHE_MoveItem mi ON mi.acKey = d.DocKey
        LEFT JOIN dbo.vHE_MoveItemChgPrice cp ON cp.acKey = mi.acKey AND cp.anNo = mi.anNo
    WHERE d.Izvor = 'N';
END

-- 2) dokumenti Cer IT-a (samo ako je SETUP_-_Cer_IT_akcije.sql pokrenut)
IF @izvor IN (0, 2) AND @cerit = 1
BEGIN
    INSERT INTO #d (Kljuc, Izvor, DocKey, AkcId, Vrsta, Broj, Datum, Objekti, PeriodOd, PeriodDo, Korisnik, Opis, Status, Vracen, VezaId)
    SELECT TOP (@cap)
        'C|' + CONVERT(varchar(12), a.anId), 'C', NULL, a.anId, a.acVrsta, 'CI-' + CONVERT(varchar(12), a.anId), a.adVrijeme, a.acObjekti,
        pr.Od, pr.Do, ISNULL(a.acKorisnik, N''), a.acOpis,
        CASE WHEN a.acVrsta = N'Vraćanje' AND a.anVezaId IS NOT NULL THEN N'vraća CI-' + CONVERT(nvarchar(12), a.anVezaId) ELSE N'' END
        + CASE WHEN a.adVraceno IS NOT NULL
               THEN CASE WHEN a.acVrsta = N'Vraćanje' AND a.anVezaId IS NOT NULL THEN N'; ' ELSE N'' END
                    + N'vraćen ' + CONVERT(nvarchar(10), a.adVraceno, 104) + N' ' + CONVERT(nvarchar(5), a.adVraceno, 108)
                    + ISNULL(N' (' + a.acVratio + N')', N'')
               ELSE N'' END,
        CASE WHEN a.adVraceno IS NOT NULL THEN 1 ELSE 0 END, a.anVezaId
    FROM dbo._CerIT_Akcije a
        OUTER APPLY (SELECT MIN(s.adOd) AS Od, MAX(s.adDo) AS Do FROM dbo._CerIT_AkcijeStavke s WHERE s.anAkcija = a.anId) pr
    WHERE (@od IS NULL OR a.adVrijeme >= @od)
      AND (@do IS NULL OR a.adVrijeme < DATEADD(day, 1, @do))
      AND (@nWh = 0 OR EXISTS (SELECT 1 FROM dbo._CerIT_AkcijeStavke s WHERE s.anAkcija = a.anId AND s.acObjekat IN (SELECT w FROM @tWh)))
      AND (@broj IS NULL OR ('CI-' + CONVERT(varchar(12), a.anId)) LIKE @broj)
      AND (@kor IS NULL OR a.acKorisnik COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI
                        OR a.acLogin COLLATE Latin1_General_CI_AI LIKE @kor COLLATE Latin1_General_CI_AI)
      AND (@nId = 0 OR EXISTS (SELECT 1 FROM dbo._CerIT_AkcijeStavke s
                               WHERE s.anAkcija = a.anId
                                 AND (s.acIdent IN (SELECT i FROM @tIds) OR EXISTS (SELECT 1 FROM @tPat t WHERE s.acIdent LIKE t.p))))
      AND (@nKl = 0 OR EXISTS (SELECT 1 FROM dbo._CerIT_AkcijeStavke s JOIN dbo.tHE_SetItem si ON si.acIdent = s.acIdent
                               WHERE s.anAkcija = a.anId AND EXISTS (SELECT 1 FROM @tKl k WHERE si.acClassif LIKE k.p)))
    ORDER BY a.adVrijeme DESC, a.anId DESC
    OPTION (RECOMPILE);

    INSERT INTO #s (Kljuc, Ident, Objekat, Promjena, PopUpisan)
    SELECT d.Kljuc, s.acIdent, s.acObjekat, NULL, s.anPopust
    FROM #d d
        JOIN dbo._CerIT_AkcijeStavke s ON s.anAkcija = d.AkcId
    WHERE d.Izvor = 'C';
END

-- 3) stanje akcijskog popusta artikala dokumenta SADA (u objektu stavke)
IF OBJECT_ID('tempdb..#z') IS NOT NULL DROP TABLE #z;
SELECT s.Kljuc,
       COUNT(*)                                                                                           AS Stavki,
       SUM(CASE WHEN p.anDiscount <> 0 THEN 1 ELSE 0 END)                                                 AS SaPopustom,
       SUM(CASE WHEN p.anDiscount <> 0 AND @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN 1 ELSE 0 END) AS VaziDanas,
       SUM(CASE WHEN p.anDiscount <> 0 AND CAST(p.adDiscountEnd AS date) < @danas THEN 1 ELSE 0 END)      AS Istekao,
       MIN(CASE WHEN p.anDiscount <> 0 THEN p.anDiscount END)                                             AS PopMin,
       MAX(CASE WHEN p.anDiscount <> 0 THEN p.anDiscount END)                                             AS PopMax,
       MIN(s.Promjena) AS ProcMin, MAX(s.Promjena) AS ProcMax,
       MIN(s.PopUpisan) AS UpMin, MAX(s.PopUpisan) AS UpMax
INTO #z
FROM #s s
    LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = s.Ident AND p.acWarehouse = s.Objekat
GROUP BY s.Kljuc;

SELECT @cerit AS CerITTabele;

SELECT TOP (@top + 1)
    CAST(0 AS bit)                  AS Oznaci,
    d.Kljuc, d.Izvor, d.DocKey, d.AkcId, d.Vrsta, d.Broj, d.Datum, d.Objekti, d.PeriodOd, d.PeriodDo,
    ISNULL(z.Stavki, 0)             AS Stavki,
    ISNULL(z.SaPopustom, 0)         AS SaPopustom,
    ISNULL(z.VaziDanas, 0)          AS VaziDanas,
    ISNULL(z.Istekao, 0)            AS Istekao,
    z.PopMin, z.PopMax, z.ProcMin, z.ProcMax, z.UpMin, z.UpMax,
    CAST(N'' AS nvarchar(80))       AS Promjena,       -- popunjava aplikacija (opseg u citljivom obliku)
    CAST(N'' AS nvarchar(40))       AS PopustSada,
    d.Korisnik, d.Opis, d.Status, d.Vracen, d.VezaId
FROM #d d
    LEFT JOIN #z z ON z.Kljuc = d.Kljuc
WHERE @pop = 0
   OR (@pop = 1 AND ISNULL(z.SaPopustom, 0) > 0)
   OR (@pop = 2 AND ISNULL(z.VaziDanas, 0) > 0)
   OR (@pop = 3 AND ISNULL(z.Istekao, 0) > 0)
   OR (@pop = 4 AND ISNULL(z.SaPopustom, 0) = 0)
ORDER BY d.Datum DESC, d.Kljuc DESC;
