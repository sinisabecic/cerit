SET NOCOUNT ON;
-- Uklanjanje akcijskih popusta: kolona Akcijski popust (anDiscount, adDiscountBegin, adDiscountEnd) u cijenama po objektima
-- postaje prazna (popust 0, datumi NULL). Cijene, kalkulacija i Cijena 3 (anWSPrice2) se NE mijenjaju.
-- @mode = 1 dokumenti (@docN = acKey nivelacija, @docC = Cer IT dokumenti) i/ili stavke (@pairs = ident + objekat)
--         2 identi (@ids tacni, @idpat obrasci sa %), 3 klasifikacije (@klas obrasci), 4 svi artikli (uz @samoIstekli = 1)
-- @wh   = XML lista objekata (prazno = svi; kod dokumenata: objekti iz dokumenta)
-- @samoIstekli = 1: samo popusti ciji je kraj (adDiscountEnd) prije danas
-- @upis = 0: pregled (bez upisa); 1: jedna naredba UPDATE (bez transakcije) + dokument Cer IT-a (dbo._CerIT_Akcije) za vracanje
DECLARE @danas date = CAST(GETDATE() AS date);
DECLARE @tWh TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tWh (w) SELECT DISTINCT x.i.value('.', 'varchar(30)') FROM @wh.nodes('/r/i') x(i);
DECLARE @nWh int = (SELECT COUNT(*) FROM @tWh);
DECLARE @tIds TABLE (i varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tIds (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) FROM @ids.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(16)'))) <> '';
DECLARE @tPat TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tPat (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @idpat.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';
DECLARE @tKl TABLE (p varchar(40) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @tKl (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) FROM @klas.nodes('/r/i') x(i) WHERE LTRIM(RTRIM(x.i.value('.', 'varchar(40)'))) <> '';

-- 1) parovi artikal + objekat iz dokumenata i stavki (@mode = 1)
IF OBJECT_ID('tempdb..#c') IS NOT NULL DROP TABLE #c;
CREATE TABLE #c (Ident varchar(16) COLLATE DATABASE_DEFAULT NOT NULL, Objekat varchar(30) COLLATE DATABASE_DEFAULT NOT NULL, PRIMARY KEY (Ident, Objekat));
IF @mode = 1
BEGIN
    INSERT INTO #c (Ident, Objekat)
    SELECT DISTINCT LTRIM(RTRIM(x.i.value('(Ident/text())[1]', 'varchar(16)'))), LTRIM(RTRIM(x.i.value('(Objekat/text())[1]', 'varchar(30)')))
    FROM @pairs.nodes('/r/i') x(i)
    WHERE x.i.value('(Ident/text())[1]', 'varchar(16)') IS NOT NULL AND x.i.value('(Objekat/text())[1]', 'varchar(30)') IS NOT NULL;

    DECLARE @dn TABLE (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY);
    INSERT INTO @dn (k) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(13)'))) FROM @docN.nodes('/r/i') x(i);
    INSERT INTO #c (Ident, Objekat)
    SELECT DISTINCT mi.acIdent, o.Obj
    FROM dbo.tHE_Move m
        JOIN @dn d ON d.k = m.acKey
        CROSS APPLY (SELECT LTRIM(RTRIM(CASE WHEN LTRIM(RTRIM(ISNULL(m.acReceiver, ''))) <> '' THEN m.acReceiver ELSE m.acIssuer END)) AS Obj) o
        JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    WHERE NOT EXISTS (SELECT 1 FROM #c c WHERE c.Ident = mi.acIdent AND c.Objekat = o.Obj);

    IF OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL
    BEGIN
        DECLARE @dc TABLE (id int PRIMARY KEY);
        INSERT INTO @dc (id) SELECT DISTINCT x.i.value('.', 'int') FROM @docC.nodes('/r/i') x(i);
        INSERT INTO #c (Ident, Objekat)
        SELECT DISTINCT s.acIdent, s.acObjekat
        FROM dbo._CerIT_AkcijeStavke s
            JOIN @dc d ON d.id = s.anAkcija
        WHERE NOT EXISTS (SELECT 1 FROM #c c WHERE c.Ident = s.acIdent AND c.Objekat = s.acObjekat);
    END
END

-- 2) cijene za uklanjanje: samo one koje u koloni Akcijski popust imaju nesto (popust, od ili do)
IF OBJECT_ID('tempdb..#t') IS NOT NULL DROP TABLE #t;
SELECT p.acIdent AS Ident, p.acWarehouse AS Objekat
INTO #t
FROM dbo.tHE_SetItemPriceForWrh p
WHERE (p.anDiscount <> 0 OR p.adDiscountBegin IS NOT NULL OR p.adDiscountEnd IS NOT NULL)
  AND (@nWh = 0 OR p.acWarehouse IN (SELECT w FROM @tWh))
  AND (@samoIstekli = 0 OR CAST(p.adDiscountEnd AS date) < @danas)
  AND (   (@mode = 1 AND EXISTS (SELECT 1 FROM #c c WHERE c.Ident = p.acIdent AND c.Objekat = p.acWarehouse))
       OR (@mode = 2 AND (p.acIdent IN (SELECT i FROM @tIds) OR EXISTS (SELECT 1 FROM @tPat t WHERE p.acIdent LIKE t.p)))
       OR (@mode = 3 AND EXISTS (SELECT 1 FROM dbo.tHE_SetItem si WHERE si.acIdent = p.acIdent AND EXISTS (SELECT 1 FROM @tKl k WHERE si.acClassif LIKE k.p)))
       OR (@mode = 4 AND @samoIstekli = 1))
OPTION (RECOMPILE);
CREATE UNIQUE CLUSTERED INDEX IX_t ON #t (Ident, Objekat);

IF @upis = 0
BEGIN
    -- pregled: zbir i prvih @top cijena
    SELECT COUNT(*) AS Ukupno, COUNT(DISTINCT t.Ident) AS Artikala, COUNT(DISTINCT t.Objekat) AS Objekata,
           SUM(CASE WHEN p.anDiscount <> 0 AND @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN 1 ELSE 0 END) AS VaziDanas,
           SUM(CASE WHEN CAST(p.adDiscountEnd AS date) < @danas THEN 1 ELSE 0 END) AS Istekao,
           (SELECT COUNT(*) FROM #c) AS ParovaIzDokumenata
    FROM #t t
        JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = t.Ident AND p.acWarehouse = t.Objekat;
    SELECT TOP (@top)
        p.acIdent                                                      AS Ident,
        ISNULL(si.acName, '')                                          AS Naziv,
        ISNULL(si.acClassif, '')                                       AS Klasifikacija,
        p.acWarehouse                                                  AS Objekat,
        p.anDiscount                                                   AS Popust,
        p.adDiscountBegin                                              AS PopustOd,
        p.adDiscountEnd                                                AS PopustDo,
        CASE WHEN p.anDiscount = 0 THEN N'samo datumi'
             WHEN @danas BETWEEN CAST(p.adDiscountBegin AS date) AND CAST(p.adDiscountEnd AS date) THEN N'važi'
             WHEN CAST(p.adDiscountEnd AS date) < @danas THEN N'istekao'
             WHEN CAST(p.adDiscountBegin AS date) > @danas THEN N'počinje ' + CONVERT(nvarchar(10), p.adDiscountBegin, 104)
             ELSE N'bez perioda' END                                   AS StanjePopusta,
        p.anSalePrice                                                  AS MpSaPdv,
        p.anDiscountPrice                                              AS SaPopustom,
        p.anWSPrice2                                                   AS Cijena3
    FROM #t t
        JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = t.Ident AND p.acWarehouse = t.Objekat
        LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = p.acIdent
    ORDER BY p.acIdent, p.acWarehouse;
    RETURN;
END

-- 3) upis: jedna naredba UPDATE; prethodne vrijednosti (i Cijena 3) se vracaju kroz OUTPUT (radi i kad tabela ima trigere)
DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = @login));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @old TABLE (Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT, Popust decimal(8, 4), Od datetime, Do datetime,
                    Cijena decimal(19, 6), CijenaRT decimal(19, 6), C3 float, C3P float, PRIMARY KEY (Ident, Objekat));
UPDATE p
SET anDiscount = 0, adDiscountBegin = NULL, adDiscountEnd = NULL, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, p.anUserChg)
OUTPUT deleted.acIdent, deleted.acWarehouse, deleted.anDiscount, deleted.adDiscountBegin, deleted.adDiscountEnd, deleted.anDiscountPrice, deleted.anDiscountPriceRT,
       deleted.anWSPrice2, deleted.anWSPrice2P
    INTO @old (Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT, C3, C3P)
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN #t t ON t.Ident = p.acIdent AND t.Objekat = p.acWarehouse;

-- Cijena 3 (anWSPrice2) se ne smije promijeniti: ako ju je bilo sta promijenilo (npr. triger), odmah se vraca
UPDATE p
SET anWSPrice2 = o.C3, anWSPrice2P = o.C3P
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @old o ON o.Ident = p.acIdent AND o.Objekat = p.acWarehouse
WHERE p.anWSPrice2 <> o.C3 OR p.anWSPrice2P <> o.C3P;
DECLARE @c3 int = @@ROWCOUNT;
DECLARE @c3ost int = (SELECT COUNT(*) FROM dbo.tHE_SetItemPriceForWrh p JOIN @old o ON o.Ident = p.acIdent AND o.Objekat = p.acWarehouse
                      WHERE p.anWSPrice2 <> o.C3 OR p.anWSPrice2P <> o.C3P);

-- 4) dokument Cer IT-a (za pregled i vracanje). Bez tabela (SETUP nije pokrenut) aplikacija cuva prethodne vrijednosti lokalno.
DECLARE @docId int = NULL, @logErr nvarchar(4000) = NULL;
IF EXISTS (SELECT 1 FROM @old)
BEGIN
    IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL AND OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL
    BEGIN
    BEGIN TRY
        INSERT INTO dbo._CerIT_Akcije (acVrsta, acKorisnik, acLogin, acOpis, acObjekti, anStavki)
        VALUES (N'Uklanjanje', @korisnik, @login, ISNULL(@opis, N''),
                ISNULL((SELECT STRING_AGG(CAST(x.Objekat AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY x.Objekat) FROM (SELECT DISTINCT Objekat FROM @old) x), N''),
                (SELECT COUNT(*) FROM @old));
        SET @docId = CAST(SCOPE_IDENTITY() AS int);
        INSERT INTO dbo._CerIT_AkcijeStavke (anAkcija, acIdent, acObjekat, anPopustPrije, adOdPrije, adDoPrije, anCijenaPrije, anCijenaRTPrije,
                                             anPopust, adOd, adDo, anCijena, anCijenaRT)
        SELECT @docId, o.Ident, o.Objekat, o.Popust, o.Od, o.Do, o.Cijena, o.CijenaRT, 0, NULL, NULL, o.Cijena, o.CijenaRT
        FROM @old o;
    END TRY
    BEGIN CATCH
        SET @logErr = ERROR_MESSAGE();
    END CATCH
    END
    ELSE
        SET @logErr = N'nema tabela dbo._CerIT_Akcije (SETUP_-_Cer_IT_akcije.sql nije pokrenut)';
END
SELECT (SELECT COUNT(*) FROM @old) AS Uklonjeno, @docId AS DokumentId, @logErr AS GreskaDnevnika, @c3 AS Cijena3Vraceno, @c3ost AS Cijena3Ostalo;
SELECT Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT FROM @old WHERE @docId IS NULL ORDER BY Ident, Objekat;
