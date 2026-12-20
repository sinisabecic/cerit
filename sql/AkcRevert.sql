SET NOCOUNT ON;
-- Vracanje dokumenta Cer IT-a (uvoz, uklanjanje ili vracanje akcijskih popusta) na stanje prije njega.
-- Vracaju se samo cijene ciji je Akcijski popust i dalje onakav kakvim ga je dokument ostavio; cijene koje su poslije
-- mijenjane (u Pantheonu ili drugim dokumentom) se preskacu - njih prvo treba vratiti kasnijim dokumentom.
-- @upis = 0: pregled (koliko se vraca / preskace); 1: jedna naredba UPDATE + dokument vrste Vraćanje (anVezaId = @id).
-- Cijena 3 (anWSPrice2) se ne mijenja.
DECLARE @danas date = CAST(GETDATE() AS date);
IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NULL OR OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NULL
BEGIN
    SELECT CAST(0 AS bit) AS Postoji, N'nema tabela dbo._CerIT_Akcije (SETUP_-_Cer_IT_akcije.sql nije pokrenut)' AS Greska;
    RETURN;
END
DECLARE @vrsta nvarchar(20), @vraceno datetime, @vratio nvarchar(128);
SELECT @vrsta = a.acVrsta, @vraceno = a.adVraceno, @vratio = a.acVratio FROM dbo._CerIT_Akcije a WHERE a.anId = @id;
IF @vrsta IS NULL
BEGIN
    SELECT CAST(0 AS bit) AS Postoji, N'dokument CI-' + CONVERT(nvarchar(12), @id) + N' ne postoji' AS Greska;
    RETURN;
END
IF @vraceno IS NOT NULL
BEGIN
    SELECT CAST(0 AS bit) AS Postoji, N'dokument CI-' + CONVERT(nvarchar(12), @id) + N' je već vraćen ' + CONVERT(nvarchar(10), @vraceno, 104)
           + ISNULL(N' (' + @vratio + N')', N'') AS Greska;
    RETURN;
END

IF @upis = 0
BEGIN
    SELECT CAST(1 AS bit) AS Postoji, CAST(NULL AS nvarchar(400)) AS Greska, @vrsta AS Vrsta,
           COUNT(*) AS Ukupno,
           SUM(CASE WHEN x.Stanje = 1 THEN 1 ELSE 0 END) AS Vraca,
           SUM(CASE WHEN x.Stanje = 2 THEN 1 ELSE 0 END) AS Izmijenjeno,
           SUM(CASE WHEN x.Stanje = 0 THEN 1 ELSE 0 END) AS NemaCijene,
           STRING_AGG(CASE WHEN x.Stanje = 2 AND x.Rb <= 12 THEN CAST(LTRIM(RTRIM(x.Ident)) + N' (' + LTRIM(RTRIM(x.Objekat)) + N')' AS nvarchar(max)) END, N', ') AS PrimjeriIzmijenjenih
    FROM (SELECT s.acIdent AS Ident, s.acObjekat AS Objekat,
                 CASE WHEN p.acIdent IS NULL THEN 0
                      WHEN p.anDiscount = ISNULL(s.anPopust, 0)
                       AND ISNULL(p.adDiscountBegin, '19000101') = ISNULL(s.adOd, '19000101')
                       AND ISNULL(p.adDiscountEnd, '19000101') = ISNULL(s.adDo, '19000101') THEN 1 ELSE 2 END AS Stanje,
                 ROW_NUMBER() OVER (PARTITION BY CASE WHEN p.acIdent IS NULL THEN 0
                                                      WHEN p.anDiscount = ISNULL(s.anPopust, 0)
                                                       AND ISNULL(p.adDiscountBegin, '19000101') = ISNULL(s.adOd, '19000101')
                                                       AND ISNULL(p.adDiscountEnd, '19000101') = ISNULL(s.adDo, '19000101') THEN 1 ELSE 2 END
                                    ORDER BY s.anId) AS Rb
          FROM dbo._CerIT_AkcijeStavke s
              LEFT JOIN dbo.tHE_SetItemPriceForWrh p ON p.acIdent = s.acIdent AND p.acWarehouse = s.acObjekat
          WHERE s.anAkcija = @id) x;
    RETURN;
END

DECLARE @uid int = ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = @login));   -- 3.49.0: povezani korisnik Pantheona (SQL prijave)
DECLARE @old TABLE (Ident varchar(16) COLLATE DATABASE_DEFAULT, Objekat varchar(30) COLLATE DATABASE_DEFAULT, Popust decimal(8, 4), Od datetime, Do datetime,
                    Cijena decimal(19, 6), CijenaRT decimal(19, 6), C3 float, C3P float,
                    NPopust decimal(8, 4), NOd datetime, NDo datetime, NCijena decimal(19, 6), NCijenaRT decimal(19, 6), PRIMARY KEY (Ident, Objekat));
UPDATE p
SET anDiscount = ISNULL(s.anPopustPrije, 0), adDiscountBegin = s.adOdPrije, adDiscountEnd = s.adDoPrije,
    anDiscountPrice = ISNULL(s.anCijenaPrije, p.anDiscountPrice), anDiscountPriceRT = ISNULL(s.anCijenaRTPrije, p.anDiscountPriceRT),
    adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, p.anUserChg)
OUTPUT deleted.acIdent, deleted.acWarehouse, deleted.anDiscount, deleted.adDiscountBegin, deleted.adDiscountEnd, deleted.anDiscountPrice, deleted.anDiscountPriceRT,
       deleted.anWSPrice2, deleted.anWSPrice2P,
       inserted.anDiscount, inserted.adDiscountBegin, inserted.adDiscountEnd, inserted.anDiscountPrice, inserted.anDiscountPriceRT
    INTO @old (Ident, Objekat, Popust, Od, Do, Cijena, CijenaRT, C3, C3P, NPopust, NOd, NDo, NCijena, NCijenaRT)
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN dbo._CerIT_AkcijeStavke s ON s.acIdent = p.acIdent AND s.acObjekat = p.acWarehouse
WHERE s.anAkcija = @id
  AND p.anDiscount = ISNULL(s.anPopust, 0)
  AND ISNULL(p.adDiscountBegin, '19000101') = ISNULL(s.adOd, '19000101')
  AND ISNULL(p.adDiscountEnd, '19000101') = ISNULL(s.adDo, '19000101');

-- Cijena 3 (anWSPrice2) se ne mijenja: ako ju je bilo sta promijenilo (npr. triger), odmah se vraca
UPDATE p
SET anWSPrice2 = o.C3, anWSPrice2P = o.C3P
FROM dbo.tHE_SetItemPriceForWrh p
    JOIN @old o ON o.Ident = p.acIdent AND o.Objekat = p.acWarehouse
WHERE p.anWSPrice2 <> o.C3 OR p.anWSPrice2P <> o.C3P;
DECLARE @c3 int = @@ROWCOUNT;

DECLARE @n int = (SELECT COUNT(*) FROM @old);
DECLARE @preskoceno int = (SELECT COUNT(*) FROM dbo._CerIT_AkcijeStavke s WHERE s.anAkcija = @id) - @n;
DECLARE @docId int = NULL, @logErr nvarchar(4000) = NULL;
BEGIN TRY
    IF @n > 0
    BEGIN
        INSERT INTO dbo._CerIT_Akcije (acVrsta, acKorisnik, acLogin, acOpis, acObjekti, anStavki, anVezaId)
        VALUES (N'Vraćanje', @korisnik, @login, N'vraćen dokument CI-' + CONVERT(nvarchar(12), @id) + N' (' + @vrsta + N')',
                ISNULL((SELECT STRING_AGG(CAST(x.Objekat AS nvarchar(max)), N', ') WITHIN GROUP (ORDER BY x.Objekat) FROM (SELECT DISTINCT Objekat FROM @old) x), N''),
                @n, @id);
        SET @docId = CAST(SCOPE_IDENTITY() AS int);
        INSERT INTO dbo._CerIT_AkcijeStavke (anAkcija, acIdent, acObjekat, anPopustPrije, adOdPrije, adDoPrije, anCijenaPrije, anCijenaRTPrije,
                                             anPopust, adOd, adDo, anCijena, anCijenaRT)
        SELECT @docId, o.Ident, o.Objekat, o.Popust, o.Od, o.Do, o.Cijena, o.CijenaRT, o.NPopust, o.NOd, o.NDo, o.NCijena, o.NCijenaRT
        FROM @old o;
    END
    -- vraceni dokument se oznacava (i kad nista nije vraceno jer je sve u medjuvremenu mijenjano - tada se ne oznacava)
    IF @n > 0
        UPDATE dbo._CerIT_Akcije SET adVraceno = GETDATE(), acVratio = @korisnik WHERE anId = @id;
END TRY
BEGIN CATCH
    SET @logErr = ERROR_MESSAGE();
END CATCH
SELECT CAST(1 AS bit) AS Postoji, CAST(NULL AS nvarchar(400)) AS Greska, @n AS Vraceno, @preskoceno AS Preskoceno, @docId AS DokumentId,
       @logErr AS GreskaDnevnika, @c3 AS Cijena3Vraceno;
