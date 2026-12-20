SET NOCOUNT ON;
-- Spisak identa (nacin 1): tacni i obrasci sa %
DECLARE @ids TABLE (i varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @ids (i) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @idx.nodes('/r/i') x(i);
DECLARE @idp TABLE (p varchar(100) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @idp (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @idpat.nodes('/r/i') x(i);
-- 3.44.0: dodatni uslovi (oba nacina): klasifikacije (tacne i obrasci sa %), Aktivan, Zaliha, Webshop (0 = svi, 1 = da, 2 = ne)
DECLARE @ce TABLE (c varchar(60) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @ce (c) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @cle.nodes('/r/i') x(i);
DECLARE @cp TABLE (p varchar(60) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @cp (p) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(60)'))) FROM @clp.nodes('/r/i') x(i);
-- objekti cije se zalihe sabiraju (kao Artikli - Zaliha iz objekata); @zsve = 1: svi objekti
DECLARE @wz TABLE (w varchar(30) COLLATE DATABASE_DEFAULT PRIMARY KEY);
INSERT INTO @wz (w) SELECT DISTINCT LTRIM(RTRIM(x.i.value('.', 'varchar(30)'))) FROM @sklz.nodes('/r/i') x(i);

-- 1) artikli u pretrazi + prva 32 bajta slike (format i dimenzije se citaju iz zaglavlja, slika se ne prenosi)
IF OBJECT_ID('tempdb..#s') IS NOT NULL DROP TABLE #s;
SELECT si.acIdent AS Ident, si.acName AS Naziv, si.acClassif AS Klasifikacija,
       CASE WHEN si.acWebShopItem = 'T' THEN 'T' ELSE 'F' END AS Webshop,
       CASE WHEN si.acActive = 'T' THEN 'T' ELSE 'F' END AS Aktivan,
       ISNULL(z.Zaliha, 0) AS Zaliha,
       ISNULL(DATALENGTH(si.acPicture), 0) AS Bajtova,
       CAST(SUBSTRING(si.acPicture, 1, 32) AS varbinary(32)) AS H,
       si.anUserIns AS UserIns
INTO #s
FROM dbo.tHE_SetItem si
    LEFT JOIN (SELECT s.acIdent, SUM(s.anStock) AS Zaliha
               FROM dbo.tHE_Stock s
               WHERE @zsve = 1 OR s.acWarehouse IN (SELECT w FROM @wz)
               GROUP BY s.acIdent) z ON z.acIdent = si.acIdent
WHERE ((@mode = 0 AND DATALENGTH(si.acPicture) > 0
        AND (@minB IS NULL OR DATALENGTH(si.acPicture) >= @minB)
        AND (@maxB IS NULL OR DATALENGTH(si.acPicture) <= @maxB))
    OR (@mode = 1 AND (si.acIdent IN (SELECT i FROM @ids) OR EXISTS (SELECT 1 FROM @idp p WHERE si.acIdent LIKE p.p))))
  AND (@ncl = 0 OR si.acClassif IN (SELECT c FROM @ce) OR EXISTS (SELECT 1 FROM @cp p WHERE si.acClassif LIKE p.p))
  AND (@akt = 0 OR (@akt = 1 AND si.acActive = 'T') OR (@akt = 2 AND ISNULL(si.acActive, '') <> 'T'))
  AND (@web = 0 OR (@web = 1 AND si.acWebShopItem = 'T') OR (@web = 2 AND ISNULL(si.acWebShopItem, '') <> 'T'))
  AND (@zal = 0 OR (@zal = 1 AND ISNULL(z.Zaliha, 0) > 0) OR (@zal = 2 AND ISNULL(z.Zaliha, 0) <= 0))
OPTION (RECOMPILE);

-- 2) JPG: dimenzije iz SOF segmenta (setnja kroz segmente na serveru; citaju se samo potrebni bajtovi)
IF OBJECT_ID('tempdb..#jd') IS NOT NULL DROP TABLE #jd;
CREATE TABLE #jd (Ident varchar(16) COLLATE DATABASE_DEFAULT PRIMARY KEY, W int, Hh int);
WITH j AS (
    SELECT s.Ident, CAST(3 AS bigint) AS Pos, 0 AS N
    FROM #s s
    WHERE SUBSTRING(s.H, 1, 3) = 0xFFD8FF
    UNION ALL
    SELECT j.Ident, j.Pos + 2 + CAST(SUBSTRING(si.acPicture, j.Pos + 2, 2) AS int), j.N + 1
    FROM j
        JOIN dbo.tHE_SetItem si ON si.acIdent = j.Ident
    WHERE j.N < 60
      AND SUBSTRING(si.acPicture, j.Pos, 1) = 0xFF
      AND SUBSTRING(si.acPicture, j.Pos + 1, 1) NOT IN (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF, 0xD9, 0xDA)
)
INSERT INTO #jd (Ident, W, Hh)
SELECT j.Ident, MIN(CAST(SUBSTRING(si.acPicture, j.Pos + 7, 2) AS int)), MIN(CAST(SUBSTRING(si.acPicture, j.Pos + 5, 2) AS int))
FROM j
    JOIN dbo.tHE_SetItem si ON si.acIdent = j.Ident
WHERE SUBSTRING(si.acPicture, j.Pos, 1) = 0xFF
  AND SUBSTRING(si.acPicture, j.Pos + 1, 1) IN (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF)
GROUP BY j.Ident
OPTION (MAXRECURSION 100);

-- 3) rezultat
SELECT
    CAST(0 AS bit)                                                 AS Oznaci,
    s.Ident                                                        AS Ident,
    s.Naziv                                                        AS Naziv,
    s.Klasifikacija                                                AS Klasifikacija,
    s.Webshop                                                      AS Webshop,
    s.Aktivan                                                      AS Aktivan,
    s.Zaliha                                                       AS Zaliha,
    CAST(s.Bajtova / 1024.0 AS decimal(14, 2))                     AS KB,
    f.Format                                                       AS Format,
    ISNULL(d.W, 0)                                                 AS W,
    ISNULL(d.Hh, 0)                                                AS Hh,
    CASE WHEN ISNULL(d.W, 0) > 0 AND ISNULL(d.Hh, 0) > 0
         THEN CONVERT(varchar(12), d.W) + ' x ' + CONVERT(varchar(12), d.Hh) ELSE '' END AS Dimenzije,
    ISNULL(u.acUserId, '')                                         AS Kreirao
FROM #s s
    CROSS APPLY (SELECT CASE
        WHEN s.Bajtova = 0 THEN 'Bez slike'
        WHEN SUBSTRING(s.H, 1, 3) = 0xFFD8FF THEN 'JPG'
        WHEN SUBSTRING(s.H, 1, 8) = 0x89504E470D0A1A0A THEN 'PNG'
        WHEN SUBSTRING(s.H, 1, 4) = 0x47494638 THEN 'GIF'
        WHEN SUBSTRING(s.H, 1, 2) = 0x424D THEN 'BMP'
        WHEN SUBSTRING(s.H, 1, 4) = 0x52494646 AND SUBSTRING(s.H, 9, 4) = 0x57454250 THEN 'WEBP'
        WHEN SUBSTRING(s.H, 1, 4) IN (0x49492A00, 0x4D4D002A) THEN 'TIFF'
        WHEN SUBSTRING(s.H, 5, 4) = 0x66747970 AND SUBSTRING(s.H, 9, 4) IN (0x61766966, 0x61766973) THEN 'AVIF'
        WHEN SUBSTRING(s.H, 5, 4) = 0x66747970 THEN 'HEIC'
        WHEN SUBSTRING(s.H, 1, 4) = 0x00000100 THEN 'ICO'
        WHEN SUBSTRING(s.H, 1, 1) = 0x3C OR SUBSTRING(s.H, 1, 4) = 0xEFBBBF3C THEN 'SVG'
        ELSE 'Ostalo'
    END AS Format) f
    LEFT JOIN #jd jd ON jd.Ident = s.Ident
    CROSS APPLY (SELECT CASE f.Format
            WHEN 'JPG'  THEN jd.W
            WHEN 'PNG'  THEN CAST(SUBSTRING(s.H, 17, 4) AS int)
            WHEN 'GIF'  THEN (CAST(SUBSTRING(s.H, 7, 1) AS int) + CAST(SUBSTRING(s.H, 8, 1) AS int) * 256)
            WHEN 'BMP'  THEN CAST((CASE WHEN (CAST(SUBSTRING(s.H, 19, 1) AS bigint) + CAST(SUBSTRING(s.H, 20, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 21, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 22, 1) AS bigint) * 16777216) >= 2147483648 THEN 4294967296 - (CAST(SUBSTRING(s.H, 19, 1) AS bigint) + CAST(SUBSTRING(s.H, 20, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 21, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 22, 1) AS bigint) * 16777216) ELSE (CAST(SUBSTRING(s.H, 19, 1) AS bigint) + CAST(SUBSTRING(s.H, 20, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 21, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 22, 1) AS bigint) * 16777216) END) AS int)
            WHEN 'ICO'  THEN CASE WHEN CAST(SUBSTRING(s.H, 7, 1) AS int) = 0 THEN 256 ELSE CAST(SUBSTRING(s.H, 7, 1) AS int) END
            WHEN 'WEBP' THEN CASE SUBSTRING(s.H, 13, 4)
                                 WHEN 0x56503858 THEN 1 + (CAST(SUBSTRING(s.H, 25, 1) AS int) + CAST(SUBSTRING(s.H, 26, 1) AS int) * 256 + CAST(SUBSTRING(s.H, 27, 1) AS int) * 65536)
                                 WHEN 0x56503820 THEN (CAST(SUBSTRING(s.H, 27, 1) AS int) + CAST(SUBSTRING(s.H, 28, 1) AS int) * 256) & 16383
                                 WHEN 0x5650384C THEN 1 + (((CAST(SUBSTRING(s.H, 23, 1) AS int) & 63) * 256) | CAST(SUBSTRING(s.H, 22, 1) AS int))
                             END
        END AS W,
                        CASE f.Format
            WHEN 'JPG'  THEN jd.Hh
            WHEN 'PNG'  THEN CAST(SUBSTRING(s.H, 21, 4) AS int)
            WHEN 'GIF'  THEN (CAST(SUBSTRING(s.H, 9, 1) AS int) + CAST(SUBSTRING(s.H, 10, 1) AS int) * 256)
            WHEN 'BMP'  THEN CAST((CASE WHEN (CAST(SUBSTRING(s.H, 23, 1) AS bigint) + CAST(SUBSTRING(s.H, 24, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 25, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 26, 1) AS bigint) * 16777216) >= 2147483648 THEN 4294967296 - (CAST(SUBSTRING(s.H, 23, 1) AS bigint) + CAST(SUBSTRING(s.H, 24, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 25, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 26, 1) AS bigint) * 16777216) ELSE (CAST(SUBSTRING(s.H, 23, 1) AS bigint) + CAST(SUBSTRING(s.H, 24, 1) AS bigint) * 256 + CAST(SUBSTRING(s.H, 25, 1) AS bigint) * 65536 + CAST(SUBSTRING(s.H, 26, 1) AS bigint) * 16777216) END) AS int)
            WHEN 'ICO'  THEN CASE WHEN CAST(SUBSTRING(s.H, 8, 1) AS int) = 0 THEN 256 ELSE CAST(SUBSTRING(s.H, 8, 1) AS int) END
            WHEN 'WEBP' THEN CASE SUBSTRING(s.H, 13, 4)
                                 WHEN 0x56503858 THEN 1 + (CAST(SUBSTRING(s.H, 28, 1) AS int) + CAST(SUBSTRING(s.H, 29, 1) AS int) * 256 + CAST(SUBSTRING(s.H, 30, 1) AS int) * 65536)
                                 WHEN 0x56503820 THEN (CAST(SUBSTRING(s.H, 29, 1) AS int) + CAST(SUBSTRING(s.H, 30, 1) AS int) * 256) & 16383
                                 WHEN 0x5650384C THEN 1 + ((CAST(SUBSTRING(s.H, 25, 1) AS int) & 15) * 1024) + (CAST(SUBSTRING(s.H, 24, 1) AS int) * 4) + ((CAST(SUBSTRING(s.H, 23, 1) AS int) & 192) / 64)
                             END
        END AS Hh) d
    LEFT JOIN (SELECT x.anUserId, MIN(x.acUserId) AS acUserId FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = s.UserIns
ORDER BY s.Ident;

DROP TABLE #s;
DROP TABLE #jd;
