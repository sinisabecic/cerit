-- Problemi i rjesenja (dbo._CerIT_Problemi) u obliku koji koristi aplikacija; WHERE dodaje aplikacija
SELECT
    p.anId                                                         AS Id,
    p.acOblast                                                     AS Oblast,
    p.acProblem                                                    AS Problem,
    p.acRjesenje                                                   AS Rjesenje,
    p.acStatus                                                     AS Status,
    p.acZastavica                                                  AS Zastavica,
    CONVERT(varchar(10), p.adTimeIns, 104) + ' ' + CONVERT(varchar(5), p.adTimeIns, 108)       AS Dodato,
    ISNULL(CONVERT(varchar(10), p.adTimeChg, 104) + ' ' + CONVERT(varchar(5), p.adTimeChg, 108), '') AS Izmijenjeno,
    ISNULL(p.acUserIns, '')                                        AS Autor,
    ISNULL(p.acUserChg, '')                                        AS IzmijenioKo,
    CAST(p.anVerzija AS bigint)                                    AS Ver
FROM dbo._CerIT_Problemi p
