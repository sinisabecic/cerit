-- Kontakti (dbo._CerIT_Kontakti) u obliku koji koristi aplikacija; WHERE dodaje aplikacija
SELECT
    k.anId                                                         AS Id,
    k.acIme                                                        AS Ime,
    k.acMobilni                                                    AS Mobilni,
    k.acFiksni                                                     AS Fiksni,
    k.acEmail                                                      AS Email,
    k.acOdjeljenje                                                 AS Odjeljenje,
    k.acFunkcija                                                   AS Funkcija,
    k.acPaket                                                      AS Paket,
    k.acStatus                                                     AS Status,
    k.acNapomena                                                   AS Napomena,
    CONVERT(varchar(10), k.adTimeIns, 104) + ' ' + CONVERT(varchar(5), k.adTimeIns, 108)       AS Dodato,
    ISNULL(CONVERT(varchar(10), k.adTimeChg, 104) + ' ' + CONVERT(varchar(5), k.adTimeChg, 108), '') AS Izmijenjeno,
    ISNULL(k.acUserIns, '')                                        AS Autor,
    ISNULL(k.acUserChg, '')                                        AS IzmijenioKo,
    CAST(k.anVerzija AS bigint)                                    AS Ver
FROM dbo._CerIT_Kontakti k
