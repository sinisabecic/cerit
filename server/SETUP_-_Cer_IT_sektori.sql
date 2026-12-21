-- * [SETUP] - Cer IT: sektori - obilježje izvještaja (naziv, boja, ikonica)   (za Cer IT 3.68.0 i Posalji-Izvjestaje.ps1 1.34.0 i novije)
-- ? U Cer IT-u (Operacije - Izvještaji - Sektori...) se sektori mijenjaju, dodaju i brišu: naziv, boja, ikonica (iz biblioteke
-- ? ili vlastita SVG ikonica 24 x 24 sa linijama), riječi za predlog sektora po nazivu pravila i redoslijed. Pravilo izvještaja
-- ? čuva ključ sektora (acParametri.sektor); server (Posalji-Izvjestaje.ps1) crta znak sektora u mejlu, PDF-u i Excelu iz ove
-- ? tabele. Bez tabele važe ugrađeni sektori (Vodovod, Struja, Mašine i alat, Drvni sektor, Keramika i sanitarije, Home & Decor,
-- ? Rasvjeta). Korak 2 upisuje ugrađene sektore kojih nema (postojeći redovi, npr. promijenjena boja, ostaju kakvi jesu).
-- ! Pokrenuti JEDNOM, na serveru, u Pantheon bazi. Može se pokrenuti i ponovo: postojeća tabela i podaci ostaju netaknuti.
-- ! Ne dira nijednu Pantheon tabelu ni pravila izvještaja.


-- =====================================================================
-- 1. Sektori
-- =====================================================================
IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NULL
BEGIN
    CREATE TABLE dbo._Izvjestaji_Sektori (
        acKljuc       varchar(30)     NOT NULL PRIMARY KEY,           -- kljuc (u pravilu: acParametri.sektor), npr. VODOVOD
        acNaziv       nvarchar(80)    NOT NULL,                       -- naziv (u mejlu, PDF-u, Excelu)
        acBoja        varchar(9)      NOT NULL,                       -- #RRGGBB
        acSvijetla    varchar(9)      NULL,                           -- svijetla boja (pozadina oznake); NULL = racuna se iz boje
        acIkona       nvarchar(4000)  NOT NULL,                       -- SVG putanja ikonice 24 x 24 (linije, okrugli krajevi)
        acRijeci      nvarchar(400)   NULL,                           -- dijelovi rijeci za predlog po nazivu pravila, odvojeni zarezom
        anRedoslijed  int             NOT NULL DEFAULT (0),
        anAktivan     bit             NOT NULL DEFAULT (1),           -- 0 = ne nudi se u pravilima (postojeca pravila ga i dalje crtaju)
        adTimeChg     datetime        NOT NULL DEFAULT (GETDATE()),
        acUserChg     nvarchar(128)   NULL                            -- ko je zadnji mijenjao (Cer IT)
    );
END
GO


-- =====================================================================
-- 2. Ugrađeni sektori kojih nema u tabeli
-- =====================================================================
DECLARE @ugr TABLE (acKljuc varchar(30) NOT NULL PRIMARY KEY, acNaziv nvarchar(80) NOT NULL, acBoja varchar(9) NOT NULL, acSvijetla varchar(9) NOT NULL,
                    acIkona nvarchar(4000) NOT NULL, acRijeci nvarchar(400) NOT NULL, anRedoslijed int NOT NULL);
INSERT INTO @ugr (acKljuc, acNaziv, acBoja, acSvijetla, acIkona, acRijeci, anRedoslijed)
VALUES
    (N'VODOVOD', N'Vodovod', '#0B84D8', '#E8F3FC', 'M3 6.5 v6 M3 9.5 h9 a3.5 3.5 0 0 1 3.5 3.5 v1.5 M8.5 9.5 V6 M6 6 h5 M15.5 17.2 c-0.8 1.1 -1.4 1.9 -1.4 2.6 a1.4 1.4 0 0 0 2.8 0 c0 -0.7 -0.6 -1.5 -1.4 -2.6 z', N'vodovod, vodoinst', 1),
    (N'STRUJA', N'Struja', '#6D4CDB', '#F0ECFC', 'M13.5 2.5 L5 13.5 h6.2 l-1.2 8 L19 10.3 h-6.4 l0.9 -7.8 z', N'struj, elektr', 2),
    (N'MASINE', N'Mašine i alat', '#4F5B66', '#EEF0F2', 'M19.2 10.27 L21.51 10.72 L21.51 13.28 L19.2 13.73 L18.31 15.87 L19.63 17.82 L17.82 19.63 L15.87 18.31 L13.73 19.2 L13.28 21.51 L10.72 21.51 L10.27 19.2 L8.13 18.31 L6.18 19.63 L4.37 17.82 L5.69 15.87 L4.8 13.73 L2.49 13.28 L2.49 10.72 L4.8 10.27 L5.69 8.13 L4.37 6.18 L6.18 4.37 L8.13 5.69 L10.27 4.8 L10.72 2.49 L13.28 2.49 L13.73 4.8 L15.87 5.69 L17.82 4.37 L19.63 6.18 L18.31 8.13 Z M15 12 a3 3 0 1 1 -6 0 a3 3 0 1 1 6 0 z', N'mašin, masin, alat', 3),
    (N'DRVNI', N'Drvni sektor (stolarija)', '#8B5A2B', '#F6EEE6', 'M12 2.8 l5.2 6.4 h-2.6 l4.4 5.6 H5 l4.4 -5.6 H6.8 z M12 14.8 v5.4 M8.3 20.6 h7.4', N'drvn, stolar, drvo', 4),
    (N'KERAMIKA', N'Keramika i sanitarije', '#0E9C8E', '#E6F6F4', 'M3.5 12 h17 v1.8 a5.2 5.2 0 0 1 -5.2 5.2 H8.7 a5.2 5.2 0 0 1 -5.2 -5.2 z M7 19 l-1 2 M17 19 l1 2 M6.5 12 V6.3 a2.3 2.3 0 0 1 4.2 -1.3', N'keram, sanitar', 5),
    (N'DEKOR', N'Home & Decor', '#C2416B', '#FBEAF0', 'M3.5 11.2 L12 4 l8.5 7.2 M5.8 9.5 V20 h12.4 V9.5 M12 17.4 l-2.7 -2.6 a1.65 1.65 0 0 1 2.4 -2.3 l0.3 0.3 0.3 -0.3 a1.65 1.65 0 0 1 2.4 2.3 z', N'decor, dekor, home', 6),
    (N'RASVJETA', N'Rasvjeta', '#E8A317', '#FDF5E2', 'M12 2.5 v4.2 M6 13 a6 6 0 0 1 12 0 z M10 13 a2 2 0 0 0 4 0 M5.6 17.2 l-1.8 1.8 M18.4 17.2 l1.8 1.8 M12 18.4 v2.8', N'rasvjet, svjetl, lamp', 7);

INSERT INTO dbo._Izvjestaji_Sektori (acKljuc, acNaziv, acBoja, acSvijetla, acIkona, acRijeci, anRedoslijed, anAktivan, acUserChg)
SELECT u.acKljuc, u.acNaziv, u.acBoja, u.acSvijetla, u.acIkona, u.acRijeci, u.anRedoslijed, 1, N'SETUP'
FROM @ugr u
WHERE NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Sektori s WHERE s.acKljuc = u.acKljuc);
GO


-- * [READ] Provjera
SELECT acKljuc AS Kljuc, acNaziv AS Naziv, acBoja AS Boja, acRijeci AS Rijeci, anRedoslijed AS Redoslijed, anAktivan AS Aktivan,
       LEN(acIkona) AS DuzinaIkonice, adTimeChg AS Izmijenjeno, acUserChg AS Izmijenio
FROM dbo._Izvjestaji_Sektori
ORDER BY anRedoslijed, acNaziv;
GO
