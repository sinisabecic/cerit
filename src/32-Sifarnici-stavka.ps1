
# =====================================================================
#  SIFARNICI: pregled i izmjena stavke, izmjena oznacenih (Cer IT 3.1)
# =====================================================================
# Polja po sekciji. T (tip): ro = samo pregled, text, memo, flag (T / F), int, dec, money, list (postojece vrijednosti ili
# upis), ref (vrijednost iz Pantheonovog sifarnika - kolona ima strani kljuc, pa se provjerava prije upisa), cd (nosilac
# troska iz tHE_CostDrv), user (korisnik Pantheona). Col = kolona u bazi (fiksno, nikad tekst od
# korisnika). NN = kolona ne prima NULL (prazno = ''). Uni = nvarchar. Bulk = nudi se i za izmjenu oznacenih.
# Kljucevi se ne mijenjaju u polju: na njih se vezuju dokumenti, zalihe i prava. Za sifru kupca (3.59.0) i korisnicko ime (3.57.0)
# postoji posebna radnja (Act - dugme desno od polja): provjera veza u bazi, potvrda, promjena i u svim zapisima koji na kljuc pokazuju.
$KRec = @{
    Kupci = @{
        Table = 'tHE_SetSubj'; Key = 'acSubject'; KeyInt = $false; GridKey = 'Sifra'; Noun = 'Kupac'; Icon = 0xE716; Color = '#378ADD'
        Sections = @(
            @{ N = 'Osnovno'; I = 0xE7EE }, @{ N = 'Adresa i kontakt'; I = 0xE707 }, @{ N = 'Uslovi prodaje'; I = 0xE8C7 },
            @{ N = 'Napomena'; I = 0xE70B }, @{ N = 'Promet'; I = 0xE9D2; Stat = $true }, @{ N = 'Evidencija'; I = 0xE81C; Evid = $true })
        Fields = @(
            @{ Col = 'acSubject';           L = 'Šifra';             T = 'ro';    S = 'Osnovno'
               Act = @{ T = 'Promijeni...'; Tip = 'Nova šifra kupca - mijenja se i u svim dokumentima i zapisima koji na nju pokazuju (kao u Pantheonu)'; Run = { Invoke-KSubjRenameRec } } },
            @{ Col = 'acActive';            L = 'Aktivan';           T = 'flag';  S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acName2';             L = 'Naziv';             T = 'text';  S = 'Osnovno'; Max = 255; Wide = $true },
            @{ Col = 'acName3';             L = 'Naziv 2';           T = 'text';  S = 'Osnovno'; Max = 255; Wide = $true },
            @{ Col = 'acCode';              L = 'PIB';               T = 'text';  S = 'Osnovno'; Max = 20; NN = $true },
            @{ Col = 'acRegNo';             L = 'Matični broj';      T = 'text';  S = 'Osnovno'; Max = 20; NN = $true },
            @{ Col = 'acVATCodePrefix';     L = 'PDV prefiks';       T = 'text';  S = 'Osnovno'; Max = 3; NN = $true },
            @{ Col = 'acNaturalPerson';     L = 'Fizičko lice';      T = 'flag';  S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acWebShopSubject';    L = 'Webshop subjekat';  T = 'flag';  S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acAddress';           L = 'Adresa';            T = 'text';  S = 'Adresa i kontakt'; Max = 256; NN = $true; Wide = $true },
            @{ Col = 'acPost';              L = 'Pošta (poštanski broj)'; T = 'ref'; S = 'Adresa i kontakt'; Max = 13; NN = $true; Ref = @{ T = 'tHE_SetPostCode'; C = 'acPost'; N = 'acName'; What = 'šifarniku pošta' } },
            @{ Col = 'acCountry';           L = 'Država';            T = 'ref';   S = 'Adresa i kontakt'; Max = 60; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetCountry'; C = 'acCountry'; N = 'acISOCode'; What = 'šifarniku država' } },
            @{ Col = 'acPhone';             L = 'Telefon';           T = 'text';  S = 'Adresa i kontakt'; Max = 20 },
            @{ Col = 'acFax';               L = 'Fax';               T = 'text';  S = 'Adresa i kontakt'; Max = 20 },
            @{ Col = 'acHTTPPath';          L = 'Web adresa';        T = 'text';  S = 'Adresa i kontakt'; Max = 255; Wide = $true },
            @{ Col = 'anDaysForPayment';    L = 'Dani plaćanja';     T = 'int';   S = 'Uslovi prodaje'; Min = 0; Mx = 3650; Bulk = $true },
            @{ Col = 'anLimit';             L = 'Limit';             T = 'money'; S = 'Uslovi prodaje'; Min = 0; Mx = 999999999; Bulk = $true },
            @{ Col = 'anRebate';            L = 'Rabat %';           T = 'dec';   S = 'Uslovi prodaje'; Min = -100; Mx = 100; Bulk = $true },
            @{ Col = 'anMaxRebate';         L = 'Maks. rabat %';     T = 'dec';   S = 'Uslovi prodaje'; Min = -1; Mx = 100; Bulk = $true },
            @{ Col = 'acCurrency';          L = 'Valuta';            T = 'ref';   S = 'Uslovi prodaje'; Max = 3; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetCurrency'; C = 'acCurrency'; N = 'acName'; What = 'šifarniku valuta' } },
            @{ Col = 'acPayMethod';         L = 'Način plaćanja';    T = 'ref';   S = 'Uslovi prodaje'; Max = 3; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetPayMet'; C = 'acPayMethod'; N = 'acName'; What = 'šifarniku načina plaćanja' } },
            @{ Col = 'acPriceRate';         L = 'Cjenovni razred';   T = 'list';  S = 'Uslovi prodaje'; Max = 1; Bulk = $true },
            @{ Col = 'anClerk';             L = 'Komercijalista';    T = 'user';  S = 'Uslovi prodaje'; Bulk = $true },
            @{ Col = 'acBuyerLimitCtrl';    L = 'Kontrola limita';   T = 'flag';  S = 'Uslovi prodaje'; Bulk = $true },
            @{ Col = 'acDontSendReminders'; L = 'Ne slati opomene';  T = 'flag';  S = 'Uslovi prodaje'; Bulk = $true },
            @{ Col = 'acNote';              L = 'Napomena';          T = 'memo';  S = 'Napomena'; Wide = $true })
    }
    Objekti = @{
        Table = 'tHE_SetSubj'; Key = 'acSubject'; KeyInt = $false; GridKey = 'Sifra'; Noun = 'Objekat'; Icon = 0xE719; Color = '#1D9E75'
        Sections = @(
            @{ N = 'Osnovno'; I = 0xE7EE }, @{ N = 'Adresa i kontakt'; I = 0xE707 }, @{ N = 'Skladište'; I = 0xE719 },
            @{ N = 'Napomena'; I = 0xE70B }, @{ N = 'Zalihe i promet'; I = 0xE9D2; Stat = $true }, @{ N = 'Evidencija'; I = 0xE81C; Evid = $true })
        Fields = @(
            @{ Col = 'acSubject';             L = 'Šifra';              T = 'ro';    S = 'Osnovno' },
            @{ Col = 'acActive';              L = 'Aktivan';            T = 'flag';  S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acName2';               L = 'Naziv';              T = 'text';  S = 'Osnovno'; Max = 255; Wide = $true },
            @{ Col = 'acName3';               L = 'Naziv 2';            T = 'text';  S = 'Osnovno'; Max = 255; Wide = $true },
            @{ Col = 'acCode';                L = 'PIB';                T = 'text';  S = 'Osnovno'; Max = 20; NN = $true },
            @{ Col = 'acRegNo';               L = 'Matični broj';       T = 'text';  S = 'Osnovno'; Max = 20; NN = $true },
            @{ Col = 'acWebShopSubject';      L = 'Webshop subjekat';   T = 'flag';  S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acAddress';             L = 'Adresa';             T = 'text';  S = 'Adresa i kontakt'; Max = 256; NN = $true; Wide = $true },
            @{ Col = 'acPost';                L = 'Pošta (poštanski broj)'; T = 'ref'; S = 'Adresa i kontakt'; Max = 13; NN = $true; Ref = @{ T = 'tHE_SetPostCode'; C = 'acPost'; N = 'acName'; What = 'šifarniku pošta' } },
            @{ Col = 'acCountry';             L = 'Država';             T = 'ref';   S = 'Adresa i kontakt'; Max = 60; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetCountry'; C = 'acCountry'; N = 'acISOCode'; What = 'šifarniku država' } },
            @{ Col = 'acPhone';               L = 'Telefon';            T = 'text';  S = 'Adresa i kontakt'; Max = 20 },
            @{ Col = 'acFax';                 L = 'Fax';                T = 'text';  S = 'Adresa i kontakt'; Max = 20 },
            @{ Col = 'acHTTPPath';            L = 'Web adresa';         T = 'text';  S = 'Adresa i kontakt'; Max = 255; Wide = $true },
            @{ Col = 'acRetail';              L = 'Maloprodajni objekat'; T = 'flag'; S = 'Skladište'; Bulk = $true },
            @{ Col = 'acStockInMinus';        L = 'Dozvoljen rad u minusu'; T = 'flag'; S = 'Skladište'; Bulk = $true
               Warn = 'Rad u minusu dozvoljava izdavanje robe koje nema na zalihi.' },
            @{ Col = 'acCostDrv';             L = 'Nosilac troška';     T = 'cd';    S = 'Skladište'; Max = 16; Bulk = $true },
            @{ Col = 'acFiscalNo';            L = 'Fiskalni broj';      T = 'text';  S = 'Skladište'; Max = 9
               Warn = 'Fiskalni broj objekta koristi fiskalizacija.' },
            @{ Col = 'acGLN';                 L = 'GLN';                T = 'text';  S = 'Skladište'; Max = 13 },
            @{ Col = 'anWarehouseCapacity';   L = 'Kapacitet';          T = 'dec';   S = 'Skladište'; Min = 0; Mx = 9999999999999 },
            @{ Col = 'acWarehouseCapacityUM'; L = 'Kapacitet - JM';     T = 'text';  S = 'Skladište'; Max = 3 },
            @{ Col = 'acNote';                L = 'Napomena';           T = 'memo';  S = 'Napomena'; Wide = $true })
    }
    Korisnici = @{
        Table = 'tHE_SetSubjContact'; Key = 'anUserID'; KeyInt = $true; GridKey = 'Id'; Noun = 'Korisnik'; Icon = 0xE77B; Color = '#7F77DD'
        Sections = @(
            @{ N = 'Osnovno'; I = 0xE77B }, @{ N = 'Rad u Pantheonu'; I = 0xE821 },
            @{ N = 'Aktivnost'; I = 0xE9D2; Stat = $true }, @{ N = 'Evidencija'; I = 0xE81C; Evid = $true })
        Fields = @(
            @{ Col = 'anUserID';    L = 'Id';                T = 'ro';   S = 'Osnovno' },
            @{ Col = 'acUserId';    L = 'Korisničko ime';    T = 'ro';   S = 'Osnovno'        # 3.57.0: mijenja se zajedno sa SQL prijavom
               Act = @{ T = 'Promijeni...'; Tip = 'Novo korisničko ime: prijava na SQL Serveru i korisnik u Pantheonu (lozinka ostaje ista)'; Run = { Invoke-KUsrRenameRec } } },
            @{ Col = 'acName';      L = 'Ime';               T = 'text'; S = 'Osnovno'; Max = 256; NN = $true; Uni = $true },
            @{ Col = 'acSurname';   L = 'Prezime';           T = 'text'; S = 'Osnovno'; Max = 256; NN = $true; Uni = $true },
            @{ Col = 'acMiddle';    L = 'Srednje ime';       T = 'text'; S = 'Osnovno'; Max = 30; NN = $true; Uni = $true },
            @{ Col = 'acSubject';   L = 'Subjekat';          T = 'ro';   S = 'Osnovno' },
            @{ Col = 'acTitle';     L = 'Naziv (titula)';    T = 'ro';   S = 'Osnovno' },   # 3.48.1: izracunata kolona (sastavlja je Pantheon)
            @{ Col = 'acActive';    L = 'Aktivan';           T = 'flag'; S = 'Rad u Pantheonu'; Bulk = $true
               Warn = 'Neaktivan korisnik ne može da se prijavi u Pantheon.' },
            @{ Col = 'acWeb';       L = 'Web pristup';       T = 'flag'; S = 'Rad u Pantheonu'; Bulk = $true },
            @{ Col = 'acFunction';  L = 'Funkcija';          T = 'text'; S = 'Rad u Pantheonu'; Max = 256; Uni = $true; Bulk = $true },
            @{ Col = 'acDept';      L = 'Odjeljenje';        T = 'ref';  S = 'Rad u Pantheonu'; Max = 30; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetSubj'; C = 'acSubject'; N = 'acName2'; W = "acDept = 'T'"; What = 'odjeljenjima (subjekti sa oznakom odjeljenje)' } },
            @{ Col = 'acCerPub';    L = 'Kod operatera';     T = 'text'; S = 'Rad u Pantheonu'; Max = 30
               Warn = 'Kod operatera koristi fiskalizacija (operater na računu).' },
            @{ Col = 'anMaxRebate'; L = 'Maks. rabat %';     T = 'dec';  S = 'Rad u Pantheonu'; Min = -1; Mx = 100; Bulk = $true },
            @{ Col = 'acCode';      L = 'Šifra';             T = 'text'; S = 'Rad u Pantheonu'; Max = 20; NN = $true },
            @{ Col = 'acWebUserID'; L = 'Web korisnik';      T = 'text'; S = 'Rad u Pantheonu'; Max = 50 },
            @{ Col = 'acLangID';    L = 'Jezik';             T = 'list'; S = 'Rad u Pantheonu'; Max = 2 })
    }
    # 3.47.0: kontakt osobe subjekata (ista tabela kao korisnici; prijava se ne mijenja ovdje)
    Kontakti = @{
        Table = 'tHE_SetSubjContact'; Key = 'anUserID'; KeyInt = $true; GridKey = 'Id'; Noun = 'Kontakt osoba'; Icon = 0xE779; Color = '#D9822B'
        Sections = @(@{ N = 'Osnovno'; I = 0xE779 }, @{ N = 'Posao'; I = 0xE821 }, @{ N = 'Evidencija'; I = 0xE81C; Evid = $true })
        Fields = @(
            @{ Col = 'anUserID';    L = 'Id';                T = 'ro';   S = 'Osnovno' },
            @{ Col = 'acSubject';   L = 'Subjekat';          T = 'ro';   S = 'Osnovno' },
            @{ Col = 'anNo';        L = 'Redni broj';        T = 'ro';   S = 'Osnovno' },
            @{ Col = 'acUserId';    L = 'Prijava (korisnik Pantheona)'; T = 'ro'; S = 'Osnovno' },
            @{ Col = 'acName';      L = 'Ime';               T = 'text'; S = 'Osnovno'; Max = 256; NN = $true; Uni = $true },
            @{ Col = 'acSurname';   L = 'Prezime';           T = 'text'; S = 'Osnovno'; Max = 256; NN = $true; Uni = $true },
            @{ Col = 'acMiddle';    L = 'Srednje ime';       T = 'text'; S = 'Osnovno'; Max = 30; NN = $true; Uni = $true },
            @{ Col = 'acTitle';     L = 'Naziv (titula)';    T = 'ro';   S = 'Osnovno' },   # 3.48.1: izracunata kolona
            @{ Col = 'acActive';    L = 'Aktivna';           T = 'flag'; S = 'Posao'; Bulk = $true
               Warn = 'Kontakt osoba sa prijavom je korisnik Pantheona - neaktivna ne može da se prijavi.' },
            @{ Col = 'acFunction';  L = 'Funkcija';          T = 'text'; S = 'Posao'; Max = 256; Uni = $true; Bulk = $true },
            @{ Col = 'acDept';      L = 'Odjeljenje';        T = 'ref';  S = 'Posao'; Max = 30; NN = $true; Bulk = $true; Ref = @{ T = 'tHE_SetSubj'; C = 'acSubject'; N = 'acName2'; W = "acDept = 'T'"; What = 'odjeljenjima (subjekti sa oznakom odjeljenje)' } },
            @{ Col = 'acCode';      L = 'Šifra';             T = 'text'; S = 'Posao'; Max = 20; NN = $true })
    }
    # 4.21.0: nacini dostave. NameCol = kolona naziva za zaglavlje prozora
    Dostava = @{
        Table = 'tHE_SetDelMet'; Key = 'acDelivery'; KeyInt = $false; GridKey = 'Sifra'; NameCol = 'acName'; Noun = 'Način dostave'; Icon = 0xE7C0; Color = '#00897B'
        Sections = @(@{ N = 'Osnovno'; I = 0xE7C0 }, @{ N = 'Korišćenje'; I = 0xE9D2; Stat = $true }, @{ N = 'Evidencija'; I = 0xE81C; Evid = $true })
        Fields = @(
            @{ Col = 'acDelivery';  L = 'Šifra';     T = 'ro';   S = 'Osnovno'
               Act = @{ T = 'Promijeni...'; Tip = 'Nova šifra načina dostave - mijenja se i u svim dokumentima i zapisima koji je koriste'; Run = { Invoke-KDelRenameRec } } },
            @{ Col = 'acActive';    L = 'Aktivan';   T = 'flag'; S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acName';      L = 'Naziv';     T = 'text'; S = 'Osnovno'; Max = 100; Wide = $true },
            @{ Col = 'acTransport'; L = 'Transport'; T = 'flag'; S = 'Osnovno'; Bulk = $true },
            @{ Col = 'acATActive';  L = 'ATENA (web prodavnica)'; T = 'flag'; S = 'Osnovno'; Bulk = $true })
    }
    # 3.47.0: SQL prijave - bez prozora stavke (forma SQL prijava, Show-KSqlLogin)
    SqlPrijave = @{ Table = ''; Key = 'name'; KeyInt = $false; GridKey = 'Login'; Noun = 'SQL prijava'; Custom = 'sql'; Icon = 0xE72E; Color = '#5B6B7F'; Sections = @(); Fields = @() }
}

# Pregled (samo citanje): promet, zalihe, aktivnost. Prodajne vrste kao u izvjestajima prodaje.
$sqlKStatSales = Get-CerText 'sql\KStatSales.sql'
$sqlKorNt = Get-CerText 'sql\KorNosioci.sql'                                    # nosioci troska korisnika (@nt)
$sqlKorDocs = (Get-CerText 'sql\KorDokumenti.sql').Replace('__NOSIOCI__', $sqlKorNt)
$korDokXaml = Get-CerText 'xaml\korDok.xaml'
$sqlKStat = @{
    Dostava = (Get-CerText 'sql\DostavaStat.sql')
    Kupci = "SET NOCOUNT ON;`n" + $sqlKStatSales + @'
SELECT
    ISNULL(SUM(CASE WHEN v.v IS NOT NULL AND m.adDate >= @y0 THEN 1 ELSE 0 END), 0)                          AS DokOve,
    ISNULL(SUM(CASE WHEN v.v IS NOT NULL AND m.adDate >= @y0 THEN m.anForPay ELSE 0 END), 0)                 AS IznosOve,
    ISNULL(SUM(CASE WHEN v.v IS NOT NULL AND m.adDate >= @y1 AND m.adDate < @y0 THEN 1 ELSE 0 END), 0)       AS DokProsle,
    ISNULL(SUM(CASE WHEN v.v IS NOT NULL AND m.adDate >= @y1 AND m.adDate < @y0 THEN m.anForPay ELSE 0 END), 0) AS IznosProsle,
    COUNT(*)                                                                                                AS DokUkupno,
    MAX(m.adDate)                                                                                           AS ZadnjiDok
FROM dbo.tHE_Move m
    LEFT JOIN @vr v ON v.v = m.acDocType
WHERE m.acReceiver = @key;
SELECT COUNT(*) AS Otvorenih, ISNULL(SUM(o.anForPay), 0) AS IznosOtvorenih
FROM dbo.tHE_Order o WHERE o.acReceiver = @key AND ISNULL(o.acFinished, '') <> 'T';
'@
    Objekti = "SET NOCOUNT ON;`n" + $sqlKStatSales + @'
SELECT COUNT(*) AS Artikala, ISNULL(SUM(CASE WHEN st.anStock < 0 THEN 1 ELSE 0 END), 0) AS Negativnih,
       ROUND(ISNULL(SUM(CAST(st.anStock AS float)), 0), 3) AS Kolicina, ROUND(ISNULL(SUM(CAST(st.anValue AS float)), 0), 2) AS Vrijednost
FROM dbo.tHE_Stock st WHERE st.acWarehouse = @key AND st.anStock <> 0;
SELECT
    ISNULL(SUM(CASE WHEN m.adDate >= @y0 THEN 1 ELSE 0 END), 0)                          AS DokOve,
    ISNULL(SUM(CASE WHEN m.adDate >= @y0 THEN m.anForPay ELSE 0 END), 0)                 AS IznosOve,
    ISNULL(SUM(CASE WHEN m.adDate >= @y1 AND m.adDate < @y0 THEN 1 ELSE 0 END), 0)       AS DokProsle,
    ISNULL(SUM(CASE WHEN m.adDate >= @y1 AND m.adDate < @y0 THEN m.anForPay ELSE 0 END), 0) AS IznosProsle,
    MAX(m.adDate)                                                                         AS ZadnjiDok
FROM dbo.tHE_Move m
    JOIN @vr v ON v.v = m.acDocType
WHERE m.acIssuer = @key;
'@
    Korisnici = "SET NOCOUNT ON;`n" + $sqlKorNt + @'

DECLARE @y0 datetime = DATEFROMPARTS(YEAR(GETDATE()), 1, 1);
DECLARE @login sysname = (SELECT TOP 1 acUserId FROM dbo.tHE_SetSubjContact WHERE anUserID = @key);
DECLARE @ses int = NULL, @last datetime = NULL;
BEGIN TRY
    SELECT @ses = COUNT(*), @last = MAX(COALESCE(s.last_request_start_time, s.login_time))
    FROM sys.dm_exec_sessions s WHERE s.is_user_process = 1 AND s.login_name = @login;
END TRY
BEGIN CATCH
    SET @ses = NULL;
END CATCH
-- dokumenti ove godine po nosiocu troska na stavkama: dokument se broji JEDNOM (EXISTS), bez obzira na broj stavki
IF OBJECT_ID('tempdb..#kd') IS NOT NULL DROP TABLE #kd;
CREATE TABLE #kd (k char(13) COLLATE DATABASE_DEFAULT PRIMARY KEY, d datetime, ti datetime);
IF EXISTS (SELECT 1 FROM @nt)
    INSERT INTO #kd (k, d, ti)
    SELECT m.acKey, m.adDate, m.adTimeIns
    FROM dbo.tHE_Move m
    WHERE m.adDate >= @y0
      AND EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi JOIN @nt n ON n.c = mi.acCostDrv WHERE mi.acKey = m.acKey);
DECLARE @lk char(13) = NULL;
SELECT TOP 1 @lk = k FROM #kd ORDER BY d DESC, ti DESC, k DESC;
IF @lk IS NULL AND EXISTS (SELECT 1 FROM @nt)            -- ove godine nema: zadnji iz ranijih godina
    SELECT TOP 1 @lk = m.acKey
    FROM dbo.tHE_Move m
    WHERE m.adDate < @y0
      AND EXISTS (SELECT 1 FROM dbo.tHE_MoveItem mi JOIN @nt n ON n.c = mi.acCostDrv WHERE mi.acKey = m.acKey)
    ORDER BY m.adDate DESC, m.adTimeIns DESC, m.acKey DESC;
SELECT @ses AS SesijeSada, @last AS ZadnjaAktivnost,
       (SELECT COUNT(*) FROM #kd) AS DokOve,
       z.adDate AS ZadnjiDok, z.acKey AS ZadnjiKey, z.acKeyView AS ZadnjiBroj, z.Vrsta AS ZadnjiVrsta,
       (SELECT COUNT(*) FROM dbo.tHE_SetSubj s WHERE s.anClerk = @key AND s.acBuyer = 'T') AS Kupaca,
       (SELECT STRING_AGG(CAST(c AS varchar(max)), ', ') WITHIN GROUP (ORDER BY c) FROM @nt) AS Nosioci,
       (SELECT COUNT(*) FROM @nt) AS NosiocaBroj, @ntPo AS NosiociPo, ISNULL(@kIme, '') AS Ime
FROM (SELECT 1 AS x) o
    OUTER APPLY (SELECT m.adDate, m.acKey, m.acKeyView, RTRIM(m.acDocType) + ISNULL(' ' + dt.acName, '') AS Vrsta
                 FROM dbo.tHE_Move m LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
                 WHERE m.acKey = @lk) z;
DROP TABLE #kd;
'@
}

# ---------- pomocne: vrijednosti polja ----------
$KInv = [System.Globalization.CultureInfo]::InvariantCulture
function ConvertTo-KNum([string]$s) {
    $s = $s.Trim().Replace(' ', '').Replace(',', '.')
    if (-not $s) { return $null }
    $v = [decimal]0
    if (-not [decimal]::TryParse($s, [System.Globalization.NumberStyles]::Number, $KInv, [ref]$v)) { return $null }
    return $v
}
# Vrijednost iz baze -> tekst za poredjenje i prikaz (isti oblik kao Get-KFieldText)
function Get-KNorm($f, $v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return $(if ($f.T -eq 'flag') { 'F' } else { '' }) }
    switch ($f.T) {
        'flag'  { return $(if (([string]$v).Trim() -eq 'T') { 'T' } else { 'F' }) }
        'int'   { return ([int64]$v).ToString($KInv) }
        'user'  { return ([int64]$v).ToString($KInv) }
        'dec'   { return ([decimal]$v).ToString('0.####', $KInv) }
        'money' { return ([decimal]$v).ToString('0.####', $KInv) }
        default {
            if ($v -is [datetime]) { return $v.ToString('dd.MM.yyyy HH:mm') }
            return (([string]$v) -replace "`r`n", "`n").Trim()
        }
    }
}
# Trenutna vrijednost kontrole (isti oblik kao Get-KNorm); neispravan broj -> '#ERR'
function Get-KFieldText($fx) {
    $f = $fx.Spec; $c = $fx.Ctrl
    switch ($f.T) {
        'ro'    { return $fx.Orig }
        'flag'  { return $(if ($c.IsChecked -eq $true) { 'T' } else { 'F' }) }
        'user'  { $it = $c.SelectedItem; return $(if ($it -is [System.Windows.Controls.ComboBoxItem]) { [string]$it.Tag } else { $fx.Orig }) }
        'list'  { return $c.Text.Trim() }
        'cd'    { return $c.Text.Trim() }
        'ref'   { return $c.Text.Trim() }
        'memo'  { return (($c.Text -replace "`r`n", "`n").Trim()) }
        { $_ -in @('int', 'dec', 'money') } {
            $t = $c.Text.Trim()
            if (-not $t) { return '' }
            $n = ConvertTo-KNum $t
            if ($null -eq $n) { return '#ERR' }
            if ($f.T -eq 'int') { if ($n -ne [Math]::Truncate($n)) { return '#ERR' }; return ([int64]$n).ToString($KInv) }
            return $n.ToString('0.####', $KInv)
        }
        default { return $c.Text.Trim() }
    }
}
# Provjera i SQL parametar za novu vrijednost. Vraca @{ Ok; Err; Param; Show }
function ConvertTo-KParam($f, [string]$val) {
    $show = $(if ($val) { $val } else { '(prazno)' })
    switch ($f.T) {
        'flag' { return @{ Ok = $true; Param = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 1; Value = $val }; Show = $(if ($val -eq 'T') { 'DA' } else { 'NE' }) } }
        { $_ -in @('int', 'user', 'dec', 'money') } {
            if ($val -eq '#ERR') { return @{ Ok = $false; Err = $(if ($f.T -in @('int', 'user')) { "$($f.L): upiši cijeli broj (npr. 30)." } else { "$($f.L): upiši broj (npr. 15 ili 12.5)." }) } }
            if ($val -eq '') { return @{ Ok = $false; Err = "$($f.L): vrijednost je obavezna." } }
            $n = [decimal]::Parse($val, $KInv)
            if ($null -ne $f.Min -and $n -lt [decimal]$f.Min) { return @{ Ok = $false; Err = "$($f.L): najmanje $($f.Min)." } }
            if ($null -ne $f.Mx -and $n -gt [decimal]$f.Mx) { return @{ Ok = $false; Err = "$($f.L): najviše $($f.Mx)." } }
            $tp = switch ($f.T) { 'money' { [System.Data.SqlDbType]::Money } { $_ -in @('int', 'user') } { [System.Data.SqlDbType]::Int } default { [System.Data.SqlDbType]::Decimal } }
            $pv = $(if ($f.T -in @('int', 'user')) { [int]$n } else { $n })
            return @{ Ok = $true; Param = @{ Type = $tp; Value = $pv }; Show = $(if ($f.T -eq 'user') { Get-KUserName $val } else { $val }) }
        }
        default {
            if ($f.Max -and $val.Length -gt $f.Max) { return @{ Ok = $false; Err = "$($f.L): najviše $($f.Max) znakova (upisano $($val.Length))." } }
            $tp = $(if ($f.Uni) { [System.Data.SqlDbType]::NVarChar } else { [System.Data.SqlDbType]::VarChar })
            $sz = $(if ($f.T -eq 'memo') { -1 } elseif ($f.Max) { [int]$f.Max } else { 4000 })
            $pv = $(if ($f.T -eq 'memo') { $val -replace "`n", "`r`n" } else { $val })      # napomena u bazi sa CRLF (kao iz Pantheona)
            return @{ Ok = $true; Param = @{ Type = $tp; Size = $sz; Value = $pv }; Show = $show }
        }
    }
}

# Liste za izbor: postojece vrijednosti kolone, nosioci troska, korisnici (kes po server|baza)
$state.KLists = @{}
function Get-KList($conn, $rd, $f) {
    $ck = Get-KListKey $conn $rd $f
    if ($state.KLists.ContainsKey($ck)) { return , $state.KLists[$ck] }
    $sql = switch ($f.T) {
        'cd'   { 'SET NOCOUNT ON; SELECT acCostDrv AS V, ISNULL(acName, '''') AS N FROM dbo.tHE_CostDrv ORDER BY acCostDrv;' }
        'user' { 'SET NOCOUNT ON; SELECT anUserId AS V, LTRIM(RTRIM(ISNULL(acSubject, ''''))) + '' ('' + ISNULL(acUserId, '''') + '')'' AS N FROM dbo.tPA_User ORDER BY 2;' }
        'ref'  {
            $where = $(if ($f.Ref.W) { "WHERE t.$($f.Ref.W) " } else { '' })
            "SET NOCOUNT ON; SELECT LTRIM(RTRIM(t.$($f.Ref.C))) AS V, ISNULL(CAST(t.$($f.Ref.N) AS nvarchar(200)), N'') AS N FROM dbo.$($f.Ref.T) t " + $where + "ORDER BY 1;"
        }
        default {
            "SET NOCOUNT ON; SELECT DISTINCT TOP 1000 LTRIM(RTRIM(CAST(t.$($f.Col) AS nvarchar(255)))) AS V, CAST(N'' AS nvarchar(1)) AS N FROM dbo.$($rd.Table) t " +
            "WHERE t.$($f.Col) IS NOT NULL AND LTRIM(RTRIM(CAST(t.$($f.Col) AS nvarchar(255)))) <> N'' ORDER BY 1;"
        }
    }
    Invoke-OSql $conn $sql @{} 'table' 60
    $list = New-Object System.Collections.ArrayList
    foreach ($r in $state.ORes.Tables[0].Rows) { [void]$list.Add(@{ V = [string]$r['V']; N = [string]$r['N'] }) }
    $state.KLists[$ck] = $list
    return , $list
}
# Kljuc kesa liste (ref: po tabeli i koloni sifarnika, pa je npr. lista posta zajednicka za kupce i objekte)
function Get-KListKey($conn, $rd, $f) {
    if ($f.T -eq 'ref') { return "$($conn.Server)|$($conn.Database)|ref|$($f.Ref.T)|$($f.Ref.C)|$($f.Ref.W)" }
    return "$($conn.Server)|$($conn.Database)|$($rd.Table)|$($f.T)|$($f.Col)"
}
# Vrijednost iz sifarnika mora postojati (strani kljuc u bazi). $null = u redu, inace poruka.
function Test-KRef($conn, $rd, $f, [string]$val, [string]$orig) {
    if ($f.T -notin @('ref', 'cd')) { return $null }
    if (-not $val) {
        if ($f.NN -and $orig) { return "$($f.L): izaberi vrijednost iz liste (polje je obavezno)." }
        return $null
    }
    $list = Get-KList $conn $rd $f
    if (@($list | Where-Object { $_.V -eq $val }).Count -gt 0) { return $null }
    $what = $(if ($f.Ref) { $f.Ref.What } else { 'šifarniku nosilaca troška' })
    return "$($f.L): '$val' ne postoji u $what. Izaberi vrijednost iz liste."
}
# Greska SQL Servera -> razumljiva poruka (strani kljuc = vrijednost ne postoji u povezanom sifarniku)
function Format-KSqlError([string]$msg) {
    if ($msg -match "FOREIGN KEY constraint.*?table `"([^`"]+)`", column '([^']+)'") {
        return "Vrijednost ne postoji u povezanom šifarniku ($($Matches[1]), kolona $($Matches[2])). Izaberi vrijednost iz liste i pokušaj ponovo."
    }
    return $msg
}

function Get-KUserName([string]$id) {
    foreach ($k in @($state.KLists.Keys)) {
        if ($k -like '*|user|*') { foreach ($u in $state.KLists[$k]) { if ($u.V -eq $id) { return $u.N } } }
    }
    return $(if ($id -eq '0') { '(nema)' } else { "Id $id" })
}
function Get-KKeyParam($rd, $val) {
    if ($rd.KeyInt) { return @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$val } }
    return @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = [string]$val }
}

# ---------- prozor stavke ----------
function New-KCard($r, $sec) {
    $card = New-Object System.Windows.Controls.Border
    $card.CornerRadius = New-Object System.Windows.CornerRadius(12)
    $card.Padding = New-Object System.Windows.Thickness(20, 16, 20, 14)
    $card.Margin = New-Object System.Windows.Thickness(0, 0, 0, 14)
    $card.BorderThickness = New-Object System.Windows.Thickness(1)
    $card.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
    $card.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $sp = New-Object System.Windows.Controls.StackPanel
    $hd = New-Object System.Windows.Controls.StackPanel
    $hd.Orientation = 'Horizontal'; $hd.Margin = New-Object System.Windows.Thickness(0, 0, 0, 12)
    $ib = New-Object System.Windows.Controls.Border
    $ib.Width = 30; $ib.Height = 30; $ib.CornerRadius = New-Object System.Windows.CornerRadius(8); $ib.Margin = New-Object System.Windows.Thickness(0, 0, 12, 0)
    $ib.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush')
    $it = New-Object System.Windows.Controls.TextBlock
    $it.Text = [string][char]$sec.I; $it.FontFamily = $r.Win.FindResource('IconFont'); $it.FontSize = 14
    $it.HorizontalAlignment = 'Center'; $it.VerticalAlignment = 'Center'
    $it.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    $ib.Child = $it
    $tt = New-Object System.Windows.Controls.TextBlock
    $tt.Text = $sec.N; $tt.FontSize = 15; $tt.FontWeight = 'SemiBold'; $tt.VerticalAlignment = 'Center'
    [void]$hd.Children.Add($ib); [void]$hd.Children.Add($tt)
    [void]$sp.Children.Add($hd)
    $card.Child = $sp
    return @{ Card = $card; Body = $sp }
}

function New-KFieldControl($r, $f) {
    switch ($f.T) {
        'flag' { $c = New-Object System.Windows.Controls.CheckBox; $c.Content = $f.L; $c.Margin = New-Object System.Windows.Thickness(0, 24, 0, 0)
                 $c.Add_Click({ Update-KRecDirty }); return $c }
        'memo' { $c = New-Object System.Windows.Controls.TextBox; $c.Style = $r.Win.FindResource('MultiLineBox'); $c.Height = 150
                 $c.Add_TextChanged({ Update-KRecDirty }); return $c }
        'user' { $c = New-Object System.Windows.Controls.ComboBox; $c.Height = 36
                 $c.Add_SelectionChanged({ Update-KRecDirty }); return $c }
        { $_ -in @('list', 'cd', 'ref') } {
            $c = New-Object System.Windows.Controls.ComboBox; $c.Height = 36; $c.IsEditable = $true; $c.IsTextSearchEnabled = $true
            $c.Tag = $f
            $c.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{ Update-KRecDirty })
            $c.Add_DropDownOpened({ param($s, $e) Update-KComboItems $s })
            return $c }
        default {
            $c = New-Object System.Windows.Controls.TextBox
            if ($f.T -eq 'ro') {
                $c.IsReadOnly = $true; $c.IsTabStop = $false
                $c.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'MutedBrush')
            } else {
                if ($f.Max) { $c.MaxLength = [int]$f.Max }
                $c.Add_TextChanged({ Update-KRecDirty })
            }
            return $c
        }
    }
}
# Postojece vrijednosti u padajucoj listi (ucitaju se pri prvom otvaranju)
function Update-KComboItems($cmb) {
    $r = $state.KRec
    $f = $cmb.Tag
    if ($null -eq $r -or $null -eq $f -or $cmb.Items.Count -gt 0) { return }
    try {
        $keep = $cmb.Text
        $list = Get-KList $r.Conn $r.Def $f
        foreach ($x in $list) {
            $it = New-Object System.Windows.Controls.ComboBoxItem
            $it.Content = $x.V
            if ($x.N) { $it.ToolTip = $x.N }
            [void]$cmb.Items.Add($it)
        }
        $cmb.Text = $keep
    } catch { Set-Msg $r.RecStatus ('Lista se ne može učitati: ' + $_.Exception.Message) 'err' }
}

function Initialize-KRecUi($r) {
    $rd = $r.Def
    $r.RecBody.Children.Clear(); $r.RecNav.Items.Clear(); $r.Fields.Clear(); $r.Cards = @{}
    $r.StatGrid = $null; $r.StatBtn = $null                                   # 3.47.0: sekcija bez pregleda (Kontakt osobe)
    foreach ($sec in $rd.Sections) {
        $cb = New-KCard $r $sec
        $r.Cards[$sec.N] = $cb.Card
        if ($sec.Stat) {
            $g = New-Object System.Windows.Controls.Grid
            $r.StatGrid = $g
            $btn = New-Object System.Windows.Controls.Button
            $btn.Content = 'Učitaj pregled'; $btn.Height = 32; $btn.Padding = New-Object System.Windows.Thickness(14, 0, 14, 0)
            $btn.HorizontalAlignment = 'Left'; $btn.Add_Click({ Import-KRecStats })
            $r.StatBtn = $btn
            [void]$cb.Body.Children.Add($g); [void]$cb.Body.Children.Add($btn)
        } elseif ($sec.Evid) {
            $tb = New-Object System.Windows.Controls.TextBox
            $tb.Style = $r.Win.FindResource('CopyText'); $tb.TextWrapping = 'Wrap'
            $r.EvidText = $tb
            [void]$cb.Body.Children.Add($tb)
        } else {
            $g = New-Object System.Windows.Controls.Grid
            foreach ($w in @(1, 0, 1)) {
                $cd = New-Object System.Windows.Controls.ColumnDefinition
                $cd.Width = $(if ($w) { New-Object System.Windows.GridLength(1, 'Star') } else { New-Object System.Windows.GridLength(18) })
                [void]$g.ColumnDefinitions.Add($cd)
            }
            $row = -1; $col = 0
            foreach ($f in @($rd.Fields | Where-Object { $_.S -eq $sec.N })) {
                if ($f.Wide) { $row++; $place = 0; $col = 0 }
                elseif ($col -eq 0) { $row++; $place = 0; $col = 2 }
                else { $place = 2; $col = 0 }
                while ($g.RowDefinitions.Count -le $row) { [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
                $cell = New-Object System.Windows.Controls.StackPanel
                $cell.Margin = New-Object System.Windows.Thickness(0, 0, 0, 12)
                $lbl = $null
                if ($f.T -ne 'flag') {
                    $lbl = New-Object System.Windows.Controls.TextBlock
                    $lbl.Text = $f.L; $lbl.Style = $r.Win.FindResource('Label')
                    [void]$cell.Children.Add($lbl)
                }
                $ctrl = New-KFieldControl $r $f
                if ($f.Act) {                                    # 3.57.0: dugme desno od polja (npr. Korisničko ime - Promijeni...)
                    $dp = New-Object System.Windows.Controls.DockPanel
                    $ab = New-Object System.Windows.Controls.Button
                    $ab.Content = $f.Act.T; $ab.Tag = $f.Act.Run; $ab.IsTabStop = $true
                    $ab.Padding = New-Object System.Windows.Thickness(12, 0, 12, 0); $ab.Margin = New-Object System.Windows.Thickness(8, 0, 0, 0)
                    if ($f.Act.Tip) { $ab.ToolTip = $f.Act.Tip }
                    $ab.Add_Click({ param($s, $e) & $s.Tag })
                    [System.Windows.Controls.DockPanel]::SetDock($ab, [System.Windows.Controls.Dock]::Right)
                    [void]$dp.Children.Add($ab); [void]$dp.Children.Add($ctrl)
                    [void]$cell.Children.Add($dp)
                } else { [void]$cell.Children.Add($ctrl) }
                $hint = $null
                if ($f.T -in @('ref', 'cd')) {           # naziv iz sifarnika ispod polja (npr. posta -> mjesto)
                    $hint = New-Object System.Windows.Controls.TextBlock
                    $hint.FontSize = 11; $hint.Margin = New-Object System.Windows.Thickness(2, 4, 0, 0); $hint.TextTrimming = 'CharacterEllipsis'
                    $hint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
                    [void]$cell.Children.Add($hint)
                }
                if ($f.Warn) { $ctrl.ToolTip = $f.Warn }
                [System.Windows.Controls.Grid]::SetRow($cell, $row)
                [System.Windows.Controls.Grid]::SetColumn($cell, $place)
                if ($f.Wide) { [System.Windows.Controls.Grid]::SetColumnSpan($cell, 3) }
                [void]$g.Children.Add($cell)
                [void]$r.Fields.Add(@{ Spec = $f; Ctrl = $ctrl; Label = $lbl; Orig = ''; Hint = $hint })
            }
            [void]$cb.Body.Children.Add($g)
        }
        [void]$r.RecBody.Children.Add($cb.Card)
        # stavka menija
        $li = New-Object System.Windows.Controls.ListBoxItem
        $p = New-Object System.Windows.Controls.StackPanel; $p.Orientation = 'Horizontal'
        $ic = New-Object System.Windows.Controls.TextBlock
        $ic.Text = [string][char]$sec.I; $ic.FontFamily = $r.Win.FindResource('IconFont'); $ic.Width = 25; $ic.FontSize = 14; $ic.VerticalAlignment = 'Center'
        $ic.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentBrush')          # ikone bocnog menija u boji akcenta (macOS)
        $tx = New-Object System.Windows.Controls.TextBlock; $tx.Text = $sec.N; $tx.VerticalAlignment = 'Center'
        [void]$p.Children.Add($ic); [void]$p.Children.Add($tx)
        $li.Content = $p; $li.Tag = $sec
        [void]$r.RecNav.Items.Add($li)
    }
}

# Ucitaj stavku iz baze u kontrole
function Import-KRecord {
    $r = $state.KRec
    $rd = $r.Def
    $cols = @($rd.Fields | ForEach-Object { "t.$($_.Col)" } | Select-Object -Unique)
    $sql = "SET NOCOUNT ON; SELECT $($cols -join ', '), t.adTimeIns, t.adTimeChg, ISNULL(ui.acSubject, '') AS UserIns, ISNULL(uc.acSubject, '') AS UserChg " +
           "FROM dbo.$($rd.Table) t LEFT JOIN dbo.tPA_User ui ON ui.anUserId = t.anUserIns LEFT JOIN dbo.tPA_User uc ON uc.anUserId = t.anUserChg " +
           "WHERE t.$($rd.Key) = @key;"
    try {
        Invoke-OSql $r.Conn $sql @{ '@key' = (Get-KKeyParam $rd $r.Key) } 'table' 60
        $dt = $state.ORes.Tables[0]
        if ($dt.Rows.Count -eq 0) { Set-Msg $r.RecStatus "Stavka '$($r.Key)' više ne postoji u bazi." 'err'; return }
        $row = $dt.Rows[0]
        if (@($rd.Fields | Where-Object { $_.T -eq 'user' }).Count -gt 0) { [void](Get-KList $r.Conn $rd @{ T = 'user'; Col = 'anClerk' }) }
        foreach ($rf in @($rd.Fields | Where-Object { $_.T -in @('ref', 'cd') })) { [void](Get-KList $r.Conn $rd $rf) }
    } catch { Set-Msg $r.RecStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    $r.Loading = $true
    try {
        foreach ($fx in $r.Fields) {
            $f = $fx.Spec
            $fx.Orig = Get-KNorm $f $row[$f.Col]
            switch ($f.T) {
                'flag' { $fx.Ctrl.IsChecked = ($fx.Orig -eq 'T') }
                'user' {
                    $fx.Ctrl.Items.Clear()
                    $none = New-Object System.Windows.Controls.ComboBoxItem; $none.Content = '(nema)'; $none.Tag = '0'
                    [void]$fx.Ctrl.Items.Add($none)
                    $sel = $(if ($fx.Orig -eq '0' -or $fx.Orig -eq '') { $none } else { $null })
                    foreach ($u in (Get-KList $r.Conn $rd $f)) {
                        $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $u.N; $it.Tag = $u.V
                        [void]$fx.Ctrl.Items.Add($it)
                        if ($u.V -eq $fx.Orig) { $sel = $it }
                    }
                    if ($null -eq $sel) { $sel = New-Object System.Windows.Controls.ComboBoxItem; $sel.Content = "Id $($fx.Orig)"; $sel.Tag = $fx.Orig; [void]$fx.Ctrl.Items.Add($sel) }
                    $fx.Ctrl.SelectedItem = $sel
                }
                default { $fx.Ctrl.Text = $fx.Orig }
            }
        }
    } finally { $r.Loading = $false }
    # zaglavlje
    $name = $(if ($rd.NameCol) { ([string]$row[$rd.NameCol]).Trim() } elseif ($rd.Key -eq 'anUserID') { (@($row['acName'], $row['acSurname']) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) -join ' ' } else { ([string]$row['acName2']).Trim() })
    if (-not $name) { $name = [string]$r.Key }
    $r.RecTitle.Text = $name
    $r.Win.Title = "Cer IT - $($rd.Noun): $name"
    $sub = $(if ($rd.NameCol) { @("Šifra $($r.Key)") } elseif ($rd.Key -eq 'anUserID') {
                 @("Id $($r.Key)", $(if (([string]$row['acUserId']).Trim()) { 'korisničko ime ' + ([string]$row['acUserId']).Trim() }),
                   $(if (([string]$row['acDept']).Trim()) { 'odjeljenje ' + ([string]$row['acDept']).Trim() }))
             } else {
                 @("Šifra $($r.Key)", $(if (([string]$row['acCode']).Trim()) { 'PIB ' + ([string]$row['acCode']).Trim() }),
                   ((@(([string]$row['acAddress']).Trim(), ([string]$row['acPost']).Trim()) | Where-Object { $_ }) -join ', '))
             })
    $r.RecSub.Text = (@($sub | Where-Object { $_ })) -join '  ·  '
    $act = (Get-KNorm @{ T = 'flag' } $row['acActive']) -eq 'T'
    $r.RecBadgeText.Text = $(if ($act) { 'Aktivan' } else { 'Neaktivan' })
    $r.RecBadge.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($(if ($act) { '#2E9E5B' } else { '#D64545' })))
    $r.EvidText.Text = "Unesen: $(Get-KNorm @{ T = 'text' } $row['adTimeIns'])$(if ([string]$row['UserIns']) { '  ·  ' + ([string]$row['UserIns']).Trim() })`n" +
                       "Zadnja izmjena: $(Get-KNorm @{ T = 'text' } $row['adTimeChg'])$(if ([string]$row['UserChg']) { '  ·  ' + ([string]$row['UserChg']).Trim() })`n" +
                       "Tabela: $($rd.Table)  ·  $($r.Conn.Server) / $($r.Conn.Database)"
    # pregled (promet, zalihe, aktivnost) se ucitava na zahtjev
    if ($null -ne $r.StatGrid) { $r.StatGrid.Children.Clear(); $r.StatGrid.RowDefinitions.Clear(); $r.StatGrid.ColumnDefinitions.Clear() }
    if ($null -ne $r.StatBtn) { Show-Visible $r.StatBtn $true }
    $r.StatLoaded = $false
    Update-KRecNavButtons
    Update-KRecDirty
    Set-Msg $r.RecStatus "Učitano $(Get-Date -Format 'HH:mm:ss')." 'muted'
}

function Update-KRecDirty {
    $r = $state.KRec
    if ($null -eq $r -or $r.Loading) { return }
    $n = 0
    foreach ($fx in $r.Fields) {
        if ($fx.Spec.T -eq 'ro') { continue }
        $ch = ((Get-KFieldText $fx) -cne $fx.Orig)
        if ($ch) { $n++ }
        if ($fx.Label) {
            $fx.Label.Text = $(if ($ch) { "$($fx.Spec.L)  •" } else { $fx.Spec.L })
            $fx.Label.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ch) { 'AccentTextBrush' } else { 'MutedBrush' }))
        } elseif ($fx.Spec.T -eq 'flag') {
            $fx.Ctrl.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, $(if ($ch) { 'AccentTextBrush' } else { 'TextBrush' }))
        }
    }
    foreach ($fx in @($r.Fields | Where-Object { $_.Hint })) {
        $val = Get-KFieldText $fx
        $ck = Get-KListKey $r.Conn $r.Def $fx.Spec
        $list = $(if ($state.KLists.ContainsKey($ck)) { $state.KLists[$ck] } else { $null })
        $hit = $null
        if ($list) { foreach ($x in $list) { if ($x.V -eq $val) { $hit = $x; break } } }
        $what = $(if ($fx.Spec.Ref) { $fx.Spec.Ref.What } else { 'šifarniku nosilaca troška' })
        $fx.Hint.Text = $(if (-not $val) { '' } elseif ($hit) { $(if ($hit.N) { $hit.N } else { 'postoji u šifarniku' }) } elseif ($list) { "'$val' ne postoji u $what" } else { '' })
        $fx.Hint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($val -and $list -and -not $hit) { 'ErrBrush' } else { 'MutedBrush' }))
    }
    $r.Dirty = $n
    $r.RecSave.IsEnabled = ($n -gt 0)
    $r.RecDirty.Text = $(if ($n -gt 0) { "Izmijenjeno polja: $n" } else { 'Nema izmjena' })
    $r.RecDirty.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($n -gt 0) { 'AccentTextBrush' } else { 'DisabledBrush' }))
}

# Promet / zalihe / aktivnost (samo citanje)
function Import-KRecStats {
    $r = $state.KRec
    if ($null -eq $r -or $r.StatLoaded) { return }
    $k = $r.Sec.Def.Key
    try {
        Invoke-OSql $r.Conn $sqlKStat[$k] @{ '@key' = (Get-KKeyParam $r.Def $r.Key) } 'table' 120
        $ds = $state.ORes
    } catch { Set-Msg $r.RecStatus ('Pregled se ne može učitati: ' + $_.Exception.Message) 'err'; return }
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $fmtN = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { ([decimal]$v).ToString('N0', $en) } }
    $fmtM = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { ([decimal]$v).ToString('N2', $en) } }
    $fmtD = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { ([datetime]$v).ToString('dd.MM.yyyy') } }
    $y = (Get-Date).Year
    $items = @()
    switch ($k) {
        'Dostava' {
            $a = $ds.Tables[0].Rows[0]
            $items = @(@('Dokumenata', (& $fmtN $a['Dokumenata'])), @('Zadnji dokument', (& $fmtD $a['ZadnjiDok'])),
                       @('Narudžbi', (& $fmtN $a['Narudzbi'])), @('Zadnja narudžba', (& $fmtD $a['ZadnjaNar'])),
                       @('Kupaca sa ovim načinom', (& $fmtN $a['Kupaca'])), @('Dobavljača sa ovim načinom', (& $fmtN $a['Dobavljaca'])))
        }
        'Kupci' {
            $a = $ds.Tables[0].Rows[0]; $o = $ds.Tables[1].Rows[0]
            $items = @(@("Prodaja $y (sa PDV)", (& $fmtM $a['IznosOve'])), @("Prodajnih dokumenata $y", (& $fmtN $a['DokOve'])),
                       @("Prodaja $($y - 1) (sa PDV)", (& $fmtM $a['IznosProsle'])), @("Prodajnih dokumenata $($y - 1)", (& $fmtN $a['DokProsle'])),
                       @('Svih dokumenata (kupac primalac)', (& $fmtN $a['DokUkupno'])), @('Zadnji dokument', (& $fmtD $a['ZadnjiDok'])),
                       @('Otvorenih narudžbenica', (& $fmtN $o['Otvorenih'])), @('Iznos otvorenih narudžbenica', (& $fmtM $o['IznosOtvorenih'])))
        }
        'Objekti' {
            $a = $ds.Tables[0].Rows[0]; $b = $ds.Tables[1].Rows[0]
            $items = @(@('Artikala na zalihi (≠ 0)', (& $fmtN $a['Artikala'])), @('Artikala u minusu', (& $fmtN $a['Negativnih'])),
                       @('Ukupna količina', ([double]$a['Kolicina']).ToString('N3', $en)), @('Vrijednost zalihe', ([double]$a['Vrijednost']).ToString('N2', $en)),
                       @("Prodaja $y (sa PDV)", (& $fmtM $b['IznosOve'])), @("Prodajnih dokumenata $y", (& $fmtN $b['DokOve'])),
                       @("Prodaja $($y - 1) (sa PDV)", (& $fmtM $b['IznosProsle'])), @('Zadnji prodajni dokument', (& $fmtD $b['ZadnjiDok'])))
        }
        'Korisnici' {
            $a = $ds.Tables[0].Rows[0]
            $nos = [string]$a['Nosioci']; $nb = [int]$a['NosiocaBroj']; $po = [string]$a['NosiociPo']
            $nosTxt = $(if ($nb -eq 0) { 'nosilac troška nije pronađen' } elseif ($nb -le 2) { "nosilac $nos" } elseif (($nb % 10) -in 2..4 -and ($nb % 100) -notin 12..14) { "$nb nosioca troška" } else { "$nb nosilaca troška" })
            $nosTip = $(if ($nb -eq 0) { "Nema nosioca troška čija je šifra ili naziv jednaka korisničkom imenu ili imenu i prezimenu,`nniti nosioca na kome je ovaj korisnik upisan kao odgovorna osoba." }
                        else { "Nosilac troška (na stavkama dokumenta): $nos`n" +
                               $(if ($po -eq 'odgovorna') { 'Pronađen po odgovornoj osobi na nosiocu (šifra i naziv nosioca ne odgovaraju korisniku).' } else { 'Pronađen po šifri ili nazivu nosioca (= korisničko ime ili ime i prezime).' }) +
                               "`nDokument se broji jednom, bez obzira na to koliko stavki ima sa ovim nosiocem." })
            $zk = $(if ($a['ZadnjiKey'] -is [System.DBNull]) { '' } else { ([string]$a['ZadnjiKey']).Trim() })
            $zSub = $(if ($zk) { (@(([string]$a['ZadnjiBroj']).Trim(), ([string]$a['ZadnjiVrsta']).Trim()) | Where-Object { $_ }) -join '  ·  ' } else { '' })
            $r.KorInfo = @{ Ime = ([string]$a['Ime']).Trim(); Nosioci = $nos; NosTxt = $nosTxt }
            $items = @(@('Sesija sada', $(if ($a['SesijeSada'] -is [System.DBNull]) { 'nema prava za pregled' } else { & $fmtN $a['SesijeSada'] })),
                       @('Zadnja aktivnost (sesija)', $(if ($a['ZadnjaAktivnost'] -is [System.DBNull]) { '-' } else { ([datetime]$a['ZadnjaAktivnost']).ToString('dd.MM.yyyy HH:mm') })),
                       @("Dokumenata $y ($nosTxt)", $(if ($nb -eq 0) { '-' } else { & $fmtN $a['DokOve'] }),
                         @{ Tip = $nosTip; Icon = [string][char]0xE8FD; IconTip = "Prikaži dokumente ($nosTxt)"; Act = $(if ($nb -gt 0) { @{ Kind = 'KorDocs'; Year = $y } }) }),
                       @('Zadnji dokument', (& $fmtD $a['ZadnjiDok']),
                         @{ Sub = $zSub; Tip = $nosTip; Icon = [string][char]0xE8A7; IconTip = 'Otvori zadnji dokument'; Act = $(if ($zk) { @{ Kind = 'Doc'; Key = $zk } }) }),
                       @('Kupaca (komercijalista)', (& $fmtN $a['Kupaca'])))
        }
    }
    $g = $r.StatGrid
    $g.Children.Clear(); $g.RowDefinitions.Clear(); $g.ColumnDefinitions.Clear()
    for ($c = 0; $c -lt 2; $c++) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = New-Object System.Windows.GridLength(1, 'Star'); [void]$g.ColumnDefinitions.Add($cd) }
    for ($i = 0; $i -lt $items.Count; $i++) {
        if ($i % 2 -eq 0) { [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
        $ex = $(if ($items[$i].Count -gt 2) { $items[$i][2] } else { $null })      # dodatno: Sub (red ispod), Tip, ikonica sa akcijom
        $tile = New-Object System.Windows.Controls.Border
        $tile.CornerRadius = New-Object System.Windows.CornerRadius(10); $tile.Padding = New-Object System.Windows.Thickness(14, 10, 14, 10)
        $tile.Margin = New-Object System.Windows.Thickness($(if ($i % 2) { 6 } else { 0 }), 0, $(if ($i % 2) { 0 } else { 6 }), 10)
        $tile.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlBrush')
        $sp = New-Object System.Windows.Controls.StackPanel
        $l = New-Object System.Windows.Controls.TextBlock; $l.Text = $items[$i][0]; $l.FontSize = 11.5; $l.TextTrimming = 'CharacterEllipsis'
        $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $v = New-Object System.Windows.Controls.TextBox; $v.Style = $r.Win.FindResource('CopyText')
        $v.Text = $items[$i][1]; $v.FontSize = 17; $v.FontWeight = 'SemiBold'; $v.Margin = New-Object System.Windows.Thickness(0, 3, 0, 0)
        [void]$sp.Children.Add($l); [void]$sp.Children.Add($v)
        if ($null -ne $ex -and $ex.Sub) {
            $sb = New-Object System.Windows.Controls.TextBox; $sb.Style = $r.Win.FindResource('CopyText')
            $sb.Text = $ex.Sub; $sb.FontSize = 11.5; $sb.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
            $sb.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'MutedBrush')
            [void]$sp.Children.Add($sb)
        }
        if ($null -ne $ex -and $ex.Tip) { $l.ToolTip = $ex.Tip }
        $tile.Child = $sp
        if ($null -ne $ex -and $null -ne $ex.Act) {
            $tg = New-Object System.Windows.Controls.Grid
            $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(1, 'Star')
            $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = [System.Windows.GridLength]::Auto
            [void]$tg.ColumnDefinitions.Add($c0); [void]$tg.ColumnDefinitions.Add($c1)
            $tile.Child = $null; [void]$tg.Children.Add($sp)
            $b = New-Object System.Windows.Controls.Button; $b.Style = $r.Win.FindResource('IconButton')
            $b.Content = $ex.Icon; $b.FontSize = 15; $b.Width = 32; $b.Height = 32; $b.VerticalAlignment = 'Top'
            $b.Margin = New-Object System.Windows.Thickness(8, -2, -6, 0); $b.ToolTip = $ex.IconTip; $b.Tag = $ex.Act
            $b.Add_Click({ param($s, $e) Invoke-KStatAction $s.Tag })
            [System.Windows.Controls.Grid]::SetColumn($b, 1); [void]$tg.Children.Add($b)
            $tile.Child = $tg
        }
        [System.Windows.Controls.Grid]::SetRow($tile, [int][Math]::Floor($i / 2)); [System.Windows.Controls.Grid]::SetColumn($tile, $i % 2)
        [void]$g.Children.Add($tile)
    }
    Show-Visible $r.StatBtn $false
    $r.StatLoaded = $true
}

# ---------- Aktivnost korisnika: dokumenti po nosiocu troska ----------
# Ikonica na kartici: Doc = otvori jedan dokument (prozor dokumenta iz Operacija), KorDocs = spisak dokumenata korisnika
function Invoke-KStatAction($t) {
    $r = $state.KRec
    if ($null -eq $r -or $null -eq $t) { return }
    $state.DocLastChanged = $false; $state.KorDocsChanged = $false
    if ($t.Kind -eq 'Doc') { Show-ODocument 'D' $t.Key $r.Conn $r.Win | Out-Null }
    elseif ($t.Kind -eq 'KorDocs') { Show-KorDocs $r.Conn $r.Win (Get-KKeyParam $r.Def $r.Key) ([int]$t.Year) | Out-Null }
    if ($state.DocLastChanged -or $state.KorDocsChanged) { $r.StatLoaded = $false; Import-KRecStats }   # nosilac promijenjen u dokumentu
}

$KorDocCols = @(
    @{ Path = 'Broj';       Head = 'Broj';                 W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Vrsta';      Head = 'Vrsta';                W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'VrstaNaziv'; Head = 'Naziv vrste';          W = 1.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Datum';      Head = 'Datum';                W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Kupac';      Head = 'Kupac';                W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'KupacNaziv'; Head = 'Naziv kupca';          W = 1.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';    Head = 'Objekat';              W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'ZaPlacanje'; Head = 'Za plaćanje';          W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'Stavke';     Head = 'Stavke (nosilac / sve)'; W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
function Show-KorDocs($conn, $owner, $key, [int]$year) {
    $w = New-WpfWindow $korDokXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $kd = @{ Win = $w; Conn = $conn; Key = $key; Grid = $w.FindName('KdGrid'); Search = $w.FindName('KdSearch'); Info = $w.FindName('KdInfo')
             Year = $w.FindName('KdYear'); Title = $w.FindName('KdTitle'); Hint = $w.FindName('KdHint'); Table = $null; Changed = $false; More = $false }
    $state.KorDocs = $kd
    $ki = $state.KRec.KorInfo
    if ($ki -and $ki.Ime) { $kd.Title.Text = "Dokumenti - $($ki.Ime)"; $w.Title = "Cer IT - Dokumenti: $($ki.Ime)" }
    $kd.Hint.Text = 'Dokumenti sa bar jednom stavkom ovog nosioca troška. Dokument se prikazuje jednom, bez obzira na broj stavki. Dvoklik ili Enter = otvori dokument.'
    $kd.Grid.AutoGenerateColumns = $false; $kd.Grid.IsReadOnly = $true; $kd.Grid.SelectionMode = 'Single'
    foreach ($c in $KorDocCols) { [void]$kd.Grid.Columns.Add((New-TextColumn $c $w)) }
    [void](Enable-CerColumnChooser $w $kd.Grid 'KorisnikDokumenti')
    $cy = (Get-Date).Year
    foreach ($yy in @($cy, ($cy - 1), ($cy - 2), ($cy - 3), 0)) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $(if ($yy -eq 0) { 'Sve godine' } else { [string]$yy }); $it.Tag = $yy
        [void]$kd.Year.Items.Add($it)
        if ($yy -eq $year) { $kd.Year.SelectedItem = $it }
    }
    if ($null -eq $kd.Year.SelectedItem) { $kd.Year.SelectedIndex = 0 }
    Add-OClearButton $kd.Search $w
    $kd.Year.Add_SelectionChanged({ if ($state.KorDocs.Win.IsLoaded) { Update-KorDocs } })
    $kd.Search.Add_TextChanged({ Update-KorDocsFilter })
    $kd.Search.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Down' -and $state.KorDocs.Grid.Items.Count -gt 0) { [void]$state.KorDocs.Grid.Focus(); $e.Handled = $true }
    })
    $kd.Grid.Add_MouseDoubleClick({
        param($s, $e)
        if (Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])) { Open-KorDoc }
    })
    $kd.Grid.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Open-KorDoc; $e.Handled = $true } })
    $w.FindName('KdOpen').Add_Click({ Open-KorDoc })
    Register-CerGridCtx $kd.Grid @{ Items = @(@{ Btn = $w.FindName('KdOpen'); T = 'Otvori dokument'; K = 'Enter' }, $CtxCopyDoc); ExportBtn = $w.FindName('KdExcel') }
    Set-CerExportButton $w $w.FindName('KdExcel') { $k = $state.KorDocs; Invoke-ExportGrid $k.Grid $k.Title.Text $k.Info $k.Win $k.Conn } { $k = $state.KorDocs; Export-GridPdf $k.Grid $k.Title.Text $k.Info $k.Win }
    $w.Add_ContentRendered({ Update-KorDocs; [void]$state.KorDocs.Grid.Focus() })
    [void]$w.ShowDialog()
    $state.KorDocsChanged = $kd.Changed
    $state.KorDocs = $null
}
function Update-KorDocs {
    $kd = $state.KorDocs
    $god = [int]$kd.Year.SelectedItem.Tag
    Set-Busy $kd.Win $true
    Set-Msg $kd.Info 'Učitavam...' 'muted'
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        Invoke-OSql $kd.Conn $sqlKorDocs @{ '@key' = $kd.Key; '@god' = $god } 'table' 180
        $dt = $state.ORes.Tables[0]; $nf = $state.ORes.Tables[1].Rows[0]
        $kd.More = $dt.Rows.Count -gt 10000
        if ($kd.More) { $dt.Rows.RemoveAt($dt.Rows.Count - 1) }
        $kd.Table = $dt
        $kd.Grid.ItemsSource = $dt.DefaultView
        $nos = [string]$nf['Nosioci']
        $kd.Nos = $(if ([int]$nf['NosiocaBroj'] -eq 0) { 'nosilac troška nije pronađen' } else { "nosilac troška: $nos" + $(if ([string]$nf['NosiociPo'] -eq 'odgovorna') { ' (po odgovornoj osobi na nosiocu)' } else { '' }) })
        $kd.Ms = $sw.ElapsedMilliseconds
        Update-KorDocsFilter
        if ($kd.Grid.Items.Count -gt 0) { $kd.Grid.SelectedIndex = 0 }
    }
    catch { Set-Msg $kd.Info ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $kd.Win $false }
}
function Update-KorDocsFilter {
    $kd = $state.KorDocs
    if ($null -eq $kd -or $null -eq $kd.Table) { return }
    $q = $kd.Search.Text.Trim()
    Set-CerRowFilter $kd.Table.DefaultView $(if ($q) { Get-RowLikeAny @('Broj', 'Vrsta', 'VrstaNaziv', 'Kupac', 'KupacNaziv', 'Objekat') $q } else { '' })
    $n = $kd.Table.Rows.Count; $vis = $kd.Table.DefaultView.Count
    $txt = $(if ($q) { "Prikazano $vis od $n dokumenata" } else { "Dokumenata: $n" })
    if ($kd.More) { $txt += ' (prikazano najnovijih 10 000 - izaberi godinu)' }
    Set-Msg $kd.Info "$txt  ·  $($kd.Nos)  ·  $([Math]::Round($kd.Ms / 1000.0, 1)) s" 'muted'
}
function Open-KorDoc {
    $kd = $state.KorDocs
    $it = $kd.Grid.SelectedItem
    if ($it -isnot [System.Data.DataRowView]) { Set-Msg $kd.Info 'Izaberi dokument u tabeli.' 'err'; return }
    $state.DocLastChanged = $false
    Show-ODocument 'D' ([string]$it['k']) $kd.Conn $kd.Win | Out-Null
    if ($state.DocLastChanged) { $kd.Changed = $true; Update-KorDocs }      # nosilac / kupac promijenjen - osvjezi spisak
}

# Sacuvaj izmjene stavke: provjera, potvrda sa spiskom (staro -> novo), jedna UPDATE naredba, audit log
function Save-KRecord {
    $r = $state.KRec
    if ($null -eq $r -or $r.Dirty -eq 0) { return $true }
    $rd = $r.Def
    $changes = New-Object System.Collections.ArrayList
    foreach ($fx in $r.Fields) {
        if ($fx.Spec.T -eq 'ro') { continue }
        $nv = Get-KFieldText $fx
        if ($nv -ceq $fx.Orig) { continue }
        $cv = ConvertTo-KParam $fx.Spec $nv
        if (-not $cv.Ok) { Set-Msg $r.RecStatus $cv.Err 'err'; [void]$fx.Ctrl.Focus(); return $false }
        [void]$changes.Add(@{ F = $fx.Spec; New = $nv; Old = $fx.Orig; P = $cv })
    }
    if ($changes.Count -eq 0) { Update-KRecDirty; return $true }
    # vrijednosti iz sifarnika (posta, drzava, valuta, nacin placanja, odjeljenje, nosilac troska) moraju postojati
    foreach ($ch in $changes) {
        $err = Test-KRef $r.Conn $rd $ch.F $ch.New $ch.Old
        if ($err) {
            Set-Msg $r.RecStatus $err 'err'
            $fx = @($r.Fields | Where-Object { [object]::ReferenceEquals($_.Spec, $ch.F) }) | Select-Object -First 1
            if ($fx) { [void]$fx.Ctrl.Focus() }
            return $false
        }
    }
    $short = { param($s, $f) if ($f.T -eq 'flag') { if ($s -eq 'T') { 'DA' } else { 'NE' } } elseif ($f.T -eq 'user') { Get-KUserName $s }
               elseif (-not $s) { '(prazno)' } elseif ($s.Length -gt 60) { $s.Substring(0, 57).Replace("`n", ' ') + '...' } else { $s.Replace("`n", ' ') } }
    $lines = @($changes | ForEach-Object { "$($_.F.L):  $(& $short $_.Old $_.F)  ->  $(& $short $_.New $_.F)" })
    $warn = @($changes | Where-Object { $_.F.Warn } | ForEach-Object { "PAŽNJA ($($_.F.L)): $($_.F.Warn)" })
    $body = "Sačuvati $($changes.Count) izmjena za $($rd.Noun.ToLower()) '$($r.RecTitle.Text)' ($($r.Key)) $(Get-OWhere $r.Conn)?`r`n`r`n" + (Format-OList $lines 20) +
            $(if ($warn.Count) { "`r`n`r`n" + ($warn -join "`r`n") } else { '' })
    if (-not (Show-Confirm $r.Win "$($rd.Noun) - izmjena" $body 'Sačuvaj' ($warn.Count -gt 0))) { return $false }
    $sets = New-Object System.Collections.ArrayList
    $prm = @{ '@key' = (Get-KKeyParam $rd $r.Key) }
    $i = 0
    foreach ($ch in $changes) { [void]$sets.Add("t.$($ch.F.Col) = @p$i"); $prm["@p$i"] = $ch.P.Param; $i++ }
    $sql = "SET NOCOUNT ON; DECLARE @uid int = $CerUidSql; " +
           "UPDATE t SET $($sets -join ', '), t.adTimeChg = GETDATE(), t.anUserChg = ISNULL(@uid, t.anUserChg) " +
           "FROM dbo.$($rd.Table) t WHERE t.$($rd.Key) = @key; SELECT @@ROWCOUNT;"
    try {
        Invoke-OSql $r.Conn $sql $prm 'scalar' 60
        $n = [int]$state.ORes
        if ($n -ne 1) { Set-Msg $r.RecStatus "Izmjena nije upisana: stavka nije pronađena ($n)." 'err'; return $false }
        Write-AuditLog ("SIF     [$($r.Conn.Server) / $($r.Conn.Database)]  $($rd.Noun) $($r.Key): " + ($lines -join ' | '))
    } catch {
        Write-AuditLog "SIF     [$($r.Conn.Server) / $($r.Conn.Database)]  $($rd.Noun) $($r.Key): izmjena NEUSPJELA: $($_.Exception.Message)"
        Set-Msg $r.RecStatus ('Greška, izmjena nije upisana: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return $false
    }
    Update-KGridRow $r.Sec $r.Key
    Import-KRecord
    Set-Msg $r.RecStatus "Sačuvano izmjena: $($changes.Count)." 'ok'
    return $true
}

# Prethodna / sljedeca stavka iz tabele (redoslijed kao u tabeli, sa filterom)
function Get-KRecNeighbour([int]$dir) {
    $r = $state.KRec
    $v = $r.Sec.Grid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return $null }
    $gk = $r.Def.GridKey
    for ($i = 0; $i -lt $v.Count; $i++) {
        if ([string]$v[$i][$gk] -eq [string]$r.Key) {
            $j = $i + $dir
            if ($j -ge 0 -and $j -lt $v.Count) { return $v[$j] }
            return $null
        }
    }
    return $null
}
function Update-KRecNavButtons {
    $r = $state.KRec
    $r.RecPrev.IsEnabled = ($null -ne (Get-KRecNeighbour -1))
    $r.RecNext.IsEnabled = ($null -ne (Get-KRecNeighbour 1))
}
function Move-KRecord([int]$dir) {
    $r = $state.KRec
    $nb = Get-KRecNeighbour $dir
    if ($null -eq $nb) { return }
    if ($r.Dirty -gt 0) {
        if (-not (Show-Confirm $r.Win 'Nesačuvane izmjene' "Ima $($r.Dirty) nesačuvanih izmjena. Sačuvati prije prelaska na drugu stavku?" 'Sačuvaj' $false)) { return }
        if (-not (Save-KRecord)) { return }
    }
    $r.Key = [string]$nb[$r.Def.GridKey]
    $r.Sec.Grid.SelectedItem = $nb
    $r.Sec.Grid.ScrollIntoView($nb)
    Import-KRecord
    Invoke-FadeIn $r.RecBody 160
}

function Show-KRecord($rowView) {
    $sec = Get-KSec
    $rd = $KRec[$sec.Def.Key]
    if ($rd.Custom -eq 'sql') { Show-KSqlLogin ([string]$rowView['Login']); return }          # 3.47.0: SQL prijave - svoja forma
    $conn = $sec.Conn
    if ($null -eq $conn) { $conn = Get-KConn }
    if ($null -eq $conn) { return }
    $w = New-WpfWindow $recXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $kWin)
    $r = @{ Win = $w; Sec = $sec; Def = $rd; Conn = $conn; Key = [string]$rowView[$rd.GridKey]; Fields = (New-Object System.Collections.ArrayList)
            Cards = @{}; StatLoaded = $false; Dirty = 0; Loading = $false; StatGrid = $null; StatBtn = $null; EvidText = $null }
    foreach ($n in @('RecIconBg', 'RecIcon', 'RecTitle', 'RecBadge', 'RecBadgeText', 'RecSub', 'RecPrev', 'RecNext', 'RecNav', 'RecScroll', 'RecBody',
                     'RecStatus', 'RecDirty', 'RecReload', 'RecClose', 'RecSave')) { $r[$n] = $w.FindName($n) }
    $state.KRec = $r
    $r.RecIcon.Text = [string][char]$rd.Icon
    $r.RecIcon.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($rd.Color))
    $r.RecIconBg.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString('#26' + $rd.Color.Substring(1)))
    Initialize-KRecUi $r
    $r.RecNav.Add_SelectionChanged({
        $r = $state.KRec
        $li = $r.RecNav.SelectedItem
        if ($li -isnot [System.Windows.Controls.ListBoxItem]) { return }
        $card = $r.Cards[$li.Tag.N]
        $pt = $card.TransformToAncestor($r.RecBody).Transform((New-Object System.Windows.Point(0, 0)))
        $r.RecScroll.ScrollToVerticalOffset($pt.Y)
        if ($li.Tag.Stat) { Invoke-Later $r.Win { Import-KRecStats } }
    })
    $r.RecSave.Add_Click({ [void](Save-KRecord) })
    $r.RecReload.Add_Click({
        $r = $state.KRec
        if ($r.Dirty -gt 0 -and -not (Show-Confirm $r.Win 'Odbaci izmjene' "Odbaciti $($r.Dirty) nesačuvanih izmjena i učitati stavku ponovo?" 'Odbaci' $true)) { return }
        Import-KRecord
    })
    $r.RecClose.Add_Click({ $state.KRec.Win.Close() })
    $r.RecPrev.Add_Click({ Move-KRecord -1 })
    $r.RecNext.Add_Click({ Move-KRecord 1 })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        $mods = [System.Windows.Input.Keyboard]::Modifiers
        if ($e.Key -eq 'S' -and ($mods -band [System.Windows.Input.ModifierKeys]::Control)) { [void](Save-KRecord); $e.Handled = $true; return }
        if ($e.Key -eq 'F5') { $state.KRec.RecReload.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))); $e.Handled = $true; return }
        if ($e.Key -eq 'Escape') { $state.KRec.Win.Close(); $e.Handled = $true; return }
        if (($mods -band [System.Windows.Input.ModifierKeys]::Alt) -and $e.SystemKey -eq 'Left') { Move-KRecord -1; $e.Handled = $true; return }
        if (($mods -band [System.Windows.Input.ModifierKeys]::Alt) -and $e.SystemKey -eq 'Right') { Move-KRecord 1; $e.Handled = $true; return }
    })
    $w.Add_Closing({
        param($s, $e)
        $r = $state.KRec
        if ($null -eq $r -or $r.Dirty -eq 0) { return }
        if (-not (Show-Confirm $r.Win 'Nesačuvane izmjene' "Ima $($r.Dirty) nesačuvanih izmjena. Zatvoriti bez čuvanja?" 'Zatvori bez čuvanja' $true)) { $e.Cancel = $true }
    })
    $w.Add_ContentRendered({ Import-KRecord })
    [void]$w.ShowDialog()
    $state.KRec = $null
    Update-KCount
}

# Osvjezi jedan red tabele poslije izmjene (isti upit kao sekcija, samo za taj kljuc)
function Update-KGridRow($sec, $key) {
    $v = $sec.Grid.ItemsSource
    if ($v -isnot [System.Data.DataView] -or $null -eq $sec.Conn) { return }
    $rd = $KRec[$sec.Def.Key]
    try {
        $prm = @{ '@key' = (Get-KKeyParam $rd $key) }
        if ($sec.Def.Key -eq 'Objekti') { $prm['@skl'] = (New-OXmlParam $StockWarehouses) }
        Invoke-OSql $sec.Conn $sec.Def.Sql $prm 'table' 60
        $nt = $state.ORes.Tables[0]
        Add-KPhoneKeys $nt
        $old = @($v.Table.Rows | Where-Object { [string]$_[$rd.GridKey] -eq [string]$key }) | Select-Object -First 1
        if ($nt.Rows.Count -eq 0 -or $null -eq $old) { return }
        foreach ($c in $nt.Columns) {
            if ($c.ColumnName -eq 'Oznaci' -or -not $v.Table.Columns.Contains($c.ColumnName)) { continue }
            $v.Table.Columns[$c.ColumnName].ReadOnly = $false
            $old[$c.ColumnName] = $nt.Rows[0][$c.ColumnName]
        }
    } catch { }
}

# ---------- izmjena oznacenih ----------
function Get-KBulkOps { $sec = Get-KSec; return , @($KRec[$sec.Def.Key].Fields | Where-Object { $_.Bulk }) }
function Update-KOpUi {
    $ops = Get-KBulkOps
    $i = $kCmbOp.SelectedIndex
    $kCmbVal.Items.Clear(); $kCmbVal.Text = ''; $kTxtVal.Text = ''
    if ($i -lt 0 -or $i -ge $ops.Count) { return }
    $f = $ops[$i]
    $useCmb = ($f.T -in @('flag', 'list', 'cd', 'ref', 'user'))
    Show-Visible $kCmbVal $useCmb; Show-Visible $kTxtVal (-not $useCmb)
    $kCmbVal.IsEditable = ($f.T -in @('list', 'cd', 'ref'))
    switch ($f.T) {
        'flag' { foreach ($o in @(@('Da (T)', 'T'), @('Ne (F)', 'F'))) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $o[0]; $it.Tag = $o[1]; [void]$kCmbVal.Items.Add($it) }; $kCmbVal.SelectedIndex = 0 }
        default {
            if ($useCmb) {
                $sec = Get-KSec
                $conn = $(if ($sec.Conn) { $sec.Conn } else { Get-KConn })
                if ($null -eq $conn) { return }
                try {
                    if ($f.T -eq 'user') { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = '(nema)'; $it.Tag = '0'; [void]$kCmbVal.Items.Add($it) }
                    foreach ($x in (Get-KList $conn $KRec[$sec.Def.Key] $f)) {
                        $it = New-Object System.Windows.Controls.ComboBoxItem
                        $it.Content = $(if ($f.T -eq 'user') { $x.N } else { $x.V }); $it.Tag = $x.V
                        if ($f.T -ne 'user' -and $x.N) { $it.ToolTip = $x.N }
                        [void]$kCmbVal.Items.Add($it)
                    }
                } catch { Set-Msg $kStatus ('Lista se ne može učitati: ' + $_.Exception.Message) 'err' }
            }
            $kTxtVal.ToolTip = "Nova vrijednost: $($f.L)$(if ($f.Min -ne $null) { " ($($f.Min) - $($f.Mx))" })"
        }
    }
}
function Update-KOpList {
    $kCmbOp.Items.Clear()
    foreach ($f in (Get-KBulkOps)) { [void]$kCmbOp.Items.Add($f.L) }
    $kCmbOp.SelectedIndex = 0
    Show-Visible $kCmbOp.Parent ($kCmbOp.Items.Count -gt 0)                 # 3.47.0: SQL prijave nemaju izmjenu oznacenih
}

function Invoke-KBulk {
    $sec = Get-KSec
    $rd = $KRec[$sec.Def.Key]
    if ($null -eq $sec.Conn -or $sec.Grid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $kStatus 'Prvo učitaj tabelu.' 'err'; return }
    $ops = Get-KBulkOps
    $i = $kCmbOp.SelectedIndex
    if ($i -lt 0) { Set-Msg $kStatus 'Izaberi izmjenu.' 'err'; return }
    $f = $ops[$i]
    $sel = Get-OChecked $sec.Grid
    if ($sel.Count -eq 0) { Set-Msg $kStatus 'Označi bar jedan red (klik na red, Ctrl+klik, Ctrl+A = svi vidljivi).' 'err'; return }
    # nova vrijednost
    switch ($f.T) {
        'flag' { $it = $kCmbVal.SelectedItem; $val = $(if ($it) { [string]$it.Tag } else { '' }) }
        'user' { $it = $kCmbVal.SelectedItem; $val = $(if ($it) { [string]$it.Tag } else { '' }) }
        { $_ -in @('list', 'cd', 'ref') } { $val = $kCmbVal.Text.Trim() }
        default {
            $fx = @{ Spec = $f; Ctrl = $kTxtVal; Orig = '' }
            $val = Get-KFieldText $fx
        }
    }
    if ($f.T -in @('flag', 'user') -and -not $val) { Set-Msg $kStatus 'Izaberi vrijednost.' 'err'; return }
    $cv = ConvertTo-KParam $f $val
    if (-not $cv.Ok) { Set-Msg $kStatus $cv.Err 'err'; return }
    $err = Test-KRef $sec.Conn $rd $f $val 'x'
    if ($err) { Set-Msg $kStatus $err 'err'; return }
    $nameCol = $(if ($sec.Def.Key -eq 'Korisnici') { 'ImePrezime' } else { 'Naziv' })
    $lines = @($sel | Select-Object -First 14 | ForEach-Object { "$(([string]$_[$rd.GridKey]).Trim())   $(([string]$_[$nameCol]).Trim())" })
    $msg = "$($f.L) -> $($cv.Show) za $($sel.Count) označenih ($($sec.Def.Title.ToLower())) $(Get-OWhere $sec.Conn)?`r`n`r`n" + (Format-OList $lines 14 $sel.Count) +
           "`r`n`r`nStavke koje već imaju ovu vrijednost se preskaču." + $(if ($f.Warn) { "`r`n`r`nPAŽNJA: $($f.Warn)" } else { '' })
    if (-not (Show-Confirm $kWin "$($sec.Def.Title) - $($f.L)" $msg 'Primijeni' ([bool]$f.Warn))) { return }
    $keys = @($sel | ForEach-Object { ([string]$_[$rd.GridKey]).Trim() })
    $kt = $(if ($rd.KeyInt) { 'int' } else { 'varchar(30) COLLATE DATABASE_DEFAULT' })
    $kv = $(if ($rd.KeyInt) { 'int' } else { 'varchar(30)' })
    $cmp = $(if ($f.T -eq 'memo') { "ISNULL(CAST(t.$($f.Col) AS nvarchar(max)), N'') <> ISNULL(CAST(@val AS nvarchar(max)), N'')" } else { "(t.$($f.Col) IS NULL OR t.$($f.Col) <> @val)" })
    $sql = "SET NOCOUNT ON; DECLARE @uid int = $CerUidSql; " +
           "DECLARE @k TABLE (k $kt PRIMARY KEY); " +
           "INSERT INTO @k (k) SELECT DISTINCT x.i.value('.', '$kv') FROM @ids.nodes('/r/i') x(i); " +
           "UPDATE t SET t.$($f.Col) = @val, t.adTimeChg = GETDATE(), t.anUserChg = ISNULL(@uid, t.anUserChg) " +
           "FROM dbo.$($rd.Table) t JOIN @k k ON k.k = t.$($rd.Key) WHERE $cmp; SELECT @@ROWCOUNT;"
    try {
        Invoke-OSql $sec.Conn $sql @{ '@ids' = (New-OXmlParam $keys); '@val' = $cv.Param } 'scalar' 120
        $n = [int]$state.ORes
        Write-AuditLog ("SIF     [$($sec.Conn.Server) / $($sec.Conn.Database)]  $($sec.Def.Title): $($f.L) -> $($cv.Show), izmijenjeno $n od $($keys.Count): " + ((@($keys | Select-Object -First 200)) -join ', '))
    } catch {
        Write-AuditLog "SIF     [$($sec.Conn.Server) / $($sec.Conn.Database)]  $($sec.Def.Title): $($f.L) -> $($cv.Show) NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $kStatus ('Greška, izmjena nije upisana: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return
    }
    $keep = @{}; foreach ($k in $keys) { $keep[$k.ToUpperInvariant()] = $true }
    Update-KData $keep
    Set-Msg $kStatus "$($f.L) -> $($cv.Show) upisano za $n od $($keys.Count) označenih." 'ok'
}

# ---------- Sifarnici: kvacice, dvoklik, izmjena oznacenih ----------
$kCmbOp = $kWin.FindName('CmbOpK'); $kCmbVal = $kWin.FindName('CmbValK'); $kTxtVal = $kWin.FindName('TxtValK')
$kCmbOp.Add_SelectionChanged({ Update-KOpUi })
$kWin.FindName('BtnApplyK').Add_Click({ Invoke-KBulk })
foreach ($x in $state.KSec) {
    $x.Grid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $s $e) { Update-KCount } })
    $x.Master.Add_Click({ $g = (Get-KSec).Grid; Set-OChecked $g ((Get-OCheckedCount $g) -ne (Get-ORowCount $g)); Update-KCount })
    $x.Grid.Add_MouseDoubleClick({
        param($s, $e)
        $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
        if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
        $e.Handled = $true
        $state.KOpen = $row.Item
        Invoke-Later $kWin { Show-KRecord $state.KOpen }
    })
}

# ======================================================================================================================
#  3.46.0: Korisnici - novi korisnik, uredi, aktiviraj / deaktiviraj, obrisi (dugmad iznad tabele i desni klik)
#  SQL: KorNovi.sql (provjera pa upis, bez transakcije), KorAktivnost.sql, KorBrisanje.sql (samo korisnik bez istorije)
# ======================================================================================================================
$sqlKorNovi     = Get-CerText 'sql\KorNovi.sql'
$sqlKorAkt      = Get-CerText 'sql\KorAktivnost.sql'
$sqlKorDel      = Get-CerText 'sql\KorBrisanje.sql'
$sqlKorPodaci   = Get-CerText 'sql\KorPodaci.sql'
$sqlKorKontakti = Get-CerText 'sql\KorKontakti.sql'
$sqlKorPickDept = Get-CerText 'sql\KorPickDept.sql'
$korNoviXaml    = Get-CerText 'xaml\korNovi.xaml'
$PickDeptCols = @(
    @{ Path = 'Sifra';   Head = 'Šifra';   W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';   Head = 'Naziv';   W = 2.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Aktivan'; Head = 'Aktivan'; W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
$KUsrLoginRx = '^[\p{L}\p{N}_.@-]{1,30}$'

function Get-KUsrSec { foreach ($x in $state.KSec) { if ($x.Def.Key -eq 'Korisnici') { return $x } }; return $null }
# redovi na koje se radnja odnosi: oznaceni (kvacica), inace izabrani red; -One = jedini oznaceni, inace izabrani
function Get-KUsrRows([switch]$One) {
    $sec = Get-KUsrSec
    $out = New-Object System.Collections.ArrayList
    if ($null -eq $sec -or $sec.Grid.ItemsSource -isnot [System.Data.DataView]) { return , $out }
    $chk = Get-OChecked $sec.Grid
    if ($One) {
        if ($chk.Count -eq 1) { [void]$out.Add($chk[0]) }
        elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { [void]$out.Add($sec.Grid.SelectedItem) }
        return , $out
    }
    if ($chk.Count -gt 0) { $out.AddRange($chk) }
    elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { [void]$out.Add($sec.Grid.SelectedItem) }
    return , $out
}
function Get-KUsrLabel($r) {
    $n = ([string]$r['ImePrezime']).Trim()
    $i = (@(([string]$r['Ime']).Trim(), ([string]$r['Prezime']).Trim()) | Where-Object { $_ }) -join ' '
    if ($i) { $n = $i }
    return "$n ($(([string]$r['KorisnickoIme']).Trim()), Id $($r['Id']))"
}
function Update-KUsrUi {
    $k = (Get-KSec).Def.Key
    foreach ($x in @(@('PanelUsrK', 'Korisnici'), @('PanelCntK', 'Kontakti'), @('PanelSqlK', 'SqlPrijave'), @('PanelBuyK', 'Kupci'), @('PanelDelK', 'Dostava'))) {      # 3.47.0 / 3.48.0
        $p = $kWin.FindName($x[0])
        if ($null -ne $p) { Show-Visible $p ($k -eq $x[1]) }
    }
}
# Osvjezi tabelu Korisnici i izaberi korisnika $id
function Update-KUsrGrid([int]$id) {
    $sec = Get-KUsrSec
    if ($null -eq $sec) { return }
    if ($state.KCur -ne $sec.Index) { $sec.Loaded = $false; return }
    Update-KData
    $v = $sec.Grid.ItemsSource
    if ($id -gt 0 -and $v -is [System.Data.DataView]) {
        foreach ($drv in $v) { if ([int]$drv['Id'] -eq $id) { $sec.Grid.SelectedItem = $drv; $sec.Grid.ScrollIntoView($drv); break } }
    }
}
function Format-KUsrSteps($tbl) {
    return ((@(foreach ($r in $tbl.Rows) { "$([string]$r['Korak']): $(if ([string]$r['Status'] -ne 'OK') { [string]$r['Status'] + ' - ' })$([string]$r['Poruka'])" })) -join "`r`n")
}

# ---------- Novi korisnik ----------
function Show-KUsrNew([string]$preSubj = '', [string]$preIme = '', [string]$prePrezime = '', [string]$preLogin = '') {
    $sec = Get-KUsrSec
    $conn = $(if ($null -ne (Get-KSec).Conn) { (Get-KSec).Conn } elseif ($null -ne $sec -and $null -ne $sec.Conn) { $sec.Conn } else { Get-KConn })
    if ($null -eq $conn) { return }
    $w = New-WpfWindow $korNoviXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $kWin)
    $d = @{ Win = $w; Conn = $conn; NazivAuto = $true; Loading = $false; NewId = 0; SubjSeen = $null; C1Login = '' }
    foreach ($n in @('KnSub', 'KnLogin', 'KnLoginHint', 'KnRole', 'KnIme', 'KnPrezime', 'KnSubj', 'KnSubjPick', 'KnSubjNew', 'KnSubjHint', 'KnContactInfo', 'KnNaziv', 'KnNazivBox', 'KnDept',
                     'KnDeptPick', 'KnDeptHint', 'KnFunkcija', 'KnJezik', 'KnPwd', 'KnPwdHint', 'KnInfo', 'KnMsg', 'KnSave', 'KnCancel')) { $d[$n] = $w.FindName($n) }
    $state.KUsrDlg = $d
    $d.KnSub.Text = "Baza $($conn.Database) na serveru $($conn.Server). Pravi se SQL login (ako ne postoji), korisnik baze sa ulogom i kontakt osoba sa prijavom u Pantheonu."
    $d.KnInfo.Text = 'Prava u Pantheonu (grupe korisnika, dozvole) se dodjeljuju u Pantheonu, kao i do sad. Prije upisa se sve provjeri i prikaže potvrda; bez transakcija - ako neki korak ne uspije, poništi se ono što je napravljeno.'
    $lang = ''
    try {
        Invoke-OSql $conn $sqlKorPodaci @{} 'table' 30
        $ds = $state.ORes
        if ($ds.Tables[0].Rows.Count) { $lang = ([string]$ds.Tables[0].Rows[0]['Jezik']).Trim() }
        foreach ($r in $ds.Tables[1].Rows) { [void]$d.KnRole.Items.Add([string]$r['Uloga']) }
        if ($ds.Tables.Count -gt 2 -and $ds.Tables[2].Rows.Count -and [bool]$ds.Tables[2].Rows[0]['NazivIzracunat']) { Show-Visible $d.KnNazivBox $false; $d.KnNaziv.Text = '' }   # 3.48.1
    } catch { Set-Msg $d.KnMsg ('Podaci se ne mogu učitati: ' + $_.Exception.Message) 'err' -NoToast }
    if ($d.KnRole.Items.Count -eq 0) { [void]$d.KnRole.Items.Add('PAUserRole') }
    $d.KnRole.SelectedIndex = 0
    foreach ($x in @('CG', 'SI')) { [void]$d.KnJezik.Items.Add($x) }
    $d.KnJezik.Text = $lang
    # 3.47.0: iz Kontakt osoba / SQL prijava - subjekat, ime, prezime i korisnicko ime unaprijed
    if ($preSubj) { $d.KnSubj.Text = $preSubj }
    if ($preIme) { $d.KnIme.Text = $preIme }
    if ($prePrezime) { $d.KnPrezime.Text = $prePrezime }
    if ($preLogin) { $d.KnLogin.Text = $preLogin }
    Update-KUsrContacts
    foreach ($tb in @($d.KnLogin, $d.KnIme, $d.KnPrezime, $d.KnSubj, $d.KnNaziv, $d.KnDept, $d.KnFunkcija)) { Add-OClearButton $tb $w }
    $d.KnLogin.Add_TextChanged({ Update-KUsrLoginHint })
    $d.KnNaziv.Add_TextChanged({ $x = $state.KUsrDlg; if (-not $x.Loading) { $x.NazivAuto = (-not $x.KnNaziv.Text.Trim()) } })
    $d.KnSubj.Add_LostFocus({ Update-KUsrContacts })
    $d.KnSubj.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Update-KUsrContacts; $e.Handled = $true } })
    $d.KnDept.Add_LostFocus({ Update-KUsrDeptHint })
    $d.KnSubjPick.Add_Click({
        $x = $state.KUsrDlg
        $r = Show-OPicker $x.Conn 'Izbor subjekta' 'Subjekat korisnika (obično ime i prezime). Pretraga po šifri, nazivu, PIB-u. Enter = traži, dvoklik = izaberi.' $sqlPickSubj $PickSubjCols $x.Win
        if ($r) { $x.KnSubj.Text = $r.Sifra; Update-KUsrContacts }
    })
    $d.KnSubjNew.Add_Click({                                                   # 3.48.0: subjekat za korisnika (ime i prezime)
        $x = $state.KUsrDlg
        $nm = (@($x.KnIme.Text.Trim(), $x.KnPrezime.Text.Trim()) | Where-Object { $_ }) -join ' '
        $code = Show-KSubjNew $x.Win $x.Conn $nm -Person
        if ($code) { $x.KnSubj.Text = $code; $x.SubjSeen = $null; Update-KUsrContacts }
    })
    $d.KnDeptPick.Add_Click({
        $x = $state.KUsrDlg
        $r = Show-OPicker $x.Conn 'Izbor odjeljenja' 'Odjeljenja (subjekti sa oznakom odjeljenje). Enter = traži, dvoklik = izaberi.' $sqlKorPickDept $PickDeptCols $x.Win
        if ($r) { $x.KnDept.Text = $r.Sifra; Update-KUsrDeptHint }
    })
    $d.KnSave.Add_Click({ Save-KUsrNew })
    $d.KnCancel.Add_Click({ $state.KUsrDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Save-KUsrNew; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ [void]$state.KUsrDlg.KnLogin.Focus() })
    Update-KUsrLoginHint
    try { [void]$w.ShowDialog() } finally { $state.KUsrDlg = $null }
    if ($d.NewId -gt 0) {
        if ((Get-KSec).Def.Key -eq 'Korisnici') { Update-KUsrGrid $d.NewId }
        else { $u = Get-KUsrSec; if ($null -ne $u) { $u.Loaded = $false }; Update-KData }      # 3.47.0: iz druge sekcije
    }
}
function Update-KUsrLoginHint {
    $d = $state.KUsrDlg
    if ($null -eq $d) { return }
    $t = $d.KnLogin.Text.Trim()
    if (-not $t) {
        $d.KnLoginHint.Text = 'Prijava u Pantheon i SQL Server (do 30 znakova): slova, brojevi, tačka, crtica, donja crta, @.'
        $d.KnLoginHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush'); return
    }
    if ($t -notmatch $KUsrLoginRx) { $d.KnLoginHint.Text = 'Nedozvoljen znak: dozvoljena su slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka).'; $d.KnLoginHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush'); return }
    $d.KnLoginHint.Text = 'Da li korisnik i SQL login već postoje, provjerava se pri upisu.'
    $d.KnLoginHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
}
function Update-KUsrDeptHint {
    $d = $state.KUsrDlg
    if ($null -eq $d) { return }
    $t = $d.KnDept.Text.Trim()
    if (-not $t) { $d.KnDeptHint.Text = 'Opciono.'; return }
    try {
        Invoke-OSql $d.Conn "SET NOCOUNT ON; SELECT TOP 1 ISNULL(acName2, '') AS Naziv, acDept FROM dbo.tHE_SetSubj WHERE acSubject = @s;" @{ '@s' = (New-OVarchar $t 30) } 'table' 30
        $tb = $state.ORes.Tables[0]
        if ($tb.Rows.Count -eq 0) { $d.KnDeptHint.Text = "Subjekat '$t' ne postoji." }
        elseif ([string]$tb.Rows[0]['acDept'] -ne 'T') { $d.KnDeptHint.Text = "'$t' nije odjeljenje (subjekat bez oznake odjeljenje)." }
        else { $d.KnDeptHint.Text = ([string]$tb.Rows[0]['Naziv']).Trim() }
    } catch { $d.KnDeptHint.Text = 'Provjera nije uspjela: ' + $_.Exception.Message }
}
# 3.46.1: korisnik je uvijek kontakt osoba 1 svog subjekta (anNo = 1 - redni broj osobe u subjektu, nije Id korisnika).
# Kontakt osoba 1: nema je -> pravi se; postoji bez prijave -> dobija prijavu; postoji sa prijavom -> subjekat vec ima korisnika.
function Update-KUsrContacts {
    $d = $state.KUsrDlg
    if ($null -eq $d) { return }
    $subj = $d.KnSubj.Text.Trim()
    if ($null -ne $d.SubjSeen -and $subj -ceq $d.SubjSeen) { return }
    $d.SubjSeen = $subj
    $d.C1Login = ''
    $muted = 'MutedBrush'
    $d.Loading = $true
    try {
        if (-not $subj) {
            $d.KnSubjHint.Text = 'Šifra subjekta korisnika (obično ime i prezime) - Izaberi... za pretragu.'
            $d.KnSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $muted)
            $d.KnContactInfo.Text = 'Izaberi subjekat.'
            $d.KnContactInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $muted)
            return
        }
        try {
            Invoke-OSql $d.Conn $sqlKorKontakti @{ '@subj' = (New-OVarchar $subj 30) } 'table' 30
            $ds = $state.ORes
        } catch {
            $d.KnSubjHint.Text = 'Provjera subjekta nije uspjela: ' + $_.Exception.Message
            $d.KnContactInfo.Text = ''
            $d.SubjSeen = $null
            return
        }
        if ($ds.Tables[1].Rows.Count -eq 0) {
            $d.KnSubjHint.Text = "Subjekat '$subj' ne postoji - izaberi ga (Izaberi...) ili ga prvo dodaj u Pantheonu."
            $d.KnSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
            $d.KnContactInfo.Text = ''
            return
        }
        $nm = ([string]$ds.Tables[1].Rows[0]['Naziv']).Trim()
        $d.KnSubjHint.Text = $(if ($nm) { $nm } else { $subj })
        $d.KnSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $muted)
        $c1 = $(if ($ds.Tables[0].Rows.Count) { $ds.Tables[0].Rows[0] } else { $null })
        if ($null -eq $c1) {
            $d.KnContactInfo.Text = 'Kontakt osoba 1 - nova (pravi se sa korisnikom).'
            $d.KnContactInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $muted)
        } else {
            $ime = ([string]$c1['Ime']).Trim(); $pr = ([string]$c1['Prijava']).Trim()
            if ($pr) {
                $d.C1Login = $pr
                $d.KnContactInfo.Text = "Subjekat već ima korisnika: $ime (prijava $pr). Novi korisnik treba svoj subjekat."
                $d.KnContactInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
            } else {
                $d.KnContactInfo.Text = "Kontakt osoba 1 postoji ($(if ($ime) { $ime } else { 'bez imena' })) - dobiće prijavu i ostaje sa svojim Id-em."
                $d.KnContactInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $muted)
                # ime i prezime iz kontakt osobe ako nisu upisani
                $parts = @($ime -split '\s+', 2)
                if (-not $d.KnIme.Text.Trim() -and $parts.Count -ge 1) { $d.KnIme.Text = $parts[0] }
                if (-not $d.KnPrezime.Text.Trim() -and $parts.Count -ge 2) { $d.KnPrezime.Text = $parts[1] }
            }
        }
        if ($d.NazivAuto) { $d.KnNaziv.Text = $subj }
    } finally { $d.Loading = $false }
}
function Get-KUsrNewParams($d, [bool]$dry) {
    $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = [string]$v } }
    return @{
        '@login' = (& $nv $d.KnLogin.Text.Trim() 128); '@subj' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $d.KnSubj.Text.Trim() }
        '@ime' = (& $nv $d.KnIme.Text.Trim() 256); '@prezime' = (& $nv $d.KnPrezime.Text.Trim() 256); '@title' = (& $nv $d.KnNaziv.Text.Trim() 555)
        '@dept' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $d.KnDept.Text.Trim() }
        '@funkcija' = (& $nv $d.KnFunkcija.Text.Trim() 256); '@jezik' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 2; Value = $d.KnJezik.Text.Trim() }
        '@role' = (& $nv ([string]$d.KnRole.SelectedItem) 128); '@pwd' = (& $nv $d.KnPwd.Password 128)
        '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry }
    }
}
function Save-KUsrNew {
    $d = $state.KUsrDlg
    if ($null -eq $d) { return }
    $login = $d.KnLogin.Text.Trim()
    if (-not $login) { Set-Msg $d.KnMsg 'Upiši korisničko ime.' 'err' -NoToast; [void]$d.KnLogin.Focus(); return }
    if ($login -notmatch $KUsrLoginRx) { Set-Msg $d.KnMsg 'Korisničko ime: dozvoljena su slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' 'err' -NoToast; [void]$d.KnLogin.Focus(); return }
    if (-not $d.KnIme.Text.Trim() -or -not $d.KnPrezime.Text.Trim()) { Set-Msg $d.KnMsg 'Upiši ime i prezime.' 'err' -NoToast; return }
    if (-not $d.KnSubj.Text.Trim()) { Set-Msg $d.KnMsg 'Izaberi subjekat korisnika (Izaberi...).' 'err' -NoToast; [void]$d.KnSubj.Focus(); return }
    if ($d.KnJezik.Text.Trim().Length -gt 2) { Set-Msg $d.KnMsg 'Jezik: najviše 2 slova (npr. CG).' 'err' -NoToast; return }
    Update-KUsrContacts
    if ($d.C1Login) { Set-Msg $d.KnMsg "Subjekat '$($d.KnSubj.Text.Trim())' već ima korisnika (prijava $($d.C1Login)). Novi korisnik treba svoj subjekat." 'err' -NoToast; return }
    # 1) provjera u bazi (nista se ne mijenja)
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKorNovi (Get-KUsrNewParams $d $true) 'table' 60 }
        catch { Set-Msg $d.KnMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -ne 'OK') { Set-Msg $d.KnMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $role = [string]$d.KnRole.SelectedItem
    $pwdSet = [bool]$d.KnPwd.Password
    $lines = @(
        "Korisničko ime: $login",
        "Ime i prezime: $($d.KnIme.Text.Trim()) $($d.KnPrezime.Text.Trim())",
        "Subjekat: $($d.KnSubj.Text.Trim())$(if ([string]$chk['SubjekatNaziv']) { ' - ' + ([string]$chk['SubjekatNaziv']).Trim() })",
        "Kontakt osoba: 1 $(if ([bool]$chk['NoviKontakt']) { '(nova)' } else { '(postojeća: ' + ([string]$chk['KontaktIme']).Trim() + ' - dobija prijavu)' })",
        "Id korisnika (anUserID): $($chk['Id'])$(if (-not [bool]$chk['NoviKontakt']) { ' - Id postojeće kontakt osobe' })",
        "Odjeljenje: $(if ($d.KnDept.Text.Trim()) { $d.KnDept.Text.Trim() } else { '(nema)' })   ·   Jezik: $(if ($d.KnJezik.Text.Trim()) { $d.KnJezik.Text.Trim() } else { '(nema)' })",
        "Uloga u bazi: $role",
        "SQL login: $(if ([bool]$chk['LoginPostoji']) { 'već postoji - koristi se postojeći (lozinka se ne mijenja)' + $(if ([bool]$chk['LoginIskljucen']) { '; PAŽNJA: login je isključen' }) } elseif ($pwdSet) { 'novi, sa lozinkom' } else { 'novi, BEZ lozinke' })")
    $body = "Napraviti korisnika u bazi '$($chk['Baza'])' na serveru '$($d.Conn.Server)'?`r`n`r`n" + ($lines -join "`r`n") +
            "`r`n`r`nPrava u Pantheonu (grupe korisnika) se dodjeljuju u Pantheonu."
    if (-not (Show-Confirm $d.Win 'Novi korisnik' $body 'Napravi korisnika' $false)) { return }
    # 2) upis
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKorNovi (Get-KUsrNewParams $d $false) 'table' 120 }
        catch {
            Write-AuditLog "KORISNIK [$($d.Conn.Server) / $($d.Conn.Database)]  novi '$login': NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $d.KnMsg ('Greška: ' + $_.Exception.Message) 'err' -NoToast; return
        }
    } finally { Set-Busy $d.Win $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $steps = Format-KUsrSteps $state.ORes.Tables[1]
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("KORISNIK [$($d.Conn.Server) / $($d.Conn.Database)]  novi '$login' (Id $($res['Id']), subjekat $($d.KnSubj.Text.Trim()), uloga $role, lozinka: $(if ($pwdSet) { 'da' } else { 'ne' })): " +
                    $(if ($ok) { 'OK' } else { 'NEUSPJELO' }) + ' | ' + ($steps -replace "`r`n", ' | '))
    if (-not $ok) { Set-Msg $d.KnMsg ("Korisnik nije napravljen.`r`n" + $steps) 'err' -NoToast; return }
    $d.NewId = [int]$res['Id']
    $d.KnPwd.Clear()
    Set-Msg $kStatus "Korisnik '$login' je napravljen (Id $($res['Id'])). $($steps -replace "`r`n", '  ·  ')" 'ok'
    $d.Win.Close()
}

# ---------- Uredi (postojeci prozor stavke) ----------
function Edit-KUsr {
    $rows = Get-KUsrRows -One
    if ($rows.Count -eq 0) { Set-Msg $kStatus 'Izaberi korisnika u tabeli (klik na red).' 'err'; return }
    Show-KRecord $rows[0]
}

# ---------- Novo korisnicko ime ----------
# 3.57.0: novo korisnicko ime korisnika Pantheona (prijava na SQL Serveru + korisnik u Pantheonu) - forma SQL prijave,
# kursor u polju Prijava; provjere, potvrda i vracanje u KSqlLoginRename.sql. Poslije: tabela Korisnici i otvoreni prozor korisnika.
function Invoke-KUsrRename([string]$login, [int]$id, $owner = $null) {
    $login = $login.Trim()
    if (-not $login) { Set-Msg $kStatus 'Korisnik nema korisničko ime (prijavu).' 'err'; return }
    Show-KSqlLogin $login -Rename -Owner $owner
    $res = $state.KSqlLast
    if ($null -eq $res -or -not $res.Renamed) { return }
    $sec = Get-KUsrSec
    if ($null -ne $sec) { if ($state.KCur -eq $sec.Index) { Update-KUsrGrid $id } else { $sec.Loaded = $false } }
    $r = $state.KRec
    if ($null -ne $r -and $r.Def.Key -eq 'anUserID' -and [string]$r.Key -eq [string]$id) {
        if ($r.Dirty -eq 0) { Import-KRecord }
        else {                                                               # nesacuvane izmjene ostaju - mijenja se samo polje imena
            foreach ($fx in $r.Fields) { if ($fx.Spec.Col -eq 'acUserId') { $fx.Orig = [string]$res.Login; $fx.Ctrl.Text = [string]$res.Login } }
        }
    }
    Set-Msg $kStatus "Korisničko ime: $($res.Old) -> $($res.Login)." 'ok'
}
function Invoke-KUsrRenameRec {
    $r = $state.KRec
    if ($null -eq $r) { return }
    $fx = @($r.Fields | Where-Object { $_.Spec.Col -eq 'acUserId' }) | Select-Object -First 1
    if ($null -eq $fx) { return }
    if (-not ([string]$fx.Orig).Trim()) { Set-Msg $r.RecStatus 'Korisnik nema korisničko ime (prijavu).' 'err'; return }
    Invoke-KUsrRename ([string]$fx.Orig) ([int]$r.Key) $r.Win
}
# ---------- Aktiviraj / deaktiviraj ----------
function Invoke-KUsrActive($rowsIn = $null) {
    $sec = Get-KUsrSec
    if ($null -ne $rowsIn) { $rows = @($rowsIn) } else { $rows = Get-KUsrRows }
    if ($null -eq $sec -or $rows.Count -eq 0) { Set-Msg $kStatus 'Izaberi korisnika u tabeli ili označi više njih.' 'err'; return }
    $act = @($rows | Where-Object { ([string]$_['Aktivan']).Trim() -eq 'DA' })
    $on = ($act.Count -eq 0)                                     # svi neaktivni -> aktiviraj; inace deaktiviraj aktivne
    $list = @($(if ($on) { $rows } else { $act }))
    $me = $LoginUser
    if (-not $on -and @($list | Where-Object { ([string]$_['KorisnickoIme']).Trim() -eq $me }).Count -gt 0 -and $list.Count -eq 1) {
        Set-Msg $kStatus 'To je tvoj nalog - ne može se deaktivirati iz Cer IT-a.' 'err'; return
    }
    $lines = @($list | Select-Object -First 14 | ForEach-Object { Get-KUsrLabel $_ })
    $verb = $(if ($on) { 'Aktivirati' } else { 'Deaktivirati' })
    $body = "$verb $($list.Count) $(if ($list.Count -eq 1) { 'korisnika' } else { 'korisnika' }) $(Get-OWhere $sec.Conn)?`r`n`r`n" + (Format-OList $lines 14 $list.Count) + "`r`n`r`n" +
            $(if ($on) { 'Aktivan = DA: korisnik ponovo može da se prijavi u Pantheon.' }
              else { 'Aktivan = NE: korisnik ne može da se prijavi u Pantheon; istorija dokumenata ostaje. Tvoj nalog i administratori servera se ne diraju.' })
    $chkText = $(if ($on) { 'Uključi i SQL login (ako je isključen)' } else { 'Isključi i SQL login (bez njega se ne može spojiti ni na SQL Server - preporučeno, naročito za login bez lozinke)' })
    $c = Show-ConfirmCheck $kWin "Korisnici - $(if ($on) { 'aktiviraj' } else { 'deaktiviraj' })" $body $(if ($on) { 'Aktiviraj' } else { 'Deaktiviraj' }) (-not $on) $chkText $true
    if (-not $c.Ok) { return }
    $ids = @($list | ForEach-Object { [string][int]$_['Id'] })
    try {
        Invoke-OSql $sec.Conn $sqlKorAkt @{ '@ids' = (New-OXmlParam $ids); '@on' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $on }; '@sqlLogin' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $c.Checked } } 'table' 120
    } catch {
        Write-AuditLog "KORISNIK [$($sec.Conn.Server) / $($sec.Conn.Database)]  $verb $($ids -join ', '): NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; return
    }
    $t = $state.ORes.Tables[0]
    $out = @(foreach ($r in $t.Rows) { "$([string]$r['Korisnik']): $([string]$r['Pantheon'])$(if ([string]$r['SqlLogin']) { ', SQL login ' + [string]$r['SqlLogin'] })" })
    Write-AuditLog ("KORISNIK [$($sec.Conn.Server) / $($sec.Conn.Database)]  $verb (SQL login: $(if ($c.Checked) { 'da' } else { 'ne' })): " + ($out -join ' | '))
    $bad = @($out | Where-Object { $_ -match 'GREŠKA' })
    $keep = @{}; foreach ($i in $ids) { $keep[$i] = $true }
    Update-KData $keep
    Set-Msg $kStatus (($out | Select-Object -First 6) -join '  ·  ') $(if ($bad.Count) { 'err' } else { 'ok' })
}

# ---------- Obrisi (samo korisnik bez istorije) ----------
function Remove-KUsr {
    $sec = Get-KUsrSec
    if ($null -ne $sec -and (Get-OCheckedCount $sec.Grid) -gt 1) { Set-Msg $kStatus 'Za brisanje označi (ili izaberi) samo jednog korisnika.' 'err'; return }
    $rows = Get-KUsrRows -One
    if ($null -eq $sec -or $rows.Count -eq 0) { Set-Msg $kStatus 'Izaberi jednog korisnika u tabeli (klik na red).' 'err'; return }
    $r = $rows[0]
    $id = [int]$r['Id']; $login = ([string]$r['KorisnickoIme']).Trim(); $label = Get-KUsrLabel $r
    $prm = { param($dry, $drop) @{ '@id' = @{ Type = [System.Data.SqlDbType]::Int; Value = $id }; '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $login }
                                  '@dropLogin' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $drop }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    Set-Busy $kWin $true
    try {
        try { Invoke-OSql $sec.Conn $sqlKorDel (& $prm $true $false) 'table' 180 }
        catch { Set-Msg $kStatus ('Greška pri provjeri: ' + $_.Exception.Message) 'err'; return }
    } finally { Set-Busy $kWin $false }
    $info = $state.ORes.Tables[0].Rows[0]
    $why = @(foreach ($x in $state.ORes.Tables[1].Rows) { "$([string]$x['Stavka']): $(if ([int]$x['Broj'] -lt 0) { 'nije provjereno' } elseif ([int]$x['Broj'] -ge 1000) { '1000+' } else { [int]$x['Broj'] })" })
    if ([string]$info['Status'] -ne 'OK') {
        $body = "$label`r`n`r`n$([string]$info['Poruka'])" + $(if ($why.Count) { "`r`n`r`n" + ($why -join "`r`n") } else { '' })
        if ($why.Count -gt 0 -and ([string]$r['Aktivan']).Trim() -eq 'DA') {
            if (Show-Confirm $kWin 'Korisnik se ne može obrisati' ($body + "`r`n`r`nDeaktivirati ga umjesto brisanja?") 'Deaktiviraj...' $false) { Invoke-KUsrActive @($r) }
        } else { [void](Show-Confirm $kWin 'Korisnik se ne može obrisati' $body 'U redu' $false) }
        return
    }
    $notes = New-Object System.Collections.ArrayList
    [void]$notes.Add("Kontakt osoba $($info['KontaktNo']) subjekta $([string]$info['Subjekat'])$(if ([int]$info['Adresa'] -gt 0) { " i njene adrese / telefoni ($($info['Adresa']))" }) se brišu iz Pantheona.")
    [void]$notes.Add('Brišu se i prava i lična podešavanja tog korisnika (da ih novi korisnik sa istim Id-em ne naslijedi).')
    if ([bool]$info['KorisnikBazePostoji']) { [void]$notes.Add("Korisnik baze $([string]$info['Baza']): $(if (-not [bool]$info['PravoKorisnik']) { 'ostaje (nemaš pravo ALTER ANY USER)' } elseif ([int]$info['Seme'] -gt 0) { 'ostaje (vlasnik je šeme)' } else { 'briše se' }).") }
    $loginNote = ''
    if ([bool]$info['LoginPostoji']) {
        $loginNote = $(if ([bool]$info['Sysadmin']) { 'administrator servera - ostaje' } elseif ([string]$info['DrugeBaze']) { "koristi se i u bazi $([string]$info['DrugeBaze']) - ostaje" } elseif (-not [bool]$info['PravoLogin']) { 'nemaš pravo ALTER ANY LOGIN - ostaje' } else { '' })
    }
    $body = "Obrisati korisnika $label $(Get-OWhere $sec.Conn)?`r`n`r`nKorisnik nema istoriju (dokumenti, narudžbenice, kupci, veze), pa se može obrisati. Brisanje se ne može poništiti.`r`n`r`n" + ($notes -join "`r`n")
    $canDrop = ([bool]$info['LoginPostoji'] -and -not $loginNote)
    $chkText = $(if (-not [bool]$info['LoginPostoji']) { 'Obriši i SQL login (ne postoji)' } elseif ($loginNote) { "Obriši i SQL login ($loginNote)" } else { "Obriši i SQL login '$login' sa servera" })
    $c = Show-ConfirmCheck $kWin 'Korisnici - obriši' $body 'Obriši korisnika' $true $chkText $canDrop
    if (-not $c.Ok) { return }
    Set-Busy $kWin $true
    try {
        try { Invoke-OSql $sec.Conn $sqlKorDel (& $prm $false ($c.Checked -and $canDrop)) 'table' 300 }
        catch {
            Write-AuditLog "KORISNIK [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje $label NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; return
        }
    } finally { Set-Busy $kWin $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $steps = Format-KUsrSteps $state.ORes.Tables[2]
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("KORISNIK [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje $label (SQL login: $(if ($c.Checked -and $canDrop) { 'da' } else { 'ne' })): " + $(if ($ok) { 'OK' } else { 'NEUSPJELO' }) + ' | ' + ($steps -replace "`r`n", ' | '))
    if ($ok) { Update-KData }
    Set-Msg $kStatus ("$(if ($ok) { "Korisnik $label je obrisan." } else { "Korisnik $label NIJE obrisan." })  " + ($steps -replace "`r`n", '  ·  ')) $(if ($ok -and $steps -notmatch 'GRESKA') { 'ok' } else { 'err' })
}

$kWin.FindName('BtnUsrNewK').Add_Click({ Show-KUsrNew })
$kWin.FindName('BtnUsrEditK').Add_Click({ Edit-KUsr })
$kWin.FindName('BtnUsrActK').Add_Click({ Invoke-KUsrActive })
$kWin.FindName('BtnUsrDelK').Add_Click({ Remove-KUsr })

# ======================================================================================================================
#  3.47.0: Kontakt osobe (tHE_SetSubjContact) - nova kontakt osoba; uredjivanje = prozor stavke (KRec Kontakti)
# ======================================================================================================================
$sqlKontaktNovi = Get-CerText 'sql\KontaktNovi.sql'
$kontaktNoviXaml = Get-CerText 'xaml\kontaktNovi.xaml'

function Show-KCntNew([string]$preSubj = '') {
    $sec = Get-KSec
    $conn = $(if ($null -ne $sec.Conn) { $sec.Conn } else { Get-KConn })
    if ($null -eq $conn) { return }
    $w = New-WpfWindow $kontaktNoviXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $kWin)
    $d = @{ Win = $w; Conn = $conn; NewId = 0; SubjSeen = $null; NazivAuto = $true; Loading = $false }
    foreach ($n in @('KcSub', 'KcSubj', 'KcSubjPick', 'KcSubjNew', 'KcSubjHint', 'KcNo', 'KcNoHint', 'KcIme', 'KcPrezime', 'KcFunkcija', 'KcDept', 'KcDeptPick',
                     'KcNaziv', 'KcNazivBox', 'KcActive', 'KcInfo', 'KcMsg', 'KcSave', 'KcCancel')) { $d[$n] = $w.FindName($n) }
    $state.KCntDlg = $d
    $d.KcSub.Text = "Baza $($conn.Database) na serveru $($conn.Server). Kontakt osoba subjekta (tHE_SetSubjContact)."
    $d.KcInfo.Text = 'Korisnik Pantheona je kontakt osoba 1 svog subjekta: dodaj je ovdje, pa joj prijavu daje Korisnici - Novi korisnik (ili desni klik na nju - Napravi korisnika). Telefoni i e-mail se unose u Pantheonu.'
    try {                                                                       # 3.48.1: Naziv (acTitle) izracunat u bazi -> bez polja
        Invoke-OSql $conn "SELECT CAST(ISNULL(COLUMNPROPERTY(OBJECT_ID('dbo.tHE_SetSubjContact'), 'acTitle', 'IsComputed'), 0) AS int);" @{} 'scalar' 30
        if ([int]$state.ORes -eq 1) { Show-Visible $d.KcNazivBox $false }
    } catch { }
    foreach ($tb in @($d.KcSubj, $d.KcNo, $d.KcIme, $d.KcPrezime, $d.KcFunkcija, $d.KcDept, $d.KcNaziv)) { Add-OClearButton $tb $w }
    if ($preSubj) { $d.KcSubj.Text = $preSubj }
    $d.KcNaziv.Add_TextChanged({ $x = $state.KCntDlg; if (-not $x.Loading) { $x.NazivAuto = (-not $x.KcNaziv.Text.Trim()) } })
    $d.KcSubj.Add_LostFocus({ Update-KCntSubj })
    $d.KcSubj.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Update-KCntSubj; $e.Handled = $true } })
    $d.KcSubjPick.Add_Click({
        $x = $state.KCntDlg
        $r = Show-OPicker $x.Conn 'Izbor subjekta' 'Subjekat kontakt osobe. Pretraga po šifri, nazivu, PIB-u. Enter = traži, dvoklik = izaberi.' $sqlPickSubj $PickSubjCols $x.Win
        if ($r) { $x.KcSubj.Text = $r.Sifra; Update-KCntSubj }
    })
    $d.KcSubjNew.Add_Click({                                                   # 3.48.0: novi subjekat odavde
        $x = $state.KCntDlg
        $nm = (@($x.KcIme.Text.Trim(), $x.KcPrezime.Text.Trim()) | Where-Object { $_ }) -join ' '
        $code = Show-KSubjNew $x.Win $x.Conn $nm
        if ($code) { $x.KcSubj.Text = $code; $x.SubjSeen = $null; Update-KCntSubj }
    })
    $d.KcDeptPick.Add_Click({
        $x = $state.KCntDlg
        $r = Show-OPicker $x.Conn 'Izbor odjeljenja' 'Odjeljenja (subjekti sa oznakom odjeljenje). Enter = traži, dvoklik = izaberi.' $sqlKorPickDept $PickDeptCols $x.Win
        if ($r) { $x.KcDept.Text = $r.Sifra }
    })
    $d.KcSave.Add_Click({ Save-KCntNew })
    $d.KcCancel.Add_Click({ $state.KCntDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Save-KCntNew; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ $x = $state.KCntDlg; if ($x.KcSubj.Text.Trim()) { [void]$x.KcIme.Focus() } else { [void]$x.KcSubj.Focus() } })
    Update-KCntSubj
    try { [void]$w.ShowDialog() } finally { $state.KCntDlg = $null }
    if ($d.NewId -gt 0) {
        $s2 = Get-KSec
        Update-KData
        $v = $s2.Grid.ItemsSource
        if ($v -is [System.Data.DataView]) { foreach ($drv in $v) { if ([int]$drv['Id'] -eq $d.NewId) { $s2.Grid.SelectedItem = $drv; $s2.Grid.ScrollIntoView($drv); break } } }
    }
}
# subjekat: naziv i postojece kontakt osobe (sljedeci redni broj; kontakt osoba 1 = korisnik)
function Update-KCntSubj {
    $d = $state.KCntDlg
    if ($null -eq $d) { return }
    $subj = $d.KcSubj.Text.Trim()
    if ($null -ne $d.SubjSeen -and $subj -ceq $d.SubjSeen) { return }
    $d.SubjSeen = $subj
    $d.Loading = $true
    try {
        if (-not $subj) {
            $d.KcSubjHint.Text = 'Šifra subjekta - Izaberi... za pretragu.'; $d.KcNoHint.Text = 'Prazno = sljedeći slobodan (1 ako subjekat nema kontakt osoba).'
            $d.KcSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush'); return
        }
        try {
            Invoke-OSql $d.Conn "SET NOCOUNT ON; SELECT TOP 1 ISNULL(acName2, '') AS Naziv FROM dbo.tHE_SetSubj WHERE acSubject = @s; SELECT anNo AS Rb, LTRIM(RTRIM(ISNULL(acName, N'') + N' ' + ISNULL(acSurname, N''))) AS Ime, ISNULL(acUserId, N'') AS Prijava FROM dbo.tHE_SetSubjContact WHERE acSubject = @s ORDER BY anNo;" @{ '@s' = (New-OVarchar $subj 30) } 'table' 30
            $ds = $state.ORes
        } catch { $d.KcSubjHint.Text = 'Provjera subjekta nije uspjela: ' + $_.Exception.Message; $d.SubjSeen = $null; return }
        if ($ds.Tables[0].Rows.Count -eq 0) {
            $d.KcSubjHint.Text = "Subjekat '$subj' ne postoji - izaberi ga (Izaberi...)."
            $d.KcSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush'); $d.KcNoHint.Text = ''; return
        }
        $nm = ([string]$ds.Tables[0].Rows[0]['Naziv']).Trim()
        $rows = @($ds.Tables[1].Rows)
        $d.KcSubjHint.Text = $(if ($nm) { $nm } else { $subj }) + "  ·  kontakt osoba: $($rows.Count)"
        $d.KcSubjHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $nx = 1; foreach ($r in $rows) { if ([int]$r['Rb'] -ge $nx) { $nx = [int]$r['Rb'] + 1 } }
        $list = @($rows | Select-Object -First 4 | ForEach-Object { "$($_['Rb']) - $(([string]$_['Ime']).Trim())$(if (([string]$_['Prijava']).Trim()) { ' (korisnik ' + ([string]$_['Prijava']).Trim() + ')' })" })
        $d.KcNoHint.Text = "Prazno = sljedeći: $nx." + $(if ($nx -eq 1) { ' Kontakt osoba 1 može postati korisnik Pantheona.' } else { '' }) + $(if ($list.Count) { '  Postojeće: ' + ($list -join '; ') + $(if ($rows.Count -gt 4) { '...' } else { '' }) } else { '' })
        if ($d.NazivAuto) { $d.KcNaziv.Text = $subj }
    } finally { $d.Loading = $false }
}
function Get-KCntParams($d, [bool]$dry, $no) {
    $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = [string]$v } }
    return @{
        '@subj' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $d.KcSubj.Text.Trim() }
        '@no' = @{ Type = [System.Data.SqlDbType]::Int; Value = $no }
        '@ime' = (& $nv $d.KcIme.Text.Trim() 256); '@prezime' = (& $nv $d.KcPrezime.Text.Trim() 256); '@title' = (& $nv $d.KcNaziv.Text.Trim() 555)
        '@dept' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $d.KcDept.Text.Trim() }
        '@funkcija' = (& $nv $d.KcFunkcija.Text.Trim() 256)
        '@active' = @{ Type = [System.Data.SqlDbType]::Bit; Value = ($d.KcActive.IsChecked -eq $true) }
        '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry }
    }
}
function Save-KCntNew {
    $d = $state.KCntDlg
    if ($null -eq $d) { return }
    if (-not $d.KcSubj.Text.Trim()) { Set-Msg $d.KcMsg 'Izaberi subjekat (Izaberi...).' 'err' -NoToast; [void]$d.KcSubj.Focus(); return }
    if (-not $d.KcIme.Text.Trim() -or -not $d.KcPrezime.Text.Trim()) { Set-Msg $d.KcMsg 'Upiši ime i prezime.' 'err' -NoToast; return }
    $no = $null
    $t = $d.KcNo.Text.Trim()
    if ($t) {
        $n = 0
        if (-not [int]::TryParse($t, [ref]$n) -or $n -lt 1) { Set-Msg $d.KcMsg 'Redni broj: cijeli broj 1 ili veći (prazno = sljedeći slobodan).' 'err' -NoToast; [void]$d.KcNo.Focus(); return }
        $no = $n
    }
    Update-KCntSubj
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKontaktNovi (Get-KCntParams $d $true $no) 'table' 60 }
        catch { Set-Msg $d.KcMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -ne 'OK') { Set-Msg $d.KcMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $name = "$($d.KcIme.Text.Trim()) $($d.KcPrezime.Text.Trim())"
    $lines = @("Subjekat: $($d.KcSubj.Text.Trim())$(if ([string]$chk['SubjekatNaziv']) { ' - ' + ([string]$chk['SubjekatNaziv']).Trim() })",
               "Redni broj: $($chk['Rb'])$(if ([int]$chk['Rb'] -eq 1) { '  (može postati korisnik Pantheona)' })",
               "Id: $($chk['Id'])",
               "Funkcija: $(if ($d.KcFunkcija.Text.Trim()) { $d.KcFunkcija.Text.Trim() } else { '(nema)' })   ·   Odjeljenje: $(if ($d.KcDept.Text.Trim()) { $d.KcDept.Text.Trim() } else { '(nema)' })",
               "Aktivna: $(if ($d.KcActive.IsChecked -eq $true) { 'DA' } else { 'NE' })")
    if (-not (Show-Confirm $d.Win 'Nova kontakt osoba' ("Dodati kontakt osobu '$name' u bazu '$($chk['Baza'])'?`r`n`r`n" + ($lines -join "`r`n")) 'Dodaj' $false)) { return }
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKontaktNovi (Get-KCntParams $d $false ([int]$chk['Rb'])) 'table' 60 }
        catch {
            Write-AuditLog "KONTAKT  [$($d.Conn.Server) / $($d.Conn.Database)]  nova '$name' ($($d.KcSubj.Text.Trim())): NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $d.KcMsg ('Greška: ' + $_.Exception.Message) 'err' -NoToast; return
        }
    } finally { Set-Busy $d.Win $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("KONTAKT  [$($d.Conn.Server) / $($d.Conn.Database)]  nova '$name' (subjekat $($d.KcSubj.Text.Trim()), redni broj $($res['Rb']), Id $($res['Id'])): " + $(if ($ok) { 'OK' } else { 'NEUSPJELO: ' + [string]$res['Poruka'] }))
    if (-not $ok) { Set-Msg $d.KcMsg ([string]$res['Poruka']) 'err' -NoToast; return }
    $d.NewId = [int]$res['Id']
    Set-Msg $kStatus "Kontakt osoba '$name' je dodata (subjekat $($d.KcSubj.Text.Trim()), redni broj $($res['Rb']), Id $($res['Id']))." 'ok'
    $d.Win.Close()
}
# desni klik / dugme: korisnik Pantheona od kontakt osobe 1 (Novi korisnik sa subjektom, imenom i prezimenom)
function New-KUsrFromContact($r) {
    if ($null -eq $r) { return }
    if (([string]$r['Prijava']).Trim()) { Set-Msg $kStatus "Kontakt osoba je već korisnik Pantheona (prijava $(([string]$r['Prijava']).Trim()))." 'err'; return }
    if ([int]$r['Rb'] -ne 1) { Set-Msg $kStatus "Korisnik Pantheona je uvijek kontakt osoba 1 svog subjekta - ova osoba je $($r['Rb']). Za korisnika dodaj subjekat sa kontakt osobom 1." 'err'; return }
    Show-KUsrNew ([string]$r['Subjekat']).Trim() ([string]$r['Ime']).Trim() ([string]$r['Prezime']).Trim()
}

# ======================================================================================================================
#  3.47.0: SQL prijave - tabela (KSqlLogins.sql) i forma: nova / izmjena (KSqlLoginSet.sql: provjera, potvrda, upis)
# ======================================================================================================================
$sqlKSqlLoginSet = Get-CerText 'sql\KSqlLoginSet.sql'
$sqlKSqlLoginPodaci = Get-CerText 'sql\KSqlLoginPodaci.sql'
$sqlKSqlLoginRename = Get-CerText 'sql\KSqlLoginRename.sql'      # 3.56.0: promjena naziva prijave (3.57.0: i korisnika Pantheona)
# 3.57.0: korisnicko ime korisnika Pantheona - samo ASCII (dio kolona Pantheona je varchar); provjera i u KSqlLoginRename.sql
$KUsrPantLoginRx = '^[A-Za-z0-9_.@-]{1,30}$'
$sqlPrijavaXaml = Get-CerText 'xaml\sqlPrijava.xaml'

# 3.57.0: preimenovana je prijava sa kojom radi Cer IT (SQL prijava) - nove konekcije odmah novim nazivom (Get-CerAuth),
# config.ini [Prijava] SqlNalog, polje na prijavi i tekstovi naloga. Prvo IniSaved, pa polje: promjena polja ne brise lozinku.
# Vraca $true ako je config.ini upisan.
function Update-CerOwnSqlLogin([string]$old, [string]$new) {
    if ($state.AuthMode -ne 'SQL' -or [string]$state.SqlUser -ne $old) { return $true }
    $state.SqlUser = $new
    $ok = [bool](Update-IniFile $IniFile ([ordered]@{ 'Prijava/SqlNalog' = $new }))
    $state.IniSaved['Prijava/SqlNalog'] = $new
    try { if ($null -ne $mSqlUser) { $mSqlUser.Text = $new } } catch { }
    try { Set-CerLoginIdentity } catch { }
    Write-AuditLog "SQLPRIJ  svoja prijava '$old' -> '$new': Cer IT nastavlja novim nazivom; config.ini $(if ($ok) { 'upisan' } else { 'NIJE upisan' })"
    return $ok
}
function Show-KSqlLogin([string]$login = '', [switch]$OrNew, [switch]$Rename, $Owner = $null) {
    $state.KSqlLast = $null                                                  # 3.57.0: rezultat za pozivaoca (Korisnici - promjena imena)
    $sec = Get-KSec
    $conn = $(if ($null -ne $sec.Conn) { $sec.Conn } else { Get-KConn })
    if ($null -eq $conn) { return }
    $isNew = (-not $login)
    $preLogin = ''
    # postojeca prijava: red iz tabele SQL prijava (ako nije ucitana - iz baze)
    $row = $null
    if (-not $isNew) {
        try {
            Invoke-OSql $conn $sqlKSqlLogins @{ '@key' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $login } } 'table' 60
            if ($state.ORes.Tables[0].Rows.Count) { $row = $state.ORes.Tables[0].Rows[0] }
        } catch { Set-Msg $kStatus ('SQL prijava se ne može učitati: ' + $_.Exception.Message) 'err'; return }
        if ($null -eq $row) {
            if (-not $OrNew) {
                $t = $(if ($Rename) { "Korisnik '$login' nema SQL prijavu na serveru - bez prijave se ne prijavljuje u Pantheon, a ime se mijenja zajedno sa prijavom." } else { "Prijava '$login' više ne postoji na serveru." })
                Set-Msg $kStatus $t 'err'; if ($null -ne $Owner) { Show-CerInfo $Owner 'Korisničko ime' $t $true }; return
            }
            $isNew = $true; $preLogin = $login; $login = ''                   # korisnik Pantheona bez SQL prijave -> nova
        }
    }
    $w = New-WpfWindow $sqlPrijavaXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $(if ($null -ne $Owner) { $Owner } else { $kWin }))
    $d = @{ Win = $w; Conn = $conn; New = $isNew; Login = $login; Row = $row; Saved = $false; Tip = $(if ($row) { [string]$row['Tip'] } else { 'SQL' })
            OrigLogin = $login; Renamed = $false }
    # 3.48.2: korisnik Pantheona (iz Korisnici, ili postojeca prijava sa korisnikom) - lozinku mu postavlja samo Pantheon
    $d.Pant = [bool]$preLogin -or ($null -ne $row -and $row['PantheonId'] -isnot [DBNull])
    foreach ($n in @('SqTitle', 'SqSub', 'SqLogin', 'SqLoginHint', 'SqDb', 'SqSetPwd', 'SqPwd', 'SqPwd2', 'SqPwdHint', 'SqPolicy', 'SqExpir', 'SqEnabled',
                     'SqMkUser', 'SqUserHint', 'SqDbRoles', 'SqSrvRoles', 'SqRoleHint', 'SqState', 'SqInfo', 'SqMsg', 'SqSave', 'SqCancel',
                     'SqPant', 'SqPantPick', 'SqPantClear', 'SqPantHint', 'SqRenUsers')) { $d[$n] = $w.FindName($n) }
    $d.CanRename = $false; $d.RenWhy = ''; $d.FocusLogin = [bool]$Rename                # 3.56.0: promjena naziva postojece prijave
    $d.VezaTab = $false; $d.PantOrig = 0; $d.PantNew = 0; $d.PantText = ''; $d.SamId = $null; $d.Me = ''   # 3.49.0: veza sa korisnikom Pantheona
    $state.KSqlDlg = $d
    $me = ''; $canLogin = $true; $meAdmin = $false
    # 3.48.0: sve uloge u bazi i na serveru sa kvacicama - oznacene = trenutno clan (nova prijava: PAUserRole)
    $d.DbRoles = New-Object System.Collections.ArrayList; $d.SrvRoles = New-Object System.Collections.ArrayList
    try {
        Invoke-OSql $conn $sqlKSqlLoginPodaci @{ '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $(if ($isNew) { '' } else { $login }) } } 'table' 30
        $ds = $state.ORes
        foreach ($r in $ds.Tables[0].Rows) { [void]$d.SqDb.Items.Add([string]$r['Baza']) }
        foreach ($r in $ds.Tables[1].Rows) { [void]$d.DbRoles.Add((New-KSqlRoleBox $d.SqDbRoles ([string]$r['Uloga']) ([bool]$r['Clan']) $false)) }
        foreach ($r in $ds.Tables[2].Rows) { [void]$d.SrvRoles.Add((New-KSqlRoleBox $d.SqSrvRoles ([string]$r['Uloga']) ([bool]$r['Clan']) $true)) }
        $me = [string]$ds.Tables[3].Rows[0]['Ja']; $canLogin = [bool]$ds.Tables[3].Rows[0]['PravoLogin']; $meAdmin = [bool]$ds.Tables[3].Rows[0]['JaSysadmin']
        $t3 = $ds.Tables[3].Rows[0]; $d.Me = $me
        if ($t3.Table.Columns.Contains('VezaTabela')) {
            $d.VezaTab = [bool]$t3['VezaTabela']
            if ($t3['VezaId'] -isnot [DBNull]) { $d.PantOrig = [int]$t3['VezaId']; $d.PantNew = $d.PantOrig; $d.PantText = ([string]$t3['VezaKorisnik']).Trim() }
            if ($t3['SamId'] -isnot [DBNull]) { $d.SamId = [int]$t3['SamId'] }
        }
    } catch { Set-Msg $d.SqMsg ('Podaci se ne mogu učitati: ' + $_.Exception.Message) 'err' -NoToast }
    if (-not $meAdmin) { foreach ($cb in $d.SrvRoles) { $cb.IsEnabled = $false; $cb.ToolTip = 'Serverske uloge mijenja samo administrator servera (sysadmin).' } }
    if ($isNew) { foreach ($cb in $d.DbRoles) { if ([string]$cb.Tag.Name -eq 'PAUserRole') { $cb.IsChecked = $true } } }
    if (-not $isNew -and $login -eq $me) {
        foreach ($cb in @($d.DbRoles) + @($d.SrvRoles)) { if (@('sysadmin', 'db_owner') -contains [string]$cb.Tag.Name -and $cb.IsChecked -eq $true) { $cb.IsEnabled = $false; $cb.ToolTip = 'Tvoj nalog se ne može ukloniti iz ove uloge iz Cer IT-a.' } }
    }
    $d.SqSub.Text = "Server $($conn.Server)  ·  korisnik u bazi $($conn.Database). Isto kao ALTER LOGIN / CREATE USER / ALTER ROLE na serveru (master), bez SSMS-a."
    $d.SqInfo.Text = 'Prije upisa se sve provjeri i prikaže potvrda; bez transakcija. Za rad u Pantheonu treba i korisnik u Šifarnici - Korisnici (isto korisničko ime).' +
                     $(if (-not $canLogin) { "`r`nPAŽNJA: tvoj nalog ($me) nema pravo ALTER ANY LOGIN - prijave može da mijenja samo administrator SQL Servera." } else { '' })
    $d.SqMkUser.Content = "Korisnik u bazi $($conn.Database) (napravi ga ako ne postoji)"
    if ($isNew) {
        $d.SqTitle.Text = 'Nova SQL prijava'
        $d.SqSetPwd.IsChecked = $true; $d.SqSetPwd.IsEnabled = $false
        $d.SqDb.SelectedItem = $conn.Database; if ($d.SqDb.SelectedIndex -lt 0 -and $d.SqDb.Items.Count) { $d.SqDb.SelectedIndex = 0 }
        $d.SqState.Text = 'Nova prijava na SQL Server (SQL autentifikacija). Podrazumijevano: bez pravila i isteka lozinke, uključena, korisnik u ovoj bazi sa ulogom PAUserRole.'
        $d.SqSave.Content = 'Napravi prijavu'
        if ($preLogin) { $d.SqLogin.Text = $preLogin }
    } else {
        $d.SqTitle.Text = "SQL prijava: $login"
        $d.SqLogin.Text = $login
        # 3.56.0: naziv se moze promijeniti SQL prijavi koja nije sa (konacna provjera: KSqlLoginRename.sql)
        # 3.57.0: i korisniku Pantheona (mijenja se i korisnicko ime u Pantheonu) i svojoj prijavi (Cer IT nastavlja novim nazivom);
        # lozinka se ne dira
        $d.Self = ($login -eq $me)
        $d.RenWhy = $(if ($d.Tip -ne 'SQL') { 'Windows prijava: naziv je naziv Windows naloga i ne mijenja se.' }
                      elseif ($login -eq 'sa') { 'Prijava sa se ne preimenuje.' } else { '' })
        $d.CanRename = (-not $d.RenWhy)
        if (-not $d.CanRename) { $d.SqLogin.IsReadOnly = $true; $d.SqLogin.Focusable = $false; $d.SqLogin.ToolTip = $d.RenWhy }
        elseif ($d.Pant) {
            $d.SqLogin.ToolTip = 'Korisničko ime korisnika Pantheona - mijenja se i prijava na SQL Serveru i korisnik u Pantheonu (podešavanja, prava). Lozinka, uloge i prava ostaju.'
            if ($null -ne $d.SqRenUsers) { $d.SqRenUsers.IsChecked = $true; $d.SqRenUsers.IsEnabled = $false; $d.SqRenUsers.ToolTip = 'Korisniku Pantheona se korisnik u bazama uvijek preimenuje zajedno sa prijavom.' }
        }
        else { $d.SqLogin.ToolTip = 'Naziv SQL prijave - izmjena = nova prijava pod drugim nazivom (lozinka, uloge i prava ostaju).' }
        $d.SqSetPwd.IsChecked = $false
        $sqlType = ($d.Tip -eq 'SQL')
        if (-not $sqlType) { $d.SqSetPwd.IsEnabled = $false; $d.SqPolicy.IsEnabled = $false; $d.SqExpir.IsEnabled = $false; $d.SqSetPwd.Content = 'Postavi lozinku (Windows prijava nema lozinku)' }
        elseif ($d.Pant) { $d.SqSetPwd.IsEnabled = $false; $d.SqSetPwd.Content = 'Postavi lozinku (korisnik Pantheona - lozinka se mijenja u Pantheonu)' }
        $db = ([string]$row['PodrazumijevanaBaza']).Trim()
        if ($db -and -not $d.SqDb.Items.Contains($db)) { [void]$d.SqDb.Items.Add($db) }
        $d.SqDb.SelectedItem = $(if ($db) { $db } else { $conn.Database })
        $d.SqPolicy.IsChecked = ([string]$row['PravilaLozinke'] -eq 'DA'); $d.SqExpir.IsChecked = ([string]$row['IstekLozinke'] -eq 'DA')
        $d.SqEnabled.IsChecked = ([string]$row['Aktivan'] -eq 'DA')
        $d.SqMkUser.IsChecked = $true
        $st = @("Tip: $($d.Tip)", "uključena: $([string]$row['Aktivan'])")
        if ($sqlType) { $st += "bez lozinke: $([string]$row['BezLozinke'])"; $st += "zaključana: $([string]$row['Zakljucan'])" }
        $st += "admin servera: $([string]$row['Sysadmin'])"
        $st2 = @("Korisnik u bazi: $(if (([string]$row['KorisnikBaze']).Trim()) { ([string]$row['KorisnikBaze']).Trim() } else { 'nema' })",
                 "uloge: $(if (([string]$row['Uloge']).Trim()) { ([string]$row['Uloge']).Trim() } else { 'nema' })")
        $pk = ([string]$row['PantheonKorisnik']).Trim()
        $d.SqState.Text = ($st -join '   ·   ') + "`r`n" + ($st2 -join '   ·   ') + "`r`nKorisnik Pantheona: " + $(if ($pk -or $row['PantheonId'] -isnot [DBNull]) { "$pk (Id $($row['PantheonId']), aktivan: $([string]$row['PantheonAktivan']))" } else { 'nema - dodaj ga u Korisnici (Novi korisnik)' })
        if ($login -eq $me) { $d.SqEnabled.IsEnabled = $false; $d.SqEnabled.ToolTip = 'Tvoj nalog se ne može isključiti iz Cer IT-a.' }
    }
    Update-KSqlPwdUi
    Update-KSqlRoleHint
    Update-KSqlPantUi
    $d.SqPantPick.Add_Click({                                                  # 3.49.0: korisnik Pantheona za evidenciju izmjena
        $x = $state.KSqlDlg
        $r = Show-OPicker $x.Conn 'Korisnik Pantheona' 'Na ovog korisnika se upisuju izmjene iz Cer IT-a sa ovom prijavom (anUserChg). Enter = traži, dvoklik = izaberi.' $sqlPickPantUser $PickPantCols $x.Win
        if ($r) { $x.PantNew = [int]$r.Id; $x.PantText = "$($r.Korisnik) - $($r.ImePrezime) (Id $($r.Id))"; Update-KSqlPantUi }
    })
    $d.SqPantClear.Add_Click({ $x = $state.KSqlDlg; $x.PantNew = 0; Update-KSqlPantUi })
    $d.SqSetPwd.Add_Click({ Update-KSqlPwdUi })
    $d.SqPolicy.Add_Click({ $x = $state.KSqlDlg; if ($x.SqPolicy.IsChecked -ne $true) { $x.SqExpir.IsChecked = $false } })
    $d.SqExpir.Add_Click({ $x = $state.KSqlDlg; if ($x.SqExpir.IsChecked -eq $true) { $x.SqPolicy.IsChecked = $true } })
    $d.SqLogin.Add_TextChanged({ Update-KSqlLoginHint })
    $d.SqSave.Add_Click({ Save-KSqlLogin })
    $d.SqCancel.Add_Click({ $state.KSqlDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Save-KSqlLogin; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ $x = $state.KSqlDlg; if ($x.New -or ($x.FocusLogin -and $x.CanRename)) { [void]$x.SqLogin.Focus(); $x.SqLogin.SelectAll() } else { [void]$x.SqDb.Focus() } })
    Update-KSqlLoginHint
    try { [void]$w.ShowDialog() } finally { $state.KSqlDlg = $null }
    $state.KSqlLast = @{ Saved = $d.Saved; Login = $d.Login; Old = $d.OrigLogin; Renamed = $d.Renamed; Pant = $d.Pant }
    if ($d.Renamed -and $d.Pant) {                                           # 3.57.0: korisnicko ime u Korisnici / Kontakt osobe - ucitaju se ponovo
        foreach ($x in $state.KSec) { if (@('Korisnici', 'Kontakti') -contains $x.Def.Key -and $x.Index -ne $state.KCur) { $x.Loaded = $false } }
    }
    if ($d.Saved -and (Get-KSec).Def.Key -eq 'SqlPrijave') {
        Update-KData
        $v = (Get-KSec).Grid.ItemsSource
        if ($v -is [System.Data.DataView]) { foreach ($drv in $v) { if ([string]$drv['Login'] -eq $d.Login) { (Get-KSec).Grid.SelectedItem = $drv; (Get-KSec).Grid.ScrollIntoView($drv); break } } }
    }
}
function Update-KSqlPwdUi {
    $d = $state.KSqlDlg
    if ($null -eq $d) { return }
    $on = ($d.SqSetPwd.IsChecked -eq $true) -and -not $d.Pant                 # 3.48.2: korisniku Pantheona lozinku postavlja Pantheon
    foreach ($x in @($d.SqPwd, $d.SqPwd2)) { $x.IsEnabled = $on }
    if (-not $on) { $d.SqPwd.Clear(); $d.SqPwd2.Clear() }
    $d.SqPwdHint.Text = $(if ($d.Pant -and $d.New) { 'Korisnik Pantheona: prijava se pravi bez lozinke, a lozinku mu postavljaš u Pantheonu. Pantheon lozinku na SQL Serveru čuva šifrovanu svojim algoritmom, pa lozinka upisana ovdje ne bi radila u Pantheonu.' }
                          elseif ($d.Pant) { 'Korisnik Pantheona: lozinku mijenjaj samo u Pantheonu. Pantheon je na SQL Serveru čuva šifrovanu svojim algoritmom - lozinka postavljena ovdje radi u Cer IT-u i SSMS-u, ali ne u Pantheonu (i obrnuto). Za Cer IT: Windows prijava ili posebna SQL prijava (Nova prijava, npr. ' + $d.Login + '.CERIT).' }
                          elseif ($on) { 'Gornje polje: lozinka, donje: ponovo ista. Prazno = bez lozinke. Lozinka se ne čuva ni ne upisuje u log.' } else { 'Lozinka se ne mijenja.' })
}
# 3.49.0: veza prijave sa korisnikom Pantheona (dbo._CerIT_Prijave) - prikaz i dugmad
$sqlPickPantUser = Get-CerText 'sql\PickPantUser.sql'
$PickPantCols = @(
    @{ Path = 'Korisnik';   Head = 'Korisnik';      W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'ImePrezime'; Head = 'Ime i prezime'; W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Id';         Head = 'Id';            W = 0.5; Cell = 'CellRight';  Hdr = 'HdrRight' },
    @{ Path = 'Subjekat';   Head = 'Subjekat';      W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Odjeljenje'; Head = 'Odjeljenje';    W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Aktivan';    Head = 'Aktivan';       W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
function Update-KSqlPantUi {
    $d = $state.KSqlDlg
    if ($null -eq $d -or $null -eq $d.SqPant) { return }
    $self = ($null -ne $d.SamId) -or $d.Pant                                 # prijava je i sama korisnik Pantheona
    $can = (-not $self) -and $d.VezaTab
    $d.SqPantPick.IsEnabled = $can
    $d.SqPantClear.IsEnabled = ($can -and $d.PantNew -gt 0)
    if ($self) {
        $pk = $(if ($null -ne $d.Row) { ([string]$d.Row['PantheonKorisnik']).Trim() } else { '' })
        $d.SqPant.Text = $(if ($d.New) { $d.SqLogin.Text.Trim() } else { $d.Login }) + $(if ($pk) { " - $pk" } else { '' }) + ' (ova prijava)'
        $d.SqPantHint.Text = 'Prijava je i sama korisnik Pantheona - izmjene iz Cer IT-a se upisuju na nju, veza nije potrebna.'
    } elseif (-not $d.VezaTab) {
        $d.SqPant.Text = ''
        $d.SqPantHint.Text = "Za vezu sa korisnikom Pantheona prvo pokreni SETUP_-_Cer_IT_prijave.sql u bazi $($d.Conn.Database) (jednom), pa ponovo otvori prijavu."
    } else {
        $d.SqPant.Text = $(if ($d.PantNew -gt 0) { $d.PantText } else { '(nije povezana)' })
        $d.SqPantHint.Text = $(if ($d.PantNew -ne $d.PantOrig) { 'Promjena veze se upisuje sa Sačuvaj.' }
                               elseif ($d.PantNew -gt 0) { 'Izmjene iz Cer IT-a sa ovom prijavom (anUserChg / anUserIns) se upisuju na ovog korisnika Pantheona.' }
                               else { 'Nije povezana: izmjene iz Cer IT-a sa ovom prijavom nemaju korisnika Pantheona. Za administratorsku SQL prijavu izaberi svog korisnika (npr. MARKO).' })
    }
}
function Update-KSqlLoginHint {
    $d = $state.KSqlDlg
    if ($null -eq $d) { return }
    if (-not $d.New) {
        # 3.56.0: promjena naziva
        $t = $d.SqLogin.Text.Trim()
        $ren = ($d.CanRename -and $t -cne $d.Login)
        if ($null -ne $d.SqRenUsers) { $d.SqRenUsers.Visibility = $(if ($ren) { 'Visible' } else { 'Collapsed' }) }
        $bad = ($ren -and $(if ($d.Pant) { $t -cnotmatch $KUsrPantLoginRx } else { $t -notmatch $KUsrLoginRx }))
        $d.SqLoginHint.Text = $(if (-not $d.CanRename) { "Tip: $($d.Tip). $($d.RenWhy)" }
                                elseif (-not $t) { 'Upiši naziv prijave.' }
                                elseif ($bad -and $d.Pant) { 'Korisnik Pantheona: slova bez kvačica (A-Z), brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' }
                                elseif ($bad) { 'Dozvoljena su slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' }
                                elseif ($ren -and $d.Pant) { "Novo korisničko ime: $($d.Login) -> $t. Mijenja se i u Pantheonu (korisnik, podešavanja, prava); lozinka, uloge i prava ostaju. Korisnik ne smije biti prijavljen." +
                                                             $(if ($d.Self) { ' To je tvoja prijava - Cer IT nastavlja sa novim nazivom.' } else { '' }) }
                                elseif ($ren -and $d.Self) { "Novi naziv: $($d.Login) -> $t. To je prijava sa kojom radiš: Cer IT nastavlja sa novim nazivom (upisuje ga i u config.ini); lozinka, uloge i prava ostaju. SSMS i ostali programi se prijavljuju novim nazivom." }
                                elseif ($ren) { "Novi naziv: $($d.Login) -> $t. Lozinka, uloge i prava ostaju; sve što se prijavljuje starim nazivom (programi, servisi, SSMS) mora dobiti novi naziv." }
                                elseif ($d.Pant) { "Tip: $($d.Tip), korisnik Pantheona. Korisničko ime se može promijeniti - mijenja se i u Pantheonu, lozinka ostaje ista." }
                                else { "Tip: $($d.Tip). Naziv se može promijeniti (lozinka i uloge ostaju iste)." })
        $d.SqLoginHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($bad -or ($d.CanRename -and -not $t)) { 'ErrBrush' } elseif ($ren) { 'AccentTextBrush' } else { 'MutedBrush' }))
        return
    }
    $t = $d.SqLogin.Text.Trim()
    $d.SqLoginHint.Text = $(if (-not $t) { 'Isto kao korisničko ime u Pantheonu (npr. MARKO).' } elseif ($t -notmatch $KUsrLoginRx) { 'Dozvoljena su slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' } else { 'Da li prijava već postoji, provjerava se pri upisu.' })
    $d.SqLoginHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($t -and $t -notmatch $KUsrLoginRx) { 'ErrBrush' } else { 'MutedBrush' }))
}
# 3.48.0: kvacica za ulogu (oznacena = clan); Tag.Orig = clan prije izmjene
$KSqlRoleTips = @{
    PAUserRole = 'Običan korisnik Pantheona'; PAAdminRole = 'Administrator Pantheona'; db_owner = 'Vlasnik baze - sva prava u bazi'
    db_datareader = 'Čita sve tabele'; db_datawriter = 'Mijenja podatke u svim tabelama'; db_ddladmin = 'Mijenja strukturu baze'
    db_securityadmin = 'Upravlja ulogama i pravima u bazi'; db_accessadmin = 'Dodaje korisnike baze'; db_backupoperator = 'Pravi rezervne kopije baze'
    db_denydatareader = 'ZABRANA čitanja tabela'; db_denydatawriter = 'ZABRANA izmjene podataka'
    sysadmin = 'Administrator SQL Servera - SVA prava na svim bazama'; securityadmin = 'Upravlja prijavama i pravima na serveru'
    serveradmin = 'Podešavanja servera'; setupadmin = 'Povezani serveri'; processadmin = 'Prekida procese (sesije)'; diskadmin = 'Fajlovi na disku'
    dbcreator = 'Pravi i mijenja baze'; bulkadmin = 'BULK INSERT'
}
function New-KSqlRoleBox($host2, [string]$name, [bool]$member, [bool]$srv) {
    $cb = New-Object System.Windows.Controls.CheckBox
    # 3.51.0: tekst kao TextBlock - u obicnom tekstu CheckBox-a "_" je oznaka precice (db_owner se vidio kao dbowner)
    $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $name
    $cb.Content = $tb; $cb.IsChecked = $member
    $cb.Margin = New-Object System.Windows.Thickness(0, 4, 12, 4)
    $cb.Tag = @{ Orig = $member; Srv = $srv; Name = $name }
    if ($KSqlRoleTips.ContainsKey($name)) { $cb.ToolTip = $KSqlRoleTips[$name] }
    $cb.Add_Click({ Update-KSqlRoleHint })
    [void]$host2.Children.Add($cb)
    return $cb
}
# izmjene uloga: @{ DbAdd; DbDrop; SrvAdd; SrvDrop } (nazivi)
function Get-KSqlRoleChanges($d) {
    $o = @{ DbAdd = @(); DbDrop = @(); SrvAdd = @(); SrvDrop = @() }
    foreach ($cb in $d.DbRoles) { $on = ($cb.IsChecked -eq $true); if ($on -and -not $cb.Tag.Orig) { $o.DbAdd += [string]$cb.Tag.Name } elseif (-not $on -and $cb.Tag.Orig) { $o.DbDrop += [string]$cb.Tag.Name } }
    foreach ($cb in $d.SrvRoles) { $on = ($cb.IsChecked -eq $true); if ($on -and -not $cb.Tag.Orig) { $o.SrvAdd += [string]$cb.Tag.Name } elseif (-not $on -and $cb.Tag.Orig) { $o.SrvDrop += [string]$cb.Tag.Name } }
    return $o
}
function Format-KSqlRoleChanges($ch) {
    $p = @()
    if ($ch.DbAdd.Count) { $p += 'u bazi dodaj: ' + ($ch.DbAdd -join ', ') }
    if ($ch.DbDrop.Count) { $p += 'u bazi ukloni: ' + ($ch.DbDrop -join ', ') }
    if ($ch.SrvAdd.Count) { $p += 'na serveru dodaj: ' + ($ch.SrvAdd -join ', ') }
    if ($ch.SrvDrop.Count) { $p += 'na serveru ukloni: ' + ($ch.SrvDrop -join ', ') }
    return ($p -join ';  ')
}
function Update-KSqlRoleHint {
    $d = $state.KSqlDlg
    if ($null -eq $d -or $null -eq $d.SqRoleHint) { return }
    $ch = Get-KSqlRoleChanges $d
    $t = Format-KSqlRoleChanges $ch
    $d.SqRoleHint.Text = $(if ($t) { 'Izmjene uloga: ' + $t } else { 'Označene uloge = trenutno članstvo. Označi / skini kvačicu da dodaš / ukloniš ulogu.' }) +
                         $(if ($ch.SrvAdd -contains 'sysadmin') { '   PAŽNJA: sysadmin = sva prava na SQL Serveru (sve baze, prijave, podešavanja).' } else { '' })
    $d.SqRoleHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ch.SrvAdd -contains 'sysadmin') { 'ErrBrush' } elseif ($t) { 'AccentTextBrush' } else { 'MutedBrush' }))
}
function Get-KSqlParams($d, [bool]$dry) {
    $ch = Get-KSqlRoleChanges $d
    $b = { param($v) @{ Type = [System.Data.SqlDbType]::Bit; Value = [bool]$v } }
    return @{
        '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $(if ($d.New) { $d.SqLogin.Text.Trim() } else { $d.Login }) }
        '@new' = (& $b $d.New); '@setPwd' = (& $b ($d.SqSetPwd.IsChecked -eq $true))
        '@pwd' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $(if ($d.SqSetPwd.IsChecked -eq $true) { $d.SqPwd.Password } else { '' }) }
        '@defdb' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = [string]$d.SqDb.SelectedItem }
        '@policy' = (& $b ($d.SqPolicy.IsChecked -eq $true)); '@expir' = (& $b ($d.SqExpir.IsChecked -eq $true))
        '@mkUser' = (& $b ($d.SqMkUser.IsChecked -eq $true)); '@enabled' = (& $b ($d.SqEnabled.IsChecked -eq $true)); '@dry' = (& $b $dry)
        '@dbAdd' = (New-OXmlParam ([string[]]$ch.DbAdd)); '@dbDrop' = (New-OXmlParam ([string[]]$ch.DbDrop))
        '@srvAdd' = (New-OXmlParam ([string[]]$ch.SrvAdd)); '@srvDrop' = (New-OXmlParam ([string[]]$ch.SrvDrop))
        '@pantSet' = (& $b ($d.PantNew -ne $d.PantOrig)); '@pantId' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$d.PantNew }   # 3.49.0
    }
}
# 3.56.0: parametri za KSqlLoginRename.sql
function Get-KSqlRenParams($d, [string]$newName, [bool]$dry) {
    return @{
        '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = [string]$d.Login }
        '@newName' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $newName }
        '@users' = @{ Type = [System.Data.SqlDbType]::Bit; Value = [bool]($null -eq $d.SqRenUsers -or $d.SqRenUsers.IsChecked -eq $true) }
        '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry }
    }
}
function Save-KSqlLogin {
    $d = $state.KSqlDlg
    if ($null -eq $d) { return }
    $login = $(if ($d.New) { $d.SqLogin.Text.Trim() } else { $d.Login })
    if (-not $login) { Set-Msg $d.SqMsg 'Upiši naziv prijave (login).' 'err' -NoToast; [void]$d.SqLogin.Focus(); return }
    if ($d.New -and $login -notmatch $KUsrLoginRx) { Set-Msg $d.SqMsg 'Naziv prijave: slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' 'err' -NoToast; return }
    # 3.56.0: promjena naziva postojece prijave (prije ostalih izmjena; lozinka se ne dira)
    $newName = $d.SqLogin.Text.Trim()
    $rename = ((-not $d.New) -and [bool]$d.CanRename -and $newName -cne $d.Login)
    if ($rename -and -not $newName) { Set-Msg $d.SqMsg 'Upiši naziv prijave (login).' 'err' -NoToast; [void]$d.SqLogin.Focus(); return }
    if ($rename -and $newName -notmatch $KUsrLoginRx) { Set-Msg $d.SqMsg 'Naziv prijave: slova, brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' 'err' -NoToast; [void]$d.SqLogin.Focus(); return }
    if ($rename -and $d.Pant -and $newName -cnotmatch $KUsrPantLoginRx) { Set-Msg $d.SqMsg 'Korisničko ime korisnika Pantheona: slova bez kvačica (A-Z), brojevi, tačka, crtica, donja crta i @ (bez razmaka), do 30 znakova.' 'err' -NoToast; [void]$d.SqLogin.Focus(); return }
    $renChk = $null
    $setPwd = ($d.SqSetPwd.IsChecked -eq $true)
    if ($setPwd -and $d.SqPwd.Password -cne $d.SqPwd2.Password) { Set-Msg $d.SqMsg 'Lozinke se ne poklapaju (upiši istu lozinku u oba polja).' 'err' -NoToast; [void]$d.SqPwd2.Focus(); return }
    if (-not $d.SqDb.SelectedItem) { Set-Msg $d.SqMsg 'Izaberi podrazumijevanu bazu.' 'err' -NoToast; return }
    Set-Busy $d.Win $true
    try {
        if ($rename) {
            try { Invoke-OSql $d.Conn $sqlKSqlLoginRename (Get-KSqlRenParams $d $newName $true) 'table' 300 }      # 3.57.0: korisnik Pantheona - broji redove u tabelama prava
            catch { Set-Msg $d.SqMsg ('Greška pri provjeri naziva: ' + $_.Exception.Message) 'err' -NoToast; return }
            $renChk = $state.ORes.Tables[0].Rows[0]
            if ([string]$renChk['Status'] -ne 'OK') { Set-Msg $d.SqMsg ([string]$renChk['Poruka']) 'err' -NoToast; [void]$d.SqLogin.Focus(); return }
        }
        try { Invoke-OSql $d.Conn $sqlKSqlLoginSet (Get-KSqlParams $d $true) 'table' 60 }
        catch { Set-Msg $d.SqMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -ne 'OK') { Set-Msg $d.SqMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $ch = Get-KSqlRoleChanges $d
    $roleTxt = Format-KSqlRoleChanges $ch
    $empty = ($setPwd -and -not $d.SqPwd.Password)
    $lines = @(
        "Prijava: $login$(if ($d.New) { ' (nova, SQL autentifikacija)' } else { ' (' + $d.Tip + ')' })",
        "Lozinka: $(if (-not $setPwd) { 'ne mijenja se' } elseif ($empty) { 'BEZ lozinke' } else { 'nova lozinka' })$(if ($setPwd -and [bool]$chk['Zakljucan']) { ' + otključavanje' })",
        "Podrazumijevana baza: $([string]$d.SqDb.SelectedItem)",
        "Pravila lozinke: $(if ($d.SqPolicy.IsChecked -eq $true) { 'DA' } else { 'NE' })   ·   istek lozinke: $(if ($d.SqExpir.IsChecked -eq $true) { 'DA' } else { 'NE' })   ·   uključena: $(if ($d.SqEnabled.IsChecked -eq $true) { 'DA' } else { 'NE' })",
        "Korisnik u bazi $($chk['OvaBaza']): $(if ($d.SqMkUser.IsChecked -ne $true) { 'ne dira se' } elseif (([string]$chk['KorisnikBaze']).Trim()) { 'postoji (' + ([string]$chk['KorisnikBaze']).Trim() + ')' } elseif ([bool]$chk['PovezujeKorisnika']) { 'postojeći korisnik istog imena se povezuje sa prijavom' } else { 'pravi se' })",
        "Uloge: $(if ($roleTxt) { $roleTxt } else { 'bez promjene' })")
    if ($d.PantNew -ne $d.PantOrig) { $lines += "Korisnik Pantheona (izmjene se upisuju kao): $(if ($d.PantNew -gt 0) { $d.PantText } else { 'veza se uklanja' })" }   # 3.49.0
    if ($d.Pant) { $empty = $false; $lines[1] = 'Lozinka: ' + $(if ($d.New) { 'bez lozinke - postavlja je Pantheon' } else { 'ne mijenja se (mijenja se u Pantheonu)' }) }
    $renWarn = ''
    $renPant = $false; $renSelf = $false
    if ($rename) {                                                           # 3.56.0
        $renPant = ($renChk.Table.Columns.Contains('Pantheon') -and [bool]$renChk['Pantheon'])      # 3.57.0: i korisnik Pantheona
        $lines[0] = $(if ($renPant) { "Korisničko ime: $($d.Login) -> $newName (korisnik Pantheona i SQL prijava)" } else { "Prijava: $($d.Login) -> $newName (novi naziv; $($d.Tip))" })
        $bz = ([string]$renChk['Baze']).Trim()
        $lines += "Korisnici u bazama: $(if (-not $bz) { 'nema' } elseif ($renPant -or $d.SqRenUsers.IsChecked -eq $true) { $bz + ' - koji se zovu kao prijava dobijaju novi naziv' } else { $bz + ' - ostaju (izabrano)' })"
        $sm = $(if ($renChk.Table.Columns.Contains('Seme')) { ([string]$renChk['Seme']).Trim() } else { '' })     # 3.57.0
        if ($sm) { $lines += "Šema istog naziva: $sm" }
        if ($renPant) {
            $lines += "Korisnik Pantheona: $(([string]$renChk['PantheonBaze']).Trim())"
            $lines += "Pantheon - novo korisničko ime u ($([int]$renChk['PantheonTabela']) tabela, $('{0:N0}' -f [int]$renChk['PantheonRedova']) redova):"
            foreach ($pl in @(([string]$renChk['PantheonPodaci']) -split "`r?`n" | Where-Object { $_.Trim() })) { $lines += '   ' + $pl.Trim() }
        }
        if (([string]$renChk['Veza']).Trim()) { $lines += "Veza sa korisnikom Pantheona ($(([string]$renChk['Veza']).Trim())) prelazi na novi naziv." }
        $renSelf = ($renChk.Table.Columns.Contains('Svoja') -and [bool]$renChk['Svoja'])                 # 3.57.0: prijava sa kojom radi Cer IT
        $renWarn = $(if ($renSelf) {
                         "`r`n`r`nTo je prijava sa kojom sada radiš u Cer IT-u: Cer IT odmah nastavlja sa novim nazivom '$newName' i upisuje ga u config.ini (SqlNalog); lozinka je ista. " +
                         'SSMS i ostale programe prijavljuj novim nazivom.'
                     } else { '' }) + $(if ($renPant) {
                         "`r`n`r`nLozinka se NE mijenja: korisnik se u Pantheon prijavljuje novim korisničkim imenom '$newName' i istom lozinkom. Uloge i prava ostaju. " +
                         'Istorija izmjena (_Undo) ostaje sa starim imenom. Ako neki korak ne uspije, sve se vraća na staro.'
                     } else {
                         "`r`n`r`nLozinka, uloge i prava ostaju isti. Sve što se prijavljuje starim nazivom (programi, servisi, konekcije u podešavanjima, SSMS) mora dobiti novi naziv '$newName'." +
                         $(if ([int]$renChk['Sesija'] -gt 0) { "`r`nPAŽNJA: prijava je sada prijavljena ($([int]$renChk['Sesija']) sesija$(if ($renSelf) { ' van Cer IT-a na ovom računaru' })) - otvorene sesije rade dalje, a sljedeća prijava starim nazivom neće uspjeti." } else { '' })
                     })
    }
    $warn = $empty -or ($ch.DbAdd -contains 'db_owner') -or ($ch.SrvAdd.Count -gt 0) -or ($d.SqEnabled.IsChecked -ne $true) -or $rename
    $body = "$(if ($d.New) { 'Napraviti SQL prijavu' } else { 'Sačuvati izmjene SQL prijave' }) na serveru '$($d.Conn.Server)'?`r`n`r`n" + ($lines -join "`r`n") +
            $(if ($empty) { "`r`n`r`nPAŽNJA: prijava bez lozinke - svako ko zna naziv može da se spoji na SQL Server sa pravima njenih uloga." } else { '' }) +
            $(if ($ch.SrvAdd -contains 'sysadmin') { "`r`n`r`nPAŽNJA: sysadmin = administrator SQL Servera - sva prava na svim bazama, prijavama i podešavanjima servera." } else { '' }) + $renWarn
    if (-not (Show-Confirm $d.Win $(if ($d.New) { 'Nova SQL prijava' } elseif ($renPant) { 'Korisnik Pantheona - novo korisničko ime' } elseif ($rename) { 'SQL prijava - novi naziv' } else { 'SQL prijava - izmjena' }) $body 'Sačuvaj' $warn)) { return }
    $renSteps = ''; $renSt = ''
    if ($rename) {                                                           # 3.56.0: prvo naziv (ako ne uspije - nista drugo se ne mijenja)
        $old = $d.Login
        Set-Busy $d.Win $true
        try {
            try { Invoke-OSql $d.Conn $sqlKSqlLoginRename (Get-KSqlRenParams $d $newName $false) 'table' 900 }
            catch {
                Write-AuditLog "SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  novi naziv '$old' -> '$newName'$(if ($renPant) { ' (korisnik Pantheona)' }): NEUSPJELO: $($_.Exception.Message)"
                # 3.57.0: veza je pukla usred izvrsavanja - stanje se ne zna, provjera u SQL prijave / Korisnici
                Set-Msg $d.SqMsg ('Greška pri izvršavanju: ' + $_.Exception.Message + $(if ($renPant) { " Provjeri u SQL prijave i Korisnici da li je ime '$old' ili '$newName' (osvježi F5)." } else { '' })) 'err' -NoToast; return
            }
        } finally { Set-Busy $d.Win $false }
        $rr = $state.ORes.Tables[0].Rows[0]
        $renSt = [string]$rr['Status']
        $renSteps = Format-KUsrSteps $state.ORes.Tables[1]
        Write-AuditLog "SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  novi naziv '$old' -> '$newName'$(if ($renPant) { ' (korisnik Pantheona)' }): $renSt$(if ($renSt -eq 'GRESKA') { ' - ' + [string]$rr['Poruka'] }) | $($renSteps -replace "`r`n", ' | ')"
        if ($renSt -eq 'GRESKA') {
            Set-Msg $d.SqMsg ('Naziv nije promijenjen: ' + [string]$rr['Poruka']) 'err' -NoToast
            if ($renSteps) { Show-CerInfo $d.Win 'Novo korisničko ime nije sačuvano' ([string]$rr['Poruka'] + "`r`n`r`n" + $renSteps) $true }   # 3.57.0: koraci i vracanje
            return
        }
        $d.Login = $newName; $login = $newName; $d.Saved = $true; $d.Renamed = $true
        if ([bool]$rr['Svoja'] -or $d.Self) {                                 # 3.57.0: svoja prijava - Cer IT odmah nastavlja novim nazivom
            $iniOk = Update-CerOwnSqlLogin $old $newName
            $d.Me = $newName; $d.Self = $true
            if (-not $iniOk) { $renSteps += "`r`nconfig.ini: GRESKA - novi naziv nije upisan (SqlNalog); pri sljedećoj prijavi upiši '$newName'." }
            else { $renSteps += "`r`nCer IT: nastavlja sa prijavom '$newName' (upisano u config.ini)." }
        }
        $d.SqTitle.Text = "SQL prijava: $newName"
        Update-KSqlLoginHint
    }
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKSqlLoginSet (Get-KSqlParams $d $false) 'table' 120 }
        catch {
            Write-AuditLog "SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  '$login': NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $d.SqMsg ($(if ($rename) { "Naziv je promijenjen u '$newName', ali ostale izmjene nisu upisane: " } else { 'Greška: ' }) + $_.Exception.Message) 'err' -NoToast; return
        }
    } finally { Set-Busy $d.Win $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $steps = Format-KUsrSteps $state.ORes.Tables[1]
    $st = [string]$res['Status']                                             # OK | DJELIMICNO | GRESKA (nova prijava nije napravljena)
    if ($rename) {                                                           # 3.56.0: koraci promjene naziva ispred ostalih
        $other = @($steps -split "`r`n" | Where-Object { $_ -and $_ -notmatch '^Izmjene: Ništa nije promijenjeno' })
        $steps = ((@($renSteps -split "`r`n") + $other) | Where-Object { $_ }) -join "`r`n"
        if ($renSt -ne 'OK' -and $st -eq 'OK') { $st = 'DJELIMICNO' }
    }
    Write-AuditLog ("SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  $(if ($d.New) { 'nova' } else { 'izmjena' }) '$login' (lozinka: $(if (-not $setPwd) { 'bez promjene' } elseif ($empty) { 'prazna' } else { 'nova' }), uloge: $(if ($roleTxt) { $roleTxt } else { 'bez promjene' })$(if ($d.PantNew -ne $d.PantOrig) { ', korisnik Pantheona: ' + $(if ($d.PantNew -gt 0) { $d.PantText } else { 'veza uklonjena' }) })): " +
                    $st + ' | ' + ($steps -replace "`r`n", ' | '))
    $d.SqPwd.Clear(); $d.SqPwd2.Clear()
    if ($st -eq 'GRESKA') { Set-Msg $d.SqMsg ("Nije sačuvano.`r`n" + $steps) 'err' -NoToast; return }
    $d.Saved = $true; $d.Login = $login
    # 3.49.0: veza za prijavu sa kojom se upravo radi vazi odmah (bez ponovne prijave)
    if ($d.PantNew -ne $d.PantOrig -and $login -eq $d.Me -and ($steps -notmatch 'evidencija izmjena\): GRESKA')) {
        if ($d.PantNew -gt 0) { $state.CerUid = [int]$d.PantNew; $state.CerUidSrc = 'veza'; $state.CerUidName = $d.PantText }
        elseif ($state.CerUidSrc -eq 'veza') { $state.CerUid = $null; $state.CerUidSrc = ''; $state.CerUidName = '' }
        Set-CerLoginIdentity
    }
    # 3.48.0: rezultat svakog koraka (uloge se dodaju / uklanjaju pojedinacno)
    Show-CerInfo $d.Win $(if ($st -eq 'OK') { "SQL prijava '$login' je sačuvana" } else { "SQL prijava '$login' - neki koraci nisu uspjeli" }) $steps ($st -ne 'OK')
    Set-Msg $kStatus "SQL prijava '$login': $(if ($st -eq 'OK') { 'sačuvano' } else { 'sačuvano djelimično' }). $($steps -replace "`r`n", '  ·  ')" $(if ($st -eq 'OK') { 'ok' } else { 'err' })
    $d.Win.Close()
}

# ======================================================================================================================
#  3.48.0: Kupci - novi kupac / subjekat (KSubjNovi.sql) i brisanje (KSubjBrisanje.sql); brisanje kontakt osobe
# ======================================================================================================================
$sqlKSubjNovi = Get-CerText 'sql\KSubjNovi.sql'
$sqlKSubjPodaci = Get-CerText 'sql\KSubjPodaci.sql'
$sqlKSubjDel = Get-CerText 'sql\KSubjBrisanje.sql'
$sqlKontaktDel = Get-CerText 'sql\KontaktBrisanje.sql'
$subjNoviXaml = Get-CerText 'xaml\subjNovi.xaml'

# Prozor Novi kupac; vraca sifru novog subjekta ili $null. -Person: subjekat za korisnika (ime i prezime, fizicko lice, nije kupac)
function Show-KSubjNew($owner = $null, $conn = $null, [string]$preName = '', [switch]$Person) {
    if ($null -eq $conn) { $sec = Get-KSec; $conn = $(if ($null -ne $sec.Conn) { $sec.Conn } else { Get-KConn }) }
    if ($null -eq $conn) { return $null }
    if ($null -eq $owner) { $owner = $kWin }
    $w = New-WpfWindow $subjNoviXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $d = @{ Win = $w; Conn = $conn; New = $null; SubjAuto = $true; Loading = $false }
    foreach ($n in @('SnTitle', 'SnSub', 'SnNaziv', 'SnSubj', 'SnSubjHint', 'SnNaziv2', 'SnAdresa', 'SnPost', 'SnPostHint', 'SnCountry', 'SnCountryHint', 'SnPib', 'SnMb',
                     'SnPhone', 'SnBuyer', 'SnSupplier', 'SnNatural', 'SnActive', 'SnTpl', 'SnTplPick', 'SnTplHint', 'SnInfo', 'SnMsg', 'SnSave', 'SnCancel')) { $d[$n] = $w.FindName($n) }
    $prev = $state.KSubjDlg
    $state.KSubjDlg = $d
    $d.SnSub.Text = "Baza $($conn.Database) na serveru $($conn.Server). Subjekat (tHE_SetSubj) - ista tabela kao Kupci, Objekti i subjekti korisnika."
    $d.SnInfo.Text = 'Obavezna polja Pantheona koja nisu u prozoru (valuta, način plaćanja, vrsta subjekta...) se preuzimaju od uzora; ostalo se dopunjava u prozoru kupca (dvoklik) ili u Pantheonu.'
    if ($Person) { $d.SnTitle.Text = 'Novi subjekat (za korisnika)'; $d.SnBuyer.IsChecked = $false; $d.SnNatural.IsChecked = $true; $d.SnSave.Content = 'Dodaj subjekat' }
    try {
        Invoke-OSql $conn $sqlKSubjPodaci @{} 'table' 30
        $ds = $state.ORes
        if ($ds.Tables[0].Rows.Count) { $d.SnTpl.Text = ([string]$ds.Tables[0].Rows[0]['Uzor']).Trim() }
        if ($ds.Tables[1].Rows.Count) { $d.SnCountry.Text = ([string]$ds.Tables[1].Rows[0]['Drzava']).Trim() }
    } catch { Set-Msg $d.SnMsg ('Podaci se ne mogu učitati: ' + $_.Exception.Message) 'err' -NoToast }
    foreach ($tb in @($d.SnNaziv, $d.SnSubj, $d.SnNaziv2, $d.SnAdresa, $d.SnPost, $d.SnCountry, $d.SnPib, $d.SnMb, $d.SnPhone, $d.SnTpl)) { Add-OClearButton $tb $w }
    if ($preName) { $d.SnNaziv.Text = $preName; $d.SnSubj.Text = $(if ($preName.Length -gt 30) { $preName.Substring(0, 30).Trim() } else { $preName }) }
    $d.SnNaziv.Add_TextChanged({
        $x = $state.KSubjDlg
        if ($x.SubjAuto) { $x.Loading = $true; $t = $x.SnNaziv.Text.Trim(); $x.SnSubj.Text = $(if ($t.Length -gt 30) { $t.Substring(0, 30).Trim() } else { $t }); $x.Loading = $false }
    })
    $d.SnSubj.Add_TextChanged({ $x = $state.KSubjDlg; if (-not $x.Loading) { $x.SubjAuto = (-not $x.SnSubj.Text.Trim()) }; Update-KSubjHints 'subj' })
    $d.SnPost.Add_LostFocus({ Update-KSubjHints 'post' })
    $d.SnCountry.Add_LostFocus({ Update-KSubjHints 'country' })
    $d.SnTpl.Add_LostFocus({ Update-KSubjHints 'tpl' })
    $d.SnTplPick.Add_Click({
        $x = $state.KSubjDlg
        $r = Show-OPicker $x.Conn 'Uzor za novog kupca' 'Postojeći subjekat od kog se preuzimaju obavezna polja (valuta, način plaćanja...). Enter = traži, dvoklik = izaberi.' $sqlPickSubj $PickSubjCols $x.Win
        if ($r) { $x.SnTpl.Text = $r.Sifra; Update-KSubjHints 'tpl' }
    })
    $d.SnSave.Add_Click({ Save-KSubjNew })
    $d.SnCancel.Add_Click({ $state.KSubjDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Save-KSubjNew; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ [void]$state.KSubjDlg.SnNaziv.Focus() })
    foreach ($k in @('subj', 'post', 'country', 'tpl')) { Update-KSubjHints $k }
    try { [void]$w.ShowDialog() } finally { $state.KSubjDlg = $prev }
    return $d.New
}
# objasnjenja ispod polja: sifra (postoji?), posta, drzava, uzor
function Update-KSubjHints([string]$what) {
    $d = $state.KSubjDlg
    if ($null -eq $d) { return }
    $set = { param($tb, $text, $err) $tb.Text = $text; $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($err) { 'ErrBrush' } else { 'MutedBrush' })) }
    switch ($what) {
        'subj' { & $set $d.SnSubjHint $(if ($d.SnSubj.Text.Trim()) { 'Jedinstvena šifra; da li već postoji, provjerava se pri upisu.' } else { 'Prazno = naziv (do 30 znakova).' }) $false }
        default {
            $tb = $(if ($what -eq 'post') { $d.SnPost } elseif ($what -eq 'country') { $d.SnCountry } else { $d.SnTpl })
            $hint = $(if ($what -eq 'post') { $d.SnPostHint } elseif ($what -eq 'country') { $d.SnCountryHint } else { $d.SnTplHint })
            $v = $tb.Text.Trim()
            if (-not $v) { & $set $hint $(if ($what -eq 'tpl') { 'Izaberi postojećeg kupca kao uzor.' } else { 'Prazno = kao kod uzora.' }) ($what -eq 'tpl'); return }
            $q = $(if ($what -eq 'post') { "SELECT TOP 1 ISNULL(acName, '') AS N FROM dbo.tHE_SetPostCode WHERE acPost = @v;" }
                   elseif ($what -eq 'country') { "SELECT TOP 1 ISNULL(acISOCode, '') AS N FROM dbo.tHE_SetCountry WHERE acCountry = @v;" }
                   else { "SELECT TOP 1 ISNULL(acName2, '') + CASE WHEN acBuyer = 'T' THEN '' ELSE '  (nije kupac)' END AS N FROM dbo.tHE_SetSubj WHERE acSubject = @v;" })
            try {
                Invoke-OSql $d.Conn ("SET NOCOUNT ON; " + $q) @{ '@v' = (New-OVarchar $v 60) } 'table' 30
                $t = $state.ORes.Tables[0]
                if ($t.Rows.Count -eq 0) { & $set $hint "'$v' ne postoji u $(if ($what -eq 'post') { 'šifarniku pošta' } elseif ($what -eq 'country') { 'šifarniku država' } else { 'subjektima' })." $true }
                else { $n = ([string]$t.Rows[0]['N']).Trim(); & $set $hint $(if ($n) { $n } else { 'postoji' }) $false }
            } catch { & $set $hint ('Provjera nije uspjela: ' + $_.Exception.Message) $true }
        }
    }
}
function Get-KSubjParams($d, [bool]$dry) {
    $v = { param($t, $n) @{ Type = [System.Data.SqlDbType]::VarChar; Size = $n; Value = [string]$t } }
    $b = { param($x) @{ Type = [System.Data.SqlDbType]::Bit; Value = [bool]$x } }
    $code = $d.SnSubj.Text.Trim(); if (-not $code) { $code = $d.SnNaziv.Text.Trim(); if ($code.Length -gt 30) { $code = $code.Substring(0, 30).Trim() } }
    return @{
        '@subj' = (& $v $code 30); '@naziv' = (& $v $d.SnNaziv.Text.Trim() 255); '@naziv2' = (& $v $d.SnNaziv2.Text.Trim() 255)
        '@adresa' = (& $v $d.SnAdresa.Text.Trim() 256); '@post' = (& $v $d.SnPost.Text.Trim() 13); '@country' = (& $v $d.SnCountry.Text.Trim() 60)
        '@pib' = (& $v $d.SnPib.Text.Trim() 20); '@mb' = (& $v $d.SnMb.Text.Trim() 20); '@phone' = (& $v $d.SnPhone.Text.Trim() 20)
        '@buyer' = (& $b ($d.SnBuyer.IsChecked -eq $true)); '@supplier' = (& $b ($d.SnSupplier.IsChecked -eq $true))
        '@natural' = (& $b ($d.SnNatural.IsChecked -eq $true)); '@active' = (& $b ($d.SnActive.IsChecked -eq $true))
        '@tpl' = (& $v $d.SnTpl.Text.Trim() 30); '@dry' = (& $b $dry)
    }
}
function Save-KSubjNew {
    $d = $state.KSubjDlg
    if ($null -eq $d) { return }
    if (-not $d.SnNaziv.Text.Trim()) { Set-Msg $d.SnMsg 'Upiši naziv.' 'err' -NoToast; [void]$d.SnNaziv.Focus(); return }
    if (-not $d.SnTpl.Text.Trim()) { Set-Msg $d.SnMsg 'Izaberi uzor (postojeći kupac) - od njega se preuzimaju obavezna polja.' 'err' -NoToast; return }
    $prm = Get-KSubjParams $d $true
    $code = [string]$prm['@subj'].Value
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKSubjNovi $prm 'table' 60 }
        catch { Set-Msg $d.SnMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -ne 'OK') { Set-Msg $d.SnMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $kinds = @(@(@($d.SnBuyer, 'kupac'), @($d.SnSupplier, 'dobavljač'), @($d.SnNatural, 'fizičko lice')) | Where-Object { $_[0].IsChecked -eq $true } | ForEach-Object { $_[1] })
    $lines = @("Šifra: $code", "Naziv: $($d.SnNaziv.Text.Trim())$(if ($d.SnNaziv2.Text.Trim()) { ' / ' + $d.SnNaziv2.Text.Trim() })",
               "Adresa: $($d.SnAdresa.Text.Trim())  ·  pošta $(if ($d.SnPost.Text.Trim()) { $d.SnPost.Text.Trim() } else { ([string]$chk['UzorPosta']).Trim() + ' (od uzora)' })  ·  država $(if ($d.SnCountry.Text.Trim()) { $d.SnCountry.Text.Trim() } else { ([string]$chk['UzorDrzava']).Trim() + ' (od uzora)' })",
               "PIB: $($d.SnPib.Text.Trim())  ·  matični broj: $($d.SnMb.Text.Trim())  ·  telefon: $($d.SnPhone.Text.Trim())",
               "Vrsta: $(if ($kinds.Count) { $kinds -join ', ' } else { '(nijedna)' })  ·  aktivan: $(if ($d.SnActive.IsChecked -eq $true) { 'DA' } else { 'NE' })",
               "Uzor: $($d.SnTpl.Text.Trim()) - $(([string]$chk['UzorNaziv']).Trim())",
               "Od uzora se preuzimaju: $(if (([string]$chk['OdUzora']).Trim()) { ([string]$chk['OdUzora']).Trim() } else { '(ništa)' })")
    if (-not (Show-Confirm $d.Win 'Novi subjekat' ("Dodati subjekat u bazu '$($chk['Baza'])'?`r`n`r`n" + ($lines -join "`r`n")) 'Dodaj' $false)) { return }
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKSubjNovi (Get-KSubjParams $d $false) 'table' 60 }
        catch {
            Write-AuditLog "SUBJEKAT [$($d.Conn.Server) / $($d.Conn.Database)]  novi '$code': NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $d.SnMsg ('Greška: ' + $_.Exception.Message) 'err' -NoToast; return
        }
    } finally { Set-Busy $d.Win $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("SUBJEKAT [$($d.Conn.Server) / $($d.Conn.Database)]  novi '$code' ($($d.SnNaziv.Text.Trim()); $($kinds -join ', '); uzor $($d.SnTpl.Text.Trim())): " + $(if ($ok) { 'OK' } else { 'NEUSPJELO: ' + [string]$res['Poruka'] }))
    if (-not $ok) { Set-Msg $d.SnMsg ([string]$res['Poruka']) 'err' -NoToast; return }
    $d.New = $code
    Set-Msg $kStatus "Subjekat '$code' ($($d.SnNaziv.Text.Trim())) je dodat." 'ok'
    $d.Win.Close()
}
function Invoke-KBuyNew {
    $code = Show-KSubjNew
    if (-not $code) { return }
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'Kupci') { return }
    Update-KData
    $v = $sec.Grid.ItemsSource
    if ($v -is [System.Data.DataView]) { foreach ($drv in $v) { if (([string]$drv['Sifra']).Trim() -eq $code) { $sec.Grid.SelectedItem = $drv; $sec.Grid.ScrollIntoView($drv); break } } }
}
# ---------- brisanje kupca / subjekta ----------
function Remove-KSubj {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'Kupci') { return }
    if ((Get-OCheckedCount $sec.Grid) -gt 1) { Set-Msg $kStatus 'Za brisanje označi (ili izaberi) samo jednog kupca.' 'err'; return }
    $chkRows = Get-OChecked $sec.Grid
    $r = $(if ($chkRows.Count -eq 1) { $chkRows[0] } elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { $sec.Grid.SelectedItem } else { $null })
    if ($null -eq $r) { Set-Msg $kStatus 'Izaberi kupca u tabeli (klik na red).' 'err'; return }
    $code = ([string]$r['Sifra']).Trim(); $name = ([string]$r['Naziv']).Trim()
    $prm = { param($dry) @{ '@subj' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $code }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    try { Invoke-OSql $sec.Conn $sqlKSubjDel (& $prm $true) 'table' 60 } catch { Set-Msg $kStatus ('Greška pri provjeri: ' + $_.Exception.Message) 'err'; return }
    $info = $state.ORes.Tables[0].Rows[0]
    if ([string]$info['Status'] -ne 'OK') { [void](Show-CerInfo $kWin 'Kupac se ne može obrisati' "$code - $name`r`n`r`n$([string]$info['Poruka'])" $true); return }
    $body = "Obrisati subjekat $code - $name $(Get-OWhere $sec.Conn)?`r`n`r`n" +
            "Prije brisanja se pretražuje cijela baza (dokumenti, stavke, zalihe, cijene, artikli, drugi subjekti...) - to može da potraje i do par minuta. " +
            "Ako bilo šta pokazuje na ovaj subjekat, ništa se ne briše (tada ga deaktiviraj).$(if ([int]$info['KontaktOsoba'] -gt 0) { "`r`n`r`nBrišu se i njegove kontakt osobe ($($info['KontaktOsoba']))$(if ([int]$info['Adresa'] -gt 0) { ' sa adresama / telefonima' })." })`r`n`r`nBrisanje se ne može poništiti."
    if (-not (Show-Confirm $kWin 'Kupci - obriši' $body 'Obriši' $true)) { return }
    Set-Busy $kWin $true
    try {
        try { Invoke-OSql $sec.Conn $sqlKSubjDel (& $prm $false) 'table' 900 }
        catch {
            Write-AuditLog "SUBJEKAT [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$code' NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; return
        }
    } finally { Set-Busy $kWin $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $why = @(foreach ($x in $state.ORes.Tables[1].Rows) { "$([string]$x['Stavka']): $(if ([int]$x['Broj'] -lt 0) { 'nije provjereno' } elseif ([int]$x['Broj'] -ge 100) { '100+' } else { [int]$x['Broj'] })" })
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("SUBJEKAT [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$code' ($name): " + $(if ($ok) { 'OK' } else { 'NIJE OBRISAN: ' + [string]$res['Poruka'] + $(if ($why.Count) { ' | ' + ($why -join ' | ') }) }))
    if (-not $ok) {
        $body2 = "$code - $name`r`n`r`n$([string]$res['Poruka'])" + $(if ($why.Count) { "`r`n`r`nVeze (tabela: redova):`r`n" + ((@($why | Select-Object -First 25)) -join "`r`n") + $(if ($why.Count -gt 25) { "`r`n..." }) } else { '' })
        if ($why.Count -and ([string]$r['Aktivan']).Trim() -eq 'DA') {
            if (Show-Confirm $kWin 'Kupac se ne može obrisati' ($body2 + "`r`n`r`nDeaktivirati ga (Aktivan = NE)?") 'Deaktiviraj' $false) {
                try {
                    Invoke-OSql $sec.Conn "SET NOCOUNT ON; UPDATE dbo.tHE_SetSubj SET acActive = 'F', adTimeChg = GETDATE(), anUserChg = ISNULL($CerUidSql, anUserChg) WHERE acSubject = @s; SELECT @@ROWCOUNT;" @{ '@s' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $code } } 'scalar' 60
                    Write-AuditLog "SUBJEKAT [$($sec.Conn.Server) / $($sec.Conn.Database)]  '$code' deaktiviran (umjesto brisanja)"
                    Update-KData
                    Set-Msg $kStatus "Kupac '$code' je deaktiviran." 'ok'
                } catch { Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err' }
            }
        } else { Show-CerInfo $kWin 'Kupac se ne može obrisati' $body2 $true }
        return
    }
    Update-KData
    Set-Msg $kStatus "Subjekat '$code' ($name) je obrisan$(if ([int]$res['KontaktOsoba'] -gt 0) { ", sa $($res['KontaktOsoba']) kontakt osoba" })." 'ok'
}
# ---------- 3.59.0: nova sifra kupca (KSubjSifra.sql) ----------
# Kao u Pantheonu (Sifranti - Subjekti, izmjena polja Sifra): sifra se mijenja u sifarniku i u svim zapisima koji na nju
# pokazuju. Prozor: Provjeri (bez izmjena - veze u bazi, broj zapisa, prepreke) -> Promijeni sifru (samo poslije uspjesne
# provjere iste sifre, uz potvrdu). Poslije: red u tabeli Kupci dobije novu sifru, otvoreni prozor kupca se osvjezi.
$sqlKSubjSifra = Get-CerText 'sql\KSubjSifra.sql'
$subjSifraXaml = Get-CerText 'xaml\subjSifra.xaml'
# 4.22.0: isti prozor i za nacin dostave (DostavaSifra.sql)
$sqlDostavaSifra = Get-CerText 'sql\DostavaSifra.sql'
$KRenKinds = @{
    Kupac = @{ Sql = $sqlKSubjSifra; Max = 30; Log = 'SUBJEKAT'; Title = 'Nova šifra kupca'; Of = 'kupca'; Time = 900
               Sub = 'Šifra se mijenja u šifarniku subjekata i u svim zapisima koji na nju pokazuju (dokumenti, stavke, kontakt osobe...) - kao kad se šifra promijeni u Pantheonu (Šifranti - Subjekti).'
               Refs = 'dokumenti, stavke, kontakt osobe...'; Warn = 'pretrage, filteri i pravila izvještaja sa starom šifrom treba ispraviti.'; Empty = ''; Tip = '' }
    Dostava = @{ Sql = $sqlDostavaSifra; Max = 2; Log = 'DOSTAVA'; Title = 'Nova šifra načina dostave'; Of = 'načina dostave'; Time = 7200
               Sub = 'Šifra se mijenja u šifarniku načina dostave i u svim zapisima koji je koriste (dokumenti, narudžbe, subjekti...).'
               Refs = 'dokumenti, narudžbe, subjekti...'; Warn = 'ARES procedure, oblike ispisa i upite u kojima piše stara šifra treba ispraviti ručno.'
               Empty = 'Upiši novu šifru i klikni Provjeri: Cer IT pronađe sve zapise sa ovim načinom dostave (dokumenti, narudžbe, subjekti...) i pokaže šta će se promijeniti. Ništa se ne mijenja dok ne potvrdiš.'
               Tip = '1 ili 2 znaka; šifra koja već postoji se ne može upisati' }
}
$KSubjRefCols = @(
    @{ Path = 'Veza';     Head = 'Tabela . kolona';  W = 1.5; Cell = 'CellLeft';  Hdr = 'HdrLeft' },
    @{ Path = 'Nacin';    Head = 'Kako se mijenja';  W = 1.3; Cell = 'CellLeft';  Hdr = 'HdrLeft' },
    @{ Path = 'Redova';   Head = 'Zapisa';           W = 0.5; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N0' },
    @{ Path = 'Napomena'; Head = 'Napomena';         W = 2.2; Cell = 'CellWrap';  Hdr = 'HdrLeft' }
)
$KSubjWays = @{
    KASKADA = 'baza, u istoj naredbi (kaskadno)'; PANTHEON = 'Cer IT, po mapi veza Pantheona'; RUCNO = 'Cer IT (strani ključ je isključen)'
    KOLONA = 'Cer IT, po nazivu kolone'; BLOK = 'strani ključ bez kaskade'; SAM = 'šifarnik sam na sebe'; NE = 'ne mijenja se'
    NULA = 'strani ključ briše vezu'; ISTORIJA = 'istorija izmjena - ne mijenja se'
}
# "N zapisa u M tabela" (1 zapis / 21 zapis; u 1 tabeli, u 2-4 tabele, u 5+ tabela)
function Format-KSubjCount([long]$rows, [int]$tabs) {
    $z = $(if ($rows % 10 -eq 1 -and $rows % 100 -ne 11) { 'zapis' } else { 'zapisa' })
    $t = $(if ($tabs % 10 -eq 1 -and $tabs % 100 -ne 11) { 'tabeli' } elseif ($tabs % 10 -ge 2 -and $tabs % 10 -le 4 -and ($tabs % 100 -lt 12 -or $tabs % 100 -gt 14)) { 'tabele' } else { 'tabela' })
    return "$rows $z u $tabs $t"
}
function Get-KSubjRenameParams([string]$old, [string]$new, [bool]$dry) {
    return @{ '@old' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 30; Value = $old }
              '@newN' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 60; Value = $new }
              '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } }
}
# Prozor Nova sifra kupca; vraca @{ Old; New; Name } ako je sifra promijenjena, inace $null
function Show-KSubjRename([string]$code, $owner = $null, $conn = $null, [string]$kind = 'Kupac') {
    $kd = $KRenKinds[$kind]
    if ($null -eq $conn) { $sec = Get-KSec; $conn = $(if ($null -ne $sec.Conn) { $sec.Conn } else { Get-KConn }) }
    if ($null -eq $conn -or -not $code.Trim()) { return $null }
    if ($null -eq $owner) { $owner = $kWin }
    $w = New-WpfWindow $subjSifraXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $d = @{ K = $kd; Win = $w; Conn = $conn; Old = $code.Trim(); Checked = ''; CanRun = $false; Done = $false; Busy = $false; Last = $null; Result = $null }
    foreach ($n in @('SsTitle', 'SsSub', 'SsOld', 'SsNew', 'SsLen', 'SsCheck', 'SsSummary', 'SsGrid', 'SsEmpty', 'SsEmptyText', 'SsNotes', 'SsMsg', 'SsWhere', 'SsRun', 'SsCancel')) { $d[$n] = $w.FindName($n) }
    foreach ($c in $KSubjRefCols) { [void]$d.SsGrid.Columns.Add((New-TextColumn $c $w)) }
    $prev = $state.KSubjSifDlg
    $state.KSubjSifDlg = $d
    $d.SsOld.Text = $d.Old
    $w.Title = "Cer IT - $($kd.Title)"; $d.SsTitle.Text = $kd.Title; $d.SsSub.Text = $kd.Sub; $d.SsNew.MaxLength = $kd.Max
    if ($kd.Empty) { $d.SsEmptyText.Text = $kd.Empty }
    if ($kd.Tip) { $d.SsNew.ToolTip = $kd.Tip }
    $d.SsWhere.Text = "Baza $($conn.Database) na serveru $($conn.Server)"
    $d.SsNew.Add_TextChanged({ Update-KSubjRenameUi })
    $d.SsNew.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-KSubjRenameCheck } })
    $d.SsCheck.Add_Click({ Invoke-KSubjRenameCheck })
    $d.SsRun.Add_Click({ Invoke-KSubjRenameRun })
    $d.SsCancel.Add_Click({ $state.KSubjSifDlg.Win.Close() })
    $w.Add_Closing({ param($s, $e) if ($state.KSubjSifDlg.Busy) { $e.Cancel = $true } })
    $w.Add_ContentRendered({ $x = $state.KSubjSifDlg; $x.SsNew.Text = $x.Old; $x.SsNew.SelectAll(); [void]$x.SsNew.Focus() })
    Update-KSubjRenameUi
    try { [void]$w.ShowDialog() } finally { $state.KSubjSifDlg = $prev }
    return $d.Result
}
function Update-KSubjRenameUi {
    $d = $state.KSubjSifDlg
    if ($null -eq $d) { return }
    $t = $d.SsNew.Text.Trim()
    $d.SsLen.Text = "$($t.Length) / $($d.K.Max)"
    $same = ($d.Checked -ne '' -and $t -ceq $d.Checked)
    $d.SsRun.IsEnabled = ($same -and $d.CanRun -and -not $d.Done -and -not $d.Busy)
    if ($d.Checked -ne '' -and -not $same -and -not $d.Done -and -not $d.Busy) {
        Set-Msg $d.SsMsg 'Nova šifra je izmijenjena poslije provjere - klikni Provjeri (Enter).' 'muted' -NoToast
    }
}
# rezultat provjere / promjene u prozoru: sazetak, spisak veza, napomene; vraca $true ako je Status OK
function Show-KSubjRenameResult($d, $ds, [bool]$run) {
    $s = $ds.Tables[0].Rows[0]
    $ok = ([string]$s['Status'] -eq 'OK')
    $dt = New-Object System.Data.DataTable
    foreach ($c in @('Veza', 'Nacin', 'Napomena')) { [void]$dt.Columns.Add($c, [string]) }
    [void]$dt.Columns.Add('Redova', [int])
    $bad = 0
    foreach ($x in $ds.Tables[1].Rows) {
        $n = [int]$x['Redova']; $own = [int]$x['Vlastiti']; $way = [string]$x['Nacin']
        $st = ([string]$x['Status']).Trim()
        $note = @(([string]$x['Napomena']).Trim(),
                  $(if ($own -gt 0) { "uključuje i ovaj zapis (pokazuje sam na sebe: $own)" }),
                  $(if ($st) { "$(if ($st -eq 'VRACENO') { 'vraćeno na staro' } elseif ($st -eq 'OK') { 'promijenjeno' } else { 'greška' }): $(([string]$x['Poruka']).Trim())" })) | Where-Object { $_ }
        if (([string]$x['Napomena']).Trim()) { $bad++ }
        $nr = $dt.NewRow()
        $nr['Veza'] = "$([string]$x['Tabela']).$([string]$x['Kolona'])"
        $nr['Nacin'] = $(if ($KSubjWays.ContainsKey($way)) { $KSubjWays[$way] } else { $way })
        if ($n -ge 0) { $nr['Redova'] = $n + [Math]::Max(0, $own) }
        $nr['Napomena'] = $(if ($note) { (@($note) -join '; ') } else { [string]$x['Izvor'] })
        [void]$dt.Rows.Add($nr)
    }
    $d.SsGrid.ItemsSource = $dt.DefaultView
    Show-Visible $d.SsEmpty ($dt.Rows.Count -eq 0)
    $tot = [long]$s['Redova']; $tabs = [int]$s['VezaSaRedovima']
    $what = $(if ($tot -gt 0) { Format-KSubjCount $tot $tabs } else { '' })
    if ($dt.Rows.Count -eq 0) {
        $d.SsEmptyText.Text = $(if ($ok) { 'Nijedan zapis u bazi ne pokazuje na ovu šifru - mijenja se samo šifarnik.' } else { 'Veze u bazi nisu tražene - prvo ispravi novu šifru.' })
    }
    if ($run) {
        $d.SsSummary.Text = $(if ($ok) { "Šifra je promijenjena:  $($d.Old)  →  $([string]$s['Nova'])$(if ($what) { "  ·  $what" })" }
                              elseif ([bool]$s['Promijenjeno']) { "Šifra je promijenjena u $([string]$s['Nova']), ali nije sve u redu - vidi napomene." }
                              else { 'Šifra nije promijenjena.' })
    } else {
        $d.SsSummary.Text = $(if ($ok) { "Može:  $($d.Old)  →  $([string]$s['Nova'])$(if ($what) { "  ·  mijenja se i $what" } else { '  ·  mijenja se samo šifarnik' })" }
                              else { 'Šifra se ne može promijeniti.' })
    }
    $d.SsSummary.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ok) { 'TextBrush' } else { 'ErrBrush' }))
    $notes = New-Object System.Collections.ArrayList
    if (-not $ok) { [void]$notes.Add([string]$s['Poruka']) }
    foreach ($x in $ds.Tables[2].Rows) {
        $b = [int]$x['Broj']
        [void]$notes.Add("$(([string]$x['Stavka']).Trim())$(if ($b -gt 0) { ": $b" })")
    }
    if ($ok -and -not $run) {
        [void]$notes.Add('Šifarnik i veze sa kaskadnom izmjenom mijenja jedna naredba u bazi (sve ili ništa); ostale veze Cer IT mijenja odmah poslije - ako nešto ne uspije, sve se vraća na staru šifru. Cer IT ne mijenja istoriju izmjena (_Undo tabele).')
    }
    if ($ok -and $run) {
        $back = @($ds.Tables[3].Rows | Where-Object { [string]$_['Status'] -ne 'OK' })
        if ($back.Count) { foreach ($x in $back) { [void]$notes.Add("$([string]$x['Korak']): $([string]$x['Poruka'])") } }
    }
    $d.SsNotes.Text = (@($notes) -join "`r`n")
    $d.SsNotes.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ok) { 'MutedBrush' } else { 'ErrBrush' }))
    return $ok
}
function Invoke-KSubjRenameCheck {
    $d = $state.KSubjSifDlg
    if ($null -eq $d -or $d.Busy -or $d.Done) { return }
    $new = $d.SsNew.Text.Trim()
    if (-not $new) { Set-Msg $d.SsMsg 'Upiši novu šifru.' 'err' -NoToast; [void]$d.SsNew.Focus(); return }
    if ($new -ceq $d.Old) { Set-Msg $d.SsMsg 'Nova šifra je ista kao sadašnja.' 'err' -NoToast; [void]$d.SsNew.Focus(); return }
    $d.Checked = ''; $d.CanRun = $false; $d.Busy = $true
    Update-KSubjRenameUi
    Set-Msg $d.SsMsg '' 'muted' -NoToast
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $d.K.Sql (Get-KSubjRenameParams $d.Old $new $true) 'table' 600 }
        catch { Set-Msg $d.SsMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false; $d.Busy = $false; Update-KSubjRenameUi }
    $ds = $state.ORes
    $ok = Show-KSubjRenameResult $d $ds $false
    $d.Last = $ds.Tables[0].Rows[0]
    $d.Checked = $new; $d.CanRun = $ok
    Update-KSubjRenameUi
    Set-Msg $d.SsMsg $(if ($ok) { 'Provjera je prošla - ništa nije promijenjeno. Klikni Promijeni šifru.' } else { '' }) $(if ($ok) { 'ok' } else { 'muted' }) -NoToast
}
function Invoke-KSubjRenameRun {
    $d = $state.KSubjSifDlg
    if ($null -eq $d -or $d.Busy -or $d.Done -or -not $d.CanRun -or $null -eq $d.Last) { return }
    $new = $d.SsNew.Text.Trim()
    if ($new -cne $d.Checked) { Update-KSubjRenameUi; return }
    $s = $d.Last
    $tot = [long]$s['Redova']; $tabs = [int]$s['VezaSaRedovima']
    $body = "Promijeniti šifru $($d.K.Of) $(Get-OWhere $d.Conn)?`r`n`r`n$($d.Old)  ->  $new`r`n$(([string]$s['Naziv']).Trim())`r`n`r`n" +
            $(if ($tot -gt 0) { "Mijenja se i $(Format-KSubjCount $tot $tabs) koji pokazuju na ovu šifru ($($d.K.Refs))." }
              else { 'Nijedan zapis ne pokazuje na ovu šifru - mijenja se samo šifarnik.' }) +
            "`r`n`r`nAko bilo šta ne uspije, vraća se stara šifra. Novu šifru odmah vide svi korisnici Pantheona; $($d.K.Warn)" +
            $(if ($d.K.Log -eq 'DOSTAVA' -and $tot -ge 5000) { "`r`n`r`nPAŽNJA: mijenja se mnogo zapisa - može da potraje i da za to vrijeme uspori ili zaustavi rad na dokumentima. Najbolje kad niko ne radi u Pantheonu. Ne zatvaraj Cer IT dok se ne završi." } else { '' })
    if (-not (Show-Confirm $d.Win $d.K.Title $body 'Promijeni šifru' $true)) { return }
    $where = "[$($d.Conn.Server) / $($d.Conn.Database)]"
    $d.Busy = $true; $d.SsCheck.IsEnabled = $false; $d.SsNew.IsReadOnly = $true
    Update-KSubjRenameUi
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $d.K.Sql (Get-KSubjRenameParams $d.Old $new $false) 'table' $d.K.Time }
        catch {
            Write-AuditLog "$($d.K.Log) $where  nova šifra '$($d.Old)' -> '$new': NEUSPJELO: $($_.Exception.Message)"
            $d.Checked = ''; $d.CanRun = $false
            Set-Msg $d.SsMsg ('Greška: ' + $_.Exception.Message + "  Provjeri šifru $($d.K.Of) u Pantheonu (stara i nova) prije ponovnog pokušaja.") 'err' -NoToast
            return
        }
    } finally { Set-Busy $d.Win $false; $d.Busy = $false; $d.SsCheck.IsEnabled = $true; $d.SsNew.IsReadOnly = $false }
    $ds = $state.ORes
    $ok = Show-KSubjRenameResult $d $ds $true
    $res = $ds.Tables[0].Rows[0]
    $steps = @(foreach ($x in $ds.Tables[3].Rows) { "$([string]$x['Korak']): $([string]$x['Status'])$(if (([string]$x['Poruka']).Trim()) { ' ' + ([string]$x['Poruka']).Trim() })" })
    Write-AuditLog ("$($d.K.Log) $where  nova šifra '$($d.Old)' -> '$new' ($(([string]$res['Naziv']).Trim())): " +
                    $(if ($ok) { "OK, zapisa $([string]$res['Redova']) u $([string]$res['VezaSaRedovima']) tabela" } else { 'NEUSPJELO: ' + [string]$res['Poruka'] }) +
                    $(if ($steps.Count) { ' | ' + ($steps -join ' | ') } else { '' }))
    if ([bool]$res['Promijenjeno']) {
        $d.Done = $true
        $d.Result = @{ Old = $d.Old; New = $new; Name = ([string]$res['Naziv']).Trim() }
        $d.SsNew.IsReadOnly = $true; $d.SsCheck.IsEnabled = $false
    } else { $d.Checked = ''; $d.CanRun = $false }
    Update-KSubjRenameUi
    if ($ok) { Set-Msg $d.SsMsg "Šifra je promijenjena: $($d.Old) -> $new." 'ok' }
    else { Set-Msg $d.SsMsg ([string]$res['Poruka']) 'err' -NoToast }
}
# Poslije promjene: red u tabeli Kupci dobije novu sifru (filter, sortiranje i oznake ostaju) i osvjezi se iz baze; ostale
# sekcije sifarnika (kontakt osobe, korisnici...) se ucitaju ponovo pri otvaranju; pretraga (Ctrl+K) pravi indeks ponovo;
# otvoren prozor ovog kupca: novi kljuc (nesacuvane izmjene ostaju).
function Update-KSubjRenamed([string]$old, [string]$new) {
    $ks = @($state.KSec | Where-Object { $_.Def.Key -eq 'Kupci' }) | Select-Object -First 1
    if ($null -ne $ks) {
        $v = $ks.Grid.ItemsSource
        $row = $null
        if ($v -is [System.Data.DataView]) { $row = @($v.Table.Rows | Where-Object { ([string]$_['Sifra']).TrimEnd() -ceq $old }) | Select-Object -First 1 }
        if ($null -ne $row) {
            $v.Table.Columns['Sifra'].ReadOnly = $false
            $row['Sifra'] = $new
            Update-KGridRow $ks $new
        } elseif ($ks.Loaded -and $state.KCur -ne $ks.Index) { $ks.Loaded = $false }
    }
    foreach ($sx in @($state.KSec | Where-Object { $_.Def.Key -notin @('Kupci', 'SqlPrijave') })) { if ($state.KCur -ne $sx.Index) { $sx.Loaded = $false } }
    if ($null -ne $state.Gs -and $state.Gs.Cache -is [hashtable]) { $state.Gs.Cache.Clear() }
    $r = $state.KRec
    if ($null -ne $r -and $r.Def.Table -eq 'tHE_SetSubj' -and $r.Def.Key -eq 'acSubject' -and ([string]$r.Key).TrimEnd() -ceq $old) {
        $r.Key = $new
        if ($r.Dirty -eq 0) { Import-KRecord }
        else {
            foreach ($fx in $r.Fields) { if ($fx.Spec.Col -eq 'acSubject') { $fx.Orig = $new; $fx.Ctrl.Text = $new } }
            $r.RecSub.Text = $r.RecSub.Text.Replace("Šifra $old", "Šifra $new")
        }
        Set-Msg $r.RecStatus "Nova šifra: $old -> $new." 'ok' -NoToast
    }
}
function Invoke-KSubjRename([string]$code, $owner = $null, $conn = $null) {
    if (-not ([string]$code).Trim()) { Set-Msg $kStatus 'Izaberi kupca u tabeli (klik na red).' 'err'; return }
    $res = Show-KSubjRename $code $owner $conn
    if ($null -eq $res) { return }
    Update-KSubjRenamed $res.Old $res.New
    Set-Msg $kStatus "Šifra kupca $($res.Name): $($res.Old) -> $($res.New)." 'ok' -NoToast
}
function Invoke-KSubjRenameRec {
    $r = $state.KRec
    if ($null -eq $r) { return }
    Invoke-KSubjRename ([string]$r.Key) $r.Win $r.Conn
}
# ---------- 4.22.0: nova sifra nacina dostave ----------
function Invoke-KDelRename([string]$code, $owner = $null, $conn = $null) {
    if (-not ([string]$code).Trim()) { Set-Msg $kStatus 'Izaberi način dostave u tabeli (klik na red).' 'err'; return }
    $res = Show-KSubjRename $code $owner $conn 'Dostava'
    if ($null -eq $res) { return }
    if ((Get-KSec).Def.Key -eq 'Dostava') {
        Update-KData
        $g = (Get-KSec).Grid
        if ($g.ItemsSource -is [System.Data.DataView]) { foreach ($drv in $g.ItemsSource) { if (([string]$drv['Sifra']).Trim() -ceq $res.New) { $g.SelectedItem = $drv; $g.ScrollIntoView($drv); break } } }
    }
    if ($null -ne $state.Gs -and $state.Gs.Cache -is [hashtable]) { $state.Gs.Cache.Clear() }
    $r = $state.KRec
    if ($null -ne $r -and $r.Def.Table -eq 'tHE_SetDelMet' -and ([string]$r.Key).Trim() -ceq $res.Old) {
        $r.Key = $res.New
        if ($r.Dirty -eq 0) { Import-KRecord }
        else {
            foreach ($fx in $r.Fields) { if ($fx.Spec.Col -eq 'acDelivery') { $fx.Orig = $res.New; $fx.Ctrl.Text = $res.New } }
            $r.RecSub.Text = "Šifra $($res.New)"
        }
        Set-Msg $r.RecStatus "Nova šifra: $($res.Old) -> $($res.New)." 'ok' -NoToast
    }
    Set-Msg $kStatus "Šifra načina dostave $($res.Name): $($res.Old) -> $($res.New)." 'ok' -NoToast
}
function Invoke-KDelRenameRec {
    $r = $state.KRec
    if ($null -ne $r) { Invoke-KDelRename ([string]$r.Key) $r.Win $r.Conn }
}
# ---------- brisanje kontakt osobe ----------
function Remove-KCnt {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'Kontakti') { return }
    if ((Get-OCheckedCount $sec.Grid) -gt 1) { Set-Msg $kStatus 'Za brisanje označi (ili izaberi) samo jednu kontakt osobu.' 'err'; return }
    $chkRows = Get-OChecked $sec.Grid
    $r = $(if ($chkRows.Count -eq 1) { $chkRows[0] } elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { $sec.Grid.SelectedItem } else { $null })
    if ($null -eq $r) { Set-Msg $kStatus 'Izaberi kontakt osobu u tabeli (klik na red).' 'err'; return }
    $id = [int]$r['Id']; $label = "$(([string]$r['ImePrezime']).Trim()) ($(([string]$r['Subjekat']).Trim()), redni broj $($r['Rb']), Id $id)"
    $prm = { param($dry) @{ '@id' = @{ Type = [System.Data.SqlDbType]::Int; Value = $id }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    try { Invoke-OSql $sec.Conn $sqlKontaktDel (& $prm $true) 'table' 60 } catch { Set-Msg $kStatus ('Greška pri provjeri: ' + $_.Exception.Message) 'err'; return }
    $info = $state.ORes.Tables[0].Rows[0]
    $why = @(foreach ($x in $state.ORes.Tables[1].Rows) { "$([string]$x['Stavka']): $(if ([int]$x['Broj'] -lt 0) { 'nije provjereno' } else { [int]$x['Broj'] })" })
    if ([string]$info['Status'] -ne 'OK') { Show-CerInfo $kWin 'Kontakt osoba se ne može obrisati' ("$label`r`n`r`n$([string]$info['Poruka'])" + $(if ($why.Count) { "`r`n`r`n" + ($why -join "`r`n") } else { '' })) $true; return }
    $body = "Obrisati kontakt osobu $label $(Get-OWhere $sec.Conn)?$(if ([int]$info['Adresa'] -gt 0) { "`r`n`r`nBrišu se i njene adrese / telefoni ($($info['Adresa']))." })`r`n`r`nBrisanje se ne može poništiti."
    if (-not (Show-Confirm $kWin 'Kontakt osobe - obriši' $body 'Obriši' $true)) { return }
    try { Invoke-OSql $sec.Conn $sqlKontaktDel (& $prm $false) 'table' 60 }
    catch {
        Write-AuditLog "KONTAKT  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje $label NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; return
    }
    $res = $state.ORes.Tables[0].Rows[0]
    $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("KONTAKT  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje $label" + ": " + $(if ($ok) { 'OK' } else { 'NEUSPJELO: ' + [string]$res['Poruka'] }))
    if (-not $ok) { Show-CerInfo $kWin 'Kontakt osoba nije obrisana' ([string]$res['Poruka']) $true; return }
    Update-KData
    Set-Msg $kStatus "Kontakt osoba $label je obrisana." 'ok'
}
$kWin.FindName('BtnBuyNewK').Add_Click({ Invoke-KBuyNew })
$kWin.FindName('BtnBuyDelK').Add_Click({ Remove-KSubj })
$kWin.FindName('BtnCntDelK').Add_Click({ Remove-KCnt })
$kWin.FindName('BtnCntNewK').Add_Click({ Show-KCntNew })
$kWin.FindName('BtnCntEditK').Add_Click({ $sg = (Get-KSec).Grid; if ($sg.SelectedItem -is [System.Data.DataRowView]) { Show-KRecord $sg.SelectedItem } else { Set-Msg $kStatus 'Izaberi kontakt osobu u tabeli (klik na red).' 'err' } })
$kWin.FindName('BtnSqlNewK').Add_Click({ Show-KSqlLogin })
# ---------- 3.50.0: brisanje SQL prijave (KSqlLoginDel.sql) ----------
$sqlKSqlLoginDel = Get-CerText 'sql\KSqlLoginDel.sql'
function Remove-KSqlLogin {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'SqlPrijave') { return }
    if ((Get-OCheckedCount $sec.Grid) -gt 1) { Remove-KSqlLogins; return }                        # 3.51.0: vise oznacenih
    $chkRows = Get-OChecked $sec.Grid
    $r = $(if ($chkRows.Count -eq 1) { $chkRows[0] } elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { $sec.Grid.SelectedItem } else { $null })
    if ($null -eq $r) { Set-Msg $kStatus 'Izaberi prijavu u tabeli (klik na red).' 'err'; return }
    $login = ([string]$r['Login']).Trim()
    $prm = { param($dry, $users) @{ '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $login }
                                    '@users' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $users }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    Set-Busy $kWin $true
    try {
        try { Invoke-OSql $sec.Conn $sqlKSqlLoginDel (& $prm $true $true) 'table' 120 }
        catch { Set-Msg $kStatus ('Greška pri provjeri: ' + $_.Exception.Message) 'err'; return }
    } finally { Set-Busy $kWin $false }
    $info = $state.ORes.Tables[0].Rows[0]
    if ([string]$info['Status'] -eq 'GRESKA') { Show-CerInfo $kWin 'SQL prijava se ne može obrisati' "$login`r`n`r`n$([string]$info['Poruka'])" $true; return }
    $lines = @("Prijava: $login ($([string]$info['Tip']))$(if ([bool]$info['Sysadmin']) { '  ·  ADMINISTRATOR SERVERA (sysadmin)' })",
               "Server: $([string]$info['Server'])")
    if (([string]$info['Veza']).Trim()) { $lines += "Veza sa korisnikom Pantheona se uklanja: $(([string]$info['Veza']).Trim())" }
    $lines += $(if ([int]$info['BrojBaza'] -gt 0) { "Korisnici ove prijave u bazama: $([string]$info['Baze'])" } else { 'Nema korisnika u bazama.' })
    $body = "Obrisati SQL prijavu $login?`r`n`r`n" + ($lines -join "`r`n") +
            "`r`n`r`nPrvo se briše prijava; ako to ne uspije, ništa drugo se ne dira. Brisanje se ne može poništiti." +
            $(if ([bool]$info['Sysadmin']) { "`r`n`r`nPAŽNJA: prijava je administrator servera - provjeri da ostaje bar jedan drugi administrator." } else { '' })
    $users = $true
    if ([int]$info['BrojBaza'] -gt 0) {
        $c = Show-ConfirmCheck $kWin 'SQL prijave - obriši' $body 'Obriši prijavu' $true 'Obriši i korisnike ove prijave u bazama (inače ostaju bez prijave)' $true
        if (-not $c.Ok) { return }
        $users = $c.Checked
    } elseif (-not (Show-Confirm $kWin 'SQL prijave - obriši' $body 'Obriši prijavu' $true)) { return }
    Set-Busy $kWin $true
    try {
        try { Invoke-OSql $sec.Conn $sqlKSqlLoginDel (& $prm $false $users) 'table' 180 }
        catch {
            Write-AuditLog "SQLPRIJ  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$login' NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; return
        }
    } finally { Set-Busy $kWin $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $st = [string]$res['Status']
    $steps = Format-KUsrSteps $state.ORes.Tables[1]
    Write-AuditLog ("SQLPRIJ  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$login' ($([string]$info['Tip'])$(if ([bool]$info['Sysadmin']) { ', sysadmin' }); korisnici u bazama: $(if ($users) { 'brišu se' } else { 'ostaju' })): " +
                    $st + $(if ($st -eq 'GRESKA') { ' - ' + [string]$res['Poruka'] } else { '' }) + $(if ($steps) { ' | ' + ($steps -replace "`r`n", ' | ') } else { '' }))
    if ($st -eq 'GRESKA') { Show-CerInfo $kWin 'SQL prijava nije obrisana' "$login`r`n`r`n$([string]$res['Poruka'])" $true; return }
    Update-KData
    Show-CerInfo $kWin $(if ($st -eq 'OK') { "SQL prijava '$login' je obrisana" } else { "SQL prijava '$login' je obrisana - neki koraci nisu uspjeli" }) $steps ($st -ne 'OK')
    Set-Msg $kStatus "SQL prijava '$login' je obrisana$(if ($st -ne 'OK') { ' (djelimično - vidi korake)' })." $(if ($st -eq 'OK') { 'ok' } else { 'err' })
}
# ---------- 3.51.0: vise oznacenih prijava - uloge u bazi / na serveru, brisanje (Opcije i desni klik) ----------
# Samo clanstvo u ulogama (ALTER ROLE / ALTER SERVER ROLE): prijava (ALTER LOGIN) i lozinka se ne diraju.
$sqlKSqlBulkPodaci = Get-CerText 'sql\KSqlBulkPodaci.sql'
$sqlKSqlBulkSet = Get-CerText 'sql\KSqlBulkSet.sql'
$sqlUlogeXaml = Get-CerText 'xaml\sqlUloge.xaml'
# oznacene prijave (kvacica u tabeli); bez oznacenih - izabrani red
function Get-KSqlSelLogins {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'SqlPrijave') { return , @() }
    $rows = Get-OChecked $sec.Grid                                           # lista (return , $lista)
    if ($rows.Count -eq 0 -and $sec.Grid.SelectedItem -is [System.Data.DataRowView]) { $rows = @($sec.Grid.SelectedItem) }
    $out = New-Object System.Collections.ArrayList
    foreach ($r in $rows) { $l = ([string]$r['Login']).Trim(); if ($l -and -not $out.Contains($l)) { [void]$out.Add($l) } }
    return , $out.ToArray()
}
function Format-KSqlLoginList([string[]]$logins, [int]$max = 12) {
    $t = (@($logins | Select-Object -First $max)) -join ', '
    if ($logins.Count -gt $max) { $t += " i još $($logins.Count - $max)" }
    return $t
}
# rezultat po prijavi: "PRIJAVA: korak - poruka" (bez redova "bez promjene" kad ih je mnogo)
function Format-KSqlBulkSteps($tbl, [string[]]$only = @()) {
    $lines = foreach ($x in $tbl.Rows) {
        $st = [string]$x['Status']
        if ($only.Count -and -not ($only -contains $st)) { continue }
        "$([string]$x['Prijava']): $([string]$x['Korak']) - $(if ($st -eq 'GRESKA') { 'GREŠKA: ' } elseif ($st -eq 'PRESKOCENO') { 'preskače se: ' })$([string]$x['Poruka'])"
    }
    return ((@($lines)) -join "`r`n")
}
function Show-KSqlBulkRoles([string]$mode) {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'SqlPrijave') { return }
    $logins = Get-KSqlSelLogins
    if ($logins.Count -eq 0) { Set-Msg $kStatus 'Označi prijave u tabeli (kvačica), ili izaberi jednu.' 'err'; return }
    $srv = ($mode -eq 'srv')
    try { Invoke-OSql $sec.Conn $sqlKSqlBulkPodaci @{ '@logins' = (New-OXmlParam ([string[]]$logins)) } 'table' 60 }
    catch { Set-Msg $kStatus ('Podaci se ne mogu učitati: ' + $_.Exception.Message) 'err'; return }
    $ds = $state.ORes
    $me = $ds.Tables[3].Rows[0]
    if ($srv -and -not [bool]$me['PravoServer']) { Show-CerInfo $kWin 'Uloge na serveru' 'Serverske uloge mijenja samo administrator servera (sysadmin).' $true; return }
    $w = New-WpfWindow $sqlUlogeXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $kWin)
    $d = @{ Win = $w; Conn = $sec.Conn; Srv = $srv; Logins = $logins; Boxes = New-Object System.Collections.ArrayList; Saved = $false; MeAdmin = [bool]$me['JaSysadmin'] }
    foreach ($n in @('SuTitle', 'SuSub', 'SuLegend', 'SuHint', 'SuRoles', 'SuInfo', 'SuMsg', 'SuSave', 'SuCancel')) { $d[$n] = $w.FindName($n) }
    $prev = $state.KSqlBulkDlg
    $state.KSqlBulkDlg = $d
    $total = $logins.Count
    $d.SuTitle.Text = $(if ($srv) { "Uloge na serveru - $total prijava" } else { "Uloge u bazi $($sec.Conn.Database) - $total prijava" })
    $missing = @($ds.Tables[2].Rows | Where-Object { -not [bool]$_['Postoji'] } | ForEach-Object { [string]$_['Login'] })
    $noUser = @($ds.Tables[2].Rows | Where-Object { [bool]$_['Postoji'] -and -not ([string]$_['KorisnikBaze']).Trim() } | ForEach-Object { [string]$_['Login'] })
    $pant = @($ds.Tables[2].Rows | Where-Object { [bool]$_['Pantheon'] } | ForEach-Object { [string]$_['Login'] })
    $d.SuSub.Text = "Server $([string]$me['Server'])  ·  " + (Format-KSqlLoginList ([string[]]$logins) 20)
    $info = New-Object System.Collections.ArrayList
    [void]$info.Add('Mijenja se samo članstvo u ulogama (ALTER ' + $(if ($srv) { 'SERVER ROLE' } else { 'ROLE' }) + ' ... ADD / DROP MEMBER). Prijava i lozinka se ne diraju - ni lozinka korisnika Pantheona.')
    if (-not $srv -and $pant.Count) { [void]$info.Add("Korisnici Pantheona ($($pant.Count)) ostaju bar u PAUserRole ili PAAdminRole - uklanjanje obje se preskače.") }
    if (-not $srv -and $noUser.Count) { [void]$info.Add("Bez korisnika u bazi ($($noUser.Count): $(Format-KSqlLoginList ([string[]]$noUser) 6)) - pravi se pri dodavanju uloge.") }
    if ($missing.Count) { [void]$info.Add("Ne postoje na serveru: $($missing -join ', ').") }
    $d.SuInfo.Text = $info -join "`r`n"
    foreach ($r in $ds.Tables[$(if ($srv) { 1 } else { 0 })].Rows) {
        $name = [string]$r['Uloga']; $cnt = [int]$r['Clanova']
        $orig = $(if ($cnt -ge $total) { 'on' } elseif ($cnt -eq 0) { 'off' } else { 'mix' })
        $cb = New-Object System.Windows.Controls.CheckBox
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $name + $(if ($orig -eq 'mix') { "  ($cnt/$total)" } else { '' })
        $cb.Content = $tb
        $cb.Margin = New-Object System.Windows.Thickness(0, 4, 12, 4)
        $cb.IsThreeState = ($orig -eq 'mix')
        $cb.IsChecked = $(if ($orig -eq 'on') { $true } elseif ($orig -eq 'off') { $false } else { $null })
        $cb.Tag = @{ Name = $name; Orig = $orig; Cnt = $cnt }
        $tip = $(if ($KSqlRoleTips.ContainsKey($name)) { $KSqlRoleTips[$name] + "`n" } else { '' }) + "Članova među označenim: $cnt od $total"
        $cb.ToolTip = $tip
        if ($srv -and $name -eq 'sysadmin' -and -not $d.MeAdmin) { $cb.IsEnabled = $false; $cb.ToolTip = 'U sysadmin može da doda samo član uloge sysadmin.' }
        $cb.Add_Click({ Update-KSqlBulkHint })
        [void]$d.SuRoles.Children.Add($cb)
        [void]$d.Boxes.Add($cb)
    }
    $d.SuSave.Add_Click({ Save-KSqlBulkRoles })
    $d.SuCancel.Add_Click({ $state.KSqlBulkDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Save-KSqlBulkRoles; $e.Handled = $true }
    })
    Update-KSqlBulkHint
    try { [void]$w.ShowDialog() } finally { $state.KSqlBulkDlg = $prev }
    if ($d.Saved) { Update-KData }
}
function Get-KSqlBulkChanges($d) {
    $o = @{ Add = @(); Drop = @() }
    foreach ($cb in $d.Boxes) {
        $v = $cb.IsChecked
        if ($v -eq $true -and $cb.Tag.Orig -ne 'on') { $o.Add += [string]$cb.Tag.Name }
        elseif ($v -eq $false -and $cb.Tag.Orig -ne 'off') { $o.Drop += [string]$cb.Tag.Name }
    }
    return $o
}
function Update-KSqlBulkHint {
    $d = $state.KSqlBulkDlg
    if ($null -eq $d) { return }
    $ch = Get-KSqlBulkChanges $d
    $t = @()
    if ($ch.Add.Count) { $t += 'dodaj: ' + ($ch.Add -join ', ') }
    if ($ch.Drop.Count) { $t += 'ukloni: ' + ($ch.Drop -join ', ') }
    $d.SuHint.Text = $(if ($t.Count) { 'Izmjene: ' + ($t -join '  ·  ') } else { 'Nema izmjena.' })
    $d.SuSave.IsEnabled = ($t.Count -gt 0)
}
function Get-KSqlBulkParams($d, $ch, [bool]$dry) {
    $empty = [string[]]@()
    return @{
        '@logins' = (New-OXmlParam ([string[]]$d.Logins))
        '@dbAdd' = (New-OXmlParam $(if ($d.Srv) { $empty } else { [string[]]$ch.Add })); '@dbDrop' = (New-OXmlParam $(if ($d.Srv) { $empty } else { [string[]]$ch.Drop }))
        '@srvAdd' = (New-OXmlParam $(if ($d.Srv) { [string[]]$ch.Add } else { $empty })); '@srvDrop' = (New-OXmlParam $(if ($d.Srv) { [string[]]$ch.Drop } else { $empty }))
        '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry }
    }
}
function Save-KSqlBulkRoles {
    $d = $state.KSqlBulkDlg
    if ($null -eq $d) { return }
    $ch = Get-KSqlBulkChanges $d
    if (($ch.Add.Count + $ch.Drop.Count) -eq 0) { Set-Msg $d.SuMsg 'Nema izmjena.' 'err' -NoToast; return }
    $what = $(if ($d.Srv) { 'na serveru' } else { "u bazi $($d.Conn.Database)" })
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKSqlBulkSet (Get-KSqlBulkParams $d $ch $true) 'table' 120 }
        catch { Set-Msg $d.SuMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    } finally { Set-Busy $d.Win $false }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -eq 'GRESKA' -and ([string]$chk['Poruka']).Trim()) { Set-Msg $d.SuMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $nChg = [int]$chk['Izmjena']; $nSkip = [int]$chk['Preskoceno']
    $skip = Format-KSqlBulkSteps $state.ORes.Tables[1] @('PRESKOCENO', 'GRESKA')
    if ($nChg -eq 0) { Show-CerInfo $d.Win 'Nema šta da se mijenja' ("Označene prijave već imaju izabrano stanje uloga.$(if ($skip) { "`r`n`r`n" + $skip })") ($nSkip -gt 0); return }
    $lines = @("Prijava: $($d.Logins.Count) ($(Format-KSqlLoginList ([string[]]$d.Logins) 10))", "Uloge $what")
    if ($ch.Add.Count) { $lines += "  dodaj: $($ch.Add -join ', ')" }
    if ($ch.Drop.Count) { $lines += "  ukloni: $($ch.Drop -join ', ')" }
    $lines += "Pojedinačnih izmjena: $nChg$(if ($nSkip) { "  ·  preskače se: $nSkip" })"
    $body = "Primijeniti izmjene uloga?`r`n`r`n" + ($lines -join "`r`n") + "`r`n`r`nMijenja se samo članstvo u ulogama - prijava i lozinka (i lozinka korisnika Pantheona) se ne diraju." +
            $(if ($skip) { "`r`n`r`nPreskače se:`r`n" + $skip } else { '' }) +
            $(if ($ch.Add -contains 'sysadmin') { "`r`n`r`nPAŽNJA: sysadmin daje potpunu kontrolu nad cijelim SQL Serverom." } elseif ($ch.Add -contains 'db_owner') { "`r`n`r`nPAŽNJA: db_owner daje sva prava u bazi." } else { '' })
    if (-not (Show-Confirm $d.Win 'Uloge za označene prijave' $body 'Primijeni' (($ch.Add -contains 'sysadmin') -or ($ch.Drop.Count -gt 0)))) { return }
    Set-Busy $d.Win $true
    try {
        try { Invoke-OSql $d.Conn $sqlKSqlBulkSet (Get-KSqlBulkParams $d $ch $false) 'table' 300 }
        catch {
            Write-AuditLog "SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  uloge $what za $($d.Logins.Count) prijava NEUSPJELO: $($_.Exception.Message)"
            Set-Msg $d.SuMsg ('Greška: ' + $_.Exception.Message) 'err' -NoToast; return
        }
    } finally { Set-Busy $d.Win $false }
    $res = $state.ORes.Tables[0].Rows[0]
    $st = [string]$res['Status']
    $all = Format-KSqlBulkSteps $state.ORes.Tables[1] @('OK', 'PRESKOCENO', 'GRESKA')
    Write-AuditLog ("SQLPRIJ  [$($d.Conn.Server) / $($d.Conn.Database)]  uloge $what (dodaj: $($ch.Add -join ', '); ukloni: $($ch.Drop -join ', ')) za " +
                    "$($d.Logins.Count) prijava ($(Format-KSqlLoginList ([string[]]$d.Logins) 40)): $st | " + ($all -replace "`r`n", ' | '))
    $d.Saved = $true
    Show-CerInfo $d.Win $(if ($st -eq 'OK') { 'Uloge su promijenjene' } else { 'Uloge - neki koraci nisu uspjeli' }) $all ($st -ne 'OK')
    Set-Msg $kStatus "Uloge $what za $($d.Logins.Count) prijava: $(if ($st -eq 'OK') { 'sačuvano' } else { 'djelimično (vidi korake)' })." $(if ($st -eq 'OK') { 'ok' } else { 'err' })
    $d.Win.Close()
}
# brisanje vise prijava: provjera svake (KSqlLoginDel.sql, @dry = 1), jedna potvrda, pa brisanje jedne po jedne
function Remove-KSqlLogins {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'SqlPrijave') { return }
    $logins = Get-KSqlSelLogins
    if ($logins.Count -eq 0) { Set-Msg $kStatus 'Označi prijave u tabeli (kvačica), ili izaberi jednu.' 'err'; return }
    if ($logins.Count -eq 1) { Remove-KSqlLogin; return }
    $prm = { param($l, $dry, $users) @{ '@login' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $l }
                                        '@users' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $users }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    $ok = New-Object System.Collections.ArrayList; $bad = New-Object System.Collections.ArrayList
    $nUsers = 0; $admins = @()
    Set-Busy $kWin $true
    try {
        foreach ($l in $logins) {
            try {
                Invoke-OSql $sec.Conn $sqlKSqlLoginDel (& $prm $l $true $true) 'table' 120
                $i = $state.ORes.Tables[0].Rows[0]
                if ([string]$i['Status'] -eq 'GRESKA') { [void]$bad.Add("$l - $([string]$i['Poruka'])") }
                else { [void]$ok.Add($l); $nUsers += [int]$i['BrojBaza']; if ([bool]$i['Sysadmin']) { $admins += $l } }
            } catch { [void]$bad.Add("$l - provjera nije uspjela: $($_.Exception.Message)") }
        }
    } finally { Set-Busy $kWin $false }
    if ($ok.Count -eq 0) { Show-CerInfo $kWin 'Nijedna označena prijava se ne može obrisati' ($bad -join "`r`n") $true; return }
    $body = "Obrisati $($ok.Count) SQL prijava?`r`n`r`n$(Format-KSqlLoginList ([string[]]$ok.ToArray()) 30)" +
            $(if ($bad.Count) { "`r`n`r`nNe brišu se ($($bad.Count)):`r`n" + ((@($bad | Select-Object -First 15)) -join "`r`n") + $(if ($bad.Count -gt 15) { "`r`n..." } else { '' }) } else { '' }) +
            "`r`n`r`nSvaka prijava posebno: prvo prijava, pa (po izboru) njeni korisnici u bazama i veza sa korisnikom Pantheona. Brisanje se ne može poništiti." +
            $(if ($admins.Count) { "`r`n`r`nPAŽNJA: administratori servera (sysadmin): $($admins -join ', ') - provjeri da ostaje bar jedan drugi administrator." } else { '' })
    $users = $true
    if ($nUsers -gt 0) {
        $c = Show-ConfirmCheck $kWin 'SQL prijave - obriši označene' $body "Obriši prijave ($($ok.Count))" $true "Obriši i korisnike ovih prijava u bazama ($nUsers; inače ostaju bez prijave)" $true
        if (-not $c.Ok) { return }
        $users = $c.Checked
    } elseif (-not (Show-Confirm $kWin 'SQL prijave - obriši označene' $body "Obriši prijave ($($ok.Count))" $true)) { return }
    $out = New-Object System.Collections.ArrayList; $nDel = 0; $nErr = 0
    Set-Busy $kWin $true
    try {
        foreach ($l in $ok) {
            try {
                Invoke-OSql $sec.Conn $sqlKSqlLoginDel (& $prm $l $false $users) 'table' 180
                $res = $state.ORes.Tables[0].Rows[0]; $st = [string]$res['Status']
                $steps = Format-KUsrSteps $state.ORes.Tables[1]
                if ($st -eq 'GRESKA') { $nErr++; [void]$out.Add("$l - NIJE obrisana: $([string]$res['Poruka'])") }
                else { $nDel++; [void]$out.Add("$l - obrisana$(if ($st -ne 'OK') { ' (djelimično: ' + (($steps -split "`r`n" | Where-Object { $_ -match 'GRESKA' }) -join '; ') + ')' })") }
                Write-AuditLog ("SQLPRIJ  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$l' (označene; korisnici u bazama: $(if ($users) { 'brišu se' } else { 'ostaju' })): " +
                                $st + $(if ($st -eq 'GRESKA') { ' - ' + [string]$res['Poruka'] } else { '' }) + $(if ($steps) { ' | ' + ($steps -replace "`r`n", ' | ') } else { '' }))
            } catch {
                $nErr++; [void]$out.Add("$l - greška: $($_.Exception.Message)")
                Write-AuditLog "SQLPRIJ  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$l' NEUSPJELO: $($_.Exception.Message)"
            }
        }
    } finally { Set-Busy $kWin $false }
    Update-KData
    Show-CerInfo $kWin "Obrisano $nDel od $($ok.Count) prijava" (($out -join "`r`n") + $(if ($bad.Count) { "`r`n`r`nNisu ni pokušane ($($bad.Count)):`r`n" + ($bad -join "`r`n") } else { '' })) (($nErr + $bad.Count) -gt 0)
    Set-Msg $kStatus "SQL prijave: obrisano $nDel$(if ($nErr) { ", neuspjelo $nErr" })$(if ($bad.Count) { ", ne mogu se obrisati $($bad.Count)" })." $(if ($nErr -eq 0) { 'ok' } else { 'err' })
}
# dugme Opcije (tri tacke) u sekciji SQL prijave
$kSqlMore = New-CerPopupMenu $kWin $kWin.FindName('BtnSqlMoreK') 270
Initialize-CerMenu $kSqlMore.Pop $kWin.FindName('BtnSqlMoreK')
Add-CerMenuHeader $kSqlMore.Panel 'Označene prijave (ili izabrana)'
[void](Add-CerMenuItem $kWin $kSqlMore.Pop $kSqlMore.Panel ([string][char]0xE902) 'Uloge u bazi...' 'Dodaj / ukloni uloge u ovoj bazi svima odjednom - lozinka se ne dira' '' { Show-KSqlBulkRoles 'db' })
[void](Add-CerMenuItem $kWin $kSqlMore.Pop $kSqlMore.Panel ([string][char]0xE83D) 'Uloge na serveru...' 'Dodaj / ukloni serverske uloge (sysadmin...) svima odjednom - lozinka se ne dira' '' { Show-KSqlBulkRoles 'srv' })
Add-CerMenuSep $kSqlMore.Panel
[void](Add-CerMenuItem $kWin $kSqlMore.Pop $kSqlMore.Panel ([string][char]0xE74D) 'Obriši označene...' 'Prijave i njihovi korisnici u bazama; korisnike Pantheona briše Korisnici' '' { Remove-KSqlLogins })
$kWin.FindName('BtnSqlDelK').Add_Click({ Remove-KSqlLogins })     # 3.51.0: vise oznacenih ili jedna
$kWin.FindName('BtnSqlEditK').Add_Click({ $sg = (Get-KSec).Grid; if ($sg.SelectedItem -is [System.Data.DataRowView]) { Show-KSqlLogin ([string]$sg.SelectedItem['Login']) } else { Set-Msg $kStatus 'Izaberi prijavu u tabeli (klik na red).' 'err' } })

# ---------- 4.21.0: nacini dostave (tHE_SetDelMet): novi, obrisi; izmjena je prozor stavke (Show-KRecord) ----------
$sqlDostavaNova = Get-CerText 'sql\DostavaNova.sql'
$sqlDostavaDel = Get-CerText 'sql\DostavaBrisanje.sql'
$dostavaNovaXaml = Get-CerText 'xaml\dostavaNova.xaml'
function Show-KDelNew {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'Dostava') { return }
    $conn = $(if ($null -ne $sec.Conn) { $sec.Conn } else { Get-KConn })
    if ($null -eq $conn) { return }
    $w = New-WpfWindow $dostavaNovaXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $kWin)
    $d = @{ Win = $w; Conn = $conn; New = ''; Codes = @{} }
    foreach ($n in @('KdCode', 'KdName', 'KdHint', 'KdActive', 'KdTransport', 'KdAtena', 'KdMsg', 'KdSave')) { $d[$n] = $w.FindName($n) }
    $v = $sec.Grid.ItemsSource
    if ($v -is [System.Data.DataView]) { foreach ($r in $v.Table.Rows) { $d.Codes[([string]$r['Sifra']).Trim().ToUpperInvariant()] = ([string]$r['Naziv']).Trim() } }
    $state.KDelDlg = $d
    $d.KdCode.Add_TextChanged({ Update-KDelNew }); $d.KdName.Add_TextChanged({ Update-KDelNew })
    $d.KdSave.Add_Click({ Save-KDelNew })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if (($e.Key -eq 'S' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) -or $e.Key -eq 'Return') {
            if ($e.Key -eq 'Return' -and $e.OriginalSource -isnot [System.Windows.Controls.TextBox]) { return }
            Save-KDelNew; $e.Handled = $true
        }
    })
    $w.Add_ContentRendered({ if ($null -ne $state.KDelDlg) { [void]$state.KDelDlg.KdCode.Focus() } })
    Update-KDelNew
    try { [void]$w.ShowDialog() } finally { $state.KDelDlg = $null }
    if ($d.New) {
        Update-KData
        $v = $sec.Grid.ItemsSource
        if ($v -is [System.Data.DataView]) { foreach ($drv in $v) { if (([string]$drv['Sifra']).Trim() -eq $d.New) { $sec.Grid.SelectedItem = $drv; $sec.Grid.ScrollIntoView($drv); break } } }
        Set-Msg $kStatus "Način dostave '$($d.New)' je dodat." 'ok'
    }
}
function Update-KDelNew {
    $d = $state.KDelDlg
    if ($null -eq $d) { return }
    $c = $d.KdCode.Text.Trim(); $used = ($c -and $d.Codes.ContainsKey($c.ToUpperInvariant()))
    $d.KdHint.Text = $(if ($used) { "Šifra $c je zauzeta: $($d.Codes[$c.ToUpperInvariant()])" } elseif ($d.Codes.Count) { "Zauzete šifre: $((@($d.Codes.Keys | Where-Object { $_ } | Sort-Object)) -join ', ')" } else { '' })
    $d.KdHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($used) { 'ErrBrush' } else { 'MutedBrush' }))
    $d.KdSave.IsEnabled = ($c -and -not $used -and [bool]$d.KdName.Text.Trim())
}
function Get-KDelParams($d, [bool]$dry) {
    $bit = { param($v) @{ Type = [System.Data.SqlDbType]::Bit; Value = [bool]$v } }
    return @{
        '@code' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 2; Value = $d.KdCode.Text.Trim() }; '@name' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 100; Value = $d.KdName.Text.Trim() }
        '@transport' = (& $bit ($d.KdTransport.IsChecked -eq $true)); '@atena' = (& $bit ($d.KdAtena.IsChecked -eq $true)); '@active' = (& $bit ($d.KdActive.IsChecked -eq $true)); '@dry' = (& $bit $dry)
    }
}
function Save-KDelNew {
    $d = $state.KDelDlg
    if ($null -eq $d -or -not $d.KdSave.IsEnabled) { return }
    $code = $d.KdCode.Text.Trim(); $name = $d.KdName.Text.Trim()
    try { Invoke-OSql $d.Conn $sqlDostavaNova (Get-KDelParams $d $true) 'table' 60 } catch { Set-Msg $d.KdMsg ('Greška pri provjeri: ' + $_.Exception.Message) 'err' -NoToast; return }
    $chk = $state.ORes.Tables[0].Rows[0]
    if ([string]$chk['Status'] -ne 'OK') { Set-Msg $d.KdMsg ([string]$chk['Poruka']) 'err' -NoToast; return }
    $yn = { param($x) if ($x.IsChecked -eq $true) { 'DA' } else { 'NE' } }
    $same = ([string]$chk['IstiNaziv']).Trim()
    $body = "Dodati način dostave $(Get-OWhere $d.Conn)?`r`n`r`nŠifra: $code`r`nNaziv: $name`r`nAktivan: $(& $yn $d.KdActive)   ·   Transport: $(& $yn $d.KdTransport)   ·   ATENA: $(& $yn $d.KdAtena)" +
            $(if ($same) { "`r`n`r`nPAŽNJA: isti naziv već ima šifra $same." } else { '' })
    if (-not (Show-Confirm $d.Win 'Novi način dostave' $body 'Dodaj' ([bool]$same))) { return }
    $log = "DOSTAVA  [$($d.Conn.Server) / $($d.Conn.Database)]  novi '$code' ($name)"
    try { Invoke-OSql $d.Conn $sqlDostavaNova (Get-KDelParams $d $false) 'table' 60 }
    catch { Write-AuditLog "${log}: NEUSPJELO: $($_.Exception.Message)"; Set-Msg $d.KdMsg ('Greška: ' + $_.Exception.Message) 'err' -NoToast; return }
    $res = $state.ORes.Tables[0].Rows[0]; $ok = ([string]$res['Status'] -eq 'OK')
    Write-AuditLog ("${log}: " + $(if ($ok) { 'OK' } else { 'NEUSPJELO: ' + [string]$res['Poruka'] }))
    if (-not $ok) { Set-Msg $d.KdMsg ([string]$res['Poruka']) 'err' -NoToast; return }
    $d.New = $code
    $d.Win.Close()
}
function Remove-KDel {
    $sec = Get-KSec
    if ($sec.Def.Key -ne 'Dostava') { return }
    $chkRows = Get-OChecked $sec.Grid
    if ($chkRows.Count -gt 1) { Set-Msg $kStatus 'Za brisanje označi (ili izaberi) samo jedan način dostave.' 'err'; return }
    $r = $(if ($chkRows.Count -eq 1) { $chkRows[0] } elseif ($sec.Grid.SelectedItem -is [System.Data.DataRowView]) { $sec.Grid.SelectedItem } else { $null })
    if ($null -eq $r) { Set-Msg $kStatus 'Izaberi način dostave u tabeli (klik na red).' 'err'; return }
    $code = ([string]$r['Sifra']).Trim(); $label = "$code - $(([string]$r['Naziv']).Trim())"; $act = (([string]$r['Aktivan']).Trim() -eq 'DA')
    $prm = { param($dry) @{ '@code' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 2; Value = $code }; '@dry' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $dry } } }
    $run = {
        param($dry)
        Set-Busy $kWin $true
        try { Invoke-OSql $sec.Conn $sqlDostavaDel (& $prm $dry) 'table' 300; return $true }
        catch { Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'; if (-not $dry) { Write-AuditLog "DOSTAVA  [$($sec.Conn.Server) / $($sec.Conn.Database)]  brisanje '$label' NEUSPJELO: $($_.Exception.Message)" }; return $false }
        finally { Set-Busy $kWin $false }
    }
    if (-not (& $run $true)) { return }
    if ([string]$state.ORes.Tables[0].Rows[0]['Status'] -eq 'OK') {
        if (-not (Show-Confirm $kWin 'Načini dostave - obriši' "Obrisati način dostave $label $(Get-OWhere $sec.Conn)?`r`n`r`nNe koristi se ni na jednom dokumentu, narudžbi ni subjektu. Brisanje se ne može poništiti." 'Obriši' $true)) { return }
        if (-not (& $run $false)) { return }
    }
    $res = $state.ORes.Tables[0].Rows[0]
    if ([string]$res['Status'] -eq 'OK') {
        Write-AuditLog "DOSTAVA  [$($sec.Conn.Server) / $($sec.Conn.Database)]  obrisan '$code': $([string]$res['Podaci'])"
        Update-KData
        Set-Msg $kStatus "Način dostave $label je obrisan." 'ok'
        return
    }
    $names = @{ tHE_Move = 'Dokumenti'; tHE_Order = 'Narudžbe'; tHE_SetSubj = 'Subjekti (kupci, dobavljači)'; tHE_SetSubjType = 'Vrste subjekata' }
    $why = @(foreach ($x in $state.ORes.Tables[1].Rows) { $n = [string]$x['Stavka']; "$(if ($names.ContainsKey($n)) { $names[$n] } else { $n }): $(if ([int]$x['Broj'] -lt 0) { 'nije provjereno' } elseif ([int]$x['Broj'] -ge 1000) { '1000+' } else { [int]$x['Broj'] })" })
    $body = "$label`r`n`r`n$([string]$res['Poruka'])" + $(if ($why.Count) { "`r`n`r`n" + ((@($why | Select-Object -First 20)) -join "`r`n") } else { '' })
    if (-not $why.Count -or -not $act) { Show-CerInfo $kWin 'Način dostave se ne može obrisati' $body $true; return }
    if (-not (Show-Confirm $kWin 'Način dostave se ne može obrisati' ($body + "`r`n`r`nDeaktivirati ga (Aktivan = NE)?") 'Deaktiviraj' $false)) { return }
    try {
        Invoke-OSql $sec.Conn "SET NOCOUNT ON; UPDATE dbo.tHE_SetDelMet SET acActive = 'F', adTimeChg = GETDATE(), anUserChg = ISNULL($CerUidSql, anUserChg) WHERE acDelivery = @code; SELECT @@ROWCOUNT;" @{ '@code' = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 2; Value = $code } } 'scalar' 60
        Write-AuditLog "DOSTAVA  [$($sec.Conn.Server) / $($sec.Conn.Database)]  '$code' deaktiviran (umjesto brisanja)"
        Update-KData
        Set-Msg $kStatus "Način dostave $label je deaktiviran." 'ok'
    } catch { Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
$kWin.FindName('BtnDelNewK').Add_Click({ Show-KDelNew })
$kWin.FindName('BtnDelEditK').Add_Click({ $sg = (Get-KSec).Grid; if ($sg.SelectedItem -is [System.Data.DataRowView]) { Show-KRecord $sg.SelectedItem } else { Set-Msg $kStatus 'Izaberi način dostave u tabeli (klik na red).' 'err' } })
$kWin.FindName('BtnDelDelK').Add_Click({ Remove-KDel })

# ---------- Plocica "Sifarnici" u Launcheru ----------
$mBtnSif.Add_Click({
    if (-not $Perm.Sifarnici) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    $first = -not $kWin.IsVisible
    $kWin.FindName('SubTitleK').Text = "Server: $($sServer.Text.Trim())    ·    Baza: $($sDb.Text.Trim())"
    Show-ToolWindow $kWin
    if ($first) {
        if ($kNav.SelectedIndex -ne $state.KCur) { $kNav.SelectedIndex = $state.KCur } else { Select-KSection $state.KCur }
    }
})
