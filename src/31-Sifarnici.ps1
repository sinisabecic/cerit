
# =====================================================================
#  SIFARNICI: Korisnici, Objekti, Kupci (samo pregled; izbor kolona, izvoz, e-mail)
# =====================================================================
$sqlKUsers = Get-CerText 'sql\KUsers.sql'

$sqlKWarehouses = Get-CerText 'sql\KWarehouses.sql'

$sqlKBuyers = Get-CerText 'sql\KBuyers.sql'

$sqlKContacts = Get-CerText 'sql\KContacts.sql'               # 3.47.0: Kontakt osobe
$sqlKDostava = Get-CerText 'sql\KDostava.sql'                 # 4.21.0: Nacini dostave
$sqlKSqlLogins = Get-CerText 'sql\KSqlLogins.sql'             # 3.47.0: SQL prijave

# Kolone po sekciji. Base = podrazumijevano prikazana (izbor se pamti u config.ini -> [Sifarnici] <Sekcija>Kolone)
$KSections = @(
    @{ Key = 'Korisnici'; Title = 'Korisnici'; Sql = $sqlKUsers; Hint = 'Korisnici Pantheona (tPA_User) sa podacima kontakta: kod operatera, odjeljenje, funkcija, aktivnost.'
       Cols = @(
        @{ Path = 'Id';            Head = 'Id';             W = 0.4; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true },
        @{ Path = 'KorisnickoIme'; Head = 'Korisničko ime'; W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'ImePrezime';    Head = 'Ime i prezime';  W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Ime';           Head = 'Ime';            W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Prezime';       Head = 'Prezime';        W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'KodOperatera';  Head = 'Kod operatera';  W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Odjeljenje';    Head = 'Odjeljenje';     W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Funkcija';      Head = 'Funkcija';       W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Subjekat';      Head = 'Subjekat';       W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Aktivan';       Head = 'Aktivan';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Web';           Head = 'Web';            W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Profil';        Head = 'Profil';         W = 0.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Grupa';         Head = 'Grupa';          W = 0.5; Cell = 'CellRight';  Hdr = 'HdrRight' },
        @{ Path = 'Jezik';         Head = 'Jezik';          W = 0.4; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'MaksRabat';     Head = 'Maks. rabat';    W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
        @{ Path = 'Sifra';         Head = 'Šifra';          W = 0.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'WebKorisnik';   Head = 'Web korisnik';   W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Unesen';        Head = 'Unesen';         W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'Izmijenjen';    Head = 'Izmijenjen';     W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }) },
    @{ Key = 'Objekti'; Title = 'Objekti'; Sql = $sqlKWarehouses; Hint = 'Objekti / skladišta (tHE_SetSubj, oznaka skladište) sa zalihom: broj artikala, količina i vrijednost; "U zbiru zaliha" = objekti iz Podešavanja.'
       Cols = @(
        @{ Path = 'Sifra';         Head = 'Šifra';          W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Naziv';         Head = 'Naziv';          W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Naziv2';        Head = 'Naziv 2';        W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Adresa';        Head = 'Adresa';         W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Posta';         Head = 'Pošta';          W = 0.5; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Drzava';        Head = 'Država';         W = 0.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'PIB';           Head = 'PIB';            W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'MaticniBroj';   Head = 'Matični broj';   W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Telefon';       Head = 'Telefon';        W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Fax';           Head = 'Fax';            W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Maloprodaja';   Head = 'Maloprodaja';    W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'RadUMinusu';    Head = 'Rad u minusu';   W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'UZalihama';     Head = 'U zbiru zaliha'; W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Artikala';      Head = 'Artikala';       W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N0' },
        @{ Path = 'Kolicina';      Head = 'Količina';       W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
        @{ Path = 'Vrijednost';    Head = 'Vrijednost';     W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N2' },
        @{ Path = 'FiskalniBroj';  Head = 'Fiskalni broj';  W = 0.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'GLN';           Head = 'GLN';            W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'NosilacTroska'; Head = 'Nosilac troška'; W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Kapacitet';     Head = 'Kapacitet';      W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
        @{ Path = 'Aktivan';       Head = 'Aktivan';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Webshop';       Head = 'Webshop';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Napomena';      Head = 'Napomena';       W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Unesen';        Head = 'Unesen';         W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'Izmijenjen';    Head = 'Izmijenjen';     W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }) },
    @{ Key = 'Kupci'; Title = 'Kupci'; Sql = $sqlKBuyers; Hint = 'Kupci (tHE_SetSubj, oznaka kupac): kontakt, PIB, uslovi plaćanja, rabat, komercijalista.'
       Cols = @(
        @{ Path = 'Sifra';         Head = 'Šifra';          W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Naziv';         Head = 'Naziv';          W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Naziv2';        Head = 'Naziv 2';        W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Adresa';        Head = 'Adresa';         W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Posta';         Head = 'Pošta';          W = 0.5; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Drzava';        Head = 'Država';         W = 0.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'PIB';           Head = 'PIB';            W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'PDVPrefiks';    Head = 'PDV prefiks';    W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'MaticniBroj';   Head = 'Matični broj';   W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Telefon';       Head = 'Telefon';        W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Fax';           Head = 'Fax';            W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Web';           Head = 'Web';            W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'DaniPlacanja';  Head = 'Dani plaćanja';  W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true },
        @{ Path = 'Limit';         Head = 'Limit';          W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
        @{ Path = 'Rabat';         Head = 'Rabat %';        W = 0.5; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N2' },
        @{ Path = 'MaksRabat';     Head = 'Maks. rabat';    W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
        @{ Path = 'Valuta';        Head = 'Valuta';         W = 0.4; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'NacinPlacanja'; Head = 'Način plaćanja'; W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'CjenovniRazred'; Head = 'Cjen. razred';  W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Komercijalista'; Head = 'Komercijalista'; W = 1.0; Cell = 'CellLeft';  Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'FizickoLice';   Head = 'Fizičko lice';   W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Dobavljac';     Head = 'Dobavljač';      W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Aktivan';       Head = 'Aktivan';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Webshop';       Head = 'Webshop';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Napomena';      Head = 'Napomena';       W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Unesen';        Head = 'Unesen';         W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'Izmijenjen';    Head = 'Izmijenjen';     W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }) },
    # 3.47.0: kontakt osobe subjekata (tHE_SetSubjContact) - kontakt osoba 1 je preduslov za korisnika Pantheona
    @{ Key = 'Kontakti'; Title = 'Kontakt osobe'; Sql = $sqlKContacts; Hint = 'Kontakt osobe subjekata (tHE_SetSubjContact). Korisnik Pantheona je kontakt osoba 1 svog subjekta sa prijavom.'
       Cols = @(
        @{ Path = 'Id';            Head = 'Id';             W = 0.4; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true },
        @{ Path = 'Subjekat';      Head = 'Subjekat';       W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'NazivSubjekta'; Head = 'Naziv subjekta'; W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Rb';            Head = 'Rb.';            W = 0.3; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true },
        @{ Path = 'ImePrezime';    Head = 'Ime i prezime';  W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Ime';           Head = 'Ime';            W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Prezime';       Head = 'Prezime';        W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Funkcija';      Head = 'Funkcija';       W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Odjeljenje';    Head = 'Odjeljenje';     W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Naziv';         Head = 'Naziv (titula)'; W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Telefon';       Head = 'Telefon';        W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Email';         Head = 'E-mail';         W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Prijava';       Head = 'Prijava';        W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Korisnik';      Head = 'Korisnik';       W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Aktivan';       Head = 'Aktivna';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Unesen';        Head = 'Unesen';         W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'Izmijenjen';    Head = 'Izmijenjen';     W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }) },
    # 3.47.0: prijave na SQL Server (SQL autentifikacija) i veza sa bazom / Pantheonom
    @{ Key = 'SqlPrijave'; Title = 'SQL prijave'; Sql = $sqlKSqlLogins; Hint = 'Prijave na SQL Server: SQL autentifikacija (i Windows), korisnik u bazi, uloge, korisnik Pantheona; prijave bez lozinke.'
       Cols = @(
        @{ Path = 'Login';               Head = 'Prijava';            W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Tip';                 Head = 'Tip';                W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Aktivan';             Head = 'Uključena';          W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'PodrazumijevanaBaza'; Head = 'Podraz. baza';       W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'BezLozinke';          Head = 'Bez lozinke';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'PravilaLozinke';      Head = 'Pravila lozinke';    W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'IstekLozinke';        Head = 'Istek lozinke';      W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Zakljucan';           Head = 'Zaključana';         W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'LozinkaPostavljena';  Head = 'Lozinka postavljena'; W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
        @{ Path = 'Sysadmin';            Head = 'Admin servera';      W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'KorisnikBaze';        Head = 'Korisnik u bazi';    W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Uloge';               Head = 'Uloge u bazi';       W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'PantheonId';          Head = 'Pantheon Id';        W = 0.5; Cell = 'CellRight';  Hdr = 'HdrRight' },
        @{ Path = 'PantheonKorisnik';    Head = 'Korisnik Pantheona'; W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'PantheonAktivan';     Head = 'Pantheon aktivan';   W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Evidencija';          Head = 'Izmjene se upisuju kao'; W = 1.3; Cell = 'CellLeft'; Hdr = 'HdrLeft'; Base = $true; Label = 'Korisnik Pantheona za evidenciju izmjena (prijava ili veza)' },   # 3.49.0
        @{ Path = 'Kreiran';             Head = 'Kreirana';           W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'Izmijenjen';          Head = 'Izmijenjena';        W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }) },
    # 4.21.0: nacini dostave (tHE_SetDelMet) - unos, izmjena, brisanje
    @{ Key = 'Dostava'; Title = 'Načini dostave'; Sql = $sqlKDostava; Hint = 'Načini dostave (tHE_SetDelMet) koji se biraju na dokumentima, narudžbama i kod subjekata.'
       Cols = @(
        @{ Path = 'Sifra';       Head = 'Šifra';       W = 0.6; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Naziv';       Head = 'Naziv';       W = 2.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
        @{ Path = 'Transport';   Head = 'Transport';   W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Atena';       Head = 'ATENA (web)'; W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Aktivan';     Head = 'Aktivan';     W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
        @{ Path = 'Unesen';      Head = 'Unesen';      W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
        @{ Path = 'UnioKo';      Head = 'Unio';        W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Izmijenjen';  Head = 'Izmijenjen';  W = 1.1; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Fmt = 'dd.MM.yyyy HH:mm' },
        @{ Path = 'IzmijenioKo'; Head = 'Izmijenio';   W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true }) }
)

$kWin = New-WpfWindow $sifXaml
Add-Chrome $kWin
$kBtnTheme = $kWin.FindName('BtnThemeK'); $kBtnTheme.Add_Click({ Switch-AppTheme })
$kNav = $kWin.FindName('NavK'); $kSearch = $kWin.FindName('TxtSearchK'); $kActive = $kWin.FindName('CmbActiveK')
$kStatus = $kWin.FindName('StatusK'); $kCount = $kWin.FindName('CountK'); $kEmpty = $kWin.FindName('EmptyK'); $kEmptyText = $kWin.FindName('EmptyKText')
$kPopCols = $kWin.FindName('PopColsK'); $kColsList = $kWin.FindName('ColsListK')
foreach ($o in @('Svi', 'Aktivni', 'Neaktivni')) { [void]$kActive.Items.Add($o) }
$kActive.SelectedIndex = 0
Add-OClearButton $kSearch $kWin

# kolone i izbor kolona za svaku sekciju
$state.KSec = @()
for ($i = 0; $i -lt $KSections.Count; $i++) {
    $def = $KSections[$i]
    $grid = $kWin.FindName("GridK$i")
    $master = New-OCheckColumn $grid $kWin                # kvacica za izmjenu oznacenih
    $raw = [string]$state.IniSaved["Sifarnici/$($def.Key)Kolone"]
    $show = @{}
    if ($raw) { foreach ($k in ($raw -split ',')) { if ($k.Trim()) { $show[$k.Trim()] = $true } } }
    $cols = @{}
    $tbl = New-Object System.Data.DataTable
    [void]$tbl.Columns.Add('Prikazi', [bool]); [void]$tbl.Columns.Add('Key', [string]); [void]$tbl.Columns.Add('Naziv', [string])
    foreach ($c in $def.Cols) {
        $col = New-TextColumn $c $kWin
        $vis = $(if ($raw) { $show.ContainsKey($c.Path) } else { [bool]$c.Base })
        $col.Visibility = $(if ($vis) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
        [void]$grid.Columns.Add($col)
        $cols[$c.Path] = $col
        [void]$tbl.Rows.Add([bool]$vis, [string]$c.Path, [string]$c.Head)
    }
    $sec = @{ Index = $i; Def = $def; Grid = $grid; Cols = $cols; Table = $tbl; Loaded = $false; Conn = $null; Search = ''; Active = 0; Bulk = $false; Master = $master }
    $tbl.add_ColumnChanged({
        param($s, $e)
        foreach ($x in $state.KSec) {
            if ([object]::ReferenceEquals($x.Table, $s) -and -not $x.Bulk) {
                $c = $x.Cols[[string]$e.Row['Key']]
                if ($c) { $c.Visibility = $(if ([bool]$e.Row['Prikazi']) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
            }
        }
    })
    $state.KSec += $sec
}
$state.KCur = 0

function Get-KSec { return $state.KSec[$state.KCur] }
function Get-KConn {
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db) { Set-Msg $kStatus 'Server i baza nisu upisani (Podešavanja - Veza sa serverom).' 'err'; return $null }
    if (-not $pass) { Set-Msg $kStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}

# Izraz za DataView.RowFilter LIKE: specijalni znakovi u [], navodnik dupliran
function ConvertTo-KLike([string]$s) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $s.ToCharArray()) {
        if ('*%[]'.IndexOf($ch) -ge 0) { [void]$sb.Append('[').Append($ch).Append(']') }
        elseif ($ch -eq "'") { [void]$sb.Append("''") }
        else { [void]$sb.Append($ch) }
    }
    return $sb.ToString()
}

# 3.46.0: telefoni u koloni pretrage (Trazi) i bez razmaka / pozivnog broja (Get-CerPhoneKeys) - 067123456 nalazi i
# 067/123-456, +382 67 123 456, 382 67 123456...
function Add-KPhoneKeys($dt) {
    if ($null -eq $dt -or -not $dt.Columns.Contains('Trazi')) { return }
    $pc = @(@('Telefon', 'Fax') | Where-Object { $dt.Columns.Contains($_) })
    if ($pc.Count -eq 0) { return }
    $col = $dt.Columns['Trazi']; $col.ReadOnly = $false; $col.MaxLength = -1
    foreach ($r in $dt.Rows) {
        $k = ''
        foreach ($c in $pc) { $v = $r[$c]; if ($v -isnot [DBNull] -and $v) { $k += Get-CerPhoneKeys ([string]$v) } }
        if ($k) { $r['Trazi'] = [string]$r['Trazi'] + $k }
    }
    $dt.AcceptChanges()
}
# Pretraga (rijeci u bilo kom redoslijedu, % = razmak) i filter Aktivni - bez novog upita
function Update-KFilter {
    $sec = Get-KSec
    $v = $sec.Grid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { Update-KCount; return }
    $parts = New-Object System.Collections.ArrayList
    # 3.46.0: broj telefona u bilo kom zapisu nalazi i ostale zapise istog broja (Get-CerPhoneQuery, kljucevi u koloni Trazi)
    $q = ($kSearch.Text.ToUpperInvariant() -replace '[\s%]+', ' ').Trim()
    $alt = Get-CerPhoneQuery $kSearch.Text
    if ($alt) { $alt = ($alt.ToUpperInvariant() -replace '[\s%]+', ' ').Trim() }
    $txt = Get-CerWordsFilter 'Trazi' $q $alt
    if ($txt) { [void]$parts.Add($txt) }
    switch ($kActive.SelectedIndex) { 1 { [void]$parts.Add("Aktivan = 'DA'") } 2 { [void]$parts.Add("Aktivan <> 'DA'") } }
    try { Set-CerRowFilter $v ($parts -join ' AND ') } catch { Set-CerRowFilter $v '' }
    Update-KCount
}
function Update-KCount {
    $sec = Get-KSec
    $v = $sec.Grid.ItemsSource
    if ($v -isnot [System.Data.DataView]) {
        $kCount.Text = ''
        Show-Visible $kEmpty $true
        $kEmptyText.Text = 'Učitavam... (ako se ništa ne desi, klikni Osvježi ili F5)'
        return
    }
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $kCount.Text = "Prikazano: $($v.Count.ToString('N0', $en)) od $($v.Table.Rows.Count.ToString('N0', $en))    ·    Označeno: $((Get-OCheckedCount $sec.Grid).ToString('N0', $en))"
    Show-Visible $kEmpty ($v.Count -eq 0)
    $kEmptyText.Text = $(if ($v.Table.Rows.Count -eq 0) { 'Nema podataka.' } else { 'Nijedan red ne odgovara pretrazi ili filteru.' })
}

function Update-KData($keep = $null) {
    $sec = Get-KSec
    $conn = Get-KConn
    if ($null -eq $conn) { return }
    Set-Msg $kStatus '' 'muted'
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $rd = $KRec[$sec.Def.Key]
    try {
        $prm = @{ '@key' = @{ Type = $(if ($rd.KeyInt) { [System.Data.SqlDbType]::Int } else { [System.Data.SqlDbType]::VarChar }); Size = 30; Value = $null } }
        if ($sec.Def.Key -eq 'Objekti') { $prm['@skl'] = (New-OXmlParam $StockWarehouses) }
        Invoke-OSql $conn $sec.Def.Sql $prm 'table' 180
        $dt = $state.ORes.Tables[0]
        $dt.Columns['Oznaci'].ReadOnly = $false
        Add-KPhoneKeys $dt
        if ($keep -and $keep.Count -gt 0) {
            foreach ($r in $dt.Rows) { if ($keep.ContainsKey(([string]$r[$rd.GridKey]).Trim().ToUpperInvariant())) { $r['Oznaci'] = $true } }
        }
        $sec.Conn = $conn
        $sec.Loaded = $true
        $sec.Grid.ItemsSource = $dt.DefaultView
        Update-KFilter
        Set-Msg $kStatus "$($sec.Def.Title): učitano $($dt.Rows.Count) za $([Math]::Round($sw.Elapsed.TotalSeconds, 1)) s  ·  $($conn.Server) / $($conn.Database)" 'muted'
    } catch {
        Set-Msg $kStatus ('Greška: ' + $_.Exception.Message) 'err'
        Show-Visible $kEmpty $true
        $kEmptyText.Text = "$($sec.Def.Title) se ne mogu učitati - poruka je ispod tabele. Osvježi (F5) za novi pokušaj."
    }
}

function Select-KSection([int]$i) {
    if ($i -lt 0 -or $i -ge $state.KSec.Count) { return }
    if ($kNav.SelectedIndex -ne $i) { $kNav.SelectedIndex = $i; return }
    $old = Get-KSec
    $old.Search = $kSearch.Text; $old.Active = $kActive.SelectedIndex
    $state.KCur = $i
    $sec = Get-KSec
    foreach ($x in $state.KSec) { Show-Visible $x.Grid ($x.Index -eq $i) }
    $kWin.FindName('TitleK').Text = $sec.Def.Title
    $kWin.FindName('HintK').Text = $sec.Def.Hint
    $state.KBusy = $true
    $kSearch.Text = $sec.Search; $kActive.SelectedIndex = $sec.Active
    $state.KBusy = $false
    $kColsList.ItemsSource = $sec.Table.DefaultView
    Update-KOpList
    Update-KUsrUi                                          # 3.46.0: dugmad za korisnike samo u sekciji Korisnici
    Invoke-FadeIn $kWin.FindName('PageK') 180
    Update-KCount
    if (-not $sec.Loaded) { Invoke-Later $kWin { Update-KData } }
}

# pretraga sa malim zakasnjenjem (da tabela ne trepce dok se kuca)
$state.KTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.KTimer.Interval = [TimeSpan]::FromMilliseconds(220)
$state.KTimer.Add_Tick({ $state.KTimer.Stop(); Update-KFilter })
$kSearch.Add_TextChanged({ if (-not $state.KBusy) { $state.KTimer.Stop(); $state.KTimer.Start() } })
$kActive.Add_SelectionChanged({ if (-not $state.KBusy) { Update-KFilter } })
$kNav.Add_SelectionChanged({ Select-KSection $kNav.SelectedIndex })
$kWin.FindName('BtnRefreshK').Add_Click({ Update-KData })
Set-CerExportButton $kWin $kWin.FindName('BtnExportK') { $s = Get-KSec; Invoke-ExportGrid $s.Grid $s.Def.Title $kStatus $kWin $s.Conn } { $s = Get-KSec; Export-GridPdf $s.Grid $s.Def.Title $kStatus $kWin }
$kWin.FindName('BtnMailK').Add_Click({ $s = Get-KSec; Send-GridEmail $s.Grid $s.Def.Title $kStatus $kWin $s.Conn })
$kWin.FindName('BtnColsK').Add_Click({
    if (([Environment]::TickCount - [int]$state.KColsClosed) -lt 300) { return }
    $kPopCols.IsOpen = $true
})
function Set-KColumnsPreset([bool]$all) {
    $sec = Get-KSec
    $sec.Bulk = $true
    try {
        foreach ($r in $sec.Table.Rows) {
            $d = $sec.Def.Cols | Where-Object { $_.Path -eq [string]$r['Key'] } | Select-Object -First 1
            $r['Prikazi'] = [bool]($all -or $d.Base)
        }
    } finally { $sec.Bulk = $false }
    foreach ($r in $sec.Table.Rows) {
        $sec.Cols[[string]$r['Key']].Visibility = $(if ([bool]$r['Prikazi']) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
    }
}
$kWin.FindName('ColsBaseK').Add_Click({ Set-KColumnsPreset $false })
$kWin.FindName('ColsAllK').Add_Click({ Set-KColumnsPreset $true })
$kPopCols.Add_Closed({
    $state.KColsClosed = [Environment]::TickCount
    $sec = Get-KSec
    $key = "Sifarnici/$($sec.Def.Key)Kolone"
    $val = (@($sec.Table.Rows | Where-Object { [bool]$_['Prikazi'] } | ForEach-Object { [string]$_['Key'] })) -join ', '
    if ([string]$state.IniSaved[$key] -cne $val) {
        if (Update-IniFile $IniFile ([ordered]@{ $key = $val })) { $state.IniSaved[$key] = $val }
    }
})
$kWin.Add_PreviewKeyDown({
    param($sender, $e)
    $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
    if ($e.Key -eq 'F5') { Update-KData; $e.Handled = $true; return }
    $sg = (Get-KSec).Grid
    if ($e.Key -eq 'Return' -and $sg.IsKeyboardFocusWithin -and $sg.SelectedItem -is [System.Data.DataRowView]) { Show-KRecord $sg.SelectedItem; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'A' -and -not $kSearch.IsKeyboardFocusWithin -and -not $kTxtVal.IsKeyboardFocusWithin) { Set-OChecked $sg $true; Update-KCount; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'D') { Set-OChecked $sg $false; Update-KCount; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'F') { [void]$kSearch.Focus(); $kSearch.SelectAll(); $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'E') { $s = Get-KSec; Invoke-ExportGrid $s.Grid $s.Def.Title $kStatus $kWin $s.Conn; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -in @('D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'NumPad1', 'NumPad2', 'NumPad3', 'NumPad4', 'NumPad5', 'NumPad6')) {
        Select-KSection ([int]([string]$e.Key).Substring(([string]$e.Key).Length - 1) - 1); $e.Handled = $true
    }
})
$kWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    foreach ($x in $state.KSec) { $x.Grid.ItemsSource = $null; $x.Loaded = $false; $x.Conn = $null }   # ponovo se ucitava pri otvaranju
    $sender.Hide()
    Show-Home
})

$recXaml = Get-CerText 'xaml\rec.xaml'
