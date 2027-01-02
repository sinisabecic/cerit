# =====================================================================
#  NAVIGACIJA (3.36.0)
#  * 3.70.0: jedan prozor - Pocetna i moduli su stranice na istom mjestu (Show-CerMain), X zatvara aplikaciju; zajednicki
#    bocni meni lijevo (xaml\rail.xaml) sa poljem Pretrazi meni; kartice Pocetne iz istog spiska stavki.
#  * Polje pretrage kao na macOS-u (xaml\searchField.xaml); dok je aktivno, ostatak prozora je zatamnjen.
#  * Pretraga cijele aplikacije: polje na sredini trake (Launcher i svi moduli), precica Ctrl+K. Rezultati su grupisani po
#    modulu / sekciji: moduli i stavke, radnje, kontakti, korisnici Pantheona, pravila izvjestaja, problemi i rjesenja,
#    objekti, kupci. Podaci se ucitaju jednom (pri prvoj pretrazi), dalje se trazi u memoriji - dok se kuca nema upita na
#    bazu. Ident ili tekst: ponuda "Pretrazi artikle u bazi" (Operacije - Artikli) - upit tek na klik.
# =====================================================================

# ---------- moduli: naziv, ikona (kao na plocici), prozor, plocica u Launcheru, licenca ----------
# Otvaranje ide kroz plocicu (isti kod kao klik u Launcheru: licenca, server / baza, prvo ucitavanje).
$CerMods = @(
    @{ Key = 'Sesije';      Title = 'Sesije i odjava';     Glyph = 0xE716; Win = $sWin;  Tile = $mBtnSess;  On = [bool]$Perm.Sesije },
    @{ Key = 'Zalihe';      Title = 'Negativne zalihe';    Glyph = 0xE719; Win = $wWin;  Tile = $mBtnWh;    On = [bool]$Perm.Zalihe },
    @{ Key = 'Operacije';   Title = 'Operacije';           Glyph = 0xE90F; Win = $oWin;  Tile = $mBtnOps;   On = [bool]$Perm.Operacije },
    @{ Key = 'Sifarnici';   Title = 'Šifarnici';           Glyph = 0xE8F1; Win = $kWin;  Tile = $mBtnSif;   On = [bool]$Perm.Sifarnici },
    @{ Key = 'Kompanija';   Title = 'Kompanija';           Glyph = 0xE731; Win = $fWin;  Tile = $mBtnFirma; On = [bool]$Perm.Sifarnici },
    @{ Key = 'Problemi';    Title = 'Problemi i rješenja'; Glyph = 0xE82F; Win = $prWin; Tile = $mBtnPrb;   On = [bool]$AnyPerm },
    @{ Key = 'Kontakti';    Title = 'Kontakti';            Glyph = 0xE77B; Win = $ktWin; Tile = $mBtnKnt;   On = [bool]$AnyPerm },
    @{ Key = 'Mreza';       Title = 'Računari na mreži';   Glyph = 0xE968; Win = $ntWin; Tile = $mBtnNet;   On = [bool]$Perm.Sesije },      # 4.18.0
    @{ Key = 'Podesavanja'; Title = 'Podešavanja';         Glyph = 0xE713; Win = $pWin;  Tile = $mBtnSet;   On = [bool]$AnyPerm },
    @{ Key = 'SSMS';        Title = 'Pokreni SSMS';        Glyph = 0xE943; Win = $null;  Tile = $mBtnGo;    On = [bool]$Perm.SSMS }
)
function Get-CerMod([string]$key) { foreach ($m in $CerMods) { if ($m.Key -eq $key) { return $m } }; return $null }
function Get-CerModOfWin($win) { foreach ($m in $CerMods) { if ($null -ne $m.Win -and [object]::ReferenceEquals($m.Win, $win)) { return $m } }; return $null }
# ---------- 3.70.0: jedan prozor ----------
# Pocetna (Launcher) i moduli su i dalje posebni WPF prozori (kod modula ostaje isti), ali se ponasaju kao JEDAN prozor:
# vidljiv je uvijek samo jedan, na istom mjestu i iste velicine (i uvecan), sa istim bocnim menijem lijevo. Prelazak na
# drugu stranicu zatvara trenutni modul kao ranije dugme Pocetna (oslobadja podatke; Kompanija pita za nesacuvane
# izmjene), a Pocetna se samo sakrije. X (ili Alt+F4) na bilo kojoj stranici zatvara aplikaciju - kao X na Launcheru.
# Pokreni SSMS ostaje posebna aplikacija.
# 3.71.0 - PRAVI jedan prozor ([Izgled] JedanProzor = 1, podrazumijevano): prozor modula postaje dio prozora Pocetne
# (Win32 child, [WinChrome]::MakeChild) i prikazuje se desno od bocnog menija, preko sadrzaja Pocetne - nema vise prelaska
# sa prozora na prozor (traka zadataka, Alt+Tab, treptanje). Kod modula ostaje isti: IsVisible, zatvaranje (ciscenje),
# precice, dijalozi (vlasnik dijaloga je prozor Pocetne - Get-CerOwner) i pretraga u traci stranice rade kao do sada.
# JedanProzor = 0: kao 3.70 (svaki modul svoj prozor na istom mjestu). Ako prozor modula ne moze postati dio Pocetne,
# aplikacija se za tu sesiju vrati na nacin iz 3.70 (zapis u audit.log).
$CerMainWins = @(@($lnWin) + @($CerMods | Where-Object { $null -ne $_.Win } | ForEach-Object { $_.Win }))
$state.CerNavClosing = $false
$state.CerLeaveOk = $false
$state.OneWin = [bool]$OneWinStart
$state.CerPageWin = $null                                                    # trenutna stranica modula (jedan prozor)
$state.CerChild = @{}                                                        # id prozora modula -> HWND (child Pocetne)
$state.CerHostEl = $null                                                     # dio prozora Pocetne gdje je stranica
$state.CerShellTitle = [string]$lnWin.Title
function Test-CerMainWin($w) { foreach ($x in $CerMainWins) { if ([object]::ReferenceEquals($x, $w)) { return $true } }; return $false }
# trenutna stranica: vidljiv glavni prozor (aktivni ima prednost), osim $except (ciljne stranice)
function Get-CerCurMain($except) {
    if ($state.OneWin) {
        $pg = $state.CerPageWin
        if ($null -ne $pg -and $pg.IsVisible -and -not [object]::ReferenceEquals($pg, $except)) { return $pg }
        if ($null -ne $pg -and $pg.IsVisible) { return $null }                 # ciljna je vec prikazana
        if ($lnWin.IsVisible -and -not [object]::ReferenceEquals($lnWin, $except)) { return $lnWin }
        return $null
    }
    $vis = @($CerMainWins | Where-Object { $_.IsVisible -and -not [object]::ReferenceEquals($_, $except) })
    foreach ($w in $vis) { if ($w.IsActive) { return $w } }
    if ($vis.Count -gt 0) { return $vis[0] }
    return $null
}
# polozaj, velicina i uvecanje prelaze sa stranice na stranicu
function Copy-CerBounds($from, $to) {
    try {
        $max = ($from.WindowState -eq [System.Windows.WindowState]::Maximized)
        $r = $(if ($from.WindowState -ne [System.Windows.WindowState]::Normal) { $from.RestoreBounds } else { [System.Windows.Rect]::new($from.Left, $from.Top, $from.ActualWidth, $from.ActualHeight) })
        $to.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual
        if ($to.WindowState -ne [System.Windows.WindowState]::Normal) { $to.WindowState = [System.Windows.WindowState]::Normal }
        if (-not $r.IsEmpty -and $r.Width -ge 200 -and $r.Height -ge 200 -and -not [double]::IsInfinity($r.Left) -and -not [double]::IsNaN($r.Left)) {
            $to.Left = $r.Left; $to.Top = $r.Top; $to.Width = $r.Width; $to.Height = $r.Height
        }
        if ($max) { $to.WindowState = [System.Windows.WindowState]::Maximized }
    } catch { }
}
# moze li se napustiti trenutna stranica (Kompanija: nesacuvane izmjene); potvrda vazi do kraja tog prelaska
function Confirm-CerLeave($cur) {
    if ($state.CerLeaveOk -or $null -eq $cur) { return $true }
    if ([object]::ReferenceEquals($cur, $fWin) -and (Get-FChanges).Count -gt 0) {
        if (-not (Show-Confirm $fWin 'Nesačuvane izmjene' 'Ima izmjena koje nisu upisane u Pantheon. Preći na drugu stranicu bez upisa?' 'Pređi bez upisa' $true)) { return $false }
    }
    $state.CerLeaveOk = $true
    return $true
}
# ---------- 3.71.0: stranica modula kao dio prozora Pocetne ----------
# prozor modula -> child prozora Pocetne (jednom, prije prvog prikaza): bez okvira, trake zadataka i najmanje velicine
function Initialize-CerChild($w) {
    $id = Get-CerId $w
    if ($state.CerChild.ContainsKey($id)) { return $true }
    try {
        $lh = (New-Object System.Windows.Interop.WindowInteropHelper($lnWin)).Handle
        if ($lh -eq [IntPtr]::Zero) { return $false }
        $w.ShowInTaskbar = $false; $w.ShowActivated = $false
        $w.WindowStyle = [System.Windows.WindowStyle]::None
        $w.ResizeMode = [System.Windows.ResizeMode]::NoResize
        $w.WindowState = [System.Windows.WindowState]::Normal
        $w.SizeToContent = [System.Windows.SizeToContent]::Manual
        $w.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual
        $w.MinWidth = 0; $w.MinHeight = 0
        try { [System.Windows.Shell.WindowChrome]::SetWindowChrome($w, $null) } catch { }
        if ($w.Content -is [System.Windows.Controls.Border] -and [string]$w.Content.Tag -eq 'MacRoot') {
            $w.Content.BorderThickness = [System.Windows.Thickness]::new(0); $w.Content.Padding = [System.Windows.Thickness]::new(0)
        }
        $lb = Get-CerInnerNavOf $w
        if ($null -ne $lb) { [void](Hide-CerInnerNav $lb) }
        Hide-CerTitleHome $w
        $h = (New-Object System.Windows.Interop.WindowInteropHelper($w)).EnsureHandle()
        if (-not [WinChrome]::MakeChild($h, $lh)) { Write-AuditLog "JEDAN PROZOR: $($w.Title) ne moze postati dio Pocetne (SetParent)"; return $false }
        $state.CerChild[$id] = $h
        $w.Uid = 'CerPage'                                                    # 3.74.0: dugmad trake prate aktivnost Pocetne
        Set-WindowCaption $w                                                  # bez stakla, puna pozadina
        return $true
    } catch { Write-AuditLog "JEDAN PROZOR ($($w.Title)): $($_.Exception.Message) | $(Get-CerErrWhere $_)"; return $false }
}
# polozaj stranice: tacno preko dijela Pocetne desno od bocnog menija (pikseli; uz uvecanje prikaza i DPI)
function Update-CerChildPos($w) {
    if ($null -eq $w) { return }
    $h = $state.CerChild[(Get-CerId $w)]
    $el = $state.CerHostEl
    if ($null -eq $h -or $null -eq $el) { return }
    try {
        $src = [System.Windows.PresentationSource]::FromVisual($lnWin)
        if ($null -eq $src) { return }
        $m = $src.CompositionTarget.TransformToDevice
        $p0 = $el.TranslatePoint((New-Object System.Windows.Point(0, 0)), $lnWin)
        $p1 = $el.TranslatePoint((New-Object System.Windows.Point($el.ActualWidth, $el.ActualHeight)), $lnWin)
        [WinChrome]::PlaceChild($h, [int][Math]::Round($p0.X * $m.M11), [int][Math]::Round($p0.Y * $m.M22),
                                [int][Math]::Round(($p1.X - $p0.X) * $m.M11), [int][Math]::Round(($p1.Y - $p0.Y) * $m.M22))
    } catch { }
}
# zatvaranje stranice modula pri prelasku (ciscenje kao ranije dugme Pocetna; Show-Home tada ne radi nista)
function Close-CerPage($w) {
    $state.CerNavClosing = $true
    try { $w.Close() } catch { Write-AuditLog "NAVIGACIJA zatvaranje ($($w.Title)): $($_.Exception.Message)" } finally { $state.CerNavClosing = $false }
    if ($w.IsVisible) { $w.Hide() }
}
# tastatura na stranicu (precice modula, F5...) - fokus u prozor stranice; WPF vrati fokus na zadnji element u njemu
function Set-CerPageFocus($w) {
    $h = $state.CerChild[(Get-CerId $w)]
    if ($null -ne $h) { [WinChrome]::FocusHwnd($h) }
}
# naslov prozora (traka zadataka, Alt+Tab): Cer IT - naziv stranice
function Set-CerShellTitle($w) {
    $lnWin.Title = $(if ($null -ne $w -and $w.Title) { [string]$w.Title } else { $state.CerShellTitle })
}
# prikaz stranice u jednom prozoru (Show-CerMain); $false = ostaje se na trenutnoj (Kompanija: odbijen prelazak)
function Show-CerPage($target) {
    $pg = $state.CerPageWin
    if ($null -ne $pg -and -not $pg.IsVisible) { $pg = $null; $state.CerPageWin = $null }
    if ($lnWin.WindowState -eq [System.Windows.WindowState]::Minimized) { $lnWin.WindowState = [System.Windows.WindowState]::Normal }
    if ([object]::ReferenceEquals($target, $lnWin)) {
        if ($null -ne $pg) {
            if (-not (Confirm-CerLeave $pg)) { return $false }
            try { $state.CerPageWin = $null; Close-CerPage $pg } finally { $state.CerLeaveOk = $false }
        }
        if (-not $lnWin.IsVisible) { $lnWin.Show() }
        [void]$lnWin.Activate()
        Set-CerShellTitle $null
        Update-CerSideSel $lnWin
        if ($null -ne $pg -and $null -ne $lnHome) { Invoke-CerTransition $lnHome.Parent }           # 3.74.0: prelaz kao u Windows 11
        return $true
    }
    if ([object]::ReferenceEquals($target, $pg)) { [void]$lnWin.Activate(); Set-CerPageFocus $target; Update-CerSideSel $lnWin; return $true }
    if ($null -ne $pg -and -not (Confirm-CerLeave $pg)) { return $false }
    try {
        if (-not (Initialize-CerChild $target)) {
            $state.OneWin = $false                                            # rezerva: kao 3.70 do kraja sesije
            Show-Toast 'Stranica se ne može prikazati u istom prozoru - otvara se kao poseban prozor (detalji u audit.log).' 'err'
            return $null
        }
        Update-CerChildPos $target
        if (-not $target.IsVisible) { $target.Show() }
        Update-CerChildPos $target                                            # na vrh, ispred prethodne stranice
        Invoke-CerTransition $target.Content                                  # 3.74.0: prelaz kao u Windows 11 (Podesavanja - Animacije)
        Update-CerPageZoomGlyph
        $state.CerPageWin = $target
        if ($null -ne $pg) { Close-CerPage $pg }
        [void]$lnWin.Activate()
        Set-CerPageFocus $target
        Set-CerShellTitle $target
        Update-CerSideSel $lnWin
    }
    finally { $state.CerLeaveOk = $false }
    return $true
}
# prikaz stranice: ista mjesto i velicina kao trenutna, pa se trenutna zatvori (modul) ili sakrije (Pocetna)
function Show-CerMain($target) {
    if ($state.OneWin) {
        $r = Show-CerPage $target
        if ($null -ne $r) { return $r }                                       # $null: jedan prozor nije uspio - dalje kao 3.70
        if ($null -ne $state.CerPageWin -and $state.CerPageWin.IsVisible) { $state.CerLeaveOk = $true; Close-CerPage $state.CerPageWin; $state.CerLeaveOk = $false }
        $state.CerPageWin = $null
    }
    $cur = Get-CerCurMain $target
    if ($null -ne $cur -and -not (Confirm-CerLeave $cur)) { return $false }
    try {
        [void](Initialize-CerSide $target)
        if ($target.IsVisible) {
            if ($target.WindowState -eq [System.Windows.WindowState]::Minimized) { $target.WindowState = [System.Windows.WindowState]::Normal }
        } else {
            if ($null -ne $cur) { Copy-CerBounds $cur $target }
            elseif (-not [object]::ReferenceEquals($target, $lnWin)) { Set-ToolWindowSize $target }
            $target.Show()
        }
        [void]$target.Activate()
        foreach ($w in $CerMainWins) {
            if ([object]::ReferenceEquals($w, $target) -or -not $w.IsVisible) { continue }
            if ([object]::ReferenceEquals($w, $lnWin)) { $w.Hide(); continue }
            $state.CerNavClosing = $true
            try { $w.Close() } catch { Write-AuditLog "NAVIGACIJA zatvaranje ($($w.Title)): $($_.Exception.Message)" } finally { $state.CerNavClosing = $false }
            if ($w.IsVisible) { $w.Hide() }                                   # zatvaranje odbijeno - stranica se ipak skloni
        }
        Update-CerSideSel $target
    }
    finally { $state.CerLeaveOk = $false }
    return $true
}
# $true = modul je otvoren (SSMS: pokrenut). Otvaranje ide kroz plocicu (licenca, server / baza, prvo ucitavanje), a
# provjera napustanja trenutne stranice ide PRIJE nje (plocica poslije prikaza ucitava podatke).
function Open-CerModule([string]$key) {
    $m = Get-CerMod $key
    if ($null -eq $m -or -not $m.On) { return $false }
    if ($m.Key -ne 'Problemi' -and $m.Key -ne 'Kontakti' -and $m.Key -ne 'Mreza' -and $m.Key -ne 'Podesavanja' -and -not (Get-Pass)) {
        Show-Toast 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'
        return $false
    }
    if ($null -ne $m.Win -and -not $m.Win.IsVisible -and -not (Confirm-CerLeave (Get-CerCurMain $m.Win))) { return $false }
    try { $m.Tile.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
    finally { $state.CerLeaveOk = $false }
    return ($null -eq $m.Win -or $m.Win.IsVisible)
}

# ---------- pretraga: podaci ----------
$state.Gs = @{ Loaded = $false; Loading = $false; Cache = @{}; Rules = $null }
$state.GsCtxs = New-Object System.Collections.ArrayList
# mala slova, bez kvacica (c, c, s, z, dj), jedan razmak - kao ConvertTo-CerSearch, ali brze (regex)
function ConvertTo-CerFold([string]$s) {
    if (-not $s) { return '' }
    $t = [regex]::Replace($s.ToLowerInvariant().Replace([string][char]0x0111, 'dj').Normalize([Text.NormalizationForm]::FormD), '\p{Mn}+', '')
    return ([regex]::Replace($t, '\s+', ' ')).Trim()
}
function Join-CerParts($parts) { return ((@($parts | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })) -join '  ·  ') }
function New-CerGsItem([string]$g, [int]$glyph, [string]$title, [string]$sub, [string]$hay, [scriptblock]$act, $arg, [switch]$Folded) {
    $h = $(if ($Folded) { $hay } else { ConvertTo-CerFold "$title $hay" })
    return @{ G = $g; Glyph = $glyph; T = $title; S = $sub; H = $h; TF = (ConvertTo-CerFold $title); Act = $act; Arg = $arg }
}
# Sifarnici: sekcija se ucita bez poruka (isto kao Update-KData), da bude u pretrazi
function Import-CerKSecQuiet([int]$i) {
    $sec = $state.KSec[$i]
    if ($sec.Loaded) { return }
    $conn = Get-KConn
    if ($null -eq $conn) { return }
    $rd = $KRec[$sec.Def.Key]
    $prm = @{ '@key' = @{ Type = $(if ($rd.KeyInt) { [System.Data.SqlDbType]::Int } else { [System.Data.SqlDbType]::VarChar }); Size = 30; Value = $null } }
    if ($sec.Def.Key -eq 'Objekti') { $prm['@skl'] = (New-OXmlParam $StockWarehouses) }
    Invoke-OSql $conn $sec.Def.Sql $prm 'table' 180
    $dt = $state.ORes.Tables[0]
    $dt.Columns['Oznaci'].ReadOnly = $false
    Add-KPhoneKeys $dt                                                       # 3.47.0: telefoni i u pretrazi cijele aplikacije
    $sec.Conn = $conn; $sec.Loaded = $true
    $sec.Grid.ItemsSource = $dt.DefaultView
    if ($state.KCur -eq $i) { Update-KFilter }
}
# pravila izvjestaja: iz tabele u Operacijama (ako je ucitana) ili jednom iz baze
function Get-CerSearchRules([switch]$NoLoad) {
    if ($orGrid.ItemsSource -is [System.Data.DataView]) { return , $orGrid.ItemsSource.Table }
    if ($null -ne $state.Gs.Rules) { return , $state.Gs.Rules }
    if ($NoLoad) { return $null }
    $conn = Get-CerDbConn $orStatus
    if (-not $conn) { return $null }
    if ([int](Invoke-OSql $conn $sqlRepCheck @{} 'scalar' 30 -PassThru) -ne 1) { $state.Gs.Rules = New-Object System.Data.DataTable; return , $state.Gs.Rules }
    $ds = Invoke-OSql $conn $sqlRepLoad @{} 'table' 60 -PassThru
    if ($ds -isnot [System.Data.DataSet] -or $ds.Tables.Count -lt 2) { return $null }      # 3.70.0
    $state.Gs.Rules = $ds.Tables[1]
    return , $state.Gs.Rules
}
# jednom po sesiji (pri prvom fokusu na polje): kontakti, problemi, sifarnici, pravila izvjestaja
# ---------- upit u pozadini (3.41.2): krug + "Ucitavam..." u polju pretrage svih prozora, bez zavjese ----------
# Zavjesa "Ucitavam" (Show-OLoader) je za upite koje pokrene korisnik i blokira prozor dok traju; pozadinsko ucitavanje
# (podaci za pretragu, provjera nove verzije) se samo prikaze ovdje, a rad se nastavlja (upit korisnika ide odmah).
$state.BgStack = New-Object System.Collections.ArrayList
$state.BgSeq = 0
function Push-CerBg([string]$text, [string]$detail = '') {
    $state.BgSeq++
    $t = @{ Id = $state.BgSeq; Text = $text; Detail = $(if ($detail) { $detail } else { $text }) }
    [void]$state.BgStack.Add($t)
    Update-CerBgView
    return $t.Id
}
function Set-CerBgDetail($id, [string]$detail) {
    foreach ($t in $state.BgStack) { if ($t.Id -eq $id) { $t.Detail = $detail } }
    Update-CerBgView
}
function Pop-CerBg($id) {
    foreach ($t in @($state.BgStack)) { if ($t.Id -eq $id) { [void]$state.BgStack.Remove($t) } }
    Update-CerBgView
}
# 3.70.0: pozadinsko ucitavanje se vise NE prikazuje u polju pretrage (krug + "Ucitavam..." je zbunjivao, a ostajao je
# vidljiv kad spoljni upit ostane da ceka - popravljeno u Flush-UI). Rad u pozadini se i dalje vodi ($state.BgStack), a
# kad se kuca dok se podaci jos pripremaju, rezultati to kazu u jednom redu.
function Update-CerBgView {
    foreach ($c in @($state.GsCtxs)) {
        if ($null -eq $c.Busy) { continue }
        try { $c.Busy.Visibility = 'Collapsed'; Update-CerSearchPh $c } catch { }
    }
}
function Initialize-CerSearchData {
    $g = $state.Gs
    if ($g.Loaded -or $g.Loading -or -not $state.LoggedIn -or -not (Get-Pass)) { return }
    $g.Loading = $true
    $state.LoaderQuiet = $true                                               # bez zavjese "Ucitavam" preko prozora (ne blokira rad)
    $missed = $false
    $bgTok = Push-CerBg 'Učitavam...' 'Podaci za pretragu se učitavaju u pozadini'      # 3.41.2: vidi se u polju pretrage
    try {
        $steps = @(
            @{ On = [bool]$AnyPerm;           N = 'kontakti';                          Do = { if (-not $state.Knt.Loaded) { Import-KntData -NoMigrate } } },
            @{ On = [bool]$AnyPerm;           N = 'problemi i rješenja';               Do = { if (-not $state.Prb.Loaded) { Import-PrbData -NoMigrate } } },
            @{ On = [bool]$Perm.Sifarnici;    N = 'korisnici, objekti i kupci';        Do = { for ($i = 0; $i -lt [Math]::Min(3, $state.KSec.Count); $i++) { Import-CerKSecQuiet $i } } },      # 3.47.0: bez Kontakt osoba i SQL prijava
            @{ On = [bool]$Perm.Operacije;    N = 'izvještaji komercijalistima';       Do = { [void](Get-CerSearchRules) } },
            # 3.56.0: kontakt osobe i SQL prijave (Sifarnici) - greska (npr. bez prava na listu prijava) ne ponavlja ucitavanje
            @{ On = [bool]$Perm.Sifarnici;    N = 'kontakt osobe, SQL prijave, načini dostave';       Soft = $true; Do = { for ($i = 3; $i -lt [Math]::Min(6, $state.KSec.Count); $i++) { try { Import-CerKSecQuiet $i } catch { } } } }
        )
        $nOn = @($steps | Where-Object { $_.On }).Count; $k = 0
        foreach ($st in $steps) {
            if (-not $st.On) { continue }
            $k++
            Set-CerBgDetail $bgTok "Podaci za pretragu se učitavaju u pozadini ($k od $nOn): $($st.N)"
            if ($state.OSqlBusy) { $missed = $true; continue }                 # modul upravo cita bazu: sljedeci put
            try { & $st.Do } catch { if (-not $st.Soft) { $missed = $true } }
            if ($null -ne $state.GsCur -and $state.GsCur.Pop.IsOpen) { Update-CerSearch $state.GsCur -Keep }      # rezultati rastu dok se ucitava
        }
        $g.Loaded = -not $missed
    }
    finally { $state.LoaderQuiet = $false; $g.Loading = $false; Pop-CerBg $bgTok }
    if ($null -ne $state.GsCur -and $state.GsCur.Tb.IsKeyboardFocused -and $state.GsCur.Tb.Text.Trim()) { Update-CerSearch $state.GsCur -Keep }
}
# Izvor iz tabele (brzo i za hiljade redova): tekst za trazenje svih redova je jedan string - "\x02<red>\x01<tekst>" -
# kvacice se skidaju jednom za cijeli string, a trazi se jednim regexom; stavka rezultata se pravi tek za pronadjeni red.
# Pravi se ponovo kad se tabela promijeni (nova tabela ili drugi broj redova), a male tabele (kontakti, problemi - izmjene
# u istoj tabeli) pri svakoj novoj pretrazi.
function ConvertTo-CerFoldRaw([string]$s) { return [regex]::Replace($s.ToLowerInvariant().Replace([string][char]0x0111, 'dj').Normalize([Text.NormalizationForm]::FormD), '\p{Mn}+', '') }
function Get-CerGsSource([string]$key, $table, [string[]]$cols, [scriptblock]$make, [switch]$Small) {
    if ($null -eq $table) { return $null }
    $c = $state.Gs.Cache[$key]
    $n = $table.Rows.Count
    if ($null -ne $c -and [object]::ReferenceEquals($c.Ref, $table) -and $c.N -eq $n -and -not ($Small -and $c.Ses -ne $state.GsSes)) { return $c.Src }
    $use = @($cols | Where-Object { $table.Columns.Contains($_) })
    $rows = $table.Select()
    $sb = New-Object System.Text.StringBuilder ([Math]::Max(256, $rows.Length * 80))
    for ($i = 0; $i -lt $rows.Length; $i++) {
        $r = $rows[$i]
        [void]$sb.Append([char]2).Append($i).Append([char]1)
        foreach ($cn in $use) { [void]$sb.Append([string]$r[$cn]).Append(' ') }
    }
    $src = @{ Key = $key; Blob = (ConvertTo-CerFoldRaw $sb.ToString()); Rows = $rows; Make = $make }
    $state.Gs.Cache[$key] = @{ Ref = $table; N = $n; Src = $src; Ses = $state.GsSes }
    return $src
}
function Get-CerKSecTable([int]$i) {
    if ($null -eq $state.KSec -or $i -ge $state.KSec.Count) { return $null }
    $v = $state.KSec[$i].Grid.ItemsSource
    if ($v -is [System.Data.DataView]) { return , $v.Table }
    return $null
}

# ---------- pretraga: stalne stavke (moduli, stavke modula, radnje) ----------
function Get-CerGsStatic {
    if ($null -ne $state.Gs.Static) { return , $state.Gs.Static }
    $list = New-Object System.Collections.ArrayList
    $goMod = { param($a) [void](Open-CerModule $a.Mod) }
    $goSec = { param($a) if (Open-CerModule $a.Mod) { & $a.Go } }
    foreach ($m in $CerMods) {
        if (-not $m.On) { continue }
        [void]$list.Add((New-CerGsItem 'mod' $m.Glyph $m.Title 'Modul' "modul $($m.Key)" $goMod @{ Mod = $m.Key }))
    }
    $secs = @(
        @{ Mod = 'Operacije'; T = 'Artikli'; G = 0xE7BF; K = 'artikli ident webshop atena zakljucavanje brend izmjena'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'A')) } },
        @{ Mod = 'Operacije'; T = 'Slike artikala'; G = 0xEB9F; K = 'slike fotografije'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'P')) } },
        @{ Mod = 'Operacije'; T = 'Dokumenti'; G = 0xE8A5; K = 'dokumenti racuni fakture nosilac troska kupac'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'D')) } },
        @{ Mod = 'Operacije'; T = 'Narudžbenice'; G = 0xE7BF; K = 'narudzbe narudzbenice'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'O')) } },
        @{ Mod = 'Operacije'; T = 'Izvještaji komercijalistima'; G = 0xE9F9; K = 'izvjestaji komercijalisti mejl excel pravila slanje'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'R')) } },
        @{ Mod = 'Operacije'; T = 'Cijene i akcije'; G = 0xE8C7; K = 'cijene akcije nivelacija popust outlet'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'C')) } },
        @{ Mod = 'Operacije'; T = 'Logovi Pantheona'; G = 0xE81C; K = 'logovi log dnevnik ko je mijenjao izmjene brisanje istorija undo prijave ispisi korisnik'; Go = { Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'L')) } },
        @{ Mod = 'Sifarnici'; T = 'Korisnici Pantheona'; G = 0xE716; K = 'korisnici sifarnik operater'; Go = { Select-KSection 0 } },
        @{ Mod = 'Sifarnici'; T = 'Objekti'; G = 0xE80F; K = 'objekti skladista sifarnik'; Go = { Select-KSection 1 } },
        @{ Mod = 'Sifarnici'; T = 'Kupci'; G = 0xE716; K = 'kupci subjekti sifarnik'; Go = { Select-KSection 2 } },
        @{ Mod = 'Sifarnici'; T = 'Kontakt osobe'; G = 0xE77B; K = 'kontakt osobe subjekata telefon email sifarnik'; Go = { Select-KSection 3 } },
        @{ Mod = 'Sifarnici'; T = 'SQL prijave'; G = 0xE72E; K = 'sql prijave login lozinka uloge server sysadmin naziv prijave'; Go = { Select-KSection 4 } },
        @{ Mod = 'Sifarnici'; T = 'Načini dostave'; G = 0xE7C0; K = 'nacini dostave dostava isporuka transport prevoz sifarnik'; Go = { Select-KSection 5 } },
        @{ Mod = 'Sesije'; T = 'Sesije'; G = 0xE716; K = 'sesije odjava korisnika kill licenca'; Go = { $sTabs.SelectedIndex = 0 } },
        @{ Mod = 'Sesije'; T = 'Automatska odjava (Pantheon)'; G = 0xE916; K = 'automatska odjava'; Go = { $sTabs.SelectedIndex = 1 } },
        @{ Mod = 'Sesije'; T = 'Serverske odjave danas'; G = 0xE81C; K = 'serverske odjave job'; Go = { $sTabs.SelectedIndex = 2 } },
        @{ Mod = 'Kompanija'; T = 'Osnovni podaci kompanije'; G = 0xE70F; K = 'kompanija firma pib adresa'; Go = { $fNav.SelectedIndex = 1 } },
        @{ Mod = 'Kompanija'; T = 'Zaglavlje ispisa'; G = 0xE749; K = 'zaglavlje ispisa memorandum logo'; Go = { $fNav.SelectedIndex = 2 } },
        @{ Mod = 'Kompanija'; T = 'Oblici ispisa'; G = 0xE8A5; K = 'oblici ispisa stampa'; Go = { $fNav.SelectedIndex = 3 } },
        @{ Mod = 'Podesavanja'; T = 'Izgled tabela (Excel i PDF)'; G = 0xE80A; K = 'izgled tabela boje excel pdf zaglavlje tema redovi linije'; Go = { Invoke-Later $pWin { try { $pWin.FindName('CardTblP').BringIntoView() } catch { } } } },
        @{ Mod = 'Podesavanja'; T = 'Vremenska prognoza'; G = 0xE80F; K = 'vrijeme vremenska prognoza pocetna grad mjesto widget'; Go = { Invoke-Later $pWin { try { $pWin.FindName('CardHomeP').BringIntoView() } catch { } } } },
        @{ Mod = 'Podesavanja'; T = 'Da li ste znali? (zanimljivosti)'; G = 0xE82F; K = 'zanimljivosti trivija da li ste znali pocetna kartica wikipedia dopuna teme'; Go = { Invoke-Later $pWin { try { $pWin.FindName('CardFactP').BringIntoView() } catch { } } } },
        @{ Mod = 'Podesavanja'; T = 'Privremeni fajlovi'; G = 0xE74D; K = 'privremeni fajlovi pregledi temp brisanje'; Go = { Invoke-Later $pWin { try { $pWin.FindName('CardTempP').BringIntoView() } catch { } } } },
        @{ Mod = 'Podesavanja'; T = 'Izgled (tema, boja, font)'; G = 0xE790; K = 'izgled tema boja font velicina prikaza tamna svijetla vrh prozora traka naslov maska'; Go = { } }
    )
    foreach ($x in $secs) {
        $m = Get-CerMod $x.Mod
        if ($null -eq $m -or -not $m.On) { continue }
        [void]$list.Add((New-CerGsItem 'mod' $x.G $x.T $m.Title "$($x.K) $($m.Title)" $goSec @{ Mod = $x.Mod; Go = $x.Go }))
    }
    [void]$list.Add((New-CerGsItem 'act' 0xE74D 'Obriši privremene fajlove' 'Pregledi priloga i izvještaja (Excel, PDF, HTML)' 'obrisi privremene fajlove pregledi temp ocisti' { param($a) [void](Invoke-CerTempClear $null) } $null))
    [void]$list.Add((New-CerGsItem 'act' 0xE706 'Promijeni temu (svijetla / tamna)' 'Izgled' 'tema tamna svijetla dark light izgled' { param($a) Switch-AppTheme } $null))
    [void]$list.Add((New-CerGsItem 'act' 0xE895 'Provjeri ažuriranja' "Cer IT $AppVersion" 'azuriranje nova verzija update' { param($a) Invoke-UpdCheck -Manual } $null))
    [void]$list.Add((New-CerGsItem 'act' 0xE7E8 'Odjava' 'Zatvara module i vraća na prijavu' 'odjava odjavi se logout' { param($a) Invoke-Logout } $null))
    if ($Perm.SSMS) {                                                       # 3.56.0
        [void]$list.Add((New-CerGsItem 'act' 0xE943 'Ručni SQL upit' 'Samo čitanje - rezultat u novom prozoru (i prekidač SQL u pretrazi)' 'rucni sql upit select query baza tabela izvuci podatke' { param($a) Show-CerSqlRun '' } $null))
    }
    $state.Gs.Static = $list
    return , $list
}

# ---------- pretraga: otvaranje rezultata ----------
function Select-CerGridRow($grid, [string]$col, $val) {
    try { $grid.UpdateLayout() } catch { }
    foreach ($it in $grid.Items) {
        if ($it -is [System.Data.DataRowView] -and ([string]$it.Row[$col]).Trim() -eq ([string]$val).Trim()) {
            $grid.SelectedItem = $it
            try { $grid.ScrollIntoView($it) } catch { }
            [void]$grid.Focus()
            return $true
        }
    }
    return $false
}
function Open-CerKntSearch([string]$q, $id = $null) {
    if (-not (Open-CerModule 'Kontakti')) { return }
    $k = $state.Knt
    $k.Busy = $true
    try { $ktTxtSearch.Text = $q; foreach ($c in @($ktCmbSector, $ktCmbDept, $ktCmbRole, $ktCmbStatus)) { $c.SelectedIndex = 0 } } finally { $k.Busy = $false }
    Update-KntFilter
    if ($null -ne $id) { [void](Select-CerGridRow $ktGrid 'Id' $id) }
}
function Open-CerPrbSearch([string]$q, $id = $null) {
    if (-not (Open-CerModule 'Problemi')) { return }
    $p = $state.Prb
    $p.Busy = $true
    try { $prTxtSearch.Text = $q; $prCmbArea.SelectedIndex = 0; $prCmbStatus.SelectedIndex = 0; $prCmbFlag.SelectedIndex = 0 } finally { $p.Busy = $false }
    Update-PrbFilter
    if ($null -ne $id) { [void](Select-CerGridRow $prGrid 'Id' $id) }
}
function Open-CerKSecSearch([int]$i, [string]$q, [string]$col = '', $val = $null) {
    if (-not (Open-CerModule 'Sifarnici')) { return }
    Select-KSection $i
    $state.KBusy = $true
    try { $kSearch.Text = $q; $kActive.SelectedIndex = 0 } finally { $state.KBusy = $false }
    Update-KFilter
    if ($col -and $null -ne $val) { [void](Select-CerGridRow $state.KSec[$i].Grid $col $val) }
}
function Open-CerRule($id) {
    if (-not (Open-CerModule 'Operacije')) { return }
    if (-not $state.ORepLoaded) { Update-ORep }
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'R'))
    [void](Select-CerGridRow $orGrid 'Id' $id)
}
function Open-CerArtikli([string]$q, [switch]$Ident) {
    if (-not (Open-CerModule 'Operacije')) { return }
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'A'))
    Clear-OFilters 1
    if ($Ident) { $oaIds.Text = $q } else { $oaSearch.Text = $q }
    Update-OArt
}
# Broj dokumenta za pretragu -> oblik koji razumije polje "Brojevi dokumenata" (Get-OKeyParams), ili $null:
#   tacan broj:  26-991C-8 / 26-991C-000008 (acKeyView, broj se dopuni nulama), 26991C0000008 / 26991C000008 (acKey)
#   obrazac (%): 26-991C% (sve godine 26, vrste 991C), 26-99% (vrste koje pocinju sa 99), 26-991C-12%, 26991C%
#   godina-vrsta bez broja: 26-991C ili 26-991C- -> 26-991C% (kucanje ne mora do kraja broja)
function ConvertTo-CerDocQuery([string]$s) {
    $v = $s.Trim().ToUpperInvariant()
    if ($v -match '^(\d{2}-[0-9A-Z]{4})-?$') { return $Matches[1] + '%' }
    if ($v.Contains('%')) {
        if ($v -match '^\d{2}-[0-9A-Z]{1,4}%$' -or $v -match '^\d{2}-[0-9A-Z]{4}-\d{0,6}%$' -or $v -match '^\d{2}[0-9A-Z]{4}\d{0,7}%$') { return $v }
        return $null
    }
    if ($null -ne (ConvertTo-OKey $v)) { return $v }
    return $null
}
# Operacije - Dokumenti (ili Narudzbenice): ostali filteri se ociste, trazi se samo po broju; prvi pronadjeni red je oznacen
function Open-CerDokument([string[]]$nums, [switch]$Narudzba) {
    if (-not (Open-CerModule 'Operacije')) { return }
    $pg = $(if ($Narudzba) { 'O' } else { 'D' })
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, $pg))
    if ($Narudzba) { Clear-OFilters 3; $ooKeys.Text = ($nums -join "`r`n"); Update-OOrd; $g = $ooGrid }
    else { Clear-OFilters 2; $odKeys.Text = ($nums -join "`r`n"); Update-ODoc; $g = $odGrid }
    if ($g.Items.Count -gt 0) {
        try { $g.UpdateLayout(); $g.SelectedIndex = 0; $g.ScrollIntoView($g.Items[0]); [void]$g.Focus() } catch { }
    }
}

# ---------- 3.56.0: otvaranje rezultata iz baze (artikal, dokument, narudzbenica) - prozor iznad prozora u kome je pretraga ----------
function Get-CerGsConn {
    if (-not $state.LoggedIn) { return $null }
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db -or -not $pass) { return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}
function Get-CerGsOwner {
    $c = $state.GsCur
    if ($null -ne $c -and $null -ne $c.Win -and $c.Win.IsVisible) { return $c.Win }
    foreach ($m in $CerMods) { if ($null -ne $m.Win -and $m.Win.IsVisible -and (Test-CerWinActive $m.Win)) { return $m.Win } }
    if ($lnWin.IsVisible) { return $lnWin }
    foreach ($m in $CerMods) { if ($null -ne $m.Win -and $m.Win.IsVisible) { return $m.Win } }
    return $lnWin
}
function Open-CerGsArticle([string]$ident) {
    $conn = Get-CerGsConn
    if ($null -eq $conn) { Show-Toast 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    Show-OArticle $ident 'D' $conn (Get-CerGsOwner)
}
function Open-CerGsDoc([string]$kind, [string]$key) {
    $conn = Get-CerGsConn
    if ($null -eq $conn) { Show-Toast 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    Show-ODocument $kind $key $conn (Get-CerGsOwner)
}

# ---------- pretraga: trazenje ----------
# 3.56.0: l* = rezultati iz baze (artikli, dokumenti, narudzbenice; traze se u pozadini dok se kuca), doc / art = ponuda
# pretrage u modulu Operacije; kos = kontakt osobe (Pantheon), sqp = SQL prijave
$GsGroups = [ordered]@{
    'mod'  = @{ T = 'Moduli';                           Max = 5 }
    'act'  = @{ T = 'Radnje';                           Max = 3 }
    'lart' = @{ T = 'Artikli';                          Max = 6; More = { param($q) Open-CerArtikli $q }; MoreT = 'Prikaži sve u Operacije - Artikli' }
    'ldoc' = @{ T = 'Dokumenti';                        Max = 5 }
    'lord' = @{ T = 'Narudžbenice';                     Max = 5 }
    'knt'  = @{ T = 'Kontakti';                         Max = 6; More = { param($q) Open-CerKntSearch $q } }
    'kos'  = @{ T = 'Kontakt osobe (Pantheon)';         Max = 5; More = { param($q) Open-CerKSecSearch 3 $q } }
    'usr'  = @{ T = 'Korisnici Pantheona';              Max = 5; More = { param($q) Open-CerKSecSearch 0 $q } }
    'sqp'  = @{ T = 'SQL prijave';                      Max = 5; More = { param($q) Open-CerKSecSearch 4 $q } }
    'kup'  = @{ T = 'Kupci';                            Max = 5; More = { param($q) Open-CerKSecSearch 2 $q } }
    'obj'  = @{ T = 'Objekti';                          Max = 5; More = { param($q) Open-CerKSecSearch 1 $q } }
    'rep'  = @{ T = 'Izvještaji komercijalistima';      Max = 6 }
    'prb'  = @{ T = 'Problemi i rješenja';              Max = 5; More = { param($q) Open-CerPrbSearch $q } }
    'doc'  = @{ T = 'Pretraga u Operacijama';           Max = 2 }
    'art'  = @{ T = 'Artikli - pretraga u Operacijama'; Max = 3 }
}
# vrste pretrage (cipovi ispod polja, kao u Postmanu); Tab / Shift+Tab u polju = sljedeca / prethodna
$GsScopes = @(
    @{ K = 'all'; T = 'Sve';             G = @();               On = $true },
    @{ K = 'doc'; T = 'Dokumenti';       G = @('ldoc', 'doc');  On = [bool]$Perm.Operacije },
    @{ K = 'ord'; T = 'Narudžbenice';    G = @('lord', 'doc');  On = [bool]$Perm.Operacije },
    @{ K = 'art'; T = 'Artikli';         G = @('lart', 'art');  On = [bool]$Perm.Operacije },
    @{ K = 'kup'; T = 'Kupci';           G = @('kup');          On = [bool]$Perm.Sifarnici },
    @{ K = 'knt'; T = 'Kontakti';        G = @('knt', 'kos');   On = [bool]$AnyPerm },
    @{ K = 'usr'; T = 'Korisnici';       G = @('usr');          On = [bool]$Perm.Sifarnici },
    @{ K = 'sqp'; T = 'SQL prijave';     G = @('sqp');          On = [bool]$Perm.Sifarnici },
    @{ K = 'obj'; T = 'Objekti';         G = @('obj');          On = [bool]$Perm.Sifarnici },
    @{ K = 'rep'; T = 'Izvještaji';      G = @('rep');          On = [bool]$Perm.Operacije },
    @{ K = 'prb'; T = 'Problemi';        G = @('prb');          On = [bool]$AnyPerm },
    @{ K = 'mod'; T = 'Moduli i radnje'; G = @('mod', 'act');   On = $true }
)
function Get-CerGsScope([string]$k) { foreach ($s in $GsScopes) { if ($s.K -eq $k) { return $s } }; return $GsScopes[0] }
function Test-CerGsInScope([string]$scope, [string]$g) {
    if (-not $scope -or $scope -eq 'all') { return $true }
    return ((Get-CerGsScope $scope).G -contains $g)
}
function Get-CerGsAll {
    $tabs = New-Object System.Collections.ArrayList
    if ($AnyPerm) {
        [void]$tabs.Add((Get-CerGsSource 'knt' $state.Knt.Table @('_Trazi') {
            param($r)
            $nm = ([string]$r['Ime']).Trim(); if (-not $nm) { return $null }
            $sub = Join-CerParts @([string]$r['Funkcija'], [string]$r['Odjeljenje'], (Format-CerPhone ([string]$r['Mobilni'])), [string]$r['Email'])
            New-CerGsItem 'knt' 0xE77B $nm $sub '' { param($a) Open-CerKntSearch $a.Name $a.Id } @{ Id = [int]$r['Id']; Name = $nm } -Folded
        } -Small))
        [void]$tabs.Add((Get-CerGsSource 'prb' $state.Prb.Table @('_Trazi') {
            param($r)
            $t = (([string]$r['Problem']) -split "`r?`n")[0].Trim(); if ($t.Length -gt 90) { $t = $t.Substring(0, 89) + '…' }
            if (-not $t) { $t = "Problem #$($r['Id'])" }
            New-CerGsItem 'prb' 0xE82F $t (Join-CerParts @("#$($r['Id'])", [string]$r['Oblast'], [string]$r['Status'])) '' { param($a) Open-CerPrbSearch '' $a } ([int]$r['Id']) -Folded
        } -Small))
    }
    if ($Perm.Sifarnici) {
        [void]$tabs.Add((Get-CerGsSource 'usr' (Get-CerKSecTable 0) @('Trazi', 'ImePrezime') {
            param($r)
            $nm = ([string]$r['ImePrezime']).Trim(); $un = ([string]$r['KorisnickoIme']).Trim()
            if (-not $nm) { $nm = $un }; if (-not $nm) { return $null }
            $kod = ([string]$r['KodOperatera']).Trim()
            New-CerGsItem 'usr' 0xE77B $nm (Join-CerParts @($un, $(if ($kod) { "kod $kod" }), [string]$r['Odjeljenje'], [string]$r['Funkcija'])) '' { param($a) Open-CerKSecSearch 0 $a.Q 'Id' $a.Id } @{ Id = $r['Id']; Q = $un } -Folded
        }))
        [void]$tabs.Add((Get-CerGsSource 'obj' (Get-CerKSecTable 1) @('Trazi') {
            param($r)
            $sf = ([string]$r['Sifra']).Trim(); if (-not $sf) { return $null }
            $nz = ([string]$r['Naziv']).Trim()
            New-CerGsItem 'obj' 0xE80F $(if ($nz -and $nz -ne $sf) { "$sf - $nz" } else { $sf }) (Join-CerParts @([string]$r['Adresa'], [string]$r['Telefon'])) '' { param($a) Open-CerKSecSearch 1 $a 'Sifra' $a } $sf -Folded
        }))
        [void]$tabs.Add((Get-CerGsSource 'kup' (Get-CerKSecTable 2) @('Trazi') {
            param($r)
            $sf = ([string]$r['Sifra']).Trim(); if (-not $sf) { return $null }
            $nz = ([string]$r['Naziv']).Trim(); if (-not $nz) { $nz = $sf }
            $pib = ([string]$r['PIB']).Trim()
            New-CerGsItem 'kup' 0xE716 $nz (Join-CerParts @($sf, $(if ($pib) { "PIB $pib" }), [string]$r['Adresa'])) '' { param($a) Open-CerKSecSearch 2 $a 'Sifra' $a } $sf -Folded
        }))
        # 3.56.0: kontakt osobe subjekata i SQL prijave
        [void]$tabs.Add((Get-CerGsSource 'kos' (Get-CerKSecTable 3) @('Trazi') {
            param($r)
            $nm = ([string]$r['ImePrezime']).Trim()
            if (-not $nm) { $nm = ((([string]$r['Ime']).Trim()) + ' ' + (([string]$r['Prezime']).Trim())).Trim() }
            if (-not $nm) { return $null }
            $pr = ([string]$r['Prijava']).Trim()
            $sub = Join-CerParts @(([string]$r['NazivSubjekta']).Trim(), [string]$r['Funkcija'], (Format-CerPhone ([string]$r['Telefon'])), [string]$r['Email'], $(if ($pr) { "prijava $pr" }))
            New-CerGsItem 'kos' 0xE77B $nm $sub '' { param($a) Open-CerKSecSearch 3 ([string]$a.Q) 'Id' $a.Id } @{ Id = $r['Id']; Q = $nm } -Folded
        }))
        [void]$tabs.Add((Get-CerGsSource 'sqp' (Get-CerKSecTable 4) @('Trazi', 'Login') {
            param($r)
            $lg = ([string]$r['Login']).Trim(); if (-not $lg) { return $null }
            $pk = ([string]$r['PantheonKorisnik']).Trim(); $ev = ([string]$r['Evidencija']).Trim(); $ul = ([string]$r['Uloge']).Trim()
            $sub = Join-CerParts @([string]$r['Tip'], $(if ([string]$r['Aktivan'] -eq 'NE') { 'isključena' }), $(if ([string]$r['Sysadmin'] -eq 'DA') { 'sysadmin' }),
                                   $(if ($ul) { "uloge: $ul" }), $(if ($pk) { "Pantheon: $pk" } elseif ($ev) { $ev }))
            New-CerGsItem 'sqp' 0xE72E $lg $sub '' { param($a) Open-CerKSecSearch 4 ([string]$a) 'Login' $a } $lg -Folded
        }))
    }
    if ($Perm.Operacije) {
        $rt = Get-CerSearchRules -NoLoad
        if ($null -ne $rt -and $rt.Columns.Contains('Naziv')) {
            [void]$tabs.Add((Get-CerGsSource 'rep' $rt @('Naziv', 'TipNaziv', 'Primaoci', 'Klasifikacije', 'Prefiks') {
                param($r)
                $nm = ([string]$r['Naziv']).Trim(); if (-not $nm) { return $null }
                $tip = $(if ($r.Table.Columns.Contains('TipNaziv')) { [string]$r['TipNaziv'] } else { '' })
                $to = ([string]$r['Primaoci']).Trim() -replace '\s*;\s*', ', '
                if ($to.Length -gt 70) { $to = $to.Substring(0, 69) + '…' }
                New-CerGsItem 'rep' 0xE9F9 $nm (Join-CerParts @($tip, $to)) '' { param($a) Open-CerRule $a } $r['Id'] -Folded
            }))
        }
    }
    return @{ Static = (Get-CerGsStatic); Tables = $tabs }
}
# rezultat: lista grupa @{ Key; Title; Items; Total; MoreAct; MoreT }; $scope = vrsta pretrage (cip)
function Find-CerSearch([string]$q, [string]$scope = 'all') {
    if (-not $scope) { $scope = 'all' }
    $fq = ConvertTo-CerFold $q
    $toks = @($fq -split ' ' | Where-Object { $_ })
    $out = New-Object System.Collections.ArrayList
    if ($toks.Count -eq 0) { return , $out }
    $hits = @{}; $tot = @{}
    $score = {
        param($tf)
        if ($tf.StartsWith($fq)) { return 0 }
        if ($tf.StartsWith($toks[0]) -or $tf.IndexOf(' ' + $toks[0], [StringComparison]::Ordinal) -ge 0) { return 1 }
        if ($tf.IndexOf($toks[0], [StringComparison]::Ordinal) -ge 0) { return 2 }
        return 3
    }
    $all = Get-CerGsAll
    foreach ($it in $all.Static) {
        if (-not (Test-CerGsInScope $scope $it.G)) { continue }
        $h = $it.H; $ok = $true
        foreach ($t in $toks) { if ($h.IndexOf($t, [StringComparison]::Ordinal) -lt 0) { $ok = $false; break } }
        if (-not $ok) { continue }
        if (-not $hits.ContainsKey($it.G)) { $hits[$it.G] = New-Object System.Collections.ArrayList }
        [void]$hits[$it.G].Add(@{ It = $it; Sc = (& $score $it.TF) })
    }
    # tabele: svi tokeni u istom redu (regex sa lookahead-ima), stavke za najvise 200 pronadjenih redova po izvoru
    $look = -join @($toks | ForEach-Object { '(?=[^\x02]*' + [regex]::Escape($_) + ')' })
    # 3.46.0: broj telefona u bilo kom zapisu - red odgovara i pretrazi sa jezgrom broja (Get-CerPhoneQuery)
    $pq = Get-CerPhoneQuery $q
    if ($pq) {
        $ptoks = @((ConvertTo-CerFold $pq) -split ' ' | Where-Object { $_ })
        if ($ptoks.Count) { $look = '(?:' + $look + '|' + (-join @($ptoks | ForEach-Object { '(?=[^\x02]*' + [regex]::Escape($_) + ')' })) + ')' }
    }
    $rx = New-Object System.Text.RegularExpressions.Regex (('\x02(\d+)\x01' + $look), [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
    foreach ($src in $all.Tables) {
        if ($null -eq $src) { continue }
        if (-not (Test-CerGsInScope $scope $src.Key)) { continue }
        $ms = $rx.Matches($src.Blob)
        if ($ms.Count -eq 0) { continue }
        if (-not $hits.ContainsKey($src.Key)) { $hits[$src.Key] = New-Object System.Collections.ArrayList }
        $tot[$src.Key] = [int]$tot[$src.Key] + $ms.Count
        $n = 0
        foreach ($m in $ms) {
            $it = & $src.Make $src.Rows[[int]$m.Groups[1].Value]
            if ($null -eq $it) { continue }
            [void]$hits[$src.Key].Add(@{ It = $it; Sc = (& $score $it.TF) })
            if (++$n -ge 200) { break }
        }
    }
    # 3.56.0: rezultati iz baze koji su stigli za ovu pretragu (artikli, dokumenti, narudzbenice)
    $db = Get-CerGsDbHits $q $scope
    foreach ($k in $db.Keys) { $hits[$k] = $db[$k].Items; $tot[$k] = $db[$k].Total }
    # dokumenti: jedan ili vise brojeva (acKeyView ili acKey, i obrasci sa %) - ponuda pretrage u Dokumentima i Narudzbenicama
    # (upit tek na klik). Tacan broj sa crticama (ili vise brojeva) nije ident - tada nema ponude za artikle; obrazac
    # (26-991C%) i kljuc bez crtica mogu biti i ident artikla, pa se nude i dokumenti i artikli.
    $docOnly = $false
    $gsDb = ($Perm.Operacije -and $state.GsCfg.Baza)                   # Podesavanja - Pretraga: ponuda pretrage u bazi
    if ($gsDb -and $scope -in @('all', 'doc', 'ord')) {
        $nl = Get-OList $q
        $nums = @($nl | ForEach-Object { ConvertTo-CerDocQuery ([string]$_) })
        if ($nums.Count -ge 1 -and $nums.Count -le 50 -and @($nums | Where-Object { $null -eq $_ }).Count -eq 0) {
            $one = ($nums.Count -eq 1)
            $pat = (@($nums | Where-Object { $_.Contains('%') }).Count -gt 0)
            $many = (-not $one -or $pat)
            $nm = $nums.Count % 100
            $lbl = $(if ($nums.Count -le 3) { $nums -join ', ' } else { "$($nums.Count) $(if ($nm % 10 -ge 2 -and $nm % 10 -le 4 -and ($nm -lt 12 -or $nm -gt 14)) { 'broja' } else { 'brojeva' }) (" + ((@($nums | Select-Object -First 2)) -join ', ') + ', ...)' })
            $doc = New-Object System.Collections.ArrayList
            if ($scope -ne 'ord') { [void]$doc.Add(@{ It = (New-CerGsItem 'doc' 0xE8A5 "Pretraži $(if ($many) { 'dokumente' } else { 'dokument' }) u Operacijama: $lbl" 'Operacije  ·  Dokumenti' '' { param($a) Open-CerDokument $a } $nums); Sc = 0 }) }
            if ($scope -ne 'doc') { [void]$doc.Add(@{ It = (New-CerGsItem 'doc' 0xE7BF "Pretraži $(if ($many) { 'narudžbenice' } else { 'narudžbenicu' }) u Operacijama: $lbl" 'Operacije  ·  Narudžbenice' '' { param($a) Open-CerDokument $a -Narudzba } $nums); Sc = 1 }) }
            $hits['doc'] = $doc
            $docOnly = (-not $pat -and ($nums.Count -gt 1 -or $q.Contains('-')))
        }
    }
    # 3.60.0: vrsta Dokumenti / Narudzbenice i ident(i): svi dokumenti (narudzbenice) sa tim artiklom u Operacijama, bilo kad
    $docIds = $null
    if ($gsDb -and $scope -in @('doc', 'ord') -and -not $hits.ContainsKey('doc')) {
        $docIds = Get-CerGsDocIdents $q
        if ($null -ne $docIds) {
            $il = $(if ($docIds.Count -le 3) { $docIds -join ', ' } else { "$($docIds.Count) ID-eva (" + ((@($docIds | Select-Object -First 2)) -join ', ') + ', ...)' })
            $w = $(if ($docIds.Count -eq 1) { 'artiklom' } else { 'artiklima' })
            $doc = New-Object System.Collections.ArrayList
            if ($scope -eq 'doc') { [void]$doc.Add(@{ It = (New-CerGsItem 'doc' 0xE8A5 "Prikaži sve dokumente sa $($w): $il" 'Operacije  ·  Dokumenti  ·  bilo kad' '' { param($a) Open-CerDocsBy 'Ident' ([string[]]$a) } ([string[]]$docIds)); Sc = 0 }) }
            else { [void]$doc.Add(@{ It = (New-CerGsItem 'doc' 0xE7BF "Prikaži sve narudžbenice sa $($w): $il" 'Operacije  ·  Narudžbenice  ·  bilo kad' '' { param($a) Open-CerOrdersBy ([string[]]$a) } ([string[]]$docIds)); Sc = 0 }) }
            $hits['doc'] = $doc
        }
    }
    # artikli: ponuda pretrage u modulu (upit tek na klik); ident moze biti i obrazac sa % (npr. 26-991C%)
    if ($gsDb -and $scope -in @('all', 'art') -and $q.Trim().Length -ge 2 -and -not $docOnly) {
        $qq = $q.Trim()
        $art = New-Object System.Collections.ArrayList
        if ($qq.Contains('%')) {
            if ($qq -match '^[A-Za-z0-9%][A-Za-z0-9\-\./%]{1,39}$' -and $qq.Replace('%', '').Length -ge 2) {
                [void]$art.Add(@{ It = (New-CerGsItem 'art' 0xE721 "Pretraži artikle po identu: $qq" 'Operacije  ·  Artikli' '' { param($a) Open-CerArtikli $a -Ident } $qq); Sc = 0 })
            }
        } elseif ($qq -match '^[A-Za-z0-9][A-Za-z0-9\-\./]{2,24}$' -and $qq -match '\d') {
            [void]$art.Add(@{ It = (New-CerGsItem 'art' 0xE721 "Pretraži artikal po identu: $qq" 'Operacije  ·  Artikli' '' { param($a) Open-CerArtikli $a -Ident } $qq); Sc = 0 })
        }
        [void]$art.Add(@{ It = (New-CerGsItem 'art' 0xE721 "Pretraži artikle po nazivu: $qq" 'Operacije  ·  Artikli' '' { param($a) Open-CerArtikli $a } $qq); Sc = 1 })
        $hits['art'] = $art
    }
    # 3.60.0: prvi izbor (Enter): naziv artikla -> Pretraži artikle po nazivu (dok se traži u bazi ili kad baza nađe artikle);
    # ident uz vrstu Dokumenti / Narudzbenice -> svi dokumenti sa tim artiklom
    $first = $null
    if ($null -ne $docIds) { $first = 'doc' }
    elseif ($hits.ContainsKey('art') -and (Test-CerGsNameQuery $q) -and ((Test-CerGsDbPending $q $scope) -or ($db.ContainsKey('lart') -and @($db['lart'].Items).Count -gt 0))) { $first = 'art' }
    foreach ($k in $GsGroups.Keys) {
        if (-not $hits.ContainsKey($k)) { continue }
        $def = $GsGroups[$k]
        $max = $def.Max
        $offer = ($k -eq 'doc' -or $k -eq 'art')
        if ([int]$state.GsCfg.Rezultata -gt 0 -and -not $offer) { $max = [int]$state.GsCfg.Rezultata }
        if ($scope -ne 'all' -and -not $offer) { $max = [Math]::Max($max, 25) }          # izabrana vrsta: vise rezultata
        $srt = @($hits[$k] | Sort-Object @{ Expression = { $_.Sc } }, @{ Expression = { $_.It.TF } })
        $items = @($srt | Select-Object -First $max | ForEach-Object { $_.It })
        if ($items.Count -eq 0) { continue }
        $total = $(if ($tot.ContainsKey($k)) { $tot[$k] } else { $srt.Count })
        $grp = @{ Key = $k; Title = $def.T; Items = $items; Total = $total; MoreAct = $(if ($total -gt $max) { $def.More } else { $null }); MoreT = $def.MoreT }
        if ($k -eq $first) {
            if ($k -eq 'art') { $grp.Items = @($items | Sort-Object @{ Expression = { -not ([string]$_.T).StartsWith('Pretraži artikle po nazivu') } }) }
            $out.Insert(0, $grp)
        } else { [void]$out.Add($grp) }
    }
    return , $out
}
# 3.60.0: tekst je naziv artikla (ima slovo, nije ident / sifra bez razmaka, broj dokumenta ni obrazac sa %)
function Test-CerGsNameQuery([string]$q) {
    $t = ([string]$q).Trim()
    if ($t.Length -lt 2 -or $t.Contains('%') -or $t -notmatch '[^\W\d_]') { return $false }
    if ($t -notmatch '\s' -and $t -match '\d' -and $t -match '^[A-Za-z0-9][A-Za-z0-9\-\./]{1,24}$') { return $false }
    if ($null -ne (ConvertTo-CerDocQuery $t) -and $t -match '\d') { return $false }
    return $true
}

# ---------- 3.56.0: pretraga u bazi dok se kuca (artikli, dokumenti i narudzbenice po broju) ----------
# Upit ide u pozadini (poseban runspace, bez zavjese) tek kad se kucanje smiri; novo slovo ponistava prethodni upit.
# Rezultat se cuva po kljucu "vrsta|tekst" - kad stigne, lista se osvjezi (izabrani red ostaje izabran).
$sqlGsTrazi = Get-CerText 'sql\GsTrazi.sql'
$state.GsDb = @{ Key = ''; Res = $null; Err = ''; Run = $null; Want = '' }
function ConvertTo-CerLikeEsc([string]$s) { return ($s -replace '\[', '[[]' -replace '%', '[%]' -replace '_', '[_]') }
# sta se trazi u bazi za tekst i vrstu pretrage; $null = nista (prekratko, druga vrsta, ponuda iskljucena u Podesavanjima)
function Get-CerGsDbSpec([string]$q, [string]$scope) {
    if (-not $Perm.Operacije -or -not $state.GsCfg.Baza) { return $null }
    if (-not $scope) { $scope = 'all' }
    $q = $q.Trim()
    # 3.59.0: spisak ID-eva (vise ID-eva odvojenih zarezom / novim redom) - artikli tim redom, bez ogranicenja duzine teksta
    $il = $(if (@('all', 'art') -contains $scope) { Get-CerGsIdList $q } else { $null })
    if ($null -ne $il) {
        $s = @{ Art = $true; Doc = $false; Ord = $false; Key = "$scope|$q"; Top = $il.Ids.Count; Ids = @($il.Ids) }
        $s.Prm = @{
            '@art' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $true }; '@doc' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $false }
            '@ord' = @{ Type = [System.Data.SqlDbType]::Bit; Value = $false }; '@top' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$s.Top }
            '@ids' = @{ Type = [System.Data.SqlDbType]::Xml; Value = (ConvertTo-CerGsIdXml $s.Ids) }
        }
        foreach ($k in @('@qv', '@qp', '@dkey', '@dpat', '@dview')) { $s.Prm[$k] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 50; Value = $null } }
        $s.Prm['@dids'] = @{ Type = [System.Data.SqlDbType]::Xml; Value = $null }
        foreach ($k in @('@t1', '@t2', '@t3', '@t4')) { $s.Prm[$k] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 110; Value = $null } }
        return $s
    }
    if ($q.Length -lt 2 -or $q.Length -gt 100) { return $null }
    if (@('all', 'art', 'doc', 'ord') -notcontains $scope) { return $null }
    $s = @{ Art = $false; Doc = $false; Ord = $false; Key = "$scope|$q"; Top = $(if ($scope -eq 'all') { 7 } else { 26 }) }
    $qv = $null; $qp = $null; $t = @($null, $null, $null, $null)
    if ($scope -eq 'all' -or $scope -eq 'art') {
        $s.Art = $true
        if ($q -notmatch '\s' -and $q.Length -le 50 -and -not $q.Contains('%')) { $qv = $q }
        if ($q.Contains('%')) { if ($q -match '^[A-Za-z0-9%][A-Za-z0-9\-\./_%]{1,39}$' -and $q.Replace('%', '').Length -ge 2) { $qp = ($q -replace '\[', '[[]' -replace '_', '[_]') } }
        elseif ($q -match '^[A-Za-z0-9][A-Za-z0-9\-\./_]{1,15}$') { $qp = (ConvertTo-CerLikeEsc $q) + '%' }
        $tk = @(($q -replace '%', ' ') -split '\s+' | Where-Object { $_.Length -ge 2 } | Select-Object -First 4)
        for ($i = 0; $i -lt $tk.Count; $i++) { $t[$i] = '%' + (ConvertTo-CerLikeEsc $tk[$i]) + '%' }
    }
    $dkey = $null; $dpat = $null; $dview = $null
    if (@('all', 'doc', 'ord') -contains $scope -and $q -notmatch '\s') {
        $v = ConvertTo-CerDocQuery $q
        if ($null -ne $v) {
            $kp = Get-OKeyParams @($v)
            if ($kp.Norm.Count -gt 0) { $dkey = [string]$kp.Norm[0].V }
            if ($kp.KeyPat.Count -gt 0) { $dpat = [string]$kp.KeyPat[0].V }
            if ($kp.ViewPat.Count -gt 0) { $dview = [string]$kp.ViewPat[0].V }
            # broj koji se jos kuca (sa vodecim nulama, npr. 26-3002-0027): i svi brojevi koji tako pocinju
            if ($v -match '^(\d{2})-([0-9A-Z]{4})-(0\d{0,4})$') { $dpat = $Matches[1] + $Matches[2] + '0' + $Matches[3] + '%' }
        } elseif ($scope -ne 'all' -and $q -match '^[0-9A-Za-z\-]{3,14}$' -and ($q -replace '\D', '').Length -ge 3) {
            $dview = '%' + (ConvertTo-CerLikeEsc $q.ToUpperInvariant()) + '%'      # dio broja (samo uz vrstu Dokumenti / Narudzbenice)
        }
        if ($dkey -or $dpat -or $dview) { $s.Doc = ($scope -ne 'ord' -and $scope -ne 'art'); $s.Ord = ($scope -ne 'doc' -and $scope -ne 'art') }
    }
    # 3.60.0: vrsta Dokumenti / Narudzbenice i ident (ili vise identa): dokumenti na kojima je taj artikal, najnoviji prvi (bilo kad)
    $dids = $null
    if (@('doc', 'ord') -contains $scope -and -not $dkey) {
        $di = Get-CerGsDocIdents $q
        if ($null -ne $di) { $dids = ConvertTo-CerGsIdXml $di; if ($scope -eq 'doc') { $s.Doc = $true } else { $s.Ord = $true } }
    }
    if (-not ($s.Art -or $s.Doc -or $s.Ord)) { return $null }
    $vc = { param($v, $n) @{ Type = [System.Data.SqlDbType]::VarChar; Size = $n; Value = $v } }
    $nv = { param($v) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 110; Value = $v } }
    $bt = { param($v) @{ Type = [System.Data.SqlDbType]::Bit; Value = [bool]$v } }
    $s.Prm = @{
        '@art' = (& $bt $s.Art); '@doc' = (& $bt $s.Doc); '@ord' = (& $bt $s.Ord); '@top' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$s.Top }
        '@qv' = (& $vc $qv 50); '@qp' = (& $vc $qp 40)
        '@t1' = (& $nv $t[0]); '@t2' = (& $nv $t[1]); '@t3' = (& $nv $t[2]); '@t4' = (& $nv $t[3])
        '@dkey' = (& $vc $dkey 13); '@dpat' = (& $vc $dpat 40); '@dview' = (& $vc $dview 40)
        '@ids' = @{ Type = [System.Data.SqlDbType]::Xml; Value = $null }; '@dids' = @{ Type = [System.Data.SqlDbType]::Xml; Value = $dids }
    }
    return $s
}
# 3.60.0: identi artikala za pretragu dokumenata (vrsta Dokumenti / Narudzbenice): 1 - 50 ispravnih ID-eva (kao Samo ovi ID-evi),
# bez drugog teksta, bez obrazaca sa %, ne samo brojevi dokumenata (26-3002-2736 je broj dokumenta, ne ident)
function Get-CerGsDocIdents([string]$q) {
    $t = ([string]$q).Trim()
    if (-not $t -or $t.Contains('%')) { return $null }
    $x = Get-CerIdentList $t
    if ($x.Ids.Count -lt 1 -or $x.Ids.Count -gt 50 -or $x.Bad.Count -gt 0) { return $null }
    if (@($x.Ids | Where-Object { $_ -notmatch '^\d{2}-[0-9A-Za-z]{4}-\d{1,7}$' }).Count -eq 0) { return $null }
    if ($x.Ids.Count -eq 1 -and $null -ne (ConvertTo-CerDocQuery $t) -and $t.Contains('-')) { return $null }
    return , @($x.Ids)
}
# 3.59.0: spisak ID-eva u polju pretrage (Ctrl+K) - bar 2 ispravna ID-a (Get-CerIdentList, kao Samo ovi ID-evi u Artiklima),
# odvojena zarezom, tackom-zarezom, novim redom ili tabom, bez drugog teksta. Nije spisak: jedan ID, tekst sa razmacima (naziv,
# npr. H07V-K 1x1.5), obrasci sa %, samo brojevi dokumenata (26-3002-2736 - to je pretraga dokumenata). Zadnji rezultat se pamti.
function Get-CerGsIdList([string]$text) {
    $t = ([string]$text).Trim()
    $c = $state.GsIdCache
    if ($null -ne $c -and $c.T -ceq $t) { return $c.L }
    $l = $null
    if ($t -match '[,;\r\n\t]' -and -not $t.Contains('%')) {
        $x = Get-CerIdentList $t
        if ($x.Ids.Count -ge 2 -and $x.Bad.Count -eq 0 -and @($x.Ids | Where-Object { $_ -notmatch '^\d{2}-[0-9A-Za-z]{4}-\d{1,7}$' }).Count -gt 0) { $l = $x }
    }
    $state.GsIdCache = @{ T = $t; L = $l }
    return $l
}
# spisak -> xml sa mjestom u spisku (<r><i n="1">ident</i>...</r>), da rezultat ide redom kao spisak
function ConvertTo-CerGsIdXml($ids) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<r>')
    $n = 0
    foreach ($x in $ids) { $n++; [void]$sb.Append('<i n="').Append($n).Append('">').Append([System.Security.SecurityElement]::Escape([string]$x)).Append('</i>') }
    [void]$sb.Append('</r>')
    return $sb.ToString()
}
# parametri za upit u pozadini (isto kao Invoke-OSql)
function ConvertTo-CerSqlParamList($params) {
    $list = New-Object System.Collections.ArrayList
    foreach ($p in $params.GetEnumerator()) {
        $v = $p.Value
        $val = [System.DBNull]::Value
        if ($v -is [hashtable]) {
            if ($null -ne $v.Value) { $val = $v.Value }
            $size = 0
            if ($v.ContainsKey('Size')) { $size = [int]$v.Size }
            [void]$list.Add(@{ Name = [string]$p.Key; Type = $v.Type; Size = $size; Value = $val })
        } else {
            if ($null -ne $v) { $val = $v }
            [void]$list.Add(@{ Name = [string]$p.Key; Type = $null; Size = 0; Value = $val })
        }
    }
    return , $list
}
function Stop-CerGsDb {
    $g = $state.GsDb
    $r = $g.Run
    if ($null -eq $r) { return }
    $g.Run = $null
    $r.Ctl.Cancel = $true
    try { if ($null -ne $r.Ctl.Cmd) { $r.Ctl.Cmd.Cancel() } } catch { }
    Add-CerOrphan $r.Ps $r.H
}
function Start-CerGsDb($ctx) {
    if ($null -eq $ctx -or $ctx.Sql) { return }
    $g = $state.GsDb
    $spec = Get-CerGsDbSpec $ctx.Tb.Text $ctx.Scope
    if ($null -eq $spec) { $g.Want = ''; Stop-CerGsDb; return }
    $g.Want = $spec.Key
    if ($g.Key -eq $spec.Key -and ($null -ne $g.Res -or $g.Err)) { return }          # vec ucitano za ovaj tekst
    if ($null -ne $g.Run -and $g.Run.Key -eq $spec.Key) { return }                    # vec se trazi
    Stop-CerGsDb
    $conn = Get-CerGsConn
    if ($null -eq $conn) { return }
    if ($null -eq $state.GsPool) {
        $state.GsPool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 1)
        $state.GsPool.Open()
    }
    $ctl = [hashtable]::Synchronized(@{ Cmd = $null; Cancel = $false })
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $state.GsPool
    [void]$ps.AddScript($OSqlWorker.ToString()).AddArgument($conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument($sqlGsTrazi).AddArgument((ConvertTo-CerSqlParamList $spec.Prm)).AddArgument('table').AddArgument(20).AddArgument($ctl)
    $g.Run = @{ Key = $spec.Key; Ps = $ps; H = $ps.BeginInvoke(); Ctl = $ctl; Ctx = $ctx; Spec = $spec }
    $state.GsDbPoll.Start()
    if ($ctx.Pop.IsOpen) { Update-CerSearch $ctx -Keep }                               # "Trazim u bazi..."
    Update-CerGsSpin $ctx
}
$state.GsDbPoll = New-Object System.Windows.Threading.DispatcherTimer
$state.GsDbPoll.Interval = [TimeSpan]::FromMilliseconds(70)
$state.GsDbPoll.Add_Tick({
    $g = $state.GsDb
    $r = $g.Run
    if ($null -eq $r) { $state.GsDbPoll.Stop(); return }
    if (-not $r.H.IsCompleted) { return }
    $g.Run = $null
    $state.GsDbPoll.Stop()
    $out = $null; $err = ''
    try { $out = $r.Ps.EndInvoke($r.H) } catch { $err = $_.Exception.Message }
    try { $r.Ps.Dispose() } catch { }
    $x = $(if ($null -ne $out -and $out.Count -gt 0) { $out[0] } else { $null })
    $g.Key = $r.Key
    if ($null -ne $x -and $x.Ok) { $g.Res = $x.Value; $g.Err = '' }
    else {
        $g.Res = $null
        $m = $(if ($null -ne $x -and $null -ne $x.Error) { $x.Error.Message } elseif ($err) { $err } else { 'upit nije vratio rezultat' })
        $g.Err = $(if ($m.Length -gt 160) { $m.Substring(0, 159) + '…' } else { $m })
        if ($r.Ctl.Cancel) { $g.Key = ''; $g.Err = '' }
    }
    if ($g.Want -eq $r.Key -and $null -ne $r.Ctx -and $r.Ctx.Pop.IsOpen) { Update-CerSearch $r.Ctx -Keep }
    if ($null -ne $r.Ctx) { Update-CerGsSpin $r.Ctx }
})
$state.GsDbTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.GsDbTimer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(300, [int]$state.GsCfg.Kasnjenje + 160))
$state.GsDbTimer.Add_Tick({ $state.GsDbTimer.Stop(); Start-CerGsDb $state.GsCur })
function Test-CerGsDbPending([string]$q, [string]$scope) {
    $g = $state.GsDb
    if ($null -eq $g.Run) { return ($state.GsDbTimer.IsEnabled -and $null -ne (Get-CerGsDbSpec $q $scope)) }
    return ($g.Run.Key -eq "$(if ($scope) { $scope } else { 'all' })|$($q.Trim())")
}
# stigli rezultati -> grupe lart / ldoc / lord: @{ G = @{ Items = ArrayList(@{ It; Sc }); Total } }
function Get-CerGsDbHits([string]$q, [string]$scope) {
    $r = @{}
    $g = $state.GsDb
    if ($null -eq $g.Res) { return $r }
    $spec = Get-CerGsDbSpec $q $scope
    if ($null -eq $spec -or $g.Key -ne $spec.Key) { return $r }
    $ds = $g.Res
    $ci = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    if ($null -ne $spec.Ids) {                                              # 3.59.0: spisak ID-eva - i kad nista nije pronadjeno
        $l = New-Object System.Collections.ArrayList; $i = 0; $seen = @{}
        if ($ds.Tables.Count -ge 1 -and $ds.Tables[0].Columns.Contains('Trazeno')) {
            foreach ($row in $ds.Tables[0].Rows) {
                $id = ([string]$row['Ident']).Trim(); if (-not $id) { continue }
                $tr = ([string]$row['Trazeno']).Trim()
                $seen[$tr.ToUpperInvariant()] = $true
                $nz = ([string]$row['Naziv']).Trim(); if (-not $nz) { $nz = $id }
                $sub = Join-CerParts @("Ident $id", ([string]$row['Klasifikacija']).Trim(), $(if ([string]$row['Aktivan'] -ne 'DA') { 'neaktivan' }),
                                       $(if ($tr -and $tr -ne $id) { "pronađen po šifri $tr" }))
                $it = New-CerGsItem 'lart' 0xE7B8 $nz $sub '' { param($a) Open-CerGsArticle $a } $id -Folded
                $it.R = $id
                [void]$l.Add(@{ It = $it; Sc = $i++ })
            }
        }
        $miss = @($spec.Ids | Where-Object { -not $seen.ContainsKey(([string]$_).ToUpperInvariant()) })
        $r['lart'] = @{ Items = $l; Total = $l.Count; Miss = $miss }
        return $r
    }
    if ($spec.Art -and $ds.Tables.Count -ge 1 -and $ds.Tables[0].Rows.Count -gt 0) {
        $l = New-Object System.Collections.ArrayList; $i = 0
        foreach ($row in $ds.Tables[0].Rows) {
            $id = ([string]$row['Ident']).Trim(); if (-not $id) { continue }
            $nz = ([string]$row['Naziv']).Trim(); if (-not $nz) { $nz = $id }
            $sf = ([string]$row['Sifra']).Trim()
            $sub = Join-CerParts @("Ident $id", ([string]$row['Klasifikacija']).Trim(), $(if ([string]$row['Aktivan'] -ne 'DA') { 'neaktivan' }), $(if ($sf -and $sf -ne $id) { "šifra $sf" }))
            $it = New-CerGsItem 'lart' 0xE7B8 $nz $sub '' { param($a) Open-CerGsArticle $a } $id -Folded
            $it.R = $id
            [void]$l.Add(@{ It = $it; Sc = $i++ })
        }
        $r['lart'] = @{ Items = $l; Total = $(if ($ds.Tables[0].Rows.Count -ge $spec.Top) { $ds.Tables[0].Rows.Count + 1 } else { $ds.Tables[0].Rows.Count }) }
    }
    foreach ($x in @(@{ T = 1; G = 'ldoc'; K = 'D'; On = $spec.Doc; Gl = 0xE8A5 }, @{ T = 2; G = 'lord'; K = 'O'; On = $spec.Ord; Gl = 0xE7BF })) {
        if (-not $x.On -or $ds.Tables.Count -le $x.T -or $ds.Tables[$x.T].Rows.Count -eq 0) { continue }
        $l = New-Object System.Collections.ArrayList; $i = 0
        foreach ($row in $ds.Tables[$x.T].Rows) {
            $k = ([string]$row['Kljuc']).Trim(); if (-not $k) { continue }
            $br = ([string]$row['Broj']).Trim()
            $vn = ([string]$row['VrstaNaziv']).Trim()
            $dat = $(if ($row['Datum'] -is [datetime]) { ([datetime]$row['Datum']).ToString('dd.MM.yyyy') } else { '' })
            $izn = $(if ($row['Iznos'] -isnot [DBNull]) { ([double]$row['Iznos']).ToString('N2', $ci) } else { '' })
            $sub = Join-CerParts @($dat, ([string]$row['Kupac']).Trim(), $(if ($izn) { "za plaćanje $izn" }))
            $it = New-CerGsItem $x.G $x.Gl $(if ($vn) { "$br  ·  $vn" } else { $br }) $sub '' $(if ($x.K -eq 'D') { { param($a) Open-CerGsDoc 'D' $a } } else { { param($a) Open-CerGsDoc 'O' $a } }) $k -Folded
            [void]$l.Add(@{ It = $it; Sc = $i++ })
        }
        $r[$x.G] = @{ Items = $l; Total = $l.Count }
    }
    return $r
}

# ---------- 3.56.0: nedavne pretrage (otvoreni rezultati i SQL upiti) - %APPDATA%\CerIT\pretraga-istorija.json ----------
$GsHistFile = Join-Path $cfgDir 'pretraga-istorija.json'
$GsHistMax = 30
$GsHistShow = 6
# grupe ciji se rezultat otvara ponovo direktno (bez nove pretrage); ostale: isti tekst i vrsta pretrage
$GsReopen = @{
    'knt'  = { param($a) Open-CerKntSearch ([string]$a.Name) $a.Id }
    'prb'  = { param($a) Open-CerPrbSearch '' ([int]$a) }
    'usr'  = { param($a) Open-CerKSecSearch 0 ([string]$a.Q) 'Id' $a.Id }
    'obj'  = { param($a) Open-CerKSecSearch 1 ([string]$a) 'Sifra' ([string]$a) }
    'kup'  = { param($a) Open-CerKSecSearch 2 ([string]$a) 'Sifra' ([string]$a) }
    'kos'  = { param($a) Open-CerKSecSearch 3 ([string]$a.Q) 'Id' $a.Id }
    'sqp'  = { param($a) Open-CerKSecSearch 4 ([string]$a) 'Login' ([string]$a) }
    'rep'  = { param($a) Open-CerRule $a }
    'lart' = { param($a) Open-CerGsArticle ([string]$a) }
    'ldoc' = { param($a) Open-CerGsDoc 'D' ([string]$a) }
    'lord' = { param($a) Open-CerGsDoc 'O' ([string]$a) }
}
function Get-CerGsHist {
    if ($null -ne $state.GsHist) { return , $state.GsHist }
    $l = New-Object System.Collections.ArrayList
    try {
        if (Test-Path -LiteralPath $GsHistFile) {
            $raw = [IO.File]::ReadAllText($GsHistFile, [Text.Encoding]::UTF8)
            if ($raw.Trim()) {
                $arr = ConvertFrom-Json -InputObject $raw
                foreach ($x in $arr) { if ($null -ne $x -and $x.G -and $x.T) { [void]$l.Add($x) } }
            }
        }
    } catch { }
    $state.GsHist = $l
    return , $l
}
function Save-CerGsHist {
    try {
        if (-not (Test-Path -LiteralPath $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
        $json = ConvertTo-Json -InputObject @($state.GsHist) -Depth 6 -Compress
        [IO.File]::WriteAllText($GsHistFile, $json, (New-Object System.Text.UTF8Encoding($false)))
    } catch { }
}
function Add-CerGsHist($e) {
    $l = Get-CerGsHist
    for ($i = $l.Count - 1; $i -ge 0; $i--) {
        $x = $l[$i]
        if ([string]$x.G -eq [string]$e.G -and [string]$x.T -eq [string]$e.T -and [string]$x.Sql -eq [string]$e.Sql) { $l.RemoveAt($i) }
    }
    $l.Insert(0, $e)
    while ($l.Count -gt $GsHistMax) { $l.RemoveAt($l.Count - 1) }
    Save-CerGsHist
}
function Clear-CerGsHist([switch]$Sql) {
    $l = Get-CerGsHist
    for ($i = $l.Count - 1; $i -ge 0; $i--) { if (([string]$l[$i].G -eq 'sql') -eq [bool]$Sql) { $l.RemoveAt($i) } }
    Save-CerGsHist
}
# vrijednost za JSON: tekst, broj, niz teksta ili tabela sa takvim vrijednostima (DBNull -> $null)
function ConvertTo-CerGsPlain($v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return $null }
    if ($v -is [string] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [double]) { return $v }
    if ($v -is [hashtable]) { $o = [ordered]@{}; foreach ($k in $v.Keys) { $o[[string]$k] = (ConvertTo-CerGsPlain $v[$k]) }; return [pscustomobject]$o }
    if ($v -is [System.Collections.IEnumerable]) { return , @(foreach ($x in $v) { [string]$x }) }
    return [string]$v
}
function New-CerGsHistEntry($it, [string]$q, [string]$scope) {
    $a = $null
    if ($GsReopen.ContainsKey([string]$it.G)) { $a = ConvertTo-CerGsPlain $it.Arg; if ($q.Length -gt 300) { $q = $q.Substring(0, 300) } }   # 3.59.0: spisak ID-eva
    return [pscustomobject]@{ G = [string]$it.G; T = [string]$it.T; S = [string]$it.S; Gl = [int]$it.Glyph; Q = $q; Sc = $scope; A = $a; Sql = $null; W = (Get-Date).ToString('o') }
}
function Format-CerAgo($w) {
    $d = $null
    try { $d = [datetime]::Parse([string]$w, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind) } catch { return '' }
    $s = ((Get-Date) - $d).TotalSeconds
    if ($s -lt 60) { return 'upravo' }
    if ($s -lt 3600) { return "prije $([int][Math]::Floor($s / 60)) min" }
    if ($d.Date -eq (Get-Date).Date) { return "prije $([int][Math]::Floor($s / 3600)) h" }
    if ($d.Date -eq (Get-Date).Date.AddDays(-1)) { return 'juče' }
    return $d.ToString('dd.MM.')
}
# red istorije: otvara isti rezultat (ili ponovi pretragu); Keep = radnja u samoj pretrazi (popup ostaje)
function New-CerGsHistItem($ctx, $e) {
    $g = [string]$e.G
    $it = $null
    if ($g -eq 'mod' -or $g -eq 'act') {
        foreach ($s in (Get-CerGsStatic)) { if ($s.G -eq $g -and $s.T -eq [string]$e.T) { $it = New-CerGsItem $g $s.Glyph $s.T $s.S '' $s.Act $s.Arg -Folded; break } }
    } elseif ($GsReopen.ContainsKey($g) -and $null -ne $e.A) {
        $it = New-CerGsItem $g ([int]$e.Gl) ([string]$e.T) ([string]$e.S) '' $GsReopen[$g] $e.A -Folded
    }
    if ($null -eq $it) {
        $it = New-CerGsItem $g ([int]$e.Gl) ([string]$e.T) $(if ([string]$e.Q) { "Pretraga: $([string]$e.Q)" } else { [string]$e.S }) '' { param($a) Invoke-CerGsReplay $a.C $a.E } @{ C = $ctx; E = $e } -Folded
        $it.Keep = $true
    }
    if (-not $it.Glyph) { $it.Glyph = 0xE81C }
    $it.R = Format-CerAgo $e.W
    $it.HistE = $e
    return $it
}
# ponovi pretragu iz istorije: isti tekst i vrsta pretrage
function Invoke-CerGsReplay($ctx, $e) {
    if ($null -eq $ctx) { return }
    Set-CerGsScope $ctx $(if ([string]$e.Sc) { [string]$e.Sc } else { 'all' }) -NoUpdate
    $ctx.Tb.Text = [string]$e.Q
    $ctx.Tb.CaretIndex = $ctx.Tb.Text.Length
    $state.GsTimer.Stop(); Update-CerSearch $ctx
    $state.GsDbTimer.Stop(); Start-CerGsDb $ctx
}

# ---------- pretraga: polje i rezultati ----------
function Get-CerGsCtx($win) {
    foreach ($c in $state.GsCtxs) { if ([object]::ReferenceEquals($c.Win, $win)) { return $c } }
    return $null
}
# tekst "Pretrazi", oznaka Ctrl K, X za brisanje i prsten fokusa prate stanje polja
function Update-CerSearchPh($ctx) {
    $empty = -not $ctx.Tb.Text
    $focus = $ctx.Tb.IsKeyboardFocused
    if ($ctx.PhText) {                                                       # 3.56.0: SQL nacin - drugi tekst i ikona
        $ctx.Ph.Text = $(if ($ctx.Sql) { 'Ručni SQL upit (samo čitanje) - Enter = pokreni' } else { $ctx.PhText })
        $ctx.Icon.Text = [string][char]$(if ($ctx.Sql) { 0xE943 } else { 0xE721 })
    }
    $ctx.Ph.Visibility = $(if ($empty) { 'Visible' } else { 'Collapsed' })
    $ctx.Kb.Visibility = $(if ($empty -and -not $focus -and $state.GsCfg.OznakaCtrlK -and $state.GsCfg.CtrlK) { 'Visible' } else { 'Collapsed' })
    if ($null -ne $ctx.BusyText) { $ctx.BusyText.Visibility = $(if ($empty) { 'Visible' } else { 'Collapsed' }) }
    $ctx.Clr.Visibility = $(if ($empty) { 'Collapsed' } else { 'Visible' })
    if ($focus -and $state.GsCfg.Prsten) {
        $ctx.Ring.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'FocusRingBrush')
        $ctx.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    } elseif ($focus) {
        $ctx.Ring.BorderBrush = [System.Windows.Media.Brushes]::Transparent              # bez prstena: aktivno polje = lupa u boji akcenta
        $ctx.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    } else {
        $ctx.Ring.BorderBrush = [System.Windows.Media.Brushes]::Transparent
        $ctx.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    }
}
# izlaz iz polja: fokus ide na prozor (ne "nigdje"), da precice prozora i Ctrl+K i dalje rade
function Exit-CerSearchFocus($win) {
    $ok = $false
    if ($null -ne $win) { try { $r = [System.Windows.Input.Keyboard]::Focus($win); $ok = [object]::ReferenceEquals($r, $win) } catch { } }
    if (-not $ok) { [System.Windows.Input.Keyboard]::ClearFocus() }
}
# element snippeta po imenu (FindName, a ako snippet nema svoj NameScope - pretraga po stablu)
function Find-CerNamed($root, [string]$name) {
    $x = $null
    try { $x = $root.FindName($name) } catch { }
    if ($null -ne $x) { return $x }
    $stack = New-Object System.Collections.Stack
    $stack.Push($root)
    while ($stack.Count -gt 0) {
        $n = $stack.Pop()
        if (($n -is [System.Windows.FrameworkElement] -or $n -is [System.Windows.FrameworkContentElement]) -and $n.Name -eq $name) { return $n }
        if ($n -is [System.Windows.DependencyObject]) { foreach ($ch in [System.Windows.LogicalTreeHelper]::GetChildren($n)) { if ($ch -is [System.Windows.DependencyObject]) { $stack.Push($ch) } } }
        if ($n -is [System.Windows.Controls.Grid]) { foreach ($cd in $n.ColumnDefinitions) { $stack.Push($cd) } }
    }
    return $null
}
# sirina polja u traci: dok je aktivno malo sire (BaseW -> FocusW), kratko i blago (Podesavanja - Pretraga: 120-400 ms ili bez animacije)
function Set-CerSearchWidth($ctx, [bool]$focus, [switch]$NoAnim) {
    if (-not $state.GsCfg.Animacija) { $NoAnim = [switch]$true }
    if ($ctx.Hero -or $null -eq $ctx.BaseW) { return }
    $to = $(if ($focus) { $ctx.FocusW } else { $ctx.BaseW })
    $from = $ctx.Box.ActualWidth
    $ctx.Box.Width = $to
    if ($NoAnim -or $from -le 0 -or [Math]::Abs($from - $to) -lt 1) { $ctx.Box.BeginAnimation([System.Windows.FrameworkElement]::WidthProperty, $null); return }
    $a = New-Object System.Windows.Media.Animation.DoubleAnimation($from, $to, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds([int]$state.GsCfg.AnimacijaMs))))
    $ez = New-Object System.Windows.Media.Animation.CubicEase; $ez.EasingMode = 'EaseOut'; $a.EasingFunction = $ez
    $a.FillBehavior = [System.Windows.Media.Animation.FillBehavior]::Stop
    $state.GsAnimCtx = $ctx
    $a.Add_Completed({ $c = $state.GsAnimCtx; if ($null -ne $c -and $c.Pop.IsOpen) { $o = $c.Pop.HorizontalOffset; $c.Pop.HorizontalOffset = $o + 0.5; $c.Pop.HorizontalOffset = $o } })
    $ctx.Box.BeginAnimation([System.Windows.FrameworkElement]::WidthProperty, $a)
}
function Close-CerSearch($ctx) { if ($null -ne $ctx -and $ctx.Pop.IsOpen) { $ctx.Pop.IsOpen = $false }; if ($null -ne $ctx) { try { Update-CerGsSpin $ctx } catch { } } }
# zatamnjenje prozora dok je pretraga aktivna: sloj preko cijelog prozora sa "rupom" na mjestu polja (klik na sloj zatvara pretragu)
function Show-CerSearchDim($ctx, [bool]$on) {
    $d = $ctx.Dim
    if ($null -eq $d) { return }
    if (-not $on -or -not $state.GsCfg.Zatamnjenje) { $d.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $null); $d.Visibility = 'Collapsed'; return }
    $wasOn = ($d.Visibility -eq [System.Windows.Visibility]::Visible)
    try {
        # jacina (Podesavanja - Pretraga): osnovna boja teme (DimBrush) sa vecom ili manjom providnoscu
        $pct = [int]$state.GsCfg.ZatamnjenjeJacina
        if ($pct -eq 100) { $d.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, 'DimBrush') }
        else {
            $bc = [System.Windows.Media.Color]::FromArgb(0x73, 0, 0, 0)
            $rb = $d.TryFindResource('DimBrush'); if ($rb -is [System.Windows.Media.SolidColorBrush]) { $bc = $rb.Color }
            $al = [int][Math]::Min(235, [Math]::Round($bc.A * $pct / 100.0))
            $d.Fill = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromArgb($al, $bc.R, $bc.G, $bc.B))
        }
        $host2 = $d.Parent
        $w = $host2.ActualWidth; $h = $host2.ActualHeight
        if ($w -le 0 -or $h -le 0) { return }
        # rupa = polje u trenutnoj sirini: dok se polje siri, SizeChanged polja pomjera i rupu (prsten i rupa idu zajedno)
        $r = $ctx.Box.TransformToAncestor($host2).TransformBounds([System.Windows.Rect]::new(0, 0, $ctx.Box.ActualWidth, $ctx.Box.ActualHeight))
        $full = New-Object System.Windows.Media.RectangleGeometry ([System.Windows.Rect]::new(0, 0, $w, $h))
        $rad = $ctx.Ring.CornerRadius.TopLeft
        $hole = New-Object System.Windows.Media.RectangleGeometry ($r, $rad, $rad)
        $d.Clip = New-Object System.Windows.Media.CombinedGeometry ([System.Windows.Media.GeometryCombineMode]::Exclude, $full, $hole)
        $d.Visibility = 'Visible'
        if (-not $wasOn -and $state.GsCfg.Animacija) {
            $fa = New-Object System.Windows.Media.Animation.DoubleAnimation(0.0, 1.0, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds([int]$state.GsCfg.AnimacijaMs))))
            $fa.FillBehavior = [System.Windows.Media.Animation.FillBehavior]::Stop
            $d.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $fa)
        }
    } catch { $d.Visibility = 'Collapsed' }
}
# sloj za zatamnjenje: u korijenu prozora, iznad svega (u macOS stilu unutar okvira prozora - uvecanje prikaza vazi i za njega)
function Add-CerDimLayer($win) {
    $dim = New-Object System.Windows.Shapes.Rectangle
    $dim.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, 'DimBrush')
    $dim.Visibility = 'Collapsed'
    $dim.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; Exit-CerSearchFocus ([System.Windows.Window]::GetWindow($s)) })
    $root = $win.Content
    $g = New-Object System.Windows.Controls.Grid
    if ($root -is [System.Windows.Controls.Border] -and [string]$root.Tag -eq 'MacRoot') {
        $old = $root.Child; $root.Child = $null
        [void]$g.Children.Add($old); [void]$g.Children.Add($dim)
        $root.Child = $g
    } elseif ($root -is [System.Windows.UIElement]) {
        $win.Content = $null
        if ($root -is [System.Windows.FrameworkElement] -and $null -ne $root.LayoutTransform -and -not $root.LayoutTransform.Value.IsIdentity) {
            $g.LayoutTransform = $root.LayoutTransform; $root.LayoutTransform = $null           # uvecanje prikaza prelazi na novi korijen
        }
        [void]$g.Children.Add($root); [void]$g.Children.Add($dim)
        $win.Content = $g
    } else { return $null }
    $g.Add_SizeChanged({ param($s, $e) foreach ($c in $state.GsCtxs) { if ($null -ne $c.Dim -and [object]::ReferenceEquals($c.Dim.Parent, $s) -and $c.Dim.Visibility -eq 'Visible') { Show-CerSearchDim $c $true } } })
    return $dim
}
# sirina naslova kakav jeste (bez skracivanja): najsiri vidljivi red naslova
function Get-CerTitleW($sp) {
    $mx = 0.0
    if ($null -eq $sp) { return $mx }
    foreach ($t in $sp.Children) {
        if ($t -isnot [System.Windows.Controls.TextBlock] -or $t.Visibility -eq [System.Windows.Visibility]::Collapsed -or -not $t.Text) { continue }
        try {
            $tf = New-Object System.Windows.Media.Typeface($t.FontFamily, $t.FontStyle, $t.FontWeight, $t.FontStretch)
            $ft = New-Object System.Windows.Media.FormattedText($t.Text, [Globalization.CultureInfo]::CurrentUICulture, [System.Windows.FlowDirection]::LeftToRight, $tf, $t.FontSize, [System.Windows.Media.Brushes]::Black)
            $mx = [Math]::Max($mx, $ft.WidthIncludingTrailingWhitespace)
        } catch { $mx = [Math]::Max($mx, $t.ActualWidth) }
    }
    return $mx
}
# sirina polja (Podesavanja - Pretraga: 320 / 420 / 520 px), izmedju naslova modula i dugmadi desno; dok je aktivno sire za
# izabrani broj px. Redom: (T) na sredini prozora uz naslov, (F) na sredini slobodnog mjesta izmedju naslova i dugmadi desno
# (npr. Launcher, gdje su desno ime naloga i dugmad prozora), (N) na sredini bez naslova, (X) polje se sakrije.
function Update-CerSearchLayout($ctx) {
    if ($ctx.Hero) { return }
    $w = $ctx.Host.ActualWidth
    if ($w -le 0) { return }
    $tx = 16.0
    if ($null -ne $ctx.Title) { try { $tx = $ctx.Title.TranslatePoint([System.Windows.Point]::new(0, 0), $ctx.Host).X } catch { } }
    $rx = $w - 60
    if ($null -ne $ctx.Right) { try { $rx = $ctx.Right.TranslatePoint([System.Windows.Point]::new(0, 0), $ctx.Host).X } catch { } }
    $cfgW = [double]$state.GsCfg.Sirina
    $grow = $(if ($state.GsCfg.Sirenje) { [double]$state.GsCfg.SirenjePx } else { 0.0 })
    $halfT = [Math]::Min($w / 2 - ($tx + 110), $rx - $w / 2) - 14          # sa naslovom (bar 110 px)
    $halfN = [Math]::Min($w / 2 - $tx, $rx - $w / 2) - 14                    # bez naslova
    $withTitle = [Math]::Min($cfgW, [Math]::Min($w * 0.36, 2 * $halfT))
    $noTitle = [Math]::Min($cfgW, [Math]::Min($w * 0.36, 2 * $halfN))
    # slobodno mjesto izmedju naslova (njegove pune sirine) i dugmadi desno
    $gapL = $tx + [Math]::Max(60.0, (Get-CerTitleW $ctx.Title)) + 18
    $gapR = $rx - 14
    $gapW = $gapR - $gapL
    $inGap = [Math]::Min($cfgW, $gapW)
    $mode = $(if ($withTitle -ge 230) { 'T' } elseif ($inGap -ge 200) { 'F' } elseif ($noTitle -ge 200) { 'N' } else { 'X' })
    if ($mode -eq 'X') {
        $ctx.Box.Visibility = 'Collapsed'; $ctx.BaseW = $null; $ctx.MarL = 0.0; $ctx.MarR = 0.0; Set-CerGsBoxMargin $ctx
        if ($null -ne $ctx.Title) { $ctx.Title.Visibility = 'Visible'; $ctx.Title.ClearValue([System.Windows.FrameworkElement]::MaxWidthProperty) }
        Close-CerSearch $ctx
        return
    }
    if ($mode -eq 'F') {
        # polje na sredini slobodnog mjesta: margine ogranicavaju prostor, a polje je centrirano u njemu (i dok se siri)
        $ctx.BaseW = [Math]::Floor($inGap)
        $ctx.FocusW = [Math]::Floor([Math]::Max($inGap, [Math]::Min($inGap + $grow, $gapW)))
        $ctx.MarL = [double]$gapL; $ctx.MarR = [double][Math]::Max(0, $w - $gapR); Set-CerGsBoxMargin $ctx
    } else {
        $base = $(if ($mode -eq 'T') { $withTitle } else { $noTitle })
        $half = $(if ($mode -eq 'T') { $halfT } else { $halfN })
        $ctx.BaseW = [Math]::Floor($base)
        $ctx.FocusW = [Math]::Floor([Math]::Max($base, [Math]::Min($base + $grow, 2 * $half)))
        $ctx.MarL = 0.0; $ctx.MarR = 0.0; Set-CerGsBoxMargin $ctx
    }
    $ctx.Box.HorizontalAlignment = 'Center'
    $ctx.Box.Visibility = 'Visible'
    if ($null -ne $ctx.Title) {
        $ctx.Title.HorizontalAlignment = 'Left'
        if ($mode -eq 'T') { $ctx.Title.Visibility = 'Visible'; $ctx.Title.MaxWidth = [Math]::Max(80, ($w - $ctx.FocusW) / 2 - $tx - 14) }
        elseif ($mode -eq 'F') { $ctx.Title.Visibility = 'Visible'; $ctx.Title.MaxWidth = [Math]::Max(80, $gapL - $tx - 10) }
        else { $ctx.Title.Visibility = 'Hidden' }
    }
    Set-CerSearchWidth $ctx $ctx.Tb.IsKeyboardFocused -NoAnim
}
function Add-CerGsHeader($ctx, [string]$text, [string]$actText = '', [scriptblock]$act = $null) {
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text.ToUpper(); $t.FontSize = 10.5; $t.FontWeight = [System.Windows.FontWeights]::SemiBold
    $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    $m = New-Object System.Windows.Thickness(12, $(if ($ctx.List.Children.Count) { 14 } else { 6 }), 12, 5)      # 4.3.0: vise prostora
    if (-not $actText) { $t.Margin = $m; [void]$ctx.List.Children.Add($t); return }
    # 3.56.0: radnja desno u zaglavlju grupe (npr. Obrisi istoriju)
    $dp = New-Object System.Windows.Controls.DockPanel
    $dp.Margin = $m
    $a = New-Object System.Windows.Controls.TextBlock
    $a.Text = $actText; $a.FontSize = 11; $a.Cursor = [System.Windows.Input.Cursors]::Hand
    $a.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    [System.Windows.Controls.DockPanel]::SetDock($a, [System.Windows.Controls.Dock]::Right)
    $a.Tag = @{ Ctx = $ctx; Act = $act }
    $a.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; $x = $s.Tag; try { & $x.Act } catch { }; Update-CerSearch $x.Ctx })
    [void]$dp.Children.Add($a); [void]$dp.Children.Add($t)
    [void]$ctx.List.Children.Add($dp)
}
function Add-CerGsNote($ctx, [string]$text, [string]$kind = 'muted') {
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text; $t.FontSize = 12; $t.TextWrapping = 'Wrap'
    $t.Margin = New-Object System.Windows.Thickness(12, 8, 12, 8)
    $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($kind -eq 'err') { 'ErrBrush' } else { 'MutedBrush' }))
    [void]$ctx.List.Children.Add($t)
}
function Add-CerGsRow($ctx, $it) {
    # 4.3.0: udobniji red - ikonica u zaobljenom kvadratu, veci razmaci, naslov i opis jasnije odvojeni
    $b = New-Object System.Windows.Controls.Border
    $b.CornerRadius = New-Object System.Windows.CornerRadius(9)
    $b.Padding = New-Object System.Windows.Thickness(8, 7, 12, 7)
    $b.Margin = New-Object System.Windows.Thickness(0, 1, 0, 1)
    $b.Background = [System.Windows.Media.Brushes]::Transparent
    $b.Cursor = [System.Windows.Input.Cursors]::Hand
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(44)
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, 'Star')
    $c2 = New-Object System.Windows.Controls.ColumnDefinition; $c2.Width = [System.Windows.GridLength]::Auto
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add($c2)
    $bd = New-Object System.Windows.Controls.Border
    $bd.Width = 32; $bd.Height = 32; $bd.CornerRadius = New-Object System.Windows.CornerRadius(9)
    $bd.HorizontalAlignment = 'Left'; $bd.VerticalAlignment = 'Center'
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush')
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $ctx.Win.FindResource('IconFont'); $ic.Text = [string][char]$it.Glyph; $ic.FontSize = 14.5
    $ic.VerticalAlignment = 'Center'; $ic.HorizontalAlignment = 'Center'
    $ic.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    $bd.Child = $ic
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = $it.T; $t1.FontSize = 13.5; $t1.TextTrimming = 'CharacterEllipsis'
    [void]$sp.Children.Add($t1)
    $t2 = $null
    if ($it.S) {
        $t2 = New-Object System.Windows.Controls.TextBlock
        $t2.Text = $it.S; $t2.FontSize = 11.5; $t2.TextTrimming = 'CharacterEllipsis'; $t2.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t2)
    }
    [void]$g.Children.Add($bd); [void]$g.Children.Add($sp)
    $t3 = $null
    if ($it.R) {                                                            # 3.56.0: desno (ident, "prije 5 min", Enter)
        $t3 = New-Object System.Windows.Controls.TextBlock
        $t3.Text = [string]$it.R; $t3.FontSize = 11.5; $t3.VerticalAlignment = 'Center'; $t3.Margin = New-Object System.Windows.Thickness(14, 0, 0, 0)
        $t3.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [System.Windows.Controls.Grid]::SetColumn($t3, 2)
        [void]$g.Children.Add($t3)
    }
    $b.Child = $g
    $b.Tag = @{ Ctx = $ctx; Item = $it; Index = $ctx.Rows.Count; Icon = $ic; Badge = $bd; Sub = $t2; Right = $t3 }
    $b.Add_MouseEnter({ param($s, $e) Set-CerGsSel $s.Tag.Ctx $s.Tag.Index -NoScroll })
    $b.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; Invoke-CerGsItem $s.Tag.Ctx $s.Tag.Index })
    [void]$ctx.Rows.Add($b)
    [void]$ctx.List.Children.Add($b)
}
# izabrani red (4.3.0): blaga podloga u boji akcenta, ikonica u punoj boji; tekst ostaje citljiv u boji teme
function Set-CerGsSel($ctx, [int]$i, [switch]$NoScroll) {
    if ($ctx.Rows.Count -eq 0) { $ctx.Sel = -1; return }
    $i = [Math]::Max(0, [Math]::Min($ctx.Rows.Count - 1, $i))
    if ($ctx.Sel -ge 0 -and $ctx.Sel -lt $ctx.Rows.Count -and $ctx.Sel -ne $i) {
        $o = $ctx.Rows[$ctx.Sel]
        $o.Background = [System.Windows.Media.Brushes]::Transparent
        $o.Tag.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
        if ($null -ne $o.Tag.Badge) { $o.Tag.Badge.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush') }
    }
    $ctx.Sel = $i
    $n = $ctx.Rows[$i]
    $n.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush')
    $n.Tag.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'OnAccentBrush')
    if ($null -ne $n.Tag.Badge) { $n.Tag.Badge.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentBrush') }
    if (-not $NoScroll) { try { $n.BringIntoView() } catch { } }
}
# 4.3.0: spinner u polju dok se trazi u bazi ili se podaci za pretragu jos pripremaju
function Update-CerGsSpin($ctx) {
    if ($null -eq $ctx -or $null -eq $ctx.Spin) { return }
    $q = ([string]$ctx.Tb.Text).Trim()
    $on = $false
    if ($q -and -not $ctx.Sql) {
        try { $on = (Test-CerGsDbPending $q $ctx.Scope) -or [bool]$state.Gs.Loading } catch { $on = $false }
        if ($on -and $null -ne $state.GsDb.Run -and -not [object]::ReferenceEquals($state.GsDb.Run.Ctx, $ctx) -and -not $state.Gs.Loading) { $on = $false }
    }
    if ($on -eq [bool]$ctx.SpinOn) { return }
    $ctx.SpinOn = $on
    $rt = $ctx.Spin.RenderTransform
    if ($on) {
        $ctx.Spin.Visibility = 'Visible'
        if ($rt -is [System.Windows.Media.RotateTransform] -and (Test-CerAnimOn)) {
            $a = New-Object System.Windows.Media.Animation.DoubleAnimation(0.0, 360.0, [System.Windows.Duration]::new([TimeSpan]::FromMilliseconds(850)))
            $a.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever
            $rt.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $a)
        }
    } else {
        if ($rt -is [System.Windows.Media.RotateTransform]) { $rt.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $null) }
        $ctx.Spin.Visibility = 'Collapsed'
    }
}
function Invoke-CerGsItem($ctx, [int]$i) {
    if ($i -lt 0 -or $i -ge $ctx.Rows.Count) { return }
    $it = $ctx.Rows[$i].Tag.Item
    if ($it.Keep) { try { & $it.Act $it.Arg } catch { Show-Toast ('Ne može se izvršiti: ' + $_.Exception.Message) 'err' }; return }      # 3.56.0: radnja u samoj pretrazi
    # 3.56.0: nedavne pretrage - otvoreni rezultat (red iz istorije se pomjera na vrh)
    $q = $ctx.Tb.Text.Trim()
    try {
        if ($null -ne $it.HistE) { $e = $it.HistE; $e.W = (Get-Date).ToString('o'); Add-CerGsHist $e }
        elseif (-not $it.NoHist -and $q -and -not $ctx.Sql) { Add-CerGsHist (New-CerGsHistEntry $it $q $ctx.Scope) }
    } catch { }
    Close-CerSearch $ctx
    $ctx.Mute = $true
    try { $ctx.Tb.Text = '' } finally { $ctx.Mute = $false }
    if ($ctx.Sql) { $ctx.SqlText = '' } else { $ctx.NormText = '' }
    Exit-CerSearchFocus $ctx.Win
    Update-CerSearchPh $ctx
    $state.GsPending = $it
    Invoke-Later $ctx.Win {
        $p = $state.GsPending; $state.GsPending = $null
        if ($null -ne $p) { try { & $p.Act $p.Arg } catch { Show-Toast ('Ne može se otvoriti: ' + $_.Exception.Message) 'err' } }
    }
}
# 3.56.0: lista: prazno polje = nedavne pretrage; SQL = rucni upit; inace rezultati (iz baze stizu kasnije - -Keep zadrzava izbor)
function Update-CerSearch($ctx, [switch]$Keep) {
    if ($null -eq $ctx) { return }
    if ($ctx.Box.Visibility -ne 'Visible') { Close-CerSearch $ctx; return }
    if (-not $ctx.Tb.IsKeyboardFocused -and -not $ctx.Pop.IsOpen) { return }        # pretraga nije aktivna
    $q = $ctx.Tb.Text.Trim()
    $selKey = $null
    if ($Keep -and $ctx.SelManual -and $ctx.Sel -ge 0 -and $ctx.Sel -lt $ctx.Rows.Count) { $o = $ctx.Rows[$ctx.Sel].Tag.Item; $selKey = "$($o.G)|$($o.T)" }      # 3.60.0: samo izbor strelicama
    $ctx.List.Children.Clear(); $ctx.Rows.Clear(); $ctx.Sel = -1
    if ($ctx.Sql) { Add-CerGsSqlRows $ctx $q }
    elseif (-not $q) { Add-CerGsHistRows $ctx }
    elseif ($ctx.IdMode) { Add-CerGsIdRows $ctx $q }                       # 3.59.0: spisak ID-eva
    else {
        $groups = Find-CerSearch $q $ctx.Scope
        $sc = Get-CerGsScope $ctx.Scope
        if ($state.Gs.Loading) { Add-CerGsNote $ctx 'Podaci za pretragu se još pripremaju (kontakti, korisnici, šifarnici, izvještaji) - rezultati se dopunjuju.' }
        $pend = Test-CerGsDbPending $q $ctx.Scope
        $data = @($groups | Where-Object { $_.Key -ne 'art' -and $_.Key -ne 'doc' }).Count
        if ($data -eq 0 -and -not $state.Gs.Loading -and -not $pend) { Add-CerGsNote $ctx ('Nema rezultata za „' + $q + '“' + $(if ($ctx.Scope -ne 'all') { " (vrsta pretrage: $($sc.T))" } else { '' }) + '.') }
        foreach ($g in $groups) {
            Add-CerGsHeader $ctx $g.Title
            foreach ($it in $g.Items) { Add-CerGsRow $ctx $it }
            if ($null -ne $g.MoreAct) {
                $mi = New-CerGsItem $g.Key 0xE712 $(if ($g.MoreT) { [string]$g.MoreT } else { "Prikaži sve rezultate ($($g.Total)) u modulu" }) '' '' $g.MoreAct $q
                $mi.NoHist = $true
                Add-CerGsRow $ctx $mi
            }
        }
        if ($pend) { Add-CerGsNote $ctx 'Tražim u bazi (artikli, dokumenti, narudžbenice)...' }
        elseif ($state.GsDb.Err -and $state.GsDb.Key -eq "$($ctx.Scope)|$q") { Add-CerGsNote $ctx ('Pretraga u bazi nije uspjela: ' + $state.GsDb.Err) 'err' }
    }
    $pick = 0
    if ($selKey) { for ($i = 0; $i -lt $ctx.Rows.Count; $i++) { $o = $ctx.Rows[$i].Tag.Item; if ("$($o.G)|$($o.T)" -eq $selKey) { $pick = $i; break } } }
    if ($ctx.Rows.Count -gt 0) { Set-CerGsSel $ctx $pick -NoScroll }
    if ($null -ne $ctx.Foot) {
        $ctx.Foot.Text = $(if ($ctx.Sql) { 'Enter = pokreni (samo čitanje)  ·  Ctrl+Enter = SQL editor  ·  Esc = nazad na pretragu' }
                           elseif ($ctx.IdMode -and $q) { 'Enter = prikaži sve u Operacije - Artikli  ·  ↑ ↓ = izbor  ·  Esc = obriši / zatvori' }
                           else { '↑ ↓ = izbor  ·  Enter = otvori  ·  Tab = vrsta pretrage  ·  Esc = obriši / zatvori' })
    }
    # prozor rezultata: u traci bar 560 px, centriran ispod polja (ciljna sirina polja i dok se siri); u Launcheru sirine polja
    $bw = $(if (-not $ctx.Hero -and -not [double]::IsNaN($ctx.Box.Width)) { $ctx.Box.Width } else { $ctx.Box.ActualWidth })
    $pw = $(if ($ctx.Hero) { $bw } else { [Math]::Max($bw, 600) })                 # 4.3.0: malo sira lista
    $ctx.Pb.Width = $pw
    $ctx.Pop.HorizontalOffset = ($bw - $pw) / 2 - 18
    if (-not $Keep) { $ctx.Sv.ScrollToTop() }
    if (-not $ctx.Pop.IsOpen) { $ctx.Pop.IsOpen = $true }
    Update-CerGsSpin $ctx
}
# prazno polje: nedavno otvoreni rezultati (najvise 6; uz izabranu vrstu - samo te vrste) i uputstvo
function Add-CerGsHistRows($ctx) {
    $sc = [string]$ctx.Scope
    $all = Get-CerGsHist
    $hs = @($all | Where-Object { [string]$_.G -ne 'sql' -and ($sc -eq 'all' -or [string]$_.Sc -eq $sc -or (Test-CerGsInScope $sc ([string]$_.G))) } | Select-Object -First $GsHistShow)
    if ($hs.Count -gt 0) {
        Add-CerGsHeader $ctx 'Nedavno' 'Obriši istoriju' { Clear-CerGsHist }
        foreach ($e in $hs) { Add-CerGsRow $ctx (New-CerGsHistItem $ctx $e) }
    }
    $s = Get-CerGsScope $sc
    Add-CerGsNote $ctx $(if ($sc -eq 'all') { 'Upiši šta tražiš: broj dokumenta (26-3002-2736), artikal (ident, naziv, barkod), kupca, kontakt, korisnika, SQL prijavu, modul... Tab = vrsta pretrage.' }
                         else { "Vrsta pretrage: $($s.T). Upiši tekst - Tab / Shift+Tab mijenja vrstu, Esc vraća na Sve." })
}
# SQL nacin: pokreni / editor / nedavni SQL upiti
function Add-CerGsSqlRows($ctx, [string]$q) {
    if ($q) {
        $chk = Test-CerSqlManual $q
        if ($chk.Ok) {
            $it = New-CerGsItem 'sqlrun' 0xE768 'Pokreni upit' 'Samo čitanje - rezultat se otvara u novom prozoru' '' { param($a) Show-CerSqlRun $a -Run } $q -Folded
            $it.NoHist = $true; $it.R = 'Enter'
            Add-CerGsRow $ctx $it
        } else { Add-CerGsNote $ctx ('Upit se ne može pokrenuti: ' + $chk.Msg) 'err' }
    } else {
        Add-CerGsNote $ctx 'Ručni SQL upit: upiši SELECT (ili WITH ...) i pritisni Enter - rezultat se otvara u novom prozoru. Samo čitanje: izmjene baze, procedure i transakcije nisu dozvoljene.'
    }
    $ed = New-CerGsItem 'sqled' 0xE70F $(if ($q) { 'Otvori u SQL editoru' } else { 'Otvori SQL editor' }) 'Upit u više redova, rezultati po karticama, izvoz u Excel' '' { param($a) Show-CerSqlRun $a } $q -Folded
    $ed.NoHist = $true; $ed.R = 'Ctrl+Enter'
    Add-CerGsRow $ctx $ed
    $all = Get-CerGsHist
    $hs = @($all | Where-Object { [string]$_.G -eq 'sql' -and [string]$_.Sql } | Select-Object -First $GsHistShow)
    if ($hs.Count -gt 0) {
        Add-CerGsHeader $ctx 'Nedavni SQL upiti' 'Obriši' { Clear-CerGsHist -Sql }
        foreach ($e in $hs) {
            $it = New-CerGsItem 'sql' 0xE943 ([string]$e.T) ([string]$e.S) '' { param($a) Use-CerGsSqlHist $a.C $a.E } @{ C = $ctx; E = $e } -Folded
            $it.Keep = $true; $it.R = Format-CerAgo $e.W
            Add-CerGsRow $ctx $it
        }
    }
}
# SQL iz istorije: jedan red -> u polje (Enter = pokreni); vise redova -> SQL editor
function Use-CerGsSqlHist($ctx, $e) {
    $sql = [string]$e.Sql
    if ($sql -match "[\r\n]") {
        Close-CerSearch $ctx; Exit-CerSearchFocus $ctx.Win
        $state.GsSqlPending = $sql
        Invoke-Later $ctx.Win { $x = $state.GsSqlPending; $state.GsSqlPending = $null; if ($x) { Show-CerSqlRun $x } }
        return
    }
    $ctx.Tb.Text = $sql
    $ctx.Tb.CaretIndex = $sql.Length
    $state.GsTimer.Stop(); Update-CerSearch $ctx
}
# ---------- 3.56.0: vrste pretrage (cipovi) i prekidac SQL ----------
function New-CerGsChip($ctx, $sc) {
    $b = New-Object System.Windows.Controls.Border
    $b.CornerRadius = New-Object System.Windows.CornerRadius(11)
    $b.Padding = New-Object System.Windows.Thickness(10, 3, 10, 4)
    $b.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
    $b.BorderThickness = New-Object System.Windows.Thickness(1)
    $b.Cursor = [System.Windows.Input.Cursors]::Hand
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = [string]$sc.T; $t.FontSize = 12
    $b.Child = $t
    $b.Tag = @{ Ctx = $ctx; K = [string]$sc.K; Text = $t; On = $false }
    $b.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; Set-CerGsScope $s.Tag.Ctx $s.Tag.K })
    $b.Add_MouseEnter({ param($s, $e) if (-not $s.Tag.On) { $s.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlHoverBrush') } })
    $b.Add_MouseLeave({ param($s, $e) if (-not $s.Tag.On) { $s.Background = [System.Windows.Media.Brushes]::Transparent } })
    return $b
}
function Update-CerGsChips($ctx) {
    foreach ($k in @($ctx.Chips.Keys)) {
        $b = $ctx.Chips[$k]
        $on = ($k -eq $ctx.Scope)
        $b.Tag.On = $on
        if ($on) {
            $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentBrush')
            $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'AccentBrush')
            $b.Tag.Text.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'OnAccentBrush')
        } else {
            $b.Background = [System.Windows.Media.Brushes]::Transparent
            $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
            $b.Tag.Text.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
        }
    }
}
function Set-CerGsScope($ctx, [string]$k, [switch]$NoUpdate) {
    if ($null -eq $ctx -or $null -eq $ctx.Chips) { return }
    if (-not $ctx.Chips.ContainsKey($k)) { $k = 'all' }
    $ctx.Scope = $k
    Update-CerGsChips $ctx
    Update-CerGsIdMode $ctx                                                 # 3.59.0: spisak ID-eva samo uz Sve / Artikli
    if ($NoUpdate) { return }
    if ($ctx.Sql) { Set-CerGsSqlMode $ctx $false -NoUpdate }
    if (-not $ctx.Tb.IsKeyboardFocused) { [void]$ctx.Tb.Focus() }
    $state.GsCur = $ctx
    $state.GsTimer.Stop(); Update-CerSearch $ctx
    $state.GsDbTimer.Stop()
    if ($ctx.Tb.Text.Trim()) { $state.GsDbTimer.Start() } else { Stop-CerGsDb }
}
function Move-CerGsScope($ctx, [int]$dir) {
    $keys = [string[]]@($GsScopes | Where-Object { $ctx.Chips.ContainsKey($_.K) } | ForEach-Object { $_.K })
    if ($keys.Count -lt 2) { return }
    $i = [array]::IndexOf($keys, [string]$ctx.Scope)
    $i = ($i + $dir + $keys.Count) % $keys.Count
    Set-CerGsScope $ctx $keys[$i]
}
function New-CerGsSqlSwitch($ctx) {
    $b = New-Object System.Windows.Controls.Border
    $b.Background = [System.Windows.Media.Brushes]::Transparent
    $b.Cursor = [System.Windows.Input.Cursors]::Hand
    $b.Padding = New-Object System.Windows.Thickness(10, 3, 2, 3)
    $b.VerticalAlignment = 'Top'
    $b.ToolTip = "Ručni SQL upit: SQL se piše u polju pretrage (samo čitanje: SELECT, WITH).`nEnter = pokreni - rezultat se otvara u novom prozoru."
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $ctx.Win.FindResource('IconFont'); $ic.Text = [string][char]0xE943; $ic.FontSize = 12; $ic.VerticalAlignment = 'Center'
    $ic.Margin = New-Object System.Windows.Thickness(0, 1, 6, 0)
    $ic.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    $tx = New-Object System.Windows.Controls.TextBlock
    $tx.Text = 'SQL'; $tx.FontSize = 12; $tx.FontWeight = [System.Windows.FontWeights]::SemiBold; $tx.VerticalAlignment = 'Center'
    $tx.Margin = New-Object System.Windows.Thickness(0, 0, 8, 1)
    $tr = New-Object System.Windows.Controls.Border
    $tr.Width = 30; $tr.Height = 17; $tr.CornerRadius = New-Object System.Windows.CornerRadius(8.5); $tr.VerticalAlignment = 'Center'
    $tr.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'SwitchOffBrush')
    $kn = New-Object System.Windows.Shapes.Ellipse
    $kn.Width = 13; $kn.Height = 13; $kn.Fill = [System.Windows.Media.Brushes]::White
    $kn.Margin = New-Object System.Windows.Thickness(2, 0, 2, 0); $kn.HorizontalAlignment = 'Left'; $kn.VerticalAlignment = 'Center'
    $tr.Child = $kn
    [void]$sp.Children.Add($ic); [void]$sp.Children.Add($tx); [void]$sp.Children.Add($tr)
    $b.Child = $sp
    $b.Tag = @{ Ctx = $ctx; Track = $tr; Knob = $kn; Icon = $ic }
    $b.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; $c = $s.Tag.Ctx; Set-CerGsSqlMode $c (-not [bool]$c.Sql) })
    return $b
}
# SQL nacin: tekst svakog nacina se pamti posebno (prekidac ne brise ono sto je upisano)
function Set-CerGsSqlMode($ctx, [bool]$on, [switch]$NoUpdate) {
    if ($null -eq $ctx -or $null -eq $ctx.SqlSw) { return }
    if ([bool]$ctx.Sql -eq $on) { return }
    if ($on) { $ctx.NormText = $ctx.Tb.Text } else { $ctx.SqlText = $ctx.Tb.Text }
    $ctx.Sql = $on
    $t = $ctx.SqlSw.Tag
    if ($on) {
        $t.Track.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentBrush'); $t.Knob.HorizontalAlignment = 'Right'
        $t.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    } else {
        $t.Track.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'SwitchOffBrush'); $t.Knob.HorizontalAlignment = 'Left'
        $t.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    }
    if ($null -ne $ctx.ChipsPanel) { $ctx.ChipsPanel.Opacity = $(if ($on) { 0.45 } else { 1.0 }) }
    $ctx.Mute = $true
    try { $ctx.Tb.Text = $(if ($on) { [string]$ctx.SqlText } else { [string]$ctx.NormText }); $ctx.Tb.CaretIndex = $ctx.Tb.Text.Length } finally { $ctx.Mute = $false }
    if ($on) { $state.GsDbTimer.Stop(); Stop-CerGsDb }
    Update-CerSearchPh $ctx
    Update-CerGsIdMode $ctx
    if ($NoUpdate) { return }
    if (-not $ctx.Tb.IsKeyboardFocused) { [void]$ctx.Tb.Focus() }
    $state.GsCur = $ctx
    $state.GsTimer.Stop(); Update-CerSearch $ctx
    if (-not $on -and $ctx.Tb.Text.Trim()) { $state.GsDbTimer.Stop(); $state.GsDbTimer.Start() }
}
# klik je u polju ili u prozoru rezultata (sadrzaj Popup-a je u svom stablu - provjerava se i logicki roditelj)
function Test-CerGsInside($c, $src) {
    $x = $src
    for ($n = 0; $n -lt 300 -and $null -ne $x; $n++) {
        if ([object]::ReferenceEquals($x, $c.Box) -or [object]::ReferenceEquals($x, $c.Pb)) { return $true }
        $p = $null
        if ($x -is [System.Windows.Media.Visual] -or $x -is [System.Windows.Media.Media3D.Visual3D]) { try { $p = [System.Windows.Media.VisualTreeHelper]::GetParent($x) } catch { } }
        if ($null -eq $p -and $x -is [System.Windows.DependencyObject]) { try { $p = [System.Windows.LogicalTreeHelper]::GetParent($x) } catch { } }
        $x = $p
    }
    return $false
}
$state.GsTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.GsTimer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(1, [int]$state.GsCfg.Kasnjenje))      # Podesavanja - Pretraga
$state.GsTimer.Add_Tick({ $state.GsTimer.Stop(); Update-CerSearch $state.GsCur })
$state.GsSes = 0

$searchFieldXaml = Get-CerText 'xaml\searchField.xaml'
# polje + prozor rezultata + dogadjaji; -Hero = veliko polje u Launcheru (ispod pozdrava, cijela sirina)
# Podesavanja - Pretraga na jednom polju: sjenka, visina i animacija liste rezultata
function Set-CerGsCtxCfg($ctx) {
    if ($null -ne $ctx.Shadow) { $ctx.Shadow.Effect = $(if ($state.GsCfg.Sjenka) { $ctx.ShadowFx } else { $null }) }
    $ctx.Sv.MaxHeight = [double]$state.GsCfg.Lista
    $ctx.Pop.PopupAnimation = $(if (-not $state.GsCfg.Animacija) { [System.Windows.Controls.Primitives.PopupAnimation]::None }
                                else { switch ([string]$state.GsCfg.ListaAnimacija) { 'Postepeno' { [System.Windows.Controls.Primitives.PopupAnimation]::Fade } 'Klizanje' { [System.Windows.Controls.Primitives.PopupAnimation]::Slide } default { [System.Windows.Controls.Primitives.PopupAnimation]::None } } })
}
# promjena u Podesavanjima - Pretraga: odmah na svim poljima (sirina, prsten, oznaka Ctrl K, sjenka, lista, kasnjenje)
function Update-CerGsCfg {
    $state.GsCfg = Get-CerGsCfg
    if ($null -ne $state.GsTimer) { $state.GsTimer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(1, [int]$state.GsCfg.Kasnjenje)) }
    if ($null -ne $state.GsDbTimer) { $state.GsDbTimer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(300, [int]$state.GsCfg.Kasnjenje + 160)) }
    foreach ($c in @($state.GsCtxs)) {
        try {
            Set-CerGsCtxCfg $c
            Update-CerSearchPh $c
            if ($c.Box.IsLoaded) { Update-CerSearchLayout $c }
            if ($null -ne $c.Dim -and $c.Dim.Visibility -eq [System.Windows.Visibility]::Visible) { Show-CerSearchDim $c $true }
        } catch { }
    }
}
# ---------- 3.59.0: spisak ID-eva u polju pretrage ----------
# Zalijepljen spisak (kolona iz Excela, ID-evi odvojeni zarezom, razmakom...) se formatira kao u polju Samo ovi ID-evi
# (Artikli): samo ispravni ID-evi, bez duplikata, odvojeni zarezom. Polje tada zna da je to pretraga po ID-evima (oznaka
# "N ID-eva", rezultati: prikaz u Operacije - Artikli i artikli iz baze redom kao u spisku), a dok je aktivno raste nadolje
# i tekst se prelama (najvise 5 redova u traci, dalje se tekst pomjera). Vrsta pretrage: Sve ili Artikli.
function Update-CerGsIdMode($ctx) {
    if ($null -eq $ctx) { return }
    $l = $null
    if (-not $ctx.Sql -and @('all', 'art') -contains [string]$ctx.Scope) { $l = Get-CerGsIdList $ctx.Tb.Text }
    $ctx.IdList = $l
    $ctx.IdMode = ($null -ne $l)
    $ctx.IdNote = ''
    if ($null -ne $ctx.Count) {
        if ($ctx.IdMode) {
            $n = $l.Ids.Count
            $ctx.CountText.Text = "$n $(if ($n -eq 1) { 'ID' } else { 'ID-eva' })"
            $ctx.Count.Visibility = 'Visible'
        } else { $ctx.Count.Visibility = 'Collapsed' }
    }
    Update-CerGsMulti $ctx
}
# polje u vise redova: spisak ID-eva i polje aktivno. U traci polje raste preko sadrzaja ispod (traka zadrzava visinu):
# poravnanje gore, negativna donja margina (bez odsijecanja) i traka iznad ostatka prozora (ZIndex) dok je polje veliko.
function Update-CerGsMulti($ctx) {
    $on = ([bool]$ctx.IdMode -and $ctx.Tb.IsKeyboardFocused -and -not $ctx.Sql)
    if ($on -eq [bool]$ctx.Multi) { return }
    $ctx.Multi = $on
    $sl = $ctx.SL
    $tb = $ctx.Tb
    if ($on) {
        $c = ($sl.H - 2 * $ctx.Ring.BorderThickness.Top - 2 * $ctx.Field.BorderThickness.Top) / 2
        $lh = $tb.FontSize * $tb.FontFamily.LineSpacing
        $pad = [Math]::Max(2.0, [Math]::Round($c - $lh / 2, 1))
        $tb.TextWrapping = 'Wrap'
        $tb.Margin = New-Object System.Windows.Thickness(0, $pad, 4, $pad)
        $tb.MaxHeight = [Math]::Ceiling($lh * $(if ($ctx.Hero) { 7 } else { 5 }))
        $ih = $ctx.Icon.FontSize * $ctx.Icon.FontFamily.LineSpacing
        $ctx.Icon.VerticalAlignment = 'Top'
        $ctx.Icon.Margin = New-Object System.Windows.Thickness($sl.Icon.Left, [Math]::Max(0, [Math]::Round($c + $sl.Icon.Top / 2 - $ih / 2, 1)), 0, 0)
        foreach ($x in @(@($ctx.Clr, $sl.Clr), @($ctx.Kb, $sl.Kb), @($ctx.Count, $sl.Count), @($ctx.Busy, $sl.Busy))) {
            $el = $x[0]; $m = $x[1]
            if ($null -eq $el) { continue }
            $hh = $(if ([double]::IsNaN($el.Height)) { 13.0 } else { $el.Height })
            $el.VerticalAlignment = 'Top'
            $el.Margin = New-Object System.Windows.Thickness($m.Left, [Math]::Max(0, [Math]::Round($c - $hh / 2, 1)), $m.Right, 0)
        }
        $ctx.Box.Height = [double]::NaN
        $ctx.Box.MinHeight = $sl.H
        if (-not $ctx.Hero) {
            $ctx.Box.VerticalAlignment = 'Top'
            if ($null -ne $ctx.Bar -and $ctx.Bar.Parent -is [System.Windows.Controls.Panel]) { [System.Windows.Controls.Panel]::SetZIndex($ctx.Bar, 50) }
        }
    } else {
        $tb.TextWrapping = 'NoWrap'
        $tb.Margin = $sl.Tb
        $tb.ClearValue([System.Windows.FrameworkElement]::MaxHeightProperty)
        $ctx.Icon.VerticalAlignment = 'Center'; $ctx.Icon.Margin = $sl.Icon
        foreach ($x in @(@($ctx.Clr, $sl.Clr), @($ctx.Kb, $sl.Kb), @($ctx.Count, $sl.Count), @($ctx.Busy, $sl.Busy))) {
            if ($null -eq $x[0]) { continue }
            $x[0].VerticalAlignment = 'Center'; $x[0].Margin = $x[1]
        }
        $ctx.Box.ClearValue([System.Windows.FrameworkElement]::MinHeightProperty)
        $ctx.Box.Height = $sl.H
        $ctx.Box.VerticalAlignment = 'Center'
        if ($null -ne $ctx.Bar) { $ctx.Bar.ClearValue([System.Windows.Controls.Panel]::ZIndexProperty) }
        try { $tb.ScrollToHome() } catch { }
    }
    Set-CerGsBoxMargin $ctx
}
# margine polja u traci: lijevo / desno iz Update-CerSearchLayout, gore / dolje za polje u vise redova
function Set-CerGsBoxMargin($ctx) {
    if ($ctx.Hero) { return }
    $t = 0.0; $b = 0.0
    if ($ctx.Multi -and $null -ne $ctx.Host) {
        $hh = $ctx.Host.ActualHeight
        if ($hh -le 0) { $hh = 52.0 }
        $t = [Math]::Max(0.0, [Math]::Round(($hh - $ctx.SL.H) / 2, 1))
        $b = -480.0
    }
    $ctx.Box.Margin = New-Object System.Windows.Thickness([double]$ctx.MarL, $t, [double]$ctx.MarR, $b)
}
# Ctrl+V u polje pretrage: spisak ID-eva (ili jos ID-eva uz postojeci spisak) -> formatiran spisak; inace obicno lijepljenje
function Invoke-CerGsIdPaste($ctx, $tb, $e, [string]$txt) {
    if ($ctx.Sql -or @('all', 'art') -notcontains [string]$ctx.Scope) { return $false }
    $new = Get-CerIdentList $txt
    if ($new.Ids.Count -eq 0) { return $false }
    $t = $tb.Text; $p0 = $tb.SelectionStart; $p1 = $p0 + $tb.SelectionLength
    $before = $t.Remove($p0, $tb.SelectionLength)
    $old = Get-CerIdentList $before
    if ($before.Trim() -and $old.Bad.Count -gt 0) { return $false }                       # u polju je drugi tekst (npr. naziv)
    # spisak: odvojen novim redom / tabom / zarezom (zaglavlje kolone i sl. se zanemari, ali ID-eva mora biti bar duplo vise),
    # ili samo razmacima kad su svi ID-evi brojevi (tekst kao "NYM-J 3x2.5 mm2" je naziv, ne spisak)
    $sep = ($txt -match '[,;\r\n\t]')
    $num = (@($new.Ids | Where-Object { $_ -notmatch '^\d[\d\-\./]*$' }).Count -eq 0)
    $list = ($new.Ids.Count -ge 2 -and $new.Ids.Count -ge 2 * $new.Bad.Count -and ($sep -or ($new.Bad.Count -eq 0 -and $num)))
    $edge = (($p0 -eq 0 -or $p0 -ge $t.Length -or $t[$p0 - 1] -match '[\s,;]') -and ($p1 -ge $t.Length -or $t[$p1] -match '[\s,;]'))   # ne usred ID-a
    $more = ($null -ne (Get-CerGsIdList $before) -and $new.Bad.Count -eq 0 -and $edge -and ($new.Ids.Count -eq 1 -or $sep -or $num))   # jos ID-eva uz spisak
    if (-not ($list -or $more)) { return $false }
    $all = Get-CerIdentList ($before + "`r`n" + $txt)
    if ($all.Ids.Count -lt 2 -or @($all.Ids | Where-Object { $_ -notmatch '^\d{2}-[0-9A-Za-z]{4}-\d{1,7}$' -and -not $_.Contains('%') }).Count -eq 0) { return $false }
    $e.CancelCommand()
    Set-CerIdentBoxText $tb (Format-CerIdentText $all.Ids $false)
    $add = $all.Ids.Count - $old.Ids.Count
    $ctx.IdNote = "Zalijepljeno: $($new.Ids.Count) $(if ($new.Ids.Count -eq 1) { 'ID' } else { 'ID-eva' })" +
                  $(if ($old.Ids.Count -gt 0) { " (novih $add)" } else { '' }) +
                  $(if ($new.Dup) { ", duplikata preskočeno: $($new.Dup)" } else { '' }) + " - u spisku ukupno $($all.Ids.Count)." +
                  $(if ($new.Bad.Count) { "  Zanemareno, nije ID ($($new.Bad.Count)): $(Format-CerShortList $new.Bad 12)" } else { '' })
    if (-not $ctx.IdMode) { $ctx.IdNote = '' }
    return $true
}
# rezultati za spisak ID-eva: prikaz u Operacije - Artikli (prvi red, Enter), pa artikli iz baze redom kao u spisku
function Add-CerGsIdRows($ctx, [string]$q) {
    $l = $ctx.IdList
    $n = $l.Ids.Count
    $w = $(if ($n -eq 1) { 'ID' } else { 'ID-eva' })
    Add-CerGsHeader $ctx "Pretraga po ID-evima ($n)"
    if ($Perm.Operacije) {
        $it = New-CerGsItem 'art' 0xE8FD "Prikaži $n $w u Operacije - Artikli" 'Operacije  ·  Artikli  ·  polje Samo ovi ID-evi' '' { param($a) Open-CerArtikli $a -Ident } (Format-CerIdentText $l.Ids $false) -Folded
        if ($q.Length -gt 4000) { $it.NoHist = $true }                       # dugacak spisak se ne cuva u nedavnim pretragama
        Add-CerGsRow $ctx $it
    } else { Add-CerGsNote $ctx 'Pretraga artikala po ID-evima je u modulu Operacije (nemaš pristup tom modulu).' }
    if ($ctx.IdNote) { Add-CerGsNote $ctx $ctx.IdNote }
    if ($null -eq (Get-CerGsDbSpec $q $ctx.Scope)) { return }                # pretraga u bazi iskljucena (Podesavanja) ili bez prava
    $h = (Get-CerGsDbHits $q $ctx.Scope)['lart']
    if ($null -ne $h) {
        $found = $h.Items.Count
        Add-CerGsHeader $ctx "Artikli - pronađeno $found od $n"
        $max = $(if ([int]$state.GsCfg.Rezultata -gt 0) { [int]$state.GsCfg.Rezultata } else { 8 })
        if ($ctx.Scope -ne 'all') { $max = [Math]::Max($max, 25) }
        foreach ($x in @($h.Items | Select-Object -First $max)) { Add-CerGsRow $ctx $x.It }
        if ($found -gt $max) { Add-CerGsNote $ctx "... i još $($found - $max) - svi su u prikazu u Operacije - Artikli (prvi red)." }
        if ($h.Miss.Count -gt 0) { Add-CerGsNote $ctx ("Nije pronađeno ($($h.Miss.Count)): " + (Format-CerShortList $h.Miss 20)) 'err' }
    }
    elseif (Test-CerGsDbPending $q $ctx.Scope) { Add-CerGsNote $ctx 'Tražim ID-eve u bazi...' }
    elseif ($state.GsDb.Err -and $state.GsDb.Key -eq "$($ctx.Scope)|$q") { Add-CerGsNote $ctx ('Pretraga u bazi nije uspjela: ' + $state.GsDb.Err) 'err' }
}
function New-CerSearchField($win, [switch]$Hero) {
    $box = [System.Windows.Markup.XamlReader]::Parse($searchFieldXaml)
    $tb = Find-CerNamed $box 'GsText'
    if ($null -eq $tb) { throw 'polje pretrage: GsText nije pronadjen u searchField.xaml' }
    if ($Hero) {
        $box.Width = [double]::NaN; $box.HorizontalAlignment = 'Stretch'; $box.Height = 52
        (Find-CerNamed $box 'GsRing').CornerRadius = New-Object System.Windows.CornerRadius(15)
        foreach ($n in 'GsShadow', 'GsField') { (Find-CerNamed $box $n).CornerRadius = New-Object System.Windows.CornerRadius(12) }
        (Find-CerNamed $box 'GsIconCol').Width = New-Object System.Windows.GridLength(44)
        $ic = (Find-CerNamed $box 'GsIcon'); $ic.FontSize = 17; $ic.Margin = New-Object System.Windows.Thickness(16, 1, 0, 0)
        $tb.FontSize = 15
        $ph = (Find-CerNamed $box 'GsPh'); $ph.FontSize = 15; $ph.Text = 'Pretraži dokumente, artikle, kupce, kontakte, korisnike, SQL prijave, module...'
        (Find-CerNamed $box 'GsKey').Height = 22; (Find-CerNamed $box 'GsKey').Margin = New-Object System.Windows.Thickness(0, 0, 12, 0)
        (Find-CerNamed $box 'GsKeyText').FontSize = 11.5
        (Find-CerNamed $box 'GsClear').Margin = New-Object System.Windows.Thickness(0, 0, 14, 0)
    }
    # rezultati: Popup u prozoru (boje teme), zatvara se kad polje izgubi fokus, prozor se pomjeri ili izgubi fokus
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.PlacementTarget = $box; $pop.Placement = [System.Windows.Controls.Primitives.PlacementMode]::Bottom
    $pop.VerticalOffset = 4; $pop.StaysOpen = $true; $pop.AllowsTransparency = $true
    $pop.PopupAnimation = [System.Windows.Controls.Primitives.PopupAnimation]::None
    $pb = New-Object System.Windows.Controls.Border
    $pb.Margin = New-Object System.Windows.Thickness(18, 0, 18, 22); $pb.Padding = New-Object System.Windows.Thickness(8)
    $pb.CornerRadius = New-Object System.Windows.CornerRadius(14); $pb.BorderThickness = New-Object System.Windows.Thickness(1)
    $pb.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
    $pb.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $sh = New-Object System.Windows.Media.Effects.DropShadowEffect
    $sh.BlurRadius = 24; $sh.ShadowDepth = 8; $sh.Direction = 270; $sh.Opacity = 0.28
    $pb.Effect = $sh
    $sv = New-Object System.Windows.Controls.ScrollViewer
    $sv.MaxHeight = 520; $sv.VerticalScrollBarVisibility = 'Auto'; $sv.HorizontalScrollBarVisibility = 'Disabled'; $sv.Focusable = $false
    $list = New-Object System.Windows.Controls.StackPanel
    $sv.Content = $list
    # 3.56.0: gore vrste pretrage (cipovi) i prekidac SQL, dolje kratko uputstvo za tastaturu
    $dock = New-Object System.Windows.Controls.DockPanel
    $head = New-Object System.Windows.Controls.Grid
    $head.Margin = New-Object System.Windows.Thickness(4, 2, 4, 2)
    $hc0 = New-Object System.Windows.Controls.ColumnDefinition; $hc0.Width = New-Object System.Windows.GridLength(1, 'Star')
    $hc1 = New-Object System.Windows.Controls.ColumnDefinition; $hc1.Width = [System.Windows.GridLength]::Auto
    [void]$head.ColumnDefinitions.Add($hc0); [void]$head.ColumnDefinitions.Add($hc1)
    $wrap = New-Object System.Windows.Controls.WrapPanel
    [void]$head.Children.Add($wrap)
    $sep = New-Object System.Windows.Controls.Border
    $sep.Height = 1; $sep.Margin = New-Object System.Windows.Thickness(2, 0, 2, 4)
    $sep.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardStrokeBrush')
    $foot = New-Object System.Windows.Controls.TextBlock
    $foot.FontSize = 11; $foot.TextTrimming = 'CharacterEllipsis'; $foot.Margin = New-Object System.Windows.Thickness(12, 8, 12, 2)
    $foot.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [System.Windows.Controls.DockPanel]::SetDock($head, [System.Windows.Controls.Dock]::Top)
    [System.Windows.Controls.DockPanel]::SetDock($sep, [System.Windows.Controls.Dock]::Top)
    [System.Windows.Controls.DockPanel]::SetDock($foot, [System.Windows.Controls.Dock]::Bottom)
    [void]$dock.Children.Add($head); [void]$dock.Children.Add($sep); [void]$dock.Children.Add($foot); [void]$dock.Children.Add($sv)
    $pb.Child = $dock; $pop.Child = $pb
    [void]$box.Children.Add($pop)
    $pop.Add_Opened({ param($s, $e) Sync-CerPopupRes $s })                     # 4.2.0: lista u bojama prozora i kad vrh prozora ima svoju boju
    $ctx = @{ Win = $win; Host = $null; Box = $box; Tb = $tb; Ph = (Find-CerNamed $box 'GsPh'); Kb = (Find-CerNamed $box 'GsKey'); Clr = (Find-CerNamed $box 'GsClear')
              Ring = (Find-CerNamed $box 'GsRing'); Icon = (Find-CerNamed $box 'GsIcon'); Pop = $pop; Pb = $pb; List = $list; Sv = $sv; Dim = $null
              Rows = (New-Object System.Collections.ArrayList); Sel = -1; Title = $null; Right = $null; Mute = $false; GsBox = $true
              Hero = [bool]$Hero; BaseW = $null; FocusW = $null; Field = (Find-CerNamed $box 'GsField')
              Shadow = (Find-CerNamed $box 'GsShadow'); ShadowFx = $null
              Busy = (Find-CerNamed $box 'GsBusy'); BusyText = (Find-CerNamed $box 'GsBusyText'); BusySpin = (Find-CerNamed $box 'GsBusySpin'); BusyOn = $false
              Spin = (Find-CerNamed $box 'GsSpin'); SpinOn = $false
              Scope = 'all'; Sql = $false; NormText = ''; SqlText = ''; Chips = @{}; ChipsPanel = $wrap; SqlSw = $null; Foot = $foot; PhText = ''
              Count = (Find-CerNamed $box 'GsCount'); CountText = (Find-CerNamed $box 'GsCountText'); IdMode = $false; IdList = $null; IdNote = ''
              Multi = $false; Bar = $null; MarL = 0.0; MarR = 0.0; SL = $null; SelManual = $false }
    if ($null -ne $ctx.Shadow) { $ctx.ShadowFx = $ctx.Shadow.Effect }
    # 3.59.0: jednoredno polje (vrijednosti za povratak iz polja u vise redova)
    $ctx.SL = @{ H = [double]$box.Height; Tb = $tb.Margin; Icon = $ctx.Icon.Margin; Clr = $ctx.Clr.Margin; Kb = $ctx.Kb.Margin
                 Count = $(if ($null -ne $ctx.Count) { $ctx.Count.Margin } else { $null }); Busy = $(if ($null -ne $ctx.Busy) { $ctx.Busy.Margin } else { $null }) }
    $tb.Tag = $ctx; $box.Tag = $ctx
    $ctx.PhText = $ctx.Ph.Text
    foreach ($sc in $GsScopes) {
        if (-not $sc.On) { continue }
        $chip = New-CerGsChip $ctx $sc
        [void]$wrap.Children.Add($chip)
        $ctx.Chips[$sc.K] = $chip
    }
    Update-CerGsChips $ctx
    if ($Perm.SSMS) {                                                       # rucni SQL upit: samo administrator (kao SSMS)
        $sw = New-CerGsSqlSwitch $ctx
        [System.Windows.Controls.Grid]::SetColumn($sw, 1)
        [void]$head.Children.Add($sw)
        $ctx.SqlSw = $sw
    }
    Set-CerGsCtxCfg $ctx
    $box.Add_SizeChanged({
        param($s, $e)
        $c = $s.Tag
        if ($null -ne $c.Dim -and $c.Dim.Visibility -eq [System.Windows.Visibility]::Visible) { Show-CerSearchDim $c $true }
        if ($e.HeightChanged -and $c.Pop.IsOpen) { $o = $c.Pop.VerticalOffset; $c.Pop.VerticalOffset = $o + 0.5; $c.Pop.VerticalOffset = $o }   # 3.59.0: lista ispod polja koje raste
    })
    if (-not $Hero) {
        $box.ToolTip = 'Pretraga cijele aplikacije (Ctrl+K)'
        [System.Windows.Controls.ToolTipService]::SetInitialShowDelay($box, 900)
    }
    # klik bilo gdje u polje (i na lupu / tekst "Pretrazi") stavlja kursor u polje; X brise tekst
    $ctx.Field.Add_MouseLeftButtonDown({
        param($s, $e)
        foreach ($cc in $state.GsCtxs) {
            if ([object]::ReferenceEquals($cc.Field, $s) -and -not $cc.Tb.IsKeyboardFocused) { [void]$cc.Tb.Focus(); $e.Handled = $true }
            elseif ([object]::ReferenceEquals($cc.Field, $s) -and $cc.Multi) { $e.Handled = $true }        # 3.59.0: veliko polje - bez pomjeranja prozora
        }
    })
    $ctx.Clr.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true
        foreach ($cc in $state.GsCtxs) { if ([object]::ReferenceEquals($cc.Clr, $s)) { $cc.Tb.Clear(); [void]$cc.Tb.Focus() } } })
    $tb.Add_TextChanged({
        param($s, $e)
        $c = $s.Tag
        Update-CerSearchPh $c
        Update-CerGsIdMode $c                                               # 3.59.0: spisak ID-eva
        $c.SelManual = $false                                               # 3.60.0: novi tekst - opet podrazumijevani izbor
        if ($c.Mute) { return }
        $state.GsCur = $c
        $state.GsTimer.Stop(); $state.GsTimer.Start()                      # 3.56.0: i prazno polje (nedavne pretrage)
        if (-not $c.Sql) {                                                  # pretraga u bazi kad se kucanje smiri
            $state.GsDbTimer.Stop()
            if ($s.Text.Trim()) { $state.GsDbTimer.Start() } else { Stop-CerGsDb }
        }
    })
    $tb.Add_GotKeyboardFocus({
        param($s, $e)
        $c = $s.Tag
        $state.GsCur = $c
        $state.GsSes++                                                      # nova pretraga: male tabele (kontakti, problemi) se citaju ponovo
        Update-CerSearchPh $c
        Set-CerSearchWidth $c $true
        Update-CerGsMulti $c
        Show-CerSearchDim $c $true
        if (-not $state.Gs.Loaded -and -not $state.Gs.Loading) { Invoke-Later $c.Win { Initialize-CerSearchData } }
        Update-CerSearch $c                                                 # 3.56.0: odmah - vrste pretrage i nedavne pretrage
        if ($s.Text.Trim() -and -not $c.Sql) { $state.GsDbTimer.Stop(); $state.GsDbTimer.Start() }
    })
    # izlaz iz polja (klik van, Esc, otvoren rezultat): lista se zatvori, vrsta pretrage se vrati na Sve, SQL nacin se iskljuci
    $tb.Add_LostKeyboardFocus({
        param($s, $e)
        $c = $s.Tag
        Update-CerSearchPh $c; Close-CerSearch $c; Show-CerSearchDim $c $false; Set-CerSearchWidth $c $false
        $state.GsDbTimer.Stop()
        if ($c.Scope -ne 'all') { Set-CerGsScope $c 'all' -NoUpdate }
        if ($c.Sql) { Set-CerGsSqlMode $c $false -NoUpdate }
        Update-CerGsMulti $c
    })
    $tb.Add_PreviewKeyDown({
        param($s, $e)
        $c = $s.Tag
        $mods = [System.Windows.Input.Keyboard]::Modifiers
        switch ($e.Key) {
            'Down'   { if ($c.Pop.IsOpen) { Set-CerGsSel $c ($c.Sel + 1); $c.SelManual = $true } else { Update-CerSearch $c }; $e.Handled = $true }
            'Up'     { if ($c.Pop.IsOpen) { Set-CerGsSel $c ($c.Sel - 1); $c.SelManual = $true }; $e.Handled = $true }
            'Tab'    {                                                       # 3.56.0: vrsta pretrage (Shift+Tab = prethodna)
                $e.Handled = $true
                if (-not $c.Sql) { Move-CerGsScope $c $(if ($mods -band [System.Windows.Input.ModifierKeys]::Shift) { -1 } else { 1 }) }
            }
            'Return' {
                $e.Handled = $true
                if ($state.GsTimer.IsEnabled) { $state.GsTimer.Stop(); Update-CerSearch $c }      # Enter odmah poslije kucanja
                if ($c.Sql -and ($mods -band [System.Windows.Input.ModifierKeys]::Control)) {     # SQL: Ctrl+Enter = editor
                    for ($i = 0; $i -lt $c.Rows.Count; $i++) { if ($c.Rows[$i].Tag.Item.G -eq 'sqled') { Invoke-CerGsItem $c $i; return } }
                    return
                }
                if ($c.Pop.IsOpen -and $c.Sel -ge 0) { Invoke-CerGsItem $c $c.Sel }
            }
            'Escape' {                                                       # tekst -> SQL nacin -> vrsta pretrage -> izlaz
                $e.Handled = $true
                if ($s.Text) { $s.Clear() }
                elseif ($c.Sql) { Set-CerGsSqlMode $c $false }
                elseif ($c.Scope -ne 'all') { Set-CerGsScope $c 'all' }
                else { Exit-CerSearchFocus $c.Win }
            }
        }
    })
    # 3.56.0: SQL u vise redova (lijepljenje u SQL nacinu) - otvara se SQL editor (polje u traci je jednoredno)
    # 3.59.0: spisak ID-eva - formatira se kao u polju Samo ovi ID-evi (Invoke-CerGsIdPaste)
    [System.Windows.DataObject]::AddPastingHandler($tb, [System.Windows.DataObjectPastingEventHandler]{
        param($s, $e)
        $c = $s.Tag
        if ($null -eq $c) { return }
        $txt = $null
        try { $txt = [string]$e.DataObject.GetData([System.Windows.DataFormats]::UnicodeText) } catch { }
        if (-not $txt) { return }
        if (-not $c.Sql) { try { [void](Invoke-CerGsIdPaste $c $s $e $txt) } catch { }; return }
        if ($txt -notmatch "[\r\n]") { return }
        $e.CancelCommand()
        $full = $s.Text.Substring(0, $s.SelectionStart) + $txt + $s.Text.Substring($s.SelectionStart + $s.SelectionLength)
        Close-CerSearch $c; Exit-CerSearchFocus $c.Win
        $state.GsSqlPending = $full
        Invoke-Later $c.Win { $x = $state.GsSqlPending; $state.GsSqlPending = $null; if ($x) { Show-CerSqlRun $x } }
    })
    return $ctx
}
# zajednicko za prozor: zatamnjenje, zatvaranje rezultata, Ctrl+K (i kad je taster vec obradjen), fokus na prozor kad ga nema
function Register-CerSearchWindow($win, $ctx) {
    try { $ctx.Dim = Add-CerDimLayer $win } catch { $ctx.Dim = $null }
    [void]$state.GsCtxs.Add($ctx)
    # 3.56.0: prozor izgubi fokus (drugi program, Alt+Tab) - pretraga se ugasi i ne vraca se sama kad se prozor ponovo aktivira
    $win.Add_Deactivated({
        param($s, $e)
        $c = Get-CerGsCtx $s
        Close-CerSearch $c
        if ($null -eq $c) { return }
        $state.GsDeact = $c
        Invoke-Later $s {
            $x = $state.GsDeact; $state.GsDeact = $null
            if ($null -eq $x -or (Test-CerWinActive $x.Win)) { return }
            try { if ([object]::ReferenceEquals([System.Windows.Input.FocusManager]::GetFocusedElement($x.Win), $x.Tb)) { [System.Windows.Input.FocusManager]::SetFocusedElement($x.Win, $null) } } catch { }
        }
    })
    # 3.56.0: klik bilo gdje van polja i liste rezultata (i bez zatamnjenja, i desnim / srednjim dugmetom) gasi pretragu
    $md = [System.Windows.Input.MouseButtonEventHandler]{
        param($s, $e)
        $c = Get-CerGsCtx $s
        if ($null -eq $c -or -not ($c.Tb.IsKeyboardFocused -or $c.Pop.IsOpen)) { return }
        if (Test-CerGsInside $c $e.OriginalSource) { return }
        Close-CerSearch $c
        if ($c.Tb.IsKeyboardFocused) { Exit-CerSearchFocus $s }
    }
    $win.AddHandler([System.Windows.UIElement]::PreviewMouseDownEvent, $md, $true)
    $win.Add_LocationChanged({ param($s, $e) Close-CerSearch (Get-CerGsCtx $s) })
    # prozor bez fokusiranog elementa (npr. poslije klika na traku): kad se smiri, fokus na prozor - da tastatura (Ctrl+K) stize
    $win.Add_Activated({
        param($s, $e)
        $state.GsFocusWin = $s
        Invoke-Later $s { $w = $state.GsFocusWin; $state.GsFocusWin = $null; if ($null -ne $w -and $w.IsActive -and $null -eq [System.Windows.Input.Keyboard]::FocusedElement -and -not ([object]::ReferenceEquals($w, $lnWin) -and $null -ne $state.CerPageWin -and $state.CerPageWin.IsVisible)) { try { [void][System.Windows.Input.Keyboard]::Focus($w) } catch { } } }
    })
    # rezerva za Ctrl+K (glavni put je CerKeys, prije WPF-a): i kad je taster vec obradjen, i kao System / IME taster
    $h = [System.Windows.Input.KeyEventHandler]{
        param($s, $e)
        $k = $e.Key
        if ($k -eq [System.Windows.Input.Key]::System) { $k = $e.SystemKey } elseif ($k -eq [System.Windows.Input.Key]::ImeProcessed) { $k = $e.ImeProcessedKey }
        if ($k -ne [System.Windows.Input.Key]::K -or -not $state.GsCfg.CtrlK) { return }
        if (-not ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { return }
        $c = Get-CerGsCtx $s
        if ($null -eq $c) { $c = Get-CerActiveGsCtx }
        if (-not (Test-CerGsReady $c)) { return }
        $e.Handled = $true
        Enter-CerSearch $c
    }
    $win.AddHandler([System.Windows.UIElement]::PreviewKeyDownEvent, $h, $true)
    Update-CerSearchPh $ctx
}
# polje pretrage spremno za Ctrl+K: prozor vidljiv, polje prikazano (u uskom prozoru polje je sakriveno)
function Test-CerGsReady($c) {
    return ($null -ne $c -and $null -ne $c.Win -and $c.Win.IsVisible -and $c.Box.Visibility -eq [System.Windows.Visibility]::Visible -and $c.Tb.IsEnabled)
}
# polje u aktivnom prozoru (Launcher ili modul)
function Get-CerActiveGsCtx {
    foreach ($c in $state.GsCtxs) { if ($null -ne $c.Win -and (Test-CerWinActive $c.Win) -and (Test-CerGsReady $c)) { return $c } }
    return $null
}
# Ctrl+K: kursor u polje, postojeci tekst oznacen (kucanjem se zamijeni)
function Enter-CerSearch($c) {
    if (-not $c.Tb.IsKeyboardFocused) {
        [void]$c.Tb.Focus()
        if (-not $c.Tb.IsKeyboardFocused) { [void][System.Windows.Input.Keyboard]::Focus($c.Tb) }
    }
    $c.Tb.SelectAll()
}
# polje na sredini trake modula
function Add-CerSearchBox($win, $themeBtn) {
    $bar = $win.FindName('TitleBar')
    if ($bar -isnot [System.Windows.Controls.Border] -or $null -eq $bar.Child -or $null -eq $themeBtn) { return }
    $right = $themeBtn.Parent
    $inner = $(if ($null -ne $right) { $right.Parent } else { $null })
    if ($inner -isnot [System.Windows.Controls.Grid]) { return }
    $titleSp = $null
    $tc = $inner.ColumnDefinitions.Count - 2
    foreach ($ch in $inner.Children) { if ($ch -is [System.Windows.Controls.StackPanel] -and [System.Windows.Controls.Grid]::GetColumn($ch) -eq $tc) { $titleSp = $ch } }
    if ($null -ne $titleSp) { foreach ($t in $titleSp.Children) { if ($t -is [System.Windows.Controls.TextBlock]) { $t.TextTrimming = 'CharacterEllipsis' } } }
    $ctx = New-CerSearchField $win
    $old = $bar.Child
    $bar.Child = $null
    $hostG = New-Object System.Windows.Controls.Grid
    [void]$hostG.Children.Add($old)
    [void]$hostG.Children.Add($ctx.Box)
    $bar.Child = $hostG
    $ctx.Host = $hostG; $ctx.Title = $titleSp; $ctx.Right = $right; $ctx.Bar = $bar
    $hostG.Tag = $ctx
    $hostG.Add_SizeChanged({ param($s, $e) Update-CerSearchLayout $s.Tag })
    $right.Add_SizeChanged({ param($s, $e) $c = Get-CerGsCtx ([System.Windows.Window]::GetWindow($s)); if ($null -ne $c) { Update-CerSearchLayout $c } })
    Register-CerSearchWindow $win $ctx
}

# ---------- 3.70.0: zajednicki bocni meni (xaml\rail.xaml) i kartice Pocetne ----------
# Jedan spisak stavki ($CerSideItems) za bocni meni svih stranica i za kartice Pocetne: grupe Operacije, Pantheon (4.2.0; stranice
# Operacija su stavke menija - unutrasnji meni Operacija se sklanja), Tim i alati; dolje Podesavanja. Sifarnici i Kompanija
# imaju podstavke (njihove sekcije) koje se vide na njihovoj stranici; unutrasnji meni i tu se sklanja (Ctrl+1..5 rade i dalje).
# Bocni meni se pravi kad se stranica prvi put prikaze (Initialize-CerSide) - jedan XamlReader po prozoru, bez sporog
# pravljenja dugme po dugme. Polje "Pretrazi meni" suzava stavke (i podstavke svih modula).
$CerSideW = 236                                                              # pocetna sirina (dizajn); 4.8.2: trenutna je $state.SideW
$CerSideMin = 180.0; $CerSideMax = 420.0; $CerSideIco = 56.0                  # 4.8.2: granice prevlacenja i sirina skupljenog menija (samo ikone)
$sideXamlTpl = Get-CerText 'xaml\rail.xaml'
# stavke ListBox-a (unutrasnji meni): tekst i ikonica iz sadrzaja stavke
function Get-CerNavItems($lb) {
    $r = New-Object System.Collections.ArrayList
    if ($null -eq $lb) { return , $r }
    $i = 0
    foreach ($it in $lb.Items) {
        $t = ''; $g = 0
        if ($it -is [System.Windows.Controls.ListBoxItem] -and $it.Content -is [System.Windows.Controls.Panel]) {
            $tbs = @($it.Content.Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] })
            if ($tbs.Count -ge 2) { $t = [string]$tbs[$tbs.Count - 1].Text; if (([string]$tbs[0].Text).Length -eq 1) { $g = [int][char]([string]$tbs[0].Text)[0] } }
        }
        [void]$r.Add(@{ T = $t; G = $g; Lbi = $it; Idx = $i })
        $i++
    }
    return , $r
}
$CerSideItems = New-Object System.Collections.ArrayList
function Add-CerSideItem([hashtable]$d) {
    $d.N = $CerSideItems.Count
    if (-not $d.Kind) { $d.Kind = 'item' }
    $d.Name = $(switch ($d.Kind) { 'hdr' { "SbH$($d.N)" } 'sub' { "SbS$($d.N)" } default { "SbI$($d.N)" } })
    $d.F = ConvertTo-CerFoldRaw ("$($d.T) $($d.K) $($d.PT)")
    [void]$CerSideItems.Add($d)
}
$CerOPageInfo = @{
    A = @('Spisak idenata: webshop, brend, klasifikacije i druge izmjene.', '#E07F0A', 'artikli ident webshop brend klasifikacija naziv')
    P = @('Slike artikala: dodavanje, provjera i izvoz.', '#D4537E', 'slike fotografije')
    D = @('Računi i dokumenti: nosilac troška, kupac, PDF i štampa.', '#378ADD', 'dokumenti racuni fakture nosilac troska kupac')
    O = @('Narudžbenice po periodu, kupcu i broju.', '#1D9E75', 'narudzbenice narudzbe')
    R = @('Izvještaji komercijalistima: pravila, raspored i slanje.', '#7F77DD', 'izvjestaji komercijalisti pravila slanje raspored')
    C = @('Cijene po objektima, nivelacije, uvoz i uklanjanje akcija.', '#D85A30', 'cijene akcije nivelacije popust')
    L = @('Ko je šta radio u Pantheonu: prijave, otvaranja, ispisi.', '#888780', 'logovi log izmjene dnevnik')
}
function Initialize-CerSideItems {
    $CerSideItems.Clear()
    Add-CerSideItem @{ Act = 'home'; Id = 'home'; T = 'Početna'; G = 0xE80F; K = 'pocetna launcher'; Tip = 'Početna: pregled, kartice i stanje' }
    # 4.2.0: grupa Operacije prva (iznad grupe Pantheon) - u bocnom meniju i u karticama Pocetne
    Add-CerSideItem @{ Kind = 'hdr'; T = 'Operacije' }
    foreach ($s in (Get-CerNavItems $oNav)) {
        if (-not $s.T -or $s.Idx -ge $OPageKeys.Count) { continue }
        $k = [string]$OPageKeys[$s.Idx]; $inf = $CerOPageInfo[$k]
        Add-CerSideItem @{ Act = 'page'; Id = "O:$k"; Mod = 'Operacije'; Page = $k; T = $s.T; G = $s.G; Lbi = $s.Lbi; K = "operacije $(if ($inf) { $inf[2] })"
                           D = $(if ($inf) { $inf[0] } else { '' }); C = $(if ($inf) { $inf[1] } else { '#E07F0A' }) }
    }
    Add-CerSideItem @{ Kind = 'hdr'; T = 'Pantheon' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Sesije'; Mod = 'Sesije'; T = 'Sesije i odjava'; G = 0xE716; K = 'sesije odjava prijavljeni korisnici'; D = 'Ko je prijavljen u Pantheon, odjava i automatska odjava.'; C = '#7F77DD' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Zalihe'; Mod = 'Zalihe'; T = 'Negativne zalihe'; G = 0xE719; K = 'negativne zalihe minus skladista'; D = 'Dozvola rada u minusu po skladištima.'; C = '#1D9E75' }
    foreach ($x in @(@('Sifarnici', 'Šifarnici', 0xE8F1, 'sifarnici', 'Korisnici, objekti, kupci, kontakt osobe, SQL prijave i načini dostave.', '#D85A30', $kNav),
                     @('Kompanija', 'Kompanija', 0xE731, 'kompanija firma', 'Podaci firme, zaglavlje ispisa i oblici ispisa.', '#00897B', $fNav))) {
        Add-CerSideItem @{ Act = 'mod'; Id = $x[0]; Mod = $x[0]; T = $x[1]; G = $x[2]; K = $x[3]; D = $x[4]; C = $x[5]; HasSub = $true }
        foreach ($s in (Get-CerNavItems $x[6])) {
            if (-not $s.T) { continue }
            Add-CerSideItem @{ Kind = 'sub'; Act = 'sub'; Mod = $x[0]; Parent = $x[0]; PT = $x[1]; T = $s.T; G = $s.G; Lb = $x[6]; Lbi = $s.Lbi; Idx = $s.Idx; K = '' }
        }
    }
    Add-CerSideItem @{ Kind = 'hdr'; T = 'Tim i alati' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Kontakti'; Mod = 'Kontakti'; T = 'Kontakti'; G = 0xE77B; K = 'kontakti telefoni email kolege'; D = 'Kolege: brojevi, e-mail, odjeljenja i paketi.'; C = '#1E88E5' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Mreza'; Mod = 'Mreza'; T = 'Računari na mreži'; G = 0xE968; K = 'racunari na mrezi mreza ip adresa ping upaljeni lokacije uredjaji stampaci'; D = 'Koji su računari upaljeni, po lokacijama.'; C = '#00897B' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Problemi'; Mod = 'Problemi'; T = 'Problemi i rješenja'; G = 0xE82F; K = 'problemi rjesenja baza znanja'; D = 'Baza znanja za česte tehničke probleme.'; C = '#B8860B' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'SSMS'; Mod = 'SSMS'; T = 'Pokreni SSMS'; G = 0xE943; K = 'ssms sql server management studio'; Ext = $true; D = 'SQL Server Management Studio (posebna aplikacija).'; C = '#378ADD' }
    Add-CerSideItem @{ Act = 'mod'; Id = 'Podesavanja'; Mod = 'Podesavanja'; T = 'Podešavanja'; G = 0xE713; K = 'podesavanja tema server baza izgled'; Bottom = $true; Tip = 'Tema, server i baza, objekti za zalihe, slike artikla, polja po želji' }
    $state.SideXaml = $null
}
# XAML bocnog menija (jednom): stavke se umecu u sablon
function Get-CerSideXaml {
    if ($null -ne $state.SideXaml) { return $state.SideXaml }
    $e = { param($v) [System.Security.SecurityElement]::Escape([string]$v) }
    $sbI = New-Object System.Text.StringBuilder; $sbB = New-Object System.Text.StringBuilder
    foreach ($it in $CerSideItems) {
        $g = $(if ([int]$it.G -gt 0) { '&#x{0:X4};' -f [int]$it.G } else { '' })          # bez ikonice: prazno (&#x0; nije dozvoljen)
        if ($it.Kind -eq 'hdr') {
            $x = "<TextBlock x:Name=""$($it.Name)"" Text=""$(& $e ([string]$it.T).ToUpper())"" FontSize=""10.5"" FontWeight=""SemiBold"" Margin=""10,14,0,6"" Foreground=""{DynamicResource MutedBrush}""/>"
        } elseif ($it.Kind -eq 'sub') {
            $x = "<Button x:Name=""$($it.Name)"" Style=""{DynamicResource SideSubButton}"" ToolTip=""$(& $e "$($it.PT) - $($it.T)")""><Grid><Grid.ColumnDefinitions><ColumnDefinition Width=""24""/><ColumnDefinition Width=""*""/></Grid.ColumnDefinitions>" +
                 "<TextBlock FontFamily=""{DynamicResource IconFont}"" Text=""$g"" FontSize=""12"" Opacity=""0.8"" VerticalAlignment=""Center""/>" +
                 "<TextBlock Grid.Column=""1"" Text=""$(& $e $it.T)"" VerticalAlignment=""Center"" TextTrimming=""CharacterEllipsis""/></Grid></Button>"
        } else {
            $tip = $(if ($it.Tip) { $it.Tip } elseif ($it.D) { $it.D } else { $it.T })
            $right = $(if ($it.Ext) { "<TextBlock Grid.Column=""2"" FontFamily=""{DynamicResource IconFont}"" Text=""&#xE8A7;"" FontSize=""10"" Opacity=""0.55"" VerticalAlignment=""Center""/>" } else { '' })
            $x = "<Button x:Name=""$($it.Name)"" Style=""{DynamicResource SideNavButton}"" ToolTip=""$(& $e $tip)""><Grid><Grid.ColumnDefinitions><ColumnDefinition Width=""28""/><ColumnDefinition Width=""*""/><ColumnDefinition Width=""Auto""/></Grid.ColumnDefinitions>" +
                 "<TextBlock FontFamily=""{DynamicResource IconFont}"" Text=""$g"" FontSize=""15"" VerticalAlignment=""Center""/>" +
                 "<TextBlock Grid.Column=""1"" Text=""$(& $e $it.T)"" VerticalAlignment=""Center"" TextTrimming=""CharacterEllipsis""/>$right</Grid></Button>"
        }
        if ($it.Bottom) { [void]$sbB.Append($x) } else { [void]$sbI.Append($x) }
    }
    $state.SideXaml = $sideXamlTpl.Replace('<!-- ITEMS -->', $sbI.ToString()).Replace('<!-- BOTTOM -->', $sbB.ToString())
    return $state.SideXaml
}
# ---------- 4.8.2: bocni meni - skupi na ikone (dugme, Ctrl+B) i sirina (prevlacenje desne ivice) ----------
# Vazi za sve prozore koji imaju meni i pamti se u config.ini [Izgled] MeniSirina / MeniSkupljen. Skupljen meni: ikone, naziv je u
# opisu (tooltip), grupe odvojene crtom, podstavke bez uvlacenja, odjava ispod inicijala; polja Pretrazi meni nema.
function Get-CerSideMaxW {
    $w = 0.0; try { $w = [double]$lnWin.ActualWidth } catch { }
    if ($w -le 0) { return $CerSideMax }
    return [Math]::Max($CerSideMin, [Math]::Min($CerSideMax, [Math]::Floor($w * 0.4)))
}
function Set-CerSideLook($sb) {
    if ($null -eq $sb -or $null -eq $sb.Root) { return }
    $col = [bool]$state.SideCol; $r = $sb.Root
    $w = $(if ($col) { $CerSideIco } else { [Math]::Min([double]$state.SideW, (Get-CerSideMaxW)) })
    $r.Width = $w
    if ($sb.LookCol -ne $col) {                                               # izgled se mijenja samo kad se meni skupi / prosiri (ne pri prevlacenju)
        $sb.LookCol = $col
        if ($col -and $sb.Find.Text) { $sb.Find.Text = '' }
        Show-Visible $r.FindName('SbFindBox') (-not $col)
        $r.FindName('SbCaption').Visibility = $(if ($col) { [System.Windows.Visibility]::Hidden } else { [System.Windows.Visibility]::Visible })   # visina zaglavlja ostaje
        $r.FindName('SbFindRow').Margin = $(if ($col) { [System.Windows.Thickness]::new(0, 0, 0, 10) } else { [System.Windows.Thickness]::new(12, 0, 8, 10) })
        $tg = $r.FindName('SbToggle')
        $tg.Margin = $(if ($col) { [System.Windows.Thickness]::new(0) } else { [System.Windows.Thickness]::new(4, 0, 0, 0) })
        [System.Windows.Controls.Grid]::SetColumn($tg, $(if ($col) { 0 } else { 1 })); [System.Windows.Controls.Grid]::SetColumnSpan($tg, $(if ($col) { 2 } else { 1 }))
        $tg.HorizontalAlignment = $(if ($col) { [System.Windows.HorizontalAlignment]::Center } else { [System.Windows.HorizontalAlignment]::Right })
        $tg.ToolTip = $(if ($col) { 'Proširi meni (Ctrl+B)' } else { 'Skupi meni na ikone (Ctrl+B)' })
        # korisnik: ime i licenca se sklone, odjava ide ispod inicijala
        Show-Visible $r.FindName('SbUserTxt') (-not $col)
        $r.FindName('SbUserRow').Margin = $(if ($col) { [System.Windows.Thickness]::new(0, 8, 0, 0) } else { [System.Windows.Thickness]::new(6, 8, 0, 0) })
        $av = $r.FindName('SbAvatar'); $lo = $r.FindName('SbLogout')
        [System.Windows.Controls.Grid]::SetColumnSpan($av, $(if ($col) { 3 } else { 1 }))
        [System.Windows.Controls.Grid]::SetRow($lo, $(if ($col) { 1 } else { 0 })); [System.Windows.Controls.Grid]::SetColumn($lo, $(if ($col) { 0 } else { 2 }))
        [System.Windows.Controls.Grid]::SetColumnSpan($lo, $(if ($col) { 3 } else { 1 }))
        $lo.Margin = $(if ($col) { [System.Windows.Thickness]::new(0, 6, 0, 0) } else { [System.Windows.Thickness]::new(0) })
        $av.ToolTip = $(if ($col) { "$($r.FindName('SbUser').Text)`r`n$($r.FindName('SbRole').Text)" } else { $null })
        foreach ($it in $CerSideItems) {
            if ($it.Kind -eq 'hdr') {                                         # naziv grupe -> tanka crta
                $h = $sb.Hdr[$it.N]; if ($null -eq $h) { continue }
                if ($col) { $h.Text = ''; $h.Height = 1; $h.Margin = [System.Windows.Thickness]::new(6, 8, 6, 8); $h.SetResourceReference([System.Windows.Controls.TextBlock]::BackgroundProperty, 'CardStrokeBrush') }
                else { $h.Text = ([string]$it.T).ToUpper(); $h.ClearValue([System.Windows.FrameworkElement]::HeightProperty); $h.Margin = [System.Windows.Thickness]::new(10, 14, 0, 6); $h.ClearValue([System.Windows.Controls.TextBlock]::BackgroundProperty) }
                continue
            }
            $b = $sb.Btn[$it.N]; if ($null -eq $b) { continue }
            if (-not $sb.Tips.ContainsKey($it.N)) { $sb.Tips[$it.N] = $b.ToolTip }
            $b.ToolTip = $(if ($col) { $d = $(if ($it.D) { $it.D } else { [string]$it.Tip }); [string]$it.T + $(if ($d) { "`r`n$d" } else { '' }) } else { $sb.Tips[$it.N] })
            if ($it.Kind -eq 'sub') { if ($col) { $b.Margin = [System.Windows.Thickness]::new(0, 0, 0, 1) } else { $b.ClearValue([System.Windows.FrameworkElement]::MarginProperty) } }
        }
        try { Update-CerSideBrand $sb } catch { }
    }
    # najmanja sirina prozora prati meni (stranica zadrzava svoju)
    try { $sb.Win.MinWidth = [Math]::Max(400.0, [Math]::Min($CerMinW - $CerSideW + $w, [System.Windows.SystemParameters]::WorkArea.Width - 16)) } catch { }
}
# $w = nova sirina ($null = ista), $col = skupljen ($null = isto); -Save upisuje u config.ini (samo promjenu)
function Set-CerSide($w = $null, $col = $null, [switch]$Save) {
    if ($null -ne $w) { $state.SideW = [Math]::Round([Math]::Max($CerSideMin, [Math]::Min([double]$w, (Get-CerSideMaxW)))) }
    if ($null -ne $col) { $state.SideCol = [bool]$col }
    foreach ($sb in @($state.Side.Values)) { Set-CerSideLook $sb }
    if ($Save) {
        $kv = [ordered]@{ 'Izgled/MeniSirina' = $(if ([int]$state.SideW -eq $CerSideW) { '' } else { [string][int]$state.SideW }); 'Izgled/MeniSkupljen' = $(if ($state.SideCol) { '1' } else { '' }) }
        $chg = [ordered]@{}
        foreach ($k in $kv.Keys) { if ([string]$state.IniSaved[$k] -cne [string]$kv[$k]) { $chg[$k] = $kv[$k] } }
        if ($chg.Count -gt 0 -and (Update-IniFile $IniFile $chg)) { foreach ($k in $chg.Keys) { $state.IniSaved[$k] = [string]$chg[$k] } }
    }
}
# prevlacenje desne ivice: sirina prati mis; ispod 140 px meni se skupi, a iz skupljenog se prosiri povlacenjem udesno
function Move-CerSideGrip($sb, [double]$dx) {
    $want = [double]$sb.Root.ActualWidth + $dx
    if ($want -lt 140) { if (-not $state.SideCol) { Set-CerSide $null $true } }
    else { Set-CerSide $want $false }
}
# licenca i skrivene stavke unutrasnjeg menija
function Test-CerSideOn($it) {
    if ($it.Act -eq 'home') { return $true }
    $m = Get-CerMod $it.Mod
    if ($null -eq $m -or -not $m.On) { return $false }
    if ($null -ne $it.Lbi -and $it.Lbi.Visibility -ne [System.Windows.Visibility]::Visible) { return $false }
    return $true
}
$state.Side = @{}
function Get-CerSideOf($el) {
    try { $w = [System.Windows.Window]::GetWindow($el); if ($null -ne $w) { return $state.Side[(Get-CerId $w)] } } catch { }
    return $null
}
# bocni meni u prozor: lijevo meni, desno dosadasnji sadrzaj (traka i stranica); uvecanje prikaza ide na novi korijen
function Add-CerSideToWin($win, $side) {
    $macRoot = ($win.Content -is [System.Windows.Controls.Border] -and [string]$win.Content.Tag -eq 'MacRoot')
    $old = $(if ($macRoot) { $win.Content.Child } else { $win.Content })
    if ($old -isnot [System.Windows.FrameworkElement]) { throw 'prozor nema sadrzaj za bocni meni' }
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = [System.Windows.GridLength]::Auto
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $g.ColumnDefinitions.Add($c0); $g.ColumnDefinitions.Add($c1)
    if ($macRoot) { $win.Content.Child = $null }
    else {
        $win.Content = $null
        if ($null -ne $old.LayoutTransform -and -not $old.LayoutTransform.Value.IsIdentity) { $g.LayoutTransform = $old.LayoutTransform; $old.LayoutTransform = $null }
    }
    [System.Windows.Controls.Grid]::SetColumn($old, 1)
    [void]$g.Children.Add($side); [void]$g.Children.Add($old)
    if ($macRoot) { $win.Content.Child = $g } else { $win.Content = $g }
    if ([object]::ReferenceEquals($win, $lnWin)) { $state.CerHostEl = $old }   # 3.71.0: ovdje se prikazuje stranica modula
}
# 3.71.0 (jedan prozor): prozor Pocetne prati stranicu modula - polozaj pri promjeni velicine, gasenje pretrage stranice kad
# prozor izgubi fokus / pomjeri se / klikne se u bocni meni, i fokus nazad na stranicu kad se prozor ponovo aktivira
# 3.74.0: dugme Uvecaj / Vrati na stranici (child) prati stanje Pocetne
function Update-CerPageZoomGlyph {
    $pg = $state.CerPageWin
    if ($null -eq $pg) { return }
    try {
        $z = $pg.Resources['CerZoomBtn']
        if ($null -eq $z) { return }
        $max = ($lnWin.WindowState -eq [System.Windows.WindowState]::Maximized)
        $z.Content = [string][char]$(if ($max) { 0xE923 } else { 0xE922 }); $z.ToolTip = $(if ($max) { 'Vrati' } else { 'Uvećaj' })
    } catch { }
}
function Register-CerShellEvents {
    $lnWin.Add_StateChanged({ Update-CerPageZoomGlyph })
    $state.CerHostEl.Add_SizeChanged({ if ($null -ne $state.CerPageWin -and $state.CerPageWin.IsVisible) { Update-CerChildPos $state.CerPageWin } })
    $lnWin.Add_Deactivated({ foreach ($c in @($state.GsCtxs)) { if (-not [object]::ReferenceEquals($c.Win, $lnWin)) { try { Close-CerSearch $c } catch { } } } })
    $lnWin.Add_LocationChanged({ foreach ($c in @($state.GsCtxs)) { if (-not [object]::ReferenceEquals($c.Win, $lnWin)) { try { Close-CerSearch $c } catch { } } } })
    $lnWin.AddHandler([System.Windows.UIElement]::PreviewMouseDownEvent, [System.Windows.Input.MouseButtonEventHandler]{
        param($s, $e)
        foreach ($c in @($state.GsCtxs)) { if (-not [object]::ReferenceEquals($c.Win, $lnWin) -and $c.Pop.IsOpen) { try { Close-CerSearch $c } catch { } } }
    }, $true)
    $lnWin.Add_Activated({
        Invoke-Later $lnWin {
            $pg = $state.CerPageWin
            if ($null -eq $pg -or -not $pg.IsVisible -or -not $lnWin.IsActive) { return }
            $sb = $state.Side[(Get-CerId $lnWin)]
            if ($null -ne $sb -and $sb.Root.IsKeyboardFocusWithin) { return }      # kucanje u Pretrazi meni
            Set-CerPageFocus $pg
        }
    })
}
# unutrasnji meni stranica (Operacije, Sifarnici, Kompanija) se sklanja - stavke su u bocnom meniju; vraca njegovu sirinu
function Hide-CerInnerNav($lb) {
    try {
        $bd = $lb.Parent
        while ($null -ne $bd -and $bd -isnot [System.Windows.Controls.Border]) { $bd = $bd.Parent }
        $g = $bd.Parent
        if ($g -isnot [System.Windows.Controls.Grid] -or $g.ColumnDefinitions.Count -lt 2) { return 0 }
        $w0 = [double]$g.ColumnDefinitions[0].Width.Value
        $bd.Visibility = [System.Windows.Visibility]::Collapsed
        $g.ColumnDefinitions[0].Width = New-Object System.Windows.GridLength(0)
        return $w0
    } catch { return 0 }
}
# traka stranice modula: dugme Pocetna i znak Cer IT (bocni meni ih ima) se sklanjaju
$CerHomeBtns = @(@($sWin, 'BtnHomeS'), @($wWin, 'BtnHomeW'), @($oWin, 'BtnHomeO'), @($kWin, 'BtnHomeK'), @($pWin, 'BtnHomeP'), @($fWin, 'BtnHomeF'), @($prWin, 'BtnHomePr'), @($ktWin, 'BtnHomeKt'), @($ntWin, 'BtnHomeNt'))
function Hide-CerTitleHome($win) {
    foreach ($x in $CerHomeBtns) {
        if (-not [object]::ReferenceEquals($x[0], $win)) { continue }
        $hb = $win.FindName($x[1])
        if ($null -eq $hb -or $hb.Parent -isnot [System.Windows.Controls.Grid]) { return }
        foreach ($c in @($hb.Parent.Children)) { if ([System.Windows.Controls.Grid]::GetColumn($c) -le 2) { $c.Visibility = [System.Windows.Visibility]::Collapsed } }
    }
}
# zajednicka najmanja velicina stranica (svaka sa bocnim menijem, bez unutrasnjeg menija), u granicama ekrana
function Get-CerInnerNavOf($win) {
    if ([object]::ReferenceEquals($win, $oWin)) { return $oNav }
    if ([object]::ReferenceEquals($win, $kWin)) { return $kNav }
    if ([object]::ReferenceEquals($win, $fWin)) { return $fNav }
    return $null
}
$CerMinW = 0.0; $CerMinH = 0.0
foreach ($w in $CerMainWins) {
    $inner = 0.0
    $lb = Get-CerInnerNavOf $w
    if ($null -ne $lb) { try { $bd = $lb.Parent; while ($null -ne $bd -and $bd -isnot [System.Windows.Controls.Border]) { $bd = $bd.Parent }; $inner = [double]$bd.Parent.ColumnDefinitions[0].Width.Value } catch { } }
    $mw = $(if ([double]::IsNaN($w.MinWidth)) { 0.0 } else { [double]$w.MinWidth }); $mh = $(if ([double]::IsNaN($w.MinHeight)) { 0.0 } else { [double]$w.MinHeight })
    $CerMinW = [Math]::Max($CerMinW, $mw + $CerSideW - $inner); $CerMinH = [Math]::Max($CerMinH, $mh)
}
try { $waM = [System.Windows.SystemParameters]::WorkArea; $CerMinW = [Math]::Min($CerMinW, $waM.Width - 16); $CerMinH = [Math]::Min($CerMinH, $waM.Height - 8) } catch { }
function Initialize-CerSide($win) {
    if (-not (Test-CerMainWin $win)) { return $null }
    $id = Get-CerId $win
    if ($state.Side.ContainsKey($id)) { return $state.Side[$id] }
    $root = [System.Windows.Markup.XamlReader]::Parse((Get-CerSideXaml))
    $sb = @{ Win = $win; Root = $root; Find = $root.FindName('SbFind'); Ph = $root.FindName('SbFindPh'); Clr = $root.FindName('SbFindClr')
             Empty = $root.FindName('SbEmpty'); LookCol = $false; Tips = @{}; Btn = @{}; Hdr = @{}; BrandBd = $root.FindName('SbBrandBd'); Brand = $root.FindName('SbBrand') }
    foreach ($it in $CerSideItems) {
        $el = $root.FindName($it.Name)
        if ($null -eq $el) { continue }
        if ($it.Kind -eq 'hdr') { $sb.Hdr[$it.N] = $el; continue }
        $sb.Btn[$it.N] = $el
        $el.Add_Click([scriptblock]::Create("param(`$s, `$e) Invoke-CerSideItem $($it.N) `$s"))
    }
    $sb.Find.Tag = @{ SideFind = $true }
    $sb.Find.Add_TextChanged({ param($s, $e) $x = Get-CerSideOf $s; if ($null -ne $x) { Update-CerSide $x } })
    $sb.Find.AddHandler([System.Windows.UIElement]::PreviewKeyDownEvent, [System.Windows.Input.KeyEventHandler]{ param($s, $e) Invoke-CerSideKey $s $e }, $true)
    $sb.Clr.Add_MouseLeftButtonUp({ param($s, $e) $e.Handled = $true; $x = Get-CerSideOf $s; if ($null -ne $x) { $x.Find.Text = ''; [void]$x.Find.Focus() } })
    $root.FindName('SbLogout').Add_Click({ Invoke-Logout })
    $root.FindName('SbToggle').Add_Click({ Set-CerSide $null (-not $state.SideCol) -Save })      # 4.8.2
    $gr = $root.FindName('SbGrip')
    # poslije dvoklika ivica se pomjeri ispod misa: pomjeranje istog pritiska se ne racuna (inace bi sirina odmah skocila nazad)
    $gr.Add_DragDelta({ param($s, $e) if ([Environment]::TickCount64 -lt [long]$state.SideGripT) { return }; $x = Get-CerSideOf $s; if ($null -ne $x) { Move-CerSideGrip $x $e.HorizontalChange } })
    $gr.Add_DragCompleted({ $state.SideGripT = 0; Set-CerSide -Save })
    $gr.Add_MouseDoubleClick({ param($s, $e) $state.SideGripT = [Environment]::TickCount64 + 1500; $e.Handled = $true; Set-CerSide $CerSideW $false -Save })
    $root.FindName('SbBrand').Add_MouseLeftButtonDown({ param($s, $e) if ($state.WinStyle -eq 'macOS') { Invoke-MacDrag $s $e } })
    Set-CerSideUser $sb
    $inner = 0.0
    $lb = Get-CerInnerNavOf $win
    if ($null -ne $lb) { $inner = Hide-CerInnerNav $lb }
    Hide-CerTitleHome $win
    Add-CerSideToWin $win $root
    if (-not [double]::IsNaN($win.Width)) { $win.Width = $win.Width + $CerSideW - $inner }
    if ([object]::ReferenceEquals($win, $lnWin)) { $state.CerDesign = @($win.Width, $win.Height) }      # osnovna velicina jednog prozora
    $win.MinWidth = $CerMinW; $win.MinHeight = $CerMinH
    try { Set-CerSideLook $sb } catch { Write-AuditLog "NAVIGACIJA bocni meni: $($_.Exception.Message)" }      # 4.8.2: sacuvana sirina / skupljen meni
    $win.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual
    $state.Side[$id] = $sb
    try { Update-CerSideBrand $sb } catch { }                                # 4.3.0: zaglavlje menija u boji vrha prozora
    if ([object]::ReferenceEquals($win, $lnWin) -and $state.OneWin -and $null -ne $state.CerHostEl) { Register-CerShellEvents }
    Update-CerSide $sb
    Update-CerSideSel $win
    return $sb
}
# vidljivost stavki: licenca; bez pretrage - podstavke samo na stranici svog modula; sa pretragom - stavke ciji naziv (ili
# kljucne rijeci / naziv modula) sadrzi tekst, roditelj ako ima pogodjenu podstavku; grupa ako ima vidljivu stavku
function Update-CerSide($sb) {
    $f = (ConvertTo-CerFoldRaw ([string]$sb.Find.Text)).Trim()
    $m = Get-CerModOfWin (Get-CerSidePageWin $sb.Win)
    $cur = $(if ($null -ne $m) { $m.Key } else { '' })
    $vis = @{}
    foreach ($it in $CerSideItems) {
        if ($it.Kind -eq 'hdr') { continue }
        $on = Test-CerSideOn $it
        if ($on) {
            if ($it.Kind -eq 'sub') { $on = $(if ($f) { $it.F.Contains($f) } else { $it.Parent -eq $cur }) }
            elseif ($f -and -not $it.HasSub) { $on = $it.F.Contains($f) }
        }
        $vis[$it.N] = [bool]$on
    }
    foreach ($it in $CerSideItems) {                                          # roditelj: sam pogodjen ili ima pogodjenu podstavku
        if (-not $it.HasSub -or -not $f -or -not (Test-CerSideOn $it)) { continue }
        $any = $false
        foreach ($s in $CerSideItems) { if ($s.Kind -eq 'sub' -and $s.Parent -eq $it.Mod -and $vis[$s.N]) { $any = $true; break } }
        $vis[$it.N] = ($any -or $it.F.Contains($f))
    }
    $hdr = $null; $hdrAny = $false; $n = 0
    foreach ($it in $CerSideItems) {
        if ($it.Kind -eq 'hdr') {
            if ($null -ne $hdr -and $null -ne $sb.Hdr[$hdr]) { Show-Visible $sb.Hdr[$hdr] $hdrAny }
            $hdr = $it.N; $hdrAny = $false; continue
        }
        $b = $sb.Btn[$it.N]
        if ($null -eq $b) { continue }
        Show-Visible $b $vis[$it.N]
        if ($vis[$it.N]) { $n++; if (-not $it.Bottom) { $hdrAny = $true } }
    }
    if ($null -ne $hdr -and $null -ne $sb.Hdr[$hdr]) { Show-Visible $sb.Hdr[$hdr] $hdrAny }
    $txt = [string]$sb.Find.Text
    Show-Visible $sb.Ph (-not $txt)
    Show-Visible $sb.Clr ([bool]$txt)
    $sb.Empty.Text = "Nema stavke menija za ""$($txt.Trim())"". Za podatke (artikli, dokumenti, kontakti...) koristi pretragu na vrhu (Ctrl+K)."
    Show-Visible $sb.Empty ($f -and $n -eq 0)
}
# prozor ciji je meni prikazan -> stranica koju meni oznacava (jedan prozor: meni je samo u Pocetni, stranica je modul)
function Get-CerSidePageWin($win) {
    if ($state.OneWin -and [object]::ReferenceEquals($win, $lnWin) -and $null -ne $state.CerPageWin -and $state.CerPageWin.IsVisible) { return $state.CerPageWin }
    return $win
}
# oznaka trenutne stranice (Operacije: stranica; Sifarnici / Kompanija: sekcija, modul podebljan)
function Update-CerSideSel($win) {
    if ($state.OneWin) { $win = $lnWin }                                       # 3.71.0: meni je samo u prozoru Pocetne
    $sb = $state.Side[(Get-CerId $win)]
    if ($null -eq $sb) { return }
    $pw = Get-CerSidePageWin $win
    if ($state.OneWin) { Update-CerSide $sb }                                  # podstavke modula stranice
    $m = Get-CerModOfWin $pw
    $cur = $(if ([object]::ReferenceEquals($pw, $lnWin)) { 'home' } elseif ($null -ne $m) { $m.Key } else { '' })
    $page = $(if ($cur -eq 'Operacije') { [string](Get-OPageKey) } else { '' })
    $subIdx = $(if ($cur -eq 'Sifarnici') { $kNav.SelectedIndex } elseif ($cur -eq 'Kompanija') { $fNav.SelectedIndex } else { -1 })
    foreach ($it in $CerSideItems) {
        $b = $sb.Btn[$it.N]
        if ($null -eq $b) { continue }
        $tag = $null
        if ($it.Kind -eq 'sub') { if ($it.Parent -eq $cur -and $it.Idx -eq $subIdx) { $tag = 'Sel' } }
        elseif ($it.Act -eq 'page') { if ($cur -eq 'Operacije' -and $it.Page -eq $page) { $tag = 'Sel' } }
        elseif ($it.Id -eq $cur) { $tag = $(if ($it.HasSub -and $subIdx -ge 0) { 'Open' } else { 'Sel' }) }
        $b.Tag = $tag
    }
}
# korisnik u bocnom meniju (inicijali, nalog, licenca) - poslije prijave u svim napravljenim menijima
function Set-CerSideUser($sb) {
    try {
        $sb.Root.FindName('SbUser').Text = [string]$LoginUser + $(if ($state.AuthMode -eq 'SQL') { '  (SQL)' } else { '' })
        $sb.Root.FindName('SbInit').Text = ((@(([string]$LoginName -split '[\.\s_\-@]+') | Where-Object { $_ } | Select-Object -First 2 | ForEach-Object { $_.Substring(0, 1).ToUpper() })) -join '')
        $sb.Root.FindName('SbRole').Text = "Licenca: $RoleName"
        if ($state.SideCol) { $sb.Root.FindName('SbAvatar').ToolTip = "$($sb.Root.FindName('SbUser').Text)`r`nLicenca: $RoleName" }      # 4.8.2: skupljen meni
    } catch { }
}
function Update-CerSideUser { foreach ($sb in @($state.Side.Values)) { Set-CerSideUser $sb } }
# klik na stavku (i Enter u polju za pretragu menija): poslije izbora meni je opet pun
function Invoke-CerSideItem([int]$n, $src) {
    $it = $CerSideItems[$n]
    $sb = $(if ($null -ne $src) { Get-CerSideOf $src } else { $null })
    if ($null -ne $sb -and $sb.Find.Text) { $sb.Find.Text = '' }
    switch ($it.Act) {
        'home' { Show-Home -Launcher }
        'mod'  { [void](Open-CerModule $it.Mod) }
        'page' { [void](Open-CerOPage $it.Page) }
        'sub'  { if (Open-CerModule $it.Mod) { $it.Lb.SelectedIndex = $it.Idx } }
    }
}
# polje "Pretrazi meni": Enter = prva vidljiva stavka, Esc = obrisi (prazno: fokus nazad na stranicu)
function Invoke-CerSideKey($s, $e) {
    $sb = Get-CerSideOf $s
    if ($null -eq $sb) { return }
    if ($e.Key -eq [System.Windows.Input.Key]::Return) {
        $e.Handled = $true
        if (-not ([string]$sb.Find.Text).Trim()) { return }
        foreach ($it in $CerSideItems) {
            if ($it.Kind -eq 'hdr') { continue }
            $b = $sb.Btn[$it.N]
            if ($null -ne $b -and $b.Visibility -eq [System.Windows.Visibility]::Visible) { Invoke-CerSideItem $it.N $s; return }
        }
        return
    }
    if ($e.Key -eq [System.Windows.Input.Key]::Escape) {
        $e.Handled = $true
        if ($sb.Find.Text) { $sb.Find.Text = '' } else { [System.Windows.Input.Keyboard]::ClearFocus(); [void]$sb.Win.Focus() }
    }
}
# ---------- kartice Pocetne: iste grupe i stavke kao bocni meni (bez Pocetne i Podesavanja), prema licenci ----------
function Get-CerHomeXaml {
    $e = { param($v) [System.Security.SecurityElement]::Escape([string]$v) }
    $x = New-Object System.Text.StringBuilder
    [void]$x.Append('<StackPanel xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">')
    $grp = $null; $cards = New-Object System.Collections.ArrayList
    $flush = {
        if ($null -ne $grp -and $cards.Count -gt 0) {
            [void]$x.Append("<TextBlock Text=""$(& $e $grp)"" FontSize=""15"" FontWeight=""SemiBold"" Margin=""0,22,0,6""/><UniformGrid Columns=""4"" Margin=""-6,0,-6,0"">")
            foreach ($c in $cards) { [void]$x.Append($c) }
            [void]$x.Append('</UniformGrid>')
        }
    }
    foreach ($it in $CerSideItems) {
        if ($it.Kind -eq 'hdr') { & $flush; $grp = $it.T; $cards.Clear(); continue }
        if ($it.Kind -ne 'item' -or $it.Act -eq 'home' -or $it.Bottom -or -not (Test-CerSideOn $it)) { continue }
        $col = $(if ($it.C) { [string]$it.C } else { '#888780' }); $soft = '#1F' + $col.TrimStart('#')
        $g = $(if ([int]$it.G -gt 0) { '&#x{0:X4};' -f [int]$it.G } else { '' })
        $ext = $(if ($it.Ext) { "<TextBlock Grid.Column=""2"" FontFamily=""{DynamicResource IconFont}"" Text=""&#xE8A7;"" FontSize=""11"" Opacity=""0.55"" VerticalAlignment=""Top"" Margin=""6,2,0,0""/>" } else { '' })
        [void]$cards.Add("<Button x:Name=""Hc$($it.N)"" Style=""{DynamicResource TileButton}"" Padding=""14,12"" Margin=""6"" ToolTip=""$(& $e $it.D)""><Grid>" +
            "<Grid.ColumnDefinitions><ColumnDefinition Width=""Auto""/><ColumnDefinition Width=""*""/><ColumnDefinition Width=""Auto""/></Grid.ColumnDefinitions>" +
            "<Border Width=""38"" Height=""38"" CornerRadius=""10"" Background=""$soft"" VerticalAlignment=""Top""><TextBlock FontFamily=""{DynamicResource IconFont}"" Text=""$g"" FontSize=""17"" Foreground=""$col"" HorizontalAlignment=""Center"" VerticalAlignment=""Center""/></Border>" +
            "<StackPanel Grid.Column=""1"" Margin=""12,1,0,0""><TextBlock Text=""$(& $e $it.T)"" FontSize=""14"" FontWeight=""SemiBold"" TextTrimming=""CharacterEllipsis""/>" +
            "<TextBlock Text=""$(& $e $it.D)"" FontSize=""12"" Margin=""0,3,0,0"" Foreground=""{DynamicResource MutedBrush}"" TextWrapping=""Wrap"" MaxHeight=""32"" TextTrimming=""CharacterEllipsis""/></StackPanel>$ext</Grid></Button>")
    }
    & $flush
    [void]$x.Append('</StackPanel>')
    return $x.ToString()
}
function Update-CerHome {
    if ($null -eq $lnHome -or $lnHome.Children.Count -gt 0) { return }
    $p = [System.Windows.Markup.XamlReader]::Parse((Get-CerHomeXaml))
    foreach ($it in $CerSideItems) {
        $b = $p.FindName("Hc$($it.N)")
        if ($null -ne $b) { $b.Add_Click([scriptblock]::Create("param(`$s, `$e) Invoke-CerSideItem $($it.N) `$null")); Add-CerLift $b }      # 3.72.0: podizanje pod misem
    }
    [void]$lnHome.Children.Add($p)
    # 4 kartice u redu; u uskom prozoru 3 ili 2
    $lnHome.Add_SizeChanged({ param($s, $e) $c = $(if ($e.NewSize.Width -ge 860) { 4 } elseif ($e.NewSize.Width -ge 600) { 3 } else { 2 }); foreach ($u in (Get-CerUniformGrids $s)) { $u.Columns = $c } })
}
function Get-CerUniformGrids($el) {
    $r = New-Object System.Collections.ArrayList
    if ($el -is [System.Windows.Controls.Primitives.UniformGrid]) { [void]$r.Add($el); return , $r }
    if ($el -is [System.Windows.Controls.Panel]) { foreach ($c in $el.Children) { foreach ($u in (Get-CerUniformGrids $c)) { [void]$r.Add($u) } } }
    return , $r
}
Initialize-CerSideItems
# oznaka u bocnom meniju prati stranicu / sekciju (i Ctrl+1..7)
$oNav.Add_SelectionChanged({ Update-CerSideSel $oWin })
$kNav.Add_SelectionChanged({ Update-CerSideSel $kWin })
$fNav.Add_SelectionChanged({ Update-CerSideSel $fWin })

# ---------- ukljucivanje u prozore ----------
# Launcher i moduli: polje na sredini trake prozora (3.37.0: i Launcher, kao moduli)
foreach ($x in @(@($lnWin, $lnBtnTheme), @($sWin, $sBtnTheme), @($wWin, $wBtnTheme), @($oWin, $oBtnTheme), @($kWin, $kBtnTheme), @($pWin, $pBtnTheme), @($fWin, $fBtnTheme), @($prWin, $prBtnTheme), @($ktWin, $ktBtnTheme), @($ntWin, $ntBtnTheme))) {
    try { Add-CerSearchBox $x[0] $x[1] } catch { Write-AuditLog "NAVIGACIJA pretraga ($($x[0].Title)): $($_.Exception.Message)" }
}
# Ctrl+K preko CerKeys (01-Osnova, petlja poruka - prije WPF-a): radi gdje god je fokus u prozoru; kad aktivni prozor nema
# polje pretrage (npr. dijalog), taster ide dalje kao i do sada
if ('CerKeys' -as [type]) {
    try {
        [CerKeys]::CtrlK = [Func[bool]]{
            if (-not $state.GsCfg.CtrlK) { return $false }                   # Podesavanja - Pretraga: precica iskljucena
            $c = Get-CerActiveGsCtx
            if ($null -eq $c) { return $false }
            Enter-CerSearch $c
            return $true
        }
        [CerKeys]::CtrlB = [Func[bool]]{                                    # 4.8.2: skupi / prosiri bocni meni (u editoru teksta Ctrl+B ostaje podebljano)
            if ([System.Windows.Input.Keyboard]::FocusedElement -is [System.Windows.Controls.RichTextBox]) { return $false }
            $act = $null; foreach ($x in $CerMainWins) { if ($x.IsVisible -and $x.IsActive) { $act = $x; break } }
            if ($null -eq $act -or $null -eq $state.Side[(Get-CerId $act)]) { return $false }
            Set-CerSide $null (-not $state.SideCol) -Save
            return $true
        }
        [CerKeys]::Install()
    } catch { Write-AuditLog "NAVIGACIJA Ctrl+K: $($_.Exception.Message)" }
}
# odjava: podaci pretrage se ucitaju ponovo pri sljedecoj prijavi
function Reset-CerSearchData {
    $state.Gs = @{ Loaded = $false; Loading = $false; Cache = @{}; Rules = $null }
    try { $state.GsDbTimer.Stop(); Stop-CerGsDb } catch { }                 # 3.56.0: pretraga u bazi
    $state.GsDb = @{ Key = ''; Res = $null; Err = ''; Run = $null; Want = '' }
    $state.SqlDraft = $null                                                 # nacrt rucnog SQL upita
    foreach ($c in $state.GsCtxs) {
        Close-CerSearch $c; Show-CerSearchDim $c $false
        try { Set-CerGsSqlMode $c $false -NoUpdate; Set-CerGsScope $c 'all' -NoUpdate } catch { }
        $c.Mute = $true; try { $c.Tb.Text = '' } finally { $c.Mute = $false }
        $c.NormText = ''; $c.SqlText = ''
        Update-CerSearchPh $c
    }
}
# polje pretrage (Ctrl+K) ima svoje tastere: precice prozora (npr. Enter = Trazi u Operacijama) ga preskacu
# (3.70.0: i polje "Pretrazi meni" u bocnom meniju)
function Test-CerGsFocus { $fe = [System.Windows.Input.Keyboard]::FocusedElement; return ($fe -is [System.Windows.Controls.TextBox] -and $fe.Tag -is [hashtable] -and ($fe.Tag.GsBox -or $fe.Tag.SideFind)) }

# ---------- Pocetna: glavne radnje u zaglavlju (3.69.0); stranice Operacija iz bocnog menija i kartica ----------
# Svaka stavka otvara modul istim putem kao kartica (Open-CerModule: licenca, server / baza, prvo ucitavanje). Novi izvjestaj =
# Operacije - Izvjestaji i dugme Novi izvjestaj (poslije ucitavanja pravila - Invoke-Later ide iza njega).
function Open-CerOPage([string]$key) {
    if (-not (Open-CerModule 'Operacije')) { return $false }
    $i = [array]::IndexOf([string[]]$OPageKeys, $key)
    if ($i -ge 0) { Select-OPage $i }                                       # Izvjestaji: Select-OPage ucita pravila (jednom)
    return $true
}
$lnNav['HdrSessL'].Add_Click({ [void](Open-CerModule 'Sesije') })
$lnNav['HdrRepL'].Add_Click({
    if (Open-CerOPage 'R') { Invoke-Later $oWin { $orBtnNew.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) } }
})
