# =====================================================================
#  NAVIGACIJA (3.36.0)
#  * Traka modula lijevo (3.36.1): Nazad (kad je modul otvoren iz drugog modula), Pocetna, Moduli (meni sa svim modulima).
#    Izabrani modul se otvori ispred, a trenutni ostaje otvoren iza: Nazad / X vraca u prethodni, Pocetna na Launcher.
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
    @{ Key = 'Podesavanja'; Title = 'Podešavanja';         Glyph = 0xE713; Win = $pWin;  Tile = $mBtnSet;   On = [bool]$AnyPerm },
    @{ Key = 'SSMS';        Title = 'Pokreni SSMS';        Glyph = 0xE943; Win = $null;  Tile = $mBtnGo;    On = [bool]$Perm.SSMS }
)
function Get-CerMod([string]$key) { foreach ($m in $CerMods) { if ($m.Key -eq $key) { return $m } }; return $null }
function Get-CerModOfWin($win) { foreach ($m in $CerMods) { if ($null -ne $m.Win -and [object]::ReferenceEquals($m.Win, $win)) { return $m } }; return $null }
# $true = modul je otvoren (SSMS: pokrenut). Modul otvoren iz drugog modula (Moduli, pretraga) pamti odakle je otvoren - dugme
# Nazad vraca tamo; otvoren iz Launchera - bez dugmeta Nazad.
$state.NavBack = @{}
function Get-CerActiveModWin { foreach ($m in $CerMods) { if ($null -ne $m.Win -and $m.Win.IsVisible -and $m.Win.IsActive) { return $m.Win } }; return $null }
function Open-CerModule([string]$key) {
    $m = Get-CerMod $key
    if ($null -eq $m -or -not $m.On) { return $false }
    if ($m.Key -ne 'Problemi' -and $m.Key -ne 'Kontakti' -and $m.Key -ne 'Podesavanja' -and -not (Get-Pass)) {
        Show-Toast 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'
        return $false
    }
    $from = Get-CerActiveModWin
    $m.Tile.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
    if ($null -ne $m.Win) {
        if ($null -ne $from -and -not [object]::ReferenceEquals($from, $m.Win)) { $state.NavBack[$m.Key] = $from }
        elseif ($null -eq $from) { $state.NavBack.Remove($m.Key) }
        Update-CerBackButton $m.Win
    }
    return ($null -eq $m.Win -or $m.Win.IsVisible)
}
# Nazad: vidljivo kad je modul otvoren iz drugog modula koji je jos otvoren; oblacic kaze kamo
function Update-CerBackButton($win) {
    $m = Get-CerModOfWin $win
    if ($null -eq $m -or $null -eq $m.Back) { return }
    $t = $state.NavBack[$m.Key]
    $on = ($null -ne $t -and $t.IsVisible)
    $m.Back.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' })
    if ($on) { $tm = Get-CerModOfWin $t; $m.Back.ToolTip = "Nazad u $(if ($tm) { $tm.Title } else { 'prethodni modul' }) (ovaj modul se zatvara)" }
}
function Invoke-CerBack($win) {
    $m = Get-CerModOfWin $win
    if ($null -eq $m) { return }
    $t = $state.NavBack[$m.Key]
    $state.NavBack.Remove($m.Key)
    $win.Close()
    if ($null -ne $t -and $t.IsVisible) {
        if ($t.WindowState -eq [System.Windows.WindowState]::Minimized) { $t.WindowState = [System.Windows.WindowState]::Normal }
        [void]$t.Activate()
    }
}

# redoslijed aktiviranja prozora modula: X na modulu vraca u zadnji aktivni koji je jos otvoren (Show-Home)
$state.ModOrder = New-Object System.Collections.ArrayList
foreach ($m in $CerMods) {
    if ($null -eq $m.Win) { continue }
    $m.Win.Add_Activated({ param($s, $e) [void]$state.ModOrder.Remove($s); [void]$state.ModOrder.Add($s); Update-CerBackButton $s })
}

# ---------- traka modula lijevo: Nazad, Pocetna, Moduli (3.36.1) ----------
# dugme sa ikonom i tekstom (stil NavButton); $chev = strelica nadolje (meni)
function New-CerNavButton($win, [int]$glyph, [string]$text, [switch]$Chevron) {
    $b = New-Object System.Windows.Controls.Button
    $b.Style = $win.FindResource('NavButton')
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $win.FindResource('IconFont'); $ic.Text = [string][char]$glyph; $ic.VerticalAlignment = 'Center'
    $ic.FontSize = $(if ($glyph -eq 0xE76B) { 11 } else { 13 })
    $ic.Margin = New-Object System.Windows.Thickness(0, 1, 7, 0)
    $tx = New-Object System.Windows.Controls.TextBlock; $tx.Text = $text; $tx.VerticalAlignment = 'Center'; $tx.Margin = New-Object System.Windows.Thickness(0, 0, 0, 1)
    [void]$sp.Children.Add($ic); [void]$sp.Children.Add($tx)
    if ($Chevron) {
        $cv = New-Object System.Windows.Controls.TextBlock
        $cv.FontFamily = $win.FindResource('IconFont'); $cv.Text = [string][char]0xE70D; $cv.FontSize = 8; $cv.VerticalAlignment = 'Center'
        $cv.Margin = New-Object System.Windows.Thickness(7, 2, 0, 0); $cv.Opacity = 0.6
        [void]$sp.Children.Add($cv)
    }
    $b.Content = $sp
    return $b
}
function Add-CerModButton($win, [string]$homeName) {
    $hb = $win.FindName($homeName)
    if ($null -eq $hb -or $hb.Parent -isnot [System.Windows.Controls.Grid]) { return }
    $cur = Get-CerModOfWin $win
    $g = $hb.Parent
    $idx = $g.Children.IndexOf($hb)
    $col = [System.Windows.Controls.Grid]::GetColumn($hb)
    $g.Children.RemoveAt($idx)
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.Orientation = 'Horizontal'; $sp.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($sp, $col)
    # Nazad (lijevo od Pocetne): samo kad je modul otvoren iz drugog modula
    $back = New-CerNavButton $win 0xE76B 'Nazad'
    $back.Visibility = 'Collapsed'; $back.Margin = New-Object System.Windows.Thickness(0, 0, 4, 0)
    $back.Add_Click({ param($s, $e) Invoke-CerBack ([System.Windows.Window]::GetWindow($s)) })
    [void]$sp.Children.Add($back)
    [void]$sp.Children.Add($hb)
    $hb.ToolTip = 'Početna (Launcher) - ovaj modul se zatvara'
    $b = New-CerNavButton $win 0xE8A9 'Moduli' -Chevron
    $b.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
    $b.ToolTip = 'Pređi u drugi modul (ovaj ostaje otvoren iza)'
    [void]$sp.Children.Add($b)
    $g.Children.Insert($idx, $sp)
    if ($null -ne $cur) { $cur.Back = $back }
    $m = New-CerPopupMenu $win $b 240                                       # meni ide u isti panel (boje teme prozora)
    $m.Pop.VerticalOffset = 6
    Initialize-CerMenu $m.Pop $b
    # Pocetna kao dugme Pocetna: zatvara ovaj modul (zadnji aktivni - meni je kliknut u njemu) i vraca na Launcher
    [void](Add-CerMenuItem $win $m.Pop $m.Panel ([string][char]0xE80F) 'Početna' 'Nazad na Launcher (ovaj modul se zatvara)' '' {
        if ($state.ModOrder.Count -gt 0) { $w = $state.ModOrder[$state.ModOrder.Count - 1]; if ($null -ne $w -and $w.IsVisible) { $w.Close() } }
        Show-Home -Launcher
    })
    Add-CerMenuSep $m.Panel
    Add-CerMenuHeader $m.Panel 'Moduli'
    foreach ($x in $CerMods) {
        if (-not $x.On) { continue }
        $isCur = ($null -ne $cur -and $cur.Key -eq $x.Key)
        $act = $(if ($isCur) { [scriptblock]{ } } else { [scriptblock]::Create("[void](Open-CerModule '$($x.Key)')") })
        $mi = Add-CerMenuItem $win $m.Pop $m.Panel ([string][char]$x.Glyph) $x.Title '' $(if ($isCur) { '✓' } else { '' }) $act
        if ($isCur) { $mi.FontWeight = [System.Windows.FontWeights]::SemiBold }
    }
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
    Invoke-OSql $conn $sqlRepCheck @{} 'scalar' 30
    if ([int]$state.ORes -ne 1) { $state.Gs.Rules = New-Object System.Data.DataTable; return , $state.Gs.Rules }
    Invoke-OSql $conn $sqlRepLoad @{} 'table' 60
    $state.Gs.Rules = $state.ORes.Tables[1]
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
function Update-CerBgView {
    $top = $(if ($state.BgStack.Count -gt 0) { $state.BgStack[$state.BgStack.Count - 1] } else { $null })
    foreach ($c in @($state.GsCtxs)) {
        if ($null -eq $c.Busy) { continue }
        try {
            $rot = $c.BusySpin.RenderTransform
            if ($null -ne $top) {
                $c.BusyText.Text = $top.Text
                $c.Busy.ToolTip = $top.Detail
                $c.Busy.Visibility = 'Visible'
                if (-not $c.BusyOn) {
                    $a = New-Object System.Windows.Media.Animation.DoubleAnimation(0.0, 360.0, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(900))))
                    $a.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever
                    $rot.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $a)
                    $c.BusyOn = $true
                }
            } else {
                $c.Busy.Visibility = 'Collapsed'
                if ($c.BusyOn) { $rot.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $null); $c.BusyOn = $false }
            }
            Update-CerSearchPh $c
        } catch { }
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
            @{ On = [bool]$Perm.Sifarnici;    N = 'kontakt osobe i SQL prijave';       Soft = $true; Do = { for ($i = 3; $i -lt [Math]::Min(5, $state.KSec.Count); $i++) { try { Import-CerKSecQuiet $i } catch { } } } }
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
        @{ Mod = 'Sesije'; T = 'Sesije'; G = 0xE716; K = 'sesije odjava korisnika kill licenca'; Go = { $sTabs.SelectedIndex = 0 } },
        @{ Mod = 'Sesije'; T = 'Automatska odjava (Pantheon)'; G = 0xE916; K = 'automatska odjava'; Go = { $sTabs.SelectedIndex = 1 } },
        @{ Mod = 'Sesije'; T = 'Serverske odjave danas'; G = 0xE81C; K = 'serverske odjave job'; Go = { $sTabs.SelectedIndex = 2 } },
        @{ Mod = 'Kompanija'; T = 'Osnovni podaci kompanije'; G = 0xE70F; K = 'kompanija firma pib adresa'; Go = { $fNav.SelectedIndex = 1 } },
        @{ Mod = 'Kompanija'; T = 'Zaglavlje ispisa'; G = 0xE749; K = 'zaglavlje ispisa memorandum logo'; Go = { $fNav.SelectedIndex = 2 } },
        @{ Mod = 'Kompanija'; T = 'Oblici ispisa'; G = 0xE8A5; K = 'oblici ispisa stampa'; Go = { $fNav.SelectedIndex = 3 } },
        @{ Mod = 'Podesavanja'; T = 'Privremeni fajlovi'; G = 0xE74D; K = 'privremeni fajlovi pregledi temp brisanje'; Go = { Invoke-Later $pWin { try { $pWin.FindName('CardTempP').BringIntoView() } catch { } } } },
        @{ Mod = 'Podesavanja'; T = 'Izgled (tema, boja, font)'; G = 0xE790; K = 'izgled tema boja font velicina prikaza tamna svijetla'; Go = { } }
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
    foreach ($m in $CerMods) { if ($null -ne $m.Win -and $m.Win.IsVisible -and $m.Win.IsActive) { return $m.Win } }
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
    $bg = ($state.BgStack.Count -gt 0)
    $ctx.Kb.Visibility = $(if ($empty -and -not $focus -and -not $bg -and $state.GsCfg.OznakaCtrlK -and $state.GsCfg.CtrlK) { 'Visible' } else { 'Collapsed' })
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
function Close-CerSearch($ctx) { if ($null -ne $ctx -and $ctx.Pop.IsOpen) { $ctx.Pop.IsOpen = $false } }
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
    $m = New-Object System.Windows.Thickness(10, $(if ($ctx.List.Children.Count) { 10 } else { 4 }), 10, 3)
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
    $t.Margin = New-Object System.Windows.Thickness(10, 6, 10, 6)
    $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($kind -eq 'err') { 'ErrBrush' } else { 'MutedBrush' }))
    [void]$ctx.List.Children.Add($t)
}
function Add-CerGsRow($ctx, $it) {
    $b = New-Object System.Windows.Controls.Border
    $b.CornerRadius = New-Object System.Windows.CornerRadius(6)
    $b.Padding = New-Object System.Windows.Thickness(8, 5, 10, 5)
    $b.Background = [System.Windows.Media.Brushes]::Transparent
    $b.Cursor = [System.Windows.Input.Cursors]::Hand
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(30)
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, 'Star')
    $c2 = New-Object System.Windows.Controls.ColumnDefinition; $c2.Width = [System.Windows.GridLength]::Auto
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add($c2)
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $ctx.Win.FindResource('IconFont'); $ic.Text = [string][char]$it.Glyph; $ic.FontSize = 15
    $ic.VerticalAlignment = 'Center'; $ic.HorizontalAlignment = 'Left'
    $ic.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = $it.T; $t1.FontSize = 13; $t1.TextTrimming = 'CharacterEllipsis'
    [void]$sp.Children.Add($t1)
    $t2 = $null
    if ($it.S) {
        $t2 = New-Object System.Windows.Controls.TextBlock
        $t2.Text = $it.S; $t2.FontSize = 11; $t2.TextTrimming = 'CharacterEllipsis'; $t2.Margin = New-Object System.Windows.Thickness(0, 1, 0, 0)
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t2)
    }
    [void]$g.Children.Add($ic); [void]$g.Children.Add($sp)
    $t3 = $null
    if ($it.R) {                                                            # 3.56.0: desno (ident, "prije 5 min", Enter)
        $t3 = New-Object System.Windows.Controls.TextBlock
        $t3.Text = [string]$it.R; $t3.FontSize = 11; $t3.VerticalAlignment = 'Center'; $t3.Margin = New-Object System.Windows.Thickness(12, 0, 0, 0)
        $t3.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [System.Windows.Controls.Grid]::SetColumn($t3, 2)
        [void]$g.Children.Add($t3)
    }
    $b.Child = $g
    $b.Tag = @{ Ctx = $ctx; Item = $it; Index = $ctx.Rows.Count; Icon = $ic; Sub = $t2; Right = $t3 }
    $b.Add_MouseEnter({ param($s, $e) Set-CerGsSel $s.Tag.Ctx $s.Tag.Index -NoScroll })
    $b.Add_MouseLeftButtonDown({ param($s, $e) $e.Handled = $true; Invoke-CerGsItem $s.Tag.Ctx $s.Tag.Index })
    [void]$ctx.Rows.Add($b)
    [void]$ctx.List.Children.Add($b)
}
# izabrani red: akcent sa bijelim tekstom (kao Spotlight na macOS-u)
function Set-CerGsSel($ctx, [int]$i, [switch]$NoScroll) {
    if ($ctx.Rows.Count -eq 0) { $ctx.Sel = -1; return }
    $i = [Math]::Max(0, [Math]::Min($ctx.Rows.Count - 1, $i))
    if ($ctx.Sel -ge 0 -and $ctx.Sel -lt $ctx.Rows.Count -and $ctx.Sel -ne $i) {
        $o = $ctx.Rows[$ctx.Sel]
        $o.Background = [System.Windows.Media.Brushes]::Transparent
        $o.ClearValue([System.Windows.Documents.TextElement]::ForegroundProperty)
        $o.Tag.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
        foreach ($x in @($o.Tag.Sub, $o.Tag.Right)) { if ($null -ne $x) { $x.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush') } }
    }
    $ctx.Sel = $i
    $n = $ctx.Rows[$i]
    $n.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentBrush')
    $n.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'OnAccentBrush')
    $n.Tag.Icon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'OnAccentBrush')
    foreach ($x in @($n.Tag.Sub, $n.Tag.Right)) { if ($null -ne $x) { $x.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'OnAccentBrush') } }
    if (-not $NoScroll) { try { $n.BringIntoView() } catch { } }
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
        if ($state.Gs.Loading) { Add-CerGsNote $ctx 'Učitavam podatke za pretragu (kontakti, korisnici, šifarnici, izvještaji)...' }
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
    $pw = $(if ($ctx.Hero) { $bw } else { [Math]::Max($bw, 560) })
    $ctx.Pb.Width = $pw
    $ctx.Pop.HorizontalOffset = ($bw - $pw) / 2 - 18
    if (-not $Keep) { $ctx.Sv.ScrollToTop() }
    if (-not $ctx.Pop.IsOpen) { $ctx.Pop.IsOpen = $true }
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
    $pb.Margin = New-Object System.Windows.Thickness(18, 0, 18, 22); $pb.Padding = New-Object System.Windows.Thickness(6)
    $pb.CornerRadius = New-Object System.Windows.CornerRadius(12); $pb.BorderThickness = New-Object System.Windows.Thickness(1)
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
    $foot.FontSize = 10.5; $foot.TextTrimming = 'CharacterEllipsis'; $foot.Margin = New-Object System.Windows.Thickness(10, 6, 10, 1)
    $foot.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [System.Windows.Controls.DockPanel]::SetDock($head, [System.Windows.Controls.Dock]::Top)
    [System.Windows.Controls.DockPanel]::SetDock($sep, [System.Windows.Controls.Dock]::Top)
    [System.Windows.Controls.DockPanel]::SetDock($foot, [System.Windows.Controls.Dock]::Bottom)
    [void]$dock.Children.Add($head); [void]$dock.Children.Add($sep); [void]$dock.Children.Add($foot); [void]$dock.Children.Add($sv)
    $pb.Child = $dock; $pop.Child = $pb
    [void]$box.Children.Add($pop)
    $ctx = @{ Win = $win; Host = $null; Box = $box; Tb = $tb; Ph = (Find-CerNamed $box 'GsPh'); Kb = (Find-CerNamed $box 'GsKey'); Clr = (Find-CerNamed $box 'GsClear')
              Ring = (Find-CerNamed $box 'GsRing'); Icon = (Find-CerNamed $box 'GsIcon'); Pop = $pop; Pb = $pb; List = $list; Sv = $sv; Dim = $null
              Rows = (New-Object System.Collections.ArrayList); Sel = -1; Title = $null; Right = $null; Mute = $false; GsBox = $true
              Hero = [bool]$Hero; BaseW = $null; FocusW = $null; Field = (Find-CerNamed $box 'GsField')
              Shadow = (Find-CerNamed $box 'GsShadow'); ShadowFx = $null
              Busy = (Find-CerNamed $box 'GsBusy'); BusyText = (Find-CerNamed $box 'GsBusyText'); BusySpin = (Find-CerNamed $box 'GsBusySpin'); BusyOn = $false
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
            if ($null -eq $x -or $x.Win.IsActive) { return }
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
        Invoke-Later $s { $w = $state.GsFocusWin; $state.GsFocusWin = $null; if ($null -ne $w -and $w.IsActive -and $null -eq [System.Windows.Input.Keyboard]::FocusedElement) { try { [void][System.Windows.Input.Keyboard]::Focus($w) } catch { } } }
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
    foreach ($c in $state.GsCtxs) { if ($null -ne $c.Win -and $c.Win.IsActive -and (Test-CerGsReady $c)) { return $c } }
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

# ---------- 3.69.0 (novi izgled): traka modula lijevo u svakom prozoru modula ----------
# Uska traka (64 px) sa ikonama, kao bocna navigacija Launchera: Pocetna, moduli prema licenci (i Izvjestaji = Operacije -
# Izvjestaji), Podesavanja. Trenutni modul je oznacen; u Operacijama i stranica (Izvjestaji / ostale). Klik otvara modul ispred
# (ovaj ostaje otvoren iza, kao meni Moduli); Pocetna radi kao dugme Pocetna u traci (modul se zatvara, Launcher).
# Traka se dodaje lijevo od cijelog sadrzaja prozora (unutar okvira macOS stila), prozor postaje 64 px siri.
$railXaml = Get-CerText 'xaml\rail.xaml'
$CerRailItems = @(
    @{ N = 'RailHome'; Key = '' }, @{ N = 'RailSesije'; Key = 'Sesije' }, @{ N = 'RailOperacije'; Key = 'Operacije' }, @{ N = 'RailIzvjestaji'; Key = 'R' },
    @{ N = 'RailZalihe'; Key = 'Zalihe' }, @{ N = 'RailSifarnici'; Key = 'Sifarnici' }, @{ N = 'RailKontakti'; Key = 'Kontakti' },
    @{ N = 'RailProblemi'; Key = 'Problemi' }, @{ N = 'RailKompanija'; Key = 'Kompanija' }, @{ N = 'RailSSMS'; Key = 'SSMS' },
    @{ N = 'RailPodesavanja'; Key = 'Podesavanja' }
)
function Add-CerRail($win, [string]$homeName) {
    $cur = Get-CerModOfWin $win
    if ($null -eq $cur) { return }
    $rail = [System.Windows.Markup.XamlReader]::Parse($railXaml)
    $macRoot = ($win.Content -is [System.Windows.Controls.Border] -and [string]$win.Content.Tag -eq 'MacRoot')
    $old = $(if ($macRoot) { $win.Content.Child } else { $win.Content })
    if ($old -isnot [System.Windows.FrameworkElement]) { return }
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = [System.Windows.GridLength]::Auto
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    $g.ColumnDefinitions.Add($c0); $g.ColumnDefinitions.Add($c1)
    if ($macRoot) { $win.Content.Child = $null }
    else {
        $win.Content = $null
        if ($null -ne $old.LayoutTransform -and -not $old.LayoutTransform.Value.IsIdentity) { $g.LayoutTransform = $old.LayoutTransform; $old.LayoutTransform = $null }   # uvecanje prikaza
    }
    [System.Windows.Controls.Grid]::SetColumn($old, 1)
    [void]$g.Children.Add($rail); [void]$g.Children.Add($old)
    if ($macRoot) { $win.Content.Child = $g } else { $win.Content = $g }
    if (-not [double]::IsNaN($win.Width)) { $win.Width = $win.Width + 64 }
    if ($win.MinWidth -gt 0) { $win.MinWidth = $win.MinWidth + 64 }
    foreach ($it in $CerRailItems) {
        $b = $rail.FindName($it.N)
        if ($null -eq $b) { continue }
        $on = $(if ($it.Key -eq '') { $true } elseif ($it.Key -eq 'R') { [bool](Get-CerMod 'Operacije').On } else { $m = Get-CerMod $it.Key; ($null -ne $m -and $m.On) })
        if (-not $on) { $b.Visibility = 'Collapsed'; continue }
        $act = $(if ($it.Key -eq '') { "Invoke-CerRailHome '$homeName'" } elseif ($it.Key -eq 'R') { "[void](Open-CerOPage 'R')" } else { "[void](Open-CerModule '$($it.Key)')" })
        $b.Add_Click([scriptblock]::Create($act))
    }
    $cur.Rail = $rail
    Update-CerRailSel $win
}
# Pocetna u traci = dugme Pocetna tog prozora (zatvara modul i vraca na Launcher); naziv dugmeta je jedinstven po prozoru
function Invoke-CerRailHome([string]$homeName) {
    foreach ($m in $CerMods) {
        if ($null -eq $m.Win) { continue }
        $hb = $m.Win.FindName($homeName)
        if ($null -ne $hb) { $hb.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))); return }
    }
    Show-Home -Launcher
}
# oznaka trenutnog modula (Operacije: stranica Izvjestaji = stavka Izvjestaji)
function Update-CerRailSel($win) {
    $m = Get-CerModOfWin $win
    if ($null -eq $m -or $null -eq $m.Rail) { return }
    $sel = $m.Key
    if ($m.Key -eq 'Operacije' -and (Get-OPageKey) -eq 'R') { $sel = 'R' }
    foreach ($it in $CerRailItems) {
        $b = $m.Rail.FindName($it.N)
        if ($null -ne $b) { $b.Tag = $(if ($it.Key -and $it.Key -eq $sel) { 'Sel' } else { $null }) }
    }
}

# ---------- ukljucivanje u prozore ----------
foreach ($x in @(@($sWin, 'BtnHomeS'), @($wWin, 'BtnHomeW'), @($oWin, 'BtnHomeO'), @($kWin, 'BtnHomeK'), @($pWin, 'BtnHomeP'), @($fWin, 'BtnHomeF'), @($prWin, 'BtnHomePr'), @($ktWin, 'BtnHomeKt'))) {
    try { Add-CerModButton $x[0] $x[1] } catch { Write-AuditLog "NAVIGACIJA dugme Moduli ($($x[1])): $($_.Exception.Message)" }
    try { Add-CerRail $x[0] $x[1] } catch { Write-AuditLog "NAVIGACIJA traka modula ($($x[1])): $($_.Exception.Message)" }        # 3.69.0
}
# Operacije: oznaka u traci prati stranicu (Izvjestaji / ostale)
$oNav.Add_SelectionChanged({ Update-CerRailSel $oWin })
# Launcher i moduli: polje na sredini trake prozora (3.37.0: i Launcher, kao moduli)
foreach ($x in @(@($lnWin, $lnBtnTheme), @($sWin, $sBtnTheme), @($wWin, $wBtnTheme), @($oWin, $oBtnTheme), @($kWin, $kBtnTheme), @($pWin, $pBtnTheme), @($fWin, $fBtnTheme), @($prWin, $prBtnTheme), @($ktWin, $ktBtnTheme))) {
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
        [CerKeys]::Install()
    } catch { Write-AuditLog "NAVIGACIJA Ctrl+K: $($_.Exception.Message)" }
}
# odjava: podaci pretrage se ucitaju ponovo pri sljedecoj prijavi
function Reset-CerSearchData {
    $state.Gs = @{ Loaded = $false; Loading = $false; Cache = @{}; Rules = $null }
    $state.ModOrder.Clear(); $state.NavBack.Clear()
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
function Test-CerGsFocus { $fe = [System.Windows.Input.Keyboard]::FocusedElement; return ($fe -is [System.Windows.Controls.TextBox] -and $fe.Tag -is [hashtable] -and $fe.Tag.GsBox) }

# ---------- 3.69.0 (novi izgled): Launcher - bocna navigacija, glavne radnje u zaglavlju i brze akcije ----------
# Svaka stavka otvara modul istim putem kao kartica (Open-CerModule: licenca, server / baza, prvo ucitavanje); brze akcije i
# Izvjestaji otvaraju Operacije na trazenoj stranici. Novi izvjestaj = Operacije - Izvjestaji i dugme Novi izvjestaj.
function Open-CerOPage([string]$key) {
    if (-not (Open-CerModule 'Operacije')) { return $false }
    if ($key -eq 'R' -and -not $state.ORepLoaded) { Update-ORep }
    $i = [array]::IndexOf([string[]]$OPageKeys, $key)
    if ($i -ge 0) { Select-OPage $i }
    return $true
}
function Invoke-CerLauncherNav([string]$what) {
    switch ($what) {
        'NavSessL'   { [void](Open-CerModule 'Sesije') }
        'HdrSessL'   { [void](Open-CerModule 'Sesije') }
        'NavOpsL'    { [void](Open-CerModule 'Operacije') }
        'NavWhL'     { [void](Open-CerModule 'Zalihe') }
        'NavSifL'    { [void](Open-CerModule 'Sifarnici') }
        'NavKntL'    { [void](Open-CerModule 'Kontakti') }
        'NavPrbL'    { [void](Open-CerModule 'Problemi') }
        'NavFirmaL'  { [void](Open-CerModule 'Kompanija') }
        'NavSetL'    { [void](Open-CerModule 'Podesavanja') }
        'NavGoL'     { [void](Open-CerModule 'SSMS') }
        'NavRepL'    { [void](Open-CerOPage 'R') }
        'QaRepL'     { [void](Open-CerOPage 'R') }
        'QaArtL'     { [void](Open-CerOPage 'A') }
        'QaPicL'     { [void](Open-CerOPage 'P') }
        'QaDocL'     { [void](Open-CerOPage 'D') }
        'HdrRepL'    {
            if (Open-CerOPage 'R') {
                Invoke-Later $oWin { $orBtnNew.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
            }
        }
        'NavSearchL' { $c = Get-CerGsCtx $lnWin; if (Test-CerGsReady $c) { Enter-CerSearch $c } }
    }
}
foreach ($n in @($lnNav.Keys)) {
    $b = $lnNav[$n]
    if ($b -isnot [System.Windows.Controls.Button] -or $n -eq 'NavHomeL') { continue }      # Pocetna je trenutna stranica
    try { $b.Add_Click([scriptblock]::Create("Invoke-CerLauncherNav '$n'")) } catch { Write-AuditLog "NAVIGACIJA Launcher ($n): $($_.Exception.Message)" }
}
