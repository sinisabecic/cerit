
# ---------- Izvjestaji: tipovi i periodi (isti kljucevi kao u Posalji-Izvjestaje.ps1) ----------
$RepTypes = [ordered]@{
    'ZALIHE'        = @{ Label = 'Artikli i zalihe';     Color = '#C77C12'; Prefix = 'Zalihe'; Icon = 0xE7B8; Group = 'Artikli'
                         Desc = 'Po klasifikacijama, zaliha i kolone po izboru.' }
    'PRATI'         = @{ Label = 'Prati artikal';        Color = '#0F7B8A'; Prefix = 'Pracenje'; Icon = 0xE890; Group = 'Artikli'
                         Desc = 'Izabrani artikli ili klasifikacije: prodaja, ulaz, zaliha, cijena, akcija i izmjene od prethodnog izvještaja. PDF ili Excel, i sa slikom.' }
    'PROD_OBJEKAT'  = @{ Label = 'Prodaja po objektu';   Color = '#1D9E75'; Prefix = 'Prodaja'; Icon = 0xE719; Group = 'Prodaja'
                         Desc = 'Promet po objektima za izabrani period.'
                         Cols = 'Objekat, Naziv objekta, Dokumenata, Bez PDV, PDV, Sa PDV, Udio %' }
    'PROD_KORISNIK' = @{ Label = 'Prodaja po korisniku'; Color = '#7F77DD'; Prefix = 'Prodaja'; Icon = 0xE77B; Group = 'Prodaja'
                         Desc = 'Po nosiocu troška na stavkama.'
                         Cols = 'Nosilac troška, Naziv nosioca, Dokumenata, Bez PDV, PDV, Sa PDV, Udio % (stavke bez nosioca su jedan red)' }
    'PROD_KUPAC'    = @{ Label = 'Prodaja po kupcu';     Color = '#378ADD'; Prefix = 'Prodaja'; Icon = 0xE716; Group = 'Prodaja'
                         Desc = 'Promet po kupcima, najveći prvi.'
                         Cols = 'Kupac, Naziv kupca, Dokumenata, Bez PDV, PDV, Sa PDV, Udio %' }
    'OBRACUN'       = @{ Label = 'Obračun izdatih računa'; Color = '#C2185B'; Prefix = 'Obracun'; Icon = 0xE9F9; Group = 'Dokumenti'
                         Desc = 'Detaljno po vrstama dokumenata, kao Pantheonov ispis 164.'
                         Cols = 'Broj, Datum, Kupac, Ident, Naziv, Količina, JM, Cijena, R. %, P. %, Popust, Vrijednost; po vrsti dokumenta UKUPNO' }
    'PROD_ARTIKAL'  = @{ Label = 'Prodaja po artiklu';   Color = '#D85A30'; Prefix = 'Prodaja'; Icon = 0xE8FD; Group = 'Prodaja'
                         Desc = 'Količine i vrijednosti po artiklu ili artikli bez prodaje u periodu.'
                         Cols = 'Ident, Naziv, Klasifikacija, JM, Količina, Dokumenata, Bez PDV, PDV, Sa PDV, Udio %' }
    'SQL'           = @{ Label = 'Vlastiti upit (SQL)'; Color = '#5B6B7F'; Prefix = 'Izvjestaj'; Icon = 0xE943; Group = 'Vlastiti'
                         Desc = 'Tvoj SELECT upit: provjera rezultata, Excel sa grupama, analitikom i sumarnom tabelom po izboru.'
                         Cols = 'kolone iz upita' }
}
$RepPeriods = [ordered]@{
    'DANAS' = 'Danas (do trenutka slanja)'; 'JUCE' = 'Juče'; 'ZADNJIH_7' = 'Prethodnih 7 dana'; 'SEDMICA' = 'Ova sedmica (od ponedjeljka)'
    'PRET_SEDMICA' = 'Prethodna sedmica'; 'MJESEC' = 'Ovaj mjesec'; 'PRET_MJESEC' = 'Prethodni mjesec'; 'ZADNJIH_30' = 'Zadnjih 30 dana'
    'ZADNJIH_90' = 'Zadnjih 90 dana'; 'ZADNJIH_180' = 'Zadnjih 6 mjeseci'; 'ZADNJIH_365' = 'Zadnjih 12 mjeseci'; 'GODINA' = 'Ova godina'
    'PRET_GODINA' = 'Prethodna godina'; 'OPCIONO' = 'Opciono (datum od - do)'
}
# nazivi perioda u naslovu mejla ({period}) - isto kao $PeriodNames u Posalji-Izvjestaje.ps1
$RepPeriodNames = @{
    'DANAS' = 'danas'; 'JUCE' = 'juče'; 'ZADNJIH_7' = 'prethodnih 7 dana'; 'SEDMICA' = 'ova sedmica'; 'PRET_SEDMICA' = 'prethodna sedmica'
    'MJESEC' = 'ovaj mjesec'; 'PRET_MJESEC' = 'prethodni mjesec'; 'ZADNJIH_30' = 'zadnjih 30 dana'; 'ZADNJIH_90' = 'zadnjih 90 dana'
    'ZADNJIH_180' = 'zadnjih 6 mjeseci'; 'ZADNJIH_365' = 'zadnjih 12 mjeseci'; 'GODINA' = 'ova godina'; 'PRET_GODINA' = 'prethodna godina'; 'OPCIONO' = 'period'
}
# isto kao Get-Period u skripti: @(od, do bez tog dana); OPCIONO = $od .. $do (ukljucivo), bez datuma $null
# 4.15.0: nedjelja je neradni dan (acParametri.bezNedjelje, server 1.47.0): Juce je ponedjeljkom subota; prodaja i obracun ne racunaju nedjelju
$RepNoSunNeed = [version]'1.47.0'
function Add-ORepNoSundaySql([string]$sql, [bool]$on) {
    if (-not $on) { return $sql }
    $w = 'm.adDate >= @od AND m.adDate < @do'
    if (-not $sql.Contains($w)) { throw 'Upit nema uslov perioda (bez nedjelje).' }
    return $sql.Replace($w, "$w AND DATEDIFF(day, 0, m.adDate) % 7 <> 6")
}
function Test-ORepNoSun($r) {
    if ($null -eq $r) { return $false }
    $c = $(if ($r.Tip -eq 'OBRACUN') { $r.RuObrPeriodNs } elseif ($r.Tip -eq 'SQL') { $r.RuSqlPeriodNs } elseif ($r.Tip -like 'PROD_*') { $r.RuPeriodNs } else { $null })
    return ($null -ne $c -and $c.IsChecked -eq $true)
}
function Get-ORepPeriodName($r, [string]$key) {
    if (-not (Test-ORepNoSun $r)) { return $RepPeriodNames[$key] }
    if ($key -eq 'JUCE') { return 'prethodni radni dan' }
    if ($key -eq 'DANAS' -or $r.Tip -eq 'SQL' -or ($r.Tip -eq 'PROD_ARTIKAL' -and $r.RuModeUnsold.IsChecked -eq $true)) { return $RepPeriodNames[$key] }
    if ($key -eq 'OPCIONO') { return 'bez nedjelje' }
    return "$($RepPeriodNames[$key]) bez nedjelje"
}
function Get-ORepPeriod([string]$key, [datetime]$now, $od = $null, $do = $null, [bool]$noSun = $false) {
    $d = $now.Date
    $mon = $d.AddDays(-(([int]$d.DayOfWeek + 6) % 7))
    $m1 = New-Object DateTime($d.Year, $d.Month, 1)
    $y1 = New-Object DateTime($d.Year, 1, 1)
    switch ($key) {
        'DANAS'        { return @($d, $d.AddDays(1)) }
        'ZADNJIH_7'    { return @($d.AddDays(-7), $d) }
        'SEDMICA'      { return @($mon, $d.AddDays(1)) }
        'PRET_SEDMICA' { return @($mon.AddDays(-7), $mon) }
        'MJESEC'       { return @($m1, $d.AddDays(1)) }
        'PRET_MJESEC'  { return @($m1.AddMonths(-1), $m1) }
        'ZADNJIH_30'   { return @($d.AddDays(-30), $d) }
        'ZADNJIH_90'   { return @($d.AddDays(-90), $d) }
        'ZADNJIH_180'  { return @($d.AddMonths(-6), $d) }
        'ZADNJIH_365'  { return @($d.AddYears(-1), $d) }
        'GODINA'       { return @($y1, $d.AddDays(1)) }
        'PRET_GODINA'  { return @($y1.AddYears(-1), $y1) }
        'OPCIONO'      { if ($null -eq $od -or $null -eq $do) { return $null }; return @(([datetime]$od).Date, ([datetime]$do).Date.AddDays(1)) }
        default        { $x = $d.AddDays(-1); if ($noSun -and $x.DayOfWeek -eq [DayOfWeek]::Sunday) { $x = $x.AddDays(-1) }; return @($x, $x.AddDays(1)) }
    }
}
# datum iz acParametri (yyyy-MM-dd; PowerShell 7 ga moze vec pretvoriti u DateTime)
function ConvertTo-ORepParamDate($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [datetime]) { return $v.Date }
    $x = ConvertTo-ODate ([string]$v)
    if ($x.Ok -and $null -ne $x.Value) { return ([datetime]$x.Value).Date }
    return $null
}
# Podrazumijevane vrste dokumenata (3.28): isti spisak za sve izvjestaje prodaje i za nov Obracun
# (isto kao $SalesDocTypes u Posalji-Izvjestaje.ps1 1.15.0)
$RepSalesDocTypes = @(
    '3000', '3001', '3002', '3003', '3004', '3005', '3006', '3007', '3008', '3009', '300A', '300C', '3010', '3011', '3071', '3081',
    '3090', '3091', '3092', '3093', '3094', '3095', '3096',
    '3100', '3110', '3111', '3121', '3131', '3141', '3142', '3151', '3161', '3162', '3163', '3164', '3165', '3166', '3167', '3168',
    '3169', '316A', '316B', '316C', '3170', '3171', '3172', '3175', '3181', '3191', '3192', '3193', '3194', '3195', '3196', '31A1', '31C2',
    '3211', '3221', '3231', '3241', '3242', '3251', '3261', '3262', '3263', '3264', '3265', '3271', '3291', '3292', '3293', '3294',
    '3295', '3296', '32A1', '32C1')
function Get-ORepDefaultDocTypes([string]$tip) { return $RepSalesDocTypes }
# Kriterijumi sumarne tabele (isti kljucevi kao $SummaryDims na serveru); Zalihe i artikli bez prodaje: prvih 6 (osobine artikla)
$RepSumDims = [ordered]@{
    'klas' = 'Klasifikacija'; 'grupa' = 'Grupa klasifikacije'; 'podgrupa' = 'Podgrupa klasifikacije'; 'brend' = 'Brend'
    'proizv' = 'Proizvođač'; 'dob' = 'Primarni dobavljač'; 'artikal' = 'Artikal'; 'objekat' = 'Objekat'; 'vrsta' = 'Vrsta dokumenta'
    'kupac' = 'Kupac'; 'korisnik' = 'Korisnik (nosilac troška)'; 'mjesec' = 'Mjesec'
}
$RepItemSumDims = @('klas', 'grupa', 'podgrupa', 'brend', 'proizv', 'dob')
# Kriterijumi po tipu: bez onog po kojem je izvjestaj vec grupisan
function Get-ORepSumDimKeys([string]$tip) {
    if ($tip -eq 'ZALIHE') { return $RepItemSumDims }
    $skip = @{ 'PROD_OBJEKAT' = 'objekat'; 'PROD_KORISNIK' = 'korisnik'; 'PROD_KUPAC' = 'kupac'; 'PROD_ARTIKAL' = 'artikal' }[$tip]
    return @($RepSumDims.Keys | Where-Object { $_ -ne $skip })
}
$RepUnsoldCols = 'Ident, Naziv, Klasifikacija, JM, Zaliha, Cijena sa PDV, Vrijednost zalihe, Zadnja prodaja, Dana od zadnje prodaje (najveća vrijednost zalihe prva kod Prvih N)'
function Get-ORepParams([string]$json) {
    $p = $null
    if ($json) { try { $p = $json | ConvertFrom-Json } catch { $p = $null } }
    $r = @{ Period = 'JUCE'; Objekti = @(); Top = 0; BezZalihe = $false; Zakljucani = $false; Naslov = ''; Cc = ''; Uslov = 0; Vrijednost = [decimal]0; Raw = $p
            ZLay = 0; ZDim = 'klas'; Razmak = 1; NaslovGrupe = $true; SlikaPx = 64
            Od = $null; Do = $null; Vrste = @(); Identi = ''; Nacin = ''; Analitika = $false; Sumarno = @(); UnAktivni = $true; UnSaZalihom = $false }
    if ($null -ne $p) {
        $zl = Get-ORepZLayoutFromRaw $p; $r.ZLay = [int]$zl[0]; $r.ZDim = [string]$zl[1]          # izgled Zaliha (3.35.0)
        if ($p.razmak) { $r.Razmak = [Math]::Max(1, [Math]::Min(2, [int]$p.razmak)) }
        if ($p.slikaPx) { try { $r.SlikaPx = [Math]::Max(24, [Math]::Min(400, [int]$p.slikaPx)) } catch { } }      # velicina slike artikla (3.38.0)
        if ($p.bezNaslovaGrupe) { $r.NaslovGrupe = $false }
        if ($p.bezZalihe) { $r.BezZalihe = [bool]$p.bezZalihe }
        if ($p.zakljucani) { $r.Zakljucani = [bool]$p.zakljucani }
        if ($p.naslov) { $r.Naslov = ([string]$p.naslov).Trim() }
        if ($p.cc) { $r.Cc = ([string]$p.cc).Trim() }
        if ($p.zalihaUslov) { $r.Uslov = [Math]::Max(0, [array]::IndexOf([string[]]@($RepStockOps | ForEach-Object { $_.Key }), [string]$p.zalihaUslov)) }
        if ($null -ne $p.zalihaVrijednost) { try { $r.Vrijednost = [decimal]$p.zalihaVrijednost } catch { } }
        if ($p.period -and $RepPeriods.Contains([string]$p.period)) { $r.Period = [string]$p.period }
        if ($p.objekti) { $r.Objekti = @($p.objekti | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) }
        if ($p.top) { $r.Top = [int]$p.top }
        # prodaja i sumarna tabela (Cer IT 3.26, Posalji-Izvjestaje.ps1 1.13.0)
        $r.Od = ConvertTo-ORepParamDate $p.od; $r.Do = ConvertTo-ORepParamDate $p.do
        if ($p.vrste) { $r.Vrste = @($p.vrste | ForEach-Object { ([string]$_).Trim().ToUpper() } | Where-Object { $_ }) }
        if ($p.identi) { $r.Identi = (@(@($p.identi) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })) -join ', ' }      # tekst (prodaja) ili niz (obracun, 3.61.0)
        if ([string]$p.nacin -eq 'NEPRODATI') { $r.Nacin = 'NEPRODATI' }
        if ($p.analitika) { $r.Analitika = $true }
        if ($p.sumarno) { $r.Sumarno = @($p.sumarno | ForEach-Object { ([string]$_).Trim() } | Where-Object { $RepSumDims.Contains($_) }) }
        if ($null -ne $p.samoAktivni) { $r.UnAktivni = [bool]$p.samoAktivni }
        if ($p.samoSaZalihom) { $r.UnSaZalihom = $true }
    }
    return $r
}
# Naziv perioda za tabelu pravila (Opciono: datumi)
function Format-ORepPeriodLabel($p) {
    if ($p.Period -eq 'OPCIONO') {
        if ($null -eq $p.Od -or $null -eq $p.Do) { return 'opciono (bez datuma)' }
        return "$(([datetime]$p.Od).ToString('dd.MM.yyyy')) - $(([datetime]$p.Do).ToString('dd.MM.yyyy'))"
    }
    if ($null -ne $p.Raw -and $p.Raw.bezNedjelje -eq $true) { return "$($RepPeriods[$p.Period]), bez nedjelje" }      # 4.15.0
    return $RepPeriods[$p.Period]
}
# Kratak opis pravila u tabeli (kolona Detalji)
function Get-ORepDetails($row) {
    $tip = [string]$row['Tip']
    if ($tip -eq 'PRATI') { return Get-ORepWatchDetails $row }          # 3.58.0
    if ($tip -eq 'ZALIHE' -or -not $RepTypes.Contains($tip)) {
        $zp = Get-ORepParams ([string]$row['Parametri'])
        $z = $(if ($zp.BezZalihe) { '  ·  bez zalihe' } elseif ([string]$row['SamoSaZalihom'] -eq 'DA') { '  ·  sa zalihom' } else { '' })
        if ($zp.Zakljucani) { $z += '  ·  zaključani' }
        if ($zp.Uslov -gt 0) { $z += "  ·  zaliha $($RepStockOps[$zp.Uslov].Sign) $($zp.Vrijednost.ToString('0.0000', [System.Globalization.CultureInfo]::InvariantCulture))" }
        if ($zp.Cc) { $z += "  ·  cc: $(@(($zp.Cc -split '[,;\s]+') | Where-Object { $_ }).Count)" }
        if ($zp.ZLay -gt 0) { $z += '  ·  ' + $(if ($zp.ZLay -eq 2) { 'kartice' } else { 'grupe' }) + ' po ' + $RepZDimShort[$zp.ZDim] }
        if ($zp.Objekti.Count -gt 0) { $z += "  ·  objekti: $($zp.Objekti.Count)" }
        if ($zp.Analitika) { $z += '  ·  analitika' }
        if ($zp.Sumarno.Count -gt 0) { $z += "  ·  sumarno: $($zp.Sumarno.Count)" }
        $bz = $(if ($null -ne $zp.Raw -and $zp.Raw.tipNaziv -and $RepTypes.Contains($tip)) { "$($RepTypes[$tip].Label)  ·  " } else { '' })      # vlastiti tip: osnova (3.32.0)
        return $bz + 'Kolone: ' + (Format-ORepCols ([string]$row['KoloneKljucevi'])) + $z
    }
    $p = Get-ORepParams ([string]$row['Parametri'])
    if ($tip -eq 'SQL') {
        $raw = $p.Raw
        $parts = @()
        if ($null -ne $raw -and $raw.tipNaziv) { $parts += ([string]$raw.tipNaziv).Trim() }
        $parts += (Format-ORepPeriodLabel $p)
        $q = $(if ($null -ne $raw -and $raw.sql) { (([string]$raw.sql) -replace '--[^\r\n]*', ' ' -replace '\s+', ' ').Trim() } else { '' })
        $parts += "upit: $(if ($q.Length -gt 48) { $q.Substring(0, 47) + '…' } elseif ($q) { $q } else { '(prazan)' })"
        if ($null -ne $raw -and [string]$raw.izgled -eq 'GRUPE' -and $raw.grupa) { $parts += "grupe po: $($raw.grupa)" }
        if ($null -ne $raw -and [string]$raw.izgled -eq 'KARTICE' -and $raw.grupa) { $parts += "kartice po: $($raw.grupa)" }
        if ($null -ne $raw -and $raw.ukupno) { $parts += 'UKUPNO' }
        if ($p.Analitika) { $parts += 'analitika' }
        if ($null -ne $raw -and $raw.zbirno) { $parts += 'sumarno' }
        if ($p.Cc) { $parts += "cc: $(@(($p.Cc -split '[,;\s]+') | Where-Object { $_ }).Count)" }
        return $parts -join '  ·  '
    }
    if ($tip -eq 'OBRACUN') {
        $vr = @(if ($p.Raw -and $p.Raw.vrste) { $p.Raw.vrste })
        $parts = @((Format-ORepPeriodLabel $p), "vrste: $($vr.Count)$(if ($vr.Count) { ' (' + (($vr | Select-Object -First 4) -join ', ') + $(if ($vr.Count -gt 4) { ', ...' }) + ')' })")
        if ($p.Objekti.Count -gt 0) { $parts += "objekti: $($p.Objekti.Count)" }
        $ol = @($RepObrLayouts | Where-Object { $_.Key -and $_.Key -eq [string]$p.Raw.izgled })
        if ($ol.Count -gt 0) { $parts += @{ 'BOJE' = 'grupe u bojama'; 'KARTICE' = 'kartice po vrsti'; 'OBICNA' = 'obična tabela'; 'GRADOVI' = "po gradovima ($(@($p.Raw.gradovi).Count))" }[$ol[0].Key] }
        if ($p.Analitika) { $parts += 'analitika' }
        if ($p.Sumarno.Count -gt 0) { $parts += "sumarno: $($p.Sumarno.Count)" }
        if ($p.Cc) { $parts += "cc: $(@(($p.Cc -split '[,;\s]+') | Where-Object { $_ }).Count)" }
        if ($p.Raw.tipNaziv) { $parts = @($RepTypes[$tip].Label) + $parts }
        return $parts -join '  ·  '
    }
    $parts = @()
    if ($null -ne $p.Raw -and $p.Raw.tipNaziv) { $parts += $RepTypes[$tip].Label }
    if ($tip -eq 'PROD_ARTIKAL' -and $p.Nacin -eq 'NEPRODATI') { $parts += 'BEZ PRODAJE' }
    $parts += (Format-ORepPeriodLabel $p)
    $parts += $(if ($p.Vrste.Count -gt 0) { "vrste: $($p.Vrste.Count)" } else { "podrazumijevane vrste ($($RepSalesDocTypes.Count))" })
    if ($tip -ne 'PROD_ARTIKAL') { $parts += $(if ($p.Objekti.Count -gt 0) { "objekti: $($p.Objekti.Count)" } else { 'svi objekti' }) }
    if ($p.Identi) {                                                          # 3.60.0: spisak artikala (broj) i obrazac
        $il = @(($p.Identi -split '[,;\r\n]+') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        $ie = @($il | Where-Object { -not $_.Contains('%') }); $ip = @($il | Where-Object { $_.Contains('%') })
        if ($ie.Count -gt 3) { $parts += "artikli: $($ie.Count)" } elseif ($ie.Count -gt 0) { $parts += "identi: $($ie -join ', ')" }
        if ($ip.Count -gt 0) { $parts += "obrazac: $($ip -join ', ')" }
    }
    if ($p.Top -gt 0) { $parts += "prvih $($p.Top)" }
    if ($null -ne $p.Raw -and @('GRUPE', 'KARTICE') -contains [string]$p.Raw.izgled -and $RepSumDims.Contains([string]$p.Raw.grupa)) {
        $parts += "$(if ([string]$p.Raw.izgled -eq 'KARTICE') { 'kartice' } else { 'grupe' }) po: $($RepSumDims[[string]$p.Raw.grupa].ToLower())"
    }
    if ($p.Analitika) { $parts += 'analitika' }
    if ($p.Sumarno.Count -gt 0) { $parts += "sumarno: $($p.Sumarno.Count)" }
    if ($null -ne $p.Raw -and $null -ne $p.Raw.kolone) { $parts += "kolone: $(@($p.Raw.kolone).Count + 1)" }
    if ($null -ne $p.Raw -and $RepWatchFormats.Contains([string]$p.Raw.format) -and [string]$p.Raw.format -ne 'XLSX') { $parts += $RepWatchFormats[[string]$p.Raw.format] }      # 3.60.0
    if ($p.Cc) { $parts += "cc: $(@(($p.Cc -split '[,;\s]+') | Where-Object { $_ }).Count)" }
    return $parts -join '  ·  '
}

$sqlRepSalesCheck = Get-CerText 'sql\RepSalesCheck.sql'
$sqlRepUnsoldCheck = Get-CerText 'sql\RepUnsoldCheck.sql'
$sqlRepDocTypes = Get-CerText 'sql\RepDocTypes.sql'

# Izbor tipa za novi izvjestaj; vraca kljuc tipa ili $null
function Select-ORepType {
    $w = New-WpfWindow $repTypeXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $state.RepPick = $null
    $list = $w.FindName('TypeList')
    $mk = { param($hex) [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($hex)) }
    foreach ($grp in @('Artikli', 'Prodaja', 'Dokumenti', 'Vlastiti')) {
        $keys = @($RepTypes.Keys | Where-Object { $RepTypes[$_].Group -eq $grp -and -not $state.RepTypeHidden[$_] })      # obrisani tipovi se ne nude (3.31.0)
        $custom = @()
        if ($grp -eq 'Vlastiti') { $custom = Get-ORepCustomTypes }
        if ($keys.Count -eq 0 -and $custom.Count -eq 0) { continue }
        $h = New-Object System.Windows.Controls.TextBlock
        $h.Text = $grp; $h.FontSize = 12; $h.Margin = New-Object System.Windows.Thickness(2, 12, 0, 8)
        $h.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$list.Children.Add($h)
        $ug = New-Object System.Windows.Controls.Primitives.UniformGrid
        $ug.Columns = 2
        foreach ($k in $keys) {
            $ti = $RepTypes[$k]
            $b = New-Object System.Windows.Controls.Button
            $b.Style = $w.FindResource('TypeCard')
            $b.Tag = $k
            $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8)
            $b.MinHeight = 74
            $sp = New-Object System.Windows.Controls.StackPanel
            $row = New-Object System.Windows.Controls.StackPanel
            $row.Orientation = 'Horizontal'
            $ic = New-Object System.Windows.Controls.TextBlock
            $ic.Text = [string][char]$ti.Icon; $ic.FontSize = 15; $ic.Margin = New-Object System.Windows.Thickness(0, 1, 10, 0)
            $ic.FontFamily = $w.FindResource('IconFont'); $ic.Foreground = (& $mk $ti.Color); $ic.VerticalAlignment = 'Center'
            $tt = New-Object System.Windows.Controls.TextBlock
            $tt.Text = $ti.Label; $tt.FontWeight = 'SemiBold'; $tt.VerticalAlignment = 'Center'
            [void]$row.Children.Add($ic); [void]$row.Children.Add($tt)
            $ds = New-Object System.Windows.Controls.TextBlock
            $ds.Text = $ti.Desc; $ds.FontSize = 12; $ds.TextWrapping = 'Wrap'; $ds.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0)
            $ds.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
            [void]$sp.Children.Add($row); [void]$sp.Children.Add($ds)
            $b.Content = $sp
            $b.Add_Click({ param($s, $e) $state.RepPick = [string]$s.Tag; [System.Windows.Window]::GetWindow($s).Close() })
            [void]$ug.Children.Add($b)
        }
        # vlastiti tipovi (3.29 / 3.31): svaki vlastiti tip (iz tabele tipova i iz pravila). Ako tip ima pravila, novo pravilo dobija
        # upit i podesavanja iz zadnjeg; inace prazan upit sa izabranim tipom
        if ($grp -eq 'Vlastiti') {
            $tpl = @{}
            foreach ($tp0 in (Get-ORepSqlTemplates)) { $tpl[$tp0.Name.ToLower()] = $tp0 }
            foreach ($ct in $custom) {
                $tp = $tpl[$ct.Name.ToLower()]
                if ($null -eq $tp) { $tp = @{ Id = 0; Name = $ct.Name; Rule = ''; Tip = 'SQL' } }
                $b = New-Object System.Windows.Controls.Button
                $b.Style = $w.FindResource('TypeCard'); $b.Tag = $(if ($tp.Id -gt 0) { "SQL#$($tp.Id)" } else { "SQLT:$($ct.Name)" })
                $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8); $b.MinHeight = 74
                $sp = New-Object System.Windows.Controls.StackPanel
                $row = New-Object System.Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'
                $ic = New-Object System.Windows.Controls.TextBlock
                $tst = Get-ORepTypeStyle $ct.Base $tp.Name
                $ic.Text = [string][char]$tst.Icon; $ic.FontSize = 15; $ic.Margin = New-Object System.Windows.Thickness(0, 1, 10, 0)
                $ic.FontFamily = $w.FindResource('IconFont'); $ic.Foreground = (& $mk $tst.Color); $ic.VerticalAlignment = 'Center'
                $tt = New-Object System.Windows.Controls.TextBlock
                $tt.Text = $tp.Name; $tt.FontWeight = 'SemiBold'; $tt.VerticalAlignment = 'Center'; $tt.TextTrimming = 'CharacterEllipsis'
                [void]$row.Children.Add($ic); [void]$row.Children.Add($tt)
                $ds = New-Object System.Windows.Controls.TextBlock
                $ds.Text = $(if ($tp.Id -gt 0) { "Vlastiti tip ($($RepTypes[$ct.Base].Label)): novo pravilo sa podešavanjima iz '$($tp.Rule)'." } else { 'Vlastiti tip: novo pravilo sa tvojim upitom.' }); $ds.FontSize = 12; $ds.TextWrapping = 'Wrap'
                $ds.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0)
                $ds.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
                [void]$sp.Children.Add($row); [void]$sp.Children.Add($ds)
                $b.Content = $sp
                $b.Add_Click({ param($s, $e) $state.RepPick = [string]$s.Tag; [System.Windows.Window]::GetWindow($s).Close() })
                [void]$ug.Children.Add($b)
            }
        }
        [void]$list.Children.Add($ug)
    }
    [void]$w.ShowDialog()
    return $state.RepPick
}

# Filter po tipu iznad tabele pravila (Svi + tipovi koji postoje, sa brojem pravila)
function Update-ORepTypeFilter {
    $wp = $oWin.FindName('RepTypes')
    $wp.Children.Clear()
    $trk = $wp.Parent                                       # segmentirana kontrola (3.34.0): siva podloga samo kad ima tipova
    if ($trk -is [System.Windows.Controls.Border]) { $trk.Visibility = [System.Windows.Visibility]::Collapsed }
    $v = $orGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return }
    if ($trk -is [System.Windows.Controls.Border]) { $trk.Visibility = [System.Windows.Visibility]::Visible }
    $dt = $v.Table
    if ($state.RepTypeSel -and @($dt.Select("Tip = '$($state.RepTypeSel)'")).Count -eq 0) { $state.RepTypeSel = '' }
    $items = @(@{ Key = ''; Label = 'Svi'; N = $dt.Rows.Count })
    foreach ($k in $RepTypes.Keys) {
        $n = @($dt.Select("Tip = '$k'")).Count
        if ($n -gt 0) { $items += @{ Key = $k; Label = $RepTypes[$k].Label; N = $n } }
    }
    $ix = 0
    foreach ($it in $items) {
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.Style = $oWin.FindResource('SegRadio')
        $rb.GroupName = 'RepTypeFilter'
        # 3.40.0: naziv i broj razdvojeni (broj u maloj oznaci), razmak izmedju dugmadi
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
        $lt = New-Object System.Windows.Controls.TextBlock; $lt.Text = $it.Label; $lt.VerticalAlignment = 'Center'
        $nb = New-Object System.Windows.Controls.Border
        $nb.Margin = New-Object System.Windows.Thickness(10, 0, 0, 0); $nb.Padding = New-Object System.Windows.Thickness(7, 0, 7, 1)
        $nb.CornerRadius = New-Object System.Windows.CornerRadius(8); $nb.MinWidth = 22; $nb.VerticalAlignment = 'Center'
        $nb.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush')
        $nt = New-Object System.Windows.Controls.TextBlock; $nt.Text = [string]$it.N; $nt.FontSize = 11; $nt.HorizontalAlignment = 'Center'
        $nt.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'AccentTextBrush')
        $nb.Child = $nt
        [void]$sp.Children.Add($lt); [void]$sp.Children.Add($nb)
        $rb.Content = $sp
        if ($ix++ -gt 0) { $rb.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0) }
        $rb.Tag = $it.Key
        $rb.IsChecked = ([string]$state.RepTypeSel -eq $it.Key)
        $rb.Add_Click({ param($s, $e) $state.RepTypeSel = [string]$s.Tag; Set-ORepTypeRowFilter })
        [void]$wp.Children.Add($rb)
    }
    Set-ORepTypeRowFilter
}
function Set-ORepTypeRowFilter {
    $v = $orGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return }
    Set-CerRowFilter $v $(if ($state.RepTypeSel) { "Tip = '$($state.RepTypeSel)'" } else { '' })
    Update-OEmpty $orGrid
    Update-ORepCount
}

# ---------- IZVJESTAJI KOMERCIJALISTIMA ----------
# Pravila i podesavanja su u bazi (SETUP - Izvjestaji komercijalistima.sql); mejlove salje server (Posalji-Izvjestaje.ps1,
# SQL Agent job). Aplikacija ovdje samo uredjuje pravila, upisuje zahtjeve "Posalji odmah" / "Test" i pokrece job.
$RepJob = 'Pantheon - Izvjestaji komercijalistima'
$RepDayNames = @('Pon', 'Uto', 'Sri', 'Čet', 'Pet', 'Sub', 'Ned')
# Kolone za Excel izvjestaja - isti kljucevi i redoslijed kao $ColCatalog u Posalji-Izvjestaje.ps1
$RepColCatalog = @(
    @{ Key = 'Ident';           Label = 'Ident' },
    @{ Key = 'Slika';           Label = 'Slika artikla' },                  # 3.38.0 / skripta 1.21.0: slika u celiji Excela
    @{ Key = 'Naziv';           Label = 'Naziv' },
    @{ Key = 'Klasifikacija';   Label = 'Klasifikacija' },
    @{ Key = 'JM';              Label = 'Jedinica mjere' },
    @{ Key = 'Zaliha';          Label = 'Zaliha (zbir objekata)' },
    @{ Key = 'ZalihaObj';       Label = 'Zaliha u objektima (kolona za svaki objekat)' },
    @{ Key = 'Proizvodjac';     Label = 'Proizvođač' },
    @{ Key = 'Brend';           Label = 'Brend (atribut)' },
    @{ Key = 'Webshop';         Label = 'Webshop (DA / NE)' },
    @{ Key = 'Aktivan';         Label = 'Aktivan (DA / NE)' },
    @{ Key = 'ZakljucanaCijena'; Label = 'Zaključana cijena (DA / NE)' },
    @{ Key = 'Outlet';          Label = 'Outlet (atribut)' },
    @{ Key = 'OsnovnaCijena';   Label = 'Cijena bez PDV (u objektima)' },
    @{ Key = 'MPCijena';        Label = 'Cijena sa PDV (u objektima)' },
    # 3.42.0 / skripta 1.22.0: kao u Artiklima - cijena umanjena za aktivni akcijski popust (u Excelu stara precrtana, nova crvena)
    @{ Key = 'AkcCijenaSa';     Label = 'Cijena sa PDV (u objektima, sa akcijskim popustom)' },
    @{ Key = 'AkcCijenaBez';    Label = 'Cijena bez PDV (u objektima, sa akcijskim popustom)' },
    @{ Key = 'AkcPopust';       Label = 'Akcijski popust % (aktivni)' },
    @{ Key = 'AkcDo';           Label = 'Akcijski popust traje do' },
    # 3.49.0 / skripta 1.24.0: marza % (anRTPriceP - Kalkulacija, Prodajna bez PDV), u objektima kao i cijena
    @{ Key = 'Marza';           Label = 'Marža % (prodajna bez PDV, u objektima)' },
    @{ Key = 'Dobavljac';       Label = 'Primarni dobavljač' },
    @{ Key = 'SifraDob';        Label = 'Dobavljačeva šifra' },
    @{ Key = 'Barkod';          Label = 'Barkod' },
    @{ Key = 'Uvoznik';         Label = 'Uvoznik' },
    @{ Key = 'ZemljaPorijekla'; Label = 'Zemlja porijekla' },
    @{ Key = 'Sastav';          Label = 'Sastav' },
    @{ Key = 'Unesen';          Label = 'Datum unosa' }
)
$RepDefaultCols = @('Ident', 'Naziv', 'Klasifikacija', 'JM', 'Zaliha')
# Izgled Excel tabele izvjestaja Zalihe (acParametri: izgled, grupa, razmak, bezNaslovaGrupe). 3.35.0 / Posalji-Izvjestaje.ps1 1.20.0:
# Tabela (obicna / grupe u bojama / kartice) + Grupisi po (kriterijum), kao Izvoz u Excel. Klasifikacije iz pravila i klasifikacija
# artikla se cuvaju starim kodovima (GRUPE_PRAVILO, GRUPE_KLASIF, KARTICE_PRAVILO, KARTICE_KLASIF - rade i sa skriptom 1.18.0 / 1.19.0),
# ostali kriterijumi kao izgled GRUPE / KARTICE + grupa (skripta 1.20.0).
$RepZLayouts = @('Obična tabela', 'Grupe (svaka grupa svojom bojom)', 'Kartice (svaka grupa na svom listu Excela)')
$RepZDims = [ordered]@{
    'pravilo'  = 'Klasifikacije iz pravila'
    'klas'     = 'Klasifikacija artikla'
    'grupa'    = 'Grupa klasifikacije (npr. P09)'
    'podgrupa' = 'Podgrupa klasifikacije (npr. P09-01)'
    'brend'    = 'Brend (atribut)'
    'proizv'   = 'Proizvođač'
    'dob'      = 'Primarni dobavljač'
    'objekat'  = 'Objekti (zaliha po objektu)'
}
# naslov grupe u Excelu (kao na serveru) i kratak opis za tabelu pravila
$RepZDimTitle = @{ 'pravilo' = 'Klasifikacija'; 'klas' = 'Klasifikacija'; 'grupa' = 'Grupa klasifikacije'; 'podgrupa' = 'Podgrupa klasifikacije'
                   'brend' = 'Brend'; 'proizv' = 'Proizvođač'; 'dob' = 'Primarni dobavljač'; 'objekat' = 'Objekat' }
$RepZDimShort = @{ 'pravilo' = 'klasifikacijama iz pravila'; 'klas' = 'klasifikaciji artikla'; 'grupa' = 'grupi klasifikacije'; 'podgrupa' = 'podgrupi klasifikacije'
                   'brend' = 'brendu'; 'proizv' = 'proizvođaču'; 'dob' = 'dobavljaču'; 'objekat' = 'objektima' }
$RepZOldCodes = @{ 'GRUPE_PRAVILO' = @(1, 'pravilo'); 'GRUPE_KLASIF' = @(1, 'klas'); 'KARTICE_PRAVILO' = @(2, 'pravilo'); 'KARTICE_KLASIF' = @(2, 'klas') }
# acParametri -> @(tabela 0 / 1 / 2, kriterijum)
function Get-ORepZLayoutFromRaw($p) {
    if ($null -eq $p -or -not $p.izgled) { return , @(0, 'klas') }
    $iz = [string]$p.izgled
    if ($RepZOldCodes.ContainsKey($iz)) { return , $RepZOldCodes[$iz] }
    if (@('GRUPE', 'KARTICE') -contains $iz -and $p.grupa -and $RepZDims.Contains([string]$p.grupa)) { return , @($(if ($iz -eq 'KARTICE') { 2 } else { 1 }), [string]$p.grupa) }
    return , @(0, 'klas')
}
# tabela + kriterijum -> @{ izgled; grupa } za acParametri (prazno = obicna tabela)
function Get-ORepZLayoutCode([int]$li, [string]$dim) {
    $o = [ordered]@{}
    if ($li -le 0 -or -not $dim) { return $o }
    $pre = @('', 'GRUPE', 'KARTICE')[[Math]::Min(2, $li)]
    if ($dim -eq 'pravilo') { $o['izgled'] = "$($pre)_PRAVILO" }
    elseif ($dim -eq 'klas') { $o['izgled'] = "$($pre)_KLASIF" }
    else { $o['izgled'] = $pre; $o['grupa'] = $dim }
    return $o
}
function Get-ORepZDim($r) {
    $keys = @($RepZDims.Keys)
    $i = $r.RuLayGroup.SelectedIndex
    if ($i -lt 0 -or $i -ge $keys.Count) { return 'klas' }
    return [string]$keys[$i]
}
$RepLayoutPalette = @(@('#FDEBD3', '#F7C08A'), @('#DCEBFB', '#9CC4EE'), @('#DFF3E4', '#97D3A6'), @('#EDE3FA', '#C3A8EC'))   # kao u Excelu (server)
# ---------- 3.61.0: Dokument u prilogu u kartici izgleda tabele; pregled kako izgleda PDF (kao Prati artikal) ----------
$RepPdfBands = @('#F7931D', '#378ADD', '#1D9E75', '#7F77DD', '#D85A30', '#C2185B', '#8C8C8C', '#E8B400')   # kao $ChartColors na serveru (trake grupa)
$RepLayCards = @{
    'ZALIHE'  = @{ Stack = 'RuZLayStack'; Orient = 'RuZOrientHost'; Prev = 'RuZPrevBox'; Add = 'RuZAddTitle'; Ana = 'RuZAna'; Sum = 'RuZSum' }
    'PROD'    = @{ Stack = 'RuSLayStack'; Orient = 'RuSOrientHost'; Prev = 'RuSLayPreview'; Add = 'RuSAddTitle'; Ana = 'RuAna'; Sum = 'RuSum' }
    'OBRACUN' = @{ Stack = 'RuOLayStack'; Orient = 'RuOOrientHost'; Prev = 'RuOLayPreview'; Add = 'RuOAddTitle'; Ana = 'RuObrAna'; Sum = 'RuObrSum' }
    'SQL'     = @{ Stack = 'RuQLayStack'; Orient = 'RuQOrientHost'; Prev = ''; Add = ''; Ana = 'RuSqlAna'; Sum = 'RuSqlSum' }
}
function Get-ORepLayCard([string]$tip) { if ($tip -like 'PROD_*') { return $RepLayCards['PROD'] } return $RepLayCards[$tip] }
# 3.62.0: kartica Dokument u prilogu kao kod Prati artikal - izbor formata (RuFmtSeg) ispod naslova, Strana PDF-a pored Raspored
# redova, napomena i zaglavlje pregleda iznad pregleda; sve iz spremista (RuFmtCard) u karticu tipa pravila
function Move-ORepFmtPanel($r) {
    $lc = Get-ORepLayCard $r.Tip
    if ($null -eq $lc -or $null -eq $r.RuFmtSeg) { return }
    $w = $r.Win
    $stack = $w.FindName($lc.Stack)
    if ($null -eq $stack) { return }
    foreach ($e in @($r.RuFmtSeg, $r.RuFmtOrientPanel, $r.RuFmtHint, $r.RuPrevHead)) { $p = $e.Parent; if ($null -ne $p) { $p.Children.Remove($e) } }
    $stack.Children.Insert(1, $r.RuFmtSeg)
    $oh = $w.FindName($lc.Orient); if ($null -ne $oh) { [void]$oh.Children.Add($r.RuFmtOrientPanel) }
    $pv = $(if ($lc.Prev) { $w.FindName($lc.Prev) } else { $null })
    if ($null -ne $pv -and $null -ne $pv.Parent) {
        $pp = $pv.Parent; $ix = $pp.Children.IndexOf($pv)
        $pp.Children.Insert($ix, $r.RuPrevHead); $pp.Children.Insert($ix, $r.RuFmtHint)
    } else { [void]$stack.Children.Add($r.RuFmtHint) }
    if ($null -ne $r.RuTblPanel) {                                            # 3.74.0: izgled tabele i zaglavlje firme vidljivi u kartici tipa
        $tp0 = $r.RuTblPanel.Parent; if ($null -ne $tp0) { $tp0.Children.Remove($r.RuTblPanel) }
        $hp = $r.RuFmtHint.Parent
        if ($hp -is [System.Windows.Controls.Panel]) { $hp.Children.Insert($hp.Children.IndexOf($r.RuFmtHint), $r.RuTblPanel) }
    }
    # 3.64.0: kartice u mejlu i animacije - odmah ispod Analitike (kod Prodaje ispod napomene uz Analitiku)
    if ($null -ne $r.RuKpiPanel) {
        $kp0 = $r.RuKpiPanel.Parent; if ($null -ne $kp0) { $kp0.Children.Remove($r.RuKpiPanel) }
        $acb = $w.FindName($lc.Ana)
        if ($null -ne $acb -and $acb.Parent -is [System.Windows.Controls.Panel]) {
            $ap = $acb.Parent; $ai = $ap.Children.IndexOf($acb) + 1
            if ($ai -lt $ap.Children.Count -and $ap.Children[$ai].Name -eq 'RuAnaHint') { $ai++ }
            $ap.Children.Insert($ai, $r.RuKpiPanel)
        }
    }
    $r.LayCard = $lc
    $r.AddOrig = @{}
    foreach ($k in @('Ana', 'Sum')) { $cb = $w.FindName($lc[$k]); if ($null -ne $cb) { $r.AddOrig[$k] = [string]$cb.Content } }
    $r.RuPrevPdf.IsChecked = $true
    foreach ($rb in @($r.RuPrevPdf, $r.RuPrevXls)) { $rb.Add_Checked({ Update-ORepLayPreviewAny }) }
}
# pregled: PDF ili Excel (uz PDF i Excel bira se prekidacem)
function Get-ORepPrevMode($r) {
    if ($null -eq $r -or $null -eq $r.FmtOn) { return 'XLSX' }
    $f = Get-ORepFormat $r
    if ($f -eq 'OBA') { if ($r.RuPrevXls.IsChecked -eq $true) { return 'XLSX' } return 'PDF' }
    return $f
}
function Update-ORepLayPreviewAny {
    $r = $state.RepDlg
    if ($null -eq $r) { return }
    if ($r.Tip -eq 'ZALIHE') { Update-ORepLayoutPreview } elseif ($r.Tip -eq 'OBRACUN') { Update-ORepOLayPreview } elseif ($r.Tip -like 'PROD_*') { Update-ORepSLayPreview }
}
# dodaci i pregled prema izabranom formatu (naslov kartice je uvijek Dokument u prilogu, 3.62.0)
function Update-ORepLayCardFormat($r, [string]$f) {
    $lc = $r.LayCard
    if ($null -eq $lc) { return }
    $w = $r.Win
    if ($lc.Add) { $at = $w.FindName($lc.Add); if ($null -ne $at) { $at.Text = 'Dodaci (prilog i mejl)' } }
    $cb = $w.FindName($lc.Ana)
    # 3.64.0 (server 1.31.0): Analitika je i prva strana PDF-a
    if ($null -ne $cb -and $r.AddOrig.Ana) { $cb.Content = $(switch ($f) { 'PDF' { 'Analitika: pokazatelji i grafikoni (prva strana PDF-a)' } 'OBA' { 'Analitika: pokazatelji i grafikoni (prva strana PDF-a i list u Excelu)' } default { $r.AddOrig.Ana } }) }
    $cb = $w.FindName($lc.Sum)
    if ($null -ne $cb -and $r.AddOrig.Sum) {
        $cb.Content = $(if ($f -ne 'PDF') { $r.AddOrig.Sum } elseif ($r.Tip -eq 'SQL') { 'Sumarna tabela po koloni (u mejlu, prvih 10 redova)' } else { 'Sumarna tabela u mejlu (prvih 10 redova), po kriterijumima:' })
    }
    Show-Visible $r.RuPrevSwitch ($f -eq 'OBA')
    $r.RuPrevLabel.Text = $(switch ($f) { 'PDF' { 'Pregled PDF-a' } 'OBA' { 'Pregled' } default { 'Pregled Excela' } })
    Update-ORepLayPreviewAny
}
# Mala strana PDF-a sa primjerom: naslov i linija u boji tipa, zaglavlje kolona, trake grupa, redovi naizmjenicno, zbirovi, Strana 1 / n.
# $spec kao za Show-OXlsxPreview (Heads, W, Mode PLAIN / GRUPE / BANDS / KARTICE, Groups (Title / Name, Rows, Sub), Rows, Total, More).
# $Look (3.72.0): izgled tabele; 'AUTO' = izbor iz Podesavanja ($TblLook), $null = kao ranije
function Show-ORepPdfPreview($panel, $spec, [string]$accent, [bool]$land, [string]$title, $Look = 'AUTO', [int]$Firm = 0) {
    if ($null -eq $panel) { return }
    $lk = $(if ($Look -is [string] -and $Look -eq 'AUTO') { $TblLook } else { $Look })
    if ($null -ne $lk) { $accent = [string]$lk.Base }
    $panel.Children.Clear()
    $br = { param([string]$hex) $b = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex)); $b.Freeze(); return $b }
    $tint = { param([string]$hex, [double]$t)
        $c = [System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($hex)
        $m = { param([byte]$v) [byte][Math]::Round((1 - $t) * 255 + $t * $v) }
        $b = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromRgb((& $m $c.R), (& $m $c.G), (& $m $c.B))); $b.Freeze(); return $b }
    $heads = [string[]]$spec.Heads
    $n = $heads.Count
    if ($n -eq 0) { return }
    $wts = @($spec.W)
    if ($null -eq $spec.W -or $wts.Count -ne $n) { $wts = @(for ($i = 0; $i -lt $n; $i++) { if ($i -eq 1 -and $n -gt 2) { 2.0 } else { 1.0 } }) }
    if (-not $accent) { $accent = '#0F7B8A' }
    $page = New-Object System.Windows.Controls.Border
    $page.Background = (& $br '#FFFFFF'); $page.CornerRadius = New-Object System.Windows.CornerRadius(3)
    $page.BorderThickness = New-Object System.Windows.Thickness(1); $page.Padding = New-Object System.Windows.Thickness(10, 8, 10, 6)
    $page.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    if (-not $land) { $page.MaxWidth = 300; $page.HorizontalAlignment = 'Center' }
    $sp = New-Object System.Windows.Controls.StackPanel
    $page.Child = $sp
    if ($Firm -gt 0) { [void]$sp.Children.Add((New-CerFirmPreview 0.9)) }       # 3.74.0: zaglavlje firme
    # naslov i firma, linija u boji
    $hg = New-Object System.Windows.Controls.Grid
    foreach ($x in @('*', 'Auto')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        if ($x -eq '*') { $cd.Width = New-Object System.Windows.GridLength([double]1, [System.Windows.GridUnitType]::Star) } else { $cd.Width = [System.Windows.GridLength]::Auto }
        [void]$hg.ColumnDefinitions.Add($cd)
    }
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = $(if ($title) { $title } else { 'Izvještaj' }); $t1.FontSize = 11; $t1.FontWeight = 'SemiBold'; $t1.Foreground = (& $br '#1F2328'); $t1.TextTrimming = 'CharacterEllipsis'
    [void]$hg.Children.Add($t1)
    $t2 = New-Object System.Windows.Controls.TextBlock
    $t2.Text = $(if ($Firm -gt 0) { '' } else { 'CEROVO' }); $t2.FontSize = 8.5; $t2.FontWeight = 'SemiBold'; $t2.Foreground = (& $br $accent); $t2.VerticalAlignment = 'Center'; $t2.Margin = New-Object System.Windows.Thickness(8, 0, 0, 0)
    [System.Windows.Controls.Grid]::SetColumn($t2, 1); [void]$hg.Children.Add($t2)
    [void]$sp.Children.Add($hg)
    $ln = New-Object System.Windows.Controls.Border
    $ln.Height = 2; $ln.Background = (& $br $accent); $ln.Margin = New-Object System.Windows.Thickness(0, 4, 0, 6)
    [void]$sp.Children.Add($ln)
    $numRx = '^[-+]?[\d\.,]+( ?%)?$'
    $script:pdfPrevZebra = 0
    $row = {
        param($vals, [string]$kind, [string]$color)          # kind: H (zaglavlje), R (red), S (zbir), B (traka grupe)
        $b = New-Object System.Windows.Controls.Border
        $g = New-Object System.Windows.Controls.Grid
        foreach ($x in $wts) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = New-Object System.Windows.GridLength([double]$x, [System.Windows.GridUnitType]::Star); [void]$g.ColumnDefinitions.Add($cd) }
        if ($kind -eq 'B') {
            $b.Height = 17; $b.Background = (& $tint $color 0.14); $b.Margin = New-Object System.Windows.Thickness(0, 3, 0, 0)
            $b.BorderBrush = (& $br $color); $b.BorderThickness = New-Object System.Windows.Thickness(3, 0, 0, 0)
            $t = New-Object System.Windows.Controls.TextBlock
            $t.Text = [string]$vals; $t.FontSize = 9.5; $t.FontWeight = 'SemiBold'; $t.Foreground = (& $br '#1F2328'); $t.VerticalAlignment = 'Center'
            $t.Margin = New-Object System.Windows.Thickness(6, 0, 4, 0); $t.TextTrimming = 'CharacterEllipsis'
            [System.Windows.Controls.Grid]::SetColumnSpan($t, $n); [void]$g.Children.Add($t)
            $b.Child = $g; [void]$sp.Children.Add($b); $script:pdfPrevZebra = 0
            return
        }
        if ($kind -eq 'H') {
            $b.Height = 18; $b.Background = (& $br $(if ($null -eq $lk) { '#EEF1F4' } elseif ($lk.HeadBg) { $lk.HeadBg } else { '#FFFFFF' }))
            $b.BorderBrush = (& $br $(if ($null -eq $lk) { '#C9D0D6' } else { $lk.HeadLine })); $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, $(if ($null -ne $lk -and $lk.HeadLineW -ge 1.5) { 2 } else { 1 }))
        }
        else {
            $b.Height = 15
            $sep = $(if ($null -eq $lk) { '#E3E7EB' } elseif ($lk.Linije -eq 'BEZ') { '' } else { $lk.Grid })
            if ($sep) { $b.BorderBrush = (& $br $sep); $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, 1) }
            $zc = $(if ($null -eq $lk) { '#F7F9FA' } elseif ($lk.Zebra) { $lk.ZebraBg } else { '#FFFFFF' })
            $b.Background = (& $br $(if ($script:pdfPrevZebra % 2 -eq 1) { $zc } else { '#FFFFFF' }))
            $script:pdfPrevZebra++
        }
        if ($null -ne $lk -and $lk.Linije -eq 'MREZA') { for ($i = 1; $i -lt $n; $i++) { $vl = New-Object System.Windows.Shapes.Rectangle; $vl.Width = 1; $vl.HorizontalAlignment = 'Left'; $vl.Fill = (& $br $lk.Grid); [System.Windows.Controls.Grid]::SetColumn($vl, $i); [void]$g.Children.Add($vl) } }
        $cells = @($vals)
        if ($null -ne $spec.ColHex -and $cells.Count -eq $n) {                        # 4.13.0: kolona u svojoj boji (gradovi)
            for ($i = 0; $i -lt $n; $i++) {
                $ch = [string]$spec.ColHex[$i]; if (-not $ch) { continue }
                $rc = New-Object System.Windows.Shapes.Rectangle
                $rc.Fill = $(if ($kind -eq 'H') { & $br $ch } else { & $tint $ch $(if ($kind -eq 'S') { 0.15 } else { 0.07 }) }); [System.Windows.Controls.Grid]::SetColumn($rc, $i); [void]$g.Children.Add($rc)
            }
        }
        for ($i = 0; $i -lt [Math]::Min($cells.Count, $n); $i++) {
            $t = New-Object System.Windows.Controls.TextBlock
            $t.Text = [string]$cells[$i]; $t.FontSize = 9.5; $t.VerticalAlignment = 'Center'; $t.TextTrimming = 'CharacterEllipsis'
            $t.Margin = New-Object System.Windows.Thickness(4, 0, 4, 0)
            $t.Foreground = (& $br $(if ($kind -eq 'H') { $(if ($null -ne $lk) { $lk.HeadFg } else { '#2B3138' }) } else { '#1F2328' }))
            if ($kind -ne 'R') { $t.FontWeight = 'SemiBold' }
            if ($kind -eq 'H' -and $null -ne $spec.ColHex -and $spec.ColHex[$i]) { $t.Foreground = (& $br '#FFFFFF') }
            if ($kind -ne 'H' -and $i -gt 0 -and $t.Text -match $numRx) { $t.TextAlignment = 'Right' }
            [System.Windows.Controls.Grid]::SetColumn($t, $i); [void]$g.Children.Add($t)
        }
        $b.Child = $g
        [void]$sp.Children.Add($b)
    }
    & $row $heads 'H' ''
    $mode = [string]$spec.Mode
    $groups = @($spec.Groups)
    if (@('GRUPE', 'BANDS', 'KARTICE') -contains $mode -and $groups.Count -gt 0) {
        for ($k = 0; $k -lt [Math]::Min(3, $groups.Count); $k++) {
            $grp = $groups[$k]
            $gt = $(if ($grp.Title) { [string]$grp.Title } else { [string]$grp.Name })
            & $row $gt 'B' $(if ($grp.Hex) { $grp.Hex } elseif ($mode -eq 'BANDS') { $accent } elseif ($null -ne $lk -and $lk.Grupe) { $lk.Base } else { $RepPdfBands[$k % $RepPdfBands.Count] })
            foreach ($rw in @($grp.Rows)) { & $row $rw 'R' '' }
            if ($null -ne $grp.Sub) { & $row $grp.Sub 'S' '' }
        }
        if ($spec.More -or $groups.Count -gt 3) { & $row @('…') 'R' '' }
    } else {
        foreach ($rw in @($spec.Rows)) { & $row $rw 'R' '' }
        if ($spec.More) { & $row @('…') 'R' '' }
    }
    if ($null -ne $spec.Total) { & $row $spec.Total 'S' '' }
    # podnozje strane
    $fl = New-Object System.Windows.Controls.Border
    $fl.Height = 1; $fl.Background = (& $br '#D5DBE0'); $fl.Margin = New-Object System.Windows.Thickness(0, 10, 0, 2)
    [void]$sp.Children.Add($fl)
    $ft = New-Object System.Windows.Controls.TextBlock
    $ft.Text = 'Strana 1 / 2'; $ft.FontSize = 8; $ft.Foreground = (& $br '#7A8590'); $ft.HorizontalAlignment = 'Right'
    [void]$sp.Children.Add($ft)
    [void]$panel.Children.Add($page)
    if ($spec.Note) {
        $nt = New-Object System.Windows.Controls.TextBlock
        $nt.Text = ([string]$spec.Note) -replace 'u Excelu', 'u dokumentu'; $nt.FontSize = 10.5; $nt.TextWrapping = 'Wrap'; $nt.Margin = New-Object System.Windows.Thickness(2, 6, 0, 0)
        $nt.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$panel.Children.Add($nt)
    }
}
function Get-ORepAccent($r) {
    try { $c = Get-ORepTypeChoice $r $null; $st = Get-ORepTypeStyle $c.Key $c.Name; if ($st.Color) { return [string]$st.Color } } catch { }
    return [string]$RepTypes[$r.Tip].Color
}
function Get-ORepPdfLand($r) { return ($null -eq $r.RuFmtOrient -or $r.RuFmtOrient.SelectedIndex -ne 1) }

# Mali pregled tabele (na bijeloj pozadini, kao u Excelu): zaglavlje, grupe u bojama, naslovni redovi i razmak, kartice
function Update-ORepLayoutPreview {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuLayoutPreview -or $null -eq $r.RuLayGroup -or $r.RuLayGroup.Items.Count -eq 0) { return }
    $li = [Math]::Max(0, $r.RuLayout.SelectedIndex)
    $dim = Get-ORepZDim $r
    $grouped = $li -gt 0
    $sheets = ($li -eq 2)
    $byObj = ($dim -eq 'objekat')
    $r.RuLayGroup.IsEnabled = $grouped
    $r.RuLayGroupLbl.Opacity = $(if ($grouped) { 1.0 } else { 0.5 })
    $fmt = $(if ($null -ne $r.FmtOn) { Get-ORepFormat $r } else { 'XLSX' })
    Show-Visible $r.RuLayoutOpts ($grouped -and -not $sheets -and $fmt -ne 'PDF')      # razmak i naslovni red: samo Excel, grupe na jednom listu
    # opis izabranog izgleda
    $lbl = $RepZDimTitle[$dim]
    $h = $(if (-not $grouped) { 'Svi artikli u jednoj tabeli, jedan ispod drugog.' }
           elseif ($sheets) { "Svaka grupa ($($lbl.ToLower())) na svom listu (kartici) Excela, sa filterom i bojom jezička. Više od 100 grupa: grupe u bojama na jednom listu." }
           else { "Svaka grupa ($($lbl.ToLower())) svojom bojom, sa naslovnim redom i razmakom između grupa." })
    if ($grouped) {
        $h += $(switch ($dim) {
            'pravilo' { ' Grupe su stavke iz polja Klasifikacije, redom kako su upisane (npr. P09%, P15%).' }
            'klas'    { ' Grupe su klasifikacije artikala (P09-01, P09-02...), po nazivu.' }
            'objekat' { ' Artikal se ponavlja za svaki objekat (kartica Objekti za zalihu) u kome ima zalihu, uz kolone Objekat i Zaliha u objektu; redoslijed grupa je redoslijed objekata, a artikli bez zalihe u tim objektima su u posljednjoj grupi.' }
            default   { ' Grupe su abecedno; artikli bez vrijednosti su u grupi (bez ...) na kraju.' }
        })
        if ($sheets -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.18.0') { $h += " Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - kartice pravi 1.18.0 (do zamjene stiže obična tabela)." }
        elseif (@('pravilo', 'klas') -notcontains $dim -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.20.0') { $h += " Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - ovaj kriterijum pravi 1.20.0 (do zamjene stiže obična tabela)." }
    }
    $r.RuLayHint.Text = $h
    $pdfPrev = ((Get-ORepPrevMode $r) -eq 'PDF')                               # 3.61.0: pregled PDF-a
    if ($null -ne $r.RuZPrevBox) { Show-Visible $r.RuZPrevBox (-not $pdfPrev); Show-Visible $r.RuZPdfPreview $pdfPrev }
    $p = $r.RuLayoutPreview
    $p.Children.Clear()
    $brush = { param($hex) New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex)) }
    $tlk = Get-ORepTblLook $r                                                 # 3.72.0: izgled tabele
    $lpal = $(if ($null -ne $tlk -and $tlk.Grupe) { Get-TblGroupPal $tlk -Hex } else { $RepLayoutPalette })      # 4.3.0: tema i za grupe
    $line = { param([string]$text, [string]$bg, [bool]$bold, [double]$h, [string]$fg = '#222222', [string]$lc = '#E6E6E6', [double]$lw = 1)
        $b = New-Object System.Windows.Controls.Border
        $b.Height = $h; $b.Background = (& $brush $bg)
        $b.BorderBrush = (& $brush $lc); $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, $lw)
        if ($text) {
            $t = New-Object System.Windows.Controls.TextBlock
            $t.Text = $text; $t.FontSize = 10.5; $t.Margin = New-Object System.Windows.Thickness(8, 0, 6, 0); $t.VerticalAlignment = 'Center'
            $t.Foreground = (& $brush $fg); $t.TextTrimming = 'CharacterEllipsis'
            if ($bold) { $t.FontWeight = 'SemiBold' }
            $b.Child = $t
        }
        [void]$p.Children.Add($b)
    }
    $objOn = ($grouped -and $byObj)
    $hdrTxt = $(if ($objOn) { 'Ident     Naziv            Objekat         Zaliha u obj.' } else { 'Ident     Naziv                     Zaliha' })
    if ($null -ne $tlk) { & $line $hdrTxt $(if ($tlk.HeadBg) { $tlk.HeadBg } else { '#FFFFFF' }) $true 20 $tlk.HeadFg $tlk.HeadLine $(if ($tlk.HeadLineW -ge 1.5) { 2 } else { 1 }) }
    else { & $line $hdrTxt '#F7931D' $true 20 }
    if (-not $grouped) {
        if ($pdfPrev) {
            Show-ORepPdfPreview $r.RuZPdfPreview @{ Heads = @('Ident', 'Naziv', 'Zaliha'); Mode = 'PLAIN'; Rows = @(foreach ($i in 1..6) { , [string[]]@("41022$i", "Artikal $i", [string](7 - $i)) }) } (Get-ORepAccent $r) (Get-ORepPdfLand $r) $r.RuName.Text (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r)
            return
        }
        foreach ($i in 1..6) { & $line ('41022{0}   Artikal {0}' -f $i) $(if ($null -ne $tlk -and $tlk.Zebra -and $i % 2 -eq 0) { $tlk.ZebraBg } else { '#FFFFFF' }) $false 16 '#222222' $(if ($null -ne $tlk -and $tlk.Linije -ne 'BEZ') { $tlk.Grid } else { '#E6E6E6' }) }
        return
    }
    $names = $(switch ($dim) {
        'pravilo' {
            $e = @($r.RuKlas.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -First 3)
            if ($e.Count -eq 0) { @('P09%', 'P15%') } elseif ($e.Count -eq 1) { @($e[0], '...') } else { $e }
        }
        'klas'    { @('P09-01-01', 'P09-02', 'P15-01') }
        'objekat' { $all = Get-ORepZalObjects; $o = @($all | Select-Object -First 3); if ($o.Count -eq 0) { @('Objekat A', 'Objekat B', 'Objekat C') } elseif ($o.Count -eq 1) { @($o[0], 'Bez zalihe') } else { $o } }
        default   { $RepDimSamples[$dim] }
    })
    if ($pdfPrev) {
        $ph = $(if ($objOn) { @('Ident', 'Naziv', 'Objekat', 'Zaliha u obj.') } else { @('Ident', 'Naziv', 'Zaliha') })
        $gl = New-Object System.Collections.ArrayList
        for ($g = 0; $g -lt [Math]::Min(3, $names.Count); $g++) {
            $cnt = @(3, 2, 2)[$g]
            $gt = $(if (@('pravilo', 'klas') -contains $dim) { "Klasifikacija $($names[$g])" } else { "$($lbl): $($names[$g])" }) + "  ·  $cnt artikla"
            $rows = @(for ($i = 1; $i -le $cnt; $i++) { $id = '{0}{1}' -f (410 + 110 * $g), (220 + $i); , [string[]]$(if ($objOn) { @($id, "Artikal $i", $names[$g], [string](4 - $i)) } else { @($id, "Artikal $i", [string](4 - $i)) }) })
            [void]$gl.Add(@{ Title = $gt; Rows = $rows })
        }
        Show-ORepPdfPreview $r.RuZPdfPreview @{ Heads = $ph; Mode = 'GRUPE'; Groups = @($gl) } (Get-ORepAccent $r) (Get-ORepPdfLand $r) $r.RuName.Text (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r)
        return
    }
    $rowText = { param([int]$g, [int]$i, [string]$nm)
        $id = '{0}{1}' -f (410 + 110 * $g), (220 + $i)
        if ($objOn) { return ('{0}   Artikal {1}   {2}   {3}' -f $id, $i, $nm, (4 - $i)) }
        return ('{0}   Artikal' -f $id)
    }
    if ($sheets) {
        # kartice: list prve grupe, a ispod jezicci listova u bojama
        foreach ($i in 1..4) { & $line (& $rowText 0 $i $names[0]) '#FFFFFF' $false 16 }
        $tabs = New-Object System.Windows.Controls.WrapPanel
        $tabs.Background = (& $brush '#F3F3F3'); $tabs.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0)
        for ($g = 0; $g -lt [Math]::Min(3, $names.Count); $g++) {
            $tb = New-Object System.Windows.Controls.Border
            $tb.Background = (& $brush $(if ($g -eq 0) { '#FFFFFF' } else { $lpal[$g % $lpal.Count][0] }))
            $tb.BorderBrush = (& $brush $(if ($null -ne $tlk -and $tlk.Grupe) { $tlk.Base } else { $lpal[$g % $lpal.Count][1] })); $tb.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, 3)
            $tb.Padding = New-Object System.Windows.Thickness(10, 3, 10, 3); $tb.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
            $tt = New-Object System.Windows.Controls.TextBlock
            $tt.Text = $names[$g]; $tt.FontSize = 10.5; $tt.Foreground = (& $brush '#222222')
            if ($g -eq 0) { $tt.FontWeight = 'SemiBold' }
            $tb.Child = $tt
            [void]$tabs.Children.Add($tb)
        }
        [void]$p.Children.Add($tabs)
        return
    }
    $gap = $(if ($r.RuGap.SelectedIndex -eq 1) { 2 } else { 1 })
    $title = ($r.RuGroupTitle.IsChecked -eq $true)
    for ($g = 0; $g -lt [Math]::Min(3, $names.Count); $g++) {
        $c = $lpal[$g % $lpal.Count]
        $cnt = @(3, 2, 2)[$g]
        if ($g -gt 0) { foreach ($i in 1..$gap) { & $line '' '#FFFFFF' $false 9 } }
        if ($title) {
            $tt = $(if (@('pravilo', 'klas') -contains $dim) { "Klasifikacija $($names[$g])" } else { "$($lbl): $($names[$g])" })
            & $line "$tt  ·  $cnt $(if ($cnt -eq 3 -or $cnt -eq 2) { 'artikla' } else { 'artikala' })" $c[1] $true 18
        }
        foreach ($i in 1..$cnt) { & $line (& $rowText $g $i $names[$g]) $c[0] $false 16 }
    }
}
$RepStockOps = @(
    @{ Key = '';        Label = 'Bez uslova'; Sign = '' },
    @{ Key = 'VISE';    Label = 'Više od';    Sign = '≥' },          # vrijednost ili vise
    @{ Key = 'MANJE';   Label = 'Manje od';   Sign = '≤' },          # vrijednost ili manje
    @{ Key = 'JEDNAKO'; Label = 'Jednako';    Sign = '=' }
)
# Izvjestaj Zalihe sa slikom artikla (3.38.0): polje velicine vidljivo kad je kolona izabrana; opis i upozorenje za stariju skriptu
function Update-ORepPicPanel {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuPicPanel -or -not $r.ColBoxes.Contains('Slika')) { return }
    $on = ($r.ColBoxes['Slika'].IsChecked -eq $true)
    $r.RuPicPanel.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' })
    if (-not $on) { return }
    # 3.39.0: bez objasnjenja - samo upozorenje kad je na serveru starija skripta
    $h = ''
    if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.21.0') { $h = "Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - slike šalje 1.21.0." }
    $r.RuPicHint.Text = $h
    $r.RuPicHint.Visibility = $(if ($h) { 'Visible' } else { 'Collapsed' })
}
# akcijske kolone (3.42.0): upozorenje samo kad je na serveru skripta starija od 1.22.0 (stara skripta ih preskace)
function Update-ORepAkcHint {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuAkcHint) { return }
    $on = @('AkcCijenaSa', 'AkcCijenaBez', 'AkcPopust', 'AkcDo' | Where-Object { $r.ColBoxes.Contains($_) -and $r.ColBoxes[$_].IsChecked -eq $true }).Count -gt 0
    $onM = ($r.ColBoxes.Contains('Marza') -and $r.ColBoxes['Marza'].IsChecked -eq $true)                 # 3.49.0: Marza - skripta 1.24.0
    $h = ''
    if ($on -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.22.0') { $h = "Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - akcijske kolone šalje 1.22.0." }
    elseif ($onM -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.24.0') { $h = "Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - kolonu Marža % šalje 1.24.0 (zamijeni skriptu na serveru)." }
    $r.RuAkcHint.Text = $h
    $r.RuAkcHint.Visibility = $(if ($h) { 'Visible' } else { 'Collapsed' })
}
function Format-ORepCols([string]$keys) {
    $k = @(($keys -split '[,;\s]+') | Where-Object { $_ })
    if ($k.Count -eq 0) { $k = $RepDefaultCols }
    return (@($RepColCatalog | Where-Object { $k -contains $_.Key } | ForEach-Object { $_.Key })) -join ', '
}

$sqlRepCheck = Get-CerText 'sql\RepCheck.sql'
$sqlRepLoad = Get-CerText 'sql\RepLoad.sql'

$sqlRepCount = Get-CerText 'sql\RepCount.sql'

$orGrid = $oWin.FindName('GridOR'); $orLog = $oWin.FindName('LogOR'); $orCount = $oWin.FindName('CountOR'); $orStatus = $oWin.FindName('StatusOR')
$orSmtpInfo = $oWin.FindName('RepSmtpInfo'); $orJobInfo = $oWin.FindName('RepJobInfo')
$orBtnSettings = $oWin.FindName('BtnRepSettings'); $orBtnRefresh = $oWin.FindName('BtnRepRefresh')
$orBtnNew = $oWin.FindName('BtnRepNew'); $orBtnEdit = $oWin.FindName('BtnRepEdit'); $orBtnOn = $oWin.FindName('BtnRepOn')
$orBtnOff = $oWin.FindName('BtnRepOff'); $orBtnDel = $oWin.FindName('BtnRepDel'); $orBtnSend = $oWin.FindName('BtnRepSend')

$orMaster = New-OCheckColumn $orGrid
$orTypeCol = New-Object System.Windows.Controls.DataGridTemplateColumn
$orTypeCol.Header = 'Tip'
$orTypeCol.CellTemplate = $oWin.FindResource('RepTypeCell')
$orTypeCol.HeaderStyle = $oWin.FindResource('HdrLeft')
$orTypeCol.Width = New-Object System.Windows.Controls.DataGridLength(1.1, [System.Windows.Controls.DataGridLengthUnitType]::Star)
$orTypeCol.SortMemberPath = 'TipNaziv'
$orTypeCol.IsReadOnly = $true
[void]$ExportExtra.Add([pscustomobject]@{ Col = $orTypeCol; Path = 'TipNaziv' })
Add-OColumns $orGrid @(
    @{ Path = 'Naziv';         Head = 'Naziv';            W = 1.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacije'; Head = 'Klasifikacije';    W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Primaoci';      Head = 'Primaoci';         W = 2.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Dani';          Head = 'Dani';             W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Vrijeme';       Head = 'Vrijeme';          W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'SamoSaZalihom'; Head = 'Sa zalihom';       W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'SamoWebshop';   Head = 'Webshop';          W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Detalji';       Head = 'Detalji';          W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Prefiks';       Head = 'Prefiks fajla';    W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Ukljuceno';     Head = 'Uključeno';        W = 0.6; Cell = 'CellOn';     Hdr = 'HdrCenter' },
    @{ Path = 'ZadnjeSlanje';  Head = 'Zadnje slanje';    W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
    @{ Path = 'ZadnjiStatus';  Head = 'Zadnji status';    W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
$orGrid.Columns.Insert(2, $orTypeCol)                 # [kvacica, Naziv, Tip, ...]
foreach ($c in @(
    @{ Path = 'Vrijeme';   Head = 'Vrijeme';   W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
    @{ Path = 'Pravilo';   Head = 'Pravilo';   W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Primaoci';  Head = 'Primaoci';  W = 1.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Artikala';  Head = 'Artikala';  W = 0.5; Cell = 'CellRight';  Hdr = 'HdrRight' },
    @{ Path = 'Status';    Head = 'Status';    W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Nacin';     Head = 'Način';     W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Poruka';    Head = 'Poruka';    W = 2.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' })) {
    [void]$orLog.Columns.Add((New-TextColumn $c $oWin))
}

function Format-ORepDays([string]$mask) {
    if ($mask.Length -lt 7) { return '' }
    if ($mask -eq '1111111') { return 'svaki dan' }
    if ($mask -eq '1111100') { return 'Pon - Pet' }
    if ($mask -eq '1111110') { return 'Pon - Sub' }
    if ($mask -eq '1111110') { return 'Pon - Sub' }
    $d = @(); for ($i = 0; $i -lt 7; $i++) { if ($mask[$i] -eq '1') { $d += $RepDayNames[$i] } }
    return $(if ($d.Count -gt 0) { $d -join ', ' } else { '(nijedan)' })
}
function Get-ORepRecipients([string]$text) {
    $ok = New-Object System.Collections.ArrayList; $bad = New-Object System.Collections.ArrayList
    foreach ($a in ($text -split '[,;\s]+')) {
        $a = $a.Trim()
        if (-not $a) { continue }
        if ($a -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { if (-not $ok.Contains($a)) { [void]$ok.Add($a) } } else { [void]$bad.Add($a) }
    }
    return @{ Ok = $ok; Bad = $bad }
}
function Get-ORepObjects {
    $o = @()
    if ($null -ne $state.RepSet) { $o = @(([string]$state.RepSet['acObjekti']) -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    if ($o.Count -eq 0) { $o = $StockWarehouses }
    return , $o
}
# Objekti za zalihu u prozoru pravila Zalihe: izabrani, inace iz podesavanja
function Get-ORepZalObjects {
    $r = $state.RepDlg
    $sel = @()
    if ($null -ne $r -and $null -ne $r.ZObj) { $sel = Get-ORepObjPicked $r.ZObj }
    if ($sel.Count -eq 0) { $sel = Get-ORepObjects }
    return , $sel
}

# ---------- Izbor objekata (3.31.0): stvarni spisak objekata (skladista) sa Podrazumijevani / Svi ----------
# Zalihe: izabrani objekti (podrazumijevani = objekti iz Podesavanja slanja). Prodaja i Obracun: izdavalac dokumenta,
# svi oznaceni = svi objekti (u pravilu se tada ne cuva spisak, pa vazi i za nove objekte).
$sqlRepObjList = Get-CerText 'sql\RepObjList.sql'
function Get-ORepObjList($conn) {
    $key = "$($conn.Server)|$($conn.Database)"
    if ($null -ne $state.RepObjList -and $state.RepObjListKey -eq $key) { return , $state.RepObjList }
    Invoke-OSql $conn $sqlRepObjList @{} 'table' 60
    $state.RepObjList = $state.ORes.Tables[0]; $state.RepObjListKey = $key
    return , $state.RepObjList
}
function Test-ORepSameSet([string[]]$a, [string[]]$b) {
    $x = @($a | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ } | Sort-Object -Unique)
    $y = @($b | ForEach-Object { $_.Trim().ToUpper() } | Where-Object { $_ } | Sort-Object -Unique)
    return (($x -join '|') -eq ($y -join '|'))
}
# $init: 'DEF' (podrazumijevani), 'ALL' (svi) ili 'LIST' ($list); vraca objekat izbora za Get-ORepObjPicked.
# 3.32.0 (Posalji na e-mail, Izvoz): $conn = baza (inace baza Izvjestaja), $def = podrazumijevani objekti, $onChange = poslije promjene
function New-ORepObjPicker($win, $hostPanel, [string]$init, [string[]]$list, [string]$allNote, $conn = $null, [string[]]$def = $null, [scriptblock]$onChange = $null) {
    $defNote = 'Objekti iz Podešavanja slanja'
    if ($null -eq $def -or $def.Count -eq 0) { $def = [string[]](Get-ORepObjects) } else { $defNote = 'Objekti iz Podešavanja (zalihe)' }
    $pk = @{ Boxes = [ordered]@{}; Def = $def; AllNote = $allNote; Info = $null; Err = ''; OnChange = $onChange }
    $dt = $null
    try { $dt = Get-ORepObjList $(if ($null -ne $conn) { $conn } else { $state.ORConn }) } catch { $pk.Err = $_.Exception.Message }
    $hostPanel.Children.Clear()
    $top = New-Object System.Windows.Controls.Grid
    foreach ($w in @('A', 'A', 'S', 'A')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        if ($w -eq 'S') { $cd.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { $cd.Width = [System.Windows.GridLength]::Auto }
        [void]$top.ColumnDefinitions.Add($cd)
    }
    $mkBtn = { param($txt, $tip, $col)
        $b = New-Object System.Windows.Controls.Button
        $b.Content = $txt; $b.Height = 30; $b.MinHeight = 30; $b.Padding = New-Object System.Windows.Thickness(12, 0, 12, 0); $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $b.ToolTip = $tip; $b.Tag = $pk
        [System.Windows.Controls.Grid]::SetColumn($b, $col); [void]$top.Children.Add($b)
        return $b }
    $bDef = & $mkBtn 'Podrazumijevani' "$($defNote): $($pk.Def -join ', ')" 0
    $bAll = & $mkBtn 'Svi' 'Svi objekti sa spiska' 1
    $info = New-Object System.Windows.Controls.TextBlock
    $info.FontSize = 11.5; $info.VerticalAlignment = 'Center'; $info.TextTrimming = 'CharacterEllipsis'; $info.Margin = New-Object System.Windows.Thickness(4, 0, 8, 0)
    [System.Windows.Controls.Grid]::SetColumn($info, 2); [void]$top.Children.Add($info)
    $search = New-Object System.Windows.Controls.TextBox
    $search.Width = 160; $search.Height = 30; $search.ToolTip = 'Traži objekat (šifra ili naziv)'; $search.Tag = $pk
    [System.Windows.Controls.Grid]::SetColumn($search, 3); [void]$top.Children.Add($search)
    [void]$hostPanel.Children.Add($top)
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius(6); $bd.BorderThickness = New-Object System.Windows.Thickness(1); $bd.Margin = New-Object System.Windows.Thickness(0, 8, 0, 0)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $sv = New-Object System.Windows.Controls.ScrollViewer
    $sv.MaxHeight = 230; $sv.VerticalScrollBarVisibility = 'Auto'; $sv.HorizontalScrollBarVisibility = 'Disabled'
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.Margin = New-Object System.Windows.Thickness(8, 4, 8, 4)
    $sv.Content = $sp; $bd.Child = $sv
    [void]$hostPanel.Children.Add($bd)
    $pk.Info = $info
    # spisak: objekti iz sifarnika, pa izabrani / podrazumijevani kojih nema u sifarniku
    $items = New-Object System.Collections.ArrayList
    $seen = @{}
    if ($null -ne $dt) {
        foreach ($row in $dt.Rows) {
            $c = ([string]$row['Sifra']).Trim(); if (-not $c -or $seen.ContainsKey($c)) { continue }
            $seen[$c] = 1
            $n = ([string]$row['Naziv']).Trim()
            [void]$items.Add(@{ Code = $c; Text = $(if ($n) { "$c  ·  $n" } else { $c }) + $(if (-not [bool]$row['Aktivan']) { '  (neaktivan)' } else { '' }) })
        }
    }
    foreach ($c in @($list + $pk.Def)) {
        $c = ([string]$c).Trim(); if (-not $c -or $seen.ContainsKey($c)) { continue }
        $seen[$c] = 1
        [void]$items.Add(@{ Code = $c; Text = "$c  (nema u šifarniku objekata)" })
    }
    $want = @{}
    $src = $(if ($init -eq 'LIST') { $list } elseif ($init -eq 'DEF') { $pk.Def } else { @($items | ForEach-Object { $_.Code }) })
    foreach ($c in $src) { $c = ([string]$c).Trim(); if ($c) { $want[$c.ToUpper()] = 1 } }
    foreach ($it in $items) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $it.Text; $cb.Margin = New-Object System.Windows.Thickness(0, 3, 0, 3); $cb.Tag = $pk
        $cb.IsChecked = $want.ContainsKey($it.Code.ToUpper())
        $cb.Add_Click({ param($s, $e) Update-ORepObjInfo $s.Tag })
        [void]$sp.Children.Add($cb)
        $pk.Boxes[$it.Code] = $cb
    }
    $bDef.Add_Click({ param($s, $e) $p = $s.Tag; foreach ($k in $p.Boxes.Keys) { $p.Boxes[$k].IsChecked = (@($p.Def | Where-Object { $_ -eq $k }).Count -gt 0) }; Update-ORepObjInfo $p })
    $bAll.Add_Click({ param($s, $e) $p = $s.Tag; foreach ($k in $p.Boxes.Keys) { $p.Boxes[$k].IsChecked = $true }; Update-ORepObjInfo $p })
    $search.Add_TextChanged({
        param($s, $e)
        $p = $s.Tag; $q = $s.Text.Trim()
        foreach ($k in $p.Boxes.Keys) { $b = $p.Boxes[$k]; $b.Visibility = $(if (-not $q -or ([string]$b.Content).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' }) }
    })
    Update-ORepObjInfo $pk
    return $pk
}
function Get-ORepObjPicked($pk) {
    if ($null -eq $pk) { return , @() }
    return , @($pk.Boxes.Keys | Where-Object { $pk.Boxes[$_].IsChecked -eq $true })
}
function Test-ORepObjAll($pk) { return ($null -ne $pk -and $pk.Boxes.Count -gt 0 -and (Get-ORepObjPicked $pk).Count -eq $pk.Boxes.Count) }
function Update-ORepObjInfo($pk) {
    $sel = Get-ORepObjPicked $pk
    $t = "Izabrano: $($sel.Count) od $($pk.Boxes.Count)"
    if ($sel.Count -eq 0) { $t += ' - izaberi bar jedan' }
    elseif (Test-ORepObjAll $pk) { $t += $(if ($pk.AllNote) { " ($($pk.AllNote))" } else { ' (svi)' }) }
    elseif (Test-ORepSameSet $sel $pk.Def) { $t += ' (podrazumijevani)' }
    if ($pk.Err) { $t += "  ·  spisak objekata se ne može učitati: $($pk.Err)" }
    $pk.Info.Text = $t
    $pk.Info.ToolTip = $(if ($sel.Count) { $sel -join ', ' } else { $null })
    $pk.Info.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($sel.Count -eq 0 -or $pk.Err) { 'ErrBrush' } else { 'MutedBrush' }))
    if ($null -ne $pk.OnChange) { & $pk.OnChange }
}

function Update-ORepCount { Update-OCount $orGrid $orMaster $orCount 'pravila' '' }

# 3.70.0: jedno ucitavanje u isto vrijeme (Izvjestaji iz trake, stranice i pretrage), rezultat upita direktno (-PassThru),
# provjera da je stiglo svih 6 tabela, pravilo sa neocekivanim parametrima ne kvari cijeli spisak, a greska se upise u
# audit.log sa mjestom gdje je nastala
function Update-ORep {
    if ($state.ORepBusy) { return }
    $conn = Get-OConn $orStatus
    if (-not $conn) { return }
    $state.ORConn = $conn
    $state.RepObjList = $null                                            # spisak objekata se ucita ponovo (3.31.0)
    $keep = Get-OKeep $orGrid 'Id'
    Set-Busy $oWin $true
    $state.ORepBusy = $true
    try {
        $exists = [int](Invoke-OSql $conn $sqlRepCheck @{} 'scalar' 30 -PassThru)
        $state.ORepLoaded = $true
        if ($exists -eq 2) {
            $orGrid.ItemsSource = $null; $orLog.ItemsSource = $null; $state.RepSet = $null
            Update-OEmpty $orGrid
            $orSmtpInfo.Text = 'Tabele izvještaja su iz ranije verzije.'
            $orJobInfo.Text = "Pokreni ponovo 'SETUP - Izvjestaji komercijalistima.sql' (nova verzija dodaje tip izvještaja i parametre; pravila i log ostaju)."
            $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
            Update-ORepCount
            Set-Msg $orStatus 'Potrebno je ponovo pokrenuti SETUP skriptu izvještaja.' 'err'
            return
        }
        $ds = $null
        if ($exists -eq 1) { $ds = Invoke-OSql $conn $sqlRepLoad @{} 'table' 60 -PassThru }
        if ($exists -eq 0) {
            $orGrid.ItemsSource = $null; $orLog.ItemsSource = $null; $state.RepSet = $null
            Update-OEmpty $orGrid
            $orSmtpInfo.Text = 'Izvještaji još nisu instalirani na serveru.'
            $orJobInfo.Text = "Pokreni u Pantheon bazi 'SETUP - Izvjestaji komercijalistima.sql' (tabele i job), a Posalji-Izvjestaje.ps1 i Posalji-Izvjestaje.ini (Server, Baza) stavi na server baze u C:\CEROVO\Izvjestaji."
            $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
            Update-ORepCount
            Set-Msg $orStatus 'Tabele _Izvjestaji_* ne postoje u ovoj bazi.' 'err'
            return
        }
        if ($ds -isnot [System.Data.DataSet] -or $ds.Tables.Count -lt 4 -or $ds.Tables[0].Rows.Count -eq 0) {
            $state.ORepLoaded = $false
            throw 'server nije vratio spisak pravila (pokušaj ponovo: Osvježi / F5).'
        }
        $rules = $ds.Tables[1]
        # nazivi, ikonice i boje tipova po izboru (3.30.0; bez tabele _Izvjestaji_Tipovi - podrazumijevano)
        $state.RepTypesTable = $false
        if ($ds.Tables[0].Columns.Contains('Tipovi')) { $state.RepTypesTable = [bool]$ds.Tables[0].Rows[0]['Tipovi'] }
        $state.RepTypesHide = ($ds.Tables[0].Columns.Contains('TipoviSkriven') -and [bool]$ds.Tables[0].Rows[0]['TipoviSkriven'])      # obrisani ugradjeni tipovi (3.31.0)
        $state.RepWatchTables = ($ds.Tables[0].Columns.Contains('Pracenje') -and [bool]$ds.Tables[0].Rows[0]['Pracenje'])          # Prati artikal (3.58.0)
        # verzija skripte na serveru (upozorenje za mogucnosti novije skripte, npr. kartice)
        $state.RepSrvVer = $null
        if ($ds.Tables.Count -gt 3 -and $ds.Tables[3].Rows.Count -gt 0 -and $ds.Tables[3].Columns.Contains('acVerzijaSkripte')) {
            $vv = $null; if ([version]::TryParse((([string]$ds.Tables[3].Rows[0]['acVerzijaSkripte']) -replace '[^\d\.]', ''), [ref]$vv)) { $state.RepSrvVer = $vv }
        }
        $tt = $null
        if ($ds.Tables.Count -gt 4) { $tt = $ds.Tables[4] }
        Set-ORepTypeOverrides $tt
        # 3.68.0: sektori iz baze (bez tabele: ugradjeni)
        $state.RepSektoriTable = ($ds.Tables[0].Columns.Contains('Sektori') -and [bool]$ds.Tables[0].Rows[0]['Sektori'])
        # 3.70.1: tabela u promjenljivu, ne kroz $( ) - $( ) je razmota u niz redova ("Cannot index into a null array" od 3.68.0)
        $secT = $null
        if ($state.RepSektoriTable -and $ds.Tables.Count -gt 5) { $secT = $ds.Tables[5] }
        Set-ORepSectors $secT
        $hasIcon = $rules.Columns.Contains('TipIkona')
        foreach ($c in @('Dani', 'Kolone', 'TipNaziv', 'TipBoja', 'Detalji')) { $rules.Columns[$c].ReadOnly = $false }
        if ($hasIcon) { $rules.Columns['TipIkona'].ReadOnly = $false }
        $badRows = 0
        foreach ($r in $rules.Rows) {
            try {
                $r['Dani'] = Format-ORepSchedule ([string]$r['DaniMaska']) ([string]$r['Parametri'])      # 3.67.0: i tacni datumi
                $tk = [string]$r['Tip']
                $r['Kolone'] = $(if ($tk -eq 'PRATI') { Format-ORepWatchCols ([string]$r['KoloneKljucevi']) } else { Format-ORepCols ([string]$r['KoloneKljucevi']) })
                $r['TipNaziv'] = $(if ($RepTypes.Contains($tk)) { $RepTypes[$tk].Label } else { $tk })
                $tn = Get-ORepSqlTypeName ([string]$r['Parametri'])                # vlastiti naziv tipa (3.32.0: za sve tipove)
                if ($tn) { $r['TipNaziv'] = $tn }
                $st = Get-ORepTypeStyle $tk $tn
                $r['TipBoja'] = $st.Color
                if ($hasIcon) { $r['TipIkona'] = [string][char]$st.Icon }
                $r['Detalji'] = Get-ORepDetails $r
            } catch {
                $badRows++
                $r['Detalji'] = 'Opis nije moguće prikazati: ' + $_.Exception.Message
                if ($badRows -le 3) { Write-AuditLog "IZVJESTAJI pravilo $($r['Id']) ($([string]$r['Naziv'])): $($_.Exception.Message) | $(Get-CerErrWhere $_)" }
            }
        }
        [void](Set-OTable $orGrid $rules 'Id' $keep 0)
        Update-ORepTypeFilter
        $orLog.ItemsSource = $ds.Tables[2].DefaultView
        $state.RepSet = $(if ($ds.Tables[3].Rows.Count -gt 0) { $ds.Tables[3].Rows[0] } else { $null })
        Update-ORepInfo
        Update-ORepCount
        Set-Msg $orStatus "Pravila: $($rules.Rows.Count)    |    zapisa u logu (zadnjih 200): $($ds.Tables[2].Rows.Count)$(if ($badRows) { "    |    pravila bez opisa: $badRows" })" 'text'
    }
    catch {
        $where = Get-CerErrWhere $_
        Write-AuditLog "IZVJESTAJI ucitavanje: $($_.Exception.Message) | $where"
        Set-Msg $orStatus ('Greška: ' + $_.Exception.Message + $(if ($where) { "  [$where]" })) 'err'
    }
    finally { $state.ORepBusy = $false; Set-Busy $oWin $false }
}

# Kartica gore: podesavanja slanja i da li server (job) radi
function Update-ORepInfo {
    $s = $state.RepSet
    if ($null -eq $s) { return }
    $host_ = ([string]$s['acSmtpServer']).Trim(); $from = ([string]$s['acPosiljalac']).Trim()
    if (-not $host_ -or -not $from) {
        $orSmtpInfo.Text = 'Slanje nije podešeno - klikni Podešavanja slanja (mail server i adresa pošiljaoca).'
        $orSmtpInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
    } else {
        $orSmtpInfo.Text = "Šalje: $from    ·    mail server $($host_):$($s['anSmtpPort'])$(if ([bool]$s['anSsl']) { ', STARTTLS' })    ·    zaliha: $((Get-ORepObjects).Count) objekata"
        $orSmtpInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
    }
    $last = $s['adZadnjiKrug']
    if ($last -is [System.DBNull]) {
        $orJobInfo.Text = "Server još nije pokrenuo skriptu: provjeri job '$RepJob' (SQL Agent) i da su Posalji-Izvjestaje.ps1 i Posalji-Izvjestaje.ini u C:\CEROVO\Izvjestaji na serveru baze."
        $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
    } else {
        $min = [int]((Get-Date) - [datetime]$last).TotalMinutes
        $txt = "Server je zadnji put provjerio pravila $(([datetime]$last).ToString('dd.MM.yyyy HH:mm')) ($(([string]$s['acZadnjiKrug']).Trim()))"
        if ($min -gt 40) {
            $orJobInfo.Text = "$txt - prije $min min. Job možda ne radi (SQL Agent, putanja skripte)."
            $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
        } elseif ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepSrvBundled) {
            # 3.71.0: skripta na serveru starija od one koja ide uz ovu verziju aplikacije (server\Posalji-Izvjestaje.ps1)
            $orJobInfo.Text = "$txt  ·  Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer), a uz ovu verziju ide $RepSrvBundled (ispravan obračun i zarada, mejl za Outlook) - zamijeni fajl u C:\CEROVO\Izvjestaji na serveru baze (Posalji-Izvjestaje.ini ostaje)."
            $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
        } else {
            $orJobInfo.Text = "$txt  ·  skripta $(if ($null -ne $state.RepSrvVer) { $state.RepSrvVer } else { '?' })"
            $orJobInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        }
    }
}
# verzija serverske skripte koja ide uz ovu verziju Cer IT-a (server\Posalji-Izvjestaje.ps1)
$RepSrvBundled = [version]'1.49.0'

# Pokreni job odmah (da se zahtjev ne ceka do sljedeceg kruga). $false + poruka ako ne moze.
function Start-ORepJob($conn) {
    try {
        Invoke-OSql $conn 'EXEC msdb.dbo.sp_start_job @job_name = @j;' @{ '@j' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 128; Value = $RepJob } } 'scalar' 30
        return @{ Ok = $true; Msg = '' }
    } catch { return @{ Ok = $false; Msg = $_.Exception.Message } }
}

# Cekaj da server obradi zahtjeve (najvise $maxSec). Vraca DataTable sa statusima ili $null.
function Wait-ORepRequests($conn, $ids, $win, [int]$maxSec, [string]$text) {
    $state.PicStop = $false
    $state.LoaderHold = $true
    Show-OLoader $win $true $text -Cancelable
    $res = $null
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $state.PicStop -and $sw.Elapsed.TotalSeconds -lt $maxSec) {
            $pause = [System.Diagnostics.Stopwatch]::StartNew()
            while ($pause.ElapsedMilliseconds -lt 2500 -and -not $state.PicStop) { Flush-UI $win; Start-Sleep -Milliseconds 50 }
            Invoke-OSql $conn 'SELECT z.anId, z.adObradjeno, z.acStatus, z.acPoruka FROM dbo._Izvjestaji_Zahtjevi z WHERE z.anId IN (SELECT x.i.value(''.'', ''int'') FROM @ids.nodes(''/r/i'') x(i));' @{ '@ids' = (New-OXmlParam $ids) } 'table' 30
            $res = $state.ORes.Tables[0]
            $open = @($res.Rows | Where-Object { $_['adObradjeno'] -is [System.DBNull] })
            if ($open.Count -eq 0) { break }
            # 3.61.0 (server 1.28.0): sta server upravo radi - RADI = ovaj zahtjev, CEKA = na redu poslije drugog izvjestaja
            $now = @($open | Where-Object { [string]$_['acStatus'] -eq 'RADI' } | Select-Object -First 1)
            if ($now.Count -eq 0) { $now = @($open | Where-Object { [string]$_['acStatus'] -eq 'CEKA' } | Select-Object -First 1) }
            $info = $(if ($now.Count -gt 0 -and $now[0]['acPoruka'] -isnot [System.DBNull]) { ([string]$now[0]['acPoruka']).Trim() } else { $text })
            if ($now.Count -eq 0) {
                # 3.64.0: zahtjev jos nije na redu - sta server radi prije njega (drugi zahtjev u obradi; server 1.31.0 javlja i fazu)
                try {
                    Invoke-OSql $conn "SELECT TOP 1 acPoruka FROM dbo._Izvjestaji_Zahtjevi WHERE adObradjeno IS NULL AND acStatus = N'RADI' AND acPoruka IS NOT NULL ORDER BY anId;" @{} 'scalar' 15
                    if ($null -ne $state.ORes -and $state.ORes -isnot [System.DBNull] -and ([string]$state.ORes).Trim()) { $info = 'Prije tebe - ' + ([string]$state.ORes).Trim() }
                } catch { }
            }
            if ($info.Length -gt 150) { $info = $info.Substring(0, 149) + '…' }
            $win.FindName('LoaderText').Text = "$info  ($([int]$sw.Elapsed.TotalSeconds) s)"
        }
    }
    finally { $state.LoaderHold = $false; Show-OLoader $win $false }
    return , $res
}

function Get-ORepSelected { $all = Get-OChecked $orGrid; return , @($all) }

function Invoke-ORepToggle([bool]$on, $rows = $null) {          # $rows: pravila iz menija (desni klik); inace oznacena
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $sel = Get-ORepSelected
    if ($null -ne $rows) { $sel = @($rows) }
    if ($sel.Count -eq 0) { Set-Msg $orStatus 'Označi bar jedno pravilo.' 'err'; return }
    $ids = @($sel | ForEach-Object { [int]$_['Id'] })
    try {
        Invoke-OSql $conn 'SET NOCOUNT ON; UPDATE dbo._Izvjestaji_Pravila SET anUkljuceno = @u, adTimeChg = GETDATE(), acUserChg = @usr WHERE anId IN (SELECT x.i.value(''.'', ''int'') FROM @ids.nodes(''/r/i'') x(i)); SELECT @@ROWCOUNT;' @{
            '@u' = [int]$on; '@usr' = (New-OVarchar $LoginUser 128); '@ids' = (New-OXmlParam $ids) } 'scalar'
        $n = [int]$state.ORes
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Izvjestaji: $(if ($on) { 'ukljuceno' } else { 'iskljuceno' }) $n pravila: " + (($sel | ForEach-Object { [string]$_['Naziv'] }) -join ' ; '))
        Update-ORep
        Set-Msg $orStatus "$(if ($on) { 'Uključeno' } else { 'Isključeno' }) pravila: $n." 'ok'
    } catch { Set-Msg $orStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err' }
}

function Invoke-ORepDelete($rows = $null) {
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $sel = Get-ORepSelected
    if ($null -ne $rows) { $sel = @($rows) }
    if ($sel.Count -eq 0) { Set-Msg $orStatus 'Označi bar jedno pravilo.' 'err'; return }
    $lines = @($sel | ForEach-Object { "$([string]$_['Naziv'])   ($([string]$_['Klasifikacije']) -> $([string]$_['Primaoci']))" })
    if (-not (Show-Confirm $oWin 'Izvještaji - brisanje' ("Obrisati $($sel.Count) pravila? Log slanja ostaje.`r`n`r`n" + (Format-OList $lines)) 'Obriši' $true)) { return }
    $ids = @($sel | ForEach-Object { [int]$_['Id'] })
    try {
        # 3.58.0: i stanje praćenja obrisanih pravila (Prati artikal), kad su tabele napravljene
        Invoke-OSql $conn ('SET NOCOUNT ON; DELETE FROM dbo._Izvjestaji_Pravila WHERE anId IN (SELECT x.i.value(''.'', ''int'') FROM @ids.nodes(''/r/i'') x(i)); DECLARE @n int = @@ROWCOUNT; ' +
                           'IF OBJECT_ID(''dbo._Izvjestaji_Pracenje'', ''U'') IS NOT NULL DELETE FROM dbo._Izvjestaji_Pracenje WHERE anPravilo IN (SELECT x.i.value(''.'', ''int'') FROM @ids.nodes(''/r/i'') x(i)); ' +
                           'IF OBJECT_ID(''dbo._Izvjestaji_PracenjeOznake'', ''U'') IS NOT NULL DELETE FROM dbo._Izvjestaji_PracenjeOznake WHERE anPravilo IN (SELECT x.i.value(''.'', ''int'') FROM @ids.nodes(''/r/i'') x(i)); ' +
                           'SELECT @n;') @{ '@ids' = (New-OXmlParam $ids) } 'scalar'
        $n = [int]$state.ORes
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Izvjestaji: obrisano $n pravila: " + ($lines -join ' ; '))
        Update-ORep
        Set-Msg $orStatus "Obrisano pravila: $n." 'ok'
    } catch { Set-Msg $orStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err' }
}

# Posalji odmah: zahtjev u bazu + pokretanje joba + cekanje rezultata (do 2 min; Prekini = ne ceka, zahtjev ostaje)
function Invoke-ORepSendNow($rows = $null) {                    # $rows: pravila iz menija (desni klik); inace oznacena
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $sel = Get-ORepSelected
    if ($null -ne $rows) { $sel = @($rows) }
    if ($sel.Count -eq 0) { Set-Msg $orStatus 'Označi bar jedno pravilo.' 'err'; return }
    $lines = @($sel | ForEach-Object { "$([string]$_['Naziv'])   ->  $([string]$_['Primaoci'])" })
    if (-not (Show-Confirm $oWin 'Izvještaji - pošalji odmah' ("Poslati odmah $($sel.Count) izvještaja primaocima iz pravila?`r`n`r`n" + (Format-OList $lines)) 'Pošalji' $false)) { return }
    $ids = @($sel | ForEach-Object { [int]$_['Id'] })
    try {
        Invoke-OSql $conn 'SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, anPravilo, acUserIns) OUTPUT inserted.anId SELECT ''PRAVILO'', x.i.value(''.'', ''int''), @usr FROM @ids.nodes(''/r/i'') x(i);' @{
            '@ids' = (New-OXmlParam $ids); '@usr' = (New-OVarchar $LoginUser 128) } 'table'
        $reqIds = @($state.ORes.Tables[0].Rows | ForEach-Object { [int]$_['anId'] })
    } catch { Set-Msg $orStatus ('Greška, zahtjev nije upisan: ' + $_.Exception.Message) 'err'; return }
    Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Izvjestaji: posalji odmah: " + ($lines -join ' ; '))
    $job = Start-ORepJob $conn           # job odmah obradi zahtjev; ako vec radi ili se ne moze pokrenuti, uzima ga sljedeci krug
    $res = Wait-ORepRequests $conn $reqIds $oWin $(if ($job.Ok) { 180 } else { 960 }) $(if ($job.Ok) { 'Server šalje izvještaje...' } else { 'Čekam sljedeći krug servera (najviše 15 min)...' })
    Update-ORep
    if ($null -eq $res -or @($res.Rows | Where-Object { $_['adObradjeno'] -is [System.DBNull] }).Count -gt 0) {
        Set-Msg $orStatus 'Zahtjev je upisan; server ga šalje u sljedećem krugu (najkasnije za nekoliko minuta). Rezultat će se vidjeti u logu (Osvježi).' 'muted'
        return
    }
    $bad = @($res.Rows | Where-Object { [string]$_['acStatus'] -notin @('OK', 'PRESKOČENO') })
    $skip = @($res.Rows | Where-Object { [string]$_['acStatus'] -eq 'PRESKOČENO' })
    $ok = $res.Rows.Count - $bad.Count - $skip.Count
    $skipTxt = $(if ($skip.Count -eq 1) { 'jedan nije poslat (nema nijednog artikla koji zadovoljava kriterijum)' } elseif ($skip.Count) { "$($skip.Count) nije poslato (nema nijednog artikla koji zadovoljava kriterijum)" } else { '' })
    if ($bad.Count -gt 0) {
        Set-Msg $orStatus ("Slanje NEUSPJELO za $($bad.Count) od $($res.Rows.Count): " + ((@($bad | ForEach-Object { [string]$_['acPoruka'] }) | Select-Object -First 2) -join ' | ') + $(if ($skipTxt) { "; $skipTxt" })) 'err'
    } elseif ($skip.Count -gt 0) {
        $msg = $(if ($ok) { "Poslato izvještaja: $ok; $skipTxt." } elseif ($skip.Count -eq 1) { 'Izvještaj nije poslat: nema nijednog artikla koji zadovoljava kriterijum.' } else { "Nijedan izvještaj nije poslat ($($skip.Count)): nema artikala koji zadovoljavaju kriterijum." })
        Set-Msg $orStatus $msg $(if ($ok) { 'ok' } else { 'muted' })
    } else {
        Set-Msg $orStatus "Poslato izvještaja: $($res.Rows.Count)." 'ok'
    }
}

# ---------- prozor: pravilo ----------
function Show-ORepRule($row, [string]$newType = 'ZALIHE') {   # $row = DataRowView (izmjena) ili $null (novo pravilo tipa $newType)
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $w = New-WpfWindow $repRuleXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    # komotan prozor (3.28), ali ne veci od ekrana na kome je Cer IT; na sredini tog ekrana
    $wa = Get-WindowWorkArea $oWin
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $w.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual
    $w.Left = $wa.Left + ($wa.Width - $w.Width) / 2; $w.Top = $wa.Top + ($wa.Height - $w.Height) / 2
    $r = @{ Win = $w; Conn = $conn; Id = $null; Days = @() }
    foreach ($n in @('RuTypeBadge', 'RuTypeText', 'RuDesc', 'RuKlasLbl', 'RuZalPanel', 'RuSalesCard', 'RuColsCard', 'RuPeriod', 'RuPeriodInfo',
                     'RuObrCard', 'RuObrPeriod', 'RuObrPeriodInfo', 'RuObrDtAll', 'RuObrDtNone', 'RuObrDtSearch', 'RuObrDt', 'RuObrDtCount', 'RuObrItAll', 'RuObrItNone', 'RuObrIt', 'RuObrItCount', 'RuObrIdent', 'RuObrNaziv', 'RuObrKlas2', 'RuObrKupac', 'RuObrDob', 'RuObrOdj', 'RuObrNos', 'RuObrOdg', 'RuObrNp', 'RuObrP0', 'RuObrP1', 'RuObrP2', 'RuObrObjHost', 'RuObrDtDef', 'RuMailHint',
                     'RuObjHost', 'RuZObjHost', 'RuTop', 'RuSalesCols', 'RuBez', 'RuLock', 'RuSubject', 'RuSubjectPreview', 'RuCc', 'RuStockOp', 'RuStockVal', 'RuStockHint',
                     'RuTitle', 'RuName', 'RuPrefix', 'RuFileName', 'RuKlas', 'RuTo', 'RuDays', 'RuWork', 'RuAll', 'RuTime', 'RuAkt', 'RuWeb', 'RuZal', 'RuOn', 'RuCheck', 'RuPreview', 'RuCheckInfo', 'RuStatus', 'RuSave',
                     'RuCols', 'RuColsBase', 'RuColsAll', 'RuPicPanel', 'RuPicSize', 'RuPicHint', 'RuAkcHint', 'RuLayout', 'RuLayGroupLbl', 'RuLayGroup', 'RuLayHint', 'RuLayoutOpts', 'RuGap', 'RuGroupTitle', 'RuLayoutPreview',
                     'RuModePanel', 'RuModeSold', 'RuModeUnsold', 'RuUnsoldOpts', 'RuUnAkt', 'RuUnZal', 'RuPeriodDates', 'TxtFromRu', 'TxtToRu',
                     'RuIdenti', 'RuDtDef', 'RuDtAll', 'RuDtNone', 'RuDtSearch', 'RuDt', 'RuDtCount', 'RuAna', 'RuSumPanel', 'RuSum', 'RuSumDims',
                     'RuZSum', 'RuZSumDims', 'RuObrDates', 'TxtFromRuObr', 'TxtToRuObr',
                     'RuObjPanel', 'RuObjNote', 'RuAnaHint', 'RuObrAna', 'RuObrSum', 'RuObrSumDims', 'RuZAna',
                     'RuArtCard', 'RuSqlCard', 'RuSql', 'RuSqlRun', 'RuSqlTpl', 'RuSqlInfo', 'RuSqlResTitle', 'RuSqlGrid', 'RuType', 'RuTypeHint', 'RuFiskBox', 'RuFisk', 'RuFiskInfo', 'RuSqlPeriod',
                     'RuSLayCard', 'RuSLayLayout', 'RuSLayGroupLbl', 'RuSLayGroup', 'RuSLayHint', 'RuSLayPreview', 'RuOLayCard', 'RuOLayLayout', 'RuOLayHint', 'RuOLayPreview',
                     'RuOGradCard', 'RuOGradAdd', 'RuOGradDef', 'RuOGradVal', 'RuOGradRow', 'RuOGradRows', 'RuOGradHint', 'RuOGradPan', 'RuOGradClr', 'RuOGradDocs', 'RuOGradDocBox', 'RuOGradDocLay', 'RuOGradDocPrev', 'RuDocs', 'RuObrObjGrad',
                     'RuSqlDates', 'TxtFromRuSql', 'TxtToRuSql', 'RuSqlPeriodInfo', 'RuSqlLayout', 'RuSqlGroup', 'RuSqlVal', 'RuSqlTot', 'RuSqlAna', 'RuSqlSum',
                     'RuWatchCard', 'RuWCountBadge', 'RuWCount', 'RuWSearch', 'RuWFind', 'RuWListInfo', 'RuWRemove', 'RuWClear', 'RuWGrid', 'RuWEmpty', 'RuWKlas', 'RuWAkt', 'RuWWeb',
                     'RuWKlasHint', 'RuWObjHost', 'RuWEvAll', 'RuWEvNone', 'RuWEvents', 'RuWZalOpts', 'RuWZalObj', 'RuWZalSum', 'RuWZalGrOn', 'RuWZalGr', 'RuWCijOpts',
                     'RuWCijPragOn', 'RuWCijPrag', 'RuWEmptyToo', 'RuWFmtPdf', 'RuWFmtXlsx', 'RuWFmtBoth', 'RuWLayout', 'RuWOrientPanel', 'RuWOrient', 'RuWPicPanel',
                     'RuWPicSize', 'RuWFmtHint', 'RuWColsBase', 'RuWColsAll', 'RuWCols', 'RuWColsHint', 'RuWHow',
                     'RuFmtCard', 'RuFmtPdf', 'RuFmtXlsx', 'RuFmtBoth', 'RuFmtNone', 'RuWFmtNone', 'RuMaBox', 'RuMaNone', 'RuMaItems', 'RuMaTopRow', 'RuMaTop', 'RuMaHint', 'RuPeriodNs', 'RuObrPeriodNs', 'RuSqlPeriodNs', 'RuWork6', 'RuMailPanel', 'RuMailStyles', 'RuMailMaxRow', 'RuMailMax', 'RuMailInfo', 'RuTblTitle', 'RuFirmTitle', 'RuFmtOrientPanel', 'RuFmtOrient', 'RuFmtHint',
                     'RuSCount', 'RuSSearch', 'RuSFind', 'RuSListInfo', 'RuSRemove', 'RuSClear', 'RuSGrid', 'RuSEmpty',
                     'RuSColsCard', 'RuSColsBase', 'RuSColsAll', 'RuSCols', 'RuSPicPanel', 'RuSPicSize', 'RuSColsHint',
                     'RuFmtSeg', 'RuTblPanel', 'RuTblHost', 'RuTblGroups', 'RuFirmSeg', 'RuFirmNo', 'RuFirmFirst', 'RuFirmAll', 'RuFirmHint', 'RuPrevHead', 'RuPrevLabel', 'RuPrevSwitch', 'RuPrevPdf', 'RuPrevXls', 'RuZPrevBox', 'RuZPdfPreview', 'RuKpiPanel', 'RuKpi', 'RuKpiHint',
                     'RuZarada', 'RuZaradaRun', 'RuLookBox', 'RuLookPrev', 'RuLookThemes', 'RuLookStyle', 'RuLookAnim', 'RuLookHover', 'RuLookShadow', 'RuLookRadius',
                     'RuLookPuls', 'RuLookLogo', 'RuLookVml', 'RuLookPlay', 'RuLookReset',
                     'RuDateBox', 'RuDateCal', 'RuDateList', 'RuDateEmpty', 'RuDateInfo', 'RuDateClear',
                     'RuSekBox', 'RuSekChips', 'RuSekHint', 'RuLookMark', 'RuLookMarkCol', 'RuLookMarkPanel', 'RuLookMarkColPanel', 'RuLookBar', 'RuLookPill',
                     'RuLookPillIcon', 'RuLookPillText', 'RuSekEdit')) { $r[$n] = $w.FindName($n) }
    foreach ($k in @('FromRu', 'ToRu', 'FromRuObr', 'ToRuObr', 'FromRuSql', 'ToRuSql')) { Register-ORepCalendar $w $k }
    # novo pravilo iz vlastitog tipa (3.32.0: bilo kojeg tipa): podesavanja iz zadnjeg pravila tog tipa, bez naziva, primalaca i CC
    $tplRow = $null
    if ($null -eq $row -and $state.RepTemplateId) {
        $v = $orGrid.ItemsSource
        if ($v -is [System.Data.DataView]) { $tplRow = @($v.Table.Select("Id = $([int]$state.RepTemplateId)")) | Select-Object -First 1 }
    }
    $state.RepTemplateId = $null
    $r.IsCopy = ($null -ne $tplRow -and [bool]$state.RepCopy)               # kopija izvjestaja (3.33.0): sve kao u izvoru, i primaoci i CC
    $state.RepCopy = $false
    $r.TplName = [string]$state.RepTemplateType                              # vlastiti tip bez pravila (novo pravilo dobija taj naziv tipa)
    $state.RepTemplateType = $null
    $src = $(if ($null -ne $row) { $row } else { $tplRow })                  # odakle se popunjavaju polja
    $r.FromRule = ($null -ne $src)
    $parJson = $(if ($null -ne $src) { [string]$src['Parametri'] } else { '' })
    # kolone u Excelu: kvacica po koloni iz kataloga (Ident je uvijek ukljucen)
    $r.ColBoxes = [ordered]@{}
    foreach ($c in $RepColCatalog) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $c.Label; $tb.TextWrapping = 'Wrap'                       # 3.62.0: dvije kolone kao Prati artikal, dug naziv se lomi
        if ($c.Key -eq 'Slika') { $tb.FontWeight = 'SemiBold' }
        $cb.Content = $tb; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4)
        if ($c.Key -eq 'Ident') { $cb.IsChecked = $true; $cb.IsEnabled = $false }
        [void]$r.RuCols.Children.Add($cb)
        $r.ColBoxes[$c.Key] = $cb
    }
    $state.RepDlg = $r
    for ($i = 0; $i -lt 7; $i++) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $RepDayNames[$i]; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 12, 4); $cb.VerticalAlignment = 'Center'
        $r.RuDays.Children.Insert($i, $cb)
        $r.Days += $cb
    }
    if ($null -ne $src) {
        if ($null -ne $row) {
            $r.Id = [int]$row['Id']
            $r.RuTitle.Text = 'Izmjena izvještaja'
            $r.RuName.Text = [string]$row['Naziv']
        } elseif ($r.IsCopy) {
            $r.RuTitle.Text = 'Kopija izvještaja'
            $r.RuName.Text = Get-ORepCopyName ([string]$src['Naziv'])
        } else { $r.RuTitle.Text = 'Novi izvještaj' }
        $r.RuKlas.Text = [string]$src['Klasifikacije']
        $mask = ([string]$src['DaniMaska']).PadRight(7, '0')
        for ($i = 0; $i -lt 7; $i++) { $r.Days[$i].IsChecked = ($mask[$i] -eq '1') }
        $r.RuTime.Text = [string]$src['Vrijeme']
        $r.RuAkt.IsChecked = [bool]$src['SamoAktivniBit']; $r.RuZal.IsChecked = [bool]$src['SamoSaZalihomBit']
        $r.RuOn.IsChecked = $(if ($null -ne $row) { [bool]$row['UkljucenoBit'] } elseif ($r.IsCopy) { $false } else { $true })      # kopija: iskljucena dok se ne provjeri
        $r.RuWeb.IsChecked = [bool]$src['SamoWebshopBit']
        $r.RuPrefix.Text = $(if ([string]$src['Prefiks']) { [string]$src['Prefiks'] } else { 'Zalihe' })
        $sel = @((Format-ORepCols ([string]$src['KoloneKljucevi'])) -split ', ')
        foreach ($k in @($r.ColBoxes.Keys)) { if ($k -ne 'Ident') { $r.ColBoxes[$k].IsChecked = ($sel -contains $k) } }
    } else {
        $r.RuTitle.Text = 'Novi izvještaj'
        for ($i = 0; $i -lt 7; $i++) { $r.Days[$i].IsChecked = ($i -lt 5) }
        $r.RuTime.Text = '07:30'; $r.RuAkt.IsChecked = $true; $r.RuWeb.IsChecked = $false; $r.RuZal.IsChecked = $false; $r.RuOn.IsChecked = $true
        $r.RuPrefix.Text = 'Zalihe'
        foreach ($k in @($r.ColBoxes.Keys)) { if ($k -ne 'Ident') { $r.ColBoxes[$k].IsChecked = ($RepDefaultCols -contains $k) } }
    }
    # tip izvjestaja: izmjena = tip pravila, iz vlastitog tipa = tip tog pravila, novo = izabrani tip
    $r.Tip = $(if ($null -ne $src) { [string]$src['Tip'] } else { $newType })
    if (-not $RepTypes.Contains($r.Tip)) { $r.Tip = 'ZALIHE' }
    $ti = $RepTypes[$r.Tip]
    $sales = ($r.Tip -like 'PROD_*')
    $obr = ($r.Tip -eq 'OBRACUN')
    $zal = ($r.Tip -eq 'ZALIHE')
    $sqlT = ($r.Tip -eq 'SQL')
    $watch = ($r.Tip -eq 'PRATI')                                            # Prati artikal (3.58.0): artikli i klasifikacije u svojoj kartici
    Show-Visible $r.RuZalPanel $zal; Show-Visible $r.RuColsCard $zal; Show-Visible $r.RuSalesCard $sales; Show-Visible $r.RuObrCard $obr
    Show-Visible $r.RuSqlCard $sqlT; Show-Visible $r.RuArtCard (-not $sqlT -and -not $watch); Show-Visible $r.RuWatchCard $watch
    Show-Visible $r.RuFmtCard $false                                          # 3.61.0: izbor formata je u kartici izgleda tabele (Move-ORepFmtPanel)
    Initialize-ORepFisk $r $parJson                                            # 4.4.0: Fiskalizovan DA
    if (-not $watch) { Initialize-ORepFormat $r $parJson } else { Initialize-ORepTblPick $r $parJson -Watch }      # 3.74.0: izgled tabele i zaglavlje firme i za Prati artikal
    foreach ($n in @('RuPeriodNs', 'RuObrPeriodNs', 'RuSqlPeriodNs')) {        # 4.15.0: bez nedjelje
        $r[$n].IsChecked = ($parJson -match '"bezNedjelje"\s*:\s*true')
        $r[$n].Add_Click({ Update-ORepPeriodInfo; Update-ORepObrPeriodInfo; Update-ORepSqlPeriodInfo; Update-ORepFileName })
    }
    Update-ORepPeriodInfo; Update-ORepObrPeriodInfo; Update-ORepSqlPeriodInfo
    Initialize-ORepMail $r $parJson                                            # 4.14.0: bez priloga, stil tabele u mejlu
    Initialize-ORepDates $r $parJson                                           # 3.67.0: tacni datumi u rasporedu
    if ($watch) {
        $need = @()
        if ($state.RepWatchTables -ne $true) { $need += 'u bazi pokreni jednom SETUP_-_Cer_IT_pracenje_artikala.sql' }
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepWatchNeed) { $need += "na serveru zamijeni Posalji-Izvjestaje.ps1 verzijom $RepWatchNeed (sada $($state.RepSrvVer))" }
        $r.RuDesc.Text = "$($ti.Desc)" + $(if ($need.Count) { "  Prije prvog slanja: $($need -join '; ')." } else { '' })
        if ($need.Count) { Show-Visible $r.RuDesc $true; $r.RuDesc.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'WarnBrush') }
        $r.RuCheck.Content = 'Provjeri praćenje'
        if ($null -eq $src) { $r.RuPrefix.Text = $ti.Prefix }
        Initialize-ORepWatch $r $parJson $src
    }
    Show-Visible $r.RuSLayCard $sales
    if ($sqlT) {
        $r.RuDesc.Text = "$($ti.Desc) Upit se izvršava na serveru pri svakom slanju; ako ne vrati nijedan red, izvještaj se ne šalje."
        $r.RuCheck.Content = 'Pokreni upit'
        if ($null -eq $src) { $r.RuPrefix.Text = $ti.Prefix; $r.RuAkt.IsChecked = $false }
        Initialize-ORepSql $r $parJson
    }
    if ($obr) {
        $r.RuDesc.Text = "$($ti.Desc) Izgled tabele se bira u kartici Dokument u prilogu (grupe po vrsti dokumenta, kartice, obična tabela ili po gradovima)."
        $r.RuKlasLbl.Text = 'Primarna klasifikacija'; $r.RuKlasLbl.ToolTip = 'Opciono; prazno = sve; P03% = sve što počinje sa P03'
        $r.RuCheck.Content = 'Provjeri obračun'
        Show-Visible $r.RuDocs $true; $r.RuDocs.Add_Click({ Show-ORepObrDocs })            # 4.11.0
        if ($null -eq $src) { $r.RuPrefix.Text = $ti.Prefix; $r.RuAkt.IsChecked = $false }
        Initialize-ORepObr $r $parJson
        Initialize-ORepObrLayout $r (Get-ORepParams $parJson).Raw
    }
    foreach ($pk in $RepPeriods.Keys) { [void]$r.RuPeriod.Items.Add($RepPeriods[$pk]) }
    if ($sales) {
        $r.RuDesc.Text = "$($ti.Desc) Tabela (PDF ili Excel) ima red UKUPNO, kolone po izboru i po želji grupe ili kartice; Excel i listove Analitika i Sumarno."
        $r.RuKlasLbl.Text = 'Klasifikacije artikala'; $r.RuKlasLbl.ToolTip = 'Opciono; prazno = sve; P03% = sve što počinje sa P03'
        $r.RuCheck.Content = 'Provjeri prodaju'
        $pp = Get-ORepParams $parJson
        Initialize-ORepSales $r $pp
        Initialize-ORepSalesLayout $r $pp.Raw
        if ($null -eq $src) { $r.RuPrefix.Text = $ti.Prefix; $r.RuAkt.IsChecked = $false }
    }
    $rp0 = Get-ORepParams $parJson
    if ($null -eq $row -and -not $r.IsCopy) { $rp0.Cc = '' }                 # iz vlastitog tipa se ne preuzimaju kopije (kopija izvjestaja ih zadrzava)
    if (-not $sales) { $r.RuBez.IsChecked = $rp0.BezZalihe; $r.RuLock.IsChecked = $rp0.Zakljucani }
    # tip izvjestaja za sva pravila (3.32.0): ugradjeni tip (prodaja: i promjena izmedju tipova prodaje) ili vlastiti naziv tipa
    Initialize-ORepTypeCombo $r $(if ($null -ne $rp0.Raw -and $rp0.Raw.tipNaziv) { ([string]$rp0.Raw.tipNaziv).Trim() } else { $r.TplName })
    # objekti za zalihu (3.31.0): izabrani u pravilu, podrazumijevano objekti iz podesavanja slanja
    if ($zal) { $r.ZObj = New-ORepObjPicker $w $r.RuZObjHost $(if ($rp0.Objekti.Count -gt 0) { 'LIST' } else { 'DEF' }) ([string[]]$rp0.Objekti) '' $null $null { Update-ORepLayoutPreview } }
    # sumarna tabela za Zalihe (list Sumarno)
    $r.ZSumBoxes = New-ORepDimBoxes $r.RuZSumDims $RepItemSumDims $(if ($zal) { $rp0.Sumarno } else { @() })
    $r.RuZSum.IsChecked = ($zal -and $rp0.Sumarno.Count -gt 0)
    $r.RuZAna.IsChecked = ($zal -and $rp0.Analitika)
    $r.RuZSum.Add_Click({ Update-ORepSumBoxes $state.RepDlg.RuZSum $state.RepDlg.ZSumBoxes @() })
    Update-ORepSumBoxes $r.RuZSum $r.ZSumBoxes @()
    # slika artikla (3.38.0): velicina slike u Excelu, kad je kolona Slika artikla izabrana
    if ($null -ne $r.RuPicSize -and $r.ColBoxes.Contains('Slika')) {
        Initialize-APicSizeCombo $r.RuPicSize { Update-ORepPicPanel } $rp0.SlikaPx -NoNone
        $r.ColBoxes['Slika'].Add_Checked({ Update-ORepPicPanel }); $r.ColBoxes['Slika'].Add_Unchecked({ Update-ORepPicPanel })
        Update-ORepPicPanel
    }
    foreach ($ak in @('AkcCijenaSa', 'AkcCijenaBez', 'AkcPopust', 'AkcDo', 'Marza')) {
        if ($r.ColBoxes.Contains($ak)) { $r.ColBoxes[$ak].Add_Checked({ Update-ORepAkcHint }); $r.ColBoxes[$ak].Add_Unchecked({ Update-ORepAkcHint }) }
    }
    Update-ORepAkcHint
    # primaoci i CC: cipovi sa predlozima iz Kontakata (kao Posalji na e-mail)
    $contacts = Get-MailContacts $conn
    $toSrc = $(if ($null -ne $row) { $row } elseif ($r.IsCopy) { $src } else { $null })
    $toInit = $(if ($null -ne $toSrc) { @(([string]$toSrc['Primaoci']) -split '[,;\s]+' | Where-Object { $_ }) } else { @() })
    $r.To = New-MailBox $w $r.RuTo $toInit $contacts
    $r.Cc = New-MailBox $w $r.RuCc @($rp0.Cc -split '[,;\s]+' | Where-Object { $_ }) $contacts
    $r.RuMailHint.Text = $(if ($contacts.Count) { "Kucaj ime ili adresu - nudi $($contacts.Count) kolega iz Kontakata; strelica dolje otvara cijeli spisak. Adresa koje nema u Kontaktima se potvrdi Enterom." }
                           else { 'Upiši adresu i potvrdi Enterom (Kontakti nisu dostupni).' })
    # izgled Excel tabele (Zalihe)
    foreach ($l in $RepZLayouts) { [void]$r.RuLayout.Items.Add($l) }
    foreach ($k in $RepZDims.Keys) { [void]$r.RuLayGroup.Items.Add($RepZDims[$k]) }
    foreach ($g in @('1 prazan red', '2 prazna reda')) { [void]$r.RuGap.Items.Add($g) }
    $r.RuLayout.SelectedIndex = $rp0.ZLay; $r.RuGap.SelectedIndex = $rp0.Razmak - 1; $r.RuGroupTitle.IsChecked = $rp0.NaslovGrupe
    $r.RuLayGroup.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]@($RepZDims.Keys), [string]$rp0.ZDim))
    $r.RuLayout.ToolTip = "Obična tabela: svi artikli jedan ispod drugog.`nGrupe: svaka grupa svojom bojom, sa naslovnim redom.`nKartice: svaka grupa na svom listu (kartici) Excela, sa filterom i bojom jezička."
    $r.RuLayGroup.ToolTip = "Po čemu se artikli dijele u grupe / kartice.`nObjekti: artikal se ponavlja za svaki objekat u kome ima zalihu (kolone Objekat i Zaliha u objektu)."
    $r.RuLayout.Add_SelectionChanged({ Update-ORepLayoutPreview })
    $r.RuLayGroup.Add_SelectionChanged({ Update-ORepLayoutPreview })
    $r.RuGap.Add_SelectionChanged({ Update-ORepLayoutPreview })
    $r.RuGroupTitle.Add_Click({ Update-ORepLayoutPreview })
    $r.RuKlas.Add_TextChanged({ Update-ORepLayoutPreview })
    Update-ORepLayoutPreview
    foreach ($o in $RepStockOps) { [void]$r.RuStockOp.Items.Add($o.Label) }
    $r.RuStockOp.SelectedIndex = $rp0.Uslov
    if ($rp0.Uslov -gt 0) { $r.RuStockVal.Text = $rp0.Vrijednost.ToString('0.0000', [System.Globalization.CultureInfo]::InvariantCulture) }
    $r.RuStockOp.Add_SelectionChanged({ Update-ORepStockOp })
    $r.RuStockVal.Add_LostFocus({
        $v = ConvertTo-ORepStock $state.RepDlg.RuStockVal.Text
        if ($null -ne $v) { $state.RepDlg.RuStockVal.Text = $v.ToString('0.0000', [System.Globalization.CultureInfo]::InvariantCulture) }
        Update-ORepStockOp
    })
    Update-ORepStockOp
    $r.SubjectDefault = $(if ($sales -or $obr) { '{prefiks} - {naziv} - {period}' } elseif ($watch) { '{prefiks} - {naziv} - {datum} {vrijeme}' } else { '{prefiks} - {naziv} - {datum}' })      # Zalihe, Vlastiti upit: datum; Prati artikal: i vrijeme
    $r.RuSubject.Text = $(if ($rp0.Naslov) { $rp0.Naslov } else { $r.SubjectDefault })
    $r.RuSubject.ToolTip = "Prazno = $($r.SubjectDefault). Zamjene: {prefiks} (prefiks fajla, _ postaje razmak), {naziv}, {datum}, {vrijeme}, {period} (prodaja)."
    $r.RuSubject.Add_TextChanged({ Update-ORepFileName })
    if ($sales) { $r.RuPeriod.Add_SelectionChanged({ Update-ORepFileName }) }
    foreach ($tb in @($r.TxtFromRu, $r.TxtToRu, $r.TxtFromRuObr, $r.TxtToRuObr, $r.TxtFromRuSql, $r.TxtToRuSql)) { $tb.Add_TextChanged({ Update-ORepPeriodInfo; Update-ORepObrPeriodInfo; Update-ORepSqlPeriodInfo; Update-ORepFileName }) }
    $r.RuZal.Add_Click({ if ($state.RepDlg.RuZal.IsChecked -eq $true) { $state.RepDlg.RuBez.IsChecked = $false; $state.RepDlg.RuStockOp.SelectedIndex = 0 } })
    $r.RuBez.Add_Click({ if ($state.RepDlg.RuBez.IsChecked -eq $true) { $state.RepDlg.RuZal.IsChecked = $false; $state.RepDlg.RuStockOp.SelectedIndex = 0 } })
    foreach ($tb in @($r.RuName, $r.RuPrefix, $r.RuSubject, $r.RuKlas, $r.RuTime)) { Add-OClearButton $tb $w }
    $r.RuPrefix.ToolTip = 'Početak naziva fajla u prilogu (npr. Zalihe, Stanje, Lager). Prazno = Zalihe.'
    $r.RuName.Add_TextChanged({ Update-ORepFileName })
    $r.RuPrefix.Add_TextChanged({ Update-ORepFileName })
    Update-ORepFileName
    $r.RuWork6.Add_Click({ for ($i = 0; $i -lt 7; $i++) { $state.RepDlg.Days[$i].IsChecked = ($i -lt 6) } })
    $r.RuWork.Add_Click({ for ($i = 0; $i -lt 7; $i++) { $state.RepDlg.Days[$i].IsChecked = ($i -lt 5) } })
    $r.RuAll.Add_Click({ foreach ($cb in $state.RepDlg.Days) { $cb.IsChecked = $true } })
    $r.RuCheck.Add_Click({
        switch ($state.RepDlg.Tip) { 'ZALIHE' { Invoke-ORepRuleCheck } 'OBRACUN' { Invoke-ORepObrCheck } 'SQL' { Invoke-ORepSqlRun } 'PRATI' { Invoke-ORepWatchCheck } default { Invoke-ORepSalesCheck } }
    })
    $r.RuColsBase.Add_Click({ foreach ($k in @($state.RepDlg.ColBoxes.Keys)) { if ($k -ne 'Ident') { $state.RepDlg.ColBoxes[$k].IsChecked = ($RepDefaultCols -contains $k) } } })
    $r.RuColsAll.Add_Click({ foreach ($cb in $state.RepDlg.ColBoxes.Values) { $cb.IsChecked = $true } })
    $r.RuSave.Add_Click({ Save-ORepRule })
    $r.RuPreview.Add_Click({
        $r = $state.RepDlg
        $r.SaveOk = $false
        Save-ORepRule -KeepOpen
        if (-not $r.SaveOk) { return }
        Set-Msg $r.RuStatus "Pravilo je sačuvano; server pravi pregled..." 'text' -NoToast
        Invoke-ORepPreview ([int]$r.Id) $r.RuName.Text.Trim() $r.Win $r.RuStatus
    })
    $w.Add_ContentRendered({ [void]$state.RepDlg.RuName.Focus() })
    [void]$w.ShowDialog()
    $saved = [bool]$r.Saved
    $state.RepDlg = $null
    if ($saved) { Update-ORep; Set-Msg $orStatus ("Pravilo '$($r.SavedName)' je sačuvano." + $(if ($r.SaveNote) { ' ' + $r.SaveNote } else { '' })) 'ok' }
}

# ---------- Tip izvjestaja u prozoru pravila (3.32.0): za sva pravila ----------
# Spisak: ugradjeni tipovi iste vrste (prodaja: sva cetiri - promjena mijenja grupisanje redova) i svi vlastiti tipovi. Moze se
# upisati i nov naziv: postaje vlastiti tip (osnova je tip ovog pravila), sa svojom ikonicom i bojom u Tipovima izvjestaja.
function Get-ORepFamilyTypes([string]$tip) {
    if ($tip -like 'PROD_*') { return , @($RepTypes.Keys | Where-Object { $_ -like 'PROD_*' -and ($_ -eq $tip -or -not $state.RepTypeHidden[$_]) }) }
    return , @($tip)
}
function Initialize-ORepTypeCombo($r, [string]$custom) {
    $cb = $r.RuType
    $cb.IsEditable = $true; $cb.IsTextSearchEnabled = $false
    $cb.Items.Clear()
    foreach ($k in (Get-ORepFamilyTypes $r.Tip)) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $RepTypes[$k].Label; $it.Tag = @{ Kind = 'builtin'; Key = $k }; $it.ToolTip = "Ugrađeni tip: $($RepTypes[$k].Desc)"
        [void]$cb.Items.Add($it)
    }
    $cts = Get-ORepCustomTypes
    foreach ($ct in $cts) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $ct.Name; $it.Tag = @{ Kind = 'custom'; Name = $ct.Name }
        $it.ToolTip = "Vlastiti tip (osnova: $($RepTypes[$ct.Base].Label); pravila: $($ct.N))"
        [void]$cb.Items.Add($it)
    }
    $r.TypeLoading = $true
    try {
        $hit = $null
        foreach ($it in $cb.Items) {
            if ($custom) { if ($it.Tag.Kind -eq 'custom' -and ([string]$it.Content).ToLower() -eq $custom.ToLower()) { $hit = $it; break } }
            elseif ($it.Tag.Kind -eq 'builtin' -and $it.Tag.Key -eq $r.Tip) { $hit = $it; break }
        }
        if ($null -ne $hit) { $cb.SelectedItem = $hit } else { $cb.Text = $custom }
    } finally { $r.TypeLoading = $false }
    $cb.Add_SelectionChanged({
        $r = $state.RepDlg
        if ($null -eq $r -or $r.TypeLoading) { return }
        $it = $r.RuType.SelectedItem
        if ($null -eq $it) { return }
        if ($it.Tag.Kind -eq 'builtin' -and $it.Tag.Key -ne $r.Tip) { Set-ORepSalesType $r ([string]$it.Tag.Key) }
        Update-ORepDlgType $r ([string]$it.Content)
    })
    # upisan naziv (polje za tekst u ComboBox-u)
    $cb.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{
        param($s, $e)
        $r = $state.RepDlg
        if ($null -ne $r -and -not $r.TypeLoading) { Update-ORepDlgType $r }
    })
    Update-ORepDlgType $r
}
# Izabrani tip iz polja: @{ Key = ugradjeni tip; Name = vlastiti naziv ili ''; New = naziv jos nije u spisku; Err }
function Get-ORepTypeChoice($r, $text = $null) {
    if ($null -eq $text) { $text = $r.RuType.Text }
    $t = ([string]$text).Trim()
    if ($t.Length -gt 60) { $t = $t.Substring(0, 60).Trim() }
    $res = @{ Key = $r.Tip; Name = ''; New = $false; Err = '' }
    if (-not $t) { return $res }
    $lt = $t.ToLower()
    foreach ($k in (Get-ORepFamilyTypes $r.Tip)) {
        if ($RepTypes[$k].Label.ToLower() -eq $lt -or $RepTypeDefaults[$k].Label.ToLower() -eq $lt) { $res.Key = $k; return $res }
    }
    foreach ($k in $RepTypes.Keys) {
        if ($RepTypes[$k].Label.ToLower() -eq $lt -or $RepTypeDefaults[$k].Label.ToLower() -eq $lt) {
            $res.Err = "'$t' je naziv ugrađenog tipa za drugu vrstu izvještaja - izaberi tip sa spiska ili upiši drugi naziv."
            return $res
        }
    }
    $res.Name = $t; $res.New = $true
    $cts = Get-ORepCustomTypes
    foreach ($ct in $cts) { if ($ct.Name.ToLower() -eq $lt) { $res.Name = $ct.Name; $res.New = $false; break } }      # isti tip i kad je upisan drugim slovima
    return $res
}
# Bedz gore (naziv, boja) i opis ispod polja
function Update-ORepDlgType($r, $text = $null) {
    if ($null -eq $r.RuTypeText) { return }
    $c = Get-ORepTypeChoice $r $text
    $st = Get-ORepTypeStyle $c.Key $c.Name
    $r.RuTypeText.Text = $(if ($c.Name) { $c.Name } else { $RepTypes[$c.Key].Label })
    $r.RuTypeBadge.Background = (ConvertTo-ORepBrush $st.Color)
    $base = $RepTypes[$c.Key].Label
    if ($c.Err) { Set-Msg $r.RuTypeHint $c.Err 'err' -NoToast; return }
    $h = $(if ($c.Name -and $c.New) { "Novi vlastiti tip '$($c.Name)' (osnova: $base) - dodaje se u spisak tipova kad sačuvaš pravilo; ikonica i boja: Tipovi izvještaja." }
           elseif ($c.Name) { "Vlastiti tip (osnova: $base). Ikonica i boja: Tipovi izvještaja; nudi se i pri novom izvještaju." }
           elseif ($r.Tip -like 'PROD_*') { 'Ugrađeni tip. Može se izabrati i drugi tip prodaje (po objektu, korisniku, kupcu, artiklu - mijenja se grupisanje redova) ili upisati svoj naziv (npr. Prodaja VP) - postaje vlastiti tip.' }
           else { 'Ugrađeni tip. Može se upisati i svoj naziv tipa (npr. Lager P03) - postaje vlastiti tip, sa svojom ikonicom i bojom (Tipovi izvještaja).' })
    $r.RuTypeHint.Text = $h
    $r.RuTypeHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
}
# Promjena izmedju tipova prodaje: opis, polja koja vaze samo za artikle / ostale, kriterijumi sumarne tabele, izgled tabele
function Set-ORepSalesType($r, [string]$key) {
    if ($key -notlike 'PROD_*' -or $r.Tip -notlike 'PROD_*' -or $key -eq $r.Tip) { return }
    $ck = Get-ORepSalesColKeys $r
    if ($r.SColsUn) { $ck = $(if ($null -ne $r.SColSel -and $null -ne $r.SColSel.SOLD) { $r.SColSel.SOLD } else { Get-ORepSalesColDefault $r.Tip }) }      # bio je Bez prodaje
    $ckDef = Test-ORepSameSet $ck (Get-ORepSalesColDefault $r.Tip)
    $r.Tip = $key
    $art = ($key -eq 'PROD_ARTIKAL')
    $r.RuDesc.Text = "$($RepTypes[$key].Desc) Tabela (PDF ili Excel) ima red UKUPNO, kolone po izboru i po želji grupe ili kartice; Excel i listove Analitika i Sumarno."
    Show-Visible $r.RuModePanel $art; Show-Visible $r.RuObjPanel (-not $art)
    if (-not $art) { $r.RuModeSold.IsChecked = $true; $r.RuModeUnsold.IsChecked = $false }
    Initialize-ORepSalesCols $r $(if ($ckDef) { $null } else { $ck }) (Get-APicSizeFromCombo $r.RuSPicSize)      # 3.60.0: kolone novog tipa (podrazumijevane ili izbor gdje vazi)
    $sel = @($r.SumBoxes.Keys | Where-Object { $r.SumBoxes[$_].IsChecked -eq $true })
    $r.RuSumDims.Children.Clear()
    $r.SumBoxes = New-ORepDimBoxes $r.RuSumDims (Get-ORepSumDimKeys $key) $sel
    $r.RuSumDims.ToolTip = $(if ($art) { 'Za artikle bez prodaje važe samo osobine artikla (klasifikacija, grupa, podgrupa, brend, proizvođač, dobavljač).' } else { $null })
    Update-ORepSalesMode
    Update-ORepFileName
    Update-ORepFiskUi $r                                                       # 4.4.0: kvacica vazi samo za neke tipove prodaje
}

# ---------- 4.4.0: Fiskalizovan DA (acParametri.fiskalizovano, Posalji-Izvjestaje.ps1 1.41.0) ----------
# Prodato = racun sa fiskalnim brojem (tHE_Move.acFiskPrintNo, kao kolona Fiskal. u Dokumentima). Podrazumijevano ukljuceno i za
# pravila sacuvana prije 4.4.0 (bez kljuca); iskljuceno = false u acParametri.
$RepFiskTypes = @('OBRACUN', 'PROD_ARTIKAL', 'PROD_KORISNIK', 'PRATI')
$RepFiskNeed = [version]'1.41.0'
function Test-ORepFiskOn($pj) {
    if ($null -eq $pj) { return $true }
    $v = $null
    if ($pj -is [System.Collections.IDictionary]) { if ($pj.Contains('fiskalizovano')) { $v = $pj['fiskalizovano'] } }
    elseif ($pj.PSObject.Properties['fiskalizovano']) { $v = $pj.fiskalizovano }
    if ($null -eq $v) { return $true }
    return -not ($v -eq $false -or @('0', 'false', 'ne', 'no') -contains ([string]$v).Trim().ToLowerInvariant())
}
function Initialize-ORepFisk($r, [string]$parJson) {
    if ($null -eq $r.RuFisk) { return }
    $p = $null
    if ($parJson) { try { $p = $parJson | ConvertFrom-Json } catch { $p = $null } }
    $r.RuFisk.IsChecked = (Test-ORepFiskOn $p)
    $r.RuFisk.Add_Click({ $rr = $state.RepDlg; if ($null -eq $rr) { return }; Update-ORepFiskUi $rr -Hint })
    Update-ORepFiskUi $r
}
function Update-ORepFiskUi($r, [switch]$Hint) {
    if ($null -eq $r -or $null -eq $r.RuFiskBox) { return }
    Show-Visible $r.RuFiskBox ($RepFiskTypes -contains $r.Tip)
    if ($Hint -and $r.RuFisk.IsChecked -eq $true -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepFiskNeed) {
        Set-Msg $r.RuStatus "Fiskalizovan DA pravi Posalji-Izvjestaje.ps1 $RepFiskNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte broje se i nefiskalizovani dokumenti." 'muted' -NoToast
    }
}
# @fisk za upit u prozoru pravila (provjera): 1 = samo fiskalizovani
function Get-ORepFiskArg($r) { if ($null -ne $r -and $RepFiskTypes -contains $r.Tip -and $null -ne $r.RuFisk -and $r.RuFisk.IsChecked -eq $true) { return 1 }; return 0 }

# ---------- Izgled Excel tabele za prodaju (3.32.0 / Posalji-Izvjestaje.ps1 1.19.0) ----------
# acParametri.izgled = GRUPE (svaka grupa svojom bojom, sa redom Ukupno grupe) ili KARTICE (svaka grupa na svom listu, uz list
# Ukupno sa zbirom po grupama); acParametri.grupa = kriterijum (isti kljucevi kao sumarna tabela). Prvih N vazi za svaku grupu.
$RepSalesLayouts = @('Obična tabela', 'Grupe po koloni (svaka grupa svojom bojom, sa zbirom grupe)', 'Kartice po koloni (svaka grupa na svom listu + list Ukupno)')
$RepDimSamples = @{
    'klas' = @('P09-01-01', 'P15-02', 'P21-04'); 'grupa' = @('P09', 'P15', 'P21'); 'podgrupa' = @('P09-01', 'P15-02', 'P21-04')
    'brend' = @('Brend A', 'Brend B', 'Brend C'); 'proizv' = @('Proizvođač A', 'Proizvođač B', 'Proizvođač C')
    'dob' = @('1203 - Dobavljač A', '1544 - Dobavljač B', '2010 - Dobavljač C'); 'artikal' = @('410221 - Artikal 1', '410222 - Artikal 2', '410223 - Artikal 3')
    'objekat' = @('1400 - Objekat A', '1500 - Objekat B', '1600 - Objekat C'); 'vrsta' = @('3000 Maloprodaja', '3100 Veleprodaja', '3211 Otpremnica')
    'kupac' = @('K0012 - Kupac A', 'K0045 - Kupac B', 'K0101 - Kupac C'); 'korisnik' = @('NT01 - Korisnik A', 'NT02 - Korisnik B', 'NT03 - Korisnik C')
    'mjesec' = @('10.2026', '11.2026', '12.2026')
}
$RepPrevCulture = [System.Globalization.CultureInfo]::GetCultureInfo('de-DE')        # 1.234,56 kao u Excelu na nasem jeziku
function Get-ORepSLayDimKeys($r) {
    if ($r.Tip -eq 'PROD_ARTIKAL' -and $r.RuModeUnsold.IsChecked -eq $true) { return , $RepItemSumDims }
    $own = @{ 'PROD_OBJEKAT' = 'objekat'; 'PROD_KORISNIK' = 'korisnik'; 'PROD_KUPAC' = 'kupac'; 'PROD_ARTIKAL' = 'artikal' }[$r.Tip]
    return , @($RepSumDims.Keys | Where-Object { $_ -ne $own })
}
function Initialize-ORepSalesLayout($r, $raw) {
    foreach ($t in $RepSalesLayouts) { [void]$r.RuSLayLayout.Items.Add($t) }
    $iz = $(if ($null -ne $raw) { [string]$raw.izgled } else { '' })
    $r.RuSLayLayout.SelectedIndex = $(if ($iz -eq 'GRUPE') { 1 } elseif ($iz -eq 'KARTICE') { 2 } else { 0 })
    $r.SLayWant = $(if ($null -ne $raw -and $raw.grupa) { [string]$raw.grupa } else { '' })
    Update-ORepSLayItems $r
    $r.RuSLayLayout.Add_SelectionChanged({ Update-ORepSLayPreview })
    $r.RuSLayGroup.Add_SelectionChanged({ $r = $state.RepDlg; if ($null -ne $r -and -not $r.SLayLoading) { $r.SLayWant = Get-ORepSLayGroupKey $r; Update-ORepSLayPreview } })
    $r.RuAna.Add_Click({ Update-ORepSLayPreview })
    $r.RuTop.Add_TextChanged({ Update-ORepSLayPreview })
}
# Kolone za grupe prema tipu prodaje (bez prodaje: samo osobine artikla); zadrzava izbor ako jos vazi
function Update-ORepSLayItems($r) {
    if ($null -eq $r -or $null -eq $r.RuSLayGroup -or $r.RuSLayLayout.Items.Count -eq 0) { return }
    $keys = Get-ORepSLayDimKeys $r
    $r.SLayLoading = $true
    try {
        $r.SLayKeys = $keys
        $r.RuSLayGroup.Items.Clear()
        foreach ($k in $keys) { [void]$r.RuSLayGroup.Items.Add($RepSumDims[$k]) }
        $want = [string]$r.SLayWant
        if (-not $want -or $keys -notcontains $want) { $want = 'klas' }
        $r.RuSLayGroup.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]$keys, $want))
    } finally { $r.SLayLoading = $false }
    Update-ORepSLayPreview
}
function Get-ORepSLayGroupKey($r) {
    if ($null -eq $r.SLayKeys -or $r.RuSLayGroup.SelectedIndex -lt 0 -or $r.RuSLayGroup.SelectedIndex -ge @($r.SLayKeys).Count) { return '' }
    return [string]$r.SLayKeys[$r.RuSLayGroup.SelectedIndex]
}
# Parametri izgleda prodaje za acParametri: @{ izgled; grupa } ili prazno (obicna tabela)
function Get-ORepSalesLayoutParams($r) {
    $o = [ordered]@{}
    $li = [Math]::Max(0, $r.RuSLayLayout.SelectedIndex)
    $gk = Get-ORepSLayGroupKey $r
    if ($li -gt 0 -and $gk) { $o['izgled'] = @('', 'GRUPE', 'KARTICE')[$li]; $o['grupa'] = $gk }
    return $o
}
# Primjer tabele za pregled: kolone tipa (skraceno), 2 grupe sa 3 i 2 reda, zbirovi
function Get-ORepSalesPreviewSpec([string]$tip, [bool]$unsold, [int]$li, [string]$gk) {
    $c = $RepPrevCulture
    $smp = @{
        'PROD_OBJEKAT'  = @(@('1400', 'Objekat A'), @('1500', 'Objekat B'), @('1600', 'Objekat C'), @('1700', 'Objekat D'), @('1800', 'Objekat E'))
        'PROD_KORISNIK' = @(@('NT01', 'Korisnik A'), @('NT02', 'Korisnik B'), @('NT03', 'Korisnik C'), @('NT04', 'Korisnik D'), @('NT05', 'Korisnik E'))
        'PROD_KUPAC'    = @(@('K0012', 'Kupac A'), @('K0045', 'Kupac B'), @('K0101', 'Kupac C'), @('K0120', 'Kupac D'), @('K0133', 'Kupac E'))
        'PROD_ARTIKAL'  = @(@('410221', 'Artikal 1'), @('410222', 'Artikal 2'), @('410223', 'Artikal 3'), @('410224', 'Artikal 4'), @('410225', 'Artikal 5'))
    }[$tip]
    $vals = @(4820.5, 2310.0, 1290.4, 980.0, 410.6)
    if ($unsold) { $heads = @('Ident', 'Naziv', 'Zaliha', 'Vrijednost zalihe', 'Zadnja prodaja') }
    else {
        $hd = @{ 'PROD_OBJEKAT' = @('Objekat', 'Naziv objekta'); 'PROD_KORISNIK' = @('Nosilac troška', 'Naziv nosioca'); 'PROD_KUPAC' = @('Kupac', 'Naziv kupca'); 'PROD_ARTIKAL' = @('Ident', 'Naziv') }[$tip]
        $heads = @($hd + $(if ($tip -eq 'PROD_ARTIKAL') { @('Količina', 'Sa PDV', 'Udio %') } else { @('Dokumenata', 'Sa PDV', 'Udio %') }))
    }
    $tot = [decimal]0; foreach ($v in $vals) { $tot += [decimal]$v }
    $mk = {
        param([int]$i)
        $v = [decimal]$vals[$i]
        if ($unsold) { return [string[]]@($smp[$i][0], $smp[$i][1], (12 - 2 * $i).ToString('N3', $c), ($v / 2).ToString('N2', $c), $(if ($i -eq 2) { 'nikad' } else { '14.0' + ($i + 3) + '.2026' })) }
        $q = $(if ($tip -eq 'PROD_ARTIKAL') { (40 - 7 * $i).ToString('N3', $c) } else { [string](120 - 20 * $i) })
        return [string[]]@($smp[$i][0], $smp[$i][1], $q, $v.ToString('N2', $c), ([Math]::Round($v / $tot * 100, 2)).ToString('N2', $c))
    }
    $sumRow = {
        param($idx, [string]$label)
        $s = [decimal]0; foreach ($i in $idx) { $s += [decimal]$vals[$i] }
        if ($unsold) { return [string[]]@($label, '', '', ($s / 2).ToString('N2', $c), '') }
        return [string[]]@($label, '', '', $s.ToString('N2', $c), ([Math]::Round($s / $tot * 100, 2)).ToString('N2', $c))
    }
    $spec = @{ Heads = $heads; W = @(1.0, 1.8, 1.0, 1.1, 1.0); Sheet = $(if ($unsold) { 'Bez prodaje' } else { 'Prodaja' }); Mode = 'PLAIN' }
    if ($li -le 0 -or -not $gk) {
        $spec.Rows = @(0..3 | ForEach-Object { , (& $mk $_) }); $spec.More = $true
        $spec.Total = (& $sumRow @(0..4) 'UKUPNO')
        return $spec
    }
    $names = $RepDimSamples[$gk]
    $lbl = $RepSumDims[$gk]
    $g1 = @(0, 1, 2); $g2 = @(3, 4)
    $spec.Mode = $(if ($li -eq 2) { 'KARTICE' } else { 'GRUPE' })
    $spec.Groups = @(
        @{ Name = $names[0]; Title = "$($lbl): $($names[0])  ·  3 reda"; Rows = @($g1 | ForEach-Object { , (& $mk $_) }); Sub = (& $sumRow $g1 'Ukupno grupe') },
        @{ Name = $names[1]; Title = "$($lbl): $($names[1])  ·  2 reda"; Rows = @($g2 | ForEach-Object { , (& $mk $_) }); Sub = (& $sumRow $g2 'Ukupno grupe') },
        @{ Name = $names[2]; Title = ''; Rows = @(); Sub = $null })
    if ($li -eq 1) { $spec.Groups = @($spec.Groups[0], $spec.Groups[1]); $spec.More = $true; $spec.Total = (& $sumRow @(0..4) 'UKUPNO') }
    else { $spec.SumTab = 'Ukupno'; $spec.Groups[0].Sub = (& $sumRow $g1 'UKUPNO') }
    return $spec
}
function Update-ORepSLayPreview {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuSLayPreview -or $r.Tip -notlike 'PROD_*' -or $r.RuSLayLayout.Items.Count -eq 0) { return }
    $li = [Math]::Max(0, $r.RuSLayLayout.SelectedIndex)
    $gk = Get-ORepSLayGroupKey $r
    $r.RuSLayGroup.IsEnabled = ($li -gt 0)
    $r.RuSLayGroupLbl.Opacity = $(if ($li -gt 0) { 1.0 } else { 0.5 })
    $un = ($r.Tip -eq 'PROD_ARTIKAL' -and $r.RuModeUnsold.IsChecked -eq $true)
    $spec = Get-ORepSalesPreviewSpec $r.Tip $un $li $gk
    $spec.Extra = @($(if ($r.RuSum.IsChecked -eq $true) { 'Sumarno' }), $(if ($r.RuAna.IsChecked -eq $true) { 'Analitika' }))
    $spec.Note = 'Pregled sa primjerom podataka (skraćene kolone) - prave vrijednosti stižu u Excelu.'
    if ((Get-ORepPrevMode $r) -eq 'PDF') { Show-ORepPdfPreview $r.RuSLayPreview $spec (Get-ORepAccent $r) (Get-ORepPdfLand $r) $r.RuName.Text (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r) }      # 3.61.0
    else { Show-OXlsxPreview $r.RuSLayPreview $spec (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r) }
    $top = 0; [void][int]::TryParse($r.RuTop.Text.Trim(), [ref]$top)
    $lbl = $(if ($gk) { $RepSumDims[$gk] } else { 'kolona' })
    $h = $(if ($li -eq 0) { 'Svi redovi u jednoj tabeli (najveći prvi), na kraju red UKUPNO.' }
           elseif ($li -eq 1) { "Svaka grupa ($lbl) svojom bojom, sa naslovnim redom i redom Ukupno grupe; na kraju UKUPNO." }
           else { "Svaka grupa ($lbl) na svom listu (kartici) Excela sa redom UKUPNO; list Ukupno ima zbir po grupama. Više od 100 grupa: grupe u bojama na jednom listu." })
    if ($li -gt 0 -and $top -gt 0) { $h += " Prvih $top važi za svaku grupu." }
    if ($li -gt 0 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.19.0') { $h += " Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - grupe i kartice prodaje pravi 1.19.0 (do zamjene stiže obična tabela)." }
    $r.RuSLayHint.Text = $h
}

# ---------- Izgled Excel tabele za Obracun (3.32.0 / 1.19.0) ----------
# acParametri.izgled: '' = grupe po vrsti dokumenta kao Pantheonov ispis 164, BOJE = grupe po vrsti u bojama, KARTICE = svaka vrsta na
# svom listu (+ list Ukupno po vrstama), OBICNA = jedna tabela sa kolonom Vrsta i redom UKUPNO
$RepObrLayouts = @(
    @{ Key = '';        Label = 'Grupe po vrsti dokumenta (kao Pantheonov ispis 164)' },
    @{ Key = 'BOJE';    Label = 'Grupe po vrsti dokumenta, svaka svojom bojom' },
    @{ Key = 'KARTICE'; Label = 'Kartice: svaka vrsta dokumenta na svom listu + list Ukupno' },
    @{ Key = 'OBICNA';  Label = 'Obična tabela (kolona Vrsta, UKUPNO na kraju)' },
    @{ Key = 'GRADOVI'; Label = 'Po gradovima: grad je kolona (zbir objekata), UKUPNO na kraju' })      # 4.10.0
# ---------- 4.10.0: raspored Po gradovima (server 1.42.0) ----------
# acParametri: izgled = GRADOVI, gradovi = [{ naziv; objekti }] (redoslijed kolona), gradIznos = BezPDV (bez kljuca = SaPDV), gradRed =
# dani / vrsta / klas / artikal (bez kljuca = samo UKUPNO). Racunaju se samo objekti iz spiska; objekat je najvise u jednom gradu.
$RepGradNeed = [version]'1.42.0'
$RepGradDocsNeed = [version]'1.43.0'                                         # spisak racuna uz mejl (acParametri.racuni = true)
$RepGradDocNeed = [version]'1.44.0'                                          # 4.12.0: u istom dokumentu (racuni = DOK) i oblik spiska (racuniOblik)
$RepGradClrNeed = [version]'1.45.0'                                          # 4.13.0: boje gradova (gradBoje, gradovi[].boja)
$RepGradColors = @('#2563EB', '#C2410C', '#15803D', '#7C3AED', '#0E7490', '#BE185D', '#A16207', '#78350F', '#B91C1C', '#4D7C0F', '#4338CA', '#86198F')      # kao $GradColors na serveru
function Get-ORepGradColor($r, $g) { if ($g.C) { return [string]$g.C }; return $RepGradColors[[Math]::Max(0, $r.Grad.IndexOf($g)) % $RepGradColors.Count] }
$RepGradDocWhere = @(@{ Key = ''; Label = 'Bez spiska' }, @{ Key = 'DOK'; Label = 'U istom dokumentu (Excel i PDF)' }, @{ Key = 'PRILOG'; Label = 'Kao poseban Excel uz mejl' })
$RepGradDocLays = @(@{ Key = '164'; Label = 'Kao Pantheonov ispis 164 (naslov, UKUPNO)' }, @{ Key = 'BOJE'; Label = 'Grupe u bojama (grad = boja)' },
                    @{ Key = 'KARTICE'; Label = 'Kartice (svaki grad na svom listu)' }, @{ Key = 'OBICNA'; Label = 'Obična tabela (kolona Grad, UKUPNO na kraju)' })
$RepGradDef = @(
    @('Bar', 'MP OBJEKAT BAR', 'VP OBJEKAT BAR'), @('Budva', 'MP BUDVA', 'VP BUDVA'), @('CITY SHOP', 'MP CITY SHOP', 'VP CITY SHOP'),
    @('PJ STOV. BR', 'MP STOVARIŠTE BAR', 'VP STOVARIŠTE BAR'), @('Podgorica', 'MP PC PODGORICA', 'VP PC PODGORICA'),
    @('Radanovići', 'MP RADANOVIĆI', 'VP RADANOVIĆI'), @('Sutomore', 'MP SUTOMORE'), @('Tuzi', 'MP TUZI', 'VP TUZI'), @('Ulcinj', 'MP ULCINJ', 'VP ULCINJ'))
$RepGradVals = @(@{ Key = ''; Label = 'Sa PDV' }, @{ Key = 'BezPDV'; Label = 'Bez PDV' })
$RepGradRows = @(@{ Key = ''; Label = 'Samo UKUPNO' }, @{ Key = 'dani'; Label = 'Po danu' }, @{ Key = 'vrsta'; Label = 'Po vrsti dokumenta' },
                 @{ Key = 'klas'; Label = 'Po klasifikaciji' }, @{ Key = 'artikal'; Label = 'Po artiklu' })
# kriterijumi Pantheonovog ispisa "Obracun izdatih racuna, sumarno po identu" (dnevna prodaja po PJ)
$RepGradDocTypes = @('3002', '3003', '3004', '3005', '3006', '3007', '3008', '3009', '300A', '300C', '3010', '3071', '3081', '3091', '3092', '3093', '3094', '3095', '3096',
                     '3121', '3131', '3141', '3142', '3151', '3161', '3162', '3163', '3164', '3171', '3191', '3192', '3193', '3194', '3195', '3196', '31A1', '31C2',
                     '3221', '3231', '3241', '3242', '3251', '3261', '3262', '3263', '3264', '3271', '3291', '3292', '3293', '3294', '3295', '3296', '32A1', '32C1')
$RepGradItTypes = @('100', '101', '200', '201', '202', '210', '211', '300', '400', '500', '505', '600', '700', '701', '702', '703', '704', '705', '706', '800', 'R0', 'R1', 'R5', 'R8', 'U1', 'U8')
function Test-ORepGrad($r) { return ($null -ne $r -and $r.Tip -eq 'OBRACUN' -and $null -ne $r.RuOLayLayout -and $r.RuOLayLayout.SelectedIndex -ge 0 -and $RepObrLayouts[$r.RuOLayLayout.SelectedIndex].Key -eq 'GRADOVI') }
# pregled spiska racuna (primjer podataka), u temi tabele iz kartice Dokument u prilogu
function Update-ORepGradDocPrev($r) {
    if ($null -eq $r -or $null -eq $r.RuOGradDocPrev -or $r.RuOGradDocs.Items.Count -eq 0) { return }
    Update-ORepMail $r                                                       # 4.14.0: nazivi i boje gradova u stilovima
    $w = $RepGradDocWhere[[Math]::Max(0, $r.RuOGradDocs.SelectedIndex)].Key
    Show-Visible $r.RuOGradDocBox ($w -ne '')
    if (-not $w -or -not (Test-ORepGrad $r) -or $r.RuOGradDocLay.Items.Count -eq 0) { return }
    $gn = @($r.Grad | ForEach-Object { if ($_.N) { $_.N } else { '?' } }); if ($gn.Count -lt 2) { $gn = @($gn + @('...', '...')) }
    $a = @([string[]]@('26-3002-000001', '05.11.2026', 'MP objekat', '1.200,00', '1.452,00'), [string[]]@('26-3121-000014', '05.11.2026', 'VP objekat', '350,00', '423,50'))
    $b = @(, [string[]]@('26-3002-000019', '05.11.2026', 'MP objekat', '80,00', '96,80'))
    $s1 = { param($l) [string[]]@($l, '', '', '1.550,00', '1.875,50') }; $s2 = { param($l) [string[]]@($l, '', '', '80,00', '96,80') }
    $spec = @{ Heads = @('Broj', 'Datum', 'Objekat', 'Bez PDV', 'Sa PDV'); W = @(1.5, 1.1, 1.2, 1.0, 1.0); Sheet = 'Računi'; Extra = @(); Total = [string[]]@('UKUPNO', '', '', '1.630,00', '1.972,30') }
    switch ($RepGradDocLays[[Math]::Max(0, $r.RuOGradDocLay.SelectedIndex)].Key) {
        'OBICNA' {
            $spec.Mode = 'PLAIN'; $spec.Heads = @('Grad', 'Broj', 'Datum', 'Bez PDV', 'Sa PDV')
            $spec.Rows = @(@($a | ForEach-Object { , [string[]]@($gn[0], $_[0], $_[1], $_[3], $_[4]) }) + @($b | ForEach-Object { , [string[]]@($gn[1], $_[0], $_[1], $_[3], $_[4]) }))
        }
        'KARTICE' { $spec.Mode = 'KARTICE'; $spec.SumTab = 'Računi Ukupno'; $spec.Groups = @(@{ Name = "Računi $($gn[0])"; Rows = $a; Sub = (& $s1 'UKUPNO') }, @{ Name = "Računi $($gn[1])"; Rows = $b; Sub = $null }) }
        default {
            $spec.Mode = $(if ($_ -eq 'BOJE') { 'GRUPE' } else { 'BANDS' })
            $hx = @('', ''); if ($spec.Mode -eq 'GRUPE' -and $r.RuOGradClr.IsChecked -eq $true -and $r.Grad.Count -ge 2) { $hx = @((Get-ORepGradColor $r $r.Grad[0]), (Get-ORepGradColor $r $r.Grad[1])) }
            $spec.Groups = @(@{ Name = $gn[0]; Hex = $hx[0]; Title = "Grad: $($gn[0])"; Rows = $a; Sub = (& $s1 "UKUPNO $($gn[0])") }, @{ Name = $gn[1]; Hex = $hx[1]; Title = "Grad: $($gn[1])"; Rows = $b; Sub = (& $s2 "UKUPNO $($gn[1])") })
        }
    }
    $spec.Note = $(if ($w -eq 'DOK') { 'Primjer podataka, skraćene kolone. Spisak je poslije tabele po gradovima: u Excelu na posebnom listu, u PDF-u ispod nje.' } else { 'Primjer podataka, skraćene kolone. Poseban Excel ..._racuni.xlsx uz isti mejl.' })
    if ($w -eq 'DOK' -and (Get-ORepPrevMode $r) -eq 'PDF') { Show-ORepPdfPreview $r.RuOGradDocPrev $spec (Get-ORepAccent $r) (Get-ORepPdfLand $r) 'Računi' (Get-ORepTblLook $r) }
    else { Show-OXlsxPreview $r.RuOGradDocPrev $spec (Get-ORepTblLook $r) }
}
function New-ORepGradItem([string]$n, $objs) {
    $l = New-Object System.Collections.ArrayList
    foreach ($o in @($objs)) { $o = ([string]$o).Trim(); if ($o) { [void]$l.Add($o) } }
    return @{ N = $n; O = $l; Open = $false; C = '' }
}
function Set-ORepGradDefault($r) {
    $r.Grad = New-Object System.Collections.ArrayList
    foreach ($d in $RepGradDef) { [void]$r.Grad.Add((New-ORepGradItem $d[0] @($d | Select-Object -Skip 1))) }
}
function Initialize-ORepGrad($r, $raw) {
    $r.Grad = New-Object System.Collections.ArrayList
    if ($null -ne $raw) { foreach ($g in @($raw.gradovi)) { if ($null -ne $g -and ([string]$g.naziv).Trim()) { $gi = New-ORepGradItem ([string]$g.naziv).Trim() $g.objekti; if ([string]$g.boja -match '^#[0-9A-Fa-f]{6}$') { $gi.C = ([string]$g.boja).ToUpperInvariant() }; [void]$r.Grad.Add($gi) } } }
    $r.RuOGradClr.IsChecked = ($null -eq $raw -or $null -eq $raw.gradBoje -or [bool]$raw.gradBoje)      # 4.13.0
    $r.RuOGradClr.Add_Click({ Update-ORepGradRows $state.RepDlg })
    if ($r.Grad.Count -eq 0) { Set-ORepGradDefault $r }
    # spisak racuna: gdje (racuni = DOK / true) i u kom obliku (4.11.0 bez racuniOblik = grupe u bojama)
    foreach ($x in $RepGradDocWhere) { [void]$r.RuOGradDocs.Items.Add($x.Label) }
    foreach ($x in $RepGradDocLays) { [void]$r.RuOGradDocLay.Items.Add($x.Label) }
    $rw = $(if ($null -eq $raw -or -not $raw.racuni) { 0 } elseif ([string]$raw.racuni -eq 'DOK') { 1 } else { 2 })
    $r.RuOGradDocs.SelectedIndex = $rw
    $rl = $(if ($null -ne $raw) { [array]::IndexOf([string[]]@($RepGradDocLays | ForEach-Object { $_.Key }), [string]$raw.racuniOblik) } else { -1 })
    $r.RuOGradDocLay.SelectedIndex = $(if ($rl -ge 0) { $rl } else { 1 })
    foreach ($cb in @($r.RuOGradDocs, $r.RuOGradDocLay)) { $cb.Add_SelectionChanged({ Update-ORepGradDocPrev $state.RepDlg }) }
    $r.GradSaved = ($null -ne $raw -and [string]$raw.izgled -eq 'GRADOVI')
    $gv = $(if ($null -ne $raw) { [string]$raw.gradIznos } else { '' }); $gw = $(if ($null -ne $raw) { [string]$raw.gradRed } else { '' })
    foreach ($x in $RepGradVals) { [void]$r.RuOGradVal.Items.Add($x.Label) }
    foreach ($x in $RepGradRows) { [void]$r.RuOGradRow.Items.Add($x.Label) }
    $r.RuOGradVal.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]@($RepGradVals | ForEach-Object { $_.Key }), $gv))
    $r.RuOGradRow.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]@($RepGradRows | ForEach-Object { $_.Key }), $gw))
    foreach ($cb in @($r.RuOGradVal, $r.RuOGradRow)) { $cb.Add_SelectionChanged({ Update-ORepOLayPreview }) }
    $r.RuOGradAdd.Add_Click({
        $r = $state.RepDlg; foreach ($g in $r.Grad) { $g.Open = $false }
        $n = New-ORepGradItem '' @(); $n.Open = $true; [void]$r.Grad.Add($n); Update-ORepGradRows $r; [void]$n.Box.Focus() })
    $r.RuOGradDef.Add_Click({ $r = $state.RepDlg; Set-ORepGradDefault $r; Update-ORepGradRows $r })
    $r.RuOGradPan.Add_Click({ Set-ORepGradPreset $state.RepDlg })
    Update-ORepGradRows $r
}
# vrste dokumenata i idenata kao u Pantheonovom ispisu
function Set-ORepGradPreset($r) {
    if ($null -eq $r.ObrDt) { return }
    foreach ($x in @(@($r.ObrDt, $RepGradDocTypes), @($r.ObrIt, $RepGradItTypes))) {
        foreach ($row in $x[0].Rows) { $v = ($x[1] -contains ([string]$row['Kod']).Trim().ToUpper()); if ([bool]$row['Prikazi'] -ne $v) { $row['Prikazi'] = $v } }
    }
    Update-ORepObrCounts
    Set-Msg $r.RuStatus "Označeno kao u Pantheonovom ispisu: vrsta dokumenata $(@($r.ObrDt.Select('Prikazi = true')).Count), vrsta idenata $(@($r.ObrIt.Select('Prikazi = true')).Count)." 'muted' -NoToast
}
# jedan red = grad: naziv, objekti (dugme otvara spisak sa kvacicama), redoslijed, brisanje
function Update-ORepGradRows($r) {
    $host0 = $r.RuOGradRows; $host0.Children.Clear()
    $codes = New-Object System.Collections.ArrayList
    try { foreach ($row in (Get-ORepObjList $r.Conn).Rows) { $c = ([string]$row['Sifra']).Trim(); if ($c -and $codes -notcontains $c) { [void]$codes.Add($c) } } } catch { }
    $r.GradKnown = $codes.ToArray()
    foreach ($g in $r.Grad) { foreach ($o in $g.O) { if ($codes -notcontains $o) { [void]$codes.Add($o) } } }
    $ico = $r.Win.FindResource('IconFont')
    foreach ($g in $r.Grad) {
        $gr = New-Object System.Windows.Controls.Grid; $gr.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6)
        $con = ($r.RuOGradClr.IsChecked -eq $true); $gr.Tag = $g
        foreach ($cw in @($(if ($con) { 150 } else { 126 }), 0, 28, 28, 28)) {
            $cd = New-Object System.Windows.Controls.ColumnDefinition
            $cd.Width = $(if ($cw) { New-Object System.Windows.GridLength($cw) } else { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) })
            [void]$gr.ColumnDefinitions.Add($cd)
        }
        $tb = New-Object System.Windows.Controls.TextBox
        $tb.Text = $g.N; $tb.Height = 32; $tb.VerticalAlignment = 'Top'; $tb.Tag = $g; $tb.ToolTip = 'Naziv kolone u izvještaju'; $tb.MaxLength = 30
        $tb.Add_TextChanged({ param($s, $e) $s.Tag.N = $s.Text.Trim(); Update-ORepOLayPreview; Update-ORepGradHint $state.RepDlg })
        [void]$gr.Children.Add($tb); $g.Box = $tb
        if ($con) {                                                              # 4.13.0: boja grada; 4.14.0: klik otvara paletu
            $tb.Margin = New-Object System.Windows.Thickness(24, 0, 0, 0)
            $sw = New-Object System.Windows.Controls.Border
            $sw.Width = 18; $sw.Height = 18; $sw.CornerRadius = New-Object System.Windows.CornerRadius(5); $sw.HorizontalAlignment = 'Left'; $sw.VerticalAlignment = 'Top'; $sw.Margin = New-Object System.Windows.Thickness(0, 7, 0, 0)
            $sw.Background = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString((Get-ORepGradColor $r $g)))
            $sw.Cursor = [System.Windows.Input.Cursors]::Hand; $sw.ToolTip = 'Boja grada - klik otvara paletu'; $sw.Tag = $g
            $sw.Add_MouseLeftButtonUp({ param($s, $e) Show-ORepGradPalette $state.RepDlg $s.Tag $s })
            [void]$gr.Children.Add($sw)
        }
        $b = New-Object System.Windows.Controls.Button
        $b.Height = [double]::NaN; $b.MinHeight = 32; $b.Margin = New-Object System.Windows.Thickness(6, 0, 4, 0); $b.Padding = New-Object System.Windows.Thickness(8, 3, 8, 3); $b.HorizontalContentAlignment = 'Left'; $b.Tag = $g
        $t = New-Object System.Windows.Controls.TextBlock; $t.TextWrapping = 'Wrap'; $t.FontSize = 11.5; $b.Content = $t; $g.Txt = $t; $g.Btn = $b
        $b.Add_Click({ param($s, $e) $r = $state.RepDlg; $o = -not $s.Tag.Open; foreach ($x in $r.Grad) { $x.Open = $false }; $s.Tag.Open = $o; Update-ORepGradRows $r })
        [System.Windows.Controls.Grid]::SetColumn($b, 1); [void]$gr.Children.Add($b)
        $k = 2
        foreach ($a in @(@(0xE70E, 'Pomjeri kolonu lijevo', -1), @(0xE70D, 'Pomjeri kolonu desno', 1), @(0xE711, 'Ukloni grad', 0))) {
            $x = New-Object System.Windows.Controls.Button
            $x.Content = [string][char]$a[0]; $x.FontFamily = $ico; $x.FontSize = 10; $x.Height = 32; $x.MinHeight = 30; $x.MinWidth = 0; $x.Width = 26; $x.VerticalAlignment = 'Top'; $x.Padding = New-Object System.Windows.Thickness(0)
            $x.ToolTip = $a[1]; $x.Tag = @{ G = $g; D = [int]$a[2] }
            $x.Add_Click({ param($s, $e)
                $r = $state.RepDlg; $i = $r.Grad.IndexOf($s.Tag.G); if ($i -lt 0) { return }
                if ($s.Tag.D -eq 0) { $r.Grad.RemoveAt($i) }
                else { $j = $i + $s.Tag.D; if ($j -lt 0 -or $j -ge $r.Grad.Count) { return }; $r.Grad.RemoveAt($i); $r.Grad.Insert($j, $s.Tag.G) }
                Update-ORepGradRows $r })
            [System.Windows.Controls.Grid]::SetColumn($x, $k); [void]$gr.Children.Add($x); $k++
        }
        [void]$host0.Children.Add($gr)
        if ($g.Open) {
            $ug = New-Object System.Windows.Controls.Primitives.UniformGrid; $ug.Columns = 2; $ug.Margin = New-Object System.Windows.Thickness(10, 0, 0, 10)
            foreach ($c in $codes) {
                $cb = New-Object System.Windows.Controls.CheckBox
                $cb.Margin = New-Object System.Windows.Thickness(0, 3, 8, 3); $cb.FontSize = 12; $cb.IsChecked = ($g.O -contains $c); $cb.Tag = @{ G = $g; C = $c }
                $ow = @($r.Grad | Where-Object { $_ -ne $g -and $_.O -contains $c } | ForEach-Object { $_.N })
                $cb.Content = $c                                              # objekat koji je vec u drugom gradu je blazi
                if ($ow.Count) { $cb.Opacity = 0.55; $cb.ToolTip = "Sada je u: $($ow[0]). Kvačica ga prebacuje ovdje." }
                $cb.Add_Click({ param($s, $e)
                    $r = $state.RepDlg; $c = $s.Tag.C
                    foreach ($x in $r.Grad) { foreach ($q in @($x.O | Where-Object { $_ -eq $c })) { $x.O.Remove($q) } }
                    if ($s.IsChecked -eq $true) { [void]$s.Tag.G.O.Add($c); $s.Opacity = 1; $s.ToolTip = $null }
                    foreach ($x in $r.Grad) { Set-ORepGradText $x }
                    Update-ORepGradHint $r })
                [void]$ug.Children.Add($cb)
            }
            [void]$host0.Children.Add($ug)
        }
        Set-ORepGradText $g
    }
    Update-ORepGradHint $r
    Update-ORepOLayPreview
}
# 4.14.0: paleta za boju grada (klik na kvadratic). Sve boje nose bijeli tekst (kontrast najmanje 4,5) - zaglavlje u mejlu, PDF-u i Excelu
$RepGradPalette = @(
    '#2C70DC', '#177E92', '#158173', '#15853E', '#4E8014', '#8D6F17', '#AD5F1C', '#D53A22', '#DC2947', '#D5228B', '#B333DD', '#64748B',
    '#1E5ABA', '#136677', '#11695D', '#116C32', '#3F6811', '#725A12', '#8C4D16', '#AD2F1C', '#B61D37', '#AE1C71', '#951EBD', '#515E71',
    '#174691', '#0F505D', '#0D5249', '#0D5427', '#31510D', '#59460E', '#6D3C11', '#882516', '#8F172B', '#891659', '#751894', '#3F4958',
    '#103267', '#0A3942', '#093A34', '#093C1C', '#233909', '#3F320A', '#4E2B0C', '#611A0F', '#67101F', '#621040', '#54116B', '#2D343E')
function Get-ORepWhiteContrast([string]$hex) {
    $v = foreach ($i in 1, 3, 5) { $x = [Convert]::ToInt32($hex.Substring($i, 2), 16) / 255.0; if ($x -le 0.03928) { $x / 12.92 } else { [Math]::Pow(($x + 0.055) / 1.055, 2.4) } }
    return 1.05 / (0.2126 * $v[0] + 0.7152 * $v[1] + 0.0722 * $v[2] + 0.05)
}
# upisana boja: '' = neispravna; svijetla se potamni dok bijeli tekst ne bude citljiv
function ConvertTo-ORepGradHex([string]$t) {
    $t = $t.Trim().TrimStart('#').ToUpperInvariant()
    if ($t -match '^[0-9A-F]{3}$') { $t = -join ($t.ToCharArray() | ForEach-Object { "$_$_" }) }
    if ($t -notmatch '^[0-9A-F]{6}$') { return '' }
    $h = "#$t"
    for ($k = 0; $k -lt 60 -and (Get-ORepWhiteContrast $h) -lt 4.5; $k++) { $h = Get-TblMix $h '#000000' 0.04 }
    return $h
}
function Set-ORepGradColor($r, $g, [string]$hex) {
    if ($null -ne $r.GradPop) { $r.GradPop.IsOpen = $false; $r.GradPop = $null }
    $g.C = $hex
    Update-ORepGradRows $r
}
function Show-ORepGradPalette($r, $g, $at) {
    if ($null -ne $r.GradPop) { $r.GradPop.IsOpen = $false }
    $cur = Get-ORepGradColor $r $g; $used = @{}
    foreach ($o in $r.Grad) { if ($o -ne $g) { $c = Get-ORepGradColor $r $o; $used[$c] = $(if ($used[$c]) { "$($used[$c]), $($o.N)" } else { [string]$o.N }) } }
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.PlacementTarget = $at; $pop.Placement = 'Bottom'; $pop.StaysOpen = $false; $pop.AllowsTransparency = $true
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius(8); $bd.BorderThickness = New-Object System.Windows.Thickness(1); $bd.Padding = New-Object System.Windows.Thickness(12); $bd.Margin = New-Object System.Windows.Thickness(0, 4, 8, 8)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush'); $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Width = 324
    $lab = { param([string]$t, [double]$top, [string]$br) $x = New-Object System.Windows.Controls.TextBlock; $x.Text = $t; $x.FontSize = 11; $x.TextWrapping = 'Wrap'; $x.Margin = New-Object System.Windows.Thickness(3, $top, 0, 4); $x.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $br); return $x }
    [void]$sp.Children.Add((& $lab "Boja: $(if ($g.N) { $g.N } else { 'grad' })" 0 'TextBrush'))
    foreach ($set in @(@{ L = 'Osnovne'; C = $RepGradColors }, @{ L = 'Sve nijanse'; C = $RepGradPalette })) {
        [void]$sp.Children.Add((& $lab $set.L 6 'MutedBrush'))
        $ug = New-Object System.Windows.Controls.Primitives.UniformGrid; $ug.Columns = 12
        foreach ($c in $set.C) {
            $ring = New-Object System.Windows.Controls.Border; $ring.Padding = New-Object System.Windows.Thickness(2); $ring.CornerRadius = New-Object System.Windows.CornerRadius(7); $ring.BorderThickness = New-Object System.Windows.Thickness(2)
            if ($c -eq $cur) { $ring.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'TextBrush') } else { $ring.BorderBrush = [System.Windows.Media.Brushes]::Transparent }
            $sw = New-Object System.Windows.Controls.Border; $sw.Height = 19; $sw.CornerRadius = New-Object System.Windows.CornerRadius(4); $sw.Background = ConvertTo-ORepBrush $c; $sw.Cursor = [System.Windows.Input.Cursors]::Hand
            $sw.ToolTip = $(if ($used[$c]) { "$c  -  već ima: $($used[$c])" } else { $c }); $sw.Tag = @{ G = $g; C = $c }
            if ($used[$c]) { $d = New-Object System.Windows.Shapes.Ellipse; $d.Width = 6; $d.Height = 6; $d.Fill = [System.Windows.Media.Brushes]::White; $d.HorizontalAlignment = 'Center'; $d.VerticalAlignment = 'Center'; $sw.Child = $d }
            $sw.Add_MouseLeftButtonUp({ param($s, $e) $e.Handled = $true; Set-ORepGradColor $state.RepDlg $s.Tag.G $s.Tag.C })
            $ring.Child = $sw; [void]$ug.Children.Add($ring)
        }
        [void]$sp.Children.Add($ug)
    }
    if ($used.Count) { [void]$sp.Children.Add((& $lab 'Tačka: boju već ima drugi grad.' 4 'MutedBrush')) }
    $dp = New-Object System.Windows.Controls.DockPanel; $dp.Margin = New-Object System.Windows.Thickness(0, 8, 0, 0)
    $tb = New-Object System.Windows.Controls.TextBox; $tb.Text = $cur; $tb.Width = 96; $tb.Height = 32; $tb.MaxLength = 7; $tb.ToolTip = 'Svoja boja, npr. #1D4ED8 (svijetla se potamni da bijeli naslov bude čitljiv)'
    $ok = New-Object System.Windows.Controls.Button; $ok.Content = 'Primijeni'; $ok.Height = 32; $ok.Margin = New-Object System.Windows.Thickness(6, 0, 0, 0); $ok.Tag = @{ G = $g; T = $tb }
    $au = New-Object System.Windows.Controls.Button; $au.Content = 'Automatska'; $au.Height = 32; $au.HorizontalAlignment = 'Right'; $au.Tag = $g; $au.ToolTip = 'Boja po redoslijedu grada'
    $ok.Add_Click({ param($s, $e) $h = ConvertTo-ORepGradHex $s.Tag.T.Text; if ($h) { Set-ORepGradColor $state.RepDlg $s.Tag.G $h } else { $s.Tag.T.SelectAll(); [void]$s.Tag.T.Focus() } })
    $tb.Tag = $ok
    $tb.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; $s.Tag.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) } })
    $au.Add_Click({ param($s, $e) Set-ORepGradColor $state.RepDlg $s.Tag '' })
    [void]$dp.Children.Add($tb); [void]$dp.Children.Add($ok); [void]$dp.Children.Add($au)
    [void]$sp.Children.Add($dp); $bd.Child = $sp; $pop.Child = $bd
    [void]$at.Parent.Children.Add($pop)                                          # u stablu prozora: boje teme
    $r.GradPop = $pop; $pop.IsOpen = $true
}
# ---------- 4.14.0: mejl bez priloga (acParametri.prilog = false) i stil tabele u mejlu (mejlTabela) - server 1.46.0 ----------
$RepMailNeed = [version]'1.46.0'
$RepMailStyles = @(
    @{ Key = 'KLASICNA'; Label = 'Klasična' }, @{ Key = 'LINIJE'; Label = 'Linije' }, @{ Key = 'ZEBRA'; Label = 'Zebra' }, @{ Key = 'MREZA'; Label = 'Mreža' },
    @{ Key = 'TAMNO'; Label = 'Tamno zaglavlje' }, @{ Key = 'ZBIJENA'; Label = 'Zbijena' }, @{ Key = 'REDOVI'; Label = 'Grad u redu, sa udjelom'; Grad = $true }, @{ Key = 'KARTICE'; Label = 'Kartica po gradu'; Grad = $true })
$RepMailMax = @(25, 50, 100, 200, 500)
function Test-ORepNoAtt($r) { if ($null -eq $r) { return $false }; if ($r.Tip -eq 'PRATI') { return ($null -ne $r.RuWFmtNone -and $r.RuWFmtNone.IsChecked -eq $true) }; return ($null -ne $r.RuFmtNone -and $r.RuFmtNone.IsChecked -eq $true) }
function Get-ORepMailStyle($r) { $k = [string]$r.MailStil; $s = @($RepMailStyles | Where-Object { $_.Key -eq $k }); if ($s.Count -eq 0 -or ($s[0].Grad -and -not (Test-ORepGrad $r))) { return 'KLASICNA' }; return $k }
function Initialize-ORepMail($r, [string]$json) {
    if ($null -eq $r.RuMailPanel) { return }
    $p = $null; if ($json) { try { $p = $json | ConvertFrom-Json } catch { $p = $null } }
    $r.MailStil = 'KLASICNA'; $mx = 100
    if ($null -ne $p -and $null -ne $p.mejlTabela) { if ($p.mejlTabela.stil) { $r.MailStil = [string]$p.mejlTabela.stil }; if ($p.mejlTabela.redova) { $mx = [int]$p.mejlTabela.redova } }
    foreach ($n in $RepMailMax) { [void]$r.RuMailMax.Items.Add("$n") }
    if ($RepMailMax -notcontains $mx) { [void]$r.RuMailMax.Items.Add("$mx") }
    $r.RuMailMax.SelectedItem = "$mx"
    $hp = $(if ($r.Tip -eq 'PRATI') { $r.RuWFmtHint } else { $r.RuFmtHint })
    $r.RuMailPanel.Parent.Children.Remove($r.RuMailPanel); $hp.Parent.Children.Insert($hp.Parent.Children.IndexOf($hp) + 1, $r.RuMailPanel)
    if ($null -ne $p -and $p.prilog -eq $false) { if ($r.Tip -eq 'PRATI') { $r.RuWFmtNone.IsChecked = $true } else { $r.RuFmtNone.IsChecked = $true } }
    $r.MailOn = $true
    if ($r.Tip -eq 'PRATI') { Update-ORepWatchState } else { Update-ORepFormatState }
    Update-ORepFileName
}
# umanjen prikaz stila (primjer podataka) u bojama gradova / temi tabele
function New-ORepMailThumb($r, [string]$k) {
    $grad = Test-ORepGrad $r; $clr = ($grad -and $r.RuOGradClr.IsChecked -eq $true)
    $tl = Get-ORepTblLook $r; $acc = $(if ($null -ne $tl) { [string]$tl.Base } else { [string](Get-ORepAccent $r) })
    $hBg = ''; $hFg = '#FFFFFF'; if ($null -ne $tl -and $tl.HeadBg) { $hBg = [string]$tl.HeadBg; $hFg = [string]$tl.HeadFg }
    $box = New-Object System.Windows.Controls.Border; $box.Background = [System.Windows.Media.Brushes]::White; $box.Padding = New-Object System.Windows.Thickness(6); $box.Height = 84; $box.CornerRadius = New-Object System.Windows.CornerRadius(5); $box.ClipToBounds = $true
    $cell = { param([string]$t, [string]$bg, [string]$fg, [bool]$bold, [string]$al, $line, [string]$lc)
        $b = New-Object System.Windows.Controls.Border; $x = New-Object System.Windows.Controls.TextBlock; $x.Text = $t; $x.FontSize = $(if ($k -eq 'ZBIJENA') { 6.5 } else { 8 }); $x.Foreground = ConvertTo-ORepBrush $fg; $x.TextAlignment = $al; $x.VerticalAlignment = 'Center'; $x.TextTrimming = 'CharacterEllipsis'
        if ($bold) { $x.FontWeight = 'Bold' }
        $b.Padding = New-Object System.Windows.Thickness(3, 0, 3, 0); if ($bg) { $b.Background = ConvertTo-ORepBrush $bg }
        if ($line) { $b.BorderThickness = New-Object System.Windows.Thickness($line[0], $line[1], $line[2], $line[3]); $b.BorderBrush = ConvertTo-ORepBrush $lc }
        $b.Child = $x; return $b }
    $gn = @('Bar', 'Budva'); $gc = @('', '')
    if ($grad) { $q = @($r.Grad | Select-Object -First 3); $gn = @($q | ForEach-Object { if ($_.N) { $_.N } else { '?' } }); $gc = @($q | ForEach-Object { if ($clr) { Get-ORepGradColor $r $_ } else { '' } }); while ($gn.Count -lt 2) { $gn += '?'; $gc += '' } }
    $g = New-Object System.Windows.Controls.Grid
    $grid = { param([int]$rows, $w) for ($i = 0; $i -lt $rows; $i++) { $g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
        foreach ($x in $w) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = New-Object System.Windows.GridLength($x, [System.Windows.GridUnitType]::Star); $g.ColumnDefinitions.Add($cd) } }
    $put = { param($e, [int]$ro, [int]$co, [int]$sp = 1) [System.Windows.Controls.Grid]::SetRow($e, $ro); [System.Windows.Controls.Grid]::SetColumn($e, $co); [System.Windows.Controls.Grid]::SetColumnSpan($e, $sp); [void]$g.Children.Add($e) }
    if ($k -eq 'REDOVI') {
        $gn = @($gn[0..1]); & $grid 4 @(1.3, 1.1, 0.8, 1.2)
        $i = 0; foreach ($h in @('Grad', 'Iznos', 'Udio', '')) { & $put (& $cell $h '#334155' '#FFFFFF' $true $(if ($i) { 'Right' } else { 'Left' }) $null '') 0 $i; $i++ }
        $am = @('1.250,40', '731,15'); $sh = @('63 %', '37 %'); $fr = @(1.0, 0.58)
        for ($a = 0; $a -lt 2; $a++) {
            $x = $(if ($gc[$a]) { $gc[$a] } else { $acc })
            & $put (& $cell $gn[$a] '' $x $true 'Left' @(3, 0, 0, 0) $x) ($a + 1) 0; & $put (& $cell $am[$a] '' '#222222' $false 'Right' $null '') ($a + 1) 1; & $put (& $cell $sh[$a] '' '#666666' $false 'Right' $null '') ($a + 1) 2
            $bar = New-Object System.Windows.Controls.Border; $bar.Height = 7; $bar.Width = 34 * $fr[$a]; $bar.HorizontalAlignment = 'Left'; $bar.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0); $bar.Background = ConvertTo-ORepBrush $x; & $put $bar ($a + 1) 3
        }
        & $put (& $cell 'UKUPNO' '#CBD5E1' '#222222' $true 'Left' @(3, 0, 0, 0) '#334155') 3 0; & $put (& $cell '1.981,55' '#CBD5E1' '#222222' $true 'Right' $null '') 3 1; & $put (& $cell '' '#CBD5E1' '#222222' $false 'Left' $null '') 3 2 2
    } elseif ($k -eq 'KARTICE') {
        & $grid 5 @($gn | ForEach-Object { 1.0 }); $am = @('1.250,40', '731,15', '656,22')
        for ($a = 0; $a -lt $gn.Count; $a++) {
            $x = $(if ($gc[$a]) { $gc[$a] } else { $acc })
            $c1 = New-Object System.Windows.Controls.Border; $c1.Margin = New-Object System.Windows.Thickness(0, 0, $(if ($a -lt $gn.Count - 1) { 4 } else { 0 }), 4); $c1.Background = ConvertTo-ORepBrush (Get-TblMix $x '#FFFFFF' 0.78); $c1.BorderThickness = New-Object System.Windows.Thickness(3, 0, 0, 0); $c1.BorderBrush = ConvertTo-ORepBrush $x
            $s = New-Object System.Windows.Controls.StackPanel; $s.VerticalAlignment = 'Center'
            [void]$s.Children.Add((& $cell $gn[$a] '' $x $true 'Left' $null '')); [void]$s.Children.Add((& $cell $am[$a] '' '#1F2937' $true 'Left' $null '')); $c1.Child = $s
            [System.Windows.Controls.Grid]::SetRowSpan($c1, 4); & $put $c1 0 $a
        }
        & $put (& $cell 'UKUPNO' '#1F2937' '#FFFFFF' $true 'Left' $null '') 4 0 $gn.Count
    } else {
        $gn = @($gn[0..1]); $hd = $(if ($grad) { @('Datum') + $gn + @('Ukupno') } else { @('Šifra', 'Naziv', 'Količina', 'Iznos') }); $hx = @('', $gc[0], $gc[1], ''); if (-not $grad) { $hx = @('', '', '', '') }
        $dat = $(if ($grad) { @(@('27.12.', '1.250', '731', '1.981'), @('28.12.', '656', '940', '1.596'), @('UKUPNO', '1.906', '1.671', '3.577')) } else { @(@('410221', 'Artikal A', '2', '24,50'), @('410222', 'Artikal B', '1', '9,90'), @('UKUPNO', '', '3', '34,40')) })
        & $grid 4 @(1.15, 1.0, 1.0, 1.0); if ($k -eq 'ZBIJENA') { $g.Height = 46; $g.VerticalAlignment = 'Top' }
        $al = { param($c) if ($c -eq 0 -or ($c -eq 1 -and -not $grad)) { 'Left' } else { 'Right' } }
        for ($c = 0; $c -lt 4; $c++) {
            $x = $hx[$c]; $bg = ''; $fg = '#FFFFFF'; $ln = $null; $lc = ''
            switch ($k) {
                'LINIJE' { $fg = $(if ($x) { $x } else { Get-TblMix $acc '#000000' 0.35 }); $ln = @(0, 0, 0, 2); $lc = $(if ($x) { $x } else { $acc }) }
                'MREZA' { $y = $(if ($x) { $x } else { $acc }); $bg = Get-TblMix $y '#FFFFFF' 0.78; $fg = Get-TblMix $y '#000000' 0.4; $ln = @($(if ($c) { 0 } else { 1 }), 1, 1, 1); $lc = '#94A3B8' }
                'TAMNO' { $bg = '#1F2937'; if ($x) { $ln = @(0, 3, 0, 0); $lc = $x } }
                'ZEBRA' { $bg = $(if ($x) { $x } elseif ($hBg) { $hBg } else { $acc }); if (-not $x) { $fg = $hFg } }
                default { $bg = $(if ($x) { $x } elseif ($hBg) { $hBg } elseif ($clr) { '#334155' } else { '#E4E4E4' }); $fg = $(if ($x) { '#FFFFFF' } elseif ($hBg) { $hFg } elseif ($clr) { '#FFFFFF' } else { '#222222' }) }
            }
            & $put (& $cell $hd[$c] $bg $fg $true (& $al $c) $ln $lc) 0 $c
            for ($a = 0; $a -lt 3; $a++) {
                $sum = ($a -eq 2); $bg = ''; $fg = '#222222'; $ln = @(0, 0, 0, 1); $lc = '#E5E7EB'
                switch ($k) {
                    'KLASICNA' { $ln = @($(if ($c) { 0 } else { 1 }), 0, 1, 1); $lc = '#D9D9D9'; $bg = $(if ($x) { Get-TblMix $x '#FFFFFF' $(if ($sum) { 0.55 } else { 0.78 }) } elseif ($sum) { '#CBD5E1' } else { '' }) }
                    'LINIJE' { if ($a -eq 1) { $lc = $acc } elseif ($sum) { $ln = $null } }
                    'ZEBRA' { $ln = $null; $bg = $(if ($sum) { Get-TblMix $(if ($x) { $x } else { $acc }) '#FFFFFF' 0.55 } elseif ($a -eq 1) { Get-TblMix $acc '#FFFFFF' 0.84 } else { '' }) }
                    'MREZA' { if ($sum) { $bg = $(if ($x) { Get-TblMix $x '#FFFFFF' 0.55 } else { '#CBD5E1' }) }; $ln = @($(if ($c) { 0 } else { 1 }), 0, 1, $(if ($a -eq 1) { 2 } else { 1 })); $lc = '#94A3B8' }
                    'TAMNO' { if ($sum) { $bg = '#1F2937'; $fg = '#FFFFFF'; $ln = $null } }
                    'ZBIJENA' { if ($sum) { $bg = $(if ($x) { Get-TblMix $x '#FFFFFF' 0.55 } else { '#CBD5E1' }) } elseif ($a -eq 1) { $bg = '#E8EDF3' } }
                }
                & $put (& $cell $dat[$a][$c] $bg $fg ($sum -or ($grad -and $c -eq 3)) (& $al $c) $ln $lc) ($a + 1) $c
            }
        }
    }
    $box.Child = $g
    return $box
}
function Update-ORepMail($r) {
    if ($null -eq $r -or $null -eq $r.MailOn -or $null -eq $r.RuMailPanel) { return }
    $no = Test-ORepNoAtt $r; $grad = Test-ORepGrad $r
    Show-Visible $r.RuMailPanel ($no -or $grad)
    if (-not ($no -or $grad)) { return }
    $sel = Get-ORepMailStyle $r
    $r.RuMailStyles.Children.Clear()
    foreach ($s in $RepMailStyles) {
        if ($s.Grad -and -not $grad) { continue }
        $o = New-Object System.Windows.Controls.Border; $o.CornerRadius = New-Object System.Windows.CornerRadius(8); $o.BorderThickness = New-Object System.Windows.Thickness(2); $o.Padding = New-Object System.Windows.Thickness(4); $o.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8); $o.Cursor = [System.Windows.Input.Cursors]::Hand
        $o.Background = [System.Windows.Media.Brushes]::Transparent; $o.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $(if ($s.Key -eq $sel) { 'AccentBrush' } else { 'CardStrokeBrush' }))
        $sp = New-Object System.Windows.Controls.StackPanel; [void]$sp.Children.Add((New-ORepMailThumb $r $s.Key))
        $t = New-Object System.Windows.Controls.TextBlock; $t.Text = $s.Label; $t.FontSize = 11; $t.Margin = New-Object System.Windows.Thickness(2, 5, 0, 1); $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush'); if ($s.Key -eq $sel) { $t.FontWeight = 'SemiBold' }
        [void]$sp.Children.Add($t); $o.Child = $sp; $o.Tag = $s.Key
        $o.Add_MouseLeftButtonUp({ param($x, $e) $q = $state.RepDlg; $q.MailStil = [string]$x.Tag; Update-ORepMail $q })
        [void]$r.RuMailStyles.Children.Add($o)
    }
    Show-Visible $r.RuMailMaxRow $no
    $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepMailNeed)
    $h = $(if ($no -and $grad) { 'Mejl ima tabelu po gradovima' + $(if ($RepGradDocWhere[[Math]::Max(0, $r.RuOGradDocs.SelectedIndex)].Key) { ' i ispod nje spisak računa' } else { '' }) + ', bez fajla.' }
           elseif ($no) { 'Tabela je u tekstu mejla, bez fajla. Slike artikala se ne prikazuju, a red UKUPNO je uvijek na kraju.' }
           else { 'Izgled tabele u tekstu mejla; prilog ima svoj izgled.' })
    if ($old) { $h += "  Pažnja: ovo pravi Posalji-Izvjestaje.ps1 $RepMailNeed - na serveru je $($state.RepSrvVer)" + $(if ($no) { ' (do zamjene stiže prilog).' } else { ' (do zamjene stiže klasična tabela).' }) }
    $r.RuMailInfo.Text = $h
    $r.RuMailInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($old) { 'WarnBrush' } else { 'MutedBrush' }))
}
function Get-ORepMailParams($r) {
    $o = [ordered]@{}
    if ($null -eq $r.MailOn) { return $o }
    $no = Test-ORepNoAtt $r; if ($no) { $o['prilog'] = $false }
    if (-not $no -and -not (Test-ORepGrad $r)) { return $o }
    $m = [ordered]@{}; $k = Get-ORepMailStyle $r; if ($k -ne 'KLASICNA') { $m['stil'] = $k }
    if ($no) { $n = [int]$r.RuMailMax.SelectedItem; if ($n -ne 100) { $m['redova'] = $n } }
    if ($m.Count) { $o['mejlTabela'] = $m }
    return $o
}
function Set-ORepGradText($g) {
    $g.Txt.Text = $(if ($g.O.Count) { $g.O -join ', ' } else { 'Izaberi objekte...' })
    $g.Btn.ToolTip = $(if ($g.O.Count) { ($g.O -join ', ') + "`r`nKlik: izbor objekata" } else { 'Klik: izbor objekata' })
}
function Get-ORepGradErr($r) {
    if ($r.Grad.Count -eq 0) { return 'Dodaj bar jedan grad.' }
    $seen = @{}
    foreach ($g in $r.Grad) {
        if (-not $g.N) { return 'Upiši naziv za svaki grad.' }
        if ($seen.ContainsKey($g.N)) { return "Grad '$($g.N)' je upisan dva puta." }
        $seen[$g.N] = 1
        if ($g.O.Count -eq 0) { return "Grad '$($g.N)' nema nijedan objekat." }
    }
    return ''
}
function Update-ORepGradHint($r) {
    if ($null -eq $r -or $null -eq $r.RuOGradHint) { return }
    $err = Get-ORepGradErr $r; $bad = $false
    if ($err) { $t = $err; $bad = $true }
    else {
        $all = @($r.Grad | ForEach-Object { $_.O } | ForEach-Object { $_ })
        $t = "Gradova: $($r.Grad.Count), objekata: $($all.Count). Računaju se samo ovi objekti."
        $mis = @($all | Where-Object { $r.GradKnown -notcontains $_ })
        if ($r.GradKnown.Count -gt 0 -and $mis.Count -gt 0) { $t += " Nema u šifarniku objekata: $($mis -join ', ') - provjeri naziv."; $bad = $true }
    }
    $r.RuOGradHint.Text = $t
    $r.RuOGradHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($bad) { 'WarnBrush' } else { 'MutedBrush' }))
}
# kartice koje vaze samo za raspored sa stavkama, odnosno samo za gradove
function Update-ORepGradUi($r) {
    $on = Test-ORepGrad $r
    Show-Visible $r.RuOGradCard $on; Show-Visible $r.RuObrObjGrad $on
    Show-Visible $r.RuObrObjHost (-not $on)
    $cc = $r.Win.FindName('RuOColsCard'); if ($null -ne $cc) { Show-Visible $cc (-not $on) }
}
# prvi izbor rasporeda u pravilu: vrste kao u Pantheonovom ispisu (samo ako su jos podrazumijevane) i bez zarade
function Start-ORepGrad($r) {
    if ($r.GradSaved -or -not (Test-ORepGrad $r)) { return }
    $r.GradSaved = $true
    if ($null -ne $r.RuZarada -and $r.RuZarada.IsChecked -eq $true) { $r.RuZarada.IsChecked = $false; Update-ORepKpiState }
    if ($null -ne $r.ObrDt -and (Test-ORepSameSet @($r.ObrDt.Select('Prikazi = true') | ForEach-Object { [string]$_['Kod'] }) @($r.ObrDt.Rows | ForEach-Object { ([string]$_['Kod']).Trim() } | Where-Object { (Get-ORepDefaultDocTypes 'OBRACUN') -contains $_ })) -and
        @($r.ObrIt.Select('Prikazi = true')).Count -eq 0) { Set-ORepGradPreset $r }
}
function Initialize-ORepObrLayout($r, $raw) {
    foreach ($l in $RepObrLayouts) { [void]$r.RuOLayLayout.Items.Add($l.Label) }
    $iz = $(if ($null -ne $raw) { [string]$raw.izgled } else { '' })
    $r.RuOLayLayout.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]@($RepObrLayouts | ForEach-Object { $_.Key }), $iz))
    Initialize-ORepGrad $r $raw                                              # 4.10.0
    $r.RuOLayLayout.Add_SelectionChanged({ Update-ORepGradUi $state.RepDlg; Start-ORepGrad $state.RepDlg; Update-ORepOLayPreview })
    Update-ORepGradUi $r
    foreach ($cb in @($r.RuObrAna, $r.RuObrSum)) { $cb.Add_Click({ Update-ORepOLayPreview }) }
    Update-ORepOLayPreview
}
function Update-ORepOLayPreview {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuOLayPreview -or $r.Tip -ne 'OBRACUN' -or $r.RuOLayLayout.Items.Count -eq 0) { return }
    $li = [Math]::Max(0, $r.RuOLayLayout.SelectedIndex)
    $c = $RepPrevCulture
    $it = { param([string]$br, [string]$id, [decimal]$q, [decimal]$v) [string[]]@($br, '05.11.2026', $id, 'Artikal ' + $id.Substring(4), $q.ToString('N3', $c), $v.ToString('N2', $c), ($v * 1.21).ToString('N2', $c)) }
    $g1 = @((& $it '3000-0001' '410221' 2 24.5), (& $it '3000-0001' '410222' 1 9.9), (& $it '3000-0002' '410230' 3 31.2))
    $g2 = @((& $it '3100-0014' '410301' 10 120.0), (& $it '3100-0015' '410302' 4 52.8))
    $sub = { param([decimal]$q, [decimal]$v, [string]$lbl) [string[]]@('', '', '', $lbl, $q.ToString('N3', $c), $v.ToString('N2', $c), ($v * 1.21).ToString('N2', $c)) }
    $spec = @{ Heads = @('Broj', 'Datum', 'Ident', 'Naziv', 'Količina', 'Bez PDV', 'Sa PDV'); W = @(1.2, 1.0, 0.9, 1.4, 0.9, 1.0, 1.0); Sheet = 'Obracun' }
    $spec.Extra = @($(if ($r.RuObrSum.IsChecked -eq $true) { 'Sumarno' }), $(if ($r.RuObrAna.IsChecked -eq $true) { 'Analitika' }))
    $tot = (& $sub 20 238.4 'UKUPNO')
    switch ($RepObrLayouts[$li].Key) {
        'GRADOVI' {                                                          # 4.10.0
            $ga = @($r.Grad | ForEach-Object { if ($_.N) { $_.N } else { '?' } }); $gn = @($ga | Select-Object -First 4); $rk = $RepGradRows[[Math]::Max(0, $r.RuOGradRow.SelectedIndex)].Key
            $first = $(switch ($rk) { 'dani' { 'Datum' } 'vrsta' { 'Vrsta dokumenta' } 'klas' { 'Klasifikacija' } 'artikal' { 'Artikal' } default { $RepGradVals[[Math]::Max(0, $r.RuOGradVal.SelectedIndex)].Label } })
            $spec.Heads = [string[]](@($first) + $gn + @('Ukupno')); $spec.W = @(@(1.3) + @($gn | ForEach-Object { 1.0 }) + @(1.15)); $spec.Sheet = 'Po gradovima'
            $lbl = $(switch ($rk) { 'dani' { @('04.11.2026', '05.11.2026') } 'vrsta' { @('3002 ...', '3121 ...') } 'klas' { @('P01', 'P02') } 'artikal' { @('410221 ...', '410222 ...') } default { @() } })
            $gcl = $null; if ($r.RuOGradClr.IsChecked -eq $true) { $gcl = @(@('') + @($r.Grad | Select-Object -First 4 | ForEach-Object { Get-ORepGradColor $r $_ }) + @('')) }
            $sum = New-Object 'decimal[]' $gn.Count; $rws = New-Object System.Collections.ArrayList
            for ($a = 0; $a -lt [Math]::Max(1, $lbl.Count); $a++) {
                $v = @(for ($q = 0; $q -lt $gn.Count; $q++) { [decimal](1250.4 + 731.15 * (($q * 3 + $a) % 5)) })
                for ($q = 0; $q -lt $gn.Count; $q++) { $sum[$q] += $v[$q] }
                if ($lbl.Count) { [void]$rws.Add([string[]](@($lbl[$a]) + @($v | ForEach-Object { $_.ToString('N2', $c) }) + @(($v | Measure-Object -Sum).Sum.ToString('N2', $c)))) }
            }
            $spec.Rows = $rws.ToArray(); $spec.Mode = 'PLAIN'
            $spec.Total = [string[]](@('UKUPNO') + @($sum | ForEach-Object { $_.ToString('N2', $c) }) + @(($sum | Measure-Object -Sum).Sum.ToString('N2', $c)))
            $spec.ColHex = $gcl
            if ($ga.Count -gt 4) {                                            # pregled je uzak: prva 4 grada, pa ...
                $ins = { param($v, $z) $q = [Collections.Generic.List[string]]::new([string[]]$v); $q.Insert($q.Count - 1, $z); return , $q.ToArray() }
                $spec.Heads = & $ins $spec.Heads '…'; $spec.Total = & $ins $spec.Total '…'; $spec.Rows = @($spec.Rows | ForEach-Object { , (& $ins $_ '…') }); $spec.W = @(1.3, 1.0, 1.0, 1.0, 1.0, 0.35, 1.15)
                if ($null -ne $gcl) { $spec.ColHex = @($gcl[0..4] + @('', '')) }
            }
            $h = 'Svaki grad je kolona sa zbirom svojih objekata; ista tabela je i u tekstu mejla.'
        }
        'OBICNA' {
            $spec.Heads = @('Vrsta', 'Broj', 'Ident', 'Naziv', 'Količina', 'Bez PDV', 'Sa PDV')
            $spec.Rows = @(@($g1 + $g2) | ForEach-Object { , [string[]]@($_[0].Substring(0, 4), $_[0], $_[2], $_[3], $_[4], $_[5], $_[6]) })
            $spec.Mode = 'PLAIN'; $spec.Total = [string[]]@('UKUPNO', '', '', '', '20,000', '238,40', '288,46')
            $h = 'Sve stavke u jednoj tabeli (sa kolonom Vrsta dokumenta, filter po koloni), na kraju UKUPNO.'
        }
        'KARTICE' {
            $spec.Mode = 'KARTICE'; $spec.SumTab = 'Ukupno'
            $spec.Groups = @(@{ Name = '3000 Maloprodaja'; Rows = $g1; Sub = (& $sub 6 65.6 'UKUPNO') }, @{ Name = '3100 Veleprodaja'; Rows = $g2; Sub = $null })
            $h = 'Svaka vrsta dokumenta na svom listu (kartici) sa redom UKUPNO; list Ukupno ima zbir po vrstama.'
        }
        'BOJE' {
            $spec.Mode = 'GRUPE'; $spec.Total = $tot
            $spec.Groups = @(@{ Name = '3000'; Title = 'Vrsta dokumenta: 3000 - Maloprodaja'; Rows = $g1; Sub = (& $sub 6 65.6 'UKUPNO vrsta dokumenta') },
                             @{ Name = '3100'; Title = 'Vrsta dokumenta: 3100 - Veleprodaja'; Rows = $g2; Sub = (& $sub 14 172.8 'UKUPNO vrsta dokumenta') })
            $h = 'Svaka vrsta dokumenta svojom bojom, sa naslovnim redom i UKUPNO vrste; na kraju UKUPNO.'
        }
        default {
            $spec.Mode = 'BANDS'; $spec.Total = $tot
            $spec.Groups = @(@{ Title = 'Vrsta dokumenta: 3000 - Maloprodaja'; Rows = $g1; Sub = (& $sub 6 65.6 'UKUPNO vrsta dokumenta') },
                             @{ Title = 'Vrsta dokumenta: 3100 - Veleprodaja'; Rows = $g2; Sub = (& $sub 14 172.8 'UKUPNO vrsta dokumenta') })
            $h = 'Kao Pantheonov ispis 164: naslov vrste dokumenta, stavke, UKUPNO vrsta dokumenta i prazan red; na kraju UKUPNO.'
        }
    }
    $spec.Note = $(if (Test-ORepGrad $r) { "Pregled sa primjerom podataka - u dokumentu su svi gradovi ($(@($r.Grad).Count)) iz kartice Gradovi." } else { 'Pregled sa primjerom podataka (skraćene kolone) - kolone se biraju u kartici Kolone u dokumentu.' })
    if ((Get-ORepPrevMode $r) -eq 'PDF') { Show-ORepPdfPreview $r.RuOLayPreview $spec (Get-ORepAccent $r) (Get-ORepPdfLand $r) $r.RuName.Text (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r) }      # 3.61.0
    else { Show-OXlsxPreview $r.RuOLayPreview $spec (Get-ORepTblLook $r) -Firm (Get-ORepFirmNum $r) }
    if ($li -gt 0 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.19.0') { $h += " Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - ovaj izgled pravi 1.19.0 (do zamjene stiže izgled kao ispis 164)." }
    $r.RuOLayHint.Text = $h
    Update-ORepGradDocPrev $r                                                # 4.12.0: ista tema i format
}

# Primjer naziva Excel fajla (isto pravilo kao u Posalji-Izvjestaje.ps1)
function Get-ORepSafeName([string]$s) { return ($s -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_').Trim('_') }
function Update-ORepFileName {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuFileName) { return }
    $pre = Get-ORepSafeName $r.RuPrefix.Text
    if (-not $pre) { $pre = 'Zalihe' }
    $nm = ($r.RuName.Text -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_')
    if (-not $nm) { $nm = 'Naziv' }
    $base = "$($pre)_$($nm)_$((Get-Date).ToString('yyyy-MM-dd_HHmm'))"
    $r.RuFileName.Text = "Fajl u prilogu: $base.xlsx"
    $ff = $(if ($r.Tip -eq 'PRATI' -and $null -ne $r.RuWFmtPdf) { Get-ORepWatchFormat $r } elseif ($null -ne $r.RuFmtPdf -and $null -ne $r.FmtOn) { Get-ORepFormat $r } else { 'XLSX' })      # 3.58.0 / 3.60.0
    if (Test-ORepNoAtt $r) { $ff = 'BEZ' }
    $r.RuFileName.Text = $(switch ($ff) { 'BEZ' { 'Bez priloga: tabela je u tekstu mejla.' } 'XLSX' { "Fajl u prilogu: $base.xlsx" } 'OBA' { "Fajlovi u prilogu: $base.pdf i $base.xlsx" } default { "Fajl u prilogu: $base.pdf" } })
    if ($null -ne $r.RuSubjectPreview -and $null -ne $r.RuSubject) {
        $per = ''
        if ($r.Tip -and @('ZALIHE', 'PRATI') -notcontains $r.Tip) {
            $dp = $(if ($r.Tip -eq 'OBRACUN') { Get-ORepDlgPeriod $r.RuObrPeriod $r.TxtFromRuObr $r.TxtToRuObr }
                    elseif ($r.Tip -eq 'SQL') { Get-ORepDlgPeriod $r.RuSqlPeriod $r.TxtFromRuSql $r.TxtToRuSql }
                    else { Get-ORepDlgPeriod $r.RuPeriod $r.TxtFromRu $r.TxtToRu })
            if ($null -ne $dp.Per) { $per = "$(Get-ORepPeriodName $r $dp.Key) ($($dp.Per[0].ToString('dd.MM.yyyy')) - $($dp.Per[1].AddDays(-1).ToString('dd.MM.yyyy')))" }
        }
        $r.RuSubjectPreview.Text = 'Naslov mejla: ' + (Format-ORepSubject $r.RuSubject.Text $r.SubjectDefault $pre $r.RuName.Text.Trim() (Get-Date) $per)
    }
}
# isto kao Format-Subject u Posalji-Izvjestaje.ps1
function Format-ORepSubject([string]$tpl, [string]$def, [string]$prefix, [string]$naziv, [datetime]$now, [string]$period) {
    if (-not $tpl.Trim()) { $tpl = $def }
    $res = $tpl
    foreach ($kv in @(@('{prefiks}', ($prefix -replace '_', ' ')), @('{naziv}', $naziv), @('{datum}', $now.ToString('dd.MM.yyyy')),
                      @('{vrijeme}', $now.ToString('HH:mm')), @('{period}', $period))) {
        $res = [regex]::Replace($res, [regex]::Escape($kv[0]), $kv[1].Replace('$', '$$'), 'IgnoreCase')
    }
    $res = ($res -replace '\s+', ' ' -replace '(\s*-\s*)+$', '').Trim()
    return $(if ($res) { $res } else { $naziv })
}

# Period iz prozora: izbor + (Opciono) polja od / do -> @{ Key; Od; Do; Per = @(od, do bez tog dana) ili $null; Err }
function Get-ORepDlgPeriod($combo, $tbFrom, $tbTo) {
    $pk = @($RepPeriods.Keys)[[Math]::Max(0, $combo.SelectedIndex)]
    $res = @{ Key = $pk; Od = $null; Do = $null; Per = $null; Err = '' }
    if ($pk -eq 'OPCIONO') {
        $x1 = ConvertTo-ODate $tbFrom.Text; $x2 = ConvertTo-ODate $tbTo.Text
        if (-not $x1.Ok -or -not $x2.Ok -or $null -eq $x1.Value -or $null -eq $x2.Value) { $res.Err = 'Upiši datum od i datum do (npr. 01.11.2026).'; return $res }
        if ([datetime]$x2.Value -lt [datetime]$x1.Value) { $res.Err = 'Datum do je prije datuma od.'; return $res }
        $res.Od = ([datetime]$x1.Value).Date; $res.Do = ([datetime]$x2.Value).Date
    }
    $res.Per = Get-ORepPeriod $pk (Get-Date) $res.Od $res.Do (Test-ORepNoSun $state.RepDlg)
    return $res
}
# Opciono: polja od / do vidljiva; prazna se popune ovim mjesecem
function Show-ORepPeriodDates($combo, $panel, $tbFrom, $tbTo) {
    $on = (@($RepPeriods.Keys)[[Math]::Max(0, $combo.SelectedIndex)] -eq 'OPCIONO')
    Show-Visible $panel $on
    if ($on -and -not $tbFrom.Text.Trim() -and -not $tbTo.Text.Trim()) {
        $d = (Get-Date).Date
        $tbFrom.Text = (New-Object DateTime($d.Year, $d.Month, 1)).ToString('dd.MM.yyyy'); $tbTo.Text = $d.ToString('dd.MM.yyyy')
    }
}
function Format-ORepDlgPeriodInfo($dp) {
    if ($dp.Err) { return $dp.Err }
    $r = $state.RepDlg; $ns = ''
    if (Test-ORepNoSun $r) {                                                   # 4.15.0
        $ns = $(if ($dp.Key -eq 'JUCE') { '. Ponedjeljkom se šalje subota.' }
                elseif ($r.Tip -eq 'SQL') { '. U ovom periodu nedjelju mora izostaviti sam upit.' }
                elseif ($r.Tip -eq 'PROD_ARTIKAL' -and $r.RuModeUnsold.IsChecked -eq $true) { '. Artikal prodat nedjeljom se računa kao prodat.' }
                else { '. Dokumenti sa datumom u nedjelju se ne računaju.' })
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepNoSunNeed) { $ns += " Pažnja: potrebna je Posalji-Izvjestaje.ps1 $RepNoSunNeed, na serveru je $($state.RepSrvVer)." }
    }
    if ($dp.Key -eq 'OPCIONO') { return "Period: $($dp.Per[0].ToString('dd.MM.yyyy')) - $($dp.Per[1].AddDays(-1).ToString('dd.MM.yyyy')) (isti pri svakom slanju)$ns" }
    return "Kad bi se slalo sada: $($dp.Per[0].ToString('dd.MM.yyyy')) - $($dp.Per[1].AddDays(-1).ToString('dd.MM.yyyy'))$ns"
}
function Update-ORepPeriodInfo {
    $r = $state.RepDlg
    if ($null -eq $r -or $r.Tip -notlike 'PROD_*' -or $null -eq $r.RuPeriodInfo) { return }
    $r.RuPeriodInfo.Text = Format-ORepDlgPeriodInfo (Get-ORepDlgPeriod $r.RuPeriod $r.TxtFromRu $r.TxtToRu)
}
# Kalendar uz polje datuma u prozoru pravila (isti kao u Racunima / Narudzbama: Open-OCalendar, Set-OCalendarDate)
function Register-ORepCalendar($w, [string]$k) {
    $c = @{ Tb = $w.FindName("Txt$k"); Btn = $w.FindName("CalBtn$k"); Pop = $w.FindName("CalPop$k"); Cal = $w.FindName("Cal$k"); Closed = 0 }
    if ($null -eq $c.Tb -or $null -eq $c.Cal) { return }
    $state.Cal[$k] = $c
    $c.Btn.ToolTip = 'Izaberi datum u kalendaru'
    try { [void][System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME'); $c.Cal.Language = [System.Windows.Markup.XmlLanguage]::GetLanguage('sr-Latn-ME') } catch { }
    $c.Btn.Add_Click({ param($s, $e) Open-OCalendar ([string]$s.Tag) })
    $c.Cal.Add_SelectedDatesChanged({ param($s, $e) Set-OCalendarDate ([string]$s.Tag) })
    $c.Pop.Add_Closed({ param($s, $e) $state.Cal[[string]$s.Tag].Closed = [Environment]::TickCount })
    $c.Cal.Add_PreviewMouseUp({
        param($s, $e)
        if ([System.Windows.Input.Mouse]::Captured -is [System.Windows.Controls.Primitives.CalendarItem]) { [void][System.Windows.Input.Mouse]::Capture($null) }
    })
}
# Kvacice kriterijuma sumarne tabele; vraca [ordered] kljuc -> CheckBox
function New-ORepDimBoxes($panel, $keys, $selected) {
    $boxes = [ordered]@{}
    foreach ($k in $keys) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $RepSumDims[$k]; $cb.Tag = $k; $cb.FontSize = 12
        $cb.Margin = New-Object System.Windows.Thickness(0, 3, 16, 3)
        $cb.IsChecked = (@($selected) -contains $k)
        [void]$panel.Children.Add($cb)
        $boxes[$k] = $cb
    }
    return $boxes
}
# Sumarna tabela ukljucena: kriterijumi aktivni (bez izbora = Klasifikacija); $off = kriterijumi koji ne vaze (npr. objekat za neprodate)
function Update-ORepSumBoxes($main, $boxes, $off) {
    if ($null -eq $boxes) { return }
    $on = ($main.IsChecked -eq $true)
    foreach ($k in @($boxes.Keys)) { $boxes[$k].IsEnabled = ($on -and @($off) -notcontains $k) }
    if ($on -and @($boxes.Keys | Where-Object { $boxes[$_].IsChecked -eq $true -and @($off) -notcontains $_ }).Count -eq 0) { $boxes['klas'].IsChecked = $true }
}

# ---------- Prodaja: kriterijumi u prozoru izvjestaja (3.26) ----------
function Initialize-ORepSales($r, $pp) {
    $art = ($r.Tip -eq 'PROD_ARTIKAL')
    $r.RuPeriod.SelectedIndex = [array]::IndexOf([string[]]@($RepPeriods.Keys), $pp.Period)
    if ($null -ne $pp.Od) { $r.TxtFromRu.Text = ([datetime]$pp.Od).ToString('dd.MM.yyyy') }
    if ($null -ne $pp.Do) { $r.TxtToRu.Text = ([datetime]$pp.Do).ToString('dd.MM.yyyy') }
    # objekti (3.31.0): spisak objekata; postojece pravilo bez objekata = svi, novo = podrazumijevani
    $r.SObj = New-ORepObjPicker $r.Win $r.RuObjHost $(if ($pp.Objekti.Count -gt 0) { 'LIST' } elseif ($r.FromRule) { 'ALL' } else { 'DEF' }) ([string[]]$pp.Objekti) 'svi objekti'
    Initialize-ORepSalesArt $r $pp.Identi                                    # 3.60.0: spisak artikala kao u Prati artikal
    $r.SColSel = @{ SOLD = $(if ($null -ne $pp.Raw -and $null -ne $pp.Raw.kolone) { @(@($pp.Raw.kolone) | ForEach-Object { [string]$_ }) } else { $null })
                    UN = $(if ($null -ne $pp.Raw -and $null -ne $pp.Raw.koloneNeprodati) { @(@($pp.Raw.koloneNeprodati) | ForEach-Object { [string]$_ }) } else { $null }) }      # 3.62.0
    Initialize-ORepSalesCols $r $r.SColSel.SOLD $pp.SlikaPx
    $r.RuTop.Text = [string]$pp.Top
    $r.RuAna.IsChecked = $pp.Analitika
    # Prodaja po artiklu: prodati / bez prodaje; objekti se ne gledaju (bitan je samo odnos artikal - dokument izabranih vrsta)
    Show-Visible $r.RuModePanel $art; Show-Visible $r.RuSumPanel $true
    Show-Visible $r.RuObjPanel (-not $art)
    $r.RuModeSold.IsChecked = ($pp.Nacin -ne 'NEPRODATI'); $r.RuModeUnsold.IsChecked = ($pp.Nacin -eq 'NEPRODATI')
    $r.RuUnAkt.IsChecked = $pp.UnAktivni; $r.RuUnZal.IsChecked = $pp.UnSaZalihom
    # sumarna tabela: svi tipovi prodaje (bez kriterijuma po kojem je izvjestaj vec grupisan)
    $r.SumBoxes = New-ORepDimBoxes $r.RuSumDims (Get-ORepSumDimKeys $r.Tip) $pp.Sumarno
    $r.RuSum.IsChecked = ($pp.Sumarno.Count -gt 0)
    if ($art) { $r.RuSumDims.ToolTip = 'Za artikle bez prodaje važe samo osobine artikla (klasifikacija, grupa, podgrupa, brend, proizvođač, dobavljač).' }
    $r.RuDtDef.ToolTip = "Podrazumijevani spisak: veleprodaja, maloprodaja i 32xx ($($RepSalesDocTypes.Count) vrsta)"
    $r.RuSum.Add_Click({ Update-ORepSalesMode })
    $r.RuModeSold.Add_Click({ Update-ORepSalesMode; Update-ORepPeriodInfo }); $r.RuModeUnsold.Add_Click({ Update-ORepSalesMode; Update-ORepPeriodInfo })
    # vrste dokumenata: sve iz Pantheona, podrazumijevane (VP + MP) prve
    $r.SavedVrste = @($pp.Vrste)
    try {
        Invoke-OSql $r.Conn $sqlRepDocTypes @{} 'table' 60
        $r.SDt = $state.ORes.Tables[0]
        foreach ($cn in @('Prikazi', 'Podraz')) { $r.SDt.Columns[$cn].ReadOnly = $false }
        $defs = Get-ORepDefaultDocTypes $r.Tip
        $sel = $(if ($pp.Vrste.Count -gt 0) { $pp.Vrste } else { $defs })
        foreach ($row in $r.SDt.Rows) {
            $kod = ([string]$row['Kod']).Trim().ToUpper()
            $row['Podraz'] = ($defs -contains $kod)
            $row['Prikazi'] = ($sel -contains $kod)
        }
        $r.SDt.DefaultView.Sort = 'Podraz DESC, Kod ASC'
        $r.RuDt.ItemsSource = $r.SDt.DefaultView
        $r.SDt.add_ColumnChanged({ Update-ORepDtCount })
    } catch { $r.SDt = $null; Set-Msg $r.RuStatus ('Spisak vrsta dokumenata se ne može učitati: ' + $_.Exception.Message) 'err' }
    $r.RuDtSearch.Add_TextChanged({
        $r = $state.RepDlg; if ($null -eq $r.SDt) { return }
        $q = $r.RuDtSearch.Text.Trim().Replace("'", "''").Replace('[', '[[]').Replace('*', '[*]').Replace('%', '[%]')
        Set-CerRowFilter $r.SDt.DefaultView $(if ($q) { "Tekst LIKE '*$q*'" } else { '' })
    })
    $r.RuDtAll.Add_Click({ Set-ORepObrAll $state.RepDlg.SDt $true $true; Update-ORepDtCount })
    $r.RuDtNone.Add_Click({ Set-ORepObrAll $state.RepDlg.SDt $false $true; Update-ORepDtCount })
    $r.RuDtDef.Add_Click({
        $t = $state.RepDlg.SDt; if ($null -eq $t) { return }
        foreach ($row in $t.Rows) { $v = [bool]$row['Podraz']; if ([bool]$row['Prikazi'] -ne $v) { $row['Prikazi'] = $v } }
        Update-ORepDtCount
    })
    $r.RuPeriod.Add_SelectionChanged({ $r = $state.RepDlg; Show-ORepPeriodDates $r.RuPeriod $r.RuPeriodDates $r.TxtFromRu $r.TxtToRu; Update-ORepPeriodInfo })
    Show-ORepPeriodDates $r.RuPeriod $r.RuPeriodDates $r.TxtFromRu $r.TxtToRu
    Update-ORepPeriodInfo
    Update-ORepDtCount
    Update-ORepSalesMode
}
function Update-ORepSalesMode {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuSalesCols) { return }
    $un = ($r.Tip -eq 'PROD_ARTIKAL' -and $r.RuModeUnsold.IsChecked -eq $true)
    Show-Visible $r.RuUnsoldOpts $un
    if ($r.LookReady) { Update-ORepKpiState }                                 # 3.66.0: zarada samo uz prodaju (ne Bez prodaje)
    Update-ORepSumBoxes $r.RuSum $r.SumBoxes $(if ($un) { @($r.SumBoxes.Keys | Where-Object { $RepItemSumDims -notcontains $_ }) } else { @() })
    $r.RuSalesCols.Text = 'Kolone u Excelu: ' + $(if ($un) { $RepUnsoldCols } else { $RepTypes[$r.Tip].Cols })
    Show-Visible $r.RuSalesCols $false                                       # 3.62.0: kolone su u kartici Kolone u dokumentu i za Bez prodaje
    if ($null -ne $r.SCols -and [bool]$r.SColsUn -ne [bool]$un) {             # drugi nacin: drugi katalog kolona (izbor svakog se pamti)
        if ($null -eq $r.SColSel) { $r.SColSel = @{} }
        $r.SColSel[$(if ($r.SColsUn) { 'UN' } else { 'SOLD' })] = Get-ORepSalesColKeys $r
        Initialize-ORepSalesCols $r $r.SColSel[$(if ($un) { 'UN' } else { 'SOLD' })] (Get-APicSizeFromCombo $r.RuSPicSize)
    }
    Update-ORepSalesColsState
    $r.RuAnaHint.Text = $(if ($un) { 'U prilogu: vrijednost zalihe po grupi klasifikacije, top 10 po vrijednosti zalihe, artikli po vremenu od zadnje prodaje.' }
                          else { 'U prilogu: top 10, udio (pogača), prodaja po danima, po vrsti dokumenta i po objektima.' })
    $r.RuCheck.Content = $(if ($un) { 'Provjeri artikle' } else { 'Provjeri prodaju' })
    Update-ORepSLayItems $r                                                  # kolone za grupe zavise od tipa i nacina (3.32.0)
}
function Update-ORepDtCount {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.SDt) { if ($null -ne $r -and $null -ne $r.RuDtCount) { $r.RuDtCount.Text = 'Spisak nije učitan; ostaju vrste iz pravila.' }; return }
    $sel = @($r.SDt.Select('Prikazi = true')); $def = @($r.SDt.Select('Podraz = true'))
    $isDef = ($sel.Count -eq $def.Count -and @($sel | Where-Object { -not [bool]$_['Podraz'] }).Count -eq 0)
    $defTxt = ' (podrazumijevane: veleprodaja, maloprodaja i 32xx)'
    $r.RuDtCount.Text = "Izabrano: $($sel.Count) od $($r.SDt.Rows.Count)" + $(if ($sel.Count -eq 0) { ' - izaberi bar jednu' } elseif ($isDef) { $defTxt } else { '' })
}
# Parametri prodaje iz prozora (za cuvanje i provjeru). Vrste: prazno = podrazumijevane (VP + MP), VrsteEff = za provjeru.
function Get-ORepSalesParams {
    $r = $state.RepDlg
    $top = 0
    [void][int]::TryParse($r.RuTop.Text.Trim(), [ref]$top)
    $obj = Get-ORepObjPicked $r.SObj
    $objNone = ($obj.Count -eq 0)
    if (Test-ORepObjAll $r.SObj) { $obj = @() }                                     # svi oznaceni = svi objekti (i novi)
    $sids = Get-ORepSalesIdents $r
    $identi = (@($sids + @($r.RuIdenti.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) | Select-Object -Unique) -join ', '
    $vrste = @(); $eff = Get-ORepDefaultDocTypes $r.Tip
    if ($null -ne $r.SDt) {
        $sel = @($r.SDt.Select('Prikazi = true') | ForEach-Object { ([string]$_['Kod']).Trim().ToUpper() })
        $def = @($r.SDt.Select('Podraz = true') | ForEach-Object { ([string]$_['Kod']).Trim().ToUpper() })
        $same = ($sel.Count -eq $def.Count -and @($sel | Where-Object { $def -notcontains $_ }).Count -eq 0)
        if (-not $same) { $vrste = $sel }
        $eff = $sel
    } elseif (@($r.SavedVrste).Count -gt 0) { $vrste = @($r.SavedVrste); $eff = $vrste }
    $art = ($r.Tip -eq 'PROD_ARTIKAL')
    if ($art) { $obj = @(); $objNone = $false }                                      # Prodaja po artiklu: objekti se ne gledaju
    $un = ($art -and $r.RuModeUnsold.IsChecked -eq $true)
    $sum = @()
    if ($r.RuSum.IsChecked -eq $true) { $sum = @($r.SumBoxes.Keys | Where-Object { $r.SumBoxes[$_].IsChecked -eq $true -and (-not $un -or $RepItemSumDims -contains $_) }) }
    return @{ Period = (Get-ORepDlgPeriod $r.RuPeriod $r.TxtFromRu $r.TxtToRu); Objekti = $obj; ObjNone = $objNone; Top = [Math]::Max(0, $top); Identi = $identi
              Vrste = $vrste; VrsteEff = $eff; Unsold = $un; UnAkt = ($r.RuUnAkt.IsChecked -eq $true); UnZal = ($r.RuUnZal.IsChecked -eq $true)
              Analitika = ($r.RuAna.IsChecked -eq $true); Sumarno = $sum }
}
function Invoke-ORepSalesCheck {
    $r = $state.RepDlg
    $sp = Get-ORepSalesParams
    $dp = $sp.Period
    if ($dp.Err) { Set-Msg $r.RuCheckInfo $dp.Err 'err'; return }
    if (@($sp.VrsteEff).Count -eq 0) { Set-Msg $r.RuCheckInfo 'Izaberi bar jednu vrstu dokumenta.' 'err'; return }
    if ($sp.ObjNone) { Set-Msg $r.RuCheckInfo 'Izaberi bar jedan objekat (ili klikni Svi).' 'err'; return }
    $per = $dp.Per
    $k = Split-ORepKlas $r.RuKlas.Text
    $ik = Split-ORepKlas $sp.Identi
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $prm = @{
        '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
        '@objekti' = (New-OXmlParam $sp.Objekti); '@vrste' = (New-OXmlParam @($sp.VrsteEff))
        '@ncl' = [int]($k.Exact.Count + $k.Pats.Count); '@cle' = (New-OXmlParam $k.Exact); '@clp' = (New-OXmlParam $k.Pats)
        '@nid' = [int]($ik.Exact.Count + $ik.Pats.Count); '@ide' = (New-OXmlParam $ik.Exact); '@idp' = (New-OXmlParam $ik.Pats)
        '@fisk' = (Get-ORepFiskArg $r) }                                     # 4.4.0: Fiskalizovan DA (Prodaja po artiklu / korisniku)
    $perTxt = "$($per[0].ToString('dd.MM.')) - $($per[1].AddDays(-1).ToString('dd.MM.yyyy'))" + $(if ($prm['@fisk'] -eq 1) { ' (fiskalizovani)' } else { '' })
    try {
        if ($sp.Unsold) {
            # zaliha: objekti za zalihu iz podesavanja slanja (kao na serveru); prodaja u bilo kojem objektu
            $skl = Get-ORepObjects
            $prm['@sklad'] = (New-OXmlParam $skl); $prm['@akt'] = [int]$sp.UnAkt; $prm['@saZal'] = [int]$sp.UnZal
            Invoke-OSql $r.Conn $sqlRepUnsoldCheck $prm 'table' 300
            $t = $state.ORes.Tables[0].Rows[0]
            if ([int]$t['Artikala'] -eq 0) { Set-Msg $r.RuCheckInfo "$($perTxt): nijedan artikal bez prodaje - dok je tako, izvještaj se NE šalje (u logu: PRESKOČENO)." 'err'; return }
            Set-Msg $r.RuCheckInfo ("$($perTxt): bez prodaje $(([int]$t['Artikala']).ToString('N0', $en)) artikala, od toga sa zalihom $(([int]$t['SaZalihom']).ToString('N0', $en)) " +
                                    "(prodatih artikala u periodu: $(([int]$t['Prodatih']).ToString('N0', $en)))") 'text'
            return
        }
        Invoke-OSql $r.Conn (Add-ORepNoSundaySql $sqlRepSalesCheck (Test-ORepNoSun $r)) $prm 'table' 300
        $t = $state.ORes.Tables[0].Rows[0]
        if ([int]$t['Dokumenata'] -eq 0) { Set-Msg $r.RuCheckInfo "$($perTxt): nema prodaje - dok je tako, izvještaj se NE šalje (u logu: PRESKOČENO)." 'err'; return }
        Set-Msg $r.RuCheckInfo ("$($perTxt): dokumenata $(([int]$t['Dokumenata']).ToString('N0', $en)), artikala $(([int]$t['Artikala']).ToString('N0', $en)), " +
                                "sa PDV $(([decimal]$t['SaPDV']).ToString('N2', $en)) (vrsta dokumenata: $([int]$t['Vrsta']))") 'text'
    } catch { Set-Msg $r.RuCheckInfo ('Greška: ' + $_.Exception.Message) 'err' }
}

# Uslov za zalihu: 0 = bez uslova, 1 = Vise od (>=), 2 = Manje od (<=), 3 = Jednako (=); vrijednost na 4 decimale
function ConvertTo-ORepStock([string]$s) {
    $s = $s.Trim().Replace(' ', '').Replace(',', '.')
    $v = [decimal]0
    if (-not $s -or -not [decimal]::TryParse($s, [System.Globalization.NumberStyles]::Number, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { return $null }
    return [decimal][Math]::Round($v, 4)
}
function Update-ORepStockOp {
    $r = $state.RepDlg
    $i = [Math]::Max(0, $r.RuStockOp.SelectedIndex)
    $on = ($i -gt 0)
    $r.RuStockVal.IsEnabled = $on
    # uslov za zalihu zamjenjuje "Samo sa zalihom" / "Bez zalihe"
    $r.RuZal.IsEnabled = -not $on; $r.RuBez.IsEnabled = -not $on
    if ($on) { $r.RuZal.IsChecked = $false; $r.RuBez.IsChecked = $false }
    $v = ConvertTo-ORepStock $r.RuStockVal.Text
    $r.RuStockHint.Text = $(if (-not $on) { '' } elseif ($null -eq $v) { 'upiši vrijednost (npr. 2.0000)' }
                            else { "artikli sa zalihom $($RepStockOps[$i].Sign) $($v.ToString('0.0000', [System.Globalization.CultureInfo]::InvariantCulture))" })
}


# ---------- Obracun izdatih racuna: kriterijumi u prozoru izvjestaja ----------
$sqlRepObrLists = Get-CerText 'sql\RepObrLists.sql'
$sqlRepObrCheck = Get-CerText 'sql\RepObrCheck.sql'
# Tekstualni kriterijumi obracuna: JSON kljuc -> kontrola u prozoru
$RepObrText = [ordered]@{ ident = 'RuObrIdent'; naziv = 'RuObrNaziv'; klas2 = 'RuObrKlas2'; kupac = 'RuObrKupac'; dobavljac = 'RuObrDob'
                          odjeljenje = 'RuObrOdj'; nosilac = 'RuObrNos'; odgovorna = 'RuObrOdg'; nacinPlacanja = 'RuObrNp' }

function Initialize-ORepObr($r, $raw) {
    foreach ($pk in $RepPeriods.Keys) { [void]$r.RuObrPeriod.Items.Add($RepPeriods[$pk]) }
    $pp = Get-ORepParams $(if ($raw) { $raw } else { '' })
    $r.RuObrPeriod.SelectedIndex = [array]::IndexOf([string[]]@($RepPeriods.Keys), $pp.Period)
    $p = $pp.Raw
    foreach ($k in $RepObrText.Keys) { $r[$RepObrText[$k]].Text = $(if ($null -ne $p -and $p.$k) { [string]$p.$k } else { '' }) }
    $nos0 = $(if ($null -ne $p -and $p.nosilac) { ([string]$p.nosilac).Trim() } else { '' })
    # 3.61.0: spisak artikala (acParametri.identi) kao u Prati artikal; ident po obrascu ostaje u Kriterijumi
    Initialize-ORepArtList $r 'RuOA' ([string[]]@(if ($null -ne $p -and $null -ne $p.identi) { @($p.identi) | ForEach-Object { ([string]$_).Trim() } })) $r.RuObrIdent 'Obračun samo stavki ovih artikala'
    $r.OObj = New-ORepObjPicker $r.Win $r.RuObrObjHost $(if ($pp.Objekti.Count -gt 0) { 'LIST' } else { 'ALL' }) ([string[]]$pp.Objekti) 'svi objekti'      # 3.31.0
    Initialize-ORepObrCols $r $p                                              # 3.62.0: kolone u dokumentu
    if ($null -ne $pp.Od) { $r.TxtFromRuObr.Text = ([datetime]$pp.Od).ToString('dd.MM.yyyy') }
    if ($null -ne $pp.Do) { $r.TxtToRuObr.Text = ([datetime]$pp.Do).ToString('dd.MM.yyyy') }
    $pref = $(if ($null -ne $p -and $p.prefiks) { [int]$p.prefiks } else { 0 })
    $r.RuObrP0.IsChecked = ($pref -eq 0); $r.RuObrP1.IsChecked = ($pref -eq 1); $r.RuObrP2.IsChecked = ($pref -eq 2)
    # analitika i sumarna tabela (3.27)
    $r.RuObrAna.IsChecked = $pp.Analitika
    $r.ObrSumBoxes = New-ORepDimBoxes $r.RuObrSumDims (Get-ORepSumDimKeys 'OBRACUN') $pp.Sumarno
    $r.RuObrSum.IsChecked = ($pp.Sumarno.Count -gt 0)
    $r.RuObrSum.Add_Click({ Update-ORepSumBoxes $state.RepDlg.RuObrSum $state.RepDlg.ObrSumBoxes @() })
    Update-ORepSumBoxes $r.RuObrSum $r.ObrSumBoxes @()
    try {
        Invoke-OSql $r.Conn $sqlRepObrLists @{} 'table' 60
        $r.ObrDt = $state.ORes.Tables[0]; $r.ObrIt = $state.ORes.Tables[1]
        if ($state.ORes.Tables.Count -gt 2) { Set-ORepNosList $r $state.ORes.Tables[2] $nos0 }        # 3.68.0: nosioci troska
        foreach ($t in @($r.ObrDt, $r.ObrIt)) { $t.Columns['Prikazi'].ReadOnly = $false }
        $sv = @(if ($null -ne $p -and $p.vrste) { $p.vrste | ForEach-Object { ([string]$_).Trim() } })
        $si = @(if ($null -ne $p -and $p.vrsteIdenata) { $p.vrsteIdenata | ForEach-Object { ([string]$_).Trim() } })
        if ($sv.Count -eq 0 -and -not $raw) { $sv = @(Get-ORepDefaultDocTypes 'OBRACUN') }            # novo pravilo: podrazumijevane vrste
        foreach ($row in $r.ObrDt.Rows) { if ($sv -contains ([string]$row['Kod']).Trim().ToUpper()) { $row['Prikazi'] = $true } }
        foreach ($row in $r.ObrIt.Rows) { if ($si -contains ([string]$row['Kod']).Trim()) { $row['Prikazi'] = $true } }
        $r.RuObrDt.ItemsSource = $r.ObrDt.DefaultView
        $r.RuObrIt.ItemsSource = $r.ObrIt.DefaultView
        $r.ObrDt.add_ColumnChanged({ Update-ORepObrCounts })
        $r.ObrIt.add_ColumnChanged({ Update-ORepObrCounts })
    } catch { Set-Msg $r.RuStatus ('Spisak vrsta se ne može učitati: ' + $_.Exception.Message) 'err' }
    $r.RuObrDtSearch.Add_TextChanged({
        $r = $state.RepDlg; if ($null -eq $r.ObrDt) { return }
        $q = $r.RuObrDtSearch.Text.Trim().Replace("'", "''").Replace('[', '[[]').Replace('*', '[*]').Replace('%', '[%]')
        Set-CerRowFilter $r.ObrDt.DefaultView $(if ($q) { "Tekst LIKE '*$q*'" } else { '' })
    })
    $r.RuObrDtAll.Add_Click({ Set-ORepObrAll $state.RepDlg.ObrDt $true $true })
    $r.RuObrDtNone.Add_Click({ Set-ORepObrAll $state.RepDlg.ObrDt $false $true })
    $r.RuObrDtDef.ToolTip = "Podrazumijevani spisak: veleprodaja, maloprodaja i 32xx ($($RepSalesDocTypes.Count) vrsta)"
    $r.RuObrDtDef.Add_Click({
        $t = $state.RepDlg.ObrDt; if ($null -eq $t) { return }
        $defs = Get-ORepDefaultDocTypes 'OBRACUN'
        foreach ($row in $t.Rows) { $v = ($defs -contains ([string]$row['Kod']).Trim().ToUpper()); if ([bool]$row['Prikazi'] -ne $v) { $row['Prikazi'] = $v } }
        Update-ORepObrCounts
    })
    $r.RuObrItAll.Add_Click({ Set-ORepObrAll $state.RepDlg.ObrIt $true $false })
    $r.RuObrItNone.Add_Click({ Set-ORepObrAll $state.RepDlg.ObrIt $false $false })
    $r.RuObrPeriod.Add_SelectionChanged({ $r = $state.RepDlg; Show-ORepPeriodDates $r.RuObrPeriod $r.RuObrDates $r.TxtFromRuObr $r.TxtToRuObr; Update-ORepObrPeriodInfo; Update-ORepFileName })
    Show-ORepPeriodDates $r.RuObrPeriod $r.RuObrDates $r.TxtFromRuObr $r.TxtToRuObr
    Update-ORepObrPeriodInfo
    Update-ORepObrCounts
}
# 3.68.0: nosilac troska - padajuci spisak svih nosilaca ("sifra - naziv"); cuva se sifra. Upisan tekst koji nije sa spiska
# (sifra, dio naziva ili obrazac sa %) ide kako je upisan - server trazi po sifri ili po dijelu naziva.
$RepNosAll = 'Svi nosioci troška'
function Format-ORepNos([string]$kod, [string]$naziv) { return $(if ($naziv) { "$kod - $naziv" } else { $kod }) }
function Set-ORepNosList($r, $tbl, [string]$cur) {
    $r.NosMap = @{}
    $cb = $r.RuObrNos
    $cb.Items.Clear()
    [void]$cb.Items.Add($RepNosAll)
    $sel = ''
    foreach ($row in $tbl.Rows) {
        $k = ([string]$row['Kod']).Trim(); if (-not $k) { continue }
        $t = Format-ORepNos $k ([string]$row['Naziv']).Trim()
        $r.NosMap[$t] = $k
        [void]$cb.Items.Add($t)
        if ($cur -and $k -ieq $cur) { $sel = $t }
    }
    $cb.Text = $(if ($sel) { $sel } else { $cur })
}
function Get-ORepNosValue($r) {
    $t = ([string]$r.RuObrNos.Text).Trim()
    if (-not $t -or $t -eq $RepNosAll) { return '' }
    if ($null -ne $r.NosMap -and $r.NosMap.ContainsKey($t)) { return [string]$r.NosMap[$t] }
    return $t
}
# Sve / nijedna (vrste dokumenata: samo vidljive u pretrazi)
function Set-ORepObrAll($tbl, [bool]$v, [bool]$visibleOnly) {
    if ($null -eq $tbl) { return }
    $rows = $(if ($visibleOnly -and $tbl.DefaultView.RowFilter) { @($tbl.DefaultView | ForEach-Object { $_.Row }) } else { @($tbl.Rows) })
    foreach ($row in $rows) { if ([bool]$row['Prikazi'] -ne $v) { $row['Prikazi'] = $v } }
    Update-ORepObrCounts
}
function Update-ORepObrCounts {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.ObrDt) { return }
    $nd = @($r.ObrDt.Select('Prikazi = true')).Count; $ni = @($r.ObrIt.Select('Prikazi = true')).Count
    $r.RuObrDtCount.Text = "Izabrano: $nd od $($r.ObrDt.Rows.Count)"
    $r.RuObrItCount.Text = $(if ($ni -eq 0) { 'Nijedna izabrana = sve vrste idenata' } else { "Izabrano: $ni od $($r.ObrIt.Rows.Count)" })
}
function Update-ORepObrPeriodInfo {
    $r = $state.RepDlg
    if ($null -eq $r -or $r.Tip -ne 'OBRACUN' -or $null -eq $r.RuObrPeriodInfo) { return }
    $r.RuObrPeriodInfo.Text = Format-ORepDlgPeriodInfo (Get-ORepDlgPeriod $r.RuObrPeriod $r.TxtFromRuObr $r.TxtToRuObr)
}
# Parametri obracuna iz prozora (za cuvanje i provjeru)
function Get-ORepObrParams {
    $r = $state.RepDlg
    $dp = Get-ORepDlgPeriod $r.RuObrPeriod $r.TxtFromRuObr $r.TxtToRuObr
    $o = [ordered]@{ period = $dp.Key }
    if ($dp.Key -eq 'OPCIONO' -and -not $dp.Err) { $o['od'] = $dp.Od.ToString('yyyy-MM-dd'); $o['do'] = $dp.Do.ToString('yyyy-MM-dd') }
    $o['vrste'] = @(if ($r.ObrDt) { $r.ObrDt.Select('Prikazi = true') | ForEach-Object { ([string]$_['Kod']).Trim() } })
    $o['vrsteIdenata'] = @(if ($r.ObrIt) { $r.ObrIt.Select('Prikazi = true') | ForEach-Object { ([string]$_['Kod']).Trim() } })
    foreach ($k in $RepObrText.Keys) { $v = $(if ($k -eq 'nosilac') { Get-ORepNosValue $r } else { $r[$RepObrText[$k]].Text.Trim() }); if ($v) { $o[$k] = $v } }
    $il = Get-ORepArtListIdents $r                                                  # 3.61.0
    if ($il.Count -gt 0) { $o['identi'] = $il }
    $o['objekti'] = Get-ORepObjPicked $r.OObj
    if (Test-ORepObjAll $r.OObj) { $o['objekti'] = @() }                            # svi oznaceni = svi objekti
    $o['prefiks'] = $(if ($r.RuObrP1.IsChecked -eq $true) { 1 } elseif ($r.RuObrP2.IsChecked -eq $true) { 2 } else { 0 })
    if ($null -ne $r.RuOLayLayout -and $r.RuOLayLayout.SelectedIndex -gt 0) { $o['izgled'] = $RepObrLayouts[$r.RuOLayLayout.SelectedIndex].Key }      # 3.32.0
    $ok = Get-ORepColCardKeys $r.OCC                                                # 3.62.0: kolone (podrazumijevane se ne cuvaju)
    if ($ok.Count -gt 0 -and -not (Test-ORepSameSet $ok $RepObrColDefault)) { $o['kolone'] = $ok }
    if ($ok -contains 'Slika') { $o['slikaPx'] = [Math]::Max(24, [Math]::Min(200, [int](Get-APicSizeFromCombo $r.OCC.PicSize))) }
    if (Test-ORepGrad $r) {                                                         # 4.10.0: objekti su iz gradova, kolone stavki ne vaze
        foreach ($k in @('kolone', 'slikaPx')) { if ($o.Contains($k)) { $o.Remove($k) } }
        $o['gradovi'] = @($r.Grad | ForEach-Object { $x = [ordered]@{ naziv = $_.N; objekti = [string[]]$_.O.ToArray() }; if ($_.C) { $x['boja'] = $_.C }; $x })
        if ($r.RuOGradClr.IsChecked -ne $true) { $o['gradBoje'] = $false }       # 4.13.0
        $o['objekti'] = [string[]]@($r.Grad | ForEach-Object { $_.O } | ForEach-Object { $_ })
        $gv = $RepGradVals[[Math]::Max(0, $r.RuOGradVal.SelectedIndex)].Key; if ($gv) { $o['gradIznos'] = $gv }
        $gw = $RepGradRows[[Math]::Max(0, $r.RuOGradRow.SelectedIndex)].Key; if ($gw) { $o['gradRed'] = $gw }
        $dw = $RepGradDocWhere[[Math]::Max(0, $r.RuOGradDocs.SelectedIndex)].Key     # 4.11.0 / 4.12.0: spisak racuna
        if ($dw) { $o['racuni'] = $(if ($dw -eq 'DOK') { 'DOK' } else { $true }); $o['racuniOblik'] = $RepGradDocLays[[Math]::Max(0, $r.RuOGradDocLay.SelectedIndex)].Key }
    }
    if ($r.RuObrAna.IsChecked -eq $true) { $o['analitika'] = $true }
    if ($r.RuObrSum.IsChecked -eq $true -and $null -ne $r.ObrSumBoxes) {
        $os = @($r.ObrSumBoxes.Keys | Where-Object { $r.ObrSumBoxes[$_].IsChecked -eq $true })
        if ($os.Count -gt 0) { $o['sumarno'] = $os }
    }
    return $o
}
function ConvertTo-ORepLike([string]$s) { $s = ([string]$s).Trim(); if (-not $s) { return '' }; return ($s -replace '\[', '[[]' -replace '_', '[_]') }
# kriterijumi iz prozora -> parametri upita (Provjeri obracun i Racuni); greska se ispise i vraca $null
function Get-ORepObrQuery {
    $r = $state.RepDlg
    $o = Get-ORepObrParams
    if (@($o.vrste).Count -eq 0) { Set-Msg $r.RuCheckInfo 'Izaberi bar jednu vrstu dokumenta.' 'err'; return }
    $gOn = Test-ORepGrad $r
    if ($gOn) { $ge = Get-ORepGradErr $r; if ($ge) { Set-Msg $r.RuCheckInfo $ge 'err'; return } }
    elseif ((Get-ORepObjPicked $r.OObj).Count -eq 0) { Set-Msg $r.RuCheckInfo 'Izaberi bar jedan objekat (ili klikni Svi).' 'err'; return }
    $dp = Get-ORepDlgPeriod $r.RuObrPeriod $r.TxtFromRuObr $r.TxtToRuObr
    if ($dp.Err) { Set-Msg $r.RuCheckInfo $dp.Err 'err'; return }
    $per = $dp.Per
    $k = Split-ORepKlas $r.RuKlas.Text
    $txt = { param($n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-ORepLike $(if ($o.Contains($n)) { [string]$o[$n] } else { '' })) } }
    $prm = @{
            '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $per[1] }
            '@vrste' = (New-OXmlParam @($o.vrste)); '@vrsteId' = (New-OXmlParam @($o.vrsteIdenata)); '@objekti' = (New-OXmlParam @($o.objekti))
            '@ncl' = [int]($k.Exact.Count + $k.Pats.Count); '@cle' = (New-OXmlParam $k.Exact); '@clp' = (New-OXmlParam $k.Pats)
            '@ident' = (& $txt 'ident'); '@naziv' = (& $txt 'naziv'); '@klas2' = (& $txt 'klas2'); '@kupac' = (& $txt 'kupac'); '@dob' = (& $txt 'dobavljac')
            '@odj' = (& $txt 'odjeljenje'); '@nos' = (& $txt 'nosilac'); '@odg' = (& $txt 'odgovorna'); '@np' = (& $txt 'nacinPlacanja'); '@pref' = [int]$o.prefiks
            '@idl' = (New-OXmlParam @(if ($o.Contains('identi')) { $o['identi'] })); '@fisk' = (Get-ORepFiskArg $r) }
    return @{ O = $o; Per = $per; Prm = $prm; Grad = $gOn }
}
function Invoke-ORepObrCheck {
    $r = $state.RepDlg
    $qq = Get-ORepObrQuery; if ($null -eq $qq) { return }
    $o = $qq.O; $per = $qq.Per; $gOn = $qq.Grad
    try {
        Invoke-OSql $r.Conn (Add-ORepNoSundaySql $sqlRepObrCheck (Test-ORepNoSun $r)) $qq.Prm 'table' 300
        $t = $state.ORes.Tables[0].Rows[0]
        $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
        Set-Msg $r.RuCheckInfo ("$($per[0].ToString('dd.MM.')) - $($per[1].AddDays(-1).ToString('dd.MM.yyyy')): dokumenata $(([int]$t['Dokumenata']).ToString('N0', $en)), " +
                                "stavki $(([int]$t['Stavki']).ToString('N0', $en)), vrijednost bez PDV $(([decimal]$t['Vrijednost']).ToString('N2', $en))" + $(if ($gOn) {
            # 4.10.0: iznos po gradu, kao u izvjestaju
            $gc = $(if ($o['gradIznos'] -eq 'BezPDV') { 'BezPDV' } else { 'SaPDV' }); $by = @{}
            foreach ($x in @($state.ORes.Tables[0].Rows | Select-Object -Skip 1)) { $by[([string]$x['Objekat']).Trim()] = [decimal]$x[$gc] }
            $f2 = { param($v) [Math]::Round([decimal]$v, 2, [MidpointRounding]::AwayFromZero).ToString('N2', $en) }
            "`r`n" + (@($r.Grad | ForEach-Object { $z = [decimal]0; foreach ($q in $_.O) { if ($by.ContainsKey($q)) { $z += $by[$q] } }; "$($_.N): $(& $f2 $z)" }) -join '  ·  ') + "  ·  UKUPNO $(if ($gc -eq 'BezPDV') { 'bez' } else { 'sa' }) PDV: $(& $f2 $t[$gc])" })) 'text'
    } catch { Set-Msg $r.RuCheckInfo ('Greška: ' + $_.Exception.Message) 'err' }
}

# ---------- 4.11.0: racuni iz kojih je zbir u obracunu ----------
# Isti upit i kriterijumi kao Provjeri obracun (RepObrCheck.sql), samo zbir po dokumentu umjesto po objektu. Iznosi su zbir stavki
# koje ulaze u izvjestaj - kod kriterijuma po artiklu manji su od iznosa cijelog racuna. Najvise 50.000 racuna.
$repRacuniXaml = Get-CerText 'xaml\repRacuni.xaml'
$RepDocsMax = 50000
function Get-ORepObrDocsSql {
    $a = $sqlRepObrCheck.IndexOf("SELECT ISNULL(LTRIM(RTRIM(m.acIssuer)), '') AS Objekat"); $b = $sqlRepObrCheck.IndexOf('FROM dbo.tHE_Move m'); $c = $sqlRepObrCheck.IndexOf('GROUP BY GROUPING SETS')
    if ($a -lt 0 -or $b -lt $a -or $c -lt $b) { throw 'Upit za spisak računa se ne može sastaviti.' }
    $v = { param($f) "CAST(SUM(CASE WHEN ABS(mi.$f) < 1e11 THEN mi.$f ELSE 0 END) AS decimal(28, 6)) AS" }
    $sel = "SELECT TOP ($($RepDocsMax + 1)) m.acKey AS k, LTRIM(RTRIM(m.acKeyView)) AS Broj, LTRIM(RTRIM(m.acDocType)) AS Vrsta,`n" +
           "       ISNULL((SELECT MAX(dt.acName) FROM dbo.tPA_SetDocType dt WHERE dt.acDocType = m.acDocType), '') AS VrstaNaziv, m.adDate AS Datum,`n" +
           "       LTRIM(RTRIM(ISNULL(m.acIssuer, ''))) AS Objekat, LTRIM(RTRIM(ISNULL(m.acReceiver, ''))) AS Kupac, ISNULL(MAX(s.acName2), '') AS KupacNaziv,`n" +
           "       CASE WHEN ISNULL(m.acFiskPrintNo, '') <> '' THEN 'DA' ELSE 'NE' END AS Fiskalizovan, COUNT(*) AS Stavki,`n" +
           "       $(& $v 'anPVVATBase') BezPDV, $(& $v 'anPVForPay') SaPDV`n"
    return (Add-ORepNoSundaySql ($sqlRepObrCheck.Substring(0, $a) + $sel + $sqlRepObrCheck.Substring($b, $c - $b)) (Test-ORepNoSun $state.RepDlg)) +
           "GROUP BY m.acKey, m.acKeyView, m.acDocType, m.adDate, m.acIssuer, m.acReceiver, m.acFiskPrintNo`nORDER BY m.adDate, m.acKeyView`nOPTION (RECOMPILE);"
}
$RepDocCols = @(
    @{ Path = 'Grad';         Head = 'Grad';         W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';      Head = 'Objekat';      W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Broj';         Head = 'Broj';         W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Datum';        Head = 'Datum';        W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Vrsta';        Head = 'Vrsta';        W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'VrstaNaziv';   Head = 'Naziv vrste';  W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'KupacNaziv';   Head = 'Kupac';        W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Fiskalizovan'; Head = 'Fiskal.';      W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Stavki';       Head = 'Stavki';       W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight' },
    @{ Path = 'BezPDV';       Head = 'Bez PDV';      W = 0.95; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'SaPDV';        Head = 'Sa PDV';       W = 0.95; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' }
)
function Show-ORepObrDocs {
    $r = $state.RepDlg
    $qq = Get-ORepObrQuery; if ($null -eq $qq) { return }
    $w = New-WpfWindow $repRacuniXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $r.Win)
    $map = @{}; $names = New-Object System.Collections.ArrayList
    if ($qq.Grad) { foreach ($g in $r.Grad) { [void]$names.Add($g.N); foreach ($q in $g.O) { $map[$q.Trim().ToUpperInvariant()] = $g.N } } }
    $rd = @{ Win = $w; Conn = $r.Conn; Prm = $qq.Prm; IsGrad = $qq.Grad; Map = $map; Names = $names; Table = $null; More = $false; Fill = $false
             Grid = $w.FindName('RdGrid'); Search = $w.FindName('RdSearch'); Info = $w.FindName('RdInfo'); Pick = $w.FindName('RdYear') }
    $state.RepDocs = $rd
    $per = "$($qq.Per[0].ToString('dd.MM.yyyy')) - $($qq.Per[1].AddDays(-1).ToString('dd.MM.yyyy'))"
    $w.FindName('RdTitle').Text = "Računi u obračunu  ·  $per"
    $w.FindName('RdHint').Text = 'Iznosi su zbir stavki koje ulaze u izvještaj. Dvoklik ili Enter otvara račun.'
    $rd.Grid.AutoGenerateColumns = $false; $rd.Grid.IsReadOnly = $true; $rd.Grid.SelectionMode = 'Single'
    foreach ($c in $RepDocCols) { if ($c.Path -eq 'Grad' -and -not $qq.Grad) { continue }; [void]$rd.Grid.Columns.Add((New-TextColumn $c $w)) }
    [void](Enable-CerColumnChooser $w $rd.Grid $(if ($qq.Grad) { 'ObracunRacuniGrad' } else { 'ObracunRacuni' }))
    Add-OClearButton $rd.Search $w
    $rd.Pick.Add_SelectionChanged({ if (-not $state.RepDocs.Fill) { Update-ORepObrDocsFilter } })
    $rd.Search.Add_TextChanged({ Update-ORepObrDocsFilter })
    $rd.Search.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Down' -and $state.RepDocs.Grid.Items.Count -gt 0) { [void]$state.RepDocs.Grid.Focus(); $e.Handled = $true } })
    $rd.Grid.Add_MouseDoubleClick({ param($s, $e) if (Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])) { Open-ORepObrDoc } })
    $rd.Grid.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Open-ORepObrDoc; $e.Handled = $true } })
    $w.FindName('RdOpen').Add_Click({ Open-ORepObrDoc })
    Register-CerGridCtx $rd.Grid @{ Items = @(@{ Btn = $w.FindName('RdOpen'); T = 'Otvori račun'; K = 'Enter' }, $CtxCopyDoc); ExportBtn = $w.FindName('RdExcel') }
    Set-CerExportButton $w $w.FindName('RdExcel') { $k = $state.RepDocs; Invoke-ExportGrid $k.Grid 'Računi u obračunu' $k.Info $k.Win $k.Conn } { $k = $state.RepDocs; Export-GridPdf $k.Grid 'Računi u obračunu' $k.Info $k.Win }
    $w.Add_ContentRendered({ Update-ORepObrDocs; [void]$state.RepDocs.Grid.Focus() })
    [void]$w.ShowDialog()
    $state.RepDocs = $null
}
function Format-ORepMoney($v) { return [Math]::Round([decimal]$v, 2, [MidpointRounding]::AwayFromZero).ToString('N2', [System.Globalization.CultureInfo]::GetCultureInfo('en-US')) }
function Update-ORepObrDocs {
    $rd = $state.RepDocs
    Set-Busy $rd.Win $true
    Set-Msg $rd.Info 'Učitavam...' 'muted'
    try {
        Invoke-OSql $rd.Conn (Get-ORepObrDocsSql) $rd.Prm 'table' 300
        $dt = $state.ORes.Tables[0]
        $rd.More = $dt.Rows.Count -gt $RepDocsMax
        if ($rd.More) { $dt.Rows.RemoveAt($dt.Rows.Count - 1) }
        [void]$dt.Columns.Add('Grad', [string]); [void]$dt.Columns.Add('Rb', [int])      # Rb = redoslijed gradova iz pravila
        $sum = @{}; $cnt = @{}; $all = [decimal]0
        $order = New-Object System.Collections.ArrayList; foreach ($n in $rd.Names) { [void]$order.Add($n) }
        foreach ($x in $dt.Rows) {
            $ob = [string]$x['Objekat']
            $x['Grad'] = [string]$rd.Map[$ob.ToUpperInvariant()]
            $k = $(if ($rd.IsGrad) { [string]$x['Grad'] } else { $ob })
            if ($order -notcontains $k) { [void]$order.Add($k) }
            $x['Rb'] = $(if ($rd.IsGrad) { $order.IndexOf($k) } else { 0 })
            $sum[$k] = [decimal]$sum[$k] + [decimal]$x['SaPDV']; $cnt[$k] = [int]$cnt[$k] + 1; $all += [decimal]$x['SaPDV']
        }
        if (-not $rd.IsGrad) { $order = @($order | Sort-Object) }
        # izbor grada / objekta: broj racuna i iznos odmah u spisku; izbor ostaje poslije osvjezavanja
        $sel = $(if ($null -ne $rd.Pick.SelectedItem) { [string]$rd.Pick.SelectedItem.Tag } else { '*' })
        $rd.Fill = $true
        $rd.Pick.Items.Clear()
        $add = { param($txt, $tag) $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $txt; $it.Tag = $tag; [void]$rd.Pick.Items.Add($it); if ($tag -ceq $sel) { $rd.Pick.SelectedItem = $it } }
        & $add "$(if ($rd.IsGrad) { 'Svi gradovi' } else { 'Svi objekti' })  ·  $($dt.Rows.Count) rač.  ·  $(Format-ORepMoney $all)" '*'
        foreach ($k in $order) { & $add "$(if ($k) { $k } else { '(bez objekta)' })  ·  $([int]$cnt[$k]) rač.  ·  $(Format-ORepMoney ([decimal]$sum[$k]))" $k }
        if ($null -eq $rd.Pick.SelectedItem) { $rd.Pick.SelectedIndex = 0 }
        $rd.Fill = $false
        $rd.Table = $dt
        $dt.DefaultView.Sort = 'Rb, Objekat, Datum, Broj'
        $rd.Grid.ItemsSource = $dt.DefaultView
        Update-ORepObrDocsFilter
        if ($rd.Grid.Items.Count -gt 0) { $rd.Grid.SelectedIndex = 0 }
    }
    catch { $rd.Fill = $false; Set-Msg $rd.Info ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $rd.Win $false }
}
function Update-ORepObrDocsFilter {
    $rd = $state.RepDocs
    if ($null -eq $rd -or $null -eq $rd.Table -or $null -eq $rd.Pick.SelectedItem) { return }
    $f = @(); $k = [string]$rd.Pick.SelectedItem.Tag; $q = $rd.Search.Text.Trim()
    if ($k -cne '*') { $f += "$(if ($rd.IsGrad) { 'Grad' } else { 'Objekat' }) = '$($k.Replace("'", "''"))'" }
    if ($q) { $f += (Get-RowLikeAny @('Broj', 'Vrsta', 'VrstaNaziv', 'Kupac', 'KupacNaziv', 'Objekat', 'Grad') $q) }
    $dv = $rd.Table.DefaultView
    Set-CerRowFilter $dv ($f -join ' AND ')
    $a = [decimal]0; $b = [decimal]0; foreach ($x in $dv) { $a += [decimal]$x['BezPDV']; $b += [decimal]$x['SaPDV'] }
    $txt = "Računa: $($dv.Count)" + $(if ($dv.Count -ne $rd.Table.Rows.Count) { " od $($rd.Table.Rows.Count)" } else { '' }) + "  ·  bez PDV: $(Format-ORepMoney $a)  ·  sa PDV: $(Format-ORepMoney $b)"
    if ($rd.More) { $txt += "  ·  prikazano prvih $RepDocsMax računa - izaberi kraći period" }
    Set-Msg $rd.Info $txt $(if ($rd.More) { 'err' } else { 'text' }) -NoToast
}
function Open-ORepObrDoc {
    $rd = $state.RepDocs
    $it = $rd.Grid.SelectedItem
    if ($it -isnot [System.Data.DataRowView]) { Set-Msg $rd.Info 'Izaberi račun u tabeli.' 'err'; return }
    $state.DocLastChanged = $false
    Show-ODocument 'D' ([string]$it['k']) $rd.Conn $rd.Win | Out-Null
    if ($state.DocLastChanged) { Update-ORepObrDocs }
}

function Split-ORepKlas([string]$text) {
    $cls = @($text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    return Split-OPatterns $cls
}

function Invoke-ORepRuleCheck {
    $r = $state.RepDlg
    $op = [Math]::Max(0, $r.RuStockOp.SelectedIndex)
    $sv = ConvertTo-ORepStock $r.RuStockVal.Text
    if ($op -gt 0 -and $null -eq $sv) { Set-Msg $r.RuCheckInfo 'Upiši vrijednost zalihe (npr. 2.0000).' 'err'; return }
    if ($null -eq $sv) { $sv = [decimal]0 }
    $k = Split-ORepKlas $r.RuKlas.Text
    if ($k.Exact.Count + $k.Pats.Count -eq 0) { Set-Msg $r.RuCheckInfo 'Upiši klasifikaciju.' 'err'; return }
    try {
        Invoke-OSql $r.Conn $sqlRepCount @{ '@cle' = (New-OXmlParam $k.Exact); '@clp' = (New-OXmlParam $k.Pats); '@skl' = (New-OXmlParam (Get-ORepZalObjects))
                                            '@aktivni' = [int]($r.RuAkt.IsChecked -eq $true); '@webshop' = [int]($r.RuWeb.IsChecked -eq $true)
                                            '@zakljucani' = [int]($r.RuLock.IsChecked -eq $true)
                                            '@uslov' = [int]$op; '@vr' = @{ Type = [System.Data.SqlDbType]::Decimal; Value = [decimal]$sv } } 'table' 120
        $t = $state.ORes.Tables[0].Rows[0]
        $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
        $all = [int]$t['Artikala']; $sa = [int]$t['SaZalihom']
        # koliko artikala ide u izvjestaj (kao na serveru); 0 = izvjestaj se ne salje
        $inRep = { param($row) if ($op -gt 0) { [int]$row['PoUslovu'] } elseif ($r.RuZal.IsChecked -eq $true) { [int]$row['SaZalihom'] } elseif ($r.RuBez.IsChecked -eq $true) { [int]$row['Artikala'] - [int]$row['SaZalihom'] } else { [int]$row['Artikala'] } }
        if ((& $inRep $t) -eq 0) {
            Set-Msg $r.RuCheckInfo "Nijedan artikal ne zadovoljava kriterijum - dok je tako, izvještaj se NE šalje (u logu: PRESKOČENO)." 'err'
            return
        }
        $grpTxt = ''
        if ($r.RuLayout.SelectedIndex -gt 0 -and (Get-ORepZDim $r) -eq 'pravilo') {
            # grupe / kartice po klasifikacijama iz pravila: broj artikala po svakoj stavci
            $parts = foreach ($e in @($r.RuKlas.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) {
                $ke = Split-ORepKlas $e
                Invoke-OSql $r.Conn $sqlRepCount @{ '@cle' = (New-OXmlParam $ke.Exact); '@clp' = (New-OXmlParam $ke.Pats); '@skl' = (New-OXmlParam (Get-ORepZalObjects))
                                                    '@aktivni' = [int]($r.RuAkt.IsChecked -eq $true); '@webshop' = [int]($r.RuWeb.IsChecked -eq $true)
                                                    '@zakljucani' = [int]($r.RuLock.IsChecked -eq $true)
                                                    '@uslov' = [int]$op; '@vr' = @{ Type = [System.Data.SqlDbType]::Decimal; Value = [decimal]$sv } } 'table' 120
                "$e`: $((& $inRep $state.ORes.Tables[0].Rows[0]).ToString('N0', $en))"
            }
            $grpTxt = '  ·  Po grupama: ' + (@($parts) -join ', ')
        }
        if ($op -gt 0) {
            Set-Msg $r.RuCheckInfo ("Artikala: $($all.ToString('N0', $en)); sa zalihom $($RepStockOps[$op].Sign) $($sv.ToString('0.0000', [System.Globalization.CultureInfo]::InvariantCulture)): " +
                                    "$(([int]$t['PoUslovu']).ToString('N0', $en)) (toliko ide u izvještaj).$grpTxt") 'text'
            return
        }
        Set-Msg $r.RuCheckInfo ("Artikala: $($all.ToString('N0', $en)), sa zalihom: $($sa.ToString('N0', $en)), bez zalihe: $(($all - $sa).ToString('N0', $en))" +
            $(if ($r.RuZal.IsChecked -eq $true) { ' (u izvještaju samo sa zalihom)' } elseif ($r.RuBez.IsChecked -eq $true) { ' (u izvještaju samo bez zalihe)' } else { '' }) + '.' + $grpTxt) 'text'
    } catch { Set-Msg $r.RuCheckInfo ('Greška: ' + $_.Exception.Message) 'err' }
}

# ---------- Vlastiti upit (SQL) (3.29) ----------
# acParametri: sql, tipNaziv, period (+ od / do), izgled ('GRUPE'), grupa, vrijednost (prazno = broj redova), ukupno, analitika, zbirno.
# Isto izvrsava Posalji-Izvjestaje.ps1 1.16.0 (Invoke-SqlReport). Provjera u Cer IT-u: najvise 5.000 redova.
$RepSqlPreviewRows = 5000
$RepSqlExample = @'
-- Primjer: prodaja po artiklu za period (@od - @do), najveća prva
SELECT si.acClassif AS Klasifikacija, mi.acIdent AS Ident, si.acName AS Naziv,
       SUM(mi.anQty) AS Kolicina, SUM(mi.anPVForPay) AS [Sa PDV]
FROM dbo.tHE_Move m
    JOIN dbo.tHE_MoveItem mi ON mi.acKey = m.acKey
    JOIN dbo.tHE_SetItem si ON si.acIdent = mi.acIdent
WHERE m.adDate >= @od AND m.adDate < @do
  AND m.acDocType LIKE '3%'
GROUP BY si.acClassif, mi.acIdent, si.acName
ORDER BY [Sa PDV] DESC
'@
function Get-ORepSqlTypeName([string]$json) {
    $p = (Get-ORepParams $json).Raw
    if ($null -ne $p -and $p.tipNaziv) { return ([string]$p.tipNaziv).Trim() }
    return ''
}
# Vlastiti tipovi za izbor novog izvjestaja: naziv tipa -> zadnje (najveci Id) pravilo sa tim nazivom, bilo kojeg tipa (3.32.0)
function Get-ORepSqlTemplates {
    $list = New-Object System.Collections.ArrayList
    $v = $orGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return , $list }
    $by = @{}
    foreach ($row in $v.Table.Select('', 'Id DESC')) {
        $tn = Get-ORepSqlTypeName ([string]$row['Parametri'])
        if (-not $tn -or $by.ContainsKey($tn.ToLower())) { continue }
        $by[$tn.ToLower()] = $true
        [void]$list.Add(@{ Id = [int]$row['Id']; Name = $tn; Rule = [string]$row['Naziv']; Tip = [string]$row['Tip'] })
    }
    return , $list
}
function Initialize-ORepSql($r, [string]$json) {
    $pp = Get-ORepParams $json; $p = $pp.Raw
    foreach ($pk in $RepPeriods.Keys) { [void]$r.RuSqlPeriod.Items.Add($RepPeriods[$pk]) }
    $r.RuSqlPeriod.SelectedIndex = [array]::IndexOf([string[]]@($RepPeriods.Keys), $pp.Period)
    if ($null -ne $pp.Od) { $r.TxtFromRuSql.Text = ([datetime]$pp.Od).ToString('dd.MM.yyyy') }
    if ($null -ne $pp.Do) { $r.TxtToRuSql.Text = ([datetime]$pp.Do).ToString('dd.MM.yyyy') }
    $r.RuSql.Text = $(if ($null -ne $p -and $p.sql) { [string]$p.sql } else { '' })
    foreach ($t in @('Obična tabela', 'Grupe po koloni (svaka svojom bojom)', 'Kartice po koloni (svaka grupa na svom listu)')) { [void]$r.RuSqlLayout.Items.Add($t) }
    $r.RuSqlLayout.SelectedIndex = $(if ($null -ne $p -and [string]$p.izgled -eq 'GRUPE') { 1 } elseif ($null -ne $p -and [string]$p.izgled -eq 'KARTICE') { 2 } else { 0 })
    $r.RuSqlGroup.Text = $(if ($null -ne $p -and $p.grupa) { [string]$p.grupa } else { '' })
    $r.RuSqlVal.Text = $(if ($null -ne $p -and $p.vrijednost) { [string]$p.vrijednost } else { $MailNoValue })
    $r.RuSqlTot.IsChecked = ($null -ne $p -and [bool]$p.ukupno); $r.RuSqlAna.IsChecked = $pp.Analitika; $r.RuSqlSum.IsChecked = ($null -ne $p -and [bool]$p.zbirno)
    # Kolona vazi za grupe, analitiku i sumarnu tabelu; Vrijednost samo za analitiku i sumarnu tabelu (3.30.0)
    $r.RuSqlLayout.Add_SelectionChanged({ Update-ORepSqlOptState })
    foreach ($cb in @($r.RuSqlAna, $r.RuSqlSum)) { $cb.Add_Checked({ Update-ORepSqlOptState }); $cb.Add_Unchecked({ Update-ORepSqlOptState }) }
    Initialize-ORepSqlCols $r $p                                              # 3.62.0: kolone u dokumentu
    Update-ORepSqlOptState
    $r.RuSqlRun.Add_Click({ Invoke-ORepSqlRun })
    $r.RuSqlTpl.Add_Click({
        $r = $state.RepDlg
        if ($r.RuSql.Text.Trim()) { Set-Msg $r.RuSqlInfo 'Polje upita nije prazno - primjer se upisuje samo u prazno polje.' 'err'; return }
        $r.RuSql.Text = $RepSqlExample; [void]$r.RuSql.Focus()
    })
    $r.RuSqlGrid.Add_AutoGeneratingColumn({
        param($s, $e)
        # nazivi kolona sa tackom, zagradama ili / : vezivanje preko indeksa (inace WPF ne nadje kolonu)
        if ($e.Column -is [System.Windows.Controls.DataGridBoundColumn]) {
            $e.Column.Binding = New-Object System.Windows.Data.Binding("[$($e.PropertyName)]")
            if ($e.PropertyType -eq [datetime]) { $e.Column.Binding.StringFormat = 'dd.MM.yyyy HH:mm' }
        }
        $e.Column.Header = $e.PropertyName
    })
    $r.RuSqlPeriod.Add_SelectionChanged({ $r = $state.RepDlg; Show-ORepPeriodDates $r.RuSqlPeriod $r.RuSqlDates $r.TxtFromRuSql $r.TxtToRuSql; Update-ORepSqlPeriodInfo; Update-ORepFileName })
    Show-ORepPeriodDates $r.RuSqlPeriod $r.RuSqlDates $r.TxtFromRuSql $r.TxtToRuSql
    Update-ORepSqlPeriodInfo
    $r.RuSqlInfo.Text = 'Klikni Pokreni upit da vidiš šta upit vraća (najviše 5.000 redova u provjeri).'
}
function Update-ORepSqlOptState {
    $r = $state.RepDlg
    if ($null -eq $r -or $r.Tip -ne 'SQL' -or $null -eq $r.RuSqlVal) { return }
    $grp = ($r.RuSqlLayout.SelectedIndex -ge 1); $ana = ($r.RuSqlAna.IsChecked -eq $true); $sum = ($r.RuSqlSum.IsChecked -eq $true)
    $r.RuSqlGroup.IsEnabled = ($grp -or $ana -or $sum)
    $r.RuSqlTot.IsEnabled = -not $grp
    $r.RuSqlVal.IsEnabled = ($ana -or $sum)
}
function Update-ORepSqlPeriodInfo {
    $r = $state.RepDlg
    if ($null -eq $r -or $r.Tip -ne 'SQL' -or $null -eq $r.RuSqlPeriodInfo) { return }
    $r.RuSqlPeriodInfo.Text = Format-ORepDlgPeriodInfo (Get-ORepDlgPeriod $r.RuSqlPeriod $r.TxtFromRuSql $r.TxtToRuSql)
}
# Pokreni upit: provjera (samo citanje), izvrsavanje sa @od / @do / @danas, rezultat u tabeli, kolone u izboru grupe i vrijednosti
function Invoke-ORepSqlRun {
    $r = $state.RepDlg
    $sql = $r.RuSql.Text
    $err = Test-ReadOnlySql $sql
    if ($err) { Set-Msg $r.RuSqlInfo $err 'err'; Set-Msg $r.RuCheckInfo $err 'err'; return }
    $dp = Get-ORepDlgPeriod $r.RuSqlPeriod $r.TxtFromRuSql $r.TxtToRuSql
    if ($dp.Err) { Set-Msg $r.RuSqlInfo "Period: $($dp.Err)" 'err'; return }
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        Invoke-OSql $r.Conn ("SET NOCOUNT ON; SET ROWCOUNT $RepSqlPreviewRows;`n" + $sql.Trim().TrimEnd(';') + "`n;SET ROWCOUNT 0;") @{
            '@od' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $dp.Per[0] }; '@do' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $dp.Per[1] }
            '@danas' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = (Get-Date).Date } } 'table' 300
    } catch {
        $msg = 'Greška u upitu: ' + $_.Exception.Message
        Set-Msg $r.RuSqlInfo $msg 'err'; Set-Msg $r.RuCheckInfo $msg 'err'; return
    }
    $sw.Stop()
    if ($null -eq $state.ORes -or $state.ORes.Tables.Count -eq 0) { Set-Msg $r.RuSqlInfo 'Upit nije vratio tabelu (rezultat).' 'err'; return }
    $t = $state.ORes.Tables[0]
    $r.SqlCols = @($t.Columns | ForEach-Object { $_.ColumnName })
    Update-ORepSqlColsCard $r                                                 # 3.62.0: kvacice za kolone rezultata
    $numT = @([byte], [int16], [int], [long], [decimal], [double], [single])
    $num = @($t.Columns | Where-Object { $numT -contains $_.DataType } | ForEach-Object { $_.ColumnName })
    $r.RuSqlGrid.ItemsSource = $null; $r.RuSqlGrid.Columns.Clear()
    $r.RuSqlGrid.ItemsSource = $t.DefaultView
    # kolone za grupe i vrijednost (zadrzi upisano ako jos postoji)
    $g = $r.RuSqlGroup.Text; $vv = $r.RuSqlVal.Text
    $r.RuSqlGroup.Items.Clear(); foreach ($c in $r.SqlCols) { if ($num -notcontains $c) { [void]$r.RuSqlGroup.Items.Add($c) } }
    $r.RuSqlVal.Items.Clear(); [void]$r.RuSqlVal.Items.Add($MailNoValue); foreach ($c in $num) { [void]$r.RuSqlVal.Items.Add($c) }
    $r.RuSqlGroup.Text = $(if ($g -and $r.SqlCols -contains $g) { $g } elseif ($r.RuSqlGroup.Items.Count -gt 0) { [string]$r.RuSqlGroup.Items[0] } else { '' })
    $r.RuSqlVal.Text = $(if ($vv -and $num -contains $vv) { $vv } else { $MailNoValue })
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $more = $(if ($t.Rows.Count -ge $RepSqlPreviewRows) { " (provjera prikazuje najviše $($RepSqlPreviewRows.ToString('N0', $en)); server šalje do 200.000)" } else { '' })
    $txt = "$($t.Rows.Count.ToString('N0', $en)) redova$more, $($r.SqlCols.Count) kolona, $([Math]::Round($sw.Elapsed.TotalSeconds, 1).ToString('0.0', $en)) s"
    $r.RuSqlResTitle.Text = "Rezultat: $($t.Rows.Count.ToString('N0', $en)) redova"
    if ($t.Rows.Count -eq 0) { Set-Msg $r.RuSqlInfo "$txt - dok je tako, izvještaj se NE šalje (u logu: PRESKOČENO)." 'err'; Set-Msg $r.RuCheckInfo 'Upit nije vratio nijedan red.' 'err'; return }
    Set-Msg $r.RuSqlInfo $txt 'ok' -NoToast
    Set-Msg $r.RuCheckInfo "Upit je u redu: $txt" 'text'
}
# Parametri vlastitog upita iz prozora: @{ P = ordered (za acParametri); Err }
function Get-ORepSqlParams {
    $r = $state.RepDlg
    $res = @{ P = [ordered]@{}; Err = '' }
    $sql = $r.RuSql.Text.Trim()
    $err = Test-ReadOnlySql $sql
    if ($err) { $res.Err = "Upit: $err"; return $res }
    $dp = Get-ORepDlgPeriod $r.RuSqlPeriod $r.TxtFromRuSql $r.TxtToRuSql
    if ($dp.Err) { $res.Err = "Period: $($dp.Err)"; return $res }
    $g = $r.RuSqlGroup.Text.Trim(); $v = $r.RuSqlVal.Text.Trim()
    if ($v -eq 'Broj redova' -or $v -eq $MailNoValue) { $v = '' }
    if ($r.RuSqlAna.IsChecked -ne $true -and $r.RuSqlSum.IsChecked -ne $true) { $v = '' }      # vrijednost vazi samo za analitiku i sumarnu tabelu
    $lay = ($r.RuSqlLayout.SelectedIndex -ge 1)                              # 1 = grupe, 2 = kartice (3.31.0)
    if (($lay -or $r.RuSqlAna.IsChecked -eq $true -or $r.RuSqlSum.IsChecked -eq $true) -and -not $g) { $res.Err = 'Izaberi kolonu za grupe, analitiku i sumarnu tabelu (prvo Pokreni upit).'; return $res }
    if ($null -ne $r.SqlCols -and $g -and $r.SqlCols -notcontains $g) { $res.Err = "Kolone '$g' nema u rezultatu upita (Pokreni upit ponovo)."; return $res }
    if ($null -ne $r.SqlCols -and $v -and $r.SqlCols -notcontains $v) { $res.Err = "Kolone '$v' nema u rezultatu upita (Pokreni upit ponovo)."; return $res }
    $res.P['sql'] = $sql
    $res.P['period'] = $dp.Key
    if ($dp.Key -eq 'OPCIONO') { $res.P['od'] = $dp.Od.ToString('yyyy-MM-dd'); $res.P['do'] = $dp.Do.ToString('yyyy-MM-dd') }
    if ($lay) { $res.P['izgled'] = $(if ($r.RuSqlLayout.SelectedIndex -eq 2) { 'KARTICE' } else { 'GRUPE' }) }
    if ($g) { $res.P['grupa'] = $g }
    if ($v) { $res.P['vrijednost'] = $v }
    if ($r.RuSqlTot.IsChecked -eq $true -and -not $lay) { $res.P['ukupno'] = $true }
    if ($r.RuSqlAna.IsChecked -eq $true) { $res.P['analitika'] = $true }
    if ($r.RuSqlSum.IsChecked -eq $true) { $res.P['zbirno'] = $true }
    $skip = Get-ORepSqlSkip $r                                                # 3.62.0: kolone koje se ne prikazuju
    if ($null -ne $r.SqlCols -and $r.QCC.Boxes.Count -gt 0 -and $skip.Count -ge @($r.SqlCols).Count) { $res.Err = 'Izaberi bar jednu kolonu u dokumentu.'; return $res }
    if ($skip.Count -gt 0) { $res.P['bezKolona'] = $skip }
    return $res
}

# ---------- Prati artikal (3.58.0 / Posalji-Izvjestaje.ps1 1.26.0) ----------
# Pravilo prati izabrane artikle (acParametri.identi) i artikle iz klasifikacija (acKlasifikacije; Samo aktivni / Samo webshop vaze
# za artikle iz klasifikacija). Server salje promjene od prethodnog poslatog izvjestaja (prodaja, ulaz, narudzbe, zaliha, cijena,
# akcija, izmjene artikla); snimak stanja cuva u dbo._Izvjestaji_Pracenje (SETUP - Cer IT pracenje artikala). Prilog: PDF, Excel
# ili oba, kolone po izboru (i Slika artikla). acParametri: identi, dogadjaji, objekti, zalihaPo, zalihaGranica, cijenaPrag,
# format, orijentacija, izgled, slikaPx, bezPromjena, naslov, cc, tipNaziv; acKolone = kolone priloga.
$RepWatchEvents = [ordered]@{        # isti kljucevi i boje kao $WatchEvents u Posalji-Izvjestaje.ps1
    'PRODAJA'  = @{ Label = 'Prodaja';         Color = '#1D9E75'; Desc = 'Artikal je prodat ili vraćen: računi, otpremnice i ostale vrste prodaje iz izabranih objekata.' }
    'ULAZ'     = @{ Label = 'Ulaz na zalihu';  Color = '#378ADD'; Desc = 'Prijem, kalkulacija, prenos - svaki dokument u kome je izabrani objekat primalac.' }
    'NARUDZBA' = @{ Label = 'Narudžba';        Color = '#7F77DD'; Desc = 'Nova stavka narudžbenice za skladište iz izabranih objekata.' }
    'ZALIHA'   = @{ Label = 'Promjena zalihe'; Color = '#C77C12'; Desc = 'Zaliha se promijenila od prethodnog izvještaja: nestalo, ponovo na zalihi, povećanje, smanjenje.' }
    'CIJENA'   = @{ Label = 'Promjena cijene'; Color = '#D85A30'; Desc = 'Nova, uklonjena ili promijenjena cijena sa PDV u objektima (sniženje / poskupljenje u %).' }
    'AKCIJA'   = @{ Label = 'Akcija';          Color = '#C2185B'; Desc = 'Akcijski popust: nova akcija, kraj akcije, drugi popust ili trajanje.' }
    'ARTIKAL'  = @{ Label = 'Izmjena artikla'; Color = '#5B6B7F'; Desc = 'Naziv, klasifikacija, aktivan, webshop, zaključana cijena, slika.' }
}
$RepWatchDefaultEvents = @('PRODAJA', 'ZALIHA', 'CIJENA', 'AKCIJA')
# kolone priloga: isti kljucevi kao $WatchCols u skripti
$RepWatchCols = [ordered]@{
    'Dogadjaj' = 'Događaj'; 'Ident' = 'Ident'; 'Slika' = 'Slika artikla'; 'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'; 'JM' = 'Jedinica mjere'
    'Objekat' = 'Objekat'; 'Opis' = 'Opis promjene'; 'Staro' = 'Staro (prije)'; 'Novo' = 'Novo (sada)'; 'Razlika' = 'Razlika'; 'RazlikaPct' = 'Promjena %'
    'Dokument' = 'Broj dokumenta'; 'Vrsta' = 'Vrsta dokumenta'; 'Datum' = 'Datum dokumenta'; 'Partner' = 'Kupac / dobavljač'; 'Kolicina' = 'Količina'
    'Cijena' = 'Cijena na stavci'; 'Vrijednost' = 'Vrijednost (sa PDV)'; 'ZalihaSada' = 'Zaliha sada'; 'CijenaSada' = 'Cijena sada (sa PDV)'
    'Brend' = 'Brend (atribut)'; 'Proizvodjac' = 'Proizvođač'; 'Dobavljac' = 'Primarni dobavljač'; 'Barkod' = 'Barkod'; 'Korisnik' = 'Korisnik (ko je mijenjao)'
    'Vrijeme' = 'Vrijeme promjene'
}
$RepWatchDefaultCols = @('Dogadjaj', 'Ident', 'Slika', 'Naziv', 'Objekat', 'Opis', 'Staro', 'Novo', 'Dokument', 'Partner', 'Kolicina', 'Vrijednost', 'Vrijeme')
$RepWatchLayouts = [ordered]@{ 'DOGADJAJ' = 'Grupe po događaju'; 'ARTIKAL' = 'Grupe po artiklu'; 'OBICNA' = 'Obična tabela' }
$RepWatchFormats = [ordered]@{ 'PDF' = 'PDF'; 'XLSX' = 'Excel'; 'OBA' = 'PDF i Excel' }
$RepWatchMaxArt = 5000                                       # kao $WatchMaxArt u skripti
$RepWatchNeed = [version]'1.26.0'
$sqlRepArtPick = Get-CerText 'sql\RepArtPick.sql'
$sqlRepWatchCheck = Get-CerText 'sql\RepWatchCheck.sql'
$repArtPickXaml = Get-CerText 'xaml\repArtPick.xaml'
$RepWatchInv = [System.Globalization.CultureInfo]::InvariantCulture
$RepWatchCul = [System.Globalization.CultureInfo]::GetCultureInfo('de-DE')

function Get-ORepWatchParams([string]$json) {
    $p = $null
    if ($json) { try { $p = $json | ConvertFrom-Json } catch { $p = $null } }
    $w = @{ Identi = @(); Dog = @($RepWatchDefaultEvents); Objekti = @(); ZalPo = 'OBJEKAT'; ZalGr = $null; CijPrag = [decimal]0
            Format = 'PDF'; Polozeno = $true; Izgled = 'DOGADJAJ'; SlikaPx = 40; Prazno = $false; Raw = $p }
    if ($null -eq $p) { return $w }
    if ($p.identi) { $w.Identi = @(@($p.identi) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } | Select-Object -Unique) }
    if ($p.dogadjaji) {
        $d = @(@($p.dogadjaji) | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $RepWatchEvents.Contains($_) } | Select-Object -Unique)
        if ($d.Count -gt 0) { $w.Dog = $d }
    }
    if ($p.objekti) { $w.Objekti = @(@($p.objekti) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ }) }
    if ([string]$p.zalihaPo -eq 'UKUPNO') { $w.ZalPo = 'UKUPNO' }
    if ($null -ne $p.zalihaGranica -and "$($p.zalihaGranica)" -ne '') { try { $w.ZalGr = [decimal]$p.zalihaGranica } catch { $w.ZalGr = $null } }
    if ($p.cijenaPrag) { try { $w.CijPrag = [Math]::Abs([decimal]$p.cijenaPrag) } catch { } }
    if ($RepWatchFormats.Contains([string]$p.format)) { $w.Format = [string]$p.format }
    if ([string]$p.orijentacija -eq 'USPRAVNO') { $w.Polozeno = $false }
    if ($RepWatchLayouts.Contains([string]$p.izgled)) { $w.Izgled = [string]$p.izgled }
    if ($p.slikaPx) { try { $w.SlikaPx = [Math]::Max(24, [Math]::Min(200, [int]$p.slikaPx)) } catch { } }
    if ($p.bezPromjena) { $w.Prazno = $true }
    return $w
}
# acKolone pravila Prati artikal (kljucevi; prazno = osnovne)
function Format-ORepWatchCols([string]$keys) {
    $k = @(($keys -split '[,;\s]+') | Where-Object { $RepWatchCols.Contains($_) })
    if ($k.Count -eq 0) { $k = $RepWatchDefaultCols }
    return (@($RepWatchCols.Keys | Where-Object { $k -contains $_ })) -join ', '
}
# Kratak opis pravila u tabeli (kolona Detalji)
function Get-ORepWatchDetails($row) {
    $wp = Get-ORepWatchParams ([string]$row['Parametri'])
    $parts = New-Object System.Collections.ArrayList
    if ($null -ne $wp.Raw -and $wp.Raw.tipNaziv) { [void]$parts.Add($RepTypes['PRATI'].Label) }
    if ($wp.Identi.Count -gt 0) {
        $f = @($wp.Identi | Select-Object -First 3) -join ', '
        [void]$parts.Add("artikli: $($wp.Identi.Count)" + $(if ($wp.Identi.Count -le 3) { " ($f)" } else { " ($f, ...)" }))
    }
    $kl = [string]$row['Klasifikacije']
    if ($kl.Trim()) { [void]$parts.Add("klasifikacije: $(if ($kl.Length -gt 30) { $kl.Substring(0, 29) + '…' } else { $kl.Trim() })") }
    [void]$parts.Add((@($wp.Dog | ForEach-Object { $RepWatchEvents[$_].Label.ToLower() }) -join ', '))
    [void]$parts.Add($RepWatchFormats[$wp.Format])
    if ($wp.Objekti.Count -gt 0) { [void]$parts.Add("objekti: $($wp.Objekti.Count)") }
    if ($wp.Prazno) { [void]$parts.Add('i bez promjena') }
    $cc = $(if ($null -ne $wp.Raw -and $wp.Raw.cc) { @(([string]$wp.Raw.cc -split '[,;\s]+') | Where-Object { $_ }).Count } else { 0 })
    if ($cc -gt 0) { [void]$parts.Add("cc: $cc") }
    return $parts -join '  ·  '
}
function Format-ORepWatchNum($v, [int]$dec = 2) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    $s = ([decimal]$v).ToString('N' + $dec, $RepWatchCul)
    if ($dec -gt 0) { $s = $s.TrimEnd('0').TrimEnd(',') }
    return $s
}
function Get-ORepWatchWord([int]$n) {
    if (($n % 10) -eq 1 -and ($n % 100) -ne 11) { return 'artikal' }
    if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return 'artikla' }
    return 'artikala'
}
# Tabela artikala u pracenju (prozor pravila i izbor artikala): kolone i slike
function New-ORepWatchTable {
    $t = New-Object System.Data.DataTable
    foreach ($c in @(@('Oznaci', [bool]), @('Ident', [string]), @('Naziv', [string]), @('Klasifikacija', [string]), @('JM', [string]), @('Aktivan', [string]),
                     @('Webshop', [string]), @('SlikaB', [int]), @('Zaliha', [decimal]), @('Cijena', [decimal]), @('Pracenje', [string]))) {
        [void]$t.Columns.Add($c[0], $c[1])
    }
    return , $t
}
function Add-ORepWatchColumns($grid, $win, [switch]$Pick) {
    $pic = New-Object System.Windows.Controls.DataGridTemplateColumn
    $pic.Header = 'Slika'
    $pic.CellTemplate = $win.FindResource('PicCell')
    $pic.HeaderStyle = $win.FindResource('HdrCenter')
    $pic.Width = New-Object System.Windows.Controls.DataGridLength(58)
    $pic.CanUserResize = $false; $pic.CanUserSort = $false; $pic.IsReadOnly = $true
    [void]$grid.Columns.Add($pic)
    $specs = @(
        @{ Path = 'Ident';         Head = 'Ident';          W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Naziv';         Head = 'Naziv';          W = 2.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Klasifikacija'; Head = 'Klasifikacija';  W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' })
    if ($Pick) { $specs += @{ Path = 'JM'; Head = 'JM'; W = 0.4; Cell = 'CellCenter'; Hdr = 'HdrCenter' } }
    $specs += @(
        @{ Path = 'Zaliha';        Head = 'Zaliha';         W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
        @{ Path = 'Cijena';        Head = 'Cijena';         W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' })
    if ($Pick) {
        $specs += @(
            @{ Path = 'Aktivan';   Head = 'Aktivan';        W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Pracenje';  Head = 'Praćenje';       W = 0.8;  Cell = 'CellLeft';   Hdr = 'HdrLeft' })
    }
    foreach ($sp in $specs) { [void]$grid.Columns.Add((New-TextColumn $sp $win)) }
    return $pic
}
# Spisak identa / sifara / barkodova iz teksta (zarez, tacka-zarez, novi red; ili samo sifre sa brojevima odvojene razmakom)
function Get-ORepWatchList([string]$text) {
    $t = $text.Trim()
    if (-not $t) { return , @() }
    $tok = @($t -split '[,;\s]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($tok.Count -lt 2) { return , @() }
    $sep = ($t -match '[,;\r\n\t]')
    $codes = @($tok | Where-Object { $_ -match '^[A-Za-z0-9][A-Za-z0-9\-\./_]{1,29}$' -and $_ -match '\d' })
    if ($sep -and $codes.Count -eq $tok.Count) { return , @($tok | Select-Object -Unique) }
    if (-not $sep -and $codes.Count -eq $tok.Count) { return , @($tok | Select-Object -Unique) }
    if ($sep -and $codes.Count -ge [Math]::Ceiling($tok.Count * 0.8)) { return , @($codes | Select-Object -Unique) }
    return , @()
}
# Parametri pretrage artikala (kao Ctrl+K): @qv tacno, @qp pocinje sa, @t1..@t4 rijeci naziva
function Get-ORepWatchSearchParams([string]$q) {
    $q = $q.Trim()
    $qv = $null; $qp = $null; $t = @($null, $null, $null, $null)
    if ($q) {
        if ($q -notmatch '\s' -and $q.Length -le 50 -and -not $q.Contains('%')) { $qv = $q }
        if ($q.Contains('%')) { if ($q -match '^[A-Za-z0-9%][A-Za-z0-9\-\./_%]{1,39}$' -and $q.Replace('%', '').Length -ge 2) { $qp = ($q -replace '\[', '[[]' -replace '_', '[_]') } }
        elseif ($q -match '^[A-Za-z0-9][A-Za-z0-9\-\./_]{1,15}$') { $qp = (ConvertTo-CerLikeEsc $q) + '%' }
        $tk = @(($q -replace '%', ' ') -split '\s+' | Where-Object { $_.Length -ge 2 } | Select-Object -First 4)
        for ($i = 0; $i -lt $tk.Count; $i++) { $t[$i] = '%' + (ConvertTo-CerLikeEsc $tk[$i]) + '%' }
    }
    $nv = { param($v) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 120; Value = $v } }
    return @{ '@qv' = (New-OVarchar $qv 50); '@qp' = (New-OVarchar $qp 60); '@t1' = (& $nv $t[0]); '@t2' = (& $nv $t[1]); '@t3' = (& $nv $t[2]); '@t4' = (& $nv $t[3]) }
}
# Upit RepArtPick.sql: @{ Rows = DataTable (Oznaci, Ident, ...); Missing = identi kojih nema }
function Invoke-ORepArtQuery($conn, [string]$q, [string[]]$list, [string]$klas, [bool]$akt, [string[]]$objs, [int]$top) {
    $prm = Get-ORepWatchSearchParams $(if ($list.Count -gt 0) { '' } else { $q })
    $k = Split-ORepKlas $klas
    $prm['@lst'] = (New-OXmlParam @($list)); $prm['@cle'] = (New-OXmlParam $k.Exact); $prm['@clp'] = (New-OXmlParam $k.Pats)
    $prm['@akt'] = [int]$akt; $prm['@skl'] = (New-OXmlParam @($objs)); $prm['@top'] = [int]$top
    Invoke-OSql $conn $sqlRepArtPick $prm 'table' 90
    $ds = $state.ORes
    $miss = @(); if ($ds.Tables.Count -gt 1) { $miss = @($ds.Tables[1].Rows | ForEach-Object { [string]$_['Ident'] }) }
    $dt = $ds.Tables[0]
    $dt.Columns['Oznaci'].ReadOnly = $false
    if (-not $dt.Columns.Contains('Pracenje')) { [void]$dt.Columns.Add('Pracenje', [string]) }
    return @{ Rows = $dt; Missing = $miss }
}

# ---------- prozor pravila: inicijalizacija ----------
function Initialize-ORepWatch($r, [string]$parJson, $src) {
    $w = $r.Win
    $wp = Get-ORepWatchParams $parJson
    $r.WP = $wp
    # artikli iz klasifikacija
    if ($null -ne $src) {
        $r.RuWKlas.Text = [string]$src['Klasifikacije']
        $r.RuWAkt.IsChecked = [bool]$src['SamoAktivniBit']; $r.RuWWeb.IsChecked = [bool]$src['SamoWebshopBit']
    } else { $r.RuWAkt.IsChecked = $true; $r.RuWWeb.IsChecked = $false }
    # sta se prati: red po dogadjaju (kvacica sa bojom, opis); ispod Zalihe i Cijene njihova podesavanja
    $r.WEv = [ordered]@{}
    $zalOpts = $r.RuWZalOpts; $cijOpts = $r.RuWCijOpts
    foreach ($pp in @($zalOpts, $cijOpts)) { $par = $pp.Parent; if ($null -ne $par) { $par.Children.Remove($pp) } }
    foreach ($k in $RepWatchEvents.Keys) {
        $ev = $RepWatchEvents[$k]
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0)
        $hd = New-Object System.Windows.Controls.StackPanel; $hd.Orientation = 'Horizontal'
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 9; $dot.Height = 9; $dot.Fill = (ConvertTo-ORepBrush $ev.Color); $dot.Margin = New-Object System.Windows.Thickness(0, 1, 8, 0); $dot.VerticalAlignment = 'Center'
        $lb = New-Object System.Windows.Controls.TextBlock; $lb.Text = $ev.Label; $lb.FontWeight = 'SemiBold'; $lb.VerticalAlignment = 'Center'
        [void]$hd.Children.Add($dot); [void]$hd.Children.Add($lb)
        $cb.Content = $hd
        $cb.IsChecked = ($wp.Dog -contains $k)
        $cb.Tag = $k
        $cb.Add_Click({ Update-ORepWatchState })
        $ds = New-Object System.Windows.Controls.TextBlock
        $ds.Text = $ev.Desc; $ds.FontSize = 11.5; $ds.TextWrapping = 'Wrap'; $ds.Margin = New-Object System.Windows.Thickness(26, 2, 0, 6)
        $ds.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$r.RuWEvents.Children.Add($cb); [void]$r.RuWEvents.Children.Add($ds)
        if ($k -eq 'ZALIHA') { [void]$r.RuWEvents.Children.Add($zalOpts) }
        if ($k -eq 'CIJENA') { [void]$r.RuWEvents.Children.Add($cijOpts) }
        $r.WEv[$k] = $cb
    }
    $r.RuWEvAll.Add_Click({ foreach ($cb in $state.RepDlg.WEv.Values) { $cb.IsChecked = $true }; Update-ORepWatchState })
    $r.RuWEvNone.Add_Click({ foreach ($cb in $state.RepDlg.WEv.Values) { $cb.IsChecked = $false }; Update-ORepWatchState })
    if ($wp.ZalPo -eq 'UKUPNO') { $r.RuWZalSum.IsChecked = $true } else { $r.RuWZalObj.IsChecked = $true }
    $r.RuWZalGrOn.IsChecked = ($null -ne $wp.ZalGr)
    if ($null -ne $wp.ZalGr) { $r.RuWZalGr.Text = ([decimal]$wp.ZalGr).ToString('0.###', $RepWatchInv) }
    $r.RuWCijPragOn.IsChecked = ($wp.CijPrag -gt 0)
    if ($wp.CijPrag -gt 0) { $r.RuWCijPrag.Text = ([decimal]$wp.CijPrag).ToString('0.##', $RepWatchInv) }
    foreach ($c in @($r.RuWZalGrOn, $r.RuWCijPragOn, $r.RuWZalObj, $r.RuWZalSum)) { $c.Add_Click({ Update-ORepWatchState }) }
    $r.RuWEmptyToo.IsChecked = $wp.Prazno
    # dokument u prilogu
    switch ($wp.Format) { 'XLSX' { $r.RuWFmtXlsx.IsChecked = $true } 'OBA' { $r.RuWFmtBoth.IsChecked = $true } default { $r.RuWFmtPdf.IsChecked = $true } }
    foreach ($c in @($r.RuWFmtPdf, $r.RuWFmtXlsx, $r.RuWFmtBoth, $r.RuWFmtNone)) { $c.Add_Checked({ Update-ORepWatchState; Update-ORepFileName }) }
    foreach ($l in $RepWatchLayouts.Values) { [void]$r.RuWLayout.Items.Add($l) }
    $r.RuWLayout.SelectedIndex = [Math]::Max(0, [array]::IndexOf([string[]]@($RepWatchLayouts.Keys), $wp.Izgled))
    $r.RuWLayout.ToolTip = "Grupe po događaju: prodaja, ulaz, zaliha... svaka grupa sa naslovom i bojom.`nGrupe po artiklu: sve promjene jednog artikla zajedno.`nObična tabela: redovi jedan ispod drugog."
    foreach ($o in @('Položena (šira tabela)', 'Uspravna')) { [void]$r.RuWOrient.Items.Add($o) }
    $r.RuWOrient.SelectedIndex = $(if ($wp.Polozeno) { 0 } else { 1 })
    Initialize-APicSizeCombo $r.RuWPicSize { Update-ORepWatchState } $wp.SlikaPx -NoNone
    # kolone priloga
    $sel = @((Format-ORepWatchCols $(if ($null -ne $src) { [string]$src['KoloneKljucevi'] } else { '' })) -split ', ')
    $r.WCols = [ordered]@{}
    foreach ($k in $RepWatchCols.Keys) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $RepWatchCols[$k]; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4)
        if ($k -eq 'Ident') { $cb.IsChecked = $true; $cb.IsEnabled = $false } else { $cb.IsChecked = ($sel -contains $k) }
        if ($k -eq 'Slika') { $cb.FontWeight = 'SemiBold'; $cb.ToolTip = 'Slika artikla u svakom redu (PDF i Excel)' }
        $cb.Add_Click({ Update-ORepWatchState })
        [void]$r.RuWCols.Children.Add($cb)
        $r.WCols[$k] = $cb
    }
    $r.RuWColsBase.Add_Click({ foreach ($k in @($state.RepDlg.WCols.Keys)) { if ($k -ne 'Ident') { $state.RepDlg.WCols[$k].IsChecked = ($RepWatchDefaultCols -contains $k) } }; Update-ORepWatchState })
    $r.RuWColsAll.Add_Click({ foreach ($cb in $state.RepDlg.WCols.Values) { $cb.IsChecked = $true }; Update-ORepWatchState })
    # objekti
    $r.WObj = New-ORepObjPicker $w $r.RuWObjHost $(if ($wp.Objekti.Count -gt 0) { 'LIST' } else { 'DEF' }) ([string[]]$wp.Objekti) '' $null $null { Update-ORepWatchState }
    # artikli u pracenju: tabela sa slikom
    $r.WTable = New-ORepWatchTable
    $r.WPicCol = Add-ORepWatchColumns $r.RuWGrid $w
    $r.RuWGrid.ItemsSource = $r.WTable.DefaultView
    Register-APicGrid $r.RuWGrid { $state.ORConn } $r.WPicCol
    $w.Add_Closed({ param($s, $e) Unregister-APicGrid ($s.FindName('RuWGrid')) })
    $r.RuWSearch.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-ORepWatchFind }
    })
    $r.RuWFind.Add_Click({ Invoke-ORepWatchFind })
    $r.RuWRemove.Add_Click({ Remove-ORepWatchRows })
    $r.RuWClear.Add_Click({
        $r = $state.RepDlg
        $n = $r.WTable.Rows.Count
        if ($n -eq 0) { return }
        if ($n -gt 3 -and -not (Show-Confirm $r.Win 'Prati artikal' "Ukloniti svih $n artikala iz praćenja?" 'Ukloni sve' $true)) { return }
        $r.WTable.Rows.Clear(); Update-ORepWatchState
    })
    $r.RuWGrid.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Delete') { $e.Handled = $true; Remove-ORepWatchRows } })
    $r.RuWKlas.Add_TextChanged({ Update-ORepWatchState })
    foreach ($c in @($r.RuWAkt, $r.RuWWeb)) { $c.Add_Click({ Update-ORepWatchState }) }
    foreach ($tb in @($r.RuWSearch, $r.RuWKlas)) { Add-OClearButton $tb $w }
    # sacuvani identi: naziv, zaliha i slika iz baze (redoslijed kao u pravilu)
    if ($wp.Identi.Count -gt 0) {
        try {
            $q = Invoke-ORepArtQuery $r.Conn '' ([string[]]$wp.Identi) '' $false ([string[]](Get-ORepObjPicked $r.WObj)) ($wp.Identi.Count + 50)
            $byId = @{}
            foreach ($x in $q.Rows.Rows) { $byId[([string]$x['Ident']).Trim().ToUpperInvariant()] = $x }
            foreach ($id in $wp.Identi) {
                $x = $byId[$id.ToUpperInvariant()]
                $nr = $r.WTable.NewRow()
                $nr['Oznaci'] = $false; $nr['Ident'] = $id
                if ($null -ne $x) { foreach ($c in @('Naziv', 'Klasifikacija', 'JM', 'Aktivan', 'Webshop', 'SlikaB', 'Zaliha', 'Cijena')) { $nr[$c] = $x[$c] } }
                else { $nr['Naziv'] = '(nema u šifarniku artikala)'; $nr['SlikaB'] = 0 }
                $r.WTable.Rows.Add($nr)
            }
        } catch {
            foreach ($id in $wp.Identi) { $nr = $r.WTable.NewRow(); $nr['Oznaci'] = $false; $nr['Ident'] = $id; $nr['SlikaB'] = 0; $r.WTable.Rows.Add($nr) }
            Set-Msg $r.RuStatus ('Podaci o artiklima se ne mogu učitati: ' + $_.Exception.Message) 'err' -NoToast
        }
    }
    $r.RuWHow.Text = ("Svaki izvještaj donosi promjene od prethodnog poslatog izvještaja ovog pravila (po rasporedu ili Pošalji odmah). " +
                      "Prvi izvještaj je početno stanje artikala (zaliha, cijena) i prodaja / ulazi od tog dana; isto važi za artikal koji se kasnije doda u praćenje.`n" +
                      "Pregled mejla i slanje na drugu adresu ne pomjeraju praćenje. Bez promjena se izvještaj ne šalje (osim ako je uključeno Pošalji i kad nema promjena).`n" +
                      "Šalje server: Posalji-Izvjestaje.ps1 $RepWatchNeed ili novija; stanje praćenja je u tabelama iz SETUP - Cer IT pracenje artikala.sql.")
    Update-ORepWatchState
}
# Stanje prozora: broj artikala, podesavanja koja vaze samo uz izabrani dogadjaj / format / kolonu, opisi
function Update-ORepWatchState {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.WTable -or $null -eq $r.WEv) { return }
    $n = $r.WTable.Rows.Count
    $klas = $r.RuWKlas.Text.Trim()
    $r.RuWCount.Text = $(if ($n -gt 0) { "$n $(Get-ORepWatchWord $n)" } else { '0 izabranih' }) + $(if ($klas) { ' + klasifikacije' } else { '' })
    Show-Visible $r.RuWEmpty ($n -eq 0)
    $r.RuWRemove.IsEnabled = ($n -gt 0); $r.RuWClear.IsEnabled = ($n -gt 0)
    $objs = Get-ORepObjPicked $r.WObj
    $r.RuWListInfo.Text = $(if ($n -gt 0) { "Zaliha: zbir $(if ($objs.Count -eq 1) { 'objekta ' + $objs[0] } else { "$($objs.Count) izabranih objekata" })  ·  cijena sa PDV iz šifarnika" } else { '' })
    $zalOn = ($r.WEv['ZALIHA'].IsChecked -eq $true); $cijOn = ($r.WEv['CIJENA'].IsChecked -eq $true)
    $r.RuWZalOpts.IsEnabled = $zalOn; $r.RuWZalOpts.Opacity = $(if ($zalOn) { 1.0 } else { 0.45 })
    $r.RuWCijOpts.IsEnabled = $cijOn; $r.RuWCijOpts.Opacity = $(if ($cijOn) { 1.0 } else { 0.45 })
    $r.RuWZalGr.IsEnabled = ($zalOn -and $r.RuWZalGrOn.IsChecked -eq $true)
    $r.RuWCijPrag.IsEnabled = ($cijOn -and $r.RuWCijPragOn.IsChecked -eq $true)
    $fmt = Get-ORepWatchFormat $r
    $no = Test-ORepNoAtt $r; Set-ORepNoAttTbl $r $no; Update-ORepMail $r          # 4.14.0
    Show-Visible $r.RuWFmtHint (-not $no)
    Show-Visible $r.RuWOrientPanel ($fmt -ne 'XLSX' -and -not $no)
    $pic = ($r.WCols['Slika'].IsChecked -eq $true)
    Show-Visible $r.RuWPicPanel ($pic -and -not $no)
    $r.RuWFmtHint.Text = $(switch ($fmt) {
        'XLSX' { 'Excel sa svim promjenama: brojevi i datumi kao vrijednosti (filter, sortiranje, zbir).' }
        'OBA'  { 'Dva priloga u istom mejlu: PDF za čitanje (i na telefonu) i Excel za dalju obradu.' }
        default { 'PDF za čitanje i štampu (i na telefonu): naslov, period, grupe u bojama, zaglavlje kolona na svakoj strani.' } })
    $nc = @($r.WCols.Values | Where-Object { $_.IsChecked -eq $true }).Count
    $r.RuWColsHint.Text = "Izabrano kolona: $nc" + $(if ($fmt -ne 'XLSX' -and $nc -gt 14) { '  ·  za PDF je preglednije do 14 kolona (ili uspravna strana sa manje kolona)' } elseif ($pic) { '  ·  slika artikla u svakom redu' } else { '' })
}
function Get-ORepWatchFormat($r) {
    if ($r.RuWFmtXlsx.IsChecked -eq $true) { return 'XLSX' }
    if ($r.RuWFmtBoth.IsChecked -eq $true) { return 'OBA' }
    return 'PDF'
}
function Remove-ORepWatchRows {
    $r = $state.RepDlg
    $sel = @($r.RuWGrid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row })
    if ($sel.Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi red (ili više redova uz Ctrl / Shift) koji se uklanja iz praćenja.' 'err' -NoToast; return }
    foreach ($x in $sel) { $r.WTable.Rows.Remove($x) }
    Update-ORepWatchState
    Set-Msg $r.RuStatus "Uklonjeno iz praćenja: $($sel.Count)." 'muted' -NoToast
}
# Enter / lupa: izbor artikala (jedan ili vise) i upis u spisak za pracenje
function Invoke-ORepWatchFind {
    $r = $state.RepDlg
    $have = @{}
    foreach ($x in $r.WTable.Rows) { $have[([string]$x['Ident']).Trim().ToUpperInvariant()] = 1 }
    $picked = Show-ORepArtPicker $r.Win $r.Conn $r.RuWSearch.Text ([string[]](Get-ORepObjPicked $r.WObj)) $have
    if ($null -eq $picked -or @($picked).Count -eq 0) { [void]$r.RuWSearch.Focus(); return }
    $added = 0
    foreach ($x in @($picked)) {
        $id = ([string]$x['Ident']).Trim()
        if (-not $id -or $have.ContainsKey($id.ToUpperInvariant())) { continue }
        if ($r.WTable.Rows.Count -ge $RepWatchMaxArt) { break }
        $nr = $r.WTable.NewRow()
        foreach ($c in @('Ident', 'Naziv', 'Klasifikacija', 'JM', 'Aktivan', 'Webshop', 'SlikaB', 'Zaliha', 'Cijena')) { $nr[$c] = $x[$c] }
        $nr['Oznaci'] = $false
        $r.WTable.Rows.Add($nr)
        $have[$id.ToUpperInvariant()] = 1
        $added++
    }
    $r.RuWSearch.Text = ''
    Update-ORepWatchState
    if ($added -gt 0) {
        $last = $r.WTable.DefaultView[$r.WTable.DefaultView.Count - 1]
        $r.RuWGrid.ScrollIntoView($last); $r.RuWGrid.SelectedItem = $last
        Set-Msg $r.RuStatus "Dodato u praćenje: $added (ukupno $($r.WTable.Rows.Count))." 'ok' -NoToast
    }
    [void]$r.RuWSearch.Focus()
}

# ---------- prozor: izbor artikala (vise, sa kvacicama) ----------
# $have = identi koji se vec prate (UPPER -> 1). Vraca oznacene redove (DataRow) koji se jos ne prate ili $null.
# $purpose (3.60.0): PRATI (praćenje) ili PRODAJA (artikli izvještaja prodaje) - tekstovi prozora
function Show-ORepArtPicker($owner, $conn, [string]$text, [string[]]$objs, $have, [string]$purpose = 'PRATI') {
    $w = New-WpfWindow $repArtPickXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $p = @{ Win = $w; Conn = $conn; Objs = $objs; Have = $have; Result = $null
            OkTxt = 'Dodaj u praćenje'; HaveTxt = 'već se prati'; Where = 'praćenje' }
    if ($purpose -eq 'PRODAJA') { $p.OkTxt = 'Dodaj u izvještaj'; $p.HaveTxt = 'već je u spisku'; $p.Where = 'izvještaj' }
    foreach ($n in @('ApSearch', 'ApFindIcon', 'ApKlas', 'ApAkt', 'ApFind', 'ApGrid', 'ApEmpty', 'ApEmptyText', 'ApAll', 'ApNone', 'ApInfo', 'ApOk', 'ApTitle', 'ApSub')) { $p[$n] = $w.FindName($n) }
    if ($purpose -eq 'PRODAJA') {
        $w.Title = 'Cer IT - Izbor artikala za izvještaj'
        if ($null -ne $p.ApTitle) { $p.ApTitle.Text = 'Izbor artikala za izvještaj' }
        if ($null -ne $p.ApSub) { $p.ApSub.Text = 'Klik na red označava / poništava artikal (Space isto). Dvostruki klik ili Enter dodaje označene u izvještaj.' }
        $p.ApOk.Content = $p.OkTxt
    }
    $state.ArtPick = $p
    $p.Master = New-OCheckColumn $p.ApGrid $w
    $p.PicCol = Add-ORepWatchColumns $p.ApGrid $w -Pick
    if ($purpose -eq 'PRODAJA') { foreach ($c in $p.ApGrid.Columns) { if ([string]$c.Header -eq 'Praćenje') { $c.Header = 'U spisku' } } }
    Register-APicGrid $p.ApGrid { $state.ORConn } $p.PicCol
    $w.Add_Closed({ param($s, $e) Unregister-APicGrid ($s.FindName('ApGrid')) })
    $p.ApSearch.Text = $text.Trim()
    foreach ($tb in @($p.ApSearch, $p.ApKlas)) { Add-OClearButton $tb $w }
    $p.ApFind.Add_Click({ Update-ORepArtPick })
    $p.ApFindIcon.Add_Click({ Update-ORepArtPick })
    foreach ($tb in @($p.ApSearch, $p.ApKlas)) {
        $tb.Add_PreviewKeyDown({
            param($s, $e)
            $p = $state.ArtPick
            if ($e.Key -eq 'Return') { $e.Handled = $true; Update-ORepArtPick }
            elseif ($e.Key -eq 'Down' -and $p.ApGrid.Items.Count -gt 0) { $e.Handled = $true; if ($p.ApGrid.SelectedIndex -lt 0) { $p.ApGrid.SelectedIndex = 0 }; [void]$p.ApGrid.Focus() }
        })
    }
    # klik na red = oznaci / ponisti (klik na sliku otvara sliku); Space = isto za izabrane redove; Enter / dvostruki klik = dodaj
    $p.ApGrid.Add_PreviewMouseLeftButtonDown({
        param($s, $e)
        $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
        if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
        $img = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.Image])
        if ($null -ne $img -and [string]$img.Tag -eq 'CerPic') { return }
        if ($e.ClickCount -ge 2) { Set-Check $row.Item $true; $e.Handled = $true; Complete-ORepArtPick; return }
        Set-Check $row.Item (-not [bool]($row.Item['Oznaci'] -eq $true))
        Update-ORepArtPickInfo
    })
    $p.ApGrid.Add_PreviewKeyDown({
        param($s, $e)
        $p = $state.ArtPick
        if ($e.Key -eq 'Space') {
            $e.Handled = $true
            $items = @($p.ApGrid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] })
            $on = (@($items | Where-Object { $_['Oznaci'] -ne $true }).Count -gt 0)
            foreach ($it in $items) { Set-Check $it $on }
            Update-ORepArtPickInfo
        } elseif ($e.Key -eq 'Return') { $e.Handled = $true; Complete-ORepArtPick }
    })
    $p.Master.Add_Click({ $p = $state.ArtPick; Set-ORepArtPickAll ((Get-OCheckedCount $p.ApGrid) -ne (Get-ORowCount $p.ApGrid)) })
    $p.ApAll.Add_Click({ Set-ORepArtPickAll $true })
    $p.ApNone.Add_Click({ Set-ORepArtPickAll $false })
    $p.ApOk.Add_Click({ Complete-ORepArtPick })
    $w.Add_ContentRendered({
        $p = $state.ArtPick
        if ($p.ApSearch.Text) { Update-ORepArtPick } else { Update-ORepArtPickInfo }
        if ($p.ApGrid.Items.Count -gt 0) { [void]$p.ApGrid.Focus() } else { [void]$p.ApSearch.Focus(); $p.ApSearch.CaretIndex = $p.ApSearch.Text.Length }
    })
    [void]$w.ShowDialog()
    $res = $p.Result
    $state.ArtPick = $null
    return $res
}
function Set-ORepArtPickAll([bool]$v) {
    $p = $state.ArtPick
    $dv = $p.ApGrid.ItemsSource
    if ($dv -isnot [System.Data.DataView]) { return }
    foreach ($it in @($dv)) { Set-Check $it $([string]$it['Pracenje'] -eq '' -and $v) }
    Update-ORepArtPickInfo
}
function Update-ORepArtPick {
    $p = $state.ArtPick
    $q = $p.ApSearch.Text.Trim(); $klas = $p.ApKlas.Text.Trim()
    if (-not $q -and -not $klas) { $p.ApGrid.ItemsSource = $null; $p.ApEmptyText.Text = 'Upiši ident, šifru, barkod ili dio naziva (ili klasifikaciju) i pritisni Enter.'; Update-ORepArtPickInfo; return }
    $list = Get-ORepWatchList $q
    if ($list.Count -eq 0 -and $q -and $q.Length -lt 2) { Set-Msg $p.ApInfo 'Upiši bar 2 znaka.' 'err' -NoToast; return }
    $top = $(if ($list.Count -gt 0) { [Math]::Min(5000, $list.Count + 100) } else { 300 })
    Set-Busy $p.Win $true
    Set-Msg $p.ApInfo 'Tražim...' 'muted' -NoToast
    Flush-UI $p.Win
    try {
        $res = Invoke-ORepArtQuery $p.Conn $q ([string[]]$list) $klas ($p.ApAkt.IsChecked -eq $true) ([string[]]$p.Objs) ($top + 1)
        $dt = $res.Rows
        $p.More = ($dt.Rows.Count -gt $top)
        if ($p.More) { $dt.Rows.RemoveAt($dt.Rows.Count - 1) }
        $nNew = 0
        foreach ($x in $dt.Rows) {
            if ($p.Have.ContainsKey(([string]$x['Ident']).Trim().ToUpperInvariant())) { $x['Pracenje'] = $p.HaveTxt; $x['Oznaci'] = $false }
            else { $x['Pracenje'] = ''; $nNew++ }
        }
        # spisak identa: svi oznaceni; jedan pronadjen artikal: oznacen (Enter ga odmah dodaje)
        if ($list.Count -gt 0 -or $nNew -eq 1) { foreach ($x in $dt.Rows) { if ([string]$x['Pracenje'] -eq '') { $x['Oznaci'] = $true } } }
        $p.Missing = @($res.Missing)
        $p.IsList = ($list.Count -gt 0)
        $p.ApGrid.ItemsSource = $dt.DefaultView
        $p.ApEmptyText.Text = $(if ($p.IsList) { "Nijedan od $($list.Count) identa nije pronađen u šifarniku artikala." } else { "Nema artikala za '$q'$(if ($klas) { " u klasifikacijama $klas" })." })
        if ($dt.Rows.Count -gt 0) { $p.ApGrid.SelectedIndex = 0 }
        Update-ORepArtPickInfo
    } catch { Set-Msg $p.ApInfo ('Greška: ' + $_.Exception.Message) 'err' -NoToast }
    finally { Set-Busy $p.Win $false }
}
function Update-ORepArtPickInfo {
    $p = $state.ArtPick
    $dv = $p.ApGrid.ItemsSource
    $n = $(if ($dv -is [System.Data.DataView]) { $dv.Count } else { 0 })
    Show-Visible $p.ApEmpty ($n -eq 0)
    $k = 0; $old = 0
    if ($n -gt 0) { foreach ($it in $dv) { if ($it['Oznaci'] -eq $true -and [string]$it['Pracenje'] -eq '') { $k++ }; if ([string]$it['Pracenje']) { $old++ } } }
    $p.ApOk.Content = $(if ($k -gt 0) { "$($p.OkTxt) ($k)" } else { $p.OkTxt })
    $p.ApOk.IsEnabled = ($k -gt 0 -or ($n -gt 0 -and $p.ApGrid.SelectedItem -is [System.Data.DataRowView] -and [string]$p.ApGrid.SelectedItem['Pracenje'] -eq ''))
    $p.Master.IsChecked = $(if ($k -eq 0) { $false } elseif ($k -eq $n - $old) { $true } else { $null })
    if ($n -eq 0 -and -not $p.Missing) { Set-Msg $p.ApInfo '' 'muted' -NoToast; return }
    $parts = New-Object System.Collections.ArrayList
    if ($n -gt 0) { [void]$parts.Add("Pronađeno: $n$(if ($p.More) { ' (prikazani prvi - suzi pretragu)' })") }
    if ($old -gt 0) { [void]$parts.Add("$($p.HaveTxt): $old") }
    [void]$parts.Add("označeno: $k")
    if (@($p.Missing).Count -gt 0) { [void]$parts.Add("nema u šifarniku: $((@($p.Missing) | Select-Object -First 8) -join ', ')$(if (@($p.Missing).Count -gt 8) { ', ...' })") }
    Set-Msg $p.ApInfo ($parts -join '  ·  ') $(if (@($p.Missing).Count -gt 0) { 'err' } else { 'muted' }) -NoToast
}
function Complete-ORepArtPick {
    $p = $state.ArtPick
    $dv = $p.ApGrid.ItemsSource
    if ($dv -isnot [System.Data.DataView]) { return }
    $rows = @($dv | Where-Object { $_['Oznaci'] -eq $true -and [string]$_['Pracenje'] -eq '' } | ForEach-Object { $_.Row })
    if ($rows.Count -eq 0 -and $p.ApGrid.SelectedItem -is [System.Data.DataRowView] -and [string]$p.ApGrid.SelectedItem['Pracenje'] -eq '') { $rows = @($p.ApGrid.SelectedItem.Row) }
    if ($rows.Count -eq 0) { Set-Msg $p.ApInfo "Označi bar jedan artikal koji još nije u spisku ($($p.Where)) - klik na red." 'err' -NoToast; return }
    $p.Result = $rows
    $p.Win.Close()
}

# ---------- Provjeri pracenje ----------
function Invoke-ORepWatchCheck {
    $r = $state.RepDlg
    $ids = @($r.WTable.Rows | ForEach-Object { ([string]$_['Ident']).Trim() } | Where-Object { $_ })
    $k = Split-ORepKlas $r.RuWKlas.Text
    if ($ids.Count -eq 0 -and $k.Exact.Count + $k.Pats.Count -eq 0) { Set-Msg $r.RuCheckInfo 'Dodaj bar jedan artikal ili upiši klasifikaciju.' 'err'; return }
    Set-Busy $r.Win $true
    try {
        Invoke-OSql $r.Conn $sqlRepWatchCheck @{ '@pr' = $(if ($null -ne $r.Id) { [int]$r.Id } else { 0 }); '@ids' = (New-OXmlParam $ids)
                                                 '@cle' = (New-OXmlParam $k.Exact); '@clp' = (New-OXmlParam $k.Pats)
                                                 '@akt' = [int]($r.RuWAkt.IsChecked -eq $true); '@web' = [int]($r.RuWWeb.IsChecked -eq $true)
                                                 '@skl' = (New-OXmlParam (Get-ORepObjPicked $r.WObj)) } 'table' 120
        $t = $state.ORes.Tables[0].Rows[0]
        $miss = @($state.ORes.Tables[1].Rows | ForEach-Object { [string]$_['Ident'] })
        $n = [int]$t['Ukupno']; $iz = [int]$t['Izabrano']; $kl = [int]$t['IzKlasifikacija']
        if ($n -eq 0) { Set-Msg $r.RuCheckInfo 'Nijedan artikal - izabrani identi ne postoje, a klasifikacije nemaju artikala (uz Samo aktivni / webshop).' 'err'; return }
        if ($n -gt $RepWatchMaxArt) { Set-Msg $r.RuCheckInfo "U praćenju bi bilo $($n.ToString('N0', $RepWatchCul)) artikala - najviše je $($RepWatchMaxArt.ToString('N0', $RepWatchCul)). Suzi klasifikacije." 'err'; return }
        $txt = "Prati se $n $(Get-ORepWatchWord $n)" + $(if ($iz -gt 0 -and $kl -gt 0) { " ($iz izabranih + $kl iz klasifikacija)" } elseif ($kl -gt 0) { ' iz klasifikacija' } else { '' }) +
               "  ·  na zalihi: $([int]$t['NaZalihi'])  ·  bez slike: $([int]$t['BezSlike'])" + $(if ([int]$t['Neaktivnih'] -gt 0) { "  ·  neaktivnih: $([int]$t['Neaktivnih'])" } else { '' }) + '.'
        if ($miss.Count -gt 0) { $txt += "  Nema u šifarniku: $((@($miss) | Select-Object -First 6) -join ', ')$(if ($miss.Count -gt 6) { ', ...' })." }
        if (-not [bool]$t['Tabele']) {
            Set-Msg $r.RuCheckInfo ($txt + '  U bazi još nema tabela praćenja - pokreni jednom SETUP_-_Cer_IT_pracenje_artikala.sql (dotle server ne može da šalje ovaj izvještaj).') 'err'
            return
        }
        if ($t['Pocetak'] -is [datetime]) {
            $txt += "  Praćenje od $(([datetime]$t['Pocetak']).ToString('dd.MM.yyyy HH:mm'))" +
                    $(if ($t['Provjera'] -is [datetime]) { ", zadnji poslati izvještaj: $(([datetime]$t['Provjera']).ToString('dd.MM.yyyy HH:mm'))" } else { '' }) + '.'
        } else { $txt += '  Prvi poslati izvještaj će biti početno stanje.' }
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepWatchNeed) { $txt += "  Pažnja: na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - ovaj izvještaj šalje tek $RepWatchNeed." }
        Set-Msg $r.RuCheckInfo $txt $(if ($miss.Count -gt 0 -or ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepWatchNeed)) { 'err' } else { 'text' })
    } catch { Set-Msg $r.RuCheckInfo ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $r.Win $false }
}

# ---------- cuvanje: acParametri, klasifikacije, kolone ----------
# @{ Err; Focus; P (acParametri); Klas; Akt; Web; Cols }
function Get-ORepWatchSaveParams($r) {
    $res = @{ Err = ''; Focus = $null; P = [ordered]@{}; Klas = $r.RuWKlas.Text.Trim(); Akt = ($r.RuWAkt.IsChecked -eq $true); Web = ($r.RuWWeb.IsChecked -eq $true); Cols = '' }
    $ids = @($r.WTable.Rows | ForEach-Object { ([string]$_['Ident']).Trim() } | Where-Object { $_ } | Select-Object -Unique)
    if ($ids.Count -eq 0 -and -not $res.Klas) { $res.Err = 'Dodaj bar jedan artikal (upiši ident ili naziv i pritisni Enter) ili upiši klasifikaciju.'; $res.Focus = $r.RuWSearch; return $res }
    $dog = @($r.WEv.Keys | Where-Object { $r.WEv[$_].IsChecked -eq $true })
    if ($dog.Count -eq 0) { $res.Err = 'Izaberi bar jednu promjenu koja se prati (Šta se prati).'; return $res }
    $objs = Get-ORepObjPicked $r.WObj
    if ($objs.Count -eq 0) { $res.Err = 'Izaberi bar jedan objekat (ili klikni Podrazumijevani).'; return $res }
    $cols = @($r.WCols.Keys | Where-Object { $r.WCols[$_].IsChecked -eq $true })
    $res.Cols = $cols -join ', '
    if ($ids.Count -gt 0) { $res.P['identi'] = $ids }
    $res.P['dogadjaji'] = $dog
    if (-not (Test-ORepSameSet $objs (Get-ORepObjects))) { $res.P['objekti'] = $objs }      # podrazumijevani se ne cuvaju (prate podesavanja)
    if ($dog -contains 'ZALIHA') {
        if ($r.RuWZalSum.IsChecked -eq $true) { $res.P['zalihaPo'] = 'UKUPNO' }
        if ($r.RuWZalGrOn.IsChecked -eq $true) {
            $g = ConvertTo-ORepStock $r.RuWZalGr.Text
            if ($null -eq $g) { $res.Err = 'Upiši granicu zalihe (broj, npr. 5).'; $res.Focus = $r.RuWZalGr; return $res }
            $res.P['zalihaGranica'] = $g
        }
    }
    if ($dog -contains 'CIJENA' -and $r.RuWCijPragOn.IsChecked -eq $true) {
        $pv = ConvertTo-ORepStock $r.RuWCijPrag.Text
        if ($null -eq $pv -or $pv -le 0 -or $pv -gt 1000) { $res.Err = 'Upiši najmanju promjenu cijene u % (npr. 5).'; $res.Focus = $r.RuWCijPrag; return $res }
        $res.P['cijenaPrag'] = $pv
    }
    $fmt = Get-ORepWatchFormat $r
    $res.P['format'] = $fmt
    if ($fmt -ne 'XLSX' -and $r.RuWOrient.SelectedIndex -eq 1) { $res.P['orijentacija'] = 'USPRAVNO' }
    $lk = @($RepWatchLayouts.Keys)[[Math]::Max(0, $r.RuWLayout.SelectedIndex)]
    if ($lk -ne 'DOGADJAJ') { $res.P['izgled'] = $lk }
    if ($cols -contains 'Slika') { $res.P['slikaPx'] = [Math]::Max(24, [Math]::Min(200, [int](Get-APicSizeFromCombo $r.RuWPicSize))) }
    if ($r.RuWEmptyToo.IsChecked -eq $true) { $res.P['bezPromjena'] = $true }
    return $res
}

# ---------- 3.60.0: prilog PDF / Excel / oba za sve tipove (Posalji-Izvjestaje.ps1 1.27.0) ----------
$RepFmtNeed = [version]'1.27.0'
function Initialize-ORepFormat($r, [string]$json) {
    $p = $null
    if ($json) { try { $p = $json | ConvertFrom-Json } catch { $p = $null } }
    $f = 'XLSX'; $land = $true
    if ($null -ne $p) {
        if ($RepWatchFormats.Contains([string]$p.format)) { $f = [string]$p.format }
        if ([string]$p.orijentacija -eq 'USPRAVNO') { $land = $false }
    }
    Move-ORepFmtPanel $r                                                      # 3.61.0: u karticu izgleda tabele
    switch ($f) { 'PDF' { $r.RuFmtPdf.IsChecked = $true } 'OBA' { $r.RuFmtBoth.IsChecked = $true } default { $r.RuFmtXlsx.IsChecked = $true } }
    foreach ($o in @('Položena (šira tabela)', 'Uspravna')) { [void]$r.RuFmtOrient.Items.Add($o) }
    $r.RuFmtOrient.SelectedIndex = $(if ($land) { 0 } else { 1 })
    $r.RuFmtOrient.Add_SelectionChanged({ Update-ORepLayPreviewAny })
    $r.FmtOn = $true
    Initialize-ORepTblPick $r $json                                            # 3.72.0 / 3.74.0: izgled tabele, zaglavlje firme
    foreach ($c in @($r.RuFmtPdf, $r.RuFmtXlsx, $r.RuFmtBoth, $r.RuFmtNone)) { $c.Add_Checked({ Update-ORepFormatState; Update-ORepFileName }) }
    Initialize-ORepKpi $r $p
    Update-ORepFormatState
}
# 3.72.0 / 3.74.0: izgled tabele (acParametri.izgledTabele, server 1.37.0; gustina 1.38.0) i zaglavlje firme (acParametri.zaglavljeFirme =
# PRVA / SVAKA, server 1.38.0) - za sve tipove; kod Prati artikal panel ide u karticu Dokument u prilogu ispod napomene o formatu.
$RepTblNeed = [version]'1.38.0'
$RepTblGrpNeed = [version]'1.40.0'                                              # 4.3.0: izgledTabele.grupe
function Initialize-ORepTblPick($r, [string]$json, [switch]$Watch) {
    if ($null -eq $r.RuTblHost -or $null -ne $r.TblPick) { return }
    $p = $null
    if ($json) { try { $p = $json | ConvertFrom-Json } catch { $p = $null } }
    if ($Watch -and $null -ne $r.RuTblPanel -and $null -ne $r.RuWFmtHint) {
        $tp0 = $r.RuTblPanel.Parent; if ($null -ne $tp0) { $tp0.Children.Remove($r.RuTblPanel) }
        $hp = $r.RuWFmtHint.Parent
        if ($hp -is [System.Windows.Controls.Panel]) { $hp.Children.Insert($hp.Children.IndexOf($r.RuWFmtHint) + 1, $r.RuTblPanel) }
    }
    $r.TblPick = New-CerTblPicker $r.RuTblHost { $rr = $state.RepDlg; Update-ORepLayPreviewAny; Update-ORepTblHint $rr; Update-ORepMail $rr }
    $k = $(if ($null -ne $p) { $p.izgledTabele } else { $null })
    Set-CerTblPick $r.TblPick $(if ($null -ne $k) { Get-TblLook $k.tema $k.zaglavlje $k.zebra $k.linije $k.gustina } else { $null })
    if ($null -ne $r.RuTblGroups) {                                            # 4.3.0: tema i za grupe
        $r.RuTblGroups.IsChecked = ($null -ne $k -and $k.grupe -eq $true)
        $r.RuTblGroups.Add_Click({ $rr = $state.RepDlg; if ($null -eq $rr) { return }; Update-ORepLayPreviewAny; Update-ORepTblHint $rr })
    }
    $fm = $(if ($null -ne $p) { ([string]$p.zaglavljeFirme).ToUpperInvariant() } else { '' })
    if ($null -ne $r.RuFirmNo) {
        switch ($fm) { 'PRVA' { $r.RuFirmFirst.IsChecked = $true } 'SVAKA' { $r.RuFirmAll.IsChecked = $true } default { $r.RuFirmNo.IsChecked = $true } }
        foreach ($rb in @($r.RuFirmNo, $r.RuFirmFirst, $r.RuFirmAll)) {
            $rb.Add_Checked({ $rr = $state.RepDlg; if ($null -eq $rr) { return }
                if ((Get-ORepFirmNum $rr) -gt 0 -and $null -eq $state.PrnCompDb -and $null -ne $rr.Conn) { [void](Get-PrnCompanyDb $rr.Conn) }      # logo i tekst za pregled
                Update-ORepFirmHint $rr; Update-ORepLayPreviewAny; Update-ORepTblHint $rr })
        }
        Update-ORepFirmHint $r
    }
}
function Get-ORepFirmNum($r) {
    if ($null -eq $r -or $null -eq $r.RuFirmNo) { return 0 }
    if ($r.RuFirmAll.IsChecked -eq $true) { return 2 }
    if ($r.RuFirmFirst.IsChecked -eq $true) { return 1 }
    return 0
}
function Update-ORepFirmHint($r) {
    if ($null -eq $r -or $null -eq $r.RuFirmHint) { return }
    $n = Get-ORepFirmNum $r
    $r.RuFirmHint.Text = $(switch ($n) {
        1 { 'Logo i podaci firme iz Pantheona (Kompanija - tekst za ispis) na prvoj strani PDF-a i na vrhu prvog lista u Excelu.' }
        2 { 'Logo i podaci firme na svakoj strani PDF-a i na vrhu svakog lista sa tabelom u Excelu.' }
        default { 'Bez zaglavlja firme - samo naslov izvještaja i CEROVO u uglu, kao do sada.' } })
}
function Get-ORepTblLook($r) {
    if ($null -eq $r -or $null -eq $r.TblPick) { return $null }
    $lk = Get-CerTblPickLook $r.TblPick
    if ($null -ne $lk -and $null -ne $r.RuTblGroups) { $lk.Grupe = ($r.RuTblGroups.IsChecked -eq $true) }      # 4.3.0
    return $lk
}
function Update-ORepTblHint($r) {
    if ($null -eq $r -or $null -eq $r.TblPick -or $null -eq $r.RuStatus) { return }
    $lk0 = Get-ORepTblLook $r
    if ($null -ne $r.RuTblGroups) { $r.RuTblGroups.IsEnabled = ($null -ne $lk0) }    # 4.3.0: bez teme nema sta da vazi za grupe
    if ($null -ne $lk0 -and $lk0.Grupe -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepTblGrpNeed -and $state.RepSrvVer -ge $RepTblNeed) {
        Set-Msg $r.RuStatus "Temu za grupe pravi Posalji-Izvjestaje.ps1 $RepTblGrpNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte grupe stižu u dosadašnjim bojama." 'muted' -NoToast
        return
    }
    if (($null -ne $lk0 -or (Get-ORepFirmNum $r) -gt 0) -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepTblNeed) {
        Set-Msg $r.RuStatus "Izgled tabele i zaglavlje firme pravi Posalji-Izvjestaje.ps1 $RepTblNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte prilog stiže u dosadašnjem izgledu." 'muted' -NoToast
    }
}
# ---------- 3.67.0: tacni datumi u rasporedu slanja (Posalji-Izvjestaje.ps1 1.33.0) ----------
# acParametri.datumi = @('yyyy-MM-dd HH:mm', ...): izvjestaj ide tog dana u to vrijeme, i kad taj dan u sedmici nije izabran.
# Kalendar: klik na datum ga dodaje ili uklanja (bez Ctrl); prosli datumi se ne mogu izabrati i ne cuvaju se.
$RepDatesNeed = [version]'1.33.0'
$RepDayShort = @('Ned', 'Pon', 'Uto', 'Sri', 'Čet', 'Pet', 'Sub')                 # po [DayOfWeek]
$RepTimeRx = '^([01]?\d|2[0-3]):[0-5]\d$'
# 'yyyy-MM-dd HH:mm' -> [datetime] ili $null
function ConvertFrom-ORepSlot([string]$s) {
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact(([string]$s).Trim(), 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}
# buduci datumi pravila (danas i kasnije): 'yyyy-MM-dd' -> 'HH:mm, HH:mm'
function Get-ORepDateMap([string]$json) {
    $map = [ordered]@{}
    if (-not $json -or $json.IndexOf('datumi', [StringComparison]::Ordinal) -lt 0) { return $map }
    $p = $null
    try { $p = $json | ConvertFrom-Json } catch { return $map }
    $today = (Get-Date).Date
    $all = @(@($p.datumi) | ForEach-Object { ConvertFrom-ORepSlot ([string]$_) } | Where-Object { $null -ne $_ -and $_.Date -ge $today } | Sort-Object)
    foreach ($d in $all) {
        $k = $d.ToString('yyyy-MM-dd'); $t = $d.ToString('HH:mm')
        if ($map.Contains($k)) { $map[$k] = $map[$k] + ', ' + $t } else { $map[$k] = $t }
    }
    return $map
}
# kratko za tabelu pravila i detalje slanja: '24.12., 31.12. (+2)'
function Format-ORepDates([string]$json, [int]$max = 3) {
    $m = Get-ORepDateMap $json
    if ($m.Count -eq 0) { return '' }
    $ks = @($m.Keys)
    $t = (@($ks | Select-Object -First $max | ForEach-Object { ([datetime]::ParseExact($_, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)).ToString('dd.MM.') }) -join ', ')
    if ($ks.Count -gt $max) { $t += " (+$($ks.Count - $max))" }
    return $t
}
# dani u sedmici + tacni datumi (tabela pravila)
function Format-ORepSchedule([string]$mask, [string]$json) {
    $dt = Format-ORepDates $json
    if (-not $dt) { return Format-ORepDays $mask }
    if ($mask -eq '0000000' -or $mask.Length -lt 7) { return "datumi: $dt" }
    return (Format-ORepDays $mask) + "  +  $dt"
}
function Initialize-ORepDates($r, [string]$json) {
    if ($null -eq $r.RuDateCal) { return }
    $r.DateBusy = $true
    try {
        try { [void][System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME'); $r.RuDateCal.Language = [System.Windows.Markup.XmlLanguage]::GetLanguage('sr-Latn-ME') } catch { }
        $today = (Get-Date).Date
        try { $r.RuDateCal.BlackoutDates.AddDatesInPast() } catch { }
        $r.RuDateCal.DisplayDate = $today
        $r.DateTimes = Get-ORepDateMap $json
        foreach ($k in @($r.DateTimes.Keys)) { [void]$r.RuDateCal.SelectedDates.Add([datetime]::ParseExact($k, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) }
        if ($r.DateTimes.Count -gt 0) { $r.RuDateCal.DisplayDate = [datetime]::ParseExact(@($r.DateTimes.Keys)[0], 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture) }
    } finally { $r.DateBusy = $false }
    $r.RuDateCal.Add_SelectedDatesChanged({ Sync-ORepDates })
    $r.RuDateCal.Add_PreviewMouseLeftButtonDown({ param($s, $e) Switch-ORepDateClick $s $e })
    # Calendar zadrzava mis poslije klika (poznata WPF pojava) - otpusti ga
    $r.RuDateCal.Add_PreviewMouseUp({ if ([System.Windows.Input.Mouse]::Captured -is [System.Windows.Controls.Primitives.CalendarItem]) { [void][System.Windows.Input.Mouse]::Capture($null) } })
    $r.RuDateClear.Add_Click({ $d = $state.RepDlg; if ($null -ne $d) { $d.RuDateCal.SelectedDates.Clear() } })
    Update-ORepDateList
}
# klik na dan: dodaj ili ukloni (bez Ctrl); strelice i naslov mjeseca rade kao inace
function Switch-ORepDateClick($cal, $e) {
    $el = $e.OriginalSource
    while ($null -ne $el -and $el -isnot [System.Windows.Controls.Primitives.CalendarDayButton] -and -not [object]::ReferenceEquals($el, $cal)) {
        if ($el -is [System.Windows.Media.Visual]) { $el = [System.Windows.Media.VisualTreeHelper]::GetParent($el) }
        elseif ($el -is [System.Windows.FrameworkContentElement]) { $el = $el.Parent }
        else { $el = $null }
    }
    if ($el -isnot [System.Windows.Controls.Primitives.CalendarDayButton]) { return }
    $e.Handled = $true
    if ($el.IsBlackedOut -or $el.DataContext -isnot [datetime]) { return }
    $d = ([datetime]$el.DataContext).Date
    if ($cal.SelectedDates.Contains($d)) { [void]$cal.SelectedDates.Remove($d) } else { [void]$cal.SelectedDates.Add($d) }
}
# izabrani datumi -> spisak (novi datum dobije vrijeme iz polja Vrijeme slanja)
function Sync-ORepDates {
    $r = $state.RepDlg
    if ($null -eq $r -or $r.DateBusy -or $null -eq $r.RuDateCal) { return }
    $def = (@($r.RuTime.Text -split '[,;\s]+' | Where-Object { $_ -match $RepTimeRx }) -join ', ')
    if (-not $def) { $def = '07:30' }
    $new = [ordered]@{}
    foreach ($d in @($r.RuDateCal.SelectedDates | ForEach-Object { ([datetime]$_).Date } | Sort-Object -Unique)) {
        $k = $d.ToString('yyyy-MM-dd')
        $new[$k] = $(if ($null -ne $r.DateTimes -and $r.DateTimes.Contains($k)) { $r.DateTimes[$k] } else { $def })
    }
    $r.DateTimes = $new
    Update-ORepDateList
}
function Update-ORepDateList {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuDateList) { return }
    $r.RuDateList.Children.Clear()
    $inv = [Globalization.CultureInfo]::InvariantCulture
    foreach ($k in @($r.DateTimes.Keys)) {
        $d = [datetime]::ParseExact($k, 'yyyy-MM-dd', $inv)
        $bd = New-Object System.Windows.Controls.Border
        $bd.CornerRadius = New-Object System.Windows.CornerRadius(8); $bd.BorderThickness = New-Object System.Windows.Thickness(1)
        $bd.Padding = New-Object System.Windows.Thickness(10, 5, 4, 5); $bd.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6)
        $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlBrush')
        $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'ControlStrokeBrush')
        $g = New-Object System.Windows.Controls.Grid
        foreach ($w in @('Auto', '*', 'Auto')) {
            $cd = New-Object System.Windows.Controls.ColumnDefinition
            $cd.Width = $(if ($w -eq '*') { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { [System.Windows.GridLength]::Auto })
            [void]$g.ColumnDefinitions.Add($cd)
        }
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $RepDayShort[[int]$d.DayOfWeek] + '  ' + $d.ToString('dd.MM.yyyy'); $tb.FontWeight = 'SemiBold'; $tb.VerticalAlignment = 'Center'; $tb.MinWidth = 112
        if ($d -eq (Get-Date).Date) { $tb.Text += '  (danas)' }
        [void]$g.Children.Add($tb)
        $tx = New-Object System.Windows.Controls.TextBox
        $tx.Text = [string]$r.DateTimes[$k]; $tx.Tag = $k; $tx.Height = 30; $tx.MinHeight = 30; $tx.MaxLength = 60; $tx.Margin = New-Object System.Windows.Thickness(8, 0, 4, 0)
        $tx.VerticalContentAlignment = 'Center'; $tx.ToolTip = 'Vrijeme slanja tog dana (jedno ili više: 07:30, 13:00)'
        $tx.Add_TextChanged({ param($s, $e) $d2 = $state.RepDlg; if ($null -ne $d2 -and $null -ne $d2.DateTimes) { $d2.DateTimes[[string]$s.Tag] = $s.Text } })
        [System.Windows.Controls.Grid]::SetColumn($tx, 1); [void]$g.Children.Add($tx)
        $bt = New-Object System.Windows.Controls.Button
        $bt.Style = $r.RuDateList.FindResource('IconButton'); $bt.Tag = $k; $bt.ToolTip = 'Ukloni ovaj datum'
        $bt.Content = [string][char]0xE711; $bt.FontFamily = $r.RuDateList.FindResource('IconFont'); $bt.FontSize = 11
        $bt.Add_Click({ param($s, $e) $d2 = $state.RepDlg; if ($null -ne $d2) { [void]$d2.RuDateCal.SelectedDates.Remove([datetime]::ParseExact([string]$s.Tag, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) } })
        [System.Windows.Controls.Grid]::SetColumn($bt, 2); [void]$g.Children.Add($bt)
        $bd.Child = $g
        [void]$r.RuDateList.Children.Add($bd)
    }
    $n = $r.DateTimes.Count
    Show-Visible $r.RuDateEmpty ($n -eq 0)
    $r.RuDateClear.IsEnabled = ($n -gt 0)
    $old = ($n -gt 0 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepDatesNeed)
    $r.RuDateInfo.Text = 'Klik na datum ga dodaje ili uklanja. Svakom datumu upiši vrijeme - izvještaj ide tog dana u to vrijeme, i kad taj dan u sedmici nije izabran iznad.' +
                         $(if ($old) { "  Pažnja: tačne datume šalje Posalji-Izvjestaje.ps1 $RepDatesNeed - na serveru je $($state.RepSrvVer)." } else { '' })
    $r.RuDateInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($old) { 'WarnBrush' } else { 'MutedBrush' }))
}
# za cuvanje: Items = 'yyyy-MM-dd HH:mm' (sortirano), Bad = datumi sa neispravnim vremenom (prazno vrijeme = Vrijeme slanja)
function Get-ORepDateList($r) {
    $items = New-Object System.Collections.ArrayList
    $bad = New-Object System.Collections.ArrayList
    if ($null -eq $r.DateTimes) { return @{ Items = [string[]]@(); Bad = [string[]]@() } }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $def = @($r.RuTime.Text -split '[,;\s]+' | Where-Object { $_ })
    foreach ($k in @($r.DateTimes.Keys)) {
        $ts = @(([string]$r.DateTimes[$k]) -split '[,;\s]+' | Where-Object { $_ })
        if ($ts.Count -eq 0) { $ts = $def }
        if ($ts.Count -eq 0 -or @($ts | Where-Object { $_ -notmatch $RepTimeRx }).Count -gt 0) { [void]$bad.Add(([datetime]::ParseExact($k, 'yyyy-MM-dd', $inv)).ToString('dd.MM.yyyy')); continue }
        foreach ($t in @($ts | ForEach-Object { ([TimeSpan]::Parse($_)).ToString('hh\:mm') } | Sort-Object -Unique)) { [void]$items.Add("$k $t") }
    }
    return @{ Items = [string[]]$items.ToArray(); Bad = [string[]]$bad.ToArray() }
}
# ---------- 3.64.0: kartice u mejlu bez Analitike u prilogu (Posalji-Izvjestaje.ps1 1.31.0) ----------
# acParametri.kartice (bez kljuca = kao analitika, kao do sada). Dok korisnik ne dira kvacicu Kartice, ona prati Analitiku.
# ---------- 3.66.0: zarada (RUC) i marza, izgled kartica i analitike (Posalji-Izvjestaje.ps1 1.32.0) ----------
# acParametri.zarada = false (bez kljuca = da; prodaja i obracun), acParametri.izgledKartica = @{ tema; stil; animacija; hover; puls;
# ugao; sjenka; logo; outlook } (bez kljuca = podrazumijevani izgled, kao do sada). Bez animacije i efekta upisuje se i
# animacije = false (stariji server 1.31.0 to razumije). Boje tema su iste kao $AnaThemes / $AnaProfit u skripti (test t_look).
$RepKpiNeed = [version]'1.31.0'
$RepLookNeed = [version]'1.32.0'
$RepLookThemes = [ordered]@{
    'CEROVO'  = @{ Name = 'Cerovo narandžasta'; Base = '#F7931D'; Mid = '#E8740F'; Deep = '#D4570A'; Dark = '#B35C00'; Light = '#FFF3E6'; Line = '#F2DCC4'; Glow = '217,104,15'; OnLbl = '#FFF4E6'; OnSub = '#FFE9CF'; OnBadge = '#C25A07'; Mark = '#FFE3C2'; MarkOff = '#E9B985'; Border = '#ECE6DF'; Text = '#B35C00'; Profit = 'ZARADA' }
    'PONOC'   = @{ Name = 'Ponoć plava'; Base = '#4A68B0'; Mid = '#34508F'; Deep = '#1E2F5C'; Dark = '#22386B'; Light = '#EEF2FA'; Line = '#D6DEF0'; Glow = '30,47,92'; OnLbl = '#E6ECFA'; OnSub = '#D3DDF5'; OnBadge = '#2E4785'; Mark = '#C9D5F2'; MarkOff = '#AAB9DD'; Border = '#E2E6EE'; Text = '#22386B'; Profit = 'ZARADA' }
    'SMARAGD' = @{ Name = 'Smaragd'; Base = '#24B98A'; Mid = '#13956B'; Deep = '#0A6E4F'; Dark = '#0B6247'; Light = '#EAF7F1'; Line = '#CBEBDD'; Glow = '10,110,79'; OnLbl = '#E3F7EE'; OnSub = '#CFF0E1'; OnBadge = '#0E7A57'; Mark = '#BDEBD6'; MarkOff = '#93D3B6'; Border = '#E0E9E5'; Text = '#0B6247'; Profit = 'ZLATO' }
    'OKEAN'   = @{ Name = 'Okean'; Base = '#36A3E0'; Mid = '#1F7FC4'; Deep = '#135A94'; Dark = '#11568A'; Light = '#EBF5FC'; Line = '#CFE4F6'; Glow = '19,90,148'; OnLbl = '#E4F2FC'; OnSub = '#CFE6F8'; OnBadge = '#155F9C'; Mark = '#C2E0F6'; MarkOff = '#98C7EA'; Border = '#E1E8EF'; Text = '#11568A'; Profit = 'ZARADA' }
    'GRAFIT'  = @{ Name = 'Grafit'; Base = '#636C7A'; Mid = '#474F5B'; Deep = '#2B3038'; Dark = '#2B3038'; Light = '#F2F3F5'; Line = '#DDE1E6'; Glow = '43,48,56'; OnLbl = '#EDEFF2'; OnSub = '#DCE0E6'; OnBadge = '#3D444F'; Mark = '#CDD2D9'; MarkOff = '#B3BAC4'; Border = '#E3E6EA'; Text = '#2B3038'; Profit = 'ZARADA' }
    'BORDO'   = @{ Name = 'Bordo'; Base = '#C44558'; Mid = '#A02D40'; Deep = '#74192A'; Dark = '#74192A'; Light = '#FBEFF1'; Line = '#F2D5DA'; Glow = '116,25,42'; OnLbl = '#FCE8EC'; OnSub = '#F6D3DA'; OnBadge = '#962839'; Mark = '#F2C6CF'; MarkOff = '#DDA1AD'; Border = '#EEE3E5'; Text = '#74192A'; Profit = 'ZARADA' }
    'AMETIST' = @{ Name = 'Ametist'; Base = '#A07AE6'; Mid = '#7C52C8'; Deep = '#56309A'; Dark = '#4E2A8C'; Light = '#F5F0FC'; Line = '#E3D8F6'; Glow = '86,48,154'; OnLbl = '#F0E8FD'; OnSub = '#E2D4FA'; OnBadge = '#6D45B8'; Mark = '#DCCBF7'; MarkOff = '#BFA6EA'; Border = '#E8E3F0'; Text = '#4E2A8C'; Profit = 'ZARADA' }
    'KORAL'   = @{ Name = 'Koral'; Base = '#E37E6D'; Mid = '#D9503A'; Deep = '#8B3325'; Dark = '#983829'; Light = '#FCF1EF'; Line = '#F7DCD8'; Glow = '139,51,37'; OnLbl = '#FBEEEB'; OnSub = '#F7DCD8'; OnBadge = '#BF4633'; Mark = '#F5D2CC'; MarkOff = '#ECA89C'; Border = '#E5DFE0'; Text = '#983829'; Profit = 'ZARADA' }
    'SUNCE'   = @{ Name = 'Sunce (jantar)'; Base = '#EF9E1E'; Mid = '#C27C0E'; Deep = '#7C4F09'; Dark = '#88570A'; Light = '#FAF5EC'; Line = '#F3E5CF'; Glow = '124,79,9'; OnLbl = '#F9F2E7'; OnSub = '#F3E5CF'; OnBadge = '#AB6D0C'; Mark = '#EFDDC0'; MarkOff = '#E0BE86'; Border = '#E4E2DE'; Text = '#88570A'; Profit = 'ZARADA' }
    'LIMETA'  = @{ Name = 'Limeta'; Base = '#6AC226'; Mid = '#4E8F1C'; Deep = '#325C12'; Dark = '#376414'; Light = '#F1F6ED'; Line = '#DCE9D2'; Glow = '50,92,18'; OnLbl = '#EDF4E8'; OnSub = '#DCE9D2'; OnBadge = '#457E19'; Mark = '#D1E2C4'; MarkOff = '#A6C78E'; Border = '#DDE3DF'; Text = '#376414'; Profit = 'ZLATO' }
    'TIRKIZ'  = @{ Name = 'Tirkiz'; Base = '#14C4BE'; Mid = '#0E8C88'; Deep = '#095A57'; Dark = '#0A625F'; Light = '#ECF6F5'; Line = '#CFE8E7'; Glow = '9,90,87'; OnLbl = '#E7F4F3'; OnSub = '#CFE8E7'; OnBadge = '#0C7B78'; Mark = '#C0E1E0'; MarkOff = '#86C6C4'; Border = '#D9E2E5'; Text = '#0A625F'; Profit = 'ZLATO' }
    'INDIGO'  = @{ Name = 'Indigo'; Base = '#7375D3'; Mid = '#4547C4'; Deep = '#2C2D7D'; Dark = '#303289'; Light = '#F0F0FA'; Line = '#DADAF3'; Glow = '44,45,125'; OnLbl = '#ECEDF9'; OnSub = '#DADAF3'; OnBadge = '#3D3EAC'; Mark = '#CFCFF0'; MarkOff = '#A2A3E2'; Border = '#DCDEE9'; Text = '#303289'; Profit = 'ZARADA' }
    'LAVANDA' = @{ Name = 'Lavanda'; Base = '#9E90D9'; Mid = '#7663C9'; Deep = '#4C3F81'; Dark = '#53458D'; Light = '#F4F3FB'; Line = '#E4E0F4'; Glow = '76,63,129'; OnLbl = '#F1EFFA'; OnSub = '#E4E0F4'; OnBadge = '#6857B1'; Mark = '#DBD6F1'; MarkOff = '#BAB1E4'; Border = '#DFE0E9'; Text = '#53458D'; Profit = 'ZARADA' }
    'ROZA'    = @{ Name = 'Roza'; Base = '#D66D9B'; Mid = '#C93D7A'; Deep = '#81274E'; Dark = '#8D2B55'; Light = '#FBEFF4'; Line = '#F4D8E4'; Glow = '129,39,78'; OnLbl = '#FAECF2'; OnSub = '#F4D8E4'; OnBadge = '#B1366B'; Mark = '#F1CDDC'; MarkOff = '#E49EBC'; Border = '#E4DEE4'; Text = '#8D2B55'; Profit = 'ZARADA' }
    'FUKSIJA' = @{ Name = 'Fuksija'; Base = '#CB45B6'; Mid = '#A42E92'; Deep = '#691D5D'; Dark = '#732066'; Light = '#F8EEF6'; Line = '#EDD5E9'; Glow = '105,29,93'; OnLbl = '#F6EAF4'; OnSub = '#EDD5E9'; OnBadge = '#902880'; Mark = '#E7C9E3'; MarkOff = '#D296C8'; Border = '#E2DDE6'; Text = '#732066'; Profit = 'ZARADA' }
    'COKOLADA'= @{ Name = 'Čokolada'; Base = '#A6653F'; Mid = '#7A4A2E'; Deep = '#4E2F1D'; Dark = '#553420'; Light = '#F4F1EE'; Line = '#E4DBD5'; Glow = '78,47,29'; OnLbl = '#F2EDEA'; OnSub = '#E4DBD5'; OnBadge = '#6B4128'; Mark = '#DCD0C9'; MarkOff = '#BCA496'; Border = '#E0DFE0'; Text = '#553420'; Profit = 'ZARADA' }
    'MASLINA' = @{ Name = 'Maslina'; Base = '#8DA23A'; Mid = '#66752A'; Deep = '#414B1B'; Dark = '#47521D'; Light = '#F3F4EE'; Line = '#E0E3D4'; Glow = '65,75,27'; OnLbl = '#F0F1EA'; OnSub = '#E0E3D4'; OnBadge = '#5A6725'; Mark = '#D7DBC8'; MarkOff = '#B2BA94'; Border = '#DEE1DF'; Text = '#47521D'; Profit = 'ZLATO' }
    'PIJESAK' = @{ Name = 'Pijesak'; Base = '#BA935F'; Mid = '#9A7442'; Deep = '#634A2A'; Dark = '#6C512E'; Light = '#F7F4F0'; Line = '#EBE3D9'; Glow = '99,74,42'; OnLbl = '#F5F1EC'; OnSub = '#EBE3D9'; OnBadge = '#88663A'; Mark = '#E5DBCE'; MarkOff = '#CCBAA0'; Border = '#E1E1E1'; Text = '#6C512E'; Profit = 'ZARADA' }
    'NOC'     = @{ Name = 'Noć (tamna)'; Base = '#3E4E68'; Mid = '#273142'; Deep = '#191F2A'; Dark = '#1B222E'; Light = '#EEEFF0'; Line = '#D4D6D9'; Glow = '25,31,42'; OnLbl = '#E9EAEC'; OnSub = '#D4D6D9'; OnBadge = '#222B3A'; Mark = '#C7C9CE'; MarkOff = '#9398A0'; Border = '#DBDDE1'; Text = '#1B222E'; Profit = 'ZARADA' }
}
$RepLookProfit = @{
    'ZARADA' = @{ Base = '#2CC38E'; Mid = '#14A06F'; Deep = '#0B7A54'; Dark = '#0A6447'; Light = '#E8F8F0'; Line = '#BFE8D4'; Glow = '11,122,84'; OnLbl = '#E4F8EF'; OnSub = '#D0F2E2'; OnBadge = '#0E7D57'; Mark = '#BDEBD6'; MarkOff = '#8FD3B4'; Border = '#BFE8D4'; Text = '#0B7A54' }
    'ZLATO'  = @{ Base = '#E8B12E'; Mid = '#C99213'; Deep = '#9A6C05'; Dark = '#7F5900'; Light = '#FDF7E6'; Line = '#F1E2B3'; Glow = '154,108,5'; OnLbl = '#FFF5DC'; OnSub = '#FCEBC0'; OnBadge = '#946A05'; Mark = '#F7E3AE'; MarkOff = '#DDBF6B'; Border = '#F1E2B3'; Text = '#8A6204' }
}
$RepLookStyles = [ordered]@{ 'ISTAKNUTA' = 'Istaknuta prva, ostale bijele'; 'TONIRANE' = 'Istaknuta prva, ostale tonirane'; 'SVE' = 'Sve u boji teme'; 'MINIMAL' = 'Minimalističke (linija u boji)' }
$RepLookAnims = [ordered]@{ 'PODIZANJE' = 'Pojavljivanje odozdo (blago)'; 'POJAVA' = 'Samo pojavljivanje'; 'KLIZANJE' = 'Klizanje slijeva'; 'UVECANJE' = 'Uvećanje (zoom)'; 'BEZ' = 'Bez animacije' }
$RepLookHovers = [ordered]@{ 'PODIZANJE' = 'Podizanje i sjenka'; 'SJAJ' = 'Sjaj oko kartice'; 'UVECANJE' = 'Blago uvećanje'; 'BEZ' = 'Bez efekta' }
$RepLookShadows = [ordered]@{ 'BLAGA' = 'Blaga'; 'IZRAZENA' = 'Izražena'; 'BEZ' = 'Bez sjenke' }
$RepLookRadii = [ordered]@{ '14' = 'Zaobljeni (14 px)'; '20' = 'Jako zaobljeni (20 px)'; '8' = 'Blago zaobljeni (8 px)'; '4' = 'Skoro oštri (4 px)' }
$RepLookDefault = @{ tema = 'CEROVO'; stil = 'ISTAKNUTA'; animacija = 'PODIZANJE'; hover = 'PODIZANJE'; puls = $false; ugao = 14; sjenka = 'BLAGA'; logo = $true; outlook = $true
                     ikona = 'BEDZ'; ikonaBoja = 'SEKTOR' }
# ---------- 3.67.0: sektor - obiljezje izvjestaja (Posalji-Izvjestaje.ps1 1.33.0) ----------
# acParametri.sektor = kljuc iz $RepSectors (bez kljuca = bez obiljezja); izgledKartica.ikona (BEDZ / VODENI / UZ_NAZIV / ZAGLAVLJE / BEZ)
# i ikonaBoja (SEKTOR / TEMA). Ikonice su SVG putanje 24 x 24 (linija 2, okrugli krajevi), iste kao $Sectors u skripti (test t_look);
# Keys = dijelovi rijeci za predlog sektora po nazivu pravila.
$RepMarkNeed = [version]'1.33.0'
$RepSectors = [ordered]@{
    'VODOVOD' = @{ Name = 'Vodovod'; Color = '#0B84D8'; Light = '#E8F3FC'; Keys = @('vodovod', 'vodoinst')
                Path = 'M3 6.5 v6 M3 9.5 h9 a3.5 3.5 0 0 1 3.5 3.5 v1.5 M8.5 9.5 V6 M6 6 h5 M15.5 17.2 c-0.8 1.1 -1.4 1.9 -1.4 2.6 a1.4 1.4 0 0 0 2.8 0 c0 -0.7 -0.6 -1.5 -1.4 -2.6 z' }
    'STRUJA' = @{ Name = 'Struja'; Color = '#6D4CDB'; Light = '#F0ECFC'; Keys = @('struj', 'elektr')
                Path = 'M13.5 2.5 L5 13.5 h6.2 l-1.2 8 L19 10.3 h-6.4 l0.9 -7.8 z' }
    'MASINE' = @{ Name = 'Mašine i alat'; Color = '#4F5B66'; Light = '#EEF0F2'; Keys = @('mašin', 'masin', 'alat')
                Path = 'M19.2 10.27 L21.51 10.72 L21.51 13.28 L19.2 13.73 L18.31 15.87 L19.63 17.82 L17.82 19.63 L15.87 18.31 L13.73 19.2 L13.28 21.51 L10.72 21.51 L10.27 19.2 L8.13 18.31 L6.18 19.63 L4.37 17.82 L5.69 15.87 L4.8 13.73 L2.49 13.28 L2.49 10.72 L4.8 10.27 L5.69 8.13 L4.37 6.18 L6.18 4.37 L8.13 5.69 L10.27 4.8 L10.72 2.49 L13.28 2.49 L13.73 4.8 L15.87 5.69 L17.82 4.37 L19.63 6.18 L18.31 8.13 Z M15 12 a3 3 0 1 1 -6 0 a3 3 0 1 1 6 0 z' }
    'DRVNI' = @{ Name = 'Drvni sektor (stolarija)'; Color = '#8B5A2B'; Light = '#F6EEE6'; Keys = @('drvn', 'stolar', 'drvo')
                Path = 'M12 2.8 l5.2 6.4 h-2.6 l4.4 5.6 H5 l4.4 -5.6 H6.8 z M12 14.8 v5.4 M8.3 20.6 h7.4' }
    'KERAMIKA' = @{ Name = 'Keramika i sanitarije'; Color = '#0E9C8E'; Light = '#E6F6F4'; Keys = @('keram', 'sanitar')
                Path = 'M3.5 12 h17 v1.8 a5.2 5.2 0 0 1 -5.2 5.2 H8.7 a5.2 5.2 0 0 1 -5.2 -5.2 z M7 19 l-1 2 M17 19 l1 2 M6.5 12 V6.3 a2.3 2.3 0 0 1 4.2 -1.3' }
    'DEKOR' = @{ Name = 'Home & Decor'; Color = '#C2416B'; Light = '#FBEAF0'; Keys = @('decor', 'dekor', 'home')
                Path = 'M3.5 11.2 L12 4 l8.5 7.2 M5.8 9.5 V20 h12.4 V9.5 M12 17.4 l-2.7 -2.6 a1.65 1.65 0 0 1 2.4 -2.3 l0.3 0.3 0.3 -0.3 a1.65 1.65 0 0 1 2.4 2.3 z' }
    'RASVJETA' = @{ Name = 'Rasvjeta'; Color = '#E8A317'; Light = '#FDF5E2'; Keys = @('rasvjet', 'svjetl', 'lamp')
                Path = 'M12 2.5 v4.2 M6 13 a6 6 0 0 1 12 0 z M10 13 a2 2 0 0 0 4 0 M5.6 17.2 l-1.8 1.8 M18.4 17.2 l1.8 1.8 M12 18.4 v2.8' }
}
$RepSectorStyles = [ordered]@{ 'BEDZ' = 'Znak u krugu u ćošku kartice'; 'VODENI' = 'Vodeni žig (veliki providni znak)'; 'UZ_NAZIV' = 'Mali znak ispred naziva kartice'
                               'ZAGLAVLJE' = 'Samo u naslovu Analitike'; 'BEZ' = 'Bez znaka u mejlu (samo PDF i Excel)' }
$RepSectorCols = [ordered]@{ 'SEKTOR' = 'Boja sektora'; 'TEMA' = 'Boja teme kartica' }
# predlog sektora po nazivu pravila (prvi sektor cija se rijec nalazi u nazivu); '' = nema predloga
function Get-ORepSectorSuggest([string]$name) {
    $n = ([string]$name).ToLowerInvariant()
    if (-not $n.Trim()) { return '' }
    foreach ($k in @($RepSectors.Keys)) { foreach ($w in $RepSectors[$k].Keys) { if ($n.Contains($w)) { return [string]$k } } }
    return ''
}
function Test-ORepProfitType($r) {
    if ($r.Tip -eq 'OBRACUN') { return $true }
    if ($r.Tip -notlike 'PROD_*') { return $false }
    return -not ($r.Tip -eq 'PROD_ARTIKAL' -and $null -ne $r.RuModeUnsold -and $r.RuModeUnsold.IsChecked -eq $true)
}
# ComboBox sa kodovima (Tag) i nazivima
function Set-ORepLookCombo($cb, $items, [string]$sel) {
    $cb.Items.Clear()
    foreach ($k in @($items.Keys)) {
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = [string]$items[$k]; $it.Tag = [string]$k
        [void]$cb.Items.Add($it)
        if ([string]$k -eq $sel) { $cb.SelectedItem = $it }
    }
    if ($null -eq $cb.SelectedItem -and $cb.Items.Count -gt 0) { $cb.SelectedIndex = 0 }
}
function Get-ORepLookCombo($cb) { if ($null -ne $cb.SelectedItem) { return [string]$cb.SelectedItem.Tag } return '' }
function ConvertTo-ORepColor([string]$hex) { return [System.Windows.Media.ColorConverter]::ConvertFromString($hex) }
function New-ORepBrush([string]$hex) { $b = New-Object System.Windows.Media.SolidColorBrush (ConvertTo-ORepColor $hex); $b.Freeze(); return $b }
# trenutni izbor u prozoru (za pregled i cuvanje)
function Get-ORepLook($r) {
    $t = $(if ($null -ne $r.LookTheme -and $RepLookThemes.Contains($r.LookTheme)) { $r.LookTheme } else { 'CEROVO' })
    return @{ tema = $t; stil = (Get-ORepLookCombo $r.RuLookStyle); animacija = (Get-ORepLookCombo $r.RuLookAnim); hover = (Get-ORepLookCombo $r.RuLookHover)
              puls = ($r.RuLookPuls.IsChecked -eq $true); ugao = [int](Get-ORepLookCombo $r.RuLookRadius); sjenka = (Get-ORepLookCombo $r.RuLookShadow)
              logo = ($r.RuLookLogo.IsChecked -eq $true); outlook = ($r.RuLookVml.IsChecked -eq $true)
              ikona = $(if ($null -ne $r.RuLookMark) { Get-ORepLookCombo $r.RuLookMark } else { 'BEDZ' })
              ikonaBoja = $(if ($null -ne $r.RuLookMarkCol) { Get-ORepLookCombo $r.RuLookMarkCol } else { 'SEKTOR' })
              sek = $(if ($r.SekKey -and $RepSectors.Contains([string]$r.SekKey)) { [string]$r.SekKey } else { '' }) }
}
function Set-ORepLook($r, $v) {
    $r.LookTheme = $(if ($RepLookThemes.Contains([string]$v.tema)) { [string]$v.tema } else { 'CEROVO' })
    foreach ($rb in $r.RuLookThemes.Children) { $rb.IsChecked = ([string]$rb.Tag -eq $r.LookTheme) }
    Set-ORepLookCombo $r.RuLookStyle $RepLookStyles ([string]$v.stil)
    Set-ORepLookCombo $r.RuLookAnim $RepLookAnims ([string]$v.animacija)
    Set-ORepLookCombo $r.RuLookHover $RepLookHovers ([string]$v.hover)
    Set-ORepLookCombo $r.RuLookShadow $RepLookShadows ([string]$v.sjenka)
    Set-ORepLookCombo $r.RuLookRadius $RepLookRadii ([string]$v.ugao)
    $r.RuLookPuls.IsChecked = [bool]$v.puls; $r.RuLookLogo.IsChecked = [bool]$v.logo; $r.RuLookVml.IsChecked = [bool]$v.outlook
    if ($null -ne $r.RuLookMark) { Set-ORepLookCombo $r.RuLookMark $RepSectorStyles ([string]$v.ikona) }
    if ($null -ne $r.RuLookMarkCol) { Set-ORepLookCombo $r.RuLookMarkCol $RepSectorCols ([string]$v.ikonaBoja) }
}
# 3.67.0: ikonica sektora (WPF Path u kvadratu 24 x 24, skalirana na $size) i znak u krugu
function New-ORepSekIcon([string]$path, [double]$size, [string]$stroke, [double]$sw = 2) {
    $g = New-Object System.Windows.Controls.Grid; $g.Width = 24; $g.Height = 24
    $pa = New-Object System.Windows.Shapes.Path
    $pa.Data = [System.Windows.Media.Geometry]::Parse($path)
    $pa.Stroke = New-ORepBrush $stroke; $pa.StrokeThickness = $sw
    $pa.StrokeStartLineCap = 'Round'; $pa.StrokeEndLineCap = 'Round'; $pa.StrokeLineJoin = 'Round'
    [void]$g.Children.Add($pa)
    $vb = New-Object System.Windows.Controls.Viewbox; $vb.Width = $size; $vb.Height = $size; $vb.Child = $g
    return $vb
}
function New-ORepSekBadge([string]$path, [double]$dia, [string]$bg, [string]$fg) {
    $b = New-Object System.Windows.Controls.Border; $b.Width = $dia; $b.Height = $dia
    $b.CornerRadius = New-Object System.Windows.CornerRadius(($dia / 2)); $b.Background = New-ORepBrush $bg
    $ic = New-ORepSekIcon $path ($dia * 0.6) $fg 2.1; $ic.HorizontalAlignment = 'Center'; $ic.VerticalAlignment = 'Center'
    $b.Child = $ic
    return $b
}
# boja znaka: sektora ili teme (kao $l.MarkCol u skripti)
function Get-ORepMarkColor($v) {
    if (-not $v.sek) { return '' }
    if ($v.ikonaBoja -eq 'TEMA') { return [string]$RepLookThemes[$v.tema].Mid }
    return [string]$RepSectors[$v.sek].Color
}
function Select-ORepSector([string]$key) {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuSekChips) { return }
    foreach ($rb in $r.RuSekChips.Children) { if ([string]$rb.Tag -eq $key) { $rb.IsChecked = $true } }
}
# 3.68.0: krugovi sa sektorima (neaktivni samo kad su izabrani u ovom pravilu); poziva se i poslije izmjene sektora
function Build-ORepSekChips($r) {
    if ($null -eq $r -or $null -eq $r.RuSekChips) { return }
    if ($r.SekKey -and -not $RepSectors.Contains([string]$r.SekKey)) { $r.SekKey = '' }
    $r.RuSekChips.Children.Clear()
    foreach ($sk in @('') + @($RepSectors.Keys)) {
        if ($sk -and $null -ne $RepSectors[$sk].Active -and -not $RepSectors[$sk].Active -and [string]$sk -ne $r.SekKey) { continue }
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.Style = $r.RuLookThemes.FindResource('RuThemeChip'); $rb.GroupName = 'RuSek'; $rb.Tag = [string]$sk
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
        if ($sk) {
            $sd = $RepSectors[$sk]
            $bd = New-ORepSekBadge $sd.Path 22 $sd.Color '#FFFFFF'; $bd.Margin = New-Object System.Windows.Thickness(0, 0, 7, 0)
            $rb.ToolTip = "Sektor: $($sd.Name)"
            $nm = $sd.Name
        } else {
            $bd = New-Object System.Windows.Shapes.Ellipse; $bd.Width = 22; $bd.Height = 22; $bd.Margin = New-Object System.Windows.Thickness(0, 0, 7, 0)
            $bd.SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'ControlStrokeBrush'); $bd.StrokeThickness = 1.5
            $bd.StrokeDashArray = New-Object System.Windows.Media.DoubleCollection; [void]$bd.StrokeDashArray.Add(2); [void]$bd.StrokeDashArray.Add(2)
            $rb.ToolTip = 'Izvještaj bez znaka sektora'
            $nm = 'Bez sektora'
        }
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $nm; $tb.VerticalAlignment = 'Center'; $tb.FontSize = 12
        [void]$sp.Children.Add($bd); [void]$sp.Children.Add($tb); $rb.Content = $sp
        $rb.IsChecked = ([string]$sk -eq $r.SekKey)
        $rb.Add_Checked({ param($s, $e) $d = $state.RepDlg; if ($null -ne $d) { $d.SekKey = [string]$s.Tag; Update-ORepSekState } })
        [void]$r.RuSekChips.Children.Add($rb)
    }
}
# sektor: znakovi uz izbor stila, opis i predlog po nazivu pravila
function Update-ORepSekState {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuSekChips -or -not $r.LookReady) { return }
    $sek = $(if ($r.SekKey -and $RepSectors.Contains([string]$r.SekKey)) { [string]$r.SekKey } else { '' })
    Show-Visible $r.RuLookMarkPanel ($sek -ne '')
    Show-Visible $r.RuLookMarkColPanel ($sek -ne '')
    $h = $r.RuSekHint
    $h.Inlines.Clear()
    $sv = $state.RepSrvVer
    $old = ($sek -and $null -ne $sv -and $sv -lt $RepMarkNeed)
    if ($sek) {
        $st = Get-ORepLookCombo $r.RuLookMark
        $txt = 'Mejl: ' + $(switch ($st) { 'VODENI' { 'vodeni žig u karticama i znak u naslovu Analitike' } 'UZ_NAZIV' { 'mali znak ispred naziva kartica i u naslovu Analitike' }
                                           'ZAGLAVLJE' { 'znak i naziv sektora u naslovu Analitike' } 'BEZ' { 'bez znaka' } default { 'znak u krugu u ćošku kartica i u naslovu Analitike' } }) +
               '.  PDF: znak i naziv sektora pored naslova (na ostalim stranama mali znak)' + $(if ($st -eq 'VODENI') { ' i vodeni žig na svakoj strani' } else { '' }) +
               '.  Excel: znak desno od zaglavlja tabele i boja lista.'
        if ($st -eq 'VODENI') { $txt += '  Vodeni žig u mejlu vide Apple Mail, Gmail i novi Outlook; Outlook za Windows (klasični) prikazuje kartice bez njega.' }
        if ($old) { $txt += "  Pažnja: obilježje sektora pravi Posalji-Izvjestaje.ps1 $RepMarkNeed - na serveru je $sv (do zamjene skripte izvještaj stiže bez znaka)." }
        [void]$h.Inlines.Add((New-Object System.Windows.Documents.Run($txt)))
    } else {
        $sug = Get-ORepSectorSuggest $(if ($null -ne $r.RuName) { [string]$r.RuName.Text } else { '' })
        if ($sug) {
            [void]$h.Inlines.Add((New-Object System.Windows.Documents.Run('Predlog po nazivu pravila: ')))
            $hl = New-Object System.Windows.Documents.Hyperlink((New-Object System.Windows.Documents.Run([string]$RepSectors[$sug].Name)))
            $hl.Tag = $sug
            $hl.Add_Click({ param($s, $e) Select-ORepSector ([string]$s.Tag) })
            [void]$h.Inlines.Add($hl)
        } else {
            [void]$h.Inlines.Add((New-Object System.Windows.Documents.Run('Bez sektora - izvještaj bez znaka (kao do sada).')))
        }
    }
    $h.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($old) { 'WarnBrush' } else { 'MutedBrush' }))
    Update-ORepLookPreview
}
function Initialize-ORepKpi($r, $p) {
    if ($null -eq $r.RuKpi) { return }
    $r.LookReady = $false
    $ana = ($null -ne $p -and [bool]$p.analitika)
    $r.RuKpi.IsChecked = $(if ($null -ne $p -and $null -ne $p.kartice) { [bool]$p.kartice } else { $ana })
    $r.KpiTouched = ($null -ne $p -and $null -ne $p.kartice)
    $r.RuZarada.IsChecked = -not ($null -ne $p -and $null -ne $p.zarada -and -not [bool]$p.zarada)
    $r.RuZaradaRun.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'OkBrush')
    # izgled: iz pravila; stari parametar animacije = false -> bez animacije i efekta
    $v = $RepLookDefault.Clone()
    if ($null -ne $p -and $null -ne $p.animacije -and -not [bool]$p.animacije) { $v.animacija = 'BEZ'; $v.hover = 'BEZ' }
    $k = $(if ($null -ne $p) { $p.izgledKartica } else { $null })
    if ($null -ne $k) {
        foreach ($n in @('tema', 'stil', 'animacija', 'hover', 'sjenka', 'ikona', 'ikonaBoja')) { if ($k.$n) { $v[$n] = ([string]$k.$n).Trim().ToUpperInvariant() } }
        if ($null -ne $k.ugao -and $RepLookRadii.Contains([string][int]$k.ugao)) { $v.ugao = [int]$k.ugao }
        foreach ($n in @('puls', 'logo', 'outlook')) { if ($null -ne $k.$n) { $v[$n] = [bool]$k.$n } }
    }
    # teme: krug sa prelazom i naziv
    $r.RuLookThemes.Children.Clear()
    foreach ($tk in @($RepLookThemes.Keys)) {
        $th = $RepLookThemes[$tk]
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.Style = $r.RuLookThemes.FindResource('RuThemeChip'); $rb.GroupName = 'RuLookTheme'; $rb.Tag = $tk; $rb.ToolTip = "Tema: $($th.Name)"
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
        $el = New-Object System.Windows.Shapes.Ellipse; $el.Width = 20; $el.Height = 20; $el.Margin = New-Object System.Windows.Thickness(0, 0, 7, 0)
        $gb = New-Object System.Windows.Media.LinearGradientBrush((ConvertTo-ORepColor $th.Base), (ConvertTo-ORepColor $th.Deep), 45.0)
        $el.Fill = $gb
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $th.Name; $tb.VerticalAlignment = 'Center'; $tb.FontSize = 12
        [void]$sp.Children.Add($el); [void]$sp.Children.Add($tb); $rb.Content = $sp
        $rb.Add_Checked({ param($s, $e) $d = $state.RepDlg; if ($null -ne $d) { $d.LookTheme = [string]$s.Tag; if ($d.LookReady) { Update-ORepLookPreview } } })
        [void]$r.RuLookThemes.Children.Add($rb)
    }
    Set-ORepLook $r $v
    # 3.67.0: sektor - krug sa znakom u boji sektora i naziv; prvi izbor je Bez sektora (3.68.0: Build-ORepSekChips, sektori iz baze)
    $r.SekKey = ''
    if ($null -ne $p -and $p.sektor) { $sk0 = ([string]$p.sektor).Trim().ToUpperInvariant(); if ($RepSectors.Contains($sk0)) { $r.SekKey = $sk0 } }
    if ($null -ne $r.RuSekChips) {
        Build-ORepSekChips $r
        foreach ($cb in @($r.RuLookMark, $r.RuLookMarkCol)) { $cb.Add_SelectionChanged({ Update-ORepSekState }) }
        if ($null -ne $r.RuName) { $r.RuName.Add_TextChanged({ Update-ORepSekState }) }
        if ($null -ne $r.RuSekEdit) { $r.RuSekEdit.Add_Click({ Show-ORepSectors $state.RepDlg.Win }) }
    }
    Initialize-ORepMa $r $p                                                    # 4.16.0
    $r.RuKpi.Add_Click({ $d = $state.RepDlg; $d.KpiTouched = $true; Update-ORepKpiState })
    $r.RuZarada.Add_Click({ Update-ORepKpiState })
    foreach ($cb in @($r.RuLookStyle, $r.RuLookAnim, $r.RuLookHover, $r.RuLookShadow, $r.RuLookRadius)) { $cb.Add_SelectionChanged({ if ($state.RepDlg.LookReady) { Update-ORepLookPreview } }) }
    foreach ($cb in @($r.RuLookPuls, $r.RuLookLogo, $r.RuLookVml)) { $cb.Add_Click({ Update-ORepLookPreview }) }
    $r.RuLookPlay.Add_Click({ Invoke-ORepLookPlay })
    $r.RuLookReset.Add_Click({ $d = $state.RepDlg; $d.LookReady = $false; Set-ORepLook $d $RepLookDefault; $d.LookReady = $true; Update-ORepSekState; Invoke-ORepLookPlay })
    $lc = Get-ORepLayCard $r.Tip
    $acb = $(if ($null -ne $lc) { $r.Win.FindName($lc.Ana) } else { $null })
    $r.AnaCb = $acb
    if ($null -ne $acb) {
        $acb.Add_Checked({ $d = $state.RepDlg; if ($null -ne $d -and -not $d.KpiTouched) { $d.RuKpi.IsChecked = $true }; Update-ORepKpiState })
        $acb.Add_Unchecked({ $d = $state.RepDlg; if ($null -ne $d -and -not $d.KpiTouched) { $d.RuKpi.IsChecked = $false }; Update-ORepKpiState })
    }
    $r.LookReady = $true
    Update-ORepKpiState
    Update-ORepSekState
}
# ---------- 4.16.0: stavke analitike u tekstu mejla (acParametri.mejlAnalitika = { stavke, prvih }; server 1.48.0) ----------
$RepMaNeed = [version]'1.48.0'
$RepMaItems = [ordered]@{
    'artikal'  = @{ L = 'Top artikli'; Top = $true; Z = $true };                'artikalRUC' = @{ L = 'Top artikli po zaradi (RUC)'; Top = $true; Ruc = $true }
    'kupac'    = @{ L = 'Top kupci'; Top = $true };                             'kupacRUC'   = @{ L = 'Top kupci po zaradi (RUC)'; Top = $true; Ruc = $true }
    'grupa'    = @{ L = 'Primarne klasifikacije (P01, P02...)'; Z = $true };    'klas'       = @{ L = 'Top sekundarne klasifikacije'; Top = $true; Z = $true }
    'brend'    = @{ L = 'Top brendovi'; Top = $true; Z = $true };               'proizv'     = @{ L = 'Top proizvođači'; Top = $true; Z = $true }
    'dob'      = @{ L = 'Top dobavljači'; Top = $true; Z = $true };             'korisnik'   = @{ L = 'Top korisnici (nosilac troška)'; Top = $true }
    'placanje' = @{ L = 'Po načinu plaćanja'; Tip = 'Virman, kredit, gotovina, kartice po bankama... Račun plaćen na više načina se dijeli po plaćanjima.'; V = [version]'1.49.0' }      # 4.17.0
    'objekat'  = @{ L = 'Po objektima' };                                       'vrsta'      = @{ L = 'Po vrsti dokumenta' }
    'dani'     = @{ L = 'Po danima' };                                          'mjesec'     = @{ L = 'Po mjesecima' }
}
function Get-ORepMaNeed($keys) { $v = $RepMaNeed; foreach ($k in $keys) { if ($null -ne $RepMaItems[$k].V -and $RepMaItems[$k].V -gt $v) { $v = $RepMaItems[$k].V } }; return $v }
function Test-ORepMaStock($r) { return ($r.Tip -eq 'ZALIHE' -or ($r.Tip -eq 'PROD_ARTIKAL' -and $null -ne $r.RuModeUnsold -and $r.RuModeUnsold.IsChecked -eq $true)) }
function Test-ORepMaKey($r, [string]$k) {
    $it = $RepMaItems[$k]
    if (Test-ORepMaStock $r) { return [bool]$it.Z }
    return (-not $it.Ruc -or $r.RuZarada.IsChecked -eq $true)
}
function Get-ORepMaKeys($r) { if ($null -eq $r.MaBoxes) { return , @() }; return , @($r.MaBoxes.Keys | Where-Object { $r.MaBoxes[$_].IsChecked -eq $true -and (Test-ORepMaKey $r $_) }) }
function Initialize-ORepMa($r, $p) {
    if ($null -eq $r.RuMaBox) { return }
    if ($r.Tip -eq 'SQL' -or $r.Tip -eq 'PRATI') { Show-Visible $r.RuMaBox $false; return }      # vlastiti upit nema poznate kolone
    $m = $(if ($null -ne $p) { $p.mejlAnalitika } else { $null }); $sel = @(if ($null -ne $m) { $m.stavke | ForEach-Object { [string]$_ } })
    $n = $(if ($null -ne $m -and $m.prvih) { [string][int]$m.prvih } else { '10' })
    foreach ($q in @('5', '10', '15', '20', '30', '50')) { [void]$r.RuMaTop.Items.Add($q) }
    if (-not $r.RuMaTop.Items.Contains($n)) { [void]$r.RuMaTop.Items.Add($n) }
    $r.RuMaTop.SelectedItem = $n
    $r.MaBoxes = [ordered]@{}
    foreach ($k in $RepMaItems.Keys) {
        $cb = New-Object System.Windows.Controls.CheckBox; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 6, 4)
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $RepMaItems[$k].L; $tb.TextWrapping = 'Wrap'; $tb.MaxWidth = 138; $tb.FontSize = 12; $cb.Content = $tb
        $cb.IsChecked = ($sel -contains $k); $cb.Add_Click({ Update-ORepMa $state.RepDlg })
        if ($RepMaItems[$k].Tip) { $cb.ToolTip = $RepMaItems[$k].Tip }
        $r.MaBoxes[$k] = $cb; [void]$r.RuMaItems.Children.Add($cb)
    }
    $r.RuMaItems.Add_SizeChanged({ param($s, $e) foreach ($c in $s.Children) { $c.Content.MaxWidth = [Math]::Max(100, $s.ActualWidth / 2 - 36) } })      # naziv u jednom redu kad ima mjesta
    $r.RuMaNone.Add_Click({ $d = $state.RepDlg; foreach ($c in $d.MaBoxes.Values) { $c.IsChecked = $false }; Update-ORepMa $d })
}
function Update-ORepMa($r) {
    if ($null -eq $r -or $null -eq $r.MaBoxes) { return }
    foreach ($k in $r.MaBoxes.Keys) { Show-Visible $r.MaBoxes[$k] ((Test-ORepMaStock $r) -eq $false -or [bool]$RepMaItems[$k].Z); $r.MaBoxes[$k].IsEnabled = (Test-ORepMaKey $r $k) }
    $on = Get-ORepMaKeys $r; $z = Test-ORepMaStock $r
    $r.RuMaNone.IsEnabled = ($on.Count -gt 0)
    Show-Visible $r.RuMaTopRow (@($on | Where-Object { $RepMaItems[$_].Top }).Count -gt 0)
    $nv = Get-ORepMaNeed $on; $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $nv)
    $r.RuMaHint.Text = $(if ($on.Count -eq 0) { 'Izaberi šta da se vidi u mejlu. Bez izbora su, uz kartice pokazatelja, dva grafikona kao do sada.' }
                         elseif ($z) { "Izabrano: $($on.Count). Svaka stavka je tabela sa vrijednošću zalihe i udjelom." }
                         else { "Izabrano: $($on.Count). Svaka stavka je tabela sa iznosom i udjelom" + $(if ($r.RuZarada.IsChecked -eq $true) { ', zaradom (RUC) i maržom.' } else { '. Za zaradu i maržu uključi Zarada (RUC) i marža.' }) }) +
                       $(if ($on.Count -gt 0) { ' Šalje se i bez priloga; Analitika u prilogu ostaje cijela.' } else { '' }) +
                       $(if ($on.Count -gt 0 -and $old) { "  Pažnja: potrebna je Posalji-Izvjestaje.ps1 $nv, na serveru je $($state.RepSrvVer)." } else { '' })
    $r.RuMaHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($on.Count -gt 0 -and $old) { 'WarnBrush' } else { 'MutedBrush' }))
}
function Update-ORepKpiState {
    Update-ORepMa $state.RepDlg                                                # 4.16.0
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuKpi -or -not $r.LookReady) { return }
    $on = ($r.RuKpi.IsChecked -eq $true)
    $ana = ($null -ne $r.AnaCb -and $r.AnaCb.IsChecked -eq $true)
    $prof = Test-ORepProfitType $r
    Show-Visible $r.RuZarada $prof
    Show-Visible $r.RuLookBox ($on -or $ana)
    if ($on -or $ana) { Update-ORepLookPreview }
    $sv = $state.RepSrvVer
    $old = ($null -ne $sv -and $sv -lt $RepKpiNeed)
    $oldLook = ($null -ne $sv -and $sv -lt $RepLookNeed)
    $r.RuKpiHint.Text = $(if ($on) { 'Kartice idu u tekst mejla i kad Analitika nije u prilogu. Animacije i efekat pod mišem vide Apple Mail, iPhone / iPad i Outlook za Mac; Gmail i novi Outlook prikazuju iste kartice bez animacije, a Outlook za Windows (klasični) zaobljene kartice u boji teme (bez animacija - Word ih ne prikazuje).' }
                          else { 'Bez kartica u tekstu mejla (Analitika u prilogu ostaje po izboru iznad).' }) +
                        $(if ($old) { "  Pažnja: kartice bez Analitike i Analitika u PDF-u traže Posalji-Izvjestaje.ps1 $RepKpiNeed - na serveru je $sv." }
                          elseif ($oldLook) { "  Pažnja: zaradu, teme i izgled kartica pravi Posalji-Izvjestaje.ps1 $RepLookNeed - na serveru je $sv (do zamjene skripte izgled je kao do sada, bez zarade)." } else { '' })
    $r.RuKpiHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($old -or $oldLook) { 'WarnBrush' } else { 'MutedBrush' }))
}
# Pregled: 4 kartice kao u mejlu (prva istaknuta, Zarada svojom bojom kod prodaje i obracuna); boje i izgled kao u skripti (Get-AnaSkin)
function Get-ORepLookSamples($r) {
    $prof = (Test-ORepProfitType $r) -and $r.RuZarada.IsChecked -eq $true
    if ($r.Tip -eq 'OBRACUN') {
        $s = @(@{ L = 'Vrijednost bez PDV'; V = '128,450.20'; K = 'main' })
    } elseif ($r.Tip -like 'PROD_*' -and (Test-ORepProfitType $r)) {
        $s = @(@{ L = 'Prodaja sa PDV'; V = '155,424.74'; K = 'main' })
    } else {
        return @(@{ L = 'Artikala'; V = '12,286'; K = 'main' }, @{ L = 'Sa zalihom'; V = '8,123'; K = 'plain'; B = '66.1 %'; S = 'artikala' },
                 @{ L = 'Bez zalihe (0)'; V = '3,921'; K = 'plain'; B = '31.9 %'; S = 'artikala' }, @{ L = 'Ukupna zaliha'; V = '1,234,567.89'; K = 'plain' })
    }
    if ($prof) { $s += @{ L = 'Zarada (RUC)'; V = '31,220.55'; K = 'profit'; B = '24.3 %'; S = 'marža' } } else { $s += @{ L = 'PDV'; V = '26,974.54'; K = 'plain'; B = '17.4 %'; S = 'prodaje sa PDV' } }
    $s += @{ L = $(if ($r.Tip -eq 'OBRACUN') { 'Sa PDV' } else { 'Bez PDV' }); V = $(if ($r.Tip -eq 'OBRACUN') { '155,424.74' } else { '128,450.20' }); K = 'plain' }
    if ($prof) { $s += @{ L = 'Nabavna vrijednost'; V = '97,229.65'; K = 'plain'; B = '32.1 %'; S = 'RUC na nabavnu' } } else { $s += @{ L = 'Dokumenata'; V = '412'; K = 'plain' } }
    return $s
}
function New-ORepLookCard($smp, $v, [int]$idx) {
    $t = $RepLookThemes[$v.tema]
    $pal = $(if ($smp.K -eq 'profit') { $RepLookProfit[$t.Profit] } else { $t })
    $filled = ($v.stil -ne 'MINIMAL') -and ($smp.K -ne 'plain' -or $v.stil -eq 'SVE')
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius([double]$v.ugao)
    $bd.Padding = New-Object System.Windows.Thickness(13, 10, 11, 10); $bd.Margin = New-Object System.Windows.Thickness(0, 0, 10, 10)
    $bd.BorderThickness = New-Object System.Windows.Thickness(1)
    $lbl = '#6B7785'; $val = '#1F2328'; $sub = '#8A949E'; $bbg = $pal.Light; $bfg = $pal.Dark; $mk = $pal.MarkOff
    if ($filled) {
        $gb = New-Object System.Windows.Media.LinearGradientBrush
        $gb.StartPoint = New-Object System.Windows.Point(0, 0); $gb.EndPoint = New-Object System.Windows.Point(1, 1)
        foreach ($st in @(@($pal.Base, 0.0), @($pal.Mid, 0.55), @($pal.Deep, 1.0))) { [void]$gb.GradientStops.Add((New-Object System.Windows.Media.GradientStop((ConvertTo-ORepColor $st[0]), [double]$st[1]))) }
        $bd.Background = $gb; $bd.BorderBrush = New-ORepBrush $pal.Mid
        $lbl = $pal.OnLbl; $val = '#FFFFFF'; $sub = $pal.OnSub; $bbg = '#FFFFFF'; $bfg = $pal.OnBadge; $mk = $pal.Mark
    } else {
        # traka u boji (lijevo / gore): okvir sa prelazom u apsolutnim tackama - prvih 4 / 3 px boja trake, ostalo boja okvira
        $edge = { param([string]$bar, [string]$line, [bool]$top)
            $g = New-Object System.Windows.Media.LinearGradientBrush; $g.MappingMode = 'Absolute'
            $g.StartPoint = New-Object System.Windows.Point(0, 0); $g.EndPoint = $(if ($top) { New-Object System.Windows.Point(0, 3.2) } else { New-Object System.Windows.Point(4.2, 0) })
            [void]$g.GradientStops.Add((New-Object System.Windows.Media.GradientStop((ConvertTo-ORepColor $bar), 0.0)))
            [void]$g.GradientStops.Add((New-Object System.Windows.Media.GradientStop((ConvertTo-ORepColor $bar), 0.95)))
            [void]$g.GradientStops.Add((New-Object System.Windows.Media.GradientStop((ConvertTo-ORepColor $line), 1.0)))
            return $g }
        if ($v.stil -eq 'MINIMAL') {
            $bd.Background = New-ORepBrush $(if ($smp.K -eq 'profit') { $pal.Light } else { '#FFFFFF' })
            $bd.BorderThickness = New-Object System.Windows.Thickness(4, 1, 1, 1)
            $bd.BorderBrush = & $edge $(if ($smp.K -eq 'plain') { $t.Line } else { $pal.Mid }) $(if ($smp.K -eq 'profit') { $pal.Line } else { $t.Border }) $false
            if ($smp.K -ne 'plain') { $val = $pal.Text }
            if ($smp.K -eq 'profit') { $bbg = '#FFFFFF' }
        } elseif ($v.stil -eq 'TONIRANE') {
            $bd.Background = New-ORepBrush $t.Light; $bd.BorderThickness = New-Object System.Windows.Thickness(1, 3, 1, 1)
            $bd.BorderBrush = & $edge $t.Base $t.Line $true; $bbg = '#FFFFFF'
        } else { $bd.Background = New-ORepBrush '#FFFFFF'; $bd.BorderBrush = New-ORepBrush $t.Border }
    }
    # sjenka (i za pulsiranje / sjaj - kad je bez sjenke, providna)
    $fx = New-Object System.Windows.Media.Effects.DropShadowEffect
    $fx.Direction = 270
    $gc = $(if ($filled) { $pal.Glow } else { '16,24,40' }) -split ','
    $fx.Color = [System.Windows.Media.Color]::FromRgb([byte]$gc[0], [byte]$gc[1], [byte]$gc[2])
    switch ($v.sjenka) {
        'BEZ'      { $fx.Opacity = 0; $fx.BlurRadius = 8; $fx.ShadowDepth = 0 }
        'IZRAZENA' { if ($filled) { $fx.Opacity = 0.42; $fx.BlurRadius = 22; $fx.ShadowDepth = 7 } else { $fx.Opacity = 0.16; $fx.BlurRadius = 16; $fx.ShadowDepth = 4 } }
        default    { if ($filled) { $fx.Opacity = 0.32; $fx.BlurRadius = 14; $fx.ShadowDepth = 4 } else { $fx.Opacity = 0.09; $fx.BlurRadius = 5; $fx.ShadowDepth = 1 } }
    }
    $bd.Effect = $fx
    $tg = New-Object System.Windows.Media.TransformGroup
    [void]$tg.Children.Add((New-Object System.Windows.Media.ScaleTransform(1, 1))); [void]$tg.Children.Add((New-Object System.Windows.Media.TranslateTransform(0, 0)))
    $bd.RenderTransform = $tg; $bd.RenderTransformOrigin = New-Object System.Windows.Point(0.5, 0.5)
    # sadrzaj: naziv (i CEROVO ili znak sektora u cosku), vrijednost, znacka
    $g = New-Object System.Windows.Controls.Grid
    foreach ($i in 0..2) { [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
    $g.RowDefinitions[0].Height = [System.Windows.GridLength]::Auto; $g.RowDefinitions[1].Height = [System.Windows.GridLength]::Auto
    # 3.67.0: znak sektora (kao Get-AnaKpiCard u skripti)
    $ms = $(if ($v.sek) { [string]$v.ikona } else { '' })
    $mc = Get-ORepMarkColor $v
    $sp0 = $(if ($v.sek) { [string]$RepSectors[$v.sek].Path } else { '' })
    if ($ms -eq 'VODENI') {
        $wm = New-ORepSekIcon $sp0 56 $(if ($filled) { '#FFFFFF' } else { $mc }) 1.6
        $wm.Opacity = $(if ($filled) { 0.26 } else { 0.13 }); $wm.HorizontalAlignment = 'Right'; $wm.VerticalAlignment = 'Bottom'
        $wm.Margin = New-Object System.Windows.Thickness(0, 0, -8, -9); $wm.IsHitTestVisible = $false
        [System.Windows.Controls.Grid]::SetRowSpan($wm, 3); [void]$g.Children.Add($wm)
    }
    $tl = New-Object System.Windows.Controls.TextBlock; $tl.Text = $smp.L; $tl.FontSize = 11; $tl.FontWeight = 'SemiBold'; $tl.Foreground = New-ORepBrush $lbl; $tl.TextTrimming = 'CharacterEllipsis'
    $tl.Margin = New-Object System.Windows.Thickness(0, 0, $(if ($ms -eq 'BEDZ') { 24 } elseif ($v.logo) { 44 } else { 0 }), 0)
    if ($ms -eq 'UZ_NAZIV') {
        $lp = New-Object System.Windows.Controls.DockPanel
        $li = New-ORepSekIcon $sp0 12 $(if ($filled) { '#FFFFFF' } else { $mc }) 2.2; $li.Margin = New-Object System.Windows.Thickness(0, 0, 5, 0)
        [void]$lp.Children.Add($li); [void]$lp.Children.Add($tl)
        [void]$g.Children.Add($lp)
    } else { [void]$g.Children.Add($tl) }
    if ($ms -eq 'BEDZ') {
        $bz = New-ORepSekBadge $sp0 19 $(if ($filled) { '#FFFFFF' } else { $mc }) $(if ($filled) { $mc } else { '#FFFFFF' })
        $bz.HorizontalAlignment = 'Right'; $bz.VerticalAlignment = 'Top'; $bz.Margin = New-Object System.Windows.Thickness(0, -2, 0, 0)
        $bz.ToolTip = [string]$RepSectors[$v.sek].Name
        [void]$g.Children.Add($bz)
    } elseif ($v.logo) {
        $tm = New-Object System.Windows.Controls.TextBlock; $tm.Text = 'C E R O V O'; $tm.FontSize = 6.5; $tm.FontWeight = 'Bold'; $tm.Foreground = New-ORepBrush $mk
        $tm.HorizontalAlignment = 'Right'; $tm.VerticalAlignment = 'Top'; $tm.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
        [void]$g.Children.Add($tm)
    }
    $tv = New-Object System.Windows.Controls.TextBlock; $tv.Text = $smp.V; $tv.FontSize = 19; $tv.FontWeight = 'Bold'; $tv.Foreground = New-ORepBrush $val
    $tv.Margin = New-Object System.Windows.Thickness(0, 7, 0, 0); [System.Windows.Controls.Grid]::SetRow($tv, 1); [void]$g.Children.Add($tv)
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'; $sp.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0); $sp.MinHeight = 17
    if ($smp.B) {
        $pb = New-Object System.Windows.Controls.Border; $pb.CornerRadius = New-Object System.Windows.CornerRadius(8.5); $pb.Padding = New-Object System.Windows.Thickness(7, 1, 7, 1)
        $pb.Background = New-ORepBrush $bbg
        $pt = New-Object System.Windows.Controls.TextBlock; $pt.Text = $smp.B; $pt.FontSize = 10; $pt.FontWeight = 'Bold'; $pt.Foreground = New-ORepBrush $bfg; $pb.Child = $pt
        $st2 = New-Object System.Windows.Controls.TextBlock; $st2.Text = $smp.S; $st2.FontSize = 10; $st2.Foreground = New-ORepBrush $sub; $st2.Margin = New-Object System.Windows.Thickness(6, 1, 0, 0)
        [void]$sp.Children.Add($pb); [void]$sp.Children.Add($st2)
    }
    [System.Windows.Controls.Grid]::SetRow($sp, 2); [void]$g.Children.Add($sp)
    $bd.Child = $g
    $bd.Tag = @{ Fx = $fx; Op = $fx.Opacity; Blur = $fx.BlurRadius; Depth = $fx.ShadowDepth; Glow = $(if ($smp.K -eq 'profit') { $pal.Glow } else { $t.Glow }); Hi = ($smp.K -ne 'plain' -and ($filled -or $smp.K -eq 'profit')); Idx = $idx }
    $bd.Cursor = [System.Windows.Input.Cursors]::Hand
    $bd.Add_MouseEnter({ param($s, $e) Invoke-ORepLookHover $s $true })
    $bd.Add_MouseLeave({ param($s, $e) Invoke-ORepLookHover $s $false })
    return $bd
}
function Update-ORepLookPreview {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuLookPrev -or -not $r.LookReady) { return }
    $v = Get-ORepLook $r
    $r.RuLookPrev.Children.Clear()
    # 3.67.0: naslov Analitike - traka u boji teme i znak sektora desno
    if ($null -ne $r.RuLookBar) { $r.RuLookBar.Background = New-ORepBrush ([string]$RepLookThemes[$v.tema].Base) }
    if ($null -ne $r.RuLookPill) {
        $pon = ($v.sek -and $v.ikona -ne 'BEZ')
        Show-Visible $r.RuLookPill $pon
        if ($pon) {
            $mc = Get-ORepMarkColor $v; $sd = $RepSectors[$v.sek]
            $r.RuLookPill.Background = New-ORepBrush ([string]$sd.Light); $r.RuLookPill.BorderBrush = New-ORepBrush $mc
            $r.RuLookPillIcon.Content = New-ORepSekBadge $sd.Path 18 $mc '#FFFFFF'
            $r.RuLookPillText.Text = [string]$sd.Name; $r.RuLookPillText.Foreground = New-ORepBrush $mc
        }
    }
    $i = 0
    foreach ($smp in (Get-ORepLookSamples $r)) { [void]$r.RuLookPrev.Children.Add((New-ORepLookCard $smp $v $i)); $i++ }
    $noAnim = ($v.animacija -eq 'BEZ' -and $v.hover -eq 'BEZ' -and -not $v.puls)
    $r.RuLookPlay.IsEnabled = -not ($v.animacija -eq 'BEZ' -and -not $v.puls)
    $r.RuLookPlay.ToolTip = $(if ($noAnim) { 'Animacije su isključene' } else { 'Pusti animaciju kartica (kako je vide Apple Mail, iPhone / iPad i Outlook za Mac)' })
}
# animacija vrijednosti: od $from do $to poslije $delay ms (do tada $from), trajanje $dur ms, glatko usporavanje
function New-ORepLookAnim([double]$from, [double]$to, [int]$delay, [int]$dur) {
    $a = New-Object System.Windows.Media.Animation.DoubleAnimationUsingKeyFrames
    $kt = { param([int]$ms) [System.Windows.Media.Animation.KeyTime]::FromTimeSpan([TimeSpan]::FromMilliseconds($ms)) }
    [void]$a.KeyFrames.Add((New-Object System.Windows.Media.Animation.DiscreteDoubleKeyFrame($from, (& $kt 0))))
    if ($delay -gt 0) { [void]$a.KeyFrames.Add((New-Object System.Windows.Media.Animation.DiscreteDoubleKeyFrame($from, (& $kt $delay)))) }
    $k = New-Object System.Windows.Media.Animation.EasingDoubleKeyFrame($to, (& $kt ($delay + $dur)))
    $ez = New-Object System.Windows.Media.Animation.CubicEase; $ez.EasingMode = 'EaseOut'; $k.EasingFunction = $ez
    [void]$a.KeyFrames.Add($k)
    $a.FillBehavior = 'Stop'
    return $a
}
function Invoke-ORepLookPlay {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.RuLookPrev) { return }
    Update-ORepLookPreview
    $v = Get-ORepLook $r
    $step = $(if ($v.animacija -eq 'KLIZANJE') { 90 } else { 70 })
    $dur = switch ($v.animacija) { 'POJAVA' { 800 } 'KLIZANJE' { 600 } 'UVECANJE' { 500 } default { 550 } }
    $i = 0
    foreach ($c in $r.RuLookPrev.Children) {
        $d = $i * $step
        $sc = $c.RenderTransform.Children[0]; $tr = $c.RenderTransform.Children[1]
        if ($v.animacija -ne 'BEZ') {
            $c.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-ORepLookAnim 0 1 $d $dur))
            switch ($v.animacija) {
                'KLIZANJE' { $tr.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, (New-ORepLookAnim -16 0 $d $dur)) }
                'UVECANJE' { $sc.BeginAnimation([System.Windows.Media.ScaleTransform]::ScaleXProperty, (New-ORepLookAnim 0.9 1 $d $dur)); $sc.BeginAnimation([System.Windows.Media.ScaleTransform]::ScaleYProperty, (New-ORepLookAnim 0.9 1 $d $dur)) }
                'PODIZANJE' { $tr.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, (New-ORepLookAnim 8 0 $d $dur)) }
            }
        }
        if ($v.puls -and $c.Tag.Hi) {
            # tri blaga bljeska (sjaj oko kartice), kao u mejlu
            $fx = $c.Tag.Fx
            $p0 = 900 + $(if ($c.Tag.Idx -gt 0) { 400 } else { 0 })
            $pa = New-Object System.Windows.Media.Animation.DoubleAnimation($c.Tag.Op, [Math]::Max(0.55, $c.Tag.Op), [System.Windows.Duration]::new([TimeSpan]::FromMilliseconds(1400)))
            $pa.BeginTime = [TimeSpan]::FromMilliseconds($p0); $pa.AutoReverse = $true; $pa.RepeatBehavior = New-Object System.Windows.Media.Animation.RepeatBehavior(3); $pa.FillBehavior = 'Stop'
            $pb = New-Object System.Windows.Media.Animation.DoubleAnimation($c.Tag.Blur, ($c.Tag.Blur + 16), [System.Windows.Duration]::new([TimeSpan]::FromMilliseconds(1400)))
            $pb.BeginTime = [TimeSpan]::FromMilliseconds($p0); $pb.AutoReverse = $true; $pb.RepeatBehavior = New-Object System.Windows.Media.Animation.RepeatBehavior(3); $pb.FillBehavior = 'Stop'
            $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::OpacityProperty, $pa)
            $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::BlurRadiusProperty, $pb)
        }
        $i++
    }
}
# efekat pod misem u pregledu (kao .cerk:hover u mejlu)
function Invoke-ORepLookHover($c, [bool]$in) {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $c.Tag) { return }
    $h = Get-ORepLookCombo $r.RuLookHover
    if ($h -eq 'BEZ' -or -not $h) { return }
    $dur = [System.Windows.Duration]::new([TimeSpan]::FromMilliseconds(250))
    $sc = $c.RenderTransform.Children[0]; $tr = $c.RenderTransform.Children[1]; $fx = $c.Tag.Fx
    $an = { param([double]$to) $a = New-Object System.Windows.Media.Animation.DoubleAnimation; $a.To = $to; $a.Duration = $dur; $ez = New-Object System.Windows.Media.Animation.CubicEase; $ez.EasingMode = 'EaseOut'; $a.EasingFunction = $ez; return $a }
    $tr.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, (& $an $(if ($in -and $h -eq 'PODIZANJE') { -3 } else { 0 })))
    $s1 = $(if ($in -and $h -eq 'UVECANJE') { 1.035 } else { 1 })
    $sc.BeginAnimation([System.Windows.Media.ScaleTransform]::ScaleXProperty, (& $an $s1)); $sc.BeginAnimation([System.Windows.Media.ScaleTransform]::ScaleYProperty, (& $an $s1))
    if ($in) {
        $gc = $c.Tag.Glow -split ','
        $fx.Color = [System.Windows.Media.Color]::FromRgb([byte]$gc[0], [byte]$gc[1], [byte]$gc[2])
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::OpacityProperty, (& $an $(if ($h -eq 'SJAJ') { 0.7 } else { 0.34 })))
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::BlurRadiusProperty, (& $an $(if ($h -eq 'SJAJ') { 14 } else { 24 })))
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::ShadowDepthProperty, (& $an $(if ($h -eq 'SJAJ') { 0 } else { 9 })))
    } else {
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::OpacityProperty, (& $an $c.Tag.Op))
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::BlurRadiusProperty, (& $an $c.Tag.Blur))
        $fx.BeginAnimation([System.Windows.Media.Effects.DropShadowEffect]::ShadowDepthProperty, (& $an $c.Tag.Depth))
    }
}
# acParametri: zarada, izgledKartica, animacije (stariji server)
function Get-ORepLookParams($r) {
    $res = [ordered]@{}
    if ($null -eq $r.RuKpi -or -not $r.LookReady) { return $res }
    if ((Test-ORepProfitType $r) -and $r.RuZarada.IsChecked -ne $true) { $res['zarada'] = $false }
    $v = Get-ORepLook $r
    $diff = $false
    foreach ($k in @($RepLookDefault.Keys)) { if ([string]$v[$k] -ne [string]$RepLookDefault[$k]) { $diff = $true } }
    if ($diff) {
        $res['izgledKartica'] = [ordered]@{ tema = $v.tema; stil = $v.stil; animacija = $v.animacija; hover = $v.hover; puls = [bool]$v.puls; ugao = [int]$v.ugao; sjenka = $v.sjenka; logo = [bool]$v.logo; outlook = [bool]$v.outlook }
        if ($v.ikona -ne $RepLookDefault.ikona -or $v.ikonaBoja -ne $RepLookDefault.ikonaBoja) { $res['izgledKartica']['ikona'] = $v.ikona; $res['izgledKartica']['ikonaBoja'] = $v.ikonaBoja }
    }
    if ($v.animacija -eq 'BEZ' -and $v.hover -eq 'BEZ') { $res['animacije'] = $false }
    if ($v.sek) { $res['sektor'] = $v.sek }                                      # 3.67.0: obiljezje sektora (server 1.33.0)
    return $res
}
function Get-ORepFormat($r) {
    if ($r.RuFmtPdf.IsChecked -eq $true) { return 'PDF' }
    if ($r.RuFmtBoth.IsChecked -eq $true) { return 'OBA' }
    return 'XLSX'
}
function Update-ORepFormatState {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.FmtOn) { return }
    $f = Get-ORepFormat $r
    $no = Test-ORepNoAtt $r                                                   # 4.14.0: bez priloga
    Show-Visible $r.RuFmtOrientPanel ($f -ne 'XLSX' -and -not $no)
    $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepFmtNeed)
    $r.RuFmtHint.Text = $(switch ($f) {
        'PDF' { 'PDF za čitanje i štampu (i na telefonu): grupe kao trake u boji (i kartice), zbirovi podebljani, zaglavlje kolona na svakoj strani. Analitika (ako je izabrana) je prva strana PDF-a; sumarna tabela je u mejlu (list Sumarno samo uz Excel).' }
        'OBA' { 'Dva priloga u istom mejlu: PDF za čitanje i Excel za dalju obradu (sa listovima Analitika i Sumarno).' }
        default { 'Excel: brojevi i datumi kao vrijednosti (filter, sortiranje, zbir), uz listove Analitika i Sumarno po izboru.' } }) +
        $(if ($old -and $f -ne 'XLSX') { "  Pažnja: PDF šalje Posalji-Izvjestaje.ps1 $RepFmtNeed - na serveru je $($state.RepSrvVer) (do zamjene stiže Excel)." } else { '' })
    $r.RuFmtHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($old -and $f -ne 'XLSX') { 'WarnBrush' } else { 'MutedBrush' }))
    Update-ORepSalesColsState
    Update-ORepColCardState $r.OCC; Update-ORepColCardState $r.QCC             # 3.62.0
    Update-ORepLayCardFormat $r $f                                            # 3.61.0: naslov, dodaci i pregled kartice
    Set-ORepNoAttView $r $no
    Update-ORepMail $r
}
# bez priloga: nema pregleda dokumenta, zaglavlja firme ni strane PDF-a; tema tabele ostaje (vazi i za tabelu u mejlu)
function Set-ORepNoAttView($r, [bool]$no) {
    Show-Visible $r.RuFmtHint (-not $no); Show-Visible $r.RuPrevHead (-not $no)
    if ($null -ne $r.LayCard -and $r.LayCard.Prev) { $pv = $r.Win.FindName($r.LayCard.Prev); if ($null -ne $pv) { $pv.MaxHeight = $(if ($no) { 0 } else { [double]::PositiveInfinity }) } }
    if ($null -ne $r.RuOGradDocPrev) { $r.RuOGradDocPrev.MaxHeight = $(if ($no) { 0 } else { [double]::PositiveInfinity }) }
    if ($null -ne $r.RuZPdfPreview) { $r.RuZPdfPreview.MaxHeight = $(if ($no) { 0 } else { [double]::PositiveInfinity }) }
    if ($null -ne $r.LayCard) { $cb = $r.Win.FindName($r.LayCard.Ana); if ($null -ne $cb) { $cb.IsEnabled = -not $no; $cb.ToolTip = $(if ($no) { 'Analitika ide u prilog. Za mejl bez priloga izaberi stavke u Analitika u tekstu mejla.' } else { $null }) } }
    Set-ORepNoAttTbl $r $no
}
function Set-ORepNoAttTbl($r, [bool]$no) {
    foreach ($e in @($r.RuFirmTitle, $r.RuFirmSeg, $r.RuFirmHint)) { if ($null -ne $e) { $e.MaxHeight = $(if ($no) { 0 } else { [double]::PositiveInfinity }) } }
    if ($null -ne $r.RuTblTitle) { $r.RuTblTitle.Text = $(if ($no) { 'Boja tabele' } else { 'Izgled tabele (Excel i PDF)' }) }
    if ($null -ne $r.TblPick -and $null -ne $r.TblPick.Root) { $kp = $r.TblPick.Sw[''].Parent; foreach ($e in $r.TblPick.Root.Children) { if ($e -ne $kp) { Show-Visible $e (-not $no) } } }      # stil bira Stil tabele u mejlu, ovdje samo boja
    if ($null -ne $r.RuTblGroups) { Show-Visible $r.RuTblGroups (-not $no) }
}

# ---------- 3.60.0: prodaja - artikli (kao Prati artikal) i kolone u dokumentu ----------
# Kljucevi kolona kao $SalesColCat u Posalji-Izvjestaje.ps1 1.27.0 (acParametri.kolone); prva kolona (ident / objekat / nosilac
# troska / kupac) je uvijek u dokumentu. Bez izbora (podrazumijevane) = kolone kao do sada.
$RepSalesColCat = [ordered]@{
    'Slika' = 'Slika artikla'; 'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'; 'JM' = 'Jedinica mjere'; 'Brend' = 'Brend'; 'Dobavljac' = 'Primarni dobavljač'
    'Kolicina' = 'Količina'; 'Dokumenata' = 'Dokumenata'; 'Artikala' = 'Artikala'; 'Kupaca' = 'Kupaca'; 'BezPDV' = 'Bez PDV'; 'PDV' = 'PDV'; 'SaPDV' = 'Sa PDV'
    'Nabavna' = 'Nabavna vrijednost'; 'RUC' = 'Zarada (RUC)'; 'Marza' = 'Marža %'
    'Cijena' = 'Prosječna cijena (sa PDV)'; 'ProsjDok' = 'Prosjek po dokumentu'; 'Udio' = 'Udio %'; 'Zaliha' = 'Zaliha sada'; 'Zadnja' = 'Zadnja prodaja'
}
$RepSalesColAllowed = @{
    'PROD_ARTIKAL'  = @('Slika', 'Naziv', 'Klasifikacija', 'JM', 'Brend', 'Dobavljac', 'Kolicina', 'Dokumenata', 'Kupaca', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'Cijena', 'Udio', 'Zaliha', 'Zadnja')
    'PROD_OBJEKAT'  = @('Naziv', 'Dokumenata', 'Artikala', 'Kupaca', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
    'PROD_KORISNIK' = @('Naziv', 'Dokumenata', 'Artikala', 'Kupaca', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
    'PROD_KUPAC'    = @('Naziv', 'Dokumenata', 'Artikala', 'Kolicina', 'BezPDV', 'PDV', 'SaPDV', 'Nabavna', 'RUC', 'Marza', 'ProsjDok', 'Udio', 'Zadnja')
}
$RepSalesFirstCol = @{ 'PROD_ARTIKAL' = 'Ident'; 'PROD_OBJEKAT' = 'Objekat'; 'PROD_KORISNIK' = 'Nosilac troška'; 'PROD_KUPAC' = 'Kupac' }
$RepSalesMaxArt = 2000
function Get-ORepSalesColDefault([string]$tip) {
    if ($tip -eq 'PROD_ARTIKAL') { return , @('Naziv', 'Klasifikacija', 'JM', 'Kolicina', 'Dokumenata', 'BezPDV', 'PDV', 'SaPDV', 'Udio') }
    return , @('Naziv', 'Dokumenata', 'BezPDV', 'PDV', 'SaPDV', 'Udio')
}
# ---------- 3.62.0: Kolone u dokumentu za Obracun, Bez prodaje i Vlastiti upit (kao Prati artikal) ----------
# Kljucevi kao u Posalji-Izvjestaje.ps1 1.29.0: $ObrColCat (acParametri.kolone; Broj je uvijek prvi), $UnsoldColCat
# (acParametri.koloneNeprodati; Ident je uvijek prvi); Vlastiti upit: acParametri.bezKolona = kolone rezultata koje se ne prikazuju.
$RepColsNeed = [version]'1.29.0'
$RepObrColCat = [ordered]@{
    'Datum' = 'Datum'; 'Kupac' = 'Kupac'; 'Objekat' = 'Objekat'; 'Ident' = 'Ident'; 'Slika' = 'Slika artikla'; 'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'
    'Brend' = 'Brend'; 'Dobavljac' = 'Primarni dobavljač'; 'Nosilac' = 'Nosilac troška'; 'Kolicina' = 'Količina'; 'JM' = 'Jedinica mjere'; 'Cijena' = 'Cijena (bez PDV)'
    'CijenaPDV' = 'Cijena sa PDV'; 'Rabat' = 'Rabat %'; 'PDVp' = 'PDV %'; 'Popust' = 'Popust'; 'Vrijednost' = 'Vrijednost bez PDV'; 'PDV' = 'PDV (iznos)'
    'SaPDV' = 'Vrijednost sa PDV'; 'Nabavna' = 'Nabavna vrijednost'; 'RUC' = 'Zarada (RUC)'; 'Marza' = 'Marža %'
}
$RepObrColDefault = @('Datum', 'Kupac', 'Ident', 'Naziv', 'Kolicina', 'JM', 'Cijena', 'Rabat', 'PDVp', 'Popust', 'Vrijednost', 'SaPDV')
$RepUnsoldColCat = [ordered]@{
    'Naziv' = 'Naziv'; 'Klasifikacija' = 'Klasifikacija'; 'JM' = 'Jedinica mjere'; 'Brend' = 'Brend'; 'Proizv' = 'Proizvođač'; 'Dobavljac' = 'Primarni dobavljač'
    'Zaliha' = 'Zaliha'; 'Cijena' = 'Cijena sa PDV'; 'Vrijednost' = 'Vrijednost zalihe'; 'Zadnja' = 'Zadnja prodaja'; 'Dana' = 'Dana od zadnje prodaje'
}
$RepUnsoldColDefault = @('Naziv', 'Klasifikacija', 'JM', 'Zaliha', 'Cijena', 'Vrijednost', 'Zadnja', 'Dana')
# 3.66.0: kolone zarade (Posalji-Izvjestaje.ps1 1.32.0) - nabavna vrijednost = kolicina x nabavna cijena sa stavke (anStockPrice)
$RepProfitCols = @{ 'Nabavna' = 'Količina × nabavna (zalihe) cijena sa stavke dokumenta - kao Pantheonovi pregledi RVC'
                    'RUC' = 'Zarada (razlika u cijeni) = vrijednost bez PDV - nabavna vrijednost'
                    'Marza' = 'Marža % = zarada / vrijednost bez PDV × 100' }
# kartica kolona: $pfx = prefiks kontrola (RuO = Obracun, RuQ = Vlastiti upit); Boxes = kljuc -> CheckBox
function New-ORepColCard($r, [string]$pfx) {
    $w = $r.Win
    $cc = @{ Pfx = $pfx; Boxes = [ordered]@{}; Default = @(); First = '' }
    foreach ($k in @('ColsCard', 'Cols', 'ColsBase', 'ColsAll', 'PicPanel', 'PicSize', 'ColsHint')) { $cc[$k] = $w.FindName($pfx + $k) }
    $cc.ColsBase.Tag = $cc; $cc.ColsAll.Tag = $cc
    $cc.ColsBase.Add_Click({ param($s, $e) $cc = $s.Tag; foreach ($k in @($cc.Boxes.Keys)) { $cc.Boxes[$k].IsChecked = ($cc.Default -contains $k) }; Update-ORepColCardState $cc })
    $cc.ColsAll.Add_Click({ param($s, $e) $cc = $s.Tag; foreach ($b in $cc.Boxes.Values) { $b.IsChecked = $true }; Update-ORepColCardState $cc })
    return $cc
}
# kvacice: $cat = kljuc -> naziv (redom), $sel = izabrani kljucevi, $first = prva kolona (uvijek u dokumentu, '' = nema)
function Set-ORepColCardItems($cc, $cat, $sel, [string]$first) {
    $cc.Cols.Children.Clear(); $cc.Boxes = [ordered]@{}; $cc.First = $first
    if ($first) {
        $cb0 = New-Object System.Windows.Controls.CheckBox
        $cb0.Content = $first; $cb0.IsChecked = $true; $cb0.IsEnabled = $false; $cb0.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4)
        [void]$cc.Cols.Children.Add($cb0)
    }
    foreach ($k in @($cat.Keys)) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = [string]$cat[$k]; $tb.TextWrapping = 'Wrap'
        $cb.Content = $tb; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4); $cb.Tag = $cc
        $cb.IsChecked = (@($sel) -contains $k)
        if ($k -eq 'Slika') { $tb.FontWeight = 'SemiBold'; $cb.ToolTip = 'Slika artikla u svakom redu (PDF i Excel)' }
        if ($RepProfitCols.ContainsKey($k)) {                         # 3.66.0: zarada (server 1.32.0)
            $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'OkBrush'); $cb.ToolTip = $RepProfitCols[$k]
        }
        $cb.Add_Click({ param($s, $e) Update-ORepColCardState $s.Tag })
        [void]$cc.Cols.Children.Add($cb)
        $cc.Boxes[$k] = $cb
    }
    Update-ORepColCardState $cc
}
function Get-ORepColCardKeys($cc) {
    if ($null -eq $cc) { return , @() }
    return , @($cc.Boxes.Keys | Where-Object { $cc.Boxes[$_].IsChecked -eq $true })
}
function Update-ORepColCardState($cc) {
    if ($null -eq $cc -or $null -eq $cc.ColsHint) { return }
    $r = $state.RepDlg
    $pic = ($cc.Boxes.Contains('Slika') -and $cc.Boxes['Slika'].IsChecked -eq $true)
    if ($null -ne $cc.PicPanel) { Show-Visible $cc.PicPanel $pic }
    $n = @($cc.Boxes.Values | Where-Object { $_.IsChecked -eq $true }).Count + $(if ($cc.First) { 1 } else { 0 })
    $f = $(if ($null -ne $r -and $null -ne $r.FmtOn) { Get-ORepFormat $r } else { 'XLSX' })
    $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepColsNeed)
    $cc.ColsHint.Text = $(if ($cc.Boxes.Count -eq 0) { [string]$cc.EmptyText } else { "Izabrano kolona: $n" }) +
        $(if ($cc.Boxes.Count -gt 0 -and $f -ne 'XLSX' -and $n -gt 12) { '  ·  za PDF je preglednije do 12 kolona (ili položena strana)' } elseif ($pic) { '  ·  slika artikla u svakom redu' } else { '' }) +
        $(if ($old) { "  ·  izbor kolona pravi Posalji-Izvjestaje.ps1 $RepColsNeed (na serveru je $($state.RepSrvVer) - do zamjene stižu osnovne kolone)" }
          elseif ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepLookNeed -and @($cc.Boxes.Keys | Where-Object { $RepProfitCols.ContainsKey($_) -and $cc.Boxes[$_].IsChecked -eq $true }).Count -gt 0) {
              "  ·  kolone zarade pravi Posalji-Izvjestaje.ps1 $RepLookNeed (na serveru je $($state.RepSrvVer) - do zamjene se ne prikazuju)" } else { '' })
}
# Obracun: kolone iz pravila (bez = podrazumijevane)
function Initialize-ORepObrCols($r, $p) {
    $r.OCC = New-ORepColCard $r 'RuO'
    $r.OCC.Default = $RepObrColDefault
    $sel = @(if ($null -ne $p -and $null -ne $p.kolone) { @($p.kolone) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $RepObrColCat.Contains($_) } })
    if ($sel.Count -eq 0) { $sel = $RepObrColDefault }
    $px = $(if ($null -ne $p -and $p.slikaPx) { [Math]::Max(24, [Math]::Min(200, [int]$p.slikaPx)) } else { 48 })
    Initialize-APicSizeCombo $r.OCC.PicSize { Update-ORepColCardState $state.RepDlg.OCC } $px -NoNone
    Set-ORepColCardItems $r.OCC $RepObrColCat $sel 'Broj dokumenta'
}
# Vlastiti upit: kolone poslednjeg pokretanja upita (bez pokretanja: samo spisak sakrivenih iz pravila)
function Initialize-ORepSqlCols($r, $p) {
    $r.QCC = New-ORepColCard $r 'RuQ'
    Show-Visible $r.QCC.ColsBase $false
    $r.QSkip = @(if ($null -ne $p -and $null -ne $p.bezKolona) { @($p.bezKolona) | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ } })
    Update-ORepSqlColsCard $r
}
function Update-ORepSqlColsCard($r) {
    if ($null -eq $r.QCC) { return }
    $cols = @($r.SqlCols)
    if ($null -eq $r.SqlCols -or $cols.Count -eq 0) {
        $r.QCC.Cols.Children.Clear(); $r.QCC.Boxes = [ordered]@{}
        $r.QCC.EmptyText = 'Kolone rezultata se vide kad pokreneš upit (Pokreni).' + $(if ($r.QSkip.Count -gt 0) { ' Sada se ne prikazuju: ' + ($r.QSkip -join ', ') + '.' } else { ' Sada se prikazuju sve kolone upita.' })
        Update-ORepColCardState $r.QCC
        return
    }
    $cat = [ordered]@{}
    foreach ($c in $cols) { if ($c -and -not $cat.Contains($c)) { $cat[$c] = $c } }
    $skip = $(if ($r.QCC.Boxes.Count -gt 0) { @($r.QCC.Boxes.Keys | Where-Object { $r.QCC.Boxes[$_].IsChecked -ne $true }) } else { $r.QSkip })
    Set-ORepColCardItems $r.QCC $cat @($cat.Keys | Where-Object { $skip -notcontains $_ }) ''
}
# kolone koje se ne prikazuju (Vlastiti upit); $null = nepoznato (upit nije pokrenut) - ostaje sacuvano
function Get-ORepSqlSkip($r) {
    if ($null -eq $r.QCC -or $r.QCC.Boxes.Count -eq 0) { return , @($r.QSkip) }
    return , @($r.QCC.Boxes.Keys | Where-Object { $r.QCC.Boxes[$_].IsChecked -ne $true })
}
# Prodaja po artiklu - bez prodaje: katalog kolona za karticu prodaje (isti prozor, drugi katalog)
function Get-ORepSalesColSpec($r) {
    $un = ($r.Tip -eq 'PROD_ARTIKAL' -and $null -ne $r.RuModeUnsold -and $r.RuModeUnsold.IsChecked -eq $true)
    if ($un) { return @{ Un = $true; Allowed = @($RepUnsoldColCat.Keys); Default = $RepUnsoldColDefault; First = 'Ident'; Cat = $RepUnsoldColCat } }
    return @{ Un = $false; Allowed = $RepSalesColAllowed[$r.Tip]; Default = (Get-ORepSalesColDefault $r.Tip); First = $RepSalesFirstCol[$r.Tip]; Cat = $RepSalesColCat }
}

# kartica Kolone u dokumentu za tip prodaje; $sel = izabrani kljucevi ($null = podrazumijevani); 3.62.0: i Bez prodaje (drugi katalog)
function Initialize-ORepSalesCols($r, $sel, [int]$px) {
    $spec = Get-ORepSalesColSpec $r
    $allow = $spec.Allowed
    if ($null -eq $allow) { return }
    if ($null -eq $sel) { $sel = $spec.Default }
    $sel = @($sel | Where-Object { $allow -contains $_ })
    if ($sel.Count -eq 0) { $sel = $spec.Default }
    $r.SColsUn = $spec.Un
    $r.RuSCols.Children.Clear()
    $r.SCols = [ordered]@{}
    $cb0 = New-Object System.Windows.Controls.CheckBox
    $cb0.Content = $spec.First; $cb0.IsChecked = $true; $cb0.IsEnabled = $false; $cb0.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4)
    [void]$r.RuSCols.Children.Add($cb0)
    foreach ($k in $allow) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $spec.Cat[$k]; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 10, 4)
        $cb.IsChecked = ($sel -contains $k)
        if ($k -eq 'Slika') { $cb.FontWeight = 'SemiBold'; $cb.ToolTip = 'Slika artikla u svakom redu (PDF i Excel)' }
        if ($k -eq 'Zaliha') { $cb.ToolTip = 'Zaliha u trenutku slanja, zbir objekata za zalihu iz Podešavanja slanja' }
        $cb.Add_Click({ Update-ORepSalesColsState })
        [void]$r.RuSCols.Children.Add($cb)
        $r.SCols[$k] = $cb
    }
    if ($null -eq $r.SPicInit) {
        $r.SPicInit = $true
        Initialize-APicSizeCombo $r.RuSPicSize { Update-ORepSalesColsState } $(if ($px -gt 0) { [Math]::Min(200, $px) } else { 48 }) -NoNone
        $r.RuSColsBase.Add_Click({ $r = $state.RepDlg; $d = (Get-ORepSalesColSpec $r).Default; foreach ($k in @($r.SCols.Keys)) { $r.SCols[$k].IsChecked = ($d -contains $k) }; Update-ORepSalesColsState })
        $r.RuSColsAll.Add_Click({ $r = $state.RepDlg; foreach ($cb in $r.SCols.Values) { $cb.IsChecked = $true }; Update-ORepSalesColsState })
    }
    Update-ORepSalesColsState
}
function Get-ORepSalesColKeys($r) {
    if ($null -eq $r.SCols) { return , @() }
    return , @($r.SCols.Keys | Where-Object { $r.SCols[$_].IsChecked -eq $true })
}
function Update-ORepSalesColsState {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.SCols -or $null -eq $r.RuSColsCard) { return }
    $pic = ($r.SCols.Contains('Slika') -and $r.SCols['Slika'].IsChecked -eq $true)
    Show-Visible $r.RuSPicPanel $pic
    $n = 1 + @($r.SCols.Values | Where-Object { $_.IsChecked -eq $true }).Count
    $f = $(if ($null -ne $r.FmtOn) { Get-ORepFormat $r } else { 'XLSX' })
    $need = $(if ($r.SColsUn) { $RepColsNeed } else { $RepFmtNeed })                  # Bez prodaje: kolone od 1.29.0
    $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $need)
    $r.RuSColsHint.Text = "Izabrano kolona: $n" +
        $(if ($f -ne 'XLSX' -and $n -gt 12) { '  ·  za PDF je preglednije do 12 kolona (ili položena strana)' } elseif ($pic) { '  ·  slika artikla u svakom redu' } else { '' }) +
        $(if ($old) { "  ·  izbor kolona pravi Posalji-Izvjestaje.ps1 $need (na serveru je $($state.RepSrvVer) - do zamjene stižu osnovne kolone)" } else { '' })
}
# ---------- 3.60.0 / 3.61.0: spisak artikala u pravilu (Prodaja, Obracun) - kao Prati artikal ----------
# $r.AL = aktivni spisak: Table, Grid, Search, Find, Count, Info, Remove, Clear, Empty, Pattern (polje obrasca ili $null),
# What (tekst u info redu), Pfx (prefiks kontrola u XAML-u). U prozoru je aktivan samo jedan tip pa i jedan spisak.
function Get-ORepArtListIdents($r) {
    if ($null -eq $r.AL -or $null -eq $r.AL.Table) { return , @() }
    return , @($r.AL.Table.Rows | ForEach-Object { ([string]$_['Ident']).Trim() } | Where-Object { $_ } | Select-Object -Unique)
}
function Get-ORepSalesIdents($r) { return , (Get-ORepArtListIdents $r) }
# $pfx: prefiks kontrola (RuS = Prodaja, RuOA = Obracun); $ids: sacuvani identi (redom); $pattern: polje obrasca (ili $null)
function Initialize-ORepArtList($r, [string]$pfx, [string[]]$ids, $pattern, [string]$what) {
    $w = $r.Win
    $al = @{ Pfx = $pfx; Pattern = $pattern; What = $what }
    foreach ($k in @('Count', 'Search', 'Find', 'ListInfo', 'Remove', 'Clear', 'Grid', 'Empty')) { $al[$k] = $w.FindName($pfx + $k) }
    $r.AL = $al
    $al.Table = New-ORepWatchTable
    $al.PicCol = Add-ORepWatchColumns $al.Grid $w
    $al.Grid.ItemsSource = $al.Table.DefaultView
    Register-APicGrid $al.Grid { $state.ORConn } $al.PicCol
    $w.Add_Closed({ param($s, $e) foreach ($g in @('RuSGrid', 'RuOAGrid')) { Unregister-APicGrid ($s.FindName($g)) } })
    Add-OClearButton $al.Search $w
    if ($null -ne $pattern) { Add-OClearButton $pattern $w; $pattern.Add_TextChanged({ Update-ORepArtListState }) }
    $al.Search.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-ORepArtListFind } })
    $al.Find.Add_Click({ Invoke-ORepArtListFind })
    $al.Remove.Add_Click({ Remove-ORepArtListRows })
    $al.Clear.Add_Click({
        $r = $state.RepDlg; $al = $r.AL
        $n = $al.Table.Rows.Count
        if ($n -eq 0) { return }
        if ($n -gt 3 -and -not (Show-Confirm $r.Win $RepTypes[$r.Tip].Label "Ukloniti svih $n artikala iz izvještaja? Izvještaj će tada obuhvatiti sve artikle (po ostalim kriterijumima)." 'Ukloni sve' $true)) { return }
        $al.Table.Rows.Clear(); Update-ORepArtListState
    })
    $al.Grid.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Delete') { $e.Handled = $true; Remove-ORepArtListRows } })
    # sacuvani identi: naziv, zaliha i slika iz baze (redoslijed kao u pravilu)
    $ids = @($ids | Where-Object { $_ } | Select-Object -Unique)
    if ($ids.Count -gt 0) {
        try {
            $q = Invoke-ORepArtQuery $r.Conn '' ([string[]]$ids) '' $false ([string[]](Get-ORepObjects)) ($ids.Count + 50)
            $byId = @{}
            foreach ($x in $q.Rows.Rows) { $byId[([string]$x['Ident']).Trim().ToUpperInvariant()] = $x }
            foreach ($id in $ids) {
                $x = $byId[$id.ToUpperInvariant()]
                $nr = $al.Table.NewRow()
                $nr['Oznaci'] = $false; $nr['Ident'] = $id
                if ($null -ne $x) { foreach ($c in @('Naziv', 'Klasifikacija', 'JM', 'Aktivan', 'Webshop', 'SlikaB', 'Zaliha', 'Cijena')) { $nr[$c] = $x[$c] } }
                else { $nr['Naziv'] = '(nema u šifarniku artikala)'; $nr['SlikaB'] = 0 }
                $al.Table.Rows.Add($nr)
            }
        } catch {
            foreach ($id in $ids) { $nr = $al.Table.NewRow(); $nr['Oznaci'] = $false; $nr['Ident'] = $id; $nr['SlikaB'] = 0; $al.Table.Rows.Add($nr) }
            Set-Msg $r.RuStatus ('Podaci o artiklima se ne mogu učitati: ' + $_.Exception.Message) 'err' -NoToast
        }
    }
    Update-ORepArtListState
}
# Prodaja (3.60.0): spisak + ident po obrascu (RuIdenti) cuvani zajedno u acParametri.identi
function Initialize-ORepSalesArt($r, [string]$identi) {
    $toks = @(($identi -split '[,;\r\n]+') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $r.RuIdenti.Text = (@($toks | Where-Object { $_.Contains('%') }) -join ', ')
    Initialize-ORepArtList $r 'RuS' ([string[]]@($toks | Where-Object { -not $_.Contains('%') })) $r.RuIdenti 'Prodaja samo ovih artikala'
}
function Update-ORepArtListState {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.AL -or $null -eq $r.AL.Table) { return }
    $al = $r.AL
    $n = $al.Table.Rows.Count
    $pat = $(if ($null -ne $al.Pattern) { $al.Pattern.Text.Trim() } else { '' })
    $al.Count.Text = $(if ($n -gt 0) { "$n $(Get-ORepWatchWord $n)" + $(if ($pat) { ' + obrazac' } else { '' }) } elseif ($pat) { 'po obrascu' } else { 'svi artikli' })
    Show-Visible $al.Empty ($n -eq 0)
    $al.Remove.IsEnabled = ($n -gt 0); $al.Clear.IsEnabled = ($n -gt 0)
    $al.ListInfo.Text = $(if ($n -gt 0) { $al.What + $(if ($pat) { ' i artikala po obrascu' } else { '' }) + '  ·  zaliha: objekti iz Podešavanja slanja' } else { '' })
}
function Update-ORepSalesArtState { Update-ORepArtListState }
function Remove-ORepArtListRows {
    $r = $state.RepDlg; $al = $r.AL
    $sel = @($al.Grid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row })
    if ($sel.Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi red (ili više redova uz Ctrl / Shift) koji se uklanja iz izvještaja.' 'err' -NoToast; return }
    foreach ($x in $sel) { $al.Table.Rows.Remove($x) }
    Update-ORepArtListState
    Set-Msg $r.RuStatus "Uklonjeno iz izvještaja: $($sel.Count)." 'muted' -NoToast
}
# Enter / lupa: izbor artikala (jedan ili vise) i upis u spisak izvjestaja
function Invoke-ORepArtListFind {
    $r = $state.RepDlg; $al = $r.AL
    $have = @{}
    foreach ($x in $al.Table.Rows) { $have[([string]$x['Ident']).Trim().ToUpperInvariant()] = 1 }
    $picked = Show-ORepArtPicker $r.Win $r.Conn $al.Search.Text ([string[]](Get-ORepObjects)) $have 'PRODAJA'
    if ($null -eq $picked -or @($picked).Count -eq 0) { [void]$al.Search.Focus(); return }
    $added = 0; $full = $false
    foreach ($x in @($picked)) {
        $id = ([string]$x['Ident']).Trim()
        if (-not $id -or $have.ContainsKey($id.ToUpperInvariant())) { continue }
        if ($al.Table.Rows.Count -ge $RepSalesMaxArt) { $full = $true; break }
        $nr = $al.Table.NewRow()
        foreach ($c in @('Ident', 'Naziv', 'Klasifikacija', 'JM', 'Aktivan', 'Webshop', 'SlikaB', 'Zaliha', 'Cijena')) { $nr[$c] = $x[$c] }
        $nr['Oznaci'] = $false
        $al.Table.Rows.Add($nr)
        $have[$id.ToUpperInvariant()] = 1
        $added++
    }
    $al.Search.Text = ''
    Update-ORepArtListState
    if ($added -gt 0) {
        $last = $al.Table.DefaultView[$al.Table.DefaultView.Count - 1]
        $al.Grid.ScrollIntoView($last); $al.Grid.SelectedItem = $last
        Set-Msg $r.RuStatus ("Dodato u izvještaj: $added (ukupno $($al.Table.Rows.Count))." + $(if ($full) { " Najviše $RepSalesMaxArt artikala - za više upiši klasifikacije." } else { '' })) $(if ($full) { 'err' } else { 'ok' }) -NoToast
    }
    [void]$al.Search.Focus()
}

function Save-ORepRule([switch]$KeepOpen) {      # -KeepOpen: prozor ostaje otvoren (Pregled mejla); sacuvano = $r.SaveOk
    $r = $state.RepDlg
    $name = $r.RuName.Text.Trim(); $klas = $r.RuKlas.Text.Trim()
    $to = Get-ORepRecipients ((Get-MailBoxAddrs $r.To) -join '; ')
    $mask = -join @($r.Days | ForEach-Object { if ($_.IsChecked -eq $true) { '1' } else { '0' } })
    $times = @($r.RuTime.Text -split '[,;\s]+' | Where-Object { $_ })
    $badT = @($times | Where-Object { $_ -notmatch '^([01]?\d|2[0-3]):[0-5]\d$' })
    if (-not $name) { Set-Msg $r.RuStatus 'Upiši naziv pravila.' 'err'; [void]$r.RuName.Focus(); return }
    if (-not $klas -and $r.Tip -eq 'ZALIHE') { Set-Msg $r.RuStatus 'Upiši bar jednu klasifikaciju (npr. P03%).' 'err'; [void]$r.RuKlas.Focus(); return }
    $cc = Get-ORepRecipients ((Get-MailBoxAddrs $r.Cc) -join '; ')
    if ($cc.Bad.Count -gt 0) { Set-Msg $r.RuStatus ('Neispravne CC adrese: ' + ($cc.Bad -join ', ')) 'err'; [void]$r.Cc.Input.Focus(); return }
    # tip (3.32.0): ugradjeni (prodaja: i drugi tip prodaje) ili vlastiti naziv - za sva pravila
    $tc = Get-ORepTypeChoice $r
    if ($tc.Err) { Set-Msg $r.RuStatus $tc.Err 'err'; [void]$r.RuType.Focus(); return }
    if ($tc.Key -ne $r.Tip) { Set-ORepSalesType $r $tc.Key }
    $pj = [ordered]@{}
    if ($tc.Name) { $pj['tipNaziv'] = $tc.Name }
    if ($r.Tip -eq 'ZALIHE') {
        $zo = Get-ORepObjPicked $r.ZObj
        if ($zo.Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jedan objekat za zalihu (ili klikni Podrazumijevani).' 'err'; return }
        if (-not (Test-ORepSameSet $zo (Get-ORepObjects))) { $pj['objekti'] = $zo }      # podrazumijevani se ne cuvaju (prate podesavanja)
        if ($r.RuBez.IsChecked -eq $true) { $pj['bezZalihe'] = $true }
        if ($r.RuLock.IsChecked -eq $true) { $pj['zakljucani'] = $true }
        $op = [Math]::Max(0, $r.RuStockOp.SelectedIndex)
        if ($op -gt 0) {
            $sv = ConvertTo-ORepStock $r.RuStockVal.Text
            if ($null -eq $sv) { Set-Msg $r.RuStatus 'Upiši vrijednost zalihe (broj, npr. 2.0000).' 'err'; [void]$r.RuStockVal.Focus(); return }
            $pj['zalihaUslov'] = $RepStockOps[$op].Key; $pj['zalihaVrijednost'] = $sv
        }
        $li = [Math]::Max(0, $r.RuLayout.SelectedIndex)
        $lc = Get-ORepZLayoutCode $li (Get-ORepZDim $r)                       # 3.35.0: tabela + kriterijum
        if ($lc.Count -gt 0) {
            foreach ($k in $lc.Keys) { $pj[$k] = $lc[$k] }
            if ($li -eq 2 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.18.0') {
                Set-Msg $r.RuStatus "Kartice pravi Posalji-Izvjestaje.ps1 1.18.0 - na serveru je $($state.RepSrvVer). Pravilo je sačuvano, ali dok se skripta ne zamijeni, Excel stiže kao obična tabela." 'muted' -NoToast
            } elseif ($lc.Contains('grupa') -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.20.0') {
                Set-Msg $r.RuStatus "Grupe po ovom kriterijumu pravi Posalji-Izvjestaje.ps1 1.20.0 - na serveru je $($state.RepSrvVer). Pravilo je sačuvano, ali dok se skripta ne zamijeni, Excel stiže kao obična tabela." 'muted' -NoToast
            }
            if ($r.RuGap.SelectedIndex -eq 1) { $pj['razmak'] = 2 }
            if ($r.RuGroupTitle.IsChecked -ne $true) { $pj['bezNaslovaGrupe'] = $true }
        }
        if ($r.RuZSum.IsChecked -eq $true) {
            $zs = @($r.ZSumBoxes.Keys | Where-Object { $r.ZSumBoxes[$_].IsChecked -eq $true })
            if ($zs.Count -gt 0) { $pj['sumarno'] = $zs }
        }
        if ($r.RuZAna.IsChecked -eq $true) { $pj['analitika'] = $true }
        if ($r.ColBoxes.Contains('Slika') -and $r.ColBoxes['Slika'].IsChecked -eq $true -and $null -ne $r.RuPicSize) { $pj['slikaPx'] = Get-APicSizeFromCombo $r.RuPicSize }
    } elseif ($r.Tip -eq 'PRATI') {
        $wsp = Get-ORepWatchSaveParams $r                                        # Prati artikal (3.58.0)
        if ($wsp.Err) { Set-Msg $r.RuStatus $wsp.Err 'err'; if ($null -ne $wsp.Focus) { [void]$wsp.Focus.Focus() }; return }
        foreach ($k in $wsp.P.Keys) { $pj[$k] = $wsp.P[$k] }
        $klas = $wsp.Klas
    } elseif ($r.Tip -eq 'SQL') {
        $sp = Get-ORepSqlParams
        if ($sp.Err) { Set-Msg $r.RuStatus $sp.Err 'err'; [void]$r.RuSql.Focus(); return }
        foreach ($k in $sp.P.Keys) { $pj[$k] = $sp.P[$k] }
        if ($sp.P.Contains('bezKolona') -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepColsNeed) {
            Set-Msg $r.RuStatus "Izbor kolona pravi Posalji-Izvjestaje.ps1 $RepColsNeed - na serveru je $($state.RepSrvVer). Do zamjene stižu sve kolone upita." 'muted' -NoToast
        }
    } elseif ($r.Tip -eq 'OBRACUN') {
        $ob = Get-ORepObrParams
        if (@($ob.vrste).Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jednu vrstu dokumenta (kao u Pantheonu).' 'err'; [void]$r.RuObrDt.Focus(); return }
        $gOn = Test-ORepGrad $r                                                 # 4.10.0
        if ($gOn) {
            $ge = Get-ORepGradErr $r; if ($ge) { Set-Msg $r.RuStatus "Gradovi: $ge" 'err'; return }
            if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepGradNeed) {
                # stara skripta ne zna za gradove i poslala bi detaljni obracun sa svim stavkama
                Set-Msg $r.RuStatus "Izvještaj po gradovima pravi Posalji-Izvjestaje.ps1 $RepGradNeed (na serveru je $($state.RepSrvVer)). Prvo zamijeni skriptu na serveru - inače bi stigao detaljni obračun." 'err'; return
            }
            if ($r.RuOGradClr.IsChecked -eq $true -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepGradClrNeed) {
                Set-Msg $r.RuStatus "Boje gradova pravi Posalji-Izvjestaje.ps1 $RepGradClrNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte tabela stiže bez boja." 'muted' -NoToast
            }
            if ($r.RuOGradDocs.SelectedIndex -gt 0 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepGradDocNeed) {
                Set-Msg $r.RuStatus ("Spisak računa u ovom obliku pravi Posalji-Izvjestaje.ps1 $RepGradDocNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte stiže " +
                    $(if ($state.RepSrvVer -lt $RepGradDocsNeed) { 'samo zbir po gradovima.' } else { 'poseban Excel sa grupama u bojama.' })) 'muted' -NoToast
            }
        } elseif ((Get-ORepObjPicked $r.OObj).Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jedan objekat (ili klikni Svi).' 'err'; return }
        $dp = Get-ORepDlgPeriod $r.RuObrPeriod $r.TxtFromRuObr $r.TxtToRuObr
        if ($dp.Err) { Set-Msg $r.RuStatus "Period: $($dp.Err)" 'err'; [void]$r.TxtFromRuObr.Focus(); return }
        if ($ob.Contains('identi') -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.28.0') {
            # bez nove skripte server ne zna za spisak artikala i poslao bi obracun SVIH artikala
            Set-Msg $r.RuStatus "Spisak artikala u obračunu radi tek sa Posalji-Izvjestaje.ps1 1.28.0 (na serveru je $($state.RepSrvVer)). Prvo zamijeni skriptu na serveru - inače bi stigao obračun svih artikala." 'err'; return
        }
        if (-not $gOn -and (Get-ORepColCardKeys $r.OCC).Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jednu kolonu u dokumentu (pored broja dokumenta).' 'err'; return }
        if ($ob.Contains('kolone') -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepColsNeed) {
            Set-Msg $r.RuStatus "Kolone obračuna po izboru pravi Posalji-Izvjestaje.ps1 $RepColsNeed - na serveru je $($state.RepSrvVer). Do zamjene stižu osnovne kolone." 'muted' -NoToast
        }
        foreach ($k in $ob.Keys) { $pj[$k] = $ob[$k] }
        if ($ob.Contains('izgled') -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.19.0') {
            Set-Msg $r.RuStatus "Izgled obračuna pravi Posalji-Izvjestaje.ps1 1.19.0 - na serveru je $($state.RepSrvVer). Do zamjene skripte Excel stiže kao ispis 164." 'muted' -NoToast
        }
    } else {
        $sp = Get-ORepSalesParams
        if ($sp.Period.Err) { Set-Msg $r.RuStatus "Period: $($sp.Period.Err)" 'err'; [void]$r.TxtFromRu.Focus(); return }
        if (@($sp.VrsteEff).Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jednu vrstu dokumenta (ili klikni Podrazumijevane).' 'err'; [void]$r.RuDt.Focus(); return }
        if ($sp.ObjNone) { Set-Msg $r.RuStatus 'Izaberi bar jedan objekat (ili klikni Svi).' 'err'; return }
        $pj['period'] = $sp.Period.Key
        if ($sp.Period.Key -eq 'OPCIONO') { $pj['od'] = $sp.Period.Od.ToString('yyyy-MM-dd'); $pj['do'] = $sp.Period.Do.ToString('yyyy-MM-dd') }
        $pj['objekti'] = @($sp.Objekti); $pj['top'] = [int]$sp.Top
        if (@($sp.Vrste).Count -gt 0) { $pj['vrste'] = @($sp.Vrste) }                # prazno = podrazumijevane (Posalji-Izvjestaje.ps1 $SalesDocTypes)
        if ($sp.Identi) { $pj['identi'] = $sp.Identi }
        if ($sp.Analitika) { $pj['analitika'] = $true }
        if ($sp.Unsold) { $pj['nacin'] = 'NEPRODATI'; $pj['samoAktivni'] = [bool]$sp.UnAkt; $pj['samoSaZalihom'] = [bool]$sp.UnZal }
        if (@($sp.Sumarno).Count -gt 0) { $pj['sumarno'] = @($sp.Sumarno) }
        # 3.60.0 / 3.62.0: kolone (podrazumijevane se ne cuvaju); Bez prodaje ima svoj spisak, izbor drugog nacina ostaje sacuvan
        $ck = Get-ORepSalesColKeys $r
        if ($ck.Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jednu kolonu u dokumentu (pored prve).' 'err'; return }
        $other = $(if ($null -ne $r.SColSel) { $r.SColSel[$(if ($sp.Unsold) { 'SOLD' } else { 'UN' })] } else { $null })
        if ($sp.Unsold) {
            if (-not (Test-ORepSameSet $ck $RepUnsoldColDefault)) { $pj['koloneNeprodati'] = $ck }
            if ($null -ne $other -and @($other).Count -gt 0 -and -not (Test-ORepSameSet @($other) (Get-ORepSalesColDefault $r.Tip))) { $pj['kolone'] = @($other) }
            if (-not (Test-ORepSameSet $ck $RepUnsoldColDefault) -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepColsNeed) {
                Set-Msg $r.RuStatus "Kolone izvještaja Bez prodaje pravi Posalji-Izvjestaje.ps1 $RepColsNeed - na serveru je $($state.RepSrvVer). Do zamjene stižu osnovne kolone." 'muted' -NoToast
            }
        } else {
            if (-not (Test-ORepSameSet $ck (Get-ORepSalesColDefault $r.Tip))) { $pj['kolone'] = $ck }
            if ($ck -contains 'Slika') { $pj['slikaPx'] = [Math]::Max(24, [Math]::Min(200, [int](Get-APicSizeFromCombo $r.RuSPicSize))) }
            if ($r.Tip -eq 'PROD_ARTIKAL' -and $null -ne $other -and @($other).Count -gt 0 -and -not (Test-ORepSameSet @($other) $RepUnsoldColDefault)) { $pj['koloneNeprodati'] = @($other) }
        }
        $sl = Get-ORepSalesLayoutParams $r                                     # grupe / kartice (3.32.0 / 1.19.0)
        foreach ($k in $sl.Keys) { $pj[$k] = $sl[$k] }
        if ($sl.Count -gt 0 -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.19.0') {
            Set-Msg $r.RuStatus "Grupe i kartice prodaje pravi Posalji-Izvjestaje.ps1 1.19.0 - na serveru je $($state.RepSrvVer). Do zamjene skripte Excel stiže kao obična tabela." 'muted' -NoToast
        }
    }
    if ($r.Tip -ne 'PRATI' -and $null -ne $r.RuKpi -and $null -ne $r.FmtOn) {  # 3.64.0: kartice u mejlu (server 1.31.0)
        $pj['kartice'] = ($r.RuKpi.IsChecked -eq $true)
        $lp = Get-ORepLookParams $r                                              # 3.66.0: zarada i izgled kartica (server 1.32.0)
        foreach ($k in @($lp.Keys)) { $pj[$k] = $lp[$k] }
    }
    if ($r.Tip -ne 'PRATI' -and $null -ne $r.FmtOn) {                         # 3.60.0: prilog PDF / Excel / oba (Excel se ne cuva)
        $ff = Get-ORepFormat $r
        if ($ff -ne 'XLSX') { $pj['format'] = $ff; if ($r.RuFmtOrient.SelectedIndex -eq 1) { $pj['orijentacija'] = 'USPRAVNO' } }
        if (($ff -ne 'XLSX' -or $pj.Contains('kolone')) -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepFmtNeed) {
            Set-Msg $r.RuStatus "PDF i izbor kolona pravi Posalji-Izvjestaje.ps1 $RepFmtNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte stiže Excel sa osnovnim kolonama." 'muted' -NoToast
        }
    }
    if ($null -ne $r.TblPick) {                                                # 3.72.0 / 3.74.0: izgled tabele i zaglavlje firme (server 1.37.0 / 1.38.0)
        $tl = Get-ORepTblLook $r
        if ($null -ne $tl) {
            $pj['izgledTabele'] = [ordered]@{ tema = $tl.Tema; zaglavlje = $tl.Zaglavlje; zebra = [bool]$tl.Zebra; linije = $tl.Linije }
            if ($tl.Gustina -and $tl.Gustina -ne 'NORMALNO') { $pj['izgledTabele']['gustina'] = $tl.Gustina }
            if ($tl.Grupe) { $pj['izgledTabele']['grupe'] = $true }                 # 4.3.0 / 1.40.0
        }
        $fn = Get-ORepFirmNum $r
        if ($fn -gt 0) { $pj['zaglavljeFirme'] = $(if ($fn -eq 2) { 'SVAKA' } else { 'PRVA' }) }
    }
    if (Test-ORepNoSun $r) {                                                   # 4.15.0 (server 1.47.0)
        $pj['bezNedjelje'] = $true
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepNoSunNeed) {
            Set-Msg $r.RuStatus "Izvještaj bez nedjelje pravi Posalji-Izvjestaje.ps1 $RepNoSunNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte ponedjeljkom stiže nedjelja." 'muted' -NoToast
        }
    }
    $mk = Get-ORepMaKeys $r                                                    # 4.16.0 (server 1.48.0)
    if ($mk.Count -gt 0) {
        $pj['mejlAnalitika'] = [ordered]@{ stavke = [string[]]$mk; prvih = [int]$r.RuMaTop.SelectedItem }
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt (Get-ORepMaNeed $mk)) {
            Set-Msg $r.RuStatus "Izabrane stavke analitike u mejlu pravi Posalji-Izvjestaje.ps1 $(Get-ORepMaNeed $mk) - na serveru je $($state.RepSrvVer). Do zamjene skripte mejl stiže bez njih ili bez načina plaćanja." 'muted' -NoToast
        }
    }
    $ml = Get-ORepMailParams $r                                                # 4.14.0: bez priloga, stil tabele u mejlu (server 1.46.0)
    foreach ($k in @($ml.Keys)) { $pj[$k] = $ml[$k] }
    if ($ml.Count -and $null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepMailNeed) {
        Set-Msg $r.RuStatus "$(if ($ml.Contains('prilog')) { 'Mejl bez priloga' } else { 'Stil tabele u mejlu' }) pravi Posalji-Izvjestaje.ps1 $RepMailNeed - na serveru je $($state.RepSrvVer). Do zamjene skripte $(if ($ml.Contains('prilog')) { 'stiže prilog' } else { 'stiže klasična tabela' })." 'muted' -NoToast
    }
    $subj = $r.RuSubject.Text.Trim()
    if ($subj -and $subj -ne $r.SubjectDefault) { $pj['naslov'] = $subj }
    if ($cc.Ok.Count -gt 0) { $pj['cc'] = $cc.Ok -join '; ' }        # podrazumijevani naslov se ne cuva
    $dts = Get-ORepDateList $r                                                # 3.67.0: tacni datumi (server 1.33.0)
    if ($dts.Bad.Count -gt 0) { Set-Msg $r.RuStatus ('Vrijeme za datum ' + ($dts.Bad -join ', ') + ' mora biti u obliku 07:30 (više vremena odvojenih zarezom).') 'err'; return }
    if ($dts.Items.Count -gt 0) { $pj['datumi'] = $dts.Items }
    if ($RepFiskTypes -contains $r.Tip -and $null -ne $r.RuFisk) { $pj['fiskalizovano'] = ($r.RuFisk.IsChecked -eq $true) }      # 4.4.0 (server 1.41.0)
    $paramJson = $(if ($pj.Count -gt 0) { $pj | ConvertTo-Json -Compress -Depth 8 } else { '' })      # 4.10.0: gradovi imaju objekte u drugom nivou
    if ($to.Bad.Count -gt 0) { Set-Msg $r.RuStatus ('Neispravne adrese: ' + ($to.Bad -join ', ')) 'err'; [void]$r.To.Input.Focus(); return }
    if ($to.Ok.Count -eq 0) { Set-Msg $r.RuStatus 'Upiši bar jednu adresu primaoca.' 'err'; [void]$r.To.Input.Focus(); return }
    if ($mask -eq '0000000' -and $dts.Items.Count -eq 0) { Set-Msg $r.RuStatus 'Izaberi bar jedan dan ili datum u kalendaru (Tačni datumi).' 'err'; return }
    if (($mask -ne '0000000' -and $times.Count -eq 0) -or $badT.Count -gt 0) { Set-Msg $r.RuStatus 'Vrijeme mora biti u obliku 07:30 (više vremena odvojenih zarezom).' 'err'; [void]$r.RuTime.Focus(); return }
    $timeText = (@($times | ForEach-Object { ([TimeSpan]::Parse($_)).ToString('hh\:mm') }) | Sort-Object -Unique) -join ', '
    $colKeys = (@($r.ColBoxes.Keys | Where-Object { $r.ColBoxes[$_].IsChecked -eq $true })) -join ', '
    if ($r.Tip -eq 'PRATI') { $colKeys = $wsp.Cols }
    $prefix = Get-ORepSafeName $r.RuPrefix.Text
    if (-not $prefix) { $prefix = $(if ($r.Tip -eq 'PRATI') { 'Pracenje' } else { 'Zalihe' }) }
    # Prati artikal: bez tabela praćenja ili sa starijom skriptom na serveru pravilo se čuva isključeno (stara skripta bi ga
    # poslala kao Artikli i zalihe, a bez tabela svako slanje je greška)
    $r.SaveNote = ''
    if ($r.Tip -eq 'PRATI') {
        $why = @()
        if ($state.RepWatchTables -ne $true) { $why += 'u bazi još nema tabela praćenja (pokreni jednom SETUP_-_Cer_IT_pracenje_artikala.sql)' }
        if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepWatchNeed) { $why += "na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - potrebna je $RepWatchNeed" }
        if ($why.Count -gt 0 -and $r.RuOn.IsChecked -eq $true) {
            $r.RuOn.IsChecked = $false
            $r.SaveNote = "Sačuvano kao isključeno: $($why -join '; '). Poslije toga uključi pravilo."
        }
    }
    $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = [string]$v } }
    $prm = @{ '@n' = (& $nv $name 100); '@k' = (& $nv $klas 400); '@p' = (& $nv ($to.Ok -join '; ') 1000)
              '@d' = (New-OVarchar $mask 7); '@v' = (New-OVarchar $timeText 100)
              '@a' = [int]($r.RuAkt.IsChecked -eq $true); '@z' = [int]($r.RuZal.IsChecked -eq $true); '@u' = [int]($r.RuOn.IsChecked -eq $true)
              '@w' = [int]($r.RuWeb.IsChecked -eq $true); '@kol' = (& $nv $colKeys 1000); '@pre' = (& $nv $prefix 50)
              '@tip' = (New-OVarchar $r.Tip 20); '@par' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = -1; Value = $(if ($paramJson) { $paramJson } else { $null }) }
              '@usr' = (New-OVarchar $LoginUser 128) }
    if ($r.Tip -eq 'PRATI') { $prm['@a'] = [int]$wsp.Akt; $prm['@w'] = [int]$wsp.Web; $prm['@z'] = 0 }      # Samo aktivni / webshop za artikle iz klasifikacija
    try {
        if ($null -eq $r.Id) {
            Invoke-OSql $r.Conn 'SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Pravila (acNaziv, acKlasifikacije, acPrimaoci, acDani, acVrijeme, anSamoAktivni, anSamoSaZalihom, anSamoWebshop, acKolone, acPrefiks, acTip, acParametri, anUkljuceno, adTimeChg, acUserChg) VALUES (@n, @k, @p, @d, @v, @a, @z, @w, @kol, @pre, @tip, @par, @u, GETDATE(), @usr); SELECT CAST(SCOPE_IDENTITY() AS int);' $prm 'scalar'
        } else {
            $prm['@id'] = [int]$r.Id
            Invoke-OSql $r.Conn 'SET NOCOUNT ON; UPDATE dbo._Izvjestaji_Pravila SET acNaziv = @n, acKlasifikacije = @k, acPrimaoci = @p, acDani = @d, acVrijeme = @v, anSamoAktivni = @a, anSamoSaZalihom = @z, anSamoWebshop = @w, acKolone = @kol, acPrefiks = @pre, acTip = @tip, acParametri = @par, anUkljuceno = @u, adTimeChg = GETDATE(), acUserChg = @usr WHERE anId = @id; SELECT @@ROWCOUNT;' $prm 'scalar'
        }
        Write-AuditLog "OPER    [$($r.Conn.Server) / $($r.Conn.Database)]  Izvjestaji: pravilo $(if ($null -eq $r.Id) { 'dodato' } else { 'izmijenjeno' }): $name | $klas -> $($to.Ok -join '; ') | $(Format-ORepSchedule $mask $paramJson) $timeText | webshop: $($r.RuWeb.IsChecked -eq $true) | tip: $($r.Tip) $paramJson | kolone: $colKeys | prefiks: $prefix | ukljuceno: $($r.RuOn.IsChecked -eq $true)"
        if ($null -eq $r.Id) { $r.Id = [int]$state.ORes }               # novo pravilo: dalje se mijenja ovo (ne dodaje se ponovo)
        if ($pj.Contains('tipNaziv')) { Register-ORepCustomType $r.Conn ([string]$pj['tipNaziv']) }      # novi vlastiti tip u spisak tipova (3.32.0: svi tipovi)
        $r.Saved = $true; $r.SaveOk = $true
        $r.SavedName = $name
        if ($r.SaveNote) { Set-Msg $r.RuStatus $r.SaveNote 'err' -NoToast }
        if ($KeepOpen) { return }
        $r.Win.Close()
    } catch { Set-Msg $r.RuStatus ('Greška, pravilo nije upisano: ' + $_.Exception.Message) 'err' }
}

# ---------- prozor: podesavanja slanja ----------
function Show-ORepSettings {
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $s = $state.RepSet
    $w = New-WpfWindow $repSetXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $r = @{ Win = $w; Conn = $conn }
    foreach ($n in @('SeHost', 'SePort', 'SeSsl', 'SeNoCert', 'SeUser', 'SeFrom', 'SeFromName', 'SeObj', 'SeTestTo', 'SeTest', 'SeTestInfo', 'SeStatus', 'SeSave', 'SeSig', 'SeSigInfo',
                     'SeResCard', 'SeResOn', 'SeResInfo', 'SeResFields', 'SeImapHost', 'SeImapPort', 'SeImapSsl', 'SeResMin', 'SeImapTest', 'SeResStatus')) { $r[$n] = $w.FindName($n) }
    $state.RepDlg = $r
    $r.SeHost.Text = ([string]$s['acSmtpServer']).Trim(); $r.SePort.Text = [string]$s['anSmtpPort']
    $r.SeSsl.IsChecked = [bool]$s['anSsl']; $r.SeNoCert.IsChecked = [bool]$s['anBezProvjereCertifikata']
    $r.SeUser.Text = ([string]$s['acSmtpKorisnik']).Trim(); $r.SeFrom.Text = ([string]$s['acPosiljalac']).Trim()
    $r.SeFromName.Text = ([string]$s['acPosiljalacNaziv']).Trim()
    $r.SeObj.Text = ((Get-ORepObjects) -join ', ')
    foreach ($tb in @($r.SeHost, $r.SeUser, $r.SeFrom, $r.SeFromName)) { Add-OClearButton $tb $w }
    $r.TestTo = New-MailBox $w $r.SeTestTo @() (Get-MailContacts $conn)
    $r.SeSave.Add_Click({ if (Save-ORepSettings) { Set-Msg $state.RepDlg.SeStatus 'Podešavanja su sačuvana.' 'ok' } })
    $r.SeTest.Add_Click({ Invoke-ORepTest })
    $r.SeSig.Add_Click({ $r = $state.RepDlg; Show-SigDialog $r.Conn $r.Win; Update-ORepSigInfo })
    Initialize-ORepResend $r $s                                               # 3.60.0: dugme Ponovo mi posalji izvjestaj
    $w.Add_ContentRendered({ Update-ORepSigInfo })
    [void]$w.ShowDialog()
    $state.RepDlg = $null
    Update-ORep
}

# Stanje potpisa u mejlovima (kartica u Podesavanjima slanja)
function Update-ORepSigInfo {
    $r = $state.RepDlg
    if ($null -eq $r -or $null -eq $r.SeSigInfo) { return }
    $r.SeSigInfo.Text = Get-SigStatusText $r.Conn
}

function Save-ORepSettings {
    $r = $state.RepDlg
    $port = 0
    if (-not [int]::TryParse($r.SePort.Text.Trim(), [ref]$port) -or $port -lt 1 -or $port -gt 65535) { Set-Msg $r.SeStatus 'Port mora biti broj (npr. 587 ili 25).' 'err'; return $false }
    $host_ = $r.SeHost.Text.Trim(); $from = $r.SeFrom.Text.Trim()
    if (-not $host_) { Set-Msg $r.SeStatus 'Upiši mail server.' 'err'; return $false }
    if ($from -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Set-Msg $r.SeStatus 'Adresa pošiljaoca nije ispravna (npr. izvjestaji@firma.com).' 'err'; return $false }
    $obj = (@($r.SeObj.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })) -join ', '
    if (-not $obj) { Set-Msg $r.SeStatus 'Upiši bar jedan objekat za zalihu.' 'err'; return $false }
    $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = [string]$v } }
    try {
        Invoke-OSql $r.Conn 'SET NOCOUNT ON; UPDATE dbo._Izvjestaji_Postavke SET acSmtpServer = @h, anSmtpPort = @port, anSsl = @ssl, anBezProvjereCertifikata = @nc, acSmtpKorisnik = @u, acPosiljalac = @f, acPosiljalacNaziv = @fn, acObjekti = @o, adTimeChg = GETDATE(), acUserChg = @usr; SELECT @@ROWCOUNT;' @{
            '@h' = (& $nv $host_ 200); '@port' = $port; '@ssl' = [int]($r.SeSsl.IsChecked -eq $true); '@nc' = [int]($r.SeNoCert.IsChecked -eq $true)
            '@u' = (& $nv $r.SeUser.Text.Trim() 200); '@f' = (& $nv $from 200); '@fn' = (& $nv $r.SeFromName.Text.Trim() 200)
            '@o' = (& $nv $obj 1000); '@usr' = (New-OVarchar $LoginUser 128) } 'scalar'
        Write-AuditLog "OPER    [$($r.Conn.Server) / $($r.Conn.Database)]  Izvjestaji: podesavanja slanja: $($host_):$port, posiljalac $from, korisnik '$($r.SeUser.Text.Trim())'"
    } catch { Set-Msg $r.SeStatus ('Greška, podešavanja nisu upisana: ' + $_.Exception.Message) 'err'; return $false }
    return (Save-ORepResend $r)                                               # 3.60.0
}

# ---------- 3.60.0: dugme "Ponovo mi pošalji izvještaj" (Podešavanja slanja; kolone iz SETUP - Cer IT ponovno slanje) ----------
$sqlRepResendSave = 'SET NOCOUNT ON; UPDATE dbo._Izvjestaji_Postavke SET anPonovi = @on, acImapServer = NULLIF(@h, N''''), anImapPort = @port, anImapSsl = @ssl, anPonoviMin = @min;'
$sqlRepImapTest = 'SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, acUserIns) OUTPUT inserted.anId VALUES (''IMAP'', @usr);'
$RepImapModes = @(@{ V = 1; T = 'SSL (port 993)' }, @{ V = 2; T = 'STARTTLS (port 143)' }, @{ V = 0; T = 'Bez šifrovanja (143)' })
function Initialize-ORepResend($r, $s) {
    if ($null -eq $r.SeResCard) { return }
    foreach ($m in $RepImapModes) { [void]$r.SeImapSsl.Items.Add($m.T) }
    $r.ResCols = $s.Table.Columns.Contains('anPonovi')
    Add-OClearButton $r.SeImapHost $r.Win
    if (-not $r.ResCols) {
        $r.SeResOn.IsEnabled = $false; $r.SeResFields.IsEnabled = $false; $r.SeImapTest.IsEnabled = $false
        $r.SeImapSsl.SelectedIndex = 0
        Set-Msg $r.SeResStatus 'U bazi još nema kolona za ovo podešavanje - pokreni jednom SETUP_-_Cer_IT_ponovno_slanje.sql (i zamijeni Posalji-Izvjestaje.ps1 verzijom 1.27.0).' 'err' -NoToast
        return
    }
    $r.SeResOn.IsChecked = ($s['anPonovi'] -isnot [System.DBNull] -and [bool]$s['anPonovi'])
    $r.SeImapHost.Text = $(if ($s['acImapServer'] -is [System.DBNull]) { '' } else { ([string]$s['acImapServer']).Trim() })
    $r.SeImapPort.Text = $(if ($s['anImapPort'] -is [System.DBNull]) { '' } else { [string]$s['anImapPort'] })
    $mode = $(if ($s['anImapSsl'] -is [System.DBNull]) { 1 } else { [int]$s['anImapSsl'] })
    $ix = 0
    for ($i = 0; $i -lt $RepImapModes.Count; $i++) { if ($RepImapModes[$i].V -eq $mode) { $ix = $i } }
    $r.SeImapSsl.SelectedIndex = $ix
    $r.SeResMin.Text = $(if ($s['anPonoviMin'] -is [System.DBNull]) { '10' } else { [string]$s['anPonoviMin'] })
    $r.SeImapHost.ToolTip = "Prazno = isti server kao za slanje (SMTP)"
    $r.SeResOn.Add_Click({ Update-ORepResendState })
    $r.SeImapTest.Add_Click({ Invoke-ORepImapTest })
    Update-ORepResendState
    # zadnja provjera sanduceta (server je upisuje u svakom krugu)
    $last = $(if ($s.Table.Columns.Contains('adPonoviKrug') -and $s['adPonoviKrug'] -is [datetime]) { ([datetime]$s['adPonoviKrug']).ToString('dd.MM.yyyy HH:mm') } else { '' })
    $msg = $(if ($s.Table.Columns.Contains('acPonoviKrug') -and $s['acPonoviKrug'] -isnot [System.DBNull]) { ([string]$s['acPonoviKrug']).Trim() } else { '' })
    $old = ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepFmtNeed)
    if ($old) { Set-Msg $r.SeResStatus "Na serveru je Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - dugme i zahtjeve iz mejla obrađuje tek $RepFmtNeed." 'err' -NoToast }
    elseif ($last) { Set-Msg $r.SeResStatus ("Zadnja provjera sandučeta: $last - $msg" + $(if ($msg -like 'GREŠKA*') { Get-ORepImapHint $msg } else { '' })) $(if ($msg -like 'GREŠKA*') { 'err' } else { 'muted' }) -NoToast }
}
# 3.61.0: objasnjenje najcesce greske prijema (port zatvoren = IMAP na mail serveru nije ukljucen)
function Get-ORepImapHint([string]$msg) {
    if ($msg -match '(?i)actively refused|10061|odbi|refused') {
        return '  Mail server odbija vezu na tom portu: IMAP nije uključen. Na Exchange serveru administrator pokreće servise Microsoft Exchange IMAP4 i Microsoft Exchange IMAP4 Backend (Startup type: Automatic) - port 993 (SSL) ili 143.'
    }
    if ($msg -match '(?i)AUTHENTICATIONFAILED|LOGIN|authenticat') { return '  Prijava odbijena: provjeri korisničko ime (DOMEN\korisnik ili adresa naloga) - lozinka je ista kao za slanje.' }
    return ''
}
function Update-ORepResendState {
    $r = $state.RepDlg
    if ($null -eq $r -or -not $r.ResCols) { return }
    $on = ($r.SeResOn.IsChecked -eq $true)
    $r.SeResFields.Opacity = $(if ($on) { 1.0 } else { 0.55 })
    $r.SeResInfo.Opacity = $(if ($on) { 1.0 } else { 0.7 })
}
# upis podesavanja (poslije osnovnih); $true = u redu
function Save-ORepResend($r) {
    if (-not $r.ResCols) { return $true }
    $port = $null; $min = $null
    $pt = $r.SeImapPort.Text.Trim()
    if ($pt) { $pv = 0; if (-not [int]::TryParse($pt, [ref]$pv) -or $pv -lt 1 -or $pv -gt 65535) { Set-Msg $r.SeStatus 'IMAP port mora biti broj (npr. 993) ili prazno.' 'err'; [void]$r.SeImapPort.Focus(); return $false }; $port = $pv }
    $mt = $r.SeResMin.Text.Trim()
    if ($mt) { $mv = 0; if (-not [int]::TryParse($mt, [ref]$mv) -or $mv -lt 0 -or $mv -gt 1440) { Set-Msg $r.SeStatus 'Razmak između dva zahtjeva: broj minuta od 0 do 1440.' 'err'; [void]$r.SeResMin.Focus(); return $false }; $min = $mv }
    $mode = $RepImapModes[[Math]::Max(0, $r.SeImapSsl.SelectedIndex)].V
    $on = ($r.SeResOn.IsChecked -eq $true)
    $h = $r.SeImapHost.Text.Trim()
    try {
        Invoke-OSql $r.Conn $sqlRepResendSave @{ '@on' = [int]$on; '@h' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = $h }
            '@port' = @{ Type = [System.Data.SqlDbType]::Int; Value = $port }; '@ssl' = [int]$mode; '@min' = @{ Type = [System.Data.SqlDbType]::Int; Value = $min } } 'table'
        Write-AuditLog "OPER    [$($r.Conn.Server) / $($r.Conn.Database)]  Izvjestaji: dugme Ponovo mi posalji: $(if ($on) { 'ukljuceno' } else { 'iskljuceno' }), IMAP '$h' port '$pt' veza $mode, razmak '$mt' min"
        return $true
    } catch { Set-Msg $r.SeStatus ('Greška, podešavanje dugmeta nije upisano: ' + $_.Exception.Message) 'err'; return $false }
}
# Provjeri prijem: server se prijavi na sanduce (IMAP) sa sacuvanim podesavanjima i javi rezultat (zahtjev IMAP)
function Invoke-ORepImapTest {
    $r = $state.RepDlg
    if (-not $r.ResCols) { return }
    if ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt $RepFmtNeed) { Set-Msg $r.SeResStatus "Provjeru radi Posalji-Izvjestaje.ps1 $RepFmtNeed - na serveru je $($state.RepSrvVer). Prvo zamijeni skriptu na serveru." 'err' -NoToast; return }
    if (-not (Save-ORepSettings)) { return }
    try {
        Invoke-OSql $r.Conn $sqlRepImapTest @{ '@usr' = (New-OVarchar $LoginUser 128) } 'table'
        $id = [int]$state.ORes.Tables[0].Rows[0]['anId']
    } catch { Set-Msg $r.SeResStatus ('Greška, zahtjev nije upisan: ' + $_.Exception.Message) 'err' -NoToast; return }
    $job = Start-ORepJob $r.Conn
    $res = Wait-ORepRequests $r.Conn @($id) $r.Win $(if ($job.Ok) { 90 } else { 960 }) $(if ($job.Ok) { 'Server provjerava sanduče (IMAP)...' } else { 'Čekam sljedeći krug servera (najviše 15 min)...' })
    if ($null -eq $res -or $res.Rows.Count -eq 0 -or $res.Rows[0]['adObradjeno'] -is [System.DBNull]) {
        Set-Msg $r.SeResStatus 'Zahtjev je upisan; server ga obrađuje u sljedećem krugu. Rezultat će biti u logu (Zadnja slanja).' 'muted' -NoToast; return
    }
    if ([string]$res.Rows[0]['acStatus'] -eq 'OK') { Set-Msg $r.SeResStatus ([string]$res.Rows[0]['acPoruka']) 'ok' -NoToast }
    else { Set-Msg $r.SeResStatus ('Prijem NE radi: ' + [string]$res.Rows[0]['acPoruka'] + (Get-ORepImapHint ([string]$res.Rows[0]['acPoruka']))) 'err' -NoToast }
}

function Invoke-ORepTest {
    $r = $state.RepDlg
    $to = Get-ORepRecipients ((Get-MailBoxAddrs $r.TestTo) -join '; ')
    if ($to.Ok.Count -ne 1 -or $to.Bad.Count -gt 0) { Set-Msg $r.SeTestInfo 'Upiši jednu ispravnu adresu za test.' 'err'; [void]$r.TestTo.Input.Focus(); return }
    if (-not (Save-ORepSettings)) { return }                   # test ide sa upravo sacuvanim podesavanjima
    try {
        Invoke-OSql $r.Conn 'SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, acPrimaoci, acUserIns) OUTPUT inserted.anId VALUES (''TEST'', @t, @usr);' @{
            '@t' = (New-OVarchar $to.Ok[0] 200); '@usr' = (New-OVarchar $LoginUser 128) } 'table'
        $id = [int]$state.ORes.Tables[0].Rows[0]['anId']
    } catch { Set-Msg $r.SeTestInfo ('Greška, zahtjev nije upisan: ' + $_.Exception.Message) 'err'; return }
    $job = Start-ORepJob $r.Conn
    $res = Wait-ORepRequests $r.Conn @($id) $r.Win $(if ($job.Ok) { 120 } else { 960 }) $(if ($job.Ok) { 'Server šalje test mejl...' } else { 'Čekam sljedeći krug servera (najviše 15 min)...' })
    if ($null -eq $res -or $res.Rows.Count -eq 0 -or $res.Rows[0]['adObradjeno'] -is [System.DBNull]) {
        Set-Msg $r.SeTestInfo 'Zahtjev je upisan; server ga šalje u sljedećem krugu. Rezultat će biti u logu (Zadnja slanja).' 'muted'; return
    }
    if ([string]$res.Rows[0]['acStatus'] -eq 'OK') { Set-Msg $r.SeTestInfo "Test mejl je poslat na $($to.Ok[0]). Provjeri sanduče." 'ok' }
    else { Set-Msg $r.SeTestInfo ("Slanje NEUSPJELO: " + [string]$res.Rows[0]['acPoruka']) 'err' }
}

$orBtnRefresh.Add_Click({ Update-ORep })
$orBtnSettings.Add_Click({ Show-ORepSettings })
$orBtnNew.Add_Click({
    $tip = Select-ORepType
    if ($tip -like 'SQL#*') { $state.RepTemplateId = [int]$tip.Substring(4); $tip = 'SQL' }
    elseif ($tip -like 'SQLT:*') { $state.RepTemplateType = $tip.Substring(5); $tip = 'SQL' }      # vlastiti tip bez pravila (3.31.0)
    if ($tip) { Show-ORepRule $null $tip }
})
$orBtnEdit.Add_Click({
    $it = $orGrid.SelectedItem
    if ($it -isnot [System.Data.DataRowView]) { $sel = Get-ORepSelected; if ($sel.Count -eq 1) { $it = $orGrid.ItemsSource | Where-Object { $_.Row -eq $sel[0] } | Select-Object -First 1 } }
    if ($it -is [System.Data.DataRowView]) { Show-ORepRule $it } else { Set-Msg $orStatus 'Izaberi pravilo (klik na red).' 'err' }
})
$orBtnOn.Add_Click({ Invoke-ORepToggle $true })
$orBtnOff.Add_Click({ Invoke-ORepToggle $false })
$orBtnDel.Add_Click({ Invoke-ORepDelete })
$orBtnSend.Add_Click({ Invoke-ORepSendNow })
$orGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $orGrid $e) { Update-ORepCount } })
$orMaster.Add_Click({ Set-OChecked $orGrid ((Get-OCheckedCount $orGrid) -ne (Get-ORowCount $orGrid)); Update-ORepCount })
$orGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.RepOpen = $row.Item
    Invoke-Later $oWin { Show-ORepRule $state.RepOpen }
})
# 3.54.0: Zadnja slanja - dvoklik (ili Enter) na red = Detalji slanja
function Open-ORepLogRow($drv) {
    if ($drv -isnot [System.Data.DataRowView]) { return }
    if (-not $drv.DataView.Table.Columns.Contains('LogId') -or $drv['LogId'] -is [System.DBNull]) { Set-Msg $orStatus 'Klikni Osvježi, pa ponovo dvoklik na slanje.' 'err'; return }
    $state.RepLogOpen = [int]$drv['LogId']
    Invoke-Later $oWin { Show-ORepLog $state.RepLogOpen }
}
$orLog.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    Open-ORepLogRow $row.Item
})
$orLog.Add_PreviewKeyDown({
    param($sender, $e)
    if ($e.Key -eq 'Return' -and [System.Windows.Input.Keyboard]::Modifiers -eq [System.Windows.Input.ModifierKeys]::None -and $orLog.SelectedItem -is [System.Data.DataRowView]) {
        $e.Handled = $true; Open-ORepLogRow $orLog.SelectedItem
    }
})

# ---------- Kopiranje izvjestaja (3.33.0): desni klik na red - Kopiraj izvjestaj... ----------
# Otvara prozor pravila sa svim podesavanjima izvora (tip, vlastiti naziv tipa, parametri, raspored, primaoci, CC) i nazivom
# "<naziv> - kopija"; kopija je iskljucena dok se ne provjeri i sacuva tek na Sacuvaj.
function Get-ORepCopyName([string]$name) {
    $base = ($name -replace '\s+-\s+kopija( \d+)?$', '').Trim()
    $used = @{}
    $v = $orGrid.ItemsSource
    if ($v -is [System.Data.DataView]) { foreach ($row in $v.Table.Rows) { $used[([string]$row['Naziv']).Trim().ToLower()] = $true } }
    $n = "$base - kopija"; $i = 2
    while ($used.ContainsKey($n.ToLower())) { $n = "$base - kopija $i"; $i++ }
    if ($n.Length -gt 100) { $n = $n.Substring(0, 100).Trim() }
    return $n
}
function Copy-ORepRule($row) {
    if ($row -isnot [System.Data.DataRowView] -and $row -isnot [System.Data.DataRow]) { Set-Msg $orStatus 'Izaberi izvještaj za kopiranje (klik na red).' 'err'; return }
    $state.RepTemplateId = [int]$row['Id']
    $state.RepCopy = $true
    Show-ORepRule $null ([string]$row['Tip'])
}
function Get-ORepMenuRow {
    if ($orGrid.SelectedItem -is [System.Data.DataRowView]) { return $orGrid.SelectedItem }
    $sel = Get-ORepSelected
    if ($sel.Count -eq 1) { return $sel[0] }
    return $null
}
# pravila za Posalji odmah iz menija: sva oznacena kad je red na kome je desni klik medju njima, inace samo taj red
function Get-ORepMenuRows {
    $rw = Get-ORepMenuRow
    if ($null -eq $rw) { return , @() }
    $sel = Get-ORepSelected
    if ($sel.Count -gt 1 -and [bool]($rw['Oznaci'] -eq $true)) { return , @($sel) }
    return , @($rw)
}
# desni klik na red (i taster Meni / Shift+F10): Izmijeni, Kopiraj, Pregled mejla, Ukljuci / Iskljuci, Obrisi
$orCtx = New-CerPopupMenu $oWin $orGrid 210
$state.RepCtx = @{
    Edit = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE70F) 'Izmijeni' 'Isto kao dvoklik na red' '' { $rw = Get-ORepMenuRow; if ($null -ne $rw) { Show-ORepRule $rw } })
    Copy = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE8C8) 'Kopiraj izvještaj...' 'Novo pravilo sa istim podešavanjima i primaocima' 'Ctrl+D' { Copy-ORepRule (Get-ORepMenuRow) })
    Prev = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE890) 'Pregled mejla' 'Server napravi izvještaj, ali ga ne šalje' '' { $rw = Get-ORepMenuRow; if ($null -ne $rw) { Invoke-ORepPreview ([int]$rw['Id']) ([string]$rw['Naziv']) $oWin $orStatus } })
}
# 3.40.2: Posalji odmah (uz potvrdu, kao dugme ispod tabele)
$state.RepCtx.Send = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE724) 'Pošalji odmah...' 'Server odmah napravi i pošalje izvještaj primaocima iz pravila' '' {
    $rs = Get-ORepMenuRows
    if ($rs.Count -gt 0) { Invoke-ORepSendNow $rs }
})
Add-CerMenuSep $orCtx.Panel
$state.RepCtx.Toggle = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE7E8) 'Uključi / isključi' '' '' {
    $rw = Get-ORepMenuRow
    if ($null -ne $rw) { Invoke-ORepToggle (-not [bool]$rw['UkljucenoBit']) @($rw) }
})
$state.RepCtx.Del = (Add-CerMenuItem $oWin $orCtx.Pop $orCtx.Panel ([string][char]0xE74D) 'Obriši...' '' '' {
    $rw = Get-ORepMenuRow
    if ($null -ne $rw) { Invoke-ORepDelete @($rw) }
})
Initialize-CerGridMenu $orGrid $orCtx.Pop {
    $rw = Get-ORepMenuRow; $c = $state.RepCtx
    foreach ($b in @($c.Edit, $c.Copy, $c.Prev, $c.Send, $c.Toggle, $c.Del)) { Set-CerMenuItemState $b ($null -ne $rw) '' }
    $ns = (Get-ORepMenuRows).Count
    $c.Send.Content.Children[1].Children[0].Text = $(if ($ns -gt 1) { "Pošalji odmah ($ns)..." } else { 'Pošalji odmah...' })
    if ($null -ne $rw) {
        $on = [bool]$rw['UkljucenoBit']
        $c.Toggle.Content.Children[1].Children[0].Text = $(if ($on) { 'Isključi' } else { 'Uključi' })
        $c.Toggle.Content.Children[0].Text = $(if ($on) { [string][char]0xE7E8 } else { [string][char]0xE768 })
    }
}
$oWin.Add_PreviewKeyDown({
    param($s, $e)
    if ($e.Key -ne 'D' -or -not ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { return }
    if (-not $orGrid.IsVisible -or -not $orGrid.IsKeyboardFocusWithin) { return }
    $e.Handled = $true
    Copy-ORepRule (Get-ORepMenuRow)
})

# ---------- Pregled izvjestaja (3.30.0): server napravi izvjestaj kao za slanje, ali ga NE salje ----------
# Zahtjev PREGLED obradjuje Posalji-Izvjestaje.ps1 1.17.0+: naslov, primaoci, tekst mejla (sa potpisom i napomenom) i prilog
# vrati u zahtjev, a ovdje se prikazu. Starija skripta bi nepoznat zahtjev obradila kao "Posalji odmah" - zato se prvo
# provjerava verzija skripte, a zahtjev ima i neispravnu adresu primaoca (starija skripta ga odbije, nista ne posalje).
$repPreviewXaml = Get-CerText 'xaml\repPregled.xaml'
function Invoke-ORepPreview([int]$ruleId, [string]$ruleName, $win, $statusTb) {
    $conn = $state.ORConn
    try { $si = Get-ORepServerInfo $conn } catch { Set-Msg $statusTb ('Greška: ' + $_.Exception.Message) 'err'; return }
    if ($si.Stanje -eq 0 -or $si.Stanje -eq 2) { Set-Msg $statusTb "Za pregled pokreni ponovo 'SETUP - Izvjestaji komercijalistima.sql' (tabela zahtjeva sa prilogom)." 'err'; return }
    $old = ($null -eq $si.Ver -or $si.Ver -lt [version]'1.17.0')
    if ($old) {
        # verziju upisuje skripta tek kad je job pokrene: poslije zamjene skripte pokreni job i sacekaj da se javi (3.30.1)
        $chk = Update-ORepServerVersion $conn $si ([version]'1.17.0') $win
        $si = $chk.Info
        $old = ($null -eq $si.Ver -or $si.Ver -lt [version]'1.17.0')
    }
    if ($old) {
        $vt = $(if ($si.Verzija) { $si.Verzija } else { 'starija od 1.11.0' })
        if ($chk.Ran) {
            Set-Msg $statusTb ("Pregled traži Posalji-Izvjestaje.ps1 1.17.0, a job je upravo pokrenuo skriptu $vt. Zamijeni fajl " +
                               "C:\CEROVO\Izvjestaji\Posalji-Izvjestaje.ps1 na SQL serveru novom verzijom (u zaglavlju: `$Version = '1.17.0') i klikni Pregled ponovo.") 'err'
        } else {
            Set-Msg $statusTb ("Pregled traži Posalji-Izvjestaje.ps1 1.17.0, a server je zadnji put pokrenuo $vt$(if ($null -ne $si.Krug) { ' (' + $si.Krug.ToString('dd.MM.yyyy HH:mm') + ')' }). " +
                               "Verzija se upiše kad job pokrene skriptu: ako si fajl u C:\CEROVO\Izvjestaji već zamijenio, sačekaj sljedeći krug (najviše 15 min) ili pokreni job pa ponovo.") 'err'
        }
        return
    }
    try {
        Invoke-OSql $conn "SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, anPravilo, acPrimaoci, acUserIns) OUTPUT inserted.anId VALUES ('PREGLED', @p, N'PREGLED', @u);" @{
            '@p' = $ruleId; '@u' = (New-OVarchar $LoginUser 128) } 'table' 30
        $id = [int]$state.ORes.Tables[0].Rows[0]['anId']
    } catch { Set-Msg $statusTb ('Greška, zahtjev za pregled nije upisan: ' + $_.Exception.Message) 'err'; return }
    $job = Start-ORepJob $conn
    $res = Wait-ORepRequests $conn @($id) $win $(if ($job.Ok) { 240 } else { 960 }) $(if ($job.Ok) { 'Server pravi izvještaj za pregled...' } else { 'Čekam server (job već radi) - najviše 15 min...' })
    if ($null -eq $res -or $res.Rows.Count -eq 0 -or $res.Rows[0]['adObradjeno'] -is [System.DBNull]) {
        Set-Msg $statusTb 'Server još nije napravio pregled (čekanje je prekinuto ili job radi nešto drugo). Pokušaj ponovo za minut.' 'muted'
        return
    }
    $st = [string]$res.Rows[0]['acStatus']; $msg = ([string]$res.Rows[0]['acPoruka']).Trim()
    if ($st -eq 'PRESKOČENO') { Set-Msg $statusTb ("Pregled: izvještaj se sada NE bi poslao - " + ($msg -replace '^Ne bi bilo poslato:\s*', '' -replace '\s*-\s*izvještaj nije poslat\.?$', '') + '.') 'muted'; return }
    if ($st -ne 'OK') {
        $hint = $(if ($null -ne $si.Ver -and $si.Ver -lt $RepSrvBundled) { "  (Na serveru je Posalji-Izvjestaje.ps1 $($si.Ver) - zamijeni je verzijom $RepSrvBundled iz server\.)" } else { '' })
        Set-Msg $statusTb ("Pregled NEUSPJEO: $msg$hint") 'err'; return
    }
    try {
        $ccSel = $(if ($si.Stanje -eq 1) { "ISNULL(acCc, N'') AS Cc, ISNULL(acBcc, N'') AS Bcc" } else { "N'' AS Cc, N'' AS Bcc" })
        Invoke-OSql $conn ("SET NOCOUNT ON; SELECT ISNULL(acNaslov, N'') AS Naslov, ISNULL(acPrimaoci, N'') AS Primaoci, $ccSel, ISNULL(acTekst, N'') AS Tekst, " +
                           "ISNULL(acPrilogNaziv, N'') AS PrilogNaziv, acPrilog AS Prilog FROM dbo._Izvjestaji_Zahtjevi WHERE anId = @id; " +
                           "UPDATE dbo._Izvjestaji_Zahtjevi SET acPrilog = NULL, acTekst = NULL WHERE anId = @id;") @{ '@id' = $id } 'table' 120
        $row = $state.ORes.Tables[0].Rows[0]
    } catch { Set-Msg $statusTb ('Greška, pregled se ne može učitati: ' + $_.Exception.Message) 'err'; return }
    Set-Msg $statusTb "Pregled '$ruleName': $($msg -replace '^Pregled:\s*', '')" 'text' -NoToast
    Show-ORepPreview $row $ruleName $win
}
# Prijavljena verzija skripte je starija: pokreni job i cekaj (do 90 s) da skripta upise svoju verziju ili zavrsi krug.
# Vraca @{ Info = Get-ORepServerInfo; Ran = $true ako je job zavrsio krug sa starom skriptom }
function Update-ORepServerVersion($conn, $si, [version]$need, $win) {
    $before = $si.Krug
    $job = Start-ORepJob $conn
    if (-not $job.Ok) { return @{ Info = $si; Ran = $false } }        # job vec radi ili se ne moze pokrenuti
    $state.PicStop = $false
    $state.LoaderHold = $true
    $text = 'Provjeravam verziju skripte na serveru...'
    Show-OLoader $win $true $text -Cancelable
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $state.PicStop -and $sw.Elapsed.TotalSeconds -lt 90) {
            $pause = [System.Diagnostics.Stopwatch]::StartNew()
            while ($pause.ElapsedMilliseconds -lt 2500 -and -not $state.PicStop) { Flush-UI $win; Start-Sleep -Milliseconds 50 }
            $si = Get-ORepServerInfo $conn
            if ($null -ne $si.Ver -and $si.Ver -ge $need) { return @{ Info = $si; Ran = $false } }
            if ($null -ne $si.Krug -and ($null -eq $before -or $si.Krug -gt $before)) { return @{ Info = $si; Ran = $true } }     # krug zavrsen sa starom skriptom
            $tb = $win.FindName('LoaderText'); if ($null -ne $tb) { $tb.Text = "$text  ($([int]$sw.Elapsed.TotalSeconds) s)" }
        }
    }
    finally { $state.LoaderHold = $false; Show-OLoader $win $false }
    return @{ Info = $si; Ran = $false }
}
function Show-ORepPreview($row, [string]$name, $owner) {
    $w = New-WpfWindow $repPreviewXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $wa = Get-WindowWorkArea $owner
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $p = @{ Win = $w; Name = $name; Bytes = $null; File = ''; HtmlPath = '' }
    foreach ($n in @('PvTitle', 'PvSubject', 'PvTo', 'PvCcLbl', 'PvCc', 'PvFile', 'PvOpen', 'PvSave', 'PvBrowser', 'PvStatus', 'PvHtmlOpen')) { $p[$n] = $w.FindName($n) }
    $state.RepPv = $p
    $p.PvTitle.Text = "Pregled: $name"
    $p.PvSubject.Text = [string]$row['Naslov']
    $toT = ([string]$row['Primaoci']).Trim()
    $p.PvTo.Text = $(if ($toT) { $toT -replace '\s*;\s*', ', ' } else { '(pravilo nema ispravnu adresu primaoca - takav izvještaj se ne bi poslao)' })
    $cc = @()
    if (([string]$row['Cc']).Trim()) { $cc += 'CC: ' + (([string]$row['Cc']).Trim() -replace '\s*;\s*', ', ') }
    if (([string]$row['Bcc']).Trim()) { $cc += 'BCC: ' + (([string]$row['Bcc']).Trim() -replace '\s*;\s*', ', ') }
    $p.PvCc.Text = ($cc -join '    ·    ')
    Show-Visible $p.PvCc ($cc.Count -gt 0); Show-Visible $p.PvCcLbl ($cc.Count -gt 0)
    $b = $row['Prilog']
    if ($b -is [byte[]]) { $p.Bytes = $b }
    $p.File = ([string]$row['PrilogNaziv']).Trim()
    if (-not $p.File) { $p.File = 'Izvjestaj.xlsx' }
    if ($null -ne $p.Bytes) { $p.PvFile.Text = "$($p.File)   ($([Math]::Max(1, [Math]::Round($p.Bytes.Length / 1KB))) KB)" }
    else { $p.PvFile.Text = '(bez priloga)'; $p.PvOpen.IsEnabled = $false; $p.PvSave.IsEnabled = $false }
    # tekst mejla: privremeni .html (UTF-8) prikazan u prozoru; linkovi se otvaraju u pregledacu
    $html = '<!DOCTYPE html><html><head><meta http-equiv="X-UA-Compatible" content="IE=edge"><meta http-equiv="Content-Type" content="text/html; charset=utf-8">' +
            '<title>' + [System.Net.WebUtility]::HtmlEncode([string]$row['Naslov']) + '</title><style>body{margin:18px 22px;background:#ffffff}</style></head><body>' +
            [string]$row['Tekst'] + '</body></html>'
    $p.HtmlPath = Get-CerAttachPath ("pregled_{0}.html" -f [guid]::NewGuid().ToString('N'))
    [IO.File]::WriteAllText($p.HtmlPath, $html, (New-Object System.Text.UTF8Encoding($true)))
    try {
        $p.PvBrowser.Add_Navigating({ param($s, $e) if ($null -ne $e.Uri -and -not $e.Uri.IsFile) { $e.Cancel = $true; try { Start-Process $e.Uri.AbsoluteUri } catch { } } })
        $p.PvBrowser.Navigate([Uri]$p.HtmlPath)
    } catch { Set-Msg $p.PvStatus 'Tekst mejla se ne može prikazati ovdje - klikni Otvori mejl u pregledaču.' 'err' -NoToast }
    $p.PvOpen.Add_Click({ Open-ORepPreviewFile })
    $p.PvSave.Add_Click({ Save-ORepPreviewFile })
    $p.PvHtmlOpen.Add_Click({ try { Start-Process -FilePath $state.RepPv.HtmlPath } catch { Set-Msg $state.RepPv.PvStatus ('Ne može se otvoriti: ' + $_.Exception.Message) 'err' -NoToast } })
    [void]$w.ShowDialog()
    $state.RepPv = $null
}
# Prilog pregleda u privremeni fajl i otvori (Excel)
function Open-ORepPreviewFile {
    $p = $state.RepPv
    if ($null -eq $p -or $null -eq $p.Bytes) { return }
    $ext = [IO.Path]::GetExtension($p.File); if (-not $ext) { $ext = '.xlsx' }
    $path = Get-CerAttachPath ("{0} - pregled {1}{2}" -f [IO.Path]::GetFileNameWithoutExtension($p.File), (Get-Date).ToString('HHmmss'), $ext)
    try {
        [IO.File]::WriteAllBytes($path, [byte[]]$p.Bytes)
        Start-Process -FilePath $path
        Set-Msg $p.PvStatus "Prilog je otvoren ($([IO.Path]::GetFileName($path)))." 'text' -NoToast
    } catch { Set-Msg $p.PvStatus ('Prilog se ne može otvoriti: ' + $_.Exception.Message) 'err' -NoToast }
}
function Save-ORepPreviewFile {
    $p = $state.RepPv
    if ($null -eq $p -or $null -eq $p.Bytes) { return }
    $ext = [IO.Path]::GetExtension($p.File); if (-not $ext) { $ext = '.xlsx' }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Sačuvaj prilog izvještaja'
    $dlg.Filter = $(if ($ext -ieq '.pdf') { 'PDF (*.pdf)|*.pdf' } else { 'Excel radna sveska (*.xlsx)|*.xlsx' })
    $dlg.DefaultExt = $ext; $dlg.AddExtension = $true; $dlg.FileName = $p.File
    $dir = $state.ExportDir
    if (-not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { $dir = [Environment]::GetFolderPath('MyDocuments') }
    $dlg.InitialDirectory = $dir
    if ($dlg.ShowDialog($p.Win) -ne $true) { return }
    try {
        [IO.File]::WriteAllBytes($dlg.FileName, [byte[]]$p.Bytes)
        $state.ExportDir = Split-Path -Parent $dlg.FileName
        Set-Msg $p.PvStatus "Sačuvano: $($dlg.FileName)" 'text' -NoToast
    } catch {
        $m = $_.Exception.Message
        if ($_.Exception -is [System.IO.IOException]) { $m += '  Ako je fajl otvoren u Excelu, zatvori ga i pokušaj ponovo.' }
        Set-Msg $p.PvStatus ('Nije sačuvano: ' + $m) 'err' -NoToast
    }
}
# Dugme "Pregled" ispod tabele pravila: oznaceno pravilo (ili red na kome je kursor)
function Invoke-ORepPreviewSel {
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $sel = Get-ORepSelected
    $row = $null
    if ($sel.Count -eq 1) { $row = $sel[0] }
    elseif ($sel.Count -eq 0 -and $orGrid.SelectedItem -is [System.Data.DataRowView]) { $row = $orGrid.SelectedItem }
    if ($null -eq $row) { Set-Msg $orStatus $(if ($sel.Count -gt 1) { 'Za pregled označi samo jedno pravilo.' } else { 'Označi pravilo (ili klikni na red) za pregled.' }) 'err'; return }
    Invoke-ORepPreview ([int]$row['Id']) ([string]$row['Naziv']) $oWin $orStatus
}

# ---------- Zadnja slanja: detalji jednog slanja (3.54.0, dvoklik na red) ----------
# Osnovno je u dbo._Izvjestaji_Log; naslov, primaoci, tekst mejla, prilog, greska, trajanje i snimak pravila upisuje
# Posalji-Izvjestaje.ps1 1.25.0 u dbo._Izvjestaji_LogDetalji (SETUP - Cer IT log slanja). Bez detalja: samo osnovno + uputstvo.
$repLogXaml = Get-CerText 'xaml\repLog.xaml'
$sqlRepLogDetail = Get-CerText 'sql\RepLogDetalj.sql'
$RepLogKinds = @{ RASPORED = 'Po rasporedu (automatski)'; RUCNO = 'Ručno - Pošalji odmah'; EMAIL = 'Pošalji na e-mail (tabela iz Cer IT-a)'; TEST = 'Test mejl' }
$RepLogMaxRows = 10000
function Format-ORepLogMs($ms) {
    if ($null -eq $ms -or $ms -is [System.DBNull]) { return '' }
    $v = [double]$ms
    if ($v -lt 60000) { return ('{0:0.0} s' -f ($v / 1000.0)) }
    $t = [TimeSpan]::FromMilliseconds($v)
    return ('{0} min {1} s' -f [int][Math]::Floor($t.TotalMinutes), $t.Seconds)
}
function Format-ORepLogSize($b) {
    if ($null -eq $b -or $b -is [System.DBNull]) { return '' }
    $v = [double]$b
    if ($v -ge 1MB) { return ('{0:N1} MB' -f ($v / 1MB)) }
    return ('{0:N0} KB' -f [Math]::Max(1, [Math]::Round($v / 1KB)))
}
function Get-ORepLogVal($row, [string]$col) {
    if ($null -eq $row -or -not $row.Table.Columns.Contains($col)) { return '' }
    $v = $row[$col]
    if ($v -is [System.DBNull] -or $null -eq $v) { return '' }
    return ([string]$v).Trim()
}
# redovi tabele Zadnja slanja kako su prikazani (sortiranje) -> LogId
function Get-ORepLogIds {
    $ids = New-Object System.Collections.Generic.List[int]
    foreach ($it in $orLog.Items) {
        if ($it -is [System.Data.DataRowView] -and $it.DataView.Table.Columns.Contains('LogId') -and $it['LogId'] -isnot [System.DBNull]) { $ids.Add([int]$it['LogId']) }
    }
    return , $ids
}
# red "naziv - vrijednost" u kartici (Grid sa dvije kolone)
function Add-ORepLogRow($grid, [string]$label, [string]$value, [string]$brush = '') {
    if (-not $value) { return }
    $rd = New-Object System.Windows.Controls.RowDefinition; $rd.Height = [System.Windows.GridLength]::Auto
    $grid.RowDefinitions.Add($rd)
    $i = $grid.RowDefinitions.Count - 1
    $l = New-Object System.Windows.Controls.TextBlock
    $l.Text = $label; $l.Margin = New-Object System.Windows.Thickness(0, 0, 12, 6); $l.TextWrapping = 'Wrap'
    $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    $v = New-Object System.Windows.Controls.TextBlock
    $v.Text = $value; $v.Margin = New-Object System.Windows.Thickness(0, 0, 0, 6); $v.TextWrapping = 'Wrap'
    if ($brush) { $v.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $brush) }
    [System.Windows.Controls.Grid]::SetRow($l, $i); [System.Windows.Controls.Grid]::SetRow($v, $i); [System.Windows.Controls.Grid]::SetColumn($v, 1)
    [void]$grid.Children.Add($l); [void]$grid.Children.Add($v)
}
function Clear-ORepLogGrid($grid) { $grid.Children.Clear(); $grid.RowDefinitions.Clear() }
# boja oznake statusa: ista boja teme, providna pozadina
function Set-ORepLogBadge($g, [string]$status) {
    $key = switch ($status) { 'OK' { 'OkBrush' } 'GREŠKA' { 'ErrBrush' } 'PRESKOČENO' { 'WarnBrush' } default { 'MutedBrush' } }
    $txt = switch ($status) { 'OK' { 'Poslato' } 'GREŠKA' { 'Greška - nije poslato' } 'PRESKOČENO' { 'Preskočeno - nije poslato' } default { $(if ($status) { $status } else { 'bez statusa' }) } }
    $ico = switch ($status) { 'OK' { 0xE73E } 'GREŠKA' { 0xE711 } 'PRESKOČENO' { 0xE7BA } default { 0xE946 } }
    $g.RlBadgeText.Text = $txt; $g.RlBadgeIcon.Text = [string][char]$ico
    $g.RlBadgeText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $key)
    $g.RlBadgeIcon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $key)
    $c = [System.Windows.Media.Colors]::Gray
    try { $b = $g.Win.FindResource($key); if ($b -is [System.Windows.Media.SolidColorBrush]) { $c = $b.Color } } catch { }
    $g.RlBadge.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(0x2E, $c.R, $c.G, $c.B))
    $g.RlBadge.BorderBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(0x66, $c.R, $c.G, $c.B))
    $g.RlBadge.BorderThickness = New-Object System.Windows.Thickness(1)
    return $key
}
# kartica upozorenja (greska, preskoceno, bez detalja)
function Set-ORepLogAlert($g, [string]$brush, [int]$icon, [string]$title, [string]$text, [string]$err, [string]$hint) {
    if (-not $title) { Show-Visible $g.RlAlert $false; return }
    Show-Visible $g.RlAlert $true
    $c = [System.Windows.Media.Colors]::Gray
    try { $b = $g.Win.FindResource($brush); if ($b -is [System.Windows.Media.SolidColorBrush]) { $c = $b.Color } } catch { }
    $g.RlAlert.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(0x1C, $c.R, $c.G, $c.B))
    $g.RlAlert.BorderBrush = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(0x55, $c.R, $c.G, $c.B))
    $g.RlAlertIcon.Text = [string][char]$icon
    $g.RlAlertIcon.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $brush)
    $g.RlAlertTitle.Text = $title
    $g.RlAlertText.Text = $text; Show-Visible $g.RlAlertText ([bool]$text)
    $g.RlErr.Text = $err; Show-Visible $g.RlErr ([bool]$err)
    $g.RlAlertHint.Text = $hint; Show-Visible $g.RlAlertHint ([bool]$hint)
}
# naziv tipa iz snimka pravila (ugradjeni tip ili vlastiti naziv)
function Get-ORepLogTypeLabel([string]$tip, [string]$params) {
    $n = Get-ORepSqlTypeName $params
    if ($n) { return $n }
    if (-not $tip) { $tip = 'ZALIHE' }
    if ($RepTypes.Contains($tip)) { return $RepTypes[$tip].Label }
    switch ($tip) { 'TABELA' { return 'Tabela iz Cer IT-a' } 'TEST' { return 'Test mejl' } }
    return $tip
}
# ucitaj slanje $id iz baze: @{ Log; HasTable; Det; Hist }
function Read-ORepLog([int]$id) {
    Invoke-OSql $state.ORConn $sqlRepLogDetail @{ '@id' = $id } 'table' 180
    $ds = $state.ORes
    if ($null -eq $ds -or $ds.Tables.Count -lt 4 -or $ds.Tables[0].Rows.Count -eq 0) { throw "Slanje $id više nije u logu (obrisano?)." }
    $det = $null
    if ($ds.Tables[2].Rows.Count -gt 0 -and $ds.Tables[2].Columns.Contains('Naslov')) { $det = $ds.Tables[2].Rows[0] }
    return @{ Log = $ds.Tables[0].Rows[0]; HasTable = [bool]$ds.Tables[1].Rows[0][0]; Det = $det; Hist = $ds.Tables[3] }
}
function Show-ORepLog([int]$id) {
    $conn = $state.ORConn
    if ($null -eq $conn) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $w = New-WpfWindow $repLogXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $wa = Get-WindowWorkArea $oWin
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $g = @{ Win = $w; Id = 0; Data = $null; Bytes = $null; File = ''; HtmlPath = ''; MailShown = $false; DataShown = $false; Loading = $false
            Zip = $null; ZipNames = @(); CurBytes = $null; CurName = ''; Xlsx = ''; OpenRule = $null }
    foreach ($n in @('RlNewer', 'RlPos', 'RlOlder', 'RlTitle', 'RlBadge', 'RlBadgeIcon', 'RlBadgeText', 'RlSub', 'RlNote', 'RlTabInfo', 'RlTabMail', 'RlTabData',
                     'RlPanelInfo', 'RlAlert', 'RlAlertIcon', 'RlAlertTitle', 'RlAlertText', 'RlErr', 'RlAlertHint', 'RlInfo', 'RlFileRow', 'RlOpen', 'RlSave', 'RlFile',
                     'RlRule', 'RlRuleTitle', 'RlRuleInfo', 'RlTechBtn', 'RlTech', 'RlHistHint', 'RlHist', 'RlPanelMail', 'RlMailSubject', 'RlMailTo', 'RlHtmlOpen',
                     'RlMailFrame', 'RlBrowser', 'RlMailNone', 'RlPanelData', 'RlOpen2', 'RlFilePick', 'RlFiles', 'RlSheets', 'RlGrid', 'RlDataNone', 'RlDataInfo',
                     'RlStatus', 'RlCopy', 'RlClose')) { $g[$n] = $w.FindName($n) }
    $prev = $state.RepLog
    $state.RepLog = $g
    # dogadjaji
    $g.RlNewer.Add_Click({ Move-ORepLog -1 })
    $g.RlOlder.Add_Click({ Move-ORepLog 1 })
    foreach ($rb in @($g.RlTabInfo, $g.RlTabMail, $g.RlTabData)) { $rb.Add_Checked({ Update-ORepLogTab }) }
    $g.RlOpen.Add_Click({ $x = $state.RepLog; Open-ORepLogFile $x.Bytes $x.File })
    $g.RlSave.Add_Click({ $x = $state.RepLog; Save-ORepLogFile $x.Bytes $x.File })
    $g.RlOpen2.Add_Click({ $x = $state.RepLog; if ($null -ne $x.CurBytes) { Open-ORepLogFile $x.CurBytes $x.CurName } else { Open-ORepLogFile $x.Bytes $x.File } })
    $g.RlHtmlOpen.Add_Click({ $x = $state.RepLog; if ($x.HtmlPath) { try { Start-Process -FilePath $x.HtmlPath } catch { Set-Msg $x.RlStatus ('Ne može se otvoriti: ' + $_.Exception.Message) 'err' -NoToast } } })
    $g.RlBrowser.Add_Navigating({ param($s, $e) if ($null -ne $e.Uri -and -not $e.Uri.IsFile) { $e.Cancel = $true; try { Start-Process $e.Uri.AbsoluteUri } catch { } } })
    $g.RlFiles.Add_SelectionChanged({ $x = $state.RepLog; if ($null -ne $x -and -not $x.Loading) { Select-ORepLogZipEntry } })
    $g.RlSheets.Add_SelectionChanged({ $x = $state.RepLog; if ($null -ne $x -and -not $x.Loading -and $x.RlSheets.SelectedIndex -ge 0) { Show-ORepLogSheet ([string]$x.RlSheets.SelectedItem) } })
    $g.RlTechBtn.Add_Click({
        $x = $state.RepLog
        $on = ($x.RlTech.Visibility -ne [System.Windows.Visibility]::Visible)
        Show-Visible $x.RlTech $on
        $x.RlTechBtn.Content = $(if ($on) { 'Sakrij tehničke detalje' } else { 'Prikaži tehničke detalje' })
    })
    $g.RlRule.Add_Click({
        $x = $state.RepLog
        $pid0 = $x.Data.Log['PraviloId']
        $rv = $(if ($pid0 -is [System.DBNull]) { $null } else { Find-ORepRuleRow ([int]$pid0) })
        if ($null -eq $rv) { Set-Msg $x.RlStatus 'Izvještaj nije u tabeli (obrisan ili nije osvježeno).' 'err' -NoToast; return }
        $x.OpenRule = $rv; $x.Win.Close()
    })
    $g.RlCopy.Add_Click({ $x = $state.RepLog; Set-CerClipboard (Get-ORepLogText $x) 'opis slanja' })
    $g.RlClose.Add_Click({ $state.RepLog.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        $m = [System.Windows.Input.Keyboard]::Modifiers
        $k = $(if ($e.Key -eq [System.Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key })
        $x = $state.RepLog
        if ($m -eq [System.Windows.Input.ModifierKeys]::Alt -and $k -eq 'Up') { Move-ORepLog -1; $e.Handled = $true }
        elseif ($m -eq [System.Windows.Input.ModifierKeys]::Alt -and $k -eq 'Down') { Move-ORepLog 1; $e.Handled = $true }
        elseif ($m -eq [System.Windows.Input.ModifierKeys]::Control -and $k -eq 'D1') { $x.RlTabInfo.IsChecked = $true; $e.Handled = $true }
        elseif ($m -eq [System.Windows.Input.ModifierKeys]::Control -and $k -eq 'D2') { $x.RlTabMail.IsChecked = $true; $e.Handled = $true }
        elseif ($m -eq [System.Windows.Input.ModifierKeys]::Control -and $k -eq 'D3') { $x.RlTabData.IsChecked = $true; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ $x = $state.RepLog; if ($x.Id -eq 0) { Update-ORepLog $x.StartId } })
    $g.StartId = $id
    try { [void]$w.ShowDialog() }
    finally { $state.RepLog = $prev }
    if ($null -ne $g.OpenRule) { $state.RepOpen = $g.OpenRule; Invoke-Later $oWin { Show-ORepRule $state.RepOpen } }
}
function Find-ORepRuleRow([int]$ruleId) {
    if ($ruleId -le 0 -or $orGrid.ItemsSource -isnot [System.Data.DataView]) { return $null }
    foreach ($rv in $orGrid.ItemsSource) { if ([int]$rv['Id'] -eq $ruleId) { return $rv } }
    return $null
}
function Move-ORepLog([int]$dir) {
    $g = $state.RepLog
    if ($null -eq $g -or $g.Loading) { return }
    $ids = Get-ORepLogIds
    $i = $ids.IndexOf([int]$g.Id)
    if ($i -lt 0) { return }
    $j = $i + $dir
    if ($j -lt 0 -or $j -ge $ids.Count) { return }
    Update-ORepLog $ids[$j]
    try { $orLog.SelectedIndex = $j; $orLog.ScrollIntoView($orLog.SelectedItem) } catch { }
}
# popuni prozor za slanje $id (prikaz koji je bio izabran ostaje)
function Update-ORepLog([int]$id) {
    $g = $state.RepLog
    if ($null -eq $g -or $g.Loading) { return }
    $g.Loading = $true
    try {
        try { $d = Read-ORepLog $id }
        catch { Set-Msg $g.RlStatus ('Slanje se ne može učitati: ' + $_.Exception.Message) 'err' -NoToast; return }
        $g.Id = $id; $g.Data = $d; $g.MailShown = $false; $g.DataShown = $false
        $g.Zip = $null; $g.ZipNames = @(); $g.CurBytes = $null; $g.CurName = ''; $g.Xlsx = ''
        $log = $d.Log; $det = $d.Det
        $status = Get-ORepLogVal $log 'Status'
        $nz = Get-ORepLogVal $log 'Naziv'
        $kind = $(if ($null -ne $det -and (Get-ORepLogVal $det 'Vrsta')) { Get-ORepLogVal $det 'Vrsta' }
                  elseif ($nz -eq 'Test mejl') { 'TEST' } elseif ($nz -like 'E-mail: *') { 'EMAIL' } elseif ([bool]$log['Rucno']) { 'RUCNO' } else { 'RASPORED' })
        $snap = $null
        if ($null -ne $det -and (Get-ORepLogVal $det 'Snimak')) { try { $snap = (Get-ORepLogVal $det 'Snimak') | ConvertFrom-Json } catch { $snap = $null } }
        $tip = $(if ($null -ne $det -and (Get-ORepLogVal $det 'Tip')) { Get-ORepLogVal $det 'Tip' } elseif ($null -ne $snap) { [string]$snap.acTip } else { '' })
        $rule = Find-ORepRuleRow $(if ($log['PraviloId'] -is [System.DBNull]) { 0 } else { [int]$log['PraviloId'] })
        if (-not $tip -and $null -ne $rule) { $tip = [string]$rule['Tip'] }
        $typeLabel = $(if ($kind -eq 'EMAIL') { 'Tabela iz Cer IT-a' } elseif ($kind -eq 'TEST') { 'Test mejl' }
                       elseif ($null -ne $snap) { Get-ORepLogTypeLabel ([string]$snap.acTip) ([string]$snap.acParametri) }
                       elseif ($null -ne $rule) { [string]$rule['TipNaziv'] } elseif ($tip) { Get-ORepLogTypeLabel $tip '' } else { '' })
        $vt = [datetime]$log['Vrijeme']
        # zaglavlje
        $g.RlTitle.Text = Get-ORepLogVal $log 'Naziv'
        [void](Set-ORepLogBadge $g $status)
        $dayName = ''
        try { $ci = [System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME'); $dayName = $ci.TextInfo.ToTitleCase($vt.ToString('dddd', $ci)) + ', ' } catch { }
        $g.RlSub.Text = "$dayName$($vt.ToString('dd.MM.yyyy')) u $($vt.ToString('HH:mm:ss'))  ·  $($RepLogKinds[$kind])" + $(if ($typeLabel) { "  ·  $typeLabel" } else { '' })
        $ids = Get-ORepLogIds
        $pi = $ids.IndexOf($id)
        $g.RlPos.Text = $(if ($pi -ge 0) { "$($pi + 1) / $($ids.Count)" } else { '' })
        $g.RlNewer.IsEnabled = ($pi -gt 0); $g.RlOlder.IsEnabled = ($pi -ge 0 -and $pi -lt $ids.Count - 1)
        # upozorenje
        $faza = Get-ORepLogVal $det 'Faza'
        $poruka = Get-ORepLogVal $log 'Poruka'
        $g.RlNote.Text = ''
        if ($status -eq 'GREŠKA') {
            $tt = $(if ($faza -eq 'MEJL') { 'Izvještaj je napravljen, ali ga mail server nije primio - mejl NIJE poslat' }
                    elseif ($faza -eq 'IZVJESTAJ') { 'Izvještaj nije napravljen - mejl NIJE poslat' } else { 'Slanje nije uspjelo - mejl NIJE poslat' })
            $hh = $(if ($faza -eq 'MEJL') { 'Provjeri Podešavanja slanja (mail server, port, korisnik, STARTTLS) i lozinku naloga na serveru (Posalji-Izvjestaje.ps1 -SetPassword). Kad se ispravi: Pošalji odmah.' }
                    else { 'Najčešće: izvještaj bez ispravne adrese primaoca, greška u upitu (Vlastiti upit) ili baza nije bila dostupna. Otvori izvještaj i klikni Pregled - pokazaće da li sada radi.' })
            if ($kind -eq 'RASPORED') { $hh += '  Po rasporedu server pokušava ponovo za sat (isti dan).' }
            Set-ORepLogAlert $g 'ErrBrush' 0xE783 $tt $poruka (Get-ORepLogVal $det 'Greska') $hh
        } elseif ($status -eq 'PRESKOČENO' -and $tip -eq 'PRATI') {
            Set-ORepLogAlert $g 'WarnBrush' 0xE7BA 'Izvještaj nije poslat - nije bilo promjena' $poruka '' 'To nije greška: Prati artikal se šalje samo kad ima promjena (osim ako je uključeno Pošalji i kad nema promjena). Praćenje ide dalje od ovog trenutka.'
        } elseif ($status -eq 'PRESKOČENO') {
            Set-ORepLogAlert $g 'WarnBrush' 0xE7BA 'Izvještaj nije poslat - nije imao podataka' $poruka '' 'To nije greška: izvještaj bez nijednog reda se ne šalje. Sljedeće slanje je po rasporedu.'
        } elseif ($null -eq $det) {
            $why = $(if (-not $d.HasTable) { 'Da se za svako slanje čuvaju i naslov, tekst mejla, prilog (i podaci iz njega), greške i trajanje: u bazi CEROVO pokreni SETUP_-_Cer_IT_log_slanja.sql, a na serveru zamijeni Posalji-Izvjestaje.ps1 verzijom 1.25.0.' }
                     elseif ($null -ne $state.RepSrvVer -and $state.RepSrvVer -lt [version]'1.25.0') { "Server je zadnji put radio sa Posalji-Izvjestaje.ps1 $($state.RepSrvVer) - detalje upisuje tek 1.25.0. Zamijeni skriptu u C:\CEROVO\Izvjestaji." }
                     else { 'Slanje je zapisano prije nego što je skripta na serveru počela da čuva detalje (Posalji-Izvjestaje.ps1 1.25.0).' })
            Set-ORepLogAlert $g 'AccentBrush' 0xE946 'Za ovo slanje sačuvani su samo osnovni podaci' $why '' ''
        } else { Set-ORepLogAlert $g '' 0 '' '' '' '' }
        # slanje
        Clear-ORepLogGrid $g.RlInfo
        $ms = $(if ($null -ne $det) { $det['TrajanjeMs'] } else { $null })
        Add-ORepLogRow $g.RlInfo 'Vrijeme' ("$($vt.ToString('dd.MM.yyyy HH:mm:ss'))" + $(if (Format-ORepLogMs $ms) { "   (trajalo $(Format-ORepLogMs $ms))" } else { '' }))
        $who = Get-ORepLogVal $det 'Korisnik'
        Add-ORepLogRow $g.RlInfo 'Način' ($RepLogKinds[$kind] + $(if ($who) { "  -  tražio: $who" } else { '' }))
        $to = $(if ($null -ne $det -and (Get-ORepLogVal $det 'Za')) { (Get-ORepLogVal $det 'Za') -replace '\s*;\s*', ', ' } else { Get-ORepLogVal $log 'Primaoci' })
        Add-ORepLogRow $g.RlInfo 'Primaoci' $(if ($to) { $to } else { '(nema ispravne adrese)' })
        Add-ORepLogRow $g.RlInfo 'Kopija (CC)' ((Get-ORepLogVal $det 'Cc') -replace '\s*;\s*', ', ')
        Add-ORepLogRow $g.RlInfo 'Skrivena kopija' ((Get-ORepLogVal $det 'Bcc') -replace '\s*;\s*', ', ')
        Add-ORepLogRow $g.RlInfo 'Naslov mejla' (Get-ORepLogVal $det 'Naslov')
        if ($log['Artikala'] -isnot [System.DBNull] -and $status -ne 'GREŠKA') {
            $cl = $(switch ($tip) { 'OBRACUN' { 'Stavki' } 'PRATI' { 'Promjena' } { $_ -like 'PROD_*' -or $_ -eq 'SQL' } { 'Redova' } default { $(if ($kind -eq 'EMAIL' -or $kind -eq 'TEST') { 'Redova' } else { 'Artikala' }) } })
            Add-ORepLogRow $g.RlInfo $cl ('{0:N0}' -f [double]$log['Artikala'])
        }
        Add-ORepLogRow $g.RlInfo 'Rezultat' $(if ($status -eq 'OK') { $poruka } else { '' })
        $srv = @(@((Get-ORepLogVal $det 'Racunar'), $(if (Get-ORepLogVal $det 'Verzija') { 'skripta ' + (Get-ORepLogVal $det 'Verzija') } else { '' })) | Where-Object { $_ })
        Add-ORepLogRow $g.RlInfo 'Server' ($srv -join '  ·  ')
        Add-ORepLogRow $g.RlInfo 'Napomena' (Get-ORepLogVal $det 'Napomena') 'WarnBrush'
        # prilog
        $g.Bytes = $null
        if ($null -ne $det -and $det['Prilog'] -is [byte[]]) { $g.Bytes = [byte[]]$det['Prilog'] }
        $g.File = Get-ORepLogVal $det 'PrilogNaziv'
        $sz = $(if ($null -ne $det) { Format-ORepLogSize $det['PrilogBajtova'] } else { '' })
        $ft = ''
        if ($null -eq $det) { $ft = '(nije sačuvan - samo osnovni log)' }
        elseif (-not $g.File) { $ft = '(bez priloga)' }
        else {
            $ft = $g.File + $(if ($sz) { "   ($sz)" } else { '' })
            if ($null -eq $g.Bytes) {
                $rm = $(if ($null -ne $det -and $det['PrilogUklonjen'] -is [datetime]) { ([datetime]$det['PrilogUklonjen']).ToString('dd.MM.yyyy') } else { '' })
                $ft += $(if ($rm) { "  -  uklonjen iz loga $rm (prilozi se čuvaju ograničen broj dana)" } else { '  -  nije sačuvan' })
            }
        }
        $g.RlFile.Text = $ft
        $g.RlOpen.IsEnabled = ($null -ne $g.Bytes); $g.RlSave.IsEnabled = ($null -ne $g.Bytes)
        Show-Visible $g.RlOpen ($null -ne $det); Show-Visible $g.RlSave ($null -ne $det)
        # izvjestaj (pravilo)
        Update-ORepLogRule $g $log $snap $rule $kind
        # istorija
        Update-ORepLogHist $g $d.Hist $id
        # mejl i podaci se pune kad se otvore
        if ($g.HtmlPath -and (Test-Path -LiteralPath $g.HtmlPath)) { try { Remove-Item -LiteralPath $g.HtmlPath -Force -ErrorAction SilentlyContinue } catch { } }
        $g.HtmlPath = ''
        Update-ORepLogTab
        Set-Msg $g.RlStatus '' 'muted' -NoToast
    } finally { $g.Loading = $false }
}
function Update-ORepLogRule($g, $log, $snap, $rule, [string]$kind) {
    Clear-ORepLogGrid $g.RlRuleInfo
    $g.RlRule.IsEnabled = ($null -ne $rule)
    Show-Visible $g.RlTechBtn ($null -ne $snap); Show-Visible $g.RlTech $false; $g.RlTechBtn.Content = 'Prikaži tehničke detalje'
    $exists = [bool]$log['PraviloPostoji']
    $cur = Get-ORepLogVal $log 'PraviloNaziv'
    if ($kind -eq 'EMAIL' -or $kind -eq 'TEST') {
        $g.RlRuleTitle.Text = 'Izvor'
        Add-ORepLogRow $g.RlRuleInfo 'Šta je poslato' $(if ($kind -eq 'TEST') { 'Test poruka (provjera slanja mejlova sa servera) - bez izvještaja' } else { 'Tabela iz Cer IT-a (Pošalji na e-mail) - prilog je tabela kako je bila prikazana' })
        Show-Visible $g.RlRule $false
        return
    }
    Show-Visible $g.RlRule $true
    if ($null -ne $snap) {
        $g.RlRuleTitle.Text = 'Izvještaj u trenutku slanja'
        $nm = ([string]$snap.acNaziv).Trim()
        $nm += $(if (-not $exists) { '   (izvještaj je u međuvremenu obrisan)' } elseif ($cur -and $cur -ne $nm) { "   (sada se zove: $cur)" } else { '' })
        Add-ORepLogRow $g.RlRuleInfo 'Naziv' $nm
        Add-ORepLogRow $g.RlRuleInfo 'Tip' (Get-ORepLogTypeLabel ([string]$snap.acTip) ([string]$snap.acParametri))
        Add-ORepLogRow $g.RlRuleInfo 'Klasifikacije' ([string]$snap.acKlasifikacije).Trim()
        $days = Format-ORepDays ([string]$snap.acDani)
        Add-ORepLogRow $g.RlRuleInfo 'Raspored' ($days + $(if ([string]$snap.acVrijeme) { "  u  $(([string]$snap.acVrijeme).Trim())" } else { '' }) + $(if ([string]$snap.acParametri -match '"datumi"') { '  +  tačni datumi iz kalendara' } else { '' }))
        $fake = @{ Tip = $(if ([string]$snap.acTip) { [string]$snap.acTip } else { 'ZALIHE' }); Parametri = [string]$snap.acParametri
                   SamoSaZalihom = $(if ([string]$snap.anSamoSaZalihom -in @('1', 'True')) { 'DA' } else { '' }); KoloneKljucevi = [string]$snap.acKolone }
        $det = ''
        try { $det = Get-ORepDetails $fake } catch { }
        Add-ORepLogRow $g.RlRuleInfo 'Podešavanja' $det
        Add-ORepLogRow $g.RlRuleInfo 'Primaoci u pravilu' (([string]$snap.acPrimaoci).Trim() -replace '\s*[;,]\s*', ', ')
        # tehnicki snimak: parametri (JSON u JSON-u) se razviju
        try {
            $o = [ordered]@{}
            foreach ($pp in $snap.PSObject.Properties) { $o[$pp.Name] = $pp.Value }
            if ([string]$snap.acParametri) { try { $o['acParametri'] = ([string]$snap.acParametri | ConvertFrom-Json) } catch { } }
            $g.RlTech.Text = ($o | ConvertTo-Json -Depth 8)
        } catch { $g.RlTech.Text = [string](Get-ORepLogVal $g.Data.Det 'Snimak') }
    } elseif ($null -ne $rule) {
        $g.RlRuleTitle.Text = 'Izvještaj (trenutna podešavanja - snimak iz trenutka slanja nije sačuvan)'
        Add-ORepLogRow $g.RlRuleInfo 'Naziv' ([string]$rule['Naziv'])
        Add-ORepLogRow $g.RlRuleInfo 'Tip' ([string]$rule['TipNaziv'])
        Add-ORepLogRow $g.RlRuleInfo 'Klasifikacije' ([string]$rule['Klasifikacije'])
        Add-ORepLogRow $g.RlRuleInfo 'Raspored' ("$([string]$rule['Dani'])" + $(if ([string]$rule['Vrijeme']) { "  u  $([string]$rule['Vrijeme'])" } else { '' }))
        Add-ORepLogRow $g.RlRuleInfo 'Podešavanja' ([string]$rule['Detalji'])
        Add-ORepLogRow $g.RlRuleInfo 'Primaoci u pravilu' ([string]$rule['Primaoci'])
    } else {
        $g.RlRuleTitle.Text = 'Izvještaj'
        Add-ORepLogRow $g.RlRuleInfo 'Naziv' ((Get-ORepLogVal $log 'Naziv') + $(if (-not $exists) { '   (izvještaj je u međuvremenu obrisan)' } else { '   (nije u tabeli - klikni Osvježi)' }))
    }
}
function Update-ORepLogHist($g, $hist, [int]$id) {
    $g.RlHist.Children.Clear()
    $n = 0
    foreach ($h in $hist.Rows) {
        $n++
        $hid = [int]$h['Id']
        $b = New-Object System.Windows.Controls.Button
        $b.Style = $g.Win.FindResource('MenuRow')
        $b.Tag = $hid
        $gr = New-Object System.Windows.Controls.Grid
        foreach ($wd in @(170, 210, 120)) { $c = New-Object System.Windows.Controls.ColumnDefinition; $c.Width = New-Object System.Windows.GridLength($wd); [void]$gr.ColumnDefinitions.Add($c) }
        $c = New-Object System.Windows.Controls.ColumnDefinition; $c.Width = New-Object System.Windows.GridLength(1, 'Star'); [void]$gr.ColumnDefinitions.Add($c)
        $st = [string]$h['Status']
        $t1 = New-Object System.Windows.Controls.TextBlock; $t1.Text = ([datetime]$h['Vrijeme']).ToString('dd.MM.yyyy  HH:mm')
        $t2 = New-Object System.Windows.Controls.TextBlock
        $t2.Text = $(switch ($st) { 'OK' { '✓  Poslato' } 'GREŠKA' { '✕  Greška' } 'PRESKOČENO' { '–  Preskočeno (prazan)' } default { $st } })
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(switch ($st) { 'OK' { 'OkBrush' } 'GREŠKA' { 'ErrBrush' } 'PRESKOČENO' { 'WarnBrush' } default { 'MutedBrush' } }))
        $t3 = New-Object System.Windows.Controls.TextBlock; $t3.Text = $(if ($h['Artikala'] -isnot [System.DBNull] -and $st -ne 'GREŠKA') { '{0:N0} redova' -f [double]$h['Artikala'] } else { '' })
        $t3.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $t4 = New-Object System.Windows.Controls.TextBlock; $t4.Text = $(if ([bool]$h['Rucno']) { 'ručno' } else { 'po rasporedu' })
        $t4.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $k = 0
        foreach ($t in @($t1, $t2, $t3, $t4)) { $t.VerticalAlignment = 'Center'; [System.Windows.Controls.Grid]::SetColumn($t, $k); [void]$gr.Children.Add($t); $k++ }
        if ($hid -eq $id) { $t1.FontWeight = [System.Windows.FontWeights]::Bold; $b.ToolTip = 'Ovo slanje' }
        $b.Content = $gr
        $b.Add_Click({ param($s, $e) $x = $state.RepLog; if ($null -ne $x -and [int]$s.Tag -ne $x.Id) { Update-ORepLog ([int]$s.Tag) } })
        [void]$g.RlHist.Children.Add($b)
    }
    $g.RlHistHint.Text = $(if ($n -le 1) { 'Nema drugih slanja ovog izvještaja u logu.' } else { "Zadnjih $n slanja; podebljano je ovo. Klik na red otvara to slanje." })
}
# prikaz: Pregled / Mejl / Podaci; mejl i podaci se ucitavaju kad se prvi put otvore
function Update-ORepLogTab {
    $g = $state.RepLog
    if ($null -eq $g) { return }
    $info = ($g.RlTabInfo.IsChecked -eq $true); $mail = ($g.RlTabMail.IsChecked -eq $true); $data = ($g.RlTabData.IsChecked -eq $true)
    Show-Visible $g.RlPanelInfo $info; Show-Visible $g.RlPanelMail $mail; Show-Visible $g.RlPanelData $data
    if ($null -eq $g.Data) { return }
    if ($mail -and -not $g.MailShown) { $g.MailShown = $true; Show-ORepLogMail }
    if ($data -and -not $g.DataShown) { $g.DataShown = $true; Show-ORepLogData }
}
function Show-ORepLogMail {
    $g = $state.RepLog
    $det = $g.Data.Det
    $g.RlMailSubject.Text = $(if (Get-ORepLogVal $det 'Naslov') { Get-ORepLogVal $det 'Naslov' } else { '-' })
    $to = $(if (Get-ORepLogVal $det 'Za') { (Get-ORepLogVal $det 'Za') -replace '\s*;\s*', ', ' } else { Get-ORepLogVal $g.Data.Log 'Primaoci' })
    $cc = Get-ORepLogVal $det 'Cc'; $bcc = Get-ORepLogVal $det 'Bcc'
    $g.RlMailTo.Text = $to + $(if ($cc) { "    ·    CC: $($cc -replace '\s*;\s*', ', ')" } else { '' }) + $(if ($bcc) { "    ·    BCC: $($bcc -replace '\s*;\s*', ', ')" } else { '' })
    $html = Get-ORepLogVal $det 'Tekst'
    $has = [bool]$html
    Show-Visible $g.RlMailFrame $has; Show-Visible $g.RlMailNone (-not $has); $g.RlHtmlOpen.IsEnabled = $has
    if (-not $has) {
        $g.RlMailNone.Text = $(if ($null -eq $det) { 'Tekst mejla nije sačuvan za ovo slanje (samo osnovni log).' }
                               elseif ($det['PrilogUklonjen'] -is [datetime]) { "Tekst mejla je uklonjen iz loga $(([datetime]$det['PrilogUklonjen']).ToString('dd.MM.yyyy')) - prilog i tekst se čuvaju ograničen broj dana (Postavke: anDanaPriloga)." }
                               elseif ((Get-ORepLogVal $g.Data.Log 'Status') -eq 'GREŠKA' -and (Get-ORepLogVal $det 'Faza') -eq 'IZVJESTAJ') { 'Mejl nije ni napravljen - slanje je stalo pri pravljenju izvještaja (vidi Pregled).' }
                               elseif ((Get-ORepLogVal $g.Data.Log 'Status') -eq 'PRESKOČENO') { 'Mejl nije poslat - izvještaj nije imao podataka.' }
                               else { 'Tekst mejla nije sačuvan.' })
        return
    }
    $doc = '<!DOCTYPE html><html><head><meta http-equiv="X-UA-Compatible" content="IE=edge"><meta http-equiv="Content-Type" content="text/html; charset=utf-8">' +
           '<title>' + [System.Net.WebUtility]::HtmlEncode((Get-ORepLogVal $det 'Naslov')) + '</title><style>body{margin:18px 22px;background:#ffffff}</style></head><body>' + $html + '</body></html>'
    $g.HtmlPath = Get-CerAttachPath ("slanje_{0}_{1}.html" -f $g.Id, [guid]::NewGuid().ToString('N').Substring(0, 8))
    [IO.File]::WriteAllText($g.HtmlPath, $doc, (New-Object System.Text.UTF8Encoding($true)))
    try { $g.RlBrowser.Navigate([Uri]$g.HtmlPath) }
    catch { Set-Msg $g.RlStatus 'Tekst mejla se ne može prikazati ovdje - klikni Otvori u pregledaču.' 'err' -NoToast }
}
# ---------- podaci iz priloga: Excel (i .zip sa vise fajlova) -> tabela ----------
function Show-ORepLogData {
    $g = $state.RepLog
    $g.RlGrid.ItemsSource = $null; $g.RlGrid.Columns.Clear(); $g.RlDataInfo.Text = ''
    $was = $g.Loading; $g.Loading = $true
    try { $g.RlFiles.Items.Clear(); $g.RlSheets.Items.Clear() } finally { $g.Loading = $was }
    Show-Visible $g.RlFilePick $false
    if ($null -eq $g.Bytes) {
        $msg = $(if ($null -eq $g.Data.Det) { 'Prilog nije sačuvan za ovo slanje (samo osnovni log).' }
                 elseif (-not $g.File) { $(if ((Get-ORepLogVal $g.Data.Log 'Status') -eq 'OK') { 'Ovo slanje nije imalo prilog.' } else { 'Prilog nije napravljen - vidi Pregled.' }) }
                 else { "Prilog $($g.File) više nije u logu (prilozi se čuvaju ograničen broj dana) ili nije sačuvan." })
        Set-ORepLogDataNone $msg
        return
    }
    if ($g.File -match '(?i)\.zip$') {
        try {
            $g.Zip = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, [byte[]]$g.Bytes)), [System.IO.Compression.ZipArchiveMode]::Read)
            $g.ZipNames = @($g.Zip.Entries | Where-Object { $_.Length -gt 0 } | ForEach-Object { $_.FullName })
        } catch { Set-ORepLogDataNone ('Zip prilog se ne može otvoriti: ' + $_.Exception.Message); return }
        if ($g.ZipNames.Count -eq 0) { Set-ORepLogDataNone 'Zip prilog je prazan.'; return }
        Show-Visible $g.RlFilePick $true
        $g.Loading = $true
        try { foreach ($n in $g.ZipNames) { [void]$g.RlFiles.Items.Add($n) }; $g.RlFiles.SelectedIndex = 0 } finally { $g.Loading = $false }
        Select-ORepLogZipEntry
        return
    }
    Open-ORepLogXlsx ([byte[]]$g.Bytes) $g.File
}
function Set-ORepLogDataNone([string]$msg) {
    $g = $state.RepLog
    $g.RlDataNone.Text = $msg
    Show-Visible $g.RlDataNone $true; Show-Visible $g.RlGrid.Parent $false
}
function Select-ORepLogZipEntry {
    $g = $state.RepLog
    if ($null -eq $g.Zip -or $g.RlFiles.SelectedIndex -lt 0) { return }
    $name = [string]$g.RlFiles.SelectedItem
    $e = $g.Zip.GetEntry($name)
    if ($null -eq $e) { return }
    $ms = New-Object System.IO.MemoryStream
    $st = $e.Open()
    try { $st.CopyTo($ms) } finally { $st.Dispose() }
    Open-ORepLogXlsx ($ms.ToArray()) ([IO.Path]::GetFileName($name))
}
# Excel bajtovi -> privremeni fajl -> listovi; prikaz prvog lista
function Open-ORepLogXlsx([byte[]]$bytes, [string]$name) {
    $g = $state.RepLog
    $g.CurBytes = $bytes; $g.CurName = $name
    $was = $g.Loading; $g.Loading = $true
    try { $g.RlSheets.Items.Clear() } finally { $g.Loading = $was }
    if ($name -match '(?i)\.pdf$') { Set-ORepLogDataNone "Prilog $name je PDF - otvori ga dugmetom Otvori u Excelu / Otvori prilog."; return }
    if ($name -notmatch '(?i)\.xlsx$') { Set-ORepLogDataNone "Prilog $name nije Excel (.xlsx) - otvori ga dugmetom."; return }
    try {
        $g.Xlsx = Get-CerAttachPath ("slanje_{0}_{1}.xlsx" -f $g.Id, [guid]::NewGuid().ToString('N').Substring(0, 8))
        [IO.File]::WriteAllBytes($g.Xlsx, $bytes)
        $x = Read-XlsxRows $g.Xlsx
    } catch { Set-ORepLogDataNone ('Excel se ne može pročitati: ' + $_.Exception.Message); return }
    $g.Loading = $true
    try { foreach ($sn in $x.Sheets) { [void]$g.RlSheets.Items.Add([string]$sn) }; $g.RlSheets.SelectedIndex = 0; $g.RlSheets.IsEnabled = ($x.Sheets.Count -gt 1) } finally { $g.Loading = $false }
    Set-ORepLogSheetRows $x
}
function Show-ORepLogSheet([string]$sheet) {
    $g = $state.RepLog
    if (-not $g.Xlsx -or -not (Test-Path -LiteralPath $g.Xlsx)) { return }
    $old = [System.Windows.Input.Mouse]::OverrideCursor
    [System.Windows.Input.Mouse]::OverrideCursor = [System.Windows.Input.Cursors]::Wait
    try { $x = Read-XlsxRows $g.Xlsx $sheet; Set-ORepLogSheetRows $x }
    catch { Set-ORepLogDataNone ("List '$sheet' se ne može pročitati: " + $_.Exception.Message) }
    finally { [System.Windows.Input.Mouse]::OverrideCursor = $old }
}
# redovi lista -> DataTable (c0, c1, ...); zaglavlje = prvi od prvih 8 redova sa tekstom u bar pola kolona; redovi iznad su naslov
function ConvertTo-ORepLogTable($rows, [int]$max) {
    $width = 0
    foreach ($r in $rows) { if ($r.Count -gt $width) { $width = $r.Count } }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $hi = -1
    for ($i = 0; $i -lt [Math]::Min(8, $rows.Count); $i++) {
        $r = $rows[$i]; $txt = 0; $num = 0
        foreach ($c in $r) { $v = ([string]$c).Trim(); if (-not $v) { continue }; $d = 0.0; if ([double]::TryParse($v, [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { $num++ } else { $txt++ } }
        if ($txt -ge 2 -and $txt -ge $num * 2 -and $txt -ge [Math]::Ceiling($width * 0.5)) { $hi = $i; break }      # prvi takav red (naslov iznad ima 1 - 2 celije)
    }
    $heads = New-Object System.Collections.ArrayList
    $title = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $hi; $i++) { $t = (@($rows[$i] | Where-Object { ([string]$_).Trim() }) -join '  ·  '); if ($t) { [void]$title.Add($t) } }
    $used = @{}
    for ($c = 0; $c -lt $width; $c++) {
        $h = $(if ($hi -ge 0 -and $c -lt $rows[$hi].Count) { ([string]$rows[$hi][$c]).Trim() } else { '' })
        if (-not $h) { $h = Get-XlsxColName $c }
        $k = $h; $n = 2; while ($used.ContainsKey($k.ToUpperInvariant())) { $k = "$h ($n)"; $n++ }
        $used[$k.ToUpperInvariant()] = $true
        [void]$heads.Add($k)
    }
    $dt = New-Object System.Data.DataTable
    for ($c = 0; $c -lt $width; $c++) { [void]$dt.Columns.Add("c$c", [string]) }
    $numCnt = New-Object 'int[]' ([Math]::Max(1, $width)); $valCnt = New-Object 'int[]' ([Math]::Max(1, $width))
    $isDate = @{}; $isId = @{}
    for ($c = 0; $c -lt $width; $c++) {
        $isDate[$c] = ([string]$heads[$c] -match '(?i)datum|date|vrijeme|rok')
        $isId[$c] = ([string]$heads[$c] -match '(?i)ident|šifra|sifra|barkod|bar kod|ean|kod|broj|ključ|kljuc|^id\b|klasif|telefon|pib|jib')       # sifre ostaju kako su
    }
    $total = 0
    for ($i = $hi + 1; $i -lt $rows.Count; $i++) {
        $r = $rows[$i]
        $any = $false; foreach ($v in $r) { if (([string]$v).Trim()) { $any = $true; break } }
        if (-not $any) { continue }
        $total++
        if ($dt.Rows.Count -ge $max) { continue }
        $vals = New-Object 'object[]' $width
        for ($c = 0; $c -lt $width; $c++) {
            $v = $(if ($c -lt $r.Count) { ([string]$r[$c]).Trim() } else { '' })
            if ($v) {
                $valCnt[$c]++
                $d = 0.0
                if (-not $isId[$c] -and [double]::TryParse($v, [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) {
                    $numCnt[$c]++
                    if ($isDate[$c] -and $d -ge 20000 -and $d -le 80000) {
                        $dtv = [DateTime]::FromOADate($d)
                        $v = $(if ($dtv.TimeOfDay.TotalSeconds -ge 1) { $dtv.ToString('dd.MM.yyyy HH:mm') } else { $dtv.ToString('dd.MM.yyyy') })
                    } elseif ($v.Contains('.') -or $v -match '[eE]') { $v = $d.ToString('#,##0.00##') }       # cijeli brojevi ostaju kako su
                }
            }
            $vals[$c] = $v
        }
        [void]$dt.Rows.Add($vals)
    }
    $right = @{}
    for ($c = 0; $c -lt $width; $c++) { $right[$c] = ($valCnt[$c] -gt 0 -and $numCnt[$c] -ge [Math]::Ceiling($valCnt[$c] * 0.8) -and -not $isDate[$c] -and -not $isId[$c]) }
    return @{ Table = $dt; Heads = $heads; Right = $right; Total = $total; Title = ($title -join '   |   '); HeaderRow = $hi }
}
function Set-ORepLogSheetRows($x) {
    $g = $state.RepLog
    $t = ConvertTo-ORepLogTable $x.Rows $RepLogMaxRows
    $g.RlGrid.ItemsSource = $null
    $g.RlGrid.Columns.Clear()
    if ($t.Table.Columns.Count -eq 0 -or $t.Total -eq 0) { Set-ORepLogDataNone "List '$($x.Name)' je prazan."; $g.RlSheets.IsEnabled = ($g.RlSheets.Items.Count -gt 1); return }
    Show-Visible $g.RlDataNone $false; Show-Visible $g.RlGrid.Parent $true
    for ($c = 0; $c -lt $t.Table.Columns.Count; $c++) {
        $col = New-Object System.Windows.Controls.DataGridTextColumn
        $col.Header = [string]$t.Heads[$c]
        $b = New-Object System.Windows.Data.Binding("c$c"); $b.Mode = [System.Windows.Data.BindingMode]::OneWay
        $col.Binding = $b
        $col.Width = New-Object System.Windows.Controls.DataGridLength(1, [System.Windows.Controls.DataGridLengthUnitType]::Auto)
        $col.MinWidth = 60; $col.MaxWidth = 420
        $col.ElementStyle = $g.Win.FindResource($(if ($t.Right[$c]) { 'CellRight' } else { 'CellLeft' }))
        $col.HeaderStyle = $g.Win.FindResource($(if ($t.Right[$c]) { 'HdrRight' } else { 'HdrLeft' }))
        [void]$g.RlGrid.Columns.Add($col)
    }
    $g.RlGrid.ItemsSource = $t.Table.DefaultView
    $g.RlDataInfo.Text = "List '$($x.Name)': $('{0:N0}' -f $t.Total) redova" + $(if ($t.Total -gt $t.Table.Rows.Count) { " (prikazano prvih $('{0:N0}' -f $t.Table.Rows.Count) - cijeli fajl: Otvori u Excelu)" } else { '' }) +
                         $(if ($t.Title) { "   ·   naslov: $($t.Title)" } else { '' }) + $(if ($g.CurName) { "   ·   fajl: $($g.CurName)" } else { '' })
}
function Open-ORepLogFile($bytes, [string]$name) {
    $g = $state.RepLog
    if ($null -eq $bytes) { return }
    if (-not $name) { $name = 'Prilog.xlsx' }
    $ext = [IO.Path]::GetExtension($name); if (-not $ext) { $ext = '.xlsx' }
    $path = Get-CerAttachPath ("{0} - slanje {1}{2}" -f [IO.Path]::GetFileNameWithoutExtension($name), (Get-Date).ToString('HHmmss'), $ext)
    try {
        [IO.File]::WriteAllBytes($path, [byte[]]$bytes)
        Start-Process -FilePath $path
        Set-Msg $g.RlStatus "Otvoreno: $([IO.Path]::GetFileName($path))" 'text' -NoToast
    } catch { Set-Msg $g.RlStatus ('Prilog se ne može otvoriti: ' + $_.Exception.Message) 'err' -NoToast }
}
function Save-ORepLogFile($bytes, [string]$name) {
    $g = $state.RepLog
    if ($null -eq $bytes) { return }
    if (-not $name) { $name = 'Prilog.xlsx' }
    $ext = [IO.Path]::GetExtension($name); if (-not $ext) { $ext = '.xlsx' }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Sačuvaj prilog poslatog izvještaja'
    $dlg.Filter = $(switch ($ext.ToLowerInvariant()) { '.pdf' { 'PDF (*.pdf)|*.pdf' } '.zip' { 'Zip arhiva (*.zip)|*.zip' } default { 'Excel radna sveska (*.xlsx)|*.xlsx' } })
    $dlg.DefaultExt = $ext; $dlg.AddExtension = $true; $dlg.FileName = $name
    $dir = $state.ExportDir
    if (-not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { $dir = [Environment]::GetFolderPath('MyDocuments') }
    $dlg.InitialDirectory = $dir
    if ($dlg.ShowDialog($g.Win) -ne $true) { return }
    try {
        [IO.File]::WriteAllBytes($dlg.FileName, [byte[]]$bytes)
        $state.ExportDir = Split-Path -Parent $dlg.FileName
        Set-Msg $g.RlStatus "Sačuvano: $($dlg.FileName)" 'text' -NoToast
    } catch {
        $m = $_.Exception.Message
        if ($_.Exception -is [System.IO.IOException]) { $m += '  Ako je fajl otvoren u Excelu, zatvori ga i pokušaj ponovo.' }
        Set-Msg $g.RlStatus ('Nije sačuvano: ' + $m) 'err' -NoToast
    }
}
# opis slanja kao tekst (Kopiraj opis)
function Get-ORepLogText($g) {
    if ($null -eq $g.Data) { return '' }
    $log = $g.Data.Log; $det = $g.Data.Det
    $st = Get-ORepLogVal $log 'Status'
    $lines = New-Object System.Collections.ArrayList
    [void]$lines.Add("Slanje izvještaja: $(Get-ORepLogVal $log 'Naziv')")
    [void]$lines.Add("Status: $($g.RlBadgeText.Text)")
    [void]$lines.Add("Vrijeme: $(([datetime]$log['Vrijeme']).ToString('dd.MM.yyyy HH:mm:ss'))" + $(if ($null -ne $det -and (Format-ORepLogMs $det['TrajanjeMs'])) { " (trajalo $(Format-ORepLogMs $det['TrajanjeMs']))" } else { '' }))
    for ($i = 0; $i -lt $g.RlInfo.Children.Count; $i += 2) {
        $l = [string]$g.RlInfo.Children[$i].Text; $v = [string]$g.RlInfo.Children[$i + 1].Text
        if ($l -ne 'Vrijeme') { [void]$lines.Add("$($l): $v") }
    }
    [void]$lines.Add("Prilog: $($g.RlFile.Text)")
    if ($st -ne 'OK' -and (Get-ORepLogVal $log 'Poruka')) { [void]$lines.Add("Poruka: $(Get-ORepLogVal $log 'Poruka')") }
    if ($st -eq 'GREŠKA' -and (Get-ORepLogVal $det 'Greska')) { [void]$lines.Add(''); [void]$lines.Add('Greška:'); [void]$lines.Add((Get-ORepLogVal $det 'Greska')) }
    return ($lines -join "`r`n")
}

# ---------- 3.68.0: sektori iz baze - izmjena i dodavanje (dbo._Izvjestaji_Sektori, SETUP_-_Cer_IT_sektori.sql) ----------
# Bez tabele (ili prazne) vaze ugradjeni sektori ($RepSectors gore, isti kao $Sectors u skripti). Sa tabelom $RepSectors postaje
# spisak iz baze (redoslijed, Active = nudi se u pravilima). Ikonice: biblioteka resursi\ikonice-sektora.txt (Cer IT + Lucide, ISC
# licenca u resursi\Lucide-LICENSE.txt: kljuc, naziv, rijeci za pretragu, SVG putanja 24 x 24) ili vlastita SVG (Uvezi SVG...).
$RepSectorsBuiltin = $RepSectors
$repSekXaml = Get-CerText 'xaml\repSektori.xaml'
$RepSekPalette = @('#0B84D8', '#6D4CDB', '#4F5B66', '#8B5A2B', '#0E9C8E', '#C2416B', '#E8A317', '#D85A30', '#1D9E75', '#378ADD', '#C2185B',
                   '#7F77DD', '#2BB3C0', '#3B7D23', '#B57EDC', '#5B6B7F')
$state.RepSektoriTable = $false
$script:RepSectorIcons = $null
$RepSekInv = [Globalization.CultureInfo]::InvariantCulture
# biblioteka ikonica (ucitava se prvi put kad zatreba)
function Get-ORepSectorIcons {
    if ($null -ne $script:RepSectorIcons) { return , $script:RepSectorIcons }
    $l = New-Object System.Collections.ArrayList
    foreach ($ln in ((Get-CerText 'resursi\ikonice-sektora.txt') -split "`r`n")) {
        $p = $ln.Split("`t")
        if ($p.Count -lt 4 -or -not $p[3]) { continue }
        [void]$l.Add(@{ Key = $p[0]; Name = $p[1]; Find = (($p[1] + ' ' + $p[2]).ToLowerInvariant()); Path = $p[3] })
    }
    $script:RepSectorIcons = $l
    return , $l
}
# licenca biblioteke ikonica (Lucide, ISC): tekst u privremeni fajl i Notepad
function Show-ORepIconLicense {
    try {
        $f = Join-Path ([IO.Path]::GetTempPath()) 'Cer IT - licenca ikonica (Lucide).txt'
        [IO.File]::WriteAllText($f, (Get-CerText 'resursi\Lucide-LICENSE.txt'), (New-Object System.Text.UTF8Encoding($true)))
        Start-Process notepad.exe ('"' + $f + '"')
    } catch { Set-Msg $state.SekDlg.SkStatus ('Licenca se ne može otvoriti: ' + $_.Exception.Message) 'err' }
}
# svijetla boja (pozadina oznake sektora): 90 % bijele - isto kao Get-SectorLight u skripti
function Get-ORepSectorLight([string]$hex) {
    $h = ([string]$hex).TrimStart('#')
    if ($h -notmatch '^[0-9A-Fa-f]{6}$') { return '#F2F2F2' }
    $c = @(0, 2, 4 | ForEach-Object { [Convert]::ToInt32($h.Substring($_, 2), 16) })
    return ('#' + (($c | ForEach-Object { '{0:X2}' -f [int][Math]::Round($_ + (255 - $_) * 0.9) }) -join ''))
}
# kljuc novog sektora iz naziva (bez kvacica, velika slova, najvise 30 znakova, jedinstven)
function ConvertTo-ORepSectorKey([string]$name, $taken) {
    $t = ([string]$name).Trim()
    foreach ($pr in @(@('đ', 'dj'), @('Đ', 'DJ'), @('č', 'c'), @('ć', 'c'), @('š', 's'), @('ž', 'z'), @('Č', 'C'), @('Ć', 'C'), @('Š', 'S'), @('Ž', 'Z'), @('&', ' I '))) { $t = $t.Replace($pr[0], $pr[1]) }
    $t = ($t.ToUpperInvariant() -replace '[^A-Z0-9]+', '_').Trim('_')
    if (-not $t) { $t = 'SEKTOR' }
    if ($t.Length -gt 26) { $t = $t.Substring(0, 26).TrimEnd('_') }
    $k = $t; $i = 2
    while ($taken -contains $k) { $k = $t + '_' + $i; $i++ }
    return $k
}
# spisak sektora iz tabele ($dt: Kljuc, Naziv, Boja, Svijetla, Ikona, Rijeci, Redoslijed, Aktivan); $null / prazna = ugradjeni
function Set-ORepSectors($dt) {
    # 3.70.1: i ako stigne razmotana tabela (red ili niz redova) - uzme se tabela tih redova
    if ($dt -is [System.Data.DataRow]) { $dt = $dt.Table }
    elseif ($dt -is [array] -and $dt.Count -gt 0 -and $dt[0] -is [System.Data.DataRow]) { $dt = $dt[0].Table }
    if ($dt -isnot [System.Data.DataTable] -or $dt.Rows.Count -eq 0) { $script:RepSectors = $RepSectorsBuiltin; return }
    $m = [ordered]@{}
    foreach ($row in $dt.Rows) {
        $k = ([string]$row['Kljuc']).Trim().ToUpperInvariant(); $c = ([string]$row['Boja']).Trim(); $p = ([string]$row['Ikona']).Trim()
        if (-not $k -or $c -notmatch '^#[0-9A-Fa-f]{6}$' -or -not $p) { continue }
        $l = ([string]$row['Svijetla']).Trim(); if ($l -notmatch '^#[0-9A-Fa-f]{6}$') { $l = Get-ORepSectorLight $c }
        $w = @(([string]$row['Rijeci']) -split '[,;]' | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ })
        $m[$k] = @{ Name = ([string]$row['Naziv']).Trim(); Color = $c.ToUpperInvariant(); Light = $l.ToUpperInvariant(); Keys = $w; Path = $p
                    Active = ($row['Aktivan'] -is [System.DBNull] -or [bool]$row['Aktivan']) }
    }
    $script:RepSectors = $(if ($m.Count) { $m } else { $RepSectorsBuiltin })
}
$sqlRepSectors = @'
SET NOCOUNT ON;
IF OBJECT_ID('dbo._Izvjestaji_Sektori', 'U') IS NOT NULL
    EXEC sp_executesql N'SELECT acKljuc AS Kljuc, acNaziv AS Naziv, acBoja AS Boja, ISNULL(acSvijetla, '''') AS Svijetla, acIkona AS Ikona, ISNULL(acRijeci, N'''') AS Rijeci, anRedoslijed AS Redoslijed, anAktivan AS Aktivan FROM dbo._Izvjestaji_Sektori ORDER BY anRedoslijed, acNaziv;';
ELSE
    SELECT CAST(NULL AS varchar(30)) AS Kljuc WHERE 1 = 0;
'@
function Read-ORepSectors($conn) {
    try {
        Invoke-OSql $conn $sqlRepSectors @{} 'table' 30
        $t = $state.ORes.Tables[0]
        $state.RepSektoriTable = $t.Columns.Contains('Naziv')
        if (-not $state.RepSektoriTable) { $t = $null }                       # 3.70.1: bez $( ) (razmota tabelu u redove)
        Set-ORepSectors $t
    } catch { }
}

# Vlastita SVG ikonica -> putanja u kvadratu 24 x 24 (path, circle, ellipse, rect, line, polyline, polygon; grupe bez transformacija)
function Format-ORepSvgNum([double]$v) { $s = ([Math]::Round($v, 3)).ToString('0.###', $RepSekInv); return $(if ($s -eq '-0') { '0' } else { $s }) }
function ConvertTo-ORepSvgPath([string]$d) {
    $t = New-Object System.Collections.Generic.List[string]
    $rx = [regex]'\G[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?'
    $i = 0; $n = $d.Length; $cmd = ''; $argi = 0
    while ($i -lt $n) {
        $ch = $d[$i]
        if (" ,`t`r`n".IndexOf($ch) -ge 0) { $i++; continue }
        if ([char]::IsLetter($ch)) {
            if ('MmLlHhVvCcSsQqTtAaZz'.IndexOf($ch) -lt 0) { throw "nepoznata komanda putanje '$ch'" }
            $cmd = [string]$ch; $t.Add($cmd); $i++; $argi = 0; continue
        }
        if (-not $cmd) { throw 'putanja mora početi komandom M' }
        if (($cmd -ceq 'a' -or $cmd -ceq 'A') -and (($argi % 7) -eq 3 -or ($argi % 7) -eq 4)) {
            if ($ch -ne '0' -and $ch -ne '1') { throw 'neispravan luk (A) u putanji' }
            $t.Add([string]$ch); $i++; $argi++; continue
        }
        $m = $rx.Match($d, $i)
        if (-not $m.Success) { throw "neispravan znak '$ch' u putanji" }
        $t.Add((Format-ORepSvgNum ([double]::Parse($m.Value, $RepSekInv)))); $i += $m.Length; $argi++
    }
    # prvi relativni moveto u elementu je apsolutan; sljedeci parovi ostaju relativne linije
    if ($t.Count -gt 0 -and $t[0] -ceq 'm') {
        $t[0] = 'M'; $c = 0; $j = 1
        while ($j -lt $t.Count -and -not [char]::IsLetter($t[$j][0])) { $c++; $j++ }
        if ($c -gt 2) { $t.Insert(3, 'l') }
    }
    $sb = New-Object System.Text.StringBuilder
    $prevCmd = $true
    foreach ($x in $t) {
        $isCmd = [char]::IsLetter($x[0])
        if ($sb.Length -and ($isCmd -or -not $prevCmd)) { [void]$sb.Append(' ') }
        [void]$sb.Append($x); $prevCmd = $isCmd
    }
    return $sb.ToString()
}
function ConvertFrom-ORepSvg([string]$text) {
    $rs = New-Object System.Xml.XmlReaderSettings
    $rs.DtdProcessing = [System.Xml.DtdProcessing]::Ignore; $rs.XmlResolver = $null
    $xr = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($text)), $rs)
    $doc = New-Object System.Xml.XmlDocument
    try { $doc.Load($xr) } catch { throw 'fajl nije ispravan SVG' } finally { $xr.Close() }
    $root = $doc.DocumentElement
    if ($null -eq $root -or $root.LocalName -ne 'svg') { throw 'fajl nije SVG' }
    $vb = ([string]$root.GetAttribute('viewBox')).Trim() -split '[\s,]+'
    $ok = $(if ($vb.Count -eq 4 -and $vb[0]) { ([double]$vb[0] -eq 0 -and [double]$vb[1] -eq 0 -and [double]$vb[2] -eq 24 -and [double]$vb[3] -eq 24) }
            else { (([string]$root.GetAttribute('width')) -replace 'px', '') -eq '24' -and (([string]$root.GetAttribute('height')) -replace 'px', '') -eq '24' })
    if (-not $ok) { throw 'ikonica mora biti 24 x 24 (viewBox 0 0 24 24), sa linijama - npr. sa lucide.dev ili tabler.io' }
    $f = { param([string]$a, $el) $v = [string]$el.GetAttribute($a); if (-not $v) { return 0.0 }; return [double]::Parse(($v -replace 'px', ''), $RepSekInv) }
    $parts = New-Object System.Collections.ArrayList
    $warn = ''
    $walk = $null
    $walk = {
        param($node)
        foreach ($el in $node.ChildNodes) {
            if ($el -isnot [System.Xml.XmlElement]) { continue }
            if ($el.GetAttribute('transform')) { throw 'SVG sa transformacijama (transform) nije podržan' }
            $nm = $el.LocalName
            if ($nm -in @('title', 'desc', 'defs', 'metadata', 'style')) { continue }
            if ($nm -eq 'g') { & $walk $el; continue }
            $p = $(switch ($nm) {
                'path' { ConvertTo-ORepSvgPath ([string]$el.GetAttribute('d')) }
                'circle' { $cx = & $f 'cx' $el; $cy = & $f 'cy' $el; $r = & $f 'r' $el
                           "M$(Format-ORepSvgNum ($cx - $r)) $(Format-ORepSvgNum $cy) A$(Format-ORepSvgNum $r) $(Format-ORepSvgNum $r) 0 1 0 $(Format-ORepSvgNum ($cx + $r)) $(Format-ORepSvgNum $cy) A$(Format-ORepSvgNum $r) $(Format-ORepSvgNum $r) 0 1 0 $(Format-ORepSvgNum ($cx - $r)) $(Format-ORepSvgNum $cy) Z" }
                'ellipse' { $cx = & $f 'cx' $el; $cy = & $f 'cy' $el; $ex = & $f 'rx' $el; $ey = & $f 'ry' $el
                            "M$(Format-ORepSvgNum ($cx - $ex)) $(Format-ORepSvgNum $cy) A$(Format-ORepSvgNum $ex) $(Format-ORepSvgNum $ey) 0 1 0 $(Format-ORepSvgNum ($cx + $ex)) $(Format-ORepSvgNum $cy) A$(Format-ORepSvgNum $ex) $(Format-ORepSvgNum $ey) 0 1 0 $(Format-ORepSvgNum ($cx - $ex)) $(Format-ORepSvgNum $cy) Z" }
                'line' { "M$(Format-ORepSvgNum (& $f 'x1' $el)) $(Format-ORepSvgNum (& $f 'y1' $el)) L$(Format-ORepSvgNum (& $f 'x2' $el)) $(Format-ORepSvgNum (& $f 'y2' $el))" }
                { $_ -in @('polyline', 'polygon') } {
                    $pt = @([regex]::Matches([string]$el.GetAttribute('points'), '[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?') | ForEach-Object { Format-ORepSvgNum ([double]::Parse($_.Value, $RepSekInv)) })
                    if ($pt.Count -lt 4) { '' } else { "M$($pt[0]) $($pt[1]) L" + ($pt[2..($pt.Count - 1)] -join ' ') + $(if ($nm -eq 'polygon') { ' Z' } else { '' }) } }
                'rect' {
                    $x = & $f 'x' $el; $y = & $f 'y' $el; $w = & $f 'width' $el; $h = & $f 'height' $el
                    $ex = & $f 'rx' $el; $ey = & $f 'ry' $el
                    if ($ex -le 0) { $ex = $ey }; if ($ey -le 0) { $ey = $ex }
                    $ex = [Math]::Min($ex, $w / 2); $ey = [Math]::Min($ey, $h / 2)
                    $fm = { param($v) Format-ORepSvgNum $v }
                    if ($ex -le 0) { "M$(& $fm $x) $(& $fm $y) H$(& $fm ($x + $w)) V$(& $fm ($y + $h)) H$(& $fm $x) Z" }
                    else {
                        $a = "A$(& $fm $ex) $(& $fm $ey) 0 0 1"
                        "M$(& $fm ($x + $ex)) $(& $fm $y) H$(& $fm ($x + $w - $ex)) $a $(& $fm ($x + $w)) $(& $fm ($y + $ey)) V$(& $fm ($y + $h - $ey)) $a $(& $fm ($x + $w - $ex)) $(& $fm ($y + $h)) " +
                        "H$(& $fm ($x + $ex)) $a $(& $fm $x) $(& $fm ($y + $h - $ey)) V$(& $fm ($y + $ey)) $a $(& $fm ($x + $ex)) $(& $fm $y) Z"
                    } }
                default { $script:SvgSkipped = $nm; '' }
            })
            if ($p) { [void]$parts.Add($p) }
        }
    }
    $script:SvgSkipped = ''
    & $walk $root
    if ($parts.Count -eq 0) { throw 'u SVG-u nema oblika (path, circle, rect, line, polyline, polygon)' }
    $fill = ([string]$root.GetAttribute('fill')).Trim().ToLowerInvariant(); $stroke = ([string]$root.GetAttribute('stroke')).Trim()
    if ($fill -and $fill -ne 'none' -and -not $stroke) { $warn = 'SVG je puna (fill) ikonica - Cer IT crta samo obris linijama.' }
    if ($script:SvgSkipped) { $warn = ($warn + " Preskočen element '$($script:SvgSkipped)'.").Trim() }
    $res = ($parts -join ' ')
    if ($res.Length -gt 4000) { throw "putanja je preduga ($($res.Length) znakova, najviše 4000)" }
    return @{ Path = $res; Warn = $warn }
}
# putanja se moze nacrtati (WPF)?
function Test-ORepSvgPath([string]$p) {
    if (-not $p -or $p.Length -gt 4000) { return $false }
    try { [void][System.Windows.Media.Geometry]::Parse($p); return $true } catch { return $false }
}

# Prozor "Sektori": lijevo spisak, desno naziv, boja, ikonica (biblioteka / SVG), rijeci, aktivan; cuva se sve odjednom
function Show-ORepSectors($owner) {
    $conn = $state.ORConn
    if ($null -eq $conn) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    Read-ORepSectors $conn
    $w = New-WpfWindow $repSekXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $k = @{ Win = $w; Conn = $conn; Items = (New-Object System.Collections.ArrayList); Cur = $null; Loading = $false; Saved = $false; IconEls = @{}; ColorEls = @{}; Deleted = (New-Object System.Collections.ArrayList) }
    foreach ($n in @('SkList', 'SkNew', 'SkDel', 'SkUp', 'SkDown', 'SkPrevBadge', 'SkPrevName', 'SkPrevSub', 'SkPrevPill', 'SkPrevPillIcon', 'SkPrevPillText', 'SkName', 'SkColors', 'SkHex',
                     'SkImport', 'SkSearch', 'SkIcons', 'SkIconInfo', 'SkLicense', 'SkPathShow', 'SkPathBox', 'SkPath', 'SkPathInfo', 'SkWords', 'SkActive', 'SkStatus', 'SkSave')) { $k[$n] = $w.FindName($n) }
    $state.SekDlg = $k
    # broj pravila po sektoru (acParametri.sektor)
    $cnt = @{}
    $v = $orGrid.ItemsSource
    if ($v -is [System.Data.DataView]) {
        foreach ($row in $v.Table.Rows) { $mm = [regex]::Match([string]$row['Parametri'], '"sektor"\s*:\s*"([^"]+)"'); if ($mm.Success) { $sk = $mm.Groups[1].Value.Trim().ToUpperInvariant(); $cnt[$sk] = [int]$cnt[$sk] + 1 } }
    }
    $k.Cnt = $cnt
    foreach ($sk in @($RepSectors.Keys)) {
        $s = $RepSectors[$sk]
        [void]$k.Items.Add(@{ Key = [string]$sk; Name = [string]$s.Name; Color = [string]$s.Color; Path = [string]$s.Path; Words = (@($s.Keys) -join ', ')
                              Active = ($null -eq $s.Active -or [bool]$s.Active); IsNew = (-not $state.RepSektoriTable); N = [int]$cnt[[string]$sk] })
    }
    foreach ($it in $k.Items) { Add-ORepSekListItem $it }
    foreach ($c in $RepSekPalette) {
        $b = New-Object System.Windows.Controls.Border
        $b.Width = 30; $b.Height = 30; $b.CornerRadius = New-Object System.Windows.CornerRadius(15); $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 6)
        $b.Background = (ConvertTo-ORepBrush $c); $b.BorderThickness = New-Object System.Windows.Thickness(3); $b.Cursor = [System.Windows.Input.Cursors]::Hand
        $b.ToolTip = $c; $b.Tag = $c
        $b.Add_MouseLeftButtonUp({ param($s, $e) $k = $state.SekDlg; if ($null -eq $k.Cur) { return }; $k.Cur.Color = [string]$s.Tag; Update-ORepSekEditor })
        $k.ColorEls[$c.ToUpper()] = $b
        [void]$k.SkColors.Children.Add($b)
    }
    # biblioteka ikonica: dugme po ikonici (pretraga po nazivu i rijecima)
    foreach ($ic in (Get-ORepSectorIcons)) {
        $b = New-Object System.Windows.Controls.Border
        $b.Width = 42; $b.Height = 42; $b.CornerRadius = New-Object System.Windows.CornerRadius(8); $b.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
        $b.BorderThickness = New-Object System.Windows.Thickness(2); $b.Cursor = [System.Windows.Input.Cursors]::Hand
        $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlBrush')
        $b.BorderBrush = [System.Windows.Media.Brushes]::Transparent
        $vb = New-ORepSekIcon $ic.Path 22 '#000000' 2
        $vb.Child.Children[0].SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'TextBrush')
        $vb.HorizontalAlignment = 'Center'; $vb.VerticalAlignment = 'Center'
        $b.Child = $vb; $b.Tag = $ic; $b.ToolTip = $ic.Name
        $b.Add_MouseLeftButtonUp({ param($s, $e) $k = $state.SekDlg; if ($null -eq $k.Cur) { return }; $k.Cur.Path = [string]$s.Tag.Path; Update-ORepSekEditor -Load })
        $k.IconEls[$ic.Key] = $b
        [void]$k.SkIcons.Children.Add($b)
    }
    $k.SkList.Add_SelectionChanged({ $k = $state.SekDlg; $li = $k.SkList.SelectedItem; if ($null -eq $li) { return }; $k.Cur = $li.Tag; Update-ORepSekEditor -Load })
    $k.SkName.Add_TextChanged({ $k = $state.SekDlg; if ($k.Loading -or $null -eq $k.Cur) { return }; $k.Cur.Name = $k.SkName.Text; Update-ORepSekEditor })
    $k.SkWords.Add_TextChanged({ $k = $state.SekDlg; if ($k.Loading -or $null -eq $k.Cur) { return }; $k.Cur.Words = $k.SkWords.Text })
    $k.SkActive.Add_Click({ $k = $state.SekDlg; if ($null -eq $k.Cur) { return }; $k.Cur.Active = ($k.SkActive.IsChecked -eq $true); Update-ORepSekEditor })
    $k.SkHex.Add_TextChanged({
        $k = $state.SekDlg
        if ($k.Loading -or $null -eq $k.Cur) { return }
        $h = $k.SkHex.Text.Trim(); if ($h -and -not $h.StartsWith('#')) { $h = '#' + $h }
        if ($h -match '^#[0-9A-Fa-f]{6}$') { $k.Cur.Color = $h.ToUpper(); Update-ORepSekEditor -KeepHex }
    })
    $k.SkPath.Add_TextChanged({
        $k = $state.SekDlg
        if ($k.Loading -or $null -eq $k.Cur) { return }
        $p = $k.SkPath.Text.Trim()
        if (Test-ORepSvgPath $p) { $k.Cur.Path = $p; $k.SkPathInfo.Text = "Putanja: $($p.Length) znakova."; Update-ORepSekEditor -KeepPath }
        else { $k.SkPathInfo.Text = 'Putanja nije ispravna - zadržana je prethodna ikonica.' }
    })
    $k.SkPathShow.Add_Click({ $k = $state.SekDlg; Show-Visible $k.SkPathBox ($k.SkPathShow.IsChecked -eq $true) })
    $k.SkSearch.Add_TextChanged({ Update-ORepSekIcons })
    $k.SkImport.Add_Click({ Import-ORepSekSvg })
    $k.SkLicense.Add_Click({ Show-ORepIconLicense })
    $k.SkNew.Add_Click({ Add-ORepNewSector })
    $k.SkDel.Add_Click({ Remove-ORepSector })
    $k.SkUp.Add_Click({ Move-ORepSector -1 })
    $k.SkDown.Add_Click({ Move-ORepSector 1 })
    $k.SkSave.Add_Click({ Save-ORepSectors })
    if (-not $state.RepSektoriTable) {
        $k.SkSave.IsEnabled = $false
        Set-Msg $k.SkStatus "Izmjene se čuvaju u bazi: prvo pokreni 'SETUP_-_Cer_IT_sektori.sql' u Pantheon bazi (jednom), pa otvori Sektori ponovo. Do tada važe ugrađeni sektori." 'err' -NoToast
    }
    if ($k.SkList.Items.Count -gt 0) { $k.SkList.SelectedIndex = 0 }
    [void]$w.ShowDialog()
    $state.SekDlg = $null
    if ($k.Saved) {
        Read-ORepSectors $conn
        $r = $state.RepDlg
        if ($null -ne $r -and $null -ne $r.RuSekChips) { Build-ORepSekChips $r; Update-ORepSekState }
        Set-Msg $orStatus 'Sektori su sačuvani.' 'ok'
    }
}
function Add-ORepSekListItem($it, [int]$at = -1) {
    $k = $state.SekDlg
    $li = New-Object System.Windows.Controls.ListBoxItem
    $li.Padding = New-Object System.Windows.Thickness(8, 6, 8, 6)
    $g = New-Object System.Windows.Controls.DockPanel
    $bc = New-Object System.Windows.Controls.ContentControl; $bc.Focusable = $false; $bc.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0)
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.VerticalAlignment = 'Center'
    $tx = New-Object System.Windows.Controls.TextBlock; $tx.FontWeight = 'SemiBold'; $tx.TextTrimming = 'CharacterEllipsis'
    $sub = New-Object System.Windows.Controls.TextBlock; $sub.FontSize = 11
    $sub.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [void]$sp.Children.Add($tx); [void]$sp.Children.Add($sub)
    [void]$g.Children.Add($bc); [void]$g.Children.Add($sp)
    $li.Content = $g; $li.Tag = $it
    $it.El = @{ Item = $li; Badge = $bc; Text = $tx; Sub = $sub }
    Update-ORepSekBadge $it
    if ($at -ge 0) { $k.SkList.Items.Insert($at, $li) } else { [void]$k.SkList.Items.Add($li) }
}
function Update-ORepSekBadge($it) {
    $c = $(if ($it.Color -match '^#[0-9A-Fa-f]{6}$') { $it.Color } else { '#5B6B7F' })
    $b = $(if (Test-ORepSvgPath $it.Path) { New-ORepSekBadge $it.Path 30 $c '#FFFFFF' } else { $x = New-Object System.Windows.Controls.Border; $x.Width = 30; $x.Height = 30; $x.CornerRadius = New-Object System.Windows.CornerRadius(15); $x.Background = (ConvertTo-ORepBrush $c); $x })
    $b.Opacity = $(if ($it.Active) { 1.0 } else { 0.45 })
    $it.El.Badge.Content = $b
    $it.El.Text.Text = $(if ($it.Name.Trim()) { $it.Name.Trim() } else { '(bez naziva)' })
    $it.El.Sub.Text = ($(if ($it.IsNew) { 'novi (sačuvaj)' } else { "pravila: $($it.N)" }) + $(if (-not $it.Active) { '  ·  ne nudi se' } else { '' }))
}
# Editor desno: -Load upisuje polja izabranog sektora; -KeepHex / -KeepPath ne diraju polje koje se upravo kuca
function Update-ORepSekEditor([switch]$Load, [switch]$KeepHex, [switch]$KeepPath) {
    $k = $state.SekDlg
    $it = $k.Cur
    if ($null -eq $it) { return }
    $k.Loading = $true
    try {
        if ($Load) { $k.SkName.Text = $it.Name; $k.SkWords.Text = $it.Words; $k.SkActive.IsChecked = [bool]$it.Active }
        if (-not $KeepHex) { $k.SkHex.Text = $it.Color }
        if (-not $KeepPath) { $k.SkPath.Text = $it.Path; $k.SkPathInfo.Text = "Putanja: $($it.Path.Length) znakova." }
    } finally { $k.Loading = $false }
    $c = $(if ($it.Color -match '^#[0-9A-Fa-f]{6}$') { $it.Color } else { '#5B6B7F' })
    $ok = Test-ORepSvgPath $it.Path
    $k.SkPrevBadge.Content = $(if ($ok) { New-ORepSekBadge $it.Path 56 $c '#FFFFFF' } else { $null })
    $k.SkPrevName.Text = $(if ($it.Name.Trim()) { $it.Name.Trim() } else { '(bez naziva)' })
    $k.SkPrevSub.Text = "ključ: $($it.Key)  ·  pravila sa ovim sektorom: $($it.N)"
    $k.SkPrevPill.Background = (ConvertTo-ORepBrush (Get-ORepSectorLight $c)); $k.SkPrevPill.BorderBrush = (ConvertTo-ORepBrush $c)
    $k.SkPrevPillIcon.Content = $(if ($ok) { New-ORepSekBadge $it.Path 18 $c '#FFFFFF' } else { $null })
    $k.SkPrevPillText.Text = $k.SkPrevName.Text; $k.SkPrevPillText.Foreground = (ConvertTo-ORepBrush $c)
    foreach ($ck in $k.ColorEls.Keys) { $k.ColorEls[$ck].BorderBrush = $(if ($ck -eq $c.ToUpper()) { $k.Win.FindResource('TextBrush') } else { [System.Windows.Media.Brushes]::Transparent }) }
    $lib = @(foreach ($x in (Get-ORepSectorIcons)) { if ($x.Path -eq $it.Path) { $x } })
    $k.SkIconInfo.Text = $(if ($lib.Count) { "Ikonica: $($lib[0].Name)" } elseif ($ok) { 'Vlastita ikonica (SVG)' } else { 'Ikonica nije ispravna - izaberi iz biblioteke.' })
    Update-ORepSekIcons
    Update-ORepSekBadge $it
}
# pretraga biblioteke i oznaka izabrane ikonice (okvir u boji sektora)
function Update-ORepSekIcons {
    $k = $state.SekDlg
    if ($null -eq $k) { return }
    $q = ([string]$k.SkSearch.Text).Trim().ToLowerInvariant()
    $words = @($q -split '\s+' | Where-Object { $_ })
    $cur = $(if ($null -ne $k.Cur) { [string]$k.Cur.Path } else { '' })
    $col = $(if ($null -ne $k.Cur -and $k.Cur.Color -match '^#[0-9A-Fa-f]{6}$') { ConvertTo-ORepBrush $k.Cur.Color } else { [System.Windows.Media.Brushes]::Transparent })
    $shown = 0
    foreach ($b in $k.SkIcons.Children) {
        $ic = $b.Tag
        $vis = $true
        foreach ($wd in $words) { if ($ic.Find.IndexOf($wd) -lt 0) { $vis = $false; break } }
        $b.Visibility = $(if ($vis) { 'Visible' } else { 'Collapsed' })
        if ($vis) { $shown++ }
        $b.BorderBrush = $(if ($ic.Path -eq $cur) { $col } else { [System.Windows.Media.Brushes]::Transparent })
    }
    if ($words.Count -and $shown -eq 0) { $k.SkIconInfo.Text = "Nema ikonice za '$q' - probaj drugu riječ (npr. alat, voda, svjetlo, kuća) ili Uvezi SVG." }
}
function Import-ORepSekSvg {
    $k = $state.SekDlg
    if ($null -eq $k.Cur) { return }
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = 'Ikonica sektora (SVG 24 x 24, sa linijama)'; $dlg.Filter = 'SVG ikonica (*.svg)|*.svg'
    if ($dlg.ShowDialog($k.Win) -ne $true) { return }
    try {
        if ((Get-Item -LiteralPath $dlg.FileName).Length -gt 200KB) { throw 'fajl je prevelik za ikonicu' }
        $res = ConvertFrom-ORepSvg ([IO.File]::ReadAllText($dlg.FileName))
        if (-not (Test-ORepSvgPath $res.Path)) { throw 'putanja iz SVG-a se ne može nacrtati' }
    } catch { Set-Msg $k.SkStatus ("SVG nije uvezen: $($_.Exception.Message)") 'err' -NoToast; return }
    $k.Cur.Path = $res.Path
    Update-ORepSekEditor
    Set-Msg $k.SkStatus ("Ikonica je uvezena iz $([IO.Path]::GetFileName($dlg.FileName))." + $(if ($res.Warn) { ' ' + $res.Warn } else { '' })) $(if ($res.Warn) { 'muted' } else { 'ok' }) -NoToast
}
function Add-ORepNewSector {
    $k = $state.SekDlg
    $taken = @($k.Items | ForEach-Object { $_.Key }) + @($k.Deleted | ForEach-Object { $_ })
    $used = @($k.Items | ForEach-Object { $_.Color.ToUpper() })
    $c = @($RepSekPalette | Where-Object { $used -notcontains $_.ToUpper() } | Select-Object -First 1)
    $it = @{ Key = (ConvertTo-ORepSectorKey 'Novi sektor' $taken); Name = 'Novi sektor'; Color = $(if ($c.Count) { $c[0] } else { $RepSekPalette[0] }); Path = (Get-ORepSectorIcons)[0].Path
             Words = ''; Active = $true; IsNew = $true; N = 0; KeyFromName = $true }
    [void]$k.Items.Add($it)
    Add-ORepSekListItem $it
    $k.SkList.SelectedIndex = $k.SkList.Items.Count - 1
    [void]$k.SkName.Focus(); $k.SkName.SelectAll()
}
function Remove-ORepSector {
    $k = $state.SekDlg
    $it = $k.Cur
    if ($null -eq $it) { return }
    if ($it.N -gt 0) { Set-Msg $k.SkStatus "Sektor '$($it.Name)' ima pravila ($($it.N)) - ne briše se. Isključi 'Nudi se u pravilima' da se ne nudi za nova." 'err' -NoToast; return }
    if ($k.Items.Count -le 1) { Set-Msg $k.SkStatus 'Mora ostati bar jedan sektor.' 'err' -NoToast; return }
    $i = $k.SkList.SelectedIndex
    if (-not $it.IsNew) { [void]$k.Deleted.Add($it.Key) }
    $k.Items.Remove($it); $k.SkList.Items.Remove($it.El.Item)
    $k.Cur = $null
    if ($k.SkList.Items.Count) { $k.SkList.SelectedIndex = [Math]::Min($i, $k.SkList.Items.Count - 1) }
    Set-Msg $k.SkStatus "Sektor '$($it.Name)' je uklonjen - klikni Sačuvaj." 'muted' -NoToast
}
function Move-ORepSector([int]$dir) {
    $k = $state.SekDlg
    $it = $k.Cur
    if ($null -eq $it) { return }
    $i = $k.Items.IndexOf($it); $j = $i + $dir
    if ($j -lt 0 -or $j -ge $k.Items.Count) { return }
    $k.Items.RemoveAt($i); $k.Items.Insert($j, $it)
    $k.SkList.Items.Remove($it.El.Item); $k.SkList.Items.Insert($j, $it.El.Item)
    $k.SkList.SelectedIndex = $j
}
function Save-ORepSectors {
    $k = $state.SekDlg
    foreach ($it in $k.Items) {
        if (-not $it.Name.Trim()) { Set-Msg $k.SkStatus 'Svaki sektor mora imati naziv.' 'err' -NoToast; return }
        if ($it.Color -notmatch '^#[0-9A-Fa-f]{6}$') { Set-Msg $k.SkStatus "Sektor '$($it.Name)': boja mora biti #RRGGBB." 'err' -NoToast; return }
        if (-not (Test-ORepSvgPath $it.Path)) { Set-Msg $k.SkStatus "Sektor '$($it.Name)': ikonica nije ispravna." 'err' -NoToast; return }
    }
    $names = @($k.Items | ForEach-Object { $_.Name.Trim().ToLowerInvariant() })
    if (@($names | Select-Object -Unique).Count -ne $names.Count) { Set-Msg $k.SkStatus 'Dva sektora imaju isti naziv.' 'err' -NoToast; return }
    # kljuc novog sektora iz naziva (pri cuvanju)
    $taken = @($k.Items | Where-Object { -not $_.IsNew } | ForEach-Object { $_.Key }) + @($k.Deleted)
    foreach ($it in $k.Items) { if ($it.IsNew -and $it.KeyFromName) { $it.Key = ConvertTo-ORepSectorKey $it.Name $taken; $taken += $it.Key } }
    $sql = New-Object System.Text.StringBuilder
    [void]$sql.AppendLine('SET NOCOUNT ON;')
    $prm = @{ '@usr' = (New-OVarchar $LoginUser 128) }
    $i = 0
    foreach ($dk in $k.Deleted) { [void]$sql.AppendLine("DELETE FROM dbo._Izvjestaji_Sektori WHERE acKljuc = @d$i;"); $prm["@d$i"] = (New-OVarchar $dk 30); $i++ }
    $i = 0
    foreach ($it in $k.Items) {
        $w = (@($it.Words -split '[,;]' | ForEach-Object { $_.Trim().ToLowerInvariant() } | Where-Object { $_ }) -join ', ')
        [void]$sql.AppendLine("UPDATE dbo._Izvjestaji_Sektori SET acNaziv = @n$i, acBoja = @c$i, acSvijetla = @l$i, acIkona = @p$i, acRijeci = @w$i, anRedoslijed = @o$i, anAktivan = @a$i, adTimeChg = GETDATE(), acUserChg = @usr WHERE acKljuc = @k$i;")
        [void]$sql.AppendLine("IF @@ROWCOUNT = 0 INSERT INTO dbo._Izvjestaji_Sektori (acKljuc, acNaziv, acBoja, acSvijetla, acIkona, acRijeci, anRedoslijed, anAktivan, acUserChg) VALUES (@k$i, @n$i, @c$i, @l$i, @p$i, @w$i, @o$i, @a$i, @usr);")
        $prm["@k$i"] = (New-OVarchar $it.Key 30)
        $prm["@n$i"] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 80; Value = $it.Name.Trim() }
        $prm["@c$i"] = (New-OVarchar $it.Color.ToUpper() 9); $prm["@l$i"] = (New-OVarchar (Get-ORepSectorLight $it.Color) 9)
        $prm["@p$i"] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 4000; Value = $it.Path }
        $prm["@w$i"] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 400; Value = $w }
        $prm["@o$i"] = [int](($i + 1) * 10); $prm["@a$i"] = [int][bool]$it.Active
        $i++
    }
    [void]$sql.AppendLine('SELECT COUNT(*) AS N FROM dbo._Izvjestaji_Sektori;')
    try {
        Invoke-OSql $k.Conn $sql.ToString() $prm 'scalar' 60
        $n = [int]$state.ORes
    } catch { Set-Msg $k.SkStatus ('Sektori nisu sačuvani: ' + $_.Exception.Message) 'err' -NoToast; return }
    if ($n -ne $k.Items.Count) { Set-Msg $k.SkStatus "U bazi je $n sektora, a u prozoru $($k.Items.Count) - otvori Sektori ponovo i provjeri." 'err' -NoToast; return }
    Write-AuditLog ("OPER    [$($k.Conn.Server) / $($k.Conn.Database)]  Izvjestaji: sektori sacuvani ($($k.Items.Count)" + $(if ($k.Deleted.Count) { ", obrisano: $($k.Deleted -join ', ')" } else { '' }) + ')')
    $k.Saved = $true
    $k.Win.Close()
}

# ---------- Tipovi izvjestaja: naziv, ikonica i boja bedza po izboru (3.30.0, tabela dbo._Izvjestaji_Tipovi) ----------
# Ugradjeni tipovi: kljuc = kod tipa. Vlastiti tipovi (Vlastiti upit): kljuc = 'SQL:' + naziv tipa - naziv je u pravilima
# (acParametri.tipNaziv), pa se preimenovanje upise u sva pravila tog tipa; u tabeli su samo ikonica i boja.
$repTypesXaml = Get-CerText 'xaml\repTipovi.xaml'
$RepTypeDefaults = @{}
foreach ($k in $RepTypes.Keys) { $RepTypeDefaults[$k] = @{ Label = $RepTypes[$k].Label; Color = $RepTypes[$k].Color; Icon = [int]$RepTypes[$k].Icon } }
$RepTypeIcons = @(0xE7B8, 0xE719, 0xE77B, 0xE716, 0xE9F9, 0xE8FD, 0xE943, 0xE9D2, 0xE8EC, 0xE8A5, 0xE821, 0xE8EF, 0xE787, 0xE7BF, 0xE8C7, 0xE80F,
                  0xE8F1, 0xE81C, 0xE715, 0xE774, 0xE790, 0xE73E, 0xE946, 0xE8C8, 0xE890)
$RepTypeColors = @('#C77C12', '#1D9E75', '#7F77DD', '#378ADD', '#C2185B', '#D85A30', '#5B6B7F', '#E8B400', '#2BB3C0', '#8C8C8C', '#B57EDC', '#3B7D23', '#0F7B8A')
$RepSqlTypeIcon = 0xE8C8
$state.RepTypeStyle = @{}

function Test-ORepColor([string]$c) { return ($c -match '^#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$') }
function ConvertTo-ORepBrush([string]$hex) { return [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($hex)) }
# Nazivi / ikonice / boje iz baze ($dt: Kljuc, Naziv, Ikona, Boja; $null = sve podrazumijevano)
function Set-ORepTypeOverrides($dt) {
    foreach ($k in $RepTypeDefaults.Keys) { $d = $RepTypeDefaults[$k]; $RepTypes[$k].Label = $d.Label; $RepTypes[$k].Color = $d.Color; $RepTypes[$k].Icon = $d.Icon }
    $state.RepTypeStyle = @{}
    $state.RepTypeHidden = @{}                                              # obrisani ugradjeni tipovi (3.31.0)
    $state.RepCustomTypes = New-Object System.Collections.ArrayList        # vlastiti tipovi iz tabele (3.31.0)
    $state.RepTypeRows = @{}                                                # kljucevi koji imaju red u tabeli (3.32.0: upisuju se svi ugradjeni)
    if ($null -eq $dt) { return }
    $hasHide = $dt.Columns.Contains('Skriven')
    foreach ($r in $dt.Rows) {
        $k = ([string]$r['Kljuc']).Trim()
        if (-not $k) { continue }
        $state.RepTypeRows[$k] = $true
        $n = ([string]$r['Naziv']).Trim(); $c = ([string]$r['Boja']).Trim()
        $i = 0; if ($r['Ikona'] -isnot [System.DBNull]) { $i = [int]$r['Ikona'] }
        if ($c -and -not (Test-ORepColor $c)) { $c = '' }
        if ($k -like 'SQL:*') {
            $nm = $k.Substring(4).Trim()
            if (-not $nm) { continue }
            $state.RepTypeStyle[$nm.ToLower()] = @{ Icon = $i; Color = $c }
            [void]$state.RepCustomTypes.Add($nm)
            continue
        }
        if (-not $RepTypes.Contains($k)) { continue }
        if ($n) { $RepTypes[$k].Label = $n }
        if ($c) { $RepTypes[$k].Color = $c }
        if ($i -gt 0) { $RepTypes[$k].Icon = $i }
        if ($hasHide -and $r['Skriven'] -isnot [System.DBNull] -and [bool]$r['Skriven']) { $state.RepTypeHidden[$k] = $true }
    }
}
# Ikonica i boja za red pravila; vlastiti tip: svoja (ako je izabrana), inace ikonica i boja osnovnog tipa
# (osnova Vlastiti upit: posebna ikonica vlastitog tipa)
function Get-ORepTypeStyle([string]$tip, [string]$sqlName) {
    if ($sqlName) {
        $base = $(if ($RepTypes.Contains($tip)) { $tip } else { 'SQL' })
        $icon = $(if ($base -eq 'SQL') { $RepSqlTypeIcon } else { [int]$RepTypes[$base].Icon }); $color = $RepTypes[$base].Color
        $st = $state.RepTypeStyle[$sqlName.Trim().ToLower()]
        if ($null -ne $st) { if ($st.Icon -gt 0) { $icon = $st.Icon }; if ($st.Color) { $color = $st.Color } }
        return @{ Icon = [int]$icon; Color = $color }
    }
    if ($RepTypes.Contains($tip)) { return @{ Icon = [int]$RepTypes[$tip].Icon; Color = $RepTypes[$tip].Color } }
    return @{ Icon = 0xE9D2; Color = '#888780' }
}
# Vlastiti tipovi: iz tabele tipova i iz pravila svih tipova (3.32.0), bez ponavljanja, abecedno;
# @{ Name; N = broj pravila; Base = tip zadnjeg pravila sa tim nazivom (bez pravila: SQL); Registered = ima red u tabeli }
function Get-ORepCustomTypes {
    $by = [ordered]@{}
    foreach ($nm in @($state.RepCustomTypes)) { $lk = ([string]$nm).ToLower(); if ($lk -and -not $by.Contains($lk)) { $by[$lk] = @{ Name = [string]$nm; N = 0; Registered = $true; Base = '' } } }
    $v = $orGrid.ItemsSource
    if ($v -is [System.Data.DataView]) {
        foreach ($row in $v.Table.Select('', 'Id DESC')) {
            $tn = Get-ORepSqlTypeName ([string]$row['Parametri'])
            if (-not $tn) { continue }
            $lk = $tn.ToLower()
            if (-not $by.Contains($lk)) { $by[$lk] = @{ Name = $tn; N = 0; Registered = $false; Base = '' } }
            $by[$lk].N++
            if (-not $by[$lk].Base -and $RepTypes.Contains([string]$row['Tip'])) { $by[$lk].Base = [string]$row['Tip'] }
        }
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($lk in @($by.Keys | Sort-Object)) { if (-not $by[$lk].Base) { $by[$lk].Base = 'SQL' }; [void]$list.Add($by[$lk]) }
    return , $list
}
# Novi naziv vlastitog tipa iz pravila (Vlastiti upit) se doda u tabelu tipova - da se nudi pri sljedecem izvjestaju
function Register-ORepCustomType($conn, [string]$name) {
    $name = $name.Trim()
    if (-not $name -or -not $state.RepTypesTable) { return }
    if (@($state.RepCustomTypes | Where-Object { $_ -eq $name }).Count -gt 0) { return }
    try {
        Invoke-OSql $conn ("SET NOCOUNT ON; IF NOT EXISTS (SELECT 1 FROM dbo._Izvjestaji_Tipovi WHERE acKljuc = @k) " +
                           "INSERT INTO dbo._Izvjestaji_Tipovi (acKljuc, acUserChg) VALUES (@k, @u); SELECT 1;") @{
            '@k' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 100; Value = "SQL:$name" }; '@u' = (New-OVarchar $LoginUser 128) } 'scalar' 30
        [void]$state.RepCustomTypes.Add($name)
    } catch { }
}
# Prozor "Tipovi izvjestaja": lijevo spisak (ugradjeni + vlastiti), desno naziv, ikonica, boja; Novi tip, Obrisi (samo tip bez
# pravila: vlastiti se brise, ugradjeni se vise ne nudi za nove izvjestaje - Vrati ga vraca); cuva se sve odjednom
function Show-ORepTypes {
    $conn = $state.ORConn
    if ($null -eq $conn -or $null -eq $state.RepSet) { Set-Msg $orStatus 'Prvo klikni Osvježi.' 'err'; return }
    $w = New-WpfWindow $repTypesXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $t = @{ Win = $w; Conn = $conn; Items = (New-Object System.Collections.ArrayList); Cur = $null; Loading = $false; Saved = $false; IconEls = @{}; ColorEls = @{} }
    foreach ($n in @('TyList', 'TyPreview', 'TyPreviewIcon', 'TyPreviewText', 'TyKind', 'TyName', 'TyIcons', 'TyColors', 'TyHex', 'TyReset', 'TyStatus', 'TySave', 'TyNew', 'TyDel')) { $t[$n] = $w.FindName($n) }
    $state.RepDlg = $t
    $cnt = @{}
    $v = $orGrid.ItemsSource
    if ($v -is [System.Data.DataView]) { foreach ($row in $v.Table.Rows) { $tk = [string]$row['Tip']; $cnt[$tk] = [int]$cnt[$tk] + 1 } }
    foreach ($k in $RepTypes.Keys) {
        $d = $RepTypeDefaults[$k]
        $hid = [bool]$state.RepTypeHidden[$k]
        [void]$t.Items.Add(@{ Key = $k; Kind = 'builtin'; DefLabel = $d.Label; DefIcon = $d.Icon; DefColor = $d.Color
                              Label = $RepTypes[$k].Label; Icon = [int]$RepTypes[$k].Icon; Color = $RepTypes[$k].Color; Hidden = $hid
                              OrigLabel = $RepTypes[$k].Label; OrigIcon = [int]$RepTypes[$k].Icon; OrigColor = $RepTypes[$k].Color; OrigHidden = $hid; N = [int]$cnt[$k] })
    }
    $cts = Get-ORepCustomTypes
    foreach ($ct in $cts) {
        $st = Get-ORepTypeStyle $ct.Base $ct.Name
        $dIcon = $(if ($ct.Base -eq 'SQL') { $RepSqlTypeIcon } else { [int]$RepTypes[$ct.Base].Icon })
        [void]$t.Items.Add(@{ Key = "SQL:$($ct.Name)"; Kind = 'sql'; Base = $ct.Base; DefLabel = $ct.Name; DefIcon = $dIcon; DefColor = $RepTypes[$ct.Base].Color
                              Label = $ct.Name; Icon = $st.Icon; Color = $st.Color; OrigLabel = $ct.Name; OrigIcon = $st.Icon; OrigColor = $st.Color
                              N = $ct.N; Registered = $ct.Registered; IsNew = $false; Deleted = $false })
    }
    foreach ($it in $t.Items) { Add-ORepTypeListItem $it }
    # ikonice i boje za izbor
    foreach ($g in $RepTypeIcons) {
        $b = New-Object System.Windows.Controls.Border
        $b.Width = 38; $b.Height = 38; $b.CornerRadius = New-Object System.Windows.CornerRadius(6); $b.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
        $b.BorderThickness = New-Object System.Windows.Thickness(2); $b.Cursor = [System.Windows.Input.Cursors]::Hand
        $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlBrush')
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = [string][char]$g; $tb.FontFamily = $w.FindResource('IconFont'); $tb.FontSize = 16
        $tb.HorizontalAlignment = 'Center'; $tb.VerticalAlignment = 'Center'
        $b.Child = $tb; $b.Tag = [int]$g
        $b.Add_MouseLeftButtonUp({ param($s, $e) $t = $state.RepDlg; if ($null -eq $t.Cur) { return }; $t.Cur.Icon = [int]$s.Tag; Update-ORepTypeEditor })
        $t.IconEls[[int]$g] = $b
        [void]$t.TyIcons.Children.Add($b)
    }
    foreach ($c in $RepTypeColors) {
        $b = New-Object System.Windows.Controls.Border
        $b.Width = 30; $b.Height = 30; $b.CornerRadius = New-Object System.Windows.CornerRadius(15); $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 6)
        $b.Background = (ConvertTo-ORepBrush $c); $b.BorderThickness = New-Object System.Windows.Thickness(3); $b.Cursor = [System.Windows.Input.Cursors]::Hand
        $b.ToolTip = $c; $b.Tag = $c
        $b.Add_MouseLeftButtonUp({ param($s, $e) $t = $state.RepDlg; if ($null -eq $t.Cur) { return }; $t.Cur.Color = [string]$s.Tag; Update-ORepTypeEditor })
        $t.ColorEls[$c.ToUpper()] = $b
        [void]$t.TyColors.Children.Add($b)
    }
    $t.TyList.Add_SelectionChanged({ $t = $state.RepDlg; $li = $t.TyList.SelectedItem; if ($null -eq $li) { return }; $t.Cur = $li.Tag; Update-ORepTypeEditor -Load })
    $t.TyName.Add_TextChanged({ $t = $state.RepDlg; if ($t.Loading -or $null -eq $t.Cur) { return }; $t.Cur.Label = $t.TyName.Text; Update-ORepTypeEditor })
    $t.TyHex.Add_TextChanged({
        $t = $state.RepDlg
        if ($t.Loading -or $null -eq $t.Cur) { return }
        $h = $t.TyHex.Text.Trim(); if ($h -and -not $h.StartsWith('#')) { $h = '#' + $h }
        if (Test-ORepColor $h) { $t.Cur.Color = $h.ToUpper(); Update-ORepTypeEditor -KeepHex }
    })
    $t.TyReset.Add_Click({
        $t = $state.RepDlg
        if ($null -eq $t.Cur) { return }
        $t.Cur.Icon = $t.Cur.DefIcon; $t.Cur.Color = $t.Cur.DefColor
        if ($t.Cur.Kind -eq 'builtin') { $t.Cur.Label = $t.Cur.DefLabel }
        Update-ORepTypeEditor -Load
    })
    $t.TyNew.Add_Click({ Add-ORepNewType })
    $t.TyDel.Add_Click({ Remove-ORepType })
    $t.TySave.Add_Click({ Save-ORepTypes })
    if (-not $state.RepTypesTable) {
        Set-Msg $t.TyStatus "Izmjene se čuvaju u bazi: prvo pokreni 'SETUP_-_Cer_IT_tipovi_izvjestaja.sql' u Pantheon bazi (jednom), pa Osvježi." 'err' -NoToast
    }
    if ($t.TyList.Items.Count -gt 0) { $t.TyList.SelectedIndex = 0 }
    [void]$w.ShowDialog()
    $state.RepDlg = $null
    if ($t.Saved) { Update-ORep; Set-Msg $orStatus 'Tipovi izvještaja su sačuvani.' 'ok' }
}
# Red u spisku tipova: bedz (ikonica i naziv) i opis ispod
function Add-ORepTypeListItem($it) {
    $t = $state.RepDlg
    $w = $t.Win
    $li = New-Object System.Windows.Controls.ListBoxItem
    $li.Padding = New-Object System.Windows.Thickness(8, 6, 8, 6)
    $sp = New-Object System.Windows.Controls.StackPanel
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius(10); $bd.Padding = New-Object System.Windows.Thickness(8, 2, 9, 2); $bd.HorizontalAlignment = 'Left'
    $row = New-Object System.Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $w.FindResource('IconFont'); $ic.FontSize = 11; $ic.Foreground = [System.Windows.Media.Brushes]::White
    $ic.VerticalAlignment = 'Center'; $ic.Margin = New-Object System.Windows.Thickness(0, 0, 5, 0)
    $tx = New-Object System.Windows.Controls.TextBlock
    $tx.FontSize = 11.5; $tx.FontWeight = 'SemiBold'; $tx.Foreground = [System.Windows.Media.Brushes]::White; $tx.VerticalAlignment = 'Center'
    [void]$row.Children.Add($ic); [void]$row.Children.Add($tx)
    $bd.Child = $row
    $sub = New-Object System.Windows.Controls.TextBlock
    $sub.FontSize = 11; $sub.Margin = New-Object System.Windows.Thickness(2, 4, 0, 0); $sub.TextWrapping = 'Wrap'
    $sub.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [void]$sp.Children.Add($bd); [void]$sp.Children.Add($sub)
    $li.Content = $sp
    $li.Tag = $it
    $it.El = @{ Item = $li; Badge = $bd; Icon = $ic; Text = $tx; Sub = $sub }
    Update-ORepTypeBadge $it
    [void]$t.TyList.Items.Add($li)
}
function Update-ORepTypeBadge($it) {
    $c = $it.Color; if (-not (Test-ORepColor $c)) { $c = $it.DefColor }
    $it.El.Badge.Background = (ConvertTo-ORepBrush $c)
    $it.El.Badge.Opacity = $(if ($it.Hidden) { 0.4 } else { 1.0 })
    $it.El.Icon.Text = [string][char][int]$it.Icon
    $it.El.Text.Text = $(if ($it.Label.Trim()) { $it.Label.Trim() } else { '(bez naziva)' })
    $grp = $(if ($it.Kind -eq 'sql') { "vlastiti tip ($($RepTypes[$it.Base].Label))" } else { $RepTypes[$it.Key].Group })
    $it.El.Sub.Text = $(if ($it.Hidden) { "$grp  ·  obrisan - ne nudi se za nove izvještaje" } elseif ($it.IsNew) { "$grp  ·  novi (sačuvaj)" } else { "$grp  ·  pravila: $($it.N)" })
}
# Editor desno prema izabranom tipu; -Load: upisi naziv i boju u polja
function Update-ORepTypeEditor([switch]$Load, [switch]$KeepHex) {
    $t = $state.RepDlg
    $it = $t.Cur
    if ($null -eq $it) { return }
    $t.Loading = $true
    try {
        if ($Load) { $t.TyName.Text = $it.Label }
        if (-not $KeepHex) { $t.TyHex.Text = $it.Color }
    } finally { $t.Loading = $false }
    Update-ORepTypeBadge $it
    $t.TyPreview.Background = $it.El.Badge.Background
    $t.TyPreviewIcon.Text = [string][char][int]$it.Icon
    $t.TyPreviewText.Text = $it.El.Text.Text
    $t.TyKind.Text = $(if ($it.Kind -eq 'sql') { "Vlastiti tip (osnova: $($RepTypes[$it.Base].Label)): bira se u pravilu (polje Tip izvještaja) i pri novom izvještaju; novi naziv se upisuje u sva pravila ovog tipa ($($it.N)). Podrazumijevano: ikonica i boja osnovnog tipa." }
                       else { "Ugrađeni tip ($($it.Key)), podrazumijevano: $($it.DefLabel). Naziv se vidi u Cer IT-u i u tekstu mejla." })
    # Obrisi: samo tip bez pravila; obrisan ugradjeni tip se vraca
    $t.TyDel.Content = $(if ($it.Hidden) { 'Vrati' } else { 'Obriši' })
    $t.TyDel.IsEnabled = ([int]$it.N -eq 0)
    $t.TyDel.ToolTip = $(if ([int]$it.N -gt 0) { "Tip ima pravila ($($it.N)) - prvo ih obriši ili promijeni" } elseif ($it.Hidden) { 'Ugrađeni tip se ponovo nudi za nove izvještaje' }
                         elseif ($it.Kind -eq 'builtin') { 'Ugrađeni tip se više ne nudi za nove izvještaje (može se vratiti)' } else { 'Vlastiti tip se briše' })
    foreach ($k in $t.IconEls.Keys) {
        $b = $t.IconEls[$k]
        $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $(if ([int]$k -eq [int]$it.Icon) { 'AccentBrush' } else { 'ControlBrush' }))
    }
    foreach ($k in $t.ColorEls.Keys) {
        $b = $t.ColorEls[$k]
        if ($k -eq ([string]$it.Color).ToUpper()) { $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'TextBrush') }
        else { $b.BorderBrush = [System.Windows.Media.Brushes]::Transparent }
    }
}
# Novi vlastiti tip (za Vlastiti upit): naziv, ikonica i boja; cuva se dugmetom Sacuvaj
function Add-ORepNewType {
    $t = $state.RepDlg
    $base = 'Novi tip'; $nm = $base; $i = 2
    while (@($t.Items | Where-Object { -not $_.Deleted -and $_.Label.Trim().ToLower() -eq $nm.ToLower() }).Count -gt 0) { $nm = "$base $i"; $i++ }
    $it = @{ Key = ''; Kind = 'sql'; Base = 'SQL'; DefLabel = $nm; DefIcon = $RepSqlTypeIcon; DefColor = $RepTypes['SQL'].Color
             Label = $nm; Icon = $RepSqlTypeIcon; Color = $RepTypes['SQL'].Color; OrigLabel = $nm; OrigIcon = $RepSqlTypeIcon; OrigColor = $RepTypes['SQL'].Color
             N = 0; Registered = $false; IsNew = $true; Deleted = $false }
    [void]$t.Items.Add($it)
    Add-ORepTypeListItem $it
    $t.TyList.SelectedItem = $it.El.Item
    $t.TyList.ScrollIntoView($it.El.Item)
    [void]$t.TyName.Focus(); $t.TyName.SelectAll()
}
# Obrisi (tip bez pravila) / Vrati (obrisan ugradjeni tip)
function Remove-ORepType {
    $t = $state.RepDlg
    $it = $t.Cur
    if ($null -eq $it) { return }
    if ([int]$it.N -gt 0) { Set-Msg $t.TyStatus "Tip '$($it.Label)' ima pravila ($($it.N)) - ne može se obrisati dok se ne obrišu ili promijene." 'err' -NoToast; return }
    if ($it.Kind -eq 'builtin') {
        if (-not $it.Hidden -and -not $state.RepTypesHide) {
            Set-Msg $t.TyStatus "Za brisanje ugrađenih tipova pokreni ponovo 'SETUP_-_Cer_IT_tipovi_izvjestaja.sql' (dodaje kolonu za obrisane tipove), pa Osvježi." 'err' -NoToast
            return
        }
        $it.Hidden = -not $it.Hidden
        Update-ORepTypeEditor
        Set-Msg $t.TyStatus $(if ($it.Hidden) { "'$($it.Label)' se više neće nuditi za nove izvještaje (Sačuvaj). Vrati ga istim dugmetom." } else { "'$($it.Label)' se ponovo nudi za nove izvještaje (Sačuvaj)." }) 'text' -NoToast
        return
    }
    $it.Deleted = $true
    $idx = $t.TyList.Items.IndexOf($it.El.Item)
    $t.TyList.Items.Remove($it.El.Item)
    $t.Cur = $null
    if ($t.TyList.Items.Count -gt 0) { $t.TyList.SelectedIndex = [Math]::Min([Math]::Max(0, $idx), $t.TyList.Items.Count - 1) }
    Set-Msg $t.TyStatus "Tip '$($it.Label)' će biti obrisan kad klikneš Sačuvaj." 'text' -NoToast
}
# Naziv vlastitog tipa u parametrima pravila (JSON)
function Set-ORepJsonTypeName([string]$json, [string]$name) {
    $p = $json | ConvertFrom-Json
    if ($null -ne $p.PSObject.Properties['tipNaziv']) { $p.tipNaziv = $name } else { $p | Add-Member -NotePropertyName 'tipNaziv' -NotePropertyValue $name }
    return ($p | ConvertTo-Json -Compress -Depth 8)
}
function Save-ORepTypes {
    $t = $state.RepDlg
    if (-not $state.RepTypesTable) { Set-Msg $t.TyStatus "Prvo pokreni 'SETUP_-_Cer_IT_tipovi_izvjestaja.sql' u Pantheon bazi (jednom), pa Osvježi i ponovo otvori Tipove izvještaja." 'err' -NoToast; return }
    $seen = @{}
    foreach ($it in $t.Items) {
        if ($it.Deleted) { continue }
        $it.Label = $it.Label.Trim()
        if (-not $it.Label) { Set-Msg $t.TyStatus "Upiši naziv tipa ($($it.DefLabel))." 'err' -NoToast; return }
        if (-not (Test-ORepColor $it.Color)) { $it.Color = $it.DefColor }
        $lk = $it.Label.ToLower()
        if ($seen.ContainsKey($lk)) { Set-Msg $t.TyStatus "Naziv '$($it.Label)' je već dat drugom tipu - nazivi tipova moraju biti različiti." 'err' -NoToast; return }
        $seen[$lk] = $true
    }
    $hide = [bool]$state.RepTypesHide
    $sql = New-Object System.Text.StringBuilder
    [void]$sql.AppendLine('SET NOCOUNT ON;')
    $prm = @{ '@usr' = (New-OVarchar $LoginUser 128) }
    $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = $(if ($null -eq $v -or [string]$v -eq '') { $null } else { [string]$v }) } }
    $log = New-Object System.Collections.ArrayList
    $i = 0; $renamed = 0
    foreach ($it in $t.Items) {
        $i++
        if ($it.Kind -eq 'sql' -and $it.Deleted) {
            if ($it.IsNew) { continue }
            $prm["@o$i"] = (& $nv "SQL:$($it.OrigLabel)" 100)
            [void]$sql.AppendLine("DELETE FROM dbo._Izvjestaji_Tipovi WHERE acKljuc = @o$i;")
            [void]$log.Add("obrisan $($it.OrigLabel)")
            continue
        }
        $changed = ($it.Label -cne $it.OrigLabel -or [int]$it.Icon -ne [int]$it.OrigIcon -or $it.Color -ne $it.OrigColor -or [bool]$it.Hidden -ne [bool]$it.OrigHidden)
        if ($it.Kind -eq 'sql' -and -not $it.Registered) { $changed = $true }        # vlastiti tip iz pravila ili novi: upisuje se u tabelu
        if ($it.Kind -eq 'builtin' -and -not $state.RepTypeRows[$it.Key]) { $changed = $true }      # 3.32.0: svi ugradjeni tipovi su u tabeli
        if (-not $changed) { continue }
        $key = $it.Key
        if ($it.Kind -eq 'sql') {
            $key = "SQL:$($it.Label)"
            if (-not $it.IsNew -and $it.Label -cne $it.OrigLabel) {
                # preimenovanje vlastitog tipa: naziv u parametrima svih pravila tog tipa; stari red se brise
                $v = $orGrid.ItemsSource
                foreach ($row in $v.Table.Select('')) {                          # 3.32.0: vlastiti naziv imaju pravila svih tipova
                    $tn = Get-ORepSqlTypeName ([string]$row['Parametri'])
                    if (-not $tn -or $tn.ToLower() -ne $it.OrigLabel.ToLower()) { continue }
                    $j = Set-ORepJsonTypeName ([string]$row['Parametri']) $it.Label
                    $jn = "@j$i" + "_$($row['Id'])"; $rn = "@r$i" + "_$($row['Id'])"          # ($pid je rezervisana promjenljiva PowerShella)
                    $prm[$jn] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = -1; Value = $j }; $prm[$rn] = [int]$row['Id']
                    [void]$sql.AppendLine("UPDATE dbo._Izvjestaji_Pravila SET acParametri = $jn, adTimeChg = GETDATE(), acUserChg = @usr WHERE anId = $rn;")
                    $renamed++
                }
                $prm["@o$i"] = (& $nv "SQL:$($it.OrigLabel)" 100)
                [void]$sql.AppendLine("DELETE FROM dbo._Izvjestaji_Tipovi WHERE acKljuc = @o$i;")
            }
        }
        # ugradjeni tip (3.32.0): uvijek pun red (naziv, ikonica, boja, obrisan); vlastiti: samo ono sto se razlikuje (NULL = osnova)
        if ($it.Kind -eq 'builtin') {
            $nName = $it.Label; $nIcon = [int]$it.Icon; $nColor = $it.Color.ToUpper(); $nHide = $(if ($it.Hidden) { 1 } else { 0 })
        } else {
            $nName = $null; $nHide = $null
            $nIcon = $null; if ([int]$it.Icon -ne [int]$it.DefIcon) { $nIcon = [int]$it.Icon }
            $nColor = $null; if ($it.Color.ToUpper() -ne $it.DefColor.ToUpper()) { $nColor = $it.Color.ToUpper() }
        }
        $prm["@k$i"] = (& $nv $key 100)
        $prm["@n$i"] = (& $nv $nName 60)
        $prm["@i$i"] = @{ Type = [System.Data.SqlDbType]::Int; Value = $nIcon }
        $prm["@c$i"] = (New-OVarchar $nColor 9)
        $setH = ''; $colH = ''; $valH = ''
        if ($hide) { $prm["@h$i"] = @{ Type = [System.Data.SqlDbType]::Bit; Value = $nHide }; $setH = ", anSkriven = @h$i"; $colH = ', anSkriven'; $valH = ", @h$i" }
        [void]$sql.AppendLine("UPDATE dbo._Izvjestaji_Tipovi SET acNaziv = @n$i, anIkona = @i$i, acBoja = @c$i$setH, adTimeChg = GETDATE(), acUserChg = @usr WHERE acKljuc = @k$i;")
        [void]$sql.AppendLine("IF @@ROWCOUNT = 0 INSERT INTO dbo._Izvjestaji_Tipovi (acKljuc, acNaziv, anIkona, acBoja$colH, acUserChg) VALUES (@k$i, @n$i, @i$i, @c$i$valH, @usr);")
        [void]$log.Add("$key -> '$($it.Label)' ikona $('{0:X4}' -f [int]$it.Icon) boja $($it.Color)$(if ($it.Hidden) { ' (obrisan)' })")
    }
    if ($log.Count -eq 0) { $t.Win.Close(); return }
    try { Invoke-OSql $t.Conn $sql.ToString() $prm 'scalar' 60 }
    catch { Set-Msg $t.TyStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'; return }
    Write-AuditLog ("OPER    [$($t.Conn.Server) / $($t.Conn.Database)]  Izvjestaji: tipovi izvjestaja: " + ($log -join ' ; ') + $(if ($renamed) { " | preimenovano u pravilima: $renamed" } else { '' }))
    $t.Saved = $true
    $t.Win.Close()
}

$orBtnTypes = $oWin.FindName('BtnRepTypes'); $orBtnPreview = $oWin.FindName('BtnRepPreview')
$orBtnTypes.Add_Click({ Show-ORepTypes })
$orBtnSectors = $oWin.FindName('BtnRepSectors')                                 # 3.68.0
$orBtnSectors.Add_Click({ Show-ORepSectors $oWin })
$orBtnPreview.Add_Click({ Invoke-ORepPreviewSel })

# ---------- Navigacija, pretraga, izvoz, precice ----------
function Select-OPage([int]$i) {
    if ($i -lt 0 -or $i -ge $oPages.Count) { return }
    if ($oNav.SelectedIndex -ne $i) { $oNav.SelectedIndex = $i; return }      # SelectionChanged poziva ovu funkciju ponovo
    for ($k = 0; $k -lt $oPages.Count; $k++) { Show-Visible $oPages[$k] ($k -eq $i) }
    Invoke-FadeIn $oPages[$i] 180
    if ($OPageKeys[$i] -eq 'R' -and -not $state.ORepLoaded) { Invoke-Later $oWin { if (-not $state.ORepLoaded) { Update-ORep } } }
    if ($OPageKeys[$i] -eq 'C' -and $null -eq $state.Prc.Wh) { Invoke-Later $oWin { Initialize-OPriceWh $null } }
    if ($OPageKeys[$i] -eq 'L' -and -not $state.OLog.Inited) { Invoke-Later $oWin { Initialize-OLog } }        # 3.55.0: spisak korisnika
}
function Invoke-OSearch {
    switch (Get-OPageKey) {
        'W' { Update-OWeb; return }
        'A' { Update-OArt; return }
        'P' { Update-OPic; return }
        'D' { Update-ODoc; return }
        'O' { Update-OOrd; return }
        'R' { Update-ORep; return }
        'C' { Invoke-AkcSearch; return }
        'L' { Update-OLog; return }
    }
}
function Invoke-OExport {
    switch (Get-OPageKey) {
        'W' { Invoke-ExportGrid $owGrid 'Webshop' $owStatus $oWin $state.OWConn; return }
        'A' { Invoke-ExportGrid $oaGrid 'Artikli' $oaStatus $oWin $state.OAConn; return }
        'P' { Invoke-ExportGrid $oiGrid 'Slike' $oiStatus $oWin $state.OPConn; return }
        'D' { Invoke-ExportGrid $odGrid 'Dokumenti' $odStatus $oWin $state.ODConn; return }
        'O' { Invoke-ExportGrid $ooGrid 'Narudzbenice' $ooStatus $oWin $state.OOConn; return }
        'C' { if ($state.Akc.View -eq 'C') { Invoke-ExportGrid $ocGrid 'Cijene i akcije' $ocStatus $oWin $state.Prc.Conn } else { Invoke-ExportGrid $akGridDoc 'Akcije - dokumenti' $ocStatus $oWin $state.Akc.Conn }; return }
        'R' { Invoke-ExportGrid $orGrid 'Izvjestaji' $orStatus $oWin $state.ORConn; return }
        'L' { Invoke-ExportGrid $olGrid 'Logovi Pantheona' $olStatus $oWin $state.OLConn; return }
    }
}
function Invoke-OExportPdf {
    switch (Get-OPageKey) {
        'W' { Export-GridPdf $owGrid 'Webshop' $owStatus $oWin; return }
        'A' { Export-GridPdf $oaGrid 'Artikli' $oaStatus $oWin; return }
        'P' { Export-GridPdf $oiGrid 'Slike' $oiStatus $oWin; return }
        'D' { Export-GridPdf $odGrid 'Dokumenti' $odStatus $oWin; return }
        'O' { Export-GridPdf $ooGrid 'Narudžbenice' $ooStatus $oWin; return }
        'C' { if ($state.Akc.View -eq 'C') { Export-GridPdf $ocGrid 'Cijene i akcije' $ocStatus $oWin } else { Export-GridPdf $akGridDoc 'Akcije - dokumenti' $ocStatus $oWin }; return }
        'R' { Export-GridPdf $orGrid 'Izvještaji' $orStatus $oWin; return }
        'L' { Export-GridPdf $olGrid 'Logovi Pantheona' $olStatus $oWin; return }
    }
}
function Invoke-OMail {
    switch (Get-OPageKey) {
        'W' { Send-GridEmail $owGrid 'Webshop' $owStatus $oWin $state.OWConn; return }
        'A' { Send-GridEmail $oaGrid 'Artikli' $oaStatus $oWin $state.OAConn; return }
        'P' { Send-GridEmail $oiGrid 'Slike' $oiStatus $oWin $state.OPConn; return }
        'D' { Send-GridEmail $odGrid 'Dokumenti' $odStatus $oWin $state.ODConn; return }
        'O' { Send-GridEmail $ooGrid 'Narudzbenice' $ooStatus $oWin $state.OOConn; return }
        'C' { if ($state.Akc.View -eq 'C') { Send-GridEmail $ocGrid 'Cijene i akcije' $ocStatus $oWin $state.Prc.Conn } else { Send-GridEmail $akGridDoc 'Akcije - dokumenti' $ocStatus $oWin $state.Akc.Conn }; return }
        'R' { Send-GridEmail $orGrid 'Izvjestaji' $orStatus $oWin $state.ORConn; return }
        'L' { Send-GridEmail $olGrid 'Logovi Pantheona' $olStatus $oWin $state.OLConn; return }
    }
}
function Get-OCurrentGrid {
    switch (Get-OPageKey) {
        'W' { return @{ Grid = $owGrid; Refresh = { Update-OWebCount } } }
        'A' { return @{ Grid = $oaGrid; Refresh = { Update-OArtCount } } }
        'P' { return @{ Grid = $oiGrid; Refresh = { Update-OPicCount } } }
        'D' { return @{ Grid = $odGrid; Refresh = { Update-ODocCount } } }
        'O' { return @{ Grid = $ooGrid; Refresh = { Update-OOrdCount } } }
        'C' {
            if ($state.Akc.View -eq 'C') { return @{ Grid = $ocGrid; Refresh = { Update-OPriceCount } } }
            if ($akGridItem.IsKeyboardFocusWithin) { return @{ Grid = $akGridItem; Refresh = { Update-AkcItemsHeader } } }
            return @{ Grid = $akGridDoc; Refresh = { Update-AkcDocCount } }
        }
        'R' { return @{ Grid = $orGrid; Refresh = { Update-ORepCount } } }
    }
    return $null
}
function Clear-OFilters([int]$page) {
    # 3.45.0: i filteri u zaglavlju kolona tabele te stranice
    $cg = $(switch ($page) { 1 { $oaGrid } 2 { $odGrid } 3 { $ooGrid } default { $null } })
    if ($null -ne $cg) { Clear-CerColFilters $cg }
    switch ($page) {
        1 { $oaSearch.Clear(); $oaClass.Clear(); $oaProd.Clear(); $oaBrand.Clear(); $oaIds.Clear()
            $oaCmbWeb.SelectedIndex = 0; $oaCmbStock.SelectedIndex = 0; $oaCmbAct.SelectedIndex = 0; $oaCmbLock.SelectedIndex = 0 }
        2 { $odKeys.Clear(); $odIdents.Clear(); $odBuyer.Clear(); $odIssuer.Clear(); $odCd.Clear()
            $odChkNoCd.IsChecked = $false; $odCmbGroup.SelectedIndex = 0; Clear-ODocTypes; $odClerk.Clear(); $odCmbTip.SelectedIndex = 0
            # period: zapamceni izbor (pri prvom pokretanju Ovaj mjesec); Opciono -> zadnjih 30 dana kao pocetak
            if ($null -eq $odCmbPeriod.SelectedItem -or [string]$odCmbPeriod.SelectedItem -eq $ODocPeriodAny) { $odCmbPeriod.SelectedItem = (Get-ODocPeriodSaved) }
            if ([string]$odCmbPeriod.SelectedItem -eq 'Opciono') { $odFrom.Text = (Get-Date).AddDays(-30).ToString('dd.MM.yyyy'); $odTo.Text = (Get-Date).ToString('dd.MM.yyyy') }
            Set-ODocPeriod }
        3 { $ooKeys.Clear(); $ooTypes.Clear(); $ooBuyer.Clear(); $ooWh.Clear(); $ooIdents.Clear()
            # 3.56.0: period kao u Dokumentima - zapamceni izbor (podrazumijevano Ova godina); Opciono -> od 1.1. tekuce godine
            if ($null -eq $ooCmbPeriod.SelectedItem -or [string]$ooCmbPeriod.SelectedItem -eq $ODocPeriodAny) { $ooCmbPeriod.SelectedItem = (Get-OOrdPeriodSaved) }
            if ([string]$ooCmbPeriod.SelectedItem -eq 'Opciono') { $ooFrom.Text = (New-Object DateTime ((Get-Date).Year), 1, 1).ToString('dd.MM.yyyy'); $ooTo.Text = (Get-Date).ToString('dd.MM.yyyy') }
            Set-OOrdPeriod }
    }
}

function Invoke-OShortcut($e) {
    if (Test-CerGsFocus) { return $false }                 # polje pretrage cijele aplikacije (3.36.0)
    if ($state.LoaderHold) { if ($e.Key -eq 'Escape') { $state.PicStop = $true }; return $true }   # niz izmjena u toku (Esc = prekini)
    if ($state.OSqlUserRun) { return $true }               # upit u toku: precice se ignorisu (pozadinsko ucitavanje pretrage ne smeta)
    $key  = $e.Key
    $ctrl = Test-CtrlDown
    $fe   = [System.Windows.Input.Keyboard]::FocusedElement
    if ($key -eq 'F5') { Invoke-OSearch; return $true }
    if ($ctrl -and $key -eq 'Return') { Invoke-OSearch; return $true }          # i iz polja za spisak ID-eva / brojeva
    if ($ctrl -and $key -eq 'E') { Invoke-OExport; return $true }
    if ((Get-OPageKey) -eq 'L') {                                                # 3.55.0 Logovi: Enter = detalji, Ctrl+F = pretraga
        if ($fe -eq $olSearch -and $key -eq 'Return') { if ($olGrid.Items.Count -gt 0) { $olGrid.SelectedIndex = 0; [void]$olGrid.Focus() }; return $true }
        if (Invoke-OLogShortcut $e) { return $true }
    }
    foreach ($n in 1..$oPages.Count) {
        if ($ctrl -and ($key -eq "D$n" -or $key -eq "NumPad$n")) { Select-OPage ($n - 1); return $true }
    }
    # Enter u jednorednom polju filtera = trazi (u poljima za spisak Enter je novi red)
    if ($key -eq 'Return' -and $fe -is [System.Windows.Controls.TextBox] -and -not $fe.AcceptsReturn) { Invoke-OSearch; return $true }
    if (Test-TextFocus) { return $false }
    $g = Get-OCurrentGrid
    if ($null -eq $g) { return $false }
    $pk = Get-OPageKey
    if ($key -eq 'Return' -and $pk -in @('W', 'A', 'P') -and $g.Grid.IsKeyboardFocusWithin -and
        $g.Grid.SelectedItem -is [System.Data.DataRowView]) {
        Show-OArticle ([string]$g.Grid.SelectedItem['Ident']) $pk
        return $true
    }
    if ($key -eq 'Return' -and $pk -eq 'R' -and $g.Grid.IsKeyboardFocusWithin -and $g.Grid.SelectedItem -is [System.Data.DataRowView]) {
        Show-ORepRule $g.Grid.SelectedItem
        return $true
    }
    if ($key -eq 'Return' -and $pk -in @('D', 'O') -and $g.Grid.IsKeyboardFocusWithin -and
        $g.Grid.SelectedItem -is [System.Data.DataRowView]) {
        Show-ODocument $pk ([string]$g.Grid.SelectedItem['Kljuc'])
        return $true
    }
    if ($ctrl -and $key -eq 'A') { Set-Busy $oWin $true; try { Set-OChecked $g.Grid $true } finally { Set-Busy $oWin $false }; & $g.Refresh; return $true }
    if ($ctrl -and $key -eq 'D') { Set-OChecked $g.Grid $false; & $g.Refresh; return $true }
    if ($key -eq 'Space' -and $g.Grid.IsKeyboardFocusWithin) {
        $item = $g.Grid.SelectedItem
        if ($item -is [System.Data.DataRowView]) { Set-Check $item (-not ([bool]$item['Oznaci'])); & $g.Refresh }
        return $true
    }
    return $false
}

# ---------- Eventi ----------
$oNav.Add_SelectionChanged({
    param($sender, $e)
    if (-not [object]::ReferenceEquals($e.OriginalSource, $oNav)) { return }
    Select-OPage $oNav.SelectedIndex
})
Set-CerExportButton $oWin $oBtnExport { Invoke-OExport } { Invoke-OExportPdf }
$oWin.FindName('BtnMailO').Add_Click({ Invoke-OMail })
$oBtnTheme.Add_Click({ Switch-AppTheme })
$oServer.Add_LostFocus({ $sServer.Text = $oServer.Text; Save-Config })
$oDb.Add_LostFocus({ $sDb.Text = $oDb.Text; Save-Config })

$owBtnLoad.Add_Click({ Update-OWeb })
$owBtnClear.Add_Click({ $owIds.Clear(); $owGrid.ItemsSource = $null; Update-OEmpty $owGrid; $owMiss.Text = ''; Update-OWebCount; Set-Msg $owStatus '' 'muted'; [void]$owIds.Focus() })
$owIds.Add_TextChanged({ Update-OWebIdsInfo })
$owBtnOn.Add_Click({ Invoke-OWebSet 'T' })
$owBtnOff.Add_Click({ Invoke-OWebSet 'F' })

$oaBtnFind.Add_Click({ Update-OArt })
$oaBtnClear.Add_Click({ Clear-OFilters 1 })
$oWin.FindName('CmbBrandOA').Add_DropDownOpened({ Update-OArtListVals })     # 3.49.0: brend / proizvodjac / dobavljac
$oaCmbOp.Add_SelectionChanged({ Update-OArtOpUi })
$oaBtnApply.Add_Click({ Invoke-OArtApply })

$odBtnFind.Add_Click({ Update-ODoc })
$odBtnClear.Add_Click({ Clear-OFilters 2 })
$odBtnPickCd.Add_Click({ Select-OCostDrv })
$odBtnPickBuyer.Add_Click({ Select-OBuyer $odNewBuyer $odStatus })
$odBtnSetCd.Add_Click({ Invoke-ODocSetCd })
$odBtnSetBuyer.Add_Click({ Invoke-ODocSetBuyer })
# dvoklik na artikal = prozor artikla (Artikli i Webshop)
$oaGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.ArtOpen = @([string]$row.Item['Ident'], 'A')
    Invoke-Later $oWin { Show-OArticle $state.ArtOpen[0] $state.ArtOpen[1] }
})
$owGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.ArtOpen = @([string]$row.Item['Ident'], 'W')
    Invoke-Later $oWin { Show-OArticle $state.ArtOpen[0] $state.ArtOpen[1] }
})

# dvoklik na racun = prozor sa stavkama (otvara se kad se klik zavrsi)
$odGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.DocOpen = @('D', [string]$row.Item['Kljuc'])
    Invoke-Later $oWin { Show-ODocument $state.DocOpen[0] $state.DocOpen[1] }
})

$ooBtnFind.Add_Click({ Update-OOrd })
$ooBtnClear.Add_Click({ Clear-OFilters 3 })
$ooBtnPickBuyer.Add_Click({ Select-OBuyer $ooNewBuyer $ooStatus })
$ooBtnSetBuyer.Add_Click({ Invoke-OOrdSetBuyer })
$ooGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.DocOpen = @('O', [string]$row.Item['Kljuc'])
    Invoke-Later $oWin { Show-ODocument $state.DocOpen[0] $state.DocOpen[1] }
})

# kvacice: klik / Ctrl+klik na red, glavna kvacica u zaglavlju
$owGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $owGrid $e) { Update-OWebCount } })
$oaGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $oaGrid $e) { Update-OArtCount } })
$odGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $odGrid $e) { Update-ODocCount } })
$ooGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $ooGrid $e) { Update-OOrdCount } })
$owMaster.Add_Click({ Set-OChecked $owGrid ((Get-OCheckedCount $owGrid) -ne (Get-ORowCount $owGrid)); Update-OWebCount })
$oaMaster.Add_Click({ Set-OChecked $oaGrid ((Get-OCheckedCount $oaGrid) -ne (Get-ORowCount $oaGrid)); Update-OArtCount })
$odMaster.Add_Click({ Set-OChecked $odGrid ((Get-OCheckedCount $odGrid) -ne (Get-ORowCount $odGrid)); Update-ODocCount })
$ooMaster.Add_Click({ Set-OChecked $ooGrid ((Get-OCheckedCount $ooGrid) -ne (Get-ORowCount $ooGrid)); Update-OOrdCount })

$oWin.Add_PreviewKeyDown({
    param($sender, $e)
    if (Invoke-OShortcut $e) { $e.Handled = $true }
})

$oWin.Add_Closing({
    param($sender, $e)
    $sServer.Text = $oServer.Text
    $sDb.Text     = $oDb.Text
    Save-Config
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $sender.Hide()
    Show-Home
})

# Pocetno stanje
$state.ODPopClosed = 0
Update-ODocTypeList -Reset
Clear-OFilters 2
Clear-OFilters 3
$oaCmbOp.SelectedIndex = 0
Update-OArtOpUi
$oNav.SelectedIndex = 0
Select-OPage 0
foreach ($g in @($owGrid, $oaGrid, $oiGrid, $odGrid, $ooGrid, $orGrid, $ocGrid, $akGridDoc, $akGridItem)) { Update-OEmpty $g }
# izbor kolona (desni klik na zaglavlje; Cijene i akcije i dugme Kolone). Artikli i Dokumenti imaju svoj izbor kolona.
[void](Enable-CerColumnChooser $oWin $owGrid 'Operacije.Webshop')
[void](Enable-CerColumnChooser $oWin $oiGrid 'Operacije.Slike')
[void](Enable-CerColumnChooser $oWin $ooGrid 'Operacije.Narudzbenice')
[void](Enable-CerColumnChooser $oWin $orGrid 'Operacije.Izvjestaji')
[void](Enable-CerColumnChooser $oWin $ocGrid 'Operacije.Cijene' $oWin.FindName('BtnColsOC') $null ([string[]]@($PrcCols | Where-Object { $_.Extra } | ForEach-Object { $_.Path })))
[void](Enable-CerColumnChooser $oWin $akGridDoc 'Operacije.AkcijeDokumenti' $oWin.FindName('BtnColsAK'))

# ---------- Plocica "Operacije" u Launcheru ----------
$mBtnOps.Add_Click({
    if (-not $Perm.Operacije) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    if (-not $oWin.IsVisible) {
        $oServer.Text = $sServer.Text    # isti server / baza kao u ostalim prozorima
        $oDb.Text     = $sDb.Text
    }
    Show-ToolWindow $oWin
})
