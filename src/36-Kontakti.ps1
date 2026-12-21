
# =====================================================================
#  KONTAKTI: kolege / korisnici (ime, mobilni, e-mail, odjeljenje, funkcija, paket, status), tabela dbo._CerIT_Kontakti
# =====================================================================
$kontaktiXaml = Get-CerText 'xaml\kontakti.xaml'
$kontaktXaml  = Get-CerText 'xaml\kontakt.xaml'
$KntStatuses  = [ordered]@{ 'Aktivan' = '#2E9D4F'; 'Ne radi' = '#E5484D'; 'Provjeriti' = '#D97706'; 'Ugasiti' = '#A855F7'; 'Slobodan broj' = '#3B82F6'; 'Penzija' = '#8A8F98' }   # boje bedzeva

# Broj: samo cifre; crnogorski mobilni (382 + 8 cifara) kao "+382 68 123 456"; 06x... -> +382 6x...
function Get-CerDigits([string]$s) { return ($s -replace '\D', '') }
function Format-CerPhone([string]$s) {
    $d = Get-CerDigits $s
    if (-not $d) { return $s.Trim() }
    if ($d.Length -eq 9 -and $d.StartsWith('0')) { $d = '382' + $d.Substring(1) }
    if ($d.Length -eq 8 -and $d.StartsWith('6')) { $d = '382' + $d }          # Excel je obrisao vodecu nulu (067... -> 67...)
    if ($d.StartsWith('00')) { $d = $d.Substring(2) }
    if ($d.Length -eq 11 -and $d.StartsWith('382')) { return ('+382 {0} {1} {2}' -f $d.Substring(3, 2), $d.Substring(5, 3), $d.Substring(8, 3)) }
    return $s.Trim()
}
# Status iz naziva u Excelu ("IME - NE RADI", "SLOBODNO"...): @{ Ime; Status; Napomena }
function Split-KntName([string]$name) {
    $n = ($name -replace '\s{2,}', ' ').Trim()
    $res = @{ Ime = $n; Status = 'Aktivan'; Napomena = '' }
    $note = ''
    $i = $n.LastIndexOf(' - ')
    if ($i -gt 0) {
        $suf = $n.Substring($i + 3).Trim()
        if ((ConvertTo-CerSearch $suf) -match 'ne radi|provjerit|proverit|ugasit|penzij|izbac') { $res.Ime = $n.Substring(0, $i).Trim(); $note = $suf }
    } elseif ((ConvertTo-CerSearch $n) -match '^(.*\S)\s+-\s*$') { $res.Ime = $Matches[1] }
    $all = ConvertTo-CerSearch ("$n")
    if ($all -match 'ugasit') { $res.Status = 'Ugasiti' }
    elseif ($all -match 'ne radi') { $res.Status = 'Ne radi' }
    elseif ($all -match 'provjerit|proverit') { $res.Status = 'Provjeriti' }
    elseif ($all -match 'penzij') { $res.Status = 'Penzija' }
    elseif ($all -match '^slobodno\b') { $res.Status = 'Slobodan broj' }
    if ($res.Ime -match '^(?i)slobodno$') { $res.Ime = 'Slobodan broj' }
    $res.Napomena = $note
    return $res
}
# ---------- uvoz iz Excela ----------
# Raspored (sablon: Opcije - Preuzmi sablon za uvoz): A ime i prezime, B mobilni broj, C e-mail, D funkcija, E odjeljenje,
# F paket, G status, H napomena. Ostale kolone se ne citaju. Preskacu se red zaglavlja, ALARM, AUTOTRACK, ????, redovi bez
# imena i redovi bez broja (zbirni redovi ispod tabele).
# Kolone C-H se citaju ako je zaglavlje kao u sablonu ili zaglavlja nema. Fajl sa drugacijim zaglavljem (npr. pregled
# potrosnje operatera: C = Pretplata, D = Naziv pretplate...) cita se samo iz A i B, da iznosi ne zavrse u funkciji i statusu.
# Status: vrijednost sa liste (velika / mala slova i kvacice svejedno); prazno = iz imena ("IME - NE RADI") ili Aktivan;
# nepoznata vrijednost = Provjeriti. Neispravan e-mail se izostavlja. Predugacke vrijednosti se skracuju na duzinu kolone u bazi.
$KntTplCols = @(
    @{ H = 'Ime i prezime'; W = 30; Max = 200; D = 'Obavezno. Npr. Marko Marković' },
    @{ H = 'Mobilni broj';  W = 18; Max = 50;  F = 'text'; D = 'Obavezno - ključ kontakta. Npr. 067 123 456 ili +382 67 123 456' },
    @{ H = 'E-mail';        W = 30; Max = 200; D = 'Npr. marko.markovic@firma.com' },
    @{ H = 'Funkcija';      W = 24; Max = 100; D = 'Npr. Komercijalista' },
    @{ H = 'Lokacija';      W = 22; Max = 100; D = 'Npr. Podgorica, Bar, magacin' },
    @{ H = 'Paket';         W = 20; Max = 100; D = 'Naziv pretplate' },
    @{ H = 'Status';        W = 16; Max = 40;  D = 'Sa liste: Aktivan, Ne radi, Provjeriti, Ugasiti, Slobodan broj, Penzija (prazno = Aktivan / bez promjene)' },
    @{ H = 'Napomena';      W = 44; Max = 0;   F = 'wrap'; D = 'Slobodan tekst' }
)
function Get-KntStatus([string]$s) {          # tekst iz Excela -> status sa liste ili $null
    $q = ConvertTo-CerSearch $s
    foreach ($k in $KntStatuses.Keys) { if ((ConvertTo-CerSearch $k) -eq $q) { return $k } }
    return $null
}
function Test-KntHeaderRow($row) { return ((Get-CerDigits (Get-CerCell $row 1)).Length -lt 6 -and (ConvertTo-CerSearch (Get-CerCell $row 0)) -match '^ime( i prezime)?\b') }
function Test-KntTemplateHeader($row) {       # zaglavlje C-H kao u sablonu (bar 3 od 6 kolona)
    $exp = @('e-?mail', 'funkcij', 'lokacij|odjeljenj|odeljenj', 'paket', 'status', 'napomen')     # E: Lokacija (ranije Odjeljenje)
    $hit = 0
    for ($i = 0; $i -lt $exp.Count; $i++) { if ((ConvertTo-CerSearch (Get-CerCell $row ($i + 2))) -match ('^(' + $exp[$i] + ')')) { $hit++ } }
    return ($hit -ge 3)
}
function ConvertFrom-KntRows($rows) {
    $res = @{ Items = (New-Object System.Collections.ArrayList); Full = $true; HeaderC = ''
              Skip = [ordered]@{ 'ALARM' = 0; 'AUTOTRACK' = 0; '????' = 0; 'bez imena' = 0; 'bez broja' = 0 }
              Fix  = [ordered]@{ 'nepoznat status (upisan Provjeriti)' = 0; 'neispravan e-mail (izostavljen)' = 0 } }
    foreach ($row in $rows) {
        if (Test-KntHeaderRow $row) { $res.Full = Test-KntTemplateHeader $row; $res.HeaderC = Get-CerCell $row 2; break }
        if ((Get-CerCell $row 0) -or (Get-CerCell $row 1)) { break }          # podaci bez zaglavlja
    }
    $mx = @($KntTplCols | ForEach-Object { [int]$_.Max })
    foreach ($row in $rows) {
        $name = Get-CerCell $row 0; $num = Get-CerDigits (Get-CerCell $row 1)
        if (-not $name -and -not $num) { continue }
        if (Test-KntHeaderRow $row) { continue }
        if ($num.Length -lt 6) { $res.Skip['bez broja']++; continue }
        if (-not $name) { $res.Skip['bez imena']++; continue }
        if ($name -match '^\s*\?+\s*$') { $res.Skip['????']++; continue }
        if ($name -match '^(?i)\s*alarm\b') { $res.Skip['ALARM']++; continue }
        if ($name -match '^(?i)\s*auto\s*track\b') { $res.Skip['AUTOTRACK']++; continue }
        $sp = Split-KntName $name
        $it = [ordered]@{ Ime = (Get-CerCut $sp.Ime $mx[0]); Mobilni = (Get-CerCut (Format-CerPhone $num) $mx[1]); Fiksni = ''; Email = ''; Odjeljenje = ''; Funkcija = ''
                          Paket = ''; Status = $sp.Status; Napomena = $sp.Napomena; _StatusSet = ($sp.Status -ne 'Aktivan') }
        if ($res.Full) {
            $mail = (Get-CerCell $row 2) -replace '^mailto:', ''
            if ($mail -and $mail -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { $res.Fix['neispravan e-mail (izostavljen)']++; $mail = '' }
            $it.Email = Get-CerCut $mail $mx[2]
            $it.Funkcija = Get-CerCut (Get-CerCell $row 3) $mx[3]
            $it.Odjeljenje = Get-CerCut (Get-CerCell $row 4) $mx[4]
            $it.Paket = Get-CerCut (Get-CerCell $row 5) $mx[5]
            $stTxt = Get-CerCell $row 6
            if ($stTxt) {
                $st = Get-KntStatus $stTxt
                if ($st) { $it.Status = $st } else { $it.Status = 'Provjeriti'; $res.Fix['nepoznat status (upisan Provjeriti)']++ }
                $it._StatusSet = $true
            }
            $it.Napomena = (@($sp.Napomena, (Get-CerCell $row 7)) | Where-Object { $_ }) -join '; '
        }
        [void]$res.Items.Add($it)
    }
    return $res
}

# ---------- sablon za uvoz (Opcije - Preuzmi sablon za uvoz) ----------
# List "Kontakti": zaglavlje A-H, kolona B kao tekst (Excel ne brise 0 i + u broju), padajuca lista statusa u koloni G,
# upozorenje za e-mail bez @ u koloni C. List "Uputstvo": sta ide u koju kolonu i pravila uvoza.
function Write-KntTemplateXlsx([string]$path) {
    $statusList = '"' + (@($KntStatuses.Keys) -join ',') + '"'
    $v = '<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="Status" error="Izaberi status sa liste." ' +
         'promptTitle="Status" prompt="Izaberi sa liste. Prazno = Aktivan (za novi kontakt) ili bez promjene (za postojeći)." sqref="G2:G5000"><formula1>' + (ConvertTo-XmlText $statusList) + '</formula1></dataValidation>' +
         '<dataValidation type="custom" errorStyle="warning" allowBlank="1" showErrorMessage="1" errorTitle="E-mail" ' +
         'error="Ovo ne liči na e-mail adresu - Cer IT je neće uvesti." sqref="C2:C5000"><formula1>' + (ConvertTo-XmlText 'ISNUMBER(SEARCH("@",C2))') + '</formula1></dataValidation>'
    Write-CerTemplateXlsx $path 'Kontakti' $KntTplCols $v 'Uvoz kontakata u Cer IT' 'Popuni list Kontakti (od 2. reda) i uvezi ga: Cer IT - Kontakti - Opcije (⋯) - Uvezi iz Excela.' @(
        '• Ključ je mobilni broj (kolona B): broj kojeg nema u Cer IT-u = novi kontakt; broj koji već postoji = dopuna tog kontakta.',
        '• Kod dopune popunjena ćelija zamjenjuje postojeći podatak, a prazna ćelija ne briše ništa.',
        '• Isti broj se nikad ne duplira; ako je u fajlu više puta, uzima se prvi red.',
        '• Prvi red lista Kontakti je zaglavlje i ne uvozi se; uvozi se prvi list u fajlu.',
        '• Preskaču se redovi bez imena ili broja, kao i ALARM, AUTOTRACK i ????.',
        '• Status mora biti sa liste; nepoznata vrijednost se upisuje kao Provjeriti. Neispravan e-mail se ne uvozi.',
        '• Izmjena postojećih kontakata: Opcije (⋯) - Izvoz u Excel daje isti raspored kolona - izmijeni i uvezi nazad.')
}
function Save-KntTemplate { Save-CerTemplate $ktWin $ktStatus 'Kontakti - šablon za uvoz.xlsx' 'Sačuvaj šablon za uvoz kontakata' { param($p) Write-KntTemplateXlsx $p } 'Popuni list Kontakti, pa Opcije (⋯) - Uvezi iz Excela.' }

# ---------- tabela (iz baze: dbo._CerIT_Kontakti) ----------
# Polja u aplikaciji i bazi zadrzavaju stare nazive: Fiksni (acFiksni) = Sektor, Odjeljenje (acOdjeljenje) = Lokacija
$KntFields = @('Ime', 'Mobilni', 'Fiksni', 'Email', 'Odjeljenje', 'Funkcija', 'Paket', 'Status', 'Napomena', 'Dodato', 'Izmijenjeno')
$sqlKntSelect = Get-CerText 'sql\KntSelect.sql'
$sqlKntSave   = (Get-CerText 'sql\KntSave.sql') + "`r`n" + $sqlKntSelect.TrimEnd() + "`r`nWHERE k.anId = @id;"
$sqlKntBulk   = Get-CerText 'sql\KntBulk.sql'
$KntBulkFields = @('Ime', 'Mobilni', 'Fiksni', 'Email', 'Odjeljenje', 'Funkcija', 'Paket', 'Status', 'Napomena')
function New-KntTable {
    $t = New-Object System.Data.DataTable
    [void]$t.Columns.Add('Id', [int])
    foreach ($c in $KntFields + @('Autor', 'IzmijenioKo', 'Boja', 'BojaBg', '_Trazi')) { [void]$t.Columns.Add($c, [string]) }
    [void]$t.Columns.Add('Ver', [long])
    return , $t       # zarez: prazna tabela se inace "razmota" u nista
}
function Set-KntRow($row, $it) {          # $it = red iz baze (KntSelect)
    $row['Id'] = [int]$it['Id']
    foreach ($c in $KntFields + @('Autor', 'IzmijenioKo')) { $row[$c] = [string]$it[$c] }
    $row['Ver'] = [long]$it['Ver']
    $s = [string]$it['Status']
    $row['Boja'] = $(if ($s -and $KntStatuses.Contains($s)) { $KntStatuses[$s] } else { '#8A8F98' })
    $row['BojaBg'] = Get-CerTint $row['Boja']
    $mob = Get-CerDigits ([string]$it['Mobilni'])
    $row['_Trazi'] = ConvertTo-CerSearch ((@($KntFields | Where-Object { $_ -notin @('Dodato', 'Izmijenjeno') } | ForEach-Object { [string]$it[$_] }) -join ' ') + ' ' + $mob + ' +' + $mob + ' ' + (Get-CerDigits ([string]$it['Fiksni'])) +
                                         (Get-CerPhoneKeys ([string]$it['Mobilni'])) + (Get-CerPhoneKeys ([string]$it['Fiksni'])))      # 3.46.0: svi zapisi broja
}
function Update-KntRowFromDb([int]$id, $dbRow) {
    $t = $state.Knt.Table
    $have = @($t.Select("Id = $id"))
    if ($null -eq $dbRow) { foreach ($r in $have) { $t.Rows.Remove($r) }; return }
    if ($have.Count) { Set-KntRow $have[0] $dbRow } else { $r = $t.NewRow(); Set-KntRow $r $dbRow; [void]$t.Rows.Add($r) }
}
function Test-KntReady {
    if ($state.Knt.Loaded) { return $true }
    Set-Msg $ktStatus "Tabela $($CerTables.Knt) nije dostupna - pokreni $CerSetupFile na serveru, pa F5." 'err'
    return $false
}
function Import-KntData([switch]$NoMigrate) {
    $k = $state.Knt
    $conn = Get-CerDbConn $ktStatus
    if (-not $conn) { return }
    $res = Read-CerTable $conn $CerTables.Knt $sqlKntSelect 'k.acIme, k.anId' $ktStatus
    if ($null -eq $res) { return }
    $t = New-KntTable
    if ($res.Exists) { foreach ($dr in $res.Rows.Rows) { $r = $t.NewRow(); Set-KntRow $r $dr; [void]$t.Rows.Add($r) } }
    $k.Table = $t; $k.Conn = $conn; $k.Loaded = $res.Exists
    $dv = $t.DefaultView; $dv.Sort = 'Ime ASC'
    $ktGrid.ItemsSource = $dv
    Update-KntCombos
    Update-KntFilter
    $ktWin.FindName('SubTitleKt').Text = "Baza: $($conn.Server) / $($conn.Database)  ·  $($CerTables.Knt)"
    if (-not $res.Exists) { Set-Msg $ktStatus "Tabela $($CerTables.Knt) ne postoji u bazi $($conn.Database). Pokreni $CerSetupFile na serveru (SSMS), pa F5." 'err'; return }
    if ($t.Rows.Count -eq 0 -and -not $NoMigrate) {
        $m = Invoke-CerMigrate $ktWin $ktStatus 'kontakti' 'kontakata' $conn $sqlKntBulk ($KntBulkFields + @('Dodato', 'Izmijenjeno'))
        if ($m -is [hashtable]) {
            Import-KntData -NoMigrate
            Set-Msg $ktStatus ("Preneseno u bazu: $($m.N) kontakata" + $(if ($m.Renum) { ' (sa novim brojevima)' }) + '.' +
                               $(if ($m.Arch) { ' Stari fajl je preimenovan u .preneseno.' } else { ' Stari fajl nije mogao biti preimenovan.' })) 'ok'
            return
        }
        if ($m) { return }
    }
    if ($t.Rows.Count -eq 0) { Set-Msg $ktStatus 'Još nema kontakata. Uvezi ih iz Excela (pregled potrošnje) ili dodaj novi kontakt (Ctrl+N).' 'muted' }
    else { Set-Msg $ktStatus "Učitano: $($t.Rows.Count) kontakata." 'muted' }
}
function Update-KntCombos {
    $k = $state.Knt
    $k.Busy = $true
    try {
        foreach ($cb in @(@($ktCmbSector, 'Fiksni', 'Svi sektori'), @($ktCmbDept, 'Odjeljenje', 'Sve lokacije'), @($ktCmbRole, 'Funkcija', 'Sve funkcije'))) {
            $sel = [string]$cb[0].SelectedItem
            $cb[0].Items.Clear(); [void]$cb[0].Items.Add($cb[2])
            foreach ($a in @($k.Table.Rows | ForEach-Object { [string]$_[$cb[1]] } | Where-Object { $_ } | Sort-Object -Unique)) { [void]$cb[0].Items.Add($a) }
            $cb[0].SelectedItem = $(if ($sel -and $cb[0].Items.Contains($sel)) { $sel } else { $cb[2] })
        }
    } finally { $k.Busy = $false }
}
function Update-KntFilter {
    $k = $state.Knt
    if ($null -eq $k.Table -or $k.Busy) { return }
    $sc = [string]$ktCmbSector.SelectedItem; $dp = [string]$ktCmbDept.SelectedItem; $fn = [string]$ktCmbRole.SelectedItem; $st = [string]$ktCmbStatus.SelectedItem
    $eq = [ordered]@{
        Fiksni     = $(if ($sc -and $sc -ne 'Svi sektori') { $sc } else { $null })          # Fiksni = Sektor
        Odjeljenje = $(if ($dp -and $dp -ne 'Sve lokacije') { $dp } else { $null })         # Odjeljenje = Lokacija
        Funkcija   = $(if ($fn -and $fn -ne 'Sve funkcije') { $fn } else { $null })
        Status     = $(if ($st -and $st -ne 'Svi statusi') { $st } else { $null })
    }
    try { Set-CerRowFilter $k.Table.DefaultView (Get-CerFilter $ktTxtSearch.Text $eq) } catch { Set-CerRowFilter $k.Table.DefaultView '' }
    $ktCount.Text = "Prikazano: $($k.Table.DefaultView.Count) od $($k.Table.Rows.Count)"
}
function Get-KntSelectedRows { return , @($ktGrid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row }) }

# ---------- dijalog ----------
function Show-KntDialog($row, [switch]$View) {
    if (-not (Test-KntReady)) { return }
    $w = New-WpfWindow $kontaktXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $ktWin)
    $d = @{ Win = $w; Ok = $false; View = $false }
    foreach ($n in @('DlgTitle', 'DlgName', 'DlgMobile', 'DlgMail', 'DlgSector', 'DlgDept', 'DlgRole', 'DlgPlan', 'DlgStatus', 'DlgNote', 'DlgInfo', 'DlgMsg', 'DlgSave', 'DlgCancel')) { $d[$n] = $w.FindName($n) }
    $state.KntDlg = $d
    foreach ($ml in @(@('DlgName', 200), @('DlgMobile', 50), @('DlgMail', 200), @('DlgDept', 100), @('DlgRole', 100), @('DlgPlan', 100))) { $d[$ml[0]].MaxLength = $ml[1] }
    foreach ($s in $KntStatuses.Keys) { [void]$d.DlgStatus.Items.Add($s) }
    # sektori: svi postojeci (abecedno); novi upisan sektor se poslije cuvanja pojavljuje u spisku (i u filteru)
    foreach ($s in @($state.Knt.Table.Rows | ForEach-Object { [string]$_['Fiksni'] } | Where-Object { $_ } | Sort-Object -Unique)) { [void]$d.DlgSector.Items.Add($s) }
    $map = [ordered]@{ DlgName = 'Ime'; DlgMobile = 'Mobilni'; DlgMail = 'Email'; DlgSector = 'Fiksni'; DlgDept = 'Odjeljenje'; DlgRole = 'Funkcija'; DlgPlan = 'Paket'; DlgNote = 'Napomena' }
    if ($row) {
        $d.DlgTitle.Text = [string]$row['Ime']
        foreach ($k in $map.Keys) { $d[$k].Text = [string]$row[$map[$k]] }
        $d.DlgStatus.SelectedItem = $(if ($KntStatuses.Contains([string]$row['Status'])) { [string]$row['Status'] } else { 'Aktivan' })
        $d.DlgInfo.Text = "Dodato: $($row['Dodato'])$(if ([string]$row['Autor']) { " ($($row['Autor']))" })    ·    Izmijenjeno: $($row['Izmijenjeno'])$(if ([string]$row['IzmijenioKo']) { " ($($row['IzmijenioKo']))" })"
    } else {
        $d.DlgTitle.Text = 'Novi kontakt'
        $d.DlgStatus.SelectedItem = 'Aktivan'
        $dp = [string]$ktCmbDept.SelectedItem; if ($dp -and $dp -ne 'Sve lokacije') { $d.DlgDept.Text = $dp }
        $sc = [string]$ktCmbSector.SelectedItem; if ($sc -and $sc -ne 'Svi sektori') { $d.DlgSector.Text = $sc }
        $fn = [string]$ktCmbRole.SelectedItem; if ($fn -and $fn -ne 'Sve funkcije') { $d.DlgRole.Text = $fn }
    }
    $d.DlgSave.Add_Click({
        $d = $state.KntDlg
        if ($d.View) { Set-KntDlgEdit $d $true; return }          # pregled -> izmjena
        if (-not $d.DlgName.Text.Trim()) { Set-Msg $d.DlgMsg 'Upiši ime i prezime.' 'err'; [void]$d.DlgName.Focus(); return }
        $m = $d.DlgMail.Text.Trim()
        if ($m -and $m -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Set-Msg $d.DlgMsg 'E-mail adresa nije ispravna.' 'err'; [void]$d.DlgMail.Focus(); return }
        $dig = Get-CerDigits $d.DlgMobile.Text
        if ($dig) {
            $me = $(if ($state.KntDlgRow) { [int]$state.KntDlgRow['Id'] } else { -1 })
            $twin = @($state.Knt.Table.Rows | Where-Object { [int]$_['Id'] -ne $me -and (Get-CerDigits ([string]$_['Mobilni'])) -eq (Get-CerDigits (Format-CerPhone $d.DlgMobile.Text)) })
            if ($twin.Count) { Set-Msg $d.DlgMsg "Taj broj već ima kontakt: $($twin[0]['Ime'])." 'err'; [void]$d.DlgMobile.Focus(); return }
        }
        $d.Ok = $true; $d.Win.DialogResult = $true
    })
    $state.KntDlgRow = $row
    $w.Add_PreviewKeyDown({
        param($sender, $e)
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
        if ($ctrl -and $e.Key -eq 'E' -and $state.KntDlg.View) { $e.Handled = $true; Set-KntDlgEdit $state.KntDlg $true; return }
        if ($ctrl -and ($e.Key -eq 'S' -or $e.Key -eq 'Return') -and -not $state.KntDlg.View) { $e.Handled = $true; $state.KntDlg.DlgSave.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
    })
    $w.Add_ContentRendered({ if ($state.KntDlg.View) { Set-KntDlgEdit $state.KntDlg $false } else { [void]$state.KntDlg.DlgName.Focus() } })
    $d.View = [bool]($View -and $row)
    [void]$w.ShowDialog()
    $state.KntDlg = $null; $state.KntDlgRow = $null
    if (-not $d.Ok) { return }
    $vals = [ordered]@{}
    foreach ($c in $map.Keys) { $vals[$map[$c]] = ($d[$c].Text.Trim()) }
    $vals.Mobilni = Format-CerPhone $vals.Mobilni
    $vals.Status = [string]$d.DlgStatus.SelectedItem
    if ($vals.Fiksni) {                        # sektor: postojeci naziv ima prednost ("prodaja" = "Prodaja"), da se sektori ne dupliraju
        $q = ConvertTo-CerSearch $vals.Fiksni
        $ex = @($state.Knt.Table.Rows | ForEach-Object { [string]$_['Fiksni'] } | Where-Object { $_ -and (ConvertTo-CerSearch $_) -eq $q } | Select-Object -First 1)
        $vals.Fiksni = Get-CerCut $(if ($ex.Count) { $ex[0] } else { $vals.Fiksni }) 50
    }
    if ($row) { Save-KntItem ([int]$row['Id']) ([long]$row['Ver']) $vals } else { Save-KntItem $null $null $vals }
}
# Upis u bazu. Ako je kontakt u medjuvremenu izmijenjen na drugom racunaru - pitanje cija verzija ostaje.
function Save-KntItem($id, $ver, $vals) {
    $k = $state.Knt
    $prm = @{ '@id' = (New-CerIntP $id); '@ver' = (New-CerBigP $ver); '@ime' = (New-CerNText $vals.Ime 200); '@mobilni' = (New-CerNText $vals.Mobilni 50)
              '@fiksni' = (New-CerNText $vals.Fiksni 50); '@email' = (New-CerNText $vals.Email 200); '@odjeljenje' = (New-CerNText $vals.Odjeljenje 100)
              '@funkcija' = (New-CerNText $vals.Funkcija 100); '@paket' = (New-CerNText $vals.Paket 100); '@status' = (New-CerNText $vals.Status 40)
              '@napomena' = (New-CerNText $vals.Napomena -1); '@user' = (New-CerNText $WinUser 128) }
    $res = Invoke-CerSave $k.Conn $sqlKntSave $prm $ktStatus
    if ($null -eq $res) { return }
    if ($res.Rezultat -eq 4) {
        $drugi = [string]$state.ORes.Tables[0].Rows[0]['Drugi']
        Set-Msg $ktStatus "Nije sačuvano: broj $($vals.Mobilni) već ima kontakt $drugi (broj se ne može ponoviti). Učitavam trenutno stanje..." 'err'
        Import-KntData -NoMigrate
        Set-Msg $ktStatus "Nije sačuvano ($($vals.Ime)): broj $($vals.Mobilni) već ima kontakt $drugi - mobilni broj se ne može ponoviti." 'err'
        return
    }
    if ($res.Rezultat -eq 2) {
        $c = $res.Row
        if (Show-Confirm $ktWin 'Izmijenjeno u međuvremenu' ("Kontakt $($c['Ime']) je u međuvremenu izmijenio $($c['IzmijenioKo'])$(if ([string]$c['Izmijenjeno']) { " ($($c['Izmijenjeno']))" }).`r`n`r`n" +
                "Sačuvati tvoju verziju preko te izmjene?`r`n(Ne = ostaje verzija iz baze, tvoja izmjena se odbacuje.)") 'Sačuvaj moju' $false) {
            Save-KntItem $id ([long]$c['Ver']) $vals; return
        }
        Update-KntRowFromDb $id $c; Update-KntCombos; Update-KntFilter
        Set-Msg $ktStatus "Zadržana je verzija iz baze ($($c['Ime']))." 'muted'; return
    }
    if ($res.Rezultat -eq 3) {
        Update-KntRowFromDb $id $null; Update-KntCombos; Update-KntFilter
        Set-Msg $ktStatus "Kontakt $($vals.Ime) je u međuvremenu obrisan (drugi računar) - izmjena nije sačuvana." 'err'; return
    }
    $nid = [int]$res.Id
    Update-KntRowFromDb $nid $res.Row
    Update-KntCombos; Update-KntFilter
    $ktGrid.SelectedItem = @($k.Table.DefaultView | Where-Object { [int]$_['Id'] -eq $nid })[0]
    if ($ktGrid.SelectedItem) { $ktGrid.ScrollIntoView($ktGrid.SelectedItem) }
    Set-Msg $ktStatus "Sačuvano: $($vals.Ime)." 'ok'
}
function Remove-KntSelected {
    if (-not (Test-KntReady)) { return }
    $rows = Get-KntSelectedRows
    if ($rows.Count -eq 0) { Set-Msg $ktStatus 'Označi kontakt(e) za brisanje.' 'err'; return }
    $lines = @($rows | ForEach-Object { "$($_['Ime'])  $($_['Mobilni'])" })
    if (-not (Show-Confirm $ktWin 'Obriši' ("Obrisati $($rows.Count) kontakata iz baze?`r`n`r`n" + (Format-OList $lines 12) + "`r`n`r`nBrisanje se ne može poništiti.") 'Obriši' $true)) { return }
    $ids = @($rows | ForEach-Object { [int]$_['Id'] })
    $n = Remove-CerRows $state.Knt.Conn $CerTables.Knt $ids $ktStatus
    if ($n -lt 0) { return }
    foreach ($id in $ids) { Update-KntRowFromDb $id $null }
    Update-KntCombos; Update-KntFilter
    Set-Msg $ktStatus ("Obrisano: $n" + $(if ($n -lt $ids.Count) { " (ostali su već bili obrisani na drugom računaru)" }) + '.') 'ok'
}
function Copy-KntNumbers {
    $rows = Get-KntSelectedRows
    $nums = @($rows | ForEach-Object { [string]$_['Mobilni'] } | Where-Object { $_ })
    if ($nums.Count -eq 0) { Set-Msg $ktStatus 'Označi kontakt(e) sa brojem.' 'err'; return }
    try { [System.Windows.Clipboard]::SetText(($nums -join "`r`n")); Set-Msg $ktStatus "Kopirano: $($nums -join ', ')" 'ok' }
    catch { Set-Msg $ktStatus ('Međuspremnik nije dostupan: ' + $_.Exception.Message) 'err' }
}
# Izvoz: isti raspored kao sablon (A-H), pa se izvezeni fajl moze izmijeniti i uvesti nazad; poslije H: fiksni, datumi
$KntExportHead = @('Ime i prezime', 'Mobilni broj', 'E-mail', 'Funkcija', 'Lokacija', 'Paket', 'Status', 'Napomena', 'Sektor', 'Dodato', 'Izmijenjeno')
function Get-KntExportRows {
    $rows = New-Object System.Collections.ArrayList
    foreach ($v in $state.Knt.Table.DefaultView) {
        [void]$rows.Add(@([string]$v['Ime'], [string]$v['Mobilni'], [string]$v['Email'], [string]$v['Funkcija'], [string]$v['Odjeljenje'], [string]$v['Paket'],
                          [string]$v['Status'], [string]$v['Napomena'], [string]$v['Fiksni'], [string]$v['Dodato'], [string]$v['Izmijenjeno']))
    }
    return , $rows
}
function Export-KntXlsx([string]$outPath = '') { Export-CerXlsx $ktWin ("Kontakti_{0:yyyyMMdd}.xlsx" -f (Get-Date)) 'Kontakti' $KntExportHead (Get-KntExportRows) $ktStatus $outPath }
function Export-KntPdf([string]$outPath = '') {
    $opt = $null
    $rows = @((Get-KntExportRows) | ForEach-Object { , @($_[0], $_[1], $_[2], $_[3], $_[4], $_[6], $_[7]) })
    if (-not $outPath) { $opt = Show-PdfOptions $ktWin 'Kontakti' $rows.Count 7; if ($null -eq $opt) { return } }
    Export-CerPdf $ktWin ("Kontakti_{0:yyyyMMdd}.pdf" -f (Get-Date)) $(if ($opt) { $opt.Title } else { 'Kontakti' }) ("Prikazano $($rows.Count) od $($state.Knt.Table.Rows.Count)" + $(if ($ktTxtSearch.Text) { "  ·  pretraga: $($ktTxtSearch.Text)" })) @('Ime i prezime', 'Mobilni', 'E-mail', 'Funkcija', 'Lokacija', 'Status', 'Napomena') $rows @(1.7, 1.2, 1.8, 1.3, 1.3, 0.9, 1.8) $ktStatus $outPath $opt
}
# E-mail kontaktima (podrazumijevani program za e-mail, mailto). Predugacak spisak adresa ide u medjuspremnik.
function Send-KntMailTo([string[]]$mails, [string]$what) {
    if ($mails.Count -eq 0) { Set-Msg $ktStatus "$what nemaju e-mail adresu." 'err'; return }
    if ((($mails -join ';').Length) -gt 1700) {
        try { [System.Windows.Clipboard]::SetText(($mails -join '; ')) } catch { }
        if ((Send-CerMail @() '' '' $ktStatus) -ne 'err') { Set-Msg $ktStatus "Adresa je previše za jedan link ($($mails.Count)) - sve su u međuspremniku: zalijepi ih u polje Za (ili Bcc) sa Ctrl+V." 'ok' }
        return
    }
    if ((Send-CerMail $mails '' '' $ktStatus) -ne 'err') { Set-Msg $ktStatus "Nova poruka za $($mails.Count) $(if ($mails.Count -eq 1) { 'adresu' } else { 'adresa' }): $($mails -join ', ')" 'ok' }
}
function Send-KntMail {                       # oznaceni redovi (desni klik)
    $rows = Get-KntSelectedRows               # dodjela: lista se ne smije slati direktno u pipeline (bio bi jedan element)
    Send-KntMailTo @($rows | ForEach-Object { ([string]$_['Email']).Trim() } | Where-Object { $_ } | Select-Object -Unique) 'Označeni kontakti'
}
function Send-KntMailShown {                  # svi prikazani redovi (Opcije)
    Send-KntMailTo @($state.Knt.Table.DefaultView | ForEach-Object { ([string]$_['Email']).Trim() } | Where-Object { $_ } | Select-Object -Unique) 'Prikazani kontakti'
}
# Spisak prikazanih kontakata (Excel ili PDF) - standardni prozor "Posalji na e-mail" (salje server; prilog se pravi pri slanju)
function Send-KntListMail([string]$kind) {
    if (-not (Test-KntReady)) { return }
    $n = $state.Knt.Table.DefaultView.Count
    if ($n -eq 0) { Set-Msg $ktStatus 'Nema prikazanih kontakata za slanje.' 'err'; return }
    $flt = @(@($ktCmbSector, $ktCmbDept, $ktCmbRole, $ktCmbStatus) | ForEach-Object { [string]$_.SelectedItem } | Where-Object { $_ -and $_ -notmatch '^(Svi|Sve) ' })
    if ($ktTxtSearch.Text.Trim()) { $flt += "pretraga: $($ktTxtSearch.Text.Trim())" }
    $make = $(if ($kind -eq 'pdf') { { param($path, $m) Export-KntPdf $path; if (-not $state.LastExport) { throw 'PDF nije napravljen.' } } }
              else { { param($path, $m) Write-Xlsx $path 'Kontakti' $KntExportHead (Get-KntExportRows) } })
    Show-MailDialog @{ Title = 'Kontakti'; Head = 'Pošalji spisak kontakata na e-mail'; Conn = $state.Knt.Conn; Owner = $ktWin; Status = $ktStatus; Ext = $kind; Make = $make
                       Info = "Prikazani kontakti: $n$(if ($flt.Count) { " ($($flt -join ', '))" }), kao $(if ($kind -eq 'pdf') { 'PDF' } else { 'Excel (isti raspored kao šablon za uvoz)' })."
                       Body = "U prilogu je spisak kontakata ($n)." }
}
# Dijalog: pregled (Otvori - polja samo za citanje, dugme Izmijeni) ili izmjena
function Set-KntDlgEdit($d, [bool]$edit) {
    foreach ($n in @('DlgName', 'DlgMobile', 'DlgMail', 'DlgDept', 'DlgRole', 'DlgPlan', 'DlgNote')) { $d[$n].IsReadOnly = -not $edit }
    $d.DlgStatus.IsEnabled = $edit; $d.DlgSector.IsEnabled = $edit
    $d.View = -not $edit
    $d.DlgSave.Content = $(if ($edit) { 'Sačuvaj' } else { 'Izmijeni' })
    $d.DlgSave.ToolTip = $(if ($edit) { 'Ctrl+S' } else { 'Pređi na izmjenu (Ctrl+E)' })
    $d.DlgCancel.Content = $(if ($edit) { 'Otkaži' } else { 'Zatvori' })
    if ($edit) { Set-Msg $d.DlgMsg '' 'muted'; [void]$d.DlgName.Focus(); $d.DlgName.CaretIndex = $d.DlgName.Text.Length }
    else { Set-Msg $d.DlgMsg 'Pregled - za promjene klikni Izmijeni (Ctrl+E).' 'muted'; [void]$d.DlgSave.Focus() }
}
# Plan uvoza (prije upisa, za potvrdu). Kljuc je mobilni broj (samo cifre): broja nema = novi kontakt, broj postoji = dopuna
# (samo polja koja se razlikuju i koja su u Excelu popunjena). Payload = ono sto ide u bazu (KntImport.sql).
$KntLabels = [ordered]@{ Ime = 'ime'; Email = 'e-mail'; Funkcija = 'funkcija'; Odjeljenje = 'lokacija'; Paket = 'paket'; Status = 'status'; Napomena = 'napomena' }
$sqlKntImport = Get-CerText 'sql\KntImport.sql'
function Get-KntImportPlan($res, $table) {
    $plan = @{ New = (New-Object System.Collections.ArrayList); Upd = (New-Object System.Collections.ArrayList); Same = 0; DupFile = 0
               Payload = (New-Object System.Collections.ArrayList) }
    $have = @{}
    foreach ($r in $table.Rows) { $dg = Get-CerDigits ([string]$r['Mobilni']); if ($dg -and -not $have.ContainsKey($dg)) { $have[$dg] = $r } }
    $seen = @{}
    foreach ($it in $res.Items) {
        $dg = Get-CerDigits $it.Mobilni
        if ($seen.ContainsKey($dg)) { $plan.DupFile++; continue }
        $seen[$dg] = $true
        $p = [ordered]@{ Cifre = $dg; Mobilni = $it.Mobilni; Ime = ''; Email = ''; Funkcija = ''; Odjeljenje = ''; Paket = ''; Status = ''; Napomena = '' }
        if (-not $have.ContainsKey($dg)) {
            foreach ($f in $KntLabels.Keys) { $p[$f] = [string]$it[$f] }
            if (-not $it._StatusSet) { $p.Status = '' }          # baza upisuje Aktivan; ako je broj u medjuvremenu dodat, status se ne dira
            [void]$plan.New.Add($it); [void]$plan.Payload.Add($p); continue
        }
        if (-not $res.Full) { $plan.Same++; continue }           # samo A i B (drugaciji fajl): postojeci se ne mijenjaju
        $row = $have[$dg]
        $ch = New-Object System.Collections.ArrayList
        foreach ($f in $KntLabels.Keys) {
            if ($f -eq 'Status' -and -not $it._StatusSet) { continue }
            $v = [string]$it[$f]
            if ($v -and (ConvertTo-CerNl $v) -cne (ConvertTo-CerNl ([string]$row[$f]))) { $p[$f] = $v; [void]$ch.Add($KntLabels[$f]) }
        }
        if ($ch.Count) { [void]$plan.Upd.Add(@{ It = $it; Row = $row; Fields = @($ch) }); [void]$plan.Payload.Add($p) } else { $plan.Same++ }
    }
    return $plan
}
function Import-KntXlsx {
    if (-not (Test-KntReady)) { return }
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Excel (*.xlsx)|*.xlsx'
    if (-not $ofd.ShowDialog($ktWin)) { return }
    try { $x = Read-XlsxRows $ofd.FileName } catch { Set-Msg $ktStatus ('Excel se ne može pročitati: ' + $_.Exception.Message) 'err'; return }
    $res = ConvertFrom-KntRows $x.Rows
    $skip = (@($res.Skip.Keys | Where-Object { $res.Skip[$_] } | ForEach-Object { "$_ $($res.Skip[$_])" })) -join ', '
    $fix = (@($res.Fix.Keys | Where-Object { $res.Fix[$_] } | ForEach-Object { "$_ $($res.Fix[$_])" })) -join ', '
    $how = $(if ($res.Full) { 'kolone A-H' } else { "samo kolone A i B - zaglavlje kolona C-H ne odgovara šablonu$(if ($res.HeaderC) { " (C = '$($res.HeaderC)')" })" })
    if ($res.Items.Count -eq 0) { Set-Msg $ktStatus "U listu '$($x.Name)' nema kontakata (A = ime i prezime, B = mobilni broj).$(if ($skip) { " Preskočeno: $skip." })" 'err'; return }
    Import-KntData -NoMigrate                                     # svjeze stanje iz baze prije poredjenja
    if (-not $state.Knt.Loaded) { return }
    $k = $state.Knt
    $plan = Get-KntImportPlan $res $k.Table
    $sum = "  novih kontakata: $($plan.New.Count)`r`n  dopunjuje se postojećih (isti broj): $($plan.Upd.Count)`r`n  bez promjene: $($plan.Same)" +
           $(if ($plan.DupFile) { "`r`n  isti broj više puta u fajlu (uzet prvi red): $($plan.DupFile)" }) +
           $(if ($skip) { "`r`n  preskočeno: $skip" }) + $(if ($fix) { "`r`n  ispravljeno: $fix" })
    if ($plan.Payload.Count -eq 0) { Set-Msg $ktStatus ("Ništa novo u listu $($x.Name) ($how): " + ($sum -replace "`r`n\s*", '; ').Trim('; ')) 'muted'; return }
    $lines = @($plan.Upd | ForEach-Object { "$($_.Row['Ime']) ($($_.Row['Mobilni'])): $($_.Fields -join ', ')" })
    if (-not (Show-Confirm $ktWin 'Uvoz iz Excela' ("List $($x.Name) u '$([IO.Path]::GetFileName($ofd.FileName))' ($how):`r`n`r`n$sum" +
            $(if ($lines.Count) { "`r`n`r`nMijenja se:`r`n" + (Format-OList $lines 10) }) +
            "`r`n`r`nKljuč je mobilni broj - broj se ne duplira. Prazne ćelije u Excelu ne brišu postojeće podatke.") 'Uvezi' $false)) { return }
    $r = Invoke-CerImport $k.Conn $sqlKntImport $plan.Payload @('Cifre', 'Mobilni', 'Ime', 'Email', 'Funkcija', 'Odjeljenje', 'Paket', 'Status', 'Napomena') @{ '@azuriraj' = [int]$(if ($res.Full) { 1 } else { 0 }) } $ktStatus
    if ($null -eq $r) { return }
    Import-KntData -NoMigrate
    Set-Msg $ktStatus "Uvoz ($how): dodato $($r.Dodato), dopunjeno $($r.Izmijenjeno)$(if ($plan.Same) { "; bez promjene: $($plan.Same)" })$(if ($plan.DupFile) { "; ponovljen broj u fajlu: $($plan.DupFile)" })$(if ($skip) { "; preskočeno: $skip" })." 'ok'
}

# ---------- prozor ----------
$ktWin = New-WpfWindow $kontaktiXaml
Add-Chrome $ktWin
$ktBtnTheme = $ktWin.FindName('BtnThemeKt'); $ktBtnTheme.Add_Click({ Switch-AppTheme })
$ktGrid = $ktWin.FindName('GridKt'); $ktStatus = $ktWin.FindName('StatusKt'); $ktCount = $ktWin.FindName('CountKt')
$ktTxtSearch = $ktWin.FindName('TxtSearchKt'); $ktCmbDept = $ktWin.FindName('CmbDeptKt'); $ktCmbStatus = $ktWin.FindName('CmbStatusKt')
$ktCmbSector = $ktWin.FindName('CmbSectorKt'); $ktCmbRole = $ktWin.FindName('CmbRoleKt')
$state.Knt = @{ Conn = $null; Table = (New-KntTable); Loaded = $false; Busy = $false }
[void]$ktCmbStatus.Items.Add('Svi statusi'); foreach ($s in $KntStatuses.Keys) { [void]$ktCmbStatus.Items.Add($s) }; $ktCmbStatus.SelectedIndex = 0
[void]$ktCmbDept.Items.Add('Sve lokacije'); $ktCmbDept.SelectedIndex = 0
[void]$ktCmbSector.Items.Add('Svi sektori'); $ktCmbSector.SelectedIndex = 0
[void]$ktCmbRole.Items.Add('Sve funkcije'); $ktCmbRole.SelectedIndex = 0
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Ime' 'Ime i prezime' 1.6))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Mobilni' 'Mobilni' 1.0))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Fiksni' 'Sektor' 0.9))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Email' 'E-mail' 1.3))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Odjeljenje' 'Lokacija' 1.1))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Funkcija' 'Funkcija' 1.0))
[void]$ktGrid.Columns.Add((New-CerBadgeColumn $ktWin 'Status' 'Status' 'Boja' 'BojaBg' 0.85))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Paket' 'Paket' 1.2))
[void]$ktGrid.Columns.Add((New-CerColumn $ktWin 'Napomena' 'Napomena' 1.2 $true))
$state.KntCols = Enable-CerColumnChooser $ktWin $ktGrid 'Kontakti'
Add-OClearButton $ktTxtSearch $ktWin
$ktTxtSearch.Add_TextChanged({ Update-KntFilter })
foreach ($c in @($ktCmbSector, $ktCmbDept, $ktCmbRole, $ktCmbStatus)) { $c.Add_SelectionChanged({ Update-KntFilter }) }
$ktWin.FindName('BtnClearKt').Add_Click({ $state.Knt.Busy = $true; $ktTxtSearch.Text = ''; $ktCmbSector.SelectedIndex = 0; $ktCmbDept.SelectedIndex = 0; $ktCmbRole.SelectedIndex = 0; $ktCmbStatus.SelectedIndex = 0; $state.Knt.Busy = $false; Update-KntFilter })
$ktWin.FindName('BtnNewKt').Add_Click({ Show-KntDialog $null })
$ktWin.FindName('BtnEditKt').Add_Click({ $r = Get-KntSelectedRows; if ($r.Count) { Show-KntDialog $r[0] } else { Set-Msg $ktStatus 'Označi kontakt za izmjenu.' 'err' } })
$ktWin.FindName('BtnDelKt').Add_Click({ Remove-KntSelected })
$ktWin.FindName('BtnCopyKt').Add_Click({ Copy-KntNumbers })
# ---------- meniji: Opcije (⋯) i desni klik na red ----------
$ktPopMore = $ktWin.FindName('PopMoreKt'); $ktMnuMore = $ktWin.FindName('MnuMoreKt')
Initialize-CerMenu $ktPopMore $ktWin.FindName('BtnMoreKt')
Add-CerMenuHeader $ktMnuMore 'Uvoz kontakata'
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE896) 'Preuzmi šablon za uvoz' 'Excel sa kolonama A–H i listom statusa' '' { Save-KntTemplate })
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE8B5) 'Uvezi iz Excela...' 'Ključ je mobilni broj: novi se dodaju, postojeći dopunjuju' '' { Import-KntXlsx })
Add-CerMenuSep $ktMnuMore
Add-CerMenuHeader $ktMnuMore 'Izvoz (prikazani redovi)'
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE9F9) 'Izvoz u Excel' 'Isti raspored kao šablon - može se izmijeniti i uvesti nazad' '' { Export-KntXlsx })
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xEA90) 'Izvoz u PDF...' 'Izaberi oblik ispisa (uspravno, položeno...)' '' { Export-KntPdf })
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE8FD) 'Kolone...' 'Koje kolone tabela prikazuje (i desni klik na zaglavlje)' '' { Show-CerColumnChooser $state.KntCols $ktWin.FindName('BtnMoreKt') })
Add-CerMenuSep $ktMnuMore
Add-CerMenuHeader $ktMnuMore 'Pošalji na e-mail (prikazani redovi)'
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE715) 'Pošalji e-mail prikazanim kontaktima' 'Nova poruka u tvom programu za e-mail' '' { Send-KntMailShown })
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE723) 'Pošalji spisak kao Excel' 'Primaoci iz Kontakata, CC i BCC; šalje server' '' { Send-KntListMail 'xlsx' })
[void](Add-CerMenuItem $ktWin $ktPopMore $ktMnuMore ([string][char]0xE723) 'Pošalji spisak kao PDF' 'Primaoci iz Kontakata, CC i BCC; šalje server' '' { Send-KntListMail 'pdf' })
$ktPopCtx = $ktWin.FindName('PopCtxKt'); $ktMnuCtx = $ktWin.FindName('MnuCtxKt')
$state.KntCtx = @{
    Open = (Add-CerMenuItem $ktWin $ktPopCtx $ktMnuCtx ([string][char]0xE8A7) 'Otvori' '' '' { $r = Get-KntSelectedRows; if ($r.Count) { Show-KntDialog $r[0] -View } })
    Edit = (Add-CerMenuItem $ktWin $ktPopCtx $ktMnuCtx ([string][char]0xE70F) 'Izmijeni' '' 'Enter' { $r = Get-KntSelectedRows; if ($r.Count) { Show-KntDialog $r[0] } })
    Copy = (Add-CerMenuItem $ktWin $ktPopCtx $ktMnuCtx ([string][char]0xE8C8) 'Kopiraj broj' '' 'Ctrl+Shift+C' { Copy-KntNumbers })
    Mail = (Add-CerMenuItem $ktWin $ktPopCtx $ktMnuCtx ([string][char]0xE715) 'Pošalji e-mail' '' '' { Send-KntMail })
}
Initialize-CerGridMenu $ktGrid $ktPopCtx {
    $rows = Get-KntSelectedRows; $c = $state.KntCtx
    Set-CerMenuItemState $c.Open ($rows.Count -ge 1) ''
    Set-CerMenuItemState $c.Edit ($rows.Count -ge 1) ''
    Set-CerMenuItemState $c.Copy (@($rows | Where-Object { [string]$_['Mobilni'] }).Count -gt 0) 'Označeni kontakti nemaju mobilni broj.'
    Set-CerMenuItemState $c.Mail (@($rows | Where-Object { [string]$_['Email'] }).Count -gt 0) 'Označeni kontakti nemaju e-mail adresu.'
}
$ktWin.FindName('BtnReloadKt').Add_Click({ Import-KntData })
$ktGrid.Add_MouseDoubleClick({ param($s, $e) $r = Get-KntSelectedRows; if ($r.Count -and $e.OriginalSource -isnot [System.Windows.Controls.Primitives.Thumb]) { Show-KntDialog $r[0] } })
$ktWin.Add_PreviewKeyDown({
    param($s, $e)
    $mods = [System.Windows.Input.Keyboard]::Modifiers
    $ctrl = ($mods -band [System.Windows.Input.ModifierKeys]::Control); $shift = ($mods -band [System.Windows.Input.ModifierKeys]::Shift)
    if ($ctrl -and $e.Key -eq 'N') { $e.Handled = $true; Show-KntDialog $null; return }
    if ($ctrl -and $e.Key -eq 'F') { $e.Handled = $true; [void]$ktTxtSearch.Focus(); $ktTxtSearch.SelectAll(); return }
    if ($ctrl -and $shift -and $e.Key -eq 'C') { $e.Handled = $true; Copy-KntNumbers; return }
    if ($e.Key -eq 'F5') { $e.Handled = $true; Import-KntData; return }
    if ($e.Key -eq 'Escape' -and $ktTxtSearch.IsKeyboardFocusWithin -and $ktTxtSearch.Text) { $e.Handled = $true; $ktTxtSearch.Text = ''; return }
    if ($ktGrid.IsKeyboardFocusWithin) {
        if ($e.Key -eq 'Return' -or $e.Key -eq 'F2') { $e.Handled = $true; $r = Get-KntSelectedRows; if ($r.Count) { Show-KntDialog $r[0] }; return }
        if ($e.Key -eq 'Delete') { $e.Handled = $true; Remove-KntSelected; return }
    }
})
$ktWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $sender.Hide()
    Show-Home
})

# ---------- Plocica u Launcheru: otvara modul (pri svakom otvaranju podaci se citaju iz baze) ----------
$mBtnKnt.Add_Click({
    if (-not $AnyPerm) { return }
    $first = -not $ktWin.IsVisible
    Show-ToolWindow $ktWin
    if ($first) { Import-KntData }
})
