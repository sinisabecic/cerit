
# =====================================================================
#  KARTICA "AUTOMATSKA ODJAVA (PANTHEON)"  (tPA_UserSetting, nivo M = racunar, stavka Autologoff)
# =====================================================================
# Pantheon sam odjavljuje korisnika poslije zadatog broja minuta bez misa i tastature (Administratorska
# konzola -> Podesavanja -> Preduzece -> Automatska odjava). Vrijednost je po racunaru i cuva se u bazi:
# tPA_UserSetting, acType = 'M', acUserId = Pantheonov naziv racunara (npr. MARKOPC1), acKey = 'Program',
# u XML-u axData kao <Item Id="Autologoff">minuti</Item> (0 = iskljuceno).
# XAML ove kartice je u prozoru "Sesije i odjava" ($sessionsXaml, kartica TabAuto).

# Kartica je dio prozora "Sesije i odjava": isti prozor, isti server / baza i dugme Osvjezi
$aWin    = $sWin
$aServer = $sServer
$aDb     = $sDb
$aSearch      = $aWin.FindName('TxtSearchA')
$aXSearch     = $aWin.FindName('XSearchA')
$aCmbState    = $aWin.FindName('CmbStateA')
$aXState      = $aWin.FindName('XStateA')
$aBtnClearAll = $aWin.FindName('BtnClearAllA')
$aGrid        = $aWin.FindName('AlGrid')
$aCount       = $aWin.FindName('CountTextA')
$aMin         = $aWin.FindName('TxtMinA')
$aBtnSet      = $aWin.FindName('BtnSetA')
$aBtnOff      = $aWin.FindName('BtnOffA')
$aBtnNone     = $aWin.FindName('BtnNoneA')
$aStatus      = $aWin.FindName('StatusTextA')

$aMin.Text    = '30'
foreach ($it in @('Svi računari', 'Uključena', 'Isključena', 'Pantheon sada otvoren')) { [void]$aCmbState.Items.Add($it) }
$aCmbState.SelectedIndex = 0
$aXSearch.ToolTip = 'Očisti polje'
$aXState.ToolTip  = 'Očisti polje'
$aSearch.ToolTip  = 'Traži po nazivu računara i po zadnjem korisniku (login, ime i prezime).'
$aMin.ToolTip     = 'Broj minuta bez miša i tastature poslije kojeg Pantheon odjavljuje korisnika (1 - 1440). Enter = Postavi označenima.'
$aBtnSet.ToolTip  = 'Upiši ovaj broj minuta na označene računare (za sve: Ctrl+A ili kvačica u zaglavlju).'
$aBtnOff.ToolTip  = 'Isključi automatsku odjavu (0) na označenim računarima.'

# Upit 1 [READ] - racunari (nivo M u tPA_UserSetting) sa vrijednoscu Autologoff.
# Zadnji korisnik: zadnji zapis tog racunara u tPA_SysLog (zadnjih 90 dana).
# "Pantheon sada otvoren": sesija programa Pantheon u ovoj bazi sa tog racunara. Pantheon racunar imenuje kao
# host + broj Windows sesije (npr. MARKOPC -> MARKOPC1), pa se prihvata isti naziv ili naziv + cifre.
$sqlAlList = Get-CerText 'sql\AlList.sql'

# Upit 2 [UPDATE] - Autologoff = @val na oznacenim racunarima (__IDS__ = @id0, @id1, ... - vrijednosti nikad
# ne idu u tekst upita). Mijenja se SAMO stavka Autologoff u XML-u, ostala podesavanja racunara ostaju netaknuta:
#   1) stavka postoji -> zamijeni vrijednost, 2) stavka postoji, a prazna je -> upisi vrijednost,
#   3) stavke nema -> dodaj je. Svaki red ispunjava tacno jedan uslov. Bez eksplicitne transakcije.
$sqlAlUpdate = Get-CerText 'sql\AlUpdate.sql'

# ---------- Kolone ----------
$aMaster = New-Object System.Windows.Controls.CheckBox
$aMaster.IsThreeState = $true
$aMaster.IsChecked = $false
$aMaster.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
$aMaster.ToolTip = 'Označi / poništi sve prikazane računare'
$state.AMaster = $aMaster

$ccA = New-Object System.Windows.Controls.DataGridTemplateColumn
$ccA.Header = $aMaster
$ccA.CellTemplate = $aWin.FindResource('CheckCell')
$ccA.Width = New-Object System.Windows.Controls.DataGridLength(54)
$ccA.CanUserSort = $false
$ccA.CanUserResize = $false
$ccA.CanUserReorder = $false
$ccA.HeaderStyle = $aWin.FindResource('HdrCenter')
[void]$aGrid.Columns.Add($ccA)

$specA = @(
    @{ Path = 'Racunar';      Head = 'Računar';               W = 1.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'MinText';      Head = 'Automatska odjava';     W = 1.3; Cell = 'CellOn';     Hdr = 'HdrCenter'; Sort = 'Minuta' },
    @{ Path = 'OtvText';      Head = 'Pantheon sada';         W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'KorText';      Head = 'Zadnji korisnik';       W = 2.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'ZadnjeVidjen'; Head = 'Zadnje viđen';          W = 1.2; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
    @{ Path = 'Izmijenjeno';  Head = 'Podešavanje mijenjano'; W = 1.3; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' }
)
foreach ($sp in $specA) { [void]$aGrid.Columns.Add((New-TextColumn $sp $aWin)) }

# ---------- Oznacavanje (kvacice) ----------
function Get-AVisibleRows {
    $list = New-Object System.Collections.ArrayList
    if ($state.ATable) { foreach ($drv in $state.ATable.DefaultView) { [void]$list.Add($drv) } }
    return ,$list
}

function Get-ACheckedRows {
    $list = New-Object System.Collections.ArrayList
    foreach ($drv in (Get-AVisibleRows)) {
        if ($drv['Oznaci'] -eq $true) { [void]$list.Add($drv) }
    }
    return ,$list
}

function Get-AMasterState {        # 0 = nijedan, 1 = svi, 2 = neki
    $vis = Get-AVisibleRows
    if ($vis.Count -eq 0) { return 0 }
    $c = 0
    foreach ($d in $vis) { if ($d['Oznaci'] -eq $true) { $c++ } }
    if ($c -eq 0) { return 0 }
    if ($c -eq $vis.Count) { return 1 }
    return 2
}

function Update-ACounter {
    if ($state.ATable) {
        $shown   = $state.ATable.DefaultView.Count
        $total   = $state.ATable.Rows.Count
        $checked = (Get-ACheckedRows).Count
        $aCount.Text = "Prikazano: $shown / $total računara    |    Označeno: $checked"
    } else {
        $aCount.Text = ''
    }
    $st = Get-AMasterState
    if     ($st -eq 1) { $aMaster.IsChecked = $true }
    elseif ($st -eq 2) { $aMaster.IsChecked = $null }
    else               { $aMaster.IsChecked = $false }
}

# Klik na red: samo taj racunar ostaje oznacen (prethodne oznake se brisu, i one skrivene filterom)
function Select-AOnlyRow($drv) {
    foreach ($v in (Get-AVisibleRows)) {
        if (($v['Oznaci'] -eq $true) -and -not [object]::ReferenceEquals($v, $drv)) { Set-Check $v $false }
    }
    if ($state.ATable) { foreach ($r in $state.ATable.Rows) { if ($r['Oznaci'] -eq $true) { $r['Oznaci'] = $false } } }
    Set-Check $drv $true
    Update-ACounter
}

function Set-AVisibleChecked($value) {
    foreach ($drv in (Get-AVisibleRows)) { Set-Check $drv $value }
    Update-ACounter
}

function Clear-AChecked {
    if ($state.ATable) { foreach ($drv in $state.ATable.DefaultView) { Set-Check $drv $false } }
    if ($state.ATable) { foreach ($r in $state.ATable.Rows) { $r['Oznaci'] = $false } }
    Update-ACounter
}

# 0 -> "Isključena", 30 -> "30 min" (isto kao polje u Pantheonu)
function Get-AMinText($min) {
    if ([long]$min -le 0) { return 'Isključena' }
    return "$([long]$min) min"
}

function Get-ALoadedText {
    if (-not $state.ATable) { return '' }
    $rows = @($state.ATable.Rows)
    $on   = @($rows | Where-Object { [int]$_['Minuta'] -gt 0 }).Count
    $open = @($rows | Where-Object { $_['Otvoren'] -isnot [System.DBNull] }).Count
    return "Učitano računara: $($rows.Count)    |    uključena: $on    |    isključena: $($rows.Count - $on)    |    Pantheon sada otvoren: $open"
}

# ---------- Filteri ----------
function Update-AClearButtons {
    Show-Visible $aXSearch ([bool]$aSearch.Text)
    Show-Visible $aXState  ($aCmbState.SelectedIndex -gt 0)
}

function Set-AGridFilter {
    Update-AClearButtons
    if (-not $state.ATable) { return }
    $conds = New-Object System.Collections.ArrayList
    $t = $aSearch.Text.Trim()
    if ($t) {
        [void]$conds.Add((Get-RowLikeAny @('Racunar', 'ZadnjiKorisnik', 'ZadnjiIme') $t))
    }
    switch ($aCmbState.SelectedIndex) {
        1 { [void]$conds.Add('Minuta > 0') }
        2 { [void]$conds.Add('Minuta <= 0') }
        3 { [void]$conds.Add('Otvoren IS NOT NULL') }
    }
    Set-CerRowFilter $state.ATable.DefaultView ($conds -join ' AND ')
    Update-ACounter
}

function Clear-AFilters {
    $state.ABusy = $true
    $aSearch.Clear()
    $aCmbState.SelectedIndex = 0
    $state.ABusy = $false
    Set-AGridFilter
}

# ---------- Ucitavanje (SELECT) ----------
function Update-ALogoff {
    $server = $aServer.Text.Trim().Replace('"', '')
    $db     = $aDb.Text.Trim()
    $pass   = Get-Pass
    if (-not $server) { Set-Msg $aStatus 'Server nije podešen (Podešavanja - Veza sa serverom).' 'err'; $aServer.Focus(); return }
    if (-not $db)     { Set-Msg $aStatus 'Baza nije podešena (Podešavanja - Veza sa serverom).' 'err'; $aDb.Focus(); return }
    if (-not $pass)   { Set-Msg $aStatus 'Lozinka nije unesena u glavnom prozoru.' 'err'; return }

    $state.AConn = @{ Server = $server; Database = $db; Pass = $pass }
    Save-Config

    # Zapamti oznacene (po ID-u) da osvjezavanje ne brise oznake
    $keep = @{}
    if ($state.ATable) {
        foreach ($r in $state.ATable.Rows) {
            if ($r['Oznaci'] -eq $true) { $keep["$($r['ID'])"] = $true }
        }
    }

    Set-Busy $aWin $true
    Set-Msg $aStatus 'Učitavam računare...' 'muted'
    Flush-UI $aWin
    try {
        Use-Sql -Conn $state.AConn {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $sqlAlList
            $cmd.CommandTimeout = 30
            $dt = New-Object System.Data.DataTable
            $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
            [void]$da.Fill($dt)
            $dt.Columns['Oznaci'].ReadOnly = $false
            $state.ATable = $dt
        }
        $dt = $state.ATable
        foreach ($def in @(@{ N = 'MinText'; T = [string] }, @{ N = 'Boja'; T = [string] },
                           @{ N = 'OtvText'; T = [string] }, @{ N = 'KorText'; T = [string] })) {
            [void]$dt.Columns.Add($def.N, $def.T)
        }
        foreach ($r in $dt.Rows) {
            $min = [int]$r['Minuta']
            $r['MinText'] = Get-AMinText $min
            $r['Boja']    = if ($min -gt 0) { 'on' } else { '' }
            $r['OtvText'] = if ($r['Otvoren'] -is [System.DBNull]) { '-' } else { "otvoren ($(([string]$r['Otvoren']).Trim()))" }
            $kor = ([string]$r['ZadnjiKorisnik']).Trim()
            $ime = ([string]$r['ZadnjiIme']).Trim()
            $r['KorText'] = if ($kor -and $ime) { "$kor - $ime" } elseif ($kor) { $kor } else { '-' }
            if ($keep.ContainsKey("$($r['ID'])")) { $r['Oznaci'] = $true }
        }
        $dt.DefaultView.Sort = 'Racunar ASC'
        $aGrid.ItemsSource = $dt.DefaultView
        Set-AGridFilter
        Set-Msg $aStatus (Get-ALoadedText) 'text'
    }
    catch {
        Set-Msg $aStatus ("Greška: " + $_.Exception.Message) 'err'
    }
    finally {
        Set-Busy $aWin $false
    }
}

# ---------- Izmjena (UPDATE) Autologoff na oznacenim racunarima ----------
function Invoke-AUpdate([int]$newMin) {
    if (-not $Perm.Auto) { return }
    if ($null -eq $state.ATable -or $null -eq $state.AConn) {
        Set-Msg $aStatus 'Prvo učitaj računare (Osvježi).' 'err'; return
    }
    if ($newMin -lt 0 -or $newMin -gt 1440) {
        Set-Msg $aStatus 'Unesi broj minuta od 1 do 1440 (24 h).' 'err'; $aMin.Focus(); return
    }

    $targets = New-Object System.Collections.ArrayList
    foreach ($d in (Get-ACheckedRows)) {
        [void]$targets.Add([pscustomobject]@{
            Id      = [int]$d['ID']
            Racunar = ([string]$d['Racunar']).Trim()
            Cur     = [int]$d['Minuta']
            Otvoren = $(if ($d['Otvoren'] -is [System.DBNull]) { '' } else { ([string]$d['Otvoren']).Trim() })
        })
    }
    if ($targets.Count -eq 0) { Set-Msg $aStatus 'Označi bar jedan računar (klik na red; svi: Ctrl+A).' 'err'; return }

    # Racunari koji vec imaju trazenu vrijednost se preskacu
    $changes = @($targets | Where-Object { $_.Cur -ne $newMin } | Sort-Object Racunar)
    $same = $targets.Count - $changes.Count
    $newText = Get-AMinText $newMin
    if ($changes.Count -eq 0) {
        Set-Msg $aStatus "Svi označeni računari već imaju automatsku odjavu: $newText." 'muted'; return
    }

    $lines = @($changes | Select-Object -First 12 | ForEach-Object {
        $l = "$($_.Racunar):   $(Get-AMinText $_.Cur)  ->  $newText"
        if ($_.Otvoren) { $l += "   [Pantheon otvoren: $($_.Otvoren)]" }
        $l
    })
    if ($changes.Count -gt 12) { $lines += "... i još $($changes.Count - 12)" }
    $open = @($changes | Where-Object { $_.Otvoren }).Count

    $what = if ($newMin -gt 0) { "na $newText" } else { 'na Isključena (0)' }
    $msg = "Postaviti Pantheonovu automatsku odjavu $what za $($changes.Count) računara u bazi '$($state.AConn.Database)' na serveru '$($state.AConn.Server)'?`r`n`r`n" +
           ($lines -join "`r`n")
    if ($same -gt 0) { $msg += "`r`n`r`n($same označenih već ima ovu vrijednost i biće preskočeno.)" }
    if ($newMin -gt 0) {
        $msg += "`r`n`r`nPantheon na tim računarima odjavljuje korisnika poslije $newText bez miša i tastature."
    }
    $msg += "`r`nIzmjena se odmah upisuje u bazu, a na računaru važi najkasnije od sljedećeg pokretanja Pantheona."
    if ($open -gt 0) {
        $msg += "`r`n`r`nNa $open od ovih računara je Pantheon sada otvoren. Kod njih izmjena počinje tek kad se Pantheon " +
                'ponovo pokrene. Poslije zatvaranja Pantheona osvježi listu i provjeri da je vrijednost ostala.'
    }
    $yesText = if ($newMin -gt 0) { 'Postavi' } else { 'Isključi' }
    if (-not (Show-Confirm $aWin 'Automatska odjava (Pantheon)' $msg $yesText $false)) { return }

    $state.ATargets = $changes
    $state.AVal     = [string]$newMin

    Set-Busy $aWin $true
    Set-Msg $aStatus 'Upisujem izmjene...' 'muted'
    Flush-UI $aWin
    $state.AAffected = 0
    try {
        Use-Sql -Conn $state.AConn {
            param($c)
            $cmd = $c.CreateCommand()
            $names = New-Object System.Collections.ArrayList
            $i = 0
            foreach ($t in $state.ATargets) {
                $p = "@id$i"
                [void]$cmd.Parameters.AddWithValue($p, [int]$t.Id)
                [void]$names.Add($p)
                $i++
            }
            $pv = $cmd.Parameters.Add('@val', [System.Data.SqlDbType]::NVarChar, 10)
            $pv.Value = [string]$state.AVal
            $cmd.CommandText = $sqlAlUpdate.Replace('__IDS__', ($names -join ', '))
            $cmd.CommandTimeout = 30
            $res = $cmd.ExecuteScalar()
            if ($null -ne $res -and $res -isnot [System.DBNull]) { $state.AAffected = [int]$res }
        }
    }
    catch {
        Set-Busy $aWin $false
        Write-AuditLog "LOGOFF  [$($state.AConn.Server) / $($state.AConn.Database)]  NEUSPJELO, Autologoff -> $($newMin): $($_.Exception.Message)"
        Set-Msg $aStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
        return
    }
    Set-Busy $aWin $false

    $done = [int]$state.AAffected
    $log = "LOGOFF  [$($state.AConn.Server) / $($state.AConn.Database)]  Autologoff -> $newMin min, izmijenjeno $done od $($changes.Count): " +
           (($changes | ForEach-Object { "$($_.Racunar) ($($_.Cur)->$newMin)" }) -join ' ; ')
    Write-AuditLog $log

    Clear-AChecked
    Update-ALogoff        # osvjezi listu (ovo prepisuje status, pa rezultat upisujemo poslije)
    $summary = "Automatska odjava $what upisana za $done računara"
    if ($same -gt 0) { $summary += ", preskočeno: $same" }
    if ($open -gt 0) { $summary += ". Na $open računara je Pantheon otvoren - važi od sljedećeg pokretanja" }
    $loaded = Get-ALoadedText
    if ($loaded) { $summary += ".   $loaded" }
    if ($done -ne $changes.Count) {
        # npr. red racunara je u medjuvremenu obrisan ili XML nema korijen <Items>
        $summary = "PAŽNJA: upisano $done od $($changes.Count) označenih - provjeri listu.   " + $summary
        Set-Msg $aStatus $summary 'err'
    } else {
        Set-Msg $aStatus $summary 'ok'
    }
}

function Invoke-ASet {
    $n = 0
    if (-not [int]::TryParse($aMin.Text.Trim(), [ref]$n) -or $n -lt 1 -or $n -gt 1440) {
        Set-Msg $aStatus 'Unesi broj minuta od 1 do 1440 (24 h). Za isključivanje koristi "Isključi označenima".' 'err'
        $aMin.Focus(); return
    }
    Invoke-AUpdate $n
}

# ---------- Precice ----------
function Invoke-AShortcut($e) {
    $key  = $e.Key
    $ctrl = Test-CtrlDown
    $fe   = [System.Windows.Input.Keyboard]::FocusedElement
    $inText = Test-TextFocus

    if ($key -eq 'F5' -or ($ctrl -and $key -eq 'R')) { Update-ALogoff; return $true }
    if ($ctrl -and $key -eq 'F') { $aSearch.Focus(); $aSearch.SelectAll(); return $true }
    if ($key -eq 'Return' -and ($fe -eq $aServer -or $fe -eq $aDb)) { Update-ALogoff; return $true }
    if ($key -eq 'Return' -and $fe -eq $aMin) { Invoke-ASet; return $true }
    if ($key -eq 'Escape') {
        if (($fe -is [System.Windows.Controls.ComboBox]) -and $fe.IsDropDownOpen) { return $false }
        Clear-AFilters; return $true
    }
    if ($inText) { return $false }

    if ($ctrl -and $key -eq 'A') { Set-AVisibleChecked $true; return $true }
    if ($ctrl -and $key -eq 'D') { Clear-AChecked; return $true }
    if ($key -eq 'Space' -and $aGrid.IsKeyboardFocusWithin) {
        $item = $aGrid.SelectedItem
        if ($item) { Set-Check $item (-not ([bool]$item['Oznaci'])); Update-ACounter }
        return $true
    }
    return $false
}

# ---------- Eventi ----------
$aBtnNone.Add_Click({ Clear-AChecked })
$aBtnSet.Add_Click({ Invoke-ASet })
$aBtnOff.Add_Click({ Invoke-AUpdate 0 })
$aBtnClearAll.Add_Click({ Clear-AFilters })

$aSearch.Add_TextChanged({ if (-not $state.ABusy) { Set-AGridFilter } else { Update-AClearButtons } })
$aCmbState.Add_SelectionChanged({ if (-not $state.ABusy) { Set-AGridFilter } else { Update-AClearButtons } })
$aXSearch.Add_Click({ $aSearch.Clear(); $aSearch.Focus() })
$aXState.Add_Click({ $aCmbState.SelectedIndex = 0 })
$aMin.Add_PreviewTextInput($digitsOnly)

# Glavna kvacica u zaglavlju: svi prikazani racunari
$aMaster.Add_Click({
    if ($state.ATable) { Set-AVisibleChecked ((Get-AMasterState) -ne 1) } else { Update-ACounter }
})

# Klik na red oznaci SAMO taj racunar; Ctrl+klik dodaje / uklanja
$aGrid.Add_PreviewMouseLeftButtonDown({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return }
    $clicked = $row.Item
    if ($null -eq $clicked) { return }

    if (Test-CtrlDown) {
        Set-Check $clicked (-not ([bool]$clicked['Oznaci']))
        Update-ACounter
        $e.Handled = $true
    }
    else {
        Select-AOnlyRow $clicked
    }
})


# =====================================================================
#  KARTICA "SERVERSKE ODJAVE DANAS"  (_AutoKill_Log)
# =====================================================================
# Upit [READ] - sesije koje je job serverske odjave danas odjavio (danas po vremenu servera), najnovije prve.
# Ako serverska odjava nije instalirana (nema tabele), vraca samo kolonu NijeInstalirano.
$sqlServerLog = Get-CerText 'sql\ServerLog.sql'

$specL = @(
    @{ Path = 'Vrijeme';         Head = 'Vrijeme';          W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'HH:mm:ss' },
    @{ Path = 'Korisnik';        Head = 'Korisnik';         W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'ImePrezime';      Head = 'Ime i prezime';    W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Racunar';         Head = 'Računar';          W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Aplikacija';      Head = 'Aplikacija';       W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Sesija';          Head = 'Sesija';           W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Neaktivan';       Head = 'Neaktivan (min)';  W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'ZadnjaAktivnost'; Head = 'Zadnja aktivnost'; W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'HH:mm:ss' },
    @{ Path = 'Rezultat';        Head = 'Rezultat';         W = 1.3; Cell = 'CellResult'; Hdr = 'HdrLeft' }
)
foreach ($sp in $specL) { [void]$lGrid.Columns.Add((New-TextColumn $sp $sWin)) }

function Update-ServerLog {
    $server = $sServer.Text.Trim().Replace('"', '')
    $db     = $sDb.Text.Trim()
    $pass   = Get-Pass
    if (-not $server) { Set-Msg $lStatus 'Server nije podešen (Podešavanja - Veza sa serverom).' 'err'; $sServer.Focus(); return }
    if (-not $db)     { Set-Msg $lStatus 'Baza nije podešena (Podešavanja - Veza sa serverom).' 'err'; $sDb.Focus(); return }
    if (-not $pass)   { Set-Msg $lStatus 'Lozinka nije unesena u glavnom prozoru.' 'err'; return }

    $state.LConn = @{ Server = $server; Database = $db; Pass = $pass }
    Save-Config
    Set-Busy $sWin $true
    Set-Msg $lStatus 'Učitavam serverske odjave...' 'muted'
    Flush-UI $sWin
    try {
        $state.LTable = $null
        Use-Sql -Conn $state.LConn {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $sqlServerLog
            $cmd.CommandTimeout = 30
            $dt = New-Object System.Data.DataTable
            $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
            [void]$da.Fill($dt)
            $state.LTable = $dt
        }
        $dt = $state.LTable
        if ($dt.Columns.Contains('NijeInstalirano')) {
            $state.LTable = $null
            $lGrid.ItemsSource = $null
            $lCount.Text = ''
            Set-Msg $lStatus ("Serverska odjava nije instalirana u bazi '$db' (nema tabele _AutoKill_Log). " +
                              'Na serveru jednom pokreni SETUP_-_Automatska_odjava_korisnika.sql (kao sysadmin).') 'err'
            return
        }
        $lGrid.ItemsSource = $dt.DefaultView
        $users = @{}
        $errs  = 0
        foreach ($r in $dt.Rows) {
            $users[([string]$r['Korisnik']).Trim().ToLower()] = $true
            if (([string]$r['Rezultat']).Trim() -ne 'OK') { $errs++ }
        }
        $txt = "Danas: $($dt.Rows.Count) sesija, $($users.Count) korisnika"
        if ($errs -gt 0) { $txt += "    |    neuspjelih: $errs" }
        $lCount.Text = $txt
        $when = (Get-Date).ToString('HH:mm:ss')
        if ($dt.Rows.Count -eq 0) { Set-Msg $lStatus "Danas još nema serverskih odjava (osvježeno u $when)." 'muted' }
        else                      { Set-Msg $lStatus "Osvježeno u $when." 'muted' }
    }
    catch {
        Set-Msg $lStatus ('Greška: ' + $_.Exception.Message) 'err'
    }
    finally {
        Set-Busy $sWin $false
    }
}

function Invoke-LShortcut($e) {
    $key  = $e.Key
    $ctrl = Test-CtrlDown
    $fe   = [System.Windows.Input.Keyboard]::FocusedElement
    if ($key -eq 'F5' -or ($ctrl -and $key -eq 'R')) { Update-ServerLog; return $true }
    if ($key -eq 'Return' -and ($fe -eq $sServer -or $fe -eq $sDb)) { Update-ServerLog; return $true }
    return $false
}

# =====================================================================
#  PROZOR "SESIJE I ODJAVA" - kartice, osvjezavanje, izvoz, precice
# =====================================================================
# Tabela je ucitana sa drugog servera / baze nego sto sada pise u poljima (ili nije ucitana)
function Test-ConnStale($conn) {
    if ($null -eq $conn) { return $true }
    return (($conn.Server -ne $sServer.Text.Trim().Replace('"', '')) -or ($conn.Database -ne $sDb.Text.Trim()))
}

# Otvorena kartica: ucitaj je ako jos nije ucitana ili je promijenjen server / baza.
# Serverske odjave danas se citaju pri svakom otvaranju kartice (mala tabela, uvijek svjeze).
function Open-CurrentTab {
    if (-not $sWin.IsVisible) { return }
    if (-not $sServer.Text.Trim() -or -not $sDb.Text.Trim()) { return }
    switch ($sTabs.SelectedIndex) {
        1 {
            if ($null -eq $state.ATable -or (Test-ConnStale $state.AConn)) { Update-ALogoff }
            [void]$aGrid.Focus()
            return
        }
        2 {
            Update-ServerLog
            [void]$lGrid.Focus()
            return
        }
    }
    if ($null -eq $state.Table -or (Test-ConnStale $state.Conn)) { Update-Sessions }
    [void]$sGrid.Focus()
}

# Dugme Osvjezi (F5): osvjezava otvorenu karticu
function Invoke-RefreshTab {
    switch ($sTabs.SelectedIndex) {
        1 { Update-ALogoff; return }
        2 { Update-ServerLog; return }
    }
    Update-Sessions
}

# Dugme Posalji na e-mail: tabela sa otvorene kartice
function Invoke-MailTab {
    switch ($sTabs.SelectedIndex) {
        1 { Send-GridEmail $aGrid 'Automatska odjava' $aStatus $sWin $state.AConn; return }
        2 { Send-GridEmail $lGrid 'Serverske odjave' $lStatus $sWin $state.LConn; return }
    }
    Send-GridEmail $sGrid 'Sesije' $sStatus $sWin $state.Conn
}

# Dugme Izvoz u Excel (Ctrl+E): tabela sa otvorene kartice
function Invoke-ExportTab {
    switch ($sTabs.SelectedIndex) {
        1 { Invoke-ExportGrid $aGrid 'Automatska odjava' $aStatus $sWin $state.AConn; return }
        2 { Invoke-ExportGrid $lGrid 'Serverske odjave' $lStatus $sWin $state.LConn; return }
    }
    Invoke-ExportGrid $sGrid 'Sesije' $sStatus $sWin $state.Conn
}

function Invoke-ExportTabPdf {
    switch ($sTabs.SelectedIndex) {
        1 { Export-GridPdf $aGrid 'Automatska odjava' $aStatus $sWin; return }
        2 { Export-GridPdf $lGrid 'Serverske odjave' $lStatus $sWin; return }
    }
    Export-GridPdf $sGrid 'Sesije' $sStatus $sWin
}
# izbor kolona: desni klik na zaglavlje tabele (pamti se po kartici)
[void](Enable-CerColumnChooser $sWin $sGrid 'Sesije' $null $null @() $null @('AutoSort'))      # Serverska odjava: prema instalaciji
[void](Enable-CerColumnChooser $sWin $aGrid 'Sesije.AutomatskaOdjava')
[void](Enable-CerColumnChooser $sWin $lGrid 'Sesije.ServerskeOdjave')

function Select-Tab([int]$i) {
    if ($i -ge $sTabs.Items.Count) { return }
    $item = $sTabs.Items[$i]
    if ($item.Visibility -ne [System.Windows.Visibility]::Visible) { return }
    $sTabs.SelectedIndex = $i
}

# Ctrl+1 / 2 / 3 = kartice, Ctrl+E = izvoz; ostali tasteri idu otvorenoj kartici
function Invoke-XShortcut($e) {
    $ctrl = Test-CtrlDown
    if ($ctrl -and ($e.Key -eq 'D1' -or $e.Key -eq 'NumPad1')) { Select-Tab 0; return $true }
    if ($ctrl -and ($e.Key -eq 'D2' -or $e.Key -eq 'NumPad2')) { Select-Tab 1; return $true }
    if ($ctrl -and ($e.Key -eq 'D3' -or $e.Key -eq 'NumPad3')) { Select-Tab 2; return $true }
    if ($ctrl -and $e.Key -eq 'E') { Invoke-ExportTab; return $true }
    switch ($sTabs.SelectedIndex) {
        1 { return (Invoke-AShortcut $e) }
        2 { return (Invoke-LShortcut $e) }
    }
    return (Invoke-SShortcut $e)
}

$sTabs.Add_SelectionChanged({
    param($sender, $e)
    # SelectionChanged salju i ComboBox-ovi i tabele unutar kartica - reaguje se samo na promjenu kartice
    if (-not [object]::ReferenceEquals($e.OriginalSource, $sTabs)) { return }
    Invoke-Later $sWin { Open-CurrentTab }
})
