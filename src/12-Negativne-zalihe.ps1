
# =====================================================================
#  PROZOR "NEGATIVNE ZALIHE"  (tHE_SetSubj.acStockInMinus: T / F)
# =====================================================================
$whXaml = Get-CerText 'xaml\wh.xaml'

$wWin = New-WpfWindow $whXaml
Add-Chrome $wWin

$wLogo       = $wWin.FindName('LogoW')
$wSubTitle   = $wWin.FindName('SubTitleW')
$wServer     = $wWin.FindName('TxtServerW')
$wDb         = $wWin.FindName('TxtDbW')
$wBtnRefresh = $wWin.FindName('BtnRefreshW')
$wBtnRefresh.ToolTip = 'Osvježi spisak (F5).'
$wSearch     = $wWin.FindName('TxtSearchW')
$wXSearch    = $wWin.FindName('XSearchW')
$wCmbMinus   = $wWin.FindName('CmbMinusW')
$wXMinus     = $wWin.FindName('XMinusW')
$wBtnClearAll = $wWin.FindName('BtnClearAllW')
$wGrid       = $wWin.FindName('WhGrid')
$wCount      = $wWin.FindName('CountTextW')
$wBtnNone    = $wWin.FindName('BtnNoneW')
$wBtnF       = $wWin.FindName('BtnFW')
$wBtnT       = $wWin.FindName('BtnTW')
$wStatus     = $wWin.FindName('StatusTextW')
$wBtnExport  = $wWin.FindName('BtnExportW')
$wBtnTheme   = $wWin.FindName('BtnThemeW')

# znak Cer IT je vektorski (stil BrandLogo)
$wSubTitle.Text = "Nalog: $LoginUser (Windows, netonly)    |    Licenca: $RoleName"
$wServer.Text = $cfg.Server
$wDb.Text     = $cfg.Database
[void]$wCmbMinus.Items.Add('Sva skladišta')
[void]$wCmbMinus.Items.Add('Minus dozvoljen (T)')
[void]$wCmbMinus.Items.Add('Minus zabranjen (F)')
$wCmbMinus.SelectedIndex = 0
$wXSearch.ToolTip = 'Očisti polje'
$wXMinus.ToolTip  = 'Očisti polje'
$wSearch.ToolTip  = 'Traži po ID-u i nazivu skladišta.'

# Upit 1 [READ] - skladista (objekti) i njihova trenutna vrijednost acStockInMinus
$sqlWarehouses = @"
SELECT
    CAST(0 AS bit)            AS Oznaci,
    t.anQId                   AS ID,
    RTRIM(t.acSubject)        AS Naziv,
    RTRIM(t.acStockInMinus)   AS Minus
FROM tHE_SetSubj t
WHERE t.acWarehouse = 'T'
ORDER BY t.anQId;
"@

# Upit 2 [UPDATE] - JEDNA naredba za sva oznacena skladista. Jedna naredba je atomicna sama po sebi
# (ili se izmijene svi redovi ili nijedan), pa eksplicitna transakcija nije potrebna.
# {0} = lista parametara @id0, @id1, ... (vrijednosti nikad ne idu direktno u tekst upita); @val = 'T' ili 'F'.
# (acWarehouse = 'T' je dodatna zastita da se mijenjaju samo objekti sa liste.)
$sqlWhUpdate = @"
UPDATE tHE_SetSubj
SET acStockInMinus = @val
WHERE acWarehouse = 'T'
  AND anQId IN ({0});
"@

# ---------- Kolone ----------
$wMaster = New-Object System.Windows.Controls.CheckBox
$wMaster.IsThreeState = $true
$wMaster.IsChecked = $false
$wMaster.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
$wMaster.ToolTip = 'Označi / poništi sva prikazana'
$state.WMaster = $wMaster

$ccW = New-Object System.Windows.Controls.DataGridTemplateColumn
$ccW.Header = $wMaster
$ccW.CellTemplate = $wWin.FindResource('CheckCell')
$ccW.Width = New-Object System.Windows.Controls.DataGridLength(54)
$ccW.CanUserSort = $false
$ccW.CanUserResize = $false
$ccW.CanUserReorder = $false
$ccW.HeaderStyle = $wWin.FindResource('HdrCenter')
[void]$wGrid.Columns.Add($ccW)

$specW = @(
    @{ Path = 'ID';        Head = 'ID';               W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Naziv';     Head = 'Naziv skladišta';  W = 4.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'MinusText'; Head = 'Negativne zalihe'; W = 1.6; Cell = 'CellMinus';  Hdr = 'HdrCenter'; Sort = 'Minus' }
)
foreach ($sp in $specW) { [void]$wGrid.Columns.Add((New-TextColumn $sp $wWin)) }

# ---------- Oznacavanje (kvacice) ----------
function Get-WVisibleRows {
    $list = New-Object System.Collections.ArrayList
    if ($state.WTable) { foreach ($drv in $state.WTable.DefaultView) { [void]$list.Add($drv) } }
    return ,$list
}

function Get-WCheckedRows {
    $list = New-Object System.Collections.ArrayList
    foreach ($drv in (Get-WVisibleRows)) {
        if ($drv['Oznaci'] -eq $true) { [void]$list.Add($drv) }
    }
    return ,$list
}

function Get-WMasterState {        # 0 = nijedna, 1 = sve, 2 = neke
    $vis = Get-WVisibleRows
    if ($vis.Count -eq 0) { return 0 }
    $c = 0
    foreach ($d in $vis) { if ($d['Oznaci'] -eq $true) { $c++ } }
    if ($c -eq 0) { return 0 }
    if ($c -eq $vis.Count) { return 1 }
    return 2
}

function Update-WCounter {
    if ($state.WTable) {
        $shown   = $state.WTable.DefaultView.Count
        $total   = $state.WTable.Rows.Count
        $checked = (Get-WCheckedRows).Count
        $wCount.Text = "Prikazano: $shown / $total    |    Označeno: $checked"
    } else {
        $wCount.Text = ''
    }
    $st = Get-WMasterState
    if     ($st -eq 1) { $wMaster.IsChecked = $true }
    elseif ($st -eq 2) { $wMaster.IsChecked = $null }
    else               { $wMaster.IsChecked = $false }
}

# Klik na red: samo to skladiste ostaje oznaceno (prethodne oznake se brisu, i one skrivene filterom)
function Select-WOnlyRow($drv) {
    foreach ($v in (Get-WVisibleRows)) {
        if (($v['Oznaci'] -eq $true) -and -not [object]::ReferenceEquals($v, $drv)) { Set-Check $v $false }
    }
    if ($state.WTable) { foreach ($r in $state.WTable.Rows) { if ($r['Oznaci'] -eq $true) { $r['Oznaci'] = $false } } }
    Set-Check $drv $true
    Update-WCounter
}

function Set-WVisibleChecked($value) {
    foreach ($drv in (Get-WVisibleRows)) { Set-Check $drv $value }
    Update-WCounter
}

function Clear-WChecked {
    if ($state.WTable) { foreach ($drv in $state.WTable.DefaultView) { Set-Check $drv $false } }
    if ($state.WTable) { foreach ($r in $state.WTable.Rows) { $r['Oznaci'] = $false } }
    Update-WCounter
}

function Get-WLoadedText {
    if (-not $state.WTable) { return '' }
    $rows = @($state.WTable.Rows)
    $t = @($rows | Where-Object { ([string]$_['Minus']).Trim() -eq 'T' }).Count
    $f = @($rows | Where-Object { ([string]$_['Minus']).Trim() -eq 'F' }).Count
    return "Učitano skladišta: $($rows.Count)    |    minus dozvoljen (T): $t    |    minus zabranjen (F): $f"
}

# ---------- Filteri ----------
function Update-WClearButtons {
    Show-Visible $wXSearch ([bool]$wSearch.Text)
    Show-Visible $wXMinus  ($wCmbMinus.SelectedIndex -gt 0)
}

function Set-WGridFilter {
    Update-WClearButtons
    if (-not $state.WTable) { return }

    $conds = New-Object System.Collections.ArrayList
    $t = $wSearch.Text.Trim()
    if ($t) {
        [void]$conds.Add((Get-RowLikeAny @('Naziv', "Convert(ID, 'System.String')") $t))
    }
    if     ($wCmbMinus.SelectedIndex -eq 1) { [void]$conds.Add("Minus = 'T'") }
    elseif ($wCmbMinus.SelectedIndex -eq 2) { [void]$conds.Add("Minus = 'F'") }

    Set-CerRowFilter $state.WTable.DefaultView ($conds -join ' AND ')
    Update-WCounter
}

function Clear-WFilters {
    $state.WBusy = $true
    $wSearch.Clear()
    $wCmbMinus.SelectedIndex = 0
    $state.WBusy = $false
    Set-WGridFilter
}

# ---------- Ucitavanje (SELECT) ----------
function Update-Warehouses {
    $server = $wServer.Text.Trim().Replace('"', '')
    $db     = $wDb.Text.Trim()
    $pass   = Get-Pass
    if (-not $server) { Set-Msg $wStatus 'Server nije podešen (Podešavanja - Veza sa serverom).' 'err'; $wServer.Focus(); return }
    if (-not $db)     { Set-Msg $wStatus 'Baza nije podešena (Podešavanja - Veza sa serverom).' 'err'; $wDb.Focus(); return }
    if (-not $pass)   { Set-Msg $wStatus 'Lozinka nije unesena u glavnom prozoru.' 'err'; return }

    $state.WConn = @{ Server = $server; Database = $db; Pass = $pass }
    $sServer.Text = $server       # server/baza se dijele sa prozorom Sesije
    $sDb.Text     = $db
    Save-Config

    # Zapamti oznacene (po ID-u) da osvjezavanje ne brise oznake
    $keep = @{}
    if ($state.WTable) {
        foreach ($r in $state.WTable.Rows) {
            if ($r['Oznaci'] -eq $true) { $keep["$($r['ID'])"] = $true }
        }
    }

    Set-Busy $wWin $true
    Set-Msg $wStatus 'Učitavam skladišta...' 'muted'
    Flush-UI $wWin
    try {
        Use-Sql -Conn $state.WConn {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $sqlWarehouses
            $cmd.CommandTimeout = 15
            $dt = New-Object System.Data.DataTable
            $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
            [void]$da.Fill($dt)
            $dt.Columns['Oznaci'].ReadOnly = $false
            $state.WTable = $dt
        }
        $dt = $state.WTable
        foreach ($def in @(@{ N = 'MinusText'; T = [string] }, @{ N = 'MinusBoja'; T = [string] })) {
            [void]$dt.Columns.Add($def.N, $def.T)
        }
        foreach ($r in $dt.Rows) {
            $v = ([string]$r['Minus']).Trim()
            if     ($v -eq 'T') { $r['MinusText'] = 'DA (T)'; $r['MinusBoja'] = 'on' }
            elseif ($v -eq 'F') { $r['MinusText'] = 'NE (F)'; $r['MinusBoja'] = '' }
            else                { $r['MinusText'] = $v;       $r['MinusBoja'] = '' }
            if ($keep.ContainsKey("$($r['ID'])")) { $r['Oznaci'] = $true }
        }
        $dt.DefaultView.Sort = 'ID ASC'
        $wGrid.ItemsSource = $dt.DefaultView
        Set-WGridFilter
        Set-Msg $wStatus (Get-WLoadedText) 'text'
    }
    catch {
        Set-Msg $wStatus ("Greška: " + $_.Exception.Message) 'err'
    }
    finally {
        Set-Busy $wWin $false
    }
}

# ---------- Izmjena (UPDATE) oznacenih skladista na 'T' ili 'F' ----------
function Invoke-WUpdate($newVal) {
    if (-not $Perm.Zalihe) { return }
    if ($null -eq $state.WTable -or $null -eq $state.WConn) {
        Set-Msg $wStatus 'Prvo učitaj skladišta (Osvježi).' 'err'; return
    }

    $targets = New-Object System.Collections.ArrayList
    foreach ($d in (Get-WCheckedRows)) {
        [void]$targets.Add([pscustomobject]@{
            Id    = $d['ID']
            Naziv = ([string]$d['Naziv']).Trim()
            Cur   = ([string]$d['Minus']).Trim()
        })
    }
    if ($targets.Count -eq 0) { Set-Msg $wStatus 'Označi bar jedno skladište (klik na red).' 'err'; return }

    # Redovi koji vec imaju trazenu vrijednost se preskacu
    $changes = @($targets | Where-Object { $_.Cur -ne $newVal } | Sort-Object Id)
    $same = $targets.Count - $changes.Count
    if ($changes.Count -eq 0) {
        Set-Msg $wStatus "Sva označena skladišta već imaju vrijednost '$newVal'." 'muted'; return
    }

    $meaning = if ($newVal -eq 'T') { 'dozvoli negativne zalihe' } else { 'zabrani negativne zalihe' }
    $lines = @($changes | Select-Object -First 12 | ForEach-Object {
        $c = if ($_.Cur) { $_.Cur } else { '?' }
        "$($_.Id)  -  $($_.Naziv):   $c -> $newVal"
    })
    if ($changes.Count -gt 12) { $lines += "... i još $($changes.Count - 12)" }
    $msg = "Postaviti acStockInMinus = '$newVal' ($meaning) za $($changes.Count) skladišta u bazi '$($state.WConn.Database)' na serveru '$($state.WConn.Server)'?`r`n`r`n" +
           ($lines -join "`r`n")
    if ($same -gt 0) { $msg += "`r`n`r`n($same označenih već ima vrijednost '$newVal' i biće preskočeno.)" }
    $msg += "`r`n`r`nPromjena se odmah upisuje u bazu."
    $yesText = if ($newVal -eq 'T') { 'Dozvoli minus (T)' } else { 'Zabrani minus (F)' }
    if (-not (Show-Confirm $wWin 'Potvrda izmjene' $msg $yesText $false)) { return }

    $state.WTargets = $changes
    $state.WNew     = [string]$newVal

    Set-Busy $wWin $true
    Set-Msg $wStatus 'Upisujem izmjene...' 'muted'
    Flush-UI $wWin
    $state.WAffected = 0
    try {
        Use-Sql -Conn $state.WConn {
            param($c)
            $cmd = $c.CreateCommand()
            $names = New-Object System.Collections.ArrayList
            $i = 0
            foreach ($t in $state.WTargets) {
                $p = "@id$i"
                [void]$cmd.Parameters.AddWithValue($p, $t.Id)
                [void]$names.Add($p)
                $i++
            }
            [void]$cmd.Parameters.AddWithValue('@val', [string]$state.WNew)
            $cmd.CommandText = $sqlWhUpdate -f ($names -join ', ')
            $cmd.CommandTimeout = 30
            $state.WAffected = $cmd.ExecuteNonQuery()
        }
    }
    catch {
        Set-Busy $wWin $false
        Write-AuditLog "MINUS   [$($state.WConn.Server) / $($state.WConn.Database)]  NEUSPJELO, '$newVal': $($_.Exception.Message)"
        Set-Msg $wStatus ("Greška, nijedna izmjena nije upisana: " + $_.Exception.Message) 'err'
        return
    }
    Set-Busy $wWin $false

    $done = [int]$state.WAffected
    $log = "MINUS   [$($state.WConn.Server) / $($state.WConn.Database)]  acStockInMinus -> '$newVal', izmijenjeno $done od $($changes.Count): " +
           (($changes | ForEach-Object { "$($_.Id) $($_.Naziv) ($($_.Cur)->$newVal)" }) -join ' ; ')
    Write-AuditLog $log

    Clear-WChecked
    Update-Warehouses       # osvjezi listu (ovo prepisuje status, pa rezultat upisujemo poslije)
    $summary = "Izmijenjeno: $done (acStockInMinus = '$newVal')"
    if ($same -gt 0) { $summary += ", preskočeno: $same" }
    $loaded = Get-WLoadedText
    if ($loaded) { $summary += ".   $loaded" }
    if ($done -ne $changes.Count) {
        # npr. skladiste je u medjuvremenu obrisano ili vise nije oznaceno kao skladiste (acWarehouse)
        $summary = "PAŽNJA: izmijenjeno $done od $($changes.Count) označenih - provjeri listu.   " + $summary
        Set-Msg $wStatus $summary 'err'
    } else {
        Set-Msg $wStatus $summary 'ok'
    }
}

# ---------- Precice ----------
function Invoke-WShortcut($e) {
    $key  = $e.Key
    $ctrl = Test-CtrlDown
    $fe   = [System.Windows.Input.Keyboard]::FocusedElement
    $inText = Test-TextFocus

    if ($key -eq 'F5' -or ($ctrl -and $key -eq 'R')) { Update-Warehouses; return $true }
    if ($ctrl -and $key -eq 'E') { Invoke-ExportGrid $wGrid 'Negativne zalihe' $wStatus $wWin $state.WConn; return $true }
    if ($ctrl -and $key -eq 'F') { $wSearch.Focus(); $wSearch.SelectAll(); return $true }
    if ($key -eq 'Return' -and ($fe -eq $wServer -or $fe -eq $wDb)) { Update-Warehouses; return $true }
    if ($key -eq 'Escape') {
        if (($fe -is [System.Windows.Controls.ComboBox]) -and $fe.IsDropDownOpen) { return $false }
        Clear-WFilters; return $true
    }
    if ($inText) { return $false }

    if ($ctrl -and $key -eq 'A') { Set-WVisibleChecked $true; return $true }
    if ($ctrl -and $key -eq 'D') { Clear-WChecked; return $true }
    if ($key -eq 'Space' -and $wGrid.IsKeyboardFocusWithin) {
        $item = $wGrid.SelectedItem
        if ($item) { Set-Check $item (-not ([bool]$item['Oznaci'])); Update-WCounter }
        return $true
    }
    return $false
}

# ---------- Eventi ----------
$wBtnRefresh.Add_Click({ Update-Warehouses })
$wBtnNone.Add_Click({ Clear-WChecked })
$wBtnT.Add_Click({ Invoke-WUpdate 'T' })
$wBtnF.Add_Click({ Invoke-WUpdate 'F' })
$wBtnClearAll.Add_Click({ Clear-WFilters })

$wSearch.Add_TextChanged({ if (-not $state.WBusy) { Set-WGridFilter } else { Update-WClearButtons } })
$wCmbMinus.Add_SelectionChanged({ if (-not $state.WBusy) { Set-WGridFilter } else { Update-WClearButtons } })
$wXSearch.Add_Click({ $wSearch.Clear(); $wSearch.Focus() })
$wXMinus.Add_Click({ $wCmbMinus.SelectedIndex = 0 })

# Glavna kvacica u zaglavlju: sva prikazana skladista
$wMaster.Add_Click({
    if ($state.WTable) { Set-WVisibleChecked ((Get-WMasterState) -ne 1) } else { Update-WCounter }
})

# Klik na red oznaci SAMO to skladiste (prethodne oznake se brisu).
# Ctrl+klik dodaje skladiste u oznacene (ili ga uklanja) - tek tako se dobija visestruki izbor.
$wGrid.Add_PreviewMouseLeftButtonDown({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return }
    $clicked = $row.Item
    if ($null -eq $clicked) { return }

    if (Test-CtrlDown) {
        Set-Check $clicked (-not ([bool]$clicked['Oznaci']))
        Update-WCounter
        $e.Handled = $true
    }
    else {
        Select-WOnlyRow $clicked
    }
})

$wWin.Add_PreviewKeyDown({
    param($sender, $e)
    if (Invoke-WShortcut $e) { $e.Handled = $true }
})

# server / baza se dijele sa prozorom Sesije
$wServer.Add_LostFocus({ $sServer.Text = $wServer.Text; Save-Config })
$wDb.Add_LostFocus({ $sDb.Text = $wDb.Text; Save-Config })

$wWin.Add_IsVisibleChanged({
    param($sender, $e)
    if (-not $sender.IsVisible) { return }
    Invoke-Later $sender {
        Clear-WFilters
        if     (-not $wServer.Text.Trim()) { $wServer.Focus() }
        elseif (-not $wDb.Text.Trim())     { $wDb.Focus() }
        else                               { Update-Warehouses; [void]$wGrid.Focus() }
    }
})

$wBtnExport.ToolTip = "Izvoz tabele u Excel (.xlsx), kako je prikazana: filteri, sortiranje, kolone.`nCtrl+E"
Set-CerExportButton $wWin $wBtnExport { Invoke-ExportGrid $wGrid 'Negativne zalihe' $wStatus $wWin $state.WConn } { Export-GridPdf $wGrid 'Negativne zalihe' $wStatus $wWin }
[void](Enable-CerColumnChooser $wWin $wGrid 'NegativneZalihe')
$wWin.FindName('BtnMailW').Add_Click({ Send-GridEmail $wGrid 'Negativne zalihe' $wStatus $wWin $state.WConn })
$wBtnTheme.Add_Click({ Switch-AppTheme })

$wWin.Add_Closing({
    param($sender, $e)
    $sServer.Text = $wServer.Text
    $sDb.Text     = $wDb.Text
    Save-Config
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $wGrid.ItemsSource = $null
    $state.WTable = $null
    $state.WConn  = $null
    $sender.Hide()
    Show-Home
})

# ---------- Plocica "Negativne zalihe" u Launcheru ----------
$mBtnWh.Add_Click({
    if (-not $Perm.Zalihe) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    if (-not $wWin.IsVisible) {
        $wServer.Text = $sServer.Text    # isti server/baza kao u prozoru Sesije i odjava
        $wDb.Text     = $sDb.Text
    }
    Show-ToolWindow $wWin            # samostalan prozor; lozinka se uzima iz glavnog prozora
})
