
# ---------- NARUDZBE ----------
function Update-OOrdCount { Update-OCount $ooGrid $ooMaster $ooCount 'narudžbenica' $state.OOExtra }

# ---------- 3.56.0: period narudzbenica (isti izbor kao u Dokumentima; pamti se posebno: config.ini [Operacije] NarudzbenicePeriod) ----------
$OOrdPeriodDefault = 'Ova godina'                   # do 3.55: datum od = 1.1. tekuce godine, do = danas
function Get-OOrdPeriodSaved {
    $s = [string]$state.IniSaved['Operacije/NarudzbenicePeriod']
    if ($ODocPeriods -contains $s -and $s -ne $ODocPeriodAny) { return $s }
    return $OOrdPeriodDefault
}
function Set-OOrdPeriod {
    $p = [string]$ooCmbPeriod.SelectedItem
    $custom = ($p -eq 'Opciono')
    foreach ($pn in @($ooPnlFrom, $ooPnlTo)) { $pn.Visibility = $(if ($custom) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
    if ($ooKeys.Text.Trim()) { $ooPeriodInfo.Text = 'ne gleda se (upisani brojevi)'; return }
    if ($p -eq $ODocPeriodAny) { $ooPeriodInfo.Text = 'svi datumi'; return }
    if (-not $custom) {
        $r = Get-ODocPeriodRange $p (Get-Date)
        if ($null -ne $r) { $ooFrom.Text = $r[0].ToString('dd.MM.yyyy'); $ooTo.Text = $r[1].ToString('dd.MM.yyyy') }
    }
    $ooPeriodInfo.Text = $(if ($custom) { '' } elseif ($ooFrom.Text -eq $ooTo.Text) { $ooFrom.Text } else { "$($ooFrom.Text) – $($ooTo.Text)" })
}
# Bilo kad bez pamcenja (desni klik "Narudzbenice sa ovim artiklom" i sl.)
function Set-OOrdPeriodAny {
    $state.OOPeriodAuto = $true
    try { $ooCmbPeriod.SelectedItem = $ODocPeriodAny } finally { $state.OOPeriodAuto = $false }
    Set-OOrdPeriod
}

function Update-OOrd {
    $conn = Get-OConn $ooStatus
    if (-not $conn) { return }
    Set-OOrdPeriod                                   # datumi izabranog perioda na dan pretrage
    $anyTime = ([string]$ooCmbPeriod.SelectedItem -eq $ODocPeriodAny)
    $noDate = @{ Text = '' }                         # Bilo kad ili upisani brojevi: datumi se ne gledaju (ni ne provjeravaju)
    $skipDates = ($anyTime -or [bool]$ooKeys.Text.Trim())
    $flt = Get-OKeyFilter $ooKeys $(if ($skipDates) { $noDate } else { $ooFrom }) $(if ($skipDates) { $noDate } else { $ooTo }) $ooTypes $ooStatus
    if (-not $flt) { return }
    $idf = Get-OIdentFilter $ooIdents.Text
    if ($idf.Bad.Count -gt 0) {
        Set-Msg $ooStatus ("Ident je najviše 16 znakova (obrazac sa % najviše 40) - provjeri: " + ((@($idf.Bad | Select-Object -First 5)) -join ', ')) 'err'
        [void]$ooIdents.Focus(); return
    }
    if ($flt.Nums.Count -eq 0 -and $null -eq $flt.Od) {
        # Bilo kad bez brojeva: samo uz filter koji suzi pretragu (ident, kupac, skladiste, vrste)
        $narrow = [bool]($idf.All.Count -gt 0 -or $ooBuyer.Text.Trim() -or $ooWh.Text.Trim() -or $flt.Types.Count -gt 0)
        if (-not ($anyTime -and $narrow)) {
            Set-Msg $ooStatus $(if ($anyTime) { 'Bilo kad: upiši brojeve narudžbenica, ident artikla, kupca, skladište ili vrste - bez toga bi se pretraživale sve narudžbenice.' } else { 'Izaberi period ili upiši datum od (Opciono), ili brojeve narudžbenica - bez toga bi se pretraživale sve narudžbenice.' }) 'err'
            return
        }
    }
    $kp = Get-OKeyParams $flt.Nums
    $tp = Split-OPatterns $flt.Types
    $state.OOConn = $conn
    $keep = Get-OKeep $ooGrid 'Kljuc'
    Set-Busy $oWin $true
    Set-Msg $ooStatus 'Tražim narudžbenice...' 'muted'
    Flush-UI $oWin
    try {
        $prm = @{
            '@keys'  = (New-OXmlPosParam $kp.Norm)
            '@views' = (New-OXmlPosParam $kp.Raw)
            '@keypat'  = (New-OXmlPosParam $kp.KeyPat)
            '@viewpat' = (New-OXmlPosParam $kp.ViewPat)
            '@nk'    = [int]$flt.Nums.Count
            '@types' = (New-OXmlParam $tp.Exact)
            '@typepat' = (New-OXmlParam $tp.Pats)
            '@nv'    = [int]$flt.Types.Count
            '@od'    = (New-ODateParam $flt.Od)
            '@do'    = (New-ODateParam $flt.Do)
            '@kupac' = (New-OVarchar (ConvertTo-OLike $ooBuyer.Text) 100)
            '@skl'   = (New-OVarchar (ConvertTo-OLike $ooWh.Text) 100)
            '@idents'   = (New-OXmlParam @($idf.Exact))                  # 3.56.0: narudzbenice sa artiklom
            '@identpat' = (New-OXmlParam @($idf.Pats))
        }
        Invoke-OSql $conn $sqlOpOrdFind $prm 'table' 180
        $dt = $state.ORes.Tables[0]
        $identSearch = ($idf.All.Count -gt 0)
        foreach ($c in $state.OOAutoCols) { $c.Visibility = $(if ($identSearch) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
        [void](Set-OTable $ooGrid $dt 'Kljuc' $keep 0)
        $state.OOExtra = ''
        Update-OOrdCount
        $msg = "Pronađeno narudžbenica: $($dt.Rows.Count)"
        if ($identSearch) {
            $nItems = 0; foreach ($r in $dt.Rows) { if ($r['ArtNadjeno'] -isnot [DBNull]) { $nItems += [int]$r['ArtNadjeno'] } }
            $msg += "    |    traženi artikli ($((@($idf.All | Select-Object -First 5)) -join ', ')$(if ($idf.All.Count -gt 5) { ', ...' })): $nItems stavki"
        }
        if ($anyTime -and $flt.Nums.Count -eq 0) { $msg += '    |    period: bilo kad' }
        if ($flt.Nums.Count -gt 0) {
            $miss = Get-OMissingKeys $flt.Nums $dt
            if ($miss.Count -gt 0) { $msg += "    |    nisu pronađene ($($miss.Count)): " + ((@($miss | Select-Object -First 20)) -join ', ') }
        }
        Set-Msg $ooStatus $msg 'text'
    }
    catch { Set-Msg $ooStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}

function Invoke-OOrdSetBuyer {
    if ($null -eq $state.OOConn -or $ooGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $ooStatus 'Prvo pretraži narudžbenice.' 'err'; return }
    $kupac = $ooNewBuyer.Text.Trim()
    if (-not $kupac) { Set-Msg $ooStatus 'Izaberi kupca (dugme Izaberi...).' 'err'; return }
    $sel = Get-OChecked $ooGrid
    if ($sel.Count -eq 0) { Set-Msg $ooStatus 'Označi bar jednu narudžbenicu (klik na red, Ctrl+klik, Ctrl+A = sve).' 'err'; return }
    $cons = ($ooChkCons.IsChecked -eq $true)
    $chg = @($sel | Where-Object { ([string]$_['Kupac']).Trim() -ne $kupac -or ($cons -and ([string]$_['Primalac']).Trim() -ne $kupac) })
    if ($chg.Count -eq 0) { Set-Msg $ooStatus "Sve označene narudžbenice već imaju kupca $kupac." 'muted'; return }
    $conn = $state.OOConn
    $lines = @($chg | ForEach-Object {
        $l = "$(([string]$_['Broj']).Trim())   $(([string]$_['Kupac']).Trim())  ->  $kupac"
        if ($cons) { $l += "   (primalac: $(([string]$_['Primalac']).Trim())  ->  $kupac)" }
        $l
    })
    $msg = "Promijeniti kupca$(if ($cons) { ' i primaoca' }) na $($chg.Count) narudžbenica $(Get-OWhere $conn)?`r`n`r`n" + (Format-OList $lines)
    $done = @($chg | Where-Object { [string]$_['Zavrsena'] -eq 'DA' })
    if ($done.Count -gt 0) {
        $msg += "`r`n`r`nPAŽNJA: $($done.Count) od ovih narudžbenica je u Pantheonu već zaključeno (prenesene u račun ili otpremnicu). Kupac na tim dokumentima se ovim ne mijenja."
    }
    if (-not (Show-Confirm $oWin 'Narudžbenice - kupac' $msg 'Promijeni kupca' $true)) { return }
    $keys = @($chg | ForEach-Object { [string]$_['Kljuc'] })
    Set-Busy $oWin $true
    try {
        Invoke-OSql $conn $sqlOpOrdSetBuyer @{ '@keys' = (New-OXmlParam $keys); '@kupac' = (New-OVarchar $kupac 30); '@iPrimalac' = [int]$(if ($cons) { 1 } else { 0 }) } 'scalar'
        $n = [int]$state.ORes
        if ($n -lt 0) { Set-Msg $ooStatus "Kupac '$kupac' ne postoji u tHE_SetSubj - ništa nije izmijenjeno." 'err'; return }
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Narudzbenice: kupac -> $kupac$(if ($cons) { ' (i primalac)' }), izmijenjeno: $n : " +
                        (($chg | ForEach-Object { "$(([string]$_['Broj']).Trim()) ($(([string]$_['Kupac']).Trim()) / $(([string]$_['Primalac']).Trim()))" }) -join ' ; '))
        Set-Busy $oWin $false
        Update-OOrd
        Set-Msg $ooStatus "Kupac $kupac upisan na $n narudžbenica." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Narudzbenice: kupac -> $kupac NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $ooStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $oWin $false }
}

# ---------- Kalendar u poljima datuma (Racuni, Narudzbe) ----------
# Polje ostaje i za kucanje (npr. 17.11.2026); dugme sa ikonom kalendara otvara kalendar ispod polja.
$state.Cal = @{}
foreach ($k in @('FromOD', 'ToOD', 'FromOO', 'ToOO', 'FromOC', 'ToOC', 'FromAK', 'ToAK')) {
    $c = @{ Tb = $oWin.FindName("Txt$k"); Btn = $oWin.FindName("CalBtn$k"); Pop = $oWin.FindName("CalPop$k"); Cal = $oWin.FindName("Cal$k"); Closed = 0 }
    $state.Cal[$k] = $c
    $c.Btn.ToolTip = 'Izaberi datum u kalendaru'
    try {   # nazivi mjeseci i dana na nasem jeziku (ako Windows ima tu kulturu)
        [void][System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME')
        $c.Cal.Language = [System.Windows.Markup.XmlLanguage]::GetLanguage('sr-Latn-ME')
    } catch { }
    $c.Btn.Add_Click({ param($s, $e) Open-OCalendar ([string]$s.Tag) })
    $c.Cal.Add_SelectedDatesChanged({ param($s, $e) Set-OCalendarDate ([string]$s.Tag) })
    $c.Pop.Add_Closed({ param($s, $e) $state.Cal[[string]$s.Tag].Closed = [Environment]::TickCount })
    # Calendar zadrzava mis poslije klika (poznata WPF pojava) - otpusti ga da sljedeci klik van kalendara radi odmah
    $c.Cal.Add_PreviewMouseUp({
        param($s, $e)
        if ([System.Windows.Input.Mouse]::Captured -is [System.Windows.Controls.Primitives.CalendarItem]) { [void][System.Windows.Input.Mouse]::Capture($null) }
    })
}

function Open-OCalendar([string]$key) {
    $c = $state.Cal[$key]
    if (([Environment]::TickCount - [int]$c.Closed) -lt 300) { return }     # klik koji je upravo zatvorio kalendar
    $d = ConvertTo-ODate $c.Tb.Text
    $state.CalBusy = $true
    try {
        if ($d.Ok -and $null -ne $d.Value) { $c.Cal.SelectedDate = [datetime]$d.Value; $c.Cal.DisplayDate = [datetime]$d.Value }
        else { $c.Cal.SelectedDate = $null; $c.Cal.DisplayDate = (Get-Date).Date }
        $c.Cal.DisplayMode = [System.Windows.Controls.CalendarMode]::Month
    } finally { $state.CalBusy = $false }
    $c.Pop.IsOpen = $true
}

function Set-OCalendarDate([string]$key) {
    if ($state.CalBusy) { return }
    $c = $state.Cal[$key]
    $d = $c.Cal.SelectedDate
    if ($null -eq $d) { return }
    $c.Tb.Text = ([datetime]$d).ToString('dd.MM.yyyy')
    $c.Pop.IsOpen = $false
}

# Narudzbenice: dok su upisani brojevi, period se ne gleda (traze se narudzbenice iz bilo kog perioda) - polja perioda su zasivljena
function Sync-OOrdDateKeys {
    $has = [bool]$ooKeys.Text.Trim()
    foreach ($sp in @($ooPnlPeriod, $ooPnlFrom, $ooPnlTo)) {
        if ($sp -isnot [System.Windows.FrameworkElement]) { continue }
        $sp.IsEnabled = -not $has
        $sp.Opacity = $(if ($has) { 0.45 } else { 1.0 })
        $sp.ToolTip = $(if ($has) { 'Upisani su brojevi narudžbenica - traži se u svim datumima (period se ne gleda).' } else { $null })
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($sp, $true)
    }
    Set-OOrdPeriod
}
$ooKeys.Add_TextChanged({ Sync-OOrdDateKeys })
foreach ($p in $ODocPeriods) { [void]$ooCmbPeriod.Items.Add($p) }
$ooCmbPeriod.Add_SelectionChanged({
    Set-OOrdPeriod
    if ($state.OOPeriodAuto) { return }                 # Bilo kad iz desnog klika - ne pamti se
    $p = [string]$ooCmbPeriod.SelectedItem
    if ($p -and $p -ne $ODocPeriodAny -and [string]$state.IniSaved['Operacije/NarudzbenicePeriod'] -cne $p -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/NarudzbenicePeriod' = $p }))) { $state.IniSaved['Operacije/NarudzbenicePeriod'] = $p }
    if ($p -eq 'Opciono') { Invoke-Later $oWin { [void]$ooFrom.Focus(); $ooFrom.SelectAll() } }
})
foreach ($tb in @($ooFrom, $ooTo)) { $tb.Add_TextChanged({ if ([string]$ooCmbPeriod.SelectedItem -eq 'Opciono' -and -not $ooKeys.Text.Trim()) { $ooPeriodInfo.Text = '' } }) }
