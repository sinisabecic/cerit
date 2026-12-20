
# =====================================================================
#  AUTOMATSKA ODJAVA (panel i kolona Auto-odjava u prozoru Sesije)
# =====================================================================
# Aplikacija samo cita i upisuje podesavanja u bazi; odjavu radi SQL Agent job na serveru.
# Windows korisnik koji mijenja podesavanja upisuje se u acUserChg (u bazi se inace vidi samo zajednicki nalog).
$WinUser = "$env:USERDOMAIN\$env:USERNAME"

# Polja neaktivnost / od / do se razlikuju od vrijednosti sa servera (izmjena u toku)
function Test-AutoDirty {
    if (-not $state.AutoSrv) { return $false }
    return (($sAutoMin.Text.Trim() -ne [string]$state.AutoSrv.Min) -or
            ($sAutoOd.Text.Trim()  -ne [string]$state.AutoSrv.Od) -or
            ($sAutoDo.Text.Trim()  -ne [string]$state.AutoSrv.Do))
}

# Poznat problem sa jobom na serveru ('' = nema poznatog problema ili se ne moze provjeriti)
function Get-AutoJobProblem {
    $srv = $state.AutoSrv
    if (-not $srv) { return '' }
    if ($srv.Edition -eq 4) { return '' }          # SQL Express nema SQL Agent (odjavu pokrece Task Scheduler)
    if ($null -eq $srv.Job) { return '' }          # nema prava na msdb - ne zna se
    if ($srv.Job -eq -1) { return 'job na serveru nije instaliran (pokreni SETUP skriptu)' }
    if ($srv.Job -eq 0)  { return 'job je isključen u SQL Agentu' }
    if ($srv.Agent -and $srv.Agent -ne 'Running') { return "SQL Agent ne radi ($($srv.Agent))" }
    return ''
}

# Kolona Auto-odjava: AutoOn (prekidac), AutoStanje (boja), AutoText, AutoSort (sortiranje)
#   on = ukljucena, soon = ukljucena i vec neaktivan duze od zadatog (odjava pri sljedecem pokretanju joba),
#   pause = ukljucena, ali je glavni prekidac iskljucen, off = iskljucena, none = nije korisnik Pantheona
function Update-AutoRows {
    if (-not $state.Table) { return }
    $srv = $state.AutoSrv
    foreach ($r in $state.Table.Rows) {
        $on = $false; $stanje = 'none'; $txt = '-'; $sort = -1
        if (($state.AutoInstalled -eq $true) -and ($r['IdKorisnika'] -isnot [System.DBNull])) {
            $on = $state.AutoEnabled.ContainsKey(([string]$r['Korisnik']).Trim().ToLower())
            if (-not $on)               { $stanje = 'off';   $txt = 'Isključena';        $sort = 0 }
            elseif (-not $srv.Master)   { $stanje = 'pause'; $txt = 'Uključena (pauza)'; $sort = 1 }
            else {
                $idle = [long]0; if ($r['Neaktivno'] -isnot [System.DBNull]) { $idle = [long]$r['Neaktivno'] }
                $tran = [long]0; if ($r['OtvTran'] -isnot [System.DBNull])   { $tran = [long]$r['OtvTran'] }
                if ($srv.InPeriod -and $idle -ge $srv.MinInt -and $tran -eq 0) {
                    $stanje = 'soon'; $txt = 'Uskoro odjava'; $sort = 3
                } else {
                    $stanje = 'on';   $txt = 'Uključena';     $sort = 2
                }
            }
        }
        $r['AutoOn'] = $on; $r['AutoStanje'] = $stanje; $r['AutoText'] = $txt; $r['AutoSort'] = $sort
    }
}

function Update-AutoPanel {
    $inst = ($state.AutoInstalled -eq $true)
    foreach ($ctl in @($sChkAuto, $sAutoMin, $sAutoOd, $sAutoDo, $sBtnAutoAllOn, $sBtnAutoAllOff)) { $ctl.IsEnabled = $inst }
    $sBtnAutoSave.IsEnabled = $inst -and (Test-AutoDirty)
    $ccAuto.Visibility = if ($inst) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    $sAutoInfo.ToolTip = $null

    if (-not $inst) {
        $sChkAuto.IsChecked = $false
        $sChkAuto.Content   = 'Isključena'
        $db = if ($state.Conn) { $state.Conn.Database } else { '' }
        if ($null -eq $state.AutoInstalled) {
            Set-Msg $sAutoInfo 'Stanje serverske odjave se učitava sa servera pri osvježavanju (F5).' 'muted'
        }
        elseif ($state.AutoErr) {
            Set-Msg $sAutoInfo "Stanje serverske odjave ne može da se pročita: $($state.AutoErr)" 'err'
        }
        else {
            Set-Msg $sAutoInfo ("Serverska odjava nije instalirana u bazi '$db'. " +
                                'Na serveru jednom pokreni SETUP_-_Automatska_odjava_korisnika.sql (kao sysadmin).') 'err'
        }
        return
    }

    $srv = $state.AutoSrv
    $sChkAuto.IsChecked = [bool]$srv.Master
    $sChkAuto.Content   = if ($srv.Master) { 'Uključena' } else { 'Isključena' }

    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add("Uključena za $($srv.Count) od $($srv.Total) korisnika")
    if (-not $srv.Master)       { [void]$parts.Add('glavni prekidač je isključen, niko se ne odjavljuje') }
    elseif (-not $srv.InPeriod) { [void]$parts.Add("sada je van perioda $($srv.Od) - $($srv.Do) (vrijeme servera)") }
    $problem = Get-AutoJobProblem
    if ($problem)               { [void]$parts.Add("PAŽNJA: $problem") }
    elseif ($srv.Edition -eq 4) { [void]$parts.Add('SQL Express: odjavu pokreće Task Scheduler na serveru') }
    elseif ($null -eq $srv.Job) { [void]$parts.Add('stanje joba se ne vidi (nalog nema prava na msdb)') }
    else                        { [void]$parts.Add('job na serveru je aktivan') }
    [void]$parts.Add("danas odjavljeno korisnika: $($srv.Today)")
    $kind = if ($problem) { 'err' } else { 'muted' }
    Set-Msg $sAutoInfo ($parts -join '    |    ') $kind

    if ($state.AutoLog -and $state.AutoLog.Count -gt 0) {
        $sAutoInfo.ToolTip = "Zadnje serverske odjave (red po sesiji):`n" + ($state.AutoLog -join "`n")
    } else {
        $sAutoInfo.ToolTip = 'Još nema serverskih odjava.'
    }
}

# Upit 3 [READ] - stanje serverske odjave sa servera; osvjezava panel i kolonu
function Update-AutoState {
    if (-not $Perm.Auto -or $null -eq $state.Conn) { return }
    $wasDirty = Test-AutoDirty           # polja koja su upravo u izmjeni se ne prepisuju
    $state.AutoDs  = $null
    $state.AutoErr = $null
    try {
        Use-Sql {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $sqlAutoState
            $cmd.CommandTimeout = 15
            [void]$cmd.Parameters.AddWithValue('@job', [string]$AutoJobName)
            $ds = New-Object System.Data.DataSet
            $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
            [void]$da.Fill($ds)
            $state.AutoDs = $ds
        }
    }
    catch {
        $state.AutoErr = $_.Exception.Message
    }

    $ds = $state.AutoDs
    if (($null -eq $ds) -or ($ds.Tables.Count -lt 3) -or ($ds.Tables[0].Rows.Count -eq 0) -or
        (-not [bool]$ds.Tables[0].Rows[0]['Instalirano'])) {
        $state.AutoInstalled = $false
        $state.AutoSrv       = $null
        $state.AutoEnabled   = @{}
        $state.AutoLog       = $null
    }
    else {
        $i = $ds.Tables[0].Rows[0]
        $state.AutoSrv = @{
            Master   = [bool]$i['Glavni']
            Min      = [string]$i['Minuta']
            MinInt   = [int]$i['Minuta']
            Od       = ([string]$i['VrijemeOd']).Trim()
            Do       = ([string]$i['VrijemeDo']).Trim()
            InPeriod = [bool]$i['UPeriodu']
            Job      = $(if ($i['JobStanje'] -is [System.DBNull]) { $null } else { [int]$i['JobStanje'] })
            Agent    = $(if ($i['Agent'] -is [System.DBNull]) { '' } else { ([string]$i['Agent']).Trim() })
            Edition  = [int]$i['Edicija']
            Count    = [int]$i['Ukljuceno']
            Total    = [int]$i['Ukupno']
            Today    = [int]$i['Danas']
        }
        $en = @{}
        foreach ($r in $ds.Tables[1].Rows) { $en[([string]$r['Korisnik']).Trim().ToLower()] = $true }
        $state.AutoEnabled = $en

        $lines = New-Object System.Collections.ArrayList
        foreach ($r in $ds.Tables[2].Rows) {
            $l = ([datetime]$r['adVrijeme']).ToString('dd.MM. HH:mm') + '   ' + ([string]$r['acLogin']).Trim()
            $h = ([string]$r['acHost']).Trim()
            if ($h) { $l += "  @  $h" }
            if ($r['anMinutaNeaktivan'] -isnot [System.DBNull]) { $l += "   (neaktivan $(Format-Idle $r['anMinutaNeaktivan']))" }
            $res = ([string]$r['acRezultat']).Trim()
            if ($res -and $res -ne 'OK') { $l += "   GREŠKA: $res" }
            [void]$lines.Add($l)
        }
        $state.AutoLog = $lines
        $state.AutoInstalled = $true

        if (-not $wasDirty) {
            $sAutoMin.Text = $state.AutoSrv.Min
            $sAutoOd.Text  = $state.AutoSrv.Od
            $sAutoDo.Text  = $state.AutoSrv.Do
        }
    }
    Update-AutoRows
    Update-AutoPanel
}

# Izvrsi jednu izmjenu serverske odjave. $params = @{ '@ime' = vrijednost } (vrijednosti vec castovane u .NET tip).
# Vraca $true ako je upis uspio; rezultat (ExecuteScalar) je u $state.AutoRes.
function Invoke-AutoSql([string]$sql, $params, [string]$what) {
    $state.AutoArgs = @{ Sql = $sql; Params = $params }
    $state.AutoRes  = $null
    Set-Busy $sWin $true
    Set-Msg $sStatus 'Upisujem podešavanje serverske odjave...' 'muted'
    Flush-UI $sWin
    try {
        Use-Sql {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $state.AutoArgs.Sql
            $cmd.CommandTimeout = 30
            foreach ($p in $state.AutoArgs.Params.GetEnumerator()) { [void]$cmd.Parameters.AddWithValue($p.Key, $p.Value) }
            $state.AutoRes = $cmd.ExecuteScalar()
        }
        return $true
    }
    catch {
        Write-AuditLog "AUTO    [$($state.Conn.Server) / $($state.Conn.Database)]  NEUSPJELO ($what): $($_.Exception.Message)"
        Set-Msg $sStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
        return $false
    }
    finally {
        Set-Busy $sWin $false
    }
}

# "7", "07", "7:30", "07.30" -> TimeSpan; neispravno -> $null
function ConvertTo-AutoTime([string]$t) {
    if ($t.Trim() -notmatch '^(\d{1,2})(?:[:.](\d{2}))?$') { return $null }
    $h = [int]$Matches[1]
    $m = if ($Matches[2]) { [int]$Matches[2] } else { 0 }
    if ($h -gt 23 -or $m -gt 59) { return $null }
    return [TimeSpan]::new($h, $m, 0)
}

# Upit 4 - glavni prekidac (ukljucivanje uz potvrdu, iskljucivanje odmah - to je bezbjedan smjer)
function Invoke-AutoMaster([bool]$on) {
    if (-not $Perm.Auto -or $state.AutoInstalled -ne $true -or $null -eq $state.Conn) { return }
    $srv = $state.AutoSrv
    if ([bool]$srv.Master -eq $on) { return }
    if ($on) {
        $msg = "Uključiti serversku odjavu u bazi '$($state.Conn.Database)' na serveru '$($state.Conn.Server)'?`r`n`r`n" +
               "Job na serveru će odjavljivati korisnike sa uključenom serverskom odjavom koji su bez aktivnosti duže od $($srv.Min) min, " +
               "u periodu od $($srv.Od) do $($srv.Do) (vrijeme servera). Sada je uključena za $($srv.Count) od $($srv.Total) korisnika." +
               "`r`n`r`nKorisnik koji upravo izvršava upit ili ima otvorenu transakciju se preskače. " +
               'Odjava radi na serveru, i kad ova aplikacija nije pokrenuta.'
        $problem = Get-AutoJobProblem
        if ($problem) { $msg += "`r`n`r`nPAŽNJA: $problem. Dok se to ne riješi, niko neće biti odjavljen." }
        if (-not (Show-Confirm $sWin 'Serverska odjava' $msg 'Uključi' $false)) { return }
    }
    if (-not (Invoke-AutoSql $sqlAutoMaster @{ '@val' = [bool]$on; '@who' = [string]$WinUser } 'glavni prekidac')) { return }
    $txt = if ($on) { 'UKLJUCENA' } else { 'ISKLJUCENA' }
    Write-AuditLog "AUTO    [$($state.Conn.Server) / $($state.Conn.Database)]  glavni prekidac: serverska odjava $txt"
    Update-AutoState
    if ($on) { Set-Msg $sStatus 'Serverska odjava je uključena.' 'ok' }
    else     { Set-Msg $sStatus 'Serverska odjava je isključena: niko se ne odjavljuje automatski (izbor po korisnicima ostaje sačuvan).' 'ok' }
}

# Upit 5 - neaktivnost i period
function Invoke-AutoSave {
    if (-not $Perm.Auto -or $state.AutoInstalled -ne $true -or $null -eq $state.Conn) { return }
    $min = 0
    if (-not [int]::TryParse($sAutoMin.Text.Trim(), [ref]$min) -or $min -lt 5 -or $min -gt 1440) {
        Set-Msg $sStatus 'Neaktivnost: unesi broj minuta od 5 do 1440 (24 h).' 'err'; $sAutoMin.Focus(); return
    }
    $od = ConvertTo-AutoTime $sAutoOd.Text
    if ($null -eq $od) { Set-Msg $sStatus 'Period "od": unesi vrijeme, npr. 07:00.' 'err'; $sAutoOd.Focus(); return }
    $do = ConvertTo-AutoTime $sAutoDo.Text
    if ($null -eq $do) { Set-Msg $sStatus 'Period "do": unesi vrijeme, npr. 15:00.' 'err'; $sAutoDo.Focus(); return }
    if ($od -ge $do)   { Set-Msg $sStatus 'Period: vrijeme "od" mora biti prije vremena "do" (u istom danu).' 'err'; $sAutoOd.Focus(); return }

    $odT = ([TimeSpan]$od).ToString('hh\:mm')
    $doT = ([TimeSpan]$do).ToString('hh\:mm')
    $old = "$($state.AutoSrv.Min) min, $($state.AutoSrv.Od) - $($state.AutoSrv.Do)"
    $params = @{ '@min' = [int]$min; '@od' = [TimeSpan]$od; '@do' = [TimeSpan]$do; '@who' = [string]$WinUser }
    if (-not (Invoke-AutoSql $sqlAutoSettings $params 'podesavanja')) { return }
    Write-AuditLog "AUTO    [$($state.Conn.Server) / $($state.Conn.Database)]  podesavanja: $min min, $odT - $doT  (bilo: $old)"
    $sAutoMin.Text = [string]$min; $sAutoOd.Text = $odT; $sAutoDo.Text = $doT     # zapis kakav ce doci sa servera
    Update-AutoState
    Set-Msg $sStatus "Sačuvano: odjava poslije $min min bez aktivnosti, od $odT do $doT (vrijeme servera)." 'ok'
}

# Upit 7 - svi korisnici odjednom (uz potvrdu)
function Invoke-AutoAll([bool]$on) {
    if (-not $Perm.Auto -or $state.AutoInstalled -ne $true -or $null -eq $state.Conn) { return }
    $srv = $state.AutoSrv
    $where = "u bazi '$($state.Conn.Database)' na serveru '$($state.Conn.Server)'"
    if ($on) {
        $msg = "Uključiti serversku odjavu za SVE korisnike Pantheona $where?`r`n`r`n" +
               "Odnosi se na sve korisnike ($($srv.Total)), i na one koji trenutno nisu prijavljeni. " +
               "Nalog sa kojim radi ovaj alat ($LoginUser) se preskače.`r`n`r`n" +
               'Pojedinačne korisnike poslije možeš isključiti klikom na kolonu Serverska odjava.'
        if ($srv.Master) {
            $msg += "`r`n`r`nPAŽNJA: glavni prekidač je uključen. Korisnici koji su bez aktivnosti duže od $($srv.Min) min " +
                    'biće odjavljeni već pri sljedećem pokretanju joba (u roku od nekoliko minuta)'
            $msg += if ($srv.InPeriod) { '.' } else { ", čim počne period $($srv.Od) - $($srv.Do)." }
        } else {
            $msg += "`r`n`r`nGlavni prekidač je isključen, pa odjava počinje tek kad ga uključiš."
        }
        $yes = 'Uključi svima'
        $danger = [bool]$srv.Master
    } else {
        $msg = "Isključiti serversku odjavu za sve korisnike $where?`r`n`r`n" +
               'Svi korisnici postaju isključeni, a dosadašnji izbor po korisnicima se gubi. ' +
               'Ako želiš samo privremeno da zaustaviš odjavu, isključi glavni prekidač.'
        $yes = 'Isključi svima'
        $danger = $false
    }
    if (-not (Show-Confirm $sWin 'Serverska odjava - svi korisnici' $msg $yes $danger)) { return }

    $params = @{ '@val' = [bool]$on; '@who' = [string]$WinUser; '@self' = [string]$LoginUser }
    if (-not (Invoke-AutoSql $sqlAutoAll $params 'svi korisnici')) { return }
    $n = 0
    if ($null -ne $state.AutoRes -and $state.AutoRes -isnot [System.DBNull]) { $n = [int]$state.AutoRes }
    $txt = if ($on) { 'UKLJUCENA' } else { 'ISKLJUCENA' }
    Write-AuditLog "AUTO    [$($state.Conn.Server) / $($state.Conn.Database)]  svi korisnici: serverska odjava $txt (izmijenjeno zapisa: $n)"
    Update-AutoState
    $summary = if ($on) { 'Serverska odjava je uključena za sve korisnike' } else { 'Serverska odjava je isključena za sve korisnike' }
    if ($state.AutoSrv) { $summary += " (uključena za $($state.AutoSrv.Count) od $($state.AutoSrv.Total))" }
    if ($on -and $state.AutoSrv -and -not $state.AutoSrv.Master) { $summary += '. Glavni prekidač je isključen, pa se još ne primjenjuje' }
    Set-Msg $sStatus ($summary + '.') 'ok'
}

# Upit 6 - jedan korisnik (klik na celiju Auto-odjava; bez potvrde, prekidac se lako vrati)
function Invoke-AutoToggleUser($drv) {
    if (-not $Perm.Auto -or $null -eq $drv) { return }
    if ($state.AutoInstalled -ne $true -or $null -eq $state.Conn) { return }
    $login = ([string]$drv['Korisnik']).Trim()
    if ($drv['IdKorisnika'] -is [System.DBNull]) {
        Set-Msg $sStatus "$login nije korisnik Pantheona (nema ga u tPA_User), pa se serverska odjava na njega ne odnosi." 'err'
        return
    }
    $on   = -not [bool]$drv['AutoOn']
    $ime  = ([string]$drv['ImePrezime']).Trim()
    $who  = if ($ime) { "$login ($ime)" } else { $login }
    $idle = [long]0
    if ($drv['Neaktivno'] -isnot [System.DBNull]) { $idle = [long]$drv['Neaktivno'] }

    $params = @{ '@val' = [bool]$on; '@who' = [string]$WinUser; '@login' = [string]$login }
    if (-not (Invoke-AutoSql $sqlAutoUser $params "korisnik $login")) { return }
    $txt = if ($on) { 'UKLJUCENA' } else { 'ISKLJUCENA' }
    Write-AuditLog "AUTO    [$($state.Conn.Server) / $($state.Conn.Database)]  korisnik $($who): serverska odjava $txt"
    Update-AutoState

    $msg = "Serverska odjava za $who je " + $(if ($on) { 'uključena.' } else { 'isključena.' })
    $srv = $state.AutoSrv
    if ($on -and $srv) {
        if (-not $srv.Master) { $msg += ' Glavni prekidač je isključen, pa se još ne primjenjuje.' }
        elseif ($srv.InPeriod -and $idle -ge $srv.MinInt) {
            $msg += " Bez aktivnosti je $(Format-Idle $idle), pa će biti odjavljen pri sljedećem pokretanju joba."
        }
    }
    Set-Msg $sStatus $msg 'ok'
}

# ---------- Precice na tastaturi ----------
# Vraca $true ako je taster obradjen.
function Invoke-SShortcut($e) {
    $key  = $e.Key
    $ctrl = Test-CtrlDown
    $fe   = [System.Windows.Input.Keyboard]::FocusedElement
    $inText = Test-TextFocus

    if ($key -eq 'F5' -or ($ctrl -and $key -eq 'R')) { Update-Sessions; return $true }
    if ($ctrl -and $key -eq 'F') { $sSearch.Focus(); $sSearch.SelectAll(); return $true }
    if ($key -eq 'Return' -and ($fe -eq $sServer -or $fe -eq $sDb)) { Update-Sessions; return $true }
    if ($key -eq 'Return' -and ($fe -eq $sAutoMin -or $fe -eq $sAutoOd -or $fe -eq $sAutoDo)) { Invoke-AutoSave; return $true }
    if ($key -eq 'Escape') {
        if (($fe -is [System.Windows.Controls.ComboBox]) -and $fe.IsDropDownOpen) { return $false }
        Clear-Filters; return $true
    }
    # Dok kucas u polju, Ctrl+A / Delete itd. rade kao obicno u polju
    if ($inText) { return $false }

    if ($ctrl -and $key -eq 'A') { Set-VisibleChecked $true; return $true }
    if ($ctrl -and $key -eq 'D') { Clear-AllChecked; return $true }
    if ($ctrl -and $key -eq 'I') { Invoke-InvertVisible; return $true }
    if ($key -eq 'Delete' -and -not $ctrl) { Invoke-KillSelected; return $true }
    if ($key -eq 'Space' -and $sGrid.IsKeyboardFocusWithin) {
        $item = $sGrid.SelectedItem
        if ($item) { Set-Check $item (-not ([bool]$item['Oznaci'])); Update-Counter }
        return $true
    }
    return $false
}

# ---------- Eventi prozora Sesije ----------
$sBtnRefresh.Add_Click({ Invoke-RefreshTab })
Set-CerExportButton $sWin $sBtnExport { Invoke-ExportTab } { Invoke-ExportTabPdf }
$sWin.FindName('BtnMail').Add_Click({ Invoke-MailTab })
$sBtnTheme.Add_Click({ Switch-AppTheme })
$sBtnKill.Add_Click({ Invoke-KillSelected })
$sBtnNone.Add_Click({ Clear-AllChecked })
$sBtnLeast.Add_Click({
    $state.Least = -not $state.Least
    Update-LeastButton
    Set-GridFilter
})
$sBtnClearAll.Add_Click({ Clear-Filters })

# Filteri
$sSearch.Add_TextChanged({ if (-not $state.Busy) { Set-GridFilter } else { Update-ClearButtons } })
$sIdle.Add_TextChanged({   if (-not $state.Busy) { Set-GridFilter } else { Update-ClearButtons } })
$sTopN.Add_TextChanged({   if ($state.Least -and -not $state.Busy) { Set-GridFilter } })
$sCmbApp.Add_SelectionChanged({ if (-not $state.Busy) { Set-GridFilter } else { Update-ClearButtons } })

# Samo cifre u numerickim poljima
$digitsOnly = {
    param($sender, $e)
    foreach ($ch in $e.Text.ToCharArray()) {
        if (-not [char]::IsDigit($ch)) { $e.Handled = $true; return }
    }
}
$sIdle.Add_PreviewTextInput($digitsOnly)
$sTopN.Add_PreviewTextInput($digitsOnly)

# X dugmici
$sXSearch.Add_Click({ $sSearch.Clear(); $sSearch.Focus() })
$sXIdle.Add_Click({   $sIdle.Clear();   $sIdle.Focus() })
$sXApp.Add_Click({    $sCmbApp.SelectedIndex = 0 })

# Glavna kvacica u zaglavlju: sve prikazane
$sMaster.Add_Click({
    if ($state.Table) { Set-VisibleChecked ((Get-MasterState) -ne 1) } else { Update-Counter }
})

# Klik na red oznaci SAMO tog korisnika (prethodne oznake se brisu).
# Ctrl+klik dodaje korisnika u oznacene (ili ga uklanja) - tek tako se dobija visestruki izbor.
$sGrid.Add_PreviewMouseLeftButtonDown({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return }
    $clicked = $row.Item
    if ($null -eq $clicked) { return }

    # Klik na celiju Auto-odjava = prekidac za tog korisnika (oznake se ne mijenjaju)
    $cell = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridCell])
    if (($null -ne $cell) -and [object]::ReferenceEquals($cell.Column, $ccAuto)) {
        $e.Handled = $true
        $state.AutoClick = $clicked
        Invoke-Later $sWin { Invoke-AutoToggleUser $state.AutoClick }
        return
    }

    if (Test-CtrlDown) {
        Set-Check $clicked (-not ([bool]$clicked['Oznaci']))
        Update-Counter
        $e.Handled = $true
    }
    else {
        Select-OnlyRow $clicked
    }
})

# Precice: PreviewKeyDown na prozoru (Invoke-XShortcut salje taster kartici koja je otvorena)
$sWin.Add_PreviewKeyDown({
    param($sender, $e)
    if (Invoke-XShortcut $e) { $e.Handled = $true }
})

$sServer.Add_LostFocus({ Save-Config })
$sDb.Add_LostFocus({ Save-Config })

# ---------- Eventi - automatska odjava ----------
$sChkAuto.Add_Click({
    $want = ($sChkAuto.IsChecked -eq $true)
    $sChkAuto.IsChecked = -not $want       # stvarno stanje se prikazuje tek kad se upise na server
    Invoke-AutoMaster $want
})
$sBtnAutoSave.Add_Click({ Invoke-AutoSave })
$sBtnAutoAllOn.Add_Click({ Invoke-AutoAll $true })
$sBtnAutoAllOff.Add_Click({ Invoke-AutoAll $false })

# vrijeme: cifre, : i .
$timeChars = {
    param($sender, $e)
    foreach ($ch in $e.Text.ToCharArray()) {
        if (-not ([char]::IsDigit($ch) -or $ch -eq ':' -or $ch -eq '.')) { $e.Handled = $true; return }
    }
}
$sAutoMin.Add_PreviewTextInput($digitsOnly)
$sAutoOd.Add_PreviewTextInput($timeChars)
$sAutoDo.Add_PreviewTextInput($timeChars)
foreach ($tb in @($sAutoMin, $sAutoOd, $sAutoDo)) {
    $tb.Add_TextChanged({ $sBtnAutoSave.IsEnabled = ($state.AutoInstalled -eq $true) -and (Test-AutoDirty) })
}
Update-AutoPanel

# Pri svakom otvaranju: ocisti filtere i ucitaj otvorenu karticu (ako su server i baza upisani)
$sWin.Add_IsVisibleChanged({
    param($sender, $e)
    if (-not $sender.IsVisible) { return }
    Invoke-Later $sender {
        Clear-Filters
        Clear-AFilters
        if     (-not $sServer.Text.Trim()) { $sServer.Focus() }
        elseif (-not $sDb.Text.Trim())     { $sDb.Focus() }
        else                               { Open-CurrentTab }
    }
})

# Zatvaranje samo sakriva prozor (da se moze ponovo otvoriti); kad se zatvara glavni prozor, zatvara se stvarno
$sWin.Add_Closing({
    param($sender, $e)
    Save-Config
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $sGrid.ItemsSource = $null
    $state.Table = $null
    $state.Conn  = $null
    $state.AutoInstalled = $null     # serverska odjava se cita ponovo pri sljedecem otvaranju
    $state.AutoSrv       = $null
    Update-AutoPanel
    $aGrid.ItemsSource = $null       # kartica Automatska odjava (Pantheon)
    $state.ATable = $null
    $state.AConn  = $null
    $lGrid.ItemsSource = $null       # kartica Serverske odjave danas
    $state.LTable = $null
    $state.LConn  = $null
    $lCount.Text  = ''
    $sender.Hide()
    Show-Home
})

# ---------- Plocica "Sesije i odjava" u Launcheru ----------
$mBtnSess.Add_Click({
    if (-not $Perm.Sesije) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    Show-ToolWindow $sWin        # samostalan prozor; lozinka se uzima iz glavnog prozora
})
