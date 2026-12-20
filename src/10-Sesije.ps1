
# =====================================================================
#  PROZOR "SESIJE"
# =====================================================================
$sessionsXaml = Get-CerText 'xaml\sessions.xaml'

$sWin = New-WpfWindow $sessionsXaml
Add-Chrome $sWin

$sLogo       = $sWin.FindName('LogoS')
$sSubTitle   = $sWin.FindName('SubTitle')
$sServer     = $sWin.FindName('TxtServer')
$sDb         = $sWin.FindName('TxtDb')
$sBtnRefresh = $sWin.FindName('BtnRefresh')
$sSearch     = $sWin.FindName('TxtSearch')
$sXSearch    = $sWin.FindName('XSearch')
$sCmbApp     = $sWin.FindName('CmbApp')
$sXApp       = $sWin.FindName('XApp')
$sIdle       = $sWin.FindName('TxtIdle')
$sXIdle      = $sWin.FindName('XIdle')
$sBtnLeast   = $sWin.FindName('BtnLeast')
$sTopN       = $sWin.FindName('TxtTopN')
$sBtnClearAll = $sWin.FindName('BtnClearAll')
$sGrid       = $sWin.FindName('SessGrid')
$sCount      = $sWin.FindName('CountText')
$sBtnNone    = $sWin.FindName('BtnNone')
$sBtnKill    = $sWin.FindName('BtnKill')
$sStatus     = $sWin.FindName('StatusText')
$sAutoPanel     = $sWin.FindName('AutoPanel')
$sChkAuto       = $sWin.FindName('ChkAuto')
$sAutoMin       = $sWin.FindName('TxtAutoMin')
$sAutoOd        = $sWin.FindName('TxtAutoOd')
$sAutoDo        = $sWin.FindName('TxtAutoDo')
$sBtnAutoSave   = $sWin.FindName('BtnAutoSave')
$sBtnAutoAllOn  = $sWin.FindName('BtnAutoAllOn')
$sBtnAutoAllOff = $sWin.FindName('BtnAutoAllOff')
$sAutoInfo      = $sWin.FindName('AutoInfo')
$sTabs          = $sWin.FindName('MainTabs')
$sTabAuto       = $sWin.FindName('TabAuto')
$sTabLog        = $sWin.FindName('TabLog')
$sBtnExport     = $sWin.FindName('BtnExport')
$sBtnTheme      = $sWin.FindName('BtnThemeS')
$lGrid          = $sWin.FindName('LogGrid')
$lCount         = $sWin.FindName('CountTextL')
$lStatus        = $sWin.FindName('StatusTextL')

# znak Cer IT je vektorski (stil BrandLogo)
$sSubTitle.Text = "Nalog: $LoginUser (Windows, netonly)    |    Licenca: $RoleName"
$sTopN.Text   = [string]$DefaultTopN
$sServer.Text = $cfg.Server
$sDb.Text     = $cfg.Database
[void]$sCmbApp.Items.Add('Sve aplikacije')
$sCmbApp.SelectedIndex = 0

$sXSearch.ToolTip = 'Očisti polje'
$sXApp.ToolTip    = 'Očisti polje'
$sXIdle.ToolTip   = 'Očisti polje'
$sSearch.ToolTip  = "Traži po ID-u, korisničkom imenu, imenu i prezimenu, kodu operatera, računaru i aplikaciji."
$sIdle.ToolTip    = "Samo korisnici čija je zadnja aktivnost (na bilo kojoj njihovoj sesiji) prije najmanje toliko minuta.`nNpr. 120 = 2 sata, 480 = 8 sati."
$sBtnLeast.ToolTip = "Prikazuje N korisnika koji su najduže bez aktivnosti (zadnja komanda na bilo kojoj njihovoj sesiji).`nPri istoj neaktivnosti ispred je korisnik sa manje CPU-a."
$sTopN.ToolTip    = "Koliko najmanje aktivnih korisnika se prikazuje (podrazumijevano $DefaultTopN, config.ini -> NajmanjeAktivni)."
$sChkAuto.ToolTip       = "Glavni prekidač serverske odjave (upisuje se u bazu, važi za sve).`nKad je isključen, niko se ne odjavljuje automatski, a izbor po korisnicima ostaje sačuvan."
$sAutoMin.ToolTip       = "Korisnik sa uključenom serverskom odjavom se odjavljuje kad je duže od toliko minuta bez aktivnosti`nna svim svojim sesijama. Najmanje 5, najviše 1440 (24 h)."
$sAutoOd.ToolTip        = 'Serverska odjava radi samo u ovom periodu (vrijeme servera), npr. 07:00 - 15:00.'
$sAutoDo.ToolTip        = $sAutoOd.ToolTip
$sBtnAutoSave.ToolTip   = 'Upiši neaktivnost i period u bazu (Enter u polju radi isto).'
$sBtnAutoAllOn.ToolTip  = 'Uključi serversku odjavu za sve korisnike Pantheona (i one koji trenutno nisu prijavljeni).'
$sBtnAutoAllOff.ToolTip = 'Isključi serversku odjavu za sve korisnike.'
if (-not $Perm.Auto) {
    # bez prava na automatsku odjavu: samo kartica Sesije (rucna odjava)
    Show-Visible $sAutoPanel $false
    Show-Visible $sTabAuto $false
    Show-Visible $sTabLog $false
}
$sBtnRefresh.ToolTip = 'Osvježi trenutnu karticu (F5).'
$sBtnExport.ToolTip  = "Izvoz tabele sa trenutne kartice u Excel (.xlsx), kako je prikazana: filteri, sortiranje, kolone.`nCtrl+E"

# ---------- SQL ----------
# Upit 1 [READ] - JEDAN RED PO KORISNIKU (login_name) u trenutnoj bazi.
# ses  = pojedinacne korisnicke sesije iz sys.dm_exec_sessions (is_user_process = 1, bez sesije ove aplikacije),
#        cija je trenutna baza ova baza (database_id = DB_ID(), SQL Server 2012+).
#        Za tudje sesije nalog treba VIEW SERVER STATE, za KILL ALTER ANY CONNECTION (sysadmin / processadmin).
# grp  = grupisanje po login_name: broj sesija, racunari i aplikacije (spisak razlicitih), zadnja komanda
#        (MAX(last_request_start_time): i SELECT se racuna), minuta od zadnje komande
#        (0 ako neka od njegovih sesija upravo izvrsava upit), otvorene transakcije i ukupan CPU.
# Na kraju se dodaju ID, ime i prezime i kod operatera (acCerPub) iz tPA_User
# (OUTER APPLY TOP 1 da se red nikad ne udvostruci).
$sqlList = @"
;WITH ses AS (
    SELECT s.session_id,
           s.login_name,
           s.host_name,
           LTRIM(RTRIM(s.program_name))     AS program_name,
           COALESCE(s.last_request_start_time, s.login_time) AS last_batch,
           s.open_transaction_count         AS open_tran,
           s.status,
           s.cpu_time                       AS cpu
    FROM sys.dm_exec_sessions s
    WHERE s.is_user_process = 1
      AND s.database_id = DB_ID()
      AND s.session_id <> @@SPID
),
grp AS (
    SELECT
        s.login_name,
        COUNT(*) AS BrojSesija,
        STUFF((SELECT DISTINCT ', ' + x.host_name
               FROM ses x WHERE x.login_name = s.login_name
               FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, '') AS Racunar,
        STUFF((SELECT DISTINCT ', ' + x.program_name
               FROM ses x WHERE x.login_name = s.login_name
               FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 2, '') AS Aplikacija,
        MAX(s.last_batch) AS PoslKomanda,
        CASE WHEN MAX(CASE WHEN s.status = 'running' THEN 1 ELSE 0 END) = 1 THEN 0
             ELSE DATEDIFF(MINUTE, MAX(s.last_batch), GETDATE()) END AS Neaktivno,
        SUM(s.open_tran)               AS OtvTran,
        SUM(CAST(s.cpu AS bigint))     AS CPU
    FROM ses s
    GROUP BY s.login_name
)
SELECT
    CAST(0 AS bit)   AS Oznaci,
    u.anUserId       AS IdKorisnika,
    g.login_name     AS Korisnik,
    u.acSubject      AS ImePrezime,
    u.acCerPub       AS KodOperatera,
    g.BrojSesija,
    g.Racunar,
    g.Aplikacija,
    g.PoslKomanda,
    g.Neaktivno,
    g.OtvTran,
    g.CPU
FROM grp g
    OUTER APPLY (SELECT TOP 1 t.anUserId, t.acSubject, LTRIM(RTRIM(t.acCerPub)) AS acCerPub
                 FROM tPA_User t
                 WHERE t.acUserId = g.login_name) u
ORDER BY g.Neaktivno DESC, g.login_name;
"@

# Pri odjavi se sesije korisnika citaju ISKNOVA (da se obuhvate i nove, a nestale preskoce)
$sqlUserSpids = @"
SELECT session_id, COALESCE(last_request_start_time, login_time) AS last_batch
FROM sys.dm_exec_sessions
WHERE login_name = @login
  AND database_id = DB_ID()
  AND is_user_process = 1
  AND session_id <> @@SPID;
"@

# ---------- SQL - automatska odjava ----------
# Podesavanja su u bazi (SETUP_-_Automatska_odjava_korisnika.sql): _AutoKill_Postavke (glavni prekidac, minuti,
# period), _AutoKill_Korisnici (ukljuceno po korisniku, anUserId iz tPA_User) i _AutoKill_Log (odjave koje je uradio job).
# Aplikacija samo cita i upisuje podesavanja; odjavu radi SQL Agent job na serveru (procedura _AutoKill_Izvrsi),
# pa radi i kad aplikacija nije pokrenuta. Korisnik se ukljucuje/iskljucuje po loginu (svi njegovi redovi u tPA_User),
# isto kao sto ga prepoznaje procedura. Bez eksplicitnih transakcija.
$AutoJobName = 'Pantheon - Automatska odjava neaktivnih korisnika'     # isti naziv kao u SETUP skripti

# Upit 3 [READ] - stanje: 1) podesavanja, job i brojevi  2) loginovi sa ukljucenom odjavom  3) zadnje odjave.
# Ako tabele ne postoje (SETUP nije pokrenut), vraca samo Instalirano = 0. Job i SQL Agent se citaju u TRY,
# jer za msdb / sys.dm_server_services nalog mozda nema prava (tada je stanje nepoznato, a ne greska).
$sqlAutoState = Get-CerText 'sql\AutoState.sql'

# Upit 4 [UPDATE] - glavni prekidac
$sqlAutoMaster = Get-CerText 'sql\AutoMaster.sql'

# Upit 5 [UPDATE] - neaktivnost (min) i period
$sqlAutoSettings = Get-CerText 'sql\AutoSettings.sql'

# Upit 6 [UPDATE/INSERT] - jedan korisnik (po loginu). Vraca broj izmijenjenih zapisa.
$sqlAutoUser = Get-CerText 'sql\AutoUser.sql'

# Upit 7 [UPDATE/INSERT] - svi korisnici iz tPA_User (i oni koji trenutno nisu prijavljeni).
# Pri ukljucivanju se preskace nalog sa kojim radi ovaj alat (@self). Vraca broj izmijenjenih zapisa.
$sqlAutoAll = Get-CerText 'sql\AutoAll.sql'

# ---------- Kolone tabele (pravimo ih jednom) ----------
function New-TextColumn($spec, $win) {
    $col = New-Object System.Windows.Controls.DataGridTextColumn
    $col.Header = $spec.Head
    $b = New-Object System.Windows.Data.Binding($spec.Path)
    $b.Mode = [System.Windows.Data.BindingMode]::OneWay
    if ($spec.Fmt) { $b.StringFormat = $spec.Fmt }
    $col.Binding = $b
    $col.Width = New-Object System.Windows.Controls.DataGridLength($spec.W, [System.Windows.Controls.DataGridLengthUnitType]::Star)
    $col.MinWidth = 50
    $col.ElementStyle = $win.FindResource($spec.Cell)
    $col.HeaderStyle  = $win.FindResource($spec.Hdr)
    if ($spec.Sort) { $col.SortMemberPath = $spec.Sort }
    return $col
}

$specS = @(
    @{ Key = 'IdKorisnika'; Path = 'IdKorisnika'; Head = 'ID korisnika';      W = 0.8; Cell = 'CellCenter';   Hdr = 'HdrCenter' },
    @{ Key = 'Korisnik';    Path = 'Korisnik';    Head = 'Korisnik';          W = 1.1; Cell = 'CellLeft';     Hdr = 'HdrLeft' },
    @{ Key = 'ImePrezime';  Path = 'ImePrezime';  Head = 'Ime i prezime';     W = 1.8; Cell = 'CellLeft';     Hdr = 'HdrLeft' },
    @{ Key = 'KodOperatera'; Path = 'KodOperatera'; Head = 'Kod operatera';   W = 0.9; Cell = 'CellCenter';   Hdr = 'HdrCenter' },
    @{ Key = 'BrojSesija';  Path = 'BrojSesija';  Head = 'Br. sesija';        W = 0.8; Cell = 'CellCenter';   Hdr = 'HdrCenter' },
    @{ Key = 'Racunar';     Path = 'Racunar';     Head = 'Računar';           W = 1.5; Cell = 'CellLeft';     Hdr = 'HdrLeft' },
    @{ Key = 'Aplikacija';  Path = 'Aplikacija';  Head = 'Aplikacija';        W = 1.7; Cell = 'CellLeft';     Hdr = 'HdrLeft' },
    @{ Key = 'PoslKomanda'; Path = 'PoslKomanda'; Head = 'Zadnja komanda';    W = 1.3; Cell = 'CellCenter';   Hdr = 'HdrCenter'; Fmt = 'dd.MM. HH:mm:ss' },
    @{ Key = 'Neaktivno';   Path = 'AktText';     Head = 'Zadnja aktivnost';  W = 2.4; Cell = 'CellActivity'; Hdr = 'HdrLeft';   Sort = 'Neaktivno' },
    @{ Key = 'CPU';         Path = 'CPU';         Head = 'CPU (ms)';          W = 1.1; Cell = 'CellRight';    Hdr = 'HdrRight';  Fmt = 'N0' },
    @{ Key = 'OtvTran';     Path = 'OtvTran';     Head = 'Otv. tran.';        W = 0.8; Cell = 'CellCenter';   Hdr = 'HdrCenter' }
)

# prva kolona = kvacica; u zaglavlju je glavna kvacica (sve prikazane)
$sMaster = New-Object System.Windows.Controls.CheckBox
$sMaster.IsThreeState = $true
$sMaster.IsChecked = $false
$sMaster.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
$sMaster.ToolTip = 'Označi / poništi sve prikazane'
$state.SMaster = $sMaster

$ccS = New-Object System.Windows.Controls.DataGridTemplateColumn
$ccS.Header = $sMaster
$ccS.CellTemplate = $sWin.FindResource('CheckCell')
$ccS.Width = New-Object System.Windows.Controls.DataGridLength(54)
$ccS.CanUserSort = $false
$ccS.CanUserResize = $false
$ccS.CanUserReorder = $false
$ccS.HeaderStyle = $sWin.FindResource('HdrCenter')
[void]$sGrid.Columns.Add($ccS)

foreach ($sp in $specS) {
    if ($VisibleColumns -contains $sp.Key) { [void]$sGrid.Columns.Add((New-TextColumn $sp $sWin)) }
}

# zadnja kolona = automatska odjava (prekidac po korisniku, klik na celiju ga mijenja).
# Ne zavisi od config.ini -> Kolone; vidi se samo kad je automatska odjava instalirana u bazi.
$ccAuto = New-Object System.Windows.Controls.DataGridTemplateColumn
$ccAuto.Header = 'Serverska odjava'
$ccAuto.CellTemplate = $sWin.FindResource('AutoCell')
$ccAuto.Width = New-Object System.Windows.Controls.DataGridLength(1.6, [System.Windows.Controls.DataGridLengthUnitType]::Star)
$ccAuto.MinWidth = 150
$ccAuto.SortMemberPath = 'AutoSort'
$ccAuto.CanUserReorder = $false
$ccAuto.HeaderStyle = $sWin.FindResource('HdrLeft')
$ccAuto.Visibility = [System.Windows.Visibility]::Collapsed
[void]$sGrid.Columns.Add($ccAuto)
[void]$ExportExtra.Add([pscustomobject]@{ Col = $ccAuto; Path = 'AutoText' })

# ---------- Oznacavanje (kvacice) ----------
function Set-Check($drv, $value) {
    $drv['Oznaci'] = $value
    try { $drv.EndEdit() } catch { }
}

function Get-VisibleRows {          # redovi koje filteri trenutno prikazuju
    $list = New-Object System.Collections.ArrayList
    if ($state.Table) { foreach ($drv in $state.Table.DefaultView) { [void]$list.Add($drv) } }
    return ,$list
}

function Get-CheckedRows {          # oznaceni medju prikazanim redovima
    $list = New-Object System.Collections.ArrayList
    foreach ($drv in (Get-VisibleRows)) {
        if ($drv['Oznaci'] -eq $true) { [void]$list.Add($drv) }
    }
    return ,$list
}

function Get-MasterState {          # 0 = nijedna, 1 = sve, 2 = neke
    $vis = Get-VisibleRows
    if ($vis.Count -eq 0) { return 0 }
    $c = 0
    foreach ($d in $vis) { if ($d['Oznaci'] -eq $true) { $c++ } }
    if ($c -eq 0) { return 0 }
    if ($c -eq $vis.Count) { return 1 }
    return 2
}

function Get-TopN {
    $n = 0
    if ([int]::TryParse($sTopN.Text.Trim(), [ref]$n) -and $n -gt 0) { return $n }
    return $DefaultTopN
}

function Update-Counter {
    if ($state.Table) {
        $shown   = $state.Table.DefaultView.Count
        $total   = $state.Table.Rows.Count
        $checked = (Get-CheckedRows).Count
        $txt = "Prikazano: $shown / $total korisnika    |    Označeno: $checked"
        if ($state.Least) { $txt += "    |    Najmanje aktivni: $(Get-TopN)" }
        $sCount.Text = $txt
    } else {
        $sCount.Text = ''
    }
    $st = Get-MasterState
    if     ($st -eq 1) { $sMaster.IsChecked = $true }
    elseif ($st -eq 2) { $sMaster.IsChecked = $null }
    else               { $sMaster.IsChecked = $false }
}

# Klik na red: samo taj korisnik ostaje oznacen (prethodne oznake se brisu, i one skrivene filterom)
function Select-OnlyRow($drv) {
    foreach ($v in (Get-VisibleRows)) {
        if (($v['Oznaci'] -eq $true) -and -not [object]::ReferenceEquals($v, $drv)) { Set-Check $v $false }
    }
    if ($state.Table) { foreach ($r in $state.Table.Rows) { if ($r['Oznaci'] -eq $true) { $r['Oznaci'] = $false } } }
    Set-Check $drv $true
    Update-Counter
}

function Set-VisibleChecked($value) {
    foreach ($drv in (Get-VisibleRows)) { Set-Check $drv $value }
    Update-Counter
}

function Clear-AllChecked {
    if ($state.Table) { foreach ($drv in $state.Table.DefaultView) { Set-Check $drv $false } }
    if ($state.Table) { foreach ($r in $state.Table.Rows) { $r['Oznaci'] = $false } }
    Update-Counter
}

function Invoke-InvertVisible {
    foreach ($drv in (Get-VisibleRows)) { Set-Check $drv (-not ([bool]$drv['Oznaci'])) }
    Update-Counter
}

# ---------- Podaci o korisnicima ----------
function Get-LoadedText {           # "Ucitano sesija: N, korisnika: M"
    if (-not $state.Table) { return '' }
    $users = $state.Table.Rows.Count
    $sessions = 0
    foreach ($r in $state.Table.Rows) { $sessions += [long]$r['BrojSesija'] }
    return "Učitano sesija: $sessions, korisnika: $users"
}

# N korisnika koji su NAJDUZE bez aktivnosti (zadnja komanda na bilo kojoj njihovoj sesiji).
# Pri istoj neaktivnosti ispred je korisnik sa manjim ukupnim CPU-om.
function Get-LeastActiveUsers($n) {
    $list = foreach ($r in $state.Table.Rows) {
        [pscustomobject]@{ Name = ([string]$r['Korisnik']).Trim(); Idle = [long]$r['Neaktivno']; Cpu = [long]$r['CPU'] }
    }
    return @($list |
        Sort-Object -Property @{ Expression = 'Idle'; Descending = $true }, @{ Expression = 'Cpu'; Descending = $false }, @{ Expression = 'Name'; Descending = $false } |
        Select-Object -First $n | ForEach-Object { $_.Name })
}

# Tekst za kolonu "Zadnja aktivnost": "sada" ili "16:56   (prije 4 h 29 min)"
function Get-ActText($min, $act) {
    if ([long]$min -lt 1) { return 'sada' }
    if ($act -is [System.DateTime]) {
        $nowApprox = $act.AddMinutes([long]$min)
        $abs = if ($act.Date -eq $nowApprox.Date) { $act.ToString('HH:mm') } else { $act.ToString('dd.MM. HH:mm') }
        return "$abs   ($(Format-Ago $min))"
    }
    return (Format-Ago $min)
}

function Get-ActColor($min) {
    if ([long]$min -lt 1) { return 'now' }
    if ([long]$min -ge $IdleStaleMin) { return 'stale' }
    if ([long]$min -ge $IdleWarnMin)  { return 'warn' }
    return ''
}

# ---------- Filteri ----------
function Update-ClearButtons {
    Show-Visible $sXSearch ([bool]$sSearch.Text)
    Show-Visible $sXApp    ($sCmbApp.SelectedIndex -gt 0)
    Show-Visible $sXIdle   ([bool]$sIdle.Text.Trim())
}

function Update-LeastButton {
    if ($state.Least) { $sBtnLeast.Style = $sWin.FindResource('AccentButton') }
    else              { $sBtnLeast.Style = $sWin.FindResource([System.Windows.Controls.Button]) }
}

function Set-GridFilter {
    Update-ClearButtons
    if (-not $state.Table) { return }

    $conds = New-Object System.Collections.ArrayList

    # pretraga po ID-u / korisniku / imenu i prezimenu / kodu operatera / racunaru / aplikaciji
    $t = $sSearch.Text.Trim()
    if ($t) {
        [void]$conds.Add((Get-RowLikeAny @('Korisnik', 'Racunar', 'Aplikacija', 'ImePrezime',
                                           "Convert(KodOperatera, 'System.String')", "Convert(IdKorisnika, 'System.String')") $t))
    }

    # aplikacija (korisnik moze imati vise aplikacija, pa se trazi sadrzaj)
    if ($sCmbApp.SelectedIndex -gt 0) {
        $ap = ConvertTo-LikeLiteral ([string]$sCmbApp.SelectedItem)
        [void]$conds.Add("Aplikacija LIKE '%$ap%'")
    }

    # neaktivan od N minuta (zadnja aktivnost korisnika)
    $idle = 0
    if ([int]::TryParse($sIdle.Text.Trim(), [ref]$idle) -and $idle -gt 0) {
        [void]$conds.Add("Neaktivno >= $idle")
    }

    # najmanje aktivni korisnici
    if ($state.Least) {
        $users = Get-LeastActiveUsers (Get-TopN)
        if ($users.Count -gt 0) {
            $in = ($users | ForEach-Object { "'" + $_.Replace("'", "''") + "'" }) -join ','
            [void]$conds.Add("Korisnik IN ($in)")
        }
    }

    $view = $state.Table.DefaultView
    Set-CerRowFilter $view ($conds -join ' AND ')

    # Podrazumijevano: korisnici koji su najduze bez aktivnosti na vrhu.
    # (Sortiranje se postavlja samo pri promjeni rezima, da ne brise sortiranje koje si kliknuo na zaglavlju.)
    $want = if ($state.Least) { 'least' } else { 'default' }
    if ($state.SortMode -ne $want) {
        $view.Sort = 'Neaktivno DESC, Korisnik ASC'
        $state.SortMode = $want
    }

    $state.Anchor = -1
    Update-Counter
}

function Clear-Filters {
    $state.Busy = $true
    $sSearch.Clear()
    $sIdle.Clear()
    if ($sCmbApp.Items.Count -gt 0) { $sCmbApp.SelectedIndex = 0 }
    $state.Least = $false
    Update-LeastButton
    $state.Busy = $false
    Set-GridFilter
}

# ---------- Ucitavanje (SELECT) ----------
function Update-Sessions {
    $server = $sServer.Text.Trim().Replace('"', '')
    $db     = $sDb.Text.Trim()
    $pass   = Get-Pass
    if (-not $server) { Set-Msg $sStatus 'Server nije podešen (Podešavanja - Veza sa serverom).' 'err'; $sServer.Focus(); return }
    if (-not $db)     { Set-Msg $sStatus 'Baza nije podešena (Podešavanja - Veza sa serverom).' 'err'; $sDb.Focus(); return }
    if (-not $pass)   { Set-Msg $sStatus 'Lozinka nije unesena u glavnom prozoru.' 'err'; return }

    $state.Conn = @{ Server = $server; Database = $db; Pass = $pass }
    Save-Config

    # Zapamti koji su korisnici bili oznaceni, da osvjezavanje ne brise oznake
    $keep = @{}
    if ($state.Table) {
        foreach ($r in $state.Table.Rows) {
            if ($r['Oznaci'] -eq $true) { $keep[([string]$r['Korisnik']).Trim().ToLower()] = $true }
        }
    }

    Set-Busy $sWin $true
    Set-Msg $sStatus 'Učitavam korisnike...' 'muted'
    Flush-UI $sWin
    try {
        Use-Sql {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = $sqlList
            $cmd.CommandTimeout = 20
            $dt = New-Object System.Data.DataTable
            $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
            [void]$da.Fill($dt)
            $dt.Columns['Oznaci'].ReadOnly = $false
            $state.Table = $dt
        }

        $dt = $state.Table
        foreach ($def in @(@{ N = 'AktText'; T = [string] }, @{ N = 'AktBoja'; T = [string] },
                           @{ N = 'AutoOn'; T = [bool] }, @{ N = 'AutoStanje'; T = [string] },
                           @{ N = 'AutoText'; T = [string] }, @{ N = 'AutoSort'; T = [int] })) {
            [void]$dt.Columns.Add($def.N, $def.T)
        }
        foreach ($r in $dt.Rows) {
            $min = [long]0
            if ($r['Neaktivno'] -isnot [System.DBNull]) { $min = [Math]::Max([long]0, [long]$r['Neaktivno']) }
            $r['AktText'] = Get-ActText $min $r['PoslKomanda']
            $r['AktBoja'] = Get-ActColor $min
            if ($keep.ContainsKey(([string]$r['Korisnik']).Trim().ToLower())) { $r['Oznaci'] = $true }
        }
        Update-AutoRows      # kolona Auto-odjava (prethodno stanje; svjeze stanje sa servera se cita nize)

        # Lista aplikacija za filter (cuva izbor ako aplikacija i dalje postoji)
        $prev = ''
        if ($sCmbApp.SelectedIndex -gt 0) { $prev = [string]$sCmbApp.SelectedItem }
        $state.Busy = $true
        $sCmbApp.Items.Clear()
        [void]$sCmbApp.Items.Add('Sve aplikacije')
        $apps = @($dt.Rows | ForEach-Object { ([string]$_['Aplikacija']) -split ', ' } |
                  ForEach-Object { $_.Trim() } | Where-Object { $_ } | Sort-Object -Unique)
        foreach ($a in $apps) { [void]$sCmbApp.Items.Add($a) }
        $idx = if ($prev) { $sCmbApp.Items.IndexOf($prev) } else { -1 }
        $sCmbApp.SelectedIndex = if ($idx -ge 0) { $idx } else { 0 }
        $state.Busy = $false

        $sGrid.ItemsSource = $dt.DefaultView
        $state.Anchor = -1
        $state.SortMode = ''
        Set-GridFilter
        Update-AutoState     # automatska odjava: podesavanja sa servera (greska se prikazuje u panelu)
        Set-Msg $sStatus (Get-LoadedText) 'text'
    }
    catch {
        $state.Busy = $false
        Set-Msg $sStatus ("Greška: " + $_.Exception.Message) 'err'
    }
    finally {
        Set-Busy $sWin $false
    }
}

# ---------- Upit 2 [UPDATE] - odjava (KILL) svih sesija oznacenih korisnika ----------
function Invoke-KillSelected {
    if (-not $Perm.Sesije) { return }
    if ($null -eq $state.Table -or $null -eq $state.Conn) {
        Set-Msg $sStatus 'Prvo učitaj korisnike (Osvježi).' 'err'; return
    }

    $targets = New-Object System.Collections.ArrayList
    foreach ($d in (Get-CheckedRows)) {
        [void]$targets.Add([pscustomobject]@{
            Login    = ([string]$d['Korisnik']).Trim()
            Ime      = ([string]$d['ImePrezime']).Trim()
            Kod      = ([string]$d['KodOperatera']).Trim()
            HostName = ([string]$d['Racunar']).Trim()
            Sesija   = [int]$d['BrojSesija']
            OpenTran = [int]$d['OtvTran']
            Idle     = [long]$d['Neaktivno']
            LastAct  = $d['PoslKomanda']
        })
    }
    if ($targets.Count -eq 0) { Set-Msg $sStatus 'Označi bar jednog korisnika (klik na red).' 'err'; return }

    # Potvrda
    $sorted = @($targets | Sort-Object Login)
    $totalSes = 0
    foreach ($t in $sorted) { $totalSes += $t.Sesija }
    $lines = @($sorted | Select-Object -First 12 | ForEach-Object {
        $extra = @(@($_.Ime, $(if ($_.Kod) { "kod $($_.Kod)" })) | Where-Object { $_ })
        $who = if ($extra.Count -gt 0) { "$($_.Login) ($($extra -join ', '))" } else { $_.Login }
        $l = "$who  @  $($_.HostName)  -  sesija: $($_.Sesija)  -  zadnja aktivnost: $(Format-Ago $_.Idle)"
        if ($_.OpenTran -gt 0) { $l += "  [OTVORENA TRANSAKCIJA: $($_.OpenTran)]" }
        $l
    })
    if ($sorted.Count -gt 12) { $lines += "... i još $($sorted.Count - 12)" }
    $withTran = @($sorted | Where-Object { $_.OpenTran -gt 0 }).Count
    $self = @($sorted | Where-Object { $_.Login -eq $LoginUser })
    $msg = "Odjaviti $($sorted.Count) korisnika ($totalSes sesija) iz baze '$($state.Conn.Database)' na serveru '$($state.Conn.Server)'?`r`n`r`n" +
           ($lines -join "`r`n") +
           "`r`n`r`nSve njihove sesije biće odmah prekinute, a nesačuvane transakcije vraćene (rollback)." +
           "`r`nKorisnik koji je u međuvremenu ponovo postao aktivan biće preskočen."
    if ($withTran -gt 0) {
        $msg += "`r`n`r`nPAŽNJA: $withTran od ovih korisnika ima otvorenu transakciju - nesnimljene izmjene će biti izgubljene."
    }
    if ($self.Count -gt 0) {
        $msg += "`r`n`r`nPAŽNJA: među označenima je i nalog $LoginUser sa kojim radi ovaj alat - biće prekinute i sesije tvog SSMS-a."
    }
    if (-not (Show-Confirm $sWin 'Odjava korisnika' $msg 'Odjavi korisnika' $true)) { return }

    $state.Targets = $sorted
    $state.Res = @{ Users = 0; Sessions = 0; Gone = 0; Active = (New-Object System.Collections.ArrayList); Errors = (New-Object System.Collections.ArrayList) }

    Set-Busy $sWin $true
    Set-Msg $sStatus 'Odjavljujem korisnike...' 'muted'
    Flush-UI $sWin
    try {
        Use-Sql {
            param($c)
            foreach ($t in $state.Targets) {
                try {
                    # 1) Sesije korisnika SADA (nove se obuhvataju, nestale preskacu) + njegova najsvjezija komanda
                    $q = $c.CreateCommand()
                    $q.CommandText = $sqlUserSpids
                    [void]$q.Parameters.AddWithValue('@login', [string]$t.Login)
                    $spids = New-Object System.Collections.ArrayList
                    $newest = $null
                    $rd = $q.ExecuteReader()
                    try {
                        while ($rd.Read()) {
                            [void]$spids.Add([int]$rd[0])
                            $lb = $rd[1]
                            if ($lb -isnot [System.DBNull]) {
                                if ($null -eq $newest -or $lb -gt $newest) { $newest = $lb }
                            }
                        }
                    } finally { $rd.Close() }

                    if ($spids.Count -eq 0) { $state.Res.Gone++; continue }

                    # 2) Zastita: korisnik je poslao novu komandu otkad je lista ucitana -> preskoci
                    if (($t.LastAct -is [System.DateTime]) -and ($newest -is [System.DateTime]) -and ($newest -gt $t.LastAct)) {
                        [void]$state.Res.Active.Add($t.Login)
                        continue
                    }

                    # 3) KILL svake sesije (SPID je int, nema SQL injection-a)
                    foreach ($spid in $spids) {
                        try {
                            $k = $c.CreateCommand()
                            $k.CommandText = 'KILL ' + [int]$spid
                            [void]$k.ExecuteNonQuery()
                            $state.Res.Sessions++
                        }
                        catch {
                            $ex = $_.Exception
                            if ($ex.InnerException) { $ex = $ex.InnerException }
                            # 6106 = sesija je u medjuvremenu vec zavrsena - to nije greska
                            if (-not (($ex -is [System.Data.SqlClient.SqlException]) -and ($ex.Number -eq 6106))) {
                                [void]$state.Res.Errors.Add("$($t.Login) (SPID $spid): " + $ex.Message)
                            }
                        }
                    }
                    $state.Res.Users++
                }
                catch {
                    [void]$state.Res.Errors.Add("$($t.Login): " + $_.Exception.Message)
                }
            }
        }
    }
    catch {
        Set-Busy $sWin $false
        Write-AuditLog "KILL    [$($state.Conn.Server) / $($state.Conn.Database)]  NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $sStatus ("Greška: " + $_.Exception.Message) 'err'
        return
    }
    Set-Busy $sWin $false

    $res = $state.Res

    # Evidencija (prije osvjezavanja, jer Update-Sessions pravi novi $state.Conn)
    $log = "KILL    [$($state.Conn.Server) / $($state.Conn.Database)]  odjavljeno korisnika: $($res.Users), sesija: $($res.Sessions)" +
           "  |  oznaceni: $((@($state.Targets) | ForEach-Object { $_.Login }) -join ', ')"
    if ($res.Active.Count -gt 0) { $log += "  |  preskoceni (aktivni): $($res.Active -join ', ')" }
    if ($res.Gone -gt 0)         { $log += "  |  vec odjavljeni: $($res.Gone)" }
    if ($res.Errors.Count -gt 0) { $log += "  |  greske: $($res.Errors -join ' ; ')" }
    Write-AuditLog $log
    Update-Sessions   # osvjezi listu (ovo prepisuje status, pa rezultat upisujemo poslije)

    $summary = "Odjavljeno korisnika: $($res.Users) (sesija: $($res.Sessions))"
    if ($res.Active.Count -gt 0) { $summary += ", preskočeno jer su u međuvremenu bili aktivni: $($res.Active -join ', ')" }
    if ($res.Gone -gt 0)         { $summary += ", već odjavljeno: $($res.Gone)" }
    $loaded = Get-LoadedText
    if ($loaded) { $summary += ".   $loaded" }
    if ($res.Errors.Count -gt 0) {
        $summary += "   Greške: $($res.Errors.Count) - " + $res.Errors[0]
        Set-Msg $sStatus $summary 'err'
    } else {
        Set-Msg $sStatus $summary 'ok'
    }
}
