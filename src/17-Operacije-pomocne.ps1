
# ---------- Pomocne funkcije modula ----------
# Konekcija iz polja Server / Baza ovog prozora (lozinka iz prijave). $null + poruka ako nesto fali.
function Get-OConn($statusTb) {
    $server = $oServer.Text.Trim().Replace('"', '')
    $db     = $oDb.Text.Trim()
    $pass   = Get-Pass
    if (-not $server) { Set-Msg $statusTb 'Server nije podešen (Podešavanja - Veza sa serverom).' 'err'; [void]$oServer.Focus(); return $null }
    if (-not $db)     { Set-Msg $statusTb 'Baza nije podešena (Podešavanja - Veza sa serverom).' 'err'; [void]$oDb.Focus(); return $null }
    if (-not $pass)   { Set-Msg $statusTb 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return $null }
    $sServer.Text = $server; $sDb.Text = $db      # server / baza se dijele sa ostalim prozorima
    Save-Config
    return @{ Server = $server; Database = $db; Pass = $pass }
}

# Izvrsi upit. $params: @{ '@ime' = vrijednost } ili @{ '@ime' = @{ Type = [SqlDbType]; Size = n; Value = v } }.
# $mode: 'table' -> DataSet, 'scalar' -> jedna vrijednost. Rezultat je u $state.ORes.
# Upit se izvrsava u pozadini (poseban runspace), a prozor za to vrijeme ostaje ziv i prikazuje indikator ucitavanja.
# Impersonacija (NetCredContext) vazi po niti, pa se radi u niti koja izvrsava upit.
$OSqlWorker = {
    param($c, $auth, $encrypt, $sql, $params, $mode, $timeout, $ctl)
    $ErrorActionPreference = 'Stop'
    try {
        $imp = $null; if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }   # 3.47.0: SQL prijava bez impersonacije
        try {
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $b['Data Source']            = $c.Server
            $b['Initial Catalog']        = $c.Database
            $b['Application Name']       = 'CerIT'
            $b['Pooling']                = $false
            $b['Connect Timeout']        = 10
            $b['Encrypt']                = [bool]$encrypt
            $b['TrustServerCertificate'] = $true
            if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }   # 3.47.0
            $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
            try {
                $conn.Open()
                if ($auth.Uid) {                                              # 3.49.0: povezani korisnik Pantheona (evidencija izmjena)
                    try {
                        $sc = $conn.CreateCommand()
                        $sc.CommandText = "EXEC sys.sp_set_session_context @key = N'CerIT.Korisnik', @value = @v;"
                        [void]$sc.Parameters.AddWithValue('@v', [int]$auth.Uid)
                        [void]$sc.ExecuteNonQuery()
                    } catch { }
                }
                $cmd = $conn.CreateCommand()
                $cmd.CommandText = $sql
                $cmd.CommandTimeout = $timeout
                if ($null -ne $ctl) {                                        # 3.44.0: Ponisti (SqlCommand.Cancel iz UI niti)
                    $ctl.Cmd = $cmd
                    if ($ctl.Cancel) { throw 'Upit je poništen.' }
                }
                foreach ($p in $params) {
                    if ($null -ne $p.Type) {
                        $prm = $cmd.Parameters.Add([string]$p.Name, [System.Data.SqlDbType]$p.Type)
                        if ([int]$p.Size -ne 0) { $prm.Size = [int]$p.Size }
                        $prm.Value = $p.Value.psobject.BaseObject
                    } else {
                        [void]$cmd.Parameters.AddWithValue([string]$p.Name, $p.Value.psobject.BaseObject)
                    }
                }
                if ($mode -eq 'scalar') { return @{ Ok = $true; Value = $cmd.ExecuteScalar() } }
                $ds = New-Object System.Data.DataSet
                $da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
                [void]$da.Fill($ds)
                return @{ Ok = $true; Value = $ds }
            }
            finally { $conn.Dispose() }
        }
        finally { if ($imp) { $imp.Dispose() } }
    }
    catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        return @{ Ok = $false; Error = $ex }
    }
}
$OPool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 2)
$OPool.Open()

# Prozor u kome se prikazuje indikator: najgornji otvoreni prozor Operacija
function Get-OActiveWindow {
    # najgornji prvi: dokument se moze otvoriti iz spiska dokumenata korisnika, a taj iz stavke sifarnika (KRec)
    foreach ($w in @($state.SqlRun.Win, $state.KSubjSifDlg.Win, $state.KSubjDlg.Win, $state.KUsrDlg.Win, $state.KCntDlg.Win, $state.KSqlDlg.Win, $state.IdDlg.Win, $state.PicImp.Win, $state.UpdDlg.Win, $state.PubDlg.Win, $state.MailDlg.Win, $state.Pick.Win, $state.Sig.Win, $state.OLogDlg.Win, $state.RepLog.Win, $state.RepDlg.Win, $state.Art.Win, $state.Doc.Win, $state.KorDocs.Win, $state.KRec.Win)) {
        if ($null -ne $w -and $w.IsVisible) { return $w }
    }
    if ($null -ne $fWin -and $fWin.IsVisible -and (Test-CerWinActive $fWin)) { return $fWin }            # Kompanija
    if ($null -ne $prWin -and $prWin.IsVisible -and (Test-CerWinActive $prWin)) { return $prWin }        # Problemi i rjesenja
    if ($null -ne $ktWin -and $ktWin.IsVisible -and (Test-CerWinActive $ktWin)) { return $ktWin }        # Kontakti
    if ($null -ne $ntWin -and $ntWin.IsVisible -and (Test-CerWinActive $ntWin)) { return $ntWin }        # Racunari na mrezi (4.18.0)
    if ($null -ne $kWin -and $kWin.IsVisible -and -not $oWin.IsVisible) { return $kWin }      # Sifarnici
    return $oWin
}
# -Cancelable = niz izmjena (dugme Prekini, $state.PicStop); -SqlCancel (3.44.0) = upit za citanje koji se moze ponistiti (Poništi)
$state.LoaderCancelWired = @{}
function Show-OLoader($win, [bool]$on, [string]$text = 'Učitavam...', [switch]$Cancelable, [switch]$SqlCancel) {
    $p = $win.FindName('LoaderPanel')
    if ($null -eq $p) { return }
    $arc = $win.FindName('LoaderArc')
    $cb = $win.FindName('LoaderCancel')
    if ($null -ne $cb) {
        $id = Get-CerId $cb
        if (-not $state.LoaderCancelWired.ContainsKey($id)) { $state.LoaderCancelWired[$id] = $true; $cb.Add_Click({ param($s, $e) Invoke-CerLoaderCancel $s }) }
        Show-Visible $cb ($on -and ($Cancelable -or $SqlCancel))
        $cb.IsEnabled = $true
        $cb.Content = $(if ($Cancelable) { 'Prekini' } else { 'Poništi' })
        $cb.Tag = $(if ($Cancelable) { 'op' } else { 'sql' })
    }
    if ($on) {
        $win.FindName('LoaderText').Text = $text
        $p.Visibility = [System.Windows.Visibility]::Visible
        $anim = New-Object System.Windows.Media.Animation.DoubleAnimation(0, 360, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(850))))
        $anim.RepeatBehavior = [System.Windows.Media.Animation.RepeatBehavior]::Forever
        $arc.RenderTransform.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $anim)
    } else {
        $arc.RenderTransform.BeginAnimation([System.Windows.Media.RotateTransform]::AngleProperty, $null)
        $p.Visibility = [System.Windows.Visibility]::Collapsed
    }
}

# Prekini / Poništi na kartici "Ucitavam...": niz izmjena staje poslije tekuce stavke ($state.PicStop), upit za citanje se
# prekida odmah na serveru (SqlCommand.Cancel); upit koji mijenja podatke se nikad ne prekida (nema dugmeta)
function Invoke-CerLoaderCancel($btn) {
    $op = ([string]$btn.Tag -eq 'op')
    if ($op) { $state.PicStop = $true }
    $q = Stop-OSqlUser
    $btn.IsEnabled = $false
    $btn.Content = $(if ($op) { 'Prekidam...' } elseif ($q) { 'Poništavam...' } else { 'Prekidam...' })
}
function Stop-OSqlUser {
    $ctl = $state.OSqlCtl
    if ($null -eq $ctl) { return $false }
    $ctl.Cancel = $true
    $cmd = $ctl.Cmd
    if ($null -ne $cmd) { try { $cmd.Cancel() } catch { } }
    return $true
}
# upit samo cita podatke (moze se ponistiti): bez UPDATE / DELETE / MERGE / KILL / EXEC / DDL i bez INSERT / SELECT INTO
# u stalnu tabelu (dozvoljeno samo u @tabelu / #privremenu). Komentari se ne gledaju; u sumnji - ne moze se ponistiti.
function Test-OSqlReadOnly([string]$sql) {
    $s = [regex]::Replace($sql, '(?s)/\*.*?\*/', ' ')
    $s = [regex]::Replace($s, '--[^\r\n]*', ' ')
    # rad sa #privremenim tabelama i @tabelama je citanje (pretrage ih koriste za medjurezultate)
    $s = [regex]::Replace($s, '(?i)\b(DROP|CREATE|ALTER|TRUNCATE)\s+TABLE\s+#', ' ')
    $s = [regex]::Replace($s, '(?i)\bCREATE\s+(UNIQUE\s+)?((NON)?CLUSTERED\s+)?INDEX\s+\w+\s+ON\s+#', ' ')
    $s = [regex]::Replace($s, '(?i)\bDELETE\s+(FROM\s+)?[@#]', ' ')
    $s = [regex]::Replace($s, '(?i)\bUPDATE\s+[@#]', ' ')
    if ($s -match '(?i)\b(UPDATE|DELETE|MERGE|TRUNCATE|DROP|ALTER|CREATE|KILL|EXEC|EXECUTE|GRANT|DENY|REVOKE|BACKUP|RESTORE|DBCC|WRITETEXT|UPDATETEXT|BULK|OPENROWSET|sp_\w+|xp_\w+)\b') { return $false }
    if ($s -match '(?i)\bINTO\s+(?![@#])') { return $false }
    if ($s -match '(?i)\bINSERT\s+(?!INTO\b)(?![@#])') { return $false }
    return $true
}

# 3.41.1: pozadinsko ucitavanje (podaci za pretragu, $state.LoaderQuiet) vise ne blokira korisnika - upit koji korisnik pokrene
# za to vrijeme se izvrsi odmah (drugi runspace bazena), umjesto greske "Prethodni upit jos traje". Zastavice se postavljaju
# tek unutar try/finally, pa ne mogu ostati "zakljucane" ako pravljenje upita pukne.
#   OSqlUserRun  = upit koji je pokrenuo korisnik (prikazuje se "Ucitavam" poslije 250 ms)
#   OSqlQuietRun = pozadinski upit (bez zavjese)
#   OSqlBusy     = bilo koji od ta dva (provjeravaju ga ostali moduli)
# 3.43.1: radnja koju korisnik pokrene dok korisnicki upit jos traje (npr. zatvaranje izbora objekata koje ponovi pretragu +
# klik na Trazi) ne javlja gresku "Prethodni upit jos traje" - zapamti se (Add-OSqlAfter, ista radnja samo jednom) i pokrene
# cim tekuci upit zavrsi.
$state.OSqlAfter = @{}
function Add-OSqlAfter([string]$key, [scriptblock]$sb) { $state.OSqlAfter[$key] = $sb }
# 3.70.0: -PassThru vraca rezultat i direktno (isti kao $state.ORes) - za mjesta gdje izmedju upita moze krenuti drugi upit
function Invoke-OSql($conn, [string]$sql, $params, [string]$mode = 'table', [int]$timeout = 90, [switch]$PassThru) {
    $nestedUser = $false
    if ($state.OSqlBusy) {
        if ($state.OSqlQuietRun -and -not $state.OSqlUserRun) { $nestedUser = $true }       # korisnik ne ceka pozadinsko ucitavanje
        else { throw (New-Object System.InvalidOperationException('Prethodni upit još traje - sačekaj da se završi.')) }
    }
    $quiet = ([bool]$state.LoaderQuiet -and -not $nestedUser)
    $list = New-Object System.Collections.ArrayList
    foreach ($p in $params.GetEnumerator()) {
        $v = $p.Value
        # vrijednost se samo dodjeljuje (ne kroz $(...) / if-izraz), da se niz bajtova ne razvije u Object[]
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
    $state.ORes = $null
    $ps = $null; $shown = $false; $out = $null; $win = $null
    # 3.44.0: korisnicki upit za citanje se moze ponistiti (Poništi na kartici "Ucitavam...")
    $ctl = [hashtable]::Synchronized(@{ Cmd = $null; Cancel = $false })
    $canStop = ((-not $quiet) -and (Test-OSqlReadOnly $sql))
    $prevCtl = $state.OSqlCtl
    try {
        if ($quiet) { $state.OSqlQuietRun = $true } else { $state.OSqlUserRun = $true }
        $state.OSqlBusy = $true
        if ($canStop) { $state.OSqlCtl = $ctl }
        $win = Get-OActiveWindow
        $ps = [PowerShell]::Create()
        $ps.RunspacePool = $OPool
        [void]$ps.AddScript($OSqlWorker.ToString()).AddArgument($conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument($sql).AddArgument($list).AddArgument($mode).AddArgument($timeout).AddArgument($ctl)
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $h = $ps.BeginInvoke()
        while (-not $h.IsCompleted) {
            if (-not $shown -and -not $quiet -and -not $state.LoaderHold -and $sw.ElapsedMilliseconds -gt 250) { Show-OLoader $win $true -SqlCancel:$canStop; $shown = $true }   # kratki upiti bez treptanja
            Flush-UI $win
            Start-Sleep -Milliseconds 15
        }
        $out = $ps.EndInvoke($h)
    }
    finally {
        if ($canStop) { $state.OSqlCtl = $prevCtl }
        if ($shown) { Show-OLoader $win $false }
        if ($null -ne $ps) { $ps.Dispose() }
        if ($quiet) { $state.OSqlQuietRun = $false } else { $state.OSqlUserRun = $false }
        $state.OSqlBusy = ([bool]$state.OSqlQuietRun -or [bool]$state.OSqlUserRun)
        if (-not $state.OSqlUserRun -and $state.OSqlAfter.Count -gt 0) {          # odlozene radnje: poslije ovog upita, jednom
            $todo = @($state.OSqlAfter.Values)
            $state.OSqlAfter.Clear()
            foreach ($sb in $todo) { Invoke-Later $oWin $sb }
        }
    }
    if ($null -eq $out -or $out.Count -eq 0) { throw 'Upit nije vratio rezultat.' }
    $r = $out[0]
    if (-not $r.Ok) {
        if ($ctl.Cancel) { throw (New-Object System.OperationCanceledException('Upit je poništen.')) }
        throw $r.Error
    }
    $state.ORes = $r.Value
    if ($PassThru) { return , $r.Value }
}

# Spisak iz teksta: razdvojeno novim redom, zarezom, tackom-zarezom ili razmakom; navodnici se skidaju; bez duplikata.
function Get-OList([string]$text) {
    $seen = @{}
    $list = New-Object System.Collections.ArrayList
    foreach ($t in ($text -split '[\s,;]+')) {
        $v = $t.Trim().Trim("'", '"', '(', ')')
        if (-not $v) { continue }
        $k = $v.ToUpperInvariant()
        if (-not $seen.ContainsKey($k)) { $seen[$k] = $true; [void]$list.Add($v) }
    }
    return ,$list
}

# ---------- Spisak ID-eva artikala (3.43.0) ----------
# Iz teksta (Excel, e-mail, izvjestaj, poruka) se zadrzavaju samo ispravni ID-evi: 3-16 znakova (acIdent je varchar(16)),
# slova, cifre i - . / _, bar jedna cifra (npr. 824383, 26-991C), ili obrazac sa % (26-1001-%, 6270%). Zanemaruju se rijeci
# ("Klasifikacija"), klasifikacije (P09-04-06-02), datumi, broj ispred rijeci artikal / kom / stavka ("1 artikal") i znakovi
# kao ·. Red sa tabulatorima (kopija iz Excela / tabele): ID je cijela celija (ili celija u kojoj su samo ID-evi), pa naziv
# artikla u susjednoj koloni ne daje lazne ID-eve (npr. 45x45 iz naziva).
# Rezultat: @{ Ids = ID-evi redom, bez duplikata; Bad = zanemareno (samo ono sto ima slovo ili cifru); Dup = broj duplikata }
function Test-CerIdent([string]$v) {
    if ($v -notmatch '^[A-Za-z0-9%][A-Za-z0-9\-\./_%]*$' -or $v -notmatch '\d') { return $false }
    if ($v.Contains('%')) { return ($v.Length -le 40 -and $v.Replace('%', '').Length -ge 2) }
    if ($v.Length -lt 3 -or $v.Length -gt 16) { return $false }
    if ($v -match '^[A-Za-z]\d{2}(-\d{2})*$') { return $false }                     # klasifikacija: P09, P09-04-06-02
    if ($v -match '^\d{1,2}\.\d{1,2}\.(\d{2}|\d{4})?\.?$') { return $false }        # datum: 09.12.2026
    return $true
}
function Get-CerIdentList([string]$text) {
    $r = @{ Ids = (New-Object System.Collections.ArrayList); Bad = (New-Object System.Collections.ArrayList); Dup = 0 }
    if (-not $text) { return $r }
    $seen = @{}; $seenBad = @{}
    $trim = [char[]]("'`"()[]{}<>#.:!?*" + (-join [char[]](0x201E, 0x201C, 0x201D, 0x2018, 0x2019, 0x00AB, 0x00BB)))    # i tipografski navodnici
    foreach ($line in ($text -split "`r`n|`n|`r")) {
        if (-not $line.Trim()) { continue }
        if ($line.Contains("`t")) {
            $toks = New-Object System.Collections.ArrayList
            foreach ($cell in ($line -split "`t")) {
                $cv = $cell.Trim()
                $parts = @($cv -split '[\s,;]+' | Where-Object { $_ })
                if ($parts.Count -gt 1 -and @($parts | Where-Object { -not (Test-CerIdent $_.Trim($trim)) }).Count -eq 0) { $toks.AddRange($parts) }
                else { [void]$toks.Add($cv) }
            }
        }
        else {
            $l = [regex]::Replace($line, '(?i)(?<![\w%\-./])\d{1,4}\s+(artik\w*|kom\b|kom\.|komad\w*|stavk\w*|stavaka|red\b|reda\b|redova)', ' ')
            $toks = $l -split '[\s,;|·•]+'
        }
        foreach ($t in $toks) {
            $v = $t.Trim().Trim($trim)
            if (-not $v) { continue }
            $k = $v.ToUpperInvariant()
            if (Test-CerIdent $v) {
                if ($seen.ContainsKey($k)) { $r.Dup++ } else { $seen[$k] = $true; [void]$r.Ids.Add($v) }
            } elseif ($v -match '[\p{L}\d]' -and -not $seenBad.ContainsKey($k)) {
                $seenBad[$k] = $true; [void]$r.Bad.Add($v)
            }
        }
    }
    return $r
}
# ID-evi za polje: u malom polju odvojeni zarezom (stane vise), u velikom (Prosiri) jedan po redu
function Format-CerIdentText($ids, [bool]$lines) { return ((@($ids) -join $(if ($lines) { "`r`n" } else { ', ' }))) }
# kratak spisak za poruku: prvih $max, pa ' ...'
function Format-CerShortList($list, [int]$max = 12) {
    $a = @($list)
    return (((@($a | Select-Object -First $max)) -join ', ') + $(if ($a.Count -gt $max) { ' ...' } else { '' }))
}

# Spisak -> XML parametar <r><i>..</i></r> (vrijednosti escape-ovane)
function ConvertTo-OXml($list) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<r>')
    foreach ($x in $list) { [void]$sb.Append('<i>').Append([System.Security.SecurityElement]::Escape([string]$x)).Append('</i>') }
    [void]$sb.Append('</r>')
    return $sb.ToString()
}
function New-OXmlParam($list) {
    return @{ Type = [System.Data.SqlDbType]::Xml; Value = [string](ConvertTo-OXml $list) }
}
function New-OVarchar($value, [int]$size = 200) {
    return @{ Type = [System.Data.SqlDbType]::VarChar; Size = $size; Value = $(if ($null -eq $value -or $value -eq '') { $null } else { [string]$value }) }
}

# Tekst za LIKE. Bez % u tekstu: "sadrzi" (razmak = bilo sta izmedju rijeci; $Prefix = "pocinje sa"), a _ i [ su
# obicni znakovi. Sa % u tekstu korisnik sam odredjuje obrazac: "26-1001-%" = pocinje sa, "%BAR" = zavrsava se sa.
function ConvertTo-OLike([string]$t, [switch]$Prefix) {
    $t = $t.Trim()
    if (-not $t) { return $null }
    if ($t.Contains('%')) { return ConvertTo-OPattern $t }
    $e = $t -replace '\[', '[[]' -replace '%', '[%]' -replace '_', '[_]'
    $e = ($e -split '\s+') -join '%'
    if ($Prefix) { return "$e%" }
    return "%$e%"
}

# Obrazac koji je korisnik upisao sa %: % ostaje dzoker, _ i [ su obicni znakovi
function ConvertTo-OPattern([string]$t) {
    return ($t.Trim() -replace '\[', '[[]' -replace '_', '[_]')
}
# Spisak (ID-evi, vrste) -> tacne vrijednosti i obrasci sa %
function Split-OPatterns($list) {
    $exact = New-Object System.Collections.ArrayList
    $pats  = New-Object System.Collections.ArrayList
    foreach ($v in $list) {
        if ($v.Contains('%')) { [void]$pats.Add((ConvertTo-OPattern $v)) } else { [void]$exact.Add($v) }
    }
    return @{ Exact = $exact; Pats = $pats }
}

# Datum iz polja: @{ Ok; Value } (Value = $null za prazno polje)
function ConvertTo-ODate([string]$t) {
    $t = $t.Trim().TrimEnd('.')
    if (-not $t) { return @{ Ok = $true; Value = $null } }
    $fmts = [string[]]@('d.M.yyyy', 'dd.MM.yyyy', 'd.M.yy', 'dd.MM.yy', 'yyyy-MM-dd', 'd/M/yyyy')
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($t, $fmts, [System.Globalization.CultureInfo]::InvariantCulture,
                                  [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return @{ Ok = $true; Value = $d } }
    return @{ Ok = $false; Value = $null }
}

# --- tabela sa kvacicama (kolona Oznaci) ---
function Get-ORows($grid) {
    $list = New-Object System.Collections.ArrayList
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) { foreach ($d in $v) { [void]$list.Add($d) } }
    return ,$list
}
function Get-ORowCount($grid) {
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) { return $v.Count }
    return 0
}
# Oznaceni redovi (DataRow) - trazi ih DataTable.Select (brzo i za desetine hiljada redova)
# (samo redovi koji su vidljivi kroz filter tabele, ako ga ima)
function Get-OCheckedFilter($v) {
    if ($v.RowFilter) { return "Oznaci = true AND ($($v.RowFilter))" }
    return 'Oznaci = true'
}
function Get-OChecked($grid) {
    $list = New-Object System.Collections.ArrayList
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) { $list.AddRange($v.Table.Select((Get-OCheckedFilter $v))) }
    return ,$list
}
function Get-OCheckedCount($grid) {
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) { return $v.Table.Select((Get-OCheckedFilter $v)).Length }
    return 0
}
# Oznaci / ponisti sve: tabela se za to vrijeme odvoji od prikaza (inace se prikaz osvjezava za svaki red)
function Set-OChecked($grid, [bool]$value) {
    $v = $grid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return }
    $dt = $v.Table
    $grid.ItemsSource = $null
    $rows = if ($v.RowFilter) { @($v | ForEach-Object { $_.Row }) } else { $dt.Rows }     # sa filterom: samo vidljivi
    $dt.BeginLoadData()
    try { foreach ($r in $rows) { if ([bool]$r['Oznaci'] -ne $value) { $r['Oznaci'] = $value } } }
    finally { $dt.EndLoadData(); $grid.ItemsSource = $v }
}
function Update-OCount($grid, $master, $countTb, [string]$unit, [string]$extra) {
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) {
        $shown = $v.Count
        $checked = Get-OCheckedCount $grid
        $txt = "Prikazano: $shown $unit    |    Označeno: $checked"
        if ($extra) { $txt += "    |    $extra" }
        $countTb.Text = $txt
        if ($checked -eq 0)          { $master.IsChecked = $false }
        elseif ($checked -eq $shown) { $master.IsChecked = $true }
        else                         { $master.IsChecked = $null }
    } else {
        $countTb.Text = ''
        $master.IsChecked = $false
    }
}
# Klik na red: samo taj red je oznacen; Ctrl+klik dodaje / uklanja
function Invoke-OGridClick($grid, $e) {
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return $false }
    $item = $row.Item
    if ($item -isnot [System.Data.DataRowView]) { return $false }
    if (Test-CtrlDown) {
        Set-Check $item (-not ([bool]$item['Oznaci']))
        $e.Handled = $true
    } else {
        foreach ($r in $item.DataView.Table.Select('Oznaci = true')) {
            if (-not [object]::ReferenceEquals($r, $item.Row)) { $r['Oznaci'] = $false }
        }
        Set-Check $item $true
    }
    return $true
}

# Tabela iz DataSet-a: Oznaci upisivo, oznake se prenose po kljucu ($keyCol), visak (TOP + 1) se uklanja
function Set-OTable($grid, $dt, [string]$keyCol, $keep, [int]$top) {
    $dt.Columns['Oznaci'].ReadOnly = $false
    $more = $false
    if ($top -gt 0 -and $dt.Rows.Count -gt $top) { $dt.Rows.RemoveAt($dt.Rows.Count - 1); $more = $true }
    if ($keep -and $keep.Count -gt 0) {
        foreach ($r in $dt.Rows) { if ($keep.ContainsKey(([string]$r[$keyCol]).Trim().ToUpperInvariant())) { $r['Oznaci'] = $true } }
    }
    $grid.ItemsSource = $dt.DefaultView
    Update-OEmpty $grid
    return $more
}
# Prazna tabela: kratko uputstvo (prije pretrage) ili "nema rezultata"
function Update-OEmpty($grid) {
    if ($null -eq $grid -or -not $grid.Name) { return }
    $p = $oWin.FindName('Empty' + ($grid.Name -replace '^Grid', ''))
    if ($null -eq $p) { return }
    $tb = $p.Children[1]
    $v = $grid.ItemsSource
    if ($v -isnot [System.Data.DataView]) {
        $tb.Text = switch ($grid.Name) {
            'GridW'  { 'Nalijepi ID-eve artikala i klikni Traži (F5).' }
            'GridOC' { 'Postavi filtere i klikni Traži (F5). Bez filtera se prikazuje prvih 5.000 cijena.' }
            'GridDocAK' { 'Izaberi period i klikni Traži (F5): nivelacije iz Pantheona i uvozi / uklanjanja akcija iz Cer IT-a.' }
            'GridItemAK' { 'Klikni na dokument iznad: ovdje se vide njegovi artikli i njihov akcijski popust sada u objektu.' }
            'GridOR' { 'Klikni Osvježi (F5). Ako tabele ne postoje, prvo pokreni SETUP - Izvjestaji komercijalistima.sql na serveru.' }
            'GridOL' { 'Izaberi period (po želji korisnika, dokument ili ident) i klikni Traži (F5). Dvoklik na red pokazuje šta je tačno promijenjeno.' }
            default  { 'Postavi filtere i klikni Traži (F5).' }
        }
        Show-Visible $p $true
    } elseif ($v.Count -eq 0) {
        $tb.Text = $(if ($grid.Name -eq 'GridOR') { 'Nema pravila. Klikni Novo pravilo.' } elseif ($v.RowFilter) { 'Nijedan red ne odgovara izabranim filterima.' } else { 'Nema rezultata za zadatu pretragu.' })
        Show-Visible $p $true
    } else {
        Show-Visible $p $false
    }
}
function Get-OKeep($grid, [string]$keyCol) {
    $h = @{}
    foreach ($d in (Get-OChecked $grid)) { $h[([string]$d[$keyCol]).Trim().ToUpperInvariant()] = $true }
    return $h
}

# Kratak spisak za potvrdu (najvise $max redova)
function Format-OList($lines, [int]$max = 14, [int]$total = -1) {
    $arr = @($lines)
    if ($total -lt 0) { $total = $arr.Count }
    $out = @($arr | Select-Object -First $max)
    if ($total -gt $max) { $out += "... i još $($total - $max)" }
    return ($out -join "`r`n")
}
function Get-OWhere($conn) { return "u bazi '$($conn.Database)' na serveru '$($conn.Server)'" }

# ---------- Izbor kupca / nosioca troska (pretraga u posebnom prozoru) ----------
function Show-OPicker($conn, [string]$title, [string]$hint, [string]$sql, $cols, $owner = $null) {
    $w = New-WpfWindow $pickerXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $(if ($null -ne $owner) { $owner } else { $oWin }))
    $w.Title = "Cer IT - $title"
    $state.Pick = @{ Win = $w; Grid = $w.FindName('PickGrid'); Search = $w.FindName('PickSearch'); Info = $w.FindName('PickInfo')
                     Sql = $sql; Conn = $conn; Result = $null }
    $w.FindName('PickTitle').Text = $title
    $w.FindName('PickHint').Text  = $hint
    Add-OClearButton $state.Pick.Search $w
    foreach ($c in $cols) { [void]$state.Pick.Grid.Columns.Add((New-TextColumn $c $w)) }
    $w.FindName('PickFind').Add_Click({ Update-OPicker })
    $w.FindName('PickOk').Add_Click({ Complete-OPicker })
    Register-CerGridCtx $state.Pick.Grid @{ Items = @(@{ Btn = $w.FindName('PickOk'); T = 'Izaberi'; K = 'Enter' }) }
    $state.Pick.Grid.Add_MouseDoubleClick({
        param($sender, $e)
        if (Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])) { Complete-OPicker }
    })
    $state.Pick.Search.Add_PreviewKeyDown({
        param($sender, $e)
        if ($e.Key -eq 'Return') { Update-OPicker; $e.Handled = $true }
        if ($e.Key -eq 'Down' -and $state.Pick.Grid.Items.Count -gt 0) { [void]$state.Pick.Grid.Focus(); $e.Handled = $true }
    })
    $state.Pick.Grid.Add_PreviewKeyDown({
        param($sender, $e)
        if ($e.Key -eq 'Return') { Complete-OPicker; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ Update-OPicker; [void]$state.Pick.Search.Focus() })
    [void]$w.ShowDialog()
    return $state.Pick.Result
}
function Update-OPicker {
    $p = $state.Pick
    Set-Busy $p.Win $true
    Set-Msg $p.Info 'Tražim...' 'muted'
    Flush-UI $p.Win
    try {
        Invoke-OSql $p.Conn $p.Sql @{ '@q' = (New-OVarchar (ConvertTo-OLike $p.Search.Text) 200) } 'table' 30
        $dt = $state.ORes.Tables[0]
        $p.Grid.ItemsSource = $dt.DefaultView
        $n = $dt.Rows.Count
        if ($n -ge 300) { Set-Msg $p.Info 'Prikazano prvih 300 - suzi pretragu.' 'muted' }
        else            { Set-Msg $p.Info "Pronađeno: $n" 'muted' }
        if ($n -gt 0) { $p.Grid.SelectedIndex = 0 }
    }
    catch { Set-Msg $p.Info ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $p.Win $false }
}
function Complete-OPicker {
    $p = $state.Pick
    $item = $p.Grid.SelectedItem
    if ($item -isnot [System.Data.DataRowView]) { Set-Msg $p.Info 'Izaberi red u tabeli.' 'err'; return }
    $h = @{}
    foreach ($col in $item.Row.Table.Columns) {
        $v = $item[$col.ColumnName]
        $h[$col.ColumnName] = $(if ($v -is [System.DBNull]) { '' } else { ([string]$v).Trim() })
    }
    $p.Result = $h
    $p.Win.Close()
}
$PickSubjCols = @(
    @{ Path = 'Sifra';       Head = 'Šifra (acSubject)'; W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';       Head = 'Naziv';             W = 2.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Adresa';      Head = 'Adresa';            W = 1.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Posta';       Head = 'Pošta';             W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'PoreskiBroj'; Head = 'Poreski br.';       W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Kupac';       Head = 'Kupac';             W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Aktivan';     Head = 'Aktivan';           W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
$PickCdCols = @(
    @{ Path = 'Sifra';         Head = 'Šifra';         W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';         Head = 'Naziv';         W = 2.4; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacija'; Head = 'Klasifikacija'; W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Status';        Head = 'Status';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Odjeljenje';    Head = 'Odjeljenje';    W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' }
)
function Select-OBuyer($textBox, $statusTb) {
    $conn = Get-OConn $statusTb
    if (-not $conn) { return }
    $r = Show-OPicker $conn 'Izbor kupca' 'Pretraga po šifri (acSubject), nazivu, poreskom ili matičnom broju. Aktivni i kupci su prvi. Enter = traži, dvoklik = izaberi.' $sqlPickSubj $PickSubjCols
    if ($r) {
        $textBox.Text = $r.Sifra
        $textBox.ToolTip = (@($r.Sifra, $r.Naziv, $r.Adresa, $r.Posta) | Where-Object { $_ }) -join "`n"
    }
}
