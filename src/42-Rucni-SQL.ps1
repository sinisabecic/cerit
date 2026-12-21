# ======================================================================================================================
#  RUCNI SQL UPIT (3.56.0): prekidac SQL u pretrazi (Ctrl+K) ili radnja "Rucni SQL upit" -> prozor sa editorom i rezultatom.
#  * Samo citanje: upit pocinje sa SELECT / WITH (ili DECLARE / SET / IF / BEGIN / PRINT); izmjene baze, procedure (EXEC, sp_,
#    xp_), transakcije, GO i slicno se odbijaju prije slanja (Test-CerSqlManual). #privremene tabele i @tabele su dozvoljene.
#  * Upit se izvrsava u pozadini (prozor ostaje ziv; Ponisti = SqlCommand.Cancel), bez zakljucavanja (READ UNCOMMITTED, kao
#    NOLOCK) - ne ceka Pantheon i ne blokira ga. Najvise 50.000 redova po rezultatu (vise = upit se prekida), 50 rezultata.
#  * Rezultati po karticama (Rezultat 1, 2, ...), poruke (PRINT, broj redova) posebno; izvoz u Excel / PDF, kopiranje.
#  * Samo administrator (licenca kao za SSMS). Upit (skraceno) i ishod idu u audit log; upit i u istoriju pretrage.
# ======================================================================================================================
$sqlRunXaml = Get-CerText 'xaml\sqlRun.xaml'
$CerSqlMaxRows = 50000
$CerSqlTimeout = 300

# ---------- provjera: samo citanje ----------
# Tekst bez komentara, stringova i [identifikatora] / "identifikatora" (zamijenjeni oznakom) - za trazenje kljucnih rijeci.
# @{ Text } ili @{ Bad = poruka } (nezatvoren komentar / navodnik)
function ConvertTo-CerSqlScan([string]$sql) {
    $sb = New-Object System.Text.StringBuilder ([Math]::Max(16, $sql.Length))
    $i = 0; $n = $sql.Length
    while ($i -lt $n) {
        $ch = $sql[$i]
        $nx = $(if ($i + 1 -lt $n) { $sql[$i + 1] } else { [char]0 })
        if ($ch -eq [char]'-' -and $nx -eq [char]'-') {
            while ($i -lt $n -and $sql[$i] -ne [char]10) { $i++ }
            [void]$sb.Append(' '); continue
        }
        if ($ch -eq [char]'/' -and $nx -eq [char]'*') {
            $depth = 1; $i += 2
            while ($i -lt $n -and $depth -gt 0) {
                if ($sql[$i] -eq [char]'/' -and $i + 1 -lt $n -and $sql[$i + 1] -eq [char]'*') { $depth++; $i += 2 }
                elseif ($sql[$i] -eq [char]'*' -and $i + 1 -lt $n -and $sql[$i + 1] -eq [char]'/') { $depth--; $i += 2 }
                else { $i++ }
            }
            if ($depth -gt 0) { return @{ Bad = 'Komentar /* nije zatvoren (nedostaje */).' } }
            [void]$sb.Append(' '); continue
        }
        if ($ch -eq [char]39 -or $ch -eq [char]'[' -or $ch -eq [char]'"') {
            $end = $(if ($ch -eq [char]'[') { [char]']' } else { $ch })
            $i++; $closed = $false
            while ($i -lt $n) {
                if ($sql[$i] -eq $end) {
                    if ($i + 1 -lt $n -and $sql[$i + 1] -eq $end) { $i += 2; continue }
                    $i++; $closed = $true; break
                }
                $i++
            }
            if (-not $closed) { return @{ Bad = $(if ($ch -eq [char]39) { 'Tekst pod navodnicima nije zatvoren (nedostaje ''' + ').' } else { "Naziv u $ch ... $end nije zatvoren." }) } }
            [void]$sb.Append($(if ($ch -eq [char]39) { " 'S' " } else { ' X ' })); continue
        }
        [void]$sb.Append($ch); $i++
    }
    return @{ Text = $sb.ToString() }
}
$CerSqlDeny = @('INSERT', 'UPDATE', 'DELETE', 'MERGE', 'TRUNCATE', 'DROP', 'ALTER', 'CREATE', 'EXEC', 'EXECUTE', 'GRANT', 'REVOKE', 'DENY',
                'BACKUP', 'RESTORE', 'DBCC', 'KILL', 'SHUTDOWN', 'RECONFIGURE', 'CHECKPOINT', 'BULK', 'OPENROWSET', 'OPENDATASOURCE', 'OPENQUERY',
                'WRITETEXT', 'UPDATETEXT', 'INTO', 'TRAN', 'TRANSACTION', 'COMMIT', 'ROLLBACK', 'SAVE', 'SETUSER', 'REVERT', 'ENABLE', 'DISABLE',
                'RECEIVE', 'SEND', 'CONVERSATION', 'DISTRIBUTED')
$CerSqlFirst = @('SELECT', 'WITH', 'DECLARE', 'SET', 'IF', 'BEGIN', 'PRINT', '(')
# @{ Ok; Msg } - Msg je razlog odbijanja (za korisnika)
function Test-CerSqlManual([string]$sql) {
    if (-not $sql -or -not $sql.Trim()) { return @{ Ok = $false; Msg = 'Upit je prazan.' } }
    if ($sql.Length -gt 200000) { return @{ Ok = $false; Msg = 'Upit je predugačak (najviše 200.000 znakova).' } }
    $sc = ConvertTo-CerSqlScan $sql
    if ($sc.Bad) { return @{ Ok = $false; Msg = $sc.Bad } }
    $t = $sc.Text
    if (-not $t.Trim(" `t`r`n;")) { return @{ Ok = $false; Msg = 'Upit je prazan (samo komentari).' } }
    if ($t -match '(?im)^\s*GO(\s+\d+)?\s*;?\s*$') { return @{ Ok = $false; Msg = 'Ukloni redove GO - upit se šalje kao jedna cjelina (više naredbi odvoji tačka-zarezom).' } }
    $first = ''
    if ($t -match '^[\s;]*(?<w>\(|[A-Za-z_][A-Za-z0-9_]*)') { $first = $Matches['w'].ToUpperInvariant() }
    $tmpFirst = ($t -match '(?i)^[\s;]*(CREATE|DROP)\s+TABLE\s+(IF\s+EXISTS\s+)?#')          # #privremena tabela na pocetku
    if ($CerSqlFirst -notcontains $first -and -not $tmpFirst) {
        return @{ Ok = $false; Msg = "Upit mora počinjati sa SELECT ili WITH (dozvoljeno je i DECLARE, SET, IF, BEGIN, PRINT)$(if ($first) { " - ovaj počinje sa $first" }). Procedure se ne pokreću iz Cer IT-a." }
    }
    # dozvoljeno: #privremene tabele i @tabele (medjurezultati) - te naredbe se uklone prije provjere
    $u = $t
    foreach ($rx in @('(?i)\bINSERT\s+(INTO\s+)?[#@]', '(?i)\bUPDATE\s+[#@]', '(?i)\bDELETE\s+(FROM\s+)?[#@]', '(?i)\bINTO\s+[#@]',
                      '(?i)\b(CREATE|ALTER|TRUNCATE)\s+TABLE\s+#', '(?i)\bDROP\s+TABLE\s+(IF\s+EXISTS\s+)?#',
                      '(?i)\bCREATE\s+(UNIQUE\s+)?((NON)?CLUSTERED\s+)?INDEX\s+\w+\s+ON\s+#')) { $u = [regex]::Replace($u, $rx, ' ') }
    $m = [regex]::Match($u, '(?i)\b(' + ($CerSqlDeny -join '|') + ')\b')
    if ($m.Success) {
        $w = $m.Value.ToUpperInvariant()
        $why = $(if (@('TRAN', 'TRANSACTION', 'COMMIT', 'ROLLBACK', 'SAVE', 'DISTRIBUTED') -contains $w) { 'transakcije se ne koriste' }
                 elseif (@('EXEC', 'EXECUTE') -contains $w) { 'procedure se ne pokreću' }
                 elseif ($w -eq 'INTO') { 'SELECT ... INTO pravi tabelu u bazi (dozvoljeno je samo INTO #privremena)' }
                 else { 'mijenja bazu ili server' })
        return @{ Ok = $false; Msg = "Dozvoljeno je samo čitanje: $w nije dozvoljeno ($why)." }
    }
    $m = [regex]::Match($u, '(?i)\b(sp|xp)_\w*')
    if ($m.Success) { return @{ Ok = $false; Msg = "Dozvoljeno je samo čitanje: sistemske procedure ($($m.Value)) se ne pokreću." } }
    if ($u -match '(?i)\bNEXT\s+VALUE\s+FOR\b') { return @{ Ok = $false; Msg = 'Dozvoljeno je samo čitanje: NEXT VALUE FOR mijenja sekvencu.' } }
    return @{ Ok = $true; Msg = '' }
}
# prvi red upita (bez komentara na pocetku) - naslov u istoriji
function Get-CerSqlTitle([string]$sql, [int]$max = 100) {
    foreach ($l in ($sql -split "`r?`n")) {
        $x = $l.Trim()
        if (-not $x -or $x.StartsWith('--')) { continue }
        $x = [regex]::Replace($x, '\s+', ' ')
        if ($x.Length -gt $max) { $x = $x.Substring(0, $max - 1) + '…' }
        return $x
    }
    return '(upit)'
}
function Format-CerSqlNum([long]$n) { return $n.ToString('#,0', [Globalization.CultureInfo]::InvariantCulture).Replace(',', '.') }

# ---------- izvrsavanje u pozadini (poseban runspace; prozor ostaje ziv) ----------
$CerSqlRunWorker = {
    param($c, $auth, $encrypt, $sql, $timeout, $ctl, $maxRows)
    $ErrorActionPreference = 'Stop'
    $res = @{ Ok = $false; Sets = (New-Object System.Collections.ArrayList); Msgs = (New-Object System.Collections.ArrayList); Error = $null; Line = 0; Cut = $false; CutSets = $false }
    try {
        $imp = $null; if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }
        try {
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $b['Data Source'] = $c.Server; $b['Initial Catalog'] = $c.Database; $b['Application Name'] = 'CerIT (rucni SQL)'
            $b['Pooling'] = $false; $b['Connect Timeout'] = 10; $b['Encrypt'] = [bool]$encrypt; $b['TrustServerCertificate'] = $true
            if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }
            $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
            $msgs = $res.Msgs
            $conn.add_InfoMessage({ param($s, $e) foreach ($er in $e.Errors) { [void]$msgs.Add([string]$er.Message) } }.GetNewClosure())
            try {
                $conn.Open()
                $pre = $conn.CreateCommand()
                $pre.CommandText = 'SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED; SET NOCOUNT OFF;'    # bez zakljucavanja (kao NOLOCK)
                [void]$pre.ExecuteNonQuery()
                if ($auth.Uid) { try { $sc = $conn.CreateCommand(); $sc.CommandText = "EXEC sys.sp_set_session_context @key = N'CerIT.Korisnik', @value = @v;"; [void]$sc.Parameters.AddWithValue('@v', [int]$auth.Uid); [void]$sc.ExecuteNonQuery() } catch { } }
                $cmd = $conn.CreateCommand()
                $cmd.CommandText = $sql
                $cmd.CommandTimeout = $timeout
                $cmd.add_StatementCompleted({ param($s, $e) [void]$msgs.Add("($($e.RecordCount) $(if ($e.RecordCount % 10 -eq 1 -and $e.RecordCount % 100 -ne 11) { 'red' } else { 'redova' }))") }.GetNewClosure())
                $ctl.Cmd = $cmd
                if ($ctl.Cancel) { throw 'Upit je poništen.' }
                $rd = $cmd.ExecuteReader()
                try {
                    do {
                        if ($rd.FieldCount -le 0) { continue }
                        $n = $rd.FieldCount
                        $dt = New-Object System.Data.DataTable
                        $heads = New-Object 'string[]' $n; $kinds = New-Object 'string[]' $n; $conv = New-Object 'int[]' $n
                        for ($i = 0; $i -lt $n; $i++) {
                            $nm = $rd.GetName($i); if (-not $nm) { $nm = "(bez naziva $($i + 1))" }
                            $heads[$i] = $nm
                            $ft = $rd.GetFieldType($i); $tn = ''; try { $tn = $rd.GetDataTypeName($i).ToLowerInvariant() } catch { }
                            $ct = [string]; $conv[$i] = 2                                            # 2 = u tekst
                            if ($ft -eq [bool]) { $ct = [int]; $conv[$i] = 1 }                       # bit -> 1 / 0 (kao SSMS)
                            elseif (@([string], [int16], [int32], [int64], [byte], [decimal], [double], [single], [datetime]) -contains $ft) { $ct = $ft; $conv[$i] = 0 }
                            $kinds[$i] = $(if ($ft -eq [datetime]) { $(if ($tn -eq 'date') { 'date' } else { 'datetime' }) } elseif ($conv[$i] -eq 1 -or @([int16], [int32], [int64], [byte], [decimal], [double], [single]) -contains $ft) { 'num' } else { 'text' })
                            [void]$dt.Columns.Add("C$i", $ct)
                        }
                        $vals = New-Object 'object[]' $n
                        $cnt = 0
                        $dt.BeginLoadData()
                        while ($rd.Read()) {
                            if ($cnt -ge $maxRows) { $res.Cut = $true; break }
                            [void]$rd.GetValues($vals)
                            for ($i = 0; $i -lt $n; $i++) {
                                $v = $vals[$i]
                                if ($v -is [System.DBNull] -or $conv[$i] -eq 0) { continue }
                                if ($conv[$i] -eq 1) { $vals[$i] = $(if ([bool]$v) { 1 } else { 0 }); continue }
                                if ($v -is [byte[]]) {
                                    $hx = [BitConverter]::ToString($v, 0, [Math]::Min(32, $v.Length)).Replace('-', '')
                                    $vals[$i] = '0x' + $hx + $(if ($v.Length -gt 32) { "… ($($v.Length) B)" } else { '' })
                                } else { $vals[$i] = [string]$v }
                            }
                            [void]$dt.Rows.Add($vals)
                            $cnt++
                            if ($ctl.Cancel) { throw 'Upit je poništen.' }
                        }
                        $dt.EndLoadData()
                        [void]$res.Sets.Add(@{ Table = $dt; Heads = $heads; Kinds = $kinds; Rows = $cnt; Cut = [bool]$res.Cut })
                        if ($res.Cut) { break }
                        if ($res.Sets.Count -ge 50) { $res.CutSets = $true; break }
                    } while ($rd.NextResult())
                } finally {
                    if ($res.Cut -or $res.CutSets) { try { $cmd.Cancel() } catch { } }
                    try { $rd.Close() } catch { }
                }
                $res.Ok = $true
            } finally { $conn.Dispose() }
        } finally { if ($imp) { $imp.Dispose() } }
    } catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        $res.Error = $ex.Message
        if ($ex -is [System.Data.SqlClient.SqlException]) { $res.Line = [int]$ex.LineNumber }
        if ($ctl.Cancel) { $res.Error = 'Upit je poništen.'; $res.Line = 0 }
    }
    return $res
}
# zavrseni / ponisteni upiti koji vise nemaju prozor: oslobode se kad se zavrse
$state.CerOrphans = New-Object System.Collections.ArrayList
$state.CerOrphanTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.CerOrphanTimer.Interval = [TimeSpan]::FromMilliseconds(500)
$state.CerOrphanTimer.Add_Tick({
    foreach ($o in @($state.CerOrphans)) {
        if (-not $o.H.IsCompleted) { continue }
        try { [void]$o.Ps.EndInvoke($o.H) } catch { }
        try { $o.Ps.Dispose() } catch { }
        [void]$state.CerOrphans.Remove($o)
    }
    if ($state.CerOrphans.Count -eq 0) { $state.CerOrphanTimer.Stop() }
})
function Add-CerOrphan($ps, $h) {
    if ($null -eq $ps) { return }
    [void]$state.CerOrphans.Add(@{ Ps = $ps; H = $h })
    $state.CerOrphanTimer.Start()
}

# ---------- prozor ----------
function Show-CerSqlRun([string]$sql = '', [switch]$Run, $owner = $null) {
    if (-not $Perm.SSMS) { Show-Toast 'Ručni SQL upit može da pokrene samo administrator (licenca kao za SSMS).' 'err'; return }
    $conn = Get-CerGsConn
    if ($null -eq $conn) { Show-Toast 'Prijava je istekla ili server / baza nisu podešeni - odjavi se i prijavi ponovo.' 'err'; return }
    if ($null -ne $state.SqlRun) { try { [void]$state.SqlRun.Win.Activate() } catch { }; return }
    if (-not $sql.Trim() -and $state.SqlDraft) { $sql = [string]$state.SqlDraft }     # prazan editor: zadnji upit (nacrt se cuva do odjave)
    if ($null -eq $owner -or -not $owner.IsVisible) { $owner = Get-CerGsOwner }
    $w = New-WpfWindow $sqlRunXaml
    Add-Chrome $w
    if ($null -ne $owner -and $owner.IsVisible) {
        $w.Owner = (Get-CerOwner $owner)
        $wa = Get-WindowWorkArea $owner
        if ($null -ne $wa -and $wa.Width -gt 0) { $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40) }
    } else { $w.WindowStartupLocation = [System.Windows.WindowStartupLocation]::CenterScreen }
    $r = @{ Win = $w; Conn = $conn; Busy = $false; Run = $null; Sets = $null; Grids = (New-Object System.Collections.ArrayList); Sw = $null; LastSql = ''; Msgs = $null }
    foreach ($n in @('SrSub', 'SrEditor', 'SrHint', 'SrInfo', 'SrRun', 'SrStop', 'SrTabs', 'SrEmpty', 'SrEmptyText', 'SrStatus', 'SrExport', 'SrCopy', 'SrClose')) { $r[$n] = $w.FindName($n) }
    $state.SqlRun = $r
    $r.SrSub.Text = "Server $($conn.Server)  ·  baza $($conn.Database)  ·  samo čitanje, bez zaključavanja (kao NOLOCK)  ·  najviše $(Format-CerSqlNum $CerSqlMaxRows) redova po rezultatu"
    $r.SrHint.Text = 'Dozvoljeno: SELECT, WITH, DECLARE, SET, IF, PRINT i #privremene / @tabele. Nije dozvoljeno: izmjene (INSERT, UPDATE, DELETE...), procedure, transakcije, GO.'
    $r.SrEditor.Text = $sql
    $r.Timer = New-Object System.Windows.Threading.DispatcherTimer
    $r.Timer.Interval = [TimeSpan]::FromMilliseconds(100)
    $r.Timer.Add_Tick({ Update-CerSqlRunPoll })
    $r.SrRun.Add_Click({ Start-CerSqlRun })
    $r.SrStop.Add_Click({ Stop-CerSqlRun })
    $r.SrCopy.Add_Click({ Copy-CerSqlRunGrid })
    $r.SrClose.Add_Click({ $state.SqlRun.Win.Close() })
    Set-CerExportButton $w $r.SrExport { $x = $state.SqlRun; $g = Get-CerSqlRunGrid; if ($null -ne $g) { Invoke-ExportGrid $g 'SQL upit' $x.SrStatus $x.Win $x.Conn } } { $x = $state.SqlRun; $g = Get-CerSqlRunGrid; if ($null -ne $g) { Export-GridPdf $g 'SQL upit' $x.SrStatus $x.Win } }
    $r.SrTabs.Add_SelectionChanged({ param($s, $e) if ([object]::ReferenceEquals($e.OriginalSource, $s)) { Update-CerSqlRunButtons } })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        $x = $state.SqlRun
        if ($null -eq $x) { return }
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
        if ($e.Key -eq 'F5' -or ($ctrl -and $e.Key -eq 'Return')) { $e.Handled = $true; Start-CerSqlRun; return }
        if ($e.Key -eq 'Escape' -and $x.Busy) { $e.Handled = $true; Stop-CerSqlRun; return }
        if ($ctrl -and $e.Key -eq 'E' -and $x.SrExport.IsEnabled) { $e.Handled = $true; $g = Get-CerSqlRunGrid; if ($null -ne $g) { Invoke-ExportGrid $g 'SQL upit' $x.SrStatus $x.Win $x.Conn } }
    })
    $w.Add_Closing({
        $x = $state.SqlRun
        if ($null -ne $x -and $x.Busy -and $null -ne $x.Run) {                 # upit u toku: ponisti, a runspace se oslobodi kad se zavrsi
            $x.Run.Ctl.Cancel = $true
            try { if ($null -ne $x.Run.Ctl.Cmd) { $x.Run.Ctl.Cmd.Cancel() } } catch { }
            Add-CerOrphan $x.Run.Ps $x.Run.H
            $x.Run = $null; $x.Busy = $false
        }
        if ($null -ne $x) { $x.Timer.Stop(); $state.SqlDraft = $x.SrEditor.Text }
    })
    $w.Add_ContentRendered({
        $x = $state.SqlRun
        [void]$x.SrEditor.Focus(); $x.SrEditor.CaretIndex = $x.SrEditor.Text.Length
        if ($x.AutoRun) { $x.AutoRun = $false; Start-CerSqlRun }
    })
    $r.AutoRun = ([bool]$Run -and [bool]$sql.Trim())
    Update-CerSqlRunButtons
    try { [void]$w.ShowDialog() } finally { $state.SqlRun = $null }
}
function Get-CerSqlRunGrid {
    $x = $state.SqlRun
    if ($null -eq $x) { return $null }
    $t = $x.SrTabs.SelectedItem
    if ($t -is [System.Windows.Controls.TabItem] -and $t.Content -is [System.Windows.Controls.DataGrid]) { return $t.Content }
    return $null
}
function Update-CerSqlRunButtons {
    $x = $state.SqlRun
    if ($null -eq $x) { return }
    $g = Get-CerSqlRunGrid
    $has = ($null -ne $g -and $g.ItemsSource -is [System.Data.DataView] -and $g.ItemsSource.Count -gt 0)
    $x.SrExport.IsEnabled = ($has -and -not $x.Busy); $x.SrCopy.IsEnabled = ($has -and -not $x.Busy)
    $x.SrRun.IsEnabled = -not $x.Busy
    Show-Visible $x.SrStop $x.Busy
}
function Start-CerSqlRun {
    $x = $state.SqlRun
    if ($null -eq $x -or $x.Busy) { return }
    $sql = $x.SrEditor.Text
    $chk = Test-CerSqlManual $sql
    if (-not $chk.Ok) { Set-Msg $x.SrInfo $chk.Msg 'err' -NoToast; [void]$x.SrEditor.Focus(); return }
    $conn = Get-CerGsConn
    if ($null -eq $conn) { Set-Msg $x.SrInfo 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err' -NoToast; return }
    $x.Conn = $conn
    if ($null -eq $state.SqlRunPool) {
        $state.SqlRunPool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 1)
        $state.SqlRunPool.Open()
    }
    $ctl = [hashtable]::Synchronized(@{ Cmd = $null; Cancel = $false })
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $state.SqlRunPool
    [void]$ps.AddScript($CerSqlRunWorker.ToString()).AddArgument($conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument($sql).AddArgument([int]$CerSqlTimeout).AddArgument($ctl).AddArgument([int]$CerSqlMaxRows)
    $x.Run = @{ Ps = $ps; H = $ps.BeginInvoke(); Ctl = $ctl; Sql = $sql }
    $x.Busy = $true
    $x.Sw = [Diagnostics.Stopwatch]::StartNew()
    Set-Msg $x.SrInfo 'Izvršavam upit...  (Esc ili Poništi = prekini)' 'muted' -NoToast
    Update-CerSqlRunButtons
    $x.Timer.Start()
}
function Stop-CerSqlRun {
    $x = $state.SqlRun
    if ($null -eq $x -or -not $x.Busy -or $null -eq $x.Run) { return }
    $x.Run.Ctl.Cancel = $true
    try { if ($null -ne $x.Run.Ctl.Cmd) { $x.Run.Ctl.Cmd.Cancel() } } catch { }
    Set-Msg $x.SrInfo 'Poništavam upit...' 'muted' -NoToast
}
function Update-CerSqlRunPoll {
    $x = $state.SqlRun
    if ($null -eq $x) { return }
    $run = $x.Run
    if ($null -eq $run) { $x.Timer.Stop(); return }
    if (-not $run.H.IsCompleted) {
        if (-not $run.Ctl.Cancel) { $x.SrInfo.Text = "Izvršavam upit...  $($x.Sw.Elapsed.TotalSeconds.ToString('0.0', [Globalization.CultureInfo]::GetCultureInfo('de-DE'))) s  (Esc ili Poništi = prekini)" }
        return
    }
    $x.Timer.Stop()
    $secs = $x.Sw.Elapsed.TotalSeconds
    $out = $null; $err = $null
    try { $out = $run.Ps.EndInvoke($run.H) } catch { $err = $_.Exception.Message }
    try { $run.Ps.Dispose() } catch { }
    $x.Run = $null; $x.Busy = $false
    $res = $(if ($null -ne $out -and $out.Count -gt 0) { $out[0] } else { $null })
    if ($null -eq $res) { $res = @{ Ok = $false; Error = $(if ($err) { $err } else { 'Upit nije vratio rezultat.' }); Sets = @(); Msgs = @(); Line = 0 } }
    Show-CerSqlRunResult $res $run.Sql $secs
    Update-CerSqlRunButtons
}
# rezultat u kartice; poruke (PRINT, broj redova) u posebnu karticu; greska sa brojem reda (kursor na taj red)
function Show-CerSqlRunResult($res, [string]$sql, [double]$secs) {
    $x = $state.SqlRun
    $x.SrTabs.Items.Clear(); $x.Grids.Clear()
    $tsec = $secs.ToString('0.0', [Globalization.CultureInfo]::GetCultureInfo('de-DE')) + ' s'
    $nSets = @($res.Sets).Count
    $nRows = 0; foreach ($s in @($res.Sets)) { $nRows += [int]$s.Rows }
    $k = 0
    foreach ($s in @($res.Sets)) {
        $k++
        $g = New-CerSqlRunGrid $s
        $ti = New-Object System.Windows.Controls.TabItem
        $ti.Header = "Rezultat $k  ($(Format-CerSqlNum ([long]$s.Rows))$(if ($s.Cut) { '+' }))"
        $ti.Content = $g
        [void]$x.SrTabs.Items.Add($ti)
        [void]$x.Grids.Add($g)
    }
    $msgs = @($res.Msgs | Where-Object { $_ })
    if ($msgs.Count -gt 0 -or -not $res.Ok) {
        $tb = New-Object System.Windows.Controls.TextBox
        $tb.IsReadOnly = $true; $tb.TextWrapping = 'Wrap'; $tb.VerticalScrollBarVisibility = 'Auto'; $tb.BorderThickness = New-Object System.Windows.Thickness(0)
        $tb.FontFamily = New-Object System.Windows.Media.FontFamily('Consolas, Cascadia Mono, Courier New'); $tb.FontSize = 12.5; $tb.Padding = New-Object System.Windows.Thickness(10)
        $tb.Background = [System.Windows.Media.Brushes]::Transparent
        $lines = @($msgs)
        if (-not $res.Ok) { $lines += "GREŠKA$(if ([int]$res.Line -gt 0) { " (red $($res.Line))" }): $($res.Error)" }
        $tb.Text = ($lines -join "`r`n")
        $ti = New-Object System.Windows.Controls.TabItem
        $ti.Header = "Poruke ($($lines.Count))"
        $ti.Content = $tb
        [void]$x.SrTabs.Items.Add($ti)
    }
    Show-Visible $x.SrEmpty ($x.SrTabs.Items.Count -eq 0)
    if ($x.SrTabs.Items.Count -eq 0) { $x.SrEmptyText.Text = 'Upit nije vratio tabelu (npr. samo DECLARE / SET).' }
    if ($x.SrTabs.Items.Count -gt 0) { $x.SrTabs.SelectedIndex = $(if ($nSets -gt 0) { 0 } else { $x.SrTabs.Items.Count - 1 }) }
    $one = $(if ($nSets % 10 -eq 1 -and $nSets % 100 -ne 11) { "$nSets rezultat" } else { "$nSets rezultata" })
    $sum = "$one  ·  $(Format-CerSqlNum ([long]$nRows)) $(if ($nRows % 10 -eq 1 -and $nRows % 100 -ne 11) { 'red' } else { 'redova' })  ·  $tsec"
    $cut = @($res.Sets | Where-Object { $_.Cut }).Count -gt 0
    $aud = (Get-CerSqlTitle $sql 300)
    if ($res.Ok) {
        $msg = $sum + $(if ($cut) { "  ·  prikazano prvih $(Format-CerSqlNum $CerSqlMaxRows) redova - ostatak upita je prekinut (suzi upit: TOP, WHERE)" } elseif ($res.CutSets) { '  ·  prikazano prvih 50 rezultata - ostatak je prekinut' } else { '' })
        Set-Msg $x.SrInfo $msg $(if ($cut -or $res.CutSets) { 'warn' } else { 'ok' }) -NoToast
        Write-AuditLog "SQL UPIT [$($x.Conn.Server) / $($x.Conn.Database)]  (samo citanje)  OK: $nSets rezultata, $nRows redova, $tsec$(if ($cut) { ', skraceno' }) | $aud"
    } else {
        $canceled = ([string]$res.Error -eq 'Upit je poništen.')
        Set-Msg $x.SrInfo $(if ($canceled) { "Upit je poništen ($tsec)." } else { "Greška$(if ([int]$res.Line -gt 0) { " u redu $($res.Line)" }): $($res.Error)" }) $(if ($canceled) { 'muted' } else { 'err' }) -NoToast
        Write-AuditLog "SQL UPIT [$($x.Conn.Server) / $($x.Conn.Database)]  (samo citanje)  $(if ($canceled) { 'PONISTEN' } else { 'GRESKA: ' + $res.Error }) | $aud"
        if (-not $canceled -and [int]$res.Line -gt 0) {                         # kursor na red sa greskom
            try {
                $ed = $x.SrEditor; $li = [Math]::Min([int]$res.Line - 1, $ed.LineCount - 1)
                $ci = $ed.GetCharacterIndexFromLineIndex($li)
                if ($ci -ge 0) { $ed.Select($ci, $ed.GetLineLength($li)); $ed.ScrollToLine($li) }
            } catch { }
        }
    }
    $x.SrStatus.Text = "Zadnji upit: $((Get-Date).ToString('HH:mm:ss'))"
    # istorija pretrage (Ctrl+K - prekidac SQL): upit i ishod
    try { Add-CerGsHist ([pscustomobject]@{ G = 'sql'; T = (Get-CerSqlTitle $sql 110); S = $(if ($res.Ok) { $sum } else { 'greška' }); Gl = 0xE943; Q = ''; Sc = 'all'; A = $null
                                            Sql = $(if ($sql.Length -le 20000) { $sql } else { '' }); W = (Get-Date).ToString('o') }) } catch { }
}
$CerSqlHdrTpl = [System.Windows.Markup.XamlReader]::Parse('<DataTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"><TextBlock Text="{Binding}"/></DataTemplate>')
function New-CerSqlRunGrid($s) {
    $x = $state.SqlRun
    $g = New-Object System.Windows.Controls.DataGrid
    $g.AutoGenerateColumns = $false; $g.IsReadOnly = $true; $g.CanUserAddRows = $false; $g.CanUserDeleteRows = $false
    $g.EnableRowVirtualization = $true; $g.EnableColumnVirtualization = $true
    $g.ClipboardCopyMode = [System.Windows.Controls.DataGridClipboardCopyMode]::IncludeHeader
    $g.SelectionMode = [System.Windows.Controls.DataGridSelectionMode]::Extended
    $g.HorizontalScrollBarVisibility = 'Auto'
    $dt = $s.Table
    for ($i = 0; $i -lt $dt.Columns.Count; $i++) {
        $kind = [string]$s.Kinds[$i]
        $col = New-Object System.Windows.Controls.DataGridTextColumn
        $col.Header = [string]$s.Heads[$i]
        $col.HeaderTemplate = $CerSqlHdrTpl                                       # "_" u nazivu kolone se vidi (bez oznake precice)
        $b = New-Object System.Windows.Data.Binding("C$i")
        $b.Mode = [System.Windows.Data.BindingMode]::OneWay
        if ($kind -eq 'date') { $b.StringFormat = 'dd.MM.yyyy' } elseif ($kind -eq 'datetime') { $b.StringFormat = 'dd.MM.yyyy HH:mm:ss' }
        $col.Binding = $b
        $col.Width = New-Object System.Windows.Controls.DataGridLength(1, [System.Windows.Controls.DataGridLengthUnitType]::Auto)
        $col.MinWidth = 60; $col.MaxWidth = 640
        $col.ElementStyle = $x.Win.FindResource($(if ($kind -eq 'num') { 'CellRight' } else { 'CellLeft' }))
        $col.HeaderStyle = $x.Win.FindResource($(if ($kind -eq 'num') { 'HdrRight' } else { 'HdrLeft' }))
        [void]$g.Columns.Add($col)
    }
    $g.ItemsSource = $dt.DefaultView
    Register-CerGridCtx $g @{ ExportBtn = $x.SrExport }
    return $g
}
# cijela tabela (kako je prikazana: sortiranje, filteri kolona) kao tekst sa tabulatorima - za Excel / poruku
function Copy-CerSqlRunGrid {
    $x = $state.SqlRun
    $g = Get-CerSqlRunGrid
    if ($null -eq $g -or $g.ItemsSource -isnot [System.Data.DataView]) { return }
    $cols = @($g.Columns | Sort-Object DisplayIndex | Where-Object { $_.Visibility -eq [System.Windows.Visibility]::Visible })
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((@($cols | ForEach-Object { [string]$_.Header }) -join "`t")).Append("`r`n")
    $n = 0
    foreach ($drv in $g.ItemsSource) {
        $vals = foreach ($c in $cols) {
            $v = $drv[$c.Binding.Path.Path]
            if ($v -is [System.DBNull]) { '' } elseif ($v -is [datetime]) { $(if ($c.Binding.StringFormat -eq 'dd.MM.yyyy') { $v.ToString('dd.MM.yyyy') } else { $v.ToString('dd.MM.yyyy HH:mm:ss') }) } else { ([string]$v) -replace "[`t`r`n]+", ' ' }
        }
        [void]$sb.Append(($vals -join "`t")).Append("`r`n")
        $n++
    }
    Set-CerClipboard $sb.ToString() "tabela ($(Format-CerSqlNum ([long]$n)) $(if ($n % 10 -eq 1 -and $n % 100 -ne 11) { 'red' } else { 'redova' }))"
}
