
# =====================================================================
#  AZURIRANJE: nova verzija iz baze (dbo._CerIT_Verzije) - provjera, ponuda, zamjena fajla; objava (programer)
# =====================================================================
# Kanal je Pantheon baza (SETUP_-_Cer_IT_azuriranje.sql): ne izlazi iz mreze firme i koristi istu prijavu kao aplikacija.
# Objavljuju se izgradjeni CerIT.exe i / ili CerIT.ps1 (Build.bat -> dist\), svaki sa SHA-256 koji se provjerava prije zamjene.
# Zamjenu radi pomocna skripta (resursi\azuriraj.ps1, u %TEMP%\CerIT): ceka da se Cer IT zatvori, prethodnu verziju cuva kao
# .bak, postavlja novu i pokrece je. config.ini i ostali fajlovi se ne diraju. Iz izvornog koda (razvoj) se ne azurira.
$sqlUpdLatest  = Get-CerText 'sql\UpdLatest.sql'
$sqlUpdGet     = Get-CerText 'sql\UpdGet.sql'
$sqlUpdPublish = Get-CerText 'sql\UpdPublish.sql'
$azurXaml      = Get-CerText 'xaml\azur.xaml'
$objavaXaml    = Get-CerText 'xaml\objava.xaml'
$UpdHelperText = Get-CerText 'resursi\azuriraj.ps1'
$UpdSetupFile  = 'SETUP_-_Cer_IT_azuriranje.sql'
$state.Upd = @{ Busy = $false; Notified = ''; Info = ''; Last = $null }

# Kako radi ova aplikacija: dev = izvorni kod (CerIT.ps1 + src\), ps1 = izgradjeni fajl, exe = kompajlirano; File = sta se zamjenjuje
$AppRun = $(
    if ($CerAppDir) { @{ Kind = 'dev'; File = (Join-Path $CerAppDir 'CerIT.ps1') } }
    elseif ($CerExe) { @{ Kind = 'exe'; File = $CerExe } }                    # 4.0.0: pokretac CerIT.exe (skripta iz LOCALAPPDATA)
    elseif ($PSCommandPath) { @{ Kind = 'ps1'; File = $PSCommandPath } }
    else {
        $exeSelf = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        if ([IO.Path]::GetFileName($exeSelf) -match '^(powershell|pwsh|powershell_ise)\.exe$') { @{ Kind = 'dev'; File = $exeSelf } } else { @{ Kind = 'exe'; File = $exeSelf } }
    })
$UpdKindName = @{ dev = 'izvorni kod (razvoj)'; ps1 = 'PowerShell skripta (.ps1)'; exe = 'aplikacija (.exe)' }
# pokrenuto iz dist\ projekta: taj folder pravi Build.bat, pa se ne zamjenjuje verzijom iz baze
$AppRun.Build = [bool]($DevDistDir -and $AppRun.Kind -ne 'dev' -and ((Split-Path -Parent $AppRun.File) -eq $DevDistDir))

function ConvertTo-VerNum([string]$v) {           # '3.18.0' -> 3018000 (poredjenje; tako se cuva i u bazi)
    $p = @(([string]$v).Trim() -split '\.' | ForEach-Object { $n = 0; [void][int]::TryParse($_, [ref]$n); $n }) + @(0, 0, 0)
    return [long]($p[0] * 1000000 + $p[1] * 1000 + $p[2])
}
function Get-UpdConn {                             # tiho: bez poruka (provjera radi u pozadini)
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db -or -not $pass) { return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}
# Stanje: $null = provjera nije moguca (razlog u $state.Upd.Info); inace @{ Newer; Mandatory; Latest; Notes }
function Get-UpdStatus {
    $conn = Get-UpdConn
    if (-not $conn) { $state.Upd.Info = 'Provjera nije moguća: server, baza ili prijava nisu dostupni.'; return $null }
    $ds = $null
    try { $ds = Invoke-OSql $conn $sqlUpdLatest @{ '@moja' = @{ Type = [System.Data.SqlDbType]::BigInt; Value = (ConvertTo-VerNum $AppVersion) } } 'table' 30 -PassThru }
    catch { $state.Upd.Info = "Provjera nije uspjela: $($_.Exception.Message)"; return $null }
    if ($ds -isnot [System.Data.DataSet] -or $ds.Tables.Count -lt 4) { $state.Upd.Info = 'Provjera nije uspjela: server nije vratio podatke o verzijama.'; return $null }      # 3.70.0
    if (-not [bool]$ds.Tables[0].Rows[0]['Postoji']) { $state.Upd.Info = "Kanal za ažuriranje još nije postavljen - na serveru pokreni $UpdSetupFile."; return $null }
    if ($ds.Tables[1].Rows.Count -eq 0) { $state.Upd.Info = 'U bazi još nema objavljenih verzija.'; return @{ Newer = $false; Mandatory = $false; Latest = $null; Notes = $null } }
    $l = $ds.Tables[1].Rows[0]
    $mine = ConvertTo-VerNum $AppVersion
    $res = @{ Latest = $l; Newer = ([long]$l['Broj'] -gt $mine); Mandatory = ([long]$ds.Tables[2].Rows[0]['ObaveznaBroj'] -gt $mine); Notes = $ds.Tables[3] }
    $when = "objavljena $(([datetime]$l['Datum']).ToString('dd.MM.yyyy HH:mm'))$(if ([string]$l['Objavio']) { " ($($l['Objavio']))" })"
    $state.Upd.Info = $(if ($res.Newer) { "Dostupna je verzija $($l['Verzija']), $when." } else { "Imaš najnoviju verziju. Zadnja u bazi: $($l['Verzija']), $when." })
    $state.Upd.Last = $res
    return $res
}
# Provjera: -Startup (pri prijavi: prozor), -Quiet (povremeno: obavjestenje, prozor samo za obaveznu), -Manual (Podesavanja)
function Invoke-UpdCheck([switch]$Startup, [switch]$Quiet, [switch]$Manual) {
    if ($state.Upd.Busy -or $state.AppClosing -or -not $state.LoggedIn) { return }
    if (-not $UpdCheckOn -and -not $Manual) { return }
    $state.Upd.Busy = $true
    # provjera pri pokretanju i na 3 sata ide u pozadini (3.41.1): bez zavjese i ne blokira upit koji korisnik pokrene
    $q0 = $state.LoaderQuiet
    $bgTok = $null
    if ($Startup -or $Quiet) { $state.LoaderQuiet = $true; try { $bgTok = Push-CerBg 'Provjeravam verziju...' 'Provjera nove verzije Cer IT-a u pozadini' } catch { } }
    try { $s = Get-UpdStatus } finally { $state.Upd.Busy = $false; $state.LoaderQuiet = $q0; if ($null -ne $bgTok) { try { Pop-CerBg $bgTok } catch { } } }
    Update-PUpd
    if ($null -ne $s) { Set-UpdBadge $(if ($s.Newer) { $s } else { $null }) }
    if ($null -eq $s -or -not $s.Newer) { if ($Manual) { Set-Msg $pStatus $state.Upd.Info $(if ($null -eq $s) { 'err' } else { 'ok' }) }; return }
    $ver = [string]$s.Latest['Verzija']
    if ($Quiet -and -not $s.Mandatory) {
        if ($state.Upd.Notified -ne $ver) {
            $state.Upd.Notified = $ver
            Show-Toast "Verzija $ver je spremna za instalaciju (sada imaš $AppVersion)." 'info' $null 'Nova verzija Cer IT-a' 'Ažuriraj' { Open-UpdPending -StartNow }
        }
        return
    }
    $state.Upd.Notified = $ver
    Show-UpdDialog $s
}

# ---------- prozor: Dostupna je nova verzija ----------
function Show-UpdDialog($s, [switch]$StartNow) {
    if ($null -ne $state.UpdDlg) { [void]$state.UpdDlg.Win.Activate(); return }
    $w = New-WpfWindow $azurXaml
    Add-Chrome $w
    $own = @($pWin, $lnWin, $mainWin | Where-Object { $null -ne $_ -and $_.IsVisible }) | Select-Object -First 1
    if ($own -and (Test-CerWinActive $own)) { $w.Owner = (Get-CerOwner $own) } elseif ($null -ne $lnWin -and $lnWin.IsVisible) { $w.Owner = (Get-CerOwner $lnWin) } else { $w.WindowStartupLocation = 'CenterScreen'; $w.Topmost = $true }
    $d = @{ Win = $w; S = $s; Done = $false; Busy = $false; Prog = $null; StartNow = [bool]$StartNow }
    foreach ($n in @('UpdTitle', 'UpdVer', 'UpdMeta', 'UpdMandatory', 'UpdMandatoryText', 'UpdNotes', 'UpdMsg', 'UpdNow', 'UpdLater',
                     'UpdNotesPanel', 'UpdProg', 'UpdProgPct', 'UpdProgTitle', 'UpdProgBar', 'UpdProgInfo',
                     'UpdS1I', 'UpdS1R', 'UpdS2I', 'UpdS2R', 'UpdS3I', 'UpdS3R', 'UpdS4I', 'UpdS4R')) { $d[$n] = $w.FindName($n) }
    $state.UpdDlg = $d
    $l = $s.Latest
    $d.UpdVer.Text = "Instalirana: $AppVersion    →    Nova: $($l['Verzija'])"
    $d.UpdMeta.Text = "Objavljena $(([datetime]$l['Datum']).ToString('dd.MM.yyyy HH:mm'))$(if ([string]$l['Objavio']) { ", objavio $($l['Objavio'])" })."
    $notes = foreach ($r in $s.Notes.Rows) {
        $t = ([string]$r['Napomene']).Trim()
        "$($r['Verzija'])  ($(([datetime]$r['Datum']).ToString('dd.MM.yyyy')))`r`n" + $(if ($t) { $t -replace "`r?`n", "`r`n" } else { '(bez opisa)' }) +
        $(if (([string]$r['Setup']).Trim()) { "`r`nNa serveru treba: $(([string]$r['Setup']).Trim())" })
    }
    $d.UpdNotes.Text = (@($notes) -join "`r`n`r`n")
    if ($s.Mandatory) {
        $d.UpdMandatory.Visibility = 'Visible'
        $d.UpdMandatoryText.Text = 'Ova verzija je obavezna - stara verzija se ne može koristiti dok se ne ažurira.'
        $d.UpdLater.Content = 'Zatvori aplikaciju'
    }
    # mogu li se zamijeniti fajl za ovaj nacin pokretanja
    $can = $true
    if ($AppRun.Kind -eq 'dev') { $can = $false; Set-Msg $d.UpdMsg 'Pokrenuto iz izvornog koda - ažuriranje radi u izgrađenoj aplikaciji (.exe ili .ps1).' 'muted' }
    elseif ($AppRun.Build) { $can = $false; Set-Msg $d.UpdMsg 'Pokrenuto iz foldera izdanja projekta (dist) - njega pravi Build.bat, pa se ne zamjenjuje verzijom iz baze.' 'muted' }
    elseif ($AppRun.Kind -eq 'exe' -and [long]$l['VelExe'] -eq 0) { $can = $false; Set-Msg $d.UpdMsg 'Objavljena verzija nema .exe (objavljen je samo .ps1) - javi onome ko objavljuje verzije.' 'err' }
    elseif ($AppRun.Kind -eq 'ps1' -and [long]$l['VelPs1'] -eq 0) { $can = $false; Set-Msg $d.UpdMsg 'Objavljena verzija nema .ps1 (objavljen je samo .exe) - javi onome ko objavljuje verzije.' 'err' }
    else { Set-Msg $d.UpdMsg "Zamjenjuje se: $($AppRun.File). Prethodna verzija se čuva kao .bak, config.ini se ne mijenja." 'muted' }
    $d.UpdNow.IsEnabled = $can
    $d.UpdNow.Add_Click({ Invoke-AppUpdate })
    # Kasnije / Prekini: dok traje preuzimanje dugme prekida preuzimanje (prozor ostaje otvoren)
    $d.UpdLater.Add_Click({ if ($state.UpdDlg.Busy) { if ($state.UpdDlg.Prog) { $state.UpdDlg.Prog.Cancel = $true } } else { $state.UpdDlg.Win.Close() } })
    $w.Add_Closing({ param($sender, $e) if ($state.UpdDlg.Busy) { $e.Cancel = $true; if ($state.UpdDlg.Prog) { $state.UpdDlg.Prog.Cancel = $true } } })
    # iz obavjestenja "Azuriraj": azuriranje krene cim se prozor prikaze
    $w.Add_ContentRendered({ $d = $state.UpdDlg; if ($d.StartNow -and $d.UpdNow.IsEnabled) { $d.StartNow = $false; Invoke-AppUpdate } })
    $w.Add_Closed({
        $d = $state.UpdDlg; $state.UpdDlg = $null
        if ($d.S.Mandatory -and -not $d.Done) { Exit-App }        # obavezna verzija: bez azuriranja nema rada
    })
    [void]$w.ShowDialog()
}
# ---------- napredak azuriranja uzivo (3.34.3) ----------
# Preuzimanje radi u pozadini (runspace) i cita fajl iz baze u dijelovima od 64 KB (SequentialAccess), pa se procenat,
# brzina i preostalo vrijeme vide uzivo; SHA-256 se racuna usput. Prozor ostaje odziv (Prekini radi u svakom trenutku).
$UpdDlWorker = {
    param($c, $auth, $encrypt, $sql, $id, $kind, $path, $prog)
    $ErrorActionPreference = 'Stop'
    try {
        $imp = $null; if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }   # 3.47.0: SQL prijava bez impersonacije
        try {
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $b['Data Source'] = $c.Server; $b['Initial Catalog'] = $c.Database; $b['Application Name'] = 'CerIT'
            $b['Pooling'] = $false; $b['Connect Timeout'] = 10; $b['Encrypt'] = [bool]$encrypt
            $b['TrustServerCertificate'] = $true
            if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }   # 3.47.0
            $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
            try {
                $conn.Open()
                $cmd = $conn.CreateCommand()
                $cmd.CommandText = $sql; $cmd.CommandTimeout = 300
                [void]$cmd.Parameters.Add('@id', [System.Data.SqlDbType]::Int); $cmd.Parameters['@id'].Value = [int]$id
                [void]$cmd.Parameters.Add('@vrsta', [System.Data.SqlDbType]::NVarChar, 10); $cmd.Parameters['@vrsta'].Value = [string]$kind
                $rd = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
                try {
                    if (-not $rd.Read()) { throw 'Verzija više ne postoji u bazi.' }
                    [void]$rd.GetValue(0)                                           # Verzija (kolone se citaju redom)
                    if ($rd.IsDBNull(1)) { throw 'U bazi nema fajla za ovaj način pokretanja.' }
                    $fs = [IO.File]::Open($path, [IO.FileMode]::Create, [IO.FileAccess]::Write, [IO.FileShare]::None)
                    $sha = [Security.Cryptography.SHA256]::Create()
                    try {
                        $buf = New-Object byte[] 65536
                        $off = [long]0
                        while ($true) {
                            if ($prog.Cancel) { throw 'Preuzimanje je prekinuto.' }
                            $n = $rd.GetBytes(1, $off, $buf, 0, $buf.Length)
                            if ($n -le 0) { break }
                            $fs.Write($buf, 0, $n)
                            [void]$sha.TransformBlock($buf, 0, $n, $null, 0)
                            $off += $n
                            $prog.Done = $off
                        }
                        [void]$sha.TransformFinalBlock((New-Object byte[] 0), 0, 0)
                        $hash = -join @($sha.Hash | ForEach-Object { $_.ToString('X2') })
                    } finally { $fs.Dispose(); $sha.Dispose() }
                    $shaDb = $(if ($rd.IsDBNull(2)) { '' } else { ([string]$rd.GetValue(2)).Trim().ToUpper() })
                    return @{ Ok = $true; Sha = $hash; ShaDb = $shaDb; Bytes = $off }
                } finally { $rd.Dispose() }
            } finally { $conn.Dispose() }
        } finally { if ($imp) { $imp.Dispose() } }
    } catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        return @{ Ok = $false; Error = $ex.Message }
    }
}
function Format-UpdBytes([double]$b) {
    if ($b -ge 1MB) { return ('{0:N1} MB' -f ($b / 1MB)) }
    return ('{0:N0} KB' -f ([Math]::Max(0, $b) / 1KB))
}
# korak: wait (prazan krug), run (pun krug u boji akcenta), done (kvacica), err (X)
function Set-UpdStep($d, [int]$n, [string]$st, [string]$right = $null) {
    $i = $d["UpdS${n}I"]
    $g = switch ($st) { 'run' { @(0xEA3B, 'AccentTextBrush') } 'done' { @(0xE73E, 'OkBrush') } 'err' { @(0xE711, 'ErrBrush') } default { @(0xEA3A, 'MutedBrush') } }
    $i.Text = [string][char]$g[0]
    $i.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $g[1])
    if ($null -ne $right) { $d["UpdS${n}R"].Text = $right }
}
function Set-UpdProgress($d, [double]$pct, [string]$title, [string]$info) {
    $d.UpdProgBar.Value = [Math]::Max(0, [Math]::Min(100, $pct))
    $d.UpdProgPct.Text = ('{0:N0} %' -f [Math]::Floor($d.UpdProgBar.Value))
    if ($null -ne $title) { $d.UpdProgTitle.Text = $title }
    if ($null -ne $info) { $d.UpdProgInfo.Text = $info }
}
# prikaz: napredak umjesto spiska izmjena (ili nazad, poslije greske / prekida)
function Set-UpdProgressMode($d, [bool]$on) {
    $d.UpdProg.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' })
    $d.UpdNotesPanel.Visibility = $(if ($on) { 'Collapsed' } else { 'Visible' })
    $d.UpdNow.Visibility = $(if ($on) { 'Collapsed' } else { 'Visible' })
    $d.UpdLater.Content = $(if ($on) { 'Prekini' } elseif ($d.S.Mandatory) { 'Zatvori aplikaciju' } else { 'Kasnije' })
    $d.UpdTitle.Text = $(if ($on) { 'Ažuriranje u toku' } else { 'Dostupna je nova verzija' })
}

# Preuzimanje (uzivo), provjera SHA-256, pomocna skripta i izlaz (skripta zamijeni fajl i ponovo pokrene Cer IT)
function Invoke-AppUpdate {
    $d = $state.UpdDlg; $l = $d.S.Latest
    if ($d.Busy) { return }
    $target = $AppRun.File; $dir = Split-Path -Parent $target; $new = $target + '.novo'
    try { [IO.File]::WriteAllBytes($new, [byte[]]@()) }
    catch { Set-Msg $d.UpdMsg "Nema prava pisanja u folder $dir. Premjesti aplikaciju u folder u koji smiješ pisati (npr. C:\CerIT ili D:\CerIT) i pokreni je odatle." 'err'; return }
    $conn = Get-UpdConn
    if (-not $conn) { Set-Msg $d.UpdMsg 'Server ili prijava nisu dostupni.' 'err'; return }
    $ver = [string]$l['Verzija']
    $total = [long]$(if ($AppRun.Kind -eq 'exe') { $l['VelExe'] } else { $l['VelPs1'] })
    $d.Busy = $true
    $d.Prog = [hashtable]::Synchronized(@{ Done = [long]0; Cancel = $false })
    Set-UpdProgressMode $d $true
    foreach ($n in 1..4) { Set-UpdStep $d $n 'wait' '' }
    Set-UpdStep $d 1 'run' ('0 od ' + (Format-UpdBytes $total))
    Set-UpdProgress $d 0 "Preuzimam verziju $ver..." 'Povezujem se sa bazom...'
    Set-Msg $d.UpdMsg "Zamjenjuje se: $target. Prethodna verzija se čuva kao .bak, config.ini se ne mijenja." 'muted'
    $res = $null; $err = $null
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $OPool
    [void]$ps.AddScript($UpdDlWorker.ToString()).AddArgument($conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument($sqlUpdGet).AddArgument([int]$l['Id']).AddArgument([string]$AppRun.Kind).AddArgument($new).AddArgument($d.Prog)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $h = $ps.BeginInvoke()
        while (-not $h.IsCompleted) {
            $done = [long]$d.Prog.Done; $sec = [Math]::Max(0.2, $sw.Elapsed.TotalSeconds)
            if ($done -gt 0) {
                $speed = $done / $sec
                $left = $(if ($total -gt $done -and $speed -gt 0) { [Math]::Ceiling(($total - $done) / $speed) } else { 0 })
                $pct = $(if ($total -gt 0) { 85.0 * $done / $total } else { 40 })
                Set-UpdProgress $d $pct $null ('{0} od {1}  ·  {2}/s{3}' -f (Format-UpdBytes $done), (Format-UpdBytes $total), (Format-UpdBytes $speed), $(if ($left -gt 0) { "  ·  još oko $left s" } else { '' }))
                $d.UpdS1R.Text = ('{0} od {1}' -f (Format-UpdBytes $done), (Format-UpdBytes $total))
            }
            if ($d.Prog.Cancel) { $d.UpdLater.IsEnabled = $false; $d.UpdProgInfo.Text = 'Prekidam...' }
            Flush-UI $d.Win
            Start-Sleep -Milliseconds 40
        }
        $out = $ps.EndInvoke($h)
        if ($null -ne $out -and $out.Count -gt 0) { $res = $out[0] }
    } catch { $err = $_.Exception.Message }
    finally { $ps.Dispose() }
    if (-not $err) {
        if ($null -eq $res) { $err = 'Preuzimanje nije vratilo rezultat.' }
        elseif (-not $res.Ok) { $err = [string]$res.Error }
    }
    if (-not $err) {
        Set-UpdStep $d 1 'done' (Format-UpdBytes $res.Bytes)
        Set-UpdStep $d 2 'run'
        Set-UpdProgress $d 88 'Provjeravam ispravnost fajla...' ('Preuzeto {0} za {1:N1} s.' -f (Format-UpdBytes $res.Bytes), $sw.Elapsed.TotalSeconds)
        Flush-UI $d.Win; Start-Sleep -Milliseconds 250
        if (-not $res.ShaDb -or $res.Sha -ne $res.ShaDb) { $err = 'SHA-256 preuzetog fajla se ne slaže sa objavljenim - fajl nije postavljen, ostaje stara verzija.'; Set-UpdStep $d 2 'err' }
    }
    if ($err) {
        Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue
        $d.Busy = $false; $d.UpdLater.IsEnabled = $true
        if ($d.Prog.Cancel) { Set-UpdProgressMode $d $false; Set-Msg $d.UpdMsg 'Preuzimanje je prekinuto - ostaje trenutna verzija.' 'muted'; return }
        Set-UpdStep $d 1 $(if ($d.UpdS2I.Text -eq [string][char]0xE711) { 'done' } else { 'err' })
        Set-UpdProgress $d $d.UpdProgBar.Value 'Ažuriranje nije uspjelo' $err
        $d.UpdLater.Content = $(if ($d.S.Mandatory) { 'Zatvori aplikaciju' } else { 'Zatvori' })
        $d.UpdNow.Visibility = 'Visible'; $d.UpdNow.Content = 'Pokušaj ponovo'
        Set-Msg $d.UpdMsg ('Ažuriranje nije uspjelo: ' + $err) 'err'
        return
    }
    Set-UpdStep $d 2 'done' 'ispravan'
    Set-UpdStep $d 3 'run'
    Set-UpdProgress $d 93 'Pripremam zamjenu...' 'Pomoćni program će zamijeniti fajl čim se Cer IT zatvori.'
    Flush-UI $d.Win
    try {
        $tmp = Join-Path ([IO.Path]::GetTempPath()) 'CerIT'
        if (-not (Test-Path -LiteralPath $tmp)) { [void](New-Item -ItemType Directory -Path $tmp -Force) }
        $helper = Join-Path $tmp 'Azuriraj-CerIT.ps1'
        [IO.File]::WriteAllText($helper, $UpdHelperText, (New-Object System.Text.UTF8Encoding($true)))
        # ikona aplikacije za prozorcic napretka pomocnog programa
        $icon = Join-Path $tmp 'CerIT-ikona.png'
        try {
            $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
            $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-BrandIcon 96)))
            $fsI = [IO.File]::Create($icon); try { $enc.Save($fsI) } finally { $fsI.Dispose() }
        } catch { $icon = '' }
        $a = $ThemeAccents[$state.Accent]; if ($null -eq $a) { $a = $ThemeAccents['MacPlava'] }
        $self = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        $cfg = [ordered]@{ Pid = $PID; Verzija = $ver; Stara = $AppVersion; Target = $target; New = $new; Backup = ($target + '.bak')
                           Run = $(if ($AppRun.Kind -eq 'exe') { $target } else { $self })
                           Args = $(if ($AppRun.Kind -eq 'exe') { '' } else { "-NoLogo -STA -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$target`"" })
                           Log = (Join-Path $tmp 'azuriranje.log')
                           Dark = [bool](Test-ThemeDark); Accent = [string]$a.A; Icon = $icon; Fontovi = [string]$state.FontDir }
        $cfgFile = Join-Path $tmp 'azuriranje.json'
        [IO.File]::WriteAllText($cfgFile, ($cfg | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
        # 4.0.0: pomocni program u istom PowerShellu 7.6 (pwsh.exe), bez konzole
        $si = New-Object System.Diagnostics.ProcessStartInfo
        $si.FileName = $self
        $si.Arguments = '-NoLogo -STA -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $helper + '" -Cfg "' + $cfgFile + '"'
        $si.UseShellExecute = $false; $si.CreateNoWindow = $true; $si.WorkingDirectory = $tmp
        [void][System.Diagnostics.Process]::Start($si)
    }
    catch {
        Remove-Item -LiteralPath $new -Force -ErrorAction SilentlyContinue
        $d.Busy = $false; $d.UpdLater.IsEnabled = $true
        Set-UpdStep $d 3 'err'
        Set-UpdProgress $d 93 'Ažuriranje nije uspjelo' $_.Exception.Message
        $d.UpdLater.Content = $(if ($d.S.Mandatory) { 'Zatvori aplikaciju' } else { 'Zatvori' })
        Set-Msg $d.UpdMsg ('Ažuriranje nije uspjelo: ' + $_.Exception.Message) 'err'
        return
    }
    Write-AuditLog "AZURIRANJE  $AppVersion -> $ver  ($target)"
    Set-UpdStep $d 3 'done'
    Set-UpdStep $d 4 'run'
    Set-UpdProgress $d 100 "Verzija $ver je spremna" 'Cer IT se zatvara i ponovo pokreće - napredak zamjene se vidi u malom prozoru.'
    $d.UpdLater.IsEnabled = $false
    Set-Msg $d.UpdMsg "Verzija $ver je preuzeta i provjerena." 'ok' -NoToast
    $d.Done = $true
    Flush-UI $d.Win
    Start-Sleep -Milliseconds 900
    $d.Busy = $false
    $d.Win.Close()
    Exit-App
}

# ---------- znacka "nova verzija" u trakama prozora (3.34.3) ----------
# Ikona preuzimanja sa crvenom tackom lijevo od dugmeta za temu (Launcher i svi moduli); vidi se dok postoji novija
# verzija koja nije instalirana (npr. poslije "Kasnije"); klik otvara prozor za azuriranje.
$state.UpdButtons = New-Object System.Collections.ArrayList
function Add-UpdButtons {
    foreach ($tb in @($lnBtnTheme, $sBtnTheme, $wBtnTheme, $oBtnTheme, $kBtnTheme, $pBtnTheme, $fBtnTheme, $prBtnTheme, $ktBtnTheme)) {
        if ($null -eq $tb -or $tb.Parent -isnot [System.Windows.Controls.Panel]) { continue }
        try {
            $b = New-Object System.Windows.Controls.Button
            $b.Style = $tb.FindResource('UpdButton')
            $b.Margin = New-Object System.Windows.Thickness(0, 0, 4, 0)
            $b.VerticalAlignment = 'Center'
            $b.Visibility = 'Collapsed'
            $b.Add_Click({ Open-UpdPending })
            $pn = $tb.Parent
            $pn.Children.Insert($pn.Children.IndexOf($tb), $b)
            [void]$state.UpdButtons.Add($b)
        } catch { }
    }
}
function Set-UpdBadge($s) {
    $state.Upd.Pending = $s
    $on = ($null -ne $s -and $s.Newer -and $AppRun.Kind -ne 'dev' -and -not $AppRun.Build)
    $tip = $(if ($on) { "Dostupna je nova verzija $([string]$s.Latest['Verzija']) (sada: $AppVersion) - klikni za ažuriranje." } else { $null })
    foreach ($b in $state.UpdButtons) { $b.Visibility = $(if ($on) { 'Visible' } else { 'Collapsed' }); $b.ToolTip = $tip }
}
function Open-UpdPending([switch]$StartNow) {
    $s = $state.Upd.Pending
    if ($null -eq $s) { $s = $state.Upd.Last }
    if ($null -eq $s -or -not $s.Newer) { return }
    Show-UpdDialog $s -StartNow:$StartNow
}
Add-UpdButtons

# ---------- objava nove verzije (programer: config.ini [Azuriranje] Objavljivanje = 1) ----------
# Verzija se cita iz samih fajlova: CerIT.ps1 ($AppVersion) i CerIT.exe (verzija fajla, koju Build upisuje). Moraju se slagati.
function Get-BuildFileInfo([string]$folder) {
    $r = @{ Exe = $null; Ps1 = $null; Ver = ''; Err = ''; Lines = @() }
    if (-not $folder -or -not (Test-Path -LiteralPath $folder)) { $r.Err = 'Izaberi folder izdanja (u njemu su CerIT.exe i / ili CerIT.ps1 iz Build.bat).'; return $r }
    $vers = @()
    $p = Join-Path $folder 'CerIT.ps1'
    if (Test-Path -LiteralPath $p) {
        $txt = [IO.File]::ReadAllText($p)
        if ($txt -match "\`$AppVersion\s*=\s*'([^']+)'" -and $txt -notmatch '\$CerRoot\s*=\s*\$PSScriptRoot') {
            $r.Ps1 = $p; $vers += $Matches[1]; $r.Lines += ("CerIT.ps1  {0}  ({1:N0} KB, {2:dd.MM.yyyy HH:mm})" -f $Matches[1], ((Get-Item -LiteralPath $p).Length / 1KB), (Get-Item -LiteralPath $p).LastWriteTime)
        } else { $r.Lines += 'CerIT.ps1 u ovom folderu nije izgrađena aplikacija (to je pokretač izvornog koda) - preskače se.' }
    }
    $e = Join-Path $folder 'CerIT.exe'
    if (Test-Path -LiteralPath $e) {
        $fv = [string]([Diagnostics.FileVersionInfo]::GetVersionInfo($e).FileVersion)
        $v = ($fv -replace '^(\d+\.\d+\.\d+)(\.0)?$', '$1')
        $r.Exe = $e; $vers += $v; $r.Lines += ("CerIT.exe  {0}  ({1:N0} KB, {2:dd.MM.yyyy HH:mm})" -f $v, ((Get-Item -LiteralPath $e).Length / 1KB), (Get-Item -LiteralPath $e).LastWriteTime)
    }
    if (-not $r.Exe -and -not $r.Ps1) { $r.Err = 'U folderu nema izgrađene aplikacije (CerIT.exe / CerIT.ps1). Pokreni Build.bat i izaberi folder dist.'; return $r }
    $u = @($vers | Select-Object -Unique)
    if ($u.Count -gt 1) { $r.Err = "Verzije se ne slažu ($($vers -join ' / ')) - ponovo pokreni Build.bat."; return $r }
    if ($u[0] -notmatch '^\d+\.\d+\.\d+$') { $r.Err = "Neispravna verzija u fajlu: '$($u[0])'."; return $r }
    $r.Ver = $u[0]
    return $r
}
function Get-ChangelogNotes([string]$folder, [string]$ver) {      # odjeljak "## <verzija>" iz CHANGELOG.md (folder izdanja ili iznad)
    foreach ($f in @((Join-Path $folder 'CHANGELOG.md'), (Join-Path (Split-Path -Parent $folder) 'CHANGELOG.md'))) {
        if (-not $f -or -not (Test-Path -LiteralPath $f)) { continue }
        $t = [IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) -replace "`r`n", "`n"
        $m = [regex]::Match($t, "(?ms)^##\s+" + [regex]::Escape($ver) + "\s*\n(.*?)(?=^##\s|\z)")
        if ($m.Success) { return ($m.Groups[1].Value.Trim() -replace '\*\*', '' -replace "`n", "`r`n") }
    }
    return ''
}
function Show-PubDialog {
    if (-not $UpdPublish) { return }
    $w = New-WpfWindow $objavaXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $pWin)
    $d = @{ Win = $w; Info = $null }
    foreach ($n in @('PubFolder', 'PubBrowse', 'PubFiles', 'PubDb', 'PubNotes', 'PubMandatory', 'PubSetup', 'PubMsg', 'PubOk', 'PubCancel')) { $d[$n] = $w.FindName($n) }
    $state.PubDlg = $d
    $d.PubFolder.Text = $(if ($UpdFolder) { $UpdFolder } elseif ($AppRun.Kind -eq 'dev') { Join-Path $CerAppDir 'dist' } else { $AppDir })
    $d.PubBrowse.Add_Click({
        $fb = New-Object System.Windows.Forms.FolderBrowserDialog
        $fb.Description = 'Folder izdanja (CerIT.exe i CerIT.ps1 iz Build.bat - obično dist\ projekta)'
        if (Test-Path -LiteralPath $state.PubDlg.PubFolder.Text) { $fb.SelectedPath = $state.PubDlg.PubFolder.Text }
        if ($fb.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $state.PubDlg.PubFolder.Text = $fb.SelectedPath; Update-PubDialog -Notes }
    })
    $d.PubOk.Add_Click({ Invoke-Publish $false })
    $d.PubCancel.Add_Click({ $state.PubDlg.Win.Close() })
    $w.Add_ContentRendered({ Update-PubDialog -Notes -Db })
    $w.Add_Closed({ $state.PubDlg = $null })
    [void]$w.ShowDialog()
}
function Update-PubDialog([switch]$Notes, [switch]$Db) {
    $d = $state.PubDlg
    $i = Get-BuildFileInfo $d.PubFolder.Text
    $d.Info = $i
    $d.PubFiles.Text = $(if ($i.Lines.Count) { $i.Lines -join "`r`n" } else { '' })
    if ($i.Err) { Set-Msg $d.PubMsg $i.Err 'err'; $d.PubOk.IsEnabled = $false } else { Set-Msg $d.PubMsg "Objavljuje se verzija $($i.Ver)." 'muted'; $d.PubOk.IsEnabled = $true }
    if ($Notes -and $i.Ver -and -not $d.PubNotes.Text.Trim()) { $d.PubNotes.Text = Get-ChangelogNotes $d.PubFolder.Text $i.Ver }
    if ($Db) { [void](Get-UpdStatus) }
    $last = $state.Upd.Last
    $d.PubDb.Text = $(if ($last -and $last.Latest) { "U bazi je zadnja: $($last.Latest['Verzija']) ($(([datetime]$last.Latest['Datum']).ToString('dd.MM.yyyy HH:mm')))." } else { $state.Upd.Info })
    if ($i.Ver -and $last -and $last.Latest -and (ConvertTo-VerNum $i.Ver) -lt [long]$last.Latest['Broj']) {
        Set-Msg $d.PubMsg "Verzija $($i.Ver) je starija od zadnje u bazi ($($last.Latest['Verzija'])) - korisnici je ne bi dobili. Podigni verziju i ponovo pokreni Build.bat." 'err'
        $d.PubOk.IsEnabled = $false
    }
}
function Invoke-Publish([bool]$replace) {
    $d = $state.PubDlg; $i = $d.Info
    if ($null -eq $i -or $i.Err) { return }
    $conn = Get-UpdConn
    if (-not $conn) { Set-Msg $d.PubMsg 'Server ili prijava nisu dostupni.' 'err'; return }
    $notes = $d.PubNotes.Text.Trim()
    if (-not $notes) { Set-Msg $d.PubMsg 'Upiši šta je novo - korisnici to vide u prozoru za ažuriranje.' 'err'; [void]$d.PubNotes.Focus(); return }
    try {
        $exe = $null; $exeSha = $null; $ps1 = $null; $ps1Sha = $null
        if ($i.Exe) { $exe = [IO.File]::ReadAllBytes($i.Exe); $exeSha = (Get-FileHash -LiteralPath $i.Exe -Algorithm SHA256).Hash }
        if ($i.Ps1) { $ps1 = [IO.File]::ReadAllBytes($i.Ps1); $ps1Sha = (Get-FileHash -LiteralPath $i.Ps1 -Algorithm SHA256).Hash }
        $bin = [System.Data.SqlDbType]::VarBinary
        $prm = @{ '@verzija' = (New-OVarchar $i.Ver 20); '@broj' = @{ Type = [System.Data.SqlDbType]::BigInt; Value = (ConvertTo-VerNum $i.Ver) }
                  '@objavio' = (New-CerNText $WinUser 128); '@napomene' = (New-CerNText $notes -1); '@obavezna' = [bool]($d.PubMandatory.IsChecked -eq $true)
                  '@setup' = (New-CerNText $d.PubSetup.Text.Trim() 400); '@zamijeni' = [int]$(if ($replace) { 1 } else { 0 })
                  '@exe' = @{ Type = $bin; Size = -1; Value = $exe }; '@exeSha' = (New-OVarchar $exeSha 64)
                  '@ps1' = @{ Type = $bin; Size = -1; Value = $ps1 }; '@ps1Sha' = (New-OVarchar $ps1Sha 64) }
        Invoke-OSql $conn $sqlUpdPublish $prm 'table' 300
    } catch { Set-Msg $d.PubMsg ('Objava nije uspjela: ' + $_.Exception.Message) 'err'; return }
    if ([int]$state.ORes.Tables[0].Rows[0]['Rezultat'] -eq 2) {
        if (Show-Confirm $d.Win 'Verzija već postoji' "Verzija $($i.Ver) je već objavljena.`r`n`r`nZamijeniti je ovim fajlovima? Ko je već ažurirao na $($i.Ver) neće dobiti ponovo istu verziju." 'Zamijeni' $true) { Invoke-Publish $true }
        return
    }
    if ([string]$state.IniSaved['Azuriranje/FolderIzdanja'] -cne $d.PubFolder.Text -and (Update-IniFile $IniFile ([ordered]@{ 'Azuriranje/FolderIzdanja' = $d.PubFolder.Text }))) {
        $state.IniSaved['Azuriranje/FolderIzdanja'] = $d.PubFolder.Text; $script:UpdFolder = $d.PubFolder.Text
    }
    Write-AuditLog "OBJAVA VERZIJE  $($i.Ver)  ($(@($i.Exe, $i.Ps1 | Where-Object { $_ } | ForEach-Object { [IO.Path]::GetFileName($_) }) -join ', '))$(if ($d.PubMandatory.IsChecked) { '  obavezna' })"
    [void](Get-UpdStatus)
    Update-PUpd
    $d.Win.Close()
    Set-Msg $pStatus "Objavljena je verzija $($i.Ver). Ostali korisnici dobijaju obavještenje pri sljedećoj prijavi (ili u roku od 3 sata)." 'ok'
}

# ---------- Podesavanja: kartica Verzija i azuriranje ----------
function Update-PUpd {
    if ($null -eq $pWin) { return }
    $pWin.FindName('TxtUpdVerP').Text = "Instalirana verzija: $AppVersion    ·    $($UpdKindName[$AppRun.Kind])$(if ($AppRun.Kind -ne 'dev') { ": $($AppRun.File)" })$(if ($AppRun.Build) { '  (folder izdanja projekta)' })" +
        $(if ($UpdPublish) { "`r`nObjavljivanje je uključeno; folder izdanja: $(if ($UpdFolder) { $UpdFolder } else { '(bira se pri objavi)' })" } else { '' })
    $pWin.FindName('TxtUpdDbP').Text = $(if ($state.Upd.Info) { $state.Upd.Info } else { 'Provjera još nije rađena u ovoj sesiji.' }) + $(if (-not $UpdCheckOn) { '  Automatska provjera je isključena (config.ini [Azuriranje] Provjera = 0).' })
    $pWin.FindName('BtnUpdPubP').Visibility = $(if ($UpdPublish) { 'Visible' } else { 'Collapsed' })
}
$pWin.FindName('BtnUpdCheckP').Add_Click({ Invoke-UpdCheck -Manual })
$pWin.FindName('BtnUpdPubP').Add_Click({ Show-PubDialog })
$pWin.Add_IsVisibleChanged({ if ($pWin.IsVisible) { Update-PUpd } })

# ---------- povremena provjera (svaka 3 sata dok je korisnik prijavljen) ----------
$UpdTimer = New-Object System.Windows.Threading.DispatcherTimer
$UpdTimer.Interval = [TimeSpan]::FromHours(3)
$UpdTimer.Add_Tick({ Invoke-UpdCheck -Quiet })
