
# ---------- Dugme Pocetna u traci svakog modula (3.70.0: skriveno - Pocetna je u bocnom meniju; ostaje za tastaturu / kod) ----------
foreach ($hp in @(@($sWin, 'BtnHomeS'), @($wWin, 'BtnHomeW'), @($oWin, 'BtnHomeO'), @($kWin, 'BtnHomeK'), @($pWin, 'BtnHomeP'), @($fWin, 'BtnHomeF'), @($prWin, 'BtnHomePr'), @($ktWin, 'BtnHomeKt'), @($ntWin, 'BtnHomeNt'))) {
    $hb = $hp[0].FindName($hp[1])
    if ($null -ne $hb) { $hb.Add_Click({ Show-Home -Launcher }) }
}

# =====================================================================
#  PRIJAVA, LAUNCHER, ODJAVA, IZLAZ
# =====================================================================
# Provjera lozinke: kratka konekcija (SELECT 1) sa kredencijalima naloga na server / bazu iz config.ini.
# netonly sam po sebi ne provjerava lozinku, pa je ovo jedini nacin da se pogresna lozinka vidi odmah.
# Rezultat: 'ok' | 'bad' (pogresna lozinka / nalog nema pristup) | 'offline' (server nedostupan) | 'skip' (nema servera)
$sqlPrijavaKorisnik = Get-CerText 'sql\PrijavaKorisnik.sql'          # 3.49.0: korisnik Pantheona za evidenciju izmjena
function Test-Login([string]$pass) {
    $state.LoginErr = ''
    $state.CerUid = $null; $state.CerUidSrc = ''; $state.CerUidName = ''      # 3.49.0: odredi se ponovo za ovu prijavu
    $server = $sServer.Text.Trim().Replace('"', '')
    $db     = $sDb.Text.Trim()
    if (-not $server -or -not $db) { return 'skip' }
    try {
        Use-Sql -Conn @{ Server = $server; Database = $db; Pass = $pass } {
            param($c)
            $cmd = $c.CreateCommand()
            $cmd.CommandText = 'SELECT 1'
            $cmd.CommandTimeout = 10
            [void]$cmd.ExecuteScalar()
            # 3.49.0: korisnik Pantheona za evidenciju izmjena (veza iz SQL prijava ili sama prijava); greska ne smeta prijavi
            try {
                $q = $c.CreateCommand(); $q.CommandText = $sqlPrijavaKorisnik; $q.CommandTimeout = 10
                $rd = $q.ExecuteReader()
                try {
                    if ($rd.Read() -and $rd['Id'] -isnot [DBNull]) {
                        $state.CerUid = [int]$rd['Id']; $state.CerUidSrc = [string]$rd['Izvor']
                        $state.CerUidName = ([string]$rd['Korisnik']).Trim() + $(if (([string]$rd['ImePrezime']).Trim()) { ' (' + ([string]$rd['ImePrezime']).Trim() + ')' } else { '' })
                    }
                } finally { $rd.Dispose() }
            } catch { }
        }
        return 'ok'
    }
    catch {
        $ex = $_.Exception
        while ($ex -and $ex -isnot [System.Data.SqlClient.SqlException] -and $ex.InnerException) { $ex = $ex.InnerException }
        $state.LoginErr = $ex.Message
        # 18456 / 18452 = prijava odbijena (pogresna lozinka, nepoznat nalog), 18470 / 18486-18488 = nalog
        # iskljucen / zakljucan / istekla lozinka, 4060 = nalog nema pristup bazi
        if ($ex -is [System.Data.SqlClient.SqlException] -and
            (@(18452, 18456, 18470, 18486, 18487, 18488, 4060) -contains $ex.Number)) { return 'bad' }
        return 'offline'
    }
}

function Get-Greeting {
    $h = (Get-Date).Hour
    if ($h -lt 12) { return 'Dobro jutro' }
    if ($h -lt 18) { return 'Dobar dan' }
    return 'Dobro veče'
}

# 3.47.0: nalog sa kojim se radi poslije prijave - Windows nalog iz config.ini ili SQL login; tekstovi naloga u prozorima
function Set-CerLoginIdentity {
    if ($state.AuthMode -eq 'SQL') { $script:LoginUser = [string]$state.SqlUser; $script:LoginName = [string]$state.SqlUser; $script:LoginDomain = $null }
    else { $script:LoginUser = $WinAccount; $script:LoginName = $WinLoginName; $script:LoginDomain = $WinLoginDomain }
    $kind = $(if ($state.AuthMode -eq 'SQL') { 'SQL Server' } else { 'Windows, netonly' })
    Update-CerSideUser                                                      # 3.70.0: korisnik u bocnom meniju (svi prozori)
    $evid = $(if ($state.CerUidSrc -eq 'veza') { "    |    Izmjene kao: $($state.CerUidName)" } else { '' })     # 3.49.0: povezani korisnik Pantheona
    foreach ($t in @($sSubTitle, $wSubTitle, $oSubTitle)) { if ($null -ne $t) { $t.Text = "Nalog: $LoginUser ($kind)    |    Licenca: $RoleName$evid" } }
    $mBtnGo.ToolTip = $(if ($state.AuthMode -eq 'SQL') { 'Pokreće SSMS sa serverom, bazom i SQL loginom; lozinka se upisuje u SSMS-u.' }
                       else { 'Pokreće SSMS sa mrežnim kredencijalima naloga. Lozinka se provjerava pri spajanju na server u SSMS-u.' })
}
# zadnji izabran nacin prijave i SQL login u config.ini (samo promjena)
function Save-LoginChoice {
    $want = [ordered]@{ 'Prijava/Autentifikacija' = [string]$state.AuthMode }
    if ($state.AuthMode -eq 'SQL') { $want['Prijava/SqlNalog'] = [string]$state.SqlUser }
    $ch = [ordered]@{}
    foreach ($k in $want.Keys) { if ([string]$state.IniSaved[$k] -cne $want[$k]) { $ch[$k] = $want[$k] } }
    if ($ch.Count -gt 0 -and (Update-IniFile $IniFile $ch)) { foreach ($k in $ch.Keys) { $state.IniSaved[$k] = $ch[$k] } }
}

function Invoke-Login {
    if (-not $AnyPerm) { return }
    $sqlMode = ($state.AuthSel -eq 'SQL')
    $sqlUser = $mSqlUser.Text.Trim()
    if ($sqlMode) {
        if (-not $sqlUser) { Set-Msg $mStatus 'Upiši korisničko ime SQL logina.' 'err'; [void]$mSqlUser.Focus(); return }
    }
    elseif (-not $WinAccount) { Set-Msg $mStatus "Nalog za prijavu nije upisan: u config.ini ($IniFile) upiši [Prijava] Nalog = DOMEN\korisnik, pa ponovo pokreni aplikaciju (ili izaberi SQL Server autentifikaciju)." 'err'; return }
    $pass = Get-Pass
    if (-not $pass) {
        Set-Msg $mStatus 'Unesi lozinku.' 'err'
        if ($mChkShow.IsChecked -eq $true) { [void]$mPwdText.Focus() } else { [void]$mPwdBox.Focus() }
        return
    }
    # nacin prijave vazi od provjere (konekcije koriste Get-CerAuth)
    $state.AuthMode = $(if ($sqlMode) { 'SQL' } else { 'Windows' })
    if ($sqlMode) { $state.SqlUser = $sqlUser }
    $mBtnLogin.IsEnabled = $false
    $mLoginTxt.Text = 'Provjeravam...'
    Set-Msg $mStatus 'Provjeravam prijavu na serveru...' 'muted'
    Set-Busy $mainWin $true
    Flush-UI $mainWin
    try     { $res = Test-Login $pass }
    finally {
        Set-Busy $mainWin $false
        $mBtnLogin.IsEnabled = $true
        $mLoginTxt.Text = 'Prijavi se'
    }
    $where = "server '$($sServer.Text.Trim())' / baza '$($sDb.Text.Trim())'"
    $who = $(if ($sqlMode) { "SQL login $sqlUser" } else { "Windows nalog $WinAccount" })
    if ($res -eq 'bad') {
        Write-AuditLog "PRIJAVA  ODBIJENA ($who, $where): $($state.LoginErr)"
        Set-Msg $mStatus ("Prijava nije uspjela: pogrešna lozinka ili nalog nema pristup ($who, $where).`n" + $state.LoginErr +
                          $(if ($sqlMode) { "`nAko je to korisnik Pantheona: Pantheon njegovu lozinku na SQL Serveru čuva šifrovanu, pa se Pantheon lozinkom ne može u Cer IT. Koristi Windows prijavu ili posebnu SQL prijavu za Cer IT (Šifarnici - SQL prijave - Nova)." } else { '' })) 'err'
        if ($mChkShow.IsChecked -eq $true) { [void]$mPwdText.Focus(); $mPwdText.SelectAll() } else { [void]$mPwdBox.Focus(); $mPwdBox.SelectAll() }
        return
    }
    Set-CerLoginIdentity
    Save-LoginChoice
    Sync-RememberedPassword
    Write-AuditLog ("PRIJAVA  provjera: $res ($who, $where)" + $(if ($state.CerUidSrc -eq 'veza') { "; izmjene kao korisnik Pantheona $($state.CerUidName) (Id $($state.CerUid))" } else { '' }))
    Set-Msg $mStatus '' 'muted'
    Show-Launcher $res
}

# 3.69.0 (novi izgled): oznaka veze ispod pozdrava i kartica Stanje (baza, server, nacin prijave, verzija). Boje su iz teme
# (OkBrush / ErrBrush / MutedBrush), pa prate promjenu teme.
function Update-LauncherState([string]$check, [string]$srv, [string]$db) {
    $k = $(switch ($check) { 'ok' { 'OkBrush' } 'offline' { 'ErrBrush' } default { 'MutedBrush' } })
    $lnConn.Text.Text = $(switch ($check) { 'ok' { "Povezano sa bazom $db" } 'offline' { 'Server nije dostupan' } default { 'Server i baza nisu podešeni' } })
    $lnConn.Bg.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $k)
    $lnConn.Dot.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, $k)
    $lnConn.Text.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $k)
    $lnSt.Db.Text = $(if ($db) { $db } else { '-' }); $lnSt.Srv.Text = $(if ($srv) { $srv } else { '-' }); $lnSt.Srv.ToolTip = $srv
    $lnSt.DbDot.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, $k)
    $lnSt.SrvDot.SetResourceReference([System.Windows.Shapes.Shape]::FillProperty, $k)
    $lnSt.Auth.Text = $(if ($state.AuthMode -eq 'SQL') { "SQL login $($state.SqlUser)" } else { 'Windows nalog' })
    $lnSt.Ver.Text = $AppVersion
}
function Show-Launcher([string]$check) {
    $state.LoggedIn = $true
    $now = Get-Date
    $first = (@(($LoginName -split '[\.\s_\-@]+') | Where-Object { $_ }) + @(''))[0]
    $lnGreet.Text = (Get-Greeting) + $(if ($first) { ', ' + $first.Substring(0, 1).ToUpper() + $first.Substring(1).ToLower() } else { '' })
    $day = try { $now.ToString('dddd, d. MMMM yyyy.', [System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME')) } catch { $now.ToString('dd.MM.yyyy.') }
    $lnSub.Text = $day                                       # 3.39.0: bez objasnjenja (samo datum)
    $srv = $sServer.Text.Trim(); $db = $sDb.Text.Trim()
    $lnServer.Text = if ($srv) { "Server: $srv    ·    Baza: $db" } else { 'Server i baza još nisu upisani' }
    $t = $now.ToString('HH:mm')
    switch ($check) {
        'ok'      { Set-Msg $lnStatus "Prijavljen u $t. Lozinka je provjerena na serveru $srv." 'ok' -NoToast }
        'offline' { Set-Msg $lnStatus ("Prijavljen u $t, ali lozinka NIJE provjerena: server $srv nije dostupan.`n" + $state.LoginErr) 'err' }
        default   { Set-Msg $lnStatus "Prijavljen u $t. Lozinka nije provjerena jer server i baza još nisu upisani (upisuju se u prozoru Sesije i odjava)." 'muted' }
    }
    Update-LauncherState $check $srv $db
    # 3.70.0: jedan prozor - bocni meni, kartice Pocetne i velicina iz Podesavanja - Izgled (Pocetna je prva stranica)
    [void](Initialize-CerSide $lnWin)
    Update-CerHome
    if ($state.Fact.On -and $null -eq $state.Fact.Cur) { Show-CerFact 1 -NoAnim }          # 4.1.0: Da li ste znali?
    Set-ToolWindowSize $lnWin
    $mainWin.Hide()
    $lnWin.Show()
    [void]$lnWin.Activate()
    Update-CerSideSel $lnWin
    # nova verzija: provjera odmah poslije prikaza Launchera (ako je server dostupan) i svaka 3 sata
    if ($check -eq 'ok' -and $UpdCheckOn) { Invoke-Later $lnWin { Invoke-UpdCheck -Startup }; $UpdTimer.Start() }
}

# Odjava: prozori modula se zatvaraju (sakrivaju), lozinka se brise ako nije zapamcena, nazad na prijavu
function Invoke-Logout {
    $state.LoggedIn = $false
    $UpdTimer.Stop()            # prozori modula se zatvaraju bez povratka na Launcher
    try { Stop-NetScan } catch { }                                          # 4.18.0: skeniranje mreze u toku
    try { Reset-CerSearchData } catch { }                                    # pretraga: podaci se citaju ponovo (3.36.0)
    try { if (-not $state.OneWin) { $cur = Get-CerCurMain $lnWin; if ($null -ne $cur) { Copy-CerBounds $cur $lnWin } } } catch { }     # 3.70.0: Pocetna na mjestu stranice
    foreach ($w in @($sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { try { if ($w.IsVisible) { $w.Close() } } catch { } }
    $state.CerPageWin = $null; try { Set-CerShellTitle $null } catch { }       # 3.71.0: jedan prozor
    if ($mChkRem.IsChecked -ne $true) { $mPwdBox.Clear(); $mPwdText.Clear() }
    Write-AuditLog 'ODJAVA   iz Launchera'
    $lnWin.Hide()
    Set-Msg $mStatus 'Odjavljen. Prijavi se ponovo za nastavak rada.' 'muted'
    $mainWin.Show()
    [void]$mainWin.Activate()
    if ($mChkShow.IsChecked -eq $true) { [void]$mPwdText.Focus() } else { [void]$mPwdBox.Focus() }
}

# Izlaz iz aplikacije: X na prozoru Prijava ili Launcher zatvara sve prozore i zaustavlja petlju poruka
function Exit-App {
    if ($state.AppClosing) { return }
    $state.AppClosing = $true
    foreach ($w in @($sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin, $lnWin, $mainWin)) { try { if ($w.IsVisible) { $w.Close() } } catch { } }
    if ([string]$state.IniSaved['Podaci/BrisiPreglede'] -eq '1') { try { [void](Clear-CerTemp) } catch { } }      # Podesavanja - Privremeni fajlovi (3.36.0)
    try { if ($OPool) { $OPool.Close(); $OPool.Dispose() } } catch { }
    [void]$mainWin.Dispatcher.BeginInvokeShutdown([System.Windows.Threading.DispatcherPriority]::Background)
}

# =====================================================================
#  START
# =====================================================================
# Poruke o config.ini / licenci u statusnoj liniji
$startMsg = @()
if (-not $AnyPerm) { $startMsg += 'Korisnička licenca trenutno nema dostupnih funkcija. Za pristup se obrati administratoru.' }
$startMsg += @($IniNotes | ForEach-Object { $_.Text })
if ($startMsg.Count -gt 0) {
    $kind = if (@($IniNotes | Where-Object { $_.Kind -eq 'err' }).Count -gt 0) { 'err' }
            elseif (@($IniNotes | Where-Object { $_.Kind -eq 'ok' }).Count -gt 0) { 'ok' }
            else { 'muted' }
    Set-Msg $mStatus ($startMsg -join "`n") $kind
}

# Tema: dugmad sa suncem / mjesecom u svim prozorima
Update-ThemeButtons
$mBtnTheme.Add_Click({ Switch-AppTheme })
$lnBtnTheme.Add_Click({ Switch-AppTheme })

# Prijava / odjava
$mBtnLogin.Add_Click({ Invoke-Login })
$lnBtnOut.Add_Click({ Invoke-Logout })

$mainWin.Add_ContentRendered({ if ($AnyPerm) { [void]$mPwdBox.Focus() } })
# X na prozoru Prijava ili Launcher = izlaz iz aplikacije (prelazak izmedju njih ide preko Hide / Show)
$mainWin.Add_Closing({ Exit-App })
$lnWin.Add_Closing({ Exit-App })

# Petlja poruka radi dok se aplikacija ne zatvori (Exit-App). Prijava i Launcher se smjenjuju u istoj petlji.
$mainWin.Show()
if ($AnyPerm -and -not $mainWin.IsKeyboardFocusWithin) { [void]$mPwdBox.Focus() }
$state.StartDone = $true
Write-StartLog
[System.Windows.Threading.Dispatcher]::Run()

try { $AppMutex.ReleaseMutex() } catch { }
$AppMutex.Dispose()