
# =====================================================================
#  LAUNCHER (otvara se poslije prijave: plocice za module prema licenci)
# =====================================================================
$launcherXaml = Get-CerText 'xaml\launcher.xaml'

$mainWin = New-WpfWindow $mainXaml        # prozor Prijava
Add-Chrome $mainWin
$lnWin   = New-WpfWindow $launcherXaml    # Launcher (poslije prijave)
Add-Chrome $lnWin

$mLogo     = $mainWin.FindName('LogoMain')
$mAccount  = $mainWin.FindName('TxtAccount')
$mPwdBox   = $mainWin.FindName('PwdBox')
$mPwdText  = $mainWin.FindName('PwdText')
$mChkShow  = $mainWin.FindName('ChkShow')
$mChkRem   = $mainWin.FindName('ChkRemember')
$mHint     = $mainWin.FindName('HintMain')
$mRoleText = $mainWin.FindName('RoleText')
$mAuth     = $mainWin.FindName('AuthPanel')
$mBtnTheme = $mainWin.FindName('BtnThemeM')
$mBtnLogin = $mainWin.FindName('BtnLogin')
$mLoginTxt = $mainWin.FindName('BtnLoginText')
$mStatus   = $mainWin.FindName('Status')            # statusna linija prozora Prijava
$mCmbAuth  = $mainWin.FindName('CmbAuth')           # 3.47.0: Windows / SQL Server autentifikacija
$mLblAcc   = $mainWin.FindName('LblAccount')
$mSqlUser  = $mainWin.FindName('TxtSqlUser')
$mLblPwd   = $mainWin.FindName('LblPwd')

# Launcher: plocice (nazivi $mBtnGo / $mBtnSess / $mBtnWh su ostali isti kao kad su bili dugmad glavnog prozora)
$lnLogo     = $lnWin.FindName('LogoL')
$lnUser     = $lnWin.FindName('UserL')
$lnRole     = $lnWin.FindName('RoleL')
$lnGreet    = $lnWin.FindName('GreetL')
$lnSub      = $lnWin.FindName('SubL')
$lnTiles    = $lnWin.FindName('TilesL')
$lnStatus   = $lnWin.FindName('StatusL')            # statusna linija Launchera
$lnFoot     = $lnWin.FindName('FootL')
$lnServer   = $lnWin.FindName('ServerL')
$lnBtnTheme = $lnWin.FindName('BtnThemeL')
$lnBtnOut   = $lnWin.FindName('BtnLogout')
$mBtnGo     = $lnWin.FindName('BtnGo')
$mGoText    = $lnWin.FindName('BtnGoText')
$mBtnSess   = $lnWin.FindName('BtnSess')
$mBtnWh     = $lnWin.FindName('BtnWh')
$mBtnOps    = $lnWin.FindName('BtnOps')
$mBtnSif    = $lnWin.FindName('BtnSif')
$mBtnSet    = $lnWin.FindName('BtnSet')
$mBtnFirma  = $lnWin.FindName('BtnFirma')
$mBtnPrb    = $lnWin.FindName('BtnPrb')
$mBtnKnt    = $lnWin.FindName('BtnKnt')
$lnInit     = $lnWin.FindName('UserInit')
# 3.69.0 (novi izgled): bocna navigacija, glavne radnje u zaglavlju, brze akcije i kartica Stanje (povezuje ih Navigacija - 38)
$lnNav = [ordered]@{}
foreach ($n in @('NavHomeL', 'NavSessL', 'NavOpsL', 'NavRepL', 'NavWhL', 'NavSifL', 'NavKntL', 'NavPrbL', 'NavFirmaL', 'NavGoL', 'NavSetL',
                 'NavSearchL', 'HdrSessL', 'HdrRepL', 'QaRepL', 'QaArtL', 'QaPicL', 'QaDocL', 'QuickCardL', 'StateCardL')) { $lnNav[$n] = $lnWin.FindName($n) }
$lnConn = @{ Bg = $lnWin.FindName('ConnBgL'); Dot = $lnWin.FindName('ConnDotL'); Text = $lnWin.FindName('ConnTextL') }
$lnSt = @{ Db = $lnWin.FindName('StDbL'); DbDot = $lnWin.FindName('StDbDotL'); Srv = $lnWin.FindName('StSrvL'); SrvDot = $lnWin.FindName('StSrvDotL')
           Auth = $lnWin.FindName('StAuthL'); Ver = $lnWin.FindName('StVerL') }

# znak Cer IT je vektorski (stil BrandLogo)
$lnUser.Text = $LoginUser
# inicijali u krugu (ime.prezime -> IP, DOMEN\ime.prezime -> IP)
$lnInit.Text = ((@(($LoginName -split '[\.\s_\-@]+') | Where-Object { $_ } | Select-Object -First 2 | ForEach-Object { $_.Substring(0, 1).ToUpper() })) -join '')
$lnRole.Text = "Licenca: $RoleName"
$lnFoot.Text = "Cer IT $AppVersion    ·    CEROVO d.o.o."
$lnBtnOut.ToolTip = 'Odjava: zatvara prozore modula i vraća na prijavu.'
$mBtnGo.ToolTip   = 'Pokreće SSMS sa mrežnim kredencijalima naloga. Lozinka se provjerava pri spajanju na server u SSMS-u.'
$mAccount.Text = $WinAccount

# ---------- Licenca: koje opcije su vidljive ----------
$mRoleText.Text = "Licenca: $RoleName"
Show-Visible $mBtnGo   $Perm.SSMS
Show-Visible $mBtnSess $Perm.Sesije
Show-Visible $mBtnWh   $Perm.Zalihe
Show-Visible $mBtnOps  $Perm.Operacije
Show-Visible $mBtnSif  $Perm.Sifarnici
Show-Visible $mBtnSet  $false               # 3.69.0: Podesavanja su u bocnoj navigaciji (kartica ostaje skrivena)
Show-Visible $mBtnFirma $Perm.Sifarnici
Show-Visible $mBtnPrb $AnyPerm            # lokalni podaci (bez baze)
Show-Visible $mBtnKnt $AnyPerm
# Launcher (3.69.0): kartice modula do 4 u redu (5-6 kartica: 3 u redu); bocna navigacija i brze akcije prema istoj licenci
$tileCount = @(@($Perm.SSMS, $Perm.Sesije, $Perm.Zalihe, $Perm.Operacije, $Perm.Sifarnici, $Perm.Sifarnici, $AnyPerm, $AnyPerm) | Where-Object { $_ }).Count
$tileCols  = if ($tileCount -ge 7 -or $tileCount -eq 4) { 4 } elseif ($tileCount -ge 5) { 3 } else { [Math]::Max(1, $tileCount) }
$lnTiles.Columns = $tileCols
$lnTiles.Rows    = [int][Math]::Max(1, [Math]::Ceiling($tileCount / $tileCols))
foreach ($x in @(@('NavGoL', $Perm.SSMS), @('NavSessL', $Perm.Sesije), @('HdrSessL', $Perm.Sesije), @('NavWhL', $Perm.Zalihe), @('NavOpsL', $Perm.Operacije),
                 @('NavRepL', $Perm.Operacije), @('HdrRepL', $Perm.Operacije), @('NavSifL', $Perm.Sifarnici), @('NavFirmaL', $Perm.Sifarnici),
                 @('NavPrbL', $AnyPerm), @('NavKntL', $AnyPerm), @('NavSetL', $AnyPerm), @('NavSearchL', $AnyPerm),
                 @('QaRepL', $Perm.Operacije), @('QaArtL', $Perm.Operacije), @('QaPicL', $Perm.Operacije), @('QaDocL', $Perm.Operacije), @('QuickCardL', $Perm.Operacije))) {
    Show-Visible $lnNav[$x[0]] ([bool]$x[1])
}
if (-not $Perm.Operacije) {                  # bez brzih akcija: kartica Stanje preko cijele sirine
    [System.Windows.Controls.Grid]::SetColumn($lnNav['StateCardL'], 0); [System.Windows.Controls.Grid]::SetColumnSpan($lnNav['StateCardL'], 3)
}
# velicina prozora u granicama ekrana (dizajn 1240 x 820; na malom ekranu manje, sadrzaj se pomjera)
try {
    $wa0 = [System.Windows.SystemParameters]::WorkArea
    $lnWin.Width = [Math]::Min($lnWin.Width, [Math]::Max(900, $wa0.Width - 40))
    $lnWin.Height = [Math]::Min($lnWin.Height, [Math]::Max(600, $wa0.Height - 30))
} catch { }
# macOS stil (bez naslovne trake Windowsa): prozor se pomjera i preko vrha bocne navigacije (znak Cer IT)
if ($lnLogo.Parent -is [System.Windows.UIElement]) {
    $lnLogo.Parent.Add_MouseLeftButtonDown({ param($s, $e) if ($state.WinStyle -eq 'macOS') { Invoke-MacDrag $s $e } })
}
$mHint.Text = (@(
    $(if ($Perm.SSMS)   { 'Pokreni SSMS' }),
    $(if ($Perm.Sesije) { 'Sesije i odjava' }),
    $(if ($Perm.Zalihe) { 'Negativne zalihe' }),
    $(if ($Perm.Operacije) { 'Operacije' }),
    $(if ($Perm.Sifarnici) { 'Šifarnici' }),
    $(if ($Perm.Sifarnici) { 'Kompanija' }),
    $(if ($AnyPerm) { 'Problemi i rješenja' }),
    $(if ($AnyPerm) { 'Kontakti' })
) | Where-Object { $_ }) -join '    ·    '
if (-not $AnyPerm) {
    Show-Visible $mAuth $false
    $mHint.Text = 'Cer IT'
    $mRoleText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
}

# Lozinka (PasswordBox / TextBox kad je "Prikazi lozinku" ukljuceno)
function Get-Pass {
    if ($mChkShow.IsChecked -eq $true) { return $mPwdText.Text }
    return $mPwdBox.Password
}

# Ako je "Zapamti lozinku" ukljuceno, sacuvaj lozinku koja je upravo upotrijebljena (samo ako se promijenila)
function Sync-RememberedPassword {
    if ($mChkRem.IsChecked -ne $true) { return }
    $p = Get-Pass
    if ($p -and -not (Save-Password $p)) { Set-Msg $mStatus 'Lozinka nije mogla da se sačuva u config.ini (fajl je zaštićen od upisa?).' 'err' }
}

# Sacuvana lozinka se ucitava u polje, ali se ne moze prikazati ("Prikazi lozinku" je zakljucano dok se
# polje ne isprazni) - da je ne bi procitao neko ko samo sjedne za racunar.
# 3.47.0: nacin prijave (Windows / SQL Server) - polja i sacuvana lozinka izabranog nacina
function Set-LoginAuthUi([string]$mode) {
    $sql = ($mode -eq 'SQL')
    $state.AuthSel = $mode
    $mLblAcc.Text = $(if ($sql) { 'Korisničko ime (SQL login)' } else { 'Nalog (Windows)' })
    Show-Visible $mAccount (-not $sql); Show-Visible $mSqlUser $sql
    $mLblPwd.Text = $(if ($sql) { 'Lozinka SQL logina' } else { 'Lozinka' })
    $saved = $(if ($sql) { [string]$state.SavedPassSql } else { [string]$state.SavedPassWin })
    $state.SavedPass = $saved
    $state.PassFromIni = $false                                 # prije izmjene polja (PasswordChanged ne otkljucava)
    $mChkShow.IsChecked = $false
    $mPwdText.Clear(); Show-Visible $mPwdText $false; Show-Visible $mPwdBox $true
    $mPwdBox.Password = $saved
    $mChkRem.IsChecked = [bool]$saved
    if ($saved) {
        $state.PassFromIni = $true
        $mChkShow.IsEnabled = $false
        $mChkShow.ToolTip = 'Sačuvana lozinka se ne prikazuje. Obriši polje i unesi lozinku ponovo ako je želiš vidjeti.'
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($mChkShow, $true)
    } else {
        $mChkShow.IsEnabled = $true
        $mChkShow.ClearValue([System.Windows.FrameworkElement]::ToolTipProperty)
    }
    $mChkRem.ToolTip = $(if ($sql) { "Lozinka SQL logina se čuva šifrovano (Windows DPAPI) u config.ini, odvojeno od lozinke Windows naloga.`nRadi samo za istog Windows korisnika na istom računaru. Skidanje kvačice briše sačuvanu lozinku." }
                         else { "Lozinka se čuva šifrovano (Windows DPAPI) u config.ini i učitava pri sljedećem pokretanju.`nRadi samo za istog Windows korisnika na istom računaru. Skidanje kvačice briše sačuvanu lozinku." })
}
function Get-LoginAuthSel { if ($mCmbAuth.SelectedIndex -eq 1) { return 'SQL' } else { return 'Windows' } }
$mSqlUser.Text = $SqlUserIni
$mCmbAuth.SelectedIndex = $(if ($AuthIni -eq 'SQL') { 1 } else { 0 })
Set-LoginAuthUi $AuthIni
$mCmbAuth.Add_SelectionChanged({
    $m = Get-LoginAuthSel
    if ($m -eq $state.AuthSel) { return }
    Set-LoginAuthUi $m
    Set-Msg $mStatus '' 'muted'
    if ($m -eq 'SQL' -and -not $mSqlUser.Text.Trim()) { [void]$mSqlUser.Focus() } else { [void]$mPwdBox.Focus() }
})
# korisnicko ime SQL logina se promijenilo -> sacuvana lozinka (drugog logina) se ne nudi
$mSqlUser.Add_TextChanged({
    if ($state.AuthSel -eq 'SQL' -and $state.PassFromIni -and $mSqlUser.Text.Trim() -ne [string]$state.IniSaved['Prijava/SqlNalog']) {
        $mPwdBox.Clear()
    }
})
$mPwdBox.Add_PasswordChanged({
    if ($state.PassFromIni -and -not $mPwdBox.Password) {
        $state.PassFromIni = $false
        $mChkShow.IsEnabled = $true
        $mChkShow.ClearValue([System.Windows.FrameworkElement]::ToolTipProperty)
    }
})

$mChkRem.Add_Click({
    if ($mChkRem.IsChecked -eq $true) {
        $p = Get-Pass
        if (-not $p) { Set-Msg $mStatus 'Lozinka će se sačuvati kad je uneseš i upotrijebiš.' 'muted'; return }
        if (Save-Password $p) { Set-Msg $mStatus 'Lozinka je sačuvana (šifrovano) u config.ini.' 'ok' }
        else { Set-Msg $mStatus 'Lozinka nije mogla da se sačuva u config.ini (fajl je zaštićen od upisa?).' 'err' }
    }
    else {
        if (-not $state.SavedPass) { return }
        if (Save-Password '') { Set-Msg $mStatus 'Sačuvana lozinka je obrisana iz config.ini.' 'ok' }
        else { Set-Msg $mStatus 'Sačuvana lozinka nije mogla da se obriše iz config.ini.' 'err' }
    }
})
$mChkShow.Add_Click({
    if ($mChkShow.IsChecked -eq $true) {
        $mPwdText.Text = $mPwdBox.Password
        Show-Visible $mPwdText $true;  Show-Visible $mPwdBox $false
        $mPwdText.Focus(); $mPwdText.CaretIndex = $mPwdText.Text.Length
    } else {
        $mPwdBox.Password = $mPwdText.Text
        Show-Visible $mPwdBox $true;   Show-Visible $mPwdText $false
        $mPwdBox.Focus()
    }
})

# ---------- Plocica "Pokreni SSMS" u Launcheru (samo administrator) ----------
$mBtnGo.Add_Click({
    if (-not $Perm.SSMS) { return }
    $pass = Get-Pass
    if (-not $pass) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }

    $exe = $state.Path
    if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) {
        # SSMS nije na ocekivanoj putanji - trazi ga rucno (pamti se)
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title  = 'Pronađi SSMS.exe'
        $dlg.Filter = 'SSMS.exe|SSMS.exe|Programi (*.exe)|*.exe'
        if ($dlg.ShowDialog() -ne $true) { Set-Msg $lnStatus 'SSMS.exe nije pronađen.' 'err'; return }
        $exe = $dlg.FileName
        $state.Path = $exe
        Save-Config
    }

    $mBtnGo.IsEnabled = $false
    $mGoText.Text = 'Pokrećem...'
    Set-Msg $lnStatus '' 'muted'
    Flush-UI $lnWin

    try {
        if ($state.AuthMode -eq 'SQL') {
            # 3.47.0: SQL prijava - SSMS sa serverom, bazom i SQL loginom (lozinka se upisuje u SSMS-u: SSMS je ne prima iz komandne linije)
            $q = { param($v) '"' + ([string]$v).Replace('"', '') + '"' }
            $args2 = @('-S', (& $q $sServer.Text.Trim()), '-d', (& $q $sDb.Text.Trim()), '-U', (& $q $state.SqlUser), '-nosplash') -join ' '
            $pr = Start-Process -FilePath $exe -ArgumentList $args2 -PassThru
            Set-Msg $lnStatus "SSMS pokrenut (PID $($pr.Id)) za SQL login $($state.SqlUser) na $($sServer.Text.Trim()).`nLozinku SQL logina upiši u SSMS-u (SSMS je ne prima iz komandne linije)." 'ok' -NoToast
        } else {
            $processId = [NetOnly]::Start($WinLoginName, $WinLoginDomain, $pass, $exe, '')
            # Napomena: netonly ne provjerava lozinku pri pokretanju - pogresna lozinka se vidi tek pri spajanju u SSMS-u.
            Set-Msg $lnStatus "SSMS pokrenut (PID $processId). Mrežni kredencijali: $WinAccount.`nLozinka se provjerava tek pri spajanju na server u SSMS-u." 'ok' -NoToast
            Sync-RememberedPassword
        }
    }
    catch {
        Set-Msg $lnStatus ("Greška: " + $_.Exception.Message) 'err'
    }
    finally {
        $mBtnGo.IsEnabled = $true
        $mGoText.Text = 'Pokreni'
    }
})

# ---------- 3.34.3: prozor Prijava se prikaze odmah; ostali moduli se ucitavaju dok se upisuje lozinka ----------
# (klik i tipkanje dok traje ucitavanje cekaju u redu i obrade se kad se petlja poruka pokrene - dugmad su tada povezana)
try {
    Update-ThemeButtons
    $mainWin.Show()
    if ($AnyPerm) { [void]$mPwdBox.Focus() }
    Flush-UI $mainWin
    $state.StartShown = $CerStartWatch.Elapsed.TotalSeconds
} catch { }
