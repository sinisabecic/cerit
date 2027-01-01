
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

# Launcher: plocice (nazivi $mBtnGo / $mBtnSess / $mBtnWh su ostali isti kao kad su bili dugmad glavnog prozora).
# 3.70.0: plocice su skrivene (otvaranje modula ide preko njih), Pocetna ima kartice u grupama bocnog menija (Navigacija);
# korisnik, licenca i odjava su u bocnom meniju (xaml\rail.xaml)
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
$mBtnNet    = $lnWin.FindName('BtnNet')
# 3.69.0 (novi izgled): glavne radnje u zaglavlju i kartica Stanje (povezuje ih Navigacija - 38); 3.70.0: kartice Pocetne
$lnNav = [ordered]@{}
foreach ($n in @('HdrSessL', 'HdrRepL', 'StateCardL')) { $lnNav[$n] = $lnWin.FindName($n) }
$lnHome = $lnWin.FindName('HomeGroupsL')
$lnConn = @{ Bg = $lnWin.FindName('ConnBgL'); Dot = $lnWin.FindName('ConnDotL'); Text = $lnWin.FindName('ConnTextL') }
$lnSt = @{ Db = $lnWin.FindName('StDbL'); DbDot = $lnWin.FindName('StDbDotL'); Srv = $lnWin.FindName('StSrvL'); SrvDot = $lnWin.FindName('StSrvDotL')
           Auth = $lnWin.FindName('StAuthL'); Ver = $lnWin.FindName('StVerL') }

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
Show-Visible $mBtnNet $Perm.Sesije
# glavne radnje u zaglavlju Pocetne prema licenci (kartice i bocni meni: Navigacija - 38)
foreach ($x in @(@('HdrSessL', $Perm.Sesije), @('HdrRepL', $Perm.Operacije))) { Show-Visible $lnNav[$x[0]] ([bool]$x[1]) }
# velicina prozora u granicama ekrana (dizajn 1004 + bocni meni 236 = 1240 x 820; na malom ekranu manje, sadrzaj se pomjera)
try {
    $wa0 = [System.Windows.SystemParameters]::WorkArea
    $lnWin.Width = [Math]::Min($lnWin.Width, [Math]::Max(664, $wa0.Width - 276))
    $lnWin.Height = [Math]::Min($lnWin.Height, [Math]::Max(600, $wa0.Height - 30))
} catch { }
$mHint.Text = (@(
    $(if ($Perm.SSMS)   { 'Pokreni SSMS' }),
    $(if ($Perm.Sesije) { 'Sesije i odjava' }),
    $(if ($Perm.Zalihe) { 'Negativne zalihe' }),
    $(if ($Perm.Operacije) { 'Operacije' }),
    $(if ($Perm.Sifarnici) { 'Šifarnici' }),
    $(if ($Perm.Sifarnici) { 'Kompanija' }),
    $(if ($AnyPerm) { 'Problemi i rješenja' }),
    $(if ($AnyPerm) { 'Kontakti' }),
    $(if ($Perm.Sesije) { 'Računari na mreži' })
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
# 3.70.0: pokrece se i iz bocnog menija sa bilo koje stranice - kad Pocetna nije vidljiva, poruka ide i kao obavjestenje
function Set-CerGoMsg([string]$text, [string]$kind) {
    Set-Msg $lnStatus $text $kind -NoToast
    if ($text -and -not $lnWin.IsVisible) { try { Show-Toast $text $kind (Get-CerCurMain $null) } catch { } }
}
$mBtnGo.Add_Click({
    if (-not $Perm.SSMS) { return }
    $pass = Get-Pass
    if (-not $pass) { Set-CerGoMsg 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }

    $exe = $state.Path
    if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) {
        # SSMS nije na ocekivanoj putanji - trazi ga rucno (pamti se)
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title  = 'Pronađi SSMS.exe'
        $dlg.Filter = 'SSMS.exe|SSMS.exe|Programi (*.exe)|*.exe'
        if ($dlg.ShowDialog() -ne $true) { Set-CerGoMsg 'SSMS.exe nije pronađen.' 'err'; return }
        $exe = $dlg.FileName
        $state.Path = $exe
        Save-Config
    }

    $mBtnGo.IsEnabled = $false
    $mGoText.Text = 'Pokrećem...'
        Flush-UI $lnWin

    try {
        if ($state.AuthMode -eq 'SQL') {
            # 3.47.0: SQL prijava - SSMS sa serverom, bazom i SQL loginom (lozinka se upisuje u SSMS-u: SSMS je ne prima iz komandne linije)
            $q = { param($v) '"' + ([string]$v).Replace('"', '') + '"' }
            $args2 = @('-S', (& $q $sServer.Text.Trim()), '-d', (& $q $sDb.Text.Trim()), '-U', (& $q $state.SqlUser), '-nosplash') -join ' '
            $pr = Start-Process -FilePath $exe -ArgumentList $args2 -PassThru
            Set-CerGoMsg "SSMS pokrenut (PID $($pr.Id)) za SQL login $($state.SqlUser) na $($sServer.Text.Trim()).`nLozinku SQL logina upiši u SSMS-u (SSMS je ne prima iz komandne linije)." 'ok'
        } else {
            $processId = [NetOnly]::Start($WinLoginName, $WinLoginDomain, $pass, $exe, '')
            # Napomena: netonly ne provjerava lozinku pri pokretanju - pogresna lozinka se vidi tek pri spajanju u SSMS-u.
            Set-CerGoMsg "SSMS pokrenut (PID $processId). Mrežni kredencijali: $WinAccount.`nLozinka se provjerava tek pri spajanju na server u SSMS-u." 'ok'
            Sync-RememberedPassword
        }
    }
    catch {
        Set-CerGoMsg ("Greška: " + $_.Exception.Message) 'err'
    }
    finally {
        $mBtnGo.IsEnabled = $true
        $mGoText.Text = 'Pokreni'
    }
})

# ---------- 3.71.0: vremenska prognoza na Pocetnoj (Open-Meteo, bez naloga i kljuca; internet sa ovog racunara) ----------
# config.ini -> [Pocetna] Vrijeme = 1 / 0 (prazno = 1), Grad = naziv mjesta (prazno = Podgorica). Mijenja se u Podesavanja - Pocetna.
# Preuzimanje ide u pozadini (ne koci prozor), osvjezava se svakih 30 minuta; bez interneta kartica kaze da prognoza nije dostupna.
$lnWx = @{ Card = $lnWin.FindName('WxCardL'); Tint = $lnWin.FindName('WxTintL'); Icon = $lnWin.FindName('WxIconL'); Temp = $lnWin.FindName('WxTempL')
           Range = $lnWin.FindName('WxRangeL'); Desc = $lnWin.FindName('WxDescL'); City = $lnWin.FindName('WxCityL'); Days = $lnWin.FindName('WxDaysL')
           More = $lnWin.FindName('WxMoreL'); Ref = $lnWin.FindName('WxRefL') }
$state.Wx = @{ On = [bool]$WxStartOn; City = [string]$WxStartCity; Lat = $null; Lon = $null; Name = ''; Data = $null; At = [datetime]::MinValue; Err = ''; Run = $null; Pool = $null; Detail = ''; LoggedErr = '' }
# WMO sifra vremena -> vrsta ikonice i opis
function Get-CerWxKind([int]$c) {
    $k = switch ($c) {
        0 { 'clear', 'Vedro' } 1 { 'clear', 'Pretežno vedro' } 2 { 'partly', 'Djelimično oblačno' } 3 { 'cloudy', 'Oblačno' }
        45 { 'fog', 'Magla' } 48 { 'fog', 'Magla sa injem' }
        51 { 'drizzle', 'Slaba rosulja' } 53 { 'drizzle', 'Rosulja' } 55 { 'drizzle', 'Jaka rosulja' } 56 { 'drizzle', 'Ledena rosulja' } 57 { 'drizzle', 'Ledena rosulja' }
        61 { 'rain', 'Slaba kiša' } 63 { 'rain', 'Kiša' } 65 { 'rain', 'Jaka kiša' } 66 { 'rain', 'Ledena kiša' } 67 { 'rain', 'Jaka ledena kiša' }
        71 { 'snow', 'Slab snijeg' } 73 { 'snow', 'Snijeg' } 75 { 'snow', 'Jak snijeg' } 77 { 'snow', 'Snježna zrna' }
        80 { 'rain', 'Slabi pljuskovi' } 81 { 'rain', 'Pljuskovi' } 82 { 'rain', 'Jaki pljuskovi' } 85 { 'snow', 'Snježni pljuskovi' } 86 { 'snow', 'Jaki snježni pljuskovi' }
        68 { 'snow', 'Susnježica' }
        95 { 'thunder', 'Grmljavina' } 96 { 'thunder', 'Grmljavina sa gradom' } 99 { 'thunder', 'Grmljavina sa gradom' }
        default { 'cloudy', 'Promjenljivo' }
    }
    return @{ Kind = $k[0]; Text = $k[1] }
}
# zraci sunca: putanja linija od poluprecnika r1 do r2 oko (cx, cy)
function Get-CerWxRays([double]$cx, [double]$cy, [double]$r1, [double]$r2) {
    $ic = [System.Globalization.CultureInfo]::InvariantCulture
    $p = foreach ($i in 0..7) {
        $a = $i * [Math]::PI / 4
        'M{0},{1} L{2},{3}' -f ($cx + $r1 * [Math]::Cos($a)).ToString('0.##', $ic), ($cy + $r1 * [Math]::Sin($a)).ToString('0.##', $ic), ($cx + $r2 * [Math]::Cos($a)).ToString('0.##', $ic), ($cy + $r2 * [Math]::Sin($a)).ToString('0.##', $ic)
    }
    return ($p -join ' ')
}
# ikonica vremena (vektorska, 48 x 48): sunce / mjesec, oblak, kisa, snijeg, munja, magla - iste boje u svijetloj i tamnoj temi
function Get-CerWxIconXaml([string]$kind, [bool]$day) {
    $cloud = 'M15,38 H35 A7.5,7.5 0 0 0 36.2,23.1 A10.5,10.5 0 0 0 16.4,25.3 A6.5,6.5 0 0 0 15,38 Z'
    $cl = { param($dx, $dy) "<Path Data=""$cloud"" Fill=""#E2E8F0"" Stroke=""#94A3B8"" StrokeThickness=""1.4"" StrokeLineJoin=""Round""><Path.RenderTransform><TranslateTransform X=""$dx"" Y=""$dy""/></Path.RenderTransform></Path>" }
    $sun = { param($cx, $cy, $r, $r1, $r2) "<Path Data=""$(Get-CerWxRays $cx $cy $r1 $r2)"" Stroke=""#F59E0B"" StrokeThickness=""2.6"" StrokeStartLineCap=""Round"" StrokeEndLineCap=""Round""/>" +
             "<Ellipse Canvas.Left=""$($cx - $r)"" Canvas.Top=""$($cy - $r)"" Width=""$(2 * $r)"" Height=""$(2 * $r)"" Fill=""#FBBF24"" Stroke=""#F59E0B"" StrokeThickness=""1.2""/>" }
    $moon = { param($s, $dx, $dy) "<Path Data=""M29,8.5 A15.5,15.5 0 1 0 39.5,31 A12,12 0 0 1 29,8.5 Z"" Fill=""#FDE68A"" Stroke=""#EAB308"" StrokeThickness=""1.2"" StrokeLineJoin=""Round""><Path.RenderTransform><TransformGroup><ScaleTransform ScaleX=""$s"" ScaleY=""$s""/><TranslateTransform X=""$dx"" Y=""$dy""/></TransformGroup></Path.RenderTransform></Path>" }
    $x = switch ($kind) {
        'clear'   { if ($day) { & $sun 24 24 9 13 18.5 } else { & $moon 1 0 0 } }
        'partly'  { $(if ($day) { & $sun 17 16 6.5 9.5 13 } else { & $moon 0.62 2 1 }) + (& $cl 4 3) }
        'cloudy'  { "<Path Data=""$cloud"" Fill=""#CBD5E1"" Opacity=""0.9""><Path.RenderTransform><TranslateTransform X=""4"" Y=""-7""/></Path.RenderTransform></Path>" + (& $cl 0 2) }
        'fog'     { (& $cl 0 -6) + '<Path Data="M11,38 H37 M15,43.5 H33" Stroke="#94A3B8" StrokeThickness="2.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
        'drizzle' { (& $cl 0 -6) + '<Path Data="M18,37 L17,40 M25,37 L24,40 M32,37 L31,40 M21.5,42.5 L20.5,45.5 M28.5,42.5 L27.5,45.5" Stroke="#3B82F6" StrokeThickness="2.2" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
        'rain'    { (& $cl 0 -6) + '<Path Data="M18,37 L15.5,44 M25,37 L22.5,44 M32,37 L29.5,44" Stroke="#3B82F6" StrokeThickness="2.6" StrokeStartLineCap="Round" StrokeEndLineCap="Round"/>' }
        'snow'    { (& $cl 0 -6) + (@(@(16, 38.5), @(24, 38.5), @(32, 38.5), @(20, 44.5), @(28, 44.5)) | ForEach-Object { "<Ellipse Canvas.Left=""$($_[0] - 2.1)"" Canvas.Top=""$($_[1] - 2.1)"" Width=""4.2"" Height=""4.2"" Fill=""#60A5FA""/>" }) -join '' }
        'thunder' { (& $cl 0 -6) + '<Path Data="M25,30 L19,40 H24 L21,47.5 L30.5,36 H25.5 L28.5,30 Z" Fill="#FBBF24" Stroke="#D97706" StrokeThickness="1" StrokeLineJoin="Round"/>' }
        default   { & $cl 0 0 }
    }
    return '<Viewbox xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" Stretch="Uniform"><Canvas Width="48" Height="48">' + ($x -join '') + '</Canvas></Viewbox>'
}
function New-CerWxIcon([string]$kind, [bool]$day) {
    try { return [System.Windows.Markup.XamlReader]::Parse((Get-CerWxIconXaml $kind $day)) } catch { return $null }
}
# podloga kartice u boji vremena (providno preko kartice - ista u obje teme)
function Get-CerWxTint([string]$kind, [bool]$day) {
    $c = switch ($kind) {
        'clear'   { if ($day) { '#FDB813', '#F97316' } else { '#6366F1', '#1E3A8A' } }
        'partly'  { if ($day) { '#FBBF24', '#60A5FA' } else { '#6366F1', '#334155' } }
        'cloudy'  { '#94A3B8', '#64748B' }
        'fog'     { '#CBD5E1', '#94A3B8' }
        'snow'    { '#BAE6FD', '#93C5FD' }
        'thunder' { '#8B5CF6', '#F59E0B' }
        default   { '#60A5FA', '#2563EB' }
    }
    $b = New-Object System.Windows.Media.LinearGradientBrush
    $b.StartPoint = [System.Windows.Point]::new(0, 0); $b.EndPoint = [System.Windows.Point]::new(1, 1)
    [void]$b.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString($c[0])), 0))
    [void]$b.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString($c[1])), 1))
    $b.Freeze()
    return $b
}
# preuzimanje (pozadina): mjesto -> koordinate (poznata mjesta bez upita), pa trenutno vrijeme i 4 dana. 3.73.0: tri nacina veze
# (sistemski proxy, proxy iz config.ini [Pocetna] Proxy, bez proxyja - nacin koji je proradio se pamti) i rezervni servis MET Norway
# (api.met.no) kad Open-Meteo nije dostupan; greska svakog pokusaja ide u Detail.
$CerWxWorker = {
    param([string]$city, $lat, $lon, [string]$proxy)
    $errs = New-Object System.Collections.ArrayList
    $ua = 'CerIT/3.73 (interni alat za Pantheon ERP)'
    $req = {
        param([string]$url, [int]$mode)
        $rq = [System.Net.HttpWebRequest]::Create($url)
        $rq.Timeout = 10000; $rq.ReadWriteTimeout = 10000; $rq.UserAgent = $ua; $rq.Accept = 'application/json'
        $rq.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
        if ($mode -eq 1) { $px = New-Object System.Net.WebProxy($proxy, $true); $px.UseDefaultCredentials = $true; $rq.Proxy = $px }
        elseif ($mode -eq 2) { $rq.Proxy = $null }
        else { try { if ($null -ne $rq.Proxy) { $rq.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } } catch { } }
        $rs = $rq.GetResponse()
        try { $sr = New-Object System.IO.StreamReader($rs.GetResponseStream(), [System.Text.Encoding]::UTF8); return $sr.ReadToEnd() } finally { $rs.Close() }
    }
    $msgOf = {
        param($ex)
        while ($null -ne $ex.InnerException -and ($ex -is [System.Management.Automation.MethodInvocationException] -or $ex -is [System.Management.Automation.RuntimeException])) { $ex = $ex.InnerException }
        $m = [string]$ex.Message
        if ($ex -is [System.Net.WebException]) {
            $m = "$($ex.Status): $m"
            if ($null -ne $ex.Response) { try { $m += " (HTTP $([int]$ex.Response.StatusCode))" } catch { } }
            if ($null -ne $ex.InnerException) { $m += ' - ' + [string]$ex.InnerException.Message }
        }
        return $m
    }
    $get = {
        param([string]$url)
        $modes = @(0); if ($proxy) { $modes += 1 }; $modes += 2
        if ($null -ne $global:CerWxMode -and $modes -contains $global:CerWxMode) { $modes = @($global:CerWxMode) + @($modes | Where-Object { $_ -ne $global:CerWxMode }) }
        $host0 = ([Uri]$url).Host
        foreach ($m in $modes) {
            try { $t = & $req $url $m; $global:CerWxMode = $m; return $t }
            catch { [void]$errs.Add(('{0} ({1}): {2}' -f $host0, @('sistemski proxy', 'proxy iz config.ini', 'bez proxyja')[$m], (& $msgOf $_.Exception))) }
        }
        throw "Nema veze sa $host0"
    }
    $num = { param($v) if ($null -eq $v) { $null } else { [double]$v } }
    # JSON: ConvertFrom-Json, a ako ga nema u ovom okruzenju - JavaScriptSerializer (isti rezultat za citanje polja)
    $fromJson = {
        param([string]$txt)
        if ($null -ne (Get-Command ConvertFrom-Json -ErrorAction SilentlyContinue)) { return ($txt | ConvertFrom-Json) }
        Add-Type -AssemblyName System.Web.Extensions
        $js = New-Object System.Web.Script.Serialization.JavaScriptSerializer; $js.MaxJsonLength = 16777216
        return $js.DeserializeObject($txt)
    }
    try {
        try { [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12 } catch { }
        $ic = [System.Globalization.CultureInfo]::InvariantCulture
        $name = ''
        if ($null -eq $lat -or $null -eq $lon) {
            # poznata mjesta (Crna Gora) - bez upita za koordinate
            $key = $city.Trim().ToLowerInvariant() -replace ',\s*(crna gora|montenegro|mne)$', ''
            $key = $key.Replace('č', 'c').Replace('ć', 'c').Replace('š', 's').Replace('ž', 'z').Replace('đ', 'dj').Trim()
            $known = @{ 'podgorica' = @(42.4411, 19.2636, 'Podgorica'); 'niksic' = @(42.7731, 18.9445, 'Nikšić'); 'budva' = @(42.2864, 18.8400, 'Budva'); 'bar' = @(42.0931, 19.1003, 'Bar')
                        'herceg novi' = @(42.4531, 18.5375, 'Herceg Novi'); 'kotor' = @(42.4247, 18.7712, 'Kotor'); 'tivat' = @(42.4364, 18.6961, 'Tivat'); 'ulcinj' = @(41.9294, 19.2244, 'Ulcinj')
                        'cetinje' = @(42.3931, 18.9116, 'Cetinje'); 'bijelo polje' = @(43.0383, 19.7476, 'Bijelo Polje'); 'pljevlja' = @(43.3567, 19.3584, 'Pljevlja'); 'berane' = @(42.8425, 19.8733, 'Berane')
                        'danilovgrad' = @(42.5538, 19.1077, 'Danilovgrad'); 'rozaje' = @(42.8333, 20.1667, 'Rožaje'); 'kolasin' = @(42.8222, 19.5172, 'Kolašin'); 'zabljak' = @(43.1542, 19.1231, 'Žabljak')
                        'mojkovac' = @(42.9600, 19.5833, 'Mojkovac'); 'plav' = @(42.5969, 19.9456, 'Plav'); 'sutomore' = @(42.1428, 19.0467, 'Sutomore'); 'tuzi' = @(42.3656, 19.3314, 'Tuzi') }
            if ($known.ContainsKey($key)) { $k = $known[$key]; $lat = $k[0]; $lon = $k[1]; $name = $k[2] + ', Crna Gora' }
            else {
                $g = & $fromJson (& $get ('https://geocoding-api.open-meteo.com/v1/search?count=1&language=hr&format=json&name=' + [Uri]::EscapeDataString($city)))
                if ($null -eq $g.results -or @($g.results).Count -eq 0) { return @{ Ok = $false; NotFound = $true; Error = "Mjesto ""$city"" nije pronađeno." } }
                $r0 = @($g.results)[0]
                $lat = [double]$r0.latitude; $lon = [double]$r0.longitude
                $name = [string]$r0.name; if ($r0.country) { $name += ', ' + [string]$r0.country }
            }
        }
        $la = ([double]$lat).ToString('0.####', $ic); $lo = ([double]$lon).ToString('0.####', $ic)
        # 1) Open-Meteo
        try {
            $u = 'https://api.open-meteo.com/v1/forecast?latitude={0}&longitude={1}&current=temperature_2m,apparent_temperature,relative_humidity_2m,weather_code,wind_speed_10m,is_day' +
                 '&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max&timezone=auto&forecast_days=4'
            $j = & $fromJson (& $get ($u -f $la, $lo))
            $c = $j.current; $d = $j.daily
            if ($null -eq $c -or $null -eq $d) { throw 'Open-Meteo: odgovor bez podataka o vremenu' }
            $days = New-Object System.Collections.ArrayList
            $n = @($d.time).Count
            for ($i = 0; $i -lt $n; $i++) {
                [void]$days.Add(@{ Date = [string]@($d.time)[$i]; Code = [int](& $num @($d.weather_code)[$i]); Max = (& $num @($d.temperature_2m_max)[$i]); Min = (& $num @($d.temperature_2m_min)[$i])
                                   Pop = $(if ($null -ne $d.precipitation_probability_max) { & $num @($d.precipitation_probability_max)[$i] } else { $null }) })
            }
            return @{ Ok = $true; Lat = [double]$lat; Lon = [double]$lon; Name = $name; Src = 'Open-Meteo.com'; Detail = ($errs -join "`n")
                      Cur = @{ T = (& $num $c.temperature_2m); Feels = (& $num $c.apparent_temperature); Hum = (& $num $c.relative_humidity_2m); Code = [int](& $num $c.weather_code)
                               Wind = (& $num $c.wind_speed_10m); Day = ([int](& $num $c.is_day) -eq 1) }
                      Days = @($days) }
        } catch { if ($_.Exception.Message -notlike 'Nema veze sa*') { [void]$errs.Add('api.open-meteo.com: ' + (& $msgOf $_.Exception)) } }
        # 2) rezerva: MET Norway (yr.no) - simbol vremena -> WMO sifra, dani po lokalnom datumu
        $toWmo = {
            param([string]$sym)
            $b = $sym -replace '_(day|night|polartwilight)$', ''
            switch -regex ($b) {
                'thunder' { return 95 } '^clearsky$' { return 0 } '^fair$' { return 1 } '^partlycloudy$' { return 2 } '^cloudy$' { return 3 } '^fog$' { return 45 }
                '^lightrainshowers$' { return 80 } '^rainshowers$' { return 81 } '^heavyrainshowers$' { return 82 }
                '^lightrain$' { return 61 } '^rain$' { return 63 } '^heavyrain$' { return 65 } 'sleet' { return 68 }
                '^lightsnowshowers$' { return 85 } 'snowshowers$' { return 86 } '^lightsnow$' { return 71 } '^snow$' { return 73 } '^heavysnow$' { return 75 }
            }
            return 3
        }
        $j = & $fromJson (& $get ('https://api.met.no/weatherapi/locationforecast/2.0/compact?lat={0}&lon={1}' -f $la, $lo))
        $ts = @($j.properties.timeseries)
        if ($ts.Count -eq 0) { throw 'MET Norway: odgovor bez podataka o vremenu' }
        $symOf = { param($e) $s = $null; foreach ($p in 'next_1_hours', 'next_6_hours', 'next_12_hours') { try { $s = [string]$e.data.$p.summary.symbol_code } catch { $s = $null }; if ($s) { return $s } }; return '' }
        $tOf = { param($e) ([datetime]::Parse([string]$e.time, $ic, [System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal)).ToLocalTime() }
        $e0 = $ts[0]; $d0 = $e0.data.instant.details; $s0 = & $symOf $e0; $t0 = & $tOf $e0
        $isDay = $(if ($s0 -match '_night$') { $false } elseif ($s0 -match '_day$') { $true } else { $t0.Hour -ge 7 -and $t0.Hour -lt 17 })
        $by = [ordered]@{}
        foreach ($e in $ts) {
            $t = & $tOf $e; $k = $t.ToString('yyyy-MM-dd', $ic)
            if (-not $by.Contains($k)) { if ($by.Count -ge 4) { break }; $by[$k] = @{ Max = $null; Min = $null; Sym = ''; Dist = 99 } }
            $x = $by[$k]; $v = & $num $e.data.instant.details.air_temperature
            if ($null -ne $v) { if ($null -eq $x.Max -or $v -gt $x.Max) { $x.Max = $v }; if ($null -eq $x.Min -or $v -lt $x.Min) { $x.Min = $v } }
            $sy = & $symOf $e; $dist = [Math]::Abs($t.Hour - 12)
            if ($sy -and $dist -lt $x.Dist) { $x.Sym = $sy; $x.Dist = $dist }
        }
        $days = @(foreach ($k in $by.Keys) { @{ Date = $k; Code = (& $toWmo $by[$k].Sym); Max = $by[$k].Max; Min = $by[$k].Min; Pop = $null } })
        $wind = & $num $d0.wind_speed
        return @{ Ok = $true; Lat = [double]$lat; Lon = [double]$lon; Name = $name; Src = 'MET Norway (yr.no)'; Detail = ($errs -join "`n")
                  Cur = @{ T = (& $num $d0.air_temperature); Feels = $null; Hum = (& $num $d0.relative_humidity); Code = (& $toWmo $s0); Wind = $(if ($null -ne $wind) { $wind * 3.6 } else { $null }); Day = $isDay }
                  Days = $days }
    } catch {
        $m = & $msgOf $_.Exception
        if ($m -notlike 'Nema veze sa*' -or $errs.Count -eq 0) { [void]$errs.Add($m) }
        return @{ Ok = $false; Error = $(if ($errs.Count -gt 0) { [string]$errs[0] } else { $m }); Detail = ($errs -join "`n") }
    }
}
function Start-CerWx([switch]$Force) {
    $w = $state.Wx
    if (-not $w.On -or -not $state.LoggedIn -or $null -ne $w.Run) { return }
    if (-not $Force -and $null -ne $w.Data -and ((Get-Date) - $w.At).TotalMinutes -lt 30) { return }
    if (-not $Force -and $w.Err -and ((Get-Date) - $w.At).TotalMinutes -lt 10) { return }          # bez interneta: ponovo za 10 minuta
    try {
        if ($null -eq $w.Pool) { $w.Pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 1); $w.Pool.Open() }
        $ps = [PowerShell]::Create(); $ps.RunspacePool = $w.Pool
        [void]$ps.AddScript($CerWxWorker.ToString()).AddArgument($w.City).AddArgument($w.Lat).AddArgument($w.Lon).AddArgument([string]$WxProxy)
        $w.Run = @{ Ps = $ps; H = $ps.BeginInvoke(); City = $w.City }
        $lnWx.Ref.IsEnabled = $false
        if ($null -eq $w.Data) { Update-CerWxView }
        $state.WxPoll.Start()
    } catch { $w.Run = $null; $w.Err = $_.Exception.Message; $w.At = Get-Date; Update-CerWxView }
}
$state.WxPoll = New-Object System.Windows.Threading.DispatcherTimer
$state.WxPoll.Interval = [TimeSpan]::FromMilliseconds(250)
$state.WxPoll.Add_Tick({
    $w = $state.Wx; $r = $w.Run
    if ($null -eq $r) { $state.WxPoll.Stop(); return }
    if (-not $r.H.IsCompleted) { return }
    $state.WxPoll.Stop(); $w.Run = $null
    $x = $null; $err = ''
    try { $o = $r.Ps.EndInvoke($r.H); if ($null -ne $o -and $o.Count -gt 0) { $x = $o[0] } } catch { $err = $_.Exception.Message }
    try { $r.Ps.Dispose() } catch { }
    $lnWx.Ref.IsEnabled = $true
    if ($r.City -ne $w.City) { Start-CerWx -Force; return }                                     # grad promijenjen u medjuvremenu
    $w.At = Get-Date
    if ($null -ne $x -and $x.Ok) {
        $w.Data = $x; $w.Err = ''; $w.Lat = $x.Lat; $w.Lon = $x.Lon; $w.Detail = [string]$x.Detail
        if ($x.Name) { $w.Name = [string]$x.Name }
        if ($w.LoggedErr) { Write-AuditLog "PROGNOZA: ponovo radi ($($x.Src))"; $w.LoggedErr = '' }
    } else {
        $w.Err = $(if ($null -ne $x -and $x.Error) { [string]$x.Error } elseif ($err) { $err } else { 'nema odgovora' })
        $w.Detail = $(if ($null -ne $x -and $x.Detail) { [string]$x.Detail } else { $w.Err })
        if ($null -ne $x -and $x.NotFound) { $w.Data = $null }
        if ($w.LoggedErr -ne $w.Detail) { Write-AuditLog ("PROGNOZA nije dostupna (" + $w.City + "): " + ($w.Detail -replace "`r?`n", ' | ')); $w.LoggedErr = $w.Detail }
    }
    Update-CerWxView -Fade
})
$state.WxTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.WxTimer.Interval = [TimeSpan]::FromMinutes(5)
$state.WxTimer.Add_Tick({ if ($lnWin.IsVisible) { Start-CerWx } })
function Format-CerWxT($v) { if ($null -eq $v) { return '-' }; return ('{0}°' -f [int][Math]::Round([double]$v)) }
function Get-CerWxDayName([string]$iso, [int]$i) {
    if ($i -eq 0) { return 'Danas' }; if ($i -eq 1) { return 'Sutra' }
    try { return @('Ned', 'Pon', 'Uto', 'Sri', 'Čet', 'Pet', 'Sub')[[int]([datetime]::ParseExact($iso, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture)).DayOfWeek] } catch { return $iso }
}
# prikaz kartice iz $state.Wx (podaci, greska ili "ucitavam")
function Update-CerWxView([switch]$Fade) {
    $w = $state.Wx; $v = $lnWx
    if ($null -eq $v.Card) { return }
    if (-not $w.On) { $v.Card.Visibility = 'Collapsed'; try { Update-CerHomeTop } catch { }; return }
    $v.Card.Visibility = 'Visible'
    try { Update-CerHomeTop } catch { }                                           # 4.2.0: red sa karticom Da li ste znali?
    $v.Days.Children.Clear(); $v.More.Children.Clear()
    $muted = { param($t) $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $t; $tb.FontSize = 12; $tb.Margin = [System.Windows.Thickness]::new(0, 1, 0, 1); $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush'); $tb }
    $d = $w.Data
    if ($null -eq $d) {
        $v.Icon.Content = New-CerWxIcon 'cloudy' $true
        $v.Tint.Background = Get-CerWxTint 'cloudy' $true
        $v.Temp.Text = '-'; $v.Range.Text = ''
        $v.City.Text = $(if ($w.Name) { $w.Name } else { $w.City })
        if ($w.Err) {
            $v.Desc.Text = 'Prognoza trenutno nije dostupna'
            $nf = ($w.Err -match 'nije pronađeno')
            $t1 = $(if ($nf) { $w.Err + ' Upiši drugo mjesto u Podešavanja - Početna.' } else { 'Nema veze sa servisom prognoze (Open-Meteo, rezerva MET Norway). Pokušaću ponovo za 10 minuta; dugme gore desno pokuša odmah.' })
            [void]$v.More.Children.Add((& $muted $t1))
            if (-not $nf) {
                $short = [string]$w.Err; if ($short.Length -gt 140) { $short = $short.Substring(0, 137) + '...' }
                $t2 = & $muted ('Razlog: ' + $short); $t2.FontSize = 11; $t2.Opacity = 0.85
                [void]$v.More.Children.Add($t2)
                $t3 = & $muted 'Ako firma koristi proxy za internet, upiši ga u config.ini: [Pocetna] Proxy = http://adresa:port'; $t3.FontSize = 11; $t3.Opacity = 0.85
                [void]$v.More.Children.Add($t3)
            }
            foreach ($ch in @($v.More.Children)) { $ch.TextWrapping = 'Wrap'; $ch.MaxWidth = 380 }
            $v.More.Visibility = 'Visible'
        } else { $v.Desc.Text = 'Preuzimam prognozu...' }
        $v.Ref.ToolTip = $(if ($w.Detail) { "Osvježi prognozu`n`nZadnji pokušaj:`n" + $w.Detail } else { 'Osvježi prognozu' })
        return
    }
    $k = Get-CerWxKind $d.Cur.Code
    $v.Icon.Content = New-CerWxIcon $k.Kind $d.Cur.Day
    $v.Tint.Background = Get-CerWxTint $k.Kind $d.Cur.Day
    $v.Temp.Text = Format-CerWxT $d.Cur.T
    $t0 = @($d.Days | Select-Object -First 1)
    $v.Range.Text = $(if ($t0.Count -gt 0) { 'najviša ' + (Format-CerWxT $t0[0].Max) + '  ·  najniža ' + (Format-CerWxT $t0[0].Min) } else { '' })
    $v.Desc.Text = $k.Text
    $v.City.Text = $(if ($w.Name) { $w.Name } else { $w.City })
    # sljedeca 3 dana
    $i = 0
    foreach ($day in @($d.Days)) {
        if ($i -ge 1 -and $i -le 3) {
            $dk = Get-CerWxKind $day.Code
            $sp = New-Object System.Windows.Controls.StackPanel; $sp.HorizontalAlignment = 'Center'; $sp.Margin = [System.Windows.Thickness]::new(6, 0, 6, 0)
            $sp.ToolTip = "$(Get-CerWxDayName $day.Date $i): $($dk.Text)" + $(if ($null -ne $day.Pop) { ", vjerovatnoća padavina $([int]$day.Pop) %" } else { '' })
            $n = New-Object System.Windows.Controls.TextBlock; $n.Text = Get-CerWxDayName $day.Date $i; $n.FontSize = 12; $n.FontWeight = 'SemiBold'; $n.HorizontalAlignment = 'Center'
            $ico = New-Object System.Windows.Controls.ContentControl; $ico.Width = 30; $ico.Height = 30; $ico.Margin = [System.Windows.Thickness]::new(0, 3, 0, 3); $ico.Focusable = $false; $ico.Content = New-CerWxIcon $dk.Kind $true
            $tt = New-Object System.Windows.Controls.TextBlock; $tt.HorizontalAlignment = 'Center'; $tt.FontSize = 12
            $r1 = New-Object System.Windows.Documents.Run (Format-CerWxT $day.Max); $r1.FontWeight = 'SemiBold'
            $r2 = New-Object System.Windows.Documents.Run ('  ' + (Format-CerWxT $day.Min)); $r2.SetResourceReference([System.Windows.Documents.TextElement]::ForegroundProperty, 'MutedBrush')
            [void]$tt.Inlines.Add($r1); [void]$tt.Inlines.Add($r2)
            [void]$sp.Children.Add($n); [void]$sp.Children.Add($ico); [void]$sp.Children.Add($tt)
            if ($null -ne $day.Pop -and $day.Pop -ge 20) {
                $pp = New-Object System.Windows.Controls.TextBlock; $pp.Text = "$([int]$day.Pop) %"; $pp.FontSize = 11; $pp.HorizontalAlignment = 'Center'; $pp.Margin = [System.Windows.Thickness]::new(0, 2, 0, 0)
                $pp.Foreground = [System.Windows.Media.BrushConverter]::new().ConvertFromString('#3B82F6')
                [void]$sp.Children.Add($pp)
            }
            [void]$v.Days.Children.Add($sp)
        }
        $i++
    }
    # detalji desno
    if ($null -ne $d.Cur.Feels) { [void]$v.More.Children.Add((& $muted ('Osjećaj  ' + (Format-CerWxT $d.Cur.Feels)))) }
    if ($null -ne $d.Cur.Hum) { [void]$v.More.Children.Add((& $muted ('Vlažnost  ' + [int][Math]::Round($d.Cur.Hum) + ' %'))) }
    if ($null -ne $d.Cur.Wind) { [void]$v.More.Children.Add((& $muted ('Vjetar  ' + [int][Math]::Round($d.Cur.Wind) + ' km/h'))) }
    $src = & $muted ('Izvor: ' + $(if ($d.Src) { [string]$d.Src } else { 'Open-Meteo.com' })); $src.FontSize = 10; $src.Margin = [System.Windows.Thickness]::new(0, 4, 0, 0); $src.Opacity = 0.8
    [void]$v.More.Children.Add($src)
    $v.Ref.ToolTip = "Osvježi prognozu (ažurirano u $($w.At.ToString('HH:mm'))$(if ($w.Err) { ', zadnje osvježavanje nije uspjelo' } else { '' })). Podaci: $(if ($d.Src) { $d.Src } else { 'Open-Meteo.com' })"
    Update-CerWxWidth
    if ($Fade -and (Test-CerAnimOn)) {
        $a = New-Object System.Windows.Media.Animation.DoubleAnimation(0.0, 1.0, [TimeSpan]::FromMilliseconds(320))
        $v.Card.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $a)
    }
}
# uzak prozor: bez detalja desno, pa bez dana
function Update-CerWxWidth {
    $wd = $lnWx.Card.ActualWidth
    if ($wd -le 0) { return }
    $lnWx.More.Visibility = $(if ($wd -ge 760) { 'Visible' } else { 'Collapsed' })
    $lnWx.Days.Visibility = $(if ($wd -ge 520) { 'Visible' } else { 'Collapsed' })
}
if ($null -ne $lnWx.Card) {
    $lnWx.Card.Add_SizeChanged({ Update-CerWxWidth })
    $lnWx.Ref.Add_Click({ Start-CerWx -Force })
    $lnWin.Add_IsVisibleChanged({ param($s, $e) if ($e.NewValue -eq $true) { Start-CerWx } })
}
# promjena u Podesavanjima: ukljuceno / iskljuceno i mjesto
function Set-CerWxConfig([bool]$on, [string]$city) {
    $w = $state.Wx
    $city = $city.Trim(); if (-not $city) { $city = 'Podgorica' }
    $changed = ($city -ne $w.City)
    $w.On = $on
    if ($changed) { $w.City = $city; $w.Lat = $null; $w.Lon = $null; $w.Name = ''; $w.Data = $null; $w.Err = '' }
    $u = [ordered]@{ 'Pocetna/Vrijeme' = $(if ($on) { '1' } else { '0' }); 'Pocetna/Grad' = $(if ($city -eq 'Podgorica') { '' } else { $city }) }
    if (Update-IniFile $IniFile $u) { foreach ($k in $u.Keys) { $state.IniSaved[$k] = $u[$k] } }
    if ($on) { $state.WxTimer.Start() } else { $state.WxTimer.Stop() }
    Update-CerWxView
    if ($on -and ($changed -or $null -eq $w.Data)) { Start-CerWx -Force }
}
if ($state.Wx.On) { $state.WxTimer.Start() }

# ---------- 4.1.0 / 4.2.0: Da li ste znali? - zanimljivosti na Pocetnoj (nauka, astronomija, film, sport, strip, Crna Gora i region...) ----------
# Tekstovi i teme: resursi\zanimljivosti.txt (UTF-8, kolone odvojene tabom; red '@tema' = kljuc, naziv, boja, ikonica 24 x 24 (Lucide);
# ostali redovi = tema, pitanje (prazno = obicna zanimljivost), naslov, tekst, izvor, vise (https adresa ili pojam za Wikipediju)).
# 4.2.0: dopuna sa interneta u pozadini, na izabrani razmak (Wikipedia na bosanskom - Na danasnji dan; Wikipedia na srpskom - Da li ste
# znali, prevedeno u latinicu; dodatna zbirka sa https adrese u istom obliku kao resursi\zanimljivosti.txt). Preuzete se cuvaju u
# %LOCALAPPDATA%\CerIT\zanimljivosti-online.txt, vidjene u zanimljivosti-vidjene.txt (ne ponavljaju se dok se ne prikazu sve).
# Kartica stoji u redu sa prognozom (ili ispod / iznad nje, ili na dnu Pocetne); bez brojaca i trake do sljedece.
# config.ini -> [Pocetna] Zanimljivosti = 1 / 0 (prazno = 1), ZanimljivostiInterval = sekunde (10 - 120, prazno = 15),
# ZanimljivostiBez = teme koje se ne prikazuju (kljucevi odvojeni zarezom), Zanimljivosti<kljuc> = ostalo ($FactCfgDefs, 02-Konfiguracija).
$lnFact = @{ Card = $lnWin.FindName('FactCardL'); Tint = $lnWin.FindName('FactTintL'); Chip = $lnWin.FindName('FactChipL'); Cat = $lnWin.FindName('FactCatL')
             Prev = $lnWin.FindName('FactPrevL'); Pause = $lnWin.FindName('FactPauseL'); Next = $lnWin.FindName('FactNextL'); Set = $lnWin.FindName('FactSetL')
             Topics = $lnWin.FindName('FactTopicsL'); Pop = $lnWin.FindName('FactPopL'); TopicsPnl = $lnWin.FindName('FactTopicsPnlL'); All = $lnWin.FindName('FactAllL')
             Body = $lnWin.FindName('FactBodyL'); Badge = $lnWin.FindName('FactBadgeL'); Icon = $lnWin.FindName('FactIconL'); Q = $lnWin.FindName('FactQL')
             Head = $lnWin.FindName('FactHeadL'); Text = $lnWin.FindName('FactTextL'); Reveal = $lnWin.FindName('FactRevealL'); Src = $lnWin.FindName('FactSrcL')
             More = $lnWin.FindName('FactMoreL'); Top = $lnWin.FindName('HomeTopL'); Bottom = $lnWin.FindName('FactBottomL') }
$state.Fact = @{ On = [bool]$FactStartOn; Sec = [int]$FactStartSec; Off = @($FactStartOff); Data = $null; Order = @(); Pos = -1; Cur = $null
                 Revealed = $true; Paused = $false; Hover = $false; Elapsed = 0.0; Last = [datetime]::UtcNow; Err = ''; Cfg = @{}; Side = $false; TopSig = ''
                 Seen = (New-Object 'System.Collections.Generic.HashSet[string]'); SeenLoaded = $false
                 Online = @{ Run = $null; Pool = $null; At = $null; Tried = $null; ThisRun = $false; Added = 0; Err = ''; Detail = ''; LoggedErr = ''; Manual = $false } }
# vrijednost podesavanja iz config.ini -> dozvoljena vrijednost ($FactCfgDefs: prva = podrazumijevana, '*' = slobodan tekst)
function Resolve-CerFactOpt([string]$k, [string]$v) {
    $al = @($FactCfgDefs[$k]); if ($al.Count -eq 0) { return '' }
    $v = ([string]$v).Trim()
    if ($k -eq 'Url') { if ($v -match '^https://[^\s"<>]{4,500}$') { return $v }; return '' }
    if ($k -eq 'Izvori') {
        if (-not $v) { return [string]$al[0] }
        if ($v -eq '-') { return '' }
        return ((@($v.ToUpperInvariant() -split '[,; ]+') | Where-Object { @('WIKIDAN', 'WIKIZNALI', 'ZBIRKA') -contains $_ } | Select-Object -Unique) -join ',')
    }
    $u = $v.ToUpperInvariant()
    if ($al -contains $u) { return $u }
    return [string]$al[0]
}
foreach ($fk in $FactCfgDefs.Keys) { $state.Fact.Cfg[$fk] = Resolve-CerFactOpt $fk $FactCfgIni[$fk] }
function Get-CerFactOpt([string]$k) { return [string]$state.Fact.Cfg[$k] }
function Test-CerFactOpt([string]$k) { return ([string]$state.Fact.Cfg[$k] -eq '1') }
# upis u config.ini (podrazumijevano = prazno; bez izabranog izvora = '-')
function Set-CerFactOpt([string]$k, [string]$v) {
    $r = Resolve-CerFactOpt $k $v
    $state.Fact.Cfg[$k] = $r
    $save = $(if ($k -eq 'Izvori' -and -not $r) { '-' } elseif ($r -eq [string]@($FactCfgDefs[$k])[0]) { '' } else { $r })
    $ik = "Pocetna/Zanimljivosti$k"
    if ([string]$state.IniSaved[$ik] -cne $save -and (Update-IniFile $IniFile ([ordered]@{ $ik = $save }))) { $state.IniSaved[$ik] = $save }
    Invoke-CerFactOptChanged $k
}
function Get-CerFactDir { $b = $env:LOCALAPPDATA; if (-not $b) { $b = [IO.Path]::GetTempPath() }; return (Join-Path $b 'CerIT') }
$CerFactOnlineFile = Join-Path (Get-CerFactDir) 'zanimljivosti-online.txt'
$CerFactSeenFile = Join-Path (Get-CerFactDir) 'zanimljivosti-vidjene.txt'
$CerFactSha = [System.Security.Cryptography.SHA1]::Create()
$CerFactOnlineMax = 1500                         # 4.3.0: najvise preuzetih (najstarije se brisu - kod 1.600 se fajl skrati na 1.500)
# kljuc zanimljivosti (ista zanimljivost iz dva izvora = isti kljuc): tema + naslov + tekst bez razmaka i velikih slova
function Get-CerFactKey([string]$cat, [string]$head, [string]$text) {
    $n = ($cat + '|' + $head + '|' + $text).ToLowerInvariant() -replace '\s+', ' '
    $h = $CerFactSha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($n))
    return [BitConverter]::ToString($h, 0, 8).Replace('-', '').ToLowerInvariant()          # 4.3.0: bez pipeline-a (3 x brze)
}
# citanje fajla: teme (redoslijed iz fajla) i zanimljivosti; neispravni redovi se preskacu. Sedma kolona = porijeklo (preuzete).
# $known = teme koje su vec poznate (preuzeti fajl koristi i teme ugradjenog)
function Read-CerFacts([string]$raw, $known = $null) {
    $cats = [ordered]@{}; $items = New-Object System.Collections.ArrayList
    foreach ($ln in ([string]$raw -split "`r?`n")) {
        if (-not $ln.Trim() -or $ln.StartsWith('#')) { continue }
        $p = $ln.Split("`t")
        if ($p[0] -eq '@tema') {
            if ($p.Count -ge 5 -and $p[1].Trim() -and $p[2].Trim() -and $p[3].Trim() -match '^#[0-9A-Fa-f]{6}$' -and $p[4].Trim()) {
                $k = $p[1].Trim().ToUpperInvariant()
                $cats[$k] = @{ Key = $k; Name = $p[2].Trim(); Color = $p[3].Trim().ToUpperInvariant(); Path = $p[4].Trim() }
            }
            continue
        }
        if ($p.Count -lt 5) { continue }
        $k = $p[0].Trim().ToUpperInvariant()
        if (-not ($cats.Contains($k) -or ($null -ne $known -and $known.Contains($k))) -or -not $p[2].Trim() -or -not $p[3].Trim()) { continue }
        $it = @{ Id = $items.Count; Cat = $k; Q = $p[1].Trim(); Head = $p[2].Trim(); Text = $p[3].Trim(); Src = $p[4].Trim()
                 More = $(if ($p.Count -ge 6) { $p[5].Trim() } else { '' }); Org = $(if ($p.Count -ge 7) { $p[6].Trim() } else { '' }) }
        $it.Key = Get-CerFactKey $it.Cat $it.Head $it.Text
        [void]$items.Add($it)
    }
    return @{ Cats = $cats; Items = $items }
}
# ugradjene + preuzete (bez duplikata); teme preuzetih koje ne postoje u ugradjenim dolaze iz preuzetog fajla
function Get-CerFactData {
    $f = $state.Fact
    if ($null -eq $f.Data) {
        try { $d = Read-CerFacts (Get-CerText 'resursi\zanimljivosti.txt'); $f.Err = '' }
        catch { $d = @{ Cats = [ordered]@{}; Items = (New-Object System.Collections.ArrayList) }; $f.Err = $_.Exception.Message }
        $d.Keys = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($it in $d.Items) { [void]$d.Keys.Add($it.Key) }
        $d.BuiltIn = $d.Items.Count; $d.OnlineCount = 0
        try {
            if (Test-Path -LiteralPath $CerFactOnlineFile) {
                $raw = [IO.File]::ReadAllText($CerFactOnlineFile, [System.Text.Encoding]::UTF8)
                $m = [regex]::Matches($raw, '(?m)^# dopunjeno: (\S+)')
                if ($m.Count -gt 0) { try { $f.Online.At = [datetime]::Parse($m[$m.Count - 1].Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal) } catch { } }
                $o = Read-CerFacts $raw $d.Cats
                foreach ($c in $o.Cats.Values) { if (-not $d.Cats.Contains($c.Key)) { $d.Cats[$c.Key] = $c } }
                foreach ($it in $o.Items) {
                    if (-not $d.Cats.Contains($it.Cat) -or -not $d.Keys.Add($it.Key)) { continue }
                    $it.Id = $d.Items.Count; [void]$d.Items.Add($it); $d.OnlineCount++
                }
            }
        } catch { }
        $f.Data = $d
        if ($d.OnlineCount -gt $CerFactOnlineMax + 100 -and -not $f.Limiting) { $f.Limiting = $true; try { [void](Limit-CerFactOnline) } finally { $f.Limiting = $false } }
    }
    return $f.Data
}
# adresa za "Procitaj vise": https adresa (provjerena) ili pretraga Wikipedije (srpskohrvatska, latinica)
function Get-CerFactUrl($it) {
    if ($null -eq $it -or -not $it.More) { return '' }
    if ($it.More -match '^https://') {
        $u = $null
        if ([uri]::TryCreate([string]$it.More, [UriKind]::Absolute, [ref]$u) -and $u.Scheme -eq 'https' -and $u.Host) { return $u.AbsoluteUri }
        return ''
    }
    if ($it.More -match '^[a-z]+:') { return '' }
    return ('https://sh.wikipedia.org/w/index.php?search=' + [uri]::EscapeDataString([string]$it.More))
}
# vidjene zanimljivosti (kljucevi u fajlu); kad se vide sve - kreće se ispočetka
function Read-CerFactSeen {
    $f = $state.Fact
    if ($f.SeenLoaded) { return }
    $f.SeenLoaded = $true
    try {
        if (Test-Path -LiteralPath $CerFactSeenFile) {
            $ls = @([IO.File]::ReadAllLines($CerFactSeenFile) | Where-Object { $_ -match '^[0-9a-f]{16}$' })
            if ($ls.Count -gt 8000) { $ls = @($ls | Select-Object -Last 5000); [IO.File]::WriteAllLines($CerFactSeenFile, [string[]]$ls) }
            foreach ($k in $ls) { [void]$f.Seen.Add($k) }
        }
    } catch { }
}
function Add-CerFactSeen($it) {
    if ($null -eq $it -or -not (Test-CerFactOpt 'Pamti')) { return }
    Read-CerFactSeen
    if (-not $state.Fact.Seen.Add([string]$it.Key)) { return }
    try {
        $dir = Get-CerFactDir; if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        [IO.File]::AppendAllText($CerFactSeenFile, [string]$it.Key + "`r`n")
    } catch { }
}
function Clear-CerFactSeen {
    $state.Fact.Seen.Clear(); $state.Fact.SeenLoaded = $true
    try { if (Test-Path -LiteralPath $CerFactSeenFile) { Remove-Item -LiteralPath $CerFactSeenFile -Force } } catch { }
}
# redoslijed izabranih tema: nasumicno (dvije iste teme se ne nadovezuju kad god to moze) ili redom; prvo nevidjene.
# 4.3.0: teme i kljucevi u nizovima, a zamjena iste teme trazi samo 40 mjesta unaprijed (bez sporog kraja liste)
function Reset-CerFactOrder([switch]$KeepCurrent) {
    $f = $state.Fact; $d = Get-CerFactData
    $n = $d.Items.Count
    $cats = New-Object string[] $n; $keys = New-Object string[] $n
    $all = New-Object System.Collections.Generic.List[int]
    foreach ($it in $d.Items) { $cats[$it.Id] = [string]$it.Cat; $keys[$it.Id] = [string]$it.Key; if ($f.Off -notcontains $it.Cat) { $all.Add([int]$it.Id) } }
    $groups = @(, $all)
    if (Test-CerFactOpt 'Pamti') {
        Read-CerFactSeen
        $un = New-Object System.Collections.Generic.List[int]; $se = New-Object System.Collections.Generic.List[int]
        foreach ($i in $all) { if ($f.Seen.Contains($keys[$i])) { $se.Add($i) } else { $un.Add($i) } }
        if ($un.Count -eq 0 -and $se.Count -gt 0) { Clear-CerFactSeen; $groups = @(, $all) } else { $groups = @($un, $se) }
    }
    $redom = ((Get-CerFactOpt 'Red') -eq 'REDOM')
    $rnd = New-Object System.Random
    $ids = New-Object System.Collections.Generic.List[int]
    foreach ($g in $groups) {
        $l = $g.ToArray()
        if (-not $redom) {
            for ($i = $l.Length - 1; $i -gt 0; $i--) { $j = $rnd.Next($i + 1); $t = $l[$i]; $l[$i] = $l[$j]; $l[$j] = $t }
            for ($i = 1; $i -lt $l.Length; $i++) {
                $pc = $cats[$l[$i - 1]]
                if ($cats[$l[$i]] -ne $pc) { continue }
                $e = [Math]::Min($l.Length, $i + 40)
                $pick = -1
                for ($j = $i + 1; $j -lt $e; $j++) {                                # 4.4.0: zamjena koja ne pravi novi par iste teme
                    if ($cats[$l[$j]] -eq $pc) { continue }
                    if ($pick -lt 0) { $pick = $j }
                    if (($j - 1 -eq $i -or $cats[$l[$j - 1]] -ne $pc) -and ($j + 1 -ge $l.Length -or $cats[$l[$j + 1]] -ne $pc)) { $pick = $j; break }
                }
                if ($pick -ge 0) { $t = $l[$i]; $l[$i] = $l[$pick]; $l[$pick] = $t }
            }
        }
        if ($l.Length -gt 0) { $ids.AddRange([int[]]$l) }
    }
    $f.Order = $ids.ToArray(); $f.Pos = -1
    if ($KeepCurrent -and $null -ne $f.Cur) {
        $f.Pos = [array]::IndexOf([int[]]$f.Order, [int]$f.Cur.Id)
        if ($f.Pos -gt 0) { $o = [System.Collections.Generic.List[int]]::new([int[]]$f.Order); $o.RemoveAt($f.Pos); $o.Insert(0, [int]$f.Cur.Id); $f.Order = $o.ToArray(); $f.Pos = 0 }
    }
}
# trajanje prikaza: zadato vrijeme + malo za duzi tekst; pitanje bez odgovora kraće
function Get-CerFactLen {
    $f = $state.Fact; $it = $f.Cur; $s = [double]$f.Sec
    if ($null -eq $it) { return $s }
    if ($it.Q -and -not $f.Revealed) { return [Math]::Max(6.0, $s * 0.6) }
    return ($s + [Math]::Max(0.0, ($it.Text.Length - 180) / 60.0))
}
function New-CerFactIcon([string]$path, [double]$size) {
    $g = New-Object System.Windows.Controls.Grid; $g.Width = 24; $g.Height = 24
    $pa = New-Object System.Windows.Shapes.Path
    try { $pa.Data = [System.Windows.Media.Geometry]::Parse($path) } catch { return $null }
    $pa.Stroke = [System.Windows.Media.Brushes]::White; $pa.StrokeThickness = 1.9
    $pa.StrokeStartLineCap = 'Round'; $pa.StrokeEndLineCap = 'Round'; $pa.StrokeLineJoin = 'Round'
    [void]$g.Children.Add($pa)
    $vb = New-Object System.Windows.Controls.Viewbox; $vb.Width = $size; $vb.Height = $size; $vb.Child = $g
    return $vb
}
function Get-CerFactColor([string]$hex, [int]$alpha = 255, [double]$mul = 1.0) {
    $c = [System.Windows.Media.ColorConverter]::ConvertFromString($hex)
    $f = { param($v) [byte][Math]::Max(0, [Math]::Min(255, [Math]::Round($v * $mul))) }
    return [System.Windows.Media.Color]::FromArgb([byte]$alpha, (& $f $c.R), (& $f $c.G), (& $f $c.B))
}
function Update-CerFactTimer {
    $f = $state.Fact
    $run = ($f.On -and (Test-CerFactOpt 'Auto') -and $null -ne $lnFact.Card -and $lnFact.Card.IsVisible -and $null -ne $f.Cur)          # i stranica Pocetna mora biti prikazana
    if ($run) { $f.Last = [datetime]::UtcNow; if (-not $state.FactTimer.IsEnabled) { $state.FactTimer.Start() } } else { $state.FactTimer.Stop() }
}
# velicina teksta (Podesavanja) i uza kartica u redu sa prognozom
function Update-CerFactSizes {
    $v = $lnFact; if ($null -eq $v.Head) { return }
    $k = 1.0; try { $k = [int](Get-CerFactOpt 'Tekst') / 100.0 } catch { $k = 1.0 }
    if ($k -lt 0.8 -or $k -gt 1.4) { $k = 1.0 }
    $hs = $(if ($state.Fact.Side) { 16.0 } else { 17.0 })
    $v.Head.FontSize = $hs * $k; $v.Text.FontSize = 13.5 * $k; $v.Text.LineHeight = 20.0 * $k; $v.Q.FontSize = 12.0 * $k
}
# raspored reda sa prognozom: kartica pored prognoze (siroka Pocetna), ispod / iznad nje ili na dnu Pocetne
function Set-CerGridPos($el, [int]$row, [int]$col, [int]$span) {
    [System.Windows.Controls.Grid]::SetRow($el, $row); [System.Windows.Controls.Grid]::SetColumn($el, $col); [System.Windows.Controls.Grid]::SetColumnSpan($el, $span)
}
function Update-CerHomeTop([switch]$Force) {
    $top = $lnFact.Top; $card = $lnFact.Card; $wx = $lnWx.Card
    if ($null -eq $top -or $null -eq $card -or $null -eq $wx) { return }
    $pos = Get-CerFactOpt 'Mjesto'; $bottom = ($pos -eq 'DNO')
    $fOn = ($card.Visibility -eq [System.Windows.Visibility]::Visible); $wOn = ($wx.Visibility -eq [System.Windows.Visibility]::Visible)
    $hostEl = $(if ($bottom -and $null -ne $lnFact.Bottom) { $lnFact.Bottom } else { $top })
    if (-not [object]::ReferenceEquals($card.Parent, $hostEl)) {
        $p = $card.Parent
        if ($p -is [System.Windows.Controls.Panel]) { $p.Children.Remove($card) } elseif ($p -is [System.Windows.Controls.Decorator]) { $p.Child = $null }
        if ($hostEl -is [System.Windows.Controls.Decorator]) { $hostEl.Child = $card } else { [void]$hostEl.Children.Add($card) }
        $Force = $true
    }
    if ($null -ne $lnFact.Bottom) { $lnFact.Bottom.Visibility = $(if ($bottom -and $fOn) { 'Visible' } else { 'Collapsed' }) }
    $w = $top.ActualWidth
    if ($w -le 0) { try { $w = $top.Parent.ActualWidth } catch { $w = 0 } }
    $pct = 50; try { $pct = [int](Get-CerFactOpt 'Sirina') } catch { $pct = 50 }
    if ($pct -lt 30 -or $pct -gt 70) { $pct = 50 }
    $side = (-not $bottom -and $pos -eq 'RED' -and $fOn -and $wOn -and $w -ge 860)
    $sig = "$pos|$fOn|$wOn|$side|$pct"
    if (-not $Force -and $sig -eq $state.Fact.TopSig) { return }
    $state.Fact.TopSig = $sig
    $c0 = $top.ColumnDefinitions[0]; $c1 = $top.ColumnDefinitions[1]
    $z = [System.Windows.Thickness]::new(0)
    if ($side) {
        $c0.Width = [System.Windows.GridLength]::new(100 - $pct, [System.Windows.GridUnitType]::Star)
        $c1.Width = [System.Windows.GridLength]::new($pct, [System.Windows.GridUnitType]::Star)
        Set-CerGridPos $wx 0 0 1; $wx.Margin = [System.Windows.Thickness]::new(0, 0, 8, 0)
        Set-CerGridPos $card 0 1 1; $card.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    } else {
        $c0.Width = [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star); $c1.Width = [System.Windows.GridLength]::new(0)
        $wxRow = $(if ($pos -eq 'IZNAD' -and -not $bottom) { 1 } else { 0 })
        Set-CerGridPos $wx $wxRow 0 2
        $wx.Margin = $(if ($wxRow -eq 1 -and $fOn) { [System.Windows.Thickness]::new(0, 16, 0, 0) } else { $z })
        if ($bottom) { Set-CerGridPos $card 0 0 1; $card.Margin = $z }
        else {
            Set-CerGridPos $card (1 - $wxRow) 0 2
            $card.Margin = $(if ($wxRow -eq 0 -and $wOn) { [System.Windows.Thickness]::new(0, 16, 0, 0) } else { $z })
        }
    }
    $top.Visibility = $(if ($wOn -or ($fOn -and -not $bottom)) { 'Visible' } else { 'Collapsed' })
    $state.Fact.Side = $side
    if ($null -ne $lnFact.Body) { $lnFact.Body.MinHeight = $(if ($side) { 132 } else { 92 }) }      # stalnija visina reda dok se zanimljivosti smjenjuju
    Update-CerFactSizes
}
# "Na danasnji dan" iznad naslova kad je zanimljivost iz kalendara Wikipedije za danasnji datum
function Get-CerFactTag($it) {
    if ($null -eq $it -or [string]$it.Org -notmatch '^WIKIDAN:(\d\d-\d\d)$') { return '' }
    if ($Matches[1] -eq (Get-Date).ToString('MM-dd', [Globalization.CultureInfo]::InvariantCulture)) { return 'Na današnji dan' }
    return ''
}
# prikaz trenutne zanimljivosti (-Anim: novi sadrzaj ulazi sa strane smjera -Dir)
function Update-CerFactView([switch]$Anim, [int]$Dir = 1) {
    $v = $lnFact; $f = $state.Fact
    if ($null -eq $v.Card) { return }
    if (-not $f.On) { $v.Card.Visibility = 'Collapsed'; Update-CerFactTimer; Update-CerHomeTop; return }
    $v.Card.Visibility = 'Visible'
    Update-CerHomeTop
    $d = Get-CerFactData; $it = $f.Cur
    $auto = Test-CerFactOpt 'Auto'
    $v.Pause.Visibility = $(if ($auto) { 'Visible' } else { 'Collapsed' })
    $v.Pause.Content = $(if ($f.Paused) { [string][char]0xE768 } else { [string][char]0xE769 })
    $v.Pause.ToolTip = $(if ($f.Paused) { 'Nastavi smjenu' } elseif (Test-CerFactOpt 'Zastani') { 'Zaustavi smjenu (zastane i dok je miš iznad kartice)' } else { 'Zaustavi smjenu' })
    foreach ($b in @($v.Prev, $v.Next, $v.Pause)) { $b.IsEnabled = ($f.Order.Count -gt 1) }
    if ($null -eq $it) {
        $v.Chip.Visibility = 'Collapsed'; $v.Icon.Content = $null; $v.Q.Visibility = 'Collapsed'
        $v.Badge.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardStrokeBrush')
        $v.Tint.Background = $null
        $v.Head.Text = $(if ($f.Err) { 'Zanimljivosti se ne mogu učitati' } elseif ($d.Items.Count -eq 0) { 'Nema zanimljivosti' } else { 'Nijedna tema nije izabrana' })
        $v.Text.Text = $(if ($f.Err) { [string]$f.Err } else { 'Dugmetom Teme (gore desno) izaberi o čemu želiš da čitaš.' })
        $v.Text.Visibility = 'Visible'; $v.Reveal.Visibility = 'Collapsed'; $v.Src.Text = ''; $v.More.Visibility = 'Collapsed'
        Update-CerFactTimer
        return
    }
    $c = $d.Cats[$it.Cat]
    $v.Chip.Visibility = 'Visible'
    $v.Chip.Background = New-Object System.Windows.Media.SolidColorBrush (Get-CerFactColor $c.Color 0x30)
    $v.Cat.Text = $c.Name
    $gb = New-Object System.Windows.Media.LinearGradientBrush((Get-CerFactColor $c.Color), (Get-CerFactColor $c.Color 255 0.72), 45.0)
    $v.Badge.Background = $gb
    $v.Icon.Content = New-CerFactIcon $c.Path 28
    $tb = New-Object System.Windows.Media.LinearGradientBrush
    $tb.StartPoint = [System.Windows.Point]::new(0, 0); $tb.EndPoint = [System.Windows.Point]::new(1, 0)
    [void]$tb.GradientStops.Add((New-Object System.Windows.Media.GradientStop((Get-CerFactColor $c.Color), 0.0)))
    [void]$tb.GradientStops.Add((New-Object System.Windows.Media.GradientStop((Get-CerFactColor $c.Color 0), 0.8)))
    $v.Tint.Background = $tb
    $showSrc = Test-CerFactOpt 'Izvor'; $showMore = Test-CerFactOpt 'Vise'
    if ($it.Q -and -not $f.Revealed) {
        $v.Q.Visibility = 'Collapsed'; $v.Head.Text = $it.Q
        $v.Text.Visibility = 'Collapsed'; $v.Reveal.Visibility = 'Visible'
        $v.Src.Text = $(if ($auto) { 'Razmisli – odgovor stiže uskoro.' } else { 'Razmisli, pa otkrij odgovor.' }); $v.More.Visibility = 'Collapsed'
    } else {
        $tag = Get-CerFactTag $it
        $v.Q.Text = $(if ($it.Q) { $it.Q } else { $tag }); $v.Q.Visibility = $(if ($it.Q -or $tag) { 'Visible' } else { 'Collapsed' })
        $v.Head.Text = $it.Head; $v.Text.Text = $it.Text; $v.Text.Visibility = 'Visible'; $v.Reveal.Visibility = 'Collapsed'
        $v.Src.Text = $(if ($showSrc -and $it.Src) { 'Izvor: ' + $it.Src } else { '' })
        $u = Get-CerFactUrl $it
        $v.More.Visibility = $(if ($showMore -and $u) { 'Visible' } else { 'Collapsed' })
        $v.More.ToolTip = $(if ($it.More -match '^https://') { "Otvori izvor u pregledaču:`n$u" } elseif ($u) { "Potraži na Wikipediji: $($it.More)" } else { $null })
    }
    $tr = Get-CerFactOpt 'Prelaz'
    if ($Anim -and $tr -ne 'BEZ' -and (Test-CerAnimOn)) {
        try {
            if ($tr -eq 'KLIZANJE') {
                $t = New-Object System.Windows.Media.TranslateTransform((18.0 * [Math]::Sign($Dir)), 0)
                $v.Body.RenderTransform = $t
                $t.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, (New-CerAnim (18.0 * [Math]::Sign($Dir)) 0.0 320))
                $v.Badge.RenderTransformOrigin = [System.Windows.Point]::new(0.5, 0.5)
                $sc = New-Object System.Windows.Media.ScaleTransform(0.86, 0.86); $v.Badge.RenderTransform = $sc
                $ea = New-Object System.Windows.Media.Animation.BackEase; $ea.EasingMode = 'EaseOut'; $ea.Amplitude = 0.5
                foreach ($pr in @([System.Windows.Media.ScaleTransform]::ScaleXProperty, [System.Windows.Media.ScaleTransform]::ScaleYProperty)) {
                    $a = New-Object System.Windows.Media.Animation.DoubleAnimation(0.86, 1.0, (Get-CerAnimDur 420)); $a.EasingFunction = $ea; $sc.BeginAnimation($pr, $a)
                }
            } else { $v.Body.RenderTransform = $null; $v.Badge.RenderTransform = $null }
            $v.Body.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-CerAnim 0.0 1.0 $(if ($tr -eq 'PRETAPANJE') { 380 } else { 260 })))
        } catch { }
    }
    Update-CerFactTimer
}
# sljedeca (+1) / prethodna (-1) zanimljivost
function Show-CerFact([int]$step, [switch]$NoAnim) {
    $f = $state.Fact; $d = Get-CerFactData
    if ($f.Order.Count -eq 0) { Reset-CerFactOrder }
    if ($f.Order.Count -eq 0) { $f.Cur = $null; Update-CerFactView; return }
    $n = $f.Order.Count
    if ($step -gt 0 -and $f.Pos + $step -ge $n -and (Test-CerFactOpt 'Pamti')) { Reset-CerFactOrder; $f.Pos = -1; $n = $f.Order.Count }      # krug zavrsen
    $f.Pos = ((($f.Pos + $step) % $n) + $n) % $n
    $f.Cur = $d.Items[[int]$f.Order[$f.Pos]]
    $f.Revealed = (-not $f.Cur.Q -or -not (Test-CerFactOpt 'Kviz')); $f.Elapsed = 0.0
    Add-CerFactSeen $f.Cur
    Update-CerFactView -Anim:(-not $NoAnim) -Dir $step
}
function Set-CerFactReveal {
    $f = $state.Fact
    if ($null -eq $f.Cur -or $f.Revealed) { return }
    $f.Revealed = $true; $f.Elapsed = 0.0
    Update-CerFactView
    Invoke-CerAppear $lnFact.Text 8 260
}
# teme: prozorcic Teme na kartici i Podesavanja - ukljuci / iskljuci, pamti se u config.ini
function New-CerFactTopicBoxes([scriptblock]$onClick) {
    $d = Get-CerFactData; $f = $state.Fact
    $r = New-Object System.Collections.ArrayList
    foreach ($c in $d.Cats.Values) {
        $cnt = 0; foreach ($it in $d.Items) { if ($it.Cat -eq $c.Key) { $cnt++ } }
        if ($cnt -eq 0) { continue }
        $cb = New-Object System.Windows.Controls.CheckBox; $cb.Tag = $c.Key; $cb.Margin = [System.Windows.Thickness]::new(0, 3, 14, 3)
        $cb.IsChecked = ($f.Off -notcontains $c.Key)
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
        $dot = New-Object System.Windows.Shapes.Ellipse; $dot.Width = 9; $dot.Height = 9; $dot.Margin = [System.Windows.Thickness]::new(2, 1, 8, 0); $dot.VerticalAlignment = 'Center'
        $dot.Fill = New-Object System.Windows.Media.SolidColorBrush (Get-CerFactColor $c.Color)
        $nm = New-Object System.Windows.Controls.TextBlock; $nm.Text = $c.Name; $nm.VerticalAlignment = 'Center'
        [void]$sp.Children.Add($dot); [void]$sp.Children.Add($nm)
        $cb.Content = $sp
        $cb.Add_Click($onClick)
        [void]$r.Add($cb)
    }
    return , $r
}
function Update-CerFactTopics {
    $v = $lnFact
    if ($null -eq $v.TopicsPnl) { return }
    $v.TopicsPnl.Children.Clear()
    foreach ($cb in (New-CerFactTopicBoxes { $off = @(foreach ($x in $lnFact.TopicsPnl.Children) { if ($x.IsChecked -ne $true) { [string]$x.Tag } }); Set-CerFactOff $off })) { [void]$v.TopicsPnl.Children.Add($cb) }
}
function Set-CerFactOff($off) {
    $f = $state.Fact; $f.Off = @($off | Where-Object { $_ })
    $val = ($f.Off -join ',')
    $u = [ordered]@{ 'Pocetna/ZanimljivostiBez' = $val }
    if (Update-IniFile $IniFile $u) { $state.IniSaved['Pocetna/ZanimljivostiBez'] = $val }
    $keep = ($null -ne $f.Cur -and $f.Off -notcontains $f.Cur.Cat)
    Reset-CerFactOrder -KeepCurrent:$keep
    if ($keep -and $f.Pos -ge 0) { Update-CerFactView } else { $f.Cur = $null; Show-CerFact 1 }
    try { Update-PFactTopics } catch { }
}
# promjena u Podesavanjima: ukljuceno / iskljuceno i vrijeme smjene
function Set-CerFactConfig([bool]$on, [int]$sec) {
    $f = $state.Fact
    if ($sec -lt 10 -or $sec -gt 120) { $sec = 15 }
    $f.On = $on; $f.Sec = $sec
    $u = [ordered]@{ 'Pocetna/Zanimljivosti' = $(if ($on) { '1' } else { '0' }); 'Pocetna/ZanimljivostiInterval' = $(if ($sec -eq 15) { '' } else { [string]$sec }) }
    if (Update-IniFile $IniFile $u) { foreach ($k in $u.Keys) { $state.IniSaved[$k] = $u[$k] } }
    if ($on -and $null -eq $f.Cur) { Show-CerFact 1 -NoAnim } else { Update-CerFactView }
    if ($on) { Start-CerFactOnline }
}
# posljedica promjene jednog podesavanja (Set-CerFactOpt)
function Invoke-CerFactOptChanged([string]$k) {
    $f = $state.Fact
    switch ($k) {
        { $_ -eq 'Mjesto' -or $_ -eq 'Sirina' } { Update-CerHomeTop -Force }
        'Tekst' { Update-CerFactSizes }
        { $_ -eq 'Red' -or $_ -eq 'Pamti' } { Reset-CerFactOrder -KeepCurrent; Update-CerFactView }
        'Kviz' { if ($null -ne $f.Cur -and -not $f.Revealed -and -not (Test-CerFactOpt 'Kviz')) { $f.Revealed = $true }; Update-CerFactView }
        'Zastani' { if (-not (Test-CerFactOpt 'Zastani')) { $f.Hover = $false }; Update-CerFactView }
        { 'Auto', 'Izvor', 'Vise', 'Prelaz' -contains $_ } { $f.Elapsed = 0.0; Update-CerFactView }
        { 'Online', 'Izvori', 'Dopuna', 'Url' -contains $_ } { $f.Online.Err = ''; $f.Online.Tried = $null; Start-CerFactOnline }
    }
}
$state.FactTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.FactTimer.Interval = [TimeSpan]::FromMilliseconds(250)
$state.FactTimer.Add_Tick({
    $f = $state.Fact
    $now = [datetime]::UtcNow; $dt = ($now - $f.Last).TotalSeconds; $f.Last = $now
    if ($dt -lt 0 -or $dt -gt 1.5) { $dt = 0.25 }                                          # poslije sna racunara ili zastoja
    if (-not $lnFact.Card.IsVisible -or -not (Test-CerFactOpt 'Auto')) { $state.FactTimer.Stop(); return }
    if ($f.Paused -or ($f.Hover -and (Test-CerFactOpt 'Zastani')) -or $null -eq $f.Cur) { return }
    $f.Elapsed += $dt
    if ($f.Elapsed -ge (Get-CerFactLen)) {
        if ($f.Cur.Q -and -not $f.Revealed) { Set-CerFactReveal } else { Show-CerFact 1 }
    }
})

# ---------- 4.2.0: dopuna sa interneta (pozadina) ----------
# Wikipedia na bosanskom: kalendar "Na danasnji dan" (REST: /api/rest_v1/feed/onthisday - izabrani dogadjaji, inace dogadjaji dana);
# Wikipedia na srpskom: sablon "Da li ste znali" (API: action=parse, latinica); dodatna zbirka: tekst sa https adrese (isti oblik
# kao resursi\zanimljivosti.txt). Tri nacina veze kao za prognozu (sistemski proxy, proxy iz config.ini, bez proxyja).
$CerFactWorker = {
    param([string[]]$srcs, [string]$url, [string]$proxy, [int]$days, [string]$ua)
    $errs = New-Object System.Collections.ArrayList
    $items = New-Object System.Collections.ArrayList
    $per = @{}
    $req = {
        param([string]$u, [int]$mode)
        $rq = [System.Net.HttpWebRequest]::Create($u)
        $rq.Timeout = 15000; $rq.ReadWriteTimeout = 15000; $rq.UserAgent = $ua; $rq.Accept = 'application/json, text/plain, */*'
        $rq.AutomaticDecompression = [System.Net.DecompressionMethods]::GZip -bor [System.Net.DecompressionMethods]::Deflate
        if ($mode -eq 1) { $px = New-Object System.Net.WebProxy($proxy, $true); $px.UseDefaultCredentials = $true; $rq.Proxy = $px }
        elseif ($mode -eq 2) { $rq.Proxy = $null }
        else { try { if ($null -ne $rq.Proxy) { $rq.Proxy.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials } } catch { } }
        $rs = $rq.GetResponse()
        try {
            if ($rs.ContentLength -gt 4194304) { throw 'odgovor je veći od 4 MB' }
            $sr = New-Object System.IO.StreamReader($rs.GetResponseStream(), [System.Text.Encoding]::UTF8)
            $buf = New-Object char[] 4194305; $n = 0
            while ($n -lt $buf.Length) { $k = $sr.Read($buf, $n, $buf.Length - $n); if ($k -le 0) { break }; $n += $k }
            if ($n -ge $buf.Length) { throw 'odgovor je veći od 4 MB' }
            return (New-Object string($buf, 0, $n))
        } finally { $rs.Close() }
    }
    $msgOf = {
        param($ex)
        while ($null -ne $ex.InnerException -and ($ex -is [System.Management.Automation.MethodInvocationException] -or $ex -is [System.Management.Automation.RuntimeException])) { $ex = $ex.InnerException }
        $m = [string]$ex.Message
        if ($ex -is [System.Net.WebException]) {
            $m = "$($ex.Status): $m"
            if ($null -ne $ex.Response) { try { $m += " (HTTP $([int]$ex.Response.StatusCode))" } catch { } }
        }
        return $m
    }
    $get = {
        param([string]$u)
        $modes = @(0); if ($proxy) { $modes += 1 }; $modes += 2
        if ($null -ne $global:CerFactMode -and $modes -contains $global:CerFactMode) { $modes = @($global:CerFactMode) + @($modes | Where-Object { $_ -ne $global:CerFactMode }) }
        $last = ''
        foreach ($m in $modes) {
            try { $t = & $req $u $m; $global:CerFactMode = $m; return $t }
            catch { $last = & $msgOf $_.Exception; if ($last -match 'HTTP 4\d\d') { break } }          # 4xx: servis je odgovorio - ostali nacini ne pomazu
        }
        throw ('{0}: {1}' -f ([Uri]$u).Host, $last)
    }
    $clean = { param([string]$s) ((($s -replace '[\t\r\n]+', ' ') -replace '\s{2,}', ' ') -replace '\s+([,.;:!?)])', '$1').Trim() }
    $cyr = 'АБВГДЂЕЖЗИЈКЛЉМНЊОПРСТЋУФХЦЧЏШ'
    $latU = @('A', 'B', 'V', 'G', 'D', 'Đ', 'E', 'Ž', 'Z', 'I', 'J', 'K', 'L', 'Lj', 'M', 'N', 'Nj', 'O', 'P', 'R', 'S', 'T', 'Ć', 'U', 'F', 'H', 'C', 'Č', 'Dž', 'Š')
    $map = @{}
    for ($i = 0; $i -lt $cyr.Length; $i++) { $map[[string]$cyr[$i]] = $latU[$i]; $map[([string]$cyr[$i]).ToLowerInvariant()] = $latU[$i].ToLowerInvariant() }
    $lat = { param([string]$s) $sb = New-Object System.Text.StringBuilder; foreach ($ch in $s.ToCharArray()) { $x = $map[[string]$ch]; if ($null -ne $x) { [void]$sb.Append($x) } else { [void]$sb.Append($ch) } }; $sb.ToString() }
    $strip = { param([string]$h) [System.Net.WebUtility]::HtmlDecode(([regex]::Replace($h, '<[^>]+>', ''))) }
    # 1) Wikipedia (bs): Na danasnji dan
    if ($srcs -contains 'WIKIDAN') {
        $mn = @('januar', 'februar', 'mart', 'april', 'maj', 'juni', 'juli', 'august', 'septembar', 'oktobar', 'novembar', 'decembar')
        $n0 = 0
        for ($di = 0; $di -lt [Math]::Max(1, $days); $di++) {
            $dt = (Get-Date).Date.AddDays($di)
            $mm = $dt.Month.ToString('00'); $dd = $dt.Day.ToString('00')
            $evs = @(); $typ = ''; $fail = $false
            foreach ($t in @('selected', 'events')) {
                try { $j = (& $get "https://bs.wikipedia.org/api/rest_v1/feed/onthisday/$t/$mm/$dd") | ConvertFrom-Json; $evs = @($j.$t); $typ = $t }
                catch {
                    $em = & $msgOf $_.Exception; $evs = @()
                    if ($em -match 'HTTP 404' -and $t -eq 'selected') { continue }               # nema izabranih za taj dan - dogadjaji dana
                    [void]$errs.Add('Wikipedia (Na današnji dan): ' + $em); $fail = $true; break
                }
                if ($evs.Count -gt 0) { break }
            }
            if ($fail -and $n0 -eq 0) { break }                                                  # bez veze - ne pokusava ostale dane
            if ($typ -eq 'events' -and $evs.Count -gt 12) { $evs = @($evs | Get-Random -Count 12) }
            foreach ($e in $evs) {
                $t = & $clean ([string]$e.text)
                if ($t.Length -lt 20 -or $t.Length -gt 420) { continue }
                $y = 0; try { $y = [int]$e.year } catch { continue }
                if ($y -eq 0) { continue }
                $head = "$($dt.Day). $($mn[$dt.Month - 1]) " + $(if ($y -lt 0) { "$(-$y). p. n. e." } else { "$y." })
                if ($t -notmatch '[.!?]$') { $t += '.' }
                $t = $t.Substring(0, 1).ToUpper() + $t.Substring(1)
                $more = ''; $ex = ''
                $pg = @($e.pages) | Select-Object -First 1
                if ($null -ne $pg) {
                    try { $more = [string]$pg.content_urls.desktop.page } catch { $more = '' }
                    try { $ex = & $clean ([string]$pg.extract) } catch { $ex = '' }
                }
                if ($more -notmatch '^https://[a-z\-]+(\.m)?\.wikipedia\.org/') { $more = '' }
                if ($ex) { $m = [regex]::Match($ex, '^(.{40,260}?[.!?])(\s|$)'); if ($m.Success -and $t.Length -lt 300) { $t += ' ' + $m.Groups[1].Value } }
                [void]$items.Add(@{ Cat = 'DANAS'; Q = ''; Head = $head; Text = $t; Src = 'Wikipedia na bosanskom jeziku, Na današnji dan (CC BY-SA 4.0)'; More = $more; Org = "WIKIDAN:$mm-$dd" })
                $n0++
            }
        }
        $per['WIKIDAN'] = $n0
    }
    # 2) Wikipedia (sr): Da li ste znali (latinica)
    if ($srcs -contains 'WIKIZNALI') {
        $n0 = 0
        try {
            $api = 'https://sr.wikipedia.org/w/api.php?action=parse&format=json&formatversion=2&prop=text&disablelimitreport=1&disableeditsection=1&variant=sr-el&page=%D0%A8%D0%B0%D0%B1%D0%BB%D0%BE%D0%BD:%D0%94%D0%B0_%D0%BB%D0%B8_%D1%81%D1%82%D0%B5_%D0%B7%D0%BD%D0%B0%D0%BB%D0%B8'
            $j = (& $get $api) | ConvertFrom-Json
            $html = [string]$j.parse.text
            if (-not $html) { throw 'prazan odgovor' }
            foreach ($m in [regex]::Matches($html, '<li\b[^>]*>(.*?)</li>', 'Singleline, IgnoreCase')) {
                $inner = $m.Groups[1].Value
                $txt = & $clean (& $lat (& $strip $inner))
                $txt = ($txt -replace '\s*\((na slici|na fotografiji|na snimku)\)', '').Trim()
                if ($txt.Length -lt 30 -or $txt.Length -gt 420) { continue }
                $txt = $txt -replace '^\.\.\.\s*', '…'
                $bm = [regex]::Match($inner, '<b>\s*<a\b[^>]*href="([^"]+)"[^>]*>(.*?)</a>\s*</b>', 'Singleline, IgnoreCase')
                if (-not $bm.Success) { $bm = [regex]::Match($inner, '<a\b[^>]*href="([^"]+)"[^>]*>\s*<b>(.*?)</b>\s*</a>', 'Singleline, IgnoreCase') }
                if (-not $bm.Success) { $bm = [regex]::Match($inner, '<a\b[^>]*href="(/wiki/[^"]+)"[^>]*>(.*?)</a>', 'Singleline, IgnoreCase') }
                $more = ''; $lbl = ''
                if ($bm.Success) {
                    $h = $bm.Groups[1].Value; $lbl = & $clean (& $lat (& $strip $bm.Groups[2].Value))
                    if ($h.StartsWith('/wiki/')) { $more = 'https://sr.wikipedia.org/sr-el/' + $h.Substring(6) }
                    elseif ($h.StartsWith('//')) { $more = 'https:' + $h }
                    elseif ($h.StartsWith('https://')) { $more = $h }
                    if ($more -notmatch '^https://[a-z\-]+(\.m)?\.wikipedia\.org/') { $more = '' }
                }
                $head = $(if ($lbl.Length -ge 2 -and $lbl.Length -le 120) { $lbl.Substring(0, 1).ToUpper() + $lbl.Substring(1) } else { 'Wikipedia' })
                [void]$items.Add(@{ Cat = 'WIKI'; Q = ''; Head = $head; Text = $txt; Src = 'Wikipedia na srpskom jeziku, Da li ste znali (CC BY-SA 4.0)'; More = $more; Org = 'WIKIZNALI' })
                $n0++
            }
        } catch { [void]$errs.Add('Wikipedia (Da li ste znali): ' + (& $msgOf $_.Exception)) }
        $per['WIKIZNALI'] = $n0
    }
    # 3) dodatna zbirka (tekst se cita u glavnom dijelu aplikacije, istom funkcijom kao ugradjene)
    $raw = ''
    if ($srcs -contains 'ZBIRKA' -and $url) {
        try { $raw = & $get $url } catch { [void]$errs.Add('Dodatna zbirka: ' + (& $msgOf $_.Exception)) }
    }
    return @{ Items = @($items); Raw = $raw; Errors = @($errs); Per = $per }
}
# jedan red preuzetog fajla (bez tabova i novih redova, ograničena dužina)
function ConvertTo-CerFactLine($it) {
    $c = { param($s, [int]$max) $x = (([string]$s) -replace '[\t\r\n]+', ' ').Trim(); if ($x.Length -gt $max) { $x = $x.Substring(0, $max).TrimEnd() + '…' }; $x }
    return ((@([string]$it.Cat, (& $c $it.Q 300), (& $c $it.Head 160), (& $c $it.Text 700), (& $c $it.Src 160), (& $c $it.More 600), (& $c $it.Org 40))) -join "`t")
}
# preuzete u podatke i fajl; vraca broj novih
function Add-CerFactOnline($res) {
    $d = Get-CerFactData; $f = $state.Fact
    $lines = New-Object System.Collections.ArrayList
    $cnt = @{ N = 0 }
    $add = {
        param($it)
        if (-not $d.Cats.Contains([string]$it.Cat) -or -not $it.Head -or -not $it.Text) { return }
        $ln = ConvertTo-CerFactLine $it
        $p = $ln.Split("`t")
        $x = @{ Cat = $p[0]; Q = $p[1]; Head = $p[2]; Text = $p[3]; Src = $p[4]; More = $p[5]; Org = $p[6] }
        $x.Key = Get-CerFactKey $x.Cat $x.Head $x.Text
        if (-not $d.Keys.Add($x.Key)) { return }
        $x.Id = $d.Items.Count; [void]$d.Items.Add($x); $d.OnlineCount++
        [void]$lines.Add($ln); $cnt.N++
    }
    if ($res.Raw) {
        $z = Read-CerFacts ([string]$res.Raw) $d.Cats
        foreach ($c in $z.Cats.Values) {
            if ($d.Cats.Contains($c.Key)) { continue }
            $d.Cats[$c.Key] = $c
            [void]$lines.Add((@('@tema', $c.Key, $c.Name, $c.Color, $c.Path) -join "`t"))
        }
        foreach ($it in $z.Items) { $it.Org = 'ZBIRKA'; & $add $it }
    }
    foreach ($it in @($res.Items)) { & $add $it }
    $new = [int]$cnt.N
    try {
        $dir = Get-CerFactDir; if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $sb = New-Object System.Text.StringBuilder
        if (-not (Test-Path -LiteralPath $CerFactOnlineFile)) { [void]$sb.Append("# Cer IT - zanimljivosti preuzete sa interneta (Podesavanja - Da li ste znali?). Fajl se moze obrisati.`r`n") }
        foreach ($ln in $lines) { [void]$sb.Append($ln + "`r`n") }
        [void]$sb.Append('# dopunjeno: ' + [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture) + " +$new`r`n")
        [IO.File]::AppendAllText($CerFactOnlineFile, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
    } catch { $f.Online.Err = 'Preuzete zanimljivosti se ne mogu sačuvati: ' + $_.Exception.Message }
    if ($d.OnlineCount -gt $CerFactOnlineMax + 100) { [void](Limit-CerFactOnline) }
    if ($new -gt 0) {
        if ($null -eq $f.Cur) { Reset-CerFactOrder; if ($f.On) { Show-CerFact 1 -NoAnim } } else { Reset-CerFactOrder -KeepCurrent }
    }
    return $new
}
# 4.3.0: najvise $CerFactOnlineMax preuzetih - najstarije (s pocetka fajla) se brisu, fajl se upise ponovo; podaci se ucitaju iznova
function Limit-CerFactOnline {
    $f = $state.Fact
    if (-not (Test-Path -LiteralPath $CerFactOnlineFile)) { return 0 }
    try {
        $lines = [IO.File]::ReadAllLines($CerFactOnlineFile, [System.Text.Encoding]::UTF8)
        $items = New-Object System.Collections.Generic.List[string]; $tema = New-Object System.Collections.Generic.List[string]; $last = ''
        foreach ($ln in $lines) {
            if ($ln.StartsWith('@tema')) { $tema.Add($ln) } elseif ($ln.StartsWith('# dopunjeno:')) { $last = $ln } elseif ($ln.Trim() -and -not $ln.StartsWith('#')) { $items.Add($ln) }
        }
        $drop = $items.Count - $CerFactOnlineMax
        if ($drop -le 0) { return 0 }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append("# Cer IT - zanimljivosti preuzete sa interneta (Podesavanja - Da li ste znali?). Fajl se moze obrisati.`r`n")
        foreach ($ln in $tema) { [void]$sb.Append($ln + "`r`n") }
        for ($i = $drop; $i -lt $items.Count; $i++) { [void]$sb.Append($items[$i] + "`r`n") }
        if ($last) { [void]$sb.Append($last + "`r`n") }
        [IO.File]::WriteAllText($CerFactOnlineFile, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
        $curKey = $(if ($null -ne $f.Cur) { [string]$f.Cur.Key } else { '' })
        $f.Data = $null
        $d = Get-CerFactData
        $f.Cur = $null
        if ($curKey) { foreach ($it in $d.Items) { if ($it.Key -eq $curKey) { $f.Cur = $it; break } } }
        return $drop
    } catch { return 0 }
}
# 4.3.0: zauzece fajlova zanimljivosti (Podesavanja): ugradjene (dio aplikacije), preuzete, vidjene
function Get-CerFactSizes {
    $r = @{ BuiltIn = 0L; Online = 0L; Seen = 0L }
    try { $r.BuiltIn = [long][System.Text.Encoding]::UTF8.GetByteCount((Get-CerText 'resursi\zanimljivosti.txt')) } catch { }
    try { if (Test-Path -LiteralPath $CerFactOnlineFile) { $r.Online = (Get-Item -LiteralPath $CerFactOnlineFile).Length } } catch { }
    try { if (Test-Path -LiteralPath $CerFactSeenFile) { $r.Seen = (Get-Item -LiteralPath $CerFactSeenFile).Length } } catch { }
    return $r
}
function Format-CerFactSize([long]$b) {
    $ci = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    if ($b -lt 1024) { return "$b B" }
    if ($b -lt 1048576) { return ([double]$b / 1KB).ToString('N1', $ci) + ' KB' }
    return ([double]$b / 1MB).ToString('N2', $ci) + ' MB'
}
# da li je vrijeme za dopunu (izabrani razmak; pri svakom pokretanju = jednom po pokretanju)
function Test-CerFactDue {
    $o = $state.Fact.Online
    if (-not $state.Fact.On -or -not (Test-CerFactOpt 'Online')) { return $false }
    $h = [int](Get-CerFactOpt 'Dopuna')
    if ($h -lt 0) { return $false }
    if ($h -eq 0) { return (-not $o.ThisRun) }
    if ($null -eq $o.At) { return $true }
    return (([datetime]::UtcNow - $o.At).TotalHours -ge $h)
}
function Get-CerFactSources {
    $s = @(((Get-CerFactOpt 'Izvori') -split ',') | Where-Object { $_ })
    if (-not (Get-CerFactOpt 'Url')) { $s = @($s | Where-Object { $_ -ne 'ZBIRKA' }) }
    return $s
}
function Start-CerFactOnline([switch]$Force) {
    $f = $state.Fact; $o = $f.Online
    if ($null -ne $o.Run -or -not $state.LoggedIn) { return }
    if (-not $Force -and -not (Test-CerFactDue)) { return }
    if (-not $Force -and $o.Err -and $null -ne $o.Tried -and ([datetime]::UtcNow - $o.Tried).TotalMinutes -lt 30) { return }     # bez interneta: ponovo za 30 minuta
    $srcs = @(Get-CerFactSources)
    if ($srcs.Count -eq 0) { $o.Err = 'Nijedan izvor nije izabran.'; try { Update-PFactOnline } catch { }; return }
    $h = [int](Get-CerFactOpt 'Dopuna')
    $days = $(if ($h -ge 168) { 7 } elseif ($null -eq $o.At) { 3 } else { 1 })
    try {
        if ($null -eq $o.Pool) { $o.Pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 1); $o.Pool.Open() }
        $ps = [PowerShell]::Create(); $ps.RunspacePool = $o.Pool
        [void]$ps.AddScript($CerFactWorker.ToString()).AddArgument([string[]]$srcs).AddArgument([string](Get-CerFactOpt 'Url')).AddArgument([string]$WxProxy).AddArgument([int]$days).AddArgument("CerIT/$AppVersion (interni alat za Pantheon ERP; Windows)")
        $o.Run = @{ Ps = $ps; H = $ps.BeginInvoke() }; $o.Tried = [datetime]::UtcNow; $o.Manual = [bool]$Force
        $state.FactPoll.Start()
    } catch { $o.Run = $null; $o.Err = $_.Exception.Message; $o.Tried = [datetime]::UtcNow }
    try { Update-PFactOnline } catch { }
}
$state.FactPoll = New-Object System.Windows.Threading.DispatcherTimer
$state.FactPoll.Interval = [TimeSpan]::FromMilliseconds(400)
$state.FactPoll.Add_Tick({
    $o = $state.Fact.Online; $r = $o.Run
    if ($null -eq $r) { $state.FactPoll.Stop(); return }
    if (-not $r.H.IsCompleted) { return }
    $state.FactPoll.Stop(); $o.Run = $null
    $x = $null; $err = ''
    try { $out = $r.Ps.EndInvoke($r.H); if ($null -ne $out -and $out.Count -gt 0) { $x = $out[0] } } catch { $err = $_.Exception.Message }
    try { $r.Ps.Dispose() } catch { }
    $o.ThisRun = $true
    if ($null -eq $x) { $o.Err = $(if ($err) { $err } else { 'nema odgovora' }); $o.Detail = $o.Err }
    else {
        $errs = @($x.Errors); $got = @($x.Items).Count + $(if ($x.Raw) { 1 } else { 0 })
        $o.Added = [int](@(Add-CerFactOnline $x) | Select-Object -Last 1)
        if ($got -gt 0 -or $errs.Count -eq 0) { $o.At = [datetime]::UtcNow }
        $o.Err = $(if ($errs.Count -gt 0) { $errs -join "`n" } else { '' }); $o.Detail = $o.Err
        $o.Per = $x.Per
    }
    if ($o.Err) { if ($o.LoggedErr -ne $o.Err) { Write-AuditLog ('ZANIMLJIVOSTI: dopuna nije potpuna: ' + ($o.Err -replace "`r?`n", ' | ')); $o.LoggedErr = $o.Err } }
    elseif ($o.LoggedErr) { Write-AuditLog 'ZANIMLJIVOSTI: dopuna ponovo radi'; $o.LoggedErr = '' }
    if ($o.Manual) {
        Show-Toast $(if ($o.Added -gt 0) { "Dopunjeno: $($o.Added) novih zanimljivosti." } elseif ($o.Err) { 'Dopuna nije uspjela - pogledaj poruku u Podešavanjima.' } else { 'Nema novih zanimljivosti (sve preuzete su već tu).' }) $(if ($o.Err -and $o.Added -eq 0) { 'err' } else { 'ok' })
    }
    try { Update-PFactOnline } catch { }
})
$state.FactNetTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.FactNetTimer.Interval = [TimeSpan]::FromMinutes(30)
$state.FactNetTimer.Add_Tick({ if ($lnWin.IsVisible) { Start-CerFactOnline } })
$state.FactNetTimer.Start()
# brisanje preuzetih (Podesavanja)
function Clear-CerFactOnline {
    try { if (Test-Path -LiteralPath $CerFactOnlineFile) { Remove-Item -LiteralPath $CerFactOnlineFile -Force } } catch { return $false }
    $f = $state.Fact
    $f.Data = $null; $f.Online.At = $null; $f.Online.Added = 0; $f.Cur = $null
    Reset-CerFactOrder
    if ($f.On) { Show-CerFact 1 -NoAnim }
    return $true
}
if ($null -ne $lnFact.Card) {
    $lnFact.Card.Add_MouseEnter({ $state.Fact.Hover = $true })
    $lnFact.Card.Add_MouseLeave({ $state.Fact.Hover = $false; $state.Fact.Last = [datetime]::UtcNow })
    $lnFact.Prev.Add_Click({ Show-CerFact -1 })
    $lnFact.Next.Add_Click({ Show-CerFact 1 })
    $lnFact.Pause.Add_Click({ $state.Fact.Paused = -not $state.Fact.Paused; $state.Fact.Last = [datetime]::UtcNow; Update-CerFactView })
    $lnFact.Reveal.Add_Click({ Set-CerFactReveal })
    $lnFact.More.Add_MouseLeftButtonUp({
        $u = Get-CerFactUrl $state.Fact.Cur
        if (-not $u) { return }
        try { Start-Process $u } catch { Show-Toast ('Pregledač se ne može otvoriti: ' + $_.Exception.Message) 'err' }
    })
    $lnFact.More.Add_MouseEnter({ $lnFact.More.Opacity = 0.75 })
    $lnFact.More.Add_MouseLeave({ $lnFact.More.Opacity = 1.0 })
    if ($null -ne $lnFact.Set) { $lnFact.Set.Add_Click({ if (Open-CerModule 'Podesavanja') { Invoke-Later $pWin { try { $pWin.FindName('CardFactP').BringIntoView() } catch { } } } }) }
    if ($null -ne $lnFact.Pop) {
        $lnFact.Pop.PlacementTarget = $lnFact.Topics
        $lnFact.Topics.Add_Click({ Update-CerFactTopics; $lnFact.Pop.IsOpen = $true })
        $lnFact.All.Add_Click({ Set-CerFactOff @(); Update-CerFactTopics })
    }
    $lnFact.Card.Add_IsVisibleChanged({ Update-CerFactTimer })
    if ($null -ne $lnFact.Top) { $lnFact.Top.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Update-CerHomeTop } }) }
    $lnWin.Add_IsVisibleChanged({
        param($s, $e)
        if ($e.NewValue -eq $true -and $state.Fact.On -and $null -eq $state.Fact.Cur) { Show-CerFact 1 -NoAnim } else { Update-CerFactTimer }
        if ($e.NewValue -eq $true) { Start-CerFactOnline }
    })
}

# ---------- 3.34.3: prozor Prijava se prikaze odmah; ostali moduli se ucitavaju dok se upisuje lozinka ----------
# (klik i tipkanje dok traje ucitavanje cekaju u redu i obrade se kad se petlja poruka pokrene - dugmad su tada povezana)
try {
    Update-ThemeButtons
    $mainWin.Show()
    if ($AnyPerm) { [void]$mPwdBox.Focus() }
    Flush-UI $mainWin
    $state.StartShown = $CerStartWatch.Elapsed.TotalSeconds
} catch { }
