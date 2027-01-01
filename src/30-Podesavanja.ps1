

# =====================================================================
#  PODESAVANJA I SIFARNICI (Cer IT 3.0)
# =====================================================================
$setXaml = Get-CerText 'xaml\set.xaml'
$sifXaml = Get-CerText 'xaml\sif.xaml'

# =====================================================================
#  PODESAVANJA (config.ini: tema, server/baza, objekti za zalihe, slike, polja po zelji, sesije, e-mail)
# =====================================================================
$pWin = New-WpfWindow $setXaml
Add-Chrome $pWin
$pBtnTheme = $pWin.FindName('BtnThemeP')
$pStatus   = $pWin.FindName('StatusP')
$pFieldCodes = @('SA', 'SB', 'SC', 'SD', 'SE', 'SF', 'SG', 'SH', 'SI', 'SJ')
$pBtnTheme.Add_Click({ Switch-AppTheme; Import-Settings -ThemeOnly })


# ---------- Podaci o kompaniji (zaglavlje PDF-a i stampe) ----------
function ConvertFrom-IniMulti([string]$s) { return [regex]::Replace([string]$s, '\\(n|\\)', { param($m) if ($m.Groups[1].Value -eq 'n') { "`n" } else { '\' } }) }
function ConvertTo-IniMulti([string]$s) { return (([string]$s -replace "`r`n", "`n").Trim()).Replace('\', '\\').Replace("`n", '\n') }
$CompLogoName = 'kompanija_logo.png'
function Import-Company {
    $lg = [string]$state.IniSaved['Kompanija/Logo']
    $path = $(if ($lg) { if ([IO.Path]::IsPathRooted($lg)) { $lg } else { Join-Path $AppDir $lg } } else { '' })
    $state.Company = @{ Naziv = [string]$state.IniSaved['Kompanija/Naziv']
                        A = (ConvertFrom-IniMulti $state.IniSaved['Kompanija/ZaglavljeLijevo'])
                        B = (ConvertFrom-IniMulti $state.IniSaved['Kompanija/ZaglavljeDesno'])
                        Logo = $(if ($path -and (Test-Path -LiteralPath $path)) { $path } else { '' }) }
}
Import-Company
function ConvertTo-PngBytes([byte[]]$bytes) {
    $ms = New-Object IO.MemoryStream(, $bytes)
    $im = [System.Drawing.Image]::FromStream($ms)
    try { $out = New-Object IO.MemoryStream; $im.Save($out, [System.Drawing.Imaging.ImageFormat]::Png); return , $out.ToArray() }
    finally { $im.Dispose(); $ms.Dispose() }
}
function ConvertFrom-PrnRtf($v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    $s = [string]$v
    if ($s.TrimStart().StartsWith('{\rtf')) {
        $rtb = New-Object System.Windows.Forms.RichTextBox
        try { $rtb.Rtf = $s; $s = $rtb.Text } catch { } finally { $rtb.Dispose() }
    }
    return (($s -replace "`r`n", "`n") -replace "`r", "`n").Trim()
}

# Obican tekst -> RTF u istom fontu kao dosadasnji tekst u Pantheonu (ako je bio RTF)
function ConvertTo-PrnRtf([string]$plain, $orig) {
    $o = $(if ($orig -is [System.DBNull] -or $null -eq $orig) { '' } else { [string]$orig })
    if (-not $o.TrimStart().StartsWith('{\rtf')) { return ($plain -replace "`r?`n", "`r`n") }
    $rtb = New-Object System.Windows.Forms.RichTextBox
    try {
        $rtb.Rtf = $o
        $rtb.SelectionStart = 0; $rtb.SelectionLength = 0
        $font = $rtb.SelectionFont
        $rtb.Clear()
        $rtb.Text = ($plain -replace "`r`n", "`n")
        $rtb.SelectAll()
        if ($font) { $rtb.SelectionFont = $font }
        return $rtb.Rtf
    } finally { $rtb.Dispose() }
}
# Novi logo u istom formatu slike kao dosadasnji u Pantheonu (BMP / JPG / GIF / PNG)
function ConvertTo-OwnLogoBytes([byte[]]$png, $orig) {
    $fmt = [System.Drawing.Imaging.ImageFormat]::Png
    if ($orig -is [byte[]] -and $orig.Length -gt 4) {
        if ($orig[0] -eq 0x42 -and $orig[1] -eq 0x4D) { $fmt = [System.Drawing.Imaging.ImageFormat]::Bmp }
        elseif ($orig[0] -eq 0xFF -and $orig[1] -eq 0xD8) { $fmt = [System.Drawing.Imaging.ImageFormat]::Jpeg }
        elseif ($orig[0] -eq 0x47 -and $orig[1] -eq 0x49) { $fmt = [System.Drawing.Imaging.ImageFormat]::Gif }
    }
    $ms = New-Object IO.MemoryStream(, $png); $im = [System.Drawing.Image]::FromStream($ms)
    try {
        $out = New-Object IO.MemoryStream
        if ($fmt -eq [System.Drawing.Imaging.ImageFormat]::Png) { return , $png }
        $bmp = New-Object System.Drawing.Bitmap($im.Width, $im.Height)
        $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::White); $g.DrawImage($im, 0, 0, $im.Width, $im.Height); $g.Dispose()
        $bmp.Save($out, $fmt); $bmp.Dispose()
        return , $out.ToArray()
    } finally { $im.Dispose(); $ms.Dispose() }
}



function Import-Settings([switch]$ThemeOnly) {
    Update-PLook
    if ($ThemeOnly) { return }
    $pWin.FindName('SubTitleP').Text = "Nalog: $LoginUser    |    Licenca: $RoleName    |    config.ini: $IniFile"
    $pWin.FindName('TxtServerP').Text = $sServer.Text.Trim()
    $pWin.FindName('TxtDbP').Text = $sDb.Text.Trim()
    $pWin.FindName('TxtStockP').Text = ($StockWarehouses -join ', ')
    $pWin.FindName('TxtPicSizeP').Text = [string]$PicSize
    $pWin.FindName('TxtPicQualP').Text = [string]$PicQuality
    foreach ($c in $pFieldCodes) {
        $d = @($ArtFieldDefs | Where-Object { $_.Col -eq "acField$c" } | Select-Object -First 1)
        $pWin.FindName("TxtField$($c)P").Text = $(if ($d.Count -gt 0) { [string]$d[0].Label } else { '' })
    }
    $pWin.FindName('TxtIdleWarnP').Text = [string]$IdleWarnMin
    $pWin.FindName('TxtIdleCritP').Text = [string]$IdleStaleMin
    $pWin.FindName('TxtTopNP').Text = [string]$DefaultTopN
    # podrazumijevani primaoci: cipovi sa predlozima iz Kontakata (3.28)
    $pc = Get-PSigConn
    $contacts = $(if ($null -ne $pc) { Get-MailContacts $pc } else { New-Object System.Collections.ArrayList })
    $state.PMail = @{
        To  = (New-MailBox $pWin $pWin.FindName('TxtMailP') (Get-MailDefaults 'Operacije/EmailPrimaoci') $contacts)
        Cc  = (New-MailBox $pWin $pWin.FindName('TxtMailCcP') (Get-MailDefaults 'Operacije/EmailCc') $contacts)
        Bcc = (New-MailBox $pWin $pWin.FindName('TxtMailBccP') (Get-MailDefaults 'Operacije/EmailBcc') $contacts) }
    $pWin.FindName('AboutP').Text = "Cer IT $AppVersion  ·  CEROVO d.o.o.`nPrijavljeni nalog: $LoginUser  ·  Licenca: $RoleName`n" +
                                    "Podešavanja: $IniFile`nAudit log: $auditFile"
    Set-Msg $pStatus 'Izmjene se upisuju u config.ini klikom na Sačuvaj.' 'muted'
}

function Save-Settings {
    $num = { param($name, $min, $max, $label)
        $v = 0
        if (-not [int]::TryParse($pWin.FindName($name).Text.Trim(), [ref]$v) -or $v -lt $min -or $v -gt $max) {
            Set-Msg $pStatus "$label mora biti broj od $min do $max." 'err'; [void]$pWin.FindName($name).Focus(); return $null
        }
        return $v
    }
    $size = & $num 'TxtPicSizeP' 100 4000 'Veličina slike'; if ($null -eq $size) { return }
    $qual = & $num 'TxtPicQualP' 30 100 'JPG kvalitet'; if ($null -eq $qual) { return }
    $warn = & $num 'TxtIdleWarnP' 1 100000 'Upozorenje'; if ($null -eq $warn) { return }
    $crit = & $num 'TxtIdleCritP' 1 100000 'Kritično'; if ($null -eq $crit) { return }
    $topn = & $num 'TxtTopNP' 1 9999 'Najmanje aktivni'; if ($null -eq $topn) { return }
    $server = $pWin.FindName('TxtServerP').Text.Trim().Replace('"', '')
    $db = $pWin.FindName('TxtDbP').Text.Trim()
    if (-not $server -or -not $db) { Set-Msg $pStatus 'Upiši server i bazu.' 'err'; return }
    $wh = @($pWin.FindName('TxtStockP').Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
    if ($wh.Count -eq 0) { Set-Msg $pStatus 'Upiši bar jedan objekat za zalihe.' 'err'; return }
    $whIni = $(if (($wh -join ',') -eq ($DefaultStockWh -join ',')) { '' } else { $wh -join ', ' })
    $fields = New-Object System.Collections.ArrayList
    $defs = New-Object System.Collections.ArrayList
    foreach ($c in $pFieldCodes) {
        $lbl = $pWin.FindName("TxtField$($c)P").Text.Trim() -replace '[,=]', ' '
        if ($lbl) { [void]$fields.Add("$c=$lbl"); [void]$defs.Add(@{ Col = "acField$c"; Label = $lbl }) }
    }
    $mail = (Get-MailBoxAddrs $state.PMail.To) -join ', '
    $mailCc = (Get-MailBoxAddrs $state.PMail.Cc) -join ', '
    $mailBcc = (Get-MailBoxAddrs $state.PMail.Bcc) -join ', '
    $badMail = @((Get-ORepRecipients "$mail, $mailCc, $mailBcc").Bad)
    if ($badMail.Count -gt 0) { Set-Msg $pStatus ('E-mail: neispravne adrese - ' + ($badMail -join ', ')) 'err'; return }
    $kv = [ordered]@{
        'Operacije/SkladistaZaliha' = $whIni
        'Operacije/SlikaVelicina' = [string]$size
        'Operacije/SlikaKvalitet' = [string]$qual
        'Operacije/PoljaPoZelji' = ($fields -join ', ')
        'Operacije/EmailPrimaoci' = $mail
        'Operacije/EmailCc' = $mailCc
        'Operacije/EmailBcc' = $mailBcc
        'Sesije/NeaktivnostUpozorenjeMin' = [string]$warn
        'Sesije/NeaktivnostKriticnoMin' = [string]$crit
        'Sesije/NajmanjeAktivni' = [string]$topn
    }
    if (-not (Update-IniFile $IniFile $kv)) { Set-Msg $pStatus 'Podešavanja nisu upisana: config.ini je zaključan ili zaštićen od upisa.' 'err'; return }
    $state.IniSaved['Operacije/EmailPrimaoci'] = $mail; $state.IniSaved['Operacije/EmailCc'] = $mailCc; $state.IniSaved['Operacije/EmailBcc'] = $mailBcc
    # odmah u upotrebi (bez ponovnog pokretanja)
    $script:StockWarehouses = $wh
    try { $state.OAWh.Loaded = $false; Read-OArtWhSaved; Update-OArtWhText } catch { }       # Artikli - Zaliha iz objekata: Podrazumijevani
    $script:PicSize = $size; $script:PicQuality = $qual
    $script:IdleWarnMin = $warn; $script:IdleStaleMin = $crit; $script:DefaultTopN = $topn
    $script:ArtFieldDefs.Clear(); foreach ($d in $defs) { [void]$script:ArtFieldDefs.Add($d) }
    $sServer.Text = $server; $sDb.Text = $db
    Save-Config
    Write-AuditLog "PODESAVANJA  server $server / $db; zalihe: $($wh.Count) objekata; slika $size px / $qual; polja: $($fields -join ', ')"
    Set-Msg $pStatus 'Podešavanja su sačuvana.' 'ok'
}

$pWin.FindName('BtnOpenFirmaP').Add_Click({ [void](Open-CerModule 'Kompanija') })        # 3.70.0: jedan prozor - prelazak na stranicu Kompanija
$pWin.FindName('BtnStockDefP').Add_Click({ $pWin.FindName('TxtStockP').Text = ($DefaultStockWh -join ', ') })
# ---------- Izgled: tema, boja, font, velicina prikaza ----------
# 3.72.0: animacije i efekti - upis u config.ini [Izgled] i primjena odmah (oznake: ponovo boje svih prozora)
function Save-PFx {
    $u = [ordered]@{ 'Izgled/Animacije' = $(if ($state.AnimOn) { '' } else { '0' })
                     'Izgled/BrzinaAnimacija' = $(if ($state.AnimSpeed -lt 0.9) { 'BRZE' } elseif ($state.AnimSpeed -gt 1.1) { 'SPORIJE' } else { '' })
                     'Izgled/PodizanjeKartica' = $(if ($state.CardLift) { '' } else { '0' })
                     'Izgled/Oznake' = $(if ($state.BadgeMode -eq 'TACKA') { 'TACKA' } else { '' })
                     'Izgled/PrelazStranica' = $(if ($state.PageTrans -and $state.PageTrans -ne 'ULAZ') { $state.PageTrans } else { '' })
                     'Izgled/Kontrole' = $(if ($state.FluentWant) { 'FLUENT' } else { '' }) }
    $ch = [ordered]@{}
    foreach ($k in $u.Keys) { if ([string]$state.IniSaved[$k] -cne [string]$u[$k]) { $ch[$k] = $u[$k] } }
    if ($ch.Count -gt 0 -and (Update-IniFile $IniFile $ch)) { foreach ($k in $ch.Keys) { $state.IniSaved[$k] = $ch[$k] } }
}
# 4.0.0: napomena uz stil kontrola (stanje Fluent rjecnika)
function Update-PCtlHint {
    $t = $pWin.FindName('TxtCtlP')
    if ($null -eq $t) { return }
    $t.Text = $(if (-not $state.FluentWant) { 'Cer IT: polja, liste, dugmad i meniji u stilu Cer IT-a (kao do sada).' }
                elseif ($state.FluentErr) { 'Fluent stil se ne može učitati: ' + $state.FluentErr }
                elseif ($state.FluentCount -gt 0) { "Aktivno: $($state.FluentCount) Microsoftovih Fluent stilova (.NET 10) - polja, liste, dugmad, padajući spiskovi, kvačice, kalendar, meniji i klizači, u boji akcenta Cer IT-a. Glavna dugmad i višeredna polja dobijaju Fluent izgled poslije ponovnog pokretanja; tabele i posebna polja Cer IT-a ostaju svoji." }
                else { 'Fluent stil se učitava...' })
}
# oznake za probu (iste boje kao u tabelama Logova)
function Update-PFxDemo {
    $pn = $pWin.FindName('PnlFxBadgesP')
    if ($null -eq $pn) { return }
    $pn.Children.Clear()
    foreach ($b in @(@('Novo', '#30D158'), @('Izmjena', '#FF9F0A'), @('Brisanje', '#FF453A'))) {
        $g = New-Object System.Windows.Controls.Grid; $g.Margin = [System.Windows.Thickness]::new(0, 0, 8, 0); $g.VerticalAlignment = 'Center'
        $bg = New-Object System.Windows.Controls.Border; $bg.CornerRadius = [System.Windows.CornerRadius]::new(9); $bg.Background = New-CerBrush $b[1]
        $bg.SetResourceReference([System.Windows.UIElement]::OpacityProperty, 'BadgeFillOpacity')
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'; $sp.SetResourceReference([System.Windows.FrameworkElement]::MarginProperty, 'BadgePad')
        $el = New-Object System.Windows.Shapes.Ellipse; $el.Width = 8; $el.Height = 8; $el.Fill = New-CerBrush $b[1]; $el.Margin = [System.Windows.Thickness]::new(0, 1, 6, 0); $el.VerticalAlignment = 'Center'
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $b[0]; $tb.VerticalAlignment = 'Center'
        [void]$sp.Children.Add($el); [void]$sp.Children.Add($tb); [void]$g.Children.Add($bg); [void]$g.Children.Add($sp)
        [void]$pn.Children.Add($g)
    }
}
# 3.71.0: mjesto za vremensku prognozu (Podesavanja - Pocetna)
function Invoke-PWxApply {
    $t = $pWin.FindName('TxtWxCityP').Text.Trim()
    if (-not $t) { $t = 'Podgorica'; $pWin.FindName('TxtWxCityP').Text = $t }
    if ($t.Length -gt 80) { Show-Toast 'Naziv mjesta je predug.' 'err'; return }
    Set-CerWxConfig ([bool]$pWin.FindName('ChkWxP').IsChecked) $t
    Show-Toast "Mjesto za prognozu: $t" 'ok'
}
# ---------- 4.2.0: Da li ste znali? - podesavanja kartice ----------
function Add-PCmbItems($cmb, $pairs) { foreach ($x in $pairs) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Tag = [string]$x[0]; $it.Content = [string]$x[1]; [void]$cmb.Items.Add($it) } }
function Select-PCmb($cmb, [string]$tag) {
    $sel = @($cmb.Items | Where-Object { [string]$_.Tag -eq $tag }) | Select-Object -First 1
    if ($null -ne $sel) { $cmb.SelectedItem = $sel }
}
function Initialize-PFact {
    Add-PCmbItems $pWin.FindName('CmbFactWidthP') @(@('40', 'Uža (40 % reda)'), @('50', 'Pola reda'), @('60', 'Šira (60 % reda)'))
    Add-PCmbItems $pWin.FindName('CmbFactSizeP') @(@('90', 'Manji'), @('100', 'Normalan'), @('115', 'Veći'), @('130', 'Najveći'))
    Add-PCmbItems $pWin.FindName('CmbFactSecP') @(foreach ($x in @(10, 15, 20, 30, 45, 60, 90, 120)) { , @([string]$x, "$x sekundi") })
    Add-PCmbItems $pWin.FindName('CmbFactOrderP') @(@('NASUMICNO', 'Nasumično'), @('REDOM', 'Redom (kako su upisane)'))
    Add-PCmbItems $pWin.FindName('CmbFactAnimP') @(@('KLIZANJE', 'Klizanje'), @('PRETAPANJE', 'Pretapanje'), @('BEZ', 'Bez animacije'))
    Add-PCmbItems $pWin.FindName('CmbFactQuizP') @(@('1', 'Prvo pitanje, pa odgovor'), @('0', 'Odmah prikaži odgovor'))
    Add-PCmbItems $pWin.FindName('CmbFactRefreshP') @(@('0', 'Pri svakom pokretanju'), @('6', 'Svakih 6 sati'), @('12', 'Svakih 12 sati'), @('24', 'Jednom dnevno'), @('168', 'Jednom sedmično'), @('-1', 'Samo ručno (dugme)'))
    $pWin.FindName('ChkFactP').Add_Click({
        if ($state.PLookLoading) { return }
        Set-CerFactConfig ([bool]$this.IsChecked) ([int]$state.Fact.Sec)
        Update-PFact
        Show-Toast $(if ($this.IsChecked) { 'Kartica Da li ste znali? je uključena na Početnoj.' } else { 'Kartica Da li ste znali? je isključena.' }) 'ok'
    })
    foreach ($x in @(@('RdFactPosRedP', 'RED'), @('RdFactPosIspodP', 'ISPOD'), @('RdFactPosIznadP', 'IZNAD'), @('RdFactPosDnoP', 'DNO'))) {
        $r = $pWin.FindName($x[0]); $r.Tag = $x[1]
        $r.Add_Checked({ if ($state.PLookLoading) { return }; Set-CerFactOpt 'Mjesto' ([string]$this.Tag) })
    }
    foreach ($x in @(@('CmbFactWidthP', 'Sirina'), @('CmbFactSizeP', 'Tekst'), @('CmbFactOrderP', 'Red'), @('CmbFactAnimP', 'Prelaz'), @('CmbFactQuizP', 'Kviz'), @('CmbFactRefreshP', 'Dopuna'))) {
        $c = $pWin.FindName($x[0]); $c.Uid = $x[1]
        $c.Add_SelectionChanged({ if ($state.PLookLoading -or $null -eq $this.SelectedItem) { return }; Set-CerFactOpt ([string]$this.Uid) ([string]$this.SelectedItem.Tag); Update-PFact })
    }
    $pWin.FindName('CmbFactSecP').Add_SelectionChanged({
        if ($state.PLookLoading -or $null -eq $this.SelectedItem) { return }
        Set-CerFactConfig ([bool]$state.Fact.On) ([int]$this.SelectedItem.Tag)
    })
    foreach ($x in @(@('ChkFactAutoP', 'Auto'), @('ChkFactSeenP', 'Pamti'), @('ChkFactHoverP', 'Zastani'), @('ChkFactSrcP', 'Izvor'), @('ChkFactMoreP', 'Vise'), @('ChkFactOnlineP', 'Online'))) {
        $c = $pWin.FindName($x[0]); $c.Uid = $x[1]
        $c.Add_Click({ if ($state.PLookLoading) { return }; Set-CerFactOpt ([string]$this.Uid) $(if ($this.IsChecked) { '1' } else { '0' }); Update-PFact })
    }
    foreach ($n in @('ChkFactSrcDanP', 'ChkFactSrcZnaliP', 'ChkFactSrcZbirkaP')) {
        $pWin.FindName($n).Add_Click({
            if ($state.PLookLoading) { return }
            $l = @(); if ($pWin.FindName('ChkFactSrcDanP').IsChecked) { $l += 'WIKIDAN' }; if ($pWin.FindName('ChkFactSrcZnaliP').IsChecked) { $l += 'WIKIZNALI' }
            if ($pWin.FindName('ChkFactSrcZbirkaP').IsChecked) { $l += 'ZBIRKA' }
            Set-CerFactOpt 'Izvori' $(if ($l.Count -gt 0) { $l -join ',' } else { '-' })
            Update-PFact
        })
    }
    $pWin.FindName('BtnFactUrlP').Add_Click({ Invoke-PFactUrl })
    $pWin.FindName('TxtFactUrlP').Add_KeyDown({ param($s, $e) if ($e.Key -eq [System.Windows.Input.Key]::Enter) { $e.Handled = $true; Invoke-PFactUrl } })
    $pWin.FindName('BtnFactSeenP').Add_Click({ Clear-CerFactSeen; Reset-CerFactOrder -KeepCurrent; Show-Toast 'Viđene zanimljivosti su zaboravljene - kreće se ispočetka.' 'ok' })
    $pWin.FindName('BtnFactAllP').Add_Click({ Set-CerFactOff @(); Update-PFactTopics })
    $pWin.FindName('BtnFactRefreshP').Add_Click({
        if (-not $state.LoggedIn) { Show-Toast 'Dopuna radi poslije prijave.' 'err'; return }
        if (@(Get-CerFactSources).Count -eq 0) { Show-Toast 'Izaberi bar jedan izvor (dodatna zbirka traži https adresu).' 'err'; return }
        Start-CerFactOnline -Force
    })
    $pWin.FindName('BtnFactClearP').Add_Click({
        $n = (Get-CerFactData).OnlineCount
        if (-not (Show-Confirm $pWin 'Obrisati preuzete zanimljivosti?' "Briše se $n zanimljivosti preuzetih sa interneta (na ovom računaru). Ugrađene zanimljivosti ostaju, a preuzete se mogu ponovo dopuniti." 'Obriši preuzete' $true)) { return }
        if (Clear-CerFactOnline) { Show-Toast 'Preuzete zanimljivosti su obrisane.' 'ok' } else { Show-Toast 'Fajl sa preuzetim zanimljivostima se ne može obrisati.' 'err' }
        Update-PFact
    })
}
function Invoke-PFactUrl {
    $t = ([string]$pWin.FindName('TxtFactUrlP').Text).Trim()
    if ($t -and $t -notmatch '^https://[^\s"<>]{4,500}$') { Show-Toast 'Adresa mora počinjati sa https:// (npr. adresa sirovog fajla na GitHubu).' 'err'; return }
    Set-CerFactOpt 'Url' $t
    if ($t -and -not $pWin.FindName('ChkFactSrcZbirkaP').IsChecked) {
        $l = @(((Get-CerFactOpt 'Izvori') -split ',') | Where-Object { $_ }) + @('ZBIRKA')
        Set-CerFactOpt 'Izvori' (($l | Select-Object -Unique) -join ',')
    }
    Update-PFact
    Show-Toast $(if ($t) { 'Adresa dodatne zbirke je sačuvana.' } else { 'Dodatna zbirka je uklonjena.' }) 'ok'
}
# teme u Podesavanjima (iste kao u prozorcicu Teme na kartici)
function Update-PFactTopics {
    $pn = $pWin.FindName('PnlFactTopicsP')
    if ($null -eq $pn) { return }
    $pn.Children.Clear()
    foreach ($cb in (New-CerFactTopicBoxes { $off = @(foreach ($x in $pWin.FindName('PnlFactTopicsP').Children) { if ($x.IsChecked -ne $true) { [string]$x.Tag } }); Set-CerFactOff $off })) { [void]$pn.Children.Add($cb) }
}
# stanje dopune sa interneta
function Update-PFactOnline {
    $t = $pWin.FindName('TxtFactOnlineP')
    if ($null -eq $t) { return }
    $o = $state.Fact.Online; $d = Get-CerFactData
    $pWin.FindName('BtnFactRefreshP').IsEnabled = ($null -eq $o.Run)
    $pWin.FindName('BtnFactClearP').IsEnabled = ($d.OnlineCount -gt 0 -and $null -eq $o.Run)
    if ($null -ne $o.Run) { $t.Text = 'Dopunjavam sa interneta...'; return }
    $ci = [Globalization.CultureInfo]::InvariantCulture
    $x = "Preuzeto do sada: $($d.OnlineCount)."
    if ($null -ne $o.At) {
        $x += ' Posljednja dopuna: ' + $o.At.ToLocalTime().ToString('d.M.yyyy. HH:mm', $ci) + $(if ($o.ThisRun) { ", novih: $($o.Added)" } else { '' }) + '.'
        $h = [int](Get-CerFactOpt 'Dopuna')
        if ((Test-CerFactOpt 'Online') -and $h -gt 0) { $x += ' Sljedeća: ' + $o.At.AddHours($h).ToLocalTime().ToString('d.M.yyyy. HH:mm', $ci) + '.' }
    }
    if (-not (Test-CerFactOpt 'Online')) { $x += ' Automatska dopuna je isključena (dugme Dopuni sada radi i tada).' }
    elseif (-not $state.LoggedIn) { $x += ' Dopuna počinje poslije prijave.' }
    if ($o.Err) { $e = [string]$o.Err; if ($e.Length -gt 400) { $e = $e.Substring(0, 400) + '...' }; $x += "`nNije uspjelo: $e" }
    $t.Text = $x
    # 4.3.0: koliko zauzimaju fajlovi
    $fz = $pWin.FindName('TxtFactSizeP')
    if ($null -ne $fz) {
        $sz = Get-CerFactSizes
        $fz.Text = "Zauzeće: preuzete $(Format-CerFactSize $sz.Online) (najviše $($CerFactOnlineMax.ToString('N0', [Globalization.CultureInfo]::GetCultureInfo('de-DE'))) zanimljivosti - najstarije se same brišu), viđene $(Format-CerFactSize $sz.Seen); ugrađene $(Format-CerFactSize $sz.BuiltIn) su dio aplikacije. Fajlovi su u %LOCALAPPDATA%\CerIT."
    }
}
function Update-PFact {
    $f = $state.Fact
    $state.PLookLoading = $true
    try {
        $pWin.FindName('ChkFactP').IsChecked = [bool]$f.On
        $pWin.FindName('PnlFactOptsP').IsEnabled = [bool]$f.On
        $pos = Get-CerFactOpt 'Mjesto'
        foreach ($x in @(@('RdFactPosRedP', 'RED'), @('RdFactPosIspodP', 'ISPOD'), @('RdFactPosIznadP', 'IZNAD'), @('RdFactPosDnoP', 'DNO'))) { $pWin.FindName($x[0]).IsChecked = ($pos -eq $x[1]) }
        Select-PCmb $pWin.FindName('CmbFactWidthP') (Get-CerFactOpt 'Sirina')
        $pWin.FindName('CmbFactWidthP').IsEnabled = ($pos -eq 'RED')
        Select-PCmb $pWin.FindName('CmbFactSizeP') (Get-CerFactOpt 'Tekst')
        $cfs = $pWin.FindName('CmbFactSecP')
        if (-not @($cfs.Items | Where-Object { [int]$_.Tag -eq [int]$f.Sec })) { Add-PCmbItems $cfs @(, @([string]$f.Sec, "$([int]$f.Sec) sekundi")) }
        Select-PCmb $cfs ([string][int]$f.Sec)
        $auto = Test-CerFactOpt 'Auto'
        $pWin.FindName('ChkFactAutoP').IsChecked = $auto; $cfs.IsEnabled = $auto; $pWin.FindName('ChkFactHoverP').IsEnabled = $auto
        Select-PCmb $pWin.FindName('CmbFactOrderP') (Get-CerFactOpt 'Red')
        Select-PCmb $pWin.FindName('CmbFactAnimP') (Get-CerFactOpt 'Prelaz')
        Select-PCmb $pWin.FindName('CmbFactQuizP') (Get-CerFactOpt 'Kviz')
        Select-PCmb $pWin.FindName('CmbFactRefreshP') (Get-CerFactOpt 'Dopuna')
        $pWin.FindName('ChkFactSeenP').IsChecked = (Test-CerFactOpt 'Pamti')
        $pWin.FindName('ChkFactHoverP').IsChecked = (Test-CerFactOpt 'Zastani')
        $pWin.FindName('ChkFactSrcP').IsChecked = (Test-CerFactOpt 'Izvor')
        $pWin.FindName('ChkFactMoreP').IsChecked = (Test-CerFactOpt 'Vise')
        $pWin.FindName('ChkFactOnlineP').IsChecked = (Test-CerFactOpt 'Online')
        $src = @(((Get-CerFactOpt 'Izvori') -split ',') | Where-Object { $_ })
        $pWin.FindName('ChkFactSrcDanP').IsChecked = ($src -contains 'WIKIDAN')
        $pWin.FindName('ChkFactSrcZnaliP').IsChecked = ($src -contains 'WIKIZNALI')
        $pWin.FindName('ChkFactSrcZbirkaP').IsChecked = ($src -contains 'ZBIRKA')
        $tu = $pWin.FindName('TxtFactUrlP'); if (-not $tu.IsKeyboardFocusWithin) { $tu.Text = Get-CerFactOpt 'Url' }
        $d = Get-CerFactData
        $fOff = @($d.Cats.Keys | Where-Object { $f.Off -contains $_ }).Count
        $pWin.FindName('TxtFactInfoP').Text = $(if ($d.Items.Count -eq 0) { 'Zanimljivosti se ne mogu učitati' + $(if ($f.Err) { ': ' + $f.Err } else { '.' }) } else {
            "Ugrađeno: $($d.BuiltIn) zanimljivosti (nauka, astronomija, priroda, istorija, film, muzika, umjetnost, književnost, strip, sport, automobilizam, tehnologija, Crna Gora i region...), preuzeto sa interneta: $($d.OnlineCount)" +
            $(if ($fOff -gt 0) { ", isključeno tema: $fOff" } else { '' }) + '. Ugrađeni tekstovi su napisani za Cer IT po provjerenim izvorima (NASA, National Geographic, Smithsonian, Guinness, UNESCO...); uz svaku zanimljivost je izvor i veza za više.' })
    } finally { $state.PLookLoading = $false }
    Update-PFactTopics
    Update-PFactOnline
}
# 4.2.0: svoja boja vrha prozora (#RRGGBB) iz polja
function Invoke-PBarHex {
    $t = ([string]$pWin.FindName('TxtBarHexP').Text).Trim()
    if ($t -match '^[0-9A-Fa-f]{6}$') { $t = '#' + $t }
    if ($t -notmatch '^#[0-9A-Fa-f]{6}$') { Show-Toast 'Boja treba da bude u obliku #RRGGBB (npr. #1F6FEB).' 'err'; return }
    Set-AppBar $t $null $null; Update-PLook
}
function Initialize-PLook {
    $pb = $pWin.FindName('PnlBaseP'); $pa = $pWin.FindName('PnlAccentP'); $pp = $pWin.FindName('PnlPresetP')
    $pb.Children.Clear(); $pa.Children.Clear(); $pp.Children.Clear()
    $mk = { param($hex) [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($hex)) }
    # gotove kombinacije (3.33.0): mala slika prozora u bojama osnove (pozadina, kartica, tekst) sa trakom u boji akcenta
    foreach ($k in $ThemePresets.Keys) {
        $ps = $ThemePresets[$k]; $b = $ThemeBases[$ps.Base]; $a = $ThemeAccents[$ps.Accent]
        if ($null -eq $b -or $null -eq $a) { continue }
        $btn = New-Object System.Windows.Controls.Button
        $btn.Margin = New-Object System.Windows.Thickness(0, 0, 10, 8); $btn.Padding = New-Object System.Windows.Thickness(8); $btn.Tag = $k
        $btn.ToolTip = "Tema $($b.Label), boja $($a.Label)"
        $sp = New-Object System.Windows.Controls.StackPanel
        $sw = New-Object System.Windows.Controls.Border
        $sw.Width = 116; $sw.Height = 58; $sw.CornerRadius = New-Object System.Windows.CornerRadius(6); $sw.Background = (& $mk $b.P.BgBrush)
        $sw.BorderThickness = New-Object System.Windows.Thickness(2); $sw.BorderBrush = (& $mk $b.P.CardStrokeBrush)
        $g = New-Object System.Windows.Controls.Grid
        $bar = New-Object System.Windows.Controls.Border
        $bar.Height = 4; $bar.VerticalAlignment = 'Top'; $bar.CornerRadius = New-Object System.Windows.CornerRadius(4, 4, 0, 0); $bar.Background = (& $mk $a.A)
        $card = New-Object System.Windows.Controls.Border
        $card.Margin = New-Object System.Windows.Thickness(10, 12, 10, 8); $card.CornerRadius = New-Object System.Windows.CornerRadius(4); $card.Background = (& $mk $b.P.CardBrush)
        $st = New-Object System.Windows.Controls.StackPanel; $st.Margin = New-Object System.Windows.Thickness(6, 6, 6, 0)
        $ln = New-Object System.Windows.Controls.Border
        $ln.Height = 4; $ln.Width = 38; $ln.HorizontalAlignment = 'Left'; $ln.CornerRadius = New-Object System.Windows.CornerRadius(2); $ln.Background = (& $mk $b.P.TextBrush)
        $ac = New-Object System.Windows.Controls.Border
        $ac.Height = 8; $ac.Width = 26; $ac.HorizontalAlignment = 'Left'; $ac.Margin = New-Object System.Windows.Thickness(0, 5, 0, 0)
        $ac.CornerRadius = New-Object System.Windows.CornerRadius(3); $ac.Background = (& $mk $a.A)
        [void]$st.Children.Add($ln); [void]$st.Children.Add($ac)
        $card.Child = $st
        [void]$g.Children.Add($card); [void]$g.Children.Add($bar)
        $sw.Child = $g
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $ps.Label; $tb.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0); $tb.HorizontalAlignment = 'Center'
        [void]$sp.Children.Add($sw); [void]$sp.Children.Add($tb)
        $btn.Content = $sp
        $btn.Add_Click({ param($s, $e) $x = $ThemePresets[[string]$s.Tag]; Set-AppLook $x.Base $x.Accent '' 0; Update-PLook })
        [void]$pp.Children.Add($btn)
    }
    foreach ($k in $ThemeBases.Keys) {
        $b = $ThemeBases[$k]
        $btn = New-Object System.Windows.Controls.Button
        $btn.Margin = New-Object System.Windows.Thickness(0, 0, 10, 8); $btn.Padding = New-Object System.Windows.Thickness(8); $btn.Tag = $k
        $sp = New-Object System.Windows.Controls.StackPanel
        $sw = New-Object System.Windows.Controls.Border
        $sw.Width = 116; $sw.Height = 58; $sw.CornerRadius = New-Object System.Windows.CornerRadius(6); $sw.Background = (& $mk $b.P.BgBrush)
        $sw.BorderThickness = New-Object System.Windows.Thickness(2); $sw.BorderBrush = (& $mk $b.P.CardStrokeBrush)
        $card = New-Object System.Windows.Controls.Border
        $card.Margin = New-Object System.Windows.Thickness(10, 10, 10, 10); $card.CornerRadius = New-Object System.Windows.CornerRadius(4); $card.Background = (& $mk $b.P.CardBrush)
        $ln = New-Object System.Windows.Controls.Border
        $ln.Height = 4; $ln.Width = 40; $ln.HorizontalAlignment = 'Left'; $ln.VerticalAlignment = 'Top'; $ln.Margin = New-Object System.Windows.Thickness(6)
        $ln.CornerRadius = New-Object System.Windows.CornerRadius(2); $ln.Background = (& $mk $b.P.TextBrush)
        $card.Child = $ln; $sw.Child = $card
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $b.Label; $tb.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0); $tb.HorizontalAlignment = 'Center'
        [void]$sp.Children.Add($sw); [void]$sp.Children.Add($tb)
        $btn.Content = $sp
        $btn.Add_Click({ param($s, $e) Set-AppLook ([string]$s.Tag) '' '' 0; Update-PLook })
        [void]$pb.Children.Add($btn)
    }
    foreach ($k in $ThemeAccents.Keys) {
        $a = $ThemeAccents[$k]
        $btn = New-Object System.Windows.Controls.Button
        $btn.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8); $btn.Padding = New-Object System.Windows.Thickness(10, 6, 12, 6); $btn.Tag = $k
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
        $el = New-Object System.Windows.Shapes.Ellipse
        $el.Width = 18; $el.Height = 18; $el.Fill = (& $mk $a.A); $el.StrokeThickness = 3; $el.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
        $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $a.Label; $tb.VerticalAlignment = 'Center'
        [void]$sp.Children.Add($el); [void]$sp.Children.Add($tb)
        $btn.Content = $sp
        $btn.Add_Click({ param($s, $e) Set-AppLook '' ([string]$s.Tag) '' 0; Update-PLook })
        [void]$pa.Children.Add($btn)
    }
    # 4.2.0: vrh prozora - Kao tema, Boja akcenta i boje sa spiska ($CerBarColors); traka-primjer u boji
    $pbar = $pWin.FindName('PnlBarP')
    if ($null -ne $pbar) {
        $pbar.Children.Clear()
        $bl = [ordered]@{ '' = 'Kao tema'; 'AKCENT' = 'Boja akcenta' }
        foreach ($k in $CerBarColors.Keys) { $bl[$k] = $CerBarColors[$k] }
        foreach ($k in $bl.Keys) {
            $btn = New-Object System.Windows.Controls.Button
            $btn.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8); $btn.Padding = New-Object System.Windows.Thickness(8, 6, 12, 6); $btn.Tag = [string]$k
            $btn.ToolTip = $(if ($k -eq '') { 'Traka u boji izabrane teme' } elseif ($k -eq 'AKCENT') { 'Traka u izabranoj boji (akcentu)' } else { "Traka u boji $k" })
            $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
            $sw = New-Object System.Windows.Controls.Border
            $sw.Width = 30; $sw.Height = 18; $sw.CornerRadius = New-Object System.Windows.CornerRadius(4); $sw.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
            $sw.BorderThickness = New-Object System.Windows.Thickness(2)
            if ($k -ne '' -and $k -ne 'AKCENT') { $sw.Background = (& $mk $k) }
            $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $bl[$k]; $tb.VerticalAlignment = 'Center'
            [void]$sp.Children.Add($sw); [void]$sp.Children.Add($tb)
            $btn.Content = $sp
            $btn.Add_Click({ param($s, $e) Set-AppBar ([string]$s.Tag) $null $null; Update-PLook })
            [void]$pbar.Children.Add($btn)
        }
        # nijansa: primjena kad se klizac zaustavi (svi prozori se ponovo oboje)
        $state.PBarTimer = New-Object System.Windows.Threading.DispatcherTimer
        $state.PBarTimer.Interval = [TimeSpan]::FromMilliseconds(260)
        $state.PBarTimer.Add_Tick({ $state.PBarTimer.Stop(); Set-AppBar $null ([int]$pWin.FindName('SldBarP').Value) $null; Update-PLook })
        $pWin.FindName('SldBarP').Add_ValueChanged({
            $pWin.FindName('TxtBarShadeP').Text = ('{0} %' -f [int]$this.Value)
            if ($state.PLookLoading -or $state.LookSync) { return }
            $state.PBarTimer.Stop(); $state.PBarTimer.Start()
        })
        $pWin.FindName('ChkBarGradP').Add_Click({ if ($state.PLookLoading) { return }; Set-AppBar $null $null ([bool]$this.IsChecked); Update-PLook })
        $pWin.FindName('ChkBarRailP').Add_Click({ if ($state.PLookLoading) { return }; Set-AppBar $null $null $null ([bool]$this.IsChecked); Update-PLook })
        $pWin.FindName('BtnBarHexP').Add_Click({ Invoke-PBarHex })
        $pWin.FindName('TxtBarHexP').Add_KeyDown({ param($s, $e) if ($e.Key -eq [System.Windows.Input.Key]::Enter) { $e.Handled = $true; Invoke-PBarHex } })
    }
    $cf = $pWin.FindName('CmbFontP'); $cz = $pWin.FindName('CmbZoomP')
    $cf.Items.Clear(); $cz.Items.Clear()
    $installed = @{}
    foreach ($ff in [System.Windows.Media.Fonts]::SystemFontFamilies) { $installed[$ff.Source] = $true }
    foreach ($k in $ThemeFonts.Keys) {
        $first = ($k -split ',')[0].Trim()
        if ($k -ne 'Segoe UI Variable Text, Segoe UI' -and $k -ne 'macOS' -and -not $installed.ContainsKey($first)) { continue }      # samo instalirani fontovi
        $it = New-Object System.Windows.Controls.ComboBoxItem
        $it.Content = $ThemeFonts[$k]; $it.Tag = $k
        try { $it.FontFamily = Get-AppFontFamily $k } catch { }
        [void]$cf.Items.Add($it)
    }
    foreach ($z in $ThemeZooms) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = "$z %"; $it.Tag = $z; [void]$cz.Items.Add($it) }
    $cf.Add_SelectionChanged({ if ($state.LookSync) { return }; $it = $pWin.FindName('CmbFontP').SelectedItem; if ($it) { Set-AppLook '' '' ([string]$it.Tag) 0 } })
    $cz.Add_SelectionChanged({ if ($state.LookSync) { return }; $it = $pWin.FindName('CmbZoomP').SelectedItem; if ($it) { Set-AppLook '' '' '' ([int]$it.Tag) } })
    # stil prozora (3.34.0): macOS / Windows - upis u config.ini, vazi od sljedeceg pokretanja
    foreach ($rn in @('RdStyleMacP', 'RdStyleWinP')) {
        $pWin.FindName($rn).Add_Checked({
            if ($state.LookSync) { return }
            Set-AppStyle $(if ([string]$this.Name -eq 'RdStyleWinP') { 'Windows' } else { 'macOS' })
            Update-PLook
        })
    }
    # efekat stakla i logotip
    foreach ($rn in @('RdGlassOffP', 'RdGlassMicaP', 'RdGlassAkrilP')) {
        $pWin.FindName($rn).Add_Checked({
            if ($state.LookSync) { return }
            $m = @{ RdGlassOffP = ''; RdGlassMicaP = 'Mica'; RdGlassAkrilP = 'Akril' }[[string]$this.Name]
            Set-AppGlass $m
            Update-PLook
        })
    }
    # velicina prozora modula
    # 3.72.0: animacije i efekti
    $cs = $pWin.FindName('CmbAnimSpeedP')
    foreach ($x in @(@('Brze', 0.6), @('Normalne', 1.0), @('Sporije', 1.6))) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $x[0]; $it.Tag = [double]$x[1]; [void]$cs.Items.Add($it) }
    $cs.Add_SelectionChanged({ if ($state.PLookLoading -or $null -eq $this.SelectedItem) { return }; $state.AnimSpeed = [double]$this.SelectedItem.Tag; Save-PFx })
    $ct = $pWin.FindName('CmbTransP')
    foreach ($x in @(@('ULAZ', 'Ulaz odozdo (Windows 11)'), @('KLIZANJE', 'Klizanje s desna'), @('UVECANJE', 'Iz dubine (uvećanje)'), @('PRETAPANJE', 'Pretapanje'), @('BEZ', 'Bez prelaza'))) {
        $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $x[1]; $it.Tag = $x[0]; [void]$ct.Items.Add($it)
    }
    $ct.Add_SelectionChanged({
        if ($state.PLookLoading -or $null -eq $this.SelectedItem) { return }
        $state.PageTrans = [string]$this.SelectedItem.Tag; Save-PFx
        Invoke-CerTransition $pWin.FindName('BrdFxDemoP')                    # pokazi prelaz na polju Probaj
    })
    $pWin.FindName('ChkAnimP').Add_Click({
        if ($state.PLookLoading) { return }
        $state.AnimOn = ($this.IsChecked -eq $true); Save-PFx; Update-PLook
        foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w) { try { Set-WindowTheme $w } catch { } } }    # padajuci spiskovi
    })
    # 4.0.0: stil kontrola - Cer IT / Windows 11 Fluent (vazi odmah, za sve prozore)
    foreach ($rn in @('RdCtlCerP', 'RdCtlFluentP')) {
        $pWin.FindName($rn).Add_Checked({
            if ($state.PLookLoading) { return }
            $state.FluentWant = ($this.Name -eq 'RdCtlFluentP')
            Save-PFx
            Update-CerFluent
            Update-PCtlHint
            Write-AuditLog ('IZGLED  stil kontrola: ' + $(if ($state.FluentWant) { 'Windows 11 Fluent' } else { 'Cer IT' }))
        })
    }
    $pWin.FindName('ChkLiftP').Add_Click({ if ($state.PLookLoading) { return }; $state.CardLift = ($this.IsChecked -eq $true); Save-PFx })
    foreach ($rn in @('RdBadgePillP', 'RdBadgeDotP')) {
        $pWin.FindName($rn).Add_Checked({
            if ($state.PLookLoading) { return }
            $state.BadgeMode = $(if ($this.Name -eq 'RdBadgeDotP') { 'TACKA' } else { 'BEDZ' })
            Save-PFx
            foreach ($w in @($mainWin, $lnWin, $sWin, $wWin, $oWin, $kWin, $pWin, $fWin, $prWin, $ktWin, $ntWin)) { if ($null -ne $w) { try { Set-WindowTheme $w } catch { } } }
        })
    }
    Update-PFxDemo
    # 3.72.0: izgled tabela (Excel i PDF)
    $th = $pWin.FindName('TblHostP')
    if ($null -ne $th -and $null -eq $state.PTblPick) {
        $state.PTblPick = New-CerTblPicker $th { Save-CerTblPref $state.PTblPick } -Preview
        Set-CerTblPick $state.PTblPick $TblLook
    }
    $pWin.FindName('ChkWxP').Add_Click({
        if ($state.PLookLoading) { return }
        Set-CerWxConfig ([bool]$this.IsChecked) $pWin.FindName('TxtWxCityP').Text
        Show-Toast $(if ($this.IsChecked) { 'Vremenska prognoza je uključena na Početnoj.' } else { 'Vremenska prognoza je isključena.' }) 'ok'
    })
    $pWin.FindName('BtnWxCityP').Add_Click({ Invoke-PWxApply })
    $pWin.FindName('TxtWxCityP').Add_KeyDown({ param($s, $e) if ($e.Key -eq [System.Windows.Input.Key]::Return) { Invoke-PWxApply; $e.Handled = $true } })
    # 4.1.0 / 4.2.0: Da li ste znali? - sva podesavanja kartice (Initialize-PFact)
    Initialize-PFact
    $pWin.FindName('ChkOneWinP').Add_Click({
        if ($state.PLookLoading) { return }
        $v = $(if ($this.IsChecked) { '1' } else { '0' })
        if (Update-IniFile $IniFile ([ordered]@{ 'Izgled/JedanProzor' = $v })) {
            $state.IniSaved['Izgled/JedanProzor'] = $v
            Show-Toast $(if ($v -eq '1') { 'Jedan prozor se uključuje poslije ponovnog pokretanja Cer IT-a.' } else { 'Poslije ponovnog pokretanja svaki modul ima svoj prozor.' }) 'ok'
        }
    })
    foreach ($rn in @('RdWinCompactP', 'RdWinStdP', 'RdWinLargeP', 'RdWinMaxP')) {
        $pWin.FindName($rn).Add_Checked({
            if ($state.LookSync) { return }
            Set-WinSizeMode (@{ RdWinCompactP = 'Kompaktno'; RdWinStdP = 'Standardno'; RdWinLargeP = 'Veliko'; RdWinMaxP = 'Maksimalno' }[[string]$this.Name])
            if ($pWin.IsVisible) { Set-ToolWindowSize (Get-CerTopWin $pWin) }  # 3.70.0: jedan prozor - vazi odmah (ostale stranice preuzimaju)
            Update-PLook
        })
    }
    $pWin.FindName('BtnLogoP').Add_Click({ Select-PLogo })
    $pWin.FindName('BtnLogoResetP').Add_Click({ [void](Set-AppLogo ''); Update-PLook; Set-Msg $pStatus 'Vraćen je znak Cer IT.' 'ok' })
    Update-PLook
}
# Logotip iz slike: smanji na najvise 256 px (providnost ostaje), sacuvaj kao PNG u %APPDATA%\CerIT\logo.png i primijeni
function Select-PLogo {
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slika (*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico)|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico'
    $ofd.Title = 'Logotip aplikacije'
    if (-not $ofd.ShowDialog($pWin)) { return }
    try {
        $fs = [IO.File]::OpenRead($ofd.FileName)
        try {
            $dec = [System.Windows.Media.Imaging.BitmapDecoder]::Create($fs, [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat, [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
            $fr = $dec.Frames | Sort-Object { $_.PixelWidth } -Descending | Select-Object -First 1     # .ico: najveca slika
        } finally { $fs.Dispose() }
        $src = [System.Windows.Media.Imaging.BitmapSource]$fr
        $mx = [Math]::Max($src.PixelWidth, $src.PixelHeight)
        if ($mx -gt 256) { $k = 256.0 / $mx; $src = [System.Windows.Media.Imaging.TransformedBitmap]::new($src, [System.Windows.Media.ScaleTransform]::new($k, $k)) }
        $enc = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($src))
        if (-not (Test-Path -LiteralPath $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
        $dst = Join-Path $cfgDir 'logo.png'
        $out = [IO.File]::Create($dst)
        try { $enc.Save($out) } finally { $out.Dispose() }
    } catch { Set-Msg $pStatus ('Slika se ne može učitati: ' + $_.Exception.Message) 'err'; return }
    if (Set-AppLogo $dst) {
        Update-PLook
        Set-Msg $pStatus "Logotip je postavljen ($([IO.Path]::GetFileName($ofd.FileName))). Sačuvan je u $dst." 'ok'
    } else { Set-Msg $pStatus 'Slika se ne može prikazati kao logotip.' 'err' }
}
# Oznaka izabrane teme / boje i izbor fonta / velicine prema trenutnom stanju
function Update-PLook {
    # 3.34.3: kartica Izgled (spisak instaliranih fontova, dugmad tema i boja) se pravi tek kad se Podesavanja prvi put
    # otvore, a ne pri pokretanju aplikacije (brze pokretanje). Initialize-PLook na kraju sam pozove Update-PLook.
    if (-not $state.PLookInit) { $state.PLookInit = $true; Initialize-PLook; return }
    $state.LookSync = $true
    try {
        foreach ($btn in $pWin.FindName('PnlPresetP').Children) {
            $x = $ThemePresets[[string]$btn.Tag]
            $sel = ($x.Base -eq $state.Theme -and $x.Accent -eq $state.Accent)
            $sw = $btn.Content.Children[0]
            if ($sel) { $sw.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'AccentBrush') }
            else { $sw.BorderBrush = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($ThemeBases[$x.Base].P.CardStrokeBrush)) }
            $btn.Content.Children[1].FontWeight = $(if ($sel) { [System.Windows.FontWeights]::SemiBold } else { [System.Windows.FontWeights]::Normal })
        }
        foreach ($btn in $pWin.FindName('PnlBaseP').Children) {
            $sel = ([string]$btn.Tag -eq $state.Theme)
            $sw = $btn.Content.Children[0]
            if ($sel) { $sw.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'AccentBrush') }
            else { $sw.BorderBrush = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($ThemeBases[[string]$btn.Tag].P.CardStrokeBrush)) }
            $btn.Content.Children[1].FontWeight = $(if ($sel) { [System.Windows.FontWeights]::SemiBold } else { [System.Windows.FontWeights]::Normal })
        }
        foreach ($btn in $pWin.FindName('PnlAccentP').Children) {
            $sel = ([string]$btn.Tag -eq $state.Accent)
            $el = $btn.Content.Children[0]
            if ($sel) { $el.SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'TextBrush') } else { $el.Stroke = $null }
            $btn.Content.Children[1].FontWeight = $(if ($sel) { [System.Windows.FontWeights]::SemiBold } else { [System.Windows.FontWeights]::Normal })
        }
        # 4.2.0: vrh prozora
        $pbar = $pWin.FindName('PnlBarP')
        if ($null -ne $pbar) {
            $bc = [string]$state.BarColor
            $a0 = $ThemeAccents[$state.Accent]; if ($null -eq $a0) { $a0 = $ThemeAccents['Cerovo'] }
            $b0 = $ThemeBases[$state.Theme]; if ($null -eq $b0) { $b0 = $ThemeBases['Tamna'] }
            foreach ($btn in $pbar.Children) {
                $k = [string]$btn.Tag; $sel = ($k -eq $bc)
                $sw = $btn.Content.Children[0]
                if ($k -eq '') { $sw.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($b0.P.AppBarBrush)) }
                elseif ($k -eq 'AKCENT') { $sw.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($a0.A)) }
                if ($sel) { $sw.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'AccentBrush') }
                else { $sw.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush') }
                $btn.Content.Children[1].FontWeight = $(if ($sel) { [System.Windows.FontWeights]::SemiBold } else { [System.Windows.FontWeights]::Normal })
            }
            $state.PLookLoading = $true
            try {
                $sl = $pWin.FindName('SldBarP'); $sl.Value = [double][int]$state.BarShade; $sl.IsEnabled = [bool]$bc
                $pWin.FindName('TxtBarShadeP').Text = ('{0} %' -f [int]$state.BarShade)
                $cg = $pWin.FindName('ChkBarGradP'); $cg.IsChecked = [bool]$state.BarGrad; $cg.IsEnabled = [bool]$bc
                $cr = $pWin.FindName('ChkBarRailP'); $cr.IsChecked = [bool]$state.BarRail; $cr.IsEnabled = [bool]$bc
                $th = $pWin.FindName('TxtBarHexP'); if (-not $th.IsKeyboardFocusWithin) { $th.Text = $(if ($bc -match '^#') { $bc } else { '' }) }
                $custom = ($bc -match '^#' -and -not $CerBarColors.Contains($bc))
                $pWin.FindName('TxtBarP').Text = $(if (-not $bc) { 'Traka je u boji teme. Izaberi boju da vrh prozora (naslov, pretraga, dugmad) ima svoju boju; tekst i ikonice u traci same dobijaju čitljivu boju.' }
                    else { 'Nijansa određuje koliko izabrane boje (manje = bliže boji teme). Tekst i ikonice u traci su svijetli na tamnoj, a tamni na svijetloj traci.' + $(if ($custom) { " Svoja boja: $bc." } else { '' }) + ' Prozori koji su već otvoreni (artikal, dokument...) dobijaju boju kad se ponovo otvore.' })
            } finally { $state.PLookLoading = $false }
        }
        $cf = $pWin.FindName('CmbFontP')
        $cf.SelectedItem = @($cf.Items | Where-Object { [string]$_.Tag -eq $state.FontName }) | Select-Object -First 1
        $cz = $pWin.FindName('CmbZoomP')
        $cz.SelectedItem = @($cz.Items | Where-Object { [int]$_.Tag -eq [int]$state.Zoom }) | Select-Object -First 1
        # 3.72.0: animacije i efekti
        $state.PLookLoading = $true
        try {
            $pWin.FindName('ChkAnimP').IsChecked = [bool]$state.AnimOn
            $cs = $pWin.FindName('CmbAnimSpeedP'); $cs.SelectedItem = @($cs.Items | Where-Object { [Math]::Abs([double]$_.Tag - [double]$state.AnimSpeed) -lt 0.01 }) | Select-Object -First 1
            $cs.IsEnabled = [bool]$state.AnimOn
            $ct = $pWin.FindName('CmbTransP'); $ct.SelectedItem = @($ct.Items | Where-Object { [string]$_.Tag -eq [string]$state.PageTrans }) | Select-Object -First 1; $ct.IsEnabled = [bool]$state.AnimOn
            $pWin.FindName('ChkLiftP').IsChecked = [bool]$state.CardLift
            $pWin.FindName('RdBadgePillP').IsChecked = ($state.BadgeMode -ne 'TACKA'); $pWin.FindName('RdBadgeDotP').IsChecked = ($state.BadgeMode -eq 'TACKA')
            $pWin.FindName('RdCtlCerP').IsChecked = (-not $state.FluentWant); $pWin.FindName('RdCtlFluentP').IsChecked = [bool]$state.FluentWant     # 4.0.0
            Update-PCtlHint
            $sysAnim = $true; try { $sysAnim = [bool][System.Windows.SystemParameters]::ClientAreaAnimation } catch { }
            $pWin.FindName('TxtAnimP').Text = $(if (-not $sysAnim) { 'Windows ima isključene animacije (Postavke - Pristupačnost - Vizuelni efekti), pa ih ni Cer IT ne prikazuje.' } else { 'Važi odmah. Oznake (bedževi) su u tabelama Operacija (vrsta dokumenta, akcije) i Logova.' })
        } finally { $state.PLookLoading = $false }
        # 3.72.0: izgled tabela - izbor iz prozora za mejl / izvoz
        if ($null -ne $state.PTblPick -and -not $state.PTblPick.Busy) { Set-CerTblPick $state.PTblPick $TblLook }
        # 3.71.0: Pocetna - vremenska prognoza
        $state.PLookLoading = $true
        try { $pWin.FindName('ChkWxP').IsChecked = [bool]$state.Wx.On; $tc = $pWin.FindName('TxtWxCityP'); if (-not $tc.IsKeyboardFocusWithin) { $tc.Text = [string]$state.Wx.City } } finally { $state.PLookLoading = $false }
        # 4.1.0 / 4.2.0: Da li ste znali?
        Update-PFact
        # 3.71.0: jedan prozor (vazi poslije ponovnog pokretanja)
        $ov = [string]$state.IniSaved['Izgled/JedanProzor']
        $state.PLookLoading = $true
        try { $pWin.FindName('ChkOneWinP').IsChecked = ($ov -ne '0') } finally { $state.PLookLoading = $false }
        # velicina prozora modula
        $wm = Get-WinSizeMode
        $pWin.FindName('RdWinCompactP').IsChecked = ($wm -eq 'Kompaktno'); $pWin.FindName('RdWinStdP').IsChecked = ($wm -eq 'Standardno')
        $pWin.FindName('RdWinLargeP').IsChecked = ($wm -eq 'Veliko'); $pWin.FindName('RdWinMaxP').IsChecked = ($wm -eq 'Maksimalno')
        $pWin.FindName('TxtWinP').Text = $(switch ($wm) {
            'Kompaktno'  { 'Manji prozor (oko 80% osnovne veličine) - više mjesta za druge programe.' }
            'Veliko'     { 'Prozor zauzima skoro cijeli ekran (94%), centriran - više redova u tabelama.' }
            'Maksimalno' { 'Prozor je preko cijelog ekrana.' }
            default      { 'Osnovna veličina prozora (na manjem ekranu se smanji da stane).' }
        }) + ' Cer IT je jedan prozor: izbor važi odmah i za sve stranice; ručno promijenjena veličina se pamti dok ne promijeniš ovaj izbor.'
        # stil prozora
        $sv = [string]$state.IniSaved['Izgled/Stil']; if (-not $sv) { $sv = $state.WinStyle }
        $pWin.FindName('RdStyleMacP').IsChecked = ($sv -ne 'Windows'); $pWin.FindName('RdStyleWinP').IsChecked = ($sv -eq 'Windows')
        $pWin.FindName('TxtStyleP').Text = $(
            if ($sv -ne $state.WinStyle) { 'Izbor je sačuvan - novi stil prozora se primjenjuje pri sljedećem pokretanju aplikacije.' }
            elseif ($sv -eq 'Windows') { 'Klasična naslovna traka Windowsa (dugmad za umanjenje, uvećanje i zatvaranje desno).' }
            else { 'Dugmad prozora su uz gornju desnu ivicu; prozor se pomjera povlačenjem trake.' })
        # efekat stakla
        $ok = (Test-GlassSupported) -and $state.WinStyle -ne 'macOS'      # macOS stil: pune boje (staklo samo uz Windows naslovnu traku)
        $pWin.FindName('RdGlassOffP').IsChecked = (-not $state.Glass)
        $pWin.FindName('RdGlassMicaP').IsChecked = ($state.Glass -eq 'Mica')
        $pWin.FindName('RdGlassAkrilP').IsChecked = ($state.Glass -eq 'Akril')
        foreach ($rn in @('RdGlassMicaP', 'RdGlassAkrilP')) { $pWin.FindName($rn).IsEnabled = $ok }
        $pWin.FindName('TxtGlassP').Text = $(
            if ($state.WinStyle -eq 'macOS') { 'Efekat stakla se koristi uz Windows stil prozora; macOS izgled ima pune boje.' }
            elseif (-not $ok) { "Efekat stakla traži Windows 11 (build 22000 ili noviji) - ovaj računar ima build $WinBuild." }
            elseif ($state.Glass -and $state.GlassFailed) { 'Windows nije prihvatio efekat stakla. Provjeri Postavke Windowsa - Personalizacija - Boje - Efekti prozirnosti.' }
            elseif ($state.Glass -eq 'Akril' -and $WinBuild -lt 22621) { 'Akril traži Windows 11 22H2 ili noviji - koristi se Mica.' }
            elseif ($state.Glass) { 'Pozadina, trake i bočni meni su providni, a kartice i tabele ostaju pune radi čitljivosti. Efekat se vidi kad su u Windowsu uključeni Efekti prozirnosti.' }
            else { 'Pozadina prozora je puna (kao do sada).' })
        # logotip
        $pWin.FindName('ImgLogoP').Source = $(if ($state.LogoImage) { $state.LogoImage } else { New-BrandIcon 116 })
        $pWin.FindName('TxtLogoP').Text = $(if ($state.LogoImage) { "Prilagođen logotip: $([IO.Path]::GetFileName($state.LogoPath)) ($($state.LogoImage.PixelWidth) × $($state.LogoImage.PixelHeight) px)" } else { 'Znak Cer IT (podrazumijevani)' })
        # ikonica aplikacije
        $pWin.FindName('ImgIconP').Source = Get-AppIcon
        $pWin.FindName('TxtIconP').Text = $(if ($state.IconImage) { "Izabrana ikonica: $($state.IconPath)" } elseif ($state.LogoImage) { 'Podrazumijevana: prilagođeni logotip (u .exe: znak Cer IT dok ne izabereš ikonicu)' } else { 'Podrazumijevana: znak Cer IT' })
    } finally { $state.LookSync = $false }
}

$pWin.FindName('BtnSaveP').Add_Click({ Save-Settings })
$pWin.FindName('BtnResetP').Add_Click({ Import-Settings })
# ---------- Privremeni fajlovi (3.36.0) ----------
function Update-PTempInfo { $pWin.FindName('TempInfoP').Text = Get-CerTempText (Get-CerTempInfo) }
$pWin.FindName('BtnTempClearP').Add_Click({ [void](Invoke-CerTempClear $pStatus); Update-PTempInfo })
$pWin.FindName('BtnTempOpenP').Add_Click({
    $d = Get-CerTempDir
    if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d -Force) }
    try { Start-Process explorer.exe "`"$d`"" } catch { Set-Msg $pStatus $_.Exception.Message 'err' }
})
$pChkTempExit = $pWin.FindName('ChkTempExitP')
$pChkTempExit.IsChecked = ([string]$state.IniSaved['Podaci/BrisiPreglede'] -eq '1')
$pChkTempExit.ToolTip = 'Pamti se odmah u config.ini ([Podaci] BrisiPreglede).'
foreach ($ev in @('Checked', 'Unchecked')) {
    $pChkTempExit."Add_$ev"({
        $v = $(if ($pChkTempExit.IsChecked -eq $true) { '1' } else { '0' })
        if ([string]$state.IniSaved['Podaci/BrisiPreglede'] -ne $v -and (Update-IniFile $IniFile ([ordered]@{ 'Podaci/BrisiPreglede' = $v }))) { $state.IniSaved['Podaci/BrisiPreglede'] = $v }
    })
}
# ---------- Pretraga (3.39.0): ponasanje polja pretrage - config.ini [Pretraga], vazi odmah (Update-CerGsCfg, 38-Navigacija) ----------
$GsSetChk = [ordered]@{ 'Sirenje' = 'ChkGsGrowP'; 'Animacija' = 'ChkGsAnimP'; 'Zatamnjenje' = 'ChkGsDimP'; 'Prsten' = 'ChkGsRingP'
                        'Sjenka' = 'ChkGsShadowP'; 'CtrlK' = 'ChkGsCtrlKP'; 'OznakaCtrlK' = 'ChkGsKeyP'; 'Baza' = 'ChkGsDbP' }
$GsSetCmb = [ordered]@{
    'SirenjePx'         = @('CmbGsGrowP', @(@('60', 'Malo (+60 px)'), @('100', 'Standardno (+100 px)'), @('160', 'Više (+160 px)'), @('220', 'Najviše (+220 px)')))
    'AnimacijaMs'       = @('CmbGsAnimP', @(@('120', 'Brzo'), @('170', 'Standardno'), @('260', 'Sporije'), @('400', 'Sporo')))
    'ZatamnjenjeJacina' = @('CmbGsDimP', @(@('60', 'Blago'), @('100', 'Standardno'), @('160', 'Jako'), @('220', 'Vrlo jako')))
    'Sirina'            = @('CmbGsWidthP', @(@('320', 'Uže (320 px)'), @('420', 'Standardno (420 px)'), @('520', 'Šire (520 px)')))
    'Kasnjenje'         = @('CmbGsDelayP', @(@('0', 'Odmah'), @('80', 'Brzo (80 ms)'), @('140', 'Standardno (140 ms)'), @('250', 'Sporije (250 ms)'), @('400', 'Sporo (400 ms)')))
    'Rezultata'         = @('CmbGsMaxP', @(@('0', 'Standardno'), @('3', '3'), @('5', '5'), @('8', '8'), @('12', '12')))
    'Lista'             = @('CmbGsListP', @(@('360', 'Niža (360 px)'), @('520', 'Standardno (520 px)'), @('700', 'Viša (700 px)')))
    'ListaAnimacija'    = @('CmbGsListAnimP', @(@('Bez', 'Odmah (bez animacije)'), @('Postepeno', 'Postepeno'), @('Klizanje', 'Klizanje')))
}
$state.GsSetInit = $true
foreach ($k in $GsSetCmb.Keys) {
    $cb = $pWin.FindName($GsSetCmb[$k][0])
    foreach ($it in $GsSetCmb[$k][1]) { $ci = New-Object System.Windows.Controls.ComboBoxItem; $ci.Content = $it[1]; $ci.Tag = $it[0]; [void]$cb.Items.Add($ci) }
}
# prikaz sacuvanih vrijednosti (i poslije "Vrati podrazumijevano")
function Show-CerGsSettings {
    $state.GsSetInit = $true
    try {
        $c = $state.GsCfg
        foreach ($k in $GsSetChk.Keys) { $pWin.FindName($GsSetChk[$k]).IsChecked = [bool]$c[$k] }
        foreach ($k in $GsSetCmb.Keys) {
            $cb = $pWin.FindName($GsSetCmb[$k][0]); $v = [string]$c[$k]
            $cb.SelectedItem = @($cb.Items | Where-Object { [string]$_.Tag -eq $v } | Select-Object -First 1) | Select-Object -First 1
        }
        $pWin.FindName('CmbGsGrowP').IsEnabled = [bool]$c.Sirenje
        $pWin.FindName('CmbGsAnimP').IsEnabled = [bool]$c.Animacija
        $pWin.FindName('CmbGsListAnimP').IsEnabled = [bool]$c.Animacija
        $pWin.FindName('CmbGsDimP').IsEnabled = [bool]$c.Zatamnjenje
        $pWin.FindName('ChkGsKeyP').IsEnabled = [bool]$c.CtrlK
    } finally { $state.GsSetInit = $false }
}
function Save-CerGsSetting([string]$key, [string]$val) {
    if ($state.GsSetInit) { return }
    $ik = "Pretraga/$key"
    if ($val -eq [string]$GsCfgDefs[$key][0]) { $val = '' }                    # podrazumijevano se ne upisuje
    if ([string]$state.IniSaved[$ik] -ne $val) {
        if (Update-IniFile $IniFile ([ordered]@{ $ik = $val })) { $state.IniSaved[$ik] = $val }
        else { Set-Msg $pStatus 'Podešavanje pretrage nije sačuvano u config.ini.' 'err'; return }
    }
    try { Update-CerGsCfg } catch { $state.GsCfg = Get-CerGsCfg }
    Show-CerGsSettings
}
foreach ($k in $GsSetChk.Keys) {
    $ck = $pWin.FindName($GsSetChk[$k]); $ck.Tag = $k
    foreach ($ev in @('Checked', 'Unchecked')) {
        $ck."Add_$ev"({ param($s, $e) Save-CerGsSetting ([string]$s.Tag) $(if ($s.IsChecked -eq $true) { '1' } else { '0' }) })
    }
}
foreach ($k in $GsSetCmb.Keys) {
    $cb = $pWin.FindName($GsSetCmb[$k][0]); $cb.Tag = $k
    $cb.Add_SelectionChanged({ param($s, $e) if ($null -ne $s.SelectedItem) { Save-CerGsSetting ([string]$s.Tag) ([string]$s.SelectedItem.Tag) } })
}
$pWin.FindName('BtnGsResetP').Add_Click({
    $upd = [ordered]@{}
    foreach ($k in $GsCfgDefs.Keys) { if ([string]$state.IniSaved["Pretraga/$k"]) { $upd["Pretraga/$k"] = '' } }
    if ($upd.Count -gt 0 -and -not (Update-IniFile $IniFile $upd)) { Set-Msg $pStatus 'Podešavanja pretrage nisu vraćena (config.ini).' 'err'; return }
    foreach ($ik in @($upd.Keys)) { $state.IniSaved[$ik] = '' }
    try { Update-CerGsCfg } catch { $state.GsCfg = Get-CerGsCfg }
    Show-CerGsSettings
    Show-Toast 'Pretraga: vraćena podrazumijevana podešavanja.' 'ok'
})
Show-CerGsSettings

$pWin.FindName('BtnOpenCfgP').Add_Click({ try { Start-Process explorer.exe "/select,`"$IniFile`"" } catch { Set-Msg $pStatus $_.Exception.Message 'err' } })
$pWin.FindName('BtnOpenLogP').Add_Click({
    if (Test-Path -LiteralPath $auditFile) { try { Start-Process -FilePath $auditFile } catch { Set-Msg $pStatus $_.Exception.Message 'err' } }
    else { Set-Msg $pStatus "Audit log još ne postoji: $auditFile" 'muted' }
})
$pWin.Add_PreviewKeyDown({
    param($sender, $e)
    if ($e.Key -eq 'S' -and [System.Windows.Input.Keyboard]::Modifiers -eq 'Control') { Save-Settings; $e.Handled = $true }
})
$pWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $sender.Hide()
    Show-Home
})

# ---------- Plocica "Podesavanja" u Launcheru ----------
$mBtnSet.Add_Click({
    if (-not $AnyPerm) { return }
    if (-not $pWin.IsVisible) { Import-Settings }
    Show-ToolWindow $pWin
    Invoke-Later $pWin { Update-PSigInfo; Update-PTempInfo }
})
# ---------- Potpis u mejlovima (isti prozor kao u Izvjestaji - Podesavanja slanja) ----------
function Get-PSigConn {
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db -or -not $pass) { return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}
function Update-PSigInfo {
    $t = $pWin.FindName('SigInfoP')
    $conn = Get-PSigConn
    if ($null -eq $conn) { $t.Text = 'Prijava je istekla - odjavi se i prijavi ponovo.'; return }
    $t.Text = Get-SigStatusText $conn
}
# ---------- Ikonica aplikacije ----------
function Set-PIconFrom($src, [string]$what) {
    try {
        if (-not (Test-Path -LiteralPath $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
        $dst = Join-Path $cfgDir 'ikona.ico'
        [IO.File]::WriteAllBytes($dst, (New-CerIcoBytes $src))
        if (-not (Set-AppIconFile $dst)) { Set-Msg $pStatus 'Ikonica je napravljena, ali se ne može učitati.' 'err'; return }
        Update-PLook
        Set-Msg $pStatus "Ikonica je postavljena ($what): $dst. Za .exe pokreni Build.bat; prečica na radnoj površini je dobija odmah." 'ok'
    } catch { Set-Msg $pStatus ('Ikonica se ne može napraviti: ' + $_.Exception.Message) 'err' }
}
function Select-PIcon {
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slika (*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico)|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico'
    $ofd.Title = 'Ikonica aplikacije'
    if (-not $ofd.ShowDialog($pWin)) { return }
    try {
        $fs = [IO.File]::OpenRead($ofd.FileName)
        try {
            $dec = [System.Windows.Media.Imaging.BitmapDecoder]::Create($fs, [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat, [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
            $fr = @($dec.Frames | Sort-Object { $_.PixelWidth } -Descending)[0]
        } finally { $fs.Dispose() }
    } catch { Set-Msg $pStatus ('Slika se ne može učitati: ' + $_.Exception.Message) 'err'; return }
    Set-PIconFrom $fr ([IO.Path]::GetFileName($ofd.FileName))
}
function Reset-PIcon {
    $p = Join-Path $cfgDir 'ikona.ico'
    if (Test-Path -LiteralPath $p) { Remove-Item -LiteralPath $p -Force -ErrorAction SilentlyContinue }
    [void](Set-AppIconFile '')
    Update-PLook
    Set-Msg $pStatus 'Vraćena je podrazumijevana ikonica (znak Cer IT). Za .exe pokreni Build.bat.' 'ok'
}
# Precica na radnoj povrsini sa izabranom ikonicom (CerIT.exe direktno; .ps1 preko pwsh.exe 7.6, sakriven prozor)
function New-PShortcut {
    try {
        $exe = $(if ($CerExe) { $CerExe } else { [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName })
        $isHost = -not $CerExe -and (([IO.Path]::GetFileNameWithoutExtension($exe)) -match '^(powershell|pwsh|powershell_ise)$')
        $lnkPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Cer IT.lnk'
        $sh = New-Object -ComObject WScript.Shell
        $lnk = $sh.CreateShortcut($lnkPath)
        if ($isHost) {
            if (-not $AppScript -or -not (Test-Path -LiteralPath $AppScript)) { Set-Msg $pStatus 'Putanja aplikacije (.ps1) nije poznata - prečica nije napravljena.' 'err'; return }
            $lnk.TargetPath = $exe
            $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$AppScript`""
            $lnk.WorkingDirectory = Split-Path -Parent $AppScript
        } else {
            $lnk.TargetPath = $exe
            $lnk.WorkingDirectory = Split-Path -Parent $exe
        }
        $ico = $(if ($state.IconPath -and (Test-Path -LiteralPath $state.IconPath)) { $state.IconPath } else { $null })
        if (-not $ico) {
            $ico = Join-Path $cfgDir 'ikona_precica.ico'                    # podrazumijevana: znak / logotip
            if (-not (Test-Path -LiteralPath $cfgDir)) { [void](New-Item -ItemType Directory -Path $cfgDir -Force) }
            $src = $(if ($state.LogoImage) { $state.LogoImage } else { New-BrandIcon 256 })
            [IO.File]::WriteAllBytes($ico, (New-CerIcoBytes $src))
        }
        $lnk.IconLocation = "$ico,0"
        $lnk.Description = "Cer IT $AppVersion"
        $lnk.Save()
        if ($CerAppId -and ('CerTaskbar' -as [type])) { [void][CerTaskbar]::SetShortcutId($lnkPath, $CerAppId) }      # 4.0.0: ista grupa na traci kao prozori
        Set-Msg $pStatus "Prečica je napravljena: $lnkPath" 'ok'
    } catch { Set-Msg $pStatus ('Prečica se ne može napraviti: ' + $_.Exception.Message) 'err' }
}
$pWin.FindName('BtnIconP').Add_Click({ Select-PIcon })
$pWin.FindName('BtnIconLogoP').Add_Click({ Set-PIconFrom $(if ($state.LogoImage) { $state.LogoImage } else { New-BrandIcon 256 }) 'iz logotipa' })
$pWin.FindName('BtnIconResetP').Add_Click({ Reset-PIcon })
$pWin.FindName('BtnShortcutP').Add_Click({ New-PShortcut })
$pWin.FindName('BtnSigP').Add_Click({
    $conn = Get-PSigConn
    if ($null -eq $conn) { Set-Msg $pStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    Show-SigDialog $conn $pWin
    Update-PSigInfo
})
