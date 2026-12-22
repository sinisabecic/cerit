
# =====================================================================
#  ZAJEDNICKE FUNKCIJE
# =====================================================================
function New-WpfWindow([string]$xaml) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $x = $xaml.Replace('__RES__', $(if ($SharedStyles) { '' } else { $stylesXaml }))      # stilovi su u resursima aplikacije
    $w = [System.Windows.Markup.XamlReader]::Parse($x)
    Set-WindowTheme $w          # cetke trenutne teme (naslovnu traku boji Add-Chrome kad prozor dobije handle)
    if (-not $state.StartDone) { [void]$state.WinTimes.Add(('{0} {1} ms' -f (([string]$w.Title) -replace '^\s*Cer IT\s*-?\s*', '' -replace '^$', 'Cer IT'), $sw.ElapsedMilliseconds)) }
    return $w
}

# Dnevnik pokretanja (%LOCALAPPDATA%\CerIT\pokretanje.log, zadnjih 30): koliko traje do prozora Prijava i do kraja ucitavanja
function Write-StartLog {
    try {
        $base = $env:LOCALAPPDATA; if (-not $base) { $base = [IO.Path]::GetTempPath() }
        $dir = Join-Path $base 'CerIT'
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $f = Join-Path $dir 'pokretanje.log'
        $proc = 0.0
        try { $proc = ((Get-Date) - [Diagnostics.Process]::GetCurrentProcess().StartTime).TotalSeconds } catch { }
        # 3.68.0: vrijeme prije prvog reda skripte (pokretanje PowerShella / .exe, citanje i provjera skripte, antivirus),
        # odakle je pokrenuto (lokalni disk / mreza) i C# (iz kesa / preveden)
        $pre = [Math]::Max(0.0, $proc - $CerStartWatch.Elapsed.TotalSeconds)
        $host0 = 'ps1'; $loc = 'lokalni disk'
        try {
            $exe = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
            $sp = $(if ($CerExe) { $host0 = 'exe'; $CerExe } elseif ($AppScript) { $AppScript } else { $exe })
            $host0 += ', PowerShell ' + [string]$PSVersionTable.PSVersion
            if ($sp.StartsWith('\\')) { $loc = 'mreža (UNC)' } elseif ((New-Object IO.DriveInfo ($sp.Substring(0, 1))).DriveType -eq 'Network') { $loc = 'mrežni disk' }
        } catch { }
        $cs = $(if ($CerTypeStats) { "C#: iz keša $($CerTypeStats.Kes), prevedeno $($CerTypeStats.Prevod), $($CerTypeStats.Ms) ms" } else { 'C#: ?' })
        $line = '{0:yyyy-MM-dd HH:mm:ss}  {1}  od pokretanja procesa {2:N2} s  |  prije skripte {8:N2} s ({9}, {10})  |  skripta: Prijava vidljiva {3:N2} s, spremno {4:N2} s  |  {11}  |  stilovi {5} ms ({6})  |  prozori: {7}' -f (Get-Date), $AppVersion, $proc, [double]$state.StartShown, $CerStartWatch.Elapsed.TotalSeconds, $StylesMs, $(if ($SharedStyles) { 'jednom' } else { 'po prozoru' }), (@($state.WinTimes) -join ', '), $pre, $host0, $loc, $cs
        $old = @(); if (Test-Path -LiteralPath $f) { $old = @(Get-Content -LiteralPath $f -Encoding UTF8 | Select-Object -Last 29) }
        Set-Content -LiteralPath $f -Value (@($old) + $line) -Encoding UTF8
    } catch { }
}

# Naslovna traka u boji teme + ikona aplikacije. Stil macOS (3.34.0, Podesavanja - Izgled): prozor bez naslovne trake
# Windowsa, dugmad prozora (umanji / uvecaj / zatvori) uz gornju desnu ivicu kao u Windowsu (3.39.0), a u dijalozima traka sa naslovom.
$macLightsXaml = Get-CerText 'xaml\macLights.xaml'
function Add-Chrome($win) {
    $win.Add_SourceInitialized({
        param($sender, $e)
        Set-WindowCaption $sender
        # 3.70.0: stranice (prozori modula) bez animacije Windowsa pri prikazu / skrivanju kad svaka ima svoj prozor (JedanProzor = 0).
        # 3.74.0: u jednom prozoru Pocetna ima sve animacije Windowsa (umanji, uvecaj, vrati, otvaranje) - stranice su njen dio.
        try {
            $shell = ($state.OneWin -and [object]::ReferenceEquals($sender, $lnWin))
            if ((Test-CerMainWin $sender) -and -not $shell) { [WinChrome]::NoTransitions((New-Object System.Windows.Interop.WindowInteropHelper($sender)).Handle) }
        } catch { }
        Set-CerTaskbarWin $sender                                             # 4.0.0: Cer IT na traci zadataka
    })
    if ($appIcon) { $win.Icon = $appIcon }
    if ($state.WinStyle -eq 'macOS' -and $win.WindowStyle -ne [System.Windows.WindowStyle]::None) {
        try { Add-MacChrome $win } catch { }
    }
    try { Register-CerCtxWindow $win } catch { }                 # 3.40.0: desni klik (tabele, polja za tekst) - 06-Excel-i-email
}

# 4.0.0: prozor na traci zadataka kao Cer IT (AppUserModelID); kod CerIT.exe i .ps1 i komanda za kacenje na traku
function Set-CerTaskbarWin($w) {
    if (-not ('CerTaskbar' -as [type]) -or -not $CerAppId) { return }
    try {
        $h = (New-Object System.Windows.Interop.WindowInteropHelper($w)).Handle
        if ($h -eq [IntPtr]::Zero) { return }
        $cmd = ''; $ico = ''
        if ($CerExe) { $cmd = '"' + $CerExe + '"'; $ico = $CerExe + ',0' }
        elseif ($AppScript -and -not $CerAppDir) {
            $self = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
            $cmd = '"' + $self + '" -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + $AppScript + '"'
            if ($state.IconPath -and (Test-Path -LiteralPath $state.IconPath)) { $ico = $state.IconPath + ',0' }
        }
        [void][CerTaskbar]::SetWindow($h, $CerAppId, $cmd, $ico, 'Cer IT')
    } catch { }
}
function Test-WinResizable($w) {
    return ($w.ResizeMode -eq [System.Windows.ResizeMode]::CanResize -or $w.ResizeMode -eq [System.Windows.ResizeMode]::CanResizeWithGrip)
}
# zeleno dugme / dvoklik na traku: uvecaj preko ekrana ili vrati
function Switch-MacZoom($w) {
    if (-not (Test-WinResizable $w)) { return }
    $w.WindowState = $(if ($w.WindowState -eq [System.Windows.WindowState]::Maximized) { [System.Windows.WindowState]::Normal } else { [System.Windows.WindowState]::Maximized })
}
# Uvecan prozor Windows prosiri preko ivica ekrana za debljinu okvira, pa se sadrzaj pomjeri unutra.
# Windows 10 nema okvir oko prozora bez naslovne trake - dobija tanku liniju (Windows 11 crta svoj okvir i zaobljene uglove).
function Update-MacFrame($w) {
    $root = $w.Content
    if ($root -isnot [System.Windows.Controls.Border] -or [string]$root.Tag -ne 'MacRoot') { return }
    if ($w.WindowState -eq [System.Windows.WindowState]::Maximized) {
        $s = 1.0
        try { $src = [System.Windows.PresentationSource]::FromVisual($w); if ($null -ne $src) { $s = $src.CompositionTarget.TransformFromDevice.M11 } } catch { }
        $root.Padding = [System.Windows.Thickness]::new([WinChrome]::FrameSize() * $s)
        $root.BorderThickness = [System.Windows.Thickness]::new(0)
    } else {
        $root.Padding = [System.Windows.Thickness]::new(0)
        $root.BorderThickness = [System.Windows.Thickness]::new($(if ($WinBuild -lt 22000) { 1 } else { 0 }))
    }
}
# 3.71.0 (jedan prozor): prozor modula je stranica unutar prozora Pocetne (child) - za pomjeranje, uvecanje, minimizovanje,
# zatvaranje i vlasnika dijaloga vazi prozor Pocetne. Bez jednog prozora (ili za ostale prozore) vraca isti prozor.
function Get-CerTopWin($w) {
    if ($null -eq $w -or -not $state.OneWin -or $null -eq $state.CerChild -or $null -eq $lnWin) { return $w }
    try { if ($state.CerChild.ContainsKey((Get-CerId $w))) { return $lnWin } } catch { }
    return $w
}
function Get-CerOwner($w) { return (Get-CerTopWin $w) }
# 3.71.0: animacije ukljucene (Podesavanja - Izgled - Animacije i Windows: Prikazi animacije)
$state.AnimOn = [bool]$FxIni.Anim
$state.AnimSpeed = $(switch ($FxIni.Speed) { 'BRZE' { 0.6 } 'SPORIJE' { 1.6 } default { 1.0 } })
$state.InputGlow = [bool]$FxIni.Glow
$state.CardLift = [bool]$FxIni.Lift
$state.BadgeMode = [string]$FxIni.Badge
$state.PageTrans = [string]$FxIni.Trans
$state.FluentWant = ($FxIni.Ctl -eq 'FLUENT'); $state.FluentRd = $null; $state.FluentKey = ''; $state.FluentErr = ''; $state.FluentCount = 0     # 4.0.0
function Test-CerAnimOn {
    if ($state.ContainsKey('AnimOn') -and -not $state.AnimOn) { return $false }
    try { return [bool][System.Windows.SystemParameters]::ClientAreaAnimation } catch { return $true }
}
# 3.72.0: trajanje animacije prema brzini iz Podesavanja; animacija broja (od, do, ms) sa blagim usporenjem na kraju
function Get-CerAnimDur([int]$ms) { return [System.Windows.Duration]::new([TimeSpan]::FromMilliseconds([Math]::Max(40, $ms * [double]$state.AnimSpeed))) }
function New-CerAnim($from, [double]$to, [int]$ms) {
    $a = New-Object System.Windows.Media.Animation.DoubleAnimation
    if ($null -ne $from) { $a.From = [double]$from }
    $a.To = $to; $a.Duration = Get-CerAnimDur $ms
    $e = New-Object System.Windows.Media.Animation.CubicEase; $e.EasingMode = [System.Windows.Media.Animation.EasingMode]::EaseOut; $a.EasingFunction = $e
    return $a
}
# 3.72.0: sjaj oko polja u kome se pise (dio sablona Glow u TextBox, PasswordBox, ComboBox) - za sva polja u aplikaciji
function Set-CerGlow($ctl, [bool]$on) {
    try {
        if ($null -eq $ctl -or $null -eq $ctl.Template) { return }
        $g = $ctl.Template.FindName('Glow', $ctl)
        if ($null -eq $g) { return }
        $to = $(if ($on -and $state.InputGlow -and $ctl.IsEnabled) { 1.0 } else { 0.0 })
        if (Test-CerAnimOn) { $g.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-CerAnim $null $to 170)) }
        else { $g.BeginAnimation([System.Windows.UIElement]::OpacityProperty, $null); $g.Opacity = $to }
    } catch { }
}
$CerGlowOn = [System.Windows.Input.KeyboardFocusChangedEventHandler]{ param($s, $e) try { Set-CerGlow $s $true } catch { } }
$CerGlowOff = [System.Windows.Input.KeyboardFocusChangedEventHandler]{
    param($s, $e)
    try {
        $nf = $e.NewFocus
        $in = ($nf -is [System.Windows.Media.Visual] -and $s.IsAncestorOf($nf))
        Set-CerGlow $s $in
    } catch { }
}
if (-not $state.GlowReg) {
    try {
        foreach ($t in @([System.Windows.Controls.TextBox], [System.Windows.Controls.PasswordBox], [System.Windows.Controls.ComboBox])) {
            [System.Windows.EventManager]::RegisterClassHandler($t, [System.Windows.UIElement]::GotKeyboardFocusEvent, $CerGlowOn)
            [System.Windows.EventManager]::RegisterClassHandler($t, [System.Windows.UIElement]::LostKeyboardFocusEvent, $CerGlowOff)
        }
        $state.GlowReg = $true
    } catch { }
}
# 3.72.0: kartica se podigne pod misem (Pocetna; Podesavanja - Izgled - Animacije i efekti)
function Add-CerLift($el) {
    if ($null -eq $el) { return }
    $el.RenderTransform = [System.Windows.Media.TranslateTransform]::new(0, 0)
    $el.Add_MouseEnter({ param($s, $e) Set-CerLift $s $true })
    $el.Add_MouseLeave({ param($s, $e) Set-CerLift $s $false })
}
function Set-CerLift($el, [bool]$up) {
    try {
        $t = $el.RenderTransform
        if ($t -isnot [System.Windows.Media.TranslateTransform] -or $t.IsFrozen) { $t = [System.Windows.Media.TranslateTransform]::new(0, 0); $el.RenderTransform = $t }
        $to = $(if ($up -and $state.CardLift) { -3.0 } else { 0.0 })
        if (Test-CerAnimOn) { $t.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, (New-CerAnim $null $to 160)) }
        else { $t.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, $null); $t.Y = $to }
    } catch { }
}
# 3.74.0: prelaz stranica kao u Windows 11 (WinUI): ULAZ = ulaz odozdo (podrazumijevano), KLIZANJE = s desna, UVECANJE = iz dubine
# (drill-in), PRETAPANJE = samo providnost, BEZ. -Inner: stranica unutar modula (kraci pomak). Podesavanja - Izgled - Prelaz stranica.
function Invoke-CerTransition($el, [switch]$Inner) {
    if ($null -eq $el -or -not (Test-CerAnimOn)) { return }
    $k = [string]$state.PageTrans
    if ($k -eq 'BEZ') { return }
    try {
        $ease = New-Object System.Windows.Media.Animation.ExponentialEase; $ease.EasingMode = [System.Windows.Media.Animation.EasingMode]::EaseOut; $ease.Exponent = 6
        $anim = { param($from, $to, [int]$ms) $a = New-Object System.Windows.Media.Animation.DoubleAnimation; $a.From = [double]$from; $a.To = [double]$to; $a.Duration = Get-CerAnimDur $ms; $a.EasingFunction = $ease; $a }
        $tg = New-Object System.Windows.Media.TransformGroup
        $sc = New-Object System.Windows.Media.ScaleTransform(1, 1); $tt = New-Object System.Windows.Media.TranslateTransform(0, 0)
        [void]$tg.Children.Add($sc); [void]$tg.Children.Add($tt)
        $el.RenderTransformOrigin = [System.Windows.Point]::new(0.5, 0.42)
        $el.RenderTransform = $tg
        $d = $(if ($Inner) { 0.5 } else { 1.0 })
        switch ($k) {
            'KLIZANJE' { $tt.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, (& $anim (48 * $d) 0 340)); $el.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (& $anim 0 1 220)) }
            'UVECANJE' { foreach ($p in @([System.Windows.Media.ScaleTransform]::ScaleXProperty, [System.Windows.Media.ScaleTransform]::ScaleYProperty)) { $sc.BeginAnimation($p, (& $anim (1 - 0.06 * $d) 1 340)) }; $el.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (& $anim 0 1 240)) }
            'PRETAPANJE' { $el.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (& $anim 0 1 200)) }
            default { $tt.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, (& $anim (36 * $d) 0 360)); $el.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (& $anim 0 1 220)) }
        }
    } catch { }
}
# 3.72.0: novi sadrzaj (stranica, kartica) se pojavi - providnost i blago klizanje odozdo
function Invoke-CerAppear($el, [int]$dy = 10, [int]$ms = 240) {
    if ($null -eq $el -or -not (Test-CerAnimOn)) { return }
    try {
        $el.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-CerAnim 0.0 1.0 $ms))
        if ($dy -ne 0) {
            $t = [System.Windows.Media.TranslateTransform]::new(0, $dy)
            $el.RenderTransform = $t
            $t.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, (New-CerAnim ([double]$dy) 0.0 ($ms + 60)))
        }
    } catch { }
}
# aktivan prozor; u jednom prozoru je aktivna trenutna stranica modula (kad je prozor Pocetne aktivan), a ne sama Pocetna
function Test-CerWinActive($w) {
    if ($null -eq $w) { return $false }
    if (-not $state.OneWin -or $null -eq $lnWin) { return [bool]$w.IsActive }
    $pg = $state.CerPageWin
    $hasPage = ($null -ne $pg -and $pg.IsVisible)
    if ([object]::ReferenceEquals($w, $lnWin)) { return ([bool]$w.IsActive -and -not $hasPage) }
    if ($hasPage -and [object]::ReferenceEquals($w, $pg)) { return [bool]$lnWin.IsActive }
    return [bool]$w.IsActive
}
# klik na traku = pomjeranje prozora (i iz uvecanog, uz Aero Snap), dvoklik = uvecaj / vrati
function Invoke-MacDrag($s, $e) {
    $w = Get-CerTopWin ([System.Windows.Window]::GetWindow($s))
    if ($null -eq $w) { return }
    if ($e.ClickCount -ge 2) { Switch-MacZoom $w; $e.Handled = $true; return }
    $h = (New-Object System.Windows.Interop.WindowInteropHelper($w)).Handle
    if ($h -ne [IntPtr]::Zero) { [WinChrome]::DragWindow($h); $e.Handled = $true }
}
# 3.46.0: dugmad prozora cijelom visinom trake (umjesto 28 px uz gornju ivicu)
function Set-MacLightsFull($lights) {
    $lights.VerticalAlignment = 'Stretch'
    foreach ($b in $lights.Children) {
        $b.Height = [double]::NaN
        $b.VerticalAlignment = 'Stretch'
    }
}
function Add-MacChrome($win) {
    $lights = [System.Windows.Markup.XamlReader]::Parse($macLightsXaml)
    $bMin = $lights.Children[0]; $bZoom = $lights.Children[1]; $bClose = $lights.Children[2]
    $bMin.IsEnabled = ($win.ResizeMode -ne [System.Windows.ResizeMode]::NoResize -and $win.ShowInTaskbar)
    $bZoom.IsEnabled = (Test-WinResizable $win)
    # 3.39.0: kao u Windowsu - dugme koje prozor nema se ne prikazuje (dijalog: samo zatvori)
    if (-not $bMin.IsEnabled) { $bMin.Visibility = [System.Windows.Visibility]::Collapsed }
    if (-not $bZoom.IsEnabled) { $bZoom.Visibility = [System.Windows.Visibility]::Collapsed }
    $bClose.Add_Click({ param($s, $e) $w = Get-CerTopWin ([System.Windows.Window]::GetWindow($s)); if ($null -ne $w) { $w.Close() } })
    $bMin.Add_Click({ param($s, $e) $w = Get-CerTopWin ([System.Windows.Window]::GetWindow($s)); if ($null -ne $w) { $w.WindowState = [System.Windows.WindowState]::Minimized } })
    $bZoom.Add_Click({ param($s, $e) $w = Get-CerTopWin ([System.Windows.Window]::GetWindow($s)); if ($null -ne $w) { Switch-MacZoom $w } })
    # 3.74.0: Windows 11 rasporedi prozora (snap layouts) kad je mis na dugmetu Uvecaj
    if ($bZoom.IsEnabled -and ('CerSnap' -as [type])) {
        $win.Resources['CerZoomBtn'] = $bZoom
        $win.Add_Loaded({ param($s, $e) try { $z = $s.Resources['CerZoomBtn']; if ($null -ne $z) { [CerSnap]::Attach($s, $z) } } catch { } })
    }

    $bar = $win.FindName('TitleBar')
    $old = $win.Content
    $inner = $null; $dp = $null; $root = $null
    try {
        $win.Content = $null
        $root = New-Object System.Windows.Controls.Border
        $root.Tag = 'MacRoot'
        $root.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'ControlStrokeBrush')
        # uvecanje prikaza (Podesavanja - Velicina prikaza) prelazi na novi korijen prozora
        if ($old -is [System.Windows.FrameworkElement] -and $old.LayoutTransform -is [System.Windows.Media.ScaleTransform]) {
            $root.LayoutTransform = $old.LayoutTransform; $old.LayoutTransform = $null
        }
        if ($bar -is [System.Windows.Controls.Border]) {
            # prozor sa trakom aplikacije: dugmad desno u traci (zatvori uz ivicu prozora)
            $root.Child = $old
            # 3.40.0: mala dugmad u gornjem desnom uglu, uz ivicu prozora (preko unutrasnjeg razmaka trake)
            if ([string]$bar.Tag -eq 'MacOverlay' -and $bar.Child -is [System.Windows.Controls.Panel]) {
                $lights.HorizontalAlignment = 'Right'; $lights.VerticalAlignment = 'Top'
                $lights.Margin = [System.Windows.Thickness]::new(0, -$bar.Padding.Top, -$bar.Padding.Right, 0)
                [System.Windows.Controls.Grid]::SetColumnSpan($lights, 99); [System.Windows.Controls.Grid]::SetRowSpan($lights, 99)
                [void]$bar.Child.Children.Add($lights)
            } else {
                $inner = $bar.Child; $bar.Child = $null
                $dp = New-Object System.Windows.Controls.DockPanel
                $inR = $(if ($inner -is [System.Windows.FrameworkElement]) { $inner.Margin.Right } else { 0 })
                # 3.46.0: dugmad cijelom visinom trake (do linije ispod trake), kao u Windowsu
                $lights.Margin = [System.Windows.Thickness]::new([Math]::Max(0, 8 - $inR), -$bar.Padding.Top, -$bar.Padding.Right, -$bar.Padding.Bottom)
                Set-MacLightsFull $lights
                [System.Windows.Controls.DockPanel]::SetDock($lights, [System.Windows.Controls.Dock]::Right)
                [void]$dp.Children.Add($lights)
                if ($null -ne $inner) { [void]$dp.Children.Add($inner) }
                $bar.Child = $dp
            }
            $drag = $bar
        } else {
            # dijalog: traka sa naslovom prozora na sredini (bez "Cer IT - "); Tag MacNoTitle = kao upozorenje na macOS-u (bez naslova)
            $noTitle = ([string]$win.Tag -eq 'MacNoTitle')
            $dp = New-Object System.Windows.Controls.DockPanel
            $tb = New-Object System.Windows.Controls.Grid
            $tb.Height = $(if ($noTitle) { 36 } else { 40 })              # dugmad prozora su cijelom visinom trake (3.46.0)
            $tb.SetResourceReference([System.Windows.Controls.Panel]::BackgroundProperty, 'BgBrush')
            [System.Windows.Controls.DockPanel]::SetDock($tb, [System.Windows.Controls.Dock]::Top)
            $title = New-Object System.Windows.Controls.TextBlock
            $title.Text = ([string]$win.Title) -replace '^\s*Cer IT\s*[-\u2013]\s*', ''
            $title.FontSize = 13; $title.FontWeight = [System.Windows.FontWeights]::SemiBold
            $title.HorizontalAlignment = 'Center'; $title.VerticalAlignment = 'Center'; $title.IsHitTestVisible = $false
            $title.TextTrimming = 'CharacterEllipsis'; $title.Margin = [System.Windows.Thickness]::new(120, 0, 120, 1)
            $title.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
            if ($noTitle) { $title.Visibility = [System.Windows.Visibility]::Collapsed }
            $lights.HorizontalAlignment = 'Right'; $lights.Margin = [System.Windows.Thickness]::new(0)
            Set-MacLightsFull $lights                                     # 3.46.0: cijelom visinom trake
            [void]$tb.Children.Add($title); [void]$tb.Children.Add($lights)
            [void]$dp.Children.Add($tb)
            if ($null -ne $old) { [void]$dp.Children.Add($old) }
            $root.Child = $dp
            $drag = $tb
            $t = $title
            $dpd = [System.ComponentModel.DependencyPropertyDescriptor]::FromProperty([System.Windows.Window]::TitleProperty, [System.Windows.Window])
            if ($null -ne $dpd) { $dpd.AddValueChanged($win, { param($s, $e) $t.Text = ([string]$s.Title) -replace '^\s*Cer IT\s*[-\u2013]\s*', '' }.GetNewClosure()) }
        }
        $win.Content = $root
    } catch {
        # vrati prozor kakav je bio (ostaje naslovna traka Windowsa)
        try {
            if ($null -ne $dp) { $dp.Children.Clear() }
            if ($null -ne $root) { $root.Child = $null }
            if ($bar -is [System.Windows.Controls.Border] -and $null -ne $inner) {
                if ($null -ne $dp -and $bar.Child -eq $dp) { $bar.Child = $null }
                if ($null -eq $bar.Child) { $bar.Child = $inner }
            }
            if ($win.Content -ne $old) { $win.Content = $old }
        } catch { }
        throw
    }
    Update-MacFrame $win
    $drag.Add_MouseLeftButtonDown({ param($s, $e) Invoke-MacDrag $s $e })
    $win.Add_StateChanged({ param($s, $e) Update-MacFrame $s })
    # SizeToContent: WPF prvu velicinu racuna sa okvirom Windowsa kojeg vise nema - preracunaj kad se prozor prikaze
    $win.Add_ContentRendered({
        param($s, $e)
        $sz = $s.SizeToContent
        if ($sz -ne [System.Windows.SizeToContent]::Manual) { $s.SizeToContent = [System.Windows.SizeToContent]::Manual; $s.SizeToContent = $sz }
        Update-MacFrame $s                                   # prozor otvoren uvecan (Podesavanja - Preko cijelog ekrana)
    })
    # WindowChrome na kraju: ako nesto ranije ne uspije, prozor ostaje sa naslovnom trakom Windowsa
    $wc = [System.Windows.Shell.WindowChrome]::new()
    $wc.CaptionHeight = 0
    $wc.CornerRadius = [System.Windows.CornerRadius]::new(0)
    $wc.GlassFrameThickness = [System.Windows.Thickness]::new(0, 0, 0, 1)
    $wc.ResizeBorderThickness = [System.Windows.Thickness]::new($(if (Test-WinResizable $win) { 6 } else { 0 }))
    $wc.UseAeroCaptionButtons = $false
    [System.Windows.Shell.WindowChrome]::SetWindowChrome($win, $wc)
}

# Poruka u statusnoj liniji: kind = ok | warn | err | text | muted (boja prati temu)
# Uspjesna izmjena ('ok'), izmjena upisana uz upozorenje ('warn') i neupisana izmjena se prikazu i kao obavjestenje (toast).
function Set-Msg($tb, $text, $kind, [switch]$NoToast) {
    # 3.44.0: ponisten upit (Poništi) i upit koji ceka drugi nisu greske - siva poruka bez "Greska:"
    if ($text -is [string] -and $kind -eq 'err') {
        if ($text -match 'Upit je poništen\.') { $text = 'Upit je poništen.'; $kind = 'muted' }
        elseif ($text -match 'Prethodni upit još traje') { $text = 'Prethodni upit još traje - sačekaj da se završi ili ga poništi (Poništi na kartici Učitavam).'; $kind = 'muted' }
    }
    $key = switch ($kind) { 'ok' { 'OkBrush' } 'warn' { 'WarnBrush' } 'err' { 'ErrBrush' } 'text' { 'TextBrush' } default { 'MutedBrush' } }
    $tb.Text = $text
    $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $key)
    if (-not $NoToast -and $text -and ($kind -in 'ok', 'warn' -or ($kind -eq 'err' -and $text -match 'nije upisan|nisu upisan|NEUSPJ'))) {
        Show-Toast $text $kind ([System.Windows.Window]::GetWindow($tb))
    }
}
# ---------- Obavjestenja (3.34.3, kao na macOS-u) ----------
# Kartica gore desno na ekranu (monitor prozora u kome se radi): ikonica stanja i jedan tekst (3.34.4, bez naslova).
# Uklizava zdesna, novije su na vrhu (starije se pomjere nadolje), nestaje sama (greska ostaje duze); dok je mis
# iznad ne nestaje i pokaze okruglo X. Opciona akcija (npr. "Azuriraj") je desno, kao na upozorenjima na macOS-u.
$toastXaml = Get-CerText 'xaml\toast.xaml'

# radna povrsina monitora na kome je prozor (bez trake zadataka), u WPF jedinicama
function Get-NotifArea($ref) {
    try {
        if ($null -ne $ref -and $ref.IsVisible -and $ref.WindowState -ne [System.Windows.WindowState]::Minimized -and ('System.Windows.Forms.Screen' -as [type])) {
            $h = (New-Object System.Windows.Interop.WindowInteropHelper($ref)).Handle
            $src = [System.Windows.PresentationSource]::FromVisual($ref)
            if ($h -ne [IntPtr]::Zero -and $null -ne $src) {
                $r = [System.Windows.Forms.Screen]::FromHandle($h).WorkingArea
                $m = $src.CompositionTarget.TransformFromDevice
                $tl = $m.Transform([System.Windows.Point]::new($r.Left, $r.Top)); $br = $m.Transform([System.Windows.Point]::new($r.Right, $r.Bottom))
                return @{ Right = $br.X; Top = $tl.Y }
            }
        }
    } catch { }
    $wa = [System.Windows.SystemParameters]::WorkArea
    return @{ Right = $wa.Right; Top = $wa.Top }
}
function Get-NotifRefWindow($owner) {
    if ($null -ne $owner -and $owner.IsVisible) { return $owner }
    $app = [System.Windows.Application]::Current
    if ($null -ne $app) { foreach ($w in @($app.Windows)) { if ($null -ne $w -and (Test-CerWinActive $w) -and $w.IsVisible -and $w.Title -notmatch 'Obavještenje') { return (Get-CerTopWin $w) } } }
    foreach ($w in @($lnWin, $mainWin)) { if ($null -ne $w -and $w.IsVisible) { return $w } }
    return $null
}
function Set-ToastPositions([switch]$Animate) {
    $list = @($state.Toasts | Where-Object { $_.IsVisible -and -not $_.Tag.Closing })
    $y = 0
    for ($i = $list.Count - 1; $i -ge 0; $i--) {           # najnovije na vrhu, starije ispod
        $t = $list[$i]; $a = $t.Tag.Area
        $t.Left = $a.Right - $t.ActualWidth + 2             # kartica ~12 px od ivice ekrana (ostatak je sjenka)
        $top = $a.Top + 4 + $y
        if ($Animate -and $t.Tag.Placed -and [Math]::Abs($t.Top - $top) -gt 0.5) {
            $an = New-Object System.Windows.Media.Animation.DoubleAnimation($t.Top, $top, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(220))))
            $an.EasingFunction = New-Object System.Windows.Media.Animation.CubicEase
            $t.BeginAnimation([System.Windows.Window]::TopProperty, $an)
        } else {
            $t.BeginAnimation([System.Windows.Window]::TopProperty, $null); $t.Top = $top
        }
        $t.Tag.Placed = $true
        $y += $t.ActualHeight - 20                          # visina kartice + razmak 8 px (margine prozora su sjenka)
    }
}
function Start-ToastTimer($t, [int]$ms) {
    if ($null -ne $t.Tag.Timer) { $t.Tag.Timer.Stop() }
    $tm = New-Object System.Windows.Threading.DispatcherTimer
    $tm.Interval = [TimeSpan]::FromMilliseconds($ms)
    $tm.Tag = $t
    $tm.Add_Tick({ param($s, $e) $s.Stop(); Hide-Toast $s.Tag })
    $t.Tag.Timer = $tm
    $tm.Start()
}
# $kind: ok / err / info; $title: naslov umjesto podrazumijevanog; $actionText + $action: dugme desno (npr. 'Azuriraj')
# Tekst obavjestenja (3.39.0): samo glavna poruka - bez objasnjenja. Puna poruka ostaje u statusnoj liniji prozora (Set-Msg).
#  - putanja fajla -> samo naziv fajla; duzi dodatak u zagradi (opis) se izostavlja, kratki ostaje (npr. "(12 str.)")
#  - prva recenica (upozorenje / greska: do dvije - druga je obicno uzrok); najvise 160 znakova
function Get-ToastText([string]$text, [string]$kind = 'ok') {
    $t = ($text -replace '\s+', ' ').Trim()
    $ev = [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $m.Value.Substring($m.Value.LastIndexOf([char]92) + 1) }
    $t = [regex]::Replace($t, '(?i)(?:[a-z]:\\|\\\\)[^"'']*?\.(?:xlsx|xls|csv|pdf|html?|txt|ps1|exe|ico|png|jpe?g|docx|zip|log|ini|sql)\b', $ev)
    $t = [regex]::Replace($t, '\s*\(([^()]{22,})\)', '')
    $sent = [regex]::Split($t, '(?<=[\.\!\?])\s+(?=[A-ZČĆŽŠĐ0-9„"])')
    $keep = $(if ($kind -in 'warn', 'err') { 2 } else { 1 })
    if ($sent.Count -gt $keep) { $t = (@($sent | Select-Object -First $keep) -join ' ').Trim() }
    $t = ($t -replace '\s{2,}', ' ').Trim()
    if ($t.Length -gt 160) { $t = $t.Substring(0, 157).TrimEnd() + '...' }
    return $t
}
function Show-Toast([string]$text, [string]$kind = 'ok', $owner = $null, [string]$title = '', [string]$actionText = '', [scriptblock]$action = $null) {
    if ($state.AppClosing -or -not $text) { return }
    try {
        $t = New-WpfWindow $toastXaml
        # 3.34.4: bez naslova i opisa - ikonica stanja + jedan tekst (title se vise ne prikazuje)
        $ico = switch ($kind) { 'ok' { 'IcoOk' } 'warn' { 'IcoWarn' } 'err' { 'IcoErr' } default { 'IcoInfo' } }
        $t.FindName($ico).Visibility = 'Visible'
        $t.FindName('ToastText').Text = Get-ToastText $text $kind
        $ref = Get-NotifRefWindow $owner
        $t.Tag = @{ Kind = $kind; Action = $action; Closing = $false; Timer = $null; Placed = $false; Area = (Get-NotifArea $ref)
                    Ms = $(if ($action) { 12000 } elseif ($kind -in 'err', 'warn') { 8000 } else { 5000 }) }
        if ($action -and $actionText) {
            $t.FindName('ToastActions').Visibility = 'Visible'
            $t.FindName('ToastAct1').Content = $actionText
            $t.FindName('ToastAct1').Add_Click({ param($s, $e) $w = [System.Windows.Window]::GetWindow($s); $a = $w.Tag.Action; Hide-Toast $w; if ($a) { & $a } })
            $t.FindName('ToastAct2').Add_Click({ param($s, $e) Hide-Toast ([System.Windows.Window]::GetWindow($s)) })
        }
        $t.FindName('ToastClose').Add_Click({ param($s, $e) Hide-Toast ([System.Windows.Window]::GetWindow($s)) })
        $root = $t.FindName('ToastRoot')
        $root.Add_MouseEnter({
            param($s, $e)
            $w = [System.Windows.Window]::GetWindow($s)
            if ($null -ne $w.Tag.Timer) { $w.Tag.Timer.Stop() }
            $w.FindName('ToastClose').Visibility = 'Visible'
        })
        $root.Add_MouseLeave({
            param($s, $e)
            $w = [System.Windows.Window]::GetWindow($s)
            $w.FindName('ToastClose').Visibility = 'Hidden'
            if (-not $w.Tag.Closing) { Start-ToastTimer $w 2500 }
        })
        # klik na karticu: akcija (ako postoji), pa zatvaranje
        $t.FindName('ToastCard').Add_MouseLeftButtonUp({ param($s, $e) $w = [System.Windows.Window]::GetWindow($s); $a = $w.Tag.Action; Hide-Toast $w; if ($a) { & $a } })
        $t.Add_SourceInitialized({ param($s, $e) [WinChrome]::NoActivateTool((New-Object System.Windows.Interop.WindowInteropHelper($s)).Handle) })
        # najvise 4 odjednom: najstarija odlazi
        $vis = @($state.Toasts | Where-Object { $_.IsVisible -and -not $_.Tag.Closing })
        if ($vis.Count -ge 4) { Hide-Toast $vis[0] }
        $t.Left = -20000; $t.Top = -20000
        $shift = $root.RenderTransform
        $shift.X = 420
        [void]$state.Toasts.Add($t)
        $t.Show()
        $t.UpdateLayout()
        Set-ToastPositions -Animate
        # uklizavanje zdesna (kao na macOS-u)
        $in = New-Object System.Windows.Media.Animation.DoubleAnimation(420, 0, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(420))))
        $ease = New-Object System.Windows.Media.Animation.QuinticEase; $ease.EasingMode = 'EaseOut'; $in.EasingFunction = $ease
        $shift.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, $in)
        Start-ToastTimer $t $t.Tag.Ms
    } catch { }
}
function Hide-Toast($t) {
    if ($null -eq $t -or $t.Tag -isnot [hashtable] -or -not $t.IsVisible -or $t.Tag.Closing) { return }
    $t.Tag.Closing = $true
    if ($null -ne $t.Tag.Timer) { $t.Tag.Timer.Stop() }
    Set-ToastPositions -Animate                              # ostale se pomjere nagore
    # iskliza nadesno i nestane
    $out = New-Object System.Windows.Media.Animation.DoubleAnimation(0, 420, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(260))))
    $ease = New-Object System.Windows.Media.Animation.CubicEase; $ease.EasingMode = 'EaseIn'; $out.EasingFunction = $ease
    try { $t.FindName('ToastRoot').RenderTransform.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, $out) } catch { }
    $tm = New-Object System.Windows.Threading.DispatcherTimer
    $tm.Interval = [TimeSpan]::FromMilliseconds(280)
    $tm.Tag = $t
    $tm.Add_Tick({
        param($s, $e)
        $s.Stop()
        try { $s.Tag.Close() } catch { }
        [void]$state.Toasts.Remove($s.Tag)
    })
    $tm.Start()
}


# Iscrtaj stanje prozora prije dugotrajne (blokirajuce) operacije
# 3.70.0: zavrsetak dobija SVOJ okvir (ranije zajednicki $state.Frame): klik za vrijeme upita koji i sam ceka bazu
# (ugnijezdeno) vise ne ostavlja spoljni upit da zauvijek ceka - npr. "Ucitavam..." u polju pretrage koje se ne gasi
function Flush-UI($win) {
    $frame = New-Object System.Windows.Threading.DispatcherFrame
    [void]$win.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background,
                                      [System.Windows.Threading.DispatcherOperationCallback]{ param($f) $f.Continue = $false; return $null }, $frame)
    [System.Windows.Threading.Dispatcher]::PushFrame($frame)
}

function Set-Busy($win, [bool]$busy) {
    if ($busy) { $win.Cursor = [System.Windows.Input.Cursors]::Wait }
    else       { $win.ClearValue([System.Windows.FrameworkElement]::CursorProperty) }
}

# Izvrsi nakon sto se prozor iscrta
function Invoke-Later($win, [scriptblock]$sb) {
    [void]$win.Dispatcher.BeginInvoke([System.Action]$sb, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
}

# 3.49.0: pretraga u padajucoj listi dok se kuca (ComboBox sa stilom EditCombo): lista se suzi na stavke koje sadrze upisani
# tekst (velika / mala slova svejedno), izbor iz liste (klik, strelice + Enter) upise vrijednost u polje, a ponovno otvaranje
# poslije izbora pokaze cijelu listu. Tag ComboBox-a: @{ Search; Busy; Tb } (Busy = punjenje liste bez filtriranja).
function Enable-CerComboSearch($cmb) {
    if ($null -eq $cmb -or ($cmb.Tag -is [hashtable] -and $cmb.Tag.Search)) { return }
    [void]$cmb.ApplyTemplate()
    $tb = $cmb.Template.FindName('PART_EditableTextBox', $cmb)
    if ($null -eq $tb) { return }
    $cmb.Tag = @{ Search = $true; Busy = $false; Tb = $tb }
    $cmb.IsTextSearchEnabled = $false
    $tb.Tag = $cmb
    $tb.Add_TextChanged({
        param($s, $e)
        $c = $s.Tag
        if ($c.Tag.Busy) { return }
        $t = $s.Text
        if ($null -ne $c.SelectedItem -and [string]$c.SelectedItem -ceq $t) { return }      # izbor iz liste / strelica - lista ostaje
        $c.Tag.Busy = $true
        try {
            $caret = $s.CaretIndex
            if ($c.SelectedIndex -ge 0) { $c.SelectedIndex = -1; if ($s.Text -cne $t) { $s.Text = $t } }
            $q = $t.Trim()
            if ($q) { $c.Items.Filter = [Predicate[object]]({ param($o) ([string]$o).IndexOf($q, [StringComparison]::CurrentCultureIgnoreCase) -ge 0 }.GetNewClosure()) }
            else { $c.Items.Filter = $null }
            if ($s.IsKeyboardFocusWithin -and $c.Items.Count -gt 0 -and -not $c.IsDropDownOpen) { $c.IsDropDownOpen = $true }
            $s.SelectionLength = 0; $s.CaretIndex = [Math]::Min($caret, $s.Text.Length)
        } finally { $c.Tag.Busy = $false }
    })
    $cmb.Add_DropDownOpened({
        param($s, $e)
        $tb2 = $s.Tag.Tb
        if ($null -ne $s.SelectedItem -and [string]$s.SelectedItem -ceq $tb2.Text) { $s.Items.Filter = $null }   # poslije izbora: cijela lista
        $len = $tb2.Text.Length
        [void]$s.Dispatcher.BeginInvoke([System.Action]({ $tb2.SelectionLength = 0; $tb2.CaretIndex = $len }.GetNewClosure()), [System.Windows.Threading.DispatcherPriority]::Input)
    })
}

function Get-Ancestor($el, [type]$type) {
    while ($null -ne $el) {
        if ($type.IsInstanceOfType($el)) { return $el }
        if ($el -is [System.Windows.Media.Visual]) { $el = [System.Windows.Media.VisualTreeHelper]::GetParent($el) }
        else { $el = [System.Windows.LogicalTreeHelper]::GetParent($el) }
    }
    return $null
}

function Test-CtrlDown {
    return (([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control) -ne 0)
}

function Test-TextFocus {
    $fe = [System.Windows.Input.Keyboard]::FocusedElement
    return (($fe -is [System.Windows.Controls.TextBox]) -or ($fe -is [System.Windows.Controls.PasswordBox]) -or ($fe -is [System.Windows.Controls.ComboBox]))
}

function Show-Visible($el, [bool]$visible) {
    if ($visible) { $el.Visibility = [System.Windows.Visibility]::Visible }
    else          { $el.Visibility = [System.Windows.Visibility]::Collapsed }
}

# Server/baza (dijele se izmedju prozora) i putanja SSMS-a se upisuju u config.ini - samo kad se promijene
function Save-Config {
    $want = [ordered]@{
        'SQL/Server'   = $sServer.Text.Trim()
        'SQL/Baza'     = $sDb.Text.Trim()
        'SSMS/Putanja' = [string]$state.Path
    }
    $changes = [ordered]@{}
    foreach ($k in $want.Keys) { if ([string]$state.IniSaved[$k] -cne $want[$k]) { $changes[$k] = $want[$k] } }
    if ($changes.Count -eq 0) { return }
    if (Update-IniFile $IniFile $changes) { foreach ($k in $changes.Keys) { $state.IniSaved[$k] = $changes[$k] } }
}

# Lozinka u config.ini (sifrovana). $plain = '' brise sacuvanu lozinku. Vraca $true ako je upis uspio.
# 3.47.0: lozinka izabranog nacina prijave - Windows (LozinkaSifrovana) ili SQL (SqlLozinkaSifrovana, uz SqlNalog)
function Save-Password([string]$plain) {
    if ($plain -ceq $state.SavedPass) { return $true }
    $enc = ''
    if ($plain) { try { $enc = Protect-Password $plain } catch { return $false } }
    if ($state.AuthSel -eq 'SQL') { $ok = Update-IniFile $IniFile ([ordered]@{ 'Prijava/SqlLozinkaSifrovana' = $enc }) }
    else { $ok = Update-IniFile $IniFile ([ordered]@{ 'Prijava/LozinkaSifrovana' = $enc; 'Prijava/Lozinka' = '' }) }
    if ($ok) {
        $state.SavedPass = $plain
        if ($state.AuthSel -eq 'SQL') { $state.SavedPassSql = $plain } else { $state.SavedPassWin = $plain }
    }
    return $ok
}

# ---------- Evidencija (audit log) ----------
# Svaka odjava / izmjena se upisuje u audit log (config.ini -> [Evidencija] AuditLog): vrijeme, Windows korisnik
# koji je pokrenuo alat, racunar, licenca i opis. (U bazi se vidi samo zajednicki nalog, pa je ovo jedini trag.)
# 3.70.0: gdje je greska nastala (funkcija i red) - kratko, za poruku i dnevnik
function Get-CerErrWhere($err) {
    try {
        $lines = @(([string]$err.ScriptStackTrace) -split "`r?`n" | Where-Object { $_ -match '^at ' } | Select-Object -First 3)
        return (@($lines | ForEach-Object { ($_ -replace '^at ', '' -replace ',\s*[^,]*?:\s*line\s*', ':' -replace ',\s*<No file>', '').Trim() }) -join ' < ')
    } catch { return '' }
}
function Write-AuditLog([string]$text) {
    try {
        $dir = Split-Path -Parent $auditFile
        if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $line = '{0:yyyy-MM-dd HH:mm:ss}  {1}\{2}  @{3}  [{4}]  {5}' -f (Get-Date), $env:USERDOMAIN, $env:USERNAME, $env:COMPUTERNAME, $RoleName, $text
        Add-Content -LiteralPath $auditFile -Value $line -Encoding UTF8
    } catch { }
}

# Slika (ili drugi binarni sadrzaj) kao byte[]. PAZNJA: niz bajtova se ne smije vracati kroz $( ... ) ni bez zareza -
# PowerShell bi ga "razmotao" u object[] (pa slika vise nije prepoznata). Zato: return , $niz.
function Get-ByteArray($v) {
    if ($v -is [byte[]] -and $v.Length -gt 0) { return , ([byte[]]$v) }
    return $null
}

# Folder u kome su Cer IT 3.14 / 3.15 cuvali problemi.json i kontakti.json (config.ini [Podaci] Folder, podrazumijevano
# %APPDATA%\CerIT\Podaci). Od 3.16 podaci su u bazi; folder se koristi samo za jednokratni prenos starih podataka.
$CerDataDirDefault = Join-Path $cfgDir 'Podaci'

function Get-CerDataDir {
    $d = [Environment]::ExpandEnvironmentVariables(([string]$state.IniSaved['Podaci/Folder']).Trim())
    if (-not $d) { $d = $CerDataDirDefault }
    return $d
}
