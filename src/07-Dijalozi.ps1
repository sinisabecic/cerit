# =====================================================================
#  PROZORI ZA POTVRDU I OBAVJESTENJE (4.2.0: novi izgled)
# =====================================================================
# Kartica na zatamnjenom prozoru (kao modalni prozori u Windows 11 i na webu): ikonica u krugu pokazuje vrstu radnje (odjava,
# brisanje, iskljucivanje, slanje, upozorenje, pitanje, informacija, greska, uspjeh), naslov imenuje radnju, opis kaze posljedicu,
# dugmad su desno - Otkazi tiho, radnja u boji (crveno za opasne radnje). Enter i Esc = Otkazi (sigurniji izbor); klik van kartice
# samo protrese karticu (prozor ostaje otvoren). Bez vlasnika (ili kad vlasnik nije prikazan) - samo kartica na sredini ekrana.
# Ikonice: Lucide (ISC licenca, resursi\Lucide-LICENSE.txt).
$dialogXaml = Get-CerText 'xaml\dialog.xaml'
$CerDlgIcons = @{
    'trash-2' = 'M10 11 v6 M14 11 v6 M19 6 v14 a2 2 0 0 1 -2 2 H7 a2 2 0 0 1 -2 -2 V6 M3 6 h18 M8 6 V4 a2 2 0 0 1 2 -2 h4 a2 2 0 0 1 2 2 v2'
    'triangle-alert' = 'M21.73 18 l-8 -14 a2 2 0 0 0 -3.48 0 l-8 14 A2 2 0 0 0 4 21 h16 a2 2 0 0 0 1.73 -3 M12 9 v4 M12 17 h0.01'
    'circle-question-mark' = 'M2 12 A10 10 0 1 0 22 12 A10 10 0 1 0 2 12 Z M9 9.5 a3 2.5 0 0 1 6 0 c0 2 -2 2 -3 3.5 M12 17 h0.01'
    'info' = 'M2 12 A10 10 0 1 0 22 12 A10 10 0 1 0 2 12 Z M12 16 v-4 M12 8 h0.01'
    'circle-check' = 'M2 12 A10 10 0 1 0 22 12 A10 10 0 1 0 2 12 Z M16 9 l-5.5 5.5 L8 12'
    'circle-x' = 'M2 12 A10 10 0 1 0 22 12 A10 10 0 1 0 2 12 Z M15 9 l-6 6 M9 9 l6 6'
    'log-out' = 'M16 17 l5 -5 l-5 -5 M21 12 H9 M9 21 H5 a2 2 0 0 1 -2 -2 V5 a2 2 0 0 1 2 -2 h4'
    'power' = 'M12 2 v10 M18.4 6.6 a9 9 0 1 1 -12.77 0.04'
    'send' = 'M10.03 15.76 a3 3 0 0 0 -1.8 -1.8 l-5.71 -2.08 a1 1 0 0 1 0.1 -1.8 l17 -7 a1 1 0 0 1 1.3 1.3 l-7 17 a1 1 0 0 1 -1.86 -0.04 z M20.7 3.3 L9.34 14.66'
    'save' = 'M15.2 3 a2 2 0 0 1 1.4 0.6 l3.8 3.8 a2 2 0 0 1 0.6 1.4 V19 a2 2 0 0 1 -2 2 H5 a2 2 0 0 1 -2 -2 V5 a2 2 0 0 1 2 -2 z M17 21 v-7 a1 1 0 0 0 -1 -1 H8 a1 1 0 0 0 -1 1 v7 M7 3 v4 a1 1 0 0 0 1 1 h7'
    'rotate-ccw' = 'M3 12 a9 9 0 1 0 9 -9 a9.75 9.75 0 0 0 -6.74 2.74 L3 8 M3 3 v5 h5'
    'lock' = 'M5 11 H19 A2 2 0 0 1 21 13 V20 A2 2 0 0 1 19 22 H5 A2 2 0 0 1 3 20 V13 A2 2 0 0 1 5 11 Z M7 11 V7 a5 5 0 0 1 10 0 v4'
    'play' = 'M5 5 a2 2 0 0 1 3.008 -1.728 l11.997 6.998 a2 2 0 0 1 0.003 3.458 l-12 7 A2 2 0 0 1 5 19 z'
    'download' = 'M12 15 V3 M21 15 v4 a2 2 0 0 1 -2 2 H5 a2 2 0 0 1 -2 -2 v-4 M7 10 l5 5 l5 -5'
    'copy' = 'M10 8 H20 A2 2 0 0 1 22 10 V20 A2 2 0 0 1 20 22 H10 A2 2 0 0 1 8 20 V10 A2 2 0 0 1 10 8 Z M4 16 c-1.1 0 -2 -0.9 -2 -2 V4 c0 -1.1 0.9 -2 2 -2 h10 c1.1 0 2 0.9 2 2'
}
# 4.9.0: ikonice za dugmad (Lucide, 24 x 24); boja prati tekst dugmeta
$CerBtnIcons = @{
    'square-pen' = 'M12 3 H5 a2 2 0 0 0 -2 2 v14 a2 2 0 0 0 2 2 h14 a2 2 0 0 0 2 -2 v-7 M18.375 2.625 a1 1 0 0 1 3 3 l-9.013 9.014 a2 2 0 0 1 -0.853 0.505 l-2.873 0.84 a0.5 0.5 0 0 1 -0.62 -0.62 l0.84 -2.873 a2 2 0 0 1 0.506 -0.852 z'
    'pencil' = 'M21.174 6.812 a1 1 0 0 0 -3.986 -3.987 L3.842 16.174 a2 2 0 0 0 -0.5 0.83 l-1.321 4.352 a0.5 0.5 0 0 0 0.623 0.622 l4.353 -1.32 a2 2 0 0 0 0.83 -0.497 z M15 5 l4 4'
    'chart' = 'M3 3 v16 a2 2 0 0 0 2 2 h16 M18 17 V9 M13 17 V5 M8 17 v-3'
    'import' = 'M12 3 v12 M8 11 l4 4 l4 -4 M8 5 H4 a2 2 0 0 0 -2 2 v10 a2 2 0 0 0 2 2 h16 a2 2 0 0 0 2 -2 V7 a2 2 0 0 0 -2 -2 h-4'
    'export' = 'M12 3 v12 M17 8 l-5 -5 l-5 5 M21 15 v4 a2 2 0 0 1 -2 2 H5 a2 2 0 0 1 -2 -2 v-4'
    'columns' = 'M5 3 h14 a2 2 0 0 1 2 2 v14 a2 2 0 0 1 -2 2 H5 a2 2 0 0 1 -2 -2 V5 a2 2 0 0 1 2 -2 z M9 3 v18 M15 3 v18'
    'search' = 'M3 11 a8 8 0 1 0 16 0 a8 8 0 1 0 -16 0 z M21 21 l-4.3 -4.3'
    'file-plus' = 'M15 2 H6 a2 2 0 0 0 -2 2 v16 a2 2 0 0 0 2 2 h12 a2 2 0 0 0 2 -2 V7 z M14 2 v4 a2 2 0 0 0 2 2 h4 M9 15 h6 M12 12 v6'
    'undo' = 'M9 14 L4 9 l5 -5 M4 9 h10.5 a5.5 5.5 0 0 1 0 11 H11'
    'redo' = 'M15 14 l5 -5 l-5 -5 M20 9 H9.5 a5.5 5.5 0 0 0 0 11 H13'
    'wrap-text' = 'M3 6 h18 M3 12 h15 a3 3 0 1 1 0 6 h-4 M16 16 l-2 2 l2 2 M3 18 h7'
    'list-tree' = 'M21 12 h-8 M21 6 H8 M21 18 h-8 M3 6 v4 c0 1.1 0.9 2 2 2 h3 M3 10 v6 c0 1.1 0.9 2 2 2 h3'
    'fold' = 'M7 20 l5 -5 l5 5 M7 4 l5 5 l5 -5'
    'unfold' = 'M7 15 l5 5 l5 -5 M7 9 l5 -5 l5 5'
    'zoom-in' = 'M3 11 a8 8 0 1 0 16 0 a8 8 0 1 0 -16 0 z M21 21 l-4.35 -4.35 M11 8 v6 M8 11 h6'
    'zoom-out' = 'M3 11 a8 8 0 1 0 16 0 a8 8 0 1 0 -16 0 z M21 21 l-4.35 -4.35 M8 11 h6'
    'maximize' = 'M8 3 H5 a2 2 0 0 0 -2 2 v3 M21 8 V5 a2 2 0 0 0 -2 -2 h-3 M3 16 v3 a2 2 0 0 0 2 2 h3 M16 21 h3 a2 2 0 0 0 2 -2 v-3'
    'minimize' = 'M8 3 v3 a2 2 0 0 1 -2 2 H3 M21 8 h-3 a2 2 0 0 1 -2 -2 V3 M3 16 h3 a2 2 0 0 1 2 2 v3 M16 21 v-3 a2 2 0 0 1 2 -2 h3'
    'chevron-up' = 'M18 15 l-6 -6 l-6 6'
    'chevron-down' = 'M6 9 l6 6 l6 -6'
    'replace' = 'M4 7 h13 M14 4 l3 3 l-3 3 M20 17 H7 M10 14 l-3 3 l3 3'
    'a-small' = 'M4 19 L9.5 6 L15 19 M6 14.5 h7 M17 8 h5'
    'a-large' = 'M4 19 L9.5 6 L15 19 M6 14.5 h7 M17 8 h5 M19.5 5.5 v5'
}
# sadrzaj dugmeta: ikonica (i tekst). Boja linije = TextElement.Foreground sablona dugmeta, pa prati i iskljuceno dugme i temu.
function Set-CerBtnIcon($btn, [string]$icon, [string]$text, [double]$size = 16) {
    if ($null -eq $btn) { return }
    $d = $(if ($CerBtnIcons.ContainsKey($icon)) { $CerBtnIcons[$icon] } else { $CerDlgIcons[$icon] })
    if (-not $d) { if ($text) { $btn.Content = $text }; return }
    $g = New-Object System.Windows.Controls.Grid; $g.Width = 24; $g.Height = 24
    $pa = New-Object System.Windows.Shapes.Path
    $pa.Data = [System.Windows.Media.Geometry]::Parse($d); $pa.StrokeThickness = 2
    $pa.StrokeStartLineCap = 'Round'; $pa.StrokeEndLineCap = 'Round'; $pa.StrokeLineJoin = 'Round'
    $b = New-Object System.Windows.Data.Binding
    $b.Path = [System.Windows.PropertyPath]::new([System.Windows.Documents.TextElement]::ForegroundProperty)
    $b.RelativeSource = [System.Windows.Data.RelativeSource]::new([System.Windows.Data.RelativeSourceMode]::Self)
    [void]$pa.SetBinding([System.Windows.Shapes.Shape]::StrokeProperty, $b)
    [void]$g.Children.Add($pa)
    $vb = New-Object System.Windows.Controls.Viewbox; $vb.Width = $size; $vb.Height = $size; $vb.Child = $g; $vb.VerticalAlignment = 'Center'
    if (-not $text) { $btn.Content = $vb; return }
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
    $vb.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
    $tb = New-Object System.Windows.Controls.TextBlock; $tb.Text = $text; $tb.VerticalAlignment = 'Center'
    [void]$sp.Children.Add($vb); [void]$sp.Children.Add($tb)
    $btn.Content = $sp
}
# vrsta: danger (opasna radnja), confirm (pitanje), info, error, ok; ikonica prema rijecima iz naslova i dugmeta
function Get-CerDlgIcon([string]$kind, [string]$text) {
    if ($kind -eq 'error') { return 'circle-x' }
    if ($kind -eq 'ok') { return 'circle-check' }
    $f = $text.ToLowerInvariant()
    try { $f = ConvertTo-CerFoldRaw $text } catch { }
    if ($kind -eq 'info') { if ($f -match 'uspje|gotovo|zavrsen|sacuvan|poslat|upisan|dodat') { return 'circle-check' }; return 'info' }
    switch -regex ($f) {
        'odjav'                           { return 'log-out' }
        'obris|izbris|ukloni|brisanj'     { return 'trash-2' }
        'iskljuc|deaktiv|ugasi|zaustav'   { return 'power' }
        'zakljuc|blokir|zabran'           { return 'lock' }
        'posalji|e-mail|mejl|email'       { return 'send' }
        'sacuvaj|snimi|upisi'             { return 'save' }
        'vrati|ponisti|odbaci'            { return 'rotate-ccw' }
        'izvrsi|pokreni'                  { return 'play' }
        'azurir|preuzmi|instalir'         { return 'download' }
        'kopir'                           { return 'copy' }
    }
    if ($kind -eq 'danger') { return 'triangle-alert' }
    return 'circle-question-mark'
}
function New-CerDlgIcon([string]$path, $brush) {
    $g = New-Object System.Windows.Controls.Grid; $g.Width = 24; $g.Height = 24
    $pa = New-Object System.Windows.Shapes.Path
    try { $pa.Data = [System.Windows.Media.Geometry]::Parse($path) } catch { return $null }
    $pa.Stroke = $brush; $pa.StrokeThickness = 2
    $pa.StrokeStartLineCap = 'Round'; $pa.StrokeEndLineCap = 'Round'; $pa.StrokeLineJoin = 'Round'
    [void]$g.Children.Add($pa)
    $vb = New-Object System.Windows.Controls.Viewbox; $vb.Width = 20; $vb.Height = 20; $vb.Child = $g
    return $vb
}
# prozor i kontrole (Win, Scrim, Card, Title, Body, Extra, No, Yes, Close...); $dlg.Tag = isti opis (za dogadjaje)
function New-CerDlg($owner, [string]$kind, [string]$title, [string]$body, [string]$yesText) {
    $dlg = New-WpfWindow $dialogXaml
    $d = @{ Win = $dlg; Kind = $kind; Owner = $null }
    foreach ($n in 'Root', 'Scrim', 'Card', 'Halo', 'Badge', 'Icon', 'Title', 'Scroll', 'Body', 'Extra', 'Close', 'No', 'Yes') { $d[$n] = $dlg.FindName('Dlg' + $n) }
    $dlg.Tag = $d
    $dlg.Title = $(if ($title) { $title } else { 'Cer IT' })
    $d.Title.Text = $title
    $d.Body.Text = $body
    if (-not $body) { $d.Scroll.Visibility = 'Collapsed' }
    $d.Yes.Content = $yesText
    # boja prema vrsti: krug (blijedo) i ikonica (puna boja; za pitanje i informaciju - tekst u boji akcenta)
    $key = $(switch ($kind) { 'danger' { 'DangerBrush' } 'error' { 'ErrBrush' } 'ok' { 'OkBrush' } default { 'AccentBrush' } })
    $c = [System.Windows.Media.Colors]::Gray
    $rb = $dlg.TryFindResource($key); if ($rb -is [System.Windows.Media.SolidColorBrush]) { $c = $rb.Color }
    $d.Badge.Fill = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromArgb(0x29, $c.R, $c.G, $c.B))
    $d.Halo.Fill = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.Color]::FromArgb(0x12, $c.R, $c.G, $c.B))
    $ib = $dlg.TryFindResource($(if ($kind -eq 'confirm' -or $kind -eq 'info') { 'AccentTextBrush' } else { $key }))
    if ($ib -isnot [System.Windows.Media.Brush]) { $ib = New-Object System.Windows.Media.SolidColorBrush $c }
    $d.Icon.Content = New-CerDlgIcon $CerDlgIcons[(Get-CerDlgIcon $kind "$yesText $title")] $ib
    if ($kind -eq 'danger') { $d.Yes.Style = $dlg.FindResource('DangerButton') }
    if ($appIcon) { $dlg.Icon = $appIcon }
    if ($owner) { try { $d.Owner = Get-CerOwner $owner; $dlg.Owner = $d.Owner } catch { $d.Owner = $null } }
    $d.No.IsCancel = $true; $d.No.IsDefault = $true          # Esc = Otkazi, Enter = Otkazi (sigurniji izbor)
    $state.DlgResult = $false
    $d.Yes.Add_Click({ param($s, $e) $state.DlgResult = $true; [System.Windows.Window]::GetWindow($s).Close() })
    $d.No.Add_Click({ param($s, $e) $state.DlgResult = $false; [System.Windows.Window]::GetWindow($s).Close() })
    $d.Close.Add_Click({ param($s, $e) $state.DlgResult = $false; [System.Windows.Window]::GetWindow($s).Close() })
    $d.Scrim.Add_MouseLeftButtonDown({ param($s, $e) $w = [System.Windows.Window]::GetWindow($s); if ($null -ne $w) { Invoke-CerDlgNudge $w.Tag } })
    $tg = New-Object System.Windows.Media.TransformGroup
    $d.Sc = New-Object System.Windows.Media.ScaleTransform(1.0, 1.0); $d.Tr = New-Object System.Windows.Media.TranslateTransform(0.0, 0.0)
    $tg.Children.Add($d.Sc); $tg.Children.Add($d.Tr)
    $d.Card.RenderTransform = $tg
    return $d
}
# klik van kartice: kartica se kratko protrese (prozor ceka odgovor)
function Invoke-CerDlgNudge($d) {
    if ($null -eq $d -or $null -eq $d.Tr) { return }
    if (-not (Test-CerAnimOn)) { try { [System.Media.SystemSounds]::Beep.Play() } catch { }; return }
    try {
        $a = New-Object System.Windows.Media.Animation.DoubleAnimationUsingKeyFrames
        $i = 0
        foreach ($v in @(0.0, -9.0, 8.0, -6.0, 4.0, -2.0, 0.0)) {
            [void]$a.KeyFrames.Add((New-Object System.Windows.Media.Animation.LinearDoubleKeyFrame($v, [System.Windows.Media.Animation.KeyTime]::FromTimeSpan([TimeSpan]::FromMilliseconds(55 * $i)))))
            $i++
        }
        $d.Tr.BeginAnimation([System.Windows.Media.TranslateTransform]::XProperty, $a)
    } catch { }
}
# prikaz: prozor preko vlasnika (zatamnjenje cijelog prozora) ili samo kartica na sredini; ulazak - zatamnjenje i kartica iz blagog umanjenja
function Show-CerDlg($d) {
    $dlg = $d.Win; $own = $d.Owner; $fit = $false
    if ($null -ne $own) {
        try {
            if ($own.IsVisible -and $own.WindowState -ne [System.Windows.WindowState]::Minimized -and $own.Content -is [System.Windows.FrameworkElement]) {
                $src = [System.Windows.PresentationSource]::FromVisual($own)
                if ($null -ne $src) {
                    $m = $src.CompositionTarget.TransformFromDevice; $r = $own.Content
                    $p1 = $m.Transform($r.PointToScreen([System.Windows.Point]::new(0, 0)))
                    $p2 = $m.Transform($r.PointToScreen([System.Windows.Point]::new($r.ActualWidth, $r.ActualHeight)))
                    $w = [Math]::Abs($p2.X - $p1.X); $h = [Math]::Abs($p2.Y - $p1.Y)
                    if ($w -ge 360 -and $h -ge 240) {
                        $dlg.Left = [Math]::Min($p1.X, $p2.X); $dlg.Top = [Math]::Min($p1.Y, $p2.Y); $dlg.Width = $w; $dlg.Height = $h; $fit = $true
                        if ($own.WindowState -eq [System.Windows.WindowState]::Normal -and $WinBuild -ge 22000) { $d.Scrim.RadiusX = 8; $d.Scrim.RadiusY = 8 }      # zaobljeni uglovi Windows 11
                        if ($d.Card.Width -gt $w - 40) { $d.Card.Width = [Math]::Max(300, $w - 40) }
                    }
                }
            }
        } catch { $fit = $false }
    }
    if (-not $fit) {
        $d.Scrim.Visibility = 'Collapsed'
        $dlg.SizeToContent = [System.Windows.SizeToContent]::WidthAndHeight
        $dlg.WindowStartupLocation = $(if ($null -ne $own -and $own.IsVisible) { [System.Windows.WindowStartupLocation]::CenterOwner } else { [System.Windows.WindowStartupLocation]::CenterScreen })
    }
    if (Test-CerAnimOn) { $d.Card.Opacity = 0; $d.Scrim.Opacity = 0 }
    $dlg.Add_Loaded({
        param($s, $e)
        $x = $s.Tag
        try {
            $f = $(if ($null -ne $x.FocusEl) { $x.FocusEl } elseif ($x.No.Visibility -eq 'Visible') { $x.No } else { $x.Yes }); [void]$f.Focus()
            if ($x.FocusEl -is [System.Windows.Controls.TextBox]) { $x.FocusEl.SelectAll() }                  # 4.7.0: unos teksta (Show-CerPrompt)
        } catch { }
        if (-not (Test-CerAnimOn)) { return }
        try {
            $x.Scrim.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-CerAnim 0.0 1.0 200))
            $x.Card.BeginAnimation([System.Windows.UIElement]::OpacityProperty, (New-CerAnim 0.0 1.0 180))
            $ea = New-Object System.Windows.Media.Animation.BackEase; $ea.EasingMode = 'EaseOut'; $ea.Amplitude = 0.35
            foreach ($pr in @([System.Windows.Media.ScaleTransform]::ScaleXProperty, [System.Windows.Media.ScaleTransform]::ScaleYProperty)) {
                $a = New-Object System.Windows.Media.Animation.DoubleAnimation(0.94, 1.0, (Get-CerAnimDur 280)); $a.EasingFunction = $ea; $x.Sc.BeginAnimation($pr, $a)
            }
            $t = New-Object System.Windows.Media.Animation.DoubleAnimation(10.0, 0.0, (Get-CerAnimDur 280)); $t.EasingFunction = $ea
            $x.Tr.BeginAnimation([System.Windows.Media.TranslateTransform]::YProperty, $t)
        } catch { $x.Card.Opacity = 1; $x.Scrim.Opacity = 1 }
    })
    [void]$dlg.ShowDialog()
}

function Show-Confirm($owner, [string]$title, [string]$body, [string]$yesText, [bool]$danger) {
    $d = New-CerDlg $owner $(if ($danger) { 'danger' } else { 'confirm' }) $title $body $yesText
    Show-CerDlg $d
    return [bool]$state.DlgResult
}
# 3.46.0: potvrda sa jednom kvacicom ispod teksta (npr. "Iskljuci i SQL login"); vraca @{ Ok; Checked }
function Show-ConfirmCheck($owner, [string]$title, [string]$body, [string]$yesText, [bool]$danger, [string]$checkText, [bool]$checked) {
    $d = New-CerDlg $owner $(if ($danger) { 'danger' } else { 'confirm' }) $title $body $yesText
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.Content = $checkText; $cb.IsChecked = $checked
    $cb.Margin = New-Object System.Windows.Thickness(0, 14, 0, 0)
    [void]$d.Extra.Children.Add($cb)
    Show-CerDlg $d
    return @{ Ok = [bool]$state.DlgResult; Checked = ($cb.IsChecked -eq $true) }
}
# 4.7.0: unos jednog teksta (npr. novi naziv oblika); Enter = potvrdi, Esc = otkazi. Vraca @{ Ok; Text }
function Show-CerPrompt($owner, [string]$title, [string]$body, [string]$label, [string]$value, [int]$maxLen, [string]$yesText) {
    $d = New-CerDlg $owner 'confirm' $title $body $yesText
    $lb = New-Object System.Windows.Controls.TextBlock
    $lb.Text = $label; $lb.Margin = New-Object System.Windows.Thickness(0, 14, 0, 4)
    $lb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    $tb = New-Object System.Windows.Controls.TextBox
    $tb.Text = $value; $tb.MinWidth = 380; $tb.Height = 34; $tb.VerticalContentAlignment = 'Center'
    if ($maxLen -gt 0) { $tb.MaxLength = $maxLen }
    [void]$d.Extra.Children.Add($lb); [void]$d.Extra.Children.Add($tb)
    $d.No.IsDefault = $false; $d.Yes.IsDefault = $true
    $d.FocusEl = $tb
    Show-CerDlg $d
    return @{ Ok = [bool]$state.DlgResult; Text = [string]$tb.Text }
}
# 3.48.0: obavjestenje sa jednim dugmetom (rezultat koraka); $err = greska (crvena ikonica)
function Show-CerInfo($owner, [string]$title, [string]$body, [bool]$err = $false) {
    $d = New-CerDlg $owner $(if ($err) { 'error' } else { 'info' }) $title $body 'U redu'
    if ($err) { $d.Title.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush') }
    $d.Yes.IsDefault = $true; $d.Yes.IsCancel = $true; $d.No.IsDefault = $false; $d.No.IsCancel = $false
    Show-Visible $d.No $false
    Show-CerDlg $d
}
