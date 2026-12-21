
# ---------- Dugme X za brisanje vrijednosti u poljima pretrage ----------
# Polje se u prozoru "umota" u Grid sa malim dugmetom X desno (vidi se samo kad u polju ima teksta).
function Add-OClearButton($tb, $win = $null) {
    if ($tb -isnot [System.Windows.Controls.TextBox]) { return }        # samo polja za tekst (3.32.0: ComboBox nema TextChanged)
    if ($null -eq $win) { $win = $oWin }
    $parent = $tb.Parent
    if ($null -eq $parent -or $parent -isnot [System.Windows.Controls.Panel]) { return }
    $idx = $parent.Children.IndexOf($tb)
    $g = New-Object System.Windows.Controls.Grid
    foreach ($dp in @([System.Windows.Controls.Grid]::RowProperty, [System.Windows.Controls.Grid]::ColumnProperty,
                      [System.Windows.Controls.Grid]::RowSpanProperty, [System.Windows.Controls.Grid]::ColumnSpanProperty)) {
        $g.SetValue($dp, $tb.GetValue($dp))
    }
    $g.Margin = $tb.Margin
    $tb.Margin = New-Object System.Windows.Thickness(0)
    if (-not [double]::IsNaN($tb.Width)) {                 # polje fiksne sirine: omotac preuzima sirinu i poravnanje
        $g.Width = $tb.Width; $g.HorizontalAlignment = $tb.HorizontalAlignment
        $tb.Width = [double]::NaN; $tb.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Stretch
    }
    $parent.Children.RemoveAt($idx)
    [void]$g.Children.Add($tb)
    $b = New-Object System.Windows.Controls.Button
    $b.Style = $win.FindResource('IconButton')
    $b.Content = [string][char]0xE711
    $b.ToolTip = 'Obriši vrijednost'
    $b.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
    if ($tb.AcceptsReturn) {
        $b.VerticalAlignment = [System.Windows.VerticalAlignment]::Top
        $b.Margin = New-Object System.Windows.Thickness(0, 4, 6, 0)
    } else {
        $b.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $b.Margin = New-Object System.Windows.Thickness(0, 0, 4, 0)
    }
    $b.Visibility = $(if ($tb.Text) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
    $b.Tag = $tb
    $tb.Tag = $b
    $p = $tb.Padding
    $tb.Padding = New-Object System.Windows.Thickness($p.Left, $p.Top, 34, $p.Bottom)
    [void]$g.Children.Add($b)
    $parent.Children.Insert($idx, $g)
    $b.Add_Click({ param($s, $e) $s.Tag.Clear(); [void]$s.Tag.Focus() })
    $tb.Add_TextChanged({
        param($s, $e)
        $s.Tag.Visibility = $(if ($s.Text) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
    })
}
foreach ($tb in @($oaSearch, $oaClass, $oaProd, $oaBrand, $oaIds, $odBuyer, $odIssuer, $odClerk, $odCd, $odKeys, $odIdents, $ocIdent, $ocName, $ocUser,
                  $ooTypes, $ooBuyer, $ooWh, $ooKeys, $owIds, $odTypesSearch, $oiMin, $oiMax, $oiIds, $oiClass)) {
    Add-OClearButton $tb
}

# ---------- Spisak ID-eva artikala (3.43.0): lijepljenje, dugme Prosiri i prozor sa formaterom ----------
# Polja Samo ovi ID-evi (Artikli), Webshop i Slike (po identima): zalijepljeni tekst se ocisti - ostaju samo ispravni ID-evi
# (Get-CerIdentList), bez duplikata, odvojeni zarezom; dugme dolje desno u polju otvara veliko polje (jedan po redu) sa
# formatiranjem, sortiranjem i provjerom u bazi. Kucanje se ne mijenja; pretraga takodje uzima samo ispravne ID-eve.
$idsXaml = Get-CerText 'xaml\ids.xaml'
$state.IdBoxes = @{}
$state.IdDlg = $null
function Register-CerIdentBox($tb, $status, [string]$title, $win = $null) {
    if ($null -eq $tb) { return }
    if ($null -eq $win) { $win = $oWin }
    $state.IdBoxes[(Get-CerId $tb)] = @{ Tb = $tb; Status = $status; Title = $title }
    [System.Windows.DataObject]::AddPastingHandler($tb, [System.Windows.DataObjectPastingEventHandler]{ param($s, $e) Invoke-CerIdentPasteEvent $s $e })
    # dugme Prosiri: dolje desno u omotacu polja (X za brisanje je gore desno, Add-OClearButton)
    if ($tb.Tag -is [System.Windows.Controls.Button] -and $tb.Parent -is [System.Windows.Controls.Grid]) {
        $b = New-Object System.Windows.Controls.Button
        $b.Style = $win.FindResource('IconButton')
        $b.Width = 22; $b.Height = 22; $b.FontSize = 10
        $b.Content = [string][char]0xE740
        $b.ToolTip = 'Proširi: veće polje za spisak ID-eva (formatiranje, sortiranje, provjera u bazi)'
        $b.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right
        $b.VerticalAlignment = [System.Windows.VerticalAlignment]::Bottom
        $b.Margin = New-Object System.Windows.Thickness(0, 0, 9, 3)
        $b.Tag = $tb
        [void]$tb.Parent.Children.Add($b)
        $b.Add_Click({ param($s, $e) Show-CerIdentDialog $s.Tag })
    }
}
# zamjena cijelog teksta polja kao izmjena koju Ctrl+Z vraca
function Set-CerIdentBoxText($tb, [string]$text) {
    $tb.SelectAll()
    $tb.SelectedText = $text
    $tb.CaretIndex = $tb.Text.Length
    try { $tb.ScrollToEnd() } catch { }
}
# Ctrl+V / Zalijepi u polje sa spiskom ID-eva (malo polje ili veliko u prozoru Prosiri)
function Invoke-CerIdentPasteEvent($tb, $e) {
    $dlg = ($null -ne $state.IdDlg -and [object]::ReferenceEquals($state.IdDlg.Text, $tb))
    $box = $state.IdBoxes[(Get-CerId $tb)]
    if (-not $dlg -and ($null -eq $box -or -not [object]::ReferenceEquals($box.Tb, $tb))) { return }
    $txt = ''
    try {
        if (-not $e.SourceDataObject.GetDataPresent([System.Windows.DataFormats]::UnicodeText, $true)) { return }
        $txt = [string]$e.SourceDataObject.GetData([System.Windows.DataFormats]::UnicodeText, $true)
    } catch { return }
    if (-not $txt) { return }
    $e.CancelCommand()
    $status = $(if ($dlg) { $state.IdDlg.Bad } else { $box.Status })
    try {
        $before = $tb.Text.Remove($tb.SelectionStart, $tb.SelectionLength)
        $old = Get-CerIdentList $before
        $new = Get-CerIdentList $txt
        $bad = Format-CerShortList $new.Bad 12
        if ($new.Ids.Count -eq 0) {
            if ($null -ne $status) {
                Set-Msg $status ('U zalijepljenom tekstu nema ispravnih ID-eva' + $(if ($new.Bad.Count) { " (nije ID: $bad)" } else { '' }) + '.') 'err'
                Show-Visible $status $true
            }
            return
        }
        $all = Get-CerIdentList ($before + "`r`n" + $txt)
        Set-CerIdentBoxText $tb (Format-CerIdentText $all.Ids $dlg)
        $add = $all.Ids.Count - $old.Ids.Count
        $msg = "Zalijepljeno: $($new.Ids.Count) $(if ($new.Ids.Count -eq 1) { 'ID' } else { 'ID-eva' })" +
               $(if ($add -ne $new.Ids.Count) { " (novih $add, ostali su već u spisku)" } else { '' }) +
               $(if ($new.Dup) { ", duplikata preskočeno: $($new.Dup)" } else { '' }) + " - u spisku ukupno $($all.Ids.Count)." +
               $(if ($new.Bad.Count) { "    Zanemareno, nije ID ($($new.Bad.Count)): $bad" } else { '' })
        if ($null -ne $status) { Set-Msg $status $msg 'text'; Show-Visible $status $true }
        if ($dlg) { $state.IdDlg.Note = $msg }
    } catch {
        if ($null -ne $status) { Set-Msg $status ('Lijepljenje nije uspjelo: ' + $_.Exception.Message) 'err'; Show-Visible $status $true }
    }
}

# ---------- prozor Prosiri: veliko polje, jedan ID po redu ----------
function Update-CerIdentDlgInfo {
    $d = $state.IdDlg
    if ($null -eq $d) { return }
    $r = Get-CerIdentList $d.Text.Text
    $np = 0; foreach ($v in $r.Ids) { if ($v.Contains('%')) { $np++ } }
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add("Ispravnih ID-eva: $($r.Ids.Count - $np)")
    if ($np) { [void]$parts.Add("obrazaca sa %: $np") }
    if ($r.Dup) { [void]$parts.Add("duplikata: $($r.Dup)") }
    if ($r.Bad.Count) { [void]$parts.Add("nije ID: $($r.Bad.Count)") }
    $d.Info.Text = ($parts -join '   ·   ')
    # ID-evi kojih nema u bazi (zadnja provjera), samo oni koji su jos u spisku
    $cur = @{}; foreach ($v in $r.Ids) { $cur[$v.ToUpperInvariant()] = $true }
    $miss = @($d.Miss | Where-Object { $cur.ContainsKey($_.ToUpperInvariant()) })
    $cur2 = @{}; foreach ($v in $miss) { $cur2[$v.ToUpperInvariant()] = $true }
    $d.RemoveMiss.IsEnabled = ($miss.Count -gt 0)
    $d.RemoveMiss.Content = $(if ($miss.Count -gt 0) { "Ukloni nepostojeće ($($miss.Count))" } else { 'Ukloni nepostojeće' })
    $lines = New-Object System.Collections.ArrayList
    if ($r.Bad.Count) { [void]$lines.Add("Nije ID, ne ide u polje ($($r.Bad.Count)): " + (Format-CerShortList $r.Bad 15) + '  -  Formatiraj ih uklanja.') }
    if ($miss.Count) { [void]$lines.Add("Nema u šifarniku artikala ($($miss.Count)): " + (Format-CerShortList $miss 15)) }
    if ($d.Known.Count -gt 0 -and $r.Ids.Count -gt 0) {
        $nok = 0; $nnew = 0
        foreach ($v in $r.Ids) {
            if ($v.Contains('%')) { continue }
            $k = $v.ToUpperInvariant()
            if ($d.Known.ContainsKey($k)) { $nok++ } elseif (-not $cur2.ContainsKey($k)) { $nnew++ }
        }
        if ($nnew -gt 0) { [void]$lines.Add("Još nije provjereno u bazi: $nnew (Provjeri u bazi).") }
        elseif ($miss.Count -eq 0) { [void]$lines.Add("Svi ID-evi postoje u šifarniku artikala ($nok).") }
    }
    if ($lines.Count -eq 0 -and $d.Note) { [void]$lines.Add($d.Note) }
    if ($lines.Count -gt 0) {
        Set-Msg $d.Bad ($lines -join "`r`n") $(if ($miss.Count -or $r.Bad.Count) { 'warn' } else { 'muted' }) -NoToast
        Show-Visible $d.Bad $true
    } else { Show-Visible $d.Bad $false }
}
# Formatiraj (i Sortiraj): samo ispravni ID-evi, bez duplikata, jedan po redu
function Invoke-CerIdentDlgFormat([bool]$sort) {
    $d = $state.IdDlg
    $r = Get-CerIdentList $d.Text.Text
    $ids = @($r.Ids)
    if ($sort) {
        $ids = @($ids | Sort-Object @{ Expression = { if ($_ -match '^\d+$') { 0 } else { 1 } } }, @{ Expression = { if ($_ -match '^\d+$') { $_.PadLeft(16, '0') } else { $_.ToUpperInvariant() } } })
    }
    Set-CerIdentBoxText $d.Text (Format-CerIdentText $ids $true)
    $d.Note = "Formatirano: $($ids.Count) $(if ($ids.Count -eq 1) { 'ID' } else { 'ID-eva' })" + $(if ($sort) { ', poređano' } else { '' }) +
              $(if ($r.Dup) { ", uklonjeno duplikata: $($r.Dup)" } else { '' }) +
              $(if ($r.Bad.Count) { ", uklonjeno (nije ID): " + (Format-CerShortList $r.Bad 12) } else { '' }) + '.'
    Update-CerIdentDlgInfo
    [void]$d.Text.Focus()
}
# Provjeri u bazi: koji tacni ID-evi postoje u tHE_SetItem; postojeci se upisu kako su u sifarniku (velika / mala slova)
function Invoke-CerIdentDlgCheck {
    $d = $state.IdDlg
    $r = Get-CerIdentList $d.Text.Text
    $exact = New-Object System.Collections.ArrayList
    foreach ($v in $r.Ids) { if (-not $v.Contains('%')) { [void]$exact.Add($v) } }
    if ($exact.Count -eq 0) { Set-Msg $d.Bad 'Nema ID-eva za provjeru (obrasci sa % se ne provjeravaju).' 'err' -NoToast; Show-Visible $d.Bad $true; return }
    $conn = Get-OConn $d.Bad
    if ($null -eq $conn) { Show-Visible $d.Bad $true; return }
    Set-Busy $d.Win $true
    try {
        Invoke-OSql $conn $sqlOpIdentCheck @{ '@ids' = (New-OXmlParam $exact) } 'table' 120
        $real = @{}
        foreach ($row in $state.ORes.Tables[0].Rows) {
            if ($row['Pravi'] -isnot [System.DBNull]) { $real[([string]$row['Ident']).ToUpperInvariant()] = ([string]$row['Pravi']).Trim() }
        }
        $d.Known.Clear()
        foreach ($k in $real.Keys) { if ($real[$k]) { $d.Known[$real[$k].ToUpperInvariant()] = $true; $d.Known[$k] = $true } }
        $d.Miss.Clear()
        $out = New-Object System.Collections.ArrayList
        foreach ($v in $r.Ids) {
            $k = $v.ToUpperInvariant()
            if ($v.Contains('%')) { [void]$out.Add($v) }
            elseif ($real.ContainsKey($k) -and $real[$k]) { [void]$out.Add($real[$k]) }
            else { [void]$out.Add($v); [void]$d.Miss.Add($v) }
        }
        $d.Note = ''
        Set-CerIdentBoxText $d.Text (Format-CerIdentText $out $true)
        Update-CerIdentDlgInfo
    }
    catch { Set-Msg $d.Bad ('Provjera nije uspjela: ' + $_.Exception.Message) 'err' -NoToast; Show-Visible $d.Bad $true }
    finally { Set-Busy $d.Win $false }
}
function Remove-CerIdentDlgMiss {
    $d = $state.IdDlg
    $gone = @{}; foreach ($v in $d.Miss) { $gone[$v.ToUpperInvariant()] = $true }
    $r = Get-CerIdentList $d.Text.Text
    $keep = @($r.Ids | Where-Object { -not $gone.ContainsKey($_.ToUpperInvariant()) })
    $n = $r.Ids.Count - $keep.Count
    $d.Miss.Clear()
    Set-CerIdentBoxText $d.Text (Format-CerIdentText $keep $true)
    $d.Note = "Uklonjeno ID-eva kojih nema u šifarniku: $n. U spisku: $($keep.Count)."
    Update-CerIdentDlgInfo
    [void]$d.Text.Focus()
}
function Complete-CerIdentDlg {
    $d = $state.IdDlg
    $r = Get-CerIdentList $d.Text.Text
    $d.Result = (Format-CerIdentText $r.Ids $false)
    $d.Count = $r.Ids.Count
    $d.Ok = $true
    $d.Win.Close()
}
function Show-CerIdentDialog($tb) {
    $box = $state.IdBoxes[(Get-CerId $tb)]
    if ($null -eq $box) { return }
    $owner = [System.Windows.Window]::GetWindow($tb)
    $w = New-WpfWindow $idsXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $d = @{ Win = $w; Tb = $tb; Text = $w.FindName('IdText'); Info = $w.FindName('IdInfo'); Bad = $w.FindName('IdBad'); RemoveMiss = $w.FindName('IdRemoveMiss')
            Miss = (New-Object System.Collections.ArrayList); Known = @{}; Note = ''; Timer = $null; Ok = $false; Result = ''; Count = 0 }
    $state.IdDlg = $d
    if ($box.Title) { $w.FindName('IdTitle').Text = $box.Title; $w.Title = 'Cer IT - ' + $box.Title }
    # sadrzaj polja jedan po redu, kako je upisan (sto nije ID vidi se ispod polja; Formatiraj ga uklanja)
    $d.Text.Text = ((@($tb.Text -split '[\s,;]+' | Where-Object { $_ })) -join "`r`n")
    [System.Windows.DataObject]::AddPastingHandler($d.Text, [System.Windows.DataObjectPastingEventHandler]{ param($s, $e) Invoke-CerIdentPasteEvent $s $e })
    $d.Timer = New-Object System.Windows.Threading.DispatcherTimer
    $d.Timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $d.Timer.Add_Tick({ if ($null -ne $state.IdDlg) { $state.IdDlg.Timer.Stop(); Update-CerIdentDlgInfo } })
    $d.Text.Add_TextChanged({ if ($null -ne $state.IdDlg -and $null -ne $state.IdDlg.Timer) { $state.IdDlg.Timer.Stop(); $state.IdDlg.Timer.Start() } })
    $w.FindName('IdFormat').Add_Click({ Invoke-CerIdentDlgFormat $false })
    $w.FindName('IdSort').Add_Click({ Invoke-CerIdentDlgFormat $true })
    $w.FindName('IdCheck').Add_Click({ Invoke-CerIdentDlgCheck })
    $d.RemoveMiss.Add_Click({ Remove-CerIdentDlgMiss })
    $w.FindName('IdClear').Add_Click({ $state.IdDlg.Miss.Clear(); $state.IdDlg.Known.Clear(); $state.IdDlg.Note = ''; Set-CerIdentBoxText $state.IdDlg.Text ''; [void]$state.IdDlg.Text.Focus() })
    $w.FindName('IdOk').Add_Click({ Complete-CerIdentDlg })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Return' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { Complete-CerIdentDlg; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ $t = $state.IdDlg.Text; [void]$t.Focus(); $t.CaretIndex = $t.Text.Length; Update-CerIdentDlgInfo })
    try { [void]$w.ShowDialog() }
    finally {
        if ($null -ne $d.Timer) { $d.Timer.Stop() }
        $state.IdDlg = $null
    }
    if ($d.Ok) {
        Set-CerIdentBoxText $tb $d.Result
        [void]$tb.Focus()
        if ($null -ne $box.Status) { Set-Msg $box.Status "Spisak ID-eva: $($d.Count) u polju." 'muted' }
    }
}
Register-CerIdentBox $oaIds $oaStatus 'Samo ovi ID-evi'
Register-CerIdentBox $owIds $owStatus 'Webshop - spisak ID-eva'
Register-CerIdentBox $oiIds $oiStatus 'Slike - spisak ID-eva'

$artXaml = Get-CerText 'xaml\art.xaml'

$sqlOpPicFind = Get-CerText 'sql\OpPicFind.sql'
# [READ] Uvoz slika (3.44.0): artikli za identa iz naziva fajlova
$sqlOpPicImpCheck = Get-CerText 'sql\OpPicImpCheck.sql'

# [READ] jedan artikal (prozor artikla): podaci, barkodovi, atributi (svi iz sifarnika), zaliha po objektima
$sqlOpArtOne = Get-CerText 'sql\OpArtOne.sql'

# [READ] postojece vrijednosti polja po zelji (__COL__ = acFieldSA..SJ iz $ArtFieldDefs, nikad korisnicki tekst)
$sqlOpFieldVals = Get-CerText 'sql\OpFieldVals.sql'
