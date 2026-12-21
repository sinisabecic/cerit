
# =====================================================================
#  DIJALOG ZA POTVRDU (Fluent "ContentDialog")
# =====================================================================
$dialogXaml = Get-CerText 'xaml\dialog.xaml'

function Show-Confirm($owner, [string]$title, [string]$body, [string]$yesText, [bool]$danger) {
    $dlg = New-WpfWindow $dialogXaml
    Add-Chrome $dlg
    if ($owner) { $dlg.Owner = (Get-CerOwner $owner) }
    $dlg.FindName('DlgTitle').Text = $title
    $dlg.FindName('DlgBody').Text  = $body
    $yes = $dlg.FindName('DlgYes')
    $no  = $dlg.FindName('DlgNo')
    $yes.Content = $yesText
    if ($danger) { $yes.Style = $dlg.FindResource('DangerButton') }
    $no.IsCancel  = $true       # Esc = Otkazi
    $no.IsDefault = $true       # Enter = Otkazi (sigurniji izbor)
    $state.DlgResult = $false
    $yes.Add_Click({ param($s, $e) $state.DlgResult = $true;  [System.Windows.Window]::GetWindow($s).Close() })
    $no.Add_Click({  param($s, $e) $state.DlgResult = $false; [System.Windows.Window]::GetWindow($s).Close() })
    [void]$dlg.ShowDialog()
    return [bool]$state.DlgResult
}
# 3.46.0: potvrda sa jednom kvacicom ispod teksta (npr. "Iskljuci i SQL login"); vraca @{ Ok; Checked }
function Show-ConfirmCheck($owner, [string]$title, [string]$body, [string]$yesText, [bool]$danger, [string]$checkText, [bool]$checked) {
    $dlg = New-WpfWindow $dialogXaml
    Add-Chrome $dlg
    if ($owner) { $dlg.Owner = (Get-CerOwner $owner) }
    $dlg.FindName('DlgTitle').Text = $title
    $dlg.FindName('DlgBody').Text  = $body
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.Content = $checkText; $cb.IsChecked = $checked
    $cb.Margin = New-Object System.Windows.Thickness(0, 14, 0, 0)
    $sp = $dlg.FindName('DlgTitle').Parent
    if ($sp -is [System.Windows.Controls.Panel]) { [void]$sp.Children.Add($cb) }
    $yes = $dlg.FindName('DlgYes')
    $no  = $dlg.FindName('DlgNo')
    $yes.Content = $yesText
    if ($danger) { $yes.Style = $dlg.FindResource('DangerButton') }
    $no.IsCancel  = $true
    $no.IsDefault = $true
    $state.DlgResult = $false
    $yes.Add_Click({ param($s, $e) $state.DlgResult = $true;  [System.Windows.Window]::GetWindow($s).Close() })
    $no.Add_Click({  param($s, $e) $state.DlgResult = $false; [System.Windows.Window]::GetWindow($s).Close() })
    [void]$dlg.ShowDialog()
    return @{ Ok = [bool]$state.DlgResult; Checked = ($cb.IsChecked -eq $true) }
}
# 3.48.0: obavjestenje sa jednim dugmetom (rezultat koraka); $err = naslov u boji greske
function Show-CerInfo($owner, [string]$title, [string]$body, [bool]$err = $false) {
    $dlg = New-WpfWindow $dialogXaml
    Add-Chrome $dlg
    if ($owner) { $dlg.Owner = (Get-CerOwner $owner) }
    $t = $dlg.FindName('DlgTitle'); $t.Text = $title
    if ($err) { $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush') }
    $dlg.FindName('DlgBody').Text = $body
    $yes = $dlg.FindName('DlgYes'); $no = $dlg.FindName('DlgNo')
    $yes.Content = 'U redu'; $yes.IsDefault = $true; $yes.IsCancel = $true
    Show-Visible $no $false
    $yes.Add_Click({ param($s, $e) [System.Windows.Window]::GetWindow($s).Close() })
    [void]$dlg.ShowDialog()
}
