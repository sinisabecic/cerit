
# =====================================================================
#  PROBLEMI I RJESENJA: baza znanja (tehnicki problemi u kompaniji i rjesenja), tabela dbo._CerIT_Problemi
# =====================================================================
$problemiXaml = Get-CerText 'xaml\problemi.xaml'
$problemXaml  = Get-CerText 'xaml\problem.xaml'
$PrbStatuses  = @('Riješeno', 'Djelimično', 'Otvoreno')
$PrbStatusColors = @{ 'Riješeno' = '#2E9D4F'; 'Djelimično' = '#D97706'; 'Otvoreno' = '#E5484D' }      # boje bedzeva
$PrbFlags     = [ordered]@{ 'Važno' = '#E53935'; 'Prati' = '#FB8C00'; 'Provjereno' = '#43A047' }   # bez zastavice = providno

# ---------- uvoz iz Excela: samo kolone A (R.BR.), B (APP / oblast), C (PROBLEM) i D (RJESENJE); ostale se ne citaju ----------
# Red zaglavlja (u koloni C pise PROBLEM) se preskace; red bez A, B i C a sa D = nastavak rjesenja iz reda iznad.
# Kljuc je broj problema (kolona A): postojeci broj = dopuna tog problema; bez broja (ili broj kojeg nema) = isti problem se
# trazi po oblasti i opisu (Get-PrbKey), inace novi problem. Problem se tako ne duplira.
$PrbTplCols = @(
    @{ H = 'R.BR.';        W = 9;  Max = 0;   F = '';     D = 'Broj problema u Cer IT-u - ključ. Postojeći broj = dopuna tog problema; prazno = novi problem.' },
    @{ H = 'APP / oblast'; W = 22; Max = 200; F = '';     D = 'Aplikacija ili oblast, npr. Outlook, Pantheon, Mreža' },
    @{ H = 'PROBLEM';      W = 60; Max = 0;   F = 'wrap'; D = 'Opis problema (obavezno za novi problem)' },
    @{ H = 'RJEŠENJE';     W = 80; Max = 0;   F = 'wrap'; D = 'Rješenje (novi problem bez rješenja dobija status Otvoreno)' }
)
function ConvertFrom-PrbRows($rows) {
    $res = @{ Items = (New-Object System.Collections.ArrayList) }
    $start = 0
    for ($r = 0; $r -lt [Math]::Min($rows.Count, 30); $r++) {
        if ((ConvertTo-CerSearch (Get-CerCell $rows[$r] 2)) -match '^problem') { $start = $r + 1; break }
    }
    $last = $null
    for ($r = $start; $r -lt $rows.Count; $r++) {
        $row = $rows[$r]
        $no = Get-CerCell $row 0; $app = (Get-CerCell $row 1) -replace '\s{2,}', ' '; $pr = Get-CerCell $row 2; $sol = Get-CerCell $row 3
        if (-not $no -and -not $app -and -not $pr -and -not $sol) { continue }
        if (-not $no -and -not $app -and -not $pr -and $sol -and $null -ne $last) { $last.Rjesenje = ($last.Rjesenje + "`n" + $sol).Trim(); continue }
        $br = $null; $dg = $no -replace '\D', ''
        if ($dg -and $dg.Length -le 9) { $br = [int]$dg }
        $last = [ordered]@{ Br = $br; Oblast = (Get-CerCut $app 200); Problem = $pr; Rjesenje = $sol; Status = $(if ($sol) { 'Riješeno' } else { 'Otvoreno' }); Zastavica = '' }
        [void]$res.Items.Add($last)
    }
    return $res
}
function Write-PrbTemplateXlsx([string]$path) {
    $v = '<dataValidation type="whole" operator="greaterThanOrEqual" errorStyle="warning" allowBlank="1" showErrorMessage="1" errorTitle="R.BR." ' +
         'error="Broj problema je cijeli broj (prazno = novi problem)." sqref="A2:A5000"><formula1>1</formula1></dataValidation>'
    Write-CerTemplateXlsx $path 'Problemi' $PrbTplCols $v 'Uvoz problema i rješenja u Cer IT' 'Popuni list Problemi (od 2. reda) i uvezi ga: Cer IT - Problemi i rješenja - Opcije (⋯) - Uvezi iz Excela.' @(
        '• Ključ je broj problema (kolona A): broj koji postoji u Cer IT-u = dopuna tog problema.',
        '• Bez broja (ili sa brojem kojeg nema): ako ista oblast i problem već postoje, dopunjuje se taj problem; inače se dodaje novi.',
        '• Kod dopune popunjena ćelija zamjenjuje postojeći podatak, a prazna ćelija ne briše ništa.',
        '• Red bez A, B i C, a sa tekstom u D, je nastavak rješenja iz reda iznad.',
        '• Prvi red lista je zaglavlje (u koloni C piše PROBLEM) i ne uvozi se; uvozi se prvi list u fajlu.',
        '• Izmjena postojećih problema: Opcije (⋯) - Izvoz u Excel daje isti raspored kolona - izmijeni i uvezi nazad.')
}
function Save-PrbTemplate { Save-CerTemplate $prWin $prStatus 'Problemi i rješenja - šablon za uvoz.xlsx' 'Sačuvaj šablon za uvoz problema' { param($p) Write-PrbTemplateXlsx $p } 'Popuni list Problemi, pa Opcije (⋯) - Uvezi iz Excela.' }
function Get-PrbKey($oblast, $problem) { return (ConvertTo-CerSearch ("$oblast|$problem")) }

# ---------- tabela (iz baze: dbo._CerIT_Problemi) ----------
$sqlPrbSelect = Get-CerText 'sql\PrbSelect.sql'
$sqlPrbSave   = (Get-CerText 'sql\PrbSave.sql') + "`r`n" + $sqlPrbSelect.TrimEnd() + "`r`nWHERE p.anId = @id;"
$sqlPrbBulk   = Get-CerText 'sql\PrbBulk.sql'
$PrbBulkFields = @('Oblast', 'Problem', 'Rjesenje', 'Status', 'Zastavica', 'Dodato', 'Izmijenjeno', 'Autor')
function New-PrbTable {
    $t = New-Object System.Data.DataTable
    [void]$t.Columns.Add('Id', [int])
    foreach ($c in @('Zastavica', 'Boja', 'Oblast', 'Problem', 'Rjesenje', 'Status', 'StatusBoja', 'StatusBg', 'Dodato', 'Izmijenjeno', 'Autor', 'IzmijenioKo', '_Trazi')) { [void]$t.Columns.Add($c, [string]) }
    [void]$t.Columns.Add('Ver', [long])
    return , $t       # zarez: prazna tabela se inace "razmota" u nista
}
function Set-PrbRow($row, $it) {          # $it = red iz baze (PrbSelect)
    $row['Id'] = [int]$it['Id']
    foreach ($c in @('Zastavica', 'Oblast', 'Problem', 'Rjesenje', 'Status', 'Dodato', 'Izmijenjeno', 'Autor', 'IzmijenioKo')) { $row[$c] = [string]$it[$c] }
    $row['Ver'] = [long]$it['Ver']
    $s = [string]$it['Status']
    $row['StatusBoja'] = $(if ($PrbStatusColors.ContainsKey($s)) { $PrbStatusColors[$s] } else { '#8A8F98' })
    $row['StatusBg'] = Get-CerTint $row['StatusBoja']
    $z = [string]$it['Zastavica']
    $row['Boja'] = $(if ($z -and $PrbFlags.Contains($z)) { $PrbFlags[$z] } else { 'Transparent' })
    $row['_Trazi'] = ConvertTo-CerSearch ("{0} {1} {2} {3} {4} {5}" -f $it['Id'], $it['Oblast'], $it['Problem'], $it['Rjesenje'], $it['Status'], $z)
}
# Red u prikazu prema stanju u bazi ($dbRow = $null: zapis vise ne postoji)
function Update-PrbRowFromDb([int]$id, $dbRow) {
    $t = $state.Prb.Table
    $have = @($t.Select("Id = $id"))
    if ($null -eq $dbRow) { foreach ($r in $have) { $t.Rows.Remove($r) }; return }
    if ($have.Count) { Set-PrbRow $have[0] $dbRow } else { $r = $t.NewRow(); Set-PrbRow $r $dbRow; [void]$t.Rows.Add($r) }
}
function Test-PrbReady {
    if ($state.Prb.Loaded) { return $true }
    Set-Msg $prStatus "Tabela $($CerTables.Prb) nije dostupna - pokreni $CerSetupFile na serveru, pa F5." 'err'
    return $false
}
function Import-PrbData([switch]$NoMigrate) {
    $p = $state.Prb
    $conn = Get-CerDbConn $prStatus
    if (-not $conn) { return }
    $res = Read-CerTable $conn $CerTables.Prb $sqlPrbSelect 'p.anId' $prStatus
    if ($null -eq $res) { return }
    $t = New-PrbTable
    if ($res.Exists) { foreach ($dr in $res.Rows.Rows) { $r = $t.NewRow(); Set-PrbRow $r $dr; [void]$t.Rows.Add($r) } }
    $p.Table = $t; $p.Conn = $conn; $p.Loaded = $res.Exists
    $dv = $t.DefaultView; $dv.Sort = 'Id ASC'
    $prGrid.ItemsSource = $dv
    Update-PrbCombos
    Update-PrbFilter
    $prWin.FindName('SubTitlePr').Text = "Baza: $($conn.Server) / $($conn.Database)  ·  $($CerTables.Prb)"
    if (-not $res.Exists) { Set-Msg $prStatus "Tabela $($CerTables.Prb) ne postoji u bazi $($conn.Database). Pokreni $CerSetupFile na serveru (SSMS), pa F5." 'err'; return }
    if ($t.Rows.Count -eq 0 -and -not $NoMigrate) {
        $m = Invoke-CerMigrate $prWin $prStatus 'problemi' 'zapisa' $conn $sqlPrbBulk $PrbBulkFields
        if ($m -is [hashtable]) {
            Import-PrbData -NoMigrate
            Set-Msg $prStatus ("Preneseno u bazu: $($m.N) zapisa" + $(if ($m.Renum) { ' (sa novim brojevima)' }) + '.' +
                               $(if ($m.Arch) { ' Stari fajl je preimenovan u .preneseno.' } else { ' Stari fajl nije mogao biti preimenovan.' })) 'ok'
            return
        }
        if ($m) { return }
    }
    if ($t.Rows.Count -eq 0) { Set-Msg $prStatus 'Još nema zapisa. Uvezi ih iz Excela (Opcije ⋯ - Uvezi iz Excela) ili dodaj novi problem (Ctrl+N).' 'muted' }
    else { Set-Msg $prStatus "Učitano: $($t.Rows.Count) zapisa." 'muted' }
}
function Update-PrbCombos {
    $p = $state.Prb
    $p.Busy = $true
    try {
        $sel = [string]$prCmbArea.SelectedItem
        $prCmbArea.Items.Clear(); [void]$prCmbArea.Items.Add('Sve oblasti')
        foreach ($a in @($p.Table.Rows | ForEach-Object { [string]$_['Oblast'] } | Where-Object { $_ } | Sort-Object -Unique)) { [void]$prCmbArea.Items.Add($a) }
        $prCmbArea.SelectedItem = $(if ($sel -and $prCmbArea.Items.Contains($sel)) { $sel } else { 'Sve oblasti' })
    } finally { $p.Busy = $false }
}
function Update-PrbFilter {
    $p = $state.Prb
    if ($null -eq $p.Table -or $p.Busy) { return }
    $a = [string]$prCmbArea.SelectedItem; $s = [string]$prCmbStatus.SelectedItem; $f = [string]$prCmbFlag.SelectedItem
    $eq = [ordered]@{
        Oblast    = $(if ($a -and $a -ne 'Sve oblasti') { $a } else { $null })
        Status    = $(if ($s -and $s -ne 'Svi statusi') { $s } else { $null })
        Zastavica = $(if ($f -eq 'Bez zastavice') { '' } elseif ($f -and $f -ne 'Sve zastavice') { $f } else { $null })
    }
    try { Set-CerRowFilter $p.Table.DefaultView (Get-CerFilter $prTxtSearch.Text $eq) } catch { Set-CerRowFilter $p.Table.DefaultView '' }
    $prCount.Text = "Prikazano: $($p.Table.DefaultView.Count) od $($p.Table.Rows.Count)"
}
function Get-PrbSelectedRows { return , @($prGrid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row }) }

# ---------- dijalog: novi / izmjena ----------
function Show-PrbDialog($row, [switch]$View) {
    if (-not (Test-PrbReady)) { return }
    $w = New-WpfWindow $problemXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $prWin)
    $d = @{ Win = $w; Ok = $false; View = $false }
    foreach ($n in @('DlgTitle', 'DlgArea', 'DlgAreaPick', 'DlgStatus', 'DlgFlag', 'DlgProblem', 'DlgSolution', 'DlgInfo', 'DlgMsg', 'DlgSave', 'DlgCancel')) { $d[$n] = $w.FindName($n) }
    $state.PrbDlg = $d
    $d.DlgArea.MaxLength = 200
    [void]$d.DlgAreaPick.Items.Add('(izaberi)')
    foreach ($a in @($state.Prb.Table.Rows | ForEach-Object { [string]$_['Oblast'] } | Where-Object { $_ } | Sort-Object -Unique)) { [void]$d.DlgAreaPick.Items.Add($a) }
    $d.DlgAreaPick.SelectedIndex = 0
    foreach ($s in $PrbStatuses) { [void]$d.DlgStatus.Items.Add($s) }
    [void]$d.DlgFlag.Items.Add('Bez zastavice'); foreach ($f in $PrbFlags.Keys) { [void]$d.DlgFlag.Items.Add($f) }
    if ($row) {
        $d.DlgTitle.Text = "Problem br. $($row['Id'])"
        $d.DlgArea.Text = [string]$row['Oblast']; $d.DlgProblem.Text = [string]$row['Problem']; $d.DlgSolution.Text = [string]$row['Rjesenje']
        $d.DlgStatus.SelectedItem = $(if ($PrbStatuses -contains [string]$row['Status']) { [string]$row['Status'] } else { 'Riješeno' })
        $d.DlgFlag.SelectedItem = $(if ([string]$row['Zastavica']) { [string]$row['Zastavica'] } else { 'Bez zastavice' })
        $d.DlgInfo.Text = "Dodato: $($row['Dodato'])$(if ([string]$row['Autor']) { " ($($row['Autor']))" })    ·    Izmijenjeno: $($row['Izmijenjeno'])$(if ([string]$row['IzmijenioKo']) { " ($($row['IzmijenioKo']))" })"
    } else {
        $d.DlgTitle.Text = 'Novi problem'
        $d.DlgStatus.SelectedItem = 'Riješeno'; $d.DlgFlag.SelectedItem = 'Bez zastavice'
        $a = [string]$prCmbArea.SelectedItem; if ($a -and $a -ne 'Sve oblasti') { $d.DlgArea.Text = $a }
    }
    $d.DlgAreaPick.Add_SelectionChanged({ $d = $state.PrbDlg; if ($d.DlgAreaPick.SelectedIndex -gt 0) { $d.DlgArea.Text = [string]$d.DlgAreaPick.SelectedItem; $d.DlgAreaPick.SelectedIndex = 0 } })
    $save = {
        $d = $state.PrbDlg
        if ($d.View) { Set-PrbDlgEdit $d $true; return }          # pregled -> izmjena
        if (-not $d.DlgProblem.Text.Trim()) { Set-Msg $d.DlgMsg 'Upiši problem.' 'err'; [void]$d.DlgProblem.Focus(); return }
        $d.Ok = $true; $d.Win.DialogResult = $true
    }
    $d.DlgSave.Add_Click($save)
    $w.Add_PreviewKeyDown({
        param($sender, $e)
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
        if ($ctrl -and $e.Key -eq 'E' -and $state.PrbDlg.View) { $e.Handled = $true; Set-PrbDlgEdit $state.PrbDlg $true; return }
        if ($ctrl -and ($e.Key -eq 'S' -or $e.Key -eq 'Return') -and -not $state.PrbDlg.View) { $e.Handled = $true; $state.PrbDlg.DlgSave.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }
    })
    $w.Add_ContentRendered({ $d = $state.PrbDlg; if ($d.View) { Set-PrbDlgEdit $d $false } elseif ($d.DlgArea.Text) { [void]$d.DlgProblem.Focus() } else { [void]$d.DlgArea.Focus() } })
    $d.View = [bool]($View -and $row)
    [void]$w.ShowDialog()
    $state.PrbDlg = $null
    if (-not $d.Ok) { return }
    $vals = [ordered]@{ Oblast = ($d.DlgArea.Text.Trim() -replace '\s{2,}', ' '); Problem = $d.DlgProblem.Text.Trim(); Rjesenje = $d.DlgSolution.Text.Trim()
                        Status = [string]$d.DlgStatus.SelectedItem
                        Zastavica = $(if ([string]$d.DlgFlag.SelectedItem -eq 'Bez zastavice') { '' } else { [string]$d.DlgFlag.SelectedItem }) }
    if ($row) { Save-PrbItem ([int]$row['Id']) ([long]$row['Ver']) $vals } else { Save-PrbItem $null $null $vals }
}
# Upis u bazu. Ako je zapis u medjuvremenu izmijenjen na drugom racunaru - pitanje cija verzija ostaje.
function Save-PrbItem($id, $ver, $vals) {
    $p = $state.Prb
    $prm = @{ '@id' = (New-CerIntP $id); '@ver' = (New-CerBigP $ver); '@oblast' = (New-CerNText $vals.Oblast 200); '@problem' = (New-CerNText $vals.Problem -1)
              '@rjesenje' = (New-CerNText $vals.Rjesenje -1); '@status' = (New-CerNText $vals.Status 40); '@zastavica' = (New-CerNText $vals.Zastavica 40)
              '@user' = (New-CerNText $WinUser 128) }
    $res = Invoke-CerSave $p.Conn $sqlPrbSave $prm $prStatus
    if ($null -eq $res) { return }
    if ($res.Rezultat -eq 2) {
        $c = $res.Row
        if (Show-Confirm $prWin 'Izmijenjeno u međuvremenu' ("Problem br. $id je u međuvremenu izmijenio $($c['IzmijenioKo'])$(if ([string]$c['Izmijenjeno']) { " ($($c['Izmijenjeno']))" }).`r`n`r`n" +
                "Sačuvati tvoju verziju preko te izmjene?`r`n(Ne = ostaje verzija iz baze, tvoja izmjena se odbacuje.)") 'Sačuvaj moju' $false) {
            Save-PrbItem $id ([long]$c['Ver']) $vals; return
        }
        Update-PrbRowFromDb $id $c; Update-PrbCombos; Update-PrbFilter
        Set-Msg $prStatus "Zadržana je verzija iz baze (problem br. $id)." 'muted'; return
    }
    if ($res.Rezultat -eq 3) {
        Update-PrbRowFromDb $id $null; Update-PrbCombos; Update-PrbFilter
        Set-Msg $prStatus "Problem br. $id je u međuvremenu obrisan (drugi računar) - izmjena nije sačuvana." 'err'; return
    }
    $nid = [int]$res.Id
    Update-PrbRowFromDb $nid $res.Row
    Update-PrbCombos; Update-PrbFilter
    $prGrid.SelectedItem = @($p.Table.DefaultView | Where-Object { [int]$_['Id'] -eq $nid })[0]
    if ($prGrid.SelectedItem) { $prGrid.ScrollIntoView($prGrid.SelectedItem) }
    Set-Msg $prStatus "Sačuvano: problem br. $nid." 'ok'
}
function Remove-PrbSelected {
    if (-not (Test-PrbReady)) { return }
    $rows = Get-PrbSelectedRows
    if ($rows.Count -eq 0) { Set-Msg $prStatus 'Označi red(ove) za brisanje.' 'err'; return }
    $lines = @($rows | ForEach-Object { "br. $($_['Id'])  $($_['Oblast']):  $(([string]$_['Problem']).Substring(0, [Math]::Min(70, ([string]$_['Problem']).Length)))" })
    if (-not (Show-Confirm $prWin 'Obriši' ("Obrisati $($rows.Count) zapisa iz baze?`r`n`r`n" + (Format-OList $lines 12) + "`r`n`r`nBrisanje se ne može poništiti.") 'Obriši' $true)) { return }
    $ids = @($rows | ForEach-Object { [int]$_['Id'] })
    $n = Remove-CerRows $state.Prb.Conn $CerTables.Prb $ids $prStatus
    if ($n -lt 0) { return }
    foreach ($id in $ids) { Update-PrbRowFromDb $id $null }
    Update-PrbCombos; Update-PrbFilter
    Set-Msg $prStatus ("Obrisano: $n" + $(if ($n -lt $ids.Count) { " (ostali su već bili obrisani na drugom računaru)" }) + '.') 'ok'
}
function Get-PrbExportRows {
    $rows = New-Object System.Collections.ArrayList
    foreach ($v in $state.Prb.Table.DefaultView) { [void]$rows.Add(@([string]$v['Id'], [string]$v['Oblast'], [string]$v['Problem'], [string]$v['Rjesenje'], [string]$v['Status'], [string]$v['Zastavica'], [string]$v['Dodato'], [string]$v['Izmijenjeno'])) }
    return , $rows
}
# Izvoz: kolone A-D kao u sablonu (Br., Oblast, Problem, Rjesenje), pa se fajl moze izmijeniti i uvesti nazad
function Export-PrbXlsx([string]$outPath = '') { Export-CerXlsx $prWin ("Problemi_i_rjesenja_{0:yyyyMMdd}.xlsx" -f (Get-Date)) 'Problemi i rješenja' @('R.BR.', 'APP / oblast', 'PROBLEM', 'RJEŠENJE', 'Status', 'Zastavica', 'Dodato', 'Izmijenjeno') (Get-PrbExportRows) $prStatus $outPath }
function Export-PrbPdf([string]$outPath = '') {
    $opt = $null
    $rows = @((Get-PrbExportRows) | ForEach-Object { , @($_[0], $_[1], $_[2], $_[3], $_[4]) })
    if (-not $outPath) { $opt = Show-PdfOptions $prWin 'Problemi i rješenja' $rows.Count 5; if ($null -eq $opt) { return } }
    Export-CerPdf $prWin ("Problemi_i_rjesenja_{0:yyyyMMdd}.pdf" -f (Get-Date)) $(if ($opt) { $opt.Title } else { 'Problemi i rješenja' }) ("Prikazano $($rows.Count) od $($state.Prb.Table.Rows.Count)" + $(if ($prTxtSearch.Text) { "  ·  pretraga: $($prTxtSearch.Text)" })) @('Br.', 'Oblast', 'Problem', 'Rješenje', 'Status') $rows @(0.4, 1.2, 3.0, 4.6, 0.9) $prStatus $outPath $opt
}
# Tekst oznacenih problema (za kopiranje i e-mail)
function Get-PrbText($rows) {
    $parts = foreach ($r in $rows) {
        $sol = ([string]$r['Rjesenje']).Trim()
        ("Problem br. $($r['Id'])" + $(if ([string]$r['Oblast']) { " - $($r['Oblast'])" }) + "`r`n" +
         "Problem: $(([string]$r['Problem']).Trim())`r`n`r`nRješenje:`r`n" + $(if ($sol) { $sol } else { '(još nema rješenja)' })) -replace "`r?`n", "`r`n"
    }
    return (@($parts) -join "`r`n`r`n----------`r`n`r`n")
}
function Copy-PrbText {
    $rows = Get-PrbSelectedRows
    if ($rows.Count -eq 0) { Set-Msg $prStatus 'Označi problem(e) za kopiranje.' 'err'; return }
    try { [System.Windows.Clipboard]::SetText((Get-PrbText $rows)); Set-Msg $prStatus "Kopirano: $(@($rows | ForEach-Object { "br. $($_['Id'])" }) -join ', ') (problem i rješenje)." 'ok' }
    catch { Set-Msg $prStatus ('Međuspremnik nije dostupan: ' + $_.Exception.Message) 'err' }
}
function Send-PrbMail {
    $rows = Get-PrbSelectedRows
    if ($rows.Count -eq 0) { Set-Msg $prStatus 'Označi problem(e) za slanje.' 'err'; return }
    $pt = (([string]$rows[0]['Problem']) -replace '\s+', ' ').Trim()
    $subj = $(if ($rows.Count -eq 1) { "Problem br. $($rows[0]['Id']): " + $pt.Substring(0, [Math]::Min(70, $pt.Length)) } else { "Problemi i rješenja ($($rows.Count))" })
    $r = Send-CerMail @() $subj (Get-PrbText $rows) $prStatus
    if ($r -eq 'cut') { Set-Msg $prStatus 'Tekst je predug za e-mail link - u poruci je skraćen, a cijeli tekst je u međuspremniku (Ctrl+V u poruku).' 'ok' }
    elseif ($r -eq 'ok') { Set-Msg $prStatus 'Otvorena je nova poruka u aplikaciji za e-mail.' 'ok' }
}
# Spisak prikazanih problema (Excel ili PDF) - standardni prozor "Posalji na e-mail" (salje server; prilog se pravi pri slanju)
function Send-PrbListMail([string]$kind) {
    if (-not (Test-PrbReady)) { return }
    $n = $state.Prb.Table.DefaultView.Count
    if ($n -eq 0) { Set-Msg $prStatus 'Nema prikazanih problema za slanje.' 'err'; return }
    $q = $prTxtSearch.Text.Trim()
    $make = $(if ($kind -eq 'pdf') { { param($path, $m) Export-PrbPdf $path; if (-not $state.LastExport) { throw 'PDF nije napravljen.' } } }
              else { { param($path, $m) Write-Xlsx $path 'Problemi i rješenja' @('R.BR.', 'APP / oblast', 'PROBLEM', 'RJEŠENJE', 'Status', 'Zastavica', 'Dodato', 'Izmijenjeno') (Get-PrbExportRows) } })
    Show-MailDialog @{ Title = 'Problemi i rješenja'; Head = 'Pošalji probleme i rješenja na e-mail'; Conn = $state.Prb.Conn; Owner = $prWin; Status = $prStatus; Ext = $kind; Make = $make
                       Info = "Prikazani problemi: $n$(if ($q) { " (pretraga: $q)" }), kao $(if ($kind -eq 'pdf') { 'PDF' } else { 'Excel (isti raspored kao šablon za uvoz)' })."
                       Body = "U prilogu su problemi i rješenja ($n)." }
}
# Dijalog: pregled (Otvori - polja samo za citanje, dugme Izmijeni) ili izmjena
function Set-PrbDlgEdit($d, [bool]$edit) {
    foreach ($n in @('DlgArea', 'DlgProblem', 'DlgSolution')) { $d[$n].IsReadOnly = -not $edit }
    foreach ($n in @('DlgAreaPick', 'DlgStatus', 'DlgFlag')) { $d[$n].IsEnabled = $edit }
    $d.View = -not $edit
    $d.DlgSave.Content = $(if ($edit) { 'Sačuvaj' } else { 'Izmijeni' })
    $d.DlgSave.ToolTip = $(if ($edit) { 'Ctrl+S' } else { 'Pređi na izmjenu (Ctrl+E)' })
    $d.DlgCancel.Content = $(if ($edit) { 'Otkaži' } else { 'Zatvori' })
    if ($edit) { Set-Msg $d.DlgMsg '' 'muted'; [void]$d.DlgProblem.Focus() }
    else { Set-Msg $d.DlgMsg 'Pregled - za promjene klikni Izmijeni (Ctrl+E).' 'muted'; [void]$d.DlgSave.Focus() }
}
# Plan uvoza (za potvrdu): broj iz kolone A, pa ista oblast i problem; dopuna = samo polja koja su u Excelu popunjena i razlikuju se
$PrbLabels = [ordered]@{ Oblast = 'oblast'; Problem = 'problem'; Rjesenje = 'rješenje' }
$sqlPrbImport = Get-CerText 'sql\PrbImport.sql'
function Get-PrbImportPlan($res, $table) {
    $plan = @{ New = (New-Object System.Collections.ArrayList); Upd = (New-Object System.Collections.ArrayList); Same = 0; DupFile = 0; NoBr = 0; NoText = 0
               Payload = (New-Object System.Collections.ArrayList) }
    $byId = @{}; $byKey = @{}
    foreach ($r in $table.Rows) { $byId[[int]$r['Id']] = $r; $k = Get-PrbKey $r['Oblast'] $r['Problem']; if (-not $byKey.ContainsKey($k)) { $byKey[$k] = $r } }
    $seen = @{}
    foreach ($it in $res.Items) {
        $row = $null; $byText = $false
        if ($null -ne $it.Br -and $byId.ContainsKey([int]$it.Br)) { $row = $byId[[int]$it.Br] }
        elseif ($it.Problem -and $byKey.ContainsKey((Get-PrbKey $it.Oblast $it.Problem))) { $row = $byKey[(Get-PrbKey $it.Oblast $it.Problem)]; $byText = $true }
        $sk = $(if ($row) { 'id:' + $row['Id'] } else { 'k:' + (Get-PrbKey $it.Oblast $it.Problem) })
        if ($seen.ContainsKey($sk)) { $plan.DupFile++; continue }
        $seen[$sk] = $true
        if (-not $row) {
            if (-not $it.Problem) { $plan.NoText++; continue }                 # novi problem mora imati opis
            if ($null -ne $it.Br) { $plan.NoBr++ }                             # broj kojeg nema -> novi problem (novi broj)
            [void]$plan.New.Add($it)
            [void]$plan.Payload.Add([ordered]@{ Oblast = $it.Oblast; Problem = $it.Problem; Rjesenje = $it.Rjesenje; Status = $it.Status })
            continue
        }
        $p = [ordered]@{ Id = [int]$row['Id']; Oblast = ''; Problem = ''; Rjesenje = '' }
        $ch = New-Object System.Collections.ArrayList
        foreach ($f in $PrbLabels.Keys) {
            if ($byText -and $f -ne 'Rjesenje') { continue }           # nadjen po oblasti i opisu: oni su isti (razlika samo u slovima / kvacicama)
            $v = [string]$it[$f]
            if ($v -and (ConvertTo-CerNl $v) -cne (ConvertTo-CerNl ([string]$row[$f]))) { $p[$f] = $v; [void]$ch.Add($PrbLabels[$f]) }
        }
        if ($ch.Count) { [void]$plan.Upd.Add(@{ It = $it; Row = $row; Fields = @($ch) }); [void]$plan.Payload.Add($p) } else { $plan.Same++ }
    }
    return $plan
}
function Import-PrbXlsx {
    if (-not (Test-PrbReady)) { return }
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Excel (*.xlsx)|*.xlsx'
    if (-not $ofd.ShowDialog($prWin)) { return }
    try { $x = Read-XlsxRows $ofd.FileName } catch { Set-Msg $prStatus ('Excel se ne može pročitati: ' + $_.Exception.Message) 'err'; return }
    $res = ConvertFrom-PrbRows $x.Rows
    if ($res.Items.Count -eq 0) { Set-Msg $prStatus "U kolonama A-D lista '$($x.Name)' nema problema (A = R.BR., B = APP / oblast, C = PROBLEM, D = RJEŠENJE)." 'err'; return }
    Import-PrbData -NoMigrate                                     # svjeze stanje iz baze prije poredjenja
    if (-not $state.Prb.Loaded) { return }
    $p = $state.Prb
    $plan = Get-PrbImportPlan $res $p.Table
    $sum = "  novih problema: $($plan.New.Count)$(if ($plan.NoBr) { " (od toga $($plan.NoBr) sa brojem kojeg nema - dobijaju novi broj)" })" +
           "`r`n  dopunjuje se postojećih: $($plan.Upd.Count)`r`n  bez promjene: $($plan.Same)" +
           $(if ($plan.DupFile) { "`r`n  isti problem više puta u fajlu (uzet prvi red): $($plan.DupFile)" }) +
           $(if ($plan.NoText) { "`r`n  preskočeno (novi red bez opisa problema): $($plan.NoText)" })
    if ($plan.Payload.Count -eq 0) { Set-Msg $prStatus ("Ništa novo u listu $($x.Name): " + ($sum -replace "`r`n\s*", '; ').Trim('; ')) 'muted'; return }
    $lines = @($plan.Upd | ForEach-Object { $pt = ([string]$_.Row['Problem']) -replace '\s+', ' '; "br. $($_.Row['Id']) $($_.Row['Oblast']) - $($pt.Substring(0, [Math]::Min(45, $pt.Length))): $($_.Fields -join ', ')" })
    if (-not (Show-Confirm $prWin 'Uvoz iz Excela' ("List $($x.Name) u '$([IO.Path]::GetFileName($ofd.FileName))' (kolone A-D):`r`n`r`n$sum" +
            $(if ($lines.Count) { "`r`n`r`nMijenja se:`r`n" + (Format-OList $lines 10) }) +
            "`r`n`r`nKljuč je broj problema (kolona A). Prazne ćelije u Excelu ne brišu postojeće podatke.") 'Uvezi' $false)) { return }
    $r = Invoke-CerImport $p.Conn $sqlPrbImport $plan.Payload @('Id', 'Oblast', 'Problem', 'Rjesenje', 'Status') $null $prStatus
    if ($null -eq $r) { return }
    Import-PrbData -NoMigrate
    Set-Msg $prStatus "Uvoz: dodato $($r.Dodato), dopunjeno $($r.Izmijenjeno)$(if ($plan.Same) { "; bez promjene: $($plan.Same)" })$(if ($plan.DupFile) { "; ponovljeno u fajlu: $($plan.DupFile)" })." 'ok'
}

# ---------- prozor ----------
$prWin = New-WpfWindow $problemiXaml
Add-Chrome $prWin
$prBtnTheme = $prWin.FindName('BtnThemePr'); $prBtnTheme.Add_Click({ Switch-AppTheme })
$prGrid = $prWin.FindName('GridPr'); $prStatus = $prWin.FindName('StatusPr'); $prCount = $prWin.FindName('CountPr')
$prTxtSearch = $prWin.FindName('TxtSearchPr'); $prCmbArea = $prWin.FindName('CmbAreaPr'); $prCmbStatus = $prWin.FindName('CmbStatusPr'); $prCmbFlag = $prWin.FindName('CmbFlagPr')
$state.Prb = @{ Conn = $null; Table = (New-PrbTable); Loaded = $false; Busy = $false }
[void]$prCmbStatus.Items.Add('Svi statusi'); foreach ($s in $PrbStatuses) { [void]$prCmbStatus.Items.Add($s) }; $prCmbStatus.SelectedIndex = 0
foreach ($f in @('Sve zastavice', 'Bez zastavice') + @($PrbFlags.Keys)) { [void]$prCmbFlag.Items.Add($f) }; $prCmbFlag.SelectedIndex = 0
[void]$prCmbArea.Items.Add('Sve oblasti'); $prCmbArea.SelectedIndex = 0
[void]$prGrid.Columns.Add((New-CerDotColumn 'Boja' ''))
[void]$prGrid.Columns.Add((New-CerColumn $prWin 'Id' 'Br.' 0.35 $false 'Center'))
[void]$prGrid.Columns.Add((New-CerColumn $prWin 'Oblast' 'Oblast' 0.9))
[void]$prGrid.Columns.Add((New-CerColumn $prWin 'Problem' 'Problem' 2.2 $true))
[void]$prGrid.Columns.Add((New-CerColumn $prWin 'Rjesenje' 'Rješenje' 3.2 $true))
[void]$prGrid.Columns.Add((New-CerBadgeColumn $prWin 'Status' 'Status' 'StatusBoja' 'StatusBg' 0.75))
[void]$prGrid.Columns.Add((New-CerColumn $prWin 'Izmijenjeno' 'Izmijenjeno' 0.75 $false 'Center'))
$prGrid.Columns[1].SortMemberPath = 'Id'
$state.PrbCols = Enable-CerColumnChooser $prWin $prGrid 'Problemi'
Add-OClearButton $prTxtSearch $prWin
$prTxtSearch.Add_TextChanged({ Update-PrbFilter })
foreach ($c in @($prCmbArea, $prCmbStatus, $prCmbFlag)) { $c.Add_SelectionChanged({ Update-PrbFilter }) }
$prWin.FindName('BtnClearPr').Add_Click({ $state.Prb.Busy = $true; $prTxtSearch.Text = ''; $prCmbArea.SelectedIndex = 0; $prCmbStatus.SelectedIndex = 0; $prCmbFlag.SelectedIndex = 0; $state.Prb.Busy = $false; Update-PrbFilter })
$prWin.FindName('BtnNewPr').Add_Click({ Show-PrbDialog $null })
$prWin.FindName('BtnEditPr').Add_Click({ $r = Get-PrbSelectedRows; if ($r.Count) { Show-PrbDialog $r[0] } else { Set-Msg $prStatus 'Označi red za izmjenu.' 'err' } })
$prWin.FindName('BtnDelPr').Add_Click({ Remove-PrbSelected })
# ---------- meniji: Opcije (⋯) i desni klik na red ----------
$prPopMore = $prWin.FindName('PopMorePr'); $prMnuMore = $prWin.FindName('MnuMorePr')
Initialize-CerMenu $prPopMore $prWin.FindName('BtnMorePr')
Add-CerMenuHeader $prMnuMore 'Uvoz problema'
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE896) 'Preuzmi šablon za uvoz' 'Excel sa kolonama A–D i uputstvom' '' { Save-PrbTemplate })
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE8B5) 'Uvezi iz Excela...' 'Ključ je broj problema: novi se dodaju, postojeći dopunjuju' '' { Import-PrbXlsx })
Add-CerMenuSep $prMnuMore
Add-CerMenuHeader $prMnuMore 'Izvoz (prikazani redovi)'
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE9F9) 'Izvoz u Excel' 'Isti raspored kao šablon - može se izmijeniti i uvesti nazad' '' { Export-PrbXlsx })
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xEA90) 'Izvoz u PDF...' 'Izaberi oblik ispisa (uspravno, položeno...)' '' { Export-PrbPdf })
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE8FD) 'Kolone...' 'Koje kolone tabela prikazuje (i desni klik na zaglavlje)' '' { Show-CerColumnChooser $state.PrbCols $prWin.FindName('BtnMorePr') })
Add-CerMenuSep $prMnuMore
Add-CerMenuHeader $prMnuMore 'Pošalji na e-mail (prikazani redovi)'
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE723) 'Pošalji kao Excel' 'Primaoci iz Kontakata, CC i BCC; šalje server' '' { Send-PrbListMail 'xlsx' })
[void](Add-CerMenuItem $prWin $prPopMore $prMnuMore ([string][char]0xE723) 'Pošalji kao PDF' 'Primaoci iz Kontakata, CC i BCC; šalje server' '' { Send-PrbListMail 'pdf' })
$prPopCtx = $prWin.FindName('PopCtxPr'); $prMnuCtx = $prWin.FindName('MnuCtxPr')
$state.PrbCtx = @{
    Open = (Add-CerMenuItem $prWin $prPopCtx $prMnuCtx ([string][char]0xE8A7) 'Otvori' '' '' { $r = Get-PrbSelectedRows; if ($r.Count) { Show-PrbDialog $r[0] -View } })
    Edit = (Add-CerMenuItem $prWin $prPopCtx $prMnuCtx ([string][char]0xE70F) 'Izmijeni' '' 'Enter' { $r = Get-PrbSelectedRows; if ($r.Count) { Show-PrbDialog $r[0] } })
    Copy = (Add-CerMenuItem $prWin $prPopCtx $prMnuCtx ([string][char]0xE8C8) 'Kopiraj problem i rješenje' '' 'Ctrl+Shift+C' { Copy-PrbText })
    Mail = (Add-CerMenuItem $prWin $prPopCtx $prMnuCtx ([string][char]0xE715) 'Pošalji e-mailom' '' '' { Send-PrbMail })
}
Initialize-CerGridMenu $prGrid $prPopCtx {
    $n = (Get-PrbSelectedRows).Count; $c = $state.PrbCtx
    foreach ($b in @($c.Open, $c.Edit, $c.Copy, $c.Mail)) { Set-CerMenuItemState $b ($n -ge 1) '' }
}
$prWin.FindName('BtnReloadPr').Add_Click({ Import-PrbData })
$prGrid.Add_MouseDoubleClick({ param($s, $e) $r = Get-PrbSelectedRows; if ($r.Count -and $e.OriginalSource -isnot [System.Windows.Controls.Primitives.Thumb]) { Show-PrbDialog $r[0] } })
$prWin.Add_PreviewKeyDown({
    param($s, $e)
    $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
    if ($ctrl -and $e.Key -eq 'N') { $e.Handled = $true; Show-PrbDialog $null; return }
    if ($ctrl -and $e.Key -eq 'F') { $e.Handled = $true; [void]$prTxtSearch.Focus(); $prTxtSearch.SelectAll(); return }
    if ($ctrl -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -and $e.Key -eq 'C') { $e.Handled = $true; Copy-PrbText; return }
    if ($e.Key -eq 'F5') { $e.Handled = $true; Import-PrbData; return }
    if ($e.Key -eq 'Escape' -and $prTxtSearch.IsKeyboardFocusWithin -and $prTxtSearch.Text) { $e.Handled = $true; $prTxtSearch.Text = ''; return }
    if ($prGrid.IsKeyboardFocusWithin) {
        if ($e.Key -eq 'Return' -or $e.Key -eq 'F2') { $e.Handled = $true; $r = Get-PrbSelectedRows; if ($r.Count) { Show-PrbDialog $r[0] }; return }
        if ($e.Key -eq 'Delete') { $e.Handled = $true; Remove-PrbSelected; return }
    }
})
$prWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { return }
    $e.Cancel = $true
    $sender.Hide()
    Show-Home
})

# ---------- Plocica u Launcheru: otvara modul (pri svakom otvaranju podaci se citaju iz baze) ----------
$mBtnPrb.Add_Click({
    if (-not $AnyPerm) { return }
    $first = -not $prWin.IsVisible
    Show-ToolWindow $prWin
    if ($first) { Import-PrbData }
})
