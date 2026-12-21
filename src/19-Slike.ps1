
# ---------- SLIKE ARTIKALA ----------
$PicFormats = @('JPG', 'PNG', 'GIF', 'BMP', 'WEBP', 'TIFF', 'HEIC', 'AVIF', 'SVG', 'ICO', 'Ostalo', 'Bez slike')
$oiRbSize = $oWin.FindName('RbSizeOP'); $oiRbIds = $oWin.FindName('RbIdsOP')
$oiPanelSize = $oWin.FindName('PanelSizeOP'); $oiPanelIds = $oWin.FindName('PanelIdsOP')
$oiMin = $oWin.FindName('TxtMinOP'); $oiMax = $oWin.FindName('TxtMaxOP'); $oiIds = $oWin.FindName('TxtIdsOP')
$oiFmtPanel = $oWin.FindName('FmtPanelOP'); $oiCmbDim = $oWin.FindName('CmbDimOP'); $oiTW = $oWin.FindName('TxtTWOP'); $oiTH = $oWin.FindName('TxtTHOP')
$oiCmbWeb = $oWin.FindName('CmbWebOP'); $oiBtnReset = $oWin.FindName('BtnResetOP')
$oiGrid = $oWin.FindName('GridOP'); $oiCount = $oWin.FindName('CountOP'); $oiChkUp = $oWin.FindName('ChkUpOP')
$oiBtnSave = $oWin.FindName('BtnSaveOP'); $oiBtnFit = $oWin.FindName('BtnFitOP'); $oiStatus = $oWin.FindName('StatusOP')
$oiBtnFind = $oWin.FindName('BtnFindOP')
$oiClass = $oWin.FindName('TxtClassOP'); $oiCmbAct = $oWin.FindName('CmbActOP'); $oiCmbStock = $oWin.FindName('CmbStockOP')    # 3.44.0
foreach ($n in @('BtnLoadW', 'BtnFindOA', 'BtnFindOP', 'BtnFindOD', 'BtnFindOO')) { $oWin.FindName($n).ToolTip = 'Traži (F5)' }

foreach ($s in @('Sve dimenzije', 'Odstupaju od ciljnih', 'Nisu kvadratne (1:1)', 'Tačno ciljne')) { [void]$oiCmbDim.Items.Add($s) }
foreach ($s in @('Svi', 'Na webshopu (T)', 'Nije na webshopu (F)')) { [void]$oiCmbWeb.Items.Add($s) }
foreach ($s in @('Svi', 'Aktivni', 'Neaktivni')) { [void]$oiCmbAct.Items.Add($s) }
foreach ($s in @('Sve', 'Ima zalihe', 'Bez zalihe')) { [void]$oiCmbStock.Items.Add($s) }
$oiCmbDim.SelectedIndex = 0; $oiCmbWeb.SelectedIndex = 0; $oiCmbAct.SelectedIndex = 0; $oiCmbStock.SelectedIndex = 0
$oiClass.ToolTip = "Tačna klasifikacija, npr. P03-02. Sa % = obrazac, npr. P08-01-% (počinje sa P08-01-).`nViše vrijednosti odvojenih zarezom: P08-01-%, P03-02"
$oiCmbWeb.ToolTip = 'Uslov pretrage (Traži): artikli na webshopu / koji nisu.'
$oiCmbAct.ToolTip = 'Uslov pretrage (Traži): aktivni / neaktivni artikli.'
$oiCmbStock.ToolTip = "Uslov pretrage (Traži): sa zalihom / bez zalihe u objektima izabranim u Artiklima (Zaliha iz objekata).`n" + (Get-OArtWhTip)
$oiTW.Text = [string]$PicSize; $oiTH.Text = [string]$PicSize
$oiIds.ToolTip = 'Jedan ident po redu ili odvojeni zarezom / razmakom. % = bilo šta, npr. 6270%.'
$oiBtnFit.ToolTip = "Označene slike se prave kao JPG ciljnih dimenzija: proporcije se čuvaju, višak bijelo, kvalitet $PicQuality (kao EksportSlika). Original se zamjenjuje u bazi."
$oiBtnSave.ToolTip = 'Originalne slike označenih artikala se snimaju u izabrani folder (ident.jpg, ident.png...).'

# format: kvacice (sve ukljucene) + svi / nijedan
$state.OPFmt = @{}
foreach ($f in $PicFormats) {
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.Content = $f; $cb.IsChecked = $true; $cb.Margin = New-Object System.Windows.Thickness(0, 4, 14, 4); $cb.VerticalAlignment = 'Center'
    $cb.Add_Click({ Set-OPicFilter })
    [void]$oiFmtPanel.Children.Add($cb)
    $state.OPFmt[$f] = $cb
}
$oiFmtAll = New-Object System.Windows.Controls.Button
$oiFmtAll.Content = 'svi / nijedan'; $oiFmtAll.Height = 30; $oiFmtAll.MinHeight = 30; $oiFmtAll.Padding = New-Object System.Windows.Thickness(10, 0, 10, 0)
$oiFmtAll.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
[void]$oiFmtPanel.Children.Add($oiFmtAll)
$oiFmtAll.Add_Click({
    $all = @($PicFormats | Where-Object { $state.OPFmt[$_].IsChecked -eq $true }).Count -eq $PicFormats.Count
    foreach ($f in $PicFormats) { $state.OPFmt[$f].IsChecked = (-not $all) }
    Set-OPicFilter
})

$oiMaster = New-OCheckColumn $oiGrid
Add-OColumns $oiGrid @(
    @{ Path = 'Ident';         Head = 'Ident';           W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';         Head = 'Naziv';           W = 2.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacija'; Head = 'Klasifikacija';   W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Webshop';       Head = 'Webshop';         W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Aktivan';       Head = 'Aktivan';         W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Zaliha';        Head = 'Zaliha';          W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'KB';            Head = 'KB';              W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'Format';        Head = 'Format';          W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Dimenzije';     Head = 'Dimenzije (px)';  W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Kreirao';       Head = 'Kreirao';         W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)

function Get-OPicTarget {
    $tw = 0; $th = 0
    if (-not [int]::TryParse($oiTW.Text.Trim(), [ref]$tw) -or $tw -lt 50 -or $tw -gt 5000) { $tw = $PicSize }
    if (-not [int]::TryParse($oiTH.Text.Trim(), [ref]$th) -or $th -lt 50 -or $th -gt 5000) { $th = $PicSize }
    return @($tw, $th)
}

# Filteri formata i dimenzija (DataView.RowFilter, bez nove pretrage); Webshop je od 3.44.0 uslov pretrage
function Set-OPicFilter {
    $v = $oiGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { Update-OPicCount; return }
    $conds = New-Object System.Collections.ArrayList
    $on = @($PicFormats | Where-Object { $state.OPFmt[$_].IsChecked -eq $true })
    if ($on.Count -eq 0) { [void]$conds.Add("Format = '#'") }
    elseif ($on.Count -lt $PicFormats.Count) { [void]$conds.Add('Format IN (' + (($on | ForEach-Object { "'$_'" }) -join ', ') + ')') }
    $t = Get-OPicTarget
    switch ($oiCmbDim.SelectedIndex) {
        1 { [void]$conds.Add("(W <> $($t[0]) OR Hh <> $($t[1]))") }
        2 { [void]$conds.Add('W <> Hh') }
        3 { [void]$conds.Add("W = $($t[0]) AND Hh = $($t[1])") }
    }
    Set-CerRowFilter $v (($conds | ForEach-Object { "($_)" }) -join ' AND ')
    Update-OEmpty $oiGrid
    Update-OPicCount
}

function Update-OPicCount {
    $v = $oiGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { $oiCount.Text = ''; $oiMaster.IsChecked = $false; return }
    $dt = $v.Table
    $f = $v.RowFilter
    $and = { param($a, $b) if ($a) { "($a) AND ($b)" } else { $b } }
    $num = { param($x) if ($x -is [System.DBNull] -or $null -eq $x) { 0 } else { [double]$x } }
    $shown = $v.Count
    $withImg = & $num $dt.Compute('COUNT(Ident)', (& $and $f 'KB > 0'))
    $mb = (& $num $dt.Compute('SUM(KB)', (& $and $f 'KB > 0'))) / 1024
    $web = & $num $dt.Compute('COUNT(Ident)', (& $and $f "Webshop = 'T'"))
    $chk = Get-OCheckedCount $oiGrid
    $chkF = & $and (& $and $f 'Oznaci = true') 'KB > 0'
    $chkImg = & $num $dt.Compute('COUNT(Ident)', $chkF)
    $chkMb = (& $num $dt.Compute('SUM(KB)', $chkF)) / 1024
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $oiCount.Text = "Prikazano: $shown od $($dt.Rows.Count)  •  sa slikom: $withImg ($($mb.ToString('N2', $en)) MB)  •  Webshop (T): $web" +
                    "`nOznačeno: $chk  •  sa slikom: $chkImg ($($chkMb.ToString('N2', $en)) MB)"
    if ($chk -eq 0) { $oiMaster.IsChecked = $false } elseif ($chk -eq $shown) { $oiMaster.IsChecked = $true } else { $oiMaster.IsChecked = $null }
}

# 3.44.0: uslovi pretrage za oba nacina - klasifikacije, Aktivan, Zaliha (objekti kao u Artiklima), Webshop
function Get-OPicCritParams([bool]$none = $false) {
    $cls = @()
    if (-not $none) { $cls = @($oiClass.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
    $clp = Split-OPatterns $cls
    $sw = Get-OArtStockWh
    return @{
        '@ncl'  = [int]$cls.Count
        '@cle'  = (New-OXmlParam $clp.Exact)
        '@clp'  = (New-OXmlParam $clp.Pats)
        '@akt'  = [int]$(if ($none) { 0 } else { $oiCmbAct.SelectedIndex })
        '@web'  = [int]$(if ($none) { 0 } else { $oiCmbWeb.SelectedIndex })
        '@zal'  = [int]$(if ($none) { 0 } else { $oiCmbStock.SelectedIndex })
        '@sklz' = (New-OXmlParam $sw.List)
        '@zsve' = [int]$sw.All
    }
}
function Update-OPic {
    $conn = Get-OConn
    if ($null -eq $conn) { return }
    $byIds = ($oiRbIds.IsChecked -eq $true)
    $ids = @()
    $minB = $null; $maxB = $null
    if ($byIds) {
        $il = Get-CerIdentList $oiIds.Text               # 3.43.0: samo ispravni ID-evi
        $ids = $il.Ids
        if ($ids.Count -eq 0) { Set-Msg $oiStatus ('Nalijepi bar jedan ident.' + $(if ($il.Bad.Count) { ' U polju nema ispravnih ID-eva (nije ID: ' + (Format-CerShortList $il.Bad 8) + ').' } else { '' })) 'err'; return }
    } else {
        foreach ($p in @(@($oiMin, 'min'), @($oiMax, 'max'))) {
            $t = $p[0].Text.Trim().Replace(',', '.')
            if (-not $t) { continue }
            $kb = 0.0
            if (-not [double]::TryParse($t, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$kb) -or $kb -lt 0) {
                Set-Msg $oiStatus "Neispravna vrijednost u polju $($p[1]) (KB): '$t'." 'err'; return
            }
            if ($p[1] -eq 'min') { $minB = [long][Math]::Ceiling($kb * 1024) } else { $maxB = [long][Math]::Floor($kb * 1024) }
        }
    }
    $ip = Split-OPatterns $ids
    $keep = Get-OKeep $oiGrid 'Ident'
    $state.OPConn = $conn
    Set-Busy $oWin $true
    Set-Msg $oiStatus 'Tražim slike...' 'muted'
    Flush-UI $oWin
    try {
        $prm = @{
            '@mode'  = [int]$(if ($byIds) { 1 } else { 0 })
            '@minB'  = @{ Type = [System.Data.SqlDbType]::BigInt; Value = $minB }
            '@maxB'  = @{ Type = [System.Data.SqlDbType]::BigInt; Value = $maxB }
            '@idx'   = (New-OXmlParam $ip.Exact)
            '@idpat' = (New-OXmlParam $ip.Pats)
        }
        $cp = Get-OPicCritParams
        foreach ($k in $cp.Keys) { $prm[$k] = $cp[$k] }
        Invoke-OSql $conn $sqlOpPicFind $prm 'table' 600
        $dt = $state.ORes.Tables[0]
        [void](Set-OTable $oiGrid $dt 'Ident' $keep 0)
        Set-OPicFilter
        $msg = "Pronađeno: $($dt.Rows.Count) $(if ($byIds) { 'artikala' } else { 'slika' })"
        if ($byIds) {
            $found = @{}
            foreach ($r in $dt.Rows) { $found[([string]$r['Ident']).Trim().ToUpperInvariant()] = $true }
            $miss = @($ip.Exact | Where-Object { -not $found.ContainsKey($_.ToUpperInvariant()) })
            if ($miss.Count -gt 0) { $msg += "    |    nisu pronađeni ($($miss.Count)): " + ((@($miss | Select-Object -First 20)) -join ', ') }
        }
        Set-Msg $oiStatus $msg 'text'
    }
    catch { Set-Msg $oiStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}

# Jedan red poslije izmjene u prozoru artikla
function Update-OPicRow([string]$ident) {
    $v = $oiGrid.ItemsSource
    if ($v -isnot [System.Data.DataView] -or $null -eq $state.OPConn) { return }
    try {
        $prm = @{ '@mode' = 1; '@minB' = @{ Type = [System.Data.SqlDbType]::BigInt; Value = $null }; '@maxB' = @{ Type = [System.Data.SqlDbType]::BigInt; Value = $null }
                  '@idx' = (New-OXmlParam @($ident)); '@idpat' = (New-OXmlParam @()) }
        $cp = Get-OPicCritParams $true                   # jedan red: bez uslova pretrage
        foreach ($k in $cp.Keys) { $prm[$k] = $cp[$k] }
        Invoke-OSql $state.OPConn $sqlOpPicFind $prm 'table' 120
        $nr = $state.ORes.Tables[0]
        if ($nr.Rows.Count -eq 0) { return }
        foreach ($row in $v.Table.Select("Ident = '$($ident.Replace("'", "''"))'")) {
            foreach ($c in @('Naziv', 'Klasifikacija', 'Webshop', 'Aktivan', 'Zaliha', 'KB', 'Format', 'W', 'Hh', 'Dimenzije')) {
                if ($v.Table.Columns[$c].ReadOnly) { $v.Table.Columns[$c].ReadOnly = $false }
                $row[$c] = $nr.Rows[0][$c]
            }
        }
        Update-OPicCount
    } catch { }
}

# Oznaceni (vidljivi) artikli sa slikom
function Get-OPicSelected {
    $all = Get-OChecked $oiGrid                    # ArrayList: kroz varijablu se redovi nabrajaju pojedinacno
    return , @($all | Where-Object { [double]$_['KB'] -gt 0 })
}

# Prilagodi oznacene slike: jedna po jedna (procitaj -> JPG ciljnih dimenzija -> upisi), sa napretkom i prekidom
function Invoke-OPicFit {
    $conn = $state.OPConn
    if ($null -eq $conn) { Set-Msg $oiStatus 'Prvo pretraži slike.' 'err'; return }
    $sel = Get-OPicSelected
    if ($sel.Count -eq 0) { Set-Msg $oiStatus 'Označi bar jednu stavku sa slikom (klik na red, Ctrl+klik, Ctrl+A = sve prikazane).' 'err'; return }
    $t = Get-OPicTarget
    $up = ($oiChkUp.IsChecked -eq $true)
    $msg = "Prilagoditi $($sel.Count) slika na $($t[0]) × $($t[1]) px JPG $(Get-OWhere $conn)?`r`n`r`n" +
           "Proporcije se čuvaju, višak se popunjava bijelom, kvalitet $PicQuality$(if ($up) { ', manje slike se uvećavaju' })." +
           "`r`nSlike koje su već JPG tih dimenzija i manje ostaju kakve jesu.`r`n`r`nOriginali se u bazi zamjenjuju. Za rezervnu kopiju prvo klikni 'Sačuvaj označene u folder'."
    if (-not (Show-Confirm $oWin 'Prilagodi slike' $msg 'Prilagodi' $true)) { return }
    $done = 0; $same = 0; $errs = New-Object System.Collections.ArrayList; $log = New-Object System.Collections.ArrayList
    $state.PicStop = $false
    $state.LoaderHold = $true
    Set-Busy $oWin $true
    Show-OLoader $oWin $true "Prilagođavam 0 / $($sel.Count)..." -Cancelable
    try {
        $i = 0
        foreach ($r in $sel) {
            if ($state.PicStop) { break }
            $i++
            $id = ([string]$r['Ident']).Trim()
            $oWin.FindName('LoaderText').Text = "Prilagođavam $i / $($sel.Count):  $id"
            Flush-UI $oWin
            try {
                Invoke-OSql $conn 'SELECT acPicture FROM dbo.tHE_SetItem WHERE acIdent = @id' @{ '@id' = (New-OVarchar $id 16) } 'scalar' 120
                $bytes = $state.ORes
                if ($bytes -isnot [byte[]] -or $bytes.Length -eq 0) { continue }
                $new = Convert-OImageFit $bytes $t[0] $t[1] $PicQuality $up
                if ([object]::ReferenceEquals($new, $bytes)) { $same++; continue }
                $pp = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $null }
                $pp.Value = $new
                Invoke-OSql $conn ("SET NOCOUNT ON; UPDATE dbo.tHE_SetItem SET acPicture = @pic, adTimeChg = GETDATE(), anUserChg = ISNULL($CerUidSql, anUserChg) WHERE acIdent = @id; SELECT @@ROWCOUNT;") @{ '@id' = (New-OVarchar $id 16); '@pic' = $pp } 'scalar' 120
                $row = $r
                foreach ($c in @('KB', 'Format', 'W', 'Hh', 'Dimenzije')) { if ($row.Table.Columns[$c].ReadOnly) { $row.Table.Columns[$c].ReadOnly = $false } }
                $row['KB'] = [decimal][Math]::Round($new.Length / 1024.0, 2)
                $row['Format'] = 'JPG'; $row['W'] = $t[0]; $row['Hh'] = $t[1]; $row['Dimenzije'] = "$($t[0]) x $($t[1])"
                [void]$log.Add("$id $([Math]::Round($bytes.Length / 1KB))->$([Math]::Round($new.Length / 1KB)) KB")
                $done++
            }
            catch { [void]$errs.Add("$($id): $($_.Exception.Message)") }
        }
    }
    finally {
        $state.LoaderHold = $false
        Show-OLoader $oWin $false
        Set-Busy $oWin $false
    }
    $stopped = $state.PicStop
    if ($done -gt 0) {
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Slike prilagodjene na $($t[0])x$($t[1]) JPG ($done): " + ((@($log | Select-Object -First 300)) -join ' ; '))
    }
    if ($errs.Count -gt 0) { Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Slike - greske ($($errs.Count)): " + ((@($errs | Select-Object -First 50)) -join ' ; ')) }
    Update-OPicCount
    $sum = "Prilagođeno slika: $done" + $(if ($same -gt 0) { ", već ispravne: $same" } else { '' }) + $(if ($stopped) { '  (prekinuto)' } else { '' })
    if ($errs.Count -gt 0) { Set-Msg $oiStatus ("$sum. Greške ($($errs.Count)), izmjena nije upisana za: " + ((@($errs | Select-Object -First 3)) -join ' | ')) 'err' }
    else { Set-Msg $oiStatus "$sum." $(if ($done -gt 0) { 'ok' } else { 'muted' }) }
}

# ======================================================================================================================
#  3.52.0: IZVOZ SLIKA U FOLDER - original iz baze ili obradjene (dimenzije, popunjavanje, format, kvalitet, izostravanje)
#  Dugme "Sacuvaj oznacene u folder..." otvara prozor sa podesavanjima i pregledom prije / poslije (xaml\picExport.xaml).
#  Baza se ne mijenja. WEBP pravi Google-ov cwebp.exe (Windows nema WEBP koder): config.ini [SlikeIzvoz] Cwebp, ili
#  cwebp.exe u folderu Cer IT-a / alati, ili u PATH-u. Podesavanja se pamte u config.ini [SlikeIzvoz].
# ======================================================================================================================
$picExportXaml = Get-CerText 'xaml\picExport.xaml'
$state.PicExpCfg = @{}
if ($ini.ContainsKey('SlikeIzvoz')) { foreach ($k in @($ini['SlikeIzvoz'].Keys)) { $state.PicExpCfg[$k] = [string]$ini['SlikeIzvoz'][$k] } }
$state.PicCwebp = $null
$PicExpModes = @(@('none', 'Bez promjene dimenzija'), @('exact', 'Tačna dimenzija (Š × V)'), @('maxw', 'Maksimalna širina'),
                 @('maxh', 'Maksimalna visina'), @('fit', 'Maksimalna dimenzija (uklopi u Š × V)'))
$PicExpNames = @(@('id', 'Ident  (902058.jpg)'), @('id_naziv', 'Ident - naziv  (902058 - PLAFONJERA LED ... .jpg)'), @('naziv_id', 'Naziv - ident  (PLAFONJERA LED ... - 902058.jpg)'))
# blago izostravanje (3x3, samo boje; alfa ostaje) - C#, prevodi se pri prvoj upotrebi
$CerPicSharpenCs = @'
public static class CerPicSharpen {
    public static void Apply(byte[] px, int w, int h, int stride, double amount) {
        byte[] src = (byte[])px.Clone();
        for (int y = 1; y < h - 1; y++) {
            int row = y * stride;
            for (int x = 1; x < w - 1; x++) {
                int i = row + x * 4;
                for (int c = 0; c < 3; c++) {
                    int k = i + c;
                    int center = src[k];
                    int sum = src[k - 4] + src[k + 4] + src[k - stride] + src[k + stride];
                    double v = center + amount * (4 * center - sum);
                    px[k] = (byte)(v < 0 ? 0 : (v > 255 ? 255 : v));
                }
            }
        }
    }
}
'@
function Initialize-OPicSharpen {
    if ('CerPicSharpen' -as [type]) { return $true }
    try { Add-CerType 'CerPicSharpen' $CerPicSharpenCs; return ('CerPicSharpen' -as [type]) -ne $null } catch { return $false }
}
# cwebp.exe (Google libwebp): '' = nije pronadjen
function Get-OCwebp {
    if ($null -ne $state.PicCwebp) { return [string]$state.PicCwebp }
    $cand = New-Object System.Collections.ArrayList
    $cfg = ([string]$state.PicExpCfg['Cwebp']).Trim()
    if ($cfg) { [void]$cand.Add($cfg) }
    [void]$cand.Add((Join-Path $AppDir 'cwebp.exe')); [void]$cand.Add((Join-Path $AppDir 'alati\cwebp.exe'))
    if ($env:ProgramFiles) { [void]$cand.Add((Join-Path $env:ProgramFiles 'libwebp\bin\cwebp.exe')) }
    $found = ''
    foreach ($c in $cand) { if ($c -and (Test-Path -LiteralPath $c -PathType Leaf)) { $found = [string]$c; break } }
    if (-not $found) { $cmd = Get-Command 'cwebp.exe' -ErrorAction SilentlyContinue | Select-Object -First 1; if ($cmd) { $found = [string]$cmd.Path } }
    $state.PicCwebp = $found
    return $found
}
# izlazni nastavak: izabrani format, ili za "Originalni" ono sto se moze upisati (GIF, ICO -> PNG; HEIC, AVIF -> JPG)
function Get-OPicExpOutExt([string]$fmt, [string]$srcExt, [bool]$webpOk) {
    if ($fmt -ne 'orig') { return $fmt }
    if ($srcExt -in @('jpg', 'png', 'bmp', 'tif')) { return $srcExt }
    if ($srcExt -eq 'webp') { return $(if ($webpOk) { 'webp' } else { 'png' }) }
    if ($srcExt -in @('gif', 'ico')) { return 'png' }
    return 'jpg'
}
# geometrija: platno CW x CH, slika DW x DH na X, Y (crop: X / Y < 0); Pad = ostaje bijela dopuna.
# (PowerShell ne razlikuje velika i mala slova u imenima varijabli: ciljne su $tw / $th, izvorne $sw / $sh)
# 3.53.0: bijela pozadina samo dopunjuje razliku u proporciji - slika uvijek dodiruje dvije ivice platna (nikad bijeli
# okvir oko cijele slike). "Ne povecavaj manje slike" kod tacne dimenzije: slika ostaje svoje velicine, a platno dobija
# proporciju S : V (bijela pozadina: 800 x 600 -> 800 x 800; izrezi: 800 x 600 -> 600 x 600).
function Get-OPicExpGeometry([int]$sw, [int]$sh, $o) {
    $tw = [Math]::Max(1, [int]$o.W); $th = [Math]::Max(1, [int]$o.H)
    $g = @{ CW = $sw; CH = $sh; X = 0; Y = 0; DW = $sw; DH = $sh; Pad = $false }
    if ($o.Mode -eq 'exact') {
        $g.CW = $tw; $g.CH = $th
        if ($o.Fill -eq 'stretch') { $g.DW = $tw; $g.DH = $th; return $g }
        $crop = ($o.Fill -eq 'crop')
        $s = $(if ($crop) { [Math]::Max($tw / [double]$sw, $th / [double]$sh) } else { [Math]::Min($tw / [double]$sw, $th / [double]$sh) })
        if ($o.NoUp -and $s -gt 1) {
            # bez uvecanja: platno proporcije S : V oko slike (dopuna) ili unutar slike (izrez)
            $s = 1.0
            $wide = ([double]$sw * $th -ge [double]$sh * $tw)
            if ($wide -xor $crop) { $g.CW = $sw; $g.CH = [int][Math]::Max(1, [Math]::Round($sw * $th / [double]$tw)) }
            else                  { $g.CH = $sh; $g.CW = [int][Math]::Max(1, [Math]::Round($sh * $tw / [double]$th)) }
            if ($crop) { $g.CW = [Math]::Min($g.CW, $sw); $g.CH = [Math]::Min($g.CH, $sh) } else { $g.CW = [Math]::Max($g.CW, $sw); $g.CH = [Math]::Max($g.CH, $sh) }
        }
        $g.DW = [int][Math]::Max(1, [Math]::Round($sw * $s)); $g.DH = [int][Math]::Max(1, [Math]::Round($sh * $s))
        $g.X = [int][Math]::Floor(($g.CW - $g.DW) / 2.0); $g.Y = [int][Math]::Floor(($g.CH - $g.DH) / 2.0)
        $g.Pad = ($g.DW -lt $g.CW -or $g.DH -lt $g.CH)
        return $g
    }
    $s = 1.0
    if ($o.Mode -eq 'maxw') { $s = $tw / [double]$sw }
    elseif ($o.Mode -eq 'maxh') { $s = $th / [double]$sh }
    elseif ($o.Mode -eq 'fit') { $s = [Math]::Min($tw / [double]$sw, $th / [double]$sh) }
    if ($o.NoUp -and $s -gt 1) { $s = 1.0 }
    $g.DW = [int][Math]::Max(1, [Math]::Round($sw * $s)); $g.DH = [int][Math]::Max(1, [Math]::Round($sh * $s))
    $g.CW = $g.DW; $g.CH = $g.DH
    return $g
}
# naziv fajla bez nastavka: ident / ident - naziv / naziv - ident; zabranjeni znakovi -> _, najvise 150 znakova
function Get-OPicExpFileBase([string]$id, [string]$naziv, [string]$pat) {
    $i = $id.Trim(); $nz = ($naziv -replace '\s+', ' ').Trim()
    $b = $(if ($pat -eq 'id_naziv' -and $nz) { "$i - $nz" } elseif ($pat -eq 'naziv_id' -and $nz) { "$nz - $i" } else { $i })
    $b = ($b -replace '[\\/:\*\?"<>\|\x00-\x1F]', '_').Trim().TrimEnd('.', ' ')
    if ($b.Length -gt 150) { $b = $b.Substring(0, 150).TrimEnd('.', ' ') }
    if (-not $b) { $b = 'slika' }
    if ($b -match '^(CON|PRN|AUX|NUL|COM\d|LPT\d)$') { $b = '_' + $b }
    return $b
}
# putanja bez sudara: isti naziv u istom izvozu ili postojeci fajl (bez "Zamijeni") -> "naziv (2).jpg"
function Get-OPicExpPath([string]$folder, [string]$base, [string]$ext, [bool]$over, $used) {
    $name = "$base.$ext"; $k = 2
    while ($used.Contains($name.ToLowerInvariant()) -or (-not $over -and [System.IO.File]::Exists([System.IO.Path]::Combine($folder, $name)))) { $name = "$base ($k).$ext"; $k++ }
    [void]$used.Add($name.ToLowerInvariant())
    return [System.IO.Path]::Combine($folder, $name)
}
# slika iz baze kao BitmapSource; JPG sa telefona: EXIF orijentacija
function Get-OOrientedBitmap([byte[]]$bytes, [string]$ext) {
    $src = [System.Windows.Media.Imaging.BitmapSource](New-OBitmap $bytes)
    if ($ext -eq 'jpg') {
        try {
            $fr = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.IO.MemoryStream(, $bytes)),
                    [System.Windows.Media.Imaging.BitmapCreateOptions]::DelayCreation, [System.Windows.Media.Imaging.BitmapCacheOption]::None)
            $or = $null
            if ($fr.Metadata -is [System.Windows.Media.Imaging.BitmapMetadata]) { $or = $fr.Metadata.GetQuery('/app1/ifd/{ushort=274}') }
            $angle = $(if ([int]$or -eq 3) { 180 } elseif ([int]$or -eq 6) { 90 } elseif ([int]$or -eq 8) { 270 } else { 0 })
            if ($angle -ne 0) { $src = New-Object System.Windows.Media.Imaging.TransformedBitmap($src, (New-Object System.Windows.Media.RotateTransform($angle))) }
        } catch { }
    }
    return $src
}
# WEBP: PNG -> cwebp.exe (privremeni fajlovi u TEMP, brisu se)
function ConvertTo-OWebp([byte[]]$png, $o) {
    $cw = Get-OCwebp
    if (-not $cw) { throw 'WEBP: nije pronađen cwebp.exe (Google libwebp).' }
    $tmp = [System.IO.Path]::GetTempPath(); $g = [guid]::NewGuid().ToString('N')
    $fin = [System.IO.Path]::Combine($tmp, "cerit_$g.png"); $fout = [System.IO.Path]::Combine($tmp, "cerit_$g.webp")
    try {
        [System.IO.File]::WriteAllBytes($fin, $png)
        $q = [Math]::Min(100, [Math]::Max(1, [int]$o.Q))
        $cargs = $(if ($o.Lossless) { '-lossless -exact -m 4' } else { "-q $q -m 4" }) + " -mt -quiet `"$fin`" -o `"$fout`""
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $cw; $psi.Arguments = $cargs; $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true; $psi.RedirectStandardError = $true
        $p = [System.Diagnostics.Process]::Start($psi)
        $err = $p.StandardError.ReadToEnd()
        if (-not $p.WaitForExit(120000)) { try { $p.Kill() } catch { }; throw 'cwebp: isteklo vrijeme.' }
        if ($p.ExitCode -ne 0 -or -not [System.IO.File]::Exists($fout)) { throw "cwebp: greška $($p.ExitCode) $($err.Trim())" }
        return , [System.IO.File]::ReadAllBytes($fout)
    } finally {
        foreach ($f in @($fin, $fout)) { try { if ([System.IO.File]::Exists($f)) { [System.IO.File]::Delete($f) } } catch { } }
    }
}
function ConvertTo-OPicBytes($bmp, [string]$out, $o) {
    $pf = [System.Windows.Media.PixelFormats]
    $ms = New-Object System.IO.MemoryStream
    if ($out -eq 'jpg') {
        $enc = New-Object System.Windows.Media.Imaging.JpegBitmapEncoder
        $enc.QualityLevel = [Math]::Min(100, [Math]::Max(1, [int]$o.Q))
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($bmp, $pf::Bgr24, $null, 0))))
    } elseif ($out -eq 'bmp') {
        $enc = New-Object System.Windows.Media.Imaging.BmpBitmapEncoder
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($bmp, $pf::Bgr24, $null, 0))))
    } elseif ($out -eq 'tif') {
        $enc = New-Object System.Windows.Media.Imaging.TiffBitmapEncoder
        $enc.Compression = [System.Windows.Media.Imaging.TiffCompressOption]::Lzw
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($bmp, $pf::Bgra32, $null, 0))))
    } else {
        $enc = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
        $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($bmp, $pf::Bgra32, $null, 0))))
    }
    $enc.Save($ms)
    if ($out -eq 'webp') { return , (ConvertTo-OWebp $ms.ToArray() $o) }
    return , $ms.ToArray()
}
# obrada jedne slike: @{ Bytes; Ext; W; H; Note; Orig } (Orig = sacuvan original kakav je u bazi)
function Convert-OPicExport([byte[]]$bytes, $o) {
    $ext = Get-OImageExt $bytes
    $res = @{ Bytes = $bytes; Ext = $(if ($ext -eq 'bin') { 'img' } else { $ext }); W = 0; H = 0; Note = ''; Orig = $true }
    $plain = ($o.Mode -eq 'none' -and $o.Fmt -eq 'orig' -and -not $o.Sharp)
    if ($ext -eq 'svg') { $res.Note = 'SVG se ne obrađuje - sačuvan original'; return $res }
    $src = $null
    try { $src = Get-OOrientedBitmap $bytes $ext }
    catch { if (-not $plain) { $res.Note = 'format se ne može pročitati na ovom računaru - sačuvan original' }; return $res }
    $res.W = $src.PixelWidth; $res.H = $src.PixelHeight
    if ($plain) { return $res }
    $out = Get-OPicExpOutExt $o.Fmt $ext ([bool](Get-OCwebp))
    $g = Get-OPicExpGeometry $src.PixelWidth $src.PixelHeight $o
    $alpha = ($out -in @('png', 'webp', 'tif'))
    $dv = New-Object System.Windows.Media.DrawingVisual
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($dv, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    $dc = $dv.RenderOpen()
    if (-not $alpha -or $g.Pad) { $dc.DrawRectangle([System.Windows.Media.Brushes]::White, $null, (New-Object System.Windows.Rect(0, 0, $g.CW, $g.CH))) }
    $dc.DrawImage($src, (New-Object System.Windows.Rect($g.X, $g.Y, $g.DW, $g.DH)))
    $dc.Close()
    $rt = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($g.CW, $g.CH, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rt.Render($dv)
    $bmp = $rt
    if ($o.Sharp -and (Initialize-OPicSharpen)) {
        $stride = $g.CW * 4
        $px = New-Object byte[] ($stride * $g.CH)
        $rt.CopyPixels($px, $stride, 0)
        [CerPicSharpen]::Apply($px, $g.CW, $g.CH, $stride, 0.3)
        $bmp = [System.Windows.Media.Imaging.BitmapSource]::Create($g.CW, $g.CH, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32, $null, $px, $stride)
    }
    $res.Bytes = ConvertTo-OPicBytes $bmp $out $o
    $res.Ext = $out; $res.W = $g.CW; $res.H = $g.CH; $res.Orig = $false
    if ($o.Fmt -eq 'orig' -and $out -ne $ext) { $res.Note = "$($ext.ToUpper()) se snima kao $($out.ToUpper())" }
    return $res
}
# opis obrade (poruke, log)
function Format-OPicExpDesc($o) {
    if ($o.Mode -eq 'none' -and $o.Fmt -eq 'orig' -and -not $o.Sharp) { return 'originali iz baze' }
    $m = $(if ($o.Mode -eq 'exact') { "$($o.W) × $($o.H) px ($(if ($o.Fill -eq 'crop') { 'izrezano' } elseif ($o.Fill -eq 'stretch') { 'razvučeno' } else { 'bijela pozadina' })$(if ($o.NoUp -and $o.Fill -ne 'stretch') { ', manje slike bez uvećanja' }))" }
           elseif ($o.Mode -eq 'maxw') { "širina do $($o.W) px" } elseif ($o.Mode -eq 'maxh') { "visina do $($o.H) px" }
           elseif ($o.Mode -eq 'fit') { "do $($o.W) × $($o.H) px" } else { 'iste dimenzije' })
    $f = $(if ($o.Fmt -eq 'orig') { 'originalni format' } else { $o.Fmt.ToUpper() })
    $q = $(if ($o.Fmt -in @('jpg', 'orig') -or ($o.Fmt -eq 'webp' -and -not $o.Lossless)) { ", kvalitet $($o.Q)" } elseif ($o.Fmt -eq 'webp') { ', bez gubitaka' } else { '' })
    return "$m, $f$q$(if ($o.Sharp) { ', izoštreno' })"
}
function Format-OPicExpSize([double]$b) { if ($b -ge 1MB) { return ('{0:N2} MB' -f ($b / 1MB)) } return ('{0:N0} KB' -f [Math]::Max(1, [Math]::Round($b / 1KB))) }

# ---------- prozor ----------
# gotova podesavanja; 3.53.0: tacna dimenzija uvijek daje S x V (slika do ivica, bijelo samo dopunjuje proporciju)
function Get-OPicExpPresets {
    return , @(
        @{ K = 'orig';      T = 'Original iz baze (bez obrade)';                  Mode = 'none';  Fmt = 'orig'; Sharp = $false }
        @{ K = 'prilagodi'; T = "JPG $PicSize × $PicSize px, bijela pozadina";    Mode = 'exact'; W = $PicSize; H = $PicSize; Fill = 'pad'; Fmt = 'jpg'; Q = $PicQuality; NoUp = $false; Sharp = $false }
        @{ K = 'web1200';   T = 'Web: JPG 1200 × 1200 px, bijela pozadina';      Mode = 'exact'; W = 1200; H = 1200; Fill = 'pad'; Fmt = 'jpg'; Q = 90; NoUp = $false; Sharp = $true }
        @{ K = 'webp1200';  T = 'WEBP do 1200 px (manji fajlovi)';               Mode = 'fit';   W = 1200; H = 1200; Fmt = 'webp'; Q = 85; NoUp = $true; Sharp = $true; Lossless = $false }
        @{ K = 'png';       T = 'PNG, iste dimenzije (bez gubitka)';             Mode = 'none';  Fmt = 'png'; Sharp = $false }
        @{ K = 'custom';    T = 'Ručno podešeno';                                Custom = $true }
    )
}
# ---------- 3.53.0: moji sabloni (config.ini [SlikeIzvozSabloni], Sablon1 = Naziv=...; Nacin=...; ...) ----------
# Sablon = @{ T = naziv; Mode; W; H; Fill; NoUp; Fmt; Q; Sharp; Lossless; Name = nazivi fajlova; Folder = '' ili folder }.
# Vrijednosti: % -> %25 i ; -> %3B (folder i naziv mogu imati ;).
$PicTplKeys = @(@('Nacin', 'Mode'), @('Sirina', 'W'), @('Visina', 'H'), @('Popuna', 'Fill'), @('NePovecavaj', 'NoUp'), @('Format', 'Fmt'), @('Kvalitet', 'Q'),
                @('Ostrina', 'Sharp'), @('WebpBezGubitaka', 'Lossless'), @('NazivFajla', 'Name'), @('Folder', 'Folder'))
$PicTplMax = 30
function Get-OPicTplCleanName([string]$n) { $c = ($n -replace '[\x00-\x1F]', '' -replace '\s+', ' ').Trim(); if ($c.Length -gt 60) { $c = $c.Substring(0, 60).Trim() }; return $c }
function ConvertTo-OPicTplLine($t) {
    $enc = { param($v) ([string]$v).Replace('%', '%25').Replace(';', '%3B') }
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add('Naziv=' + (& $enc $t.T))
    foreach ($k in $PicTplKeys) {
        $v = $t[$k[1]]
        if ($v -is [bool]) { $v = $(if ($v) { '1' } else { '0' }) }
        [void]$parts.Add($k[0] + '=' + (& $enc $v))
    }
    return ($parts -join '; ')
}
# red iz config.ini -> sablon (nepoznate / neispravne vrijednosti -> podrazumijevane); $null ako nema naziva
function ConvertFrom-OPicTplLine([string]$line) {
    $h = @{}
    foreach ($p in $line.Split(';')) {
        $i = $p.IndexOf('=')
        if ($i -lt 1) { continue }
        $v = $p.Substring($i + 1).Trim()
        try { $v = [uri]::UnescapeDataString($v) } catch { }
        $h[$p.Substring(0, $i).Trim()] = $v
    }
    $name = Get-OPicTplCleanName ([string]$h['Naziv'])
    if (-not $name) { return $null }
    $int = { param($k, $min, $max, $def) $x = 0; if ([int]::TryParse([string]$h[$k], [ref]$x) -and $x -ge $min -and $x -le $max) { $x } else { $def } }
    $one = { param($k, [string[]]$ok, $def) $x = ([string]$h[$k]).Trim().ToLower(); if ($ok -contains $x) { $x } else { $def } }
    $bool = { param($k, $def) $x = ([string]$h[$k]).Trim(); if ($x) { $x -eq '1' } else { $def } }
    return @{
        T = $name; Mode = (& $one 'Nacin' ([string[]]@($PicExpModes | ForEach-Object { $_[0] })) 'none')
        W = (& $int 'Sirina' 16 10000 1200); H = (& $int 'Visina' 16 10000 1200); Fill = (& $one 'Popuna' @('pad', 'crop', 'stretch') 'pad')
        NoUp = (& $bool 'NePovecavaj' $false); Fmt = (& $one 'Format' @('orig', 'jpg', 'png', 'webp', 'bmp') 'orig'); Q = (& $int 'Kvalitet' 1 100 90)
        Sharp = (& $bool 'Ostrina' $false); Lossless = (& $bool 'WebpBezGubitaka' $false)
        Name = (& $one 'NazivFajla' ([string[]]@($PicExpNames | ForEach-Object { $_[0] })) 'id'); Folder = ([string]$h['Folder']).Trim()
    }
}
function Find-OPicTpl([string]$name) {
    $n = Get-OPicTplCleanName $name
    if (-not $n) { return -1 }
    for ($i = 0; $i -lt $state.PicExpTpl.Count; $i++) { if ([string]::Equals([string]$state.PicExpTpl[$i].T, $n, [StringComparison]::CurrentCultureIgnoreCase)) { return $i } }
    return -1
}
function Save-OPicTplAll {
    $pairs = [ordered]@{}
    $i = 0
    foreach ($t in $state.PicExpTpl) { $i++; $pairs["Sablon$i"] = ConvertTo-OPicTplLine $t }
    return (Set-IniSection $IniFile 'SlikeIzvozSabloni' $pairs)
}
function Format-OPicTplDesc($t) {
    $nm = $(switch ($t.Name) { 'id_naziv' { 'ident - naziv' } 'naziv_id' { 'naziv - ident' } default { 'ident' } })
    return "$(Format-OPicExpDesc $t)  ·  nazivi: $nm" + $(if ($t.Folder) { "  ·  folder: $($t.Folder)" } else { '' })
}
$picTplXaml = Get-CerText 'xaml\picTpl.xaml'
$state.PicTplDlg = $null
$state.PicExpTpl = New-Object System.Collections.ArrayList
if ($ini.ContainsKey('SlikeIzvozSabloni')) {
    $pxTplSec = $ini['SlikeIzvozSabloni']
    foreach ($pxTplKey in @($pxTplSec.Keys | Where-Object { $_ -match '^Sablon\d{1,4}$' } | Sort-Object { [int](([string]$_).Substring(6)) })) {
        $pxTpl = ConvertFrom-OPicTplLine ([string]$pxTplSec[$pxTplKey])
        if ($null -ne $pxTpl -and (Find-OPicTpl $pxTpl.T) -lt 0 -and $state.PicExpTpl.Count -lt $PicTplMax) { [void]$state.PicExpTpl.Add($pxTpl) }
    }
}
function Get-OPicExpOpt($d) {
    $mi = [Math]::Max(0, $d.PxMode.SelectedIndex)
    $num = { param($t) $v = 0; if ([int]::TryParse(([string]$t).Trim(), [ref]$v)) { $v } else { 0 } }
    $fmt = $(if ($d.PxFmtJpg.IsChecked -eq $true) { 'jpg' } elseif ($d.PxFmtPng.IsChecked -eq $true) { 'png' } elseif ($d.PxFmtWebp.IsChecked -eq $true) { 'webp' } elseif ($d.PxFmtBmp.IsChecked -eq $true) { 'bmp' } else { 'orig' })
    return @{
        Mode = $PicExpModes[$mi][0]; W = (& $num $d.PxW.Text); H = (& $num $d.PxH.Text)
        Fill = $(if ($d.PxFillCrop.IsChecked -eq $true) { 'crop' } elseif ($d.PxFillStretch.IsChecked -eq $true) { 'stretch' } else { 'pad' })
        NoUp = ($d.PxNoUp.IsChecked -eq $true); Fmt = $fmt; Q = (& $num $d.PxQ.Text); Sharp = ($d.PxSharp.IsChecked -eq $true)
        Lossless = ($d.PxLossless.IsChecked -eq $true); Name = $PicExpNames[[Math]::Max(0, $d.PxName.SelectedIndex)][0]
        Over = ($d.PxOverwrite.IsChecked -eq $true); Open = ($d.PxOpen.IsChecked -eq $true); Folder = $d.PxFolder.Text.Trim()
    }
}
function Set-OPicExpOpt($d, $o) {
    $was = $d.Loading; $d.Loading = $true
    try {
        if ($o.ContainsKey('Mode')) { for ($i = 0; $i -lt $PicExpModes.Count; $i++) { if ($PicExpModes[$i][0] -eq $o.Mode) { $d.PxMode.SelectedIndex = $i } } }
        if ($o.ContainsKey('W') -and [int]$o.W -gt 0) { $d.PxW.Text = [string]$o.W }
        if ($o.ContainsKey('H') -and [int]$o.H -gt 0) { $d.PxH.Text = [string]$o.H }
        if ($o.ContainsKey('Fill')) { $d.PxFillPad.IsChecked = ($o.Fill -eq 'pad'); $d.PxFillCrop.IsChecked = ($o.Fill -eq 'crop'); $d.PxFillStretch.IsChecked = ($o.Fill -eq 'stretch') }
        if ($o.ContainsKey('NoUp')) { $d.PxNoUp.IsChecked = [bool]$o.NoUp }
        if ($o.ContainsKey('Fmt')) {
            $d.PxFmtOrig.IsChecked = ($o.Fmt -eq 'orig'); $d.PxFmtJpg.IsChecked = ($o.Fmt -eq 'jpg'); $d.PxFmtPng.IsChecked = ($o.Fmt -eq 'png')
            $d.PxFmtWebp.IsChecked = ($o.Fmt -eq 'webp'); $d.PxFmtBmp.IsChecked = ($o.Fmt -eq 'bmp')
        }
        if ($o.ContainsKey('Q') -and [int]$o.Q -gt 0) { $d.PxQ.Text = [string]$o.Q }
        if ($o.ContainsKey('Sharp')) { $d.PxSharp.IsChecked = [bool]$o.Sharp }
        if ($o.ContainsKey('Lossless')) { $d.PxLossless.IsChecked = [bool]$o.Lossless }
        if ($o.ContainsKey('Name')) { for ($i = 0; $i -lt $PicExpNames.Count; $i++) { if ($PicExpNames[$i][0] -eq $o.Name) { $d.PxName.SelectedIndex = $i } } }
        if ($o.ContainsKey('Folder') -and ([string]$o.Folder).Trim()) { $d.PxFolder.Text = ([string]$o.Folder).Trim() }     # sablon sa folderom
    } finally { $d.Loading = $was }
}
# podesavanja iz config.ini [SlikeIzvoz] (bez zapisa: original iz baze, kao do sad)
function Get-OPicExpSaved {
    $c = $state.PicExpCfg
    $g = { param($k, $def) $v = ([string]$c[$k]).Trim(); if ($v) { $v } else { $def } }
    $bool = { param($k, $def) $v = ([string]$c[$k]).Trim(); if ($v) { $v -eq '1' } else { $def } }
    return @{
        Preset = (& $g 'Preset' 'orig'); Mode = (& $g 'Nacin' 'none'); W = [int](& $g 'Sirina' '1200'); H = [int](& $g 'Visina' '1200')
        Fill = (& $g 'Popuna' 'pad'); NoUp = (& $bool 'NePovecavaj' $true); Fmt = (& $g 'Format' 'orig'); Q = [int](& $g 'Kvalitet' '90')
        Sharp = (& $bool 'Ostrina' $false); Lossless = (& $bool 'WebpBezGubitaka' $false); Name = (& $g 'Naziv' 'id')
        Over = (& $bool 'Zamijeni' $false); Open = (& $bool 'OtvoriFolder' $true); Folder = (& $g 'Folder' '')
    }
}
function Save-OPicExpCfg($o, [string]$presetKey) {
    $b = { param($x) $(if ($x) { '1' } else { '0' }) }
    $u = [ordered]@{
        'SlikeIzvoz/Folder' = $o.Folder; 'SlikeIzvoz/Preset' = $presetKey; 'SlikeIzvoz/Nacin' = $o.Mode; 'SlikeIzvoz/Sirina' = [string]$o.W
        'SlikeIzvoz/Visina' = [string]$o.H; 'SlikeIzvoz/Popuna' = $o.Fill; 'SlikeIzvoz/NePovecavaj' = (& $b $o.NoUp); 'SlikeIzvoz/Format' = $o.Fmt
        'SlikeIzvoz/Kvalitet' = [string]$o.Q; 'SlikeIzvoz/Ostrina' = (& $b $o.Sharp); 'SlikeIzvoz/WebpBezGubitaka' = (& $b $o.Lossless)
        'SlikeIzvoz/Naziv' = $o.Name; 'SlikeIzvoz/Zamijeni' = (& $b $o.Over); 'SlikeIzvoz/OtvoriFolder' = (& $b $o.Open)
    }
    if (Update-IniFile $IniFile $u) { foreach ($e in $u.GetEnumerator()) { $state.PicExpCfg[$e.Key.Split('/')[1]] = [string]$e.Value } }
}
function Update-OPicExpUi {
    $d = $state.PicExp
    if ($null -eq $d) { return }
    $o = Get-OPicExpOpt $d
    $useW = ($o.Mode -in @('exact', 'maxw', 'fit')); $useH = ($o.Mode -in @('exact', 'maxh', 'fit'))
    $d.PxW.IsEnabled = $useW; $d.PxH.IsEnabled = $useH
    $d.PxWHLabel.Text = $(if ($o.Mode -eq 'maxw') { 'Širina (px)' } elseif ($o.Mode -eq 'maxh') { 'Visina (px)' } else { 'Širina × visina (px)' })
    Show-Visible $d.PxFillBox ($o.Mode -eq 'exact')
    $d.PxNoUp.IsEnabled = ($o.Mode -ne 'none' -and -not ($o.Mode -eq 'exact' -and $o.Fill -eq 'stretch'))
    $d.PxModeHint.Text = $(
        if ($o.Mode -eq 'none') { 'Dimenzije ostaju kao u bazi.' + $(if ($o.Fmt -eq 'orig' -and -not $o.Sharp) { ' Fajl je tačna kopija slike iz baze (rezervna kopija).' } else { '' }) }
        elseif ($o.Mode -eq 'exact' -and $o.Fill -eq 'crop' -and $o.NoUp) { 'Slika popuni cijelu površinu, višak se odsiječe iz sredine. Manja slika se ne uvećava: samo se izreže na proporciju Š : V (npr. 800 × 600 → 600 × 600 za kvadrat).' }
        elseif ($o.Mode -eq 'exact' -and $o.Fill -eq 'crop') { 'Slika je tačno Š × V: popuni cijelu površinu, višak se odsiječe iz sredine.' }
        elseif ($o.Mode -eq 'exact' -and $o.Fill -eq 'stretch') { 'Slika je tačno Š × V: razvuče se, proporcije se ne čuvaju.' }
        elseif ($o.Mode -eq 'exact' -and $o.NoUp) { 'Slika ide do ivica, bijelo samo dopunjuje razliku u proporciji. Manja slika se ne uvećava: dobija samo bijelu dopunu do proporcije Š : V (npr. 800 × 600 → 800 × 800 za kvadrat).' }
        elseif ($o.Mode -eq 'exact') { 'Slika je tačno Š × V i ide do ivica; bijelo samo dopunjuje razliku u proporciji (npr. 1600 × 1200 → 1200 × 900 + bijelo 150 px gore i dolje). Manje slike se uvećavaju.' }
        elseif ($o.Mode -eq 'maxw') { 'Širina najviše Š, visina po proporciji.' }
        elseif ($o.Mode -eq 'maxh') { 'Visina najviše V, širina po proporciji.' }
        else { 'Slika staje u Š × V, proporcije se čuvaju, bez pozadine (npr. 1200 × 800 ostaje 1200 × 800 u okviru 1200 × 1200).' })
    $qOn = ($o.Fmt -in @('jpg', 'orig') -or ($o.Fmt -eq 'webp' -and -not $o.Lossless))
    $d.PxQ.IsEnabled = $qOn
    $d.PxQHint.Text = $(if (-not $qOn) { 'ne primjenjuje se' } elseif ($o.Fmt -eq 'orig') { 'za JPG i WEBP originale' } else { '85 - 92 = dobar odnos' })
    $d.PxLossless.IsEnabled = ($o.Fmt -eq 'webp')
    $cw = Get-OCwebp
    Show-Visible $d.PxWebpBox ($o.Fmt -eq 'webp' -or ($o.Fmt -eq 'orig' -and -not $cw))
    $d.PxWebpHint.Text = $(if ($cw) { "WEBP pravi cwebp.exe: $cw" }
                           elseif ($o.Fmt -eq 'webp') { 'Za WEBP treba Google-ov cwebp.exe (libwebp, besplatan; Windows nema WEBP koder). Stavi ga u folder Cer IT-a ili izaberi gdje je.' }
                           else { 'WEBP originali se bez cwebp.exe snimaju kao PNG.' })
    $d.PxWebpHint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if (-not $cw -and $o.Fmt -eq 'webp') { 'ErrBrush' } else { 'MutedBrush' }))
    $plain = ($o.Mode -eq 'none' -and $o.Fmt -eq 'orig' -and -not $o.Sharp)
    $d.PxSave.Content = $(if ($plain) { "Sačuvaj $($d.Rows.Count) originala" } else { "Obradi i sačuvaj $($d.Rows.Count) slika" })
}
function Invoke-OPicExpChanged([switch]$KeepPreset) {
    $d = $state.PicExp
    if ($null -eq $d -or $d.Loading) { return }
    if (-not $KeepPreset) {
        $ci = Get-OPicExpPresetIdx $d 'custom'
        if ($d.PxPreset.SelectedIndex -ne $ci) { $d.Loading = $true; try { $d.PxPreset.SelectedIndex = $ci; $d.PresetIdx = $ci } finally { $d.Loading = $false } }
    }
    Update-OPicExpUi
    $d.Timer.Stop(); $d.Timer.Start()
}
function Get-OPicExpBytes($d, [string]$id) {
    if ($d.Cache.ContainsKey($id)) { return , $d.Cache[$id] }
    Invoke-OSql $d.Conn 'SELECT acPicture FROM dbo.tHE_SetItem WHERE acIdent = @id' @{ '@id' = (New-OVarchar $id 16) } 'scalar' 120
    $b = $state.ORes
    if ($b -isnot [byte[]]) { $b = $null }
    if ($d.Cache.Count -gt 40) { $d.Cache.Clear() }
    $d.Cache[$id] = $b
    return , $b
}
function Update-OPicExpPreview {
    $d = $state.PicExp
    if ($null -eq $d) { return }
    if ($d.Busy) { $d.Again = $true; return }
    $d.Busy = $true
    try {
        $row = $d.Rows[$d.Idx]
        $d.PxIdx.Text = "$($d.Idx + 1) / $($d.Rows.Count)"
        $d.PxItem.Text = "$($row.Id)  ·  $($row.Naziv)"
        $d.PxNewNote.Text = ''; $d.PxImgNew.Source = $null; $d.PxNewInfo.Text = ''; $d.PxEstimate.Text = ''
        $bytes = $null
        try { $bytes = Get-OPicExpBytes $d $row.Id } catch { $d.PxNewNote.Text = 'Slika se ne može učitati: ' + $_.Exception.Message; return }
        if ($null -eq $bytes -or $bytes.Length -eq 0) { $d.PxImgOrig.Source = $null; $d.PxOrigInfo.Text = 'Artikal nema sliku.'; return }
        $ext = Get-OImageExt $bytes
        try {
            $ob = New-OBitmap $bytes
            $d.PxImgOrig.Source = $ob
            $d.PxOrigInfo.Text = "$($ob.PixelWidth) × $($ob.PixelHeight) px  ·  $($ext.ToUpper())  ·  $(Format-OPicExpSize $bytes.Length)"
        } catch { $d.PxImgOrig.Source = $null; $d.PxOrigInfo.Text = "$($ext.ToUpper())  ·  $(Format-OPicExpSize $bytes.Length)  ·  pregled nije dostupan na ovom računaru" }
        $o = Get-OPicExpOpt $d
        if (($o.Mode -in @('exact', 'maxw', 'fit') -and $o.W -lt 16) -or ($o.Mode -in @('exact', 'maxh', 'fit') -and $o.H -lt 16)) { $d.PxNewNote.Text = 'Upiši dimenzije (najmanje 16 px).'; return }
        if ($o.Fmt -eq 'webp' -and -not (Get-OCwebp)) { $d.PxNewNote.Text = 'Za WEBP treba cwebp.exe - vidi lijevo (Format i kvalitet).'; return }
        $r = $null
        try { $r = Convert-OPicExport $bytes $o } catch { $d.PxNewNote.Text = 'Obrada nije uspjela: ' + $_.Exception.Message; return }
        try { $d.PxImgNew.Source = New-OBitmap $r.Bytes } catch { $d.PxNewNote.Text = "Pregled formata $($r.Ext.ToUpper()) nije dostupan na ovom računaru - fajl se ipak pravi." }
        $pct = $(if ($bytes.Length -gt 0 -and -not $r.Orig) { [Math]::Round(($r.Bytes.Length - $bytes.Length) * 100.0 / $bytes.Length) } else { 0 })
        $d.PxNewInfo.Text = $(if ($r.Orig) { 'Isto kao original (kopija iz baze).' } else { "$($r.W) × $($r.H) px  ·  $($r.Ext.ToUpper())  ·  $(Format-OPicExpSize $r.Bytes.Length)  ($(if ($pct -gt 0) { '+' })$pct %)" }) +
                            $(if ($r.Note) { "`n$($r.Note)" } else { '' })
        $d.PxNewInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
        $d.PxEstimate.Text = $(if ($r.Orig) { "Ukupno: $(Format-OPicExpSize ($d.SumKB * 1KB)) za $($d.Rows.Count) slika (originali)." }
                               else { "Procjena po ovoj slici: ≈ $(Format-OPicExpSize ($r.Bytes.Length * [double]$d.Rows.Count)) za $($d.Rows.Count) slika (originali: $(Format-OPicExpSize ($d.SumKB * 1KB)))." })
    } finally {
        $d.Busy = $false
        if ($d.Again) { $d.Again = $false; $d.Timer.Stop(); $d.Timer.Start() }
    }
}
# dimenzije i kvalitet (izvoz i cuvanje sablona); $false = poruka u PxMsg, fokus na polje
function Test-OPicExpOpt($d, $o) {
    if ($o.Mode -in @('exact', 'maxw', 'fit') -and ($o.W -lt 16 -or $o.W -gt 10000)) { Set-Msg $d.PxMsg 'Širina: 16 - 10000 px.' 'err' -NoToast; [void]$d.PxW.Focus(); return $false }
    if ($o.Mode -in @('exact', 'maxh', 'fit') -and ($o.H -lt 16 -or $o.H -gt 10000)) { Set-Msg $d.PxMsg 'Visina: 16 - 10000 px.' 'err' -NoToast; [void]$d.PxH.Focus(); return $false }
    if ($d.PxQ.IsEnabled -and ($o.Q -lt 1 -or $o.Q -gt 100)) { Set-Msg $d.PxMsg 'Kvalitet: 1 - 100.' 'err' -NoToast; [void]$d.PxQ.Focus(); return $false }
    return $true
}

# ---------- Brzi izbor: moji sabloni (gore), gotova podesavanja, Rucno podeseno ----------
function Get-OPicExpPresetIdx($d, [string]$key) {
    for ($i = 0; $i -lt $d.Presets.Count; $i++) { if ([string]$d.Presets[$i].K -eq $key) { return $i } }
    return -1
}
# lista u Brzom izboru iz pocetka; $selKey = koji red se oznaci (bez primjene podesavanja), inace Rucno podeseno
function Update-OPicExpPresetItems($d, [string]$selKey) {
    $list = New-Object System.Collections.ArrayList
    if ($state.PicExpTpl.Count -gt 0) {
        [void]$list.Add(@{ K = 'hdr'; T = 'Moji šabloni'; Hdr = $true })
        foreach ($t in $state.PicExpTpl) {
            $p = @{}
            foreach ($k in $t.Keys) { $p[$k] = $t[$k] }
            $p.K = 'tpl:' + $t.T; $p.User = $true
            [void]$list.Add($p)
        }
        [void]$list.Add(@{ K = 'hdr'; T = 'Gotova podešavanja'; Hdr = $true })
    }
    foreach ($p in (Get-OPicExpPresets)) { [void]$list.Add($p) }
    $was = $d.Loading; $d.Loading = $true
    try {
        $d.Presets = $list
        $d.PxPreset.Items.Clear()
        foreach ($p in $list) {
            $it = New-Object System.Windows.Controls.ComboBoxItem
            $it.Content = $(if ($p.Hdr) { ([string]$p.T).ToUpper() } else { [string]$p.T })
            if ($p.Hdr) {
                $it.IsEnabled = $false; $it.Focusable = $false; $it.FontSize = 10.5; $it.FontWeight = [System.Windows.FontWeights]::SemiBold
                $it.Padding = New-Object System.Windows.Thickness(6, 8, 12, 3)
                $it.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'MutedBrush')
            }
            elseif ($p.User) { $it.ToolTip = 'Moj šablon: ' + (Format-OPicTplDesc $p) }
            elseif (-not $p.Custom) { $it.ToolTip = Format-OPicExpDesc $p }
            else { $it.ToolTip = 'Podešavanja ispod, bez šablona (svaka ručna izmjena prelazi ovdje)' }
            [void]$d.PxPreset.Items.Add($it)
        }
        $i = Get-OPicExpPresetIdx $d $selKey
        if ($i -lt 0) { $i = Get-OPicExpPresetIdx $d 'custom' }
        $d.PxPreset.SelectedIndex = $i; $d.PresetIdx = $i
    } finally { $d.Loading = $was }
}
# meni ⋯: radnje nad zadnjim izabranim sablonom (naziv u stavci; bez sablona stavke su iskljucene)
function Update-OPicExpTplMenu {
    $d = $state.PicExp
    if ($null -eq $d -or $null -eq $d.TplMenu) { return }
    $i = $(if ($d.LastTpl) { Find-OPicTpl $d.LastTpl } else { -1 })
    if ($i -lt 0) { $d.LastTpl = '' }
    $n = $(if ($i -ge 0) { [string]$state.PicExpTpl[$i].T } else { '' })
    $q = $(if ($n) { ' „' + $n + '“' } else { '' })
    $set = { param($b, [string]$txt, [bool]$on) $b.Content.Children[1].Children[0].Text = $txt; $b.IsEnabled = $on }
    & $set $d.TplMenu.Ren "Preimenuj šablon$q..." ($i -ge 0)
    & $set $d.TplMenu.Up 'Pomjeri gore' ($i -gt 0)
    & $set $d.TplMenu.Down 'Pomjeri dolje' ($i -ge 0 -and $i -lt $state.PicExpTpl.Count - 1)
    & $set $d.TplMenu.Del "Obriši šablon$q..." ($i -ge 0)
    $d.TplMenu.Hdr.Text = $(if ($i -ge 0) { 'MOJ ŠABLON' } else { 'MOJ ŠABLON - IZABERI GA U BRZOM IZBORU' })
}
# dijalog: naziv sablona ($mode 'save' = sacuvaj / zamijeni trenutna podesavanja, 'rename'); vraca @{ Ok; Name; WithFolder }
function Show-OPicTplDialog([string]$mode) {
    $d = $state.PicExp
    $o = Get-OPicExpOpt $d
    $old = [string]$d.LastTpl
    $oi = $(if ($old) { Find-OPicTpl $old } else { -1 })
    $w = New-WpfWindow $picTplXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $d.Win)
    $t = @{ Win = $w; Mode = $mode; OldIdx = $oi; Ok = $false; Name = ''; WithFolder = $false }
    foreach ($n in @('PtTitle', 'PtSub', 'PtName', 'PtDescBox', 'PtDesc', 'PtFolder', 'PtFolderText', 'PtMsg', 'PtSave', 'PtCancel')) { $t[$n] = $w.FindName($n) }
    if ($mode -eq 'rename') {
        $t.PtTitle.Text = 'Preimenuj šablon'
        $t.PtSub.Text = ('Šablon „{0}“ dobija novi naziv; podešavanja u njemu ostaju ista.' -f $state.PicExpTpl[$oi].T)
        Show-Visible $t.PtDescBox $false; Show-Visible $t.PtFolder $false
        $t.PtName.Text = [string]$state.PicExpTpl[$oi].T
    } else {
        $t.PtTitle.Text = 'Sačuvaj šablon'
        $t.PtSub.Text = 'Trenutna podešavanja dobijaju naziv i pojavljuju se u Brzom izboru, iznad gotovih podešavanja. Čuvaju se na ovom računaru (config.ini).'
        $t.PtDesc.Text = Format-OPicTplDesc @{ Mode = $o.Mode; W = $o.W; H = $o.H; Fill = $o.Fill; NoUp = $o.NoUp; Fmt = $o.Fmt; Q = $o.Q; Sharp = $o.Sharp; Lossless = $o.Lossless; Name = $o.Name; Folder = '' }
        $hasF = [bool]$o.Folder
        $t.PtFolder.IsEnabled = $hasF
        $t.PtFolderText.Text = $(if ($hasF) { "Zapamti i izlazni folder: $($o.Folder)" } else { 'Zapamti i izlazni folder (folder nije izabran)' })
        $t.PtFolder.IsChecked = ($hasF -and $oi -ge 0 -and [bool]([string]$state.PicExpTpl[$oi].Folder))
        $t.PtName.Text = $(if ($oi -ge 0) { [string]$state.PicExpTpl[$oi].T } else { '' })
    }
    $prev = $state.PicTplDlg
    $state.PicTplDlg = $t
    $t.PtName.Add_TextChanged({ Update-OPicTplDlg })
    $t.PtSave.Add_Click({
        $x = $state.PicTplDlg
        if (-not $x.PtSave.IsEnabled) { return }
        $x.Name = Get-OPicTplCleanName $x.PtName.Text; $x.WithFolder = ($x.PtFolder.IsChecked -eq $true -and $x.PtFolder.IsEnabled); $x.Ok = $true
        $x.Win.Close()
    })
    $t.PtCancel.Add_Click({ $state.PicTplDlg.Win.Close() })
    $w.Add_ContentRendered({ $x = $state.PicTplDlg; [void]$x.PtName.Focus(); $x.PtName.SelectAll() })
    Update-OPicTplDlg
    try { [void]$w.ShowDialog() } finally { $state.PicTplDlg = $prev }
    return @{ Ok = $t.Ok; Name = $t.Name; WithFolder = $t.WithFolder }
}
function Update-OPicTplDlg {
    $t = $state.PicTplDlg
    if ($null -eq $t) { return }
    $n = Get-OPicTplCleanName $t.PtName.Text
    $i = Find-OPicTpl $n
    $msg = ''; $kind = 'muted'; $ok = [bool]$n; $btn = $(if ($t.Mode -eq 'rename') { 'Preimenuj' } else { 'Sačuvaj' })
    if (-not $n) { $msg = 'Upiši naziv šablona (do 60 znakova).' }
    elseif ($t.Mode -eq 'rename') {
        if ($i -ge 0 -and $i -ne $t.OldIdx) { $msg = ('Šablon „{0}“ već postoji - izaberi drugi naziv.' -f $state.PicExpTpl[$i].T); $kind = 'err'; $ok = $false }
    }
    elseif ($i -ge 0) { $msg = ('Šablon „{0}“ već postoji - biće zamijenjen trenutnim podešavanjima.' -f $state.PicExpTpl[$i].T); $btn = 'Zamijeni' }
    elseif ($state.PicExpTpl.Count -ge $PicTplMax) { $msg = "Najviše $PicTplMax šablona - prvo obriši neki (meni ⋯ pored Brzog izbora)."; $kind = 'err'; $ok = $false }
    $t.PtSave.IsEnabled = $ok; $t.PtSave.Content = $btn
    $t.PtMsg.Text = $msg
    $t.PtMsg.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($kind -eq 'err') { 'ErrBrush' } else { 'MutedBrush' }))
}
# Sacuvaj sablon: novi ili zamjena postojeceg (isti naziv); poslije je izabran u Brzom izboru
function Save-OPicExpTemplate {
    $d = $state.PicExp
    if ($null -eq $d) { return }
    $o = Get-OPicExpOpt $d
    if (-not (Test-OPicExpOpt $d $o)) { return }
    $r = Show-OPicTplDialog 'save'
    if (-not $r.Ok) { return }
    $tpl = @{ T = $r.Name; Mode = $o.Mode; W = $o.W; H = $o.H; Fill = $o.Fill; NoUp = $o.NoUp; Fmt = $o.Fmt; Q = $o.Q; Sharp = $o.Sharp
              Lossless = $o.Lossless; Name = $o.Name; Folder = $(if ($r.WithFolder) { $o.Folder } else { '' }) }
    $bak = @($state.PicExpTpl)
    $i = Find-OPicTpl $r.Name
    if ($i -ge 0) { $state.PicExpTpl[$i] = $tpl } else { [void]$state.PicExpTpl.Add($tpl) }
    if (-not (Save-OPicTplAll)) {
        $state.PicExpTpl.Clear(); foreach ($x in $bak) { [void]$state.PicExpTpl.Add($x) }
        Set-Msg $d.PxMsg 'Šablon se ne može upisati u config.ini (fajl je zaključan ili nema prava pisanja).' 'err' -NoToast; return
    }
    $d.LastTpl = $tpl.T
    Update-OPicExpPresetItems $d ('tpl:' + $tpl.T)
    Update-OPicExpTplMenu
    Set-Msg $d.PxMsg ('Šablon „{0}“ je {1} i izabran u Brzom izboru.' -f $tpl.T, $(if ($i -ge 0) { 'zamijenjen' } else { 'sačuvan' })) 'ok' -NoToast
}
# zapamceni Brzi izbor (config.ini [SlikeIzvoz] Preset) prati preimenovan / obrisan sablon
function Update-OPicExpPresetKey([string]$oldKey, [string]$newKey) {
    if ([string]$state.PicExpCfg['Preset'] -ne $oldKey) { return }
    if (Update-IniFile $IniFile @{ 'SlikeIzvoz/Preset' = $newKey }) { $state.PicExpCfg['Preset'] = $newKey }
}
function Rename-OPicExpTemplate {
    $d = $state.PicExp
    $i = $(if ($d.LastTpl) { Find-OPicTpl $d.LastTpl } else { -1 })
    if ($i -lt 0) { return }
    $r = Show-OPicTplDialog 'rename'
    if (-not $r.Ok) { return }
    $old = [string]$state.PicExpTpl[$i].T
    if ($r.Name -ceq $old) { return }
    $state.PicExpTpl[$i].T = $r.Name
    if (-not (Save-OPicTplAll)) { $state.PicExpTpl[$i].T = $old; Set-Msg $d.PxMsg 'Šablon se ne može upisati u config.ini.' 'err' -NoToast; return }
    Update-OPicExpPresetKey ('tpl:' + $old) ('tpl:' + $r.Name)
    $cur = [string]$d.Presets[[Math]::Max(0, $d.PxPreset.SelectedIndex)].K
    $d.LastTpl = $r.Name
    Update-OPicExpPresetItems $d $(if ($cur -eq 'tpl:' + $old) { 'tpl:' + $r.Name } else { $cur })
    Update-OPicExpTplMenu
    Set-Msg $d.PxMsg ('Šablon „{0}“ je preimenovan u „{1}“.' -f $old, $r.Name) 'ok' -NoToast
}
function Move-OPicExpTemplate([int]$dir) {
    $d = $state.PicExp
    $i = $(if ($d.LastTpl) { Find-OPicTpl $d.LastTpl } else { -1 })
    $j = $i + $dir
    if ($i -lt 0 -or $j -lt 0 -or $j -ge $state.PicExpTpl.Count) { return }
    $a = $state.PicExpTpl[$i]; $state.PicExpTpl[$i] = $state.PicExpTpl[$j]; $state.PicExpTpl[$j] = $a
    if (-not (Save-OPicTplAll)) { $state.PicExpTpl[$j] = $state.PicExpTpl[$i]; $state.PicExpTpl[$i] = $a; Set-Msg $d.PxMsg 'Šablon se ne može upisati u config.ini.' 'err' -NoToast; return }
    $cur = [string]$d.Presets[[Math]::Max(0, $d.PxPreset.SelectedIndex)].K
    Update-OPicExpPresetItems $d $cur
    Update-OPicExpTplMenu
}
function Remove-OPicExpTemplate {
    $d = $state.PicExp
    $i = $(if ($d.LastTpl) { Find-OPicTpl $d.LastTpl } else { -1 })
    if ($i -lt 0) { return }
    $n = [string]$state.PicExpTpl[$i].T
    $body = ('Obrisati šablon „{0}“?' -f $n) + "`r`n`r`n$(Format-OPicTplDesc $state.PicExpTpl[$i])`r`n`r`nPodešavanja ispod ostaju kakva jesu; slike i folderi se ne diraju."
    if (-not (Show-Confirm $d.Win 'Obriši šablon' $body 'Obriši' $true)) { return }
    $t = $state.PicExpTpl[$i]
    $state.PicExpTpl.RemoveAt($i)
    if (-not (Save-OPicTplAll)) { $state.PicExpTpl.Insert($i, $t); Set-Msg $d.PxMsg 'Šablon se ne može upisati u config.ini.' 'err' -NoToast; return }
    Update-OPicExpPresetKey ('tpl:' + $n) 'custom'
    $cur = [string]$d.Presets[[Math]::Max(0, $d.PxPreset.SelectedIndex)].K
    $d.LastTpl = ''
    Update-OPicExpPresetItems $d $(if ($cur -eq 'tpl:' + $n) { 'custom' } else { $cur })
    Update-OPicExpTplMenu
    Set-Msg $d.PxMsg ('Šablon „{0}“ je obrisan.' -f $n) 'ok' -NoToast
}

function Save-OPicExpDialog {
    $d = $state.PicExp
    if ($null -eq $d) { return }
    $o = Get-OPicExpOpt $d
    if (-not $o.Folder) { Set-Msg $d.PxMsg 'Izaberi izlazni folder.' 'err' -NoToast; return }
    if (-not (Test-OPicExpOpt $d $o)) { return }
    if ($o.Fmt -eq 'webp' -and -not (Get-OCwebp)) { Set-Msg $d.PxMsg 'Za WEBP treba cwebp.exe (Izaberi cwebp.exe...).' 'err' -NoToast; return }
    try { if (-not [System.IO.Directory]::Exists($o.Folder)) { [void][System.IO.Directory]::CreateDirectory($o.Folder) } }
    catch { Set-Msg $d.PxMsg ('Folder se ne može napraviti: ' + $_.Exception.Message) 'err' -NoToast; return }
    $pk = [string]$d.Presets[[Math]::Max(0, $d.PxPreset.SelectedIndex)].K
    Save-OPicExpCfg $o $pk
    $d.Result = $o
    $d.Win.Close()
}
function Show-OPicExport {
    $conn = $state.OPConn
    if ($null -eq $conn) { Set-Msg $oiStatus 'Prvo pretraži slike.' 'err'; return }
    $sel = Get-OPicSelected
    if ($sel.Count -eq 0) { Set-Msg $oiStatus 'Označi bar jednu stavku sa slikom.' 'err'; return }
    $w = New-WpfWindow $picExportXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $rows = @(foreach ($r in $sel) { @{ Id = ([string]$r['Ident']).Trim(); Naziv = ([string]$r['Naziv']).Trim() } })
    $sumKb = 0.0; foreach ($r in $sel) { $sumKb += [double]$r['KB'] }
    $d = @{ Win = $w; Conn = $conn; Rows = $rows; Idx = 0; Cache = @{}; Loading = $true; Busy = $false; Again = $false; Result = $null
            Presets = @(); PresetIdx = -1; LastTpl = ''; TplMenu = $null; SumKB = $sumKb }
    foreach ($n in @('PxPreset', 'PxTplSave', 'PxTplMore', 'PxSub', 'PxPick', 'PxFolder', 'PxOpen', 'PxOverwrite', 'PxMode', 'PxWHLabel', 'PxW', 'PxH', 'PxFillBox', 'PxFillPad', 'PxFillCrop',
                     'PxFillStretch', 'PxNoUp', 'PxModeHint', 'PxFmtOrig', 'PxFmtJpg', 'PxFmtPng', 'PxFmtWebp', 'PxFmtBmp', 'PxQ', 'PxQHint', 'PxSharp', 'PxLossless',
                     'PxWebpBox', 'PxWebpPick', 'PxWebpHint', 'PxName', 'PxPrev', 'PxIdx', 'PxNext', 'PxItem', 'PxImgOrig', 'PxOrigInfo', 'PxImgNew', 'PxNewNote',
                     'PxNewInfo', 'PxEstimate', 'PxInfo', 'PxMsg', 'PxSave', 'PxCancel')) { $d[$n] = $w.FindName($n) }
    $prev = $state.PicExp
    $state.PicExp = $d
    $d.PxSub.Text = "Označeno slika: $($rows.Count)  ·  $(Format-OPicExpSize ($sumKb * 1KB)) u bazi  ·  baza $($conn.Database) na $($conn.Server)"
    Update-OPicExpPresetItems $d 'custom'
    foreach ($m in $PicExpModes) { [void]$d.PxMode.Items.Add($m[1]) }
    foreach ($m in $PicExpNames) { [void]$d.PxName.Items.Add($m[1]) }
    $sv = Get-OPicExpSaved
    $d.PxMode.SelectedIndex = 0; $d.PxName.SelectedIndex = 0; $d.PxFillPad.IsChecked = $true; $d.PxFmtOrig.IsChecked = $true
    $d.PxW.Text = '1200'; $d.PxH.Text = '1200'; $d.PxQ.Text = '90'
    Set-OPicExpOpt $d $sv
    for ($i = 0; $i -lt $PicExpNames.Count; $i++) { if ($PicExpNames[$i][0] -eq $sv.Name) { $d.PxName.SelectedIndex = $i } }
    $d.PxOverwrite.IsChecked = [bool]$sv.Over; $d.PxOpen.IsChecked = [bool]$sv.Open
    $d.PxFolder.Text = $(if ($sv.Folder) { $sv.Folder } elseif ($state.OPFolder) { $state.OPFolder } else { '' })
    # zapamceni izbor: gotov izbor ili moj sablon se primijeni ponovo (prati izmjene sablona); obrisan sablon -> Rucno podeseno
    $pi = Get-OPicExpPresetIdx $d ([string]$sv.Preset)
    if ($pi -lt 0 -or $d.Presets[$pi].Hdr) { $pi = Get-OPicExpPresetIdx $d 'custom' }
    $pp = $d.Presets[$pi]
    if (-not $pp.Custom) { Set-OPicExpOpt $d $pp }
    if ($pp.User) { $d.LastTpl = [string]$pp.T }
    $d.PxPreset.SelectedIndex = $pi; $d.PresetIdx = $pi
    $d.Timer = New-Object System.Windows.Threading.DispatcherTimer
    $d.Timer.Interval = [TimeSpan]::FromMilliseconds(300)
    $d.Timer.Add_Tick({ $state.PicExp.Timer.Stop(); Update-OPicExpPreview })
    Add-OClearButton $d.PxFolder $w
    # dogadjaji
    $d.PxPreset.Add_SelectionChanged({
        $x = $state.PicExp
        if ($null -eq $x -or $x.Loading -or $x.PxPreset.SelectedIndex -lt 0) { return }
        $p = $x.Presets[$x.PxPreset.SelectedIndex]
        if ($p.Hdr) { $x.Loading = $true; try { $x.PxPreset.SelectedIndex = $x.PresetIdx } finally { $x.Loading = $false }; return }    # naslov grupe se ne bira
        $x.PresetIdx = $x.PxPreset.SelectedIndex
        if (-not $p.Custom) { Set-OPicExpOpt $x $p }
        if ($p.User) { $x.LastTpl = [string]$p.T } elseif (-not $p.Custom) { $x.LastTpl = '' }
        Update-OPicExpTplMenu
        Invoke-OPicExpChanged -KeepPreset
    })
    # moj sablon pamti i nazive fajlova: izmjena naziva prelazi na Rucno podeseno (gotova podesavanja ih ne mijenjaju)
    $d.PxName.Add_SelectionChanged({
        $x = $state.PicExp
        if ($null -eq $x -or $x.Loading -or $x.PresetIdx -lt 0) { return }
        if ($x.Presets[$x.PresetIdx].User) { Invoke-OPicExpChanged }
    })
    # moji sabloni: Sacuvaj kao sablon + meni (preimenuj, redoslijed, obrisi)
    $tm = New-CerPopupMenu $w $d.PxTplMore 290
    Initialize-CerMenu $tm.Pop $d.PxTplMore
    Add-CerMenuHeader $tm.Panel 'Moj šablon'
    $hdrTb = $tm.Panel.Children[$tm.Panel.Children.Count - 1]
    $d.TplMenu = @{
        Hdr  = $hdrTb
        Save = (Add-CerMenuItem $w $tm.Pop $tm.Panel ([string][char]0xE74E) 'Sačuvaj kao šablon...' 'Trenutna podešavanja pod novim nazivom (ili zamijeni postojeći šablon)' 'Ctrl+Shift+S' { Save-OPicExpTemplate })
        Ren  = (Add-CerMenuItem $w $tm.Pop $tm.Panel ([string][char]0xE8AC) 'Preimenuj šablon...' 'Novi naziv za izabrani šablon' '' { Rename-OPicExpTemplate })
        Up   = (Add-CerMenuItem $w $tm.Pop $tm.Panel ([string][char]0xE74A) 'Pomjeri gore' 'Redoslijed u Brzom izboru' '' { Move-OPicExpTemplate -1 })
        Down = (Add-CerMenuItem $w $tm.Pop $tm.Panel ([string][char]0xE74B) 'Pomjeri dolje' 'Redoslijed u Brzom izboru' '' { Move-OPicExpTemplate 1 })
    }
    Add-CerMenuSep $tm.Panel
    $d.TplMenu.Del = (Add-CerMenuItem $w $tm.Pop $tm.Panel ([string][char]0xE74D) 'Obriši šablon...' 'Briše samo šablon iz Brzog izbora; podešavanja ispod ostaju' '' { Remove-OPicExpTemplate })
    $tm.Pop.Add_Opened({ Update-OPicExpTplMenu })
    $d.PxTplSave.Add_Click({ Save-OPicExpTemplate })
    Update-OPicExpTplMenu
    $d.PxMode.Add_SelectionChanged({ Invoke-OPicExpChanged })
    foreach ($tb in @($d.PxW, $d.PxH, $d.PxQ)) { $tb.Add_TextChanged({ Invoke-OPicExpChanged }) }
    foreach ($rb in @($d.PxFillPad, $d.PxFillCrop, $d.PxFillStretch, $d.PxFmtOrig, $d.PxFmtJpg, $d.PxFmtPng, $d.PxFmtWebp, $d.PxFmtBmp)) { $rb.Add_Checked({ Invoke-OPicExpChanged }) }
    foreach ($cb in @($d.PxNoUp, $d.PxSharp, $d.PxLossless)) { $cb.Add_Click({ Invoke-OPicExpChanged }) }
    $d.PxPick.Add_Click({
        $x = $state.PicExp
        $f = Select-CerFolder $x.Win "Folder za $($x.Rows.Count) slika" $x.PxFolder.Text.Trim()
        if ($f) { $x.PxFolder.Text = $f }
    })
    $d.PxWebpPick.Add_Click({
        $x = $state.PicExp
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Izaberi cwebp.exe (Google libwebp)'
        $dlg.Filter = 'cwebp.exe|cwebp.exe|Programi (*.exe)|*.exe'
        if ($dlg.ShowDialog($x.Win) -ne $true) { return }
        if (Update-IniFile $IniFile @{ 'SlikeIzvoz/Cwebp' = $dlg.FileName }) { $state.PicExpCfg['Cwebp'] = $dlg.FileName }
        $state.PicCwebp = $null
        Invoke-OPicExpChanged -KeepPreset
    })
    $d.PxPrev.Add_Click({ $x = $state.PicExp; $x.Idx = ($x.Idx - 1 + $x.Rows.Count) % $x.Rows.Count; Update-OPicExpPreview })
    $d.PxNext.Add_Click({ $x = $state.PicExp; $x.Idx = ($x.Idx + 1) % $x.Rows.Count; Update-OPicExpPreview })
    $d.PxSave.Add_Click({ Save-OPicExpDialog })
    $d.PxCancel.Add_Click({ $state.PicExp.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        $mods = [System.Windows.Input.Keyboard]::Modifiers
        if ($e.Key -eq 'S' -and ($mods -band [System.Windows.Input.ModifierKeys]::Control)) {
            $e.Handled = $true
            if ($mods -band [System.Windows.Input.ModifierKeys]::Shift) { Save-OPicExpTemplate } else { Save-OPicExpDialog }
        }
    })
    $w.Add_ContentRendered({ Update-OPicExpPreview })
    $d.Loading = $false
    Update-OPicExpUi
    try { [void]$w.ShowDialog() } finally { $d.Timer.Stop(); $state.PicExp = $prev }
    if ($null -ne $d.Result) { Export-OPicFiles $sel $d.Result }
}
# izvoz: jedna po jedna (procitaj iz baze -> obradi -> snimi), sa napretkom i prekidom
function Export-OPicFiles($sel, $o) {
    $conn = $state.OPConn
    $folder = $o.Folder
    $state.OPFolder = $folder
    $n = 0; $total = [long]0; $errs = New-Object System.Collections.ArrayList; $notes = New-Object System.Collections.ArrayList
    $used = New-Object 'System.Collections.Generic.HashSet[string]'
    $desc = Format-OPicExpDesc $o
    $state.PicStop = $false
    $state.LoaderHold = $true
    Set-Busy $oWin $true
    Show-OLoader $oWin $true "Snimam 0 / $($sel.Count)..." -Cancelable
    try {
        $i = 0
        foreach ($r in $sel) {
            if ($state.PicStop) { break }
            $i++
            $id = ([string]$r['Ident']).Trim()
            $oWin.FindName('LoaderText').Text = "Snimam $i / $($sel.Count):  $id"
            Flush-UI $oWin
            try {
                Invoke-OSql $conn 'SELECT acPicture FROM dbo.tHE_SetItem WHERE acIdent = @id' @{ '@id' = (New-OVarchar $id 16) } 'scalar' 120
                $bytes = $state.ORes
                if ($bytes -isnot [byte[]] -or $bytes.Length -eq 0) { continue }
                $res = Convert-OPicExport $bytes $o
                $path = Get-OPicExpPath $folder (Get-OPicExpFileBase $id ([string]$r['Naziv']) $o.Name) $res.Ext $o.Over $used
                [System.IO.File]::WriteAllBytes($path, [byte[]]$res.Bytes)
                $n++; $total += $res.Bytes.Length
                if ($res.Note) { [void]$notes.Add("$($id): $($res.Note)") }
            } catch { [void]$errs.Add("$($id): $($_.Exception.Message)") }
        }
    }
    finally {
        $state.LoaderHold = $false
        Show-OLoader $oWin $false
        Set-Busy $oWin $false
    }
    $stopped = $state.PicStop
    $txt = "Sačuvano slika: $n u $folder  ·  $desc  ·  $(Format-OPicExpSize $total)" + $(if ($errs.Count -gt 0) { "  ·  greške: $($errs.Count)" } else { '' }) + $(if ($stopped) { '  (prekinuto)' } else { '' })
    Set-Msg $oiStatus $txt $(if ($n -gt 0 -and $errs.Count -eq 0) { 'ok' } else { 'err' })
    if ($errs.Count -gt 0 -or $notes.Count -gt 0) {
        $body = "Sačuvano: $n od $($sel.Count)  ($desc)`r`nFolder: $folder" +
                $(if ($errs.Count) { "`r`n`r`nNije sačuvano ($($errs.Count)):`r`n" + ((@($errs | Select-Object -First 30)) -join "`r`n") + $(if ($errs.Count -gt 30) { "`r`n..." } else { '' }) } else { '' }) +
                $(if ($notes.Count) { "`r`n`r`nNapomene ($($notes.Count)):`r`n" + ((@($notes | Select-Object -First 30)) -join "`r`n") + $(if ($notes.Count -gt 30) { "`r`n..." } else { '' }) } else { '' })
        Show-CerInfo $oWin $(if ($errs.Count) { 'Izvoz slika - neke slike nisu sačuvane' } else { 'Izvoz slika - napomene' }) $body ($errs.Count -gt 0)
    }
    if ($o.Open -and $n -gt 0) { try { Start-Process -FilePath 'explorer.exe' -ArgumentList "`"$folder`"" } catch { } }
}

function Clear-OPicFilters {
    Clear-CerColFilters $oiGrid                                   # 3.45.0: i filteri u zaglavlju kolona
    foreach ($f in $PicFormats) { $state.OPFmt[$f].IsChecked = $true }
    $oiCmbDim.SelectedIndex = 0
    $oiTW.Text = [string]$PicSize; $oiTH.Text = [string]$PicSize
    Set-OPicFilter
}

$oiRbSize.Add_Click({ Show-Visible $oiPanelSize $true; Show-Visible $oiPanelIds $false })
$oiRbIds.Add_Click({ Show-Visible $oiPanelSize $false; Show-Visible $oiPanelIds $true; [void]$oiIds.Focus() })
$oiCmbDim.Add_SelectionChanged({ Set-OPicFilter })
$oiTW.Add_TextChanged({ if ($oiCmbDim.SelectedIndex -in @(1, 3)) { Set-OPicFilter } })
$oiTH.Add_TextChanged({ if ($oiCmbDim.SelectedIndex -in @(1, 3)) { Set-OPicFilter } })
$oiBtnReset.Add_Click({ Clear-OPicFilters })
$oiBtnFind.Add_Click({ Update-OPic })
$oiBtnFit.Add_Click({ Invoke-OPicFit })
$oiBtnSave.Add_Click({ Show-OPicExport })                       # 3.52.0: prozor izvoza (original ili obradjene slike)
$oiBtnSave.ToolTip = 'Sačuvaj označene slike u folder: original iz baze ili obrađene (dimenzije, format JPG / PNG / WEBP / BMP, kvalitet, izoštravanje) - sa pregledom prije / poslije'
$oiGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $oiGrid $e) { Update-OPicCount } })
$oiMaster.Add_Click({ Set-OChecked $oiGrid ((Get-OCheckedCount $oiGrid) -ne (Get-ORowCount $oiGrid)); Update-OPicCount })
$oiGrid.Add_MouseDoubleClick({
    param($sender, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $e.Handled = $true
    $state.ArtOpen = @([string]$row.Item['Ident'], 'P')
    Invoke-Later $oWin { Show-OArticle $state.ArtOpen[0] $state.ArtOpen[1] }
})

# ---------- SLIKE ARTIKALA U TABELAMA (3.37.0) ----------
# Slicica u koloni Slika (tabela Artikli) i slike u Excelu / PDF-u / prilogu mejla. Slika iz baze (tHE_SetItem.acPicture) se
# u pozadini (poseban runspace, prozor ne koci) smanji na najvise $APicMasterPx px (JPG) i sacuva u privremeni folder Cer IT-a
# (podfolder slike-artikala; brise se sa ostalim privremenim fajlovima - Podesavanja - Podaci). Naziv fajla = ident + velicina
# originala u bajtovima, pa se promijenjena slika ucita ponovo. Ucitavaju se samo slike redova koji su na ekranu.
$APicMasterPx = 400
# naziv fajla u kesu: ident (velika slova; znakovi van A-Z 0-9 - . kao _xxxx) + ~bajtova; isti kod i u pozadini (worker)
$APicNameFn = {
    param([string]$id, [long]$len)
    $ev = [System.Text.RegularExpressions.MatchEvaluator]{ param($m) '_' + ([int][char]$m.Value).ToString('x4') }
    return ([regex]::Replace($id.Trim().ToUpperInvariant(), '[^A-Z0-9\-\.]', $ev) + '~' + $len + '.jpg')
}
$state.APic = @{ Mem = @{}; MemQ = (New-Object 'System.Collections.Generic.Queue[string]'); Fail = @{}; Grids = @{}; Job = $null; Timer = $null; Pool = $null; Err = ''
                Names = @{}; Dir = $null }
# ident samo od A-Z 0-9 - . (skoro svi): naziv fajla bez regex zamjene (3.38.0: 13.000 slika za ~0,1 s umjesto ~8 s)
$APicSafeRx = New-Object System.Text.RegularExpressions.Regex('^[A-Z0-9\-\.]+$', [System.Text.RegularExpressions.RegexOptions]::Compiled)

function Get-APicDir {
    if ($null -eq $state.APic.Dir) { $state.APic.Dir = Join-Path (Get-CerTempDir) 'slike-artikala' }
    return $state.APic.Dir
}
# kljuc -> naziv fajla u kesu (pamti se; isto kao $APicNameFn)
function Get-APicName([string]$key) {
    $n = $state.APic.Names[$key]
    if ($null -ne $n) { return $n }
    $i = $key.LastIndexOf('|'); $id = $key.Substring(0, $i)
    if ($APicSafeRx.IsMatch($id)) { $n = $id + '~' + $key.Substring($i + 1) + '.jpg' } else { $n = & $APicNameFn $id ([long]$key.Substring($i + 1)) }
    $state.APic.Names[$key] = $n
    return $n
}
# nazivi fajlova koji postoje u kesu (jedno citanje foldera umjesto provjere fajl po fajl)
function Get-APicExisting {
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $dir = Get-APicDir
    if ([System.IO.Directory]::Exists($dir)) { foreach ($f in [System.IO.Directory]::EnumerateFiles($dir, '*.jpg')) { [void]$set.Add([System.IO.Path]::GetFileName($f)) } }
    return , $set
}
# kljucevi cijih slika nema u kesu
function Get-APicMissing([string[]]$keys) {
    $have = Get-APicExisting
    $names = $state.APic.Names
    $miss = New-Object 'System.Collections.Generic.List[string]'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($k in $keys) {
        if (-not $k -or -not $seen.Add($k)) { continue }
        $n = $names[$k]
        if ($null -eq $n) {
            # isto kao Get-APicName, bez poziva funkcije (13.000 kljuceva)
            $i = $k.LastIndexOf('|'); $id = $k.Substring(0, $i)
            if ($APicSafeRx.IsMatch($id)) { $n = $id + '~' + $k.Substring($i + 1) + '.jpg' } else { $n = & $APicNameFn $id ([long]$k.Substring($i + 1)) }
            $names[$k] = $n
        }
        if (-not $have.Contains($n)) { $miss.Add($k) }
    }
    return , [string[]]$miss.ToArray()
}
# kljuc slike: "IDENT|bajtova" ($null = artikal bez slike)
function Get-APicKey($drv) {
    if ($drv -isnot [System.Data.DataRowView] -or -not $drv.Row.Table.Columns.Contains('SlikaB')) { return $null }
    $len = $drv['SlikaB']
    if ($len -is [System.DBNull] -or [long]$len -le 0) { return $null }
    return ([string]$drv['Ident']).Trim().ToUpperInvariant() + '|' + [long]$len
}
function Get-APicFile([string]$key) { return [System.IO.Path]::Combine((Get-APicDir), (Get-APicName $key)) }

# Pozadina: slike za spisak identa iz baze, smanjene na $px (bez povecavanja), JPG kvalitet 86, u $dir. $prog (sinhronizovana
# tabela, opciono): Done = obradjeno, Stop = prekid izmedju grupa. Impersonacija (NetCredContext) kao u $OSqlWorker.
$APicWorker = {
    param($c, $auth, $encrypt, [string[]]$ids, [string]$dir, [int]$px, $prog, [string]$nameFn)
    $ErrorActionPreference = 'Stop'
    $items = New-Object System.Collections.ArrayList
    try {
        Add-Type -AssemblyName System.Drawing
        $name = [scriptblock]::Create($nameFn)
        if (-not [System.IO.Directory]::Exists($dir)) { [void][System.IO.Directory]::CreateDirectory($dir) }
        $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
        $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
        $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]86)
        $imp = $null; if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }   # 3.47.0: SQL prijava bez impersonacije
        try {
            $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
            $b['Data Source'] = $c.Server; $b['Initial Catalog'] = $c.Database; $b['Application Name'] = 'CerIT'; $b['Pooling'] = $false
            $b['Connect Timeout'] = 10; $b['Encrypt'] = [bool]$encrypt; $b['TrustServerCertificate'] = $true
            if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }   # 3.47.0
            $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
            try {
                $conn.Open()
                for ($i = 0; $i -lt $ids.Count; $i += 16) {
                    if ($null -ne $prog -and $prog.Stop) { break }
                    $chunk = @($ids[$i..([Math]::Min($i + 15, $ids.Count - 1))])
                    $xml = '<r>' + (($chunk | ForEach-Object { '<i>' + [System.Security.SecurityElement]::Escape([string]$_) + '</i>' }) -join '') + '</r>'
                    $cmd = $conn.CreateCommand()
                    $cmd.CommandTimeout = 180
                    $cmd.CommandText = "SELECT si.acIdent, si.acPicture FROM dbo.tHE_SetItem si WHERE si.acIdent IN (SELECT LTRIM(RTRIM(x.i.value('.', 'varchar(100)'))) FROM @ids.nodes('/r/i') x(i)) AND DATALENGTH(si.acPicture) > 0"
                    $prm = $cmd.Parameters.Add('@ids', [System.Data.SqlDbType]::Xml); $prm.Value = $xml
                    $rd = $cmd.ExecuteReader([System.Data.CommandBehavior]::SequentialAccess)
                    try {
                        while ($rd.Read()) {
                            $id = ([string]$rd.GetValue(0)).Trim()
                            $bytes = [byte[]]$rd.GetValue(1)
                            $ok = $false
                            try {
                                $file = Join-Path $dir (& $name $id $bytes.Length)
                                $ms = New-Object System.IO.MemoryStream(, $bytes)
                                try {
                                    $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
                                    try {
                                        $sc = [Math]::Min(1.0, [Math]::Min($px / [double]$src.Width, $px / [double]$src.Height))
                                        $w = [Math]::Max(1, [int][Math]::Round($src.Width * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.Height * $sc))
                                        $bmp = New-Object System.Drawing.Bitmap($w, $h)
                                        try {
                                            $g = [System.Drawing.Graphics]::FromImage($bmp)
                                            $ia = New-Object System.Drawing.Imaging.ImageAttributes
                                            try {
                                                $g.Clear([System.Drawing.Color]::White)                    # providna pozadina (PNG) -> bijela
                                                $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                                                $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                                                $ia.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)    # bez tamnog ruba
                                                $g.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, $w, $h)), 0, 0, $src.Width, $src.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
                                            } finally { $ia.Dispose(); $g.Dispose() }
                                            $tmp = "$file.$([guid]::NewGuid().ToString('N')).tmp"
                                            $bmp.Save($tmp, $codec, $ep)
                                            if ([System.IO.File]::Exists($file)) { [System.IO.File]::Delete($file) }
                                            [System.IO.File]::Move($tmp, $file)
                                            $ok = $true
                                        } finally { $bmp.Dispose() }
                                    } finally { $src.Dispose() }
                                } finally { $ms.Dispose() }
                            } catch { }
                            [void]$items.Add(@{ Id = $id; Len = $bytes.Length; Ok = $ok })
                            if ($null -ne $prog) { $prog.Done = [int]$prog.Done + 1 }
                        }
                    } finally { $rd.Dispose() }
                }
            } finally { $conn.Dispose() }
        } finally { if ($imp) { $imp.Dispose() } }
        return @{ Ok = $true; Items = $items; Error = '' }
    } catch {
        $ex = $_.Exception
        while ($ex -is [System.Management.Automation.MethodInvocationException] -and $null -ne $ex.InnerException) { $ex = $ex.InnerException }
        return @{ Ok = $false; Items = $items; Error = $ex.Message }
    }
}
function New-APicPs($conn, [string[]]$keys, $prog, $pool) {
    $ids = [string[]]@($keys | ForEach-Object { $_.Substring(0, $_.LastIndexOf('|')) })
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $pool
    [void]$ps.AddScript($APicWorker.ToString()).AddArgument($conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument($ids).AddArgument((Get-APicDir)).AddArgument([int]$APicMasterPx).AddArgument($prog).AddArgument($APicNameFn.ToString())
    return $ps
}
# slicica za tabelu iz kesa na disku (dekodira se odmah u malu sliku, fajl ostaje slobodan)
function Add-APicMem([string]$key) {
    $p = $state.APic
    $f = Get-APicFile $key
    if (-not [System.IO.File]::Exists($f)) { return $false }
    try {
        $bi = New-Object System.Windows.Media.Imaging.BitmapImage
        $bi.BeginInit()
        $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.CreateOptions = [System.Windows.Media.Imaging.BitmapCreateOptions]::IgnoreColorProfile
        $bi.DecodePixelHeight = 80
        $bi.UriSource = New-Object System.Uri($f)
        $bi.EndInit()
        $bi.Freeze()
    } catch { return $false }
    if (-not $p.Mem.ContainsKey($key)) { $p.MemQ.Enqueue($key) }
    $p.Mem[$key] = $bi
    while ($p.MemQ.Count -gt 1500) { $p.Mem.Remove($p.MemQ.Dequeue()) }      # najvise 1.500 slicica u memoriji (~25 MB)
    return $true
}
# red tabele: slicica iz memorije ili ceka ucitavanje
function Set-APicRow($g, $row) {
    $k = Get-APicKey $row.Item
    $g.Rows[$row] = $k
    $img = $null
    if ($null -ne $k) { $img = $state.APic.Mem[$k] }
    if (-not [object]::ReferenceEquals($row.Tag, $img)) { $row.Tag = $img }
    if ($null -ne $k -and $null -eq $img -and $g.Col.Visibility -eq [System.Windows.Visibility]::Visible -and -not $state.APic.Fail.ContainsKey($k)) { Start-APicTimer }
}
function Update-APicRows($grid) {
    $g = $state.APic.Grids[[System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($grid)]
    if ($null -eq $g) { return }
    foreach ($row in @($g.Rows.Keys)) { Set-APicRow $g $row }
}
function Update-APicAllRows {
    foreach ($g in @($state.APic.Grids.Values)) {
        foreach ($row in @($g.Rows.Keys)) {
            $k = $g.Rows[$row]
            if ($null -eq $k) { continue }
            $img = $state.APic.Mem[$k]
            if ($null -ne $img -and -not [object]::ReferenceEquals($row.Tag, $img)) { $row.Tag = $img }
        }
    }
}
# nova pretraga: slike koje nisu mogle da se ucitaju pokusavaju se ponovo
function Reset-APicFail { $state.APic.Fail.Clear(); $state.APic.Err = '' }
function Start-APicTimer {
    $p = $state.APic
    if ($null -eq $p.Timer) {
        $p.Timer = New-Object System.Windows.Threading.DispatcherTimer
        $p.Timer.Interval = [TimeSpan]::FromMilliseconds(120)
        $p.Timer.Add_Tick({ try { Step-APic } catch { $state.APic.Timer.Stop(); Write-AuditLog "SLIKE   tabela: $($_.Exception.Message)" } })
    }
    if (-not $p.Timer.IsEnabled) { $p.Timer.Start() }
}
# korak (svakih 120 ms dok ima posla): zavrsen posao u pozadini -> slicice; slike redova na ekranu iz kesa na disku ili iz baze
function Step-APic {
    $p = $state.APic
    if ($null -ne $p.Job) {
        if (-not $p.Job.H.IsCompleted) { return }
        $res = $null
        try { $out = $p.Job.PS.EndInvoke($p.Job.H); if ($null -ne $out -and $out.Count -gt 0) { $res = $out[0] } } catch { } finally { $p.Job.PS.Dispose() }
        $asked = $p.Job.Keys
        $p.Job = $null
        if ($null -ne $res -and -not $res.Ok) { $p.Err = [string]$res.Error }
        foreach ($k in $asked) { if (-not (Add-APicMem $k)) { $p.Fail[$k] = $true } }
        Update-APicAllRows
    }
    $need = New-Object 'System.Collections.Generic.List[string]'
    $seen = @{}
    $conn = $null
    foreach ($g in @($p.Grids.Values)) {
        if ($g.Col.Visibility -ne [System.Windows.Visibility]::Visible -or -not $g.Grid.IsVisible) { continue }
        foreach ($row in @($g.Rows.Keys)) {
            $k = $g.Rows[$row]
            if ($null -eq $k -or $p.Mem.ContainsKey($k) -or $p.Fail.ContainsKey($k) -or $seen.ContainsKey($k)) { continue }
            $seen[$k] = $true; $need.Add($k)
            if ($null -eq $conn) { $conn = & $g.Conn }
        }
    }
    if ($need.Count -eq 0) { $p.Timer.Stop(); return }
    $rest = New-Object 'System.Collections.Generic.List[string]'
    $n = 0; $any = $false
    foreach ($k in $need) {
        if ($n -lt 30 -and [System.IO.File]::Exists((Get-APicFile $k))) { $n++; if (Add-APicMem $k) { $any = $true } else { $p.Fail[$k] = $true } }
        else { $rest.Add($k) }
    }
    if ($any) { Update-APicAllRows }
    if ($rest.Count -eq 0) { return }
    if ($null -eq $conn) { foreach ($k in $rest) { $p.Fail[$k] = $true }; return }
    if ($null -eq $p.Pool) {
        $p.Pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 1)
        $p.Pool.Open()
    }
    $keys = [string[]]@($rest | Select-Object -First 24)
    $ps = New-APicPs $conn $keys $null $p.Pool
    $p.Job = @{ PS = $ps; H = $ps.BeginInvoke(); Keys = $keys }
}
# Klik na sliku u tabeli (3.38.0): originalna slika iz baze preko cijelog ekrana (tamna pozadina, slika u punoj velicini ili
# smanjena da stane na ekran). Zatvara se klikom, tasterom Esc ili prelaskom u drugi prozor.
function Show-APicFull($grid, $drv) {
    if ($drv -isnot [System.Data.DataRowView]) { return }
    $k = Get-APicKey $drv
    if ($null -eq $k) { return }
    $ident = ([string]$drv['Ident']).Trim()
    $owner = [System.Windows.Window]::GetWindow($grid)
    $conn = Get-APicGridConn $grid
    $bytes = $null
    if ($null -ne $conn) {
        try { Invoke-OSql $conn 'SET NOCOUNT ON; SELECT TOP 1 acPicture FROM dbo.tHE_SetItem WHERE acIdent = @id;' @{ '@id' = $ident } 'scalar' 60; $bytes = $state.ORes } catch { $bytes = $null }
    }
    if ($bytes -isnot [byte[]] -or $bytes.Length -eq 0) {
        $f = Get-APicFile $k                                                 # bez baze: zapamcena (smanjena) slika
        if ([System.IO.File]::Exists($f)) { $bytes = [System.IO.File]::ReadAllBytes($f) } else { Show-Toast "Slika artikla $ident nije dostupna." 'err'; return }
    }
    try {
        $bi = [System.Windows.Media.Imaging.BitmapImage]::new()
        $bi.BeginInit()
        $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.StreamSource = [System.IO.MemoryStream]::new([byte[]]$bytes)
        $bi.EndInit()
        $bi.Freeze()
    } catch { Show-Toast "Slika artikla $ident se ne može prikazati (format slike)." 'err'; return }
    $w = [System.Windows.Window]::new()
    $w.WindowStyle = [System.Windows.WindowStyle]::None
    $w.AllowsTransparency = $true
    $w.ResizeMode = [System.Windows.ResizeMode]::NoResize
    $w.ShowInTaskbar = $false
    $w.Topmost = $true
    $w.Title = "Slika artikla $ident"
    $w.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromArgb(0xEB, 0x0B, 0x0B, 0x0E))
    if ($null -ne $owner) { $ow = Get-CerOwner $owner; $w.Owner = $ow; $w.WindowStartupLocation = [System.Windows.WindowStartupLocation]::Manual; $w.Left = $ow.Left + 20; $w.Top = $ow.Top + 20 }
    $w.Width = 400; $w.Height = 300
    $w.WindowState = [System.Windows.WindowState]::Maximized                 # ekran na kome je prozor Cer IT-a
    $g = [System.Windows.Controls.Grid]::new()
    foreach ($h in @('*', 'Auto')) { $rd = [System.Windows.Controls.RowDefinition]::new(); $rd.Height = $(if ($h -eq '*') { [System.Windows.GridLength]::new(1, 'Star') } else { [System.Windows.GridLength]::Auto }); $g.RowDefinitions.Add($rd) }
    $img = [System.Windows.Controls.Image]::new()
    $img.Source = $bi
    $img.Stretch = [System.Windows.Media.Stretch]::Uniform
    $img.StretchDirection = [System.Windows.Controls.StretchDirection]::DownOnly    # puna velicina; veca od ekrana se smanji
    $img.Margin = [System.Windows.Thickness]::new(48, 48, 48, 12)
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($img, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    [void]$g.Children.Add($img)
    $cap = [System.Windows.Controls.TextBlock]::new()
    $naz = $(if ($drv.Row.Table.Columns.Contains('Naziv')) { ([string]$drv['Naziv']).Trim() } else { '' })
    $cap.Text = $ident + $(if ($naz) { '  ·  ' + $naz } else { '' }) + "  ·  $($bi.PixelWidth) x $($bi.PixelHeight) px, $([Math]::Max(1, [Math]::Round($bytes.Length / 1KB))) KB"
    $cap.Foreground = [System.Windows.Media.Brushes]::White
    $cap.FontSize = 14
    $cap.HorizontalAlignment = 'Center'
    $cap.TextTrimming = 'CharacterEllipsis'
    $cap.Margin = [System.Windows.Thickness]::new(48, 0, 48, 6)
    $hint = [System.Windows.Controls.TextBlock]::new()
    $hint.Text = 'Klik ili Esc - zatvori'
    $hint.Foreground = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color]::FromArgb(0x99, 0xFF, 0xFF, 0xFF))
    $hint.FontSize = 11.5
    $hint.HorizontalAlignment = 'Center'
    $hint.Margin = [System.Windows.Thickness]::new(0, 0, 0, 18)
    $sp = [System.Windows.Controls.StackPanel]::new()
    [System.Windows.Controls.Grid]::SetRow($sp, 1)
    [void]$sp.Children.Add($cap); [void]$sp.Children.Add($hint)
    [void]$g.Children.Add($sp)
    $w.Content = $g
    $w.Tag = [DateTime]::Now
    $w.Add_KeyDown({ param($s, $e) if ($e.Key -eq [System.Windows.Input.Key]::Escape) { $e.Handled = $true; $s.Close() } })
    # klik zatvara (ne odmah poslije otvaranja - drugi klik dvoklika na sliku)
    $w.Add_MouseLeftButtonUp({ param($s, $e) if (([DateTime]::Now - [DateTime]$s.Tag).TotalMilliseconds -gt 450) { $s.Close() } })
    $w.Add_Deactivated({ param($s, $e) try { $s.Close() } catch { } })
    $w.Show()
    [void]$w.Activate()
    [void]$w.Focus()                                                         # Esc odmah radi
}
# klik u celiji Slika artikla: slika preko cijelog ekrana (samo artikal sa slikom)
function Invoke-APicCellClick($grid, $e) {
    $cell = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridCell])
    if ($null -eq $cell -or $null -eq $cell.Column) { return }
    $isPic = $false
    foreach ($x in $ExportPicCols) { if ([object]::ReferenceEquals($x, $cell.Column)) { $isPic = $true } }
    if (-not $isPic) { return }
    $row = Get-Ancestor $cell ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $null -eq (Get-APicKey $row.Item)) { return }
    $e.Handled = $true
    $state.APicClickGrid = $grid; $state.APicClickRow = $row.Item
    Invoke-Later ([System.Windows.Window]::GetWindow($grid)) { Show-APicFull $state.APicClickGrid $state.APicClickRow }      # poslije klika (upit na bazu)
}
# tabela sa kolonom Slika: $connFn = konekcija iz koje je tabela ucitana, $col = kolona Slika
function Register-APicGrid($grid, [scriptblock]$connFn, $col) {
    $id = [System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($grid)
    $state.APic.Grids[$id] = @{ Grid = $grid; Conn = $connFn; Col = $col; Rows = @{} }
    $grid.Add_LoadingRow({ param($s, $e) $g = $state.APic.Grids[[System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($s)]; if ($null -ne $g) { Set-APicRow $g $e.Row } })
    $grid.Add_UnloadingRow({ param($s, $e) $g = $state.APic.Grids[[System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($s)]; if ($null -ne $g) { $g.Rows.Remove($e.Row) } })
    $grid.AddHandler([System.Windows.UIElement]::PreviewMouseLeftButtonUpEvent, [System.Windows.Input.MouseButtonEventHandler]{ param($s, $e) Invoke-APicCellClick $s $e }, $true)
    $grid.Add_IsVisibleChanged({ param($s, $e) if ($s.IsVisible) { Update-APicRows $s } })      # povratak na stranicu: slike koje fale
}
# 3.58.0: tabela iz prozora koji se zatvara (Prati artikal) - bez daljeg ucitavanja slika za nju
function Unregister-APicGrid($grid) {
    if ($null -eq $grid) { return }
    [void]$state.APic.Grids.Remove([System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($grid))
}
Register-APicGrid $oaGrid { $state.OAConn } $state.OACols['SlikaB']

# ---------- slike za izvoz (Excel, PDF, prilog mejla) ----------
# Prije izvoza: slike koje jos nisu u kesu ucitaju se iz baze (napredak i Prekini u prozoru). $false = korisnik je prekinuo.
function Initialize-APicFiles($win, $conn, [string[]]$keys) {
    $miss = Get-APicMissing $keys
    if ($miss.Count -eq 0 -or $null -eq $conn) { return $true }
    $prog = [hashtable]::Synchronized(@{ Done = 0; Total = $miss.Count; Stop = $false })
    $ps = New-APicPs $conn $miss $prog $OPool
    $state.PicStop = $false
    $txt = 'Učitavam slike artikala'
    Show-OLoader $win $true "$($txt): 0 / $($miss.Count)" -Cancelable
    $tb = $win.FindName('LoaderText')
    $res = $null
    try {
        $h = $ps.BeginInvoke()
        while (-not $h.IsCompleted) {
            if ($state.PicStop) { $prog.Stop = $true }
            if ($null -ne $tb) { $tb.Text = "$($txt): $($prog.Done) / $($prog.Total)$(if ($prog.Stop) { ' - prekidam...' })" }
            Flush-UI $win
            Start-Sleep -Milliseconds 40
        }
        $out = $ps.EndInvoke($h)
        if ($null -ne $out -and $out.Count -gt 0) { $res = $out[0] }
    } finally { Show-OLoader $win $false; $ps.Dispose() }
    if ($prog.Stop) { return $false }
    if ($null -ne $res -and -not $res.Ok) { Write-AuditLog "SLIKE   izvoz: $($res.Error)" }
    Update-APicAllRows
    return $true
}
# kljuc slike -> fajl u kesu (samo slike koje postoje)
function Get-APicFilesMap([string[]]$keys) {
    $map = @{}
    $have = Get-APicExisting
    $dir = Get-APicDir
    $names = $state.APic.Names
    foreach ($k in $keys) {
        if (-not $k) { continue }
        $n = $names[$k]
        if ($null -eq $n) { $n = Get-APicName $k }
        if ($have.Contains($n)) { $map[$k] = $dir + [System.IO.Path]::DirectorySeparatorChar + $n }
    }
    return $map
}
# konekcija tabele sa kolonom Slika (za ucitavanje slika pred izvoz)
function Get-APicGridConn($grid) {
    $g = $state.APic.Grids[[System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($grid)]
    if ($null -eq $g) { return $null }
    return (& $g.Conn)
}

# ---------- velicina slika u izvozu (Excel, PDF, prilog mejla): izbor ili upisana vrijednost u px; pamti se u [Izvoz] SlikaPx ----------
$APicSizes = @('Bez slika', '40 px - male', '64 px - srednje', '96 px - velike', '128 px - vrlo velike', '200 px - najveće')
function Get-APicPxSaved {
    $v = 0
    if ([int]::TryParse([string]$state.IniSaved['Izvoz/SlikaPx'], [ref]$v) -and ($v -eq 0 -or ($v -ge 24 -and $v -le 400))) { return $v }
    return 64
}
# tekst iz polja -> px (0 = bez slika, -1 = nije broj)
function ConvertFrom-APicSizeText([string]$t) {
    $t = $t.Trim()
    if ($t -match '(?i)^bez') { return 0 }
    if ($t -match '(\d+)') { return [Math]::Max(24, [Math]::Min(400, [int]$Matches[1])) }
    return -1
}
function Save-APicPx([int]$px) {
    if ([string]$state.IniSaved['Izvoz/SlikaPx'] -cne [string]$px -and (Update-IniFile $IniFile ([ordered]@{ 'Izvoz/SlikaPx' = [string]$px }))) { $state.IniSaved['Izvoz/SlikaPx'] = [string]$px }
}
function Get-APicSizeFromCombo($cmb) {
    $t = [string]$cmb.Text
    if (-not $t.Trim() -and $null -ne $cmb.SelectedItem) { $t = [string]$cmb.SelectedItem }
    $v = ConvertFrom-APicSizeText $t
    if ($v -lt 0) { $v = Get-APicPxSaved }
    return $v
}
# polje velicine: ponudjene velicine, zapamcena izabrana; $onChange poslije svake promjene (izbor ili kucanje)
# $px = pocetna velicina (-1 = zapamcena u [Izvoz] SlikaPx); -NoNone = bez izbora "Bez slika" (izvjestaji: kolona se iskljuci kvacicom)
function Initialize-APicSizeCombo($cmb, [scriptblock]$onChange, [int]$px = -1, [switch]$NoNone) {
    $list = @($APicSizes | Where-Object { -not ($NoNone -and $_ -match '(?i)^bez') })
    foreach ($x in $list) { [void]$cmb.Items.Add($x) }
    if ($px -lt 0) { $px = Get-APicPxSaved }
    if ($NoNone -and $px -le 0) { $px = 64 }
    $hit = @(for ($i = 0; $i -lt $list.Count; $i++) { if ((ConvertFrom-APicSizeText $list[$i]) -eq $px) { $i } })
    if ($hit.Count -gt 0) { $cmb.SelectedIndex = $hit[0] } else { $cmb.Text = "$px px" }
    $cmb.Tag = $onChange
    # izbor sa spiska mijenja i tekst polja, pa je TextChanged dovoljan (jednom po promjeni)
    $cmb.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{ param($s, $e) if ($s.Tag) { & $s.Tag } })
}
# opis izbora: broj slika, velicina, procjena velicine fajla; $miss = slika koje jos nisu u kesu (racuna se jednom, Get-APicMissing)
function Get-APicSizeHint([int]$px, [int]$n, [int]$miss, [switch]$Mail, [switch]$Pdf) {
    # 3.39.0: kratko - samo podaci (broj slika, procjena velicine, upozorenje), bez objasnjenja
    if ($px -le 0) { return '' }
    $emb = [Math]::Min(400, 2 * $px)
    $mb = $n * ($emb * $emb * 0.12 + 600) / 1MB
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add("$n slika")
    if (-not $Pdf) { [void]$parts.Add("~$([Math]::Max(0.1, [Math]::Round($mb, 1))) MB") }
    if ($miss -gt 0) { [void]$parts.Add("$miss iz baze") }
    $t = $parts -join '  ·  '
    if ($Mail -and $mb -gt 18) { $t += '  ·  veće od 20 MB za mejl' }
    return $t
}

# ---------- UVOZ SLIKA PREVLACENJEM (3.44.0) ----------
# Dugme Uvoz slika (Artikli, Slike) otvara prozor sa zonom za prevlacenje (slike ili folder sa slikama) i dugmetom Izaberi
# slike. Naziv fajla bez ekstenzije = ident artikla (81898.jpg -> 81898, 81898-AB.jpg -> 81898-AB). Svaka slika se odmah
# prilagodi kao "Prilagodi oznacene slike" (JPG $PicSize x $PicSize, kvalitet $PicQuality, proporcije se cuvaju, visak
# bijelo) i ceka u spisku; artikal se provjeri u bazi (postoji li, ima li vec sliku). U bazu se upisuje tek na Uvezi:
# postojeca slika se prvo sacuva u Podaci\Rezervne slike\<datum vrijeme>\ident.jpg, pa se zamijeni; audit log.
$picImportXaml = Get-CerText 'xaml\picImport.xaml'
$PicImpExt = @('.jpg', '.jpeg', '.jfif', '.png', '.bmp', '.gif', '.tif', '.tiff', '.webp', '.heic', '.ico')
$state.PicImp = $null

# "1 sliku", "3 slike", "5 slika" (Uvezi / Uvesti ...)
function Get-OPicWord([int]$n) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n sliku" }
    if ($n % 10 -ge 2 -and $n % 10 -le 4 -and ($n % 100 -lt 12 -or $n % 100 -gt 14)) { return "$n slike" }
    return "$n slika"
}
function Format-OPicKB([long]$n) {
    if ($n -ge 1MB) { return ([Math]::Round($n / 1MB, 1)).ToString('0.0', $PdfCulture) + ' MB' }
    return ([Math]::Max(1, [Math]::Round($n / 1KB))).ToString() + ' KB'
}
# slika iz fajla reda: procitaj, prilagodi, slicica; greska ostaje u Status
function Set-OPicImpImage($r, [bool]$up) {
    $r['Bytes'] = [System.DBNull]::Value; $r['Thumb'] = [System.DBNull]::Value; $r['Ok'] = $false
    try {
        $bytes = [System.IO.File]::ReadAllBytes([string]$r['Putanja'])
        $fr = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.IO.MemoryStream(, $bytes)),
                [System.Windows.Media.Imaging.BitmapCreateOptions]::DelayCreation, [System.Windows.Media.Imaging.BitmapCacheOption]::None)
        $ow = $fr.PixelWidth; $oh = $fr.PixelHeight
        $new = Convert-OImageFit $bytes $PicSize $PicSize $PicQuality $up
        $r['Original'] = (Format-OPicKB $bytes.Length) + '  ·  ' + $ow + ' × ' + $oh
        $r['Nova'] = (Format-OPicKB $new.Length) + '  ·  ' + $PicSize + ' × ' + $PicSize
        $r['Bytes'] = $new
        $r['Thumb'] = (New-OBitmap $new 100)
        $r['Status'] = ''
    } catch {
        $m = $_.Exception.Message
        if ($_.Exception.InnerException) { $m = $_.Exception.InnerException.Message }
        $r['Original'] = ''; $r['Nova'] = ''
        $r['Status'] = 'Greška: slika se ne može pročitati (' + ($m -replace '\s+', ' ').Trim() + ')'
    }
}
# provjera identa: oblik (najvise 16 znakova), duplikati (prvi ostaje), artikal u bazi i njegova trenutna slika
function Update-OPicImpCheck {
    $p = $state.PicImp
    $ids = New-Object System.Collections.ArrayList
    $seen = @{}
    foreach ($r in $p.Table.Rows) {
        $st = [string]$r['Status']
        if ($st -like 'Greška: slika*' -or $st -eq 'Uvezeno') { continue }
        $r['Ok'] = $false
        $id = [string]$r['Ident']
        if ($id.Length -lt 1 -or $id.Length -gt 16 -or $id -notmatch '^[A-Za-z0-9][A-Za-z0-9\-\./_]*$') { $r['Status'] = 'Naziv fajla nije ident artikla (do 16 znakova: slova, cifre, - . / _)'; continue }
        $k = $id.ToUpperInvariant()
        if ($seen.ContainsKey($k)) { $r['Status'] = 'Duplikat - ovaj ident je već u spisku'; continue }
        $seen[$k] = $r
        [void]$ids.Add($id)
    }
    if ($ids.Count -eq 0) { Update-OPicImpInfo; return }
    $conn = Get-OConn $p.Status
    if ($null -eq $conn) {
        foreach ($k in $seen.Keys) { $seen[$k]['Status'] = 'Nije provjereno u bazi (nema veze sa bazom)' }
        Update-OPicImpInfo; return
    }
    $p.Conn = $conn
    try {
        Invoke-OSql $conn $sqlOpPicImpCheck @{ '@ids' = (New-OXmlParam $ids) } 'table' 60
        $found = @{}
        foreach ($row in $state.ORes.Tables[0].Rows) { if ($row['Pravi'] -isnot [System.DBNull]) { $found[([string]$row['Ident']).Trim().ToUpperInvariant()] = $row } }
        foreach ($k in $seen.Keys) {
            $r = $seen[$k]
            $db = $found[$k]
            if ($null -eq $db) { $r['Status'] = 'Nema artikla sa ovim identom'; $r['Naziv'] = ''; $r['Trenutna'] = ''; continue }
            $old = [long]$db['Bajtova']
            $r['Pravi'] = ([string]$db['Pravi']).Trim()
            $r['Naziv'] = ([string]$db['Naziv']).Trim()
            $r['Stara'] = $old
            $r['Trenutna'] = $(if ($old -gt 0) { Format-OPicKB $old } else { 'nema' })
            $r['Status'] = $(if ($old -gt 0) { 'Spremno - zamjenjuje postojeću sliku' } else { 'Spremno' })
            $r['Ok'] = $true
        }
    } catch {
        Set-Msg $p.Status ('Provjera u bazi nije uspjela: ' + $_.Exception.Message) 'err'
        foreach ($k in $seen.Keys) { $seen[$k]['Status'] = 'Nije provjereno u bazi' }
    }
    Update-OPicImpInfo
}
function Update-OPicImpInfo {
    $p = $state.PicImp
    if ($null -eq $p) { return }
    $t = $p.Table
    $n = $t.Rows.Count
    $ok = 0; $repl = 0; $miss = 0; $err = 0; $done = 0
    foreach ($r in $t.Rows) {
        $st = [string]$r['Status']
        if ($r['Ok'] -eq $true) { $ok++; if ([long]$r['Stara'] -gt 0) { $repl++ } }
        elseif ($st -eq 'Uvezeno') { $done++ }
        elseif ($st -like 'Nema artikla*') { $miss++ }
        else { $err++ }
    }
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add("U spisku: $n")
    [void]$parts.Add("spremno: $ok" + $(if ($repl) { " (zamjenjuje postojeću: $repl)" } else { '' }))
    if ($miss) { [void]$parts.Add("nema artikla: $miss") }
    if ($err) { [void]$parts.Add("ne uvozi se: $err") }
    if ($done) { [void]$parts.Add("uvezeno: $done") }
    $p.Info.Text = $(if ($n -gt 0) { $parts -join '   ·   ' } else { '' })
    $p.Go.IsEnabled = ($ok -gt 0)
    $p.Go.Content = $(if ($ok -gt 0) { 'Uvezi ' + (Get-OPicWord $ok) } else { 'Uvezi slike' })
    $p.Clear.IsEnabled = ($n -gt 0)
    $p.Remove.IsEnabled = ($p.Grid.SelectedItems.Count -gt 0)
    Show-Visible $p.Empty ($n -eq 0)
}
# nove slike (fajlovi i folderi) u spisak: prilagode se jedna po jedna (napredak, Prekini), pa provjera u bazi
# 3.66.0: $idMap = putanja -> ident (slika prevucena na red artikla ide tom artiklu, bez obzira na naziv fajla)
function Add-OPicImpFiles([string[]]$paths, $idMap = $null) {
    $p = $state.PicImp
    if ($null -eq $p) { return }
    $files = New-Object System.Collections.ArrayList
    $skip = 0
    foreach ($x in $paths) {
        if ([System.IO.Directory]::Exists($x)) {
            foreach ($f in [System.IO.Directory]::GetFiles($x)) { if ($PicImpExt -contains [System.IO.Path]::GetExtension($f).ToLowerInvariant()) { [void]$files.Add($f) } else { $skip++ } }
        } elseif ([System.IO.File]::Exists($x)) {
            if ($PicImpExt -contains [System.IO.Path]::GetExtension($x).ToLowerInvariant()) { [void]$files.Add($x) } else { $skip++ }
        }
    }
    $have = @{}
    foreach ($r in $p.Table.Rows) { $have[[string]$r['Putanja']] = $true }
    $new = New-Object System.Collections.ArrayList
    foreach ($f in $files) { if (-not $have.ContainsKey($f)) { $have[$f] = $true; [void]$new.Add($f) } }
    if ($new.Count -eq 0) {
        Set-Msg $p.Status $(if ($skip -gt 0) { "Nijedna slika nije dodata: $skip fajlova nisu slike (JPG, PNG, BMP, GIF, TIFF, WEBP)." } elseif ($files.Count -gt 0) { 'Te slike su već u spisku.' } else { 'Nema slika za dodavanje.' }) 'err'
        return
    }
    $w = $p.Win
    $up = ($p.Up.IsChecked -eq $true)
    $state.PicStop = $false
    $state.LoaderHold = $true
    Set-Busy $w $true
    Show-OLoader $w $true "Prilagođavam 0 / $($new.Count)..." -Cancelable
    $added = 0
    try {
        $i = 0
        foreach ($f in $new) {
            if ($state.PicStop) { break }
            $i++
            $w.FindName('LoaderText').Text = "Prilagođavam $i / $($new.Count):  $([System.IO.Path]::GetFileName($f))"
            Flush-UI $w
            $r = $p.Table.NewRow()
            $r['Fajl'] = [System.IO.Path]::GetFileName($f)
            $r['Putanja'] = $f
            $r['Ident'] = $(if ($null -ne $idMap -and $idMap.ContainsKey($f)) { [string]$idMap[$f] } else { [System.IO.Path]::GetFileNameWithoutExtension($f).Trim() })
            $r['Pravi'] = ''; $r['Naziv'] = ''; $r['Trenutna'] = ''; $r['Stara'] = 0; $r['Ok'] = $false
            Set-OPicImpImage $r $up
            $p.Table.Rows.Add($r)
            $added++
        }
    }
    finally {
        $state.LoaderHold = $false
        Show-OLoader $w $false
        Set-Busy $w $false
    }
    Set-Msg $p.Status ("Dodato slika: $added" + $(if ($state.PicStop) { ' (prekinuto)' } else { '' }) + $(if ($skip -gt 0) { "  ·  preskočeno (nisu slike): $skip" } else { '' })) 'muted'
    Update-OPicImpCheck
}
# Uvecaj manje slike promijenjeno: sve koje jos nisu uvezene se prilagode ponovo (iz fajla)
function Update-OPicImpAll {
    $p = $state.PicImp
    $rows = @($p.Table.Rows | Where-Object { [string]$_['Status'] -ne 'Uvezeno' })
    if ($rows.Count -eq 0) { return }
    $w = $p.Win
    $up = ($p.Up.IsChecked -eq $true)
    $state.PicStop = $false
    $state.LoaderHold = $true
    Set-Busy $w $true
    Show-OLoader $w $true "Prilagođavam 0 / $($rows.Count)..." -Cancelable
    try {
        $i = 0
        foreach ($r in $rows) {
            if ($state.PicStop) { break }
            $i++
            $w.FindName('LoaderText').Text = "Prilagođavam $i / $($rows.Count):  $($r['Fajl'])"
            Flush-UI $w
            Set-OPicImpImage $r $up
        }
    }
    finally { $state.LoaderHold = $false; Show-OLoader $w $false; Set-Busy $w $false }
    Update-OPicImpCheck
}
function Remove-OPicImpSelected {
    $p = $state.PicImp
    $sel = @($p.Grid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row })
    if ($sel.Count -eq 0) { return }
    foreach ($r in $sel) { $r.Delete() }
    $p.Table.AcceptChanges()
    Set-Msg $p.Status "Uklonjeno iz spiska: $($sel.Count)" 'muted'
    Update-OPicImpCheck
}
# Uvezi: rezervna kopija postojece slike, pa nova slika u bazu (jedna po jedna, napredak, Prekini)
function Invoke-OPicImport {
    $p = $state.PicImp
    $ready = @($p.Table.Select('Ok = true'))
    if ($ready.Count -eq 0) { return }
    $conn = $p.Conn
    if ($null -eq $conn) { $conn = Get-OConn $p.Status }
    if ($null -eq $conn) { return }
    $repl = @($ready | Where-Object { [long]$_['Stara'] -gt 0 }).Count
    $msg = "Uvesti $(Get-OPicWord $ready.Count) $(Get-OWhere $conn)?`r`n`r`nSlike su prilagođene na $PicSize × $PicSize px JPG (kvalitet $PicQuality)." +
           $(if ($repl -gt 0) { "`r`n`r`nArtikala koji već imaju sliku: $repl - stara slika se prvo sačuva u folder Rezervne slike (Podaci), pa se zamijeni." } else { '' })
    if (-not (Show-Confirm $p.Win 'Uvoz slika' $msg 'Uvezi' ($repl -gt 0))) { return }
    $bak = Join-Path (Get-CerDataDir) ('Rezervne slike\' + (Get-Date -Format 'yyyy-MM-dd HHmmss'))
    $w = $p.Win
    $done = New-Object System.Collections.ArrayList; $log = New-Object System.Collections.ArrayList; $errs = New-Object System.Collections.ArrayList
    $nBak = 0
    $state.PicStop = $false
    $state.LoaderHold = $true
    Set-Busy $w $true
    Show-OLoader $w $true "Uvozim 0 / $($ready.Count)..." -Cancelable
    try {
        $i = 0
        foreach ($r in $ready) {
            if ($state.PicStop) { break }
            $i++
            $id = [string]$r['Pravi']
            $w.FindName('LoaderText').Text = "Uvozim $i / $($ready.Count):  $id"
            Flush-UI $w
            try {
                if ([long]$r['Stara'] -gt 0) {
                    Invoke-OSql $conn 'SELECT acPicture FROM dbo.tHE_SetItem WHERE acIdent = @id' @{ '@id' = (New-OVarchar $id 16) } 'scalar' 120
                    $old = $state.ORes
                    if ($old -is [byte[]] -and $old.Length -gt 0) {
                        if (-not [System.IO.Directory]::Exists($bak)) { [void][System.IO.Directory]::CreateDirectory($bak) }
                        $ext = Get-OImageExt $old
                        [System.IO.File]::WriteAllBytes((Join-Path $bak (($id -replace '[\\/:\*\?"<>\|]', '_') + '.' + $(if ($ext -eq 'bin') { 'img' } else { $ext }))), $old)
                        $nBak++
                    }
                }
                $pp = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $null }
                $pp.Value = [byte[]]$r['Bytes']
                Invoke-OSql $conn ("SET NOCOUNT ON; UPDATE dbo.tHE_SetItem SET acPicture = @pic, adTimeChg = GETDATE(), anUserChg = ISNULL($CerUidSql, anUserChg) WHERE acIdent = @id; SELECT @@ROWCOUNT;") @{ '@id' = (New-OVarchar $id 16); '@pic' = $pp } 'scalar' 120
                if ([int]$state.ORes -lt 1) { throw 'artikal nije pronađen' }
                $r['Status'] = 'Uvezeno'; $r['Ok'] = $false
                $r['Trenutna'] = Format-OPicKB ([byte[]]$r['Bytes']).Length
                [void]$done.Add(@{ Id = $id; Len = ([byte[]]$r['Bytes']).Length })
                [void]$log.Add("$id ($($r['Fajl']), $(if ([long]$r['Stara'] -gt 0) { "$([Math]::Round([long]$r['Stara'] / 1KB)) KB -> " } else { 'nova, ' })$([Math]::Round(([byte[]]$r['Bytes']).Length / 1KB)) KB)")
            }
            catch {
                $r['Status'] = 'Greška pri upisu: ' + $_.Exception.Message; $r['Ok'] = $false
                [void]$errs.Add("$($id): $($_.Exception.Message)")
            }
        }
    }
    finally {
        $state.LoaderHold = $false
        Show-OLoader $w $false
        Set-Busy $w $false
    }
    $stopped = $state.PicStop
    if ($done.Count -gt 0) {
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Uvoz slika $($PicSize)x$($PicSize) JPG ($($done.Count))" + $(if ($nBak -gt 0) { ", rezervne kopije ($nBak): $bak" } else { '' }) + ': ' + ((@($log | Select-Object -First 300)) -join ' ; '))
    }
    if ($errs.Count -gt 0) { Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Uvoz slika - greske ($($errs.Count)): " + ((@($errs | Select-Object -First 50)) -join ' ; ')) }
    Update-OPicImpInfo
    Update-OPicImpRefresh $done
    $sum = "Uvezeno slika: $($done.Count)" + $(if ($stopped) { ' (prekinuto)' } else { '' }) + $(if ($nBak -gt 0) { ".  Stare slike ($nBak) su sačuvane u: $bak" } else { '.' })
    if ($errs.Count -gt 0) { Set-Msg $p.Status ("$sum  Greške ($($errs.Count)): " + ((@($errs | Select-Object -First 3)) -join ' | ')) 'err' }
    else { Set-Msg $p.Status $sum $(if ($done.Count -gt 0) { 'ok' } else { 'muted' }) }
}
# poslije uvoza: nove slicice u tabeli Artikli (velicina slike = novi kljuc slicice) i redovi u Slikama
function Update-OPicImpRefresh($done) {
    if ($done.Count -eq 0) { return }
    try {
        $v = $oaGrid.ItemsSource
        if ($v -is [System.Data.DataView] -and $v.Table.Columns.Contains('SlikaB')) {
            if ($v.Table.Columns['SlikaB'].ReadOnly) { $v.Table.Columns['SlikaB'].ReadOnly = $false }
            foreach ($d in $done) { foreach ($row in $v.Table.Select("Ident = '$($d.Id.Replace("'", "''"))'")) { $row['SlikaB'] = [int]$d.Len } }
            Update-APicRows $oaGrid
        }
    } catch { }
    if ($oiGrid.ItemsSource -is [System.Data.DataView] -and $done.Count -le 50) {
        foreach ($d in $done) { if ($oiGrid.ItemsSource.Table.Select("Ident = '$($d.Id.Replace("'", "''"))'").Count -gt 0) { Update-OPicRow $d.Id } }
    }
}
# 3.66.0: $Files = slike / folderi prevuceni na tabelu Artikli ili Slike (dodaju se cim se prozor pokaze), $IdMap kao Add-OPicImpFiles
function Show-OPicImport([string[]]$Files = $null, $IdMap = $null) {
    $owner = $oWin
    $w = New-WpfWindow $picImportXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $t = New-Object System.Data.DataTable
    foreach ($c in @('Fajl', 'Putanja', 'Ident', 'Pravi', 'Naziv', 'Trenutna', 'Original', 'Nova', 'Status')) { [void]$t.Columns.Add($c, [string]) }
    [void]$t.Columns.Add('Ok', [bool]); [void]$t.Columns.Add('Stara', [long]); [void]$t.Columns.Add('Bytes', [object]); [void]$t.Columns.Add('Thumb', [object])
    $p = @{ Win = $w; Table = $t; Grid = $w.FindName('ImpGrid'); Status = $w.FindName('ImpStatus'); Info = $w.FindName('ImpInfo')
            Go = $w.FindName('ImpGo'); Clear = $w.FindName('ImpClear'); Remove = $w.FindName('ImpRemove'); Up = $w.FindName('ImpUp')
            Empty = $w.FindName('ImpEmpty'); Rect = $w.FindName('ImpDropRect'); Conn = $null; Pend = $null; PendMap = $null; Init = $null }
    $state.PicImp = $p
    $p.Up.IsChecked = ($oiChkUp.IsChecked -eq $true)
    $w.FindName('ImpTarget').Text = "Prilagođava se na $PicSize × $PicSize px JPG, kvalitet $PicQuality (Podešavanja - Slike)"
    foreach ($sp in @(
        @{ Path = 'Fajl';     Head = 'Fajl';           W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Ident';    Head = 'Ident';          W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Naziv';    Head = 'Naziv artikla';  W = 2.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Trenutna'; Head = 'Trenutna slika'; W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Original'; Head = 'Original';       W = 1.1; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Nova';     Head = 'Prilagođena';    W = 1.0; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Status';   Head = 'Status';         W = 1.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' })) { [void]$p.Grid.Columns.Add((New-TextColumn $sp $w)) }
    $p.Grid.ItemsSource = $t.DefaultView
    $p.Grid.Add_SelectionChanged({ $state.PicImp.Remove.IsEnabled = ($state.PicImp.Grid.SelectedItems.Count -gt 0) })
    $p.Grid.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Delete') { $e.Handled = $true; Remove-OPicImpSelected } })
    # prevlacenje: cijeli prozor prima fajlove, zona se oboji akcentom
    $w.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) { $state.PicImp.Rect.SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'AccentBrush') } })
    $w.Add_DragOver({
        param($s, $e)
        $e.Effects = $(if ($e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop) -and -not $state.LoaderHold) { [System.Windows.DragDropEffects]::Copy } else { [System.Windows.DragDropEffects]::None })
        $e.Handled = $true
    })
    $w.Add_DragLeave({ $state.PicImp.Rect.SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'ControlStrokeBrush') })
    $w.Add_Drop({
        param($s, $e)
        $state.PicImp.Rect.SetResourceReference([System.Windows.Shapes.Shape]::StrokeProperty, 'ControlStrokeBrush')
        if ($state.LoaderHold -or -not $e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) { return }
        $state.PicImp.Pend = [string[]]$e.Data.GetData([System.Windows.DataFormats]::FileDrop); $state.PicImp.PendMap = $null
        $e.Handled = $true
        # obrada poslije prevlacenja (Explorer ne ceka dok se slike prilagode)
        Invoke-Later $state.PicImp.Win { $f = $state.PicImp.Pend; $m = $state.PicImp.PendMap; $state.PicImp.Pend = $null; $state.PicImp.PendMap = $null; if ($f) { Add-OPicImpFiles $f $m } }
    })
    $w.FindName('ImpPick').Add_Click({
        $dlg = New-Object Microsoft.Win32.OpenFileDialog
        $dlg.Title = 'Izaberi slike artikala (naziv fajla = ident)'
        $dlg.Multiselect = $true
        $dlg.Filter = 'Slike (*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff;*.webp)|*.jpg;*.jpeg;*.jfif;*.png;*.bmp;*.gif;*.tif;*.tiff;*.webp|Svi fajlovi (*.*)|*.*'
        if ($dlg.ShowDialog($state.PicImp.Win) -eq $true) { Add-OPicImpFiles $dlg.FileNames }
    })
    $p.Up.Add_Click({ Update-OPicImpAll })
    $p.Remove.Add_Click({ Remove-OPicImpSelected })
    $p.Clear.Add_Click({ $state.PicImp.Table.Clear(); Set-Msg $state.PicImp.Status '' 'muted'; Update-OPicImpInfo })
    $p.Go.Add_Click({ Invoke-OPicImport })
    $w.FindName('ImpClose').Add_Click({ $state.PicImp.Win.Close() })
    # zatvaranje sa slikama koje nisu uvezene
    $w.Add_Closing({
        param($s, $e)
        if ($state.LoaderHold) { $e.Cancel = $true; return }
        $n = @($state.PicImp.Table.Select('Ok = true')).Count
        if ($n -gt 0 -and -not (Show-Confirm $s 'Uvoz slika' "$n slika je spremno, a nije uvezeno. Zatvoriti bez uvoza?" 'Zatvori' $true)) { $e.Cancel = $true }
    })
    Update-OPicImpInfo
    if ($null -ne $Files -and @($Files).Count -gt 0) {
        # slike prevucene na tabelu: dodaju se kad se prozor pokaze (napredak prilagodjavanja se vidi u prozoru)
        $p.Init = @{ Files = [string[]]@($Files); Map = $IdMap }
        $w.Add_ContentRendered({
            $i = $state.PicImp.Init; $state.PicImp.Init = $null
            if ($null -ne $i) { $state.PicImp.Pend = $i.Files; $state.PicImp.PendMap = $i.Map
                Invoke-Later $state.PicImp.Win { $f = $state.PicImp.Pend; $m = $state.PicImp.PendMap; $state.PicImp.Pend = $null; $state.PicImp.PendMap = $null; if ($f) { Add-OPicImpFiles $f $m } } }
        })
    }
    try { [void]$w.ShowDialog() }
    finally { $state.PicImp = $null }
}
$oWin.FindName('BtnPicImpOP').Add_Click({ Show-OPicImport })
$oWin.FindName('BtnPicImpOA').Add_Click({ Show-OPicImport })          # isto dugme i u Artiklima

# ---------- 3.66.0: PREVLACENJE SLIKA NA TABELU ARTIKLI I SLIKE ----------
# Slike (ili folder sa slikama) prevucene iz Explorera na tabelu Artikli ili Slike otvore Uvoz slika sa njima (kao dugme Uvoz slika,
# bez biranja fajlova): naziv fajla = ident. Jedna slika pusten na red artikla ide tom artiklu (naziv fajla tada nije bitan).
# Dok se prevlaci, tabela dobija isprekidan okvir i natpis sta ce se desiti. Napomena: kad je Cer IT pokrenut kao administrator,
# Windows ne dozvoljava prevlacenje iz Explorera (obicnog korisnika) - tada ostaje dugme Uvoz slika.
function Get-ODropFiles($e) {
    try { if (-not $e.Data.GetDataPresent([System.Windows.DataFormats]::FileDrop)) { return , @() }; return , @([string[]]$e.Data.GetData([System.Windows.DataFormats]::FileDrop)) }
    catch { return , @() }
}
# slike medju prevucenim (fajlovi sa ekstenzijom slike) i folderi
function Get-ODropPicInfo($files) {
    $n = 0; $dirs = 0
    foreach ($x in @($files)) {
        if ([System.IO.Directory]::Exists($x)) { $dirs++ }
        elseif ($PicImpExt -contains [System.IO.Path]::GetExtension($x).ToLowerInvariant()) { $n++ }
    }
    return @{ Pics = $n; Dirs = $dirs }
}
# red tabele ispod misa: @{ Ident; Naziv } ili $null
function Get-ODropRow($grid, $e) {
    try {
        $el = $grid.InputHitTest($e.GetPosition($grid))
        while ($null -ne $el -and $el -isnot [System.Windows.Controls.DataGridRow] -and -not [object]::ReferenceEquals($el, $grid)) {
            if ($el -is [System.Windows.Media.Visual]) { $el = [System.Windows.Media.VisualTreeHelper]::GetParent($el) }
            elseif ($el -is [System.Windows.FrameworkContentElement]) { $el = $el.Parent }
            else { $el = $null }
        }
        if ($el -is [System.Windows.Controls.DataGridRow] -and $el.Item -is [System.Data.DataRowView]) {
            $rv = $el.Item
            if ($rv.Row.Table.Columns.Contains('Ident')) {
                $id = ([string]$rv['Ident']).Trim()
                if ($id) { return @{ Ident = $id; Naziv = $(if ($rv.Row.Table.Columns.Contains('Naziv')) { ([string]$rv['Naziv']).Trim() } else { '' }) } }
            }
        }
    } catch { }
    return $null
}
# natpis dok se prevlaci; $null = nista za uvoz (nisu slike)
function Get-ODropText($files, $row) {
    $pi = Get-ODropPicInfo $files
    if ($pi.Pics + $pi.Dirs -eq 0) { return $null }
    if ($pi.Pics -eq 1 -and $pi.Dirs -eq 0 -and @($files).Count -eq 1 -and $null -ne $row) {
        $nz = $row.Naziv; if ($nz.Length -gt 42) { $nz = $nz.Substring(0, 41) + '…' }
        return "Pusti - slika ide artiklu $($row.Ident)" + $(if ($nz) { "  ·  $nz" } else { '' })
    }
    $t = 'Pusti za uvoz: ' + $(if ($pi.Pics -gt 0) { Get-OPicWord $pi.Pics } else { '' }) + $(if ($pi.Pics -gt 0 -and $pi.Dirs -gt 0) { ' i ' } else { '' }) +
         $(if ($pi.Dirs -eq 1) { 'folder sa slikama' } elseif ($pi.Dirs -gt 1) { "$($pi.Dirs) foldera sa slikama" } else { '' })
    return $t + '  ·  naziv fajla = ident'
}
function Set-ODropOverlay([string]$sfx, $text) {
    $ov = $oWin.FindName('Drop' + $sfx)
    if ($null -eq $ov) { return }
    if ($null -eq $text) { $ov.Visibility = 'Collapsed'; return }
    $oWin.FindName('DropText' + $sfx).Text = $text
    $ov.Visibility = 'Visible'
}
function Initialize-OPicDrop([string]$sfx, $grid) {
    $dh = $oWin.FindName('DropHost' + $sfx)
    if ($null -eq $dh) { return }
    $dh.Tag = @{ Sfx = $sfx; Grid = $grid }
    $over = {
        param($s, $e)
        $t = $null
        if (-not $state.LoaderHold) { $t = Get-ODropText (Get-ODropFiles $e) (Get-ODropRow $s.Tag.Grid $e) }
        $e.Effects = $(if ($null -ne $t) { [System.Windows.DragDropEffects]::Copy } else { [System.Windows.DragDropEffects]::None })
        Set-ODropOverlay $s.Tag.Sfx $t
        $e.Handled = $true
    }
    $dh.Add_PreviewDragEnter($over)
    $dh.Add_PreviewDragOver($over)
    $dh.Add_PreviewDragLeave({
        param($s, $e)
        # izlazak iz reda u red takodje javlja DragLeave - okvir se skida tek kad mis napusti tabelu
        $pt = $e.GetPosition($s)
        if ($pt.X -gt 1 -and $pt.Y -gt 1 -and $pt.X -lt $s.ActualWidth - 1 -and $pt.Y -lt $s.ActualHeight - 1) { return }
        Set-ODropOverlay $s.Tag.Sfx $null
    })
    $dh.Add_PreviewDrop({
        param($s, $e)
        Set-ODropOverlay $s.Tag.Sfx $null
        if ($state.LoaderHold) { return }
        $files = Get-ODropFiles $e
        $pi = Get-ODropPicInfo $files
        if ($pi.Pics + $pi.Dirs -eq 0) { return }
        $e.Handled = $true
        $map = $null
        $row = Get-ODropRow $s.Tag.Grid $e
        if ($pi.Pics -eq 1 -and $pi.Dirs -eq 0 -and @($files).Count -eq 1 -and $null -ne $row) { $map = @{ ([string]$files[0]) = $row.Ident } }
        # prozor se otvara poslije prevlacenja (Explorer ne ceka zatvaranje prozora)
        $state.PicDropPend = @{ Files = [string[]]@($files); Map = $map }
        Invoke-Later $oWin { $d = $state.PicDropPend; $state.PicDropPend = $null; if ($null -ne $d) { Show-OPicImport $d.Files $d.Map } }
    })
}
$state.PicDropPend = $null
Initialize-OPicDrop 'OA' $oaGrid
Initialize-OPicDrop 'OP' $oiGrid
