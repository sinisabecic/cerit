

# =====================================================================
#  MODUL "KOMPANIJA": vlastita firma u Pantheonu (tHE_SetSubj), zaglavlje ispisa (tPA_SysParam), oblici ispisa
# =====================================================================
# Sve se cita iz baze; upis samo na "Sacuvaj u Pantheon", uz potvrdu sa spiskom izmjena, rezervnu kopiju
# dosadasnjih vrijednosti (%APPDATA%\CerIT\Rezervne kopije) i provjeru poslije upisa.
$firmaXaml = Get-CerText 'xaml\firma.xaml'
$sqlFirmaLoad = Get-CerText 'sql\FirmaLoad.sql'
$sqlFirmaRepList = Get-CerText 'sql\FirmaRepList.sql'

# Polja na stranici Osnovni podaci (ista polja su i u Sva polja)
$FirmaBase = @(
    @{ Col = 'acName2'; L = 'Naziv' }, @{ Col = 'acName3'; L = 'Naziv 2' },
    @{ Col = 'acAddress'; L = 'Adresa'; Wide = $true },
    @{ Col = 'acPost'; L = 'Pošta (poštanski broj)'; List = 'Post' }, @{ Col = 'acCountry'; L = 'Država'; List = 'Country' },
    @{ Col = 'acPhone'; L = 'Telefon' }, @{ Col = 'acFax'; L = 'Fax' },
    @{ Col = 'acHTTPPath'; L = 'Web / e-mail'; Wide = $true },
    @{ Col = 'acRegNo'; L = 'PIB (matični broj)' }, @{ Col = 'acCode'; L = 'PDV broj' },
    @{ Col = 'acVATCodePrefix'; L = 'PDV prefiks' }, @{ Col = 'acActive'; L = 'Aktivan (T / F)' },
    @{ Col = 'acNote'; L = 'Napomena'; Memo = $true; Wide = $true })
# Citljivi nazivi kolona u Sva polja (ostale kolone se prikazuju po imenu iz baze)
$FirmaLabels = @{}
foreach ($k in @('Kupci', 'Objekti')) { foreach ($f in $KRec[$k].Fields) { $FirmaLabels[$f.Col] = $f.L } }
foreach ($f in $FirmaBase) { $FirmaLabels[$f.Col] = $f.L }
foreach ($kv in @(@('acSubject', 'Šifra subjekta'), @('adTimeIns', 'Unesen'), @('anUserIns', 'Unio (Id)'), @('adTimeChg', 'Zadnja izmjena'),
                  @('anUserChg', 'Izmijenio (Id)'), @('acBuyer', 'Kupac (T / F)'), @('acSupplier', 'Dobavljač (T / F)'), @('acWarehouse', 'Skladište (T / F)'),
                  @('acDept', 'Odjeljenje (T / F)'), @('anQId', 'Interni Id'))) { $FirmaLabels[$kv[0]] = $kv[1] }
$FirmaRoCols = @('acSubject', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg', 'anQId')
$FirmaInv = [System.Globalization.CultureInfo]::InvariantCulture

function Get-FConn {
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db) { Set-Msg $fStatus 'Server i baza nisu upisani (Podešavanja - Veza sa serverom).' 'err'; return $null }
    if (-not $pass) { Set-Msg $fStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}
# Vrijednost iz baze -> tekst za prikaz i poredjenje
function Format-FVal($v, $m) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    if ($v -is [byte[]]) { return "(binarno, $($v.Length) B)" }
    if ($v -is [datetime]) { return $(if ($v.TimeOfDay.Ticks -eq 0) { $v.ToString('dd.MM.yyyy') } else { $v.ToString('dd.MM.yyyy HH:mm:ss') }) }
    if ($v -is [bool]) { return $(if ($v) { '1' } else { '0' }) }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { return ([decimal]$v).ToString('0.##########', $FirmaInv) }
    if ($v -is [string]) { return $(if ($m -and $m.Tip -in @('char', 'nchar')) { $v.TrimEnd() } else { $v -replace "`r`n", "`n" }) }
    return ([string]$v)
}
# Tip kolone za prikaz (npr. varchar(255), decimal(19,6))
function Format-FType($m) {
    $n = $m.Tip
    if ($n -in @('char', 'varchar', 'binary', 'varbinary')) { return "$n($(if ($m.Duzina -lt 0) { 'max' } else { $m.Duzina }))" }
    if ($n -in @('nchar', 'nvarchar')) { return "$n($(if ($m.Duzina -lt 0) { 'max' } else { $m.Duzina / 2 }))" }
    if ($n -in @('decimal', 'numeric')) { return "$n($($m.Prec),$($m.Skala))" }
    return $n
}
# Tekst iz polja -> SQL parametar, sa provjerom tipa, duzine i obaveznosti. Vraca @{ Ok; Err; P }
function ConvertTo-FParam([string]$text, $m) {
    $t = $text.Trim(); $lbl = $m.Kolona
    $nul = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 1; Value = $null }
    switch -Regex ($m.Tip) {
        '^(char|varchar|text|nchar|nvarchar|ntext)$' {
            $uni = $m.Tip -like 'n*'
            $max = $(if ($m.Duzina -lt 0 -or $m.Tip -in @('text', 'ntext')) { -1 } elseif ($uni) { [int]($m.Duzina / 2) } else { [int]$m.Duzina })
            $v = ($text -replace "`r?`n", "`r`n")
            if ($m.Tip -in @('char', 'nchar')) { $v = $v.TrimEnd() }
            if ($max -gt 0 -and $v.Length -gt $max) { return @{ Ok = $false; Err = "${lbl}: najviše $max znakova (upisano $($v.Length))." } }
            return @{ Ok = $true; P = @{ Type = $(if ($uni) { [System.Data.SqlDbType]::NVarChar } else { [System.Data.SqlDbType]::VarChar }); Size = $(if ($max -gt 0) { $max } else { -1 }); Value = $v } }
        }
        '^(tinyint|smallint|int|bigint)$' {
            if (-not $t) { if ($m.Nullable) { return @{ Ok = $true; P = $nul } } else { return @{ Ok = $false; Err = "${lbl}: vrijednost je obavezna." } } }
            $n = [long]0
            if (-not [long]::TryParse($t, [System.Globalization.NumberStyles]::Integer, $FirmaInv, [ref]$n)) { return @{ Ok = $false; Err = "${lbl}: upiši cijeli broj." } }
            $rng = @{ tinyint = @(0, 255); smallint = @(-32768, 32767); int = @([int]::MinValue, [int]::MaxValue); bigint = @([long]::MinValue, [long]::MaxValue) }[$m.Tip]
            if ($n -lt $rng[0] -or $n -gt $rng[1]) { return @{ Ok = $false; Err = "${lbl}: broj je van opsega ($($rng[0]) - $($rng[1]))." } }
            $tp = @{ tinyint = [System.Data.SqlDbType]::TinyInt; smallint = [System.Data.SqlDbType]::SmallInt; int = [System.Data.SqlDbType]::Int; bigint = [System.Data.SqlDbType]::BigInt }[$m.Tip]
            return @{ Ok = $true; P = @{ Type = $tp; Value = $n } }
        }
        '^(decimal|numeric|money|smallmoney|float|real)$' {
            if (-not $t) { if ($m.Nullable) { return @{ Ok = $true; P = $nul } } else { return @{ Ok = $false; Err = "${lbl}: vrijednost je obavezna." } } }
            $d = [decimal]0
            if (-not [decimal]::TryParse($t.Replace(' ', '').Replace(',', '.'), [System.Globalization.NumberStyles]::Number -bor [System.Globalization.NumberStyles]::AllowExponent, $FirmaInv, [ref]$d)) {
                return @{ Ok = $false; Err = "${lbl}: upiši broj (decimalni znak tačka ili zarez)." }
            }
            if ($m.Tip -in @('decimal', 'numeric')) {
                $intDigits = ([Math]::Truncate([Math]::Abs($d))).ToString($FirmaInv).Length
                if ([Math]::Truncate([Math]::Abs($d)) -eq 0) { $intDigits = 0 }
                if ($intDigits -gt ($m.Prec - $m.Skala)) { return @{ Ok = $false; Err = "${lbl}: najviše $($m.Prec - $m.Skala) cifara prije decimalnog zareza." } }
                return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::Decimal; Value = [Math]::Round($d, [int]$m.Skala) } }
            }
            if ($m.Tip -in @('money', 'smallmoney')) { return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::Money; Value = $d } } }
            return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::Float; Value = [double]$d } }
        }
        '^bit$' {
            if (-not $t) { if ($m.Nullable) { return @{ Ok = $true; P = $nul } } else { return @{ Ok = $false; Err = "${lbl}: vrijednost je obavezna (1 ili 0)." } } }
            if ($t -match '^(1|da|true|t)$') { return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::Bit; Value = $true } } }
            if ($t -match '^(0|ne|false|f)$') { return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::Bit; Value = $false } } }
            return @{ Ok = $false; Err = "${lbl}: upiši 1 ili 0." }
        }
        '^(datetime|smalldatetime|date|datetime2)$' {
            if (-not $t) { if ($m.Nullable) { return @{ Ok = $true; P = $nul } } else { return @{ Ok = $false; Err = "${lbl}: datum je obavezan." } } }
            $dt = [datetime]::MinValue
            $fmts = [string[]]@('dd.MM.yyyy HH:mm:ss', 'dd.MM.yyyy HH:mm', 'dd.MM.yyyy', 'd.M.yyyy', 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd')
            if (-not [datetime]::TryParseExact($t, $fmts, $FirmaInv, [System.Globalization.DateTimeStyles]::None, [ref]$dt)) { return @{ Ok = $false; Err = "${lbl}: datum u obliku 27.11.2026 (ili 27.11.2026 14:30)." } }
            return @{ Ok = $true; P = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $dt } }
        }
        default { return @{ Ok = $false; Err = "${lbl}: ovaj tip ($($m.Tip)) se ne mijenja ovdje." } }
    }
}

# Slika (bajtovi) -> WPF slika za prikaz; tekst opisa (dimenzije, velicina, format)
function ConvertTo-FBitmap($bytes) {
    if (-not ($bytes -is [byte[]]) -or $bytes.Length -eq 0) { return $null }
    try {
        $bi = New-Object System.Windows.Media.Imaging.BitmapImage
        $bi.BeginInit(); $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.StreamSource = New-Object IO.MemoryStream(, [byte[]]$bytes); $bi.EndInit(); $bi.Freeze()
        return $bi
    } catch { return $null }
}
function Get-FImageInfo($bytes) {
    if (-not ($bytes -is [byte[]]) -or $bytes.Length -eq 0) { return 'nema slike' }
    $fmt = $(if ($bytes[0] -eq 0x89 -and $bytes[1] -eq 0x50) { 'PNG' } elseif ($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xD8) { 'JPG' } elseif ($bytes[0] -eq 0x42 -and $bytes[1] -eq 0x4D) { 'BMP' } elseif ($bytes[0] -eq 0x47 -and $bytes[1] -eq 0x49) { 'GIF' } else { 'nepoznat format' })
    $dim = ''
    $bi = ConvertTo-FBitmap $bytes
    if ($bi) { $dim = "$($bi.PixelWidth) x $($bi.PixelHeight) px, " }
    return "$dim$fmt, $([Math]::Round($bytes.Length / 1KB, 1)) KB"
}
function Get-FImageExt($bytes) {
    if ($bytes -is [byte[]] -and $bytes.Length -gt 2) {
        if ($bytes[0] -eq 0x89 -and $bytes[1] -eq 0x50) { return 'png' }; if ($bytes[0] -eq 0xFF -and $bytes[1] -eq 0xD8) { return 'jpg' }
        if ($bytes[0] -eq 0x42 -and $bytes[1] -eq 0x4D) { return 'bmp' }; if ($bytes[0] -eq 0x47 -and $bytes[1] -eq 0x49) { return 'gif' }
    }
    return 'bin'
}
# Rezervna kopija dosadasnje vrijednosti prije izmjene u Pantheonu
function Save-FBackup([string]$name, $content) {
    $dir = Join-Path $cfgDir 'Rezervne kopije'
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $p = Join-Path $dir ("{0}_{1}" -f (Get-Date -Format 'yyyyMMdd_HHmmss'), $name)
    if ($content -is [byte[]]) { [IO.File]::WriteAllBytes($p, $content) } else { [IO.File]::WriteAllText($p, [string]$content, (New-Object System.Text.UTF8Encoding($true))) }
    return $p
}

# ---------- ucitavanje ----------
function Import-Firma {
    $conn = Get-FConn
    if ($null -eq $conn) { return }
    try {
        Invoke-OSql $conn $sqlFirmaLoad @{} 'table' 120
        $ds = $state.ORes
    } catch { Set-Msg $fStatus ('Podaci se ne mogu učitati: ' + $_.Exception.Message) 'err'; return }
    $sp = $ds.Tables[0].Rows[0]
    $f = @{ Conn = $conn; Own = ([string]$sp['Own']).Trim(); Rows = [int]$sp['Redova']; TextA = $sp['TekstA']; TextB = $sp['TekstB']
            Logo = (Get-ByteArray $sp['Logo']); Cust = (Get-ByteArray $sp['CustomLogo'])
            NewLogo = $null; LogoDel = $false; NewCust = $null; CustDel = $false; Subj = $null; Meta = @{}; Lists = @{}; Loading = $true; BaseCtrls = @{}; RepTable = $null }
    if ($state.Firma -and $state.Firma.RepTable) { $f.RepTable = $state.Firma.RepTable }
    foreach ($x in @(@('Post', 3), @('Country', 4))) {
        $l = New-Object System.Collections.ArrayList
        foreach ($r in $ds.Tables[$x[1]].Rows) { [void]$l.Add(@{ V = [string]$r['V']; N = [string]$r['N'] }) }
        $f.Lists[$x[0]] = $l
    }
    $state.Firma = $f
    if (-not $f.Own) { Set-Msg $fStatus 'U Pantheonu nije podešena vlastita firma (tPA_SysParam.acOurCompany).' 'err'; $f.Loading = $false; return }
    if ($ds.Tables[1].Rows.Count -eq 0) { Set-Msg $fStatus "Subjekat vlastite firme '$($f.Own)' ne postoji u tHE_SetSubj." 'err'; $f.Loading = $false; return }
    $f.Subj = $ds.Tables[1].Rows[0]
    # tabela polja (Sva polja): jedan red po koloni tHE_SetSubj
    $tbl = New-Object System.Data.DataTable
    foreach ($c in @('Kolona', 'Naziv', 'Tip', 'Vrijednost', 'UBazi', 'Izmjena', 'Veza', 'Boja')) { [void]$tbl.Columns.Add($c, [string]) }
    [void]$tbl.Columns.Add('RO', [bool])
    foreach ($mr in $ds.Tables[2].Rows) {
        $m = @{ Kolona = [string]$mr['Kolona']; Tip = [string]$mr['Tip']; Duzina = [int]$mr['Duzina']; Prec = [int]$mr['Prec']; Skala = [int]$mr['Skala']
                Nullable = [bool]$mr['Nullable']; RefTab = [string]$mr['RefTab']; RefCol = [string]$mr['RefCol'] }
        $ro = ([bool]$mr['PK'] -or [bool]$mr['Identitet'] -or [bool]$mr['Izracunata'] -or $FirmaRoCols -contains $m.Kolona -or
               $m.Tip -in @('binary', 'varbinary', 'image', 'timestamp', 'rowversion', 'uniqueidentifier', 'xml', 'sql_variant', 'hierarchyid', 'geography', 'geometry'))
        $m.RO = $ro
        $f.Meta[$m.Kolona] = $m
        $val = Format-FVal $f.Subj[$m.Kolona] $m
        $ref = $(if ($m.RefTab) { "$($m.RefTab).$($m.RefCol)" } else { '' })
        [void]$tbl.Rows.Add($m.Kolona, [string]$FirmaLabels[$m.Kolona], (Format-FType $m), $val, $val, '', $ref, '', $ro)
    }
    $tbl.AcceptChanges()
    $f.Fields = $tbl
    $tbl.add_ColumnChanged({ param($s, $e) if ($e.Column.ColumnName -eq 'Vrijednost') { Update-FDirty } })
    $fGridAll.ItemsSource = $tbl.DefaultView
    Update-FAllFilter
    Initialize-FBase
    # zaglavlje ispisa
    $fTxtHdrA.Text = ((ConvertFrom-PrnRtf $f.TextA) -replace "`n", "`r`n")
    $fTxtHdrB.Text = ((ConvertFrom-PrnRtf $f.TextB) -replace "`n", "`r`n")
    Update-FImages
    $f.Loading = $false
    $fWin.FindName('SubTitleF').Text = "Vlastita firma: $($f.Own)    ·    Server: $($conn.Server)    ·    Baza: $($conn.Database)"
    Update-FDirty
    Update-FView
    Set-Msg $fStatus "Učitano iz Pantheona $(Get-Date -Format 'HH:mm:ss'): vlastita firma $($f.Own), $($tbl.Rows.Count) polja." 'muted'
}

# Stranica Osnovni podaci: kontrole vezane za iste redove kao Sva polja
function Initialize-FBase {
    $f = $state.Firma
    $g = $fWin.FindName('GridBaseF')
    $g.Children.Clear(); $g.RowDefinitions.Clear(); $g.ColumnDefinitions.Clear()
    foreach ($w in @(1, 0, 1)) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($w) { New-Object System.Windows.GridLength(1, 'Star') } else { New-Object System.Windows.GridLength(18) })
        [void]$g.ColumnDefinitions.Add($cd)
    }
    $f.BaseCtrls = @{}
    $row = -1; $col = 0
    foreach ($b in $FirmaBase) {
        if (-not $f.Meta.ContainsKey($b.Col)) { continue }
        if ($b.Wide) { $row++; $place = 0; $col = 0 } elseif ($col -eq 0) { $row++; $place = 0; $col = 2 } else { $place = 2; $col = 0 }
        while ($g.RowDefinitions.Count -le $row) { [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
        $cell = New-Object System.Windows.Controls.StackPanel
        $cell.Margin = New-Object System.Windows.Thickness(0, 0, 0, 12)
        $lbl = New-Object System.Windows.Controls.TextBlock
        $lbl.Text = "$($b.L)   ($(Format-FType $f.Meta[$b.Col]))"; $lbl.Style = $fWin.FindResource('Label')
        [void]$cell.Children.Add($lbl)
        if ($b.List) {
            $c = New-Object System.Windows.Controls.ComboBox
            $c.IsEditable = $true; $c.Height = 36
            foreach ($x in $f.Lists[$b.List]) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $x.V; if ($x.N) { $it.ToolTip = $x.N }; [void]$c.Items.Add($it) }
            $c.Tag = $b.Col
            $c.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler]{ param($s, $e) Set-FBaseValue $s.Tag $s.Text })
        } else {
            $c = New-Object System.Windows.Controls.TextBox
            if ($b.Memo) { $c.Style = $fWin.FindResource('MultiLineBox'); $c.Height = 110 }
            $c.Tag = $b.Col
            $c.Add_TextChanged({ param($s, $e) Set-FBaseValue $s.Tag $s.Text })
        }
        [void]$cell.Children.Add($c)
        $hint = $null
        if ($b.List) {
            $hint = New-Object System.Windows.Controls.TextBlock
            $hint.FontSize = 11; $hint.Margin = New-Object System.Windows.Thickness(2, 4, 0, 0)
            $hint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
            [void]$cell.Children.Add($hint)
        }
        [System.Windows.Controls.Grid]::SetRow($cell, $row); [System.Windows.Controls.Grid]::SetColumn($cell, $place)
        if ($b.Wide) { [System.Windows.Controls.Grid]::SetColumnSpan($cell, 3) }
        [void]$g.Children.Add($cell)
        $f.BaseCtrls[$b.Col] = @{ Ctrl = $c; Label = $lbl; Hint = $hint; Spec = $b }
    }
    Sync-FBase
}
# Vrijednosti iz tabele polja u kontrole Osnovnih podataka (npr. poslije izmjene u Sva polja)
function Sync-FBase {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Fields) { return }
    $f.SyncBase = $true
    try {
        foreach ($col in $f.BaseCtrls.Keys) {
            $r = @($f.Fields.Select("Kolona = '$col'"))[0]
            $bc = $f.BaseCtrls[$col]
            $v = ([string]$r['Vrijednost']) -replace "`r?`n", "`r`n"
            if ($bc.Ctrl.Text -cne $v) { $bc.Ctrl.Text = $v }
        }
    } finally { $f.SyncBase = $false }
    Update-FBaseMarks
}
function Set-FBaseValue([string]$col, [string]$text) {
    $f = $state.Firma
    if ($null -eq $f -or $f.SyncBase -or $null -eq $f.Fields) { return }
    $r = @($f.Fields.Select("Kolona = '$col'"))[0]
    $v = $text -replace "`r`n", "`n"
    if ([string]$r['Vrijednost'] -cne $v) { $r['Vrijednost'] = $v }
    Update-FBaseMarks
}
function Update-FBaseMarks {
    $f = $state.Firma
    foreach ($col in $f.BaseCtrls.Keys) {
        $bc = $f.BaseCtrls[$col]
        $r = @($f.Fields.Select("Kolona = '$col'"))[0]
        $ch = ([string]$r['Vrijednost'] -cne [string]$r['UBazi'])
        $bc.Label.Text = "$($bc.Spec.L)   ($(Format-FType $f.Meta[$col]))$(if ($ch) { '   •' })"
        $bc.Label.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ch) { 'AccentTextBrush' } else { 'MutedBrush' }))
        if ($bc.Hint) {
            $val = ([string]$r['Vrijednost']).Trim()
            $hit = @($f.Lists[$bc.Spec.List] | Where-Object { $_.V -eq $val }) | Select-Object -First 1
            $bc.Hint.Text = $(if (-not $val) { '' } elseif ($hit) { $(if ($hit.N) { $hit.N } else { 'postoji u šifarniku' }) } else { "'$val' ne postoji u šifarniku" })
            $bc.Hint.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($val -and -not $hit) { 'ErrBrush' } else { 'MutedBrush' }))
        }
    }
}

# Slike u zaglavlju ispisa (trenutne ili izabrane, jos nesacuvane)
# Trenutna slika (izabrana nova, ili iz Pantheona; $null ako se uklanja) - uvijek byte[] (vidi Get-ByteArray)
# PAZNJA: "return (izraz)" i "return $niz" razmotaju byte[] - zato uvijek "return , $niz"
function Get-FCurrentImage([string]$which) {
    $f = $state.Firma
    $b = $null
    if ($which -eq 'Logo') { if ($f.LogoDel) { return $null }; if ($f.NewLogo) { $b = $f.NewLogo } else { $b = Get-ByteArray $f.Logo } }
    else { if ($f.CustDel) { return $null }; if ($f.NewCust) { $b = $f.NewCust } else { $b = Get-ByteArray $f.Cust } }
    if ($b -is [byte[]] -and $b.Length -gt 0) { return , $b }
    return $null
}
function Update-FImages {
    $f = $state.Firma
    $logo = Get-FCurrentImage 'Logo'
    $cust = Get-FCurrentImage 'Cust'
    $fWin.FindName('ImgLogoF').Source = (ConvertTo-FBitmap $logo); Show-Visible $fWin.FindName('TxtNoLogoF') (-not $logo)
    $fWin.FindName('ImgCustF').Source = (ConvertTo-FBitmap $cust); Show-Visible $fWin.FindName('TxtNoCustF') (-not $cust)
    $fWin.FindName('TxtLogoInfoF').Text = (Get-FImageInfo $logo) + $(if ($f.NewLogo) { '   ·   nova slika (nesačuvano)' } elseif ($f.LogoDel) { '   ·   biće uklonjena (nesačuvano)' } else { '' })
    $fWin.FindName('TxtCustInfoF').Text = (Get-FImageInfo $cust) + $(if ($f.NewCust) { '   ·   nova slika (nesačuvano)' } elseif ($f.CustDel) { '   ·   biće uklonjena (nesačuvano)' } else { '' })
}

# Pregled: zaglavlje (logo + tekstovi) i najvazniji podaci, sa nesacuvanim izmjenama
function Update-FView {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Fields) { return }
    $logo = Get-FCurrentImage 'Logo'
    $fWin.FindName('ImgViewLogoF').Source = (ConvertTo-FBitmap $logo)
    $fWin.FindName('TxtViewAF').Text = $fTxtHdrA.Text.Trim()
    $fWin.FindName('TxtViewBF').Text = $fTxtHdrB.Text.Trim()
    $cust = Get-FCurrentImage 'Cust'
    $fWin.FindName('TxtViewCustF').Text = $(if ($cust) { "Prilagođeni logo / slika zaglavlja postoji ($(Get-FImageInfo $cust)). Koriste ga oblici ispisa koji imaju sliku umjesto ovih tekstova - vidi Oblici ispisa i Zaglavlje ispisa." } else { 'Prilagođeni logo / slika zaglavlja: nema.' })
    $val = { param($c) $r = @($f.Fields.Select("Kolona = '$c'")); if ($r.Count) { [string]$r[0]['Vrijednost'] } else { '' } }
    $post = & $val 'acPost'
    $city = @($f.Lists['Post'] | Where-Object { $_.V -eq $post.Trim() }) | Select-Object -First 1
    $g = $fWin.FindName('GridViewF')
    $g.Children.Clear(); $g.RowDefinitions.Clear(); $g.ColumnDefinitions.Clear()
    foreach ($w in @('Auto', '*', 'Auto', '*')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($w -eq '*') { New-Object System.Windows.GridLength(1, 'Star') } else { [System.Windows.GridLength]::Auto })
        [void]$g.ColumnDefinitions.Add($cd)
    }
    $pairs = @(@('Šifra subjekta', $f.Own), @('Naziv', (& $val 'acName2')), @('Adresa', (& $val 'acAddress')),
               @('Pošta i mjesto', ((@($post.Trim(), $(if ($city) { $city.N })) | Where-Object { $_ }) -join '  ')), @('Država', (& $val 'acCountry')),
               @('PIB (matični broj)', (& $val 'acRegNo')), @('PDV broj', (& $val 'acCode')), @('Telefon', (& $val 'acPhone')), @('Fax', (& $val 'acFax')),
               @('Web / e-mail', (& $val 'acHTTPPath')), @('Zadnja izmjena', ((@((& $val 'adTimeChg'), ([string]$f.Subj['FirmaIzmijenio']).Trim()) | Where-Object { $_ }) -join '   ·   ')))
    for ($i = 0; $i -lt $pairs.Count; $i++) {
        $rI = [int][Math]::Floor($i / 2); $cI = ($i % 2) * 2
        while ($g.RowDefinitions.Count -le $rI) { [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition)) }
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = $pairs[$i][0]; $l.FontSize = 12; $l.Margin = New-Object System.Windows.Thickness($(if ($cI) { 24 } else { 0 }), 6, 14, 6); $l.VerticalAlignment = 'Center'
        $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $v = New-Object System.Windows.Controls.TextBox
        $v.Style = $fWin.FindResource('CopyText'); $v.Text = $(if (([string]$pairs[$i][1]).Trim()) { ([string]$pairs[$i][1]).Trim() } else { '-' })
        $v.Margin = New-Object System.Windows.Thickness(0, 6, 0, 6); $v.VerticalAlignment = 'Center'; $v.TextWrapping = 'Wrap'
        [System.Windows.Controls.Grid]::SetRow($l, $rI); [System.Windows.Controls.Grid]::SetColumn($l, $cI)
        [System.Windows.Controls.Grid]::SetRow($v, $rI); [System.Windows.Controls.Grid]::SetColumn($v, $cI + 1)
        [void]$g.Children.Add($l); [void]$g.Children.Add($v)
    }
}

# Spisak izmjena (subjekat, tekstovi, slike)
function Get-FChanges {
    $f = $state.Firma
    $ch = @{ Subj = (New-Object System.Collections.ArrayList); TextA = $null; TextB = $null; Logo = $false; Cust = $false; Count = 0 }
    if ($null -eq $f -or $null -eq $f.Fields) { return $ch }
    foreach ($r in $f.Fields.Rows) {
        if ([bool]$r['RO']) { continue }
        if ([string]$r['Vrijednost'] -cne [string]$r['UBazi']) { [void]$ch.Subj.Add($r) }
    }
    $a = ($fTxtHdrA.Text -replace "`r`n", "`n").Trim(); $b = ($fTxtHdrB.Text -replace "`r`n", "`n").Trim()
    if ($a -cne (ConvertFrom-PrnRtf $f.TextA)) { $ch.TextA = $a }
    if ($b -cne (ConvertFrom-PrnRtf $f.TextB)) { $ch.TextB = $b }
    $ch.Logo = ($null -ne $f.NewLogo -or ($f.LogoDel -and $f.Logo))
    $ch.Cust = ($null -ne $f.NewCust -or ($f.CustDel -and $f.Cust))
    $ch.Count = $ch.Subj.Count + [int]($null -ne $ch.TextA) + [int]($null -ne $ch.TextB) + [int]$ch.Logo + [int]$ch.Cust
    return $ch
}
function Update-FDirty {
    $f = $state.Firma
    if ($null -eq $f -or $f.Loading) { return }
    foreach ($r in @($f.Fields.Rows)) {
        $m = $(if ([string]$r['Vrijednost'] -cne [string]$r['UBazi']) { '•' } else { '' })
        if ([string]$r['Izmjena'] -cne $m) { $r['Izmjena'] = $m; $r['Boja'] = $(if ($m) { 'on' } else { '' }) }
    }
    $n = (Get-FChanges).Count
    $fBtnSave.IsEnabled = ($n -gt 0)
    $fDirty.Text = $(if ($n -gt 0) { "Izmjena: $n (nije upisano)" } else { 'Nema izmjena' })
    $fDirty.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($n -gt 0) { 'AccentTextBrush' } else { 'DisabledBrush' }))
    if ($fWin.FindName('PgBaseF').Visibility -eq 'Visible') { Update-FBaseMarks }
}
function Update-FAllFilter {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Fields) { return }
    $flt = @()
    $q = (ConvertTo-KLike $fWin.FindName('TxtAllSearchF').Text.Trim())
    if ($q) { $flt += "(Kolona LIKE '%$q%' OR Naziv LIKE '%$q%' OR Vrijednost LIKE '%$q%')" }
    if ($fWin.FindName('ChkAllFilledF').IsChecked -eq $true) { $flt += "Vrijednost <> ''" }
    if ($fWin.FindName('ChkAllChangedF').IsChecked -eq $true) { $flt += "Izmjena = '•'" }
    Set-CerRowFilter $f.Fields.DefaultView ($flt -join ' AND ')
    $fWin.FindName('TxtAllInfoF').Text = "Prikazano polja: $($f.Fields.DefaultView.Count) od $($f.Fields.Rows.Count)    |    popunjenih: $(@($f.Fields.Select("Vrijednost <> ''")).Count)    |    samo pregled: $(@($f.Fields.Select('RO = true')).Count)"
}

# ---------- cuvanje u Pantheon ----------
function Save-Firma {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Fields) { return }
    $ch = Get-FChanges
    if ($ch.Count -eq 0) { Set-Msg $fStatus 'Nema izmjena.' 'muted'; return }
    if (($null -ne $ch.TextA -or $null -ne $ch.TextB -or $ch.Logo -or $ch.Cust) -and $f.Rows -ne 1) {
        Set-Msg $fStatus "Ništa nije upisano u Pantheon: tPA_SysParam ima $($f.Rows) redova, upis zaglavlja nije siguran." 'err'; return
    }
    # provjera vrijednosti i stranih kljuceva (sifarnici)
    $lines = New-Object System.Collections.ArrayList
    $sets = New-Object System.Collections.ArrayList
    $prm = @{ '@own' = (New-OVarchar $f.Own 30) }
    $i = 0
    foreach ($r in $ch.Subj) {
        $m = $f.Meta[[string]$r['Kolona']]
        $cv = ConvertTo-FParam ([string]$r['Vrijednost']) $m
        if (-not $cv.Ok) { Set-Msg $fStatus ('Ništa nije upisano u Pantheon: ' + $cv.Err) 'err'; return }
        if ($m.RefTab -and ([string]$r['Vrijednost']).Trim()) {
            $q = "SET NOCOUNT ON; SELECT COUNT(*) FROM dbo.[$($m.RefTab.Replace(']', ']]'))] WHERE [$($m.RefCol.Replace(']', ']]'))] = @v;"
            try { Invoke-OSql $f.Conn $q @{ '@v' = $cv.P } 'scalar' 30 } catch { Set-Msg $fStatus ('Ništa nije upisano u Pantheon: ' + $_.Exception.Message) 'err'; return }
            if ([int]$state.ORes -eq 0) { Set-Msg $fStatus "Ništa nije upisano u Pantheon: $($m.Kolona) = '$(([string]$r['Vrijednost']).Trim())' ne postoji u $($m.RefTab)." 'err'; return }
        }
        [void]$sets.Add("[$($m.Kolona.Replace(']', ']]'))] = @p$i"); $prm["@p$i"] = $cv.P; $i++
        $short = { param($s) $s = ([string]$s) -replace "`n", ' '; if (-not $s) { '(prazno)' } elseif ($s.Length -gt 60) { $s.Substring(0, 57) + '...' } else { $s } }
        [void]$lines.Add("$($m.Kolona)$(if ([string]$r['Naziv']) { ' (' + [string]$r['Naziv'] + ')' }):  $(& $short $r['UBazi'])  ->  $(& $short $r['Vrijednost'])")
    }
    if ($null -ne $ch.TextA) { [void]$lines.Add('Tekst za ispis - lijevi blok (acCompanyPrtTextA)') }
    if ($null -ne $ch.TextB) { [void]$lines.Add('Tekst za ispis - desni blok (acCompanyPrtTextB)') }
    if ($ch.Logo) { [void]$lines.Add($(if ($f.LogoDel) { 'Logo kompanije (acCompanyImage): UKLANJA SE' } else { "Logo kompanije (acCompanyImage): nova slika, $(Get-FImageInfo $f.NewLogo)" })) }
    if ($ch.Cust) { [void]$lines.Add($(if ($f.CustDel) { 'Prilagođeni logo (acCustomLogoImage): UKLANJA SE' } else { "Prilagođeni logo (acCustomLogoImage): nova slika, $(Get-FImageInfo $f.NewCust)" })) }
    $body = "Upisati u Pantheon (vlastita firma $($f.Own)) $(Get-OWhere $f.Conn)?`r`n`r`n" + (Format-OList $lines 25) +
            "`r`n`r`nDosadašnje vrijednosti se prije upisa čuvaju u fasciklu Rezervne kopije. Promjena važi za Pantheonove ispise koji koriste ove podatke."
    if (-not (Show-Confirm $fWin 'Kompanija - upis u Pantheon' $body 'Upiši u Pantheon' $true)) { return }
    # rezervne kopije dosadasnjih vrijednosti
    try {
        $bk = New-Object System.Collections.ArrayList
        if ($ch.Subj.Count) { [void]$bk.Add((Save-FBackup "subjekat_$($f.Own -replace '[^\w-]', '_').txt" (($ch.Subj | ForEach-Object { "$($_['Kolona']) = $($_['UBazi'])" }) -join "`r`n"))) }
        if ($null -ne $ch.TextA -and $f.TextA -isnot [System.DBNull]) { [void]$bk.Add((Save-FBackup 'tekst_A.txt' ([string]$f.TextA))) }
        if ($null -ne $ch.TextB -and $f.TextB -isnot [System.DBNull]) { [void]$bk.Add((Save-FBackup 'tekst_B.txt' ([string]$f.TextB))) }
        if ($ch.Logo -and $f.Logo) { [void]$bk.Add((Save-FBackup ("logo_kompanije.$(Get-FImageExt $f.Logo)") $f.Logo)) }
        if ($ch.Cust -and $f.Cust) { [void]$bk.Add((Save-FBackup ("prilagodjeni_logo.$(Get-FImageExt $f.Cust)") $f.Cust)) }
    } catch { Set-Msg $fStatus ('Ništa nije upisano u Pantheon: rezervna kopija se ne može napraviti - ' + $_.Exception.Message) 'err'; return }
    # upis (bez transakcije; poslije upisa se sve ponovo cita i provjerava)
    $sql = "SET NOCOUNT ON; DECLARE @uid int = $CerUidSql; DECLARE @n1 int = 0; "
    if ($sets.Count) { $sql += "UPDATE dbo.tHE_SetSubj SET $($sets -join ', '), adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg) WHERE acSubject = @own; SET @n1 = @@ROWCOUNT; " }
    $wantA = $null; $wantB = $null
    if ($null -ne $ch.TextA) { $sql += 'UPDATE dbo.tPA_SysParam SET acCompanyPrtTextA = @ta; '; $prm['@ta'] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = -1; Value = (ConvertTo-PrnRtf $ch.TextA $f.TextA) }; $wantA = $ch.TextA }
    if ($null -ne $ch.TextB) { $sql += 'UPDATE dbo.tPA_SysParam SET acCompanyPrtTextB = @tb; '; $prm['@tb'] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = -1; Value = (ConvertTo-PrnRtf $ch.TextB $f.TextB) }; $wantB = $ch.TextB }
    if ($ch.Logo) {
        $lv = $null; if (-not $f.LogoDel) { $lv = ConvertTo-OwnLogoBytes $f.NewLogo $f.Logo }
        $sql += 'UPDATE dbo.tPA_SysParam SET acCompanyImage = @logo; '; $prm['@logo'] = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $lv }
    }
    if ($ch.Cust) {
        $cv2 = $null; if (-not $f.CustDel) { $cv2 = ConvertTo-OwnLogoBytes $f.NewCust $f.Cust }
        $sql += 'UPDATE dbo.tPA_SysParam SET acCustomLogoImage = @cust; '; $prm['@cust'] = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $cv2 }
    }
    $sql += 'SELECT @n1;'
    $want = @{}
    foreach ($r in $ch.Subj) { $want[[string]$r['Kolona']] = [string]$r['Vrijednost'] }
    $logoDel = $f.LogoDel; $custDel = $f.CustDel; $logoNew = [bool]$f.NewLogo; $custNew = [bool]$f.NewCust
    try {
        Invoke-OSql $f.Conn $sql $prm 'scalar' 120
        Write-AuditLog ("KOMPANIJA [$($f.Conn.Server) / $($f.Conn.Database)]  vlastita firma $($f.Own): " + ($lines -join ' | '))
    } catch {
        Write-AuditLog "KOMPANIJA [$($f.Conn.Server) / $($f.Conn.Database)]  upis NEUSPJEO: $($_.Exception.Message)"
        Set-Msg $fStatus ('Izmjena nije upisana u Pantheon (klikni Učitaj iz Pantheona da vidiš stanje): ' + (Format-KSqlError $_.Exception.Message)) 'err'; return
    }
    # provjera: procitaj ponovo i uporedi sa onim sto je upisano
    Import-Firma
    $g = $state.Firma
    $bad = New-Object System.Collections.ArrayList
    if ($null -ne $g -and $null -ne $g.Fields) {
        foreach ($k in $want.Keys) {
            $r = @($g.Fields.Select("Kolona = '$k'"))[0]
            $exp = $want[$k]; $got = [string]$r['UBazi']
            if ($got.Trim() -cne $exp.Trim()) {
                $mm = $g.Meta[$k]
                $same = $false
                if ($mm.Tip -match 'decimal|numeric|money|float|real|int') { try { $same = ([decimal]::Parse($got, $FirmaInv) -eq [decimal]::Parse($exp.Replace(',', '.'), $FirmaInv)) } catch { } }
                if (-not $same) { [void]$bad.Add($k) }
            }
        }
        if ($null -ne $wantA -and (ConvertFrom-PrnRtf $g.TextA) -cne $wantA) { [void]$bad.Add('tekst - lijevi blok') }
        if ($null -ne $wantB -and (ConvertFrom-PrnRtf $g.TextB) -cne $wantB) { [void]$bad.Add('tekst - desni blok') }
        if ($logoDel -and $g.Logo) { [void]$bad.Add('logo (nije uklonjen)') }
        if ($logoNew -and -not $g.Logo) { [void]$bad.Add('logo') }
        if ($custDel -and $g.Cust) { [void]$bad.Add('prilagođeni logo (nije uklonjen)') }
        if ($custNew -and -not $g.Cust) { [void]$bad.Add('prilagođeni logo') }
    }
    $state.PrnCompDb = $null           # PDF iz Cer IT-a cita novo zaglavlje
    if ($bad.Count -gt 0) { Set-Msg $fStatus ("Izmjena nije upisana u Pantheon za: " + ($bad -join ', ') + '. U bazi je i dalje stara vrijednost.') 'err'; return }
    Set-Msg $fStatus "Upisano u Pantheon i provjereno: $($lines.Count) izmjena. Rezervne kopije: $(Join-Path $cfgDir 'Rezervne kopije'). U Pantheonu ponovo otvori ispis da vidiš promjenu." 'ok'
}

# ---------- slike: izbor, kopija, uklanjanje ----------
function Select-FImage([string]$which) {
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slike (*.png;*.jpg;*.jpeg;*.bmp;*.gif)|*.png;*.jpg;*.jpeg;*.bmp;*.gif'
    if (-not $ofd.ShowDialog($fWin)) { return }
    try { $png = ConvertTo-PngBytes ([IO.File]::ReadAllBytes($ofd.FileName)) } catch { Set-Msg $fStatus ('Slika se ne može pročitati: ' + $_.Exception.Message) 'err'; return }
    if ($which -eq 'Logo') { $state.Firma.NewLogo = $png; $state.Firma.LogoDel = $false } else { $state.Firma.NewCust = $png; $state.Firma.CustDel = $false }
    Update-FImages; Update-FDirty; Update-FView
}
function Remove-FImage([string]$which) {
    $f = $state.Firma
    if ($which -eq 'Logo') { $f.NewLogo = $null; $f.LogoDel = [bool]$f.Logo } else { $f.NewCust = $null; $f.CustDel = [bool]$f.Cust }
    Update-FImages; Update-FDirty; Update-FView
    Set-Msg $fStatus 'Slika će biti uklonjena tek na Sačuvaj u Pantheon (prije toga se pravi rezervna kopija).' 'muted'
}
function Export-FImage([string]$which) {
    $f = $state.Firma
    $bytes = $null
    if ($which -eq 'Logo') { if ($f.NewLogo) { $bytes = $f.NewLogo } else { $bytes = Get-ByteArray $f.Logo } }
    else { if ($f.NewCust) { $bytes = $f.NewCust } else { $bytes = Get-ByteArray $f.Cust } }
    if (-not $bytes) { Set-Msg $fStatus 'Nema slike za čuvanje.' 'muted'; return }
    $ext = Get-FImageExt $bytes
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.FileName = $(if ($which -eq 'Logo') { "logo_kompanije.$ext" } else { "prilagodjeni_logo.$ext" }); $sfd.Filter = "Slika (*.$ext)|*.$ext"
    if (-not $sfd.ShowDialog($fWin)) { return }
    try { [IO.File]::WriteAllBytes($sfd.FileName, [byte[]]$bytes); Set-Msg $fStatus "Slika je sačuvana: $($sfd.FileName)" 'ok' } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err' }
}

# ---------- oblici ispisa ----------
# Definicija oblika (acReportData) -> tekst za pretragu: raspakuje gzip / zlib / zip, inace bajtovi kao Latin-1
function ConvertFrom-FReportData([byte[]]$b) {
    $fmt = 'nekomprimovano'; $data = $b
    try {
        if ($b.Length -gt 2 -and $b[0] -eq 0x1F -and $b[1] -eq 0x8B) {
            $ms = New-Object IO.MemoryStream(, $b); $gz = New-Object IO.Compression.GZipStream($ms, [IO.Compression.CompressionMode]::Decompress)
            $out = New-Object IO.MemoryStream; $gz.CopyTo($out); $data = $out.ToArray(); $fmt = 'gzip'
        } elseif ($b.Length -gt 2 -and $b[0] -eq 0x78 -and $b[1] -in @(0x01, 0x5E, 0x9C, 0xDA)) {
            $ms = [IO.MemoryStream]::new($b, 2, $b.Length - 2); $df = [IO.Compression.DeflateStream]::new($ms, [IO.Compression.CompressionMode]::Decompress)
            $out = New-Object IO.MemoryStream; $df.CopyTo($out); $data = $out.ToArray(); $fmt = 'zlib'
        } elseif ($b.Length -gt 4 -and $b[0] -eq 0x50 -and $b[1] -eq 0x4B) {
            Add-Type -AssemblyName System.IO.Compression
            $zip = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(, $b)), [IO.Compression.ZipArchiveMode]::Read)
            $out = New-Object IO.MemoryStream
            foreach ($en in $zip.Entries) { $st = $en.Open(); $st.CopyTo($out); $st.Dispose() }
            $data = $out.ToArray(); $fmt = 'zip'
        }
    } catch { $data = $b; $fmt = 'komprimovano (ne može se raspakovati)' }
    $txt = [System.Text.Encoding]::GetEncoding(28591).GetString($data)
    if ($data.Length -gt 1 -and $data[0] -eq 0xFF -and $data[1] -eq 0xFE) { $txt = [System.Text.Encoding]::Unicode.GetString($data) }
    $kind = $(if ($txt -match '^\W*<\?xml|<TfrxReport') { 'XML (FastReport)' } elseif ($txt.StartsWith('TPF0')) { 'Delphi binarno (TPF0)' } elseif ($txt -match '^\s*object ') { 'Delphi tekst' } else { 'nepoznato' })
    return @{ Format = "$kind, $fmt"; Text = $txt; Data = $data }
}
function Update-FRepList {
    $f = $state.Firma
    $conn = $(if ($f) { $f.Conn } else { Get-FConn }); if ($null -eq $conn) { return }
    $q = $fWin.FindName('TxtRepSearchF').Text.Trim()
    $pat = $(if ($q) { '%' + ($q -replace '\[', '[[]' -replace '_', '[_]') + '%' } else { '' })
    try {
        Invoke-OSql $conn $sqlFirmaRepList @{ '@q' = (New-OVarchar $pat 120) } 'table' 120
        $t = $state.ORes.Tables[0]
        foreach ($c in $t.Columns) { $c.ReadOnly = $false }
        if ($null -eq $state.Firma) { $state.Firma = @{ Conn = $conn } }
        $state.Firma.RepTable = $t
        $fGridRep.ItemsSource = $t.DefaultView
        $state.Firma.RepInfo = "oblika ispisa: $($t.Rows.Count)$(if ($q) { " (traženo: $q)" }). Analiziraj = označeni (ili do 80 prikazanih); Sačuvaj u fajl = označeni u folder (XML)."
        Update-FRepCount
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
function Invoke-FRepAnalyze {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.RepTable -or $f.RepTable.Rows.Count -eq 0) { Set-Msg $fStatus 'Prvo pretraži oblike ispisa.' 'err'; return }
    $rows = (Get-OChecked $fGridRep).ToArray()          # ne @(...): Get-OChecked vraca listu kao jedan objekat
    if ($rows.Count -eq 0) { $rows = @($f.RepTable.DefaultView | ForEach-Object { $_.Row } | Select-Object -First 80) }
    if ($rows.Count -gt 300) { $rows = @($rows | Select-Object -First 300) }
    $keys = @($rows | ForEach-Object { [string]$_['Sifra'] })
    try {
        Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT r.acReport, r.acReportData FROM dbo.tPA_Reports r WHERE r.acReport IN (SELECT x.i.value(''.'', ''varchar(3)'') FROM @k.nodes(''/r/i'') x(i));' @{ '@k' = (New-OXmlParam $keys) } 'table' 300
        $data = $state.ORes.Tables[0]
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    $nCust = 0; $nPic = 0
    foreach ($dr in $data.Rows) {
        $row = @($rows | Where-Object { [string]$_['Sifra'] -eq [string]$dr['acReport'] }) | Select-Object -First 1
        if ($null -eq $row) { continue }
        if (-not ($dr['acReportData'] -is [byte[]])) { $row['Format'] = 'prazno'; continue }
        $r = ConvertFrom-FReportData ([byte[]]$dr['acReportData'])
        $tx = $r.Text
        $row['Format'] = $r.Format
        $row['LogoKomp'] = $(if ($tx -match '(?i)CompanyImage') { 'DA' } else { '' })
        $row['Prilagodjeni'] = $(if ($tx -match '(?i)CustomLogo') { 'DA' } else { '' })
        $row['Tekstovi'] = $(if ($tx -match '(?i)CompanyPrtText') { 'DA' } else { '' })
        $pics = ([regex]::Matches($tx, '(?i)Picture\.(PropData|Data)\s*=|<Picture|TfrxPictureView[^>]*Picture\.')).Count
        $row['Slike'] = $pics
        if ($row['Prilagodjeni'] -eq 'DA') { $nCust++ }
        if ($pics -gt 0) { $nPic++ }
    }
    $fWin.FindName('TxtRepInfoF').Text = "Analizirano: $($data.Rows.Count) oblika    |    koriste prilagođeni logo: $nCust    |    imaju sliku ugrađenu u oblik: $nPic.    " +
        'Prilagođeni logo se mijenja / uklanja u Zaglavlje ispisa; slika ugrađena u oblik se uklanja u Pantheonovom dizajneru ispisa (ili pošalji oblik sačuvan u fajl).'
    Set-Msg $fStatus 'Analiza oblika ispisa je gotova (samo čitanje).' 'muted'
}
# Oblik ispisa -> sadrzaj za fajl: XML (FastReport) se cuva kao .xml, Delphi tekst kao .txt, ostalo .bin.
# Ako je oblik u bazi komprimovan, pored glavnog fajla ide i izvorni zapis (_izvorno.bin) - bajt za bajt kao u Pantheonu.
function Get-FRepFileParts([byte[]]$bytes) {
    $r = ConvertFrom-FReportData $bytes
    $ext = 'bin'
    if ($r.Format -like 'XML*') { $ext = 'xml' } elseif ($r.Format -like 'Delphi tekst*') { $ext = 'txt' }
    $main = $bytes
    if ($ext -ne 'bin') { $main = [byte[]]$r.Data }
    $raw = $null
    if ($r.Format -match ', (gzip|zlib|zip)$') { $raw = $bytes }
    return @{ Ext = $ext; Main = $main; Raw = $raw; Format = $r.Format }
}
function Get-FRepFileName([string]$code, [string]$naziv, [string]$ext) {
    $n = ($naziv.Trim() -replace '[\\/:\*\?"<>\|]+', ' ' -replace '\s+', '_').Trim('_', '.')
    if ($n.Length -gt 70) { $n = $n.Substring(0, 70).Trim('_', '.') }
    return ("oblik_{0}{1}.{2}" -f $code.Trim(), $(if ($n) { '_' + $n } else { '' }), $ext)
}
function Update-FRepCount {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.RepTable) { return }
    $n = Get-OCheckedCount $fGridRep
    $fWin.FindName('TxtRepInfoF').Text = "Označeno: $n od $($f.RepTable.DefaultView.Count)    |    $($f.RepInfo)"
}
# Jedan oblik (izabrani red): izbor fajla, predlozena ekstenzija prema stvarnom formatu
function Save-FRepOne($row) {
    $f = $state.Firma
    $code = [string]$row['Sifra']
    try {
        Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT acReportData FROM dbo.tPA_Reports WHERE acReport = @k;' @{ '@k' = (New-OVarchar $code 3) } 'scalar' 120
        $bytes = Get-ByteArray $state.ORes
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    if (-not $bytes) { Set-Msg $fStatus "Oblik $code nema definiciju." 'err'; return }
    $p = Get-FRepFileParts $bytes
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.FileName = Get-FRepFileName $code ([string]$row['Naziv']) $p.Ext
    $sfd.Filter = switch ($p.Ext) { 'xml' { 'XML (*.xml)|*.xml|FastReport oblik (*.fr3)|*.fr3' } 'txt' { 'Tekst (*.txt)|*.txt' } default { 'Definicija oblika (*.bin)|*.bin' } }
    $dir = [Environment]::GetFolderPath('MyDocuments')
    if ($f.RepDir -and (Test-Path -LiteralPath $f.RepDir)) { $dir = $f.RepDir }
    $sfd.InitialDirectory = $dir
    if (-not $sfd.ShowDialog($fWin)) { return }
    try {
        [IO.File]::WriteAllBytes($sfd.FileName, [byte[]]$p.Main)
        $extra = ''
        if ($p.Raw) {
            $rp = Join-Path (Split-Path -Parent $sfd.FileName) ([IO.Path]::GetFileNameWithoutExtension($sfd.FileName) + '_izvorno.bin')
            [IO.File]::WriteAllBytes($rp, [byte[]]$p.Raw); $extra = " i izvorni zapis iz baze: $([IO.Path]::GetFileName($rp))"
        }
        $f.RepDir = Split-Path -Parent $sfd.FileName
        Set-Msg $fStatus "Oblik $code sačuvan: $($sfd.FileName)$extra  ($($p.Format))." 'ok'
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
# Vise oznacenih oblika: u izabrani folder, svaki u svoj fajl + _spisak.csv (cita se iz baze u grupama od 40)
function Save-FRepMany($rows) {
    $f = $state.Firma
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = "Folder za $($rows.Count) oblika ispisa (svaki oblik u svoj fajl)"
    $fb.ShowNewFolderButton = $true
    $fb.SelectedPath = $(if ($f.RepDir -and (Test-Path -LiteralPath $f.RepDir)) { $f.RepDir } else { [Environment]::GetFolderPath('MyDocuments') })
    if ($fb.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $dir = $fb.SelectedPath
    $byCode = @{}; foreach ($r in $rows) { $byCode[([string]$r['Sifra']).Trim()] = $r }
    $codes = @($byCode.Keys | Sort-Object)
    $list = New-Object System.Collections.ArrayList
    [void]$list.Add('Sifra;Naziv;Forma;Vrste dokumenata;Format;Fajl')
    $nOk = 0; $nRaw = 0; $nEmpty = 0
    try {
        for ($i = 0; $i -lt $codes.Count; $i += 40) {
            $part = @($codes[$i..([Math]::Min($i + 39, $codes.Count - 1))])
            Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT r.acReport, r.acReportData FROM dbo.tPA_Reports r WHERE r.acReport IN (SELECT x.i.value(''.'', ''varchar(3)'') FROM @k.nodes(''/r/i'') x(i));' @{ '@k' = (New-OXmlParam $part) } 'table' 300
            foreach ($dr in $state.ORes.Tables[0].Rows) {
                $code = ([string]$dr['acReport']).Trim(); $row = $byCode[$code]
                $bytes = Get-ByteArray $dr['acReportData']
                $csv = { param($v) '"' + ([string]$v).Trim().Replace('"', '""') + '"' }
                if (-not $bytes) { $nEmpty++; [void]$list.Add((@((& $csv $code), (& $csv $row['Naziv']), (& $csv $row['Forma']), (& $csv $row['Vrste']), '"prazno"', '""') -join ';')); continue }
                $p = Get-FRepFileParts $bytes
                $name = Get-FRepFileName $code ([string]$row['Naziv']) $p.Ext
                [IO.File]::WriteAllBytes((Join-Path $dir $name), [byte[]]$p.Main)
                if ($p.Raw) { [IO.File]::WriteAllBytes((Join-Path $dir ([IO.Path]::GetFileNameWithoutExtension($name) + '_izvorno.bin')), [byte[]]$p.Raw); $nRaw++ }
                $nOk++
                [void]$list.Add((@((& $csv $code), (& $csv $row['Naziv']), (& $csv $row['Forma']), (& $csv $row['Vrste']), (& $csv $p.Format), (& $csv $name)) -join ';'))
            }
        }
        [IO.File]::WriteAllText((Join-Path $dir '_spisak.csv'), ($list -join "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    } catch { Set-Msg $fStatus ("Greška poslije $nOk sačuvanih oblika: " + $_.Exception.Message) 'err'; return }
    $f.RepDir = $dir
    Set-Msg $fStatus ("Sačuvano oblika: $nOk u $dir (spisak: _spisak.csv)" + $(if ($nRaw) { "; komprimovanih u bazi: $nRaw (pored je i _izvorno.bin)" } else { '' }) + $(if ($nEmpty) { "; bez definicije: $nEmpty" } else { '' }) + '.') 'ok'
    try { Start-Process explorer.exe "`"$dir`"" } catch { }
}
function Export-FRep {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.RepTable) { Set-Msg $fStatus 'Prvo pretraži oblike ispisa.' 'err'; return }
    $checked = (Get-OChecked $fGridRep).ToArray()
    if ($checked.Count -gt 1) { Save-FRepMany $checked; return }
    if ($checked.Count -eq 1) { Save-FRepOne $checked[0]; return }
    $sel = $fGridRep.SelectedItem
    if ($sel -is [System.Data.DataRowView]) { Save-FRepOne $sel.Row; return }
    Set-Msg $fStatus 'Označi oblike ispisa (klik, Ctrl+klik, Ctrl+A = svi prikazani) pa klikni Sačuvaj u fajl.' 'err'
}

# Ucitavanje oblika ispisa iz fajla u Pantheon (tPA_Reports.acReportData): sifra oblika iz naziva fajla (oblik_A63_...),
# provjera da je ispravan FastReport XML, rezervna kopija trenutnog oblika, potvrda sa spiskom, upis i provjera duzine.
# Istim putem se oblik vraca iz rezervne kopije (Rezervne kopije\..._oblik_A63_....xml).
function Import-FRepFiles {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Conn) { Set-Msg $fStatus 'Prvo učitaj podatke (Učitaj iz Pantheona).' 'err'; return }
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Oblik ispisa (*.xml;*.fr3)|*.xml;*.fr3'
    $ofd.Multiselect = $true
    $ofd.Title = 'Oblici ispisa za učitavanje u Pantheon (šifra iz naziva fajla: oblik_A63_...)'
    $ofd.InitialDirectory = $(if ($f.RepDir -and (Test-Path -LiteralPath $f.RepDir)) { $f.RepDir } else { [Environment]::GetFolderPath('MyDocuments') })
    if (-not $ofd.ShowDialog($fWin)) { return }
    $files = @($ofd.FileNames)
    # jedan fajl bez sifre u nazivu: koristi se oznaceni / izabrani oblik
    $one = $null
    $chk = (Get-OChecked $fGridRep).ToArray()
    if ($chk.Count -eq 1) { $one = ([string]$chk[0]['Sifra']).Trim() } elseif ($fGridRep.SelectedItem -is [System.Data.DataRowView]) { $one = ([string]$fGridRep.SelectedItem['Sifra']).Trim() }
    $plan = New-Object System.Collections.ArrayList
    $bad = New-Object System.Collections.ArrayList
    foreach ($p in $files) {
        $nm = [IO.Path]::GetFileName($p)
        $code = $null
        if ($nm -match '(?i)oblik_([A-Z0-9]{1,3})_') { $code = $Matches[1].ToUpperInvariant() } elseif ($files.Count -eq 1 -and $one) { $code = $one }
        if (-not $code) { [void]$bad.Add("$($nm): šifra oblika nije u nazivu fajla (oblik_A63_...)"); continue }
        $bytes = [IO.File]::ReadAllBytes($p)
        if ($bytes.Length -gt 16MB) { [void]$bad.Add("$($nm): prevelik fajl"); continue }
        $txt = [Text.Encoding]::UTF8.GetString($bytes)
        try { $xd = [xml]$txt } catch { [void]$bad.Add("$($nm): nije ispravan XML ($($_.Exception.Message))"); continue }
        if ($xd.DocumentElement.Name -ne 'TfrxReport') { [void]$bad.Add("$($nm): nije FastReport oblik (korijen $($xd.DocumentElement.Name))"); continue }
        if (@($plan | Where-Object { $_.Code -eq $code }).Count) { [void]$bad.Add("$($nm): oblik $code je već izabran drugim fajlom"); continue }
        [void]$plan.Add(@{ Code = $code; File = $p; Name = $nm; Bytes = $bytes })
    }
    if ($plan.Count -eq 0) { Set-Msg $fStatus ('Ništa nije učitano: ' + (($bad | Select-Object -First 3) -join '; ')) 'err'; return }
    # trenutni oblici iz baze (za rezervnu kopiju i provjeru formata)
    try {
        Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT r.acReport, ISNULL(r.acName, '''') AS acName, r.acReportData FROM dbo.tPA_Reports r WHERE r.acReport IN (SELECT x.i.value(''.'', ''varchar(3)'') FROM @k.nodes(''/r/i'') x(i));' @{ '@k' = (New-OXmlParam @($plan | ForEach-Object { $_.Code })) } 'table' 300
        $cur = $state.ORes.Tables[0]
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    $lines = New-Object System.Collections.ArrayList
    foreach ($x in @($plan)) {
        $row = @($cur.Rows | Where-Object { ([string]$_['acReport']).Trim() -eq $x.Code }) | Select-Object -First 1
        if ($null -eq $row) { [void]$bad.Add("$($x.Name): oblik $($x.Code) ne postoji u Pantheonu"); $plan.Remove($x); continue }
        $old = Get-ByteArray $row['acReportData']
        if ($old) {
            $fmt = (ConvertFrom-FReportData $old).Format
            if ($fmt -notlike 'XML*nekomprimovano') { [void]$bad.Add("$($x.Name): oblik $($x.Code) je u bazi zapisan kao '$fmt' - ne mijenja se odavde"); $plan.Remove($x); continue }
            if ($old.Length -eq $x.Bytes.Length -and [Convert]::ToBase64String($old) -eq [Convert]::ToBase64String($x.Bytes)) { [void]$bad.Add("$($x.Name): isto kao u Pantheonu - preskočeno"); $plan.Remove($x); continue }
        }
        $x.Old = $old; $x.Title = ([string]$row['acName']).Trim()
        [void]$lines.Add("$($x.Code)  $($x.Title):  $(if ($old) { [Math]::Round($old.Length / 1KB) } else { 0 }) KB  ->  $([Math]::Round($x.Bytes.Length / 1KB)) KB   ($($x.Name))")
    }
    if ($plan.Count -eq 0) { Set-Msg $fStatus ('Ništa nije učitano: ' + (($bad | Select-Object -First 3) -join '; ')) 'err'; return }
    $body = "Učitati $($plan.Count) oblika ispisa u Pantheon $(Get-OWhere $f.Conn)?`r`n`r`n" + (Format-OList $lines 25) +
            "`r`n`r`nTrenutni oblici se prije upisa čuvaju u Rezervne kopije (%APPDATA%\CerIT) i mogu se vratiti ovim istim dugmetom." +
            $(if ($bad.Count) { "`r`n`r`nPreskače se: " + (($bad | Select-Object -First 5) -join '; ') } else { '' })
    if (-not (Show-Confirm $fWin 'Oblici ispisa - učitavanje u Pantheon' $body 'Učitaj u Pantheon' $true)) { return }
    $ok = 0; $err = New-Object System.Collections.ArrayList; $bkDir = ''
    foreach ($x in $plan) {
        try {
            if ($x.Old) { $bk = Save-FBackup ("oblik_{0}_{1}.xml" -f $x.Code, (($x.Title -replace '[\\/:\*\?"<>\|]+', ' ' -replace '\s+', '_').Trim('_', '.'))) $x.Old; $bkDir = Split-Path -Parent $bk }
        } catch { [void]$err.Add("$($x.Code): rezervna kopija se ne može napraviti - nije upisano"); continue }
        try {
            Invoke-OSql $f.Conn ('SET NOCOUNT ON; DECLARE @uid int = ' + $CerUidSql + '; UPDATE dbo.tPA_Reports SET acReportData = @d, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg) WHERE acReport = @k; SELECT DATALENGTH(acReportData) FROM dbo.tPA_Reports WHERE acReport = @k;') @{
                '@k' = (New-OVarchar $x.Code 3); '@d' = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$x.Bytes } } 'scalar' 120
            if ([int64]$state.ORes -ne $x.Bytes.Length) { [void]$err.Add("$($x.Code): u bazi je $($state.ORes) B umjesto $($x.Bytes.Length) B"); continue }
            Write-AuditLog "KOMPANIJA [$($f.Conn.Server) / $($f.Conn.Database)]  oblik ispisa $($x.Code) ($($x.Title)) ucitan iz $($x.File) ($($x.Bytes.Length) B; prije $(if ($x.Old) { $x.Old.Length } else { 0 }) B, rezervna kopija u $bkDir)"
            $ok++
        } catch { [void]$err.Add("$($x.Code): $(Format-KSqlError $_.Exception.Message)") }
    }
    Update-FRepList
    if ($err.Count) { Set-Msg $fStatus ("Upisano $ok od $($plan.Count). Izmjena nije upisana za: " + ($err -join '; ')) 'err'; return }
    Set-Msg $fStatus "Upisano u Pantheon i provjereno: $ok oblika ispisa. Rezervne kopije: $bkDir. U Pantheonu otvori pregled predračuna da vidiš novo zaglavlje." 'ok'
}

# ---------- prozor ----------
$fWin = New-WpfWindow $firmaXaml
Add-Chrome $fWin
$fBtnTheme = $fWin.FindName('BtnThemeF'); $fBtnTheme.Add_Click({ Switch-AppTheme })
$fStatus = $fWin.FindName('StatusF'); $fDirty = $fWin.FindName('DirtyF'); $fBtnSave = $fWin.FindName('BtnSaveF')
$fTxtHdrA = $fWin.FindName('TxtHdrAF'); $fTxtHdrB = $fWin.FindName('TxtHdrBF')
$fGridAll = $fWin.FindName('GridAllF'); $fGridRep = $fWin.FindName('GridRepF'); $fNav = $fWin.FindName('NavF')
$fPages = @($fWin.FindName('PgViewF'), $fWin.FindName('PgBaseF'), $fWin.FindName('PgHdrF'), $fWin.FindName('PgRepF'), $fWin.FindName('PgAllF'))
$state.Firma = $null
# Sva polja: urediva samo kolona Vrijednost
$fGridAll.IsReadOnly = $false
foreach ($c in @(
    @{ Path = 'Izmjena'; Head = '';           W = 0.18; Cell = 'CellOn';    Hdr = 'HdrCenter' },
    @{ Path = 'Kolona';  Head = 'Kolona';     W = 1.0;  Cell = 'CellLeft';  Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';   Head = 'Naziv';      W = 1.2;  Cell = 'CellLeft';  Hdr = 'HdrLeft' },
    @{ Path = 'Tip';     Head = 'Tip';        W = 0.8;  Cell = 'CellLeft';  Hdr = 'HdrLeft' })) {
    $col = New-TextColumn $c $fWin; $col.IsReadOnly = $true; [void]$fGridAll.Columns.Add($col)
}
$vc = New-Object System.Windows.Controls.DataGridTextColumn
$vb = New-Object System.Windows.Data.Binding('Vrijednost'); $vb.Mode = [System.Windows.Data.BindingMode]::TwoWay
$vb.UpdateSourceTrigger = [System.Windows.Data.UpdateSourceTrigger]::LostFocus
$vc.Binding = $vb; $vc.Header = 'Vrijednost (dvoklik = izmjena)'; $vc.Width = New-Object System.Windows.Controls.DataGridLength(2.2, 'Star')
$vc.ElementStyle = $fWin.FindResource('CellLeft'); $vc.HeaderStyle = $fWin.FindResource('HdrLeft')
$es = New-Object System.Windows.Style([System.Windows.Controls.TextBox])
foreach ($pv in @(@([System.Windows.Controls.Control]::PaddingProperty, (New-Object System.Windows.Thickness(6, 2, 6, 2))), @([System.Windows.FrameworkElement]::MinHeightProperty, [double]0),
                  @([System.Windows.FrameworkElement]::HeightProperty, [double]::NaN), @([System.Windows.Controls.Control]::BorderThicknessProperty, (New-Object System.Windows.Thickness(0))))) {
    [void]$es.Setters.Add((New-Object System.Windows.Setter($pv[0], $pv[1])))
}
$vc.EditingElementStyle = $es
[void]$fGridAll.Columns.Add($vc)
foreach ($c in @(@{ Path = 'UBazi'; Head = 'U Pantheonu'; W = 1.4; Cell = 'CellLeft'; Hdr = 'HdrLeft' }, @{ Path = 'Veza'; Head = 'Šifarnik (strani ključ)'; W = 1.0; Cell = 'CellLeft'; Hdr = 'HdrLeft' })) {
    $col = New-TextColumn $c $fWin; $col.IsReadOnly = $true; [void]$fGridAll.Columns.Add($col)
}
$fGridAll.Add_BeginningEdit({
    param($s, $e)
    if ($e.Row.Item -is [System.Data.DataRowView] -and [bool]$e.Row.Item['RO']) { $e.Cancel = $true; Set-Msg $fStatus "$($e.Row.Item['Kolona']) je samo za pregled (ključ, evidencija ili binarno polje)." 'muted' }
})
$fGridAll.Add_CellEditEnding({ Invoke-Later $fWin { Update-FDirty; Update-FView } })
$fRepMaster = New-OCheckColumn $fGridRep $fWin          # kvacice: vise oblika odjednom (analiza, cuvanje u fajlove)
foreach ($c in @(
    @{ Path = 'Sifra';        Head = 'Šifra';          W = 0.45; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Naziv';        Head = 'Naziv';          W = 2.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Forma';        Head = 'Forma';          W = 1.1;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Vrste';        Head = 'Vrste dok.';     W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Aktivan';      Head = 'Akt.';           W = 0.35; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'KB';           Head = 'KB';             W = 0.45; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N1' },
    @{ Path = 'Izmijenjen';   Head = 'Izmijenjen';     W = 0.75; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Format';       Head = 'Format';         W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'LogoKomp';     Head = 'Logo komp.';     W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Prilagodjeni'; Head = 'Prilag. logo';   W = 0.6;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Tekstovi';     Head = 'Tekstovi';       W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Slike';        Head = 'Ugrađene slike'; W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter' })) {
    [void]$fGridRep.Columns.Add((New-TextColumn $c $fWin))
}
$fGridRep.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $fGridRep $e) { Update-FRepCount } })
$fRepMaster.Add_Click({ Set-OChecked $fGridRep ((Get-OCheckedCount $fGridRep) -ne (Get-ORowCount $fGridRep)); Update-FRepCount })
Add-OClearButton $fWin.FindName('TxtRepSearchF')
Add-OClearButton $fWin.FindName('TxtAllSearchF')

function Select-FPage([int]$i) {
    for ($k = 0; $k -lt $fPages.Count; $k++) { Show-Visible $fPages[$k] ($k -eq $i) }
    switch ($i) { 0 { Update-FView } 1 { Sync-FBase } 3 { if ($null -eq $state.Firma -or $null -eq $state.Firma.RepTable) { Update-FRepList } } }
    Invoke-FadeIn $fPages[$i] 160
}
$fNav.Add_SelectionChanged({ param($s, $e) if ($fNav.SelectedIndex -ge 0) { Select-FPage $fNav.SelectedIndex } })
$fTxtHdrA.Add_TextChanged({ if ($state.Firma -and -not $state.Firma.Loading) { Update-FDirty } })
$fTxtHdrB.Add_TextChanged({ if ($state.Firma -and -not $state.Firma.Loading) { Update-FDirty } })
$fWin.FindName('TxtAllSearchF').Add_TextChanged({ Update-FAllFilter })
$fWin.FindName('ChkAllFilledF').Add_Click({ Update-FAllFilter })
$fWin.FindName('ChkAllChangedF').Add_Click({ Update-FAllFilter })
$fWin.FindName('BtnLogoPickF').Add_Click({ Select-FImage 'Logo' })
$fWin.FindName('BtnCustPickF').Add_Click({ Select-FImage 'Cust' })
$fWin.FindName('BtnLogoDelF').Add_Click({ Remove-FImage 'Logo' })
$fWin.FindName('BtnCustDelF').Add_Click({ Remove-FImage 'Cust' })
$fWin.FindName('BtnLogoSaveF').Add_Click({ Export-FImage 'Logo' })
$fWin.FindName('BtnCustSaveF').Add_Click({ Export-FImage 'Cust' })
$fWin.FindName('BtnRepFindF').Add_Click({ Update-FRepList })
$fWin.FindName('TxtRepSearchF').Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Update-FRepList; $e.Handled = $true } })
$fWin.FindName('BtnRepAnalyzeF').Add_Click({ Invoke-FRepAnalyze })
$fWin.FindName('BtnRepExportF').Add_Click({ Export-FRep })
$fWin.FindName('BtnRepImportF').Add_Click({ Import-FRepFiles })
$fBtnSave.Add_Click({ Save-Firma })
$fWin.FindName('BtnUndoF').Add_Click({
    if ((Get-FChanges).Count -gt 0 -and -not (Show-Confirm $fWin 'Odbaci izmjene' 'Odbaciti sve nesačuvane izmjene i učitati podatke ponovo iz Pantheona?' 'Odbaci' $true)) { return }
    Import-Firma
})
$fWin.FindName('BtnReloadF').Add_Click({
    if ((Get-FChanges).Count -gt 0 -and -not (Show-Confirm $fWin 'Učitaj iz Pantheona' 'Ima nesačuvanih izmjena. Učitavanje ih zamjenjuje podacima iz Pantheona. Nastaviti?' 'Učitaj' $true)) { return }
    Import-Firma
})
$fWin.Add_PreviewKeyDown({
    param($s, $e)
    $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
    if ($ctrl -and $e.Key -eq 'S') { Save-Firma; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'A' -and $fGridRep.IsKeyboardFocusWithin) { Set-OChecked $fGridRep $true; Update-FRepCount; $e.Handled = $true; return }
    if ($ctrl -and $e.Key -eq 'D' -and $fGridRep.IsKeyboardFocusWithin) { Set-OChecked $fGridRep $false; Update-FRepCount; $e.Handled = $true; return }
    if ($e.Key -eq 'F5') { $fWin.FindName('BtnReloadF').RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))); $e.Handled = $true; return }
    if ($ctrl -and $e.Key -ge [System.Windows.Input.Key]::D1 -and $e.Key -le [System.Windows.Input.Key]::D5) { $fNav.SelectedIndex = [int]$e.Key - [int][System.Windows.Input.Key]::D1; $e.Handled = $true }
})
$fWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { return }
    if (-not $state.CerLeaveOk -and (Get-FChanges).Count -gt 0 -and -not (Show-Confirm $fWin 'Nesačuvane izmjene' 'Ima izmjena koje nisu upisane u Pantheon. Zatvoriti bez upisa?' 'Zatvori bez upisa' $true)) { $e.Cancel = $true; return }
    $e.Cancel = $true
    $state.Firma = $null
    $sender.Hide()
    Show-Home
})

# ---------- Plocica "Kompanija" u Launcheru ----------
$mBtnFirma.Add_Click({
    if (-not $Perm.Sifarnici) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    $first = -not $fWin.IsVisible
    Show-ToolWindow $fWin
    if ($first) { $fNav.SelectedIndex = 0; Import-Firma }
})
