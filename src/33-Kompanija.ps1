

# =====================================================================
#  MODUL "KOMPANIJA": vlastita firma u Pantheonu (tHE_SetSubj), zaglavlje ispisa (tPA_SysParam), oblici ispisa
# =====================================================================
# Sve se cita iz baze; upis samo na "Sacuvaj u Pantheon", uz potvrdu sa spiskom izmjena, rezervnu kopiju
# dosadasnjih vrijednosti (%APPDATA%\CerIT\Rezervne kopije) i provjeru poslije upisa.
$firmaXaml = Get-CerText 'xaml\firma.xaml'
$sqlFirmaLoad = Get-CerText 'sql\FirmaLoad.sql'
$sqlFirmaRepList = Get-CerText 'sql\FirmaRepList.sql'
$sqlFirmaRepDelCheck = Get-CerText 'sql\FirmaRepDelCheck.sql'                  # 4.6.0: brisanje oblika ispisa
$sqlFirmaRepDelLog = Get-CerText 'sql\FirmaRepDelLog.sql'
$sqlFirmaRepBackup = Get-CerText 'sql\FirmaRepBackup.sql'
$sqlFirmaRepDelete = Get-CerText 'sql\FirmaRepDelete.sql'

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
# 4.8.2: Pantheonov sabijeni zapis (novi originalni oblici, npr. 2IT): "PKZ#900Z" (8 B), duzina XML-a (uint32, little-endian), 4 B oznake
# (u svim vidjenim oblicima 00 00 19 00), pa zlib tok. Pocinje slovima PK, pa je do sada pogresno citan kao zip.
function Test-FrPkz([byte[]]$b) { return ($null -ne $b -and $b.Length -gt 18 -and [System.Text.Encoding]::ASCII.GetString($b, 0, 8) -cmatch '^PKZ#\d{3}Z$') }
function ConvertFrom-FrPkz([byte[]]$b) {
    $n = [BitConverter]::ToUInt32($b, 8)
    $out = New-Object IO.MemoryStream
    $z = New-Object IO.Compression.ZLibStream((New-Object IO.MemoryStream($b, 16, ($b.Length - 16))), [IO.Compression.CompressionMode]::Decompress)
    try { $z.CopyTo($out) } finally { $z.Dispose() }
    $r = $out.ToArray()
    if ($r.Length -ne $n) { throw "PKZ: dužina u zaglavlju ($n) nije ista kao raspakovani sadržaj ($($r.Length))." }
    return , $r
}
# XML -> isti sabijeni zapis: zaglavlje originala sa novom duzinom + zlib; rezultat se odmah raspakuje i poredi bajt po bajt
function ConvertTo-FrPkz([byte[]]$xml, [byte[]]$orig) {
    $ms = New-Object IO.MemoryStream
    $ms.Write($orig, 0, 16)
    $z = New-Object IO.Compression.ZLibStream($ms, [IO.Compression.CompressionLevel]::Optimal, $true)
    try { $z.Write($xml, 0, $xml.Length) } finally { $z.Dispose() }
    $r = $ms.ToArray()
    [Array]::Copy([BitConverter]::GetBytes([uint32]$xml.Length), 0, $r, 8, 4)
    $chk = ConvertFrom-FrPkz $r
    if (-not [System.Linq.Enumerable]::SequenceEqual([byte[]]$chk, [byte[]]$xml)) { throw 'PKZ: provjera pakovanja nije prošla - ništa nije upisano.' }
    return , $r
}
# XML oblika -> bajtovi za upis u bazu, u zapisu koji oblik vec ima ($orig = trenutni acReportData ili $null)
function ConvertTo-FrStore([byte[]]$xml, $orig) {
    if ($orig -is [byte[]] -and (Test-FrPkz $orig)) { return , (ConvertTo-FrPkz $xml $orig) }
    return , $xml
}
# zapis u koji Cer IT moze upisati izmjenu: obican XML ili PKZ#nnnZ
function Test-FrWritable([string]$fmt) { return ($fmt -match '^XML.*, (nekomprimovano|PKZ#\d{3}Z)$') }
# ekstenzija rezervne kopije: PKZ se cuva bajt za bajt (.bin - Ucitaj iz fajla u Pantheon ga vraca), ostalo .xml
function Get-FrBackupExt($raw) { return $(if ($raw -is [byte[]] -and (Test-FrPkz $raw)) { 'bin' } else { 'xml' }) }
function ConvertFrom-FReportData([byte[]]$b) {
    $fmt = 'nekomprimovano'; $data = $b
    try {
        if (Test-FrPkz $b) {
            $data = ConvertFrom-FrPkz $b; $fmt = [System.Text.Encoding]::ASCII.GetString($b, 0, 8)
        } elseif ($b.Length -gt 2 -and $b[0] -eq 0x1F -and $b[1] -eq 0x8B) {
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
# 4.8.2: pretraga vise oblika odjednom. Pojmovi odvojeni zarezom, tackom-zarezom ili novim redom (kopirano iz Excela); razmak je razdjelnik
# samo kad su svi pojmovi sifre (tacno 3 znaka, bar jedna sa cifrom), da "bez PDV" ostane obican tekst.
# 3 znaka = tacna sifra, 1-2 znaka = pocetak sifre, duze = tekst (naziv, forma, vrste). @{ Multi; Q; Codes; Pre; Txt }
function Get-FRepQuery([string]$q) {
    $q = ([string]$q).Trim()
    $r = @{ Multi = $false; Q = $q; Codes = @(); Pre = @(); Txt = @() }
    if (-not $q) { return $r }
    $parts = @($q -split '[,;\r\n\t]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $code3 = '^[A-Za-z0-9_]{3}$'
    $list = New-Object System.Collections.ArrayList
    foreach ($p in $parts) {
        $w = @($p -split '\s+' | Where-Object { $_ })
        if ($w.Count -gt 1 -and @($w | Where-Object { $_ -notmatch $code3 }).Count -eq 0 -and @($w | Where-Object { $_ -match '\d' }).Count -gt 0) { foreach ($x in $w) { [void]$list.Add($x) } }
        else { [void]$list.Add($p) }
    }
    if ($list.Count -lt 2) { return $r }                                        # jedan pojam: kao do sada
    $r.Multi = $true
    $c = New-Object System.Collections.ArrayList; $pr = New-Object System.Collections.ArrayList; $t = New-Object System.Collections.ArrayList
    foreach ($x in $list) {
        if ($x -match $code3) { $u = $x.ToUpperInvariant(); if (-not $c.Contains($u)) { [void]$c.Add($u) } }
        elseif ($x -match '^[A-Za-z0-9_]{1,2}$') { $u = $x.ToUpperInvariant(); if (-not $pr.Contains($u)) { [void]$pr.Add($u) } }
        elseif (-not $t.Contains($x)) { [void]$t.Add($x) }
    }
    $r.Codes = @($c); $r.Pre = @($pr); $r.Txt = @($t)
    return $r
}
# lijepljenje spiska sifara (Excel, _spisak.csv, poruka): novi redovi i tabulatori postaju zarezi (polje je u jednom redu)
function Invoke-FRepPaste($tb, $ev) {
    $txt = ''
    try {
        if (-not $ev.SourceDataObject.GetDataPresent([System.Windows.DataFormats]::UnicodeText, $true)) { return }
        $txt = [string]$ev.SourceDataObject.GetData([System.Windows.DataFormats]::UnicodeText, $true)
    } catch { return }
    if ($txt -notmatch '[\r\n\t]') { return }                                  # obican tekst: lijepi se kao i do sada
    $ev.CancelCommand()
    $new = (@($txt -split '[\r\n\t]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join ', ')
    $at = $tb.SelectionStart
    $tb.Text = $tb.Text.Remove($at, $tb.SelectionLength).Insert($at, $new)
    $tb.CaretIndex = $at + $new.Length
}
function Update-FRepList {
    $f = $state.Firma
    $conn = $(if ($f) { $f.Conn } else { Get-FConn }); if ($null -eq $conn) { return }
    $qq = Get-FRepQuery $fWin.FindName('TxtRepSearchF').Text
    $q = $qq.Q
    $like = { param([string]$s) return ($s -replace '\[', '[[]' -replace '_', '[_]') }
    $pat = $(if ($q -and -not $qq.Multi) { '%' + (& $like $q) + '%' } else { '' })
    try {
        Invoke-OSql $conn $sqlFirmaRepList @{
            '@q' = (New-OVarchar $pat 120); '@m' = $(if ($qq.Multi) { 1 } else { 0 }); '@k' = (New-OXmlParam $qq.Codes)
            '@p' = (New-OXmlParam @($qq.Pre | ForEach-Object { (& $like $_) + '%' })); '@t' = (New-OXmlParam @($qq.Txt | ForEach-Object { '%' + (& $like $_) + '%' }))
        } 'table' 120
        $t = $state.ORes.Tables[0]
        foreach ($c in $t.Columns) { $c.ReadOnly = $false }
        if ($null -eq $state.Firma) { $state.Firma = @{ Conn = $conn } }
        $state.Firma.RepTable = $t
        $fGridRep.ItemsSource = $t.DefaultView
        $miss = ''
        if ($qq.Codes.Count) {                                                  # 4.8.2: koje trazene sifre ne postoje
            $has = @{}; foreach ($r in $t.Rows) { $has[([string]$r['Sifra']).Trim().ToUpperInvariant()] = $true }
            $no = @($qq.Codes | Where-Object { -not $has.ContainsKey($_) })
            if ($no.Count) { $miss = "    |    nema šifre: $(($no | Select-Object -First 20) -join ', ')$(if ($no.Count -gt 20) { " i još $($no.Count - 20)" })" }
        }
        $what = $(if (-not $q) { '' } elseif ($qq.Multi) { " (traženo pojmova: $($qq.Codes.Count + $qq.Pre.Count + $qq.Txt.Count))" } else { " (traženo: $q)" })
        $state.Firma.RepInfo = "oblika ispisa: $($t.Rows.Count)$what$miss. Fajlove oblika možeš prevući na spisak za uvoz."
        Update-FRepCount
    } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
function Invoke-FRepAnalyze {
    if ($state.FRepAnaBusy) { return }                                          # 4.8.2: analiza osvjezava prozor dok radi - drugi klik se preskace
    $state.FRepAnaBusy = $true
    try { Invoke-FRepAnalyzeCore } finally { $state.FRepAnaBusy = $false }
}
function Invoke-FRepAnalyzeCore {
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
    $nPrn = 0; $nBad = 0; $sumP = 0; $i = 0                                       # 4.8.2: ocjena za stampu
    foreach ($dr in $data.Rows) {
        $i++
        if ($i % 5 -eq 1 -and $data.Rows.Count -gt 5) { Set-Msg $fStatus "Analiziram oblike ispisa: $i od $($data.Rows.Count)..." 'muted' -NoToast; Flush-UI $fWin }
        if ($null -eq $state.Firma) { return }                                 # stranica je zatvorena dok je analiza trajala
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
        if ($r.Format -like 'XML*') {
            $ps = Get-FrPrintScore ([byte[]]$r.Data)
            if ($null -ne $ps) {
                $row['Stampa'] = [int]$ps.Score
                $row['StampaInfo'] = "Štampa $($ps.Score)/100 - $($ps.Level)" + $(if ($ps.Info) { "`r`n" + $ps.Info } else { '' })
                $nPrn++; $sumP += $ps.Score; if ($ps.Score -lt 70) { $nBad++ }
            }
        }
    }
    Update-FRepPrintInfo
    $fWin.FindName('TxtRepInfoF').Text = "Analizirano: $($data.Rows.Count) oblika    |    " + $(if ($nPrn) { "štampa: prosjek $([Math]::Round($sumP / $nPrn))/100, ispod 70: $nBad    |    " } else { '' }) + "koriste prilagođeni logo: $nCust    |    imaju sliku ugrađenu u oblik: $nPic.    " +
        'Prilagođeni logo se mijenja / uklanja u Zaglavlje ispisa; slika ugrađena u oblik se uklanja u Pantheonovom dizajneru ispisa (ili pošalji oblik sačuvan u fajl).'
    Set-Msg $fStatus 'Analiza oblika ispisa je gotova (samo čitanje). Logo, tekstovi i ugrađene slike su kolone koje uključuješ na dugmetu Kolone.' 'muted'
}
# 4.8.2: ocjena i nalazi za stampu izabranog oblika (ispod pregleda), kad je analiziran
function Update-FRepPrintInfo {
    $tb = $fWin.FindName('RepPrintInfoF'); $row = $fGridRep.SelectedItem
    $t = $(if ($row -is [System.Data.DataRowView]) { [string]$row['StampaInfo'] } else { '' })
    $tb.Text = $t; $tb.ToolTip = $(if ($t) { $t } else { $null })
    Show-Visible $tb ([bool]$t)
}
# Oblik ispisa -> sadrzaj za fajl: XML (FastReport) se cuva kao .xml, Delphi tekst kao .txt, ostalo .bin.
# Ako je oblik u bazi komprimovan, pored glavnog fajla ide i izvorni zapis (_izvorno.bin) - bajt za bajt kao u Pantheonu.
# 4.8.2: PKZ#900Z ide samo kao .xml (pri uvozu se sam pakuje nazad).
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
    Set-Msg $fStatus 'Označi oblike ispisa (klik, Ctrl+klik, Ctrl+A = svi prikazani) pa klikni Izvezi.' 'err'
}

# ---------- 4.9.0: UVOZ OBLIKA ISPISA (dugme Uvezi oblike ili prevlacenje fajlova i foldera na stranicu) ----------
# Prozor oblUvoz.xaml: svaki fajl je jedan red sa radnjom - Zamjena (sifra postoji), Novi (sifra ne postoji: kopija izabranog oblika
# sa izgledom iz fajla), Vraćanje (rezervna kopija obrisanog oblika), Isto (nema razlike) ili Ne može (razlog). Sifra se cita iz naziva
# fajla (oblik_A63_...) i moze se ispraviti. Prije upisa: rezervna kopija trenutnog oblika, poslije: provjera duzine. PKZ#900Z (.bin)
# se provjeri i upise bajt za bajt; .xml preko PKZ oblika se zapakuje isto.
$oblikUvozXaml = Get-CerText 'xaml\oblUvoz.xaml'
$FRepImpExt = @('.xml', '.fr3', '.bin')
# fajlovi iz prevucenih putanja (folderi sa podfolderima); preskace _spisak.csv i ostalo
function Get-FRepImpFiles($paths) {
    $l = New-Object System.Collections.ArrayList
    foreach ($p in @($paths)) {
        if ([IO.Directory]::Exists($p)) {
            foreach ($x in @(Get-ChildItem -LiteralPath $p -File -Recurse -Depth 3 -ErrorAction SilentlyContinue | Sort-Object FullName)) { if ($FRepImpExt -contains $x.Extension.ToLowerInvariant()) { [void]$l.Add($x.FullName) } }
        } elseif ([IO.File]::Exists($p) -and $FRepImpExt -contains [IO.Path]::GetExtension($p).ToLowerInvariant()) { [void]$l.Add($p) }
    }
    return , @($l)
}
# jedan fajl -> stavka uvoza (bez baze): @{ File; Name; Code; Bytes; Pkz; Err; Ds (rezervna kopija obrisanog); ... }
function Read-FRepImpFile([string]$p) {
    $nm = [IO.Path]::GetFileName($p)
    $it = @{ File = $p; Name = $nm; Code = ''; Title = ''; NewName = ''; Base = ''; Bytes = $null; Pkz = $null; Ds = $null; Err = ''; Kind = ''; Why = ''; Old = $null; OldXml = $null
             Store = $null; Prot = $false; S0 = $null; S1 = $null; Row = $null; Use = $true; Done = $false; NewImg = $null; OldImg = $null }
    if ($nm -match '(?i)oblik_([A-Z0-9_]{3})[_.]') { $it.Code = $Matches[1].ToUpperInvariant() }
    try {
        if ((New-Object IO.FileInfo($p)).Length -gt 16MB) { $it.Err = 'prevelik fajl (preko 16 MB)'; return $it }
        $bytes = [IO.File]::ReadAllBytes($p)
        $head = [Text.Encoding]::UTF8.GetString($bytes, 0, [Math]::Min(4096, $bytes.Length))
        if ($head -match ('<' + $FRepBackupRoot + '[\s>]')) {                    # rezervna kopija obrisanog oblika
            $ds = New-Object System.Data.DataSet
            [void]$ds.ReadXml($p, [System.Data.XmlReadMode]::ReadSchema)
            if ($null -eq $ds.Tables['tPA_Reports'] -or $ds.Tables['tPA_Reports'].Rows.Count -ne 1) { $it.Err = 'rezervna kopija nema red oblika'; return $it }
            $r = $ds.Tables['tPA_Reports'].Rows[0]
            $it.Ds = $ds; $it.Code = ([string]$r['acReport']).Trim(); $it.Title = ([string]$r['acName']).Trim(); $it.NewName = $it.Title
            $d = Get-ByteArray $r['acReportData']; if ($d) { $dec = ConvertFrom-FReportData ([byte[]]$d); if ($dec.Format -like 'XML*') { $it.Bytes = [byte[]]$dec.Data } }
            return $it
        }
        if (Test-FrPkz $bytes) { $it.Pkz = $bytes; try { $bytes = ConvertFrom-FrPkz $bytes } catch { $it.Err = "komprimovani oblik se ne može raspakovati ($($_.Exception.Message))"; return $it } }
        elseif ($nm -match '(?i)\.bin$') { $it.Err = 'nije Pantheonov komprimovani oblik (PKZ#900Z)'; return $it }
        $enc = ConvertFrom-FrBytes ([byte[]]$bytes)
        $rep = Read-FrReport $enc.Text $enc.Mode
        if (-not $rep.Ok) { $it.Err = "nije ispravan FastReport oblik: $($rep.Err)"; return $it }
        $it.Bytes = [byte[]]$bytes
        $n = ([IO.Path]::GetFileNameWithoutExtension($nm) -replace '(?i)^.*?oblik_[A-Z0-9_]{3}_?', '' -replace '(?i)_?REDIZAJN.*$', '' -replace '_', ' ').Trim()
        $it.NewName = $(if ($n) { $n } else { [IO.Path]::GetFileNameWithoutExtension($nm) }); if ($it.NewName.Length -gt 100) { $it.NewName = $it.NewName.Substring(0, 100) }
    } catch { $it.Err = $_.Exception.Message }
    return $it
}
# trenutni oblici iz baze za sve stavke -> Kind (zamjena | novi | vrati | isto | ne) i razlog; bez izmjena u bazi
function Update-FRepImpPlan($m) {
    $codes = @($m.Items | Where-Object { -not $_.Err -and -not $_.Done -and $null -eq $_.Ds -and $_.Code } | ForEach-Object { $_.Code } | Sort-Object -Unique)
    $cur = @{}
    if ($codes.Count) {
        Invoke-OSql $m.Conn 'SET NOCOUNT ON; SELECT r.acReport, ISNULL(r.acName, '''') AS acName, CAST(r.anCanEdit AS int) AS CanEdit, r.acReportData FROM dbo.tPA_Reports r WHERE r.acReport IN (SELECT x.i.value(''.'', ''varchar(3)'') FROM @k.nodes(''/r/i'') x(i));' @{ '@k' = (New-OXmlParam $codes) } 'table' 300
        foreach ($r in $state.ORes.Tables[0].Rows) { $cur[([string]$r['acReport']).Trim().ToUpperInvariant()] = $r }
    }
    $taken = @{}
    foreach ($it in $m.Items) {
        if ($it.Done) { continue }
        $it.Kind = 'ne'; $it.Why = ''; $it.Store = $null; $it.Old = $null; $it.OldXml = $null; $it.Prot = $false
        if ($it.Err) { $it.Why = $it.Err; continue }
        if ($null -ne $it.Ds) {
            $it.Kind = 'vrati'; $u = $it.Ds.Tables['tPA_ReportsUserSecurity'].Rows.Count; $v = $it.Ds.Tables['tPA_ReportDocType'].Rows.Count
            $it.Why = "rezervna kopija obrisanog oblika (vrste $v, prava $u)" + $(if ($m.Codes.ContainsKey($it.Code)) { "; šifra $($it.Code) je zauzeta - dobija slobodnu" } else { '' })
            continue
        }
        if (-not $it.Code) { $it.Why = 'šifra nije u nazivu fajla (oblik_A63_...) - upiši je ispod'; continue }
        if ($it.Code -notmatch $FrCodeRx) { $it.Why = 'šifra mora imati tačno 3 znaka (A-Z, 0-9, _)'; continue }
        if ($taken.ContainsKey($it.Code)) { $it.Why = "šifra $($it.Code) je već u ovom uvozu ($($taken[$it.Code]))"; continue }
        $taken[$it.Code] = $it.Name
        if (-not $cur.ContainsKey($it.Code)) {
            if (-not $it.Base) { $it.Why = "šifra $($it.Code) ne postoji - izaberi oblik na osnovu kojeg se pravi"; $it.Kind = 'osnova'; continue }
            if (-not $it.NewName) { $it.Why = 'upiši naziv novog oblika'; $it.Kind = 'osnova'; continue }
            $it.Kind = 'novi'; $it.Why = "forma, vrste i prava kao $($it.Base)"; $it.Title = $it.NewName; $it.S0 = $null
            continue
        }
        $row = $cur[$it.Code]; $it.Title = ([string]$row['acName']).Trim()
        $old = Get-ByteArray $row['acReportData']
        if ($old) {
            $dec = ConvertFrom-FReportData ([byte[]]$old)
            if (-not (Test-FrWritable $dec.Format)) { $it.Why = "u bazi je zapisan kao '$($dec.Format)' - ne mijenja se odavde"; continue }
            $it.Old = [byte[]]$old; $it.OldXml = [byte[]]$dec.Data
            # isto kao u Pantheonu: isti XML (kod .bin-a i isti zapis, da se rezervna kopija moze vratiti bajt za bajt)
            $cmpA = $it.OldXml; $cmpB = [byte[]]$it.Bytes
            if ($null -ne $it.Pkz -and (Test-FrPkz $it.Old)) { $cmpA = $it.Old; $cmpB = [byte[]]$it.Pkz }
            if ([System.Linq.Enumerable]::SequenceEqual([byte[]]$cmpA, [byte[]]$cmpB)) { $it.Kind = 'isto'; $it.Why = 'nema razlike'; continue }
        }
        try {                                                                   # zapis kao sto ga oblik vec ima; prazan oblik - kao u fajlu
            $it.Store = $it.Bytes
            if ($null -ne $it.Pkz -and (-not $old -or (Test-FrPkz $it.Old))) { $it.Store = $it.Pkz } elseif ($old) { $it.Store = ConvertTo-FrStore ([byte[]]$it.Bytes) $it.Old }
        } catch { $it.Why = $_.Exception.Message; continue }
        $it.Kind = 'zamjena'; $it.Prot = (-not ($row['CanEdit'] -is [DBNull]) -and [int]$row['CanEdit'] -eq 0)
        if ($it.Prot) { $it.Why = 'zaštićen oblik: nadogradnja Pantheona ga može vratiti na staro' }
    }
}
$FRepImpKinds = @{ zamjena = 'Zamjena'; novi = 'Novi'; vrati = 'Vraćanje'; isto = 'Isto'; osnova = 'Dopuni podatke'; ne = 'Ne može' }
function Test-FRepImpReady($it) { return (-not $it.Done -and @('zamjena', 'novi', 'vrati') -contains $it.Kind) }
function Update-FRepImpGrid($m) {
    $m.Busy = $true
    try {
        foreach ($it in $m.Items) {
            $r = $it.Row
            $kb = { param($b) if ($null -eq $b) { '-' } else { "$([Math]::Max(1, [Math]::Round($b.Length / 1KB)))" } }
            $r['Radnja'] = $(if ($it.Done) { 'Uvezeno' } else { $FRepImpKinds[$it.Kind] })
            $r['Boja'] = $(if ($it.Done) { 'ok' } else { $it.Kind })
            $r['Sifra'] = $it.Code; $r['Naziv'] = $it.Title; $r['Fajl'] = $it.Name; $r['Napomena'] = $it.Why
            $r['KB'] = $(if ($it.Kind -eq 'zamjena') { "$(& $kb $it.OldXml) → $(& $kb $it.Bytes)" } else { & $kb $it.Bytes })
            $r['Stampa'] = $(if ($null -eq $it.S1) { '' } elseif ($null -ne $it.S0 -and $it.Kind -eq 'zamjena') { "$($it.S0) → $($it.S1)" } else { [string]$it.S1 })
            $ready = Test-FRepImpReady $it
            $r['Moze'] = $ready; $r['Oznaci'] = ($ready -and $it.Use)
        }
    } finally { $m.Busy = $false }
    Update-FRepImpInfo $m
}
function Get-FRepImpGo($m) { return , @($m.Items | Where-Object { (Test-FRepImpReady $_) -and $_.Use }) }
function Update-FRepImpInfo($m) {
    $go = Get-FRepImpGo $m
    $nz = @($go | Where-Object { $_.Kind -eq 'zamjena' }).Count; $nn = @($go | Where-Object { $_.Kind -eq 'novi' }).Count; $nv = @($go | Where-Object { $_.Kind -eq 'vrati' }).Count
    $rest = @($m.Items | Where-Object { -not $_.Done }).Count - $go.Count
    $b = @(); if ($nz) { $b += "Zamjenjuje se: $nz" }; if ($nn) { $b += "Novi: $nn" }; if ($nv) { $b += "Vraća se: $nv" }; if ($rest) { $b += "Preskače se: $rest" }
    $m.W.FindName('IuInfo').Text = ($b -join '   ·   ')
    $go1 = $m.W.FindName('IuGo'); $go1.IsEnabled = ($go.Count -gt 0); Set-CerBtnIcon $go1 'import' $(if ($go.Count) { "Uvezi ($($go.Count))" } else { 'Uvezi' })
    Show-Visible $m.W.FindName('IuEmpty') ($m.Items.Count -eq 0)
}
function Get-FRepImpImg($bytes) {
    if ($null -eq $bytes) { return @{ Img = $null; Txt = 'Nema definicije.' } }
    try {
        $enc = ConvertFrom-FrBytes ([byte[]]$bytes); $rep = Read-FrReport $enc.Text $enc.Mode
        if (-not $rep.Ok) { return @{ Img = $null; Txt = "Pregled nije moguć: $($rep.Err)" } }
        if ($rep.Dmp) { return @{ Img = $null; Txt = 'Oblik za matrični štampač - pregled nije moguć.' } }
        $bmp = New-FrPageBitmap $rep 0 760 3
        try { return @{ Img = (ConvertTo-PrnImageSource $bmp); Txt = '' } } finally { $bmp.Dispose() }
    } catch { return @{ Img = $null; Txt = 'Pregled nije moguć: ' + $_.Exception.Message } }
}
function Get-FRepImpSel($m) { $x = $m.Grid.SelectedItem; if ($x -isnot [System.Data.DataRowView]) { return $null }; foreach ($it in $m.Items) { if ([object]::ReferenceEquals($it.Row, $x.Row)) { return $it } }; return $null }
# izabrani red: polja za sifru / novi oblik i dvije slike
function Show-FRepImpSel($m) {
    $it = Get-FRepImpSel $m; $f = { param($n) $m.W.FindName($n) }
    (& $f 'IuRemove').IsEnabled = ($null -ne $it)
    Show-Visible (& $f 'IuEdit') ($null -ne $it)
    foreach ($n in @('IuOldImg', 'IuNewImg')) { (& $f $n).Source = $null }; foreach ($n in @('IuOldTxt', 'IuNewTxt')) { (& $f $n).Text = '' }
    if ($null -eq $it) { return }
    $m.Busy = $true
    try {
        (& $f 'IuEdTitle').Text = $it.Name; (& $f 'IuEdTitle').ToolTip = $it.File
        (& $f 'IuEdInfo').Text = $(switch ($it.Kind) {
            'zamjena' { "Zamjenjuje postojeći oblik $($it.Code) ($($it.Title)) u Pantheonu. Vrste dokumenata, prava i naziv ostaju." + $(if ($it.Prot) { ' Oblik je zaštićen: nadogradnja Pantheona ga može vratiti na staro, pa je sigurnije Uvezi kao novi.' } else { '' }) }
            'novi' { "Pravi se novi oblik $($it.Code). Postojeći oblici se ne mijenjaju. Vrste dokumenata i prava preuzima od $($it.Base)." }
            'vrati' { 'Vraća cijeli obrisani oblik: red, veze sa vrstama dokumenata i prava.' }
            'isto' { "Oblik $($it.Code) u Pantheonu je već ovakav." }
            default { $it.Why } }) + $(if ($it.Done) { ' Uvezeno.' } else { '' })
        $ed = (-not $it.Done -and -not $it.Err -and $null -eq $it.Ds); $new = (@('novi', 'osnova') -contains $it.Kind)
        (& $f 'IuCode').Text = $it.Code; (& $f 'IuCode').IsEnabled = $ed
        (& $f 'IuName').Text = $it.NewName; Show-Visible (& $f 'IuNamePanel') ($ed -and $new); Show-Visible (& $f 'IuBasePanel') ($ed -and $new)
        (& $f 'IuBase').SelectedIndex = [Array]::IndexOf($m.BaseIds, $it.Base)
        Show-Visible (& $f 'IuAsNew') ($ed -and @('zamjena', 'isto') -contains $it.Kind)
    } finally { $m.Busy = $false }
    (& $f 'IuOldLbl').Text = $(if ($it.Kind -eq 'zamjena' -or $it.Kind -eq 'isto') { "Sada u Pantheonu: $($it.Code)" } else { 'Sada u Pantheonu' })
    if ($null -eq $it.NewImg) { $it.NewImg = $(if ($it.Err) { @{ Img = $null; Txt = $it.Err } } else { Get-FRepImpImg $it.Bytes }) }
    if ($null -eq $it.OldImg) { $it.OldImg = $(if ($null -ne $it.OldXml) { Get-FRepImpImg $it.OldXml } elseif ($it.Kind -eq 'zamjena') { @{ Img = $null; Txt = 'Oblik u Pantheonu je prazan.' } } elseif ($it.Kind -eq 'vrati') { @{ Img = $null; Txt = 'Oblik je obrisan iz Pantheona.' } } else { @{ Img = $null; Txt = 'Ovaj oblik ne postoji u Pantheonu.' } }) }
    (& $f 'IuOldImg').Source = $it.OldImg.Img; (& $f 'IuOldTxt').Text = $it.OldImg.Txt
    (& $f 'IuNewImg').Source = $it.NewImg.Img; (& $f 'IuNewTxt').Text = $it.NewImg.Txt
}
function Sync-FRepImp($m) {
    try { Update-FRepImpPlan $m } catch { Set-Msg $m.Status ('Greška: ' + $_.Exception.Message) 'err'; return }
    foreach ($it in $m.Items) { if (-not $it.Done) { $it.OldImg = $null } }
    if ($m.Items.Count -le 60) {                                                # ocjena za stampu: trenutni -> novi (novi se racuna jednom)
        foreach ($it in $m.Items) {
            if ($it.Err -or $it.Done) { continue }
            if ($null -eq $it.S1 -and $null -ne $it.Bytes) { $s = Get-FrPrintScore ([byte[]]$it.Bytes); if ($null -ne $s) { $it.S1 = [int]$s.Score } }
            if ($it.Kind -eq 'zamjena' -and $null -ne $it.OldXml -and $it.S0Code -ne $it.Code) { $s = Get-FrPrintScore ([byte[]]$it.OldXml); $it.S0 = $(if ($null -ne $s) { [int]$s.Score } else { $null }); $it.S0Code = $it.Code }
        }
    }
    Update-FRepImpGrid $m
    Show-FRepImpSel $m
}
function Add-FRepImpFiles($m, $paths) {
    $files = Get-FRepImpFiles $paths
    if ($files.Count -eq 0) { Set-Msg $m.Status 'Nema fajlova oblika ispisa (.xml, .fr3, .bin).' 'err'; return }
    $have = @{}; foreach ($it in $m.Items) { $have[$it.File] = $true }
    $n = 0; $i = 0; $first = $null
    foreach ($p in $files) {
        $i++
        if ($have.ContainsKey($p)) { continue }
        if ($files.Count -gt 5 -and $i % 5 -eq 1) { Set-Msg $m.Status "Čitam fajlove: $i od $($files.Count)..." 'muted' -NoToast; Flush-UI $m.W }
        $it = Read-FRepImpFile $p
        $it.Row = $m.Table.Rows.Add(); [void]$m.Items.Add($it); $n++; if ($null -eq $first) { $first = $it }
    }
    Set-Msg $m.Status $(if ($n) { '' } else { 'Ti fajlovi su već u spisku.' }) 'muted' -NoToast
    Sync-FRepImp $m
    if ($null -ne $first) { foreach ($v in $m.Table.DefaultView) { if ([object]::ReferenceEquals($v.Row, $first.Row)) { $m.Grid.SelectedItem = $v; break } } }
}
function Show-FRepImport($paths) {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Conn) { $c = Get-FConn; if ($null -eq $c) { return }; if ($null -eq $f) { $state.Firma = @{ Conn = $c } } else { $f.Conn = $c }; $f = $state.Firma }
    # sve sifre (nazivi za izbor osnove, zauzete sifre)
    try { Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT acReport, ISNULL(acName, '''') AS acName FROM dbo.tPA_Reports ORDER BY acReport;' @{} 'table' 60; $all = $state.ORes.Tables[0] }
    catch { Set-Msg $fStatus ('Greška: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return }
    $w = New-WpfWindow $oblikUvozXaml
    Add-Chrome $w
    $w.Owner = $fWin
    $wa = Get-WindowWorkArea $fWin
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $t = New-Object System.Data.DataTable
    [void]$t.Columns.Add('Oznaci', [bool]); [void]$t.Columns.Add('Moze', [bool])
    foreach ($c in @('Radnja', 'Boja', 'Sifra', 'Naziv', 'KB', 'Stampa', 'Fajl', 'Napomena')) { [void]$t.Columns.Add($c, [string]) }
    $m = @{ W = $w; Conn = $f.Conn; Table = $t; Grid = $w.FindName('IuGrid'); Status = $w.FindName('IuStatus'); Items = (New-Object System.Collections.ArrayList); Codes = @{}; BaseIds = @(); Busy = $false; Pend = $null; Ok = 0 }
    $state.FRepImp = $m
    foreach ($r in $all.Rows) { $k = ([string]$r['acReport']).Trim().ToUpperInvariant(); $m.Codes[$k] = [string]$r['acName']; $m.BaseIds += $k; [void]$w.FindName('IuBase').Items.Add("$k · $([string]$r['acName'])") }
    $chk = New-Object System.Windows.Controls.DataGridTemplateColumn
    $chk.CellTemplate = $w.FindResource('CheckCell'); $chk.Width = New-Object System.Windows.Controls.DataGridLength(48); $chk.CanUserSort = $false; $chk.CanUserResize = $false; $chk.HeaderStyle = $w.FindResource('HdrCenter')
    [void]$m.Grid.Columns.Add($chk)
    foreach ($sp in @(
        @{ Path = 'Radnja';   Head = 'Radnja';    W = 142; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'Sifra';    Head = 'Šifra';     W = 72;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Naziv';    Head = 'Naziv';     W = 0;   Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'KB';       Head = 'KB';        W = 92;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Stampa';   Head = 'Štampa';    W = 92;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
        @{ Path = 'Napomena'; Head = 'Napomena';  W = 0;   Cell = 'CellLeft';   Hdr = 'HdrLeft' })) {
        $col = New-TextColumn @{ Path = $sp.Path; Head = $sp.Head; W = $(if ($sp.Path -eq 'Napomena') { 1.5 } else { 1.2 }); Cell = $sp.Cell; Hdr = $sp.Hdr } $w
        if ($sp.W) { $col.Width = New-Object System.Windows.Controls.DataGridLength($sp.W); $col.MinWidth = $sp.W }
        if ($sp.Path -eq 'Radnja') {                                             # boja radnje: zamjena narandzasto, novi / vracanje zeleno, ne moze crveno
            $st = New-Object System.Windows.Style([System.Windows.Controls.TextBlock], $w.FindResource('CellLeft'))
            [void]$st.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::FontWeightProperty, [System.Windows.FontWeights]::SemiBold)))
            foreach ($x in @(@('zamjena', 'AccentTextBrush'), @('novi', 'OkBrush'), @('vrati', 'OkBrush'), @('ok', 'OkBrush'), @('isto', 'MutedBrush'), @('osnova', 'WarnBrush'), @('ne', 'ErrBrush'))) {
                $tr = New-Object System.Windows.DataTrigger; $tr.Binding = New-Object System.Windows.Data.Binding('Boja'); $tr.Value = $x[0]
                [void]$tr.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::ForegroundProperty, (New-Object System.Windows.DynamicResourceExtension($x[1])))))
                [void]$st.Triggers.Add($tr)
            }
            $col.ElementStyle = $st
        }
        [void]$m.Grid.Columns.Add($col)
    }
    $m.Grid.ItemsSource = $t.DefaultView
    $m.Grid.Add_SelectionChanged({ $x = $state.FRepImp; if ($null -ne $x -and -not $x.Busy) { Show-FRepImpSel $x } })
    # kvacica (samo gdje uvoz moze)
    $m.Grid.Add_PreviewMouseLeftButtonUp({
        param($s, $ev)
        $x = $state.FRepImp; if ($null -eq $x -or $null -eq (Get-Ancestor $ev.OriginalSource ([System.Windows.Controls.CheckBox])) -and -not ($ev.OriginalSource -is [System.Windows.Controls.CheckBox])) { return }
        $row = Get-Ancestor $ev.OriginalSource ([System.Windows.Controls.DataGridRow]); if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
        $ev.Handled = $true
        foreach ($it in $x.Items) { if ([object]::ReferenceEquals($it.Row, $row.Item.Row)) { if (Test-FRepImpReady $it) { $it.Use = -not $it.Use; $it.Row['Oznaci'] = $it.Use; Update-FRepImpInfo $x } } }
    })
    $w.FindName('IuCode').Add_TextChanged({
        $x = $state.FRepImp; if ($null -eq $x -or $x.Busy) { return }
        $it = Get-FRepImpSel $x; if ($null -eq $it) { return }
        $v = $x.W.FindName('IuCode').Text.Trim().ToUpperInvariant(); if ($v.Length -ne 3 -or $v -eq $it.Code) { return }
        $it.Code = $v; Sync-FRepImp $x; $tb = $x.W.FindName('IuCode'); $tb.CaretIndex = $tb.Text.Length
    })
    $w.FindName('IuName').Add_LostKeyboardFocus({ $x = $state.FRepImp; if ($null -eq $x -or $x.Busy) { return }; $it = Get-FRepImpSel $x; if ($null -eq $it) { return }; $v = ($x.W.FindName('IuName').Text -replace '\s+', ' ').Trim(); if ($v -ceq $it.NewName) { return }; $it.NewName = $v; Sync-FRepImp $x })
    $w.FindName('IuBase').Add_SelectionChanged({ $x = $state.FRepImp; if ($null -eq $x -or $x.Busy -or $x.W.FindName('IuBase').SelectedIndex -lt 0) { return }; $it = Get-FRepImpSel $x; if ($null -eq $it) { return }; $it.Base = [string]$x.BaseIds[$x.W.FindName('IuBase').SelectedIndex]; Sync-FRepImp $x })
    $w.FindName('IuAsNew').Add_Click({
        $x = $state.FRepImp; $it = Get-FRepImpSel $x; if ($null -eq $it) { return }
        $it.Base = $it.Code; $used = @($x.Codes.Keys) + @($x.Items | ForEach-Object { $_.Code })                  # osnova je oblik koji je trebalo zamijeniti
        $it.NewName = $(if ($it.Title) { "$($it.Title) - novi" } else { $it.NewName }); if ($it.NewName.Length -gt 100) { $it.NewName = $it.NewName.Substring(0, 100) }
        $it.Code = Get-FrFreeCode $it.Code $used; $it.Use = $true; Sync-FRepImp $x
    })
    $w.FindName('IuAdd').Add_Click({ $x = $state.FRepImp; $p = Select-FRepImpFiles $x.W; if ($p) { Add-FRepImpFiles $x $p } })
    $w.FindName('IuRemove').Add_Click({ $x = $state.FRepImp; $it = Get-FRepImpSel $x; if ($null -eq $it) { return }; [void]$x.Items.Remove($it); $x.Table.Rows.Remove($it.Row); Sync-FRepImp $x })
    $w.FindName('IuGo').Add_Click({ Invoke-FRepImport $state.FRepImp })
    $w.FindName('IuClose').Add_Click({ $state.FRepImp.W.Close() })
    Set-CerBtnIcon $w.FindName('IuAdd') 'file-plus' 'Dodaj fajlove'; Set-CerBtnIcon $w.FindName('IuRemove') 'circle-x' 'Ukloni iz spiska'; Set-CerBtnIcon $w.FindName('IuAsNew') 'copy' 'Uvezi kao novi'
    # prevlacenje na cijeli prozor
    $w.Add_PreviewDragOver({ param($s, $ev) $ok = ((Get-ODropFiles $ev).Count -gt 0); $ev.Effects = $(if ($ok) { 'Copy' } else { 'None' }); $ev.Handled = $true; Show-Visible $state.FRepImp.W.FindName('IuDrop') $ok })
    $w.Add_PreviewDragLeave({ Show-Visible $state.FRepImp.W.FindName('IuDrop') $false })
    $w.Add_PreviewDrop({
        param($s, $ev)
        $x = $state.FRepImp; Show-Visible $x.W.FindName('IuDrop') $false; $ev.Handled = $true
        $x.Pend = Get-ODropFiles $ev
        Invoke-Later $x.W { $y = $state.FRepImp; if ($null -ne $y -and $y.Pend) { $p = $y.Pend; $y.Pend = $null; Add-FRepImpFiles $y $p } }
    })
    $w.Add_Closing({
        param($s, $ev)
        $x = $state.FRepImp; if ($null -eq $x) { return }
        $n = (Get-FRepImpGo $x).Count
        if ($n -gt 0 -and -not (Show-Confirm $s 'Uvoz oblika ispisa' "Spremno za uvoz: $n, a nije uvezeno. Zatvoriti bez uvoza?" 'Zatvori' $true)) { $ev.Cancel = $true }
    })
    $m.Pend = @($paths)
    $w.Add_ContentRendered({ $x = $state.FRepImp; if ($null -eq $x) { return }; if ($x.Pend) { $p = $x.Pend; $x.Pend = $null; Add-FRepImpFiles $x $p } })
    Update-FRepImpInfo $m
    try { [void]$w.ShowDialog() } finally { $state.FRepImp = $null }
    if ($m.Ok) { if ($state.FrThumbs) { $state.FrThumbs = @{} }; Update-FRepList }
}
function Select-FRepImpFiles($owner) {
    $f = $state.Firma
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Oblik ispisa (*.xml;*.fr3;*.bin)|*.xml;*.fr3;*.bin'
    $ofd.Multiselect = $true
    $ofd.Title = 'Oblici ispisa za uvoz (šifra iz naziva fajla: oblik_A63_...)'
    $ofd.InitialDirectory = $(if ($f -and $f.RepDir -and (Test-Path -LiteralPath $f.RepDir)) { $f.RepDir } else { [Environment]::GetFolderPath('MyDocuments') })
    if (-not $ofd.ShowDialog($owner)) { return $null }
    return , @($ofd.FileNames)
}
function Import-FRepFiles { $p = Select-FRepImpFiles $fWin; if ($p) { Show-FRepImport $p } }
# upis: potvrda sa spiskom, rezervna kopija, zapis, provjera duzine; svaka stavka za sebe (bez transakcije)
function Invoke-FRepImport($m) {
    $go = Get-FRepImpGo $m; if ($go.Count -eq 0) { return }
    $rep = @($go | Where-Object { $_.Kind -eq 'zamjena' }); $new = @($go | Where-Object { $_.Kind -eq 'novi' }); $back = @($go | Where-Object { $_.Kind -eq 'vrati' })
    $line = { param($l) Format-OList (& { $a = New-Object System.Collections.ArrayList; foreach ($x in $l) { [void]$a.Add($x) }; , $a }) 15 }
    $body = "Uvoz u Pantheon $(Get-OWhere $m.Conn).`r`n"
    if ($rep.Count) { $body += "`r`nZAMJENJUJE postojeće ($($rep.Count)):`r`n" + (& $line @($rep | ForEach-Object { "$($_.Code)  $($_.Title)$(if ($_.Prot) { '  (zaštićen)' })" })) + "`r`n" }
    if ($new.Count) { $body += "`r`nNOVI ($($new.Count)):`r`n" + (& $line @($new | ForEach-Object { "$($_.Code)  $($_.NewName)  (na osnovu $($_.Base))" })) + "`r`n" }
    if ($back.Count) { $body += "`r`nVRAĆA obrisane ($($back.Count)):`r`n" + (& $line @($back | ForEach-Object { "$($_.Code)  $($_.Title)" })) + "`r`n" }
    if ($rep.Count) { $body += "`r`nTrenutni oblici se prvo čuvaju u Rezervne kopije i vraćaju se ovim istim uvozom." }
    if (-not (Show-Confirm $m.W 'Uvoz oblika ispisa' $body "Uvezi ($($go.Count))" ($rep.Count -gt 0))) { return }
    $err = New-Object System.Collections.ArrayList; $ok = 0; $bkDir = ''; $i = 0
    foreach ($x in $go) {
        $i++; Set-Msg $m.Status "Uvozim $i od $($go.Count): $($x.Code)..." 'muted' -NoToast; Flush-UI $m.W
        try {
            if ($x.Kind -eq 'zamjena') {
                if ($x.Old) {
                    try { $bk = Save-FBackup ("oblik_{0}_{1}.{2}" -f $x.Code, (($x.Title -replace '[\\/:\*\?"<>\|]+', ' ' -replace '\s+', '_').Trim('_', '.')), (Get-FrBackupExt $x.Old)) $x.Old; $bkDir = Split-Path -Parent $bk }
                    catch { throw 'rezervna kopija se ne može napraviti - nije upisano' }
                }
                Invoke-OSql $m.Conn ('SET NOCOUNT ON; DECLARE @uid int = ' + $CerUidSql + '; UPDATE dbo.tPA_Reports SET acReportData = @d, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg) WHERE acReport = @k; SELECT DATALENGTH(acReportData) FROM dbo.tPA_Reports WHERE acReport = @k;') @{
                    '@k' = (New-OVarchar $x.Code 3); '@d' = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$x.Store } } 'scalar' 120
                if ([int64]$state.ORes -ne $x.Store.Length) { throw "u bazi je $($state.ORes) B umjesto $($x.Store.Length) B" }
                Write-AuditLog "KOMPANIJA [$($m.Conn.Server) / $($m.Conn.Database)]  oblik ispisa $($x.Code) ($($x.Title)) uvezen iz $($x.File) ($($x.Store.Length) B$(if (Test-FrPkz ([byte[]]$x.Store)) { ', PKZ' }); prije $(if ($x.Old) { $x.Old.Length } else { 0 }) B, rezervna kopija u $bkDir)"
            } elseif ($x.Kind -eq 'novi') {
                $db = Get-FrDbReport $m.Conn $x.Base
                if ($null -eq $db) { throw "oblik $($x.Base) više ne postoji" }
                if ($db.Codes -contains $x.Code) { throw "šifra $($x.Code) je u međuvremenu zauzeta" }
                $st = $(if ($null -ne $x.Pkz) { [byte[]]$x.Pkz } elseif ($db.Raw) { ConvertTo-FrStore ([byte[]]$x.Bytes) $db.Raw } else { [byte[]]$x.Bytes })
                $r = Copy-FrDbReport $m.Conn $x.Base $x.Code $x.NewName $st $true
                if (-not $r.Ok) { throw $r.Err }
                if ($r.Err) { [void]$err.Add("$($x.Code): napravljen, ali $($r.Err)") }
                Write-AuditLog "KOMPANIJA [$($m.Conn.Server) / $($m.Conn.Database)]  oblik ispisa $($x.Code) ($($x.NewName)) NOVI iz $($x.File), na osnovu $($x.Base) ($($st.Length) B); vrste $($r.Links), prava korisnika $($r.Users), grupa $($r.Groups)"
                $m.Codes[$x.Code] = $x.NewName
            } else {
                $c = $x.Code; if ($m.Codes.ContainsKey($c)) { $c = Get-FrFreeCode $c @($m.Codes.Keys) }
                $r = Restore-FRepDeleted $m.Conn $x.Ds $c
                if (-not $r.Ok) { throw $r.Err }
                if ($r.Warn) { [void]$err.Add("$($r.Code): vraćen, ali ne sve veze i prava ($($r.Warn))") }
                Write-AuditLog "KOMPANIJA [$($m.Conn.Server) / $($m.Conn.Database)]  oblik ispisa $($x.Code) ($($x.Title)) VRACEN iz $($x.File)$(if ($r.Code -ne $x.Code) { " kao $($r.Code)" })"
                $x.Code = $r.Code; $m.Codes[$r.Code] = $x.Title
            }
            $x.Done = $true; $x.Why = $(switch ($x.Kind) { 'zamjena' { 'zamijenjen, stari je u Rezervne kopije' } 'novi' { "novi oblik, na osnovu $($x.Base)" } default { "vraćen kao $($x.Code)" } }); $ok++; $m.Ok++
        } catch { [void]$err.Add("$($x.Code): $(Format-KSqlError $_.Exception.Message)") }
    }
    Update-FRepImpGrid $m; Show-FRepImpSel $m
    if ($err.Count) { Set-Msg $m.Status ("Uvezeno $ok od $($go.Count). " + ($err -join '; ')) 'err'; return }
    Set-Msg $m.Status ("Uvezeno i provjereno: $ok." + $(if ($bkDir) { " Rezervne kopije: $bkDir." } else { '' }) + ' U Pantheonu otvori dokument sa tim oblikom i provjeri ispis.') 'ok'
}
# prevlacenje na stranicu Oblici ispisa
function Get-FRepDropText($files) {
    $n = 0; $d = 0
    foreach ($x in @($files)) { if ([IO.Directory]::Exists($x)) { $d++ } elseif ($FRepImpExt -contains [IO.Path]::GetExtension($x).ToLowerInvariant()) { $n++ } }
    if ($n + $d -eq 0) { return $null }
    $t = @(); if ($n) { $t += "$(Get-FrPl $n 'oblik' 'oblika' 'oblika') ispisa" }; if ($d) { $t += $(if ($d -eq 1) { 'folder sa oblicima' } else { "foldera: $d" }) }
    return 'Pusti za uvoz: ' + ($t -join ' i ') + ". Prije upisa vidiš šta se zamjenjuje."
}
function Initialize-FRepDrop {
    $pg = $fWin.FindName('PgRepF')
    $over = { param($s, $ev) $t = $(if ($state.LoaderHold) { $null } else { Get-FRepDropText (Get-ODropFiles $ev) }); $ev.Effects = $(if ($t) { 'Copy' } else { 'None' }); $ev.Handled = $true
              if ($t) { $fWin.FindName('DropRepTextF').Text = $t }; Show-Visible $fWin.FindName('DropRepF') ([bool]$t) }
    $pg.Add_PreviewDragEnter($over); $pg.Add_PreviewDragOver($over)
    $pg.Add_PreviewDragLeave({ param($s, $ev) $p = $ev.GetPosition($s); if ($p.X -gt 1 -and $p.Y -gt 1 -and $p.X -lt $s.ActualWidth - 1 -and $p.Y -lt $s.ActualHeight - 1) { return }; Show-Visible $fWin.FindName('DropRepF') $false })
    $pg.Add_PreviewDrop({
        param($s, $ev)
        Show-Visible $fWin.FindName('DropRepF') $false
        $files = Get-ODropFiles $ev; if ($state.LoaderHold -or -not (Get-FRepDropText $files)) { return }
        $ev.Handled = $true; $state.FRepDropPend = @($files)
        Invoke-Later $fWin { $p = $state.FRepDropPend; $state.FRepDropPend = $null; if ($p) { Show-FRepImport $p } }      # Explorer ne ceka prozor
    })
}

# ---------- 4.6.0: brisanje oblika ispisa i vracanje obrisanog iz rezervne kopije ----------
# Brise se samo ono sto Pantheon dozvoljava: anCanDelete = 1, nije podrazumijevani, nije u Pantheonovom meniju izvjestaja i nema
# drugih referenci (tPA_SysRef, strani kljucevi). Prije brisanja ide rezervna kopija (DataSet XML: red oblika, veze sa vrstama,
# prava korisnika i grupa) - Uvezi oblike je prepoznaje i vraca cijeli oblik. Bez transakcije: korak po korak.
$FRepBackupRoot = 'CerITObrisaniOblik'
$FRepTabs = @('tPA_Reports', 'tPA_ReportDocType', 'tPA_ReportsUserSecurity', 'tPA_ReportsUserGroupSecurity')
# provjera oznacenih sifara: @{ Plan = @( @{ Code; Name; QId; Ok; Why; Links; Users; Groups; Prints; Last } ); Missing; Err }
function Get-FRepDeletePlan($conn, $codes) {
    $res = @{ Plan = (New-Object System.Collections.ArrayList); Missing = @(); Err = ''; LogOk = $true }
    Invoke-OSql $conn $sqlFirmaRepDelCheck @{ '@k' = (New-OXmlParam $codes) } 'table' 180
    $ds = $state.ORes
    $refs = @{}; $chkErr = @()
    foreach ($r in $ds.Tables[1].Rows) {
        $k = ([string]$r['Sifra']).Trim()
        if ($k -eq '???') { $chkErr += [string]$r['Izvor']; continue }
        if (-not $refs.ContainsKey($k)) { $refs[$k] = New-Object System.Collections.ArrayList }
        [void]$refs[$k].Add("$([string]$r['Izvor']) ($([int]$r['Broj']))")
    }
    $logs = @{}
    try {
        Invoke-OSql $conn $sqlFirmaRepDelLog @{ '@k' = (New-OXmlParam $codes) } 'table' 25
        foreach ($r in $state.ORes.Tables[0].Rows) { $logs[([string]$r['Sifra']).Trim()] = @{ N = [int]$r['Stampi']; Last = $r['Zadnja'] } }
    } catch { $res.LogOk = $false }
    $seen = @{}
    foreach ($r in $ds.Tables[0].Rows) {
        $code = ([string]$r['Sifra']).Trim(); $seen[$code] = $true
        $why = New-Object System.Collections.ArrayList
        $prot = ([int]$r['MozeBrisanje'] -ne 1)                                 # 4.7.0: zasticen - brise se samo uz posebnu potvrdu
        if ([int]$r['Podrazumijevani'] -eq 1) { [void]$why.Add('podrazumijevani oblik') }
        if ([int]$r['Meni'] -gt 0) { [void]$why.Add("u Pantheonovom meniju izvještaja ($([int]$r['Meni']))") }
        if ($refs.ContainsKey($code)) { [void]$why.Add('koriste ga: ' + ($refs[$code] -join ', ')) }
        if ($chkErr.Count) { [void]$why.Add('provjera veza nije uspjela: ' + ($chkErr | Select-Object -First 2) -join '; ') }
        $lg = $(if ($logs.ContainsKey($code)) { $logs[$code] } else { $null })
        [void]$res.Plan.Add(@{ Code = $code; Name = ([string]$r['Naziv']).Trim(); QId = [int]$r['QId']; Ok = ($why.Count -eq 0); Why = @($why); Prot = $prot
                               Links = [int]$r['VezaVrsta']; Users = [int]$r['PravaKorisnika']; Groups = [int]$r['PravaGrupa']
                               Prints = $(if ($null -ne $lg) { $lg.N } elseif ($res.LogOk) { 0 } else { -1 }); Last = $(if ($null -ne $lg) { $lg.Last } else { $null }) })
    }
    $res.Missing = @($codes | Where-Object { -not $seen.ContainsKey($_) })
    return $res
}
# opis oblika u potvrdi: veze, prava, stampa
function Format-FRepDelLine($x) {
    $bits = @("vrste $($x.Links)", "prava $($x.Users) korisnika / $($x.Groups) grupa")
    if ($x.Prints -gt 0) { $bits += "štampan $($x.Prints.ToString('N0')) puta$(if ($x.Last -is [datetime]) { ', zadnji ' + $x.Last.ToString('dd.MM.yyyy') })" }
    elseif ($x.Prints -eq 0) { $bits += 'nije štampan' }
    return "$($x.Code)  $($x.Name)  ·  $($bits -join ' · ')"
}
# rezervna kopija prije brisanja: DataSet (4 tabele, sa semom - tipovi i bajtovi ostaju) u Rezervne kopije; provjera citanjem nazad
function Save-FRepDeleteBackup($conn, $x) {
    Invoke-OSql $conn $sqlFirmaRepBackup @{ '@k' = (New-OVarchar $x.Code 3) } 'table' 300
    $ds = $state.ORes
    if ($null -eq $ds -or $ds.Tables.Count -lt 4) { throw 'rezervna kopija nije pročitana iz baze' }
    for ($i = 0; $i -lt 4; $i++) { $ds.Tables[$i].TableName = $FRepTabs[$i] }
    if ($ds.Tables[0].Rows.Count -ne 1) { throw "oblik $($x.Code) nije pronađen" }
    $ds.DataSetName = $FRepBackupRoot
    $ds.ExtendedProperties['Sifra'] = $x.Code; $ds.ExtendedProperties['Naziv'] = $x.Name
    $ds.ExtendedProperties['Obrisan'] = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss'); $ds.ExtendedProperties['CerIT'] = $AppVersion
    $dir = Join-Path $cfgDir 'Rezervne kopije'
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $nm = (($x.Name -replace '[\\/:\*\?"<>\|]+', ' ' -replace '\s+', '_').Trim('_', '.'))
    if ($nm.Length -gt 60) { $nm = $nm.Substring(0, 60) }
    $p = Join-Path $dir ("{0}_obrisan_oblik_{1}{2}.xml" -f (Get-Date -Format 'yyyyMMdd_HHmmss'), $x.Code, $(if ($nm) { '_' + $nm } else { '' }))
    $ds.WriteXml($p, [System.Data.XmlWriteMode]::WriteSchema)
    $chk = New-Object System.Data.DataSet
    [void]$chk.ReadXml($p, [System.Data.XmlReadMode]::ReadSchema)
    $a = Get-ByteArray $ds.Tables[0].Rows[0]['acReportData']; $b = Get-ByteArray $chk.Tables['tPA_Reports'].Rows[0]['acReportData']
    $la = $(if ($a) { $a.Length } else { 0 }); $lb = $(if ($b) { $b.Length } else { 0 })
    if ($chk.Tables['tPA_Reports'].Rows.Count -ne 1 -or $la -ne $lb -or $chk.Tables['tPA_ReportsUserSecurity'].Rows.Count -ne $ds.Tables[2].Rows.Count) { throw 'rezervna kopija se ne čita nazad ispravno' }
    return @{ Path = $p; Ds = $ds }
}
# kolone tabela oblika (za upis iz kopije): @{ tabela = @( @{ C; I; K; D; Typ } ) }
function Get-FRepColMeta($conn) {
    Invoke-OSql $conn ("SET NOCOUNT ON; SELECT OBJECT_NAME(c.object_id) AS T, c.name AS C, CAST(c.is_identity AS int) AS I, CAST(c.is_computed AS int) AS K, " +
                       "CAST(CASE WHEN c.default_object_id <> 0 THEN 1 ELSE 0 END AS int) AS D, TYPE_NAME(c.system_type_id) AS Typ FROM sys.columns c " +
                       "WHERE c.object_id IN (OBJECT_ID('dbo.tPA_Reports'), OBJECT_ID('dbo.tPA_ReportDocType'), OBJECT_ID('dbo.tPA_ReportsUserSecurity'), OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity')) " +
                       "ORDER BY c.object_id, c.column_id;") @{} 'table' 60
    $cols = @{}
    foreach ($row in $state.ORes.Tables[0].Rows) {
        $t = [string]$row['T']; if (-not $cols.ContainsKey($t)) { $cols[$t] = New-Object System.Collections.ArrayList }
        [void]$cols[$t].Add(@{ C = [string]$row['C']; I = [int]$row['I']; K = [int]$row['K']; D = [int]$row['D']; Typ = [string]$row['Typ'] })
    }
    return $cols
}
# SQL tip parametra za kolonu (char / text kao varchar(max): velicina -1 nije dozvoljena za char)
function Get-FRepSqlType([string]$typ) {
    $t = [System.Data.SqlDbType]; $s = 0
    $r = $(switch ($typ.ToLowerInvariant()) {
        'int' { $t::Int } 'bigint' { $t::BigInt } 'smallint' { $t::SmallInt } 'tinyint' { $t::TinyInt } 'bit' { $t::Bit }
        'datetime' { $t::DateTime } 'smalldatetime' { $t::SmallDateTime } 'datetime2' { $t::DateTime2 } 'date' { $t::Date } 'time' { $t::Time }
        'decimal' { $t::Decimal } 'numeric' { $t::Decimal } 'money' { $t::Money } 'smallmoney' { $t::SmallMoney } 'float' { $t::Float } 'real' { $t::Real }
        'uniqueidentifier' { $t::UniqueIdentifier }
        { $_ -in @('varbinary', 'binary', 'image') } { $s = -1; $t::VarBinary }
        { $_ -in @('nvarchar', 'nchar', 'ntext', 'sysname') } { $s = -1; $t::NVarChar }
        default { $s = -1; $t::VarChar }
    })
    return @{ T = $r; S = $s }
}
# redovi iz kopije u tabelu: kolone = presjek kopije i tabele (bez identity / izracunatih), $over = @{ kolona = vrijednost ili @{ Sql = izraz } },
# $keys = kolone za NOT EXISTS (dupli red se preskace). Po 40 redova u jednom upitu. Vraca broj upisanih.
function Add-FRepRows($conn, [string]$tbl, $dt, $meta, $over, $keys) {
    if ($null -eq $dt -or $dt.Rows.Count -eq 0 -or -not $meta.ContainsKey($tbl)) { return 0 }
    $cols = @($meta[$tbl] | Where-Object { $_.I -ne 1 -and $_.K -ne 1 -and $_.Typ -ne 'timestamp' -and ($dt.Columns.Contains($_.C) -or $over.ContainsKey($_.C)) -and
                                           -not ($_.C -eq 'anQId' -and $_.D -eq 1 -and -not $over.ContainsKey('anQId')) })
    if ($cols.Count -eq 0) { return 0 }
    $q = { param([string]$c) '[' + $c.Replace(']', ']]') + ']' }
    $total = 0
    for ($i = 0; $i -lt $dt.Rows.Count; $i += 40) {
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('SET NOCOUNT ON; DECLARE @n int = 0; ')
        $prm = @{}
        for ($j = $i; $j -lt [Math]::Min($dt.Rows.Count, $i + 40); $j++) {
            $row = $dt.Rows[$j]; $vals = @{}
            for ($ci = 0; $ci -lt $cols.Count; $ci++) {
                $c = $cols[$ci]
                $ov = $(if ($over.ContainsKey($c.C)) { $over[$c.C] } else { $null })
                if ($ov -is [hashtable] -and $ov.ContainsKey('Sql')) { $vals[$c.C] = '(' + $ov.Sql + ')'; continue }
                $pn = "@p$($j)_$ci"; $st = Get-FRepSqlType $c.Typ
                $v = $null
                if ($over.ContainsKey($c.C)) { $v = $ov } elseif (-not ($row[$c.C] -is [DBNull])) { $v = $row[$c.C] }
                $prm[$pn] = @{ Type = $st.T; Size = $st.S; Value = $v }
                $vals[$c.C] = $pn
            }
            $names = @($cols | ForEach-Object { & $q $_.C }) -join ', '
            $sel = @($cols | ForEach-Object { $vals[$_.C] }) -join ', '
            $ne = @($keys | Where-Object { $vals.ContainsKey($_) } | ForEach-Object { "z.$(& $q $_) = $($vals[$_])" }) -join ' AND '
            [void]$sb.Append("INSERT INTO dbo.$tbl ($names) SELECT $sel")
            if ($ne) { [void]$sb.Append(" WHERE NOT EXISTS (SELECT 1 FROM dbo.$tbl z WHERE $ne)") }
            [void]$sb.Append('; SET @n = @n + @@ROWCOUNT; ')
        }
        [void]$sb.Append('SELECT @n;')
        Invoke-OSql $conn $sb.ToString() $prm 'scalar' 300
        $total += [int]$state.ORes
    }
    return $total
}
# veze i prava nazad iz kopije (kad red oblika nije obrisan, ili pri vracanju): vraca tekst greske ili ''
function Restore-FRepLinks($conn, $ds, $meta, [string]$code, [int]$qid) {
    $errs = @()
    try { [void](Add-FRepRows $conn 'tPA_ReportDocType' $ds.Tables['tPA_ReportDocType'] $meta @{ acReport = $code } @('acReport', 'acDocType')) } catch { $errs += 'vrste: ' + (Format-KSqlError $_.Exception.Message) }
    $ou = @{ anReportId = $qid }
    if (@($meta['tPA_ReportsUserSecurity'] | Where-Object { $_.C -eq 'acReportRLS' }).Count) { $ou['acReportRLS'] = $code }
    try { [void](Add-FRepRows $conn 'tPA_ReportsUserSecurity' $ds.Tables['tPA_ReportsUserSecurity'] $meta $ou @('anUserId', 'anReportId')) } catch { $errs += 'prava korisnika: ' + (Format-KSqlError $_.Exception.Message) }
    try { [void](Add-FRepRows $conn 'tPA_ReportsUserGroupSecurity' $ds.Tables['tPA_ReportsUserGroupSecurity'] $meta @{ anReportId = $qid } @('anUserGroupId', 'anReportId')) } catch { $errs += 'prava grupa: ' + (Format-KSqlError $_.Exception.Message) }
    return ($errs -join '; ')
}
# Kompanija - Oblici ispisa - Obrisi: oznaceni (ili izabrani) oblici
function Remove-FRepSelected {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.RepTable -or $null -eq $f.Conn) { Set-Msg $fStatus 'Prvo pretraži oblike ispisa.' 'err'; return }
    $rows = (Get-OChecked $fGridRep).ToArray()
    if ($rows.Count -eq 0 -and $fGridRep.SelectedItem -is [System.Data.DataRowView]) { $rows = @($fGridRep.SelectedItem.Row) }
    if ($rows.Count -eq 0) { Set-Msg $fStatus 'Označi oblike za brisanje (kvačica) ili izaberi red.' 'err'; return }
    if ($rows.Count -gt 200) { Set-Msg $fStatus "Označeno je $($rows.Count) oblika - odjednom se briše najviše 200." 'err'; return }
    $codes = @($rows | ForEach-Object { ([string]$_['Sifra']).Trim() })
    try { $chk = Get-FRepDeletePlan $f.Conn $codes } catch { Set-Msg $fStatus ('Provjera prije brisanja nije uspjela: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return }
    $go = @($chk.Plan | Where-Object { $_.Ok -and -not $_.Prot }); $prot = @($chk.Plan | Where-Object { $_.Ok -and $_.Prot }); $no = @($chk.Plan | Where-Object { -not $_.Ok })
    $skip = @($no | ForEach-Object { "$($_.Code) $($_.Name): $(@($_.Why) + @($(if ($_.Prot) { 'zaštićen (anCanDelete = 0)' })) -join '; ')" }) + @($chk.Missing | ForEach-Object { "${_}: više ne postoji u Pantheonu" })
    if ($go.Count + $prot.Count -eq 0) {
        Show-CerInfo $fWin 'Oblici ispisa - brisanje' ("Nijedan od označenih oblika se ne može obrisati:`r`n`r`n" + (Format-OList $skip 20)) $true
        Set-Msg $fStatus 'Ništa nije obrisano.' 'muted'; return
    }
    $body = $(if ($go.Count) { "Obrisati $($go.Count) oblika ispisa iz Pantheona $(Get-OWhere $f.Conn)?`r`n`r`n" + (Format-OList @($go | ForEach-Object { Format-FRepDelLine $_ }) 20) }
              else { "Označeni oblici su zaštićeni (Pantheon ih ne dozvoljava brisati, anCanDelete = 0) - $(Get-OWhere $f.Conn)." }) +
            $(if ($prot.Count) { "`r`n`r`nZaštićeni oblici (anCanDelete = 0) - brišu se samo ako označiš kvačicu ispod:`r`n" + (Format-OList @($prot | ForEach-Object { Format-FRepDelLine $_ }) 20) +
                                 "`r`nTo su obično Pantheonovi originalni oblici: nadogradnja Pantheona ih može ponovo dodati, a vrste dokumenata koje ih koriste ostaju bez njih." } else { '' }) +
            "`r`n`r`nBrišu se red oblika, veze sa vrstama dokumenata i prava korisnika i grupa. Dnevnik štampe ostaje." +
            "`r`nPrije brisanja se pravi rezervna kopija u Rezervne kopije; oblik se vraća dugmetom Uvezi oblike." +
            $(if (-not $chk.LogOk) { "`r`nBroj štampi nije provjeren (dnevnik štampe se čita predugo)." } else { '' }) +
            $(if ($skip.Count) { "`r`n`r`nNe briše se:`r`n" + (Format-OList $skip 10) } else { '' })
    if ($prot.Count) {
        $ans = Show-ConfirmCheck $fWin 'Oblici ispisa - brisanje' $body 'Obriši' $true "Obriši i zaštićene oblike ($($prot.Count))" $false
        if (-not $ans.Ok) { return }
        if ($ans.Checked) { $go = @($go) + @($prot) }
        if ($go.Count -eq 0) { Set-Msg $fStatus 'Ništa nije obrisano - zaštićeni oblici se brišu samo uz kvačicu u potvrdi.' 'muted'; return }
    } elseif (-not (Show-Confirm $fWin 'Oblici ispisa - brisanje' $body "Obriši ($($go.Count))" $true)) { return }
    $meta = $null
    $ok = 0; $err = New-Object System.Collections.ArrayList; $bkDir = ''
    foreach ($x in $go) {
        $bk = $null
        try { $bk = Save-FRepDeleteBackup $f.Conn $x; $bkDir = Split-Path -Parent $bk.Path }
        catch { [void]$err.Add("$($x.Code): rezervna kopija nije napravljena ($($_.Exception.Message)) - nije obrisano"); continue }
        $r = $null
        try { Invoke-OSql $f.Conn $sqlFirmaRepDelete @{ '@k' = (New-OVarchar $x.Code 3); '@f' = @{ Type = [System.Data.SqlDbType]::Bit; Size = 0; Value = [bool]$x.Prot } } 'table' 180; $r = $state.ORes.Tables[0].Rows[0] }
        catch { $r = $null; $e1 = Format-KSqlError $_.Exception.Message }
        if ($null -ne $r -and [int]$r['Oblik'] -eq -1) { [void]$err.Add("$($x.Code): u međuvremenu promijenjen (više nije dozvoljeno brisanje) - nije obrisano"); continue }
        if ($null -eq $r -or [int]$r['Oblik'] -ne 1) {
            # red oblika nije obrisan: veze i prava nazad iz kopije
            if ($null -eq $meta) { try { $meta = Get-FRepColMeta $f.Conn } catch { $meta = @{} } }
            $re = Restore-FRepLinks $f.Conn $bk.Ds $meta $x.Code $x.QId
            [void]$err.Add("$($x.Code): oblik nije obrisan$(if ($null -eq $r) { " ($e1)" })" + $(if ($re) { "; veze i prava se nisu mogli vratiti ($re) - vrati ih iz $($bk.Path)" } else { '; veze i prava su vraćeni' }))
            continue
        }
        Write-AuditLog "KOMPANIJA [$($f.Conn.Server) / $($f.Conn.Database)]  oblik ispisa $($x.Code) ($($x.Name)) OBRISAN$(if ($x.Prot) { ' (zasticen, anCanDelete = 0 - posebno potvrdjeno)' }): veze $($r['Veze']), prava korisnika $($r['Korisnici']), grupa $($r['Grupe']); rezervna kopija $($bk.Path)"
        if ($state.FrThumbs) { foreach ($k in @($state.FrThumbs.Keys | Where-Object { $_ -like "$($x.Code)|*" })) { $state.FrThumbs.Remove($k) } }
        $ok++
    }
    Update-FRepList
    $msg = "Obrisano iz Pantheona: $ok od $($go.Count) oblika. Rezervne kopije: $bkDir (vraćanje: Uvezi oblike)."
    if ($err.Count) { Set-Msg $fStatus ($msg + ' Problemi: ' + ($err -join '; ')) 'err'; return }
    Set-Msg $fStatus $msg 'ok'
}
# 4.7.0: novi naziv oblika ispisa (tPA_Reports.acName, do 100 znakova) - kod, vrste dokumenata i prava ostaju. Vraca novi naziv ili $null
function Rename-FRep($conn, [string]$code, [string]$name, $canEdit, $owner, $status) {
    $body = "Novi naziv oblika $code u Pantheonu $(Get-OWhere $conn). Mijenja se samo naziv - kod oblika, vrste dokumenata i prava ostaju." +
            $(if ([string]$canEdit -eq '0') { "`r`n`r`nOvo je zaštićen oblik (anCanEdit = 0): nadogradnja Pantheona može vratiti stari naziv." } else { '' })
    $ans = Show-CerPrompt $owner 'Oblik ispisa - preimenovanje' $body 'Naziv' $name 100 'Preimenuj'
    if (-not $ans.Ok) { return $null }
    $nw = ($ans.Text -replace '\s+', ' ').Trim()
    if (-not $nw) { Set-Msg $status 'Naziv ne može biti prazan - ništa nije promijenjeno.' 'err'; return $null }
    if ($nw -ceq $name.Trim()) { Set-Msg $status 'Naziv je isti - ništa nije promijenjeno.' 'muted' -NoToast; return $null }
    try {
        Invoke-OSql $conn ('SET NOCOUNT ON; DECLARE @uid int = ' + $CerUidSql + '; UPDATE dbo.tPA_Reports SET acName = @n, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg) WHERE acReport = @k; SELECT @@ROWCOUNT;') @{
            '@k' = (New-OVarchar $code 3); '@n' = (New-OVarchar $nw 100) } 'scalar' 60
    } catch { Set-Msg $status ('Naziv nije promijenjen: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return $null }
    if ([int]$state.ORes -ne 1) { Set-Msg $status "Oblik $code nije pronađen u Pantheonu - naziv nije promijenjen." 'err'; return $null }
    Write-AuditLog "KOMPANIJA [$($conn.Server) / $($conn.Database)]  oblik ispisa $code PREIMENOVAN: '$($name.Trim())' -> '$nw'"
    Set-Msg $status "Oblik $code je preimenovan: $nw" 'ok'
    return $nw
}
# Kompanija - Oblici ispisa - Preimenuj: izabrani red
function Rename-FRepSelected {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Conn -or $fGridRep.SelectedItem -isnot [System.Data.DataRowView]) { Set-Msg $fStatus 'Izaberi oblik u spisku.' 'err'; return }
    $row = $fGridRep.SelectedItem.Row
    $code = ([string]$row['Sifra']).Trim()
    $ce = $null
    try { Invoke-OSql $f.Conn 'SET NOCOUNT ON; SELECT CAST(anCanEdit AS int) FROM dbo.tPA_Reports WHERE acReport = @k;' @{ '@k' = (New-OVarchar $code 3) } 'scalar' 30; $ce = $state.ORes } catch { $ce = $null }
    $nw = Rename-FRep $f.Conn $code ([string]$row['Naziv']) $ce $fWin $fStatus
    if ($null -eq $nw) { return }
    try { $row['Naziv'] = $nw } catch { Update-FRepList }
}
# vracanje obrisanog oblika iz kopije: red (nova sifra ako je stara zauzeta), veze i prava. Vraca @{ Ok; Err; Code; QId; Warn }
function Restore-FRepDeleted($conn, $ds, [string]$code) {
    $res = @{ Ok = $false; Err = ''; Code = $code; QId = $null; Warn = '' }
    $meta = Get-FRepColMeta $conn
    if (-not $meta.ContainsKey('tPA_Reports')) { $res.Err = 'Tabela tPA_Reports nije pronađena.'; return $res }
    $tr = $ds.Tables['tPA_Reports']
    $oq = $(if ($tr.Columns.Contains('anQId') -and -not ($tr.Rows[0]['anQId'] -is [DBNull])) { [int]$tr.Rows[0]['anQId'] } else { 0 })
    $over = @{ acReport = $code }
    $qm = @($meta['tPA_Reports'] | Where-Object { $_.C -eq 'anQId' })
    if ($qm.Count -and $qm[0].I -ne 1 -and $qm[0].D -ne 1) {                   # anQId bez identity / podrazumijevane: stari ako je slobodan
        $over['anQId'] = @{ Sql = "CASE WHEN EXISTS (SELECT 1 FROM dbo.tPA_Reports x WHERE x.anQId = $oq) THEN (SELECT ISNULL(MAX(x.anQId), 0) + 1 FROM dbo.tPA_Reports x) ELSE $oq END" }
    }
    try {
        $n = Add-FRepRows $conn 'tPA_Reports' $tr $meta $over @('acReport')
        if ($n -ne 1) { $res.Err = "Oblik $code već postoji - nije vraćen."; return $res }
        Invoke-OSql $conn 'SET NOCOUNT ON; SELECT anQId FROM dbo.tPA_Reports WHERE acReport = @k;' @{ '@k' = (New-OVarchar $code 3) } 'scalar' 60
        $res.QId = [int]$state.ORes
    } catch { $res.Err = Format-KSqlError $_.Exception.Message; return $res }
    $res.Ok = $true
    $res.Warn = Restore-FRepLinks $conn $ds $meta $code $res.QId
    return $res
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
    @{ Path = 'Sifra';        Head = 'Šifra';          W = 0.45; Px = 84; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Naziv';        Head = 'Naziv';          W = 2.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Forma';        Head = 'Forma';          W = 1.1;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Vrste';        Head = 'Vrste dok.';     W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Aktivan';      Head = 'Aktivan';        W = 0.35; Px = 92; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'KB';           Head = 'KB';             W = 0.45; Px = 78; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N1' },
    @{ Path = 'Izmijenjen';   Head = 'Izmijenjen';     W = 0.75; Px = 124; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Stampa';       Head = 'Štampa';         W = 0.5; Px = 96;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },      # 4.8.2: ocjena za stampu 0-100 (Analiziraj)
    @{ Path = 'Format';       Head = 'Format';         W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'LogoKomp';     Head = 'Logo komp.';     W = 0.55; Px = 122; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Prilagodjeni'; Head = 'Prilag. logo';   W = 0.6; Px = 126;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Tekstovi';     Head = 'Tekstovi';       W = 0.55; Px = 104; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Slike';        Head = 'Ugrađene slike'; W = 0.65; Px = 138; Cell = 'CellCenter'; Hdr = 'HdrCenter' })) {
    $col = New-TextColumn $c $fWin
    if ($c.Px) { $col.Width = New-Object System.Windows.Controls.DataGridLength($c.Px); $col.MinWidth = 60 }     # 4.9.0: kratke kolone imaju stalnu sirinu (zaglavlje se ne sijece)
    elseif ($c.Path -eq 'Vrste') { $col.MinWidth = 116 } elseif ($c.Path -eq 'Naziv') { $col.MinWidth = 170 } else { $col.MinWidth = 100 }
    [void]$fGridRep.Columns.Add($col)
}
# 4.9.0: izbor kolona (dugme Kolone i desni klik na zaglavlje, pamti se), ikonice dugmadi, prevlacenje fajlova
[void](Enable-CerColumnChooser $fWin $fGridRep 'ObliciIspisa' $fWin.FindName('BtnRepColsF') @{ Vrste = 'Vrste dokumenata'; Aktivan = 'Aktivan'; KB = 'Veličina (KB)'; Stampa = 'Ocjena za štampu (poslije Analiziraj)'
    Format = 'Format zapisa (poslije Analiziraj)'; LogoKomp = 'Logo kompanije (poslije Analiziraj)'; Prilagodjeni = 'Prilagođeni logo (poslije Analiziraj)'; Tekstovi = 'Tekstovi zaglavlja (poslije Analiziraj)'; Slike = 'Ugrađene slike (poslije Analiziraj)' } @('Aktivan', 'Format', 'LogoKomp', 'Prilagodjeni', 'Tekstovi', 'Slike'))
foreach ($x in @(@('BtnRepImportF', 'import', 'Uvezi oblike'), @('BtnRepExportF', 'export', 'Izvezi'), @('BtnRepAnalyzeF', 'chart', 'Analiziraj'), @('BtnRepColsF', 'columns', 'Kolone'), @('BtnRepDeleteF', 'trash-2', 'Obriši'),
                 @('BtnRepPrevEditF', 'square-pen', 'Otvori i uredi'), @('BtnRepRenameF', 'pencil', 'Preimenuj'))) { Set-CerBtnIcon $fWin.FindName($x[0]) $x[1] $x[2] }
Initialize-FRepDrop
$fGridRep.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $fGridRep $e) { Update-FRepCount } })
$fRepMaster.Add_Click({ Set-OChecked $fGridRep ((Get-OCheckedCount $fGridRep) -ne (Get-ORowCount $fGridRep)); Update-FRepCount })
Add-OClearButton $fWin.FindName('TxtRepSearchF')
$fWin.FindName('TxtRepSearchF').Add_TextChanged({ Show-Visible $fWin.FindName('TxtRepSearchPhF') (-not $fWin.FindName('TxtRepSearchF').Text) })   # 4.8.2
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
[System.Windows.DataObject]::AddPastingHandler($fWin.FindName('TxtRepSearchF'), [System.Windows.DataObjectPastingEventHandler]{ param($s, $e) Invoke-FRepPaste $s $e })   # 4.8.2
$fWin.FindName('BtnRepAnalyzeF').Add_Click({ Invoke-FRepAnalyze })
$fWin.FindName('BtnRepDeleteF').Add_Click({ Remove-FRepSelected })               # 4.6.0
$fWin.FindName('BtnRepRenameF').Add_Click({ Rename-FRepSelected })               # 4.7.0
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

# =====================================================================
#  4.4.0: OBLICI ISPISA - pregled FastReport oblika (TfrxReport XML iz tPA_Reports.acReportData), nacrti (fontovi, boje,
#  linije i pozadine; polja i polozaji ostaju) i uredjivac koda sa pregledom uzivo. Pregled je dizajn: trake redom kao pri
#  ispisu, traka sa podacima ponovljena nekoliko puta, polja kao <naziv> (podatke puni Pantheon pri stampi).
#  Tekst oblika: UTF-8 kad su svi bajtovi ispravan UTF-8, inace bajt po bajt (ISO-8859-1), pa se pri upisu ne mijenja nijedan
#  bajt osim izmijenjenih. Nacrt mijenja samo atribute (Font.*, Color, Frame.*) u postojecim oznakama - bez prepisivanja XML-a.
# =====================================================================
$FrDataBands = @('TfrxMasterData', 'TfrxDetailData', 'TfrxSubdetailData', 'TfrxDataBand4', 'TfrxDataBand5', 'TfrxDataBand6')
$FrBandTypes = @('TfrxReportTitle', 'TfrxReportSummary', 'TfrxPageHeader', 'TfrxPageFooter', 'TfrxColumnHeader', 'TfrxColumnFooter', 'TfrxHeader',
                 'TfrxFooter', 'TfrxGroupHeader', 'TfrxGroupFooter', 'TfrxChild', 'TfrxOverlay', 'TfrxNullBand') + $FrDataBands
$FrMemoTypes = @('TfrxMemoView', 'TfrxSysMemoView', 'TfrxDMPMemoView', 'TfrxDMPCommand')
$FrSysColors = @{ 0 = '#C8C8C8'; 1 = '#000000'; 2 = '#99B4D1'; 3 = '#BFCDDB'; 4 = '#F0F0F0'; 5 = '#FFFFFF'; 6 = '#646464'; 7 = '#000000'; 8 = '#000000'; 9 = '#000000'
                  10 = '#B4B4B4'; 11 = '#F4F7FC'; 12 = '#ABABAB'; 13 = '#0078D7'; 14 = '#FFFFFF'; 15 = '#F0F0F0'; 16 = '#A0A0A0'; 17 = '#6D6D6D'; 18 = '#000000'
                  19 = '#000000'; 20 = '#FFFFFF'; 21 = '#696969'; 22 = '#E3E3E3'; 23 = '#000000'; 24 = '#FFFFE1' }
$FrNamedColors = @{ clBlack = '#000000'; clWhite = '#FFFFFF'; clRed = '#FF0000'; clGreen = '#008000'; clBlue = '#0000FF'; clNavy = '#000080'; clGray = '#808080'
                    clSilver = '#C0C0C0'; clMaroon = '#800000'; clOlive = '#808000'; clPurple = '#800080'; clTeal = '#008080'; clLime = '#00FF00'; clYellow = '#FFFF00'
                    clAqua = '#00FFFF'; clFuchsia = '#FF00FF'; clWindowText = '#000000'; clWindow = '#FFFFFF'; clBtnFace = '#F0F0F0' }
$FrInv = [System.Globalization.CultureInfo]::InvariantCulture

# ---------- tekst oblika ----------
function ConvertFrom-FrBytes([byte[]]$b) {
    $bom = ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
    $off = $(if ($bom) { 3 } else { 0 })
    try { return @{ Text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($b, $off, $b.Length - $off); Mode = 'UTF8'; Bom = $bom } }
    catch { return @{ Text = [System.Text.Encoding]::GetEncoding(28591).GetString($b); Mode = 'LATIN1'; Bom = $false } }
}
# nazad u bajtove istim kodiranjem; $null = u LATIN1 nacinu je upisan znak koji ne postoji bajt po bajt
function ConvertTo-FrBytes([string]$t, $enc) {
    if ($enc.Mode -eq 'LATIN1') {
        foreach ($ch in $t.ToCharArray()) { if ([int]$ch -gt 255) { return $null } }
        return , [System.Text.Encoding]::GetEncoding(28591).GetBytes($t)      # zarez: niz bajtova ostaje byte[] (ne Object[])
    }
    $u = (New-Object System.Text.UTF8Encoding($false)).GetBytes($t)
    if (-not $enc.Bom) { return , $u }
    $o = New-Object byte[] ($u.Length + 3)
    $o[0] = 0xEF; $o[1] = 0xBB; $o[2] = 0xBF
    [Array]::Copy($u, 0, $o, 3, $u.Length)
    return , $o
}
function ConvertFrom-FrAttrText([string]$v, [bool]$utf8, [string]$mode) {
    $hi = $false
    foreach ($ch in $v.ToCharArray()) { if ([int]$ch -gt 255) { return $v }; if ([int]$ch -ge 128) { $hi = $true } }
    if (-not $hi) { return $v }
    if (-not $utf8 -and $mode -ne 'LATIN1') { return $v }
    $bytes = [System.Text.Encoding]::GetEncoding(28591).GetBytes($v)
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) } catch { }
    try { return [System.Text.Encoding]::GetEncoding(1250).GetString($bytes) } catch { return $v }
}

# ---------- citanje ----------
function Get-FrNum($el, [string]$n, [double]$def = 0) {
    $v = 0.0
    if ($null -eq $el) { return $def }
    # 4.8.2: oblik sacuvan na racunaru sa zarezom kao decimalnim znakom ima Left="430,007" - do sada se citao kao 0 (pregled i analiza)
    if ([double]::TryParse($el.GetAttribute($n).Replace(',', '.'), [System.Globalization.NumberStyles]::Float, $FrInv, [ref]$v)) { return $v }
    return $def
}
function ConvertFrom-FrColor([string]$v, [string]$def = '') {
    $v = $v.Trim()
    if (-not $v) { return $def }
    $n = 0L
    if (-not [long]::TryParse($v, [ref]$n)) {
        if ($v -eq 'clNone' -or $v -eq 'clDefault') { return '' }
        if ($FrNamedColors.ContainsKey($v)) { return $FrNamedColors[$v] }
        if ($v -match '^\$([0-9A-Fa-f]{1,8})$') { $n = [Convert]::ToInt64($Matches[1], 16) } else { return $def }
    }
    if ($n -eq 536870911 -or $n -eq 536870912) { return '' }                       # clNone, clDefault
    if ($n -lt 0 -or $n -ge 0x80000000L) {
        $i = [int]($n -band 0xFF)
        return $(if ($FrSysColors.ContainsKey($i)) { $FrSysColors[$i] } else { '#000000' })
    }
    return ('#{0:X2}{1:X2}{2:X2}' -f ($n -band 0xFF), (($n -shr 8) -band 0xFF), (($n -shr 16) -band 0xFF))
}
function ConvertTo-FrColor([string]$hex) {
    if (-not $hex) { return '536870911' }
    $h = $hex.TrimStart('#')
    return [string]([Convert]::ToInt32($h.Substring(0, 2), 16) + ([Convert]::ToInt32($h.Substring(2, 2), 16) -shl 8) + ([Convert]::ToInt32($h.Substring(4, 2), 16) -shl 16))
}
function Get-FrFrameTyp([string]$v) {
    if (-not $v) { return 0 }
    $n = 0
    if ([int]::TryParse($v, [ref]$n)) { return $n }
    $t = 0
    if ($v -match 'ftLeft') { $t += 1 }; if ($v -match 'ftRight') { $t += 2 }; if ($v -match 'ftTop') { $t += 4 }; if ($v -match 'ftBottom') { $t += 8 }
    return $t
}
# font objekta; bez Font.* (ParentFont) - font trake / strane
function Get-FrFont($el) {
    $src = $el
    while ($null -ne $src -and $src -is [System.Xml.XmlElement] -and -not $src.HasAttribute('Font.Name') -and -not $src.HasAttribute('Font.Height')) { $src = $src.ParentNode }
    if ($null -eq $src -or $src -isnot [System.Xml.XmlElement]) { $src = $el }
    $name = $src.GetAttribute('Font.Name'); if (-not $name) { $name = 'Arial' }
    $h = Get-FrNum $src 'Font.Height' -13
    $size = $(if ($h -lt 0) { -$h * 72.0 / 96.0 } else { $h * 72.0 / 96.0 * 0.82 })
    if ($src.HasAttribute('Font.Size')) { $size = Get-FrNum $src 'Font.Size' $size }
    $st = $src.GetAttribute('Font.Style'); $n = 0; $b = $false; $i = $false
    if ([int]::TryParse($st, [ref]$n)) { $b = [bool]($n -band 1); $i = [bool]($n -band 2) } else { $b = ($st -match 'fsBold'); $i = ($st -match 'fsItalic') }
    $col = ConvertFrom-FrColor $src.GetAttribute('Font.Color') '#000000'; if (-not $col) { $col = '#000000' }
    return @{ Name = $name; Size = [Math]::Max(3.0, [Math]::Min(96.0, [Math]::Round($size, 2))); Bold = $b; Italic = $i; Color = $col }
}
function Get-FrText($el, [string]$mode) {
    foreach ($n in @('Memo.UTF8W', 'Memo.UTF8', 'Text', 'Memo.Text', 'Lines.Text')) {
        if ($el.HasAttribute($n)) { return (ConvertFrom-FrAttrText $el.GetAttribute($n) ($n -eq 'Memo.UTF8') $mode) }
    }
    $df = $el.GetAttribute('DataField')
    if ($df) { return "[$($el.GetAttribute('DataSetName')).""$df""]" }
    return ''
}
# slika iz Picture.PropData (heks: ime klase pa podaci): od potpisa PNG / JPEG / GIF / BMP / EMF / WMF
function Get-FrPicture([string]$hex) {
    if (-not $hex -or $hex.Length -lt 16) { return $null }
    $b = $null
    try { $b = [Convert]::FromHexString(($hex -replace '\s', '')) } catch { return $null }
    $lim = [Math]::Min($b.Length - 8, 300)
    for ($i = 0; $i -lt $lim; $i++) {
        $ok = (($b[$i] -eq 0x89 -and $b[$i + 1] -eq 0x50 -and $b[$i + 2] -eq 0x4E -and $b[$i + 3] -eq 0x47) -or
               ($b[$i] -eq 0xFF -and $b[$i + 1] -eq 0xD8 -and $b[$i + 2] -eq 0xFF) -or
               ($b[$i] -eq 0x47 -and $b[$i + 1] -eq 0x49 -and $b[$i + 2] -eq 0x46 -and $b[$i + 3] -eq 0x38) -or
               ($b[$i] -eq 0x42 -and $b[$i + 1] -eq 0x4D -and $i + 14 -lt $b.Length -and $b[$i + 6] -eq 0 -and $b[$i + 7] -eq 0) -or
               ($b[$i] -eq 0xD7 -and $b[$i + 1] -eq 0xCD -and $b[$i + 2] -eq 0xC6 -and $b[$i + 3] -eq 0x9A) -or
               ($b[$i] -eq 0x01 -and $b[$i + 1] -eq 0 -and $b[$i + 2] -eq 0 -and $b[$i + 3] -eq 0 -and $i + 44 -lt $b.Length -and $b[$i + 40] -eq 0x20 -and $b[$i + 41] -eq 0x45 -and $b[$i + 42] -eq 0x4D -and $b[$i + 43] -eq 0x46))
        if ($ok) { $o = New-Object byte[] ($b.Length - $i); [Array]::Copy($b, $i, $o, 0, $o.Length); return , $o }
    }
    return $null
}
# oblik -> @{ Ok; Err; Doc; Pages = @(@{ Name; W; H; ML; MR; MT; MB; Bands = @(@{ Type; Name; Top; Height; Left; Child; Visible; El; Objs }) }); Dmp; Version }
function Read-FrReport([string]$text, [string]$mode = 'UTF8') {
    $d = New-Object System.Xml.XmlDocument
    $d.PreserveWhitespace = $true; $d.XmlResolver = $null
    $set = New-Object System.Xml.XmlReaderSettings
    $set.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit; $set.XmlResolver = $null
    $rd = $null
    try {
        $rd = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($text)), $set)
        $d.Load($rd)
    } catch {
        $ln = ''; if ($_.Exception -is [System.Xml.XmlException]) { $ln = " (red $($_.Exception.LineNumber), znak $($_.Exception.LinePosition))" }
        $inner = $_.Exception; if ($inner -isnot [System.Xml.XmlException] -and $null -ne $inner.InnerException) { $inner = $inner.InnerException; if ($inner -is [System.Xml.XmlException]) { $ln = " (red $($inner.LineNumber), znak $($inner.LinePosition))" } }
        return @{ Ok = $false; Err = "XML nije ispravan$($ln): $($inner.Message)" }
    } finally { if ($null -ne $rd) { $rd.Dispose() } }
    $root = $d.DocumentElement
    if ($null -eq $root -or $root.get_Name() -ne 'TfrxReport') { return @{ Ok = $false; Err = "Nije FastReport oblik (korijen $(if ($root) { $root.get_Name() } else { '-' }), treba TfrxReport)." } }
    $pages = New-Object System.Collections.ArrayList
    $dmp = ($root.GetAttribute('DotMatrixReport') -eq 'True')
    foreach ($pg in @($root.ChildNodes)) {
        if ($pg -isnot [System.Xml.XmlElement]) { continue }
        if ($pg.get_Name() -eq 'TfrxDMPPage') { $dmp = $true }
        if ($pg.get_Name() -ne 'TfrxReportPage' -and $pg.get_Name() -ne 'TfrxDMPPage') { continue }
        $P = @{ Name = $pg.GetAttribute('Name'); W = (Get-FrNum $pg 'PaperWidth' 210); H = (Get-FrNum $pg 'PaperHeight' 297)
                ML = (Get-FrNum $pg 'LeftMargin' 10); MR = (Get-FrNum $pg 'RightMargin' 10); MT = (Get-FrNum $pg 'TopMargin' 10); MB = (Get-FrNum $pg 'BottomMargin' 10)
                Bands = (New-Object System.Collections.ArrayList); El = $pg }
        foreach ($bn in @($pg.ChildNodes)) {
            if ($bn -isnot [System.Xml.XmlElement] -or $FrBandTypes -notcontains $bn.get_Name()) { continue }
            $B = @{ Type = $bn.get_Name(); Name = $bn.GetAttribute('Name'); Top = (Get-FrNum $bn 'Top'); Height = (Get-FrNum $bn 'Height'); Left = (Get-FrNum $bn 'Left')
                    Child = $bn.GetAttribute('Child'); Visible = ($bn.GetAttribute('Visible') -ne 'False'); El = $bn; Objs = (New-Object System.Collections.ArrayList) }
            foreach ($on in @($bn.ChildNodes)) {
                if ($on -isnot [System.Xml.XmlElement] -or -not $on.get_Name().StartsWith('Tfrx')) { continue }
                $O = @{ Type = $on.get_Name(); Name = $on.GetAttribute('Name'); L = (Get-FrNum $on 'Left'); T = (Get-FrNum $on 'Top'); W = (Get-FrNum $on 'Width'); H = (Get-FrNum $on 'Height')
                        Visible = ($on.GetAttribute('Visible') -ne 'False'); El = $on
                        Fill = (ConvertFrom-FrColor $(if ($on.HasAttribute('Fill.BackColor')) { $on.GetAttribute('Fill.BackColor') } else { $on.GetAttribute('Color') }) '')
                        Typ = (Get-FrFrameTyp $on.GetAttribute('Frame.Typ')); FW = (Get-FrNum $on 'Frame.Width' 1); FC = (ConvertFrom-FrColor $on.GetAttribute('Frame.Color') '#000000') }
                if ($FrMemoTypes -contains $on.get_Name()) {
                    $O.Kind = 'MEMO'; $O.Text = (Get-FrText $on $mode); $O.Font = (Get-FrFont $on)
                    $O.HA = $on.GetAttribute('HAlign'); $O.VA = $on.GetAttribute('VAlign'); $O.Wrap = ($on.GetAttribute('WordWrap') -ne 'False')
                    $O.AutoW = ($on.GetAttribute('AutoWidth') -eq 'True')
                    $O.Rot = [int](Get-FrNum $on 'Rotation' 0)
                } elseif ($on.get_Name() -eq 'TfrxLineView') { $O.Kind = 'LINE'; if ($O.FC -eq '' -or -not $on.HasAttribute('Frame.Color')) { $c = ConvertFrom-FrColor $on.GetAttribute('Color') ''; $O.FC = $(if ($c) { $c } else { '#000000' }) } }
                elseif ($on.get_Name() -eq 'TfrxShapeView') { $O.Kind = 'SHAPE'; $O.Shape = $on.GetAttribute('Shape') }
                elseif ($on.get_Name() -eq 'TfrxPictureView') { $O.Kind = 'PIC'; $O.Pic = (Get-FrPicture $on.GetAttribute('Picture.PropData')); $O.Center = ($on.GetAttribute('Center') -eq 'True') }
                elseif ($on.get_Name() -like '*BarCode*') { $O.Kind = 'BAR' }
                else { $O.Kind = 'OTHER'; $O.Text = (Get-FrText $on $mode) }
                [void]$B.Objs.Add($O)
            }
            [void]$P.Bands.Add($B)
        }
        [void]$pages.Add($P)
    }
    if ($pages.Count -eq 0) { return @{ Ok = $false; Err = 'Oblik nema nijednu stranu za ispis (TfrxReportPage).' } }
    return @{ Ok = $true; Doc = $d; Pages = $pages; Dmp = $dmp; Version = $root.GetAttribute('Version'); Mode = $mode; Script = $root.GetAttribute('ScriptText.Text') }
}

# ---------- izrazi u tekstu: [tabela."polje"] -> <polje> ----------
function Get-FrExprLabel([string]$e) {
    $e = $e.Trim()
    if ($e -match '^(?i)(Date|Now)$') { return (Get-Date).ToString('dd.MM.yyyy') }
    if ($e -match '^(?i)Time$') { return (Get-Date).ToString('HH:mm') }
    if ($e -match '^(?i)Page#?$') { return '1' }
    if ($e -match '^(?i)TotalPages#?$') { return '1' }
    if ($e -match '^(?i)(Line|Line#|RecNo)$') { return [string]([int]$state.FrRow + 1) }
    $sq = Get-FrSqlField $e                                                     # 4.5.0: sqlexp('select acDescr from ...') -> <acDescr>
    if ($sq) { return "‹$($sq.Field)›" }
    $fs = [regex]::Matches($e, '"([^"]+)"')
    if ($fs.Count -gt 0) {
        $f = $fs[$fs.Count - 1].Groups[1].Value
        if ($e -match '^(?i)SUM\s*\(') { return "Σ ‹$f›" }
        if ($fs.Count -ge 2 -and $e -notmatch '^\w+\s*\(') {                 # 4.5.0: <a."x">/<a."y"> -> <x/y>
            $c = ([regex]::Replace($e, '<?[\w.]+\."([^"]+)">?', '$1')) -replace '\s+', ''
            if ($c.Length -le 28) { return "‹$c›" }
        }
        return "‹$f›"
    }
    $vs = [regex]::Matches($e, '<([^<>"]+)>')
    if ($vs.Count -gt 0) { return "‹$($vs[$vs.Count - 1].Groups[1].Value)›" }
    if ($e -match "^'(.*)'$") { return $Matches[1] }
    if ($e.Length -gt 28) { $e = $e.Substring(0, 27) + '…' }
    return "‹$e›"
}
# sqlexp('select [top n] polje from tabela ...') -> @{ Field; Table } ili $null
function Get-FrSqlField([string]$e) {
    $m = [regex]::Match($e, "(?is)sqlexp\s*\(\s*'\s*select\s+(?:top\s+\d+\s+)?(?:\w+\.)?\[?(\w+)\]?(?:\s+as\s+\w+)?\s+from\s+(?:\w+\.)*\[?(\w+)\]?")
    if (-not $m.Success) { return $null }
    return @{ Field = $m.Groups[1].Value; Table = $m.Groups[2].Value }
}
function Format-FrText([string]$t) {
    if (-not $t) { return '' }
    $t = $t.Replace("`r`n", "`n").Replace("`r", "`n")
    return [regex]::Replace($t, '\[([^\[\]]+)\]', [System.Text.RegularExpressions.MatchEvaluator] { param($m) Get-FrExprLabel $m.Groups[1].Value })
}

# ---------- crtanje (kroz Px* iz 23-PDF-i-stampa; $p.Rec = snimak za provjeru bez Windowsa) ----------
function New-FrCtx($g, [bool]$rec = $false) {
    $p = @{ G = $g; Rec = $rec; Fonts = @{}; Brushes = @{}; Pens = @{}; Imgs = (New-Object System.Collections.ArrayList) }
    if (-not $rec) {
        $mk = { param($al) $f = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic); $f.Alignment = $al
            $f.Trimming = 'EllipsisCharacter'; $f.FormatFlags = $f.FormatFlags -bor [System.Drawing.StringFormatFlags]::NoWrap; return $f }
        $p.FmtL = & $mk 'Near'; $p.FmtR = & $mk 'Far'; $p.FmtC = & $mk 'Center'
        $p.Fmt0 = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic)
        $p.Fmt0.FormatFlags = $p.Fmt0.FormatFlags -bor [System.Drawing.StringFormatFlags]::MeasureTrailingSpaces
    }
    return $p
}
function Clear-FrCtx($p) {
    if ($null -eq $p -or $p.Rec) { return }
    foreach ($k in @('Fonts', 'Brushes', 'Pens')) { foreach ($o in $p[$k].Values) { try { $o.Dispose() } catch { } } }
    foreach ($o in $p.Imgs) { try { $o.Dispose() } catch { } }
    foreach ($k in @('FmtL', 'FmtR', 'FmtC', 'Fmt0')) { if ($p[$k]) { try { $p[$k].Dispose() } catch { } } }
}
function Write-FrMemo($p, $o, [double]$x, [double]$y, [double]$w, [double]$h, [double]$k) {
    if ($o.Fill) { Add-PxFill $p $x $y $w $h $o.Fill }
    $f = $o.Font
    $txt = Format-FrText $o.Text
    if ($txt) {
        $font = Get-PxFont $p $f.Name $f.Size ($(if ($f.Bold) { 'B' } else { '' }) + $(if ($f.Italic) { 'I' } else { '' }))
        $gx = 2 * $k; $gy = 1 * $k
        $aw = [Math]::Max(4, $w - 2 * $gx)
        $lines = New-Object System.Collections.ArrayList
        foreach ($para in $txt.Split("`n")) {
            if ($o.Wrap -and $para -and -not $o.AutoW) { foreach ($ln in (Split-PxLines $p $para $font $aw)) { [void]$lines.Add([string]$ln) } } else { [void]$lines.Add($para) }
        }
        $lh = Get-PxH $p $font
        $tot = $lines.Count * $lh
        $ty = $(switch ($o.VA) { 'vaCenter' { $y + ($h - $tot) / 2 } 'vaBottom' { $y + $h - $tot - $gy } default { $y + $gy } })
        if ($ty -lt $y) { $ty = $y }
        $al = $(switch ($o.HA) { 'haRight' { 'R' } 'haCenter' { 'C' } default { 'L' } })
        if ($o.AutoW) {                                                         # 4.5.0: AutoWidth - sirina po tekstu (FastReport je racuna pri ispisu)
            $mw = 0.0; foreach ($ln in $lines) { $mw = [Math]::Max($mw, (Get-PxW $p $ln $font)) }
            if ($mw -gt $aw) { $aw = $mw + $gx; if ($al -ne 'L' -and $lines.Count -le 1) { $al = 'L' } }
        }
        foreach ($ln in $lines) {
            if ($ty + $lh * 0.6 -gt $y + $h + 0.5) { break }
            Write-PxText $p $ln $font ($x + $gx) $ty $aw $al $f.Color
            $ty += $lh
        }
    }
    Write-FrFrame $p $o $x $y $w $h $k
}
function Write-FrFrame($p, $o, [double]$x, [double]$y, [double]$w, [double]$h, [double]$k) {
    $t = [int]$o.Typ
    if ($t -le 0 -or -not $o.FC) { return }                                    # bez okvira ili boja okvira clNone
    $lw = [Math]::Max(0.35, $o.FW * $k); $c = $o.FC
    if ($t -band 1) { Add-PxLine $p $x $y $x ($y + $h) $c $lw }
    if ($t -band 2) { Add-PxLine $p ($x + $w) $y ($x + $w) ($y + $h) $c $lw }
    if ($t -band 4) { Add-PxLine $p $x $y ($x + $w) $y $c $lw }
    if ($t -band 8) { Add-PxLine $p $x ($y + $h) ($x + $w) ($y + $h) $c $lw }
}
function Write-FrPicture($p, $o, [double]$x, [double]$y, [double]$w, [double]$h) {
    if ($null -eq $o.Pic) {
        Add-PxFill $p $x $y $w $h '#EEF0F3' 3
        Add-PxBox $p $x $y $w $h '#C5CAD1' 0.6 3
        Write-PxText $p 'slika' (Get-PxFont $p 'Segoe UI' 7) $x ($y + $h / 2 - 6) $w 'C' '#8A9099'
        return
    }
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'I'; X = $x; Y = $y; W = $w; H = $h }); return }
    $img = $null
    try { $ms = New-Object System.IO.MemoryStream(, $o.Pic); $img = [System.Drawing.Image]::FromStream($ms); [void]$p.Imgs.Add($img); [void]$p.Imgs.Add($ms) } catch { $img = $null }
    if ($null -eq $img) { $o.Pic = $null; Write-FrPicture $p $o $x $y $w $h; return }
    $sc = [Math]::Min($w / [Math]::Max(1, $img.Width), $h / [Math]::Max(1, $img.Height))
    $iw = $img.Width * $sc; $ih = $img.Height * $sc
    $ix = $(if ($o.Center) { $x + ($w - $iw) / 2 } else { $x }); $iy = $(if ($o.Center) { $y + ($h - $ih) / 2 } else { $y })
    $p.G.DrawImage($img, [single]$ix, [single]$iy, [single]$iw, [single]$ih)
}
function Write-FrObject($p, $o, [double]$bx, [double]$by, [double]$k) {
    if (-not $o.Visible) { return }
    $x = $bx + $o.L * $k; $y = $by + $o.T * $k; $w = $o.W * $k; $h = $o.H * $k
    if ($null -ne $p.Hits -and $o.Name) { [void]$p.Hits.Add(@{ N = $o.Name; X = $x; Y = $y; W = $w; H = $h; K = $o.Kind }) }   # 4.5.0: klik na pregled
    switch ($o.Kind) {
        'MEMO' { Write-FrMemo $p $o $x $y $w $h $k }
        'LINE' {
            $lw = [Math]::Max(0.35, $o.FW * $k)
            if (-not $o.FC) { return }
            if ($o.El.GetAttribute('Diagonal') -eq 'True' -or ($o.W -ne 0 -and $o.H -ne 0)) { Add-PxLine $p $x $y ($x + $w) ($y + $h) $o.FC $lw }
            elseif ($o.H -eq 0) { Add-PxLine $p $x $y ($x + $w) $y $o.FC $lw } else { Add-PxLine $p $x $y $x ($y + $h) $o.FC $lw }
        }
        'SHAPE' {
            $lw = [Math]::Max(0.35, $o.FW * $k)
            switch -Wildcard ($o.Shape) {
                'skDiagonal1' { if ($o.FC) { Add-PxLine $p $x ($y + $h) ($x + $w) $y $o.FC $lw } }
                'skDiagonal2' { if ($o.FC) { Add-PxLine $p $x $y ($x + $w) ($y + $h) $o.FC $lw } }
                default {
                    $r = $(if ($o.Shape -eq 'skRoundRectangle') { [Math]::Min($w, $h) * 0.18 } elseif ($o.Shape -eq 'skEllipse') { [Math]::Min($w, $h) / 2 } else { 0 })
                    if ($o.Fill) { Add-PxFill $p $x $y $w $h $o.Fill $r }
                    if ($o.FC) { Add-PxBox $p $x $y $w $h $o.FC $lw $r }
                }
            }
        }
        'PIC' { Write-FrPicture $p $o $x $y $w $h; Write-FrFrame $p $o $x $y $w $h $k }
        'BAR' {
            $n = [Math]::Max(8, [int]($w / 3))
            for ($i = 0; $i -lt $n; $i++) { if (($i * 7 + 3) % 5 -lt 3) { Add-PxFill $p ($x + $i * $w / $n) $y ([Math]::Max(0.6, $w / $n * 0.6)) ($h * 0.78) '#2B2F36' } }
        }
        default {
            Add-PxBox $p $x $y $w $h '#B9BFC8' 0.6 2
            $lbl = ($o.Type -replace '^Tfrx', '' -replace 'View$', '')
            if ($o.Text) { $lbl = (Format-FrText $o.Text) + ' · ' + $lbl }        # 4.5.0: npr. RTF napomena: <acNote> · Rich
            Write-PxText $p $lbl (Get-PxFont $p 'Segoe UI' 6.5) ($x + 3) ($y + 2) ([Math]::Max(10, $w - 6)) 'L' '#8A9099'
        }
    }
}
# 4.7.0: objekat koji se ne moze nacrtati ne obara cijeli pregled - crveni okvir na njegovom mjestu, greska u $p.Errs
function Write-FrObjectSafe($p, $o, $b, [double]$bx, [double]$by, [double]$k) {
    try { Write-FrObject $p $o $bx $by $k }
    catch {
        if ($null -ne $p.Errs -and $p.Errs.Count -lt 50) { [void]$p.Errs.Add(@{ N = [string]$o.Name; T = [string]$o.Type; B = [string]$b.Name; M = $_.Exception.Message }) }
        try { Add-PxBox $p ($bx + $o.L * $k) ($by + $o.T * $k) ([Math]::Max(2, $o.W * $k)) ([Math]::Max(2, $o.H * $k)) '#D93025' 1 0 } catch { }
    }
}
# Jedna strana: trake redom kao pri ispisu (po polozaju u dizajnu), trake sa podacima $rows puta, podnozje strane na dnu.
# Vraca @{ W; H; Bands; Cut } u stotim dijelovima inca.
function Invoke-FrRenderPage($p, $rep, [int]$pi = 0, [int]$rows = 3) {
    $pg = $rep.Pages[[Math]::Max(0, [Math]::Min($rep.Pages.Count - 1, $pi))]
    $mm = 100 / 25.4; $k = 100 / 96.0
    $pw = $pg.W * $mm; $ph = $pg.H * $mm
    $ox = $pg.ML * $mm; $oy = $pg.MT * $mm; $bot = $ph - $pg.MB * $mm
    $byName = @{}; foreach ($b in $pg.Bands) { if ($b.Name) { $byName[$b.Name] = $b } }
    $kids = @{}; foreach ($b in $pg.Bands) { if ($b.Child -and $byName.ContainsKey($b.Child)) { $kids[$b.Child] = $true } }
    $seq = @($pg.Bands | Where-Object { $_.Visible -and $_.Type -ne 'TfrxPageFooter' -and $_.Type -ne 'TfrxOverlay' -and -not $kids.ContainsKey($_.Name) } | Sort-Object { $_.Top })
    $foot = @($pg.Bands | Where-Object { $_.Visible -and $_.Type -eq 'TfrxPageFooter' })
    $fh = 0.0; foreach ($b in $foot) { $fh += $b.Height * $k }
    $y = $oy; $cut = $false; $n = 0
    $draw = {
        param($b)
        $bh = $b.Height * $k
        if ($y + $bh -gt $bot - $fh + 0.5) { return $false }
        foreach ($o in $b.Objs) { Write-FrObjectSafe $p $o $b ($ox + $b.Left * $k) $y $k }
        Set-Variable -Name y -Value ($y + $bh) -Scope 1
        return $true
    }
    foreach ($b in $seq) {
        $times = $(if ($FrDataBands -contains $b.Type) { $(if ($b.Type -eq 'TfrxMasterData') { $rows } else { [Math]::Max(1, $rows - 1) }) } else { 1 })
        for ($t = 0; $t -lt $times; $t++) {
            $state.FrRow = $t
            if (-not (& $draw $b)) { $cut = $true; break }
            $n++
            $c = $b; $guard = 0
            while ($c.Child -and $byName.ContainsKey($c.Child) -and $guard -lt 10) {
                $c = $byName[$c.Child]; $guard++
                if (-not $c.Visible) { continue }
                if (-not (& $draw $c)) { $cut = $true; break }
                $n++
            }
            if ($cut) { break }
        }
        if ($cut) { break }
    }
    $fy = $bot - $fh
    foreach ($b in $foot) { foreach ($o in $b.Objs) { Write-FrObjectSafe $p $o $b ($ox + $b.Left * $k) $fy $k }; $fy += $b.Height * $k; $n++ }
    $state.FrRow = 0
    return @{ W = $pw; H = $ph; Bands = $n; Cut = $cut }
}
# strana oblika kao Bitmap (sirina $pxW piksela); $hits (ArrayList) = polozaji nacrtanih objekata u stotim dijelovima inca (klik na pregled)
function New-FrPageBitmap($rep, [int]$pi, [int]$pxW, [int]$rows = 3, $hits = $null, $errs = $null) {
    $pg = $rep.Pages[[Math]::Max(0, [Math]::Min($rep.Pages.Count - 1, $pi))]
    $pw = $pg.W * 100 / 25.4; $ph = $pg.H * 100 / 25.4
    if ($pw -lt 20) { $pw = 210 * 100 / 25.4 }                                  # 4.7.0: strana bez sirine
    if ($ph -lt 20) { $ph = 297 * 100 / 25.4 }
    $sc = $pxW / $pw
    $hpx = [Math]::Min(14000.0, [Math]::Max(10.0, [Math]::Round($ph * $sc)))     # 4.7.0: dugacka strana (traka za kasu) - pregled prikazuje pocetak
    $bmp = New-Object System.Drawing.Bitmap($pxW, [int]$hpx)
    $bmp.SetResolution(100, 100)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $p = New-FrCtx $g $false
    $p.Hits = $hits; $p.Errs = $errs
    try {
        $g.Clear([System.Drawing.Color]::White)
        $g.PageUnit = [System.Drawing.GraphicsUnit]::Display
        $g.ScaleTransform([single]$sc, [single]$sc)
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        [void](Invoke-FrRenderPage $p $rep $pi $rows)
    } finally { Clear-FrCtx $p; $g.Dispose() }
    return $bmp
}

# ---------- nacrti: uloge polja i izmjene atributa ----------
# Uloge: TITLE (veliki naslov), NAME (podebljan naziv u zaglavlju), HEAD (zaglavlje kolona), DATA (stavke), TOTAL / GRAND (zbir,
# najveci iznos za placanje i njegov natpis), BOX (uokviren blok, npr. kupac), OTHER; LINE (linije)
function Get-FrRoles($rep) {
    $roles = @{}
    foreach ($pg in $rep.Pages) {
        $bands = @($pg.Bands | Sort-Object { $_.Top })
        $iData = -1
        for ($i = 0; $i -lt $bands.Count; $i++) { if ($FrDataBands -contains $bands[$i].Type) { $iData = $i; break } }
        $headSet = @{}
        $hb = @($bands | Where-Object { $_.Type -eq 'TfrxHeader' -or $_.Type -eq 'TfrxColumnHeader' })
        if ($hb.Count -gt 0) { foreach ($b in $hb) { foreach ($o in $b.Objs) { if ($o.Kind -eq 'MEMO') { $headSet[$o.Name] = $true } } } }
        elseif ($iData -gt 0) {
            $b = $bands[$iData - 1]
            $grp = @{}
            foreach ($o in $b.Objs) { if ($o.Kind -eq 'MEMO' -and $o.Visible) { $key = [string][Math]::Round($o.T / 3); if (-not $grp.ContainsKey($key)) { $grp[$key] = New-Object System.Collections.ArrayList }; [void]$grp[$key].Add($o) } }
            $best = $null; foreach ($key in $grp.Keys) { if ($null -eq $best -or $grp[$key].Count -gt $best.Count) { $best = $grp[$key] } }
            if ($null -ne $best -and $best.Count -ge 3) { foreach ($o in $best) { $headSet[$o.Name] = $true } }
        }
        $tot = New-Object System.Collections.ArrayList
        foreach ($b in $bands) {
            $isData = ($FrDataBands -contains $b.Type)
            $isSum = (@('TfrxFooter', 'TfrxReportSummary', 'TfrxGroupFooter', 'TfrxColumnFooter') -contains $b.Type)
            $isTop = (@('TfrxReportTitle', 'TfrxPageHeader') -contains $b.Type)
            foreach ($o in $b.Objs) {
                if (-not $o.Name) { continue }
                if ($o.Kind -eq 'LINE' -or $o.Kind -eq 'SHAPE') { $roles[$o.Name] = 'LINE'; continue }
                if ($o.Kind -ne 'MEMO') { continue }
                $r = 'OTHER'
                if ($headSet.ContainsKey($o.Name)) { $r = 'HEAD' }
                elseif ($isData) { $r = 'DATA' }
                elseif ($isSum -and $o.Font.Bold) { $r = 'TOTAL'; [void]$tot.Add($o) }
                elseif ($isTop -and $o.Font.Size -ge 13) { $r = 'TITLE' }
                elseif ($isTop -and ($o.Font.Bold -or $o.Font.Name -match 'Semibold|Georgia|Bahnschrift') -and $o.Font.Size -ge 10.5) { $r = 'NAME' }
                elseif ($o.H -ge 34 -and ($o.Typ -eq 15 -or ($o.Typ -eq 1 -and $o.FW -ge 2) -or ($o.Fill -and $o.Typ -eq 0))) { $r = 'BOX' }     # i poslije nacrta (isti rezultat dva puta)
                $roles[$o.Name] = $r
            }
        }
        # najveci podebljan iznos u zbiru (izraz) i natpisi u istom redu = GRAND
        $g = $null
        foreach ($o in $tot) { if ($o.Text -match '\[' -and ($null -eq $g -or $o.Font.Size -gt $g.Font.Size -or ($o.Font.Size -eq $g.Font.Size -and $o.T -ge $g.T))) { $g = $o } }
        if ($null -ne $g) {
            foreach ($b in $bands) { if ($b.Objs -contains $g) { foreach ($o in $b.Objs) { if ($o.Kind -eq 'MEMO' -and [Math]::Abs($o.T - $g.T) -lt 3 -and ($o.Font.Bold -or $o -eq $g)) { $roles[$o.Name] = 'GRAND' } } } }
        }
    }
    return $roles
}
# Izmjene po nacrtu: @{ Text; Count; Stats } - mijenjaju se samo atributi u oznakama sa poznatim imenom (Name)
# $opt: @{ Fonts; Colors; Lines } (bool)
function Convert-FrDesign([string]$text, $rep, [string]$designId, [string]$accent, $opt) {
    $all = Get-PrnDesigns
    $d = $all[$designId]
    if ($null -eq $d -or $designId -eq 'KLASIK') { return @{ Text = $text; Count = 0; Stats = @{} } }
    $acc = $(if ($accent -match $PrnHexRx) { $accent.ToUpperInvariant() } else { $d.Akcent })
    $C = @{ Acc = $acc; Acc2 = $(if ($d.Akcent2) { $d.Akcent2 } else { $acc }); Deep = (Get-TblMix $acc '#000000' 0.32); Soft = (Get-TblMix $acc '#FFFFFF' 0.86)
            Soft2 = (Get-TblMix $acc '#FFFFFF' 0.94); Dark = (Get-TblMix '#111827' $acc 0.14); Ink = '#1F2328'; Muted = '#5F6670'; Line = '#C9CED6'; Card = '#F2F3F5' }
    $fillOk = ($text.Contains('Fill.BackColor='))
    $fBody = [string]$d.Font; $fHead = [string]$d.FontH; $stH = [string]$d.StilH                 # 4.6.0: font po izboru, ugradjeni -> Windows
    if ($opt.Font -and $PrnFonts.Contains([string]$opt.Font)) { $fBody = [string]$opt.Font; $fHead = [string]$PrnFonts[$fBody].H; $stH = [string]$PrnFonts[$fBody].HS }
    $fBody = Get-PrnWinFont $fBody; $fHead = Get-PrnWinFont $fHead
    $roles = Get-FrRoles $rep
    $byName = @{}
    foreach ($pg in $rep.Pages) { foreach ($b in $pg.Bands) { foreach ($o in $b.Objs) { if ($o.Name) { $byName[$o.Name] = $o } } } }
    $ed = @{}
    $stats = @{}
    $set = { param($n, $a, $v) if (-not $ed.ContainsKey($n)) { $ed[$n] = [ordered]@{} }; $ed[$n][$a] = $v }
    $fill = { param($n, $hex) $v = ConvertTo-FrColor $hex; & $set $n 'Color' $v; if ($fillOk) { & $set $n 'Fill.BackColor' $v } }
    $frame = { param($n, $typ, $hex, $w) & $set $n 'Frame.Typ' ([string]$typ); if ($typ -gt 0) { & $set $n 'Frame.Color' (ConvertTo-FrColor $hex); & $set $n 'Frame.Width' ([string]$w) } }
    $style = { param($o, [bool]$b) $s = 0; if ($b) { $s = 1 }; if ($o.Font.Italic) { $s += 2 }; return [string]$s }
    if ($null -ne $d.Uloge -and $d.Uloge.Count -gt 0) {                    # 4.7.0: nacrt sacuvan iz koda oblika - stil po ulozi polja
        $mapc = { param([string]$hx) if ($hx -and $d.Akcent -and $acc -ne $d.Akcent -and $hx -eq $d.Akcent) { return $acc }; return $hx }
        foreach ($n in $roles.Keys) {
            $o = $byName[$n]; if ($null -eq $o) { continue }
            $r = $roles[$n]; $u = $d.Uloge[$r]; if ($null -eq $u) { continue }
            $stats[$r] = 1 + [int]$stats[$r]
            if ($r -eq 'LINE') {
                if ($o.Kind -eq 'LINE') {
                    if ($opt.Colors -and $u.Color) { & $set $n 'Frame.Color' (ConvertTo-FrColor (& $mapc $u.Color)) }
                    if ($opt.Lines -and $u.FW -gt 0) { & $set $n 'Frame.Width' ([string]$u.FW) }
                } elseif ($o.Kind -eq 'SHAPE') {
                    if ($opt.Colors -and $null -ne $u.Fill -and $o.Fill) { & $fill $n (& $mapc $u.Fill) }
                    if ($opt.Colors -and $u.FC) { & $set $n 'Frame.Color' (ConvertTo-FrColor (& $mapc $u.FC)) }
                }
                continue
            }
            if ($opt.Fonts) {
                $heading = (@('TITLE', 'NAME') -contains $r)
                $fam = [string]$u.Font
                if ($opt.Font -and $PrnFonts.Contains([string]$opt.Font)) { $fam = $(if ($heading) { $fHead } else { $fBody }) }
                if ($fam) { & $set $n 'Font.Name' (Get-PrnWinFont $fam) }
                if ($u.B -ne '') { & $set $n 'Font.Style' (& $style $o ($u.B -eq '1')) }
            }
            if ($opt.Colors) {
                if ($u.Color) { & $set $n 'Font.Color' (ConvertTo-FrColor (& $mapc $u.Color)) }
                if ($null -ne $u.Fill) { & $fill $n (& $mapc $u.Fill) }
            }
            if ($opt.Lines -and $null -ne $u.Typ) { & $frame $n ([int]$u.Typ) $(if ($u.FC) { & $mapc $u.FC } else { '#000000' }) $(if ($u.FW -gt 0) { $u.FW } else { 1 }) }
        }
        $res = Set-FrAttrs $text $ed
        $fx = $(if ($opt.Fonts -and $res.Count -gt 0) { Repair-FrTextFit $text $res.Text $rep.Mode $rep } else { @{ Text = $res.Text; Count = 0 } })     # 4.8.0
        return @{ Text = $fx.Text; Count = $res.Count; Stats = $stats; Fit = $fx.Count }
    }
    foreach ($n in $roles.Keys) {
        $o = $byName[$n]; if ($null -eq $o) { continue }
        $r = $roles[$n]
        $stats[$r] = 1 + [int]$stats[$r]
        if ($r -eq 'LINE') {
            if ($opt.Colors) {
                if ($o.Kind -eq 'LINE') { & $set $n 'Frame.Color' (ConvertTo-FrColor $(if ($d.Zag -eq 'CENTAR') { $C.Acc2 } elseif ($d.Zag -eq 'MINIMAL') { $C.Ink } else { $C.Line })) }
                elseif ($o.Fill) { & $fill $n $C.Soft2; & $set $n 'Frame.Color' (ConvertTo-FrColor $C.Line) }
            }
            continue
        }
        $isB = $o.Font.Bold
        if ($opt.Fonts) {
            $heading = (@('TITLE', 'NAME') -contains $r)                     # iznos ostaje u fontu teksta (siri font ne bi stao u polje)
            $fam = $(if ($heading) { $fHead } else { $fBody })
            if ($heading -and $fam -like '*Light' -and $r -eq 'NAME') { $fam = $fBody }
            & $set $n 'Font.Name' $fam
            if ($heading -and $stH -like '*B*' -and -not $isB) { & $set $n 'Font.Style' (& $style $o $true) }
            if ($heading -and $fam -match 'Light|Semibold') { & $set $n 'Font.Style' (& $style $o $false) }      # font vec ima svoju debljinu
        }
        if ($opt.Colors) {
            switch ($r) {
                'TITLE' { & $set $n 'Font.Color' (ConvertTo-FrColor $(switch ($d.Zag) { 'MINIMAL' { $C.Ink } 'KARTICA' { $C.Deep } default { $C.Acc } })) }
                'NAME' { & $set $n 'Font.Color' (ConvertTo-FrColor $(if ($d.Zag -eq 'CENTAR') { $C.Acc } else { $C.Ink })) }
                'HEAD' {
                    switch ($d.Tab) {
                        'ZEBRA' { & $fill $n $C.Soft; & $set $n 'Font.Color' (ConvertTo-FrColor $C.Deep) }
                        'TAMNA' { & $fill $n $C.Dark; & $set $n 'Font.Color' (ConvertTo-FrColor '#FFFFFF') }
                        'PILL' { & $fill $n $C.Acc; & $set $n 'Font.Color' (ConvertTo-FrColor '#FFFFFF') }
                        'LINIJE' { & $fill $n ''; & $set $n 'Font.Color' (ConvertTo-FrColor $C.Muted) }
                        default { & $fill $n ''; & $set $n 'Font.Color' (ConvertTo-FrColor $C.Acc) }
                    }
                }
                'DATA' { if ($o.Font.Color -eq '#000000') { & $set $n 'Font.Color' (ConvertTo-FrColor $C.Ink) } }
                'TOTAL' { if ($d.Zbir -eq 'KARTICA') { & $fill $n $C.Soft2 }; & $set $n 'Font.Color' (ConvertTo-FrColor $C.Ink) }
                'GRAND' {
                    if ($d.Zbir -eq 'LINIJE') { & $fill $n ''; & $set $n 'Font.Color' (ConvertTo-FrColor $(if ($d.Zag -eq 'CENTAR') { $C.Acc } else { $C.Ink })) }
                    else { & $fill $n $C.Acc; & $set $n 'Font.Color' (ConvertTo-FrColor '#FFFFFF') }
                }
                'BOX' {
                    switch ($d.Zag) {
                        'KARTICA' { & $fill $n $C.Card }
                        'STRIPE' { & $fill $n $C.Soft2 }
                        default { }
                    }
                }
            }
        }
        if ($opt.Lines) {
            switch ($r) {
                'HEAD' {
                    switch ($d.Tab) {
                        'ZEBRA' { & $frame $n 8 $C.Acc 1 }
                        'LINIJE' { & $frame $n 8 $C.Ink 1.5 }
                        'DUPLA' { & $frame $n 12 $C.Acc 1 }
                        default { & $frame $n 0 '' 0 }
                    }
                }
                'DATA' { if ($o.Typ -gt 0) { & $frame $n 8 $C.Line 0.5 } }
                'TOTAL' { if ($o.Typ -gt 0) { & $frame $n $(if ($d.Zbir -eq 'KARTICA') { 0 } else { 8 }) $C.Line 0.5 } }
                'GRAND' { & $frame $n $(if ($d.Zbir -eq 'LINIJE') { 12 } else { 0 }) $C.Ink 1 }
                'BOX' {
                    switch ($d.Zag) {
                        'KARTICA' { & $frame $n 0 '' 0 }
                        'MINIMAL' { & $frame $n 0 '' 0 }
                        'CENTAR' { & $frame $n 15 $C.Acc2 0.5 }
                        default { & $frame $n 1 $C.Acc 3 }
                    }
                }
            }
        }
    }
    $res = Set-FrAttrs $text $ed
    $fx = $(if ($opt.Fonts -and $res.Count -gt 0) { Repair-FrTextFit $text $res.Text $rep.Mode $rep } else { @{ Text = $res.Text; Count = 0 } })         # 4.8.0: tekst se ne sijece
    return @{ Text = $fx.Text; Count = $res.Count; Stats = $stats; Fit = $fx.Count }
}
# ---------- 4.7.0: nacrt iz koda oblika (fontovi, boje i linije po ulozi polja) ----------
$FrDesignRoles = @('TITLE', 'NAME', 'HEAD', 'DATA', 'TOTAL', 'GRAND', 'BOX', 'OTHER')
$FrRoleNames = @{ TITLE = 'naslov'; NAME = 'naziv firme'; HEAD = 'zaglavlje kolona'; DATA = 'stavke'; TOTAL = 'zbir'; GRAND = 'za plaćanje'; BOX = 'okviri'; OTHER = 'ostali tekst'; LINE = 'linije i oblici' }
# najcesca vrijednost; kod jednakog broja - prva po redu. Prazan niz -> $null
function Get-FrMode($vals) {
    $c = @{}; $first = @{}; $i = 0
    foreach ($v in $vals) { $k = [string]$v; if (-not $c.ContainsKey($k)) { $c[$k] = 0; $first[$k] = $i }; $c[$k]++; $i++ }
    $best = $null
    foreach ($k in $c.Keys) { if ($null -eq $best -or $c[$k] -gt $c[$best] -or ($c[$k] -eq $c[$best] -and $first[$k] -lt $first[$best])) { $best = $k } }
    return $best
}
# boja #RRGGBB -> @{ S (zasicenost 0-1); L (svjetlina 0-1); H (nijansa 0-360) }
function Get-FrHexInfo([string]$hx) {
    $r = [Convert]::ToInt32($hx.Substring(1, 2), 16); $g = [Convert]::ToInt32($hx.Substring(3, 2), 16); $b = [Convert]::ToInt32($hx.Substring(5, 2), 16)
    $mx = [Math]::Max($r, [Math]::Max($g, $b)); $mn = [Math]::Min($r, [Math]::Min($g, $b)); $dl = $mx - $mn
    $h = 0.0
    if ($dl -gt 0) { if ($mx -eq $r) { $h = 60 * ((($g - $b) / $dl) % 6) } elseif ($mx -eq $g) { $h = 60 * ((($b - $r) / $dl) + 2) } else { $h = 60 * ((($r - $g) / $dl) + 4) } }
    if ($h -lt 0) { $h += 360 }
    return @{ S = $(if ($mx -eq 0) { 0.0 } else { $dl / $mx }); L = ($mx + $mn) / 510.0; H = $h; Max = $mx }
}
# nacrt iz koda: najcesci font, debljina, boja, pozadina i okvir za svaku ulogu (kao u Convert-FrDesign), plus boja, raspored i velicina
# za PDF iz Cer IT-a. Vraca @{ Font; FontH; StilH; Size; Akcent; Akcent2; Zag; Tab; Zbir; R; Uloge; Opis } ili $null (nema prepoznatih polja)
function Get-FrDesignFromCode($rep) {
    $roles = Get-FrRoles $rep
    $by = @{}
    foreach ($pg in $rep.Pages) { foreach ($b in $pg.Bands) { foreach ($o in $b.Objs) { if ($o.Name -and $o.Visible -and $roles.ContainsKey($o.Name)) {
        $r = $roles[$o.Name]; if (-not $by.ContainsKey($r)) { $by[$r] = New-Object System.Collections.ArrayList }; [void]$by[$r].Add($o) } } } }
    $U = [ordered]@{}
    foreach ($r in $FrDesignRoles) {
        if (-not $by.ContainsKey($r)) { continue }
        $L = $by[$r]
        $fr = @($L | Where-Object { $_.Typ -gt 0 })
        $U[$r] = @{ Font = (Get-FrMode @($L | ForEach-Object { $_.Font.Name })); B = (Get-FrMode @($L | ForEach-Object { $(if ($_.Font.Bold) { '1' } else { '0' }) }))
                    Color = (Get-FrMode @($L | ForEach-Object { $_.Font.Color })); Fill = [string](Get-FrMode @($L | ForEach-Object { [string]$_.Fill }))
                    Typ = [int](Get-FrMode @($L | ForEach-Object { [int]$_.Typ })); FC = $(if ($fr.Count) { [string](Get-FrMode @($fr | ForEach-Object { $_.FC })) } else { '' })
                    FW = $(if ($fr.Count) { [double](Get-FrMode @($fr | ForEach-Object { $_.FW })) } else { 0.0 }) }
        if ($U[$r].Typ -eq 0) { $U[$r].FC = ''; $U[$r].FW = 0.0 }
    }
    if ($by.ContainsKey('LINE')) {
        $ln = @($by['LINE'] | Where-Object { $_.Kind -eq 'LINE' -and $_.FC }); $sh = @($by['LINE'] | Where-Object { $_.Kind -eq 'SHAPE' })
        $U['LINE'] = @{ Font = ''; B = ''; Typ = $null
                        Color = $(if ($ln.Count) { [string](Get-FrMode @($ln | ForEach-Object { $_.FC })) } else { '' }); FW = $(if ($ln.Count) { [double](Get-FrMode @($ln | ForEach-Object { $_.FW })) } else { 0.0 })
                        Fill = $(if (@($sh | Where-Object { $_.Fill }).Count) { [string](Get-FrMode @($sh | Where-Object { $_.Fill } | ForEach-Object { $_.Fill })) } else { $null })
                        FC = $(if (@($sh | Where-Object { $_.FC }).Count) { [string](Get-FrMode @($sh | Where-Object { $_.FC } | ForEach-Object { $_.FC })) } else { '' }) }
    }
    if (@($U.Keys | Where-Object { $_ -ne 'LINE' }).Count -eq 0) { return $null }
    # boja nacrta: najcesca zasicena boja (pozadine, okviri, linije, slova); druga boja - druga nijansa
    $cnt = @{}
    foreach ($r in $by.Keys) { foreach ($o in $by[$r]) { foreach ($c in @($o.Fill, $(if ($o.Typ -gt 0 -or $o.Kind -eq 'LINE' -or $o.Kind -eq 'SHAPE') { $o.FC }), $(if ($o.Kind -eq 'MEMO') { $o.Font.Color }))) {
        if ($c -and $c -match $PrnHexRx) { $hi = Get-FrHexInfo $c; if ($hi.S -ge 0.35 -and $hi.Max -ge 60) { $cnt[$c.ToUpperInvariant()] = 1 + [int]$cnt[$c.ToUpperInvariant()] } } } } }
    $sat = @($cnt.Keys | Sort-Object @{ Expression = { $cnt[$_] }; Descending = $true }, @{ Expression = { $_ } })
    $acc = ''; $acc2 = ''
    if ($sat.Count) {
        $acc = $sat[0]; $h0 = (Get-FrHexInfo $acc).H
        foreach ($c in @($sat | Select-Object -Skip 1)) { $dh = [Math]::Abs((Get-FrHexInfo $c).H - $h0); if ([Math]::Min($dh, 360 - $dh) -ge 30) { $acc2 = $c; break } }
    }
    if (-not $acc) { foreach ($c in @($(if ($U.Contains('HEAD')) { $U['HEAD'].Fill }), $(if ($U.Contains('TITLE')) { $U['TITLE'].Color }))) { if ($c -and $c -match $PrnHexRx -and $c -ne '#FFFFFF' -and $c -ne '#000000') { $acc = $c; break } } }
    if (-not $acc) { $acc = '#1F2328' }
    $body = $(if ($U.Contains('DATA')) { $U['DATA'].Font } elseif ($U.Contains('OTHER')) { $U['OTHER'].Font } else { 'Segoe UI' })
    $head = $(if ($U.Contains('TITLE')) { $U['TITLE'].Font } elseif ($U.Contains('NAME')) { $U['NAME'].Font } else { $body })
    $stil = $(if (($U.Contains('TITLE') -and $U['TITLE'].B -eq '1') -or (-not $U.Contains('TITLE') -and $U.Contains('NAME') -and $U['NAME'].B -eq '1')) { 'B' } else { '' })
    $sz = 7.6
    if ($by.ContainsKey('DATA')) { $sz = [double](Get-FrMode @($by['DATA'] | ForEach-Object { [Math]::Round($_.Font.Size, 1) })) }
    $sz = [Math]::Round([Math]::Max(6.5, [Math]::Min(9.0, $sz)), 1)
    # raspored za PDF iz Cer IT-a (najblizi ugradjenim)
    $dark = { param($c) $c -and $c -match $PrnHexRx -and (Get-FrHexInfo $c).L -lt 0.35 }
    $vivid = { param($c) $c -and $c -match $PrnHexRx -and (Get-FrHexInfo $c).S -ge 0.35 -and (Get-FrHexInfo $c).L -lt 0.8 }
    $boxFill = ($U.Contains('BOX') -and $U['BOX'].Fill) -or ($U.Contains('LINE') -and $U['LINE'].Fill)
    $zag = $(if ($U.Contains('TITLE') -and (& $dark $U['TITLE'].Fill)) { 'TRAKA' } elseif ($boxFill) { 'KARTICA' } else { 'MINIMAL' })
    $hf = $(if ($U.Contains('HEAD')) { $U['HEAD'].Fill } else { '' })
    $tab = $(if (-not $hf) { $(if ($U.Contains('HEAD') -and ($U['HEAD'].Typ -band 12) -eq 12) { 'DUPLA' } else { 'LINIJE' }) } elseif (& $dark $hf) { 'TAMNA' } elseif (& $vivid $hf) { 'PILL' } else { 'ZEBRA' })
    $zbir = $(if (($U.Contains('TOTAL') -and $U['TOTAL'].Fill) -or ($U.Contains('GRAND') -and $U['GRAND'].Fill)) { 'KARTICA' } else { 'LINIJE' })
    $opis = @("tekst $body $($sz.ToString('0.0', $PrnEn).Replace('.', ',')) pt", "naslovi $head$(if ($stil) { ' podebljano' })", "boja $acc$(if ($acc2) { " i $acc2" })",
              "zaglavlje kolona: $(switch ($tab) { 'TAMNA' { 'tamna pozadina' } 'PILL' { 'pozadina u boji' } 'ZEBRA' { 'svijetla pozadina' } 'DUPLA' { 'dupla linija' } default { 'bez pozadine' } })",
              "zbir: $(if ($zbir -eq 'KARTICA') { 'kartica' } else { 'linije' })")
    return @{ Font = $body; FontH = $head; StilH = $stil; Size = $sz; Akcent = $acc; Akcent2 = $acc2; Zag = $zag; Tab = $tab; Zbir = $zbir; R = $(if ($zag -eq 'KARTICA') { 4 } else { 0 })
              Uloge = $U; Opis = ($opis -join ' · ') }
}
# kljuc nacrta iz naziva: A-Z, 0-9, _ (2-20 znakova), bez nasih slova; zauzet ugradjeni kljuc -> _2, _3...
function Get-FrDesignId([string]$naziv, $taken) {
    $s = $naziv.Replace('Đ', 'D').Replace('đ', 'd').Normalize([Text.NormalizationForm]::FormD)
    $s = (-join @($s.ToCharArray() | Where-Object { [Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne [Globalization.UnicodeCategory]::NonSpacingMark })).ToUpperInvariant()
    $s = ($s -replace '[^A-Z0-9]+', '_').Trim('_')
    if ($s.Length -lt 2) { $s = 'MOJ_NACRT' }
    if ($s.Length -gt 20) { $s = $s.Substring(0, 20).TrimEnd('_') }
    $id = $s; $i = 2
    while ($taken -contains $id -or $id -eq 'KLASIK') { $suf = "_$i"; $id = $s.Substring(0, [Math]::Min($s.Length, 20 - $suf.Length)) + $suf; $i++ }
    return $id
}
# svoji nacrti: nacrti-ispisa.xml pored config.ini (isti oblik kao ugradjeni)
function Get-FrOwnDesignPath { return (Join-Path (Split-Path -Parent $IniFile) 'nacrti-ispisa.xml') }
function Read-FrOwnDesigns {
    $p = Get-FrOwnDesignPath
    $doc = New-Object System.Xml.XmlDocument
    if (Test-Path -LiteralPath $p) {
        try { $doc.LoadXml([IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)) } catch { throw "fajl $p nije ispravan XML ($($_.Exception.Message)) - popravi ga ili ga preimenuj" }
        if ($null -eq $doc.DocumentElement -or $doc.DocumentElement.get_Name() -ne 'nacrti') { throw "fajl $p nema korijen <nacrti>" }
    } else {
        $doc.LoadXml("<?xml version=`"1.0`" encoding=`"utf-8`"?>`r`n<!-- Cer IT: svoji nacrti ispisa (isti oblik kao ugradjeni u resursi\nacrti-ispisa.xml). uloga = stil po ulozi polja, sacuvan iz koda oblika (4.7.0). -->`r`n<nacrti>`r`n</nacrti>")
    }
    return @{ Path = $p; Doc = $doc }
}
function Save-FrOwnDesigns($x) {
    $set = New-Object System.Xml.XmlWriterSettings
    $set.Indent = $true; $set.IndentChars = '  '; $set.NewLineChars = "`r`n"; $set.Encoding = New-Object System.Text.UTF8Encoding($true)
    $dir = Split-Path -Parent $x.Path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $w = [System.Xml.XmlWriter]::Create($x.Path, $set)
    try { $x.Doc.Save($w) } finally { $w.Dispose() }
}
# upis nacrta ($d iz Get-FrDesignFromCode) pod kljucem $id; postojeci svoj nacrt sa istim kljucem se zamjenjuje. Vraca putanju fajla
function Save-FrDesignToFile($d, [string]$id, [string]$naziv, [string]$izvor) {
    $x = Read-FrOwnDesigns
    $doc = $x.Doc; $root = $doc.DocumentElement
    $n = $doc.CreateElement('nacrt')
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $at = [ordered]@{ id = $id; naziv = $naziv; opis = "Iz oblika $izvor ($($d.Opis))."; font = $d.Font; fontNaslov = $d.FontH; naslovStil = $d.StilH
                      velicina = $d.Size.ToString('0.0', $inv); akcent = $d.Akcent; akcent2 = $d.Akcent2; zaglavlje = $d.Zag; tabela = $d.Tab; zbir = $d.Zbir
                      uglovi = [string]$d.R; izvor = $izvor }
    foreach ($k in $at.Keys) { if ([string]$at[$k] -ne '' -or $k -eq 'naslovStil') { $n.SetAttribute($k, [string]$at[$k]) } }
    foreach ($r in $d.Uloge.Keys) {
        $u = $d.Uloge[$r]; $el = $doc.CreateElement('uloga'); $el.SetAttribute('ime', $r)
        if ($u.Font) { $el.SetAttribute('font', [string]$u.Font) }
        if ([string]$u.B -ne '') { $el.SetAttribute('podebljano', [string]$u.B) }
        if ($u.Color) { $el.SetAttribute('boja', [string]$u.Color) }
        if ($null -ne $u.Fill) { $el.SetAttribute('pozadina', [string]$u.Fill) }
        if ($null -ne $u.Typ) { $el.SetAttribute('okvir', [string]$u.Typ) }
        if ($u.FC) { $el.SetAttribute('bojaOkvira', [string]$u.FC) }
        if ($u.FW -gt 0) { $el.SetAttribute($(if ($r -eq 'LINE') { 'debljina' } else { 'debljinaOkvira' }), ([double]$u.FW).ToString('0.###', $inv)) }
        [void]$n.AppendChild($el)
    }
    $old = $null
    foreach ($c in @($root.SelectNodes('nacrt'))) { if (([string]$c.GetAttribute('id')).Trim().ToUpperInvariant() -eq $id) { $old = $c; break } }
    if ($null -ne $old) { [void]$root.ReplaceChild($n, $old) } else { [void]$root.AppendChild($n) }
    Save-FrOwnDesigns $x
    return $x.Path
}
# brisanje svog nacrta iz fajla; vraca $true ako je obrisan
function Remove-FrDesignFromFile([string]$id) {
    $x = Read-FrOwnDesigns
    $hit = $false
    foreach ($c in @($x.Doc.DocumentElement.SelectNodes('nacrt'))) { if (([string]$c.GetAttribute('id')).Trim().ToUpperInvariant() -eq $id) { [void]$x.Doc.DocumentElement.RemoveChild($c); $hit = $true } }
    if ($hit) { Save-FrOwnDesigns $x }
    return $hit
}
# ---------- 4.7.0: fontovi u kodu oblika ----------
$FrFontSkipRx = '(?i)^(Wingdings|Webdings|Symbol|Marlett|MT Extra)|bar ?code|code ?128|code ?39|3 of 9|\bean\b|\bupc\b|IDAutomation|\bOCR'
# koji fontovi su u kodu i koliko puta (Font.Name objekata, traka i strana): @( @{ Name; Count; Skip } ) od najcesceg
function Get-FrFontUse([string]$text) {
    $c = [ordered]@{}; $nm = @{}
    foreach ($m in [regex]::Matches($text, '\sFont\.Name\s*=\s*"([^"]*)"')) {
        $v = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value).Trim(); if (-not $v) { continue }
        $k = $v.ToLowerInvariant(); if (-not $c.Contains($k)) { $c[$k] = 0; $nm[$k] = $v }; $c[$k]++
    }
    return @(@($c.Keys | Sort-Object @{ Expression = { $c[$_] }; Descending = $true }, @{ Expression = { $_ } }) | ForEach-Object { @{ Name = $nm[$_]; Count = $c[$_]; Skip = ($nm[$_] -match $FrFontSkipRx) } })
}
# zamjena fonta: $from = ime fonta ili '*' (svi fontovi teksta, bez simbola i barkoda); velicina i debljina ostaju.
# Vraca @{ Text; Count; Rtf; Fit; FitBands } (Rtf = RTF polja: njihov font je u samom RTF-u i ne mijenja se; Fit = polja kojima je data visina, 4.8.0)
function Convert-FrFontSwap([string]$text, [string]$from, [string]$to, [bool]$fit = $false, [string]$mode = 'UTF8') {
    $cnt = @{ N = 0 }
    $toX = [System.Security.SecurityElement]::Escape($to.Trim())
    $out = [regex]::Replace($text, '(\sFont\.Name\s*=\s*")([^"]*)(")', [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        $v = [System.Net.WebUtility]::HtmlDecode($m.Groups[2].Value).Trim()
        $hit = $(if ($from -eq '*') { $v -and $v -notmatch $FrFontSkipRx } else { $v -ieq $from.Trim() })
        if (-not $hit -or $v -ieq $to.Trim()) { return $m.Value }
        $cnt.N++
        return $m.Groups[1].Value + $toX + $m.Groups[3].Value
    })
    $res = @{ Text = $out; Count = $cnt.N; Rtf = ([regex]::Matches($text, '<TfrxRichView\s')).Count; Fit = 0; FitBands = 0 }
    if ($fit -and $cnt.N -gt 0) { $fx = Repair-FrTextFit $text $out $mode; $res.Text = $fx.Text; $res.Fit = $fx.Count; $res.FitBands = $fx.Bands }   # 4.8.0
    return $res
}
# ---------- 4.8.0: tekst se ne sijece kad se promijeni font ili velicina ----------
# FastReport (VCL) razmice redove za visinu slova + LineSpacing (isto za svaki font), a slova crta od vrha reda punom celijom fonta
# (winAscent + winDescent). Font sa visom celijom (Segoe UI 1,33 visine slova, Tahoma 1,21, Arial 1,12) zato spusti tekst i odsijece donji
# dio zadnjeg reda (g, j, p, y). Popravka je relativna: polje dobija onoliko prostora koliko novi font / velicina trazi vise od starog.
# Celija fonta: na Windowsu iz samog fonta (GDI+), inace iz tabele (winAscent, winDescent, jedinica po slovu).
$FrFontCells = @{ 'segoe ui' = @(2210, 514, 2048); 'tahoma' = @(2049, 423, 2048); 'arial' = @(1854, 434, 2048); 'verdana' = @(2059, 430, 2048)
                  'calibri' = @(1950, 550, 2048); 'times new roman' = @(1825, 443, 2048); 'georgia' = @(1878, 449, 2048); 'trebuchet ms' = @(1923, 455, 2048)
                  'courier new' = @(1705, 615, 2048); 'microsoft sans serif' = @(1888, 430, 2048) }
$FrCellCache = @{}
function Get-FrFontCell([string]$name) {
    $k = $name.Trim().ToLowerInvariant(); if (-not $k) { $k = 'arial' }
    if ($FrCellCache.ContainsKey($k)) { return $FrCellCache[$k] }
    $r = $null
    try {
        $ff = New-Object System.Drawing.FontFamily($name.Trim())
        try {
            $fs = [System.Drawing.FontStyle]::Regular; if (-not $ff.IsStyleAvailable($fs)) { $fs = [System.Drawing.FontStyle]::Bold }
            $em = [double]$ff.GetEmHeight($fs); $a = [double]$ff.GetCellAscent($fs); $d = [double]$ff.GetCellDescent($fs)
            if ($em -gt 0 -and $a -gt 0) { $r = @{ A = $a / $em; C = ($a + $d) / $em; Src = 'font' } }
        } finally { $ff.Dispose() }
    } catch { $r = $null }
    if ($null -eq $r) {
        $t = $k -replace '\s+(semibold|semilight|light|bold|black|condensed|narrow)$', ''
        $v = $(if ($FrFontCells.ContainsKey($k)) { $FrFontCells[$k] } elseif ($FrFontCells.ContainsKey($t)) { $FrFontCells[$t] } else { $null })
        $r = $(if ($null -ne $v) { @{ A = $v[0] / $v[2]; C = ($v[0] + $v[1]) / $v[2]; Src = 'tabela' } } else { @{ A = 0.95; C = 1.2; Src = 'procjena' } })
    }
    $FrCellCache[$k] = $r
    return $r
}
# visina slova u pikselima kako je stampa FastReport: Font.Height (px) -> cijeli tipografski poeni (MulDiv) -> px
function Get-FrEmPx([double]$h) {
    $pt = [Math]::Round([Math]::Abs($h) * 0.75, [MidpointRounding]::AwayFromZero); if ($pt -lt 1) { $pt = 1 }
    return $pt * 4.0 / 3.0
}
# font objekta kako je zapisan (ime, Font.Height, Font.Style, Font.Color); bez Font.* - font trake / strane. Src = element sa fontom
function Get-FrFontRaw($el) {
    $src = $el
    while ($null -ne $src -and $src -is [System.Xml.XmlElement] -and -not $src.HasAttribute('Font.Name') -and -not $src.HasAttribute('Font.Height')) { $src = $src.ParentNode }
    if ($null -eq $src -or $src -isnot [System.Xml.XmlElement]) { $src = $el }
    $n = $src.GetAttribute('Font.Name'); if (-not $n) { $n = 'Arial' }
    $sv = $src.GetAttribute('Font.Style'); $s = 0
    if (-not [int]::TryParse($sv, [ref]$s)) { $s = 0; if ($sv -match 'fsBold') { $s += 1 }; if ($sv -match 'fsItalic') { $s += 2 }; if ($sv -match 'fsUnderline') { $s += 4 }; if ($sv -match 'fsStrikeOut') { $s += 8 } }
    return @{ Name = $n; H = (Get-FrNum $src 'Font.Height' -13); Style = $s; Color = $src.GetAttribute('Font.Color'); Charset = $src.GetAttribute('Font.Charset'); Src = $src }
}
# osnova za racun visine: font, visina slova, celija, razmak redova, poravnanje, rastezanje i broj redova (NL; 0 = procijeni iz polja)
function Get-FrFitBase($o, [int]$nl) {
    $el = $o.El; $f = Get-FrFontRaw $el; $cell = Get-FrFontCell $f.Name
    $E = Get-FrEmPx $f.H
    $ls = Get-FrNum $el 'LineSpacing' 2; $gy = Get-FrNum $el 'GapY' 1
    $va = $el.GetAttribute('VAlign'); if (-not $va) { $va = 'vaTop' }
    $r = @{ Name = $f.Name; E = $E; A = $cell.A; C = $cell.C; LS = $ls; GY = $gy; VA = $va; Stretch = ($el.GetAttribute('StretchMode') -eq 'smActualHeight'); NL = $nl }
    if ($nl -le 0) {
        $cap = [Math]::Max(1, [int][Math]::Floor(($o.H - 2 * $gy + $ls) / ($E + $ls) + 0.1))
        $t = [string]$o.Text
        if ($t.Trim() -and $t -notmatch '\[') {
            $avail = [Math]::Max(4.0, $o.W - 2 * (Get-FrNum $el 'GapX' 2)); $n = 0
            foreach ($ln in ($t -split "`r`n|`n|`r")) { $w = $ln.Length * 0.55 * $E; $n += $(if ($o.Wrap -and $w -gt $avail) { [int][Math]::Ceiling($w / $avail) } else { 1 }) }
            $r.NL = [Math]::Min($cap, [Math]::Max(1, $n))
        } elseif ($va -eq 'vaTop') { $r.NL = $cap } else { $r.NL = 1 }
    }
    return $r
}
# koliko piksela vise treba donjem redu (stari -> novi font / velicina) i cime se to daje. 4.8.1: racuna se prema donjoj ivici polja
# (H - GapY): polje kojem novi font jos staje se ne dira (vece slovo u dovoljno visokom polju ostaje na sredini, u ravni sa susjedima);
# ako i staro slovo vec prelazi ivicu, novo ne smije preci vise od starog.
#   rastezanje (visinu racuna FastReport: redova x (slovo + LineSpacing)) i vaBottom - razmak redova; vaCenter, jedan red - razmak redova
#   (tekst se podigne); inace visina polja (vaCenter: na obje strane). Traka raste ako polje izadje iz nje. $null = nista ne treba.
function Get-FrFitFix($o, $b, $f0, $f1) {
    $E1 = $f1.E; $n = [int]$f0.NL
    $over = {                                                                   # koliko celija zadnjeg reda prelazi donju ivicu (> 0 = sijece se)
        param($f)
        $P = $f.E + $f.LS
        if ($f.Stretch) { return $f.C * $f.E - $P }                             # rastezanje: visina = redova x (slovo + razmak) + 2 x GapY
        $y0 = $(switch ($f.VA) { 'vaCenter' { ($o.H - $n * $P) / 2 } 'vaBottom' { $o.H - $f.GY - $n * $P } default { $f.GY } })
        return $y0 + ($n - 1) * $P + $f.C * $f.E - ($o.H - $f.GY)
    }
    $dl = (& $over $f1) - [Math]::Max(0.0, (& $over $f0))
    if ($dl -le 0.3) { return $null }
    $d = [Math]::Ceiling($dl * 4) / 4
    $fmt = { param([double]$v) ([Math]::Round($v, 2)).ToString('0.##', $FrInv) }
    $a = [ordered]@{}; $bandH = 0.0; $kind = 'H'
    if ($f1.Stretch -or $f1.VA -eq 'vaBottom') { $a['LineSpacing'] = & $fmt ($f1.LS + $d); $kind = 'LS' }
    elseif ($f1.VA -eq 'vaCenter') {
        $ls2 = $f1.LS + 2 * $d
        $y0 = ($o.H - $E1 - $ls2) / 2
        if ($n -eq 1 -and $y0 + ($f1.A - 0.75) * $E1 -ge -0.25) { $a['LineSpacing'] = & $fmt $ls2; $kind = 'LS' }
        else {
            $t = $o.T - $d; $h = $o.H + 2 * $d
            if ($t -lt 0) { $t = 0.0 }
            $a['Top'] = & $fmt $t; $a['Height'] = & $fmt $h
            if ($t + $h -gt $b.Height + 0.01) { $bandH = $t + $h }
        }
    } else {
        $h = $o.H + $d; $a['Height'] = & $fmt $h
        if ($o.T + $h -gt $b.Height + 0.01) { $bandH = $o.T + $h }
    }
    return @{ Attrs = $a; Band = $bandH; Kind = $kind; D = $d }
}
# poslije promjene fonta / velicine: polja kojima je promijenjen font dobiju prostor koji im treba. @{ Text; Count; Bands; Names }
function Repair-FrTextFit([string]$oldText, [string]$newText, [string]$mode = 'UTF8', $oldRep = $null) {
    $none = @{ Text = $newText; Count = 0; Bands = 0; Names = @() }
    $r0 = $(if ($null -ne $oldRep -and $oldRep.Ok) { $oldRep } else { Read-FrReport $oldText $mode })
    if (-not $r0.Ok) { return $none }
    $r1 = Read-FrReport $newText $mode
    if (-not $r1.Ok) { return $none }
    $old = @{}
    foreach ($pg in $r0.Pages) { foreach ($b in $pg.Bands) { foreach ($o in $b.Objs) { if ($o.Kind -eq 'MEMO' -and $o.Name) { $old[$o.Name] = $o } } } }
    $ed = @{}; $names = New-Object System.Collections.ArrayList; $bands = @{}
    foreach ($pg in $r1.Pages) {
        foreach ($b in $pg.Bands) {
            foreach ($o in $b.Objs) {
                if ($o.Kind -ne 'MEMO' -or -not $o.Name -or -not $old.ContainsKey($o.Name) -or $o.Rot -ne 0) { continue }
                $f0 = Get-FrFitBase $old[$o.Name] 0
                $f1 = Get-FrFitBase $o $f0.NL
                if ($f0.Name -ieq $f1.Name -and [Math]::Abs($f0.E - $f1.E) -lt 0.01) { continue }
                if ($f1.Name -match $FrFontSkipRx) { continue }
                $fx = Get-FrFitFix $o $b $f0 $f1
                if ($null -eq $fx) { continue }
                $ed[$o.Name] = $fx.Attrs; [void]$names.Add($o.Name)
                if ($fx.Band -gt 0 -and $b.Name) { $bh = [Math]::Ceiling($fx.Band * 4) / 4; if (-not $bands.ContainsKey($b.Name) -or $bands[$b.Name] -lt $bh) { $bands[$b.Name] = $bh } }
            }
        }
    }
    foreach ($bn in @($bands.Keys)) { $ed[$bn] = [ordered]@{ Height = ([Math]::Round($bands[$bn], 2)).ToString('0.##', $FrInv) } }
    if ($ed.Count -eq 0) { return $none }
    $res = Set-FrAttrs $newText $ed
    return @{ Text = $res.Text; Count = $names.Count; Bands = $bands.Count; Names = @($names) }
}

# ---------- 4.8.0: stil polja (kolone, redovi ispod stavke i sva ostala polja) ----------
# $st: Font; Size (poeni, 0 = bez promjene); Bold / Italic / Under ($null = bez promjene, $true, $false); Color / Fill / FrameColor ('#RRGGBB',
# '' = bez promjene; Fill 'none' = bez pozadine); HA (haLeft...); VA (vaTop...); Frame (none, all, bottom, top, tb, lr); FrameW (0 = bez promjene);
# Format (text, int, n2, n3, n4, f2, date, datetime); Zeros ($true = nula se ne prikazuje); Visible. Mijenjaju se samo atributi izabranih polja.
$FrStyleFormats = [ordered]@{ text = @('fkText', ''); int = @('fkNumeric', '#,##0'); n2 = @('fkNumeric', '#,##0.00'); n3 = @('fkNumeric', '#,##0.000')
                              n4 = @('fkNumeric', '#,##0.0000'); f2 = @('fkNumeric', '0.00'); date = @('fkDateTime', 'dd.mm.yyyy'); datetime = @('fkDateTime', 'dd.mm.yyyy hh:nn') }
$FrFrameTyps = @{ none = 0; all = 15; bottom = 8; top = 4; tb = 12; lr = 3 }
function Convert-FrStyle([string]$text, $names, $st, [bool]$fit = $true, [string]$mode = 'UTF8') {
    $rep = Read-FrReport $text $mode
    if (-not $rep.Ok) { return @{ Ok = $false; Err = $rep.Err; Text = $text; Count = 0; Skip = 0; Fit = 0; FitBands = 0 } }
    $want = @{}; foreach ($n in @($names)) { if ($n) { $want[[string]$n] = $true } }
    $ed = @{}; $skip = 0; $curEl = $null
    $set = {                                                                    # samo stvarna promjena (ista vrijednost se ne broji)
        param($n, $a, $v)
        if ($null -ne $curEl -and $curEl.HasAttribute($a) -and $curEl.GetAttribute($a) -ceq [string]$v) { return }
        if (-not $ed.ContainsKey($n)) { $ed[$n] = [ordered]@{} }; $ed[$n][$a] = [string]$v
    }
    $fmt = { param([double]$v) ([Math]::Round($v, 2)).ToString('0.##', $FrInv) }
    $fillOk = ($text.Contains('Fill.BackColor='))
    $fontChg = ($st.Font -or $st.Size -gt 0 -or $null -ne $st.Bold -or $null -ne $st.Italic -or $null -ne $st.Under -or $st.Color)
    foreach ($pg in $rep.Pages) {
        foreach ($b in $pg.Bands) {
            foreach ($o in $b.Objs) {
                if (-not $o.Name -or -not $want.ContainsKey($o.Name)) { continue }
                $n = $o.Name; $el = $o.El; $curEl = $el
                $isText = ($o.Kind -eq 'MEMO' -or ($o.Kind -eq 'OTHER' -and $el.HasAttribute('Font.Name')))
                if ($isText -and $fontChg) {
                    $fr = Get-FrFontRaw $el
                    $sym = ($fr.Name -match $FrFontSkipRx)
                    if ($sym -and ($st.Font -or $st.Size -gt 0)) { $skip++ }
                    if ($el.GetAttribute('ParentFont') -ne 'False') {           # font trake: objekat dobija svoj font (inace se izmjena ne vidi)
                        & $set $n 'ParentFont' 'False'
                        foreach ($fa in @('Font.Charset', 'Font.Color', 'Font.Height', 'Font.Name', 'Font.Style')) { if (-not $el.HasAttribute($fa) -and $fr.Src.HasAttribute($fa)) { & $set $n $fa $fr.Src.GetAttribute($fa) } }
                    }
                    if ($st.Font -and -not $sym) { & $set $n 'Font.Name' $st.Font }
                    if ($st.Size -gt 0 -and -not $sym) { & $set $n 'Font.Height' ([string](-[int][Math]::Round($st.Size * 96.0 / 72.0, [MidpointRounding]::AwayFromZero))) }
                    if ($null -ne $st.Bold -or $null -ne $st.Italic -or $null -ne $st.Under) {
                        $s = [int]$fr.Style
                        foreach ($p in @(@($st.Bold, 1), @($st.Italic, 2), @($st.Under, 4))) { if ($null -ne $p[0]) { if ($p[0]) { $s = $s -bor $p[1] } else { $s = $s -band (-bnot $p[1]) } } }
                        & $set $n 'Font.Style' $s
                    }
                    if ($st.Color) { & $set $n 'Font.Color' (ConvertTo-FrColor $st.Color) }
                }
                if ($isText) {
                    if ($st.HA) { & $set $n 'HAlign' $st.HA }
                    if ($st.VA) { & $set $n 'VAlign' $st.VA }
                    if ($st.Format -and $FrStyleFormats.Contains([string]$st.Format)) {
                        $f = $FrStyleFormats[[string]$st.Format]
                        & $set $n 'DisplayFormat.Kind' $f[0]; & $set $n 'DisplayFormat.FormatStr' $f[1]
                        if ($f[0] -eq 'fkNumeric') { & $set $n 'DisplayFormat.DecimalSeparator' ',' }
                    }
                    if ($null -ne $st.Zeros) { & $set $n 'HideZeros' $(if ($st.Zeros) { 'True' } else { 'False' }) }
                }
                if ($st.Fill -and $o.Kind -ne 'LINE') {
                    $v = $(if ($st.Fill -eq 'none') { '536870911' } else { ConvertTo-FrColor $st.Fill })
                    if ($o.Kind -eq 'SHAPE' -or $fillOk) { & $set $n 'Fill.BackColor' $v }
                    if ($o.Kind -ne 'SHAPE') { & $set $n 'Color' $v }
                }
                if ($st.Frame -and $FrFrameTyps.ContainsKey([string]$st.Frame) -and @('MEMO', 'OTHER', 'PIC', 'BAR') -contains $o.Kind) { & $set $n 'Frame.Typ' ([string]$FrFrameTyps[[string]$st.Frame]) }
                if ($st.FrameColor) { & $set $n 'Frame.Color' (ConvertTo-FrColor $st.FrameColor) }
                if ($st.FrameW -gt 0) { & $set $n 'Frame.Width' (& $fmt $st.FrameW) }
                if ($null -ne $st.Visible) { & $set $n 'Visible' $(if ($st.Visible) { 'True' } else { 'False' }) }
            }
        }
    }
    if ($ed.Count -eq 0) { return @{ Ok = $true; Text = $text; Count = 0; Skip = $skip; Fit = 0; FitBands = 0 } }
    $res = Set-FrAttrs $text $ed
    $out = @{ Ok = $true; Text = $res.Text; Count = $ed.Count; Skip = $skip; Fit = 0; FitBands = 0 }
    if ($fit -and ($st.Font -or $st.Size -gt 0)) { $fx = Repair-FrTextFit $text $res.Text $mode $rep; $out.Text = $fx.Text; $out.Fit = $fx.Count; $out.FitBands = $fx.Bands }
    return $out
}
# trenutni stil izabranih polja (za natpis "Trenutno: ..."): ista vrijednost ili "razlicito"
function Get-FrStyleNow($rep, $names) {
    $want = @{}; foreach ($n in @($names)) { if ($n) { $want[[string]$n] = $true } }
    $v = @{ F = @(); S = @(); B = @(); C = @(); Fi = @(); HA = @(); VA = @(); Fr = @(); Fm = @() }; $k = @{ T = 0; L = 0; O = 0 }
    foreach ($pg in $rep.Pages) {
        foreach ($b in $pg.Bands) {
            foreach ($o in $b.Objs) {
                if (-not $o.Name -or -not $want.ContainsKey($o.Name)) { continue }
                if ($o.Kind -ne 'MEMO') { if ($o.Kind -eq 'LINE') { $k.L++ } else { $k.O++ }; continue }
                $k.T++
                $fr = Get-FrFontRaw $o.El
                $v.F += $fr.Name; $v.S += [string][Math]::Round([Math]::Abs($fr.H) * 0.75, [MidpointRounding]::AwayFromZero)
                $v.B += $(if ($fr.Style -band 1) { 'podebljano' } else { 'obično' })
                $c = ConvertFrom-FrColor $fr.Color '#000000'; $v.C += $(if ($c) { $c } else { '#000000' })
                $v.Fi += $(if ($o.Fill) { $o.Fill } else { 'bez pozadine' })
                $v.HA += @{ haLeft = 'lijevo'; haCenter = 'centar'; haRight = 'desno'; haBlock = 'obostrano'; '' = 'lijevo' }[[string]$o.HA]
                $v.VA += @{ vaTop = 'gore'; vaCenter = 'sredina'; vaBottom = 'dolje'; '' = 'gore' }[[string]$o.VA]
                $v.Fr += $(switch ([int]$o.Typ) { 0 { 'bez okvira' } 15 { 'okvir' } 8 { 'linija dolje' } 4 { 'linija gore' } 12 { 'gore i dolje' } default { "okvir $($o.Typ)" } })
                $fs = $o.El.GetAttribute('DisplayFormat.FormatStr'); $v.Fm += $(if ($fs) { "format $fs" } else { 'bez formata' })
            }
        }
    }
    $bits = @()
    if ($k.T -gt 0) {
        $one = { param($list, [string]$pre, [string]$suf, [string]$dif) $u = @($list | Select-Object -Unique); if ($u.Count -eq 1) { return $pre + [string]$u[0] + $suf }; return "$dif ($($u.Count))" }
        $bits += (& $one $v.F '' '' 'font različit'); $bits += (& $one $v.S '' ' pt' 'veličina različita'); $bits += (& $one $v.B '' '' 'debljina različita')
        $bits += (& $one $v.C 'boja ' '' 'boja različita'); $bits += ((& $one $v.Fi '' '' 'pozadina različita') -replace '^#', 'pozadina #')
        $bits += (& $one $v.HA '' '' 'vodoravno različito'); $bits += (& $one $v.VA '' '' 'okomito različito')
        $bits += (& $one $v.Fr '' '' 'okvir različit'); $bits += (& $one $v.Fm '' '' 'format različit')
    }
    $cnt = @(); if ($k.T) { $cnt += "teksta $($k.T)" }; if ($k.L) { $cnt += "linija $($k.L)" }; if ($k.O) { $cnt += "ostalo $($k.O)" }
    return @{ Count = $k.T + $k.L + $k.O; Kinds = ($cnt -join ', '); Text = ($bits -join ' · ') }
}
function Get-FrBandKind([string]$type) {
    switch -Wildcard ($type) {
        'TfrxMasterData' { return 'stavke' } 'TfrxDetailData' { return 'podstavke' } 'TfrxHeader' { return 'zaglavlje tabele' } 'TfrxPageHeader' { return 'vrh strane' }
        'TfrxPageFooter' { return 'dno strane' } 'TfrxReportTitle' { return 'naslov' } 'TfrxReportSummary' { return 'zbir na kraju' } 'TfrxChild' { return 'traka ispod' }
        'TfrxFooter' { return 'podnožje tabele' } 'TfrxGroupHeader' { return 'zaglavlje grupe' } 'TfrxGroupFooter' { return 'podnožje grupe' }
        default { return ($type -replace '^Tfrx', '') }
    }
}
# sta se moze izabrati za stil: kolone tabele (svi natpisi / stavke / zbir, pa svaka kolona), redovi i trake ispod stavke, pa sva polja po trakama.
# @( @{ Title; Hint; Items = @( @{ Key; Title; Sub; Names; H; D; F } ) } )
function Get-FrStyleTargets($rep, $tab) {
    $secs = New-Object System.Collections.ArrayList
    $script = [string]$rep.Script
    $nm = { param($objs) return @($objs | Where-Object { $_.Name } | ForEach-Object { [string]$_.Name }) }
    if ($null -ne $tab) {
        $it = New-Object System.Collections.ArrayList
        $aH = @(); $aD = @(); $aF = @()
        foreach ($c in $tab.Cols) { $aH += @(& $nm $c.Heads); $aD += @(& $nm $c.Data); $aF += @(& $nm $c.Foot) }
        if ($aH.Count) { [void]$it.Add(@{ Key = 'g:H'; Title = 'Natpisi svih kolona'; Sub = "zaglavlje tabele · $($aH.Count) polja"; Names = $aH }) }
        if ($aD.Count) { [void]$it.Add(@{ Key = 'g:D'; Title = 'Stavke - sve kolone'; Sub = "prvi red stavke · $($aD.Count) polja"; Names = $aD }) }
        if ($aF.Count) { [void]$it.Add(@{ Key = 'g:F'; Title = 'Zbir ispod svih kolona'; Sub = "podnožje tabele · $($aF.Count) polja"; Names = $aF }) }
        foreach ($c in $tab.Cols) {
            $h = @(& $nm $c.Heads); $d = @(& $nm $c.Data); $f = @(& $nm $c.Foot)
            $sub = @(); if ($h.Count) { $sub += "natpis $($h -join ', ')" }; if ($d.Count) { $sub += "stavka $($d -join ', ')" }; if ($f.Count) { $sub += "zbir $($f -join ', ')" }
            [void]$it.Add(@{ Key = 'c:' + $c.Id; Title = "Kolona: $($c.Title)"; Sub = ($sub -join ' · '); Names = @($h + $d + $f); H = $h; D = $d; F = $f })
        }
        [void]$secs.Add(@{ Title = 'Kolone tabele'; Hint = 'Natpis u zaglavlju, podatak u stavci i zbir ispod. "Dio kolone" bira šta od toga dobija stil.'; Items = $it })
        $it2 = New-Object System.Collections.ArrayList
        foreach ($r in $tab.Rows) {
            $ttl = $(if ($r.Desc) { $r.Desc } else { $r.Label })
            [void]$it2.Add(@{ Key = 'r:' + $r.Id; Title = $ttl; Sub = "red ispod stavke · $($r.Id)"; Names = @([string]$r.Id) })
        }
        foreach ($k in $tab.Kids) {
            $kn = @(& $nm @($k.B.Objs | Where-Object { $_.Kind -ne 'LINE' }))
            if ($kn.Count -eq 0) { continue }
            [void]$it2.Add(@{ Key = 'k:' + $k.Id; Title = "Traka $($k.Id)"; Sub = "$($k.Label) · $($kn.Count) polja"; Names = $kn })
        }
        if ($it2.Count) { [void]$secs.Add(@{ Title = 'Redovi ispod stavke'; Hint = 'Polja ispod prvog reda stavke i trake koje se štampaju poslije svake stavke.'; Items = $it2 }) }
    }
    foreach ($pg in $rep.Pages) {
        foreach ($b in @($pg.Bands | Sort-Object { $_.Top })) {
            $objs = @($b.Objs | Where-Object { $_.Name })
            if ($objs.Count -eq 0) { continue }
            $it = New-Object System.Collections.ArrayList
            [void]$it.Add(@{ Key = 'b:' + $b.Name; Title = 'Sva polja u traci'; Sub = "$($objs.Count) objekata"; Names = @(& $nm $objs) })
            foreach ($o in @($objs | Sort-Object { $_.T }, { $_.L })) {
                $fi = Get-FrFieldInfo $o $script
                $ttl = $(if ($fi.Desc) { "$($fi.Label) = $($fi.Desc)" } else { $fi.Label })
                $sub = $o.Name
                if ($o.Kind -eq 'MEMO') { $fr = Get-FrFontRaw $o.El; $sub += " · $($fr.Name) $([Math]::Round([Math]::Abs($fr.H) * 0.75, [MidpointRounding]::AwayFromZero)) pt$(if ($fr.Style -band 1) { ' podebljano' })" }
                if (-not $o.Visible) { $sub += ' · sakriveno' }
                [void]$it.Add(@{ Key = 'o:' + $o.Name; Title = $ttl; Sub = $sub; Names = @([string]$o.Name) })
            }
            [void]$secs.Add(@{ Title = "Traka $($b.Name) · $(Get-FrBandKind $b.Type)$(if (-not $b.Visible) { ' · sakrivena' })"; Hint = ''; Items = $it; Band = $true })
        }
    }
    return , $secs
}
# atributi u oznakama po imenu: $ed = @{ Ime = ordered @{ Atribut = vrijednost } }; ostatak teksta ostaje bajt po bajt
function Set-FrAttrs([string]$text, $ed) {
    $cnt = @{ N = 0 }
    $comma = [regex]::IsMatch($text, '\s(?:Left|Top|Width|Height)="-?\d+,\d+"')      # 4.8.2: oblik koristi zarez - i nove vrijednosti se pisu tako
    $rx = New-Object System.Text.RegularExpressions.Regex('<(Tfrx\w+)((?:\s+[\w.:]+\s*=\s*"[^"]*")*)(\s*/?>)')
    $out = $rx.Replace($text, [System.Text.RegularExpressions.MatchEvaluator] {
        param($m)
        $attrs = $m.Groups[2].Value
        $nm = [regex]::Match($attrs, '\sName\s*=\s*"([^"]*)"')
        if (-not $nm.Success -or -not $ed.ContainsKey($nm.Groups[1].Value)) { return $m.Value }
        $chg = $ed[$nm.Groups[1].Value]
        foreach ($a in $chg.Keys) {
            $v = [string]$chg[$a]
            if ($comma -and $v -match '^-?\d+\.\d+$' -and $a -notmatch '^(DisplayFormat|Text|Memo)') { $v = $v.Replace('.', ',') }
            $v = $v.Replace('&', '&amp;').Replace('"', '&quot;').Replace('<', '&lt;').Replace('>', '&gt;')
            $ar = '(\s' + [regex]::Escape($a) + '\s*=\s*")[^"]*(")'
            if ([regex]::IsMatch($attrs, $ar)) { $attrs = [regex]::Replace($attrs, $ar, ('${1}' + $v.Replace('$', '$$') + '${2}')) }
            else { $attrs += " $a=""$v""" }
        }
        $cnt.N++
        return '<' + $m.Groups[1].Value + $attrs + $m.Groups[3].Value
    })
    return @{ Text = $out; Count = $cnt.N }
}

# ---------- 4.5.0: kolone i polja - tabela = traka sa podacima (+ zaglavlje i podnozje iznad / ispod nje) ----------
# Kolona = objekti u prvom redu trake sa podacima + natpis u zaglavlju + zbir u podnozju (preklapanje po sirini). Ispod prvog reda:
# "redovi ispod stavke" (npr. opis, dobavljac, slika); "trake ispod stavke" = Child lanac trake. Sakrivanje = Visible="False"
# (objekat ostaje u kodu: skripta oblika i Pantheon ga mogu traziti po imenu), raspored = Left / Width / Top / Height.
$FrFieldDesc = @{ acIdent = 'šifra artikla'; acName = 'naziv'; acDescr = 'opis artikla'; acSupplier = 'dobavljač'; acUM = 'jedinica mjere'; anQty = 'količina'
                  anPrice = 'cijena'; anRebate = 'rabat %'; anValue = 'vrijednost'; acNote = 'napomena'; PZAPLACILO = 'za plaćanje (stavka)'
                  MTehPostopek = 'tehnološki postupak'; MOpis = 'opis materijala'; acIdentAddPay = 'šifra doplate'; anVAT = 'PDV %'; anPVForPay = 'za plaćanje' }
$FrTabKinds = @{ TfrxMasterData = 'stavke'; TfrxDetailData = 'podstavke'; TfrxSubdetailData = 'podstavke 2. nivoa' }

# polje objekta: @{ Field; Src; Desc; Label }  (Label = sta se vidi u pregledu, Desc = znacenje polja kad je poznato)
function Get-FrFieldInfo($o, [string]$script) {
    $r = @{ Field = ''; Src = ''; Desc = ''; Label = '' }
    if ($o.Kind -eq 'PIC') {
        $r.Label = 'slika'
        if ($o.Name -and $script -match ('(?i)dlLoadProductImage\s*\(\s*' + [regex]::Escape($o.Name) + '\b')) { $r.Label = 'slika artikla'; $r.Desc = 'slika artikla (puni skripta oblika)' }
        return $r
    }
    if ($o.Kind -eq 'SHAPE') { $r.Label = 'okvir / oblik'; return $r }
    if ($o.Kind -eq 'LINE') { $r.Label = 'linija'; return $r }
    $t = [string]$o.Text
    $lbl = ((Format-FrText $t) -replace '\s+', ' ').Trim()
    if ($lbl.Length -gt 70) { $lbl = $lbl.Substring(0, 69) + '…' }
    $r.Label = $(if ($lbl) { $lbl } else { '(prazno)' })
    if ($o.Kind -eq 'OTHER') { $r.Label += ' · ' + ($o.Type -replace '^Tfrx', '' -replace 'View$', '') }
    $m = [regex]::Match($t, '\[([^\[\]]+)\]')
    if (-not $m.Success) { return $r }
    $ex = $m.Groups[1].Value
    $sq = Get-FrSqlField $ex
    if ($sq) {
        $r.Field = $sq.Field; $r.Src = "SQL iz $($sq.Table)"
        if ($sq.Table -ieq 'tHE_SetItem' -and $sq.Field -ieq 'acCode') { $r.Desc = 'dobavljačeva šifra' }
        elseif ($sq.Table -ieq 'tHE_SetItem' -and $sq.Field -ieq 'acSupplier') { $r.Desc = 'primarni dobavljač' }
    } else {
        $fs = [regex]::Matches($ex, '(?:([\w]+)\.)?"([^"]+)"')
        if ($fs.Count -gt 0) { $r.Field = $fs[$fs.Count - 1].Groups[2].Value; $r.Src = $fs[$fs.Count - 1].Groups[1].Value }
        elseif ($ex -match '^\s*<?([A-Za-z_]\w*)>?\s*$') { $r.Field = $Matches[1] }
    }
    if ($r.Field -and -not $r.Desc -and $FrFieldDesc.ContainsKey($r.Field)) { $r.Desc = $FrFieldDesc[$r.Field] }
    return $r
}
function Get-FrOverlap([double]$a1, [double]$a2, [double]$b1, [double]$b2) { return [Math]::Max(0.0, [Math]::Min($a2, $b2) - [Math]::Max($a1, $b1)) }

# tabele oblika: @( @{ Key; Page; Band; Head; Foot; Label; Cols; Rows; Kids } ), najbolja prva (sa zaglavljem i najvise kolona)
function Get-FrTables($rep) {
    $out = New-Object System.Collections.ArrayList
    $script = [string]$rep.Script
    for ($pi = 0; $pi -lt $rep.Pages.Count; $pi++) {
        $pg = $rep.Pages[$pi]
        $byName = @{}; foreach ($b in $pg.Bands) { if ($b.Name) { $byName[$b.Name] = $b } }
        $kids = @{}; foreach ($b in $pg.Bands) { if ($b.Child -and $byName.ContainsKey($b.Child)) { $kids[$b.Child] = $true } }
        $seq = @($pg.Bands | Where-Object { -not $kids.ContainsKey($_.Name) } | Sort-Object { $_.Top })
        for ($i = 0; $i -lt $seq.Count; $i++) {
            $D = $seq[$i]
            if ($FrDataBands -notcontains $D.Type) { continue }
            $H = $null; $above = $null; $F = $null
            for ($j = $i - 1; $j -ge 0; $j--) {
                $b = $seq[$j]
                if ($b.Type -eq 'TfrxGroupHeader') { continue }
                if ($b.Type -eq 'TfrxHeader' -or $b.Type -eq 'TfrxColumnHeader') { $H = $b }
                elseif ($FrDataBands -notcontains $b.Type -and @('TfrxFooter', 'TfrxGroupFooter', 'TfrxChild') -notcontains $b.Type) { $above = $b }
                break
            }
            for ($j = $i + 1; $j -lt $seq.Count; $j++) {
                $b = $seq[$j]
                if ($b.Type -eq 'TfrxGroupFooter') { continue }
                if ($b.Type -eq 'TfrxFooter') { $F = $b }
                break
            }
            # prvi red trake = kolone
            $cand = @($D.Objs | Where-Object { $_.Name -and $_.Kind -ne 'LINE' -and $_.Kind -ne 'SHAPE' })
            if ($cand.Count -eq 0) { continue }
            $minT = [double]::MaxValue; foreach ($o in $cand) { if ($o.T -lt $minT) { $minT = $o.T } }
            $row1 = @($cand | Where-Object { $_.T -le $minT + 5 } | Sort-Object { $_.L })
            $cols = New-Object System.Collections.ArrayList
            foreach ($o in $row1) {
                $hit = $null
                foreach ($c in $cols) { $ov = Get-FrOverlap $o.L ($o.L + $o.W) $c.RefL $c.RefR; if ($ov -gt 0.5 * [Math]::Max(1.0, [Math]::Min($o.W, $c.RefR - $c.RefL))) { $hit = $c; break } }
                if ($null -eq $hit) { $hit = @{ Id = $o.Name; Data = (New-Object System.Collections.ArrayList); Heads = (New-Object System.Collections.ArrayList); Foot = (New-Object System.Collections.ArrayList); Seps = (New-Object System.Collections.ArrayList); RefL = $o.L; RefR = $o.L + $o.W }; [void]$cols.Add($hit) }
                [void]$hit.Data.Add($o); $hit.RefL = [Math]::Min($hit.RefL, $o.L); $hit.RefR = [Math]::Max($hit.RefR, $o.L + $o.W)
            }
            # natpisi kolona: zaglavlje; bez njega - najveca grupa natpisa u istom redu trake iznad (samo prva tabela strane)
            $heads = @()
            if ($null -ne $H) { $heads = @($H.Objs | Where-Object { $_.Name -and ($_.Kind -eq 'MEMO' -or $_.Kind -eq 'OTHER') }) }
            elseif ($null -ne $above -and $D.Type -eq 'TfrxMasterData') {
                $grp = @{}
                foreach ($o in $above.Objs) { if ($o.Kind -eq 'MEMO' -and $o.Name) { $k = [string][Math]::Round($o.T / 3); if (-not $grp.ContainsKey($k)) { $grp[$k] = New-Object System.Collections.ArrayList }; [void]$grp[$k].Add($o) } }
                $best = $null; $bestN = 1
                foreach ($k in $grp.Keys) {
                    $n = 0; foreach ($o in $grp[$k]) { foreach ($c in $cols) { if ((Get-FrOverlap $o.L ($o.L + $o.W) $c.RefL $c.RefR) -gt 0.4 * [Math]::Max(1.0, [Math]::Min($o.W, $c.RefR - $c.RefL))) { $n++; break } } }
                    if ($n -gt $bestN) { $best = $grp[$k]; $bestN = $n }
                }
                if ($null -ne $best) { $heads = @($best); $H = $above }
            }
            $pair = {
                param($objs, [string]$slot)
                foreach ($o in $objs) {
                    $bc = $null; $bv = 0.0
                    foreach ($c in $cols) { $ov = Get-FrOverlap $o.L ($o.L + $o.W) $c.RefL $c.RefR; if ($ov -gt $bv) { $bv = $ov; $bc = $c } }
                    if ($null -ne $bc -and $bv -ge 0.4 * [Math]::Max(1.0, [Math]::Min($o.W, $bc.RefR - $bc.RefL))) { [void]$bc[$slot].Add($o) }
                }
            }
            & $pair $heads 'Heads'
            if ($null -ne $F) { & $pair @($F.Objs | Where-Object { $_.Name -and ($_.Kind -eq 'MEMO' -or $_.Kind -eq 'OTHER') }) 'Foot' }
            foreach ($c in $cols) {
                foreach ($o in @($c.Heads) + @($c.Foot)) { $c.RefL = [Math]::Min($c.RefL, $o.L); $c.RefR = [Math]::Max($c.RefR, $o.L + $o.W) }
            }
            $cols = @($cols | Sort-Object { $_.RefL })
            for ($k = 0; $k -lt $cols.Count; $k++) {
                $c = $cols[$k]
                $c.RefW = $c.RefR - $c.RefL
                $c.Gap = $(if ($k -lt $cols.Count - 1) { $cols[$k + 1].RefL - $c.RefR } else { 0.0 })
                $c.Hidden = (@($c.Data | Where-Object { $_.Visible }).Count -eq 0)
                $h0 = $(if ($c.Heads.Count) { $c.Heads[0] } else { $null })
                $fi = Get-FrFieldInfo $c.Data[0] $script
                $c.Field = $fi.Field; $c.Desc = $fi.Desc; $c.Src = $fi.Src; $c.DataLabel = $fi.Label
                $c.Title = $(if ($null -ne $h0) { ((Format-FrText $h0.Text) -replace '\s+', ' ').Trim() } else { '' })
                if (-not $c.Title) { $c.Title = $(if ($fi.Desc) { $fi.Desc } else { $fi.Label }) }
                $c.Names = @(@($c.Heads) + @($c.Data) + @($c.Foot) | ForEach-Object { $_.Name })
            }
            # okomite linije (razdjelnici kolona) u zaglavlju, traci i podnozju: desna ivica kolone ili unutar kolone
            foreach ($b in @($H, $D, $F)) {
                if ($null -eq $b) { continue }
                foreach ($o in $b.Objs) {
                    if ($o.Kind -ne 'LINE' -or $o.W -gt 1 -or $o.H -le 0 -or -not $o.Name) { continue }
                    foreach ($c in $cols) {
                        if ([Math]::Abs($o.L - $c.RefR) -le 3) { [void]$c.Seps.Add(@{ O = $o; Edge = 'R' }); break }
                        if ($o.L -gt $c.RefL + 3 -and $o.L -lt $c.RefR - 3) { [void]$c.Seps.Add(@{ O = $o; Edge = 'I' }); break }
                    }
                }
            }
            # redovi ispod stavke (ostali objekti trake) i trake ispod stavke (Child)
            $r1 = @{}; foreach ($o in $row1) { $r1[$o.Name] = $true }
            $rows = New-Object System.Collections.ArrayList
            foreach ($o in @($D.Objs | Sort-Object { $_.T }, { $_.L })) {
                if (-not $o.Name -or $r1.ContainsKey($o.Name) -or $o.Kind -eq 'LINE') { continue }
                $fi = Get-FrFieldInfo $o $script
                [void]$rows.Add(@{ Id = $o.Name; O = $o; Label = $fi.Label; Field = $fi.Field; Desc = $fi.Desc; Src = $fi.Src; Hidden = (-not $o.Visible) })
            }
            $kl = New-Object System.Collections.ArrayList
            $c = $D; $guard = 0
            while ($c.Child -and $byName.ContainsKey($c.Child) -and $guard -lt 12) {
                $c = $byName[$c.Child]; $guard++
                $parts = @($c.Objs | Where-Object { $_.Kind -ne 'LINE' } | ForEach-Object { (Get-FrFieldInfo $_ $script).Label })
                $sum = ($parts -join ', '); if (-not $sum) { $sum = '(prazna traka)' }; if ($sum.Length -gt 80) { $sum = $sum.Substring(0, 79) + '…' }
                # traku moze ukljuciti skripta (Ime.visible := ...) ili Pantheon (OnBeforePrint -> CallQRBeforeBandPrint): zato se sakrivaju i polja u njoj
                $scr = (($script -match ('(?i)\b' + [regex]::Escape($c.Name) + '\s*\.\s*visible\s*:=')) -or [bool]$c.El.GetAttribute('OnBeforePrint'))
                $objs = @($c.Objs | Where-Object { $_.Name })
                $off = ((-not $c.Visible) -or ($objs.Count -gt 0 -and @($objs | Where-Object { $_.Visible }).Count -eq 0))
                [void]$kl.Add(@{ Id = $c.Name; B = $c; Label = $sum; Script = $scr; Hidden = $off; H = $c.Height })
            }
            $kind = $(if ($FrTabKinds.ContainsKey($D.Type)) { $FrTabKinds[$D.Type] } else { 'podaci' })
            $ds = $D.El.GetAttribute('DataSetName')
            $lbl = "$($D.Name) · $kind$(if ($ds) { " ($ds)" }) · kolona $($cols.Count)$(if ($rep.Pages.Count -gt 1) { " · strana $($pi + 1)" })"
            [void]$out.Add(@{ Key = "$pi|$($D.Name)"; Page = $pi; Band = $D; Head = $H; Foot = $F; Label = $lbl; Cols = $cols; Rows = $rows; Kids = $kl })
        }
    }
    $sorted = @($out | Sort-Object @{ Expression = { if ($null -ne $_.Head) { 0 } else { 1 } } }, @{ Expression = { -$_.Cols.Count } }, @{ Expression = { $_.Page } }, @{ Expression = { $_.Band.Top } })
    return , $sorted
}

# spojeni rasponi [a, b] (sortirano)
function Merge-FrSpans($sp) {
    $res = New-Object System.Collections.ArrayList
    foreach ($s in @($sp | Sort-Object { $_[0] })) {
        if ($res.Count -gt 0 -and $s[0] -le $res[$res.Count - 1][1]) { $res[$res.Count - 1][1] = [Math]::Max($res[$res.Count - 1][1], $s[1]) }
        else { [void]$res.Add(@([double]$s[0], [double]$s[1])) }
    }
    return , $res
}
# izmjena koda po izboru: $ch = @{ Hide = @{ 'c:Id' / 'r:Id' / 'k:Id' = $true/$false }; Order = @(Id kolona); Give = Id kolone ('' = ostavi prazninu); Squeeze = bool }
# Mijenjaju se samo atributi oznaka (Visible, Left, Width, Top, Height) - ostatak koda bajt po bajt. Bez izbora = isti tekst.
function Convert-FrColumns([string]$text, $tab, $ch) {
    $ed = @{}
    $stat = @{ Hidden = 0; Shown = 0; Moved = 0; Squeezed = 0.0 }
    $set = { param($n, $a, $v) if (-not $n) { return }; if (-not $ed.ContainsKey($n)) { $ed[$n] = [ordered]@{} }; $ed[$n][$a] = $v }
    $num = { param([double]$v) return ([Math]::Round($v, 6)).ToString('0.######', $FrInv) }
    $hide = $(if ($null -ne $ch.Hide) { $ch.Hide } else { @{} })
    $want = { param([string]$k, [bool]$orig) if ($hide.ContainsKey($k)) { return [bool]$hide[$k] }; return $orig }
    $vis = { param($o, [bool]$v) if ($o.Visible -ne $v) { & $set $o.Name 'Visible' $(if ($v) { 'True' } else { 'False' }) } }
    # kolone: redoslijed, sakrivene, oslobodjeni prostor
    $cols = @($tab.Cols)
    if ($cols.Count -gt 0) {
        $byId = @{}; foreach ($c in $cols) { $byId[$c.Id] = $c }
        $order = New-Object System.Collections.ArrayList
        foreach ($id in @($ch.Order)) { if ($id -and $byId.ContainsKey($id) -and -not $order.Contains($id)) { [void]$order.Add($id) } }
        foreach ($c in $cols) { if (-not $order.Contains($c.Id)) { [void]$order.Add($c.Id) } }
        $hid = @{}; foreach ($c in $cols) { $hid[$c.Id] = (& $want ('c:' + $c.Id) ([bool]$c.Hidden)) }
        $give = [string]$ch.Give
        if ($give -and (-not $byId.ContainsKey($give) -or $hid[$give])) { $give = '' }
        $gone = @{}; $extra = 0.0
        if ($give) { foreach ($c in $cols) { if ($hid[$c.Id] -and -not $c.Hidden) { $gone[$c.Id] = $true; $extra += $c.RefW + $c.Gap } } }
        $flow = @($order | Where-Object { -not $gone.ContainsKey($_) })
        $cur = $cols[0].RefL
        for ($i = 0; $i -lt $flow.Count; $i++) {
            $c = $byId[$flow[$i]]
            $w = $c.RefW; if ($c.Id -eq $give) { $w += $extra }
            if ($i -eq $flow.Count - 1) { $w += $c.Gap }                        # zadnja kolona doseze do kraja tabele
            $dx = $cur - $c.RefL; $dw = $w - $c.RefW
            if ([Math]::Abs($dx) -gt 0.004 -or [Math]::Abs($dw) -gt 0.004) {
                $stat.Moved++
                foreach ($o in @($c.Heads) + @($c.Data) + @($c.Foot)) {
                    if ([Math]::Abs($dx) -gt 0.004) { & $set $o.Name 'Left' (& $num ($o.L + $dx)) }
                    if ([Math]::Abs($dw) -gt 0.004) { & $set $o.Name 'Width' (& $num ([Math]::Max(1.0, $o.W + $dw))) }
                }
                foreach ($s in $c.Seps) { $sx = $(if ($s.Edge -eq 'R') { $dx + $dw } else { $dx }); if ([Math]::Abs($sx) -gt 0.004) { & $set $s.O.Name 'Left' (& $num ($s.O.L + $sx)) } }
            }
            $cur += $w + $(if ($i -eq $flow.Count - 1) { 0 } else { $c.Gap })
        }
        foreach ($c in $cols) {
            if ($hid[$c.Id] -eq [bool]$c.Hidden) { continue }
            $v = -not $hid[$c.Id]
            if ($v) { $stat.Shown++ } else { $stat.Hidden++ }
            foreach ($o in @($c.Heads) + @($c.Data) + @($c.Foot)) { & $vis $o $v }
            foreach ($s in $c.Seps) { if ($s.Edge -eq 'I' -or $gone.ContainsKey($c.Id) -or $v) { & $vis $s.O $v } }
        }
    }
    # redovi ispod stavke
    $newly = New-Object System.Collections.ArrayList
    foreach ($r in $tab.Rows) {
        $w = & $want ('r:' + $r.Id) ([bool]$r.Hidden)
        if ($w -eq [bool]$r.Hidden) { continue }
        if ($w) { $stat.Hidden++; [void]$newly.Add($r.O) } else { $stat.Shown++ }
        & $vis $r.O (-not $w)
    }
    # trake ispod stavke
    foreach ($k in $tab.Kids) {
        $w = & $want ('k:' + $k.Id) ([bool]$k.Hidden)
        if ($w -eq [bool]$k.Hidden) { continue }
        if ($w) { $stat.Hidden++ } else { $stat.Shown++ }
        if ($k.B.Visible -eq $w) { & $set $k.B.Name 'Visible' $(if ($w) { 'False' } else { 'True' }) }
        foreach ($o in $k.B.Objs) { if ($o.Name) { & $vis $o (-not $w) } }
    }
    # zatvaranje praznog prostora: pojasevi trake koje su zauzimali samo upravo sakriveni redovi
    if ($ch.Squeeze -and $newly.Count -gt 0) {
        $D = $tab.Band
        $fin = { param($o) if ($ed.Contains($o.Name) -and $ed[$o.Name].Contains('Visible')) { return ($ed[$o.Name]['Visible'] -eq 'True') }; return [bool]$o.Visible }
        $l1 = New-Object System.Collections.ArrayList; $l2 = New-Object System.Collections.ArrayList   # ArrayList: raspon [a, b] ostaje jedan element
        foreach ($o in $newly) { [void]$l1.Add(@([Math]::Max(0.0, $o.T), [Math]::Min($D.Height, $o.T + $o.H))) }
        foreach ($o in $D.Objs) { if (& $fin $o) { if ($o.H -le 0.5) { [void]$l2.Add(@(($o.T - 0.5), ($o.T + 0.5))) } else { [void]$l2.Add(@($o.T, ($o.T + $o.H))) } } }
        $hs = Merge-FrSpans $l1; $vs = Merge-FrSpans $l2
        $stripes = New-Object System.Collections.ArrayList
        foreach ($h in $hs) {
            $a = $h[0]
            foreach ($v in $vs) {
                if ($v[1] -le $a -or $v[0] -ge $h[1]) { continue }
                if ($v[0] - $a -ge 1) { [void]$stripes.Add(@($a, $v[0])) }
                $a = [Math]::Max($a, $v[1])
            }
            if ($h[1] - $a -ge 1) { [void]$stripes.Add(@($a, $h[1])) }
        }
        if ($stripes.Count -gt 0) {
            $tot = 0.0; foreach ($s in $stripes) { $tot += $s[1] - $s[0] }
            foreach ($o in $D.Objs) {
                $sh = 0.0; foreach ($s in $stripes) { $sh += [Math]::Min([Math]::Max(0.0, $o.T - $s[0]), $s[1] - $s[0]) }
                if ($sh -gt 0.004) { & $set $o.Name 'Top' (& $num ($o.T - $sh)) }
            }
            & $set $D.Name 'Height' (& $num ([Math]::Max(0.0, $D.Height - $tot)))
            $stat.Squeezed = $tot
        }
    }
    $res = Set-FrAttrs $text $ed
    return @{ Text = $res.Text; Count = $res.Count; Stat = $stat }
}
# pogodak klika na pregledu: najmanji objekat koji sadrzi tacku (stoti dio inca, tolerancija 2)
function Find-FrHit($hits, [double]$x, [double]$y) {
    $best = $null; $bs = [double]::MaxValue
    foreach ($h in $hits) {
        if ($x -lt $h.X - 2 -or $x -gt $h.X + $h.W + 2 -or $y -lt $h.Y - 2 -or $y -gt $h.Y + $h.H + 2) { continue }
        $s = [Math]::Max(3.0, $h.W) * [Math]::Max(3.0, $h.H); if ($h.K -eq 'SHAPE') { $s *= 4 }
        if ($s -lt $bs) { $bs = $s; $best = $h }
    }
    return $best
}
# oznaka objekta u kodu (po Name): @{ Start; Length; Line } ili $null
function Get-FrTagRange([string]$text, [string]$name) {
    if (-not $name) { return $null }
    $rx = New-Object System.Text.RegularExpressions.Regex('<(Tfrx\w+)((?:\s+[\w.:]+\s*=\s*"[^"]*")*)(\s*/?>)')
    $q = 'Name="' + $name + '"'
    $i = $text.IndexOf($q, [System.StringComparison]::Ordinal)
    while ($i -ge 0) {
        $st = $text.LastIndexOf('<', $i)
        if ($st -ge 0) {
            $m = $rx.Match($text, $st)
            if ($m.Success -and $m.Index -eq $st -and $m.Index + $m.Length -gt $i -and [regex]::IsMatch($m.Groups[2].Value, '\sName\s*=\s*"' + [regex]::Escape($name) + '"')) {
                return @{ Start = $st; Length = $m.Length; Line = $text.Substring(0, $st).Split([char]10).Length }
            }
        }
        $i = $text.IndexOf($q, $i + 1, [System.StringComparison]::Ordinal)
    }
    return $null
}
# objekat po imenu: @{ O; B (traka); Page } ili $null
function Get-FrObjByName($rep, [string]$name) {
    for ($pi = 0; $pi -lt $rep.Pages.Count; $pi++) { foreach ($b in $rep.Pages[$pi].Bands) { if ($b.Name -eq $name) { return @{ O = $null; B = $b; Page = $pi } }; foreach ($o in $b.Objs) { if ($o.Name -eq $name) { return @{ O = $o; B = $b; Page = $pi } } } } }
    return $null
}

# ---------- 4.6.0: analiza performansi oblika (PDF i Excel) - samo citanje koda ----------
# Sta FastReport radi pri ispisu: polje sa sqlexp salje upit bazi svaki put kad se ispise (u traci sa stavkama - za svaku stavku),
# slika i RTF se obradjuju za svaku stavku, svaka traka sa podacima ispod stavke prolazi kroz svoj skup podataka, [TotalPages#] trazi
# dva prolaza, a izvoz u Excel pravi mrezu od svih ivica polja (ivice koje se razilaze 0,5 - 3 px = uske pomocne kolone).
$FrAnaSev = @{ H = 'VISOKO'; M = 'SREDNJE'; L = 'NISKO'; OK = 'U REDU' }
# trake koje se ispisuju za svaku stavku: trake sa podacima i njihove Child trake
function Get-FrRowBands($pg) {
    $byName = @{}; foreach ($b in $pg.Bands) { if ($b.Name) { $byName[$b.Name] = $b } }
    $set = @{}
    foreach ($b in $pg.Bands) {
        if ($FrDataBands -notcontains $b.Type) { continue }
        $c = $b; $g = 0
        while ($null -ne $c -and $g -lt 15) { $set[$c.Name] = $c; $g++; $c = $(if ($c.Child -and $byName.ContainsKey($c.Child)) { $byName[$c.Child] } else { $null }) }
    }
    return $set
}
# ivice polja u mrezi (Excel): broj razlicitih x-ivica i broj grupa (ivice blize od $tol px su ista kolona)
function Get-FrGridStat($objs, [double]$tol = 3) {
    $xs = New-Object System.Collections.Generic.List[double]
    foreach ($o in $objs) { foreach ($v in @($o.L, ($o.L + $o.W))) { $r = [Math]::Round($v, 2); if (-not $xs.Contains($r)) { $xs.Add($r) } } }
    $xs.Sort()
    $groups = 0; $last = [double]::MinValue
    foreach ($v in $xs) { if ($v - $last -gt $tol) { $groups++ }; $last = $v }
    return @{ Edges = $xs.Count; Groups = $groups }
}
# tijelo procedure / funkcije iz ScriptText (do sljedece procedure ili glavnog begin ... end.); '' ako je nema
function Get-FrScriptProc([string]$script, [string]$name) {
    if (-not $script -or -not $name) { return '' }
    $m = [regex]::Match($script, '(?im)^[ \t]*(procedure|function)\s+' + [regex]::Escape($name) + '\b')
    if (-not $m.Success) { return '' }
    $rest = $script.Substring($m.Index + $m.Length)
    $n = [regex]::Match($rest, '(?im)^[ \t]*(procedure|function)\s+\w+|^[ \t]*begin[ \t]*\r?$(?![\s\S]*^[ \t]*begin[ \t]*\r?$)')
    return $(if ($n.Success) { $script.Substring($m.Index, $m.Length + $n.Index) } else { $script.Substring($m.Index) })
}
# analiza: @{ Score; Level; Sum; Metrics; Items = @( @{ Sev; For; Title; Text; Fix; Tags; Act } ) }
function Get-FrPerf([string]$text, $rep, [int]$bytes) {
    $items = New-Object System.Collections.ArrayList
    $add = { param($sev, $for, $title, $txt, $fix, $tags, $act) [void]$items.Add(@{ Sev = $sev; For = $for; Title = $title; Text = $txt; Fix = $fix; Tags = @($tags | Where-Object { $_ }); Act = [string]$act }) }
    $script = [string]$rep.Script
    $all = New-Object System.Collections.ArrayList; $vis = New-Object System.Collections.ArrayList
    $rowObjs = New-Object System.Collections.ArrayList; $rowBands = New-Object System.Collections.ArrayList
    $nBands = 0; $nData = 0; $nested = New-Object System.Collections.ArrayList
    foreach ($pg in $rep.Pages) {
        $rb = Get-FrRowBands $pg
        foreach ($b in $pg.Bands) {
            $nBands++
            if ($FrDataBands -contains $b.Type) { $nData++; if ($b.Type -ne 'TfrxMasterData') { [void]$nested.Add($b) } }
            $isRow = $rb.ContainsKey([string]$b.Name)
            if ($isRow -and $b.Visible) { [void]$rowBands.Add($b) }
            foreach ($o in $b.Objs) {
                [void]$all.Add($o)
                if ($o.Visible -and $b.Visible) { [void]$vis.Add($o); if ($isRow) { [void]$rowObjs.Add($o) } }
            }
        }
    }
    $hasMaster = (@($rep.Pages | ForEach-Object { $_.Bands } | Where-Object { $_.Type -eq 'TfrxMasterData' }).Count -gt 0)
    # 1) sqlexp - u poljima traka po stavci i (4.6.1) u skripti koju te trake i polja pozivaju za svaku stavku
    $sqRow = @($rowObjs | Where-Object { [string]$_.Text -match '(?i)sqlexp\s*\(' })
    $sqAll = @($vis | Where-Object { [string]$_.Text -match '(?i)sqlexp\s*\(' })
    $sqOther = $sqAll.Count - $sqRow.Count
    $hRow = [ordered]@{}
    foreach ($b in $rowBands) { foreach ($at in @('OnBeforePrint', 'OnAfterPrint', 'OnAfterCalcHeight')) { $hn = $b.El.GetAttribute($at); if ($hn -and -not $hRow.Contains($hn)) { $hRow[$hn] = $b.Name } } }
    foreach ($o in $rowObjs) { foreach ($at in @('OnBeforePrint', 'OnAfterPrint', 'OnAfterData')) { $hn = $o.El.GetAttribute($at); if ($hn -and -not $hRow.Contains($hn)) { $hRow[$hn] = $o.Name } } }
    $sqScr = New-Object System.Collections.ArrayList
    foreach ($hn in $hRow.Keys) {
        $body = [regex]::Replace((Get-FrScriptProc $script $hn), '//[^\r\n]*', '')
        $k = ([regex]::Matches($body, '(?i)\bsqlexp\s*\(')).Count
        if ($k) { [void]$sqScr.Add(@{ Proc = $hn; N = $k; Tag = $hRow[$hn]; Body = $body }) }
    }
    $nScr = 0; foreach ($x in $sqScr) { $nScr += $x.N }
    if ($sqRow.Count -gt 0 -or $nScr -gt 0) {
        $byT = @{}
        foreach ($o in $sqRow) { $f = Get-FrSqlField ([regex]::Match([string]$o.Text, '\[([^\[\]]+)\]').Groups[1].Value); $t = $(if ($f) { $f.Table } else { '?' }); if (-not $byT.ContainsKey($t)) { $byT[$t] = New-Object System.Collections.ArrayList }; [void]$byT[$t].Add($(if ($f) { $f.Field } else { $o.Name })) }
        $same = @($byT.Keys | Where-Object { $byT[$_].Count -ge 2 } | ForEach-Object { "$($byT[$_].Count) puta $_ ($($byT[$_] -join ', '))" })
        $n = $sqRow.Count + $nScr
        $where = @()
        if ($sqRow.Count) { $where += "$($sqRow.Count) u poljima" }
        if ($nScr) { $where += "$nScr u skripti ($(@($sqScr | ForEach-Object { $_.Proc }) -join ', '))" }
        $txt = "Svaki sqlexp šalje poseban upit bazi kad se ispisuje, a ovi se izvršavaju za svaku stavku ($($where -join ', ')): $n $(if ($n -eq 1) { 'upit' } else { 'upita' }) po stavci, za 100 stavki $($n * 100) (gruba procjena $([Math]::Round($n * 100 * 2 / 1000.0, 1))-$([Math]::Round($n * 100 * 5 / 1000.0, 1)) s samo na upite, na lokalnoj mreži)."
        if ($same.Count) { $txt += " Isti red se čita više puta: $($same -join '; ')." }
        $glue = @($sqRow | Where-Object { [string]$_.Text -match "'''\s*\+" }).Count + @($sqScr | Where-Object { $_.Body -match "'''\s*\+" -and $_.Body -notmatch 'CerSqlStr' }).Count
        if ($glue) { $txt += " Usput: šifra se lijepi u tekst upita, pa bi šifra sa apostrofom (') oborila upit." }
        $fx = $(if ($n -ge 2) { 'Najveća ušteda: spoji upite u jedan (jedan sqlexp koji vrati sve što treba) ili traži da Pantheonov upit oblika već donese ta polja; podatak koji ne treba - sakrij (Kolone i polja).' }
                else { 'Jedan upit po stavci je najmanje što se može sa sqlexp; bez njega samo ako Pantheonov upit oblika već donese ta polja.' })
        & $add $(if ($n -ge 2) { 'H' } else { 'M' }) 'PDF i Excel' "$n $(if ($n -eq 1) { 'SQL upit' } else { 'SQL upita' }) (sqlexp) za svaku stavku" $txt $fx (@($sqRow | ForEach-Object { $_.Name }) + @($sqScr | ForEach-Object { $_.Tag })) ''
    } else { & $add 'OK' 'PDF i Excel' 'Nema SQL upita (sqlexp) po stavci' 'Podaci stavki dolaze iz Pantheonovog skupa podataka - bez dodatnih upita za svaku stavku.' '' @() '' }
    if ($sqOther -gt 0) {
        & $add 'L' 'PDF i Excel' "$sqOther SQL upita van stavki" 'Polja sa sqlexp u zaglavlju, podnožju ili zbiru: upit ide jednom po strani ili dokumentu - jeftino.' '' @($sqAll | Where-Object { $sqRow -notcontains $_ } | ForEach-Object { $_.Name }) ''
    }
    # 2) slike po stavci
    $picRow = @($rowObjs | Where-Object { $_.Kind -eq 'PIC' })
    if ($picRow.Count) {
        $load = @($picRow | Where-Object { $script -match ('(?i)dlLoadProductImage\s*\(\s*' + [regex]::Escape($_.Name) + '\b') -or $_.El.GetAttribute('DataField') })
        & $add 'M' 'PDF i Excel' "$($picRow.Count) slika za svaku stavku" ("Za svaku stavku se $(if ($load.Count) { 'iz baze čita i ' })crta slika$(if ($load.Count) { ' artikla' }). PDF raste sa svakom slikom (koliko - zavisi od veličine slike u Pantheonu), kodiranje slika je najsporiji dio PDF-a, a izvoz u Excel svaku sliku ubacuje posebno.") `
            'Ako slika nije potrebna na ovom dokumentu, sakrij je (Kolone i polja → Redovi ispod stavke). Za katalog: neka slike u Pantheonu budu umjerene veličine (npr. do 800 px).' @($picRow | ForEach-Object { $_.Name }) ''
    } else { & $add 'OK' 'PDF i Excel' 'Nema slika po stavci' 'Slike (ako ih ima) su u zaglavlju ili podnožju - crtaju se jednom po strani.' '' @() '' }
    # 3) ugradjene slike (Picture.PropData) - velicina
    $big = New-Object System.Collections.ArrayList
    foreach ($o in $all) {
        if ($o.Kind -ne 'PIC') { continue }
        $pd = $o.El.GetAttribute('Picture.PropData'); if (-not $pd) { continue }
        $kb = [Math]::Round(($pd.Length / 2) / 1024.0)
        if ($kb -ge 150) { [void]$big.Add(@{ N = $o.Name; KB = $kb }) }
    }
    if ($big.Count) {
        & $add 'M' 'PDF' "Velika slika ugrađena u oblik ($(@($big | ForEach-Object { "$($_.N) $($_.KB) KB" }) -join ', '))" 'Slika ugrađena u oblik (npr. logo) ide u svaki PDF; velika slika usporava otvaranje i slanje PDF-a, a u zaglavlju strane se crta na svakoj strani.' `
            'Smanji sliku prije ugradnje (logo: PNG širine do oko 600 px je dovoljan za štampu).' @($big | ForEach-Object { $_.N }) ''
    }
    # 4) RTF po stavci
    $rtf = @($rowObjs | Where-Object { $_.Type -eq 'TfrxRichView' })
    if ($rtf.Count) {
        & $add 'M' 'PDF i Excel' "$($rtf.Count) RTF polja za svaku stavku" 'RTF polje (TfrxRichView, npr. napomena) se za svaku stavku obrađuje kroz Windowsov RichEdit - sporije od običnog teksta. U Excelu od njega ostaje samo tekst.' `
            'Ako napomena nema formatiranja (podebljano, boje), običan tekst je brži: polje TfrxMemoView sa istim podatkom.' @($rtf | ForEach-Object { $_.Name }) ''
    }
    # 5) podtabele za svaku stavku
    if ($hasMaster -and $nested.Count) {
        $nm = @($nested | ForEach-Object { "$($_.Name)$(if ($_.El.GetAttribute('DataSetName')) { ' (' + $_.El.GetAttribute('DataSetName') + ')' })" })
        & $add $(if ($nested.Count -ge 2) { 'M' } else { 'L' }) 'PDF i Excel' "$($nested.Count) podtabele za svaku stavku" ("Za svaku stavku FastReport prolazi kroz $($nested.Count) dodatna skupa podataka: $($nm -join ', '). I kad su prazni, provjeravaju se za svaku stavku.") `
            'Ako ovaj dokument ne koristi te podatke (npr. sastavnicu ili doplate), isključi te trake (Visible="False" na traci).' @($nested | ForEach-Object { $_.Name }) ''
    }
    # 6) skripte po stavci (+ prazne procedure, trake visine 0)
    $evRow = 0; $evTags = New-Object System.Collections.ArrayList
    foreach ($b in $rowBands) { foreach ($a in @('OnBeforePrint', 'OnAfterPrint', 'OnAfterCalcHeight')) { if ($b.El.GetAttribute($a)) { $evRow++; [void]$evTags.Add($b.Name) } } }
    foreach ($o in $rowObjs) { foreach ($a in @('OnBeforePrint', 'OnAfterPrint', 'OnAfterData')) { if ($o.El.GetAttribute($a)) { $evRow++; [void]$evTags.Add($o.Name) } } }
    $empty = @([regex]::Matches($script, '(?is)procedure\s+(\w+)\s*\([^)]*\)\s*;\s*begin\s*end\s*;') | ForEach-Object { $_.Groups[1].Value })
    $zero = @($rowBands | Where-Object { $_.Height -le 0.01 -and $_.El.GetAttribute('OnBeforePrint') } | ForEach-Object { $_.Name })
    if ($evRow -gt 0) {
        $t = "PascalScript se izvršava za svaku stavku: $evRow poziva (OnBeforePrint i sl.), za 100 stavki $($evRow * 100)." + $(if ($script -match 'CallQRBeforeBandPrint') { ' Većina zove i Pantheon (CallQRBeforeBandPrint) - to je uobičajeno za Pantheonove oblike.' } else { '' })
        $parts = @($(if ($empty.Count) { 'prazne procedure: ' + ($empty -join ', ') }), $(if ($zero.Count) { 'trake visine 0 sa skriptom: ' + ($zero -join ', ') })) | Where-Object { $_ }
        $fx = $(if ($parts) { 'Može se očistiti: ' + ($parts -join '; ') + '.' } else { 'Uobičajeno; skripta je kratka.' })
        & $add $(if ($evRow -gt 10) { 'M' } else { 'L' }) 'PDF i Excel' "$evRow skripti za svaku stavku" $t $fx @($evTags | Select-Object -Unique) ''
    }
    # 7) dva prolaza
    if ($text -match '\[TotalPages#\]|TotalPages#') {
        $dp = $rep.Doc.DocumentElement.GetAttribute('EngineOptions.DoublePass')
        & $add 'M' 'PDF i Excel' 'Strana x / y traži dva prolaza' ("Za ukupan broj strana ([TotalPages#]) FastReport izvještaj računa dvaput: prvo broji strane, pa ispisuje. $(if ($dp -eq 'True') { 'Uključeno u obliku (DoublePass).' } else { 'U obliku nije uključeno - ako ga Pantheon ne uključi, umjesto ukupnog broja piše 0.' })") `
            'Ako ukupan broj strana nije potreban, "Strana [Page#]" je jedan prolaz - kod dugih dokumenata i do 2× brže.' @($vis | Where-Object { [string]$_.Text -match 'TotalPages#' } | ForEach-Object { $_.Name }) ''
    } else { & $add 'OK' 'PDF i Excel' 'Jedan prolaz' 'Oblik ne traži ukupan broj strana ([TotalPages#]) - izvještaj se računa jednom.' '' @() '' }
    # 8) Excel: mreza od ivica (prva strana, vidljiva polja)
    $p0 = @(); if ($rep.Pages.Count) { $p0 = @($rep.Pages[0].Bands | Where-Object { $_.Visible } | ForEach-Object { $_.Objs } | Where-Object { $_.Visible -and $_.Kind -ne 'LINE' }) }
    $gs = Get-FrGridStat $p0 3
    $extra = $gs.Edges - $gs.Groups
    $tabs = Get-FrTables $rep
    $al = $(if ($tabs.Count -and $null -ne $tabs[0].Head) { Get-FrAlignPlan $tabs[0] } else { @() })
    if ($extra -ge 5) {
        $ex = ''
        if ($al.Count) { $a0 = $al[0]; $ex = " (npr. $($a0.Name): ivica $([Math]::Round($a0.From, 1)) px, zaglavlje $([Math]::Round($a0.To, 1)) px)" }
        & $add $(if ($extra -ge 15) { 'M' } else { 'L' }) 'Excel' "Excel: oko $([Math]::Max(1, $gs.Edges - 1)) kolona umjesto $([Math]::Max(1, $gs.Groups - 1))" ("Izvoz u Excel pravi kolone od svih ivica polja. Ivice koje se razilaze za 0,5-3 px$ex daju uske pomoćne kolone i spojene ćelije - tabela se teže sortira i filtrira.") `
            $(if ($al.Count) { "Poravnaj u kodu: $($al.Count) polja tabele (stavke, zbirovi) dobiju ivice svog natpisa iz zaglavlja - mijenja se samo Left / Width." } else { 'Poravnaj ivice polja koja su jedno ispod drugog (iste Left i Width).' }) @($al | ForEach-Object { $_.Name }) $(if ($al.Count) { 'ALIGN' } else { '' })
    } else { & $add 'OK' 'Excel' 'Excel: ivice polja se poklapaju' "Polja prve strane daju $([Math]::Max(1, $gs.Groups - 1)) kolona bez uskih pomoćnih - tabela u Excelu ostaje čista." '' @() '' }
    # 9) fontovi
    $fonts = @($vis | Where-Object { $_.Kind -eq 'MEMO' -and $null -ne $_.Font } | ForEach-Object { [string]$_.Font.Name } | Where-Object { $_ } | Sort-Object -Unique)
    $odd = @($fonts | Where-Object { -not $PrnFonts.Contains($_) -and $_ -notmatch '^(Microsoft Sans Serif|MS Sans Serif|Courier New|Lucida Console|Consolas|Segoe UI( Semibold| Light| Black)?|Arial( Narrow| Black)?|Wingdings|Symbol)$' })
    if ($fonts.Count -gt 4) { & $add 'L' 'PDF' "$($fonts.Count) fontova u obliku" "PDF ugrađuje svaki font posebno (samo slova koja se koriste): $($fonts -join ', ')." 'Dva fonta (tekst i naslov) su dovoljna; manje fontova = manji PDF.' @() '' }
    if ($odd.Count) { & $add 'L' 'PDF' "Font koji nije standardan: $($odd -join ', ')" 'Ako ga nema na računaru koji štampa, Windows ga zamijeni drugim - prelom i širina teksta se mijenjaju.' 'Koristi Windows font (Segoe UI, Calibri, Tahoma, Arial...) ili ga instaliraj na sve računare.' @($vis | Where-Object { $_.Kind -eq 'MEMO' -and $odd -contains [string]$_.Font.Name } | Select-Object -First 8 | ForEach-Object { $_.Name }) '' }
    # 10) nekoristeni dataseti, sakriveni objekti
    $dsets = @([regex]::Matches($text, '<item\s+DataSet="[^"]*"\s+DataSetName="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
    $unused = @($dsets | Where-Object { ([regex]::Matches($text, '(?<![\w])' + [regex]::Escape($_) + '(?![\w])')).Count -le 2 })   # u spisku 2 puta (DataSet i DataSetName)
    if ($unused.Count) { & $add 'L' 'PDF i Excel' "$($unused.Count) skupa podataka se ne koristi u obliku" "Navedeni su u obliku, a nijedno polje ih ne čita: $($unused -join ', '). Vjerovatno ih Pantheon i dalje priprema." 'Bez veće uštede; samo da znaš da nisu potrebni ovom obliku.' @() '' }
    $hid = @($all | Where-Object { -not $_.Visible }).Count
    # ocjena
    $score = 100
    foreach ($it in $items) { $score -= $(switch ($it.Sev) { 'H' { 25 } 'M' { 10 } 'L' { 3 } default { 0 } }) }
    $score = [Math]::Max(5, $score)
    $lvl = $(if ($score -ge 80) { 'lagan' } elseif ($score -ge 50) { 'umjeren' } else { 'težak' })      # koliko posla po stavci, ne vrijeme
    $per = @()
    if ($sqRow.Count + $nScr) { $per += "$(($sqRow.Count + $nScr) * 100) SQL upita" }
    if ($picRow.Count) { $per += "$($picRow.Count * 100) slika" }
    if ($rtf.Count) { $per += "$($rtf.Count * 100) RTF polja" }
    if ($hasMaster -and $nested.Count) { $per += "$($nested.Count * 100) prolaza kroz podtabele" }
    if ($evRow) { $per += "$($evRow * 100) poziva skripte" }
    $sum = $(if ($per.Count) { "Za dokument sa 100 stavki: $($per -join ', ')." } else { 'Po stavci nema skupih radnji (upiti, slike, RTF).' })
    $metrics = [ordered]@{ 'Objekata' = "$($all.Count) (vidljivih $($vis.Count), sakrivenih $hid)"; 'Traka' = "$nBands (sa podacima $nData)"; 'Polja po stavci' = "$($rowObjs.Count)"
                           'Fontova' = "$($fonts.Count)"; 'Kod' = "$([Math]::Round($bytes / 1024.0, 1)) KB"; 'Excel kolone' = "$([Math]::Max(1, $gs.Edges - 1)) (poravnato $([Math]::Max(1, $gs.Groups - 1)))" }
    $order = @{ H = 0; M = 1; L = 2; OK = 3 }
    $sorted = @($items | Sort-Object @{ Expression = { $order[$_.Sev] } })
    return @{ Score = $score; Level = $lvl; Sum = $sum; Metrics = $metrics; Items = $sorted; Grid = $gs; Align = $al }
}
# poravnanje polja tabele po natpisu iz zaglavlja (Excel): stavke i zbirovi kolone dobiju Left / Width natpisa (razlika do 6 px)
function Get-FrAlignPlan($tab) {
    $out = New-Object System.Collections.ArrayList
    foreach ($c in $tab.Cols) {
        if ($c.Heads.Count -eq 0) { continue }
        $h = $c.Heads[0]
        foreach ($o in @($c.Data) + @($c.Foot)) {
            $dl = [Math]::Abs($o.L - $h.L); $dr = [Math]::Abs(($o.L + $o.W) - ($h.L + $h.W))
            if (($dl -gt 0.05 -or $dr -gt 0.05) -and $dl -le 6 -and $dr -le 6) { [void]$out.Add(@{ Name = $o.Name; From = $(if ($dl -gt 0.05) { $o.L } else { $o.L + $o.W }); To = $(if ($dl -gt 0.05) { $h.L } else { $h.L + $h.W }); L = $h.L; W = $h.W }) }
        }
    }
    return , @($out)
}
function Convert-FrAlign([string]$text, $plan) {
    $ed = @{}
    foreach ($a in $plan) { $ed[$a.Name] = [ordered]@{ Left = ([Math]::Round($a.L, 6)).ToString('0.######', $FrInv); Width = ([Math]::Round($a.W, 6)).ToString('0.######', $FrInv) } }
    return Set-FrAttrs $text $ed
}

# ---------- 4.8.2: analiza koda za stampu (kako ce oblik izgledati na papiru) - samo citanje koda ----------
# Geometrija je u pikselima FastReporta (96 na inc; 1 mm = 3,7795 px). Provjerava se ono sto se iz koda moze znati: papir i margine, polja
# van podrucja za stampu, tekst koji ne staje, preklapanja, sitna i blijeda slova, fontovi, ponavljanje zaglavlja tabele, slike, polja
# koja su u pregledu a ne stampaju se. Sta Pantheon ukljucuje / iskljucuje pri ispisu i stvarne podatke analiza ne vidi.
$FrMm = 96.0 / 25.4
$FrPapers = @(@('A4', 210, 297), @('A5', 148, 210), @('A3', 297, 420), @('A6', 105, 148), @('B5', 176, 250), @('Letter', 215.9, 279.4), @('Legal', 215.9, 355.6), @('DL koverta', 110, 220), @('C5 koverta', 162, 229))
# sirine slova Ariala (1/1000 visine slova, znakovi 32-126) - rezerva kad mjerenje fontom nije moguce
$FrArialW = @(278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015,
              667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333,
              556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584)
$FrMeasure = @{ G = $null; Fmt = $null; Fonts = @{}; Off = $false; Installed = $null }
# sirina teksta u px za visinu slova $E (px)
function Get-FrTextW([string]$s, [string]$font, [double]$E, [bool]$bold) {
    if (-not $s) { return 0.0 }
    $m = $FrMeasure
    if (-not $m.Off) {
        try {
            if ($null -eq $m.G) {
                $bmp = New-Object System.Drawing.Bitmap(4, 4); $bmp.SetResolution(96, 96); $m.Bmp = $bmp; $m.G = [System.Drawing.Graphics]::FromImage($bmp)
                $m.Fmt = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic)
                $m.Fmt.FormatFlags = $m.Fmt.FormatFlags -bor [System.Drawing.StringFormatFlags]::MeasureTrailingSpaces -bor [System.Drawing.StringFormatFlags]::NoWrap
            }
            $k = "$font|$bold"
            if (-not $m.Fonts.ContainsKey($k)) { $m.Fonts[$k] = New-Object System.Drawing.Font($font, [single]100, $(if ($bold) { [System.Drawing.FontStyle]::Bold } else { [System.Drawing.FontStyle]::Regular }), [System.Drawing.GraphicsUnit]::Pixel) }
            return [double]$m.G.MeasureString($s, $m.Fonts[$k], 1000000, $m.Fmt).Width * $E / 100.0
        } catch { $m.Off = $true }
    }
    $w = 0.0
    foreach ($ch in $s.Normalize([Text.NormalizationForm]::FormD).ToCharArray()) {
        $c = [int]$ch
        if ($c -ge 0x300 -and $c -le 0x36F) { continue }
        $w += $(if ($c -ge 32 -and $c -le 126) { $FrArialW[$c - 32] } else { 556 })
    }
    $f = $(switch -Regex ($font) { '^(?i)Verdana' { 1.16 } '^(?i)Segoe UI' { 1.0 } '^(?i)Calibri' { 0.9 } '^(?i)Times' { 0.9 } '^(?i)Arial Narrow' { 0.82 } default { 1.0 } })
    return $w * $E / 1000.0 * $f * $(if ($bold) { 1.06 } else { 1.0 })
}
# broj redova teksta u polju sirine $avail (prelom po rijecima); Over = najsira rijec koja ne staje (px preko)
function Measure-FrLines([string]$t, [string]$font, [double]$E, [bool]$bold, [double]$avail, [bool]$wrap) {
    $n = 0; $mx = 0.0; $over = 0.0
    $sp = Get-FrTextW ' ' $font $E $bold
    foreach ($para in ($t -split "`r`n|`n|`r")) {
        $w = Get-FrTextW $para $font $E $bold
        if ($w -gt $mx) { $mx = $w }
        if (-not $wrap -or $w -le $avail + 0.5) { $n++; continue }
        $line = 0.0; $k = 1
        foreach ($word in ($para -split ' ')) {
            $ww = Get-FrTextW $word $font $E $bold
            if ($ww -gt $avail + 0.5) { $over = [Math]::Max($over, $ww - $avail) }
            if ($line -gt 0 -and $line + $sp + $ww -gt $avail + 0.5) { $k++; $line = $ww } else { $line += $(if ($line -gt 0) { $sp } else { 0 }) + $ww }
        }
        $n += $k
    }
    return @{ N = $n; W = $mx; Over = $over }
}
# instalirani fontovi racunara (ime -> $true); $null kad se ne mogu procitati
function Get-FrInstalledFonts {
    if ($null -ne $FrMeasure.Installed) { return $FrMeasure.Installed }
    $h = @{}
    try { $ic = New-Object System.Drawing.Text.InstalledFontCollection; foreach ($f in $ic.Families) { $h[$f.Name.ToLowerInvariant()] = $true }; $ic.Dispose() } catch { return $null }
    if ($h.Count -eq 0) { return $null }
    $FrMeasure.Installed = $h
    return $h
}
function Get-FrLum([string]$hex) {
    $h = $hex.TrimStart('#'); $r = 0.0; $k = @(0.2126, 0.7152, 0.0722)
    for ($i = 0; $i -lt 3; $i++) { $v = [Convert]::ToInt32($h.Substring($i * 2, 2), 16) / 255.0; $v = $(if ($v -le 0.03928) { $v / 12.92 } else { [Math]::Pow(($v + 0.055) / 1.055, 2.4) }); $r += $k[$i] * $v }
    return $r
}
function Get-FrContrast([string]$a, [string]$b) { $x = Get-FrLum $a; $y = Get-FrLum $b; if ($x -lt $y) { $z = $x; $x = $y; $y = $z }; return ($x + 0.05) / ($y + 0.05) }
# velicina ugradjene slike u tackama (PNG, JPEG, GIF, BMP) - bez ucitavanja slike
function Get-FrPicSize([byte[]]$b) {
    if ($null -eq $b -or $b.Length -lt 26) { return $null }
    if ($b[0] -eq 0x89 -and $b[1] -eq 0x50) { return @{ W = ($b[16] * 16777216 + $b[17] * 65536 + $b[18] * 256 + $b[19]); H = ($b[20] * 16777216 + $b[21] * 65536 + $b[22] * 256 + $b[23]) } }
    if ($b[0] -eq 0x47 -and $b[1] -eq 0x49) { return @{ W = $b[6] + 256 * $b[7]; H = $b[8] + 256 * $b[9] } }
    if ($b[0] -eq 0x42 -and $b[1] -eq 0x4D) { return @{ W = [Math]::Abs([BitConverter]::ToInt32($b, 18)); H = [Math]::Abs([BitConverter]::ToInt32($b, 22)) } }
    if ($b[0] -eq 0xFF -and $b[1] -eq 0xD8) {
        $i = 2
        while ($i + 9 -lt $b.Length) {
            if ($b[$i] -ne 0xFF) { $i++; continue }
            $t = $b[$i + 1]
            if ($t -eq 0xFF) { $i++; continue }
            if ($t -ge 0xC0 -and $t -le 0xCF -and $t -ne 0xC4 -and $t -ne 0xC8 -and $t -ne 0xCC) { return @{ H = $b[$i + 5] * 256 + $b[$i + 6]; W = $b[$i + 7] * 256 + $b[$i + 8] } }
            if ($t -eq 0x01 -or ($t -ge 0xD0 -and $t -le 0xD9)) { $i += 2; continue }
            $i += 2 + $b[$i + 2] * 256 + $b[$i + 3]
        }
    }
    return $null
}
# ide li objekat na papir: Printable="False" ili Visibility bez vsPrint (bitovi 1 = pregled, 2 = izvoz, 4 = stampa)
function Test-FrPrinted($el) {
    if ($el.GetAttribute('Printable') -eq 'False') { return $false }
    $v = $el.GetAttribute('Visibility')
    if (-not $v) { return $true }
    $n = 0
    if ([int]::TryParse($v, [ref]$n)) { return [bool]($n -band 4) }
    return ($v -match 'vsPrint')
}
function Join-FrNames($names, [int]$max = 6) {
    $u = @($names | Where-Object { $_ } | Select-Object -Unique)
    return (@($u | Select-Object -First $max) -join ', ') + $(if ($u.Count -gt $max) { " i još $($u.Count - $max)" } else { '' })
}
# 1 polje, 2-4 polja, 5+ polja (i 21 polje, 22 polja ...)
function Get-FrPl([int]$n, [string]$one, [string]$few, [string]$many) {
    $a = $n % 10; $b = $n % 100
    if ($a -eq 1 -and $b -ne 11) { return "$n $one" }
    if ($a -ge 2 -and $a -le 4 -and ($b -lt 12 -or $b -gt 14)) { return "$n $few" }
    return "$n $many"
}
# analiza za stampu: isti oblik rezultata kao Get-FrPerf (@{ Score; Level; Sum; Metrics; Items })
function Get-FrPrint([string]$text, $rep) {
    $items = New-Object System.Collections.ArrayList
    $add = { param($sev, $for, $title, $txt, $fix, $tags, $act) [void]$items.Add(@{ Sev = $sev; For = $for; Title = $title; Text = $txt; Fix = $fix; Tags = @($tags | Where-Object { $_ } | Select-Object -Unique); Act = [string]$act }) }
    $script = [string]$rep.Script
    $mm = { param([double]$px) return [Math]::Round($px / $FrMm, 1) }
    # strane koje se stampaju; podizvjestaji (TfrxSubreport Page=...) se crtaju unutar druge strane
    $sub = @{}
    foreach ($pg in $rep.Pages) { foreach ($b in $pg.Bands) { foreach ($o in $b.Objs) { if ($o.Type -eq 'TfrxSubreport') { $pn = $o.El.GetAttribute('Page'); if ($pn) { $sub[$pn] = $true } } } } }
    $pages = @($rep.Pages | Where-Object { $_.El.GetAttribute('Visible') -ne 'False' -and $_.Bands.Count -gt 0 })
    $main = @($pages | Where-Object { -not $sub.ContainsKey([string]$_.Name) })
    if ($main.Count -eq 0) { $main = @($pages) }
    if ($pages.Count -eq 0) {
        & $add 'H' 'Štampa' 'Nema šta da se štampa' 'Oblik nema nijednu vidljivu stranu sa trakama.' 'Provjeri Visible na stranama oblika.' @() ''
        return @{ Score = 0; Level = 'nije za štampu'; Sum = 'Nema vidljive strane.'; Metrics = [ordered]@{}; Items = @($items) }
    }
    $p0 = $main[0]
    $roll = ($p0.W -le 90 -or $p0.H -gt 600)
    # ---- 1) papir i margine
    $paperName = {
        param($pg)
        foreach ($x in $FrPapers) {
            if ([Math]::Abs($pg.W - $x[1]) -le 2 -and [Math]::Abs($pg.H - $x[2]) -le 2) { return "$($x[0]) uspravno" }
            if ([Math]::Abs($pg.W - $x[2]) -le 2 -and [Math]::Abs($pg.H - $x[1]) -le 2) { return "$($x[0]) položeno" }
        }
        return ''
    }
    $pn0 = & $paperName $p0
    if (-not $pn0 -and -not $roll -and -not $rep.Dmp) {
        & $add 'M' 'Papir' "Papir $($p0.W) × $($p0.H) mm nije standardan" 'Štampač za nepoznat format obično traži ručno ubacivanje papira ili sam smanji / isiječe stranu.' 'Postavi A4 (PaperWidth="210" PaperHeight="297" PaperSize="9"), osim ako se oblik zaista štampa na taj papir.' @() ''
    }
    $fmts = @($main | ForEach-Object { & $paperName $_ } | Select-Object -Unique)
    if ($fmts.Count -gt 1) { & $add 'L' 'Papir' 'Strane imaju različit format' "U istom obliku: $(($fmts | ForEach-Object { if ($_) { $_ } else { 'nestandardan' } }) -join ', ')." 'U redu ako je namjerno; štampač mora imati oba papira.' @() '' }
    if (-not $roll -and -not $rep.Dmp) {
        $lo = @()
        foreach ($x in @(@('lijeva', $p0.ML), @('desna', $p0.MR), @('gornja', $p0.MT), @('donja', $p0.MB))) { if ([double]$x[1] -lt 4.2) { $lo += "$($x[0]) $([Math]::Round([double]$x[1], 1)) mm" } }
        if ($lo.Count) { & $add 'M' 'Papir' "Premala margina: $($lo -join ', ')" 'Većina laserskih štampača ne štampa zadnja 4-5 mm uz ivicu papira, pa se tu dio teksta ili linije izgubi.' 'Margina najmanje 5 mm (naš stil: 8 mm lijevo i desno, 10 mm gore i dolje).' @() '' }
    }
    # ---- prolaz kroz objekte
    $offH = New-Object System.Collections.ArrayList; $gone = New-Object System.Collections.ArrayList; $offM = New-Object System.Collections.ArrayList; $below = New-Object System.Collections.ArrayList
    $cutH = New-Object System.Collections.ArrayList; $cutM = New-Object System.Collections.ArrayList; $longCut = New-Object System.Collections.ArrayList; $stretchNo = New-Object System.Collections.ArrayList
    $numCut = New-Object System.Collections.ArrayList; $ovl = New-Object System.Collections.ArrayList; $cover = New-Object System.Collections.ArrayList
    $tiny = New-Object System.Collections.ArrayList; $inv = New-Object System.Collections.ArrayList; $pale = New-Object System.Collections.ArrayList; $gray = New-Object System.Collections.ArrayList
    $hair = New-Object System.Collections.ArrayList; $noPrn = New-Object System.Collections.ArrayList; $pushed = New-Object System.Collections.ArrayList
    $picLow = New-Object System.Collections.ArrayList; $picBad = New-Object System.Collections.ArrayList; $bars = New-Object System.Collections.ArrayList
    $fonts = @{}; $sizes = @{}; $names = @{}; $dark = 0.0; $nVis = 0; $nHid = 0; $hidKb = 0.0; $hidPics = New-Object System.Collections.ArrayList
    foreach ($pg in $rep.Pages) { foreach ($b in $pg.Bands) { foreach ($x in @($b) + @($b.Objs)) { if ($x.Name) { $names[$x.Name] = 1 + [int]$names[$x.Name] } } } }
    foreach ($pg in $pages) {
        $CW = ($pg.W - $pg.ML - $pg.MR) * $FrMm                                  # sirina za stampu
        $MRp = $pg.MR * $FrMm; $MLp = $pg.ML * $FrMm; $safe = 4.2 * $FrMm
        $isMain = -not $sub.ContainsKey([string]$pg.Name)
        $rowSet = Get-FrRowBands $pg
        foreach ($b in $pg.Bands) {
            foreach ($o in $b.Objs) {
                if ($o.Kind -eq 'PIC' -and (-not $o.Visible -or -not $b.Visible)) { $pd = $o.El.GetAttribute('Picture.PropData'); if ($pd.Length -gt 40000) { $hidKb += $pd.Length / 2048.0; [void]$hidPics.Add($o.Name) } }
                if (-not $o.Visible) { $nHid++ }
            }
            if (-not $b.Visible) { continue }
            $isRow = $rowSet.ContainsKey([string]$b.Name)
            $bStr = ($b.El.GetAttribute('Stretched') -eq 'True')
            $vis = New-Object System.Collections.ArrayList
            foreach ($o in $b.Objs) {
                if (-not $o.Visible) { continue }
                if (-not (Test-FrPrinted $o.El)) { [void]$noPrn.Add($o); continue }
                [void]$vis.Add($o)
            }
            $nVis += $vis.Count
            # podrucje koje tekst stvarno zauzima: natpis u jednom redu je uzi od svog polja (npr. "Za placanje" u traci pune sirine)
            $ink = @{}
            foreach ($o in $vis) {
                if ($o.Kind -ne 'MEMO') { continue }
                $a = @{ L = $o.L; R = $o.L + $o.W; T = $o.T; B = $o.T + $o.H }
                $t = [string]$o.Text
                if ($t.Trim() -and $t.Trim() -ine $o.Name -and $t -notmatch '\[' -and $t.Trim() -notmatch '[\r\n]' -and $o.Rot -eq 0) {
                    $fr = Get-FrFontRaw $o.El
                    $w = (Get-FrTextW $t.Trim() $fr.Name (Get-FrEmPx $fr.H) ([bool]($fr.Style -band 1))) + 2 * (Get-FrNum $o.El 'GapX' 2)
                    if ($w -lt $o.W) { switch ($o.HA) { 'haRight' { $a.L = $a.R - $w } 'haCenter' { $m = ($a.L + $a.R) / 2; $a.L = $m - $w / 2; $a.R = $m + $w / 2 } default { $a.R = $a.L + $w } } }
                }
                $ink[$o.Name] = $a
            }
            $filled = New-Object System.Collections.ArrayList                      # vec nacrtane podloge (redoslijed u kodu = redoslijed crtanja)
            for ($i = 0; $i -lt $vis.Count; $i++) {
                $o = $vis[$i]
                $txt = $(if ($o.Kind -eq 'MEMO') { [string]$o.Text } else { '' }); $has = [bool]$txt.Trim()
                $draws = ($has -or $o.Kind -ne 'MEMO' -or $o.Fill -or $o.Typ -gt 0)
                $al = $o.El.GetAttribute('Align')
                # 2) van podrucja za stampu (Align racuna polozaj pri ispisu; podizvjestaj se crta na mjestu gdje je umetnut)
                if ($draws -and $isMain -and -not $roll -and -not $o.AutoW -and @('baRight', 'baWidth', 'baClient', 'baCenter') -notcontains $al) {
                    $r = $b.Left + $o.L + $(if ($o.Kind -eq 'LINE') { [Math]::Max(0.0, $o.W) } else { $o.W }) - $CW; $l = -($b.Left + $o.L)
                    if ($al -eq 'baLeft') { $l = 0 }
                    if ($b.Left + $o.L + $o.W -le -$MLp + 1 -or $b.Left + $o.L -ge $CW + $MRp - 1) { [void]$gone.Add($o) }      # cijelo van papira: ne vidi se (obicno namjerno)
                    elseif ($r -gt [Math]::Max(1.5, $MRp - $safe) -or $l -gt [Math]::Max(1.5, $MLp - $safe)) { [void]$offH.Add(@{ O = $o; D = [Math]::Max($r, $l); S = $(if ($r -ge $l) { 'desno' } else { 'lijevo' }) }) }
                    elseif ($r -gt 2.5 -or $l -gt 2.5) { [void]$offM.Add(@{ O = $o; D = [Math]::Max($r, $l) }) }
                }
                # 3) ispod trake koja se ne rasteze
                if ($draws -and -not $bStr -and $b.Height -gt 0.5 -and $o.Kind -ne 'LINE' -and $o.T + $o.H -gt $b.Height + 2.5) { [void]$below.Add(@{ O = $o; B = $b; D = $o.T + $o.H - $b.Height }) }
                if ($o.Kind -eq 'BAR' -and $o.H -lt 5 * $FrMm) { [void]$bars.Add($o) }
                if ($o.Kind -eq 'LINE' -or $o.Typ -gt 0) {
                    if ($o.FC -and $o.FW -gt 0 -and $o.FW -lt 0.5) { [void]$hair.Add($o) }
                    elseif ($o.FC -and $o.Typ -gt 0 -and (Get-FrContrast $o.FC '#FFFFFF') -lt 1.15 -and $o.FC -ne '#FFFFFF') { [void]$hair.Add($o) }
                }
                if ($o.Kind -eq 'PIC' -and $null -ne $o.Pic) {
                    $ps = Get-FrPicSize $o.Pic
                    if ($null -ne $ps -and $ps.W -gt 0 -and $ps.H -gt 0 -and $o.W -gt 4 -and $o.H -gt 4) {
                        $keep = ($o.El.GetAttribute('KeepAspectRatio') -ne 'False'); $str = ($o.El.GetAttribute('Stretched') -ne 'False')
                        $sc = $(if ($keep) { [Math]::Min($o.W / $ps.W, $o.H / $ps.H) } else { $o.W / $ps.W })
                        $dpi = 96.0 / $sc
                        if ($str -and $dpi -lt 130) { [void]$picLow.Add(@{ O = $o; Dpi = [int]$dpi; S = $ps }) }
                        if ($str -and -not $keep) { $q = ($o.W / $ps.W) / ($o.H / $ps.H); if ($q -gt 1.08 -or $q -lt 0.925) { [void]$picBad.Add($o) } }
                    }
                }
                if ($o.Fill -and $o.Fill -ne '#FFFFFF' -and (Get-FrLum $o.Fill) -lt 0.25 -and $isMain) { $dark += $o.W * $o.H }
                if ($has) {
                    $f = Get-FrFontRaw $o.El; $E = Get-FrEmPx $f.H; $pt = $E * 0.75; $bold = [bool]($f.Style -band 1); $cell = Get-FrFontCell $f.Name
                    $sym = ($f.Name -match $FrFontSkipRx)
                    if (-not $fonts.ContainsKey($f.Name)) { $fonts[$f.Name] = New-Object System.Collections.ArrayList }; [void]$fonts[$f.Name].Add($o.Name)
                    $sizes[[string]$pt] = 1 + [int]$sizes[[string]$pt]
                    if ($pt -lt 6 -and -not $sym -and $txt -match '\w') { [void]$tiny.Add(@{ O = $o; Pt = $pt }) }
                    # 4) boja slova prema podlozi (svoja pozadina, inace zadnja podloga ispod sredine polja, inace bijeli papir)
                    $bg = $o.Fill
                    if (-not $bg) { $cx = $o.L + $o.W / 2; $cy = $o.T + $o.H / 2; for ($q = $filled.Count - 1; $q -ge 0; $q--) { $z = $filled[$q]; if ($cx -ge $z.L -and $cx -le $z.L + $z.W -and $cy -ge $z.T -and $cy -le $z.T + $z.H) { $bg = $z.Fill; break } } }
                    if (-not $bg) { $bg = '#FFFFFF' }
                    $fc = [string]$o.Font.Color; if (-not $fc) { $fc = '#000000' }
                    $cr = Get-FrContrast $fc $bg
                    if ($cr -lt 1.4) { [void]$inv.Add($o) } elseif ($cr -lt 3) { [void]$pale.Add($o) } elseif ($cr -lt 7 -and $fc -ne '#000000' -and $bg -eq '#FFFFFF') { [void]$gray.Add($o) }
                    # 5) tekst staje u polje
                    $gx = Get-FrNum $o.El 'GapX' 2; $gy = Get-FrNum $o.El 'GapY' 1; $ls = Get-FrNum $o.El 'LineSpacing' 2; $cs = Get-FrNum $o.El 'CharSpacing' 0
                    $sm = $o.El.GetAttribute('StretchMode'); $grow = ($bStr -and $sm -eq 'smActualHeight')
                    if ($o.Rot -eq 0 -and -not $sym) {
                        $ph = ($txt.Trim() -ieq $o.Name)                          # tekst = ime polja: sadrzaj upisuje Pantheon po imenu (nepoznat)
                        $dyn = ($ph -or $txt -match '\[')
                        $avail = [Math]::Max(1.0, $o.W - 2 * $gx)
                        if (-not $dyn -and @('baWidth', 'baClient') -notcontains $al) {
                            $ml = Measure-FrLines $txt.TrimEnd() $f.Name $E $bold $avail ($o.Wrap -and -not $o.AutoW)
                            $longest = 0; foreach ($ln in ($txt -split "`r`n|`n|`r")) { $longest = [Math]::Max($longest, $ln.Length) }
                            $wOver = $(if ($o.AutoW) { 0.0 } elseif ($o.Wrap) { $ml.Over } else { $ml.W + $cs * $longest - $avail })
                            $P = $E + $ls
                            $y0 = $(switch ($o.VA) { 'vaCenter' { ($o.H - $ml.N * $P) / 2 } 'vaBottom' { $o.H - $gy - $ml.N * $P } default { $gy } })
                            $bot = $y0 + ($ml.N - 1) * $P + ($cell.A + 0.2) * $E - $o.H; $top = -($y0 + ($cell.A - 0.72) * $E)      # donja ivica slova g, j, p, y; vrh velikih slova
                            $vOver = $(if ($grow) { 0.0 } else { [Math]::Max($bot, $top) })
                            if ($wOver -gt 0.06 * $avail + 1 -or $vOver -gt 0.5 * $E) { [void]$cutH.Add($o) }
                            elseif ($wOver -gt 1.5 -or $vOver -gt 1.2) { [void]$cutM.Add($o) }
                        } elseif ($dyn) {
                            $fld = ''; $fm = [regex]::Matches($txt, '"(\w+)"'); if ($fm.Count) { $fld = $fm[$fm.Count - 1].Groups[1].Value }
                            $isText = ($fld -match '^(?i)(acName\d?|acDescr|acNote|acOpis|acStatement|Naziv\w*|Opis\w*|Napomena\w*)$')
                            if ($isRow -and $isMain -and $isText -and -not $grow) {
                                # naziv artikla od 60 slova je uobicajen; koliko redova staje u polje
                                $cap = $(if ($o.Wrap) { [Math]::Max(1, [int][Math]::Floor(($o.H - 2 * $gy + $ls) / ($E + $ls) + 0.15)) } else { 1 })
                                $chars = [int]($cap * $avail / (Get-FrTextW 'n' $f.Name $E $bold))
                                if ($chars -lt 60 -and -not $o.AutoW) { [void]$longCut.Add(@{ O = $o; N = $chars }) }
                            }
                            if ($sm -eq 'smActualHeight' -and -not $bStr -and $isMain -and $o.Wrap) {
                                $room = $b.Height - $o.T - $o.H                   # slobodno ispod polja: do sljedeceg polja ili kraja trake
                                foreach ($z in $vis) { if ($z.T -ge $o.T + $o.H - 1 -and ([Math]::Min($o.L + $o.W, $z.L + $z.W) - [Math]::Max($o.L, $z.L)) -gt 2) { $room = [Math]::Min($room, $z.T - $o.T - $o.H) } }
                                if ($room -lt 2 * ($E + $ls)) { [void]$stretchNo.Add(@{ O = $o; B = $b }) }
                            }
                            # iznosi: staje li 12.345,67 (stavka) odnosno 1.234.567,89 (zbir)
                            $dk = $o.El.GetAttribute('DisplayFormat.Kind'); $ds = $o.El.GetAttribute('DisplayFormat.FormatStr')
                            $isAmt = ($fld -match '^(?i)an\w*(Price|Value|ForPay|Amount|Sum)\w*$' -and $fld -notmatch '(?i)rebate|rabat|perc|VATRate')
                            if ($isAmt -and -not $o.AutoW -and $dk -eq 'fkNumeric' -and $ds -match '2n$|0[.,]00$' -and $txt.Trim() -match '^\[[^\[\]]*\]$' -and @('baWidth', 'baClient', 'baLeft') -notcontains $al) {
                                $smp = $(if ($isRow) { '12.345,67' } else { '123.456,78' })
                                $need = Get-FrTextW $smp $f.Name $E $bold
                                if ($need -gt $avail + 0.5 -and ($avail -lt $need * 0.97)) { [void]$numCut.Add(@{ O = $o; S = $smp }) }
                            }
                        }
                    }
                }
                # 6) preklapanje sa ranijim poljima iste trake
                if ($o.Kind -eq 'MEMO' -and $o.W -gt 1 -and $o.H -gt 1) {
                    for ($q = 0; $q -lt $i; $q++) {
                        $z = $vis[$q]
                        if ($z.Kind -ne 'MEMO' -or -not ([string]$z.Text).Trim() -or $z.W -le 1 -or $z.H -le 1) { continue }
                        if (-not $has -and -not $o.Fill) { continue }
                        if ([string]$z.Text -match '_{4}|[ ]{8}' -or $txt -match '_{4}|[ ]{8}') { continue }      # crta ili razmak za popunjavanje: podatak se namjerno stampa preko
                        $ia = $(if ($o.Fill) { @{ L = $o.L; R = $o.L + $o.W; T = $o.T; B = $o.T + $o.H } } else { $ink[$o.Name] }); $ib = $ink[$z.Name]
                        if ($null -eq $ia -or $null -eq $ib) { continue }
                        $dx = [Math]::Min($ia.R, $ib.R) - [Math]::Max($ia.L, $ib.L); $dy = [Math]::Min($ia.B, $ib.B) - [Math]::Max($ia.T, $ib.T)
                        if ($dx -le 2.5 -or $dy -le 2.5) { continue }
                        $part = ($dx * $dy) / [Math]::Max(1.0, [Math]::Min(($ia.R - $ia.L) * ($ia.B - $ia.T), ($ib.R - $ib.L) * ($ib.B - $ib.T)))
                        if ($part -lt 0.18) { continue }
                        # skripta oblika bira koje se polje vidi
                        if ($script -match ('(?i)\b(' + [regex]::Escape($o.Name) + '|' + [regex]::Escape($z.Name) + ')\.(Visible|Left|Top|Width|Height|Text|Memo)\b')) { continue }
                        if ($o.Fill) { [void]$cover.Add(@{ A = $z; B = $o }) } elseif ($has) { [void]$ovl.Add(@{ A = $z; B = $o }) }
                    }
                }
                # polje koje raste, a polje ispod njega ostaje na mjestu
                if ($o.Kind -eq 'MEMO' -and $bStr -and $o.El.GetAttribute('StretchMode') -eq 'smActualHeight' -and $has) {
                    foreach ($z in $vis) {
                        if ([object]::ReferenceEquals($z, $o) -or $z.El.GetAttribute('ShiftMode') -ne 'smDontShift' -or $z.T -lt $o.T + $o.H - 1) { continue }
                        if (([Math]::Min($o.L + $o.W, $z.L + $z.W) - [Math]::Max($o.L, $z.L)) -gt 2) { [void]$pushed.Add(@{ A = $o; B = $z }) }
                    }
                }
                if ($o.Fill -and $o.W -gt 1 -and $o.H -gt 1 -and ($o.Kind -eq 'MEMO' -or $o.Kind -eq 'SHAPE')) { [void]$filled.Add($o) }
            }
        }
    }
    # ---- nalazi
    $nm = { param($l) return @($l | ForEach-Object { if ($_ -is [hashtable] -and $_.ContainsKey('O')) { $_.O.Name } elseif ($_ -is [hashtable] -and $_.ContainsKey('A') -and $_.ContainsKey('B') -and $_.A -is [hashtable]) { $_.B.Name } else { $_.Name } }) }
    $cap = { param($l) return @($l | ForEach-Object { $q = (([string]$_.Text) -replace '\s+', ' ').Trim(); if ($q.Length -gt 34) { $q = $q.Substring(0, 33) + '…' }; "$($_.Name) ($q)" }) }
    if ($offH.Count) {
        $w = $offH | Sort-Object { -$_.D } | Select-Object -First 1
        & $add 'H' 'Papir' "$(Get-FrPl $offH.Count 'polje izlazi' 'polja izlaze' 'polja izlazi') van papira" "Dio polja je preko ivice koju štampač može da odštampa, najviše $($w.O.Name) ($(& $mm $w.D) mm $($w.S)). To se u pregledu može vidjeti, a na papiru je odsječeno." 'Smanji Left ili Width da polje stane u širinu između margina.' (& $nm $offH) ''
    }
    if ($offM.Count) {
        $w = $offM | Sort-Object { -$_.D } | Select-Object -First 1
        & $add 'L' 'Papir' "$(Get-FrPl $offM.Count 'polje ulazi' 'polja ulaze' 'polja ulazi') u marginu" "Preko desne ili lijeve margine, najviše $($w.O.Name) ($(& $mm $w.D) mm). Odštampaće se, ali ivica nije u ravni sa ostalim poljima." 'Poravnaj Left / Width sa širinom između margina.' (& $nm $offM) ''
    }
    if ($gone.Count) { & $add 'L' 'Papir' "$(Get-FrPl $gone.Count 'polje je cijelo' 'polja su cijela' 'polja je cijelo') van papira" "Neće se odštampati: $(Join-FrNames (& $nm $gone)). Nekad se polje tako namjerno sakrije." 'Ako ne treba, bolje Visible="False".' (& $nm $gone) '' }
    if ($inv.Count) { & $add 'H' 'Čitljivost' "$(Get-FrPl $inv.Count 'tekst se ne vidi' 'teksta se ne vide' 'tekstova se ne vidi') na papiru" "Boja slova je skoro ista kao podloga (npr. bijela slova bez tamne pozadine): $(Join-FrNames (& $nm $inv))." 'Promijeni Font.Color ili dodaj pozadinu (Fill.BackColor) istom polju.' (& $nm $inv) '' }
    if ($cutH.Count) { & $add 'H' 'Tekst' "$(Get-FrPl $cutH.Count 'natpis ne staje' 'natpisa ne staju' 'natpisa ne staje') u svoje polje" "Dio teksta će biti odsječen: $(Join-FrNames (& $cap $cutH) 4)." 'Proširi ili povisi polje, ili smanji slova.' (& $nm $cutH) '' }
    if ($cutM.Count) { & $add 'M' 'Tekst' "$(Get-FrPl $cutM.Count 'natpis je pretijesan' 'natpisa su pretijesna' 'natpisa je pretijesno')" "Tekst jedva staje: slova dodiruju ivicu ili im fali donji dio (g, j, p, y): $(Join-FrNames (& $cap $cutM) 4)." 'Povisi polje za 1-2 px ili ga malo proširi.' (& $nm $cutM) '' }
    if ($numCut.Count) { & $add 'M' 'Tekst' "$(Get-FrPl $numCut.Count 'iznos može' 'iznosa mogu' 'iznosa može') ostati bez cifara" "Polje je usko za veći broj ($(Join-FrNames @($numCut | ForEach-Object { "$($_.O.Name): $($_.S)" }) 4)). Broj koji ne staje se prelomi u drugi red ili odsiječe, pa se pročita pogrešno." 'Proširi kolonu ili smanji slova za 1 pt.' (& $nm $numCut) '' }
    if ($longCut.Count) { & $add 'M' 'Tekst' 'Dugačak naziv ili opis se siječe' "Polje se ne rasteže, a staje oko $(($longCut | ForEach-Object { $_.N } | Measure-Object -Minimum).Minimum) slova: $(Join-FrNames (& $nm $longCut))." 'StretchMode="smActualHeight" na polju i Stretched="True" na traci (i smMaxHeight na linijama i susjednim poljima ako imaju okvir).' (& $nm $longCut) '' }
    if ($stretchNo.Count) { & $add 'M' 'Tekst' "$(Get-FrPl $stretchNo.Count 'polje treba da raste' 'polja treba da rastu' 'polja treba da raste'), a traka ne" "Polje ima StretchMode, ali traka nema Stretched=""True"" ($(Join-FrNames @($stretchNo | ForEach-Object { $_.B.Name }))), pa se višak dužeg teksta ne odštampa: $(Join-FrNames (& $nm $stretchNo))." 'Uključi Stretched="True" na traci.' (& $nm $stretchNo) '' }
    if ($cover.Count) { & $add 'H' 'Raspored' "$(Get-FrPl $cover.Count 'polje sa podlogom prekriva' 'polja sa podlogom prekrivaju' 'polja sa podlogom prekriva') tekst" "Polje sa pozadinom je u kodu poslije teksta, pa se crta preko njega: $(Join-FrNames @($cover | ForEach-Object { "$($_.B.Name) preko $($_.A.Name)" }) 4)." 'U kodu premjesti polje sa pozadinom ispred teksta ili mu ukloni pozadinu.' (& $nm $cover) '' }
    if ($ovl.Count) { & $add 'M' 'Raspored' "$(Get-FrPl $ovl.Count 'par polja se preklapa' 'para polja se preklapaju' 'parova polja se preklapa')" "Dva teksta su na istom mjestu: $(Join-FrNames @($ovl | ForEach-Object { "$($_.A.Name) i $($_.B.Name)" }) 4). Ako Pantheon pri ispisu prikaže samo jedno od njih, to je u redu; ako prikaže oba, tekst je nečitljiv." 'Razmakni polja, ili sakrij ono koje se ne koristi.' (& $nm $ovl) '' }
    if ($pushed.Count) { & $add 'M' 'Raspored' "$(Get-FrPl $pushed.Count 'polje ostaje' 'polja ostaju' 'polja ostaje') na mjestu kad tekst iznad naraste" "Duži tekst ide preko polja ispod: $(Join-FrNames @($pushed | ForEach-Object { "$($_.A.Name) preko $($_.B.Name)" }) 4)." 'Ukloni ShiftMode="smDontShift" sa donjeg polja.' (& $nm $pushed) '' }
    if ($below.Count) {
        $w = $below | Sort-Object { -$_.D } | Select-Object -First 1
        & $add 'M' 'Raspored' "$(Get-FrPl $below.Count 'polje viri' 'polja vire' 'polja viri') ispod svoje trake" "Traka je niža od polja, pa se polje crta preko sljedeće trake: najviše $($w.O.Name) ($(& $mm $w.D) mm ispod trake $($w.B.Name))." 'Povećaj Height trake ili podigni polje.' (& $nm $below) ''
    }
    if ($tiny.Count) { & $add $(if (($tiny | ForEach-Object { $_.Pt } | Measure-Object -Minimum).Minimum -lt 5) { 'M' } else { 'L' }) 'Čitljivost' "Slova sitnija od 6 pt ($($tiny.Count))" "Najsitnija su $(($tiny | ForEach-Object { $_.Pt } | Measure-Object -Minimum).Minimum) pt: $(Join-FrNames (& $nm $tiny)). Na laserskom štampaču i kopiji se teško čitaju." 'Najmanje 6 pt za natpise, 7-8 pt za podatke.' (& $nm $tiny) '' }
    if ($pale.Count) { & $add 'M' 'Čitljivost' "$(Get-FrPl $pale.Count 'tekst je previše blijed' 'teksta su previše blijeda' 'tekstova je previše blijedo')" "Svijetla slova se na crno-bijelom štampaču pretvaraju u rijetke tačke: $(Join-FrNames (& $nm $pale))." 'Tamnija boja slova (najbolje crna).' (& $nm $pale) '' }
    if ($gray.Count) { & $add 'L' 'Čitljivost' "$(Get-FrPl $gray.Count 'tekst nije crn' 'teksta nisu crna' 'tekstova nije crno') (siva ili obojena slova)" "Čitaju se, ali crno-bijeli štampač ih štampa rasterom, pa sitna slova nisu oštra: $(Join-FrNames (& $nm $gray))." 'Crna slova (#000000) za sve što je sitnije od 9 pt.' (& $nm $gray) '' }
    if ($hair.Count) { & $add 'L' 'Čitljivost' "$(Get-FrPl $hair.Count 'linija je' 'linije su' 'linija je') pretanka ili preblijeda" "Linija ispod 0,5 px (0,13 mm) ili skoro bijela na papiru može nestati: $(Join-FrNames (& $nm $hair))." 'Frame.Width="1" i boja bar #D9DCE1.' (& $nm $hair) '' }
    # fontovi
    $inst = Get-FrInstalledFonts
    $miss = @($fonts.Keys | Where-Object { $_ -notmatch $FrFontSkipRx -and $(if ($null -ne $inst) { -not $inst.ContainsKey($_.ToLowerInvariant()) } else { -not $PrnFonts.Contains($_) -and $_ -notmatch '^(Microsoft Sans Serif|MS Sans Serif|Courier New|Lucida Console|Consolas|Segoe UI( \w+)?|Arial( \w+)?)$' }) } | Sort-Object)
    if ($miss.Count) { & $add 'M' 'Font' "Font nije instaliran$(if ($null -eq $inst) { ' na svakom računaru' } else { ' na ovom računaru' }): $($miss -join ', ')" 'Windows ga pri štampi zamijeni drugim fontom, pa se širina i prelom teksta promijene.' 'Koristi font koji Windows ima (Arial, Tahoma, Segoe UI) ili ga instaliraj na sve računare koji štampaju.' @($miss | ForEach-Object { $fonts[$_] } | Select-Object -First 8) '' }
    $fam = @($fonts.Keys | Where-Object { $_ -notmatch $FrFontSkipRx } | ForEach-Object { $_ -replace '(?i)\s+(semibold|semilight|light|bold|black|narrow)$', '' } | Sort-Object -Unique)
    if ($fam.Count -gt 2) { & $add 'L' 'Font' "$($fam.Count) različita fonta na papiru" "Oblik miješa: $($fam -join ', '). Izgleda neujednačeno." 'Jedan font za cijeli oblik (naš stil: Arial) - dugme Zamijeni font.' @() '' }
    # zaglavlje tabele na sljedecim stranama
    $tabs = Get-FrTables $rep
    $ip = $rep.Pages.IndexOf($p0)
    $t0 = $null; foreach ($t in $tabs) { if ($t.Page -eq $ip -and $t.Band.Type -eq 'TfrxMasterData') { $t0 = $t; break } }
    # traka natpisa visine 0: natpisi kolona su u zaglavlju strane (ponavlja se samo)
    $hd = $(if ($null -ne $t0 -and $null -ne $t0.Head -and $t0.Head.Visible -and $t0.Head.Height -ge 4) { $t0.Head } else { $null })
    $phLbl = @($p0.Bands | Where-Object { $_.Visible -and @('TfrxPageHeader', 'TfrxColumnHeader') -contains $_.Type -and @($_.Objs | Where-Object { $_.Kind -eq 'MEMO' -and $_.Visible -and ([string]$_.Text).Trim() -and [string]$_.Text -notmatch '\[' }).Count -ge 3 }).Count
    if (-not $roll -and $null -ne $t0) {
        if ($null -ne $hd) {
            $ht = [string]$hd.Type
            if ($ht -eq 'TfrxReportTitle' -or (@('TfrxHeader', 'TfrxGroupHeader') -contains $ht -and $hd.El.GetAttribute('ReprintOnNewPage') -ne 'True')) {
                & $add 'M' 'Više strana' 'Zaglavlje tabele je samo na prvoj strani' "Na drugoj i sljedećim stranama kolone nemaju natpise (traka $($hd.Name))." $(if ($ht -eq 'TfrxReportTitle') { 'Prebaci natpise kolona u traku TfrxHeader sa ReprintOnNewPage="True".' } else { 'Dodaj ReprintOnNewPage="True" na tu traku.' }) @($hd.Name) ''
            } else { & $add 'OK' 'Više strana' 'Zaglavlje tabele se ponavlja na svakoj strani' '' '' @() '' }
        } elseif ($phLbl) { & $add 'OK' 'Više strana' 'Natpisi kolona su u zaglavlju strane (ponavljaju se)' '' '' @() '' }
        $al = $(if ($null -ne $t0.Head) { @((Get-FrAlignPlan $t0) | Where-Object { [Math]::Abs($_.From - $_.To) -ge 1.5 }) } else { @() })
        if ($al.Count -ge 2) { & $add 'L' 'Raspored' "$(Get-FrPl $al.Count 'polje tabele nije' 'polja tabele nisu' 'polja tabele nije') u ravni sa natpisom kolone" "Razlika 1,5-6 px između natpisa i podatka: $(Join-FrNames @($al | ForEach-Object { $_.Name }))." 'Poravnaj u kodu: stavke i zbirovi dobiju ivice svog natpisa.' @($al | ForEach-Object { $_.Name }) 'ALIGN' }
    }
    # broj strane
    if (-not $roll) {
        if ($text -notmatch '\[Page#?\]|Page#') { & $add 'L' 'Više strana' 'Nema broja strane' 'Kod dokumenta sa više listova ne zna se redoslijed ni da li neki list fali.' 'U podnožje strane (TfrxPageFooter) dodaj Strana [Page#].' @() '' }
    }
    # slike, barkod
    if ($picLow.Count) { & $add 'M' 'Slike' 'Slika je premala za štampu' "Biće zrnasta: $(Join-FrNames @($picLow | ForEach-Object { "$($_.O.Name) ($($_.S.W) × $($_.S.H) tačaka, oko $($_.Dpi) dpi)" }) 3)." 'Ugradi veću sliku: za štampu treba bar 200 dpi (logo širine 60 mm = oko 500 tačaka).' (& $nm $picLow) '' }
    if ($picBad.Count) { & $add 'L' 'Slike' 'Slika je razvučena' "Odnos širine i visine polja nije kao u slici: $(Join-FrNames (& $nm $picBad))." 'KeepAspectRatio="True".' (& $nm $picBad) '' }
    if ($bars.Count) { & $add 'L' 'Slike' 'Barkod niži od 5 mm' "Čitač ga teško hvata: $(Join-FrNames (& $nm $bars))." 'Visina barkoda bar 8 mm.' (& $nm $bars) '' }
    # ne stampa se, a vidi se u pregledu
    if ($noPrn.Count) { & $add 'L' 'Štampa' "$(Get-FrPl $noPrn.Count 'polje se vidi' 'polja se vide' 'polja se vidi') u pregledu, a ne štampa se" "Isključena je štampa za ta polja (Visibility bez štampe ili Printable=""False""): $(Join-FrNames (& $nm $noPrn))." 'U redu ako je namjerno; inače ukloni taj atribut.' (& $nm $noPrn) '' }
    # duplo ime
    $dup = @($names.Keys | Where-Object { $names[$_] -gt 1 } | Sort-Object)
    if ($dup.Count) { & $add 'M' 'Kod' "Isto ime ima više polja: $(Join-FrNames $dup)" 'Skripta oblika i Pantheon polja traže po imenu, pa mogu popuniti ili sakriti pogrešno.' 'Svako polje mora imati svoje ime (Name).' $dup '' }
    # prostor na strani
    $PH = ($p0.H - $p0.MT - $p0.MB) * $FrMm
    $byName = @{}; foreach ($b in $p0.Bands) { if ($b.Name) { $byName[$b.Name] = $b } }
    $chain = { param($b0) $h = 0.0; $c = $b0; $g = 0; while ($null -ne $c -and $g -lt 15) { if ($c.Visible) { $h += $c.Height }; $g++; $c = $(if ($c.Child -and $byName.ContainsKey($c.Child)) { $byName[$c.Child] } else { $null }) }; return $h }
    $used = 0.0
    foreach ($b in $p0.Bands) { if (@('TfrxReportTitle', 'TfrxPageHeader', 'TfrxColumnHeader', 'TfrxPageFooter', 'TfrxColumnFooter') -contains $b.Type) { $used += (& $chain $b) } }
    if ($null -ne $hd -and $hd.Type -eq 'TfrxHeader') { $used += (& $chain $hd) }
    $rowH = $(if ($null -ne $t0) { [double]$t0.Band.Height } else { 0.0 })
    $nF = 0
    if ($rowH -gt 4 -and -not $roll) {
        $nF = [int][Math]::Floor([Math]::Max(0.0, $PH - $used) / $rowH)
        if ($nF -lt 1) { & $add 'H' 'Papir' 'Stavka ne staje na prvu stranu' 'Zaglavlje, podnožje i jedna stavka su viši od papira.' 'Smanji visinu zaglavlja ili podnožja.' @() '' }
        elseif ($nF -lt 4 -and $rowH -lt 60) { & $add 'M' 'Papir' "Na prvu stranu staje samo oko $(Get-FrPl $nF 'stavka' 'stavke' 'stavki')" 'Zaglavlje dokumenta zauzima skoro cijelu prvu stranu.' 'Smanji visinu zaglavlja (logo, kartica kupca, prazan prostor).' @() '' }
    }
    if (-not $roll) { foreach ($b in $p0.Bands) { if ($b.Visible -and $b.Height -gt $PH + 1) { & $add 'H' 'Papir' "Traka $($b.Name) je viša od papira" "Visina $(& $mm $b.Height) mm, a za štampu ima $(& $mm $PH) mm." 'Smanji Height trake ili dozvoli prelom (AllowSplit="True").' @($b.Name) '' } } }
    # toner
    $area = ($p0.W - $p0.ML - $p0.MR) * $FrMm * $PH
    $dp = $(if ($area -gt 0) { 100.0 * $dark / $area } else { 0 })
    if ($dp -gt 8 -and -not $roll) { & $add 'L' 'Štampa' "Tamne površine: oko $([int]$dp) % strane" 'Troše toner i na starijem štampaču budu prugaste.' 'Svijetla podloga (#F4F5F7) sa crnim slovima umjesto punih tamnih traka.' @() '' }
    if ($hidKb -gt 40) { & $add 'L' 'Kod' "Sakrivene slike u kodu: $([int]$hidKb) KB" "Ne štampaju se, a oblik ih stalno nosi: $(Join-FrNames $hidPics)." 'Obriši ih iz oblika.' @($hidPics) '' }
    if ($rep.Dmp) { & $add 'L' 'Štampa' 'Oblik za matrični štampač' 'Tekstualni oblik: na laserskom štampaču izgleda grubo, a fontovi i boje se ne koriste.' '' @() '' }
    # dobro
    if (-not ($offH.Count + $offM.Count)) { & $add 'OK' 'Papir' 'Sva polja su unutar margina' '' '' @() '' }
    if (-not ($cutH.Count + $cutM.Count + $longCut.Count + $numCut.Count + $stretchNo.Count)) { & $add 'OK' 'Tekst' 'Natpisi i iznosi staju u svoja polja' '' '' @() '' }
    if (-not ($cover.Count + $ovl.Count + $below.Count + $pushed.Count)) { & $add 'OK' 'Raspored' 'Polja se ne preklapaju' '' '' @() '' }
    if (-not ($inv.Count + $pale.Count + $gray.Count + $tiny.Count)) { & $add 'OK' 'Čitljivost' 'Slova su dovoljno krupna i tamna za crno-bijeli štampač' '' '' @() '' }
    # ocjena
    $score = 100
    foreach ($it in $items) { $score -= $(switch ($it.Sev) { 'H' { 25 } 'M' { 8 } 'L' { 2 } default { 0 } }) }
    $score = [Math]::Max(5, $score)
    $nH = @($items | Where-Object { $_.Sev -eq 'H' }).Count
    $lvl = $(if ($nH -eq 0 -and $score -ge 85) { 'dobar za štampu' } elseif ($nH -eq 0 -or $score -ge 70) { 'može u štampu, uz ispravke' } else { 'treba popraviti prije štampe' })
    $szs = @($sizes.Keys | ForEach-Object { [double]::Parse($_, $FrInv) } | Sort-Object)
    $metrics = [ordered]@{ 'Papir' = $(if ($pn0) { $pn0 } else { "$($p0.W) × $($p0.H) mm" }); 'Margine' = "$([Math]::Round($p0.ML, 1)) / $([Math]::Round($p0.MR, 1)) / $([Math]::Round($p0.MT, 1)) / $([Math]::Round($p0.MB, 1)) mm (L / D / G / Do)" }
    if ($nF -gt 0) { $metrics['Stavki na prvoj strani'] = "oko $nF" }
    if ($szs.Count) { $metrics['Slova'] = "$($szs[0])-$($szs[$szs.Count - 1]) pt" }
    if ($fam.Count) { $metrics['Font'] = ($fam -join ', ') }
    $metrics['Polja'] = "$nVis vidljivih, $nHid sakrivenih"
    $order = @{ H = 0; M = 1; L = 2; OK = 3 }
    $sorted = @($items | Sort-Object @{ Expression = { $order[$_.Sev] } } -Stable)
    $bad = @($sorted | Where-Object { $_.Sev -eq 'H' -or $_.Sev -eq 'M' })
    $sum = $(if ($bad.Count) { "Najvažnije: $((@($bad | Select-Object -First 3 | ForEach-Object { $_.Title }) -join '; '))." } else { 'Nema grešaka koje bi se vidjele na papiru.' })
    return @{ Score = $score; Level = $lvl; Sum = $sum; Metrics = $metrics; Items = $sorted }
}
# bajtovi XML-a -> @{ Score; Level; Top; Info } (spisak i uvoz); $null = kod nije FastReport XML. Info = nalazi u jednom tekstu
function Get-FrPrintScore([byte[]]$xml) {
    try {
        $enc = ConvertFrom-FrBytes $xml
        $rep = Read-FrReport $enc.Text $enc.Mode
        if (-not $rep.Ok) { return $null }
        $a = Get-FrPrint $enc.Text $rep
        $bad = @($a.Items | Where-Object { $_.Sev -ne 'OK' })
        $top = @($bad | Where-Object { $_.Sev -ne 'L' } | Select-Object -First 2 | ForEach-Object { $_.Title })
        return @{ Score = $a.Score; Level = $a.Level; Top = ($top -join '; '); Info = ((@($bad | ForEach-Object { "- $($_.Title)" })) -join "`r`n") }
    } catch { return $null }
}

# ---------- 4.4.0: Oblici ispisa - pregled u spisku, uredjivac (kod + pregled uzivo), upis i kopija ----------
$oblikXaml = Get-CerText 'xaml\oblik.xaml'
$oblikEkranXaml = Get-CerText 'xaml\oblEkran.xaml'                            # 4.9.0: pregled preko cijelog ekrana
$sqlFirmaRepOne = Get-CerText 'sql\FirmaRepOne.sql'
$FrCodeRx = '^[A-Z0-9_]{3}$'

# jedan oblik iz baze: @{ Code; Name; Form; DocTypes; CanEdit; CanCopy; Default; QId; Raw; Fmt; Xml (tekst ili $null); Enc; Editable; Links; Users; Groups; Codes }
function Get-FrDbReport($conn, [string]$code) {
    Invoke-OSql $conn $sqlFirmaRepOne @{ '@k' = (New-OVarchar $code 3) } 'table' 120
    $t0 = $state.ORes.Tables[0]
    if ($t0.Rows.Count -eq 0) { return $null }
    $r = $t0.Rows[0]
    $raw = Get-ByteArray $r['Podaci']
    $n = { param($c) if ($r[$c] -is [DBNull]) { return $null }; return [int]$r[$c] }
    $x = @{ Code = ([string]$r['Sifra']).Trim(); Name = [string]$r['Naziv']; Form = [string]$r['Forma']; DocTypes = [string]$r['Vrste']; Active = [string]$r['Aktivan']
            CanEdit = (& $n 'MozeIzmjena'); CanDesign = (& $n 'MozeDizajn'); CanCopy = (& $n 'MozeKopija'); Default = (& $n 'Podrazumijevani'); QId = (& $n 'QId')
            Links = (& $n 'VezaVrsta'); Users = (& $n 'PravaKorisnika'); Groups = (& $n 'PravaGrupa'); Changed = $r['Izmijenjen']
            Raw = $raw; Fmt = ''; Xml = $null; Enc = $null; Editable = $false
            Codes = @($state.ORes.Tables[1].Rows | ForEach-Object { ([string]$_[0]).Trim().ToUpperInvariant() }) }
    if ($null -eq $raw -or $raw.Length -eq 0) { $x.Fmt = 'bez definicije'; return $x }
    $dec = ConvertFrom-FReportData ([byte[]]$raw)
    $x.Fmt = $dec.Format
    if ($dec.Format -like 'XML*') {
        $x.Enc = ConvertFrom-FrBytes ([byte[]]$dec.Data)
        $x.Xml = $x.Enc.Text
        $x.Editable = (Test-FrWritable $dec.Format)                             # 4.8.2: i PKZ#900Z (pri upisu se pakuje nazad)
    }
    return $x
}
# prva slobodna sifra: isto prvo slovo kao original, kombinacije poslije originala pa od pocetka; zatim Z, Y, X
function Get-FrFreeCode([string]$code, $codes) {
    $set = @{}; foreach ($c in $codes) { $set[[string]$c] = $true }
    $ch = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ'.ToCharArray()
    $code = ([string]$code).ToUpperInvariant()
    $firsts = New-Object System.Collections.ArrayList
    if ($code) { [void]$firsts.Add([string]$code[0]) }
    foreach ($f in @('Z', 'Y', 'X')) { if ($firsts -notcontains $f) { [void]$firsts.Add($f) } }
    foreach ($f in $firsts) {
        $cand = New-Object System.Collections.ArrayList
        foreach ($a in $ch) { foreach ($b in $ch) { [void]$cand.Add("$f$a$b") } }
        $after = @($cand | Where-Object { $_ -gt $code }); $before = @($cand | Where-Object { $_ -le $code })
        foreach ($k in @($after + $before)) { if (-not $set.ContainsKey($k)) { return $k } }
    }
    return ''
}
# kopija oblika: red u tPA_Reports (kolone iz sys.columns, bez identity / izracunatih), po izboru veze sa vrstama i prava kao original.
# Bez transakcije: svaki korak za sebe, provjera poslije svakog. Vraca @{ Ok; Err; QId; Links; Users; Groups }
function Copy-FrDbReport($conn, [string]$src, [string]$new, [string]$name, $bytes, [bool]$links) {
    $res = @{ Ok = $false; Err = ''; QId = $null; Links = 0; Users = 0; Groups = 0 }
    Invoke-OSql $conn ("SET NOCOUNT ON; SELECT OBJECT_NAME(c.object_id) AS T, c.name AS C, CAST(c.is_identity AS int) AS I, CAST(c.is_computed AS int) AS K, " +
                       "CAST(CASE WHEN c.default_object_id <> 0 THEN 1 ELSE 0 END AS int) AS D, TYPE_NAME(c.system_type_id) AS Typ FROM sys.columns c " +
                       "WHERE c.object_id IN (OBJECT_ID('dbo.tPA_Reports'), OBJECT_ID('dbo.tPA_ReportDocType'), OBJECT_ID('dbo.tPA_ReportsUserSecurity'), OBJECT_ID('dbo.tPA_ReportsUserGroupSecurity')) " +
                       "ORDER BY c.object_id, c.column_id;") @{} 'table' 60
    $cols = @{}
    foreach ($row in $state.ORes.Tables[0].Rows) {
        $t = [string]$row['T']; if (-not $cols.ContainsKey($t)) { $cols[$t] = New-Object System.Collections.ArrayList }
        [void]$cols[$t].Add(@{ C = [string]$row['C']; I = [int]$row['I']; K = [int]$row['K']; D = [int]$row['D']; Typ = [string]$row['Typ'] })
    }
    if (-not $cols.ContainsKey('tPA_Reports')) { $res.Err = 'Tabela tPA_Reports nije pronađena.'; return $res }
    $uid = 'DECLARE @uid int = ' + $CerUidSql + '; '
    $build = {
        param([string]$tbl, $map, [string]$where, [string]$notEx)
        $cl = New-Object System.Collections.ArrayList; $sl = New-Object System.Collections.ArrayList
        foreach ($c in $cols[$tbl]) {
            if ($c.I -eq 1 -or $c.K -eq 1 -or $c.Typ -eq 'timestamp') { continue }
            if ($c.C -eq 'anQId' -and $c.D -eq 1) { continue }                  # podrazumijevana vrijednost (sekvenca) radi sama
            [void]$cl.Add('[' + $c.C.Replace(']', ']]') + ']')
            if ($map.ContainsKey($c.C)) { [void]$sl.Add($map[$c.C]) }
            elseif ($c.C -eq 'anQId') { [void]$sl.Add("(SELECT ISNULL(MAX(x.anQId), 0) FROM dbo.$tbl x) + ROW_NUMBER() OVER (ORDER BY (SELECT 1))") }
            else { [void]$sl.Add('r.[' + $c.C.Replace(']', ']]') + ']') }
        }
        return ("INSERT INTO dbo.$tbl (" + ($cl -join ', ') + ") SELECT " + ($sl -join ', ') + " FROM dbo.$tbl r WHERE $where AND NOT EXISTS (SELECT 1 FROM dbo.$tbl z WHERE $notEx); SELECT @@ROWCOUNT;")
    }
    $has = { param($tbl, $c) return ($cols.ContainsKey($tbl) -and @($cols[$tbl] | Where-Object { $_.C -eq $c }).Count -gt 0) }
    $who = @{ anUserIns = 'ISNULL(@uid, r.anUserIns)'; adTimeIns = 'GETDATE()'; anUserChg = 'ISNULL(@uid, r.anUserChg)'; adTimeChg = 'GETDATE()' }
    $m = @{ acReport = '@new'; acName = '@name'; anDefault = '0' }
    foreach ($k in $who.Keys) { $m[$k] = $who[$k] }
    if ($null -ne $bytes) { $m['acReportData'] = '@data' }
    $dataVal = $null                                                           # 4.4.1: dodjela, ne $(...) - inace niz bajtova postane Object[]
    if ($null -ne $bytes) { $dataVal = [byte[]]$bytes }
    $prm = @{ '@src' = (New-OVarchar $src 3); '@new' = (New-OVarchar $new 3); '@name' = (New-OVarchar $name 100)
              '@data' = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $dataVal } }
    try {
        Invoke-OSql $conn ('SET NOCOUNT ON; ' + $uid + (& $build 'tPA_Reports' $m 'r.acReport = @src' 'z.acReport = @new')) $prm 'scalar' 120
        Invoke-OSql $conn 'SET NOCOUNT ON; SELECT anQId FROM dbo.tPA_Reports WHERE acReport = @new;' @{ '@new' = (New-OVarchar $new 3) } 'scalar' 60
        if ($null -eq $state.ORes -or $state.ORes -is [DBNull]) { $res.Err = "Oblik $new nije upisan."; return $res }
        $res.QId = [int]$state.ORes
    } catch { $res.Err = Format-KSqlError $_.Exception.Message; return $res }
    $res.Ok = $true
    if (-not $links) { return $res }
    $oq = $null
    try { Invoke-OSql $conn 'SET NOCOUNT ON; SELECT anQId FROM dbo.tPA_Reports WHERE acReport = @src;' @{ '@src' = (New-OVarchar $src 3) } 'scalar' 60; $oq = [int]$state.ORes } catch { }
    $p2 = @{ '@src' = (New-OVarchar $src 3); '@new' = (New-OVarchar $new 3); '@oq' = $oq; '@nq' = $res.QId }
    $errs = New-Object System.Collections.ArrayList
    if ($cols.ContainsKey('tPA_ReportDocType') -and (& $has 'tPA_ReportDocType' 'acReport')) {
        $mm = @{ acReport = '@new' }; foreach ($k in $who.Keys) { $mm[$k] = $who[$k] }
        $ne = 'z.acReport = @new' + $(if (& $has 'tPA_ReportDocType' 'acDocType') { ' AND z.acDocType = r.acDocType' } else { '' })
        try { Invoke-OSql $conn ('SET NOCOUNT ON; ' + $uid + (& $build 'tPA_ReportDocType' $mm 'r.acReport = @src' $ne)) $p2 'scalar' 120; $res.Links = [int]$state.ORes }
        catch { [void]$errs.Add('vrste dokumenata: ' + (Format-KSqlError $_.Exception.Message)) }
    }
    if ($null -ne $oq -and $cols.ContainsKey('tPA_ReportsUserSecurity') -and (& $has 'tPA_ReportsUserSecurity' 'anReportId') -and (& $has 'tPA_ReportsUserSecurity' 'anUserId')) {
        $mm = @{ anReportId = '@nq'; anUserChg = $who.anUserChg; adTimeChg = $who.adTimeChg }
        if (& $has 'tPA_ReportsUserSecurity' 'acReportRLS') { $mm['acReportRLS'] = '@new' }
        try { Invoke-OSql $conn ('SET NOCOUNT ON; ' + $uid + (& $build 'tPA_ReportsUserSecurity' $mm 'r.anReportId = @oq' 'z.anUserId = r.anUserId AND z.anReportId = @nq')) $p2 'scalar' 300; $res.Users = [int]$state.ORes }
        catch { [void]$errs.Add('prava korisnika: ' + (Format-KSqlError $_.Exception.Message)) }
    }
    if ($null -ne $oq -and $cols.ContainsKey('tPA_ReportsUserGroupSecurity') -and (& $has 'tPA_ReportsUserGroupSecurity' 'anReportId') -and (& $has 'tPA_ReportsUserGroupSecurity' 'anUserGroupId')) {
        $mm = @{ anReportId = '@nq'; anUserChg = $who.anUserChg; adTimeChg = $who.adTimeChg }
        try { Invoke-OSql $conn ('SET NOCOUNT ON; ' + $uid + (& $build 'tPA_ReportsUserGroupSecurity' $mm 'r.anReportId = @oq' 'z.anUserGroupId = r.anUserGroupId AND z.anReportId = @nq')) $p2 'scalar' 120; $res.Groups = [int]$state.ORes }
        catch { [void]$errs.Add('prava grupa: ' + (Format-KSqlError $_.Exception.Message)) }
    }
    if ($errs.Count) { $res.Err = ($errs -join '; ') }
    return $res
}

# ---------- pregled u spisku Oblici ispisa ----------
function Update-FRepPreview {
    $img = $fWin.FindName('RepPrevImgF'); $wait = $fWin.FindName('RepPrevWaitF'); $info = $fWin.FindName('RepPrevInfoF')
    $row = $fGridRep.SelectedItem
    if ($null -eq $row -or $row -isnot [System.Data.DataRowView] -or $null -eq $state.Firma) { return }
    $code = ([string]$row['Sifra']).Trim()
    if (-not $state.FrThumbs) { $state.FrThumbs = @{} }
    $key = "$code|$([string]$row['Izmijenjen'])"
    $info.Text = "$code · $([string]$row['Naziv'])"
    if ($state.FrThumbs.ContainsKey($key)) { $img.Source = $state.FrThumbs[$key].Img; $wait.Visibility = 'Collapsed'; $info.Text += $state.FrThumbs[$key].Txt; return }
    $img.Source = $null; $wait.Text = 'Pripremam pregled...'; $wait.Visibility = 'Visible'
    Flush-UI $fWin
    try {
        $state.LoaderQuiet = $true
        try { Invoke-OSql $state.Firma.Conn 'SET NOCOUNT ON; SELECT acReportData FROM dbo.tPA_Reports WHERE acReport = @k;' @{ '@k' = (New-OVarchar $code 3) } 'scalar' 60 }
        finally { $state.LoaderQuiet = $false }
        $raw = Get-ByteArray $state.ORes
        if ($null -eq $raw -or $raw.Length -eq 0) { $wait.Text = 'Oblik nema definiciju.'; return }
        $dec = ConvertFrom-FReportData ([byte[]]$raw)
        if ($dec.Format -notlike 'XML*') { $wait.Text = "Pregled nije moguć: $($dec.Format) (nije FastReport XML)."; return }
        $enc = ConvertFrom-FrBytes ([byte[]]$dec.Data)
        $rep = Read-FrReport $enc.Text $enc.Mode
        if (-not $rep.Ok) { $wait.Text = "Pregled nije moguć: $($rep.Err)"; return }
        if ($rep.Dmp) { $wait.Text = 'Oblik za matrični štampač (tekstualni) - pregled nije moguć.'; return }
        $bmp = New-FrPageBitmap $rep 0 560 3
        try { $src = ConvertTo-PrnImageSource $bmp } finally { $bmp.Dispose() }
        $txt = "`r`n$($dec.Format) · strana: $($rep.Pages.Count) · $([Math]::Round($raw.Length / 1024.0, 1)) KB"
        if ($state.FrThumbs.Count -gt 150) { $state.FrThumbs = @{} }
        $state.FrThumbs[$key] = @{ Img = $src; Txt = $txt }
        if ($null -ne $fGridRep.SelectedItem -and ([string]$fGridRep.SelectedItem['Sifra']).Trim() -eq $code) { $img.Source = $src; $wait.Visibility = 'Collapsed'; $info.Text += $txt }
    } catch { $wait.Text = 'Pregled nije moguć: ' + $_.Exception.Message }
}
function Open-FRepEditor {
    $row = $fGridRep.SelectedItem
    if ($null -eq $row -or $row -isnot [System.Data.DataRowView]) { Set-Msg $fStatus 'Izaberi oblik ispisa u spisku (klik na red).' 'err'; return }
    Show-FrEditor ([string]$row['Sifra']).Trim()
}

# ---------- uredjivac ----------
function Show-FrEditor([string]$code) {
    $f = $state.Firma
    if ($null -eq $f -or $null -eq $f.Conn) { return }
    try { $db = Get-FrDbReport $f.Conn $code } catch { Set-Msg $fStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    if ($null -eq $db) { Set-Msg $fStatus "Oblik $code ne postoji u Pantheonu." 'err'; return }
    if ($null -eq $db.Xml) { Set-Msg $fStatus "Oblik $code je zapisan kao '$($db.Fmt)' - pregled i uređivanje rade samo za FastReport XML." 'err'; return }
    $w = New-WpfWindow $oblikXaml
    Add-Chrome $w
    $w.Owner = $fWin
    $wa = Get-WindowWorkArea $fWin
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $e = @{ Win = $w; Conn = $f.Conn; Db = $db; Orig = $db.Xml; Page = 0; Rows = 3; Pending = $false; Design = ''; Accent = ''; Busy = $false; Last = $null }
    foreach ($n in @('OkTitle', 'OkInfo', 'OkDesign', 'OkAccLbl', 'OkAccents', 'OkFonts', 'OkColors', 'OkLines', 'OkApply', 'OkRevert', 'OkFind', 'OkPos', 'OkCodeHint',
                     'OkPrevState', 'OkRows', 'OkPrevPage', 'OkPage', 'OkNextPage', 'OkPrevHint', 'OkImg', 'OkPrevWait', 'OkCopyBox', 'OkCopyInfo', 'OkCopyCode', 'OkCopyName',
                     'OkCopyLinks', 'OkCopyCode2', 'OkCopyGo', 'OkCopyCancel', 'OkStatus', 'OkSaveFile', 'OkCopy', 'OkWrite',
                     'OkTabCode', 'OkTabCols', 'OkTabNote', 'OkCodePanel', 'OkColsPanel', 'OkTable', 'OkGive', 'OkSqueeze', 'OkColsState', 'OkColsReset', 'OkColsApply',
                     'OkColsScroll', 'OkColsList', 'OkImgHost', 'OkHit', 'OkCodeHost', 'OkFindPrev', 'OkFindNext', 'OkFindRep', 'OkUndo', 'OkRedo', 'OkFormat', 'OkWrap', 'OkFold', 'OkUnfold',
                     'OkSmaller', 'OkBigger', 'OkRepBox', 'OkRepText', 'OkRepOne', 'OkRepAll', 'OkPrevSlot', 'OkPrevPanel', 'OkPrevScroll', 'OkZoomOut', 'OkZoom', 'OkZoomIn', 'OkFull', 'OkFontLbl', 'OkFont',
                     'OkTabAna', 'OkAnaPanel', 'OkAnaScore', 'OkAnaLevel', 'OkAnaSum', 'OkAnaMetrics', 'OkAnaNote', 'OkAnaScroll', 'OkAnaList', 'OkAnaPrint', 'OkAnaPerf', 'OkAnaCopy',
                     'OkSaveDesign', 'OkDelDesign', 'OkFontFrom', 'OkFontTo', 'OkFontSwap', 'OkFontNote', 'OkPrevErr',
                     'OkDesignBox', 'OkDesignInfo', 'OkDesignName', 'OkDesignGo', 'OkDesignCancel', 'OkRename',
                     'OkFontFit', 'OkTabStyle', 'OkStylePanel', 'OkStFont', 'OkStSize', 'OkStBold', 'OkStItalic', 'OkStUnder', 'OkStColor', 'OkStFill', 'OkStHA', 'OkStVA',
                     'OkStVis', 'OkStFrame', 'OkStFrameColor', 'OkStFrameW', 'OkStFormat', 'OkStZeros', 'OkStFit', 'OkStNow', 'OkStState', 'OkStReset', 'OkStUndo',
                     'OkStApply', 'OkStFind', 'OkStPart', 'OkStNone', 'OkStScroll', 'OkStList')) { $e[$n] = $w.FindName($n) }
    $state.FrEd = $e
    Reset-FrCols $e                                                             # 4.5.0: Kolone i polja
    $e.Model = $null; $e.TabKey = ''; $e.ColRows = @{}; $e.HitName = ''; $e.Hits = $null; $e.Filling = $false; $e.AnaText = $null; $e.Ana = $null
    $e.FindHit = $null; $e.FontText = $null; $e.NewDesign = $null                  # 4.7.0
    $e.StSel = $null; $e.StUndo = New-Object System.Collections.ArrayList; $e.StBuilt = $null; $e.StRows = @{}; $e.StChecks = @{}; $e.StItems = @{}; $e.StObjKey = @{}; $e.StMark = $null   # 4.8.0
    Update-FrEdHeader $e
    if (-not (Initialize-FrCodeBox $e)) { $state.FrEd = $null; return }          # 4.9.0: uredjivac koda
    $e.OkCode.LoadCode($db.Xml)
    $e.OkCodeHint.Text = $(if ($db.Enc.Mode -eq 'LATIN1') { 'Kod ima bajtove koji nisu UTF-8 (npr. skripta u Windows-1250): prikazan je bajt po bajt da se pri upisu ništa ne promijeni - naša slova u tekstovima mogu izgledati čudno.' }
                           else { "Ctrl+F traži · Ctrl+H zamijeni · Ctrl+G red · F5 pregled · F11 cijeli ekran. $([Math]::Round($db.Raw.Length / 1024.0, 1)) KB, $($db.Fmt)." })
    # nacrti i boje
    Update-FrEdDesignList $e ''                                                 # 4.7.0: i svoji nacrti (Sacuvaj kao nacrt)
    $e.AccBtns = @{}
    foreach ($hx in $PrnAccents.Keys) {
        $ring = New-Object System.Windows.Controls.Border
        $ring.Width = 24; $ring.Height = 24; $ring.CornerRadius = New-Object System.Windows.CornerRadius(12); $ring.BorderThickness = New-Object System.Windows.Thickness(2)
        $ring.Margin = New-Object System.Windows.Thickness(0, 0, 4, 0); $ring.Background = [System.Windows.Media.Brushes]::Transparent
        $ring.Cursor = [System.Windows.Input.Cursors]::Hand; $ring.ToolTip = $PrnAccents[$hx]; $ring.Tag = $hx
        $dot = New-Object System.Windows.Controls.Border
        $dot.Width = 16; $dot.Height = 16; $dot.CornerRadius = New-Object System.Windows.CornerRadius(8); $dot.HorizontalAlignment = 'Center'; $dot.VerticalAlignment = 'Center'
        $dot.Background = New-CerBrush $hx
        $ring.Child = $dot
        $ring.Add_MouseLeftButtonUp({ param($s, $ev) $x = $state.FrEd; if ($null -eq $x) { return }; $x.Accent = [string]$s.Tag; Update-FrEdDesignUi $x; $x.Pending = ($x.Design -ne ''); Request-FrEdPreview $x 50 })
        $e.AccBtns[$hx] = $ring
        [void]$e.OkAccents.Children.Add($ring)
    }
    [void]$e.OkFont.Items.Add('Iz nacrta'); $e.FontIds = @('')                     # 4.6.0: samo Windows fontovi (Pantheon)
    foreach ($fn in (Get-PrnFontList $true)) { [void]$e.OkFont.Items.Add($fn); $e.FontIds += $fn }
    $e.OkFont.SelectedIndex = 0
    foreach ($fn in (Get-PrnFontList $true)) { [void]$e.OkFontTo.Items.Add($fn) }    # 4.7.0: zamjena fonta u kodu
    $e.OkFontTo.Text = 'Arial'                                                # 4.9.0: usvojeni font oblika
    Update-FrFontList $e
    Initialize-FrStyleUi $e; $e.StSel = @{}                                     # 4.8.0: Stil polja
    foreach ($k in @(1, 3, 5, 10)) { [void]$e.OkRows.Items.Add([string]$k) }
    $e.OkRows.SelectedIndex = 1
    Update-FrEdDesignUi $e
    # dogadjaji
    $e.Timer = New-Object System.Windows.Threading.DispatcherTimer
    $e.Timer.Interval = [TimeSpan]::FromMilliseconds(650)
    $e.Timer.Add_Tick({ $x = $state.FrEd; if ($null -eq $x) { return }; $x.Timer.Stop(); Update-FrEdPreview $x })
    $e.OkCode.Add_TextChanged({ $x = $state.FrEd; if ($null -eq $x) { return }; Update-FrCodeState $x; if ($x.Busy) { return }; Update-FrEdDirty $x; Request-FrEdPreview $x 650 })
    $e.OkCode.Add_ViewChanged({
        $x = $state.FrEd; if ($null -eq $x) { return }
        if ($null -ne $x.FindHit -and ($x.OkCode.SelectionStart -ne $x.FindHit.I -or $x.OkCode.SelectionLength -ne $x.FindHit.N)) { $x.FindHit = $null }
        Update-FrCodeState $x
    })
    Initialize-FrZoom $e                                                        # 4.9.0: uvecanje i cijeli ekran
    $e.OkDesign.Add_SelectionChanged({
        $x = $state.FrEd; if ($null -eq $x -or $x.Filling) { return }
        $x.Design = [string]$x.DesignIds[[Math]::Max(0, $x.OkDesign.SelectedIndex)]; $x.Accent = ''
        $x.Pending = ($x.Design -ne ''); Update-FrEdDesignUi $x; Request-FrEdPreview $x 50
    })
    foreach ($cb in @($e.OkFonts, $e.OkColors, $e.OkLines)) { $cb.Add_Click({ $x = $state.FrEd; if ($null -ne $x -and $x.Design) { $x.Pending = $true; Request-FrEdPreview $x 50 } }) }
    $e.OkFont.Add_SelectionChanged({ $x = $state.FrEd; if ($null -ne $x -and $x.Design) { $x.Pending = $true; Update-FrEdDesignUi $x; Request-FrEdPreview $x 50 } })
    $e.OkRows.Add_SelectionChanged({ $x = $state.FrEd; if ($null -eq $x) { return }; $x.Rows = [int]$x.OkRows.SelectedItem; Request-FrEdPreview $x 50 })
    $e.OkPrevPage.Add_Click({ $x = $state.FrEd; if ($x.Page -gt 0) { $x.Page--; Request-FrEdPreview $x 10 } })
    $e.OkNextPage.Add_Click({ $x = $state.FrEd; if ($null -ne $x.Last -and $x.Page -lt $x.Last.Pages.Count - 1) { $x.Page++; Request-FrEdPreview $x 10 } })
    $e.OkApply.Add_Click({ Invoke-FrEdApply $state.FrEd })
    $e.OkRevert.Add_Click({
        $x = $state.FrEd
        if ($x.OkCode.Text -ne $x.Orig -and -not (Show-Confirm $x.Win 'Vrati original' 'Vratiti kod kakav je u Pantheonu? Izmjene u prozoru se poništavaju.' 'Vrati' $true)) { return }
        $x.OkDesign.SelectedIndex = 0; $x.Pending = $false; Reset-FrCols $x; $x.OkCode.SetCode($x.Orig); Update-FrColsPending $x
        $x.StUndo.Clear(); $x.OkStUndo.IsEnabled = $false
        Set-Msg $x.OkStatus 'Vraćen kod kakav je u Pantheonu.' 'muted' -NoToast
    })
    $e.OkFind.Add_KeyDown({
        param($s, $ev)
        if ($ev.Key -eq 'Escape') { $x = $state.FrEd; if ($null -ne $x) { [void]$x.OkCode.TextArea.Focus() }; $ev.Handled = $true; return }   # 4.7.0: nazad u kod, oznaka ostaje
        if ($ev.Key -ne 'Return') { return }
        $ev.Handled = $true
        Find-FrEdText $state.FrEd ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift)
    })
    $e.OkFind.Add_TextChanged({ $x = $state.FrEd; if ($null -ne $x) { $x.FindHit = $null; Update-FrFindMark $x; Update-FrCodeState $x } })
    # 4.7.0: nacrt iz koda, svoj nacrt, zamjena fonta, preimenovanje
    $e.OkSaveDesign.Add_Click({ Show-FrDesignBox $state.FrEd })
    $e.OkDesignGo.Add_Click({ Invoke-FrDesignSave $state.FrEd })
    $e.OkDesignCancel.Add_Click({ Show-Visible $state.FrEd.OkDesignBox $false })
    $e.OkDesignName.Add_KeyDown({ param($s, $ev) if ($ev.Key -eq 'Return') { $ev.Handled = $true; Invoke-FrDesignSave $state.FrEd } })
    $e.OkDelDesign.Add_Click({ Remove-FrEdOwnDesign $state.FrEd })
    $e.OkFontSwap.Add_Click({ Invoke-FrFontSwap $state.FrEd })
    $e.OkRename.Add_Click({
        $x = $state.FrEd; if ($null -eq $x) { return }
        $nw = Rename-FRep $x.Conn $x.Db.Code $x.Db.Name $x.Db.CanEdit $x.Win $x.OkStatus
        if ($null -eq $nw) { return }
        $x.Db.Name = $nw; Update-FrEdHeader $x
        try { Update-FRepList } catch { }
    })
    $e.OkSaveFile.Add_Click({ Save-FrEdFile $state.FrEd })
    $e.OkWrite.Add_Click({ Write-FrEdDb $state.FrEd })
    $e.OkCopy.Add_Click({ Show-FrEdCopy $state.FrEd })
    $e.OkCopyCancel.Add_Click({ Show-Visible $state.FrEd.OkCopyBox $false })
    $e.OkCopyGo.Add_Click({ Invoke-FrEdCopy $state.FrEd })
    # 4.5.0: Kod | Kolone i polja, klik na pregled
    $e.OkTabCode.Add_Checked({
        $x = $state.FrEd; if ($null -eq $x) { return }
        Show-FrEdTab $x 'code'
        if (-not $x.ColsPending) { $x.OkTabNote.Text = 'Klik na polje u pregledu pokazuje njegov tag u kodu.' }      # 4.8.0: natpis Stila polja ne ostaje
        if ($x.HitName) { Invoke-Later $x.Win { $y = $state.FrEd; if ($null -ne $y -and $y.HitName) { [void](Show-FrEdTag $y $y.HitName $false) } } }
    })
    $e.OkTabCols.Add_Checked({
        $x = $state.FrEd; if ($null -eq $x) { return }
        Show-FrEdTab $x 'cols'
        Update-FrColsModel $x; Build-FrColsList $x; Update-FrColsPending $x
    })
    $e.OkTabAna.Add_Checked({ $x = $state.FrEd; if ($null -eq $x) { return }; Show-FrEdTab $x 'ana'; Update-FrAna $x })   # 4.6.0
    foreach ($rb in @($e.OkAnaPrint, $e.OkAnaPerf)) { $rb.Add_Checked({ $x = $state.FrEd; if ($null -ne $x) { Update-FrAna $x $true } }) }   # 4.8.2: Stampa | Brzina
    $e.OkAnaCopy.Add_Click({ Copy-FrAna $state.FrEd })
    # 4.8.0: Stil polja
    $e.OkTabStyle.Add_Checked({ $x = $state.FrEd; if ($null -eq $x) { return }; Show-FrEdTab $x 'style'; Update-FrStyleTab $x })
    foreach ($cb in @($e.OkStFont, $e.OkStSize, $e.OkStBold, $e.OkStItalic, $e.OkStUnder, $e.OkStColor, $e.OkStFill, $e.OkStHA, $e.OkStVA, $e.OkStVis,
                      $e.OkStFrame, $e.OkStFrameColor, $e.OkStFrameW, $e.OkStFormat, $e.OkStZeros)) {
        $cb.Add_SelectionChanged({ $x = $state.FrEd; if ($null -ne $x) { Update-FrStState $x } })
        if ($cb.IsEditable) { $cb.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [System.Windows.Controls.TextChangedEventHandler] { param($s, $ev) $x = $state.FrEd; if ($null -ne $x) { Update-FrStState $x } }) }
    }
    $e.OkStPart.Add_SelectionChanged({ $x = $state.FrEd; if ($null -ne $x -and $null -ne $x.StSel) { Update-FrStSel $x } })
    $e.OkStFind.Add_TextChanged({ $x = $state.FrEd; if ($null -ne $x) { Update-FrStFilter $x } })
    $e.OkStNone.Add_Click({ Clear-FrStPick $state.FrEd })
    $e.OkStReset.Add_Click({ Reset-FrStOpts $state.FrEd })
    $e.OkStApply.Add_Click({ Invoke-FrStyleApply $state.FrEd })
    $e.OkStUndo.Add_Click({ Undo-FrStyle $state.FrEd })
    $e.OkTable.Add_SelectionChanged({
        $x = $state.FrEd; if ($null -eq $x -or $x.Filling -or $null -eq $x.Model -or $x.OkTable.SelectedIndex -lt 0) { return }
        $x.TabKey = $x.Model.Tabs[$x.OkTable.SelectedIndex].Key
        Reset-FrCols $x; Update-FrGiveCombo $x; Build-FrColsList $x; Update-FrColsPending $x; Request-FrEdPreview $x 60
    })
    $e.OkGive.Add_SelectionChanged({
        $x = $state.FrEd; if ($null -eq $x -or $x.Filling -or $x.OkGive.SelectedIndex -lt 0) { return }
        $x.Ch.Give = [string]$x.GiveIds[$x.OkGive.SelectedIndex]; $x.GiveSet = $true
        Update-FrColsPending $x; Request-FrEdPreview $x 60
    })
    $e.OkSqueeze.Add_Click({ $x = $state.FrEd; if ($null -eq $x) { return }; Update-FrColsPending $x; Request-FrEdPreview $x 60 })
    $e.OkColsApply.Add_Click({ Invoke-FrColsApply $state.FrEd })
    $e.OkColsReset.Add_Click({
        $x = $state.FrEd; if ($null -eq $x) { return }
        $g = $x.Ch.Give; $gs = $x.GiveSet; Reset-FrCols $x; $x.Ch.Give = $g; $x.GiveSet = $gs
        Build-FrColsList $x; Update-FrColsPending $x; Request-FrEdPreview $x 30
    })
    $e.OkImg.Add_MouseLeftButtonUp({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x) { return }
        $pan = $x.Pan; $x.Pan = $null; $x.OkImg.ReleaseMouseCapture(); $x.OkImg.Cursor = [System.Windows.Input.Cursors]::Hand
        if ($null -ne $pan -and $pan.Moved) { return }                          # 4.9.0: pregled je samo pomjeren
        if ($null -eq $x.Hits -or $null -eq $x.OkImg.Source -or $x.OkImg.ActualWidth -le 0) { return }
        $pt = $ev.GetPosition($x.OkImg); $src = $x.OkImg.Source
        $px = $pt.X * $src.PixelWidth / $x.OkImg.ActualWidth; $py = $pt.Y * $src.PixelHeight / [Math]::Max(1, $x.OkImg.ActualHeight)
        $h = Find-FrHit $x.Hits ($px / $x.HitScale) ($py / $x.HitScale)
        Select-FrEdObject $x $(if ($null -ne $h) { [string]$h.N } else { '' }) $true
    })
    $e.OkImg.Add_SizeChanged({ $x = $state.FrEd; if ($null -ne $x) { Update-FrEdHit $x } })
    $w.Add_PreviewKeyDown({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x) { return }
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
        if ($ctrl -and $ev.Key -eq 'F') {
            if (-not $x.OkTabCode.IsChecked) { $x.OkTabCode.IsChecked = $true }
            $sel = $x.OkCode.SelectedText
            if ($x.OkCode.TextArea.IsKeyboardFocused -and $sel -and $sel.Length -le 80 -and $sel -notmatch '[\r\n]') { $x.OkFind.Text = $sel }   # 4.7.0: oznaceni tekst u pretragu
            [void]$x.OkFind.Focus(); $x.OkFind.SelectAll(); $ev.Handled = $true; return
        }
        if ($ev.Key -eq 'F3') { Find-FrEdText $x ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift); $ev.Handled = $true; return }   # 4.7.0
        if ($ev.Key -eq 'F5') { Request-FrEdPreview $x 10; $ev.Handled = $true; return }
        if ($ctrl -and $ev.Key -eq 'S') { Write-FrEdDb $x; $ev.Handled = $true; return }
        if ($ctrl -and $ev.Key -eq 'H') { Show-FrReplace $x $true; $ev.Handled = $true; return }         # 4.9.0
        if ($ctrl -and $ev.Key -eq 'G') { Show-FrGoLine $x; $ev.Handled = $true; return }
        if ($ctrl -and $x.OkCode.TextArea.IsKeyboardFocused) {                                          # u kodu: velicina slova
            $z = $(switch ([string]$ev.Key) { 'OemPlus' { 1 } 'Add' { 1 } 'OemMinus' { -1 } 'Subtract' { -1 } 'D0' { 0 } 'NumPad0' { 0 } default { $null } })
            if ($null -ne $z) { Set-FrCodeSize $x $z; $ev.Handled = $true; return }
        }
        if (Invoke-FrZoomKey $x $ev) { $ev.Handled = $true }
    })
    $w.Add_Closing({
        param($s, $ev)
        $x = $state.FrEd
        if ($null -ne $x -and -not $x.CloseOk -and ($x.OkCode.Text -ne $x.Orig -or $x.ColsPending)) {
            $msg = $(if ($x.OkCode.Text -ne $x.Orig) { 'Kod oblika je izmijenjen, a nije upisan u Pantheon ni sačuvan. Zatvoriti bez upisa?' } else { 'Izbor kolona nije primijenjen u kod ni upisan u Pantheon. Zatvoriti bez toga?' })
            if (-not (Show-Confirm $x.Win 'Nesačuvane izmjene' $msg 'Zatvori' $true)) { $ev.Cancel = $true; return }
        }
        if ($null -ne $x) { $x.Timer.Stop(); $x.EdClosed = $true }
    })
    $w.Add_ContentRendered({ $x = $state.FrEd; if ($null -ne $x) { Update-FrEdPreview $x } })
    Update-FrEdDirty $e
    [void]$w.ShowDialog()
    $state.FrEd = $null
}
function Update-FrEdHeader($e) {
    $db = $e.Db
    $e.OkTitle.Text = "Oblik ispisa $($db.Code) · $($db.Name)"
    $bits = @()
    if ($db.Form) { $bits += "forma $($db.Form)" }
    if ($db.DocTypes) { $bits += "vrste $($db.DocTypes)" }
    if ($null -ne $db.Links) { $bits += "veza sa vrstama: $($db.Links)" }
    if ($null -ne $db.Users) { $bits += "prava korisnika: $($db.Users)" }
    if ($db.Default -eq 1) { $bits += 'podrazumijevani' }
    if ($db.CanEdit -eq 0) { $bits += 'zaštićen oblik (anCanEdit = 0: nadogradnja Pantheona ga može zamijeniti - bolje kopija)' }
    if (-not $db.Editable) { $bits += "zapisan kao $($db.Fmt) - upis odavde nije moguć, kopija da" }
    $e.OkInfo.Text = ($bits -join '  ·  ')
    $e.OkWrite.IsEnabled = [bool]$db.Editable
}
function Update-FrEdDesignUi($e) {
    $on = [bool]$e.Design
    if ($null -ne $e.OkDelDesign) { $dd = $(if ($on) { (Get-PrnDesigns)[$e.Design] } else { $null }); Show-Visible $e.OkDelDesign ($null -ne $dd -and [bool]$dd.Own) }   # 4.7.0
    Show-Visible $e.OkAccLbl $on; Show-Visible $e.OkAccents $on
    if ($null -ne $e.OkFont) { Show-Visible $e.OkFontLbl $on; Show-Visible $e.OkFont $on }
    $e.OkApply.IsEnabled = $on
    $cur = ''
    if ($on) { $d = (Get-PrnDesigns)[$e.Design]; $cur = $(if ($e.Accent) { $e.Accent } elseif ($d) { [string]$d.Akcent } else { '' }) }
    foreach ($hx in $e.AccBtns.Keys) {
        $r = $e.AccBtns[$hx]
        if ($hx -eq $cur) { $r.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'TextBrush') } else { $r.BorderBrush = [System.Windows.Media.Brushes]::Transparent }
    }
}
function Update-FrEdDirty($e) {
    $chg = ($e.OkCode.Text -ne $e.Orig)
    $e.OkWrite.Content = $(if ($chg) { 'Upiši u Pantheon' } else { 'Upiši u Pantheon (nema izmjena)' })
}
function Request-FrEdPreview($e, [int]$ms = 650) {
    if ($null -eq $e) { return }
    $e.Timer.Stop(); $e.Timer.Interval = [TimeSpan]::FromMilliseconds([Math]::Max(10, $ms)); $e.Timer.Start()
}
function Get-FrEdOpt($e) {
    $fo = ''; if ($null -ne $e.OkFont -and $e.OkFont.SelectedIndex -gt 0) { $fo = [string]$e.FontIds[$e.OkFont.SelectedIndex] }
    return @{ Fonts = ($e.OkFonts.IsChecked -eq $true); Colors = ($e.OkColors.IsChecked -eq $true); Lines = ($e.OkLines.IsChecked -eq $true); Font = $fo }
}
# pregled koda (i izabranog nacrta dok nije primijenjen)
function Update-FrEdPreview($e) {
    if ($null -eq $e) { return }
    $text = $e.OkCode.Text
    $mode = $e.Db.Enc.Mode
    $rep = Read-FrReport $text $mode
    if (-not $rep.Ok) {
        $xe = [Cer.CodeBox]::CheckXml($text); $e.ErrLine = [int]$xe[0]                 # 4.9.0: red sa greskom je oznacen u kodu
        $e.OkCode.SetError($e.ErrLine)
        $e.OkPrevState.Text = $(if ($e.ErrLine -gt 0) { "greška u redu $($e.ErrLine) (klikni)" } else { $rep.Err })
        $e.OkPrevState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
        $e.OkPrevState.ToolTip = $rep.Err; $e.OkImg.Opacity = 0.35
        Show-FrPrevErr $e $rep.Err
        return
    }
    $e.ErrLine = 0; $e.OkCode.SetError(0)
    Update-FrFontList $e                                                        # 4.7.0: fontovi u kodu (lista Font u kodu)
    $note = 'kod je ispravan'
    if ($e.OkAnaPanel.Visibility -eq 'Visible' -and $e.AnaText -cne $text) { Update-FrAna $e }   # 4.6.0: analiza prati kod
    $colsOn = ($e.OkColsPanel.Visibility -eq 'Visible')
    if (($colsOn -or (Test-FrColsChoice $e)) -and ($null -eq $e.Model -or $e.Model.Text -cne $text)) { Update-FrColsModel $e; if ($colsOn) { Build-FrColsList $e } }
    if (Test-FrColsChoice $e) {                                                 # 4.5.0: izbor kolona dok nije u kodu
        Update-FrColsPending $e
        $tab = Get-FrEdTab $e
        if ($e.ColsPending -and $null -ne $tab) {
            $cc = Convert-FrColumns $text $tab $e.Ch
            $r1 = Read-FrReport $cc.Text $mode
            if ($r1.Ok) { $text = $cc.Text; $rep = $r1; $note = 'izbor kolona (još nije u kodu - Primijeni u kod)' }
        }
    }
    if ($e.Pending -and $e.Design) {
        $cv = Convert-FrDesign $text $rep $e.Design $e.Accent (Get-FrEdOpt $e)
        $r2 = Read-FrReport $cv.Text $mode
        if ($r2.Ok) { $rep = $r2; $note = "nacrt $((Get-PrnDesigns)[$e.Design].Naziv)$(if ($e.ColsPending) { ' i izbor kolona' }) (još nije u kodu - Primijeni)" }
    }
    $e.Last = $rep
    if ($e.Page -ge $rep.Pages.Count) { $e.Page = $rep.Pages.Count - 1 }
    $e.OkPage.Text = "$($e.Page + 1) / $($rep.Pages.Count)"
    $e.OkPrevPage.IsEnabled = ($e.Page -gt 0); $e.OkNextPage.IsEnabled = ($e.Page -lt $rep.Pages.Count - 1)
    if ($rep.Dmp) { $e.OkPrevWait.Text = 'Oblik za matrični štampač (tekstualni) - pregled nije moguć; kod se može uređivati.'; $e.OkPrevWait.Visibility = 'Visible'; $e.OkImg.Source = $null; $e.Hits = $null; Update-FrEdHit $e; Show-FrPrevErr $e ''; return }
    $errs = New-Object System.Collections.ArrayList
    try {
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $hits = New-Object System.Collections.ArrayList
        $pxW = [int]$e.ZPx                                                          # 4.9.0: ostrija slika kad je pregled uvecan
        $bmp = New-FrPageBitmap $rep $e.Page $pxW $e.Rows $hits $errs
        try { $e.OkImg.Source = ConvertTo-PrnImageSource $bmp } finally { $bmp.Dispose() }
        $pg = $rep.Pages[[Math]::Max(0, [Math]::Min($rep.Pages.Count - 1, $e.Page))]
        $e.Hits = $hits; $e.HitScale = $pxW / ($pg.W * 100 / 25.4); $e.HitRep = $rep   # klik na pregled: piksel -> stoti dio inca
        Update-FrZoom $e
        Update-FrEdHit $e
        $e.OkImg.Opacity = 1; $e.OkPrevWait.Visibility = 'Collapsed'
        $e.OkPrevState.Text = "$note · $($sw.ElapsedMilliseconds) ms"; $e.OkPrevState.ToolTip = $null
        $e.OkPrevState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        if ($errs.Count) {                                                      # 4.7.0: polja koja se ne mogu nacrtati - crveni okvir u pregledu
            $e.OkPrevState.Text = "$($errs.Count) $(if ($errs.Count -eq 1) { 'polje nije nacrtano' } else { 'polja nisu nacrtana' }) (crveni okvir) · $note"
            $e.OkPrevState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'WarnBrush')
            Show-FrPrevErr $e ("Pregled je nacrtan, osim $(if ($errs.Count -eq 1) { 'jednog polja' } else { "$($errs.Count) polja" }) (crveni okvir na njegovom mjestu):`r`n" +
                (@($errs | Select-Object -First 8 | ForEach-Object { "- $($_.N) ($($_.T -replace '^Tfrx', ''), traka $($_.B)): $($_.M)" }) -join "`r`n") +
                "`r`nAko se ponavlja, pošalji ovaj tekst i XML oblika.")
        } else { Show-FrPrevErr $e '' }
    } catch {
        $msg = $_.Exception.Message; $where = ''
        try { $ii = $_.InvocationInfo; if ($ii -and $ii.ScriptLineNumber) { $where = " (red $($ii.ScriptLineNumber): $(([string]$ii.Line).Trim() -replace '\s+', ' '))" } } catch { }
        if ($where.Length -gt 220) { $where = $where.Substring(0, 220) + '...)' }
        $e.OkPrevState.Text = 'Pregled nije uspio - detalji ispod'; $e.OkPrevState.ToolTip = $msg
        $e.OkPrevState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'ErrBrush')
        Show-FrPrevErr $e ("Pregled nije uspio: $msg$where`r`nKod se i dalje može uređivati i upisati. Ako se ponavlja, pošalji ovaj tekst i XML oblika.")
    }
}
# 4.7.0: greska pregleda u polju ispod slike (moze se oznaciti i kopirati); '' = sakrij
function Show-FrPrevErr($e, [string]$text) {
    if ($null -eq $e.OkPrevErr) { return }
    $e.OkPrevErr.Text = $text
    Show-Visible $e.OkPrevErr ([bool]$text)
}
function Invoke-FrEdApply($e) {
    if ($null -eq $e -or -not $e.Design) { return }
    $rep = Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Nacrt se ne može primijeniti dok kod nije ispravan: $($rep.Err)" 'err'; return }
    $cv = Convert-FrDesign $e.OkCode.Text $rep $e.Design $e.Accent (Get-FrEdOpt $e)
    $e.Busy = $true
    try { $e.OkCode.SetCode($cv.Text) } finally { $e.Busy = $false }
    $e.Pending = $false
    Update-FrEdDirty $e
    $st = (@($cv.Stats.Keys | Sort-Object | ForEach-Object {
        $lbl = @{ TITLE = 'naslov'; NAME = 'naziv'; HEAD = 'zaglavlje kolona'; DATA = 'stavke'; TOTAL = 'zbir'; GRAND = 'za plaćanje'; BOX = 'okviri'; OTHER = 'ostali tekst'; LINE = 'linije i oblici' }[$_]
        "$lbl $($cv.Stats[$_])" }) -join ', ')
    Set-Msg $e.OkStatus "Nacrt $((Get-PrnDesigns)[$e.Design].Naziv) je u kodu: izmijenjeno $($cv.Count) objekata ($st)$(if ($cv.Fit) { "; tekst se ne siječe - prilagođeno $($cv.Fit) polja" }). U Pantheonu ništa nije promijenjeno dok ne klikneš Upiši ili Kopiraj." 'ok' -NoToast
    Request-FrEdPreview $e 10
}
function Find-FrEdText($e, [bool]$back) {
    $q = $e.OkFind.Text
    if (-not $q) { return }
    $t = $e.OkCode.Text
    $cmp = [System.StringComparison]::OrdinalIgnoreCase
    $i = -1
    if ($back) {
        $from = $e.OkCode.SelectionStart - 1
        if ($from -ge 0) { $i = $t.LastIndexOf($q, $from, $cmp) }
        if ($i -lt 0) { $i = $t.LastIndexOf($q, $cmp) }
    } else {
        $from = $e.OkCode.SelectionStart + $e.OkCode.SelectionLength
        if ($from -lt $t.Length) { $i = $t.IndexOf($q, $from, $cmp) }
        if ($i -lt 0) { $i = $t.IndexOf($q, $cmp) }
    }
    if ($i -lt 0) { $e.FindHit = $null; Update-FrFindMark $e; $e.OkPos.Text = 'nije pronađeno'; return }
    $e.FindHit = $null
    $e.OkCode.ShowRange($i, $q.Length)
    $e.FindHit = @{ I = $i; N = $q.Length }
    Update-FrFindMark $e
    Update-FrCodeState $e
}
# sve pojave trazenog teksta su obojene u kodu, trenutna je jaca (4.9.0: crta ih sam uredjivac)
function Update-FrFindMark($e) {
    $q = [string]$e.OkFind.Text
    $e.OkCode.SetFind($(if ($q.Length -ge 2 -or $null -ne $e.FindHit) { $q } else { '' }), $(if ($null -ne $e.FindHit) { $e.FindHit.I } else { -1 }))
}

# ---------- 4.9.0: uredjivac koda (Cer.CodeBox: AvalonEdit + dodaci, izvor alati\editor, prevod resursi\CerKod.dll.gz) ----------
# Sklop se ucitava iz memorije kad se prvi put otvori oblik. $false = nije ucitan (razlog u statusu).
function Import-CerKod {
    if ('Cer.CodeBox' -as [type]) { return $true }
    try {
        $gz = New-Object IO.Compression.GZipStream((New-Object IO.MemoryStream(, [Convert]::FromBase64String((Get-CerBase64 'resursi\CerKod.dll.gz')))), [IO.Compression.CompressionMode]::Decompress)
        $ms = New-Object IO.MemoryStream; $gz.CopyTo($ms); $gz.Dispose(); $ms.Position = 0
        [void][System.Runtime.Loader.AssemblyLoadContext]::Default.LoadFromStream($ms)            # Default: XAML nalazi sklop po imenu
        try { $lic = Join-Path $CerTypeDir 'AvalonEdit-LICENSE.txt'; if (-not (Test-Path -LiteralPath $lic)) { [IO.File]::WriteAllText($lic, (Get-CerText 'resursi\AvalonEdit-LICENSE.txt'), [Text.Encoding]::UTF8) } } catch { }      # MIT
        return [bool]('Cer.CodeBox' -as [type])
    } catch { $state.CerKodErr = $_.Exception.Message; return $false }
}
function Get-FrCodeColors {
    $p = Get-ThemePalette
    if (Test-ThemeDark) { return [string[]]@($p['TextBrush'], $p['ControlBrush'], '#6F7783', $p['RowSelectedBrush'], '#4EC9B0', '#9CDCFE', '#CE9178', '#7CA668', '#D7BA7D', '#FFC46B', $p['AccentBrush'], '#663A6EA5', '#FF6B6B') }
    return [string[]]@($p['TextBrush'], $p['ControlBrush'], '#98A0AB', '#F3F4F6', '#0B7A75', '#1F5FAF', '#A3400F', '#4F7A3A', '#8A6D00', '#B45309', $p['AccentBrush'], '#66A9C9EE', '#D92D20')
}
function Initialize-FrCodeBox($e) {
    if (-not (Import-CerKod)) { Set-Msg $fStatus "Uređivač koda se ne može učitati: $($state.CerKodErr)" 'err'; return $false }
    $c = New-Object Cer.CodeBox
    $c.SetColors((Get-FrCodeColors))
    $o = $(if ($ini.ContainsKey('Oblici')) { $ini['Oblici'] } else { @{} })
    foreach ($k in @('PrelomKoda', 'VelicinaKoda')) { if (-not $state.ColPrefs.ContainsKey("__$k")) { $state.ColPrefs["__$k"] = [string]$o[$k] } }
    $c.WordWrap = ($state.ColPrefs['__PrelomKoda'] -ne '0')
    $sz = 0.0; if ([double]::TryParse([string]$state.ColPrefs['__VelicinaKoda'], [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$sz) -and $sz -ge 8 -and $sz -le 30) { $c.FontSize = $sz }
    $e.OkCodeHost.Child = $c; $e.OkCode = $c
    foreach ($p in @(@('OkFindPrev', 'chevron-up'), @('OkFindNext', 'chevron-down'), @('OkFindRep', 'replace'), @('OkUndo', 'undo'), @('OkRedo', 'redo'), @('OkFormat', 'list-tree'),
                     @('OkWrap', 'wrap-text'), @('OkFold', 'fold'), @('OkUnfold', 'unfold'), @('OkSmaller', 'a-small'), @('OkBigger', 'a-large'))) { Set-CerBtnIcon $e[$p[0]] $p[1] '' }
    $e.OkFindPrev.Add_Click({ Find-FrEdText $state.FrEd $true })
    $e.OkFindNext.Add_Click({ Find-FrEdText $state.FrEd $false })
    $e.OkFindRep.Add_Click({ $x = $state.FrEd; Show-FrReplace $x ($x.OkRepBox.Visibility -ne 'Visible') })
    $e.OkUndo.Add_Click({ [void]$state.FrEd.OkCode.Undo() })
    $e.OkRedo.Add_Click({ [void]$state.FrEd.OkCode.Redo() })
    $e.OkFormat.Add_Click({ Invoke-FrFormat $state.FrEd })
    $e.OkWrap.Add_Click({ $x = $state.FrEd; $x.OkCode.WordWrap = -not $x.OkCode.WordWrap; Save-FrCodePref 'PrelomKoda' $(if ($x.OkCode.WordWrap) { '1' } else { '0' }); Update-FrCodeState $x })
    $e.OkFold.Add_Click({ $state.FrEd.OkCode.FoldAll($true) })
    $e.OkUnfold.Add_Click({ $state.FrEd.OkCode.FoldAll($false) })
    $e.OkSmaller.Add_Click({ Set-FrCodeSize $state.FrEd -1 })
    $e.OkBigger.Add_Click({ Set-FrCodeSize $state.FrEd 1 })
    $e.OkRepOne.Add_Click({ Invoke-FrReplace $state.FrEd $false })
    $e.OkRepAll.Add_Click({ Invoke-FrReplace $state.FrEd $true })
    $e.OkRepText.Add_KeyDown({ param($s, $ev) if ($ev.Key -eq 'Return') { $ev.Handled = $true; Invoke-FrReplace $state.FrEd $false } elseif ($ev.Key -eq 'Escape') { $ev.Handled = $true; Show-FrReplace $state.FrEd $false } })
    $e.OkPrevState.Add_MouseLeftButtonUp({ $x = $state.FrEd; if ($null -ne $x -and $x.ErrLine -gt 0) { $x.OkTabCode.IsChecked = $true; $x.OkCode.GoToLine($x.ErrLine) } })
    return $true
}
function Save-FrCodePref([string]$key, [string]$val) {
    if ([string]$state.ColPrefs["__$key"] -ceq $val) { return }
    if (Update-IniFile $IniFile ([ordered]@{ "Oblici/$key" = $val })) { $state.ColPrefs["__$key"] = $val }
}
function Set-FrCodeSize($e, [int]$dir) {
    $e.OkCode.Zoom($dir)
    Save-FrCodePref 'VelicinaKoda' $e.OkCode.FontSize.ToString([cultureinfo]::InvariantCulture)
}
# polozaj kursora ili broj pojava, dugmad Nazad / Naprijed, prelom
function Update-FrCodeState($e) {
    $c = $e.OkCode; if ($null -eq $c) { return }
    $ln = $c.LineOf($c.CaretOffset); $q = [string]$e.OkFind.Text
    $t = "red $ln, znak $($c.ColumnOf($c.CaretOffset))"
    if ($null -ne $e.FindHit) { $n = $c.Count($q, $e.FindHit.I); $t = "pojava $($n[0]) od $($n[1]) · red $($c.LineOf($e.FindHit.I))" }
    elseif ($c.SelectionLength -gt 0) { $t += " · označeno $($c.SelectionLength)" }
    $e.OkPos.Text = $t
    $e.OkUndo.IsEnabled = $c.CanUndo; $e.OkUndo.Opacity = $(if ($c.CanUndo) { 1 } else { 0.35 })
    $e.OkRedo.IsEnabled = $c.CanRedo; $e.OkRedo.Opacity = $(if ($c.CanRedo) { 1 } else { 0.35 })
    if ($c.WordWrap) { $e.OkWrap.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'AccentTextBrush') } else { $e.OkWrap.ClearValue([System.Windows.Controls.Control]::ForegroundProperty) }
}
function Show-FrReplace($e, [bool]$on) {
    if ($null -eq $e) { return }
    if ($on -and -not $e.OkTabCode.IsChecked) { $e.OkTabCode.IsChecked = $true }
    $sel = $e.OkCode.SelectedText
    if ($on -and $e.OkCode.TextArea.IsKeyboardFocused -and $sel -and $sel.Length -le 80 -and $sel -notmatch '[\r\n]') { $e.OkFind.Text = $sel }
    Show-Visible $e.OkRepBox $on
    if ($on) { if ($e.OkFind.Text) { [void]$e.OkRepText.Focus(); $e.OkRepText.SelectAll() } else { [void]$e.OkFind.Focus() } } else { [void]$e.OkCode.TextArea.Focus() }
}
function Invoke-FrReplace($e, [bool]$all) {
    $q = [string]$e.OkFind.Text; $to = [string]$e.OkRepText.Text
    if (-not $q) { Set-Msg $e.OkStatus 'Upiši šta se traži.' 'err'; [void]$e.OkFind.Focus(); return }
    if ($all) {
        $n = $e.OkCode.ReplaceAll($q, $to)
        $e.FindHit = $null; Update-FrFindMark $e
        if ($n -eq 0) { Set-Msg $e.OkStatus "'$q' nije nađeno u kodu." 'muted' -NoToast; return }
        Set-Msg $e.OkStatus "Zamijenjeno pojava: $n ('$q' -> '$to'). Nazad: Ctrl+Z u kodu. U Pantheonu ništa nije promijenjeno dok ne klikneš Upiši." 'ok' -NoToast
        return
    }
    if ($e.OkCode.SelectedText -and $e.OkCode.SelectedText.Equals($q, [System.StringComparison]::OrdinalIgnoreCase)) {
        $at = $e.OkCode.SelectionStart
        $e.FindHit = $null
        $e.OkCode.Document.Replace($at, $e.OkCode.SelectionLength, $to)
        $e.OkCode.Select($at + $to.Length, 0)
    }
    Find-FrEdText $e $false
}
function Show-FrGoLine($e) {
    if (-not $e.OkTabCode.IsChecked) { $e.OkTabCode.IsChecked = $true }
    $max = $e.OkCode.LineCount
    $ans = Show-CerPrompt $e.Win 'Idi na red' "Broj reda u kodu, od 1 do $max." 'Red' ([string]$e.OkCode.LineOf($e.OkCode.CaretOffset)) 8 'Idi'
    if (-not $ans.Ok) { return }
    $n = 0; if (-not [int]::TryParse($ans.Text.Trim(), [ref]$n)) { Set-Msg $e.OkStatus 'Upiši broj reda.' 'err'; return }
    $e.OkCode.GoToLine($n)
}
# uvlacenje i jedna oznaka po redu; vrijednosti atributa ostaju iste (provjerava sam uredjivac), pa se izgled oblika ne mijenja
function Invoke-FrFormat($e) {
    $t = $e.OkCode.Text
    $f = [Cer.CodeBox]::Format($t)
    if ($null -eq $f) {
        $er = [Cer.CodeBox]::CheckXml($t)
        Set-Msg $e.OkStatus $(if ($er[0] -gt 0) { "Kod se ne može formatirati dok nije ispravan (red $($er[0])): $($er[1])" } else { 'Kod se ne može formatirati: između oznaka ima tekst koji bi se promijenio.' }) 'err'
        return
    }
    if ($f -ceq $t) { Set-Msg $e.OkStatus 'Kod je već formatiran.' 'muted' -NoToast; return }
    $e.OkCode.SetCode($f)
    Set-Msg $e.OkStatus 'Kod je formatiran. Promijenjene su samo praznine između oznaka, izgled oblika je isti. Nazad: Ctrl+Z u kodu.' 'ok' -NoToast
}

# ---------- 4.9.0: uvecanje pregleda i cijeli ekran ----------
# ZMode: 'page' = cijela strana, 'width' = sirina, 'pct' = procenat (100 % = stvarna velicina na papiru, 96 dpi)
$FrZooms = @(50, 75, 100, 125, 150, 200, 300, 400)
function Initialize-FrZoom($e) {
    $e.ZMode = 'page'; $e.ZPct = 100.0; $e.ZPx = 940; $e.Pan = $null; $e.FullWin = $null; $e.FullHost = $null
    Set-CerBtnIcon $e.OkZoomOut 'zoom-out' ''; Set-CerBtnIcon $e.OkZoomIn 'zoom-in' ''; Set-CerBtnIcon $e.OkFull 'maximize' 'Cijeli ekran'
    $e.ZFill = $true
    foreach ($t in (@('Cijela strana', 'Širina') + @($FrZooms | ForEach-Object { "$_ %" }))) { [void]$e.OkZoom.Items.Add($t) }
    $e.OkZoom.SelectedIndex = 0; $e.ZFill = $false
    $e.OkZoom.Add_SelectionChanged({
        $x = $state.FrEd; if ($null -eq $x -or $x.ZFill -or $x.OkZoom.SelectedIndex -lt 0) { return }
        switch ($x.OkZoom.SelectedIndex) { 0 { Set-FrZoom $x 'page' 0 $null } 1 { Set-FrZoom $x 'width' 0 $null } default { if ($x.OkZoom.SelectedIndex -lt 2 + $FrZooms.Count) { Set-FrZoom $x 'pct' $FrZooms[$x.OkZoom.SelectedIndex - 2] $null } } }
    })
    $e.OkZoomIn.Add_Click({ Step-FrZoom $state.FrEd 1 $null })
    $e.OkZoomOut.Add_Click({ Step-FrZoom $state.FrEd -1 $null })
    $e.OkFull.Add_Click({ $x = $state.FrEd; if ($null -ne $x.FullWin) { $x.FullWin.Hide() } else { Show-FrFull $x } })
    $e.OkPrevScroll.Add_SizeChanged({ $x = $state.FrEd; if ($null -ne $x -and $x.ZMode -ne 'pct') { Update-FrZoom $x } })
    $e.OkPrevScroll.Add_PreviewMouseWheel({
        param($s, $ev)
        if (-not ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { return }
        $ev.Handled = $true; $x = $state.FrEd
        Step-FrZoom $x $(if ($ev.Delta -gt 0) { 1 } else { -1 }) $ev.GetPosition($x.OkPrevScroll)
    })
    # pomjeranje uvecanog pregleda prevlacenjem; klik bez pomjeranja i dalje bira polje
    $e.OkImg.Add_MouseLeftButtonDown({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x) { return }
        $x.Pan = @{ P = $ev.GetPosition($x.OkPrevScroll); H = $x.OkPrevScroll.HorizontalOffset; V = $x.OkPrevScroll.VerticalOffset; Moved = $false }
        [void]$x.OkImg.CaptureMouse()
    })
    $e.OkImg.Add_MouseMove({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x -or $null -eq $x.Pan -or $ev.LeftButton -ne 'Pressed') { return }
        $p = $ev.GetPosition($x.OkPrevScroll); $dx = $p.X - $x.Pan.P.X; $dy = $p.Y - $x.Pan.P.Y
        if (-not $x.Pan.Moved -and [Math]::Abs($dx) + [Math]::Abs($dy) -lt 6) { return }
        if ($x.OkPrevScroll.ScrollableWidth -le 0 -and $x.OkPrevScroll.ScrollableHeight -le 0) { return }
        $x.Pan.Moved = $true; $x.OkImg.Cursor = [System.Windows.Input.Cursors]::SizeAll
        $x.OkPrevScroll.ScrollToHorizontalOffset($x.Pan.H - $dx); $x.OkPrevScroll.ScrollToVerticalOffset($x.Pan.V - $dy)
    })
}
function Get-FrPageDip($e) {
    if ($null -eq $e.Last -or $e.Last.Dmp) { return $null }
    $pg = $e.Last.Pages[[Math]::Max(0, [Math]::Min($e.Last.Pages.Count - 1, $e.Page))]
    if ($pg.W -le 0 -or $pg.H -le 0) { return $null }
    return @{ W = $pg.W * 96 / 25.4; H = $pg.H * 96 / 25.4 }
}
# $at = tacka (u OkPrevScroll) koja ostaje na mjestu; $null = sredina
function Set-FrZoom($e, [string]$mode, [double]$pct, $at) {
    $sv = $e.OkPrevScroll; $img = $e.OkImg
    if ($null -eq $at) { $at = New-Object System.Windows.Point(($sv.ViewportWidth / 2), ($sv.ViewportHeight / 2)) }
    $rel = $null
    if ($mode -eq 'pct' -and $img.ActualWidth -gt 0) { $q = $sv.TranslatePoint($at, $img); $rel = @(($q.X / $img.ActualWidth), ($q.Y / [Math]::Max(1, $img.ActualHeight))) }
    $e.ZMode = $mode; if ($mode -eq 'pct') { $e.ZPct = [Math]::Max(20, [Math]::Min(600, $pct)) }
    Update-FrZoom $e
    if ($null -ne $rel) {
        $sv.UpdateLayout()
        $q = $img.TranslatePoint((New-Object System.Windows.Point(($rel[0] * $img.ActualWidth), ($rel[1] * $img.ActualHeight))), $sv)
        $sv.ScrollToHorizontalOffset($sv.HorizontalOffset + $q.X - $at.X); $sv.ScrollToVerticalOffset($sv.VerticalOffset + $q.Y - $at.Y)
    }
}
function Step-FrZoom($e, [int]$dir, $at) {
    $pg = Get-FrPageDip $e; if ($null -eq $pg -or $e.OkImg.ActualWidth -le 0) { return }
    $now = 100 * $e.OkImg.ActualWidth / $pg.W
    Set-FrZoom $e 'pct' ([Math]::Round($now * $(if ($dir -gt 0) { 1.2 } else { 1 / 1.2 }))) $at
}
# sirina slike za izabrani nacin; ostrija slika se nacrta naknadno kad se dovoljno uveca
function Update-FrZoom($e) {
    $pg = Get-FrPageDip $e; $sv = $e.OkPrevScroll
    if ($null -eq $pg -or $null -eq $e.OkImg.Source -or $sv.ActualWidth -lt 60 -or $sv.ActualHeight -lt 60) { return }
    $bar = $(if ($e.ZMode -eq 'page') { 'Hidden' } else { 'Auto' })
    $sv.HorizontalScrollBarVisibility = $(if ($e.ZMode -eq 'width') { 'Hidden' } else { $bar }); $sv.VerticalScrollBarVisibility = $bar
    $aw = $sv.ActualWidth - 26; $ah = $sv.ActualHeight - 26
    $w = $(switch ($e.ZMode) { 'page' { [Math]::Min($aw, $ah * $pg.W / $pg.H) } 'width' { $aw - 16 } default { $pg.W * $e.ZPct / 100 } })
    $w = [Math]::Max(40, [Math]::Floor($w))
    if ([Math]::Abs([double]$(if ([double]::IsNaN($e.OkImg.Width)) { 0 } else { $e.OkImg.Width }) - $w) -gt 0.5) { $e.OkImg.Width = $w }
    $e.ZFill = $true
    try {
        while ($e.OkZoom.Items.Count -gt 2 + $FrZooms.Count) { $e.OkZoom.Items.RemoveAt($e.OkZoom.Items.Count - 1) }
        if ($e.ZMode -eq 'page') { $e.OkZoom.SelectedIndex = 0 } elseif ($e.ZMode -eq 'width') { $e.OkZoom.SelectedIndex = 1 }
        else {
            $ix = [Array]::IndexOf($FrZooms, [int]$e.ZPct)
            if ($ix -ge 0) { $e.OkZoom.SelectedIndex = $ix + 2 } else { [void]$e.OkZoom.Items.Add("$([int]$e.ZPct) %"); $e.OkZoom.SelectedIndex = $e.OkZoom.Items.Count - 1 }
        }
    } finally { $e.ZFill = $false }
    $dpi = 1.0; try { $dpi = [System.Windows.Media.VisualTreeHelper]::GetDpi($sv).DpiScaleX } catch { }
    $px = [int][Math]::Max(940, [Math]::Min(2800, [Math]::Ceiling($w * $dpi / 100) * 100))
    if ($px -gt $e.ZPx * 1.1 -or $px -lt $e.ZPx * 0.5) { $e.ZPx = $px; Request-FrEdPreview $e 220 }
}
# tastatura: Ctrl +, -, 0 (cijela strana), 1 (100 %), F11; $true = obradjeno
function Invoke-FrZoomKey($e, $ev) {
    if ($ev.Key -eq 'F11') { if ($null -ne $e.FullWin) { $e.FullWin.Hide() } else { Show-FrFull $e }; return $true }
    if (-not ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) { return $false }
    switch ([string]$ev.Key) {
        { $_ -in 'OemPlus', 'Add' } { Step-FrZoom $e 1 $null; return $true }
        { $_ -in 'OemMinus', 'Subtract' } { Step-FrZoom $e -1 $null; return $true }
        { $_ -in 'D0', 'NumPad0' } { Set-FrZoom $e 'page' 0 $null; return $true }
        { $_ -in 'D1', 'NumPad1' } { Set-FrZoom $e 'pct' 100 $null; return $true }
    }
    return $false
}
# pregled preko cijelog ekrana: isti pregled (strane, broj redova, klik na polje) preseli se u prozor bez okvira na istom monitoru.
# Prozor se sakrije, a ne zatvori (zatvara se sa uredjivacem): oblacic (ToolTip) pregleda ostaje vezan za prozor u kome se pokazao,
# pa bi prvo pomjeranje misa poslije zatvaranja javilo 'Invalid window handle'.
function Show-FrFull($e) {
    if ($null -ne $e.FullWin) { return }
    $w = $e.FullHost; $new = ($null -eq $w)
    if ($new) { $w = New-WpfWindow $oblikEkranXaml; $w.Owner = $e.Win; $e.FullHost = $w }
    $slot = $w.FindName('EkranSlot'); $mode = $e.ZMode; $pct = $e.ZPct
    try {
        $src = [System.Windows.PresentationSource]::FromVisual($e.Win); $k = $src.CompositionTarget.TransformFromDevice
        $b = [System.Windows.Forms.Screen]::FromHandle((New-Object System.Windows.Interop.WindowInteropHelper($e.Win)).Handle).Bounds
        $p0 = $k.Transform((New-Object System.Windows.Point($b.Left, $b.Top))); $p1 = $k.Transform((New-Object System.Windows.Point($b.Right, $b.Bottom)))
        $w.Left = $p0.X; $w.Top = $p0.Y; $w.Width = $p1.X - $p0.X; $w.Height = $p1.Y - $p0.Y
    } catch { $w.WindowState = 'Maximized' }
    $w.Topmost = $true                                                          # i preko trake zadataka
    if ($new) {
    $w.Add_Closing({ param($s, $ev) $x = $state.FrEd; if ($null -ne $x -and -not $x.EdClosed) { $ev.Cancel = $true; $s.Hide() } })      # Alt+F4
    $w.Add_PreviewKeyDown({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x) { return }
        if ($ev.Key -eq 'Escape') { $ev.Handled = $true; $s.Hide(); return }
        if ($ev.Key -eq 'F5') { $ev.Handled = $true; Request-FrEdPreview $x 10; return }
        if ($ev.Key -eq 'PageDown' -or $ev.Key -eq 'PageUp') {
            $ev.Handled = $true; $d = $(if ($ev.Key -eq 'PageDown') { 1 } else { -1 })
            if ($null -ne $x.Last -and $x.Page + $d -ge 0 -and $x.Page + $d -lt $x.Last.Pages.Count) { $x.Page += $d; Request-FrEdPreview $x 10 }
            return
        }
        if (Invoke-FrZoomKey $x $ev) { $ev.Handled = $true }
    })
    }
    $e.OkPrevSlot.Child = $null; $slot.Child = $e.OkPrevPanel; $e.FullWin = $w
    Set-CerBtnIcon $e.OkFull 'minimize' 'Zatvori (Esc)'
    $e.ZMode = 'page'
    try { [void]$w.ShowDialog() }
    finally {
        $slot.Child = $null; $e.OkPrevSlot.Child = $e.OkPrevPanel; $e.FullWin = $null
        Set-CerBtnIcon $e.OkFull 'maximize' 'Cijeli ekran'
        $e.ZMode = $mode; $e.ZPct = $pct
        $e.OkPrevScroll.UpdateLayout(); Update-FrZoom $e
        [void]$e.Win.Activate()
    }
}
# 4.7.0: lista nacrta (ugradjeni + svoji); $selId = koji izabrati ('' = Bez nacrta)
function Update-FrEdDesignList($e, [string]$selId) {
    $e.Filling = $true
    try {
        $e.OkDesign.Items.Clear()
        [void]$e.OkDesign.Items.Add('Bez nacrta (kod kakav je)')
        $e.DesignIds = @('')
        $all = Get-PrnDesigns -Reload
        foreach ($id in $all.Keys) { if ($id -eq 'KLASIK') { continue }; [void]$e.OkDesign.Items.Add([string]$all[$id].Naziv + $(if ($all[$id].Own) { '  (moj)' } else { '' })); $e.DesignIds += $id }
        $ix = [Array]::IndexOf($e.DesignIds, $selId)
        $e.OkDesign.SelectedIndex = [Math]::Max(0, $ix)
    } finally { $e.Filling = $false }
    $e.Design = [string]$e.DesignIds[[Math]::Max(0, $e.OkDesign.SelectedIndex)]
    if ($null -ne $e.AccBtns) { Update-FrEdDesignUi $e }
}
# 4.7.0: fontovi iz koda u listi "Font u kodu" (ostaje izabran isti ako ga jos ima)
function Update-FrFontList($e) {
    if ($null -eq $e.OkFontFrom) { return }
    $text = $e.OkCode.Text
    if ($e.FontText -ceq $text) { return }
    $e.FontText = $text
    $cur = $(if ($e.OkFontFrom.SelectedIndex -ge 0 -and $null -ne $e.FontFromIds) { [string]$e.FontFromIds[$e.OkFontFrom.SelectedIndex] } else { '*' })
    $use = Get-FrFontUse $text
    $e.OkFontFrom.Items.Clear(); $e.FontFromIds = @('*')
    $nAll = 0; foreach ($u in $use) { if (-not $u.Skip) { $nAll += $u.Count } }
    [void]$e.OkFontFrom.Items.Add("Svi fontovi teksta ($nAll)")
    foreach ($u in $use) { [void]$e.OkFontFrom.Items.Add("$($u.Name) ($($u.Count))$(if ($u.Skip) { ' - simbol / barkod' })"); $e.FontFromIds += $u.Name }
    $ix = 0; for ($i = 1; $i -lt $e.FontFromIds.Count; $i++) { if ($e.FontFromIds[$i] -ieq $cur) { $ix = $i } }
    $e.OkFontFrom.SelectedIndex = $ix
    $e.OkFontNote.Text = $(if ($use.Count) { 'U kodu: ' + ((@($use | Select-Object -First 4 | ForEach-Object { $_.Name })) -join ', ') + $(if ($use.Count -gt 4) { " i još $($use.Count - 4)" } else { '' }) } else { 'U kodu nema fontova.' })
}
# 4.7.0: Zamijeni font - samo Font.Name u kodu (velicina, debljina i boja ostaju)
function Invoke-FrFontSwap($e) {
    if ($null -eq $e) { return }
    $to = ([string]$e.OkFontTo.Text).Trim()
    if (-not $to -or $to.Length -gt 60 -or $to -match '[<>"&]') { Set-Msg $e.OkStatus 'Upiši ime novog fonta (npr. Segoe UI).' 'err'; [void]$e.OkFontTo.Focus(); return }
    $from = $(if ($e.OkFontFrom.SelectedIndex -ge 0) { [string]$e.FontFromIds[$e.OkFontFrom.SelectedIndex] } else { '*' })
    $rep = Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Font se ne može zamijeniti dok kod nije ispravan: $($rep.Err)" 'err'; return }
    $cv = Convert-FrFontSwap $e.OkCode.Text $from $to ($e.OkFontFit.IsChecked -eq $true) $e.Db.Enc.Mode
    if ($cv.Count -eq 0) { Set-Msg $e.OkStatus "Nema šta da se zamijeni: $(if ($from -eq '*') { 'svi fontovi teksta su već' } else { "font $from nije u kodu ili je već" }) $to." 'muted' -NoToast; return }
    $e.Busy = $true
    try { $e.OkCode.SetCode($cv.Text) } finally { $e.Busy = $false }
    Update-FrEdDirty $e; $e.FontText = $null; Update-FrFontList $e
    $inst = $true
    try { $ic = New-Object System.Drawing.Text.InstalledFontCollection; $inst = (@($ic.Families | Where-Object { $_.Name -ieq $to }).Count -gt 0); $ic.Dispose() } catch { $inst = $true }
    Set-Msg $e.OkStatus ("Font u kodu: $(if ($from -eq '*') { 'svi fontovi teksta' } else { $from }) -> $to u $($cv.Count) $(if ($cv.Count -eq 1) { 'polju' } else { 'polja' })." +
        $(if ($cv.Fit) { " Tekst se ne siječe: visina ili razmak redova prilagođeni kod $($cv.Fit) polja$(if ($cv.FitBands) { " (trake više: $($cv.FitBands))" })." } else { '' }) +
        $(if ($cv.Rtf) { " RTF polja ($($cv.Rtf)) zadržavaju svoj font (on je u samom RTF tekstu)." } else { '' }) +
        $(if (-not $inst) { " Font $to nije instaliran na ovom računaru - pregled i Pantheon ga zamjenjuju drugim." } else { '' }) +
        ' U Pantheonu ništa nije promijenjeno dok ne klikneš Upiši ili Kopiraj.') $(if ($inst) { 'ok' } else { 'err' }) -NoToast
    Request-FrEdPreview $e 10
}
# 4.7.0: Sacuvaj kao nacrt - sta je prepoznato u kodu i naziv
function Show-FrDesignBox($e) {
    if ($null -eq $e) { return }
    $rep = Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Nacrt se ne može napraviti dok kod nije ispravan: $($rep.Err)" 'err'; return }
    $d = Get-FrDesignFromCode $rep
    if ($null -eq $d) { Set-Msg $e.OkStatus 'U kodu nema prepoznatih polja (naslov, zaglavlje kolona, stavke, zbir...) - nacrt se ne može napraviti.' 'err'; return }
    $e.NewDesign = $d
    $rl = @($d.Uloge.Keys | ForEach-Object { $FrRoleNames[$_] }) -join ', '
    $e.OkDesignInfo.Text = "Prepoznato u kodu$(if ($e.Pending -and $e.Design) { ' (kod kakav je - izabrani nacrt još nije primijenjen)' }): $($d.Opis). Stil po ulozi: $rl." +
        " Nacrt primijenjen na drugi oblik mijenja samo fontove, boje, pozadine i linije polja iste uloge - položaji ostaju. U prozoru za štampu (PDF iz Cer IT-a) koristi font, boju i raspored koji najviše liče."
    $nm = [string]$e.Db.Name; if ($nm.Length -gt 40) { $nm = $nm.Substring(0, 40).Trim() }
    $e.OkDesignName.Text = $nm
    Show-Visible $e.OkCopyBox $false
    Show-Visible $e.OkDesignBox $true
    [void]$e.OkDesignName.Focus(); $e.OkDesignName.SelectAll()
}
function Invoke-FrDesignSave($e) {
    if ($null -eq $e -or $null -eq $e.NewDesign) { return }
    $nm = ([string]$e.OkDesignName.Text -replace '\s+', ' ').Trim()
    if ($nm.Length -lt 2) { Set-Msg $e.OkStatus 'Upiši naziv nacrta (najmanje 2 znaka).' 'err'; [void]$e.OkDesignName.Focus(); return }
    $all = Get-PrnDesigns -Reload
    $builtin = @($all.Keys | Where-Object { -not $all[$_].Own })
    $id = Get-FrDesignId $nm $builtin
    if ($all.Contains($id) -and $all[$id].Own) {
        if (-not (Show-Confirm $e.Win 'Nacrt ispisa' "Nacrt '$($all[$id].Naziv)' već postoji među tvojim nacrtima. Zamijeniti ga ovim?" 'Zamijeni' $false)) { return }
    }
    try { $p = Save-FrDesignToFile $e.NewDesign $id $nm $e.Db.Code } catch { Set-Msg $e.OkStatus ('Nacrt nije sačuvan: ' + $_.Exception.Message) 'err'; return }
    Update-FrEdDesignList $e ''
    Show-Visible $e.OkDesignBox $false
    Set-Msg $e.OkStatus "Nacrt '$nm' je sačuvan ($p). Biraš ga u listi Nacrt kod drugih oblika i u prozoru za štampu." 'ok'
}
function Remove-FrEdOwnDesign($e) {
    if ($null -eq $e -or -not $e.Design) { return }
    $d = (Get-PrnDesigns)[$e.Design]
    if ($null -eq $d -or -not $d.Own) { return }
    if (-not (Show-Confirm $e.Win 'Nacrt ispisa' "Obrisati svoj nacrt '$($d.Naziv)'? Oblici u Pantheonu se ne mijenjaju (nacrt je samo predložak u Cer IT-u)." 'Obriši' $true)) { return }
    try { $ok = Remove-FrDesignFromFile $e.Design } catch { Set-Msg $e.OkStatus ('Nacrt nije obrisan: ' + $_.Exception.Message) 'err'; return }
    $e.Pending = $false
    Update-FrEdDesignList $e ''
    Request-FrEdPreview $e 10
    Set-Msg $e.OkStatus $(if ($ok) { "Nacrt '$($d.Naziv)' je obrisan." } else { 'Nacrt nije pronađen u fajlu.' }) $(if ($ok) { 'ok' } else { 'err' }) -NoToast
}
# ---------- 4.6.0: kartica Analiza u uredjivacu ----------
function Show-FrEdTab($e, [string]$which) {
    Show-Visible $e.OkCodePanel ($which -eq 'code'); Show-Visible $e.OkColsPanel ($which -eq 'cols'); Show-Visible $e.OkAnaPanel ($which -eq 'ana')
    Show-Visible $e.OkStylePanel ($which -eq 'style')                           # 4.8.0
}
function Update-FrAna($e, [bool]$force = $false) {
    if ($null -eq $e) { return }
    $text = $e.OkCode.Text
    if (-not $force -and $e.AnaText -ceq $text) { return }
    $e.AnaText = $text
    $e.OkAnaList.Children.Clear()
    $rep = Read-FrReport $text $e.Db.Enc.Mode
    if (-not $rep.Ok) { $e.OkAnaScore.Text = '-'; $e.OkAnaLevel.Text = 'Kod nije ispravan'; $e.OkAnaSum.Text = $rep.Err; $e.OkAnaMetrics.Text = ''; return }
    $prn = ($e.OkAnaPrint.IsChecked -eq $true)                                  # 4.8.2: Stampa (podrazumijevano) ili Brzina
    $a = $(if ($prn) { Get-FrPrint $text $rep } else { Get-FrPerf $text $rep $text.Length })
    $e.Ana = $a
    $e.OkAnaNote.Text = $(if ($prn) { 'Analiza čita samo kod oblika: položaje, fontove i boje. Ne vidi stvarne podatke ni šta Pantheon pri ispisu sakrije ili pomjeri, pa konačnu provjeru daje probni ispis iz Pantheona.' }
                              else { 'Analiza čita samo kod oblika (procjena iz onoga što FastReport radi za svaku stavku). Stvarno vrijeme zavisi i od Pantheona, baze, mreže i broja stavki.' })
    $e.OkAnaScore.Text = [string]$a.Score
    $e.OkAnaScore.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($a.Score -ge 80) { 'OkBrush' } elseif ($a.Score -ge 50) { 'WarnBrush' } else { 'ErrBrush' }))
    $nH = @($a.Items | Where-Object { $_.Sev -eq 'H' }).Count; $nM = @($a.Items | Where-Object { $_.Sev -eq 'M' }).Count
    $e.OkAnaLevel.Text = "$($a.Level.Substring(0, 1).ToUpper() + $a.Level.Substring(1))$(if (-not $prn) { ' oblik za PDF i Excel' })" + $(if ($nH + $nM) { ' · ' + ((@($(if ($nH) { "$nH visoko" }), $(if ($nM) { "$nM srednje" })) | Where-Object { $_ }) -join ', ') } else { '' })
    $e.OkAnaSum.Text = $a.Sum
    $e.OkAnaMetrics.Text = (@($a.Metrics.Keys | ForEach-Object { "$($_): $($a.Metrics[$_])" }) -join '   ·   ')
    foreach ($it in $a.Items) { [void]$e.OkAnaList.Children.Add((New-FrAnaCard $e $it)) }
}
# 4.8.2: ocjena i nalazi kao tekst (Kopiraj nalaze)
function Copy-FrAna($e) {
    if ($null -eq $e -or $null -eq $e.Ana) { return }
    $a = $e.Ana; $prn = ($e.OkAnaPrint.IsChecked -eq $true)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("Oblik $($e.Db.Code) ($($e.Db.Name)) - $(if ($prn) { 'štampa' } else { 'brzina (PDF i Excel)' }): $($a.Score)/100, $($a.Level)")
    [void]$sb.AppendLine((@($a.Metrics.Keys | ForEach-Object { "$($_): $($a.Metrics[$_])" }) -join '; '))
    foreach ($it in $a.Items) {
        if ($it.Sev -eq 'OK') { continue }
        [void]$sb.AppendLine().AppendLine("[$($FrAnaSev[$it.Sev])] $($it.Title)")
        if ($it.Text) { [void]$sb.AppendLine($it.Text) }
        if ($it.Fix) { [void]$sb.AppendLine('Prijedlog: ' + $it.Fix) }
    }
    Set-CerClipboard $sb.ToString() "nalazi za $($e.Db.Code)"
}
function New-FrAnaCard($e, $it) {
    $br = @{ H = 'ErrBrush'; M = 'WarnBrush'; L = 'MutedBrush'; OK = 'OkBrush' }[$it.Sev]
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius(8); $bd.BorderThickness = New-Object System.Windows.Thickness(1)
    $bd.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8); $bd.Padding = New-Object System.Windows.Thickness(0)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush'); $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(4)
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star)
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1)
    $bar = New-Object System.Windows.Controls.Border
    $bar.CornerRadius = New-Object System.Windows.CornerRadius(8, 0, 0, 8); $bar.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $br)
    [void]$g.Children.Add($bar)
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Margin = New-Object System.Windows.Thickness(12, 9, 12, 10)
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    $hd = New-Object System.Windows.Controls.TextBlock
    $hd.Text = "$($FrAnaSev[$it.Sev])  ·  $($it.For)"; $hd.FontSize = 10.5; $hd.FontWeight = 'SemiBold'
    $hd.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $br)
    [void]$sp.Children.Add($hd)
    $t1 = New-Object System.Windows.Controls.TextBlock; $t1.Text = $it.Title; $t1.FontSize = 13.5; $t1.FontWeight = 'SemiBold'; $t1.TextWrapping = 'Wrap'; $t1.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
    [void]$sp.Children.Add($t1)
    if ($it.Text) { $t2 = New-Object System.Windows.Controls.TextBlock; $t2.Text = $it.Text; $t2.FontSize = 12; $t2.TextWrapping = 'Wrap'; $t2.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0); [void]$sp.Children.Add($t2) }
    if ($it.Fix) {
        $t3 = New-Object System.Windows.Controls.TextBlock; $t3.Text = 'Prijedlog: ' + $it.Fix; $t3.FontSize = 12; $t3.TextWrapping = 'Wrap'; $t3.Margin = New-Object System.Windows.Thickness(0, 4, 0, 0)
        $t3.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush'); [void]$sp.Children.Add($t3)
    }
    if ($it.Tags.Count -or $it.Act) {
        $bs = New-Object System.Windows.Controls.WrapPanel; $bs.Margin = New-Object System.Windows.Thickness(0, 8, 0, 0)
        if ($it.Tags.Count) {
            $b = New-Object System.Windows.Controls.Button
            $b.Height = 30; $b.Padding = New-Object System.Windows.Thickness(12, 0, 12, 0); $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
            $b.Content = $(if ($it.Tags.Count -gt 1) { "Pokaži (1 od $($it.Tags.Count)): $($it.Tags[0])" } else { "Pokaži: $($it.Tags[0])" })
            $b.ToolTip = 'Označi polje na pregledu i njegov tag u kodu (sljedeći klik = sljedeće polje)'
            $b.Tag = @{ Tags = @($it.Tags); I = 0 }
            $b.Add_Click({
                param($s, $ev)
                $x = $state.FrEd; if ($null -eq $x) { return }
                $t = $s.Tag; $n = [string]$t.Tags[$t.I]
                Select-FrEdObject $x $n $true
                $t.I = ($t.I + 1) % $t.Tags.Count
                if ($t.Tags.Count -gt 1) { $s.Content = "Pokaži ($($t.I + 1) od $($t.Tags.Count)): $($t.Tags[$t.I])" }
            })
            [void]$bs.Children.Add($b)
            $c = New-Object System.Windows.Controls.Button
            $c.Height = 30; $c.Padding = New-Object System.Windows.Thickness(12, 0, 12, 0); $c.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0)
            $c.Content = 'U kodu'; $c.ToolTip = 'Prebaci na kod sa označenim tagom'; $c.Tag = [string]$it.Tags[0]
            $c.Add_Click({ param($s, $ev) $x = $state.FrEd; if ($null -eq $x) { return }; $n = $(if ($x.HitName -and $x.HitName -ne '') { $x.HitName } else { [string]$s.Tag }); [void](Show-FrEdTag $x $n $true) })
            [void]$bs.Children.Add($c)
        }
        if ($it.Act -eq 'ALIGN') {
            $al = New-Object System.Windows.Controls.Button
            $al.Style = $e.Win.FindResource('AccentButton'); $al.Height = 30; $al.Padding = New-Object System.Windows.Thickness(14, 0, 14, 0)
            $al.Content = 'Poravnaj u kodu'; $al.ToolTip = 'Stavke i zbirovi tabele dobiju Left / Width svog natpisa iz zaglavlja. U Pantheonu ništa dok ne klikneš Upiši ili Kopiraj.'
            $al.Add_Click({ Invoke-FrAnaAlign $state.FrEd })
            [void]$bs.Children.Add($al)
        }
        [void]$sp.Children.Add($bs)
    }
    [void]$g.Children.Add($sp)
    $bd.Child = $g
    return $bd
}
function Invoke-FrAnaAlign($e) {
    if ($null -eq $e) { return }
    $rep = Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Poravnanje nije moguće dok kod nije ispravan: $($rep.Err)" 'err'; return }
    $tabs = Get-FrTables $rep
    if ($tabs.Count -eq 0 -or $null -eq $tabs[0].Head) { Set-Msg $e.OkStatus 'Tabela sa zaglavljem nije pronađena.' 'muted' -NoToast; return }
    $plan = Get-FrAlignPlan $tabs[0]
    if ($plan.Count -eq 0) { Set-Msg $e.OkStatus 'Ivice su već poravnate.' 'muted' -NoToast; return }
    $cv = Convert-FrAlign $e.OkCode.Text $plan
    $e.Busy = $true
    try { $e.OkCode.SetCode($cv.Text) } finally { $e.Busy = $false }
    Update-FrEdDirty $e
    Set-Msg $e.OkStatus "Poravnato u kodu: $($cv.Count) polja tabele dobilo je ivice natpisa iz zaglavlja (Left / Width). U Pantheonu ništa dok ne klikneš Upiši ili Kopiraj." 'ok' -NoToast
    Update-FrAna $e $true
    Request-FrEdPreview $e 10
}
# ---------- 4.5.0: Kolone i polja (lijevo u uredjivacu) i klik na pregled ----------
function Reset-FrCols($e) {
    $e.Ch = @{ Hide = @{}; Order = @(); Give = ''; Squeeze = ($e.OkSqueeze.IsChecked -eq $true) }
    $e.GiveSet = $false; $e.ColsPending = $false
}
function Test-FrColsChoice($e) { return ($null -ne $e.Ch -and ($e.Ch.Hide.Count -gt 0 -or ($null -ne $e.Ch.Order -and @($e.Ch.Order).Count -gt 0))) }
# analiza koda (samo kad se kod promijenio): $e.Model = @{ Ok; Err; Text; Rep; Tabs }
function Update-FrColsModel($e) {
    $text = $e.OkCode.Text
    if ($null -ne $e.Model -and $e.Model.Text -ceq $text) { return }
    $rep = Read-FrReport $text $e.Db.Enc.Mode
    if (-not $rep.Ok) { $e.Model = @{ Ok = $false; Err = $rep.Err; Text = $text; Tabs = @() } }
    else { $e.Model = @{ Ok = $true; Text = $text; Rep = $rep; Tabs = (Get-FrTables $rep) } }
    $e.Filling = $true
    try {
        $e.OkTable.Items.Clear()
        $idx = 0
        for ($i = 0; $i -lt $e.Model.Tabs.Count; $i++) { [void]$e.OkTable.Items.Add([string]$e.Model.Tabs[$i].Label); if ($e.Model.Tabs[$i].Key -eq $e.TabKey) { $idx = $i } }
        if ($e.Model.Tabs.Count -gt 0) { $e.OkTable.SelectedIndex = $idx; $e.TabKey = $e.Model.Tabs[$idx].Key } else { $e.TabKey = '' }
        Update-FrGiveCombo $e
    } finally { $e.Filling = $false }
}
function Get-FrEdTab($e) {
    if ($null -eq $e.Model) { return $null }
    foreach ($t in $e.Model.Tabs) { if ($t.Key -eq $e.TabKey) { return $t } }
    return $null
}
function Get-FrColsOrder($tab, $ch) {
    $ids = New-Object System.Collections.ArrayList
    $all = @($tab.Cols | ForEach-Object { $_.Id })
    foreach ($id in @($ch.Order)) { if ($all -contains $id -and -not $ids.Contains($id)) { [void]$ids.Add($id) } }
    foreach ($id in $all) { if (-not $ids.Contains($id)) { [void]$ids.Add($id) } }
    return , $ids
}
# ko dobija oslobodjeni prostor: podrazumijevano najsira tekstualna kolona (obicno Naziv)
function Update-FrGiveCombo($e) {
    $tab = Get-FrEdTab $e
    $was = $e.Filling; $e.Filling = $true
    try {
        $e.OkGive.Items.Clear(); $e.GiveIds = @('')
        [void]$e.OkGive.Items.Add('(niko - ostaje prazan prostor)')
        if ($null -eq $tab) { $e.OkGive.SelectedIndex = 0; return }
        foreach ($c in $tab.Cols) { [void]$e.OkGive.Items.Add([string]$c.Title); $e.GiveIds += $c.Id }
        if (-not $e.GiveSet) {
            $best = $null
            foreach ($c in $tab.Cols) { if (-not $c.Hidden -and $c.Data[0].Kind -eq 'MEMO' -and ($null -eq $best -or $c.RefW -gt $best.RefW)) { $best = $c } }
            $e.Ch.Give = $(if ($null -ne $best) { $best.Id } else { '' })
        }
        $i = [Array]::IndexOf([string[]]$e.GiveIds, [string]$e.Ch.Give)
        $e.OkGive.SelectedIndex = [Math]::Max(0, $i)
    } finally { $e.Filling = $was }
}
# jedan red u spisku: kvacica, naslov i opis, sirina, strelice, tag u kodu
function New-FrColRow($e, [string]$key, [string]$title, [string]$sub, [bool]$on, [string]$extra, $names, [string]$moveId, [bool]$up, [bool]$down, [string]$tag, [string]$tip) {
    $bd = New-Object System.Windows.Controls.Border
    $bd.Padding = New-Object System.Windows.Thickness(8, 5, 4, 5); $bd.CornerRadius = New-Object System.Windows.CornerRadius(6)
    $bd.Margin = New-Object System.Windows.Thickness(0, 0, 0, 2); $bd.Background = [System.Windows.Media.Brushes]::Transparent
    if ($tip) { $bd.ToolTip = $tip }
    $g = New-Object System.Windows.Controls.Grid
    foreach ($wd in @('Auto', '*', 'Auto', 'Auto')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($wd -eq '*') { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { [System.Windows.GridLength]::Auto })
        [void]$g.ColumnDefinitions.Add($cd)
    }
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.IsChecked = $on; $cb.VerticalAlignment = 'Center'; $cb.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0); $cb.Tag = $key
    $cb.ToolTip = 'Kvačica = štampa se'
    $cb.Add_Click({
        param($s, $ev)
        $x = $state.FrEd; if ($null -eq $x) { return }
        $x.Ch.Hide[[string]$s.Tag] = ($s.IsChecked -ne $true)
        try { $s.Parent.Children[1].Opacity = $(if ($s.IsChecked -eq $true) { 1.0 } else { 0.55 }) } catch { }
        Update-FrColsPending $x; Request-FrEdPreview $x 120
    })
    [void]$g.Children.Add($cb)
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.VerticalAlignment = 'Center'; $sp.Opacity = $(if ($on) { 1.0 } else { 0.55 })
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = $title; $t1.FontWeight = 'SemiBold'; $t1.TextTrimming = 'CharacterEllipsis'
    [void]$sp.Children.Add($t1)
    if ($sub) {
        $t2 = New-Object System.Windows.Controls.TextBlock
        $t2.Text = $sub; $t2.FontSize = 11.5; $t2.TextTrimming = 'CharacterEllipsis'; $t2.Margin = New-Object System.Windows.Thickness(0, 1, 0, 0)
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t2)
    }
    [void]$g.Children.Add($sp)
    if ($extra) {
        $t3 = New-Object System.Windows.Controls.TextBlock
        $t3.Text = $extra; $t3.FontSize = 11.5; $t3.VerticalAlignment = 'Center'; $t3.Margin = New-Object System.Windows.Thickness(8, 0, 6, 0)
        $t3.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [System.Windows.Controls.Grid]::SetColumn($t3, 2)
        [void]$g.Children.Add($t3)
    }
    $bs = New-Object System.Windows.Controls.StackPanel
    $bs.Orientation = 'Horizontal'; $bs.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($bs, 3)
    $mk = {
        param([int]$glyph, [string]$tt, [string]$tg, [bool]$en, [scriptblock]$act)
        $b = New-Object System.Windows.Controls.Button
        $b.Style = $e.Win.FindResource('IconButton'); $b.Content = [string][char]$glyph; $b.FontSize = 12; $b.ToolTip = $tt; $b.Tag = $tg; $b.IsEnabled = $en
        if (-not $en) { $b.Opacity = 0.3 }
        $b.Add_Click($act)
        [void]$bs.Children.Add($b)
    }
    if ($moveId) {
        & $mk 0xE70E 'Kolona ulijevo (ranije u redu)' $moveId $up { param($s, $ev) Move-FrCol $state.FrEd ([string]$s.Tag) -1 }
        & $mk 0xE70D 'Kolona udesno (kasnije u redu)' $moveId $down { param($s, $ev) Move-FrCol $state.FrEd ([string]$s.Tag) 1 }
    }
    & $mk 0xE943 "Prikaži tag u kodu ($tag)" $tag $true { param($s, $ev) Show-FrEdTag $state.FrEd ([string]$s.Tag) $true }
    [void]$g.Children.Add($bs)
    $bd.Child = $g
    $bd.Tag = $tag
    $bd.Add_MouseLeftButtonUp({ param($s, $ev) if ($ev.OriginalSource -is [System.Windows.Controls.TextBlock] -or $ev.OriginalSource -is [System.Windows.Controls.StackPanel] -or $ev.OriginalSource -is [System.Windows.Controls.Grid]) { Select-FrEdObject $state.FrEd ([string]$s.Tag) $false } })
    foreach ($n in @($names)) { if ($n) { $e.ColRows[[string]$n] = $bd } }
    return $bd
}
function Add-FrColsHead($e, [string]$text, [string]$hint) {
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text; $t.FontWeight = 'SemiBold'; $t.FontSize = 13.5; $t.Margin = New-Object System.Windows.Thickness(2, $(if ($e.OkColsList.Children.Count) { 14 } else { 2 }), 0, 2)
    [void]$e.OkColsList.Children.Add($t)
    if ($hint) {
        $h = New-Object System.Windows.Controls.TextBlock
        $h.Text = $hint; $h.FontSize = 11.5; $h.TextWrapping = 'Wrap'; $h.Margin = New-Object System.Windows.Thickness(2, 0, 0, 6)
        $h.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$e.OkColsList.Children.Add($h)
    }
}
function Build-FrColsList($e) {
    $off = $e.OkColsScroll.VerticalOffset
    $e.OkColsList.Children.Clear(); $e.ColRows = @{}; $e.MarkRow = $null
    if ($null -eq $e.Model) { return }
    if (-not $e.Model.Ok) { Add-FrColsHead $e 'Kod nije ispravan' $e.Model.Err; return }
    $tab = Get-FrEdTab $e
    if ($null -eq $tab) { Add-FrColsHead $e 'Nema tabele' 'U ovom obliku nema trake sa podacima (stavke) - kolone se biraju samo u tabelama. Polja i dalje možeš naći klikom na pregled.'; return }
    $mm = 25.4 / 96
    $eff = { param([string]$k, [bool]$orig) if ($e.Ch.Hide.ContainsKey($k)) { return -not [bool]$e.Ch.Hide[$k] }; return -not $orig }
    $byId = @{}; foreach ($c in $tab.Cols) { $byId[$c.Id] = $c }
    $ord = Get-FrColsOrder $tab $e.Ch
    Add-FrColsHead $e "Kolone ($($ord.Count), lijevo → desno)" 'Kvačica = kolona se štampa (natpis u zaglavlju, podatak u stavci i zbir ispod, ako postoji). Strelice mijenjaju redoslijed. Sakrivena kolona ostaje u kodu (Visible="False") i vraća se kvačicom.'
    for ($i = 0; $i -lt $ord.Count; $i++) {
        $c = $byId[$ord[$i]]
        $bits = @()
        if ($c.Title -ne $c.DataLabel) { $bits += $c.DataLabel }
        if ($c.Desc -and $c.Desc -ne $c.Title) { $bits += $c.Desc }
        if ($c.Src -like 'SQL*') { $bits += $c.Src }
        $tags = @($c.Data | ForEach-Object { $_.Name }) -join ', '
        if ($c.Heads.Count) { $tags += " · zaglavlje $(@($c.Heads | ForEach-Object { $_.Name }) -join ', ')" }
        if ($c.Foot.Count) { $tags += " · zbir $(@($c.Foot | ForEach-Object { $_.Name }) -join ', ')" }
        $bits += "tag $tags"
        $row = New-FrColRow $e ('c:' + $c.Id) $c.Title ($bits -join ' · ') (& $eff ('c:' + $c.Id) ([bool]$c.Hidden)) ('{0:N1} mm' -f ($c.RefW * $mm)) $c.Names $c.Id ($i -gt 0) ($i -lt $ord.Count - 1) $c.Data[0].Name ''
        [void]$e.OkColsList.Children.Add($row)
    }
    if ($tab.Rows.Count) {
        Add-FrColsHead $e 'Redovi ispod stavke' 'Polja u istoj traci ispod prvog reda (npr. opis, dobavljač, slika). Sakriveno se ne štampa; sa "Zatvori prazan prostor" stavka postaje niža.'
        foreach ($r in $tab.Rows) {
            $ttl = $(if ($r.Desc) { $r.Desc } else { $r.Label })
            $bits = @(); if ($r.Label -ne $ttl) { $bits += $r.Label }; if ($r.Src -like 'SQL*') { $bits += $r.Src }; $bits += "tag $($r.Id)"
            $row = New-FrColRow $e ('r:' + $r.Id) $ttl ($bits -join ' · ') (& $eff ('r:' + $r.Id) ([bool]$r.Hidden)) ('{0:N1} mm visine' -f ($r.O.H * $mm)) @($r.Id) '' $false $false $r.Id ''
            [void]$e.OkColsList.Children.Add($row)
        }
    }
    if ($tab.Kids.Count) {
        Add-FrColsHead $e 'Trake ispod stavke' 'Posebne trake koje se štampaju poslije svake stavke. Sakrivaju se traka i polja u njoj: ako je Pantheon ili skripta oblika uključi (npr. kad stavka ima napomenu), polja ostaju sakrivena.'
        foreach ($k in $tab.Kids) {
            $row = New-FrColRow $e ('k:' + $k.Id) "Traka $($k.Id)" ($k.Label + $(if ($k.Script) { ' · uključuje je Pantheon / skripta' } else { '' })) (& $eff ('k:' + $k.Id) ([bool]$k.Hidden)) ('{0:N1} mm visine' -f ($k.H * $mm)) (@($k.Id) + @($k.B.Objs | ForEach-Object { $_.Name })) '' $false $false $k.Id ''
            [void]$e.OkColsList.Children.Add($row)
        }
    }
    $e.OkColsScroll.ScrollToVerticalOffset($off)
    if ($e.HitName -and $e.ColRows.ContainsKey($e.HitName)) { Set-FrColRowMark $e $e.HitName }
}
# izbor vs kod: koliko se mijenja (pregled to vec prikazuje)
function Update-FrColsPending($e) {
    $e.Ch.Squeeze = ($e.OkSqueeze.IsChecked -eq $true)
    $tab = Get-FrEdTab $e
    $cv = $null
    if ($null -ne $tab -and (Test-FrColsChoice $e)) { $cv = Convert-FrColumns $e.OkCode.Text $tab $e.Ch }
    $e.ColsPending = ($null -ne $cv -and $cv.Count -gt 0)
    $e.OkColsApply.IsEnabled = $e.ColsPending
    $e.OkTable.IsEnabled = -not $e.ColsPending
    if ($e.ColsPending) {
        $s = $cv.Stat; $bits = @()
        if ($s.Hidden) { $bits += "sakriveno $($s.Hidden)" }; if ($s.Shown) { $bits += "vraćeno $($s.Shown)" }
        if ($s.Moved) { $bits += "pomjereno / prošireno kolona $($s.Moved)" }; if ($s.Squeezed -gt 0) { $bits += ('stavka niža {0:N1} mm' -f ($s.Squeezed * 25.4 / 96)) }
        $e.OkColsState.Text = "Pregled prikazuje izbor, kod još ne: $($bits -join ', '). Klikni Primijeni u kod."
        $e.OkColsState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'WarnBrush')
        $e.OkTabNote.Text = 'Izbor kolona još nije u kodu (Kolone i polja → Primijeni u kod).'
    } else {
        $e.OkColsState.Text = $(if ($null -ne $tab) { 'Kvačica = štampa se. Pregled desno se osvježava odmah; u kod ide tek sa Primijeni u kod.' } else { '' })
        $e.OkColsState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $e.OkTabNote.Text = 'Klik na polje u pregledu pokazuje njegov tag u kodu.'
    }
}
function Move-FrCol($e, [string]$id, [int]$dir) {
    $tab = Get-FrEdTab $e; if ($null -eq $tab) { return }
    $ord = Get-FrColsOrder $tab $e.Ch
    $i = $ord.IndexOf($id); $j = $i + $dir
    if ($i -lt 0 -or $j -lt 0 -or $j -ge $ord.Count) { return }
    $t = $ord[$i]; $ord[$i] = $ord[$j]; $ord[$j] = $t
    $orig = @($tab.Cols | ForEach-Object { $_.Id })
    if ((@($ord) -join '|') -eq ($orig -join '|')) { $e.Ch.Order = @() } else { $e.Ch.Order = @($ord) }     # dodjela, ne $(...): prazan niz bi postao $null
    Build-FrColsList $e; Update-FrColsPending $e; Request-FrEdPreview $e 60
}
function Invoke-FrColsApply($e) {
    $tab = Get-FrEdTab $e
    if ($null -eq $tab -or -not (Test-FrColsChoice $e)) { return }
    $rep = Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Izbor se ne može primijeniti dok kod nije ispravan: $($rep.Err)" 'err'; return }
    $cv = Convert-FrColumns $e.OkCode.Text $tab $e.Ch
    if ($cv.Count -eq 0) { Set-Msg $e.OkStatus 'Izbor ne mijenja kod (sve je već tako).' 'muted' -NoToast; return }
    $e.Busy = $true
    try { $e.OkCode.SetCode($cv.Text) } finally { $e.Busy = $false }
    $give = $e.Ch.Give; $set = $e.GiveSet
    Reset-FrCols $e
    $e.Ch.Give = $give; $e.GiveSet = $set
    Update-FrColsModel $e; Build-FrColsList $e; Update-FrColsPending $e; Update-FrEdDirty $e
    $s = $cv.Stat; $bits = @()
    if ($s.Hidden) { $bits += "sakriveno $($s.Hidden)" }; if ($s.Shown) { $bits += "vraćeno $($s.Shown)" }
    if ($s.Moved) { $bits += "pomjereno / prošireno kolona $($s.Moved)" }; if ($s.Squeezed -gt 0) { $bits += ('stavka niža {0:N1} mm' -f ($s.Squeezed * 25.4 / 96)) }
    Set-Msg $e.OkStatus "Izbor kolona je u kodu: $($bits -join ', ') (izmijenjeno oznaka: $($cv.Count)). U Pantheonu ništa dok ne klikneš Upiši ili Kopiraj." 'ok' -NoToast
    Request-FrEdPreview $e 10
}
# tag u kodu: oznaci i pomjeri; $toCode = prebaci na karticu Kod
function Show-FrEdTag($e, [string]$name, [bool]$toCode) {
    if ($null -eq $e -or -not $name) { return $null }
    $r = Get-FrTagRange $e.OkCode.Text $name
    if ($null -eq $r) { Set-Msg $e.OkStatus "Tag sa imenom $name nije nađen u kodu." 'err' -NoToast; return $null }
    if ($toCode) { $e.OkTabCode.IsChecked = $true }
    $e.OkCode.ShowRange($r.Start, $r.Length)                                    # sakriven kod (kartica Kolone) - pomjera se kad se prikaze
    if ($toCode) { [void]$e.OkCode.TextArea.Focus() }
    return $r
}
function Set-FrColRowMark($e, [string]$name) {
    if ($null -ne $e.MarkRow) { $e.MarkRow.Background = [System.Windows.Media.Brushes]::Transparent; $e.MarkRow = $null }
    if (-not $name -or $null -eq $e.ColRows -or -not $e.ColRows.ContainsKey($name)) { return }
    $b = $e.ColRows[$name]
    $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'RowSelectedBrush')
    $e.MarkRow = $b
    try { $b.BringIntoView() } catch { }
}
# polje izabrano klikom na pregled (ili u spisku): okvir na pregledu, tag u kodu, opis u stanju
function Select-FrEdObject($e, [string]$name, [bool]$fromPreview) {
    if ($null -eq $e) { return }
    $e.HitName = $name
    Update-FrEdHit $e
    if (-not $name) { Set-FrColRowMark $e ''; Set-Msg $e.OkStatus 'Na tom mjestu pregleda nema polja.' 'muted' -NoToast; return }
    Set-FrColRowMark $e $name
    if ($e.OkTabStyle.IsChecked -eq $true) { Select-FrStObject $e $name ($fromPreview -and [bool]([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)) }   # 4.8.0
    $rep = $(if ($null -ne $e.HitRep) { $e.HitRep } else { Read-FrReport $e.OkCode.Text $e.Db.Enc.Mode })
    $info = $(if ($rep.Ok) { Get-FrObjByName $rep $name } else { $null })
    $r = Show-FrEdTag $e $name $false
    $bits = @($name)
    if ($null -ne $info) {
        if ($null -ne $info.O) {
            $bits[0] = "$name ($($info.O.Type))"
            $fi = Get-FrFieldInfo $info.O ([string]$rep.Script)
            $d = $fi.Label; if ($fi.Desc -and $fi.Desc -ne $fi.Label) { $d += " = $($fi.Desc)" }; if ($fi.Src -like 'SQL*') { $d += " ($($fi.Src))" }
            $bits += $d
        }
        $bk = Get-FrBandKind $info.B.Type
        if ($null -ne $info.O) { $bits += "traka $($info.B.Name) ($bk)" }
    }
    if ($null -ne $r) { $bits += "kod: red $($r.Line)" }
    $tip = $(if ($e.ColRows.ContainsKey($name)) { 'Sakrivanje: kvačica u Kolone i polja.' } else { 'Sakrivanje u kodu: Visible="False" u ovom tagu.' })
    Set-Msg $e.OkStatus (($bits -join ' · ') + '. ' + $tip) 'muted' -NoToast
}
# okvir oko izabranog polja (prvo pojavljivanje na strani)
function Update-FrEdHit($e) {
    $e.OkHit.Visibility = 'Collapsed'
    if (-not $e.HitName -or $null -eq $e.Hits -or $null -eq $e.OkImg.Source -or $e.OkImg.ActualWidth -le 0) { return }
    $h = $null; foreach ($x in $e.Hits) { if ($x.N -eq $e.HitName) { $h = $x; break } }
    if ($null -eq $h) { return }
    $f = $e.HitScale * $e.OkImg.ActualWidth / [Math]::Max(1, $e.OkImg.Source.PixelWidth)
    $aw = $e.OkImg.ActualWidth; $ah = $e.OkImg.ActualHeight                    # okvir ostaje unutar slike (ne mijenja velicinu pregleda)
    $l = [Math]::Max(0, [Math]::Min($aw - 6, $h.X * $f - 2)); $t = [Math]::Max(0, [Math]::Min($ah - 6, $h.Y * $f - 2))
    $e.OkHit.Margin = New-Object System.Windows.Thickness($l, $t, 0, 0)
    $e.OkHit.Width = [Math]::Max(6, [Math]::Min($aw - $l, $h.W * $f + 4)); $e.OkHit.Height = [Math]::Max(6, [Math]::Min($ah - $t, $h.H * $f + 4))
    $e.OkHit.Visibility = 'Visible'
}
# ---------- 4.8.0: kartica Stil polja (izbor polja + izgled koji dobijaju) ----------
$FrStNo = '(bez promjene)'
$FrStHA = @('', 'haLeft', 'haCenter', 'haRight', 'haBlock'); $FrStVA = @('', 'vaTop', 'vaCenter', 'vaBottom')
$FrStFrames = @('', 'none', 'all', 'bottom', 'top', 'tb', 'lr'); $FrStFmts = @('', 'text', 'int', 'n2', 'n3', 'n4', 'f2', 'date', 'datetime')
# boje koje oblik vec koristi (najcesce prve; bez crne, bijele i providne)
function Get-FrDocColors([string]$text, [int]$max = 6) {
    $c = @{}
    foreach ($m in [regex]::Matches($text, '\s(?:Font\.Color|Fill\.BackColor|Frame\.Color|Color)\s*=\s*"([^"]*)"')) {
        $hx = ConvertFrom-FrColor $m.Groups[1].Value ''
        if (-not $hx -or $hx -eq '#000000' -or $hx -eq '#FFFFFF') { continue }
        $c[$hx] = 1 + [int]$c[$hx]
    }
    return @(@($c.Keys | Sort-Object @{ Expression = { $c[$_] }; Descending = $true }, @{ Expression = { $_ } }) | Select-Object -First $max)
}
function Initialize-FrStyleUi($e) {
    $fill = { param($cb, $items) $cb.Items.Clear(); foreach ($i in $items) { [void]$cb.Items.Add([string]$i) }; $cb.SelectedIndex = 0 }
    $doc = @(Get-FrDocColors $e.Orig | ForEach-Object { "Iz oblika $_" })
    $acc = @($PrnAccents.Keys | ForEach-Object { "$($PrnAccents[$_]) $_" })
    $base = @('Crna #000000', 'Tamna #1F2328', 'Siva #6B7280', 'Svijetlo siva #C9CED6', 'Bijela #FFFFFF')
    & $fill $e.OkStFont (@($FrStNo) + (Get-PrnFontList $true))
    & $fill $e.OkStSize @($FrStNo, '6', '7', '8', '9', '10', '11', '12', '14', '16', '18', '20', '24')
    & $fill $e.OkStBold @('Debljina - bez promjene', 'Podebljano', 'Obično')
    & $fill $e.OkStItalic @('Kurziv - bez promjene', 'Kurziv', 'Uspravno')
    & $fill $e.OkStUnder @('Podvlačenje - bez promjene', 'Podvučeno', 'Bez podvlačenja')
    & $fill $e.OkStColor (@($FrStNo) + $base + $doc + $acc)
    & $fill $e.OkStFill (@($FrStNo, 'Bez pozadine', 'Svijetla kartica #F4F5F7', 'Svijetlo siva #EEF0F3') + $doc + $acc + @('Bijela #FFFFFF'))
    & $fill $e.OkStHA @('Vodoravno - bez promjene', 'Lijevo', 'Centar', 'Desno', 'Obostrano')
    & $fill $e.OkStVA @('Okomito - bez promjene', 'Gore', 'Sredina', 'Dolje')
    & $fill $e.OkStVis @($FrStNo, 'Prikaži', 'Sakrij')
    & $fill $e.OkStFrame @('Okvir - bez promjene', 'Bez okvira', 'Okvir oko polja', 'Linija dolje', 'Linija gore', 'Gore i dolje', 'Lijevo i desno')
    & $fill $e.OkStFrameColor (@($FrStNo) + $base + $doc + $acc)
    & $fill $e.OkStFrameW @($FrStNo, '0.5', '1', '1.5', '2', '3')
    & $fill $e.OkStFormat @('Format - bez promjene', 'Bez formata (kako dođe)', 'Cijeli broj 1.234', '2 decimale 1.234,56', '3 decimale 1.234,567', '4 decimale 1.234,5678',
                            '2 decimale bez tačke 1234,56', 'Datum 31.12.2026', 'Datum i vrijeme 31.12.2026 14:05')
    & $fill $e.OkStZeros @('Nula - bez promjene', 'Nula se ne prikazuje', 'Nula se prikazuje')
    & $fill $e.OkStPart @('Cijela kolona', 'Samo natpis (zaglavlje)', 'Samo stavka', 'Samo zbir')
}
# podesavanja iz kontrola: @{ St; Err; Any; Sum } (Sum = sta ce se promijeniti, za natpis)
function Get-FrStOpts($e) {
    $st = @{ Font = ''; Size = 0; Bold = $null; Italic = $null; Under = $null; Color = ''; Fill = ''; HA = ''; VA = ''; Frame = ''; FrameColor = ''; FrameW = 0; Format = ''; Zeros = $null; Visible = $null }
    $err = @(); $sum = @()
    $txt = { param($cb) $t = ([string]$cb.Text).Trim(); if ($t -eq $FrStNo) { return '' }; return $t }
    $tri = { param($cb) if ($cb.SelectedIndex -eq 1) { return $true }; if ($cb.SelectedIndex -eq 2) { return $false }; return $null }
    $col = {
        param($cb, [bool]$isFill)
        $t = & $txt $cb; if (-not $t) { return '' }
        if ($isFill -and $t -like 'Bez pozadine*') { return 'none' }
        $m = [regex]::Match($t, '#?\b([0-9A-Fa-f]{6})\b'); if ($m.Success) { return '#' + $m.Groups[1].Value.ToUpperInvariant() }
        return '?'
    }
    $ft = & $txt $e.OkStFont
    if ($ft) { if ($ft.Length -gt 60 -or $ft -match '[<>"&]') { $err += 'ime fonta' } else { $st.Font = $ft; $sum += $ft } }
    $sz = (& $txt $e.OkStSize) -replace '\s*pt$', '' -replace ',', '.'
    if ($sz) { $v = 0.0; if ([double]::TryParse($sz, [System.Globalization.NumberStyles]::Float, $FrInv, [ref]$v) -and $v -ge 4 -and $v -le 72) { $st.Size = $v; $sum += "$v pt" } else { $err += 'veličina (4 do 72 pt)' } }
    $st.Bold = & $tri $e.OkStBold; if ($null -ne $st.Bold) { $sum += $(if ($st.Bold) { 'podebljano' } else { 'obično' }) }
    $st.Italic = & $tri $e.OkStItalic; if ($null -ne $st.Italic) { $sum += $(if ($st.Italic) { 'kurziv' } else { 'uspravno' }) }
    $st.Under = & $tri $e.OkStUnder; if ($null -ne $st.Under) { $sum += $(if ($st.Under) { 'podvučeno' } else { 'bez podvlačenja' }) }
    $st.Color = & $col $e.OkStColor $false; if ($st.Color -eq '?') { $err += 'boja slova (#RRGGBB)'; $st.Color = '' } elseif ($st.Color) { $sum += "boja $($st.Color)" }
    $st.Fill = & $col $e.OkStFill $true; if ($st.Fill -eq '?') { $err += 'pozadina (#RRGGBB ili Bez pozadine)'; $st.Fill = '' } elseif ($st.Fill) { $sum += $(if ($st.Fill -eq 'none') { 'bez pozadine' } else { "pozadina $($st.Fill)" }) }
    $st.HA = $FrStHA[[Math]::Max(0, $e.OkStHA.SelectedIndex)]; if ($st.HA) { $sum += ([string]$e.OkStHA.SelectedItem).ToLower() }
    $st.VA = $FrStVA[[Math]::Max(0, $e.OkStVA.SelectedIndex)]; if ($st.VA) { $sum += ([string]$e.OkStVA.SelectedItem).ToLower() }
    $st.Frame = $FrStFrames[[Math]::Max(0, $e.OkStFrame.SelectedIndex)]; if ($st.Frame) { $sum += ([string]$e.OkStFrame.SelectedItem).ToLower() }
    $st.FrameColor = & $col $e.OkStFrameColor $false; if ($st.FrameColor -eq '?') { $err += 'boja okvira (#RRGGBB)'; $st.FrameColor = '' } elseif ($st.FrameColor) { $sum += "okvir $($st.FrameColor)" }
    $fw = (& $txt $e.OkStFrameW) -replace ',', '.'
    if ($fw) { $v = 0.0; if ([double]::TryParse($fw, [System.Globalization.NumberStyles]::Float, $FrInv, [ref]$v) -and $v -gt 0 -and $v -le 10) { $st.FrameW = $v; $sum += "debljina okvira $v" } else { $err += 'debljina okvira (do 10)' } }
    $st.Format = $FrStFmts[[Math]::Max(0, $e.OkStFormat.SelectedIndex)]; if ($st.Format) { $sum += ([string]$e.OkStFormat.SelectedItem).ToLower() }
    $st.Zeros = & $tri $e.OkStZeros; if ($null -ne $st.Zeros) { $sum += ([string]$e.OkStZeros.SelectedItem).ToLower() }
    $st.Visible = & $tri $e.OkStVis; if ($null -ne $st.Visible) { $sum += $(if ($st.Visible) { 'prikazano' } else { 'sakriveno' }) }
    return @{ St = $st; Err = ($err -join ', '); Any = ($sum.Count -gt 0); Sum = ($sum -join ', ') }
}
function Reset-FrStOpts($e) {
    foreach ($cb in @($e.OkStFont, $e.OkStSize, $e.OkStBold, $e.OkStItalic, $e.OkStUnder, $e.OkStColor, $e.OkStFill, $e.OkStHA, $e.OkStVA, $e.OkStVis,
                      $e.OkStFrame, $e.OkStFrameColor, $e.OkStFrameW, $e.OkStFormat, $e.OkStZeros)) { $cb.SelectedIndex = 0; if ($cb.IsEditable) { $cb.Text = [string]$cb.Items[0] } }
    Update-FrStState $e
}
function Add-FrStHead($e, [string]$text, [string]$hint) {
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text; $t.FontWeight = 'SemiBold'; $t.FontSize = 13.5; $t.TextTrimming = 'CharacterEllipsis'
    $t.Margin = New-Object System.Windows.Thickness(2, $(if ($e.OkStList.Children.Count) { 12 } else { 2 }), 0, 2)
    [void]$e.OkStList.Children.Add($t)
    if ($hint) {
        $h = New-Object System.Windows.Controls.TextBlock
        $h.Text = $hint; $h.FontSize = 11.5; $h.TextWrapping = 'Wrap'; $h.Margin = New-Object System.Windows.Thickness(2, 0, 0, 4)
        $h.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$e.OkStList.Children.Add($h)
    }
}
function New-FrStRow($e, $it) {
    $bd = New-Object System.Windows.Controls.Border
    $bd.Padding = New-Object System.Windows.Thickness(8, 4, 4, 4); $bd.CornerRadius = New-Object System.Windows.CornerRadius(6)
    $bd.Margin = New-Object System.Windows.Thickness(0, 0, 0, 2); $bd.Background = [System.Windows.Media.Brushes]::Transparent
    $g = New-Object System.Windows.Controls.Grid
    foreach ($wd in @('Auto', '*', 'Auto')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($wd -eq '*') { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { [System.Windows.GridLength]::Auto })
        [void]$g.ColumnDefinitions.Add($cd)
    }
    $cb = New-Object System.Windows.Controls.CheckBox
    $cb.IsChecked = $e.StSel.ContainsKey($it.Key); $cb.VerticalAlignment = 'Center'; $cb.Margin = New-Object System.Windows.Thickness(0, 0, 10, 0); $cb.Tag = $it.Key
    $cb.Add_Click({ param($s, $ev) $x = $state.FrEd; if ($null -eq $x) { return }; Set-FrStPick $x ([string]$s.Tag) ($s.IsChecked -eq $true) })
    [void]$g.Children.Add($cb)
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.VerticalAlignment = 'Center'
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    $t1 = New-Object System.Windows.Controls.TextBlock
    $t1.Text = [string]$it.Title; $t1.TextTrimming = 'CharacterEllipsis'
    if ($it.Key -notlike 'o:*') { $t1.FontWeight = 'SemiBold' }
    [void]$sp.Children.Add($t1)
    if ($it.Sub) {
        $t2 = New-Object System.Windows.Controls.TextBlock
        $t2.Text = [string]$it.Sub; $t2.FontSize = 11.5; $t2.TextTrimming = 'CharacterEllipsis'
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t2)
    }
    [void]$g.Children.Add($sp)
    $tag = $(if ($it.Key -like 'b:*' -or $it.Key -like 'k:*') { $it.Key.Substring(2) } elseif (@($it.Names).Count) { [string]@($it.Names)[0] } else { '' })
    if ($tag) {
        $b = New-Object System.Windows.Controls.Button
        $b.Style = $e.Win.FindResource('IconButton'); $b.Content = [string][char]0xE943; $b.FontSize = 12; $b.ToolTip = "Prikaži tag u kodu ($tag)"; $b.Tag = $tag
        $b.VerticalAlignment = 'Center'
        $b.Add_Click({ param($s, $ev) Show-FrEdTag $state.FrEd ([string]$s.Tag) $true | Out-Null })
        [System.Windows.Controls.Grid]::SetColumn($b, 2)
        [void]$g.Children.Add($b)
    }
    $bd.Child = $g; $bd.Tag = $it.Key
    $bd.Add_MouseLeftButtonUp({
        param($s, $ev)
        $src = $ev.OriginalSource                                               # tekst ili prazan dio reda (kvacica i dugme rade sami)
        if (-not ($src -is [System.Windows.Controls.TextBlock] -or $src -is [System.Windows.Controls.StackPanel] -or $src -is [System.Windows.Controls.Grid] -or [object]::ReferenceEquals($src, $s))) { return }
        $x = $state.FrEd; if ($null -eq $x) { return }
        $k = [string]$s.Tag
        Set-FrStPick $x $k (-not $x.StSel.ContainsKey($k))
        $it2 = $x.StItems[$k]
        if ($null -ne $it2 -and @($it2.Names).Count) { $x.HitName = [string]@($it2.Names)[0]; Update-FrEdHit $x }
    })
    $e.StRows[$it.Key] = $bd; $e.StChecks[$it.Key] = $cb
    return $bd
}
function Build-FrStyleList($e) {
    $off = $e.OkStScroll.VerticalOffset
    $e.OkStList.Children.Clear(); $e.StRows = @{}; $e.StChecks = @{}; $e.StItems = @{}; $e.StObjKey = @{}; $e.StMark = $null
    if ($null -eq $e.Model) { return }
    $e.StBuilt = $e.Model.Text
    if (-not $e.Model.Ok) { Add-FrStHead $e 'Kod nije ispravan' $e.Model.Err; Update-FrStSel $e; return }
    $tab = Get-FrEdTab $e
    if ($null -eq $tab -and $e.Model.Tabs.Count -gt 0) { $tab = $e.Model.Tabs[0] }
    foreach ($s in (Get-FrStyleTargets $e.Model.Rep $tab)) {
        Add-FrStHead $e $s.Title $s.Hint
        foreach ($it in $s.Items) {
            $e.StItems[$it.Key] = $it
            if ($it.Key -like 'o:*') { $e.StObjKey[[string]@($it.Names)[0]] = $it.Key }
            [void]$e.OkStList.Children.Add((New-FrStRow $e $it))
        }
    }
    foreach ($k in @($e.StSel.Keys)) { if (-not $e.StItems.ContainsKey($k)) { [void]$e.StSel.Remove($k) } }
    foreach ($k in @($e.StSel.Keys)) { $e.StChecks[$k].IsChecked = $true }
    Update-FrStFilter $e
    $e.OkStScroll.ScrollToVerticalOffset($off)
    Update-FrStSel $e
}
# pretraga bez obzira na nasa slova (kolicina = Količina)
function Get-FrFold([string]$s) { return ($s.ToLowerInvariant() -replace '[čć]', 'c' -replace 'š', 's' -replace 'ž', 'z' -replace 'đ', 'dj') }
function Update-FrStFilter($e) {
    $q = Get-FrFold ([string]$e.OkStFind.Text).Trim()
    foreach ($k in @($e.StRows.Keys)) {
        $it = $e.StItems[$k]
        $hit = (-not $q -or (Get-FrFold ([string]$it.Title + ' ' + [string]$it.Sub)).Contains($q))
        $e.StRows[$k].Visibility = $(if ($hit) { 'Visible' } else { 'Collapsed' })
    }
}
function Set-FrStPick($e, [string]$key, [bool]$on) {
    if ($on) { $e.StSel[$key] = $true } else { [void]$e.StSel.Remove($key) }
    if ($e.StChecks.ContainsKey($key)) { $e.StChecks[$key].IsChecked = $on }
    Update-FrStSel $e
}
function Clear-FrStPick($e) {
    foreach ($k in @($e.StSel.Keys)) { if ($e.StChecks.ContainsKey($k)) { $e.StChecks[$k].IsChecked = $false } }
    $e.StSel.Clear()
    Update-FrStSel $e
}
# polja izabrana u spisku (kolone: samo izabrani dio), bez ponavljanja
function Get-FrStNames($e) {
    $part = [int]$e.OkStPart.SelectedIndex
    $out = New-Object System.Collections.ArrayList; $seen = @{}
    foreach ($k in @($e.StSel.Keys | Sort-Object)) {
        $it = $e.StItems[$k]; if ($null -eq $it) { continue }
        $src = $it.Names
        if ($k -like 'c:*' -and $part -gt 0) { $src = $(switch ($part) { 1 { $it.H } 2 { $it.D } default { $it.F } }) }
        foreach ($n in @($src)) { if ($n -and -not $seen.ContainsKey([string]$n)) { $seen[[string]$n] = 1; [void]$out.Add([string]$n) } }
    }
    return , $out
}
function Update-FrStSel($e) {
    $names = Get-FrStNames $e
    if ($names.Count -eq 0 -or $null -eq $e.Model -or -not $e.Model.Ok) { $e.OkStNow.Text = 'Izaberi polja ispod (kvačica ili klik na red) ili klikni polje u pregledu; Ctrl + klik u pregledu dodaje polje izboru.' }
    else { $now = Get-FrStyleNow $e.Model.Rep $names; $e.OkStNow.Text = "Izabrano: $($now.Count) ($($now.Kinds))." + $(if ($now.Text) { " Trenutno: $($now.Text)." } else { '' }) }
    Update-FrStState $e
}
function Update-FrStState($e) {
    if ($null -eq $e.StSel) { return }
    $n = (Get-FrStNames $e).Count
    $o = Get-FrStOpts $e
    $e.OkStApply.IsEnabled = ($n -gt 0 -and $o.Any -and -not $o.Err)
    $e.OkStApply.Content = $(if ($n -gt 0) { "Primijeni na $n $(if ($n -eq 1) { 'polje' } else { 'polja' })" } else { 'Primijeni' })
    $br = 'MutedBrush'
    if ($o.Err) { $e.OkStState.Text = "Provjeri: $($o.Err)."; $br = 'WarnBrush' }
    elseif ($n -eq 0) { $e.OkStState.Text = 'Nijedno polje nije izabrano.' }
    elseif (-not $o.Any) { $e.OkStState.Text = 'Izaberi šta se mijenja (font, veličina, boja...). Ostalo ostaje kakvo jeste.' }
    else { $e.OkStState.Text = "Promjena: $($o.Sum)." }
    $e.OkStState.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $br)
}
function Update-FrStyleTab($e) {
    Update-FrColsModel $e
    if ($null -ne $e.Model -and $e.StBuilt -cne $e.Model.Text) { Build-FrStyleList $e } else { Update-FrStSel $e }
    $e.OkTabNote.Text = 'Klik na polje u pregledu ga izabere; Ctrl + klik dodaje izboru.'
}
# klik na pregled dok je otvorena kartica Stil polja: polje u izbor (Ctrl = dodaj / makni, inace samo ono)
function Select-FrStObject($e, [string]$name, [bool]$add) {
    if ($null -eq $e.StObjKey -or -not $e.StObjKey.ContainsKey($name)) { return }
    $k = $e.StObjKey[$name]
    if ($add) { Set-FrStPick $e $k (-not $e.StSel.ContainsKey($k)) }
    else { foreach ($x in @($e.StSel.Keys)) { if ($e.StChecks.ContainsKey($x)) { $e.StChecks[$x].IsChecked = $false } }; $e.StSel.Clear(); Set-FrStPick $e $k $true }
    $row = $e.StRows[$k]
    if ($row.Visibility -ne 'Visible') { $e.OkStFind.Text = '' }
    if ($null -ne $e.StMark) { $e.StMark.Background = [System.Windows.Media.Brushes]::Transparent }
    $row.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'RowSelectedBrush'); $e.StMark = $row
    try { $row.BringIntoView() } catch { }
}
function Invoke-FrStyleApply($e) {
    $names = Get-FrStNames $e
    if ($names.Count -eq 0) { return }
    $o = Get-FrStOpts $e
    if ($o.Err) { Set-Msg $e.OkStatus "Provjeri: $($o.Err)." 'err' -NoToast; return }
    if (-not $o.Any) { return }
    $before = $e.OkCode.Text
    $cv = Convert-FrStyle $before $names $o.St ($e.OkStFit.IsChecked -eq $true) $e.Db.Enc.Mode
    if (-not $cv.Ok) { Set-Msg $e.OkStatus "Stil se ne može primijeniti dok kod nije ispravan: $($cv.Err)" 'err'; return }
    if ($cv.Count -eq 0) { Set-Msg $e.OkStatus 'Stil ne mijenja kod (izabrana polja to nemaju ili već tako izgledaju).' 'muted' -NoToast; return }
    $e.Busy = $true
    try { $e.OkCode.SetCode($cv.Text) } finally { $e.Busy = $false }
    [void]$e.StUndo.Add(@{ Before = $before; After = $cv.Text })
    while ($e.StUndo.Count -gt 20) { $e.StUndo.RemoveAt(0) }
    $e.OkStUndo.IsEnabled = $true
    Update-FrColsModel $e; Build-FrStyleList $e; Update-FrEdDirty $e
    Set-Msg $e.OkStatus ("Stil je u kodu ($($o.Sum)): izmijenjeno $($cv.Count) $(if ($cv.Count -eq 1) { 'polje' } else { 'polja' })" +
        $(if ($cv.Fit) { ", tekst se ne siječe - visina ili razmak redova prilagođeni kod $($cv.Fit)$(if ($cv.FitBands) { ", trake više: $($cv.FitBands)" })" } else { '' }) +
        $(if ($cv.Skip) { "; simbol i barkod fontovi ($($cv.Skip)) nisu dirani" } else { '' }) + '. U Pantheonu ništa dok ne klikneš Upiši ili Kopiraj.') 'ok' -NoToast
    Request-FrEdPreview $e 10
}
function Undo-FrStyle($e) {
    if ($null -eq $e -or $e.StUndo.Count -eq 0) { return }
    $u = $e.StUndo[$e.StUndo.Count - 1]
    if ($e.OkCode.Text -cne $u.After -and -not (Show-Confirm $e.Win 'Vrati prethodno' 'Kod je mijenjan i poslije zadnjeg stila. Vratiti kod kakav je bio prije tog stila? I kasnije izmjene se gube.' 'Vrati' $true)) { return }
    $e.StUndo.RemoveAt($e.StUndo.Count - 1)
    $e.Busy = $true
    try { $e.OkCode.SetCode($u.Before) } finally { $e.Busy = $false }
    $e.OkStUndo.IsEnabled = ($e.StUndo.Count -gt 0)
    Update-FrColsModel $e; Build-FrStyleList $e; Update-FrEdDirty $e
    Set-Msg $e.OkStatus 'Vraćen kod od prije zadnjeg stila.' 'muted' -NoToast
    Request-FrEdPreview $e 10
}
function Get-FrEdBytes($e) {
    $b = ConvertTo-FrBytes $e.OkCode.Text $e.Db.Enc
    if ($null -eq $b) { Set-Msg $e.OkStatus 'U kodu je znak koji ne postoji u zapisu oblika (bajt po bajt) - ukloni ga ili ga upiši kao &#NNN;.' 'err'; return $null }
    return , $b
}
function Save-FrEdFile($e) {
    $b = Get-FrEdBytes $e; if ($null -eq $b) { return }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.FileName = Get-FRepFileName $e.Db.Code $e.Db.Name 'xml'
    $sfd.Filter = 'XML (*.xml)|*.xml|FastReport oblik (*.fr3)|*.fr3'
    $dir = [Environment]::GetFolderPath('MyDocuments')
    if ($state.Firma.RepDir -and (Test-Path -LiteralPath $state.Firma.RepDir)) { $dir = $state.Firma.RepDir }
    $sfd.InitialDirectory = $dir
    if (-not $sfd.ShowDialog($e.Win)) { return }
    try { [IO.File]::WriteAllBytes($sfd.FileName, [byte[]]$b); $state.Firma.RepDir = Split-Path -Parent $sfd.FileName; Set-Msg $e.OkStatus "Sačuvano: $($sfd.FileName) ($($b.Length) B)." 'ok' }
    catch { Set-Msg $e.OkStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
# upis koda u ovaj oblik (rezervna kopija trenutnog iz baze, provjera duzine, dnevnik)
function Write-FrEdDb($e) {
    $db = $e.Db
    if (-not $db.Editable) { Set-Msg $e.OkStatus "Oblik je u bazi zapisan kao '$($db.Fmt)' - odavde se ne upisuje (napravi kopiju)." 'err'; return }
    if ($e.ColsPending) { Set-Msg $e.OkStatus 'Izbor kolona još nije u kodu - klikni Primijeni u kod (Kolone i polja) ili Poništi izbor, pa Upiši.' 'err'; return }
    if ($e.Pending -and $e.Design) { Set-Msg $e.OkStatus 'Izabrani nacrt još nije u kodu - klikni Primijeni nacrt na kod (ili izaberi Bez nacrta), pa Upiši.' 'err'; return }
    if ($e.OkCode.Text -eq $e.Orig) { Set-Msg $e.OkStatus 'Nema izmjena za upis.' 'muted' -NoToast; return }
    $rep = Read-FrReport $e.OkCode.Text $db.Enc.Mode
    if (-not $rep.Ok) { Set-Msg $e.OkStatus "Kod nije ispravan - nije upisano: $($rep.Err)" 'err'; return }
    $b = Get-FrEdBytes $e; if ($null -eq $b) { return }
    $isPkz = Test-FrPkz ([byte[]]$db.Raw)
    try { $b = ConvertTo-FrStore ([byte[]]$b) $db.Raw } catch { Set-Msg $e.OkStatus $_.Exception.Message 'err'; return }   # 4.8.2: isti zapis kao original
    $body = "Upisati izmijenjen oblik $($db.Code) ($($db.Name)) u Pantheon $(Get-OWhere $e.Conn)?`r`n`r`n" +
            "Veličina: $($db.Raw.Length) B -> $($b.Length) B$(if ($isPkz) { ' (komprimovan zapis, kao original)' }). Trenutni oblik se prije upisa čuva u Rezervne kopije (vraća se sa Uvezi oblike).`r`n" +
            "Pantheon koristi novi izgled odmah, za sve vrste dokumenata ovog oblika." +
            $(if ($db.CanEdit -eq 0) { "`r`n`r`nOvo je zaštićen oblik (anCanEdit = 0): nadogradnja Pantheona ga može vratiti na staro. Sigurnije je Kopiraj kao novi oblik." } else { '' })
    if (-not (Show-Confirm $e.Win 'Oblik ispisa - upis u Pantheon' $body 'Upiši u Pantheon' $true)) { return }
    try { $bk = Save-FBackup ("oblik_{0}_{1}.{2}" -f $db.Code, (($db.Name -replace '[\\/:\*\?"<>\|]+', ' ' -replace '\s+', '_').Trim('_', '.')), (Get-FrBackupExt $db.Raw)) ([byte[]]$db.Raw) }
    catch { Set-Msg $e.OkStatus 'Rezervna kopija se ne može napraviti - nije upisano.' 'err'; return }
    try {
        Invoke-OSql $e.Conn ('SET NOCOUNT ON; DECLARE @uid int = ' + $CerUidSql + '; UPDATE dbo.tPA_Reports SET acReportData = @d, adTimeChg = GETDATE(), anUserChg = ISNULL(@uid, anUserChg) WHERE acReport = @k; SELECT DATALENGTH(acReportData) FROM dbo.tPA_Reports WHERE acReport = @k;') @{
            '@k' = (New-OVarchar $db.Code 3); '@d' = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$b } } 'scalar' 120
        if ([int64]$state.ORes -ne $b.Length) { Set-Msg $e.OkStatus "Provjera nije prošla: u bazi je $($state.ORes) B umjesto $($b.Length) B. Rezervna kopija: $bk" 'err'; return }
    } catch { Set-Msg $e.OkStatus ('Nije upisano: ' + (Format-KSqlError $_.Exception.Message)) 'err'; return }
    Write-AuditLog "KOMPANIJA [$($e.Conn.Server) / $($e.Conn.Database)]  oblik ispisa $($db.Code) ($($db.Name)) izmijenjen u uredjivacu ($($b.Length) B; prije $($db.Raw.Length) B, rezervna kopija $bk)"
    $db.Raw = $b; $e.Orig = $e.OkCode.Text
    Update-FrEdDirty $e
    if ($state.FrThumbs) { $state.FrThumbs = @{} }
    Set-Msg $e.OkStatus "Upisano u Pantheon i provjereno ($($b.Length) B). Rezervna kopija: $bk" 'ok'
    try { Update-FRepList } catch { }
}
function Show-FrEdCopy($e) {
    $db = $e.Db
    $e.OkCopyCode.Text = Get-FrFreeCode $db.Code $db.Codes
    $dn = $(if ($e.Design) { (Get-PrnDesigns)[$e.Design].Naziv } else { '' })
    $nm = "$($db.Name) - $(if ($dn) { $dn } else { 'kopija' })"
    $e.OkCopyName.Text = $(if ($nm.Length -gt 100) { $nm.Substring(0, 100) } else { $nm })
    $e.OkCopyCode2.IsChecked = [bool]$db.Editable
    $e.OkCopyCode2.IsEnabled = [bool]$db.Editable
    $e.OkCopyInfo.Text = "Novi oblik u Pantheonu kao kopija $($db.Code): isti red u tPA_Reports (original ostaje podrazumijevani)" +
        $(if ($null -ne $db.Links -or $null -ne $db.Users) { "; kao original: veze sa vrstama dokumenata ($([int]$db.Links)), prava korisnika ($([int]$db.Users)) i grupa ($([int]$db.Groups))." } else { '.' }) +
        $(if ($db.CanCopy -eq 0) { ' Pantheon za ovaj oblik ima anCanCopy = 0 (u Pantheonu se ne kopira) - kopija iz Cer IT-a je ipak moguća.' } else { '' })
    Show-Visible $e.OkCopyBox $true
    [void]$e.OkCopyCode.Focus(); $e.OkCopyCode.SelectAll()
}
function Invoke-FrEdCopy($e) {
    $db = $e.Db
    $new = $e.OkCopyCode.Text.Trim().ToUpperInvariant()
    $name = $e.OkCopyName.Text.Trim()
    if ($new -notmatch $FrCodeRx) { Set-Msg $e.OkStatus 'Nova šifra: tačno 3 znaka (slova A-Z, cifre, _).' 'err'; [void]$e.OkCopyCode.Focus(); return }
    if ($db.Codes -contains $new) { Set-Msg $e.OkStatus "Šifra $new je zauzeta - predlog: $(Get-FrFreeCode $new $db.Codes)." 'err'; [void]$e.OkCopyCode.Focus(); return }
    if (-not $name) { Set-Msg $e.OkStatus 'Upiši naziv novog oblika.' 'err'; [void]$e.OkCopyName.Focus(); return }
    $bytes = $null
    if ($e.OkCopyCode2.IsChecked -eq $true) {
        $rep = Read-FrReport $e.OkCode.Text $db.Enc.Mode
        if (-not $rep.Ok) { Set-Msg $e.OkStatus "Kod nije ispravan - kopija nije napravljena: $($rep.Err)" 'err'; return }
        $bytes = Get-FrEdBytes $e; if ($null -eq $bytes) { return }
        try { $bytes = ConvertTo-FrStore ([byte[]]$bytes) $db.Raw } catch { Set-Msg $e.OkStatus $_.Exception.Message 'err'; return }   # 4.8.2: isti zapis kao original
        if ($e.Pending -and $e.Design) { Set-Msg $e.OkStatus 'Izabrani nacrt još nije u kodu - klikni Primijeni nacrt na kod (ili izaberi Bez nacrta), pa Napravi kopiju.' 'err'; return }
        if ($e.ColsPending) { Set-Msg $e.OkStatus 'Izbor kolona još nije u kodu - klikni Primijeni u kod (Kolone i polja) ili Poništi izbor, pa Napravi kopiju.' 'err'; return }
    }
    $links = ($e.OkCopyLinks.IsChecked -eq $true)
    $body = "Napraviti novi oblik $new ($name) u Pantheonu $(Get-OWhere $e.Conn) kao kopiju $($db.Code)?`r`n`r`n" +
            "Definicija: $(if ($null -ne $bytes) { "kod iz prozora ($($bytes.Length) B)" } else { 'ista kao original' }).`r`n" +
            $(if ($links) { "Kao original: vrste dokumenata ($([int]$db.Links)), prava korisnika ($([int]$db.Users)) i grupa ($([int]$db.Groups)). Original ostaje podrazumijevani oblik." } else { 'Samo novi oblik (vrste dokumenata i prava dodijeli u Pantheonu).' })
    if (-not (Show-Confirm $e.Win 'Kopija oblika ispisa' $body 'Napravi kopiju' $false)) { return }
    $r = Copy-FrDbReport $e.Conn $db.Code $new $name $bytes $links
    if (-not $r.Ok) { Set-Msg $e.OkStatus "Kopija nije napravljena: $($r.Err)" 'err'; return }
    Write-AuditLog "KOMPANIJA [$($e.Conn.Server) / $($e.Conn.Database)]  oblik ispisa $new ($name) kopiran iz $($db.Code)$(if ($null -ne $bytes) { " sa kodom iz uredjivaca ($($bytes.Length) B)" }); vrste $($r.Links), prava korisnika $($r.Users), grupa $($r.Groups)"
    Show-Visible $e.OkCopyBox $false
    $msg = "Napravljen oblik $new ($name): vrste dokumenata $($r.Links), prava korisnika $($r.Users), grupa $($r.Groups)." + $(if ($r.Err) { " Upozorenje: $($r.Err)" } else { '' })
    # prozor sada uredjuje novi oblik
    try {
        $nd = Get-FrDbReport $e.Conn $new
        if ($null -ne $nd -and $null -ne $nd.Xml) {
            $e.Db = $nd; $e.Orig = $nd.Xml
            $e.Busy = $true; try { $e.OkCode.LoadCode($nd.Xml) } finally { $e.Busy = $false }
            $e.Pending = $false; $e.OkDesign.SelectedIndex = 0; Reset-FrCols $e
            Update-FrEdHeader $e; Update-FrEdDirty $e; Request-FrEdPreview $e 10
            $msg += " Prozor sada uređuje $new."
        }
    } catch { }
    Set-Msg $e.OkStatus $msg $(if ($r.Err) { 'err' } else { 'ok' })
    try { Update-FRepList } catch { }
}

# spisak: pregled izabranog (odlozeno), dvoklik / dugmad = uredjivac
$state.FrPrevTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.FrPrevTimer.Interval = [TimeSpan]::FromMilliseconds(380)
$state.FrPrevTimer.Add_Tick({ $state.FrPrevTimer.Stop(); try { Update-FRepPreview } catch { } })
$fGridRep.Add_SelectionChanged({ $state.FrPrevTimer.Stop(); $state.FrPrevTimer.Start(); Update-FRepPrintInfo })
$fGridRep.Add_MouseDoubleClick({
    param($s, $ev)
    $row = Get-Ancestor $ev.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return }
    $ev.Handled = $true
    Invoke-Later $fWin { Open-FRepEditor }
})
$fWin.FindName('BtnRepPrevEditF').Add_Click({ Open-FRepEditor })
$fWin.FindName('RepPrevBoxF').Add_MouseLeftButtonUp({ Open-FRepEditor })

# ---------- Plocica "Kompanija" u Launcheru ----------
$mBtnFirma.Add_Click({
    if (-not $Perm.Sifarnici) { return }
    if (-not (Get-Pass)) { Set-Msg $lnStatus 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return }
    $first = -not $fWin.IsVisible
    Show-ToolWindow $fWin
    if ($first) { $fNav.SelectedIndex = 0; Import-Firma }
})
