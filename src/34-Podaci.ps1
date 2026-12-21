
# =====================================================================
#  PODACI (Problemi i rjesenja, Kontakti): tabele u bazi, uvoz iz Excela, pretraga bez kvacica, izvoz u Excel i PDF
# =====================================================================
# Tabele dbo._CerIT_Problemi i dbo._CerIT_Kontakti pravi SETUP_-_Cer_IT_problemi_i_kontakti.sql (jednom, na serveru).
# Svaka izmjena se odmah upisuje u bazu; ko je i kada dodao / mijenjao pise u samoj tabeli (Windows korisnik).
# Istovremena izmjena istog zapisa sa dva racunara se prepoznaje (rowversion) i korisnik bira cija verzija ostaje.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, System.Drawing, System.Windows.Forms
$CerTables    = @{ Prb = 'dbo._CerIT_Problemi'; Knt = 'dbo._CerIT_Kontakti' }      # fiksni nazivi (ne unos korisnika)
$CerSetupFile = 'SETUP_-_Cer_IT_problemi_i_kontakti.sql'
$sqlCerDelete = Get-CerText 'sql\CerDelete.sql'

# Veza: server i baza iz Podesavanja (isto kao Kompanija)
function Get-CerDbConn($statusTb) {
    $server = $sServer.Text.Trim().Replace('"', ''); $db = $sDb.Text.Trim(); $pass = Get-Pass
    if (-not $server -or -not $db) { Set-Msg $statusTb 'Server i baza nisu upisani (Podešavanja - Veza sa serverom).' 'err'; return $null }
    if (-not $pass) { Set-Msg $statusTb 'Prijava je istekla - odjavi se i prijavi ponovo.' 'err'; return $null }
    return @{ Server = $server; Database = $db; Pass = $pass }
}
function New-CerNText($v, [int]$size) { return @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $size; Value = [string]$v } }   # -1 = nvarchar(max)
function New-CerIntP($v) { return @{ Type = [System.Data.SqlDbType]::Int; Value = $v } }                                           # $null = NULL
function New-CerBigP($v) { return @{ Type = [System.Data.SqlDbType]::BigInt; Value = $v } }

# Ucitavanje: $null = greska (poruka u $statusTb); Exists = $false: tabela ne postoji (SETUP nije pokrenut); Rows = DataTable
function Read-CerTable($conn, [string]$table, [string]$select, [string]$order, $statusTb) {
    $sql = "SET NOCOUNT ON;`r`nIF OBJECT_ID('$table', 'U') IS NULL`r`nBEGIN`r`n    SELECT CAST(0 AS bit) AS Postoji;`r`n    RETURN;`r`nEND`r`n" +
           "SELECT CAST(1 AS bit) AS Postoji;`r`n" + $select.TrimEnd() + "`r`nORDER BY $order;"
    try { Invoke-OSql $conn $sql @{} 'table' 60 }
    catch { Set-Msg $statusTb ('Podaci se ne mogu učitati iz baze: ' + $_.Exception.Message) 'err'; return $null }
    $ds = $state.ORes
    if (-not [bool]$ds.Tables[0].Rows[0]['Postoji']) { return @{ Exists = $false; Rows = $null } }
    return @{ Exists = $true; Rows = $ds.Tables[1] }
}
# Upis jednog zapisa (PrbSave / KntSave + trenutno stanje). Rezultat: 1 = sacuvano, 2 = u medjuvremenu izmijenjen, 3 = u medjuvremenu obrisan
function Invoke-CerSave($conn, [string]$sql, $params, $statusTb) {
    try { Invoke-OSql $conn $sql $params 'table' 60 }
    catch { Set-Msg $statusTb ('Nije sačuvano: ' + (Get-CerDbError $_.Exception)) 'err'; return $null }
    $ds = $state.ORes
    $res = @{ Rezultat = [int]$ds.Tables[0].Rows[0]['Rezultat']; Id = $ds.Tables[0].Rows[0]['Id']; Row = $null }
    if ($ds.Tables.Count -gt 1 -and $ds.Tables[1].Rows.Count -gt 0) { $res.Row = $ds.Tables[1].Rows[0] }
    return $res
}
# Zapisi -> XML za upis vise redova jednom naredbom: <r><i><Poz>1</Poz><Polje>vrijednost</Polje>...</i></r>
# (novi redovi u tekstu ostaju; znakovi koji nisu dozvoljeni u XML-u se izbacuju)
function ConvertTo-CerXml($items, [string[]]$fields) {
    $ws = New-Object System.Xml.XmlWriterSettings
    $ws.OmitXmlDeclaration = $true
    $ws.NewLineHandling = [System.Xml.NewLineHandling]::Entitize
    $sb = New-Object System.Text.StringBuilder
    $xw = [System.Xml.XmlWriter]::Create($sb, $ws)
    $xw.WriteStartElement('r')
    $poz = 0
    foreach ($it in $items) {
        $poz++
        $xw.WriteStartElement('i')
        $xw.WriteElementString('Poz', [string]$poz)
        foreach ($f in $fields) {
            $v = $it[$f]
            if ($null -eq $v) { continue }
            if ($v -is [datetime]) { $s = $v.ToString('yyyy-MM-ddTHH:mm:ss') } else { $s = ([string]$v) -replace '[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]', '' }
            if ($s -eq '') { continue }
            $xw.WriteElementString($f, $s)
        }
        $xw.WriteEndElement()
    }
    $xw.WriteEndElement()
    $xw.Flush(); $xw.Close()
    return $sb.ToString()
}
# Upis vise zapisa jednom naredbom (INSERT ... SELECT). Vraca broj upisanih ili -1 (poruka u $statusTb).
# $keepIds: zadrzavaju se stari brojevi (prenos u praznu tabelu).
function Invoke-CerBulk($conn, [string]$sql, $items, [string[]]$fields, [bool]$keepIds, $statusTb) {
    try {
        $xml = ConvertTo-CerXml $items $fields
        Invoke-OSql $conn $sql @{ '@x' = @{ Type = [System.Data.SqlDbType]::Xml; Value = $xml }; '@zadrziBr' = [int]$(if ($keepIds) { 1 } else { 0 })
                                  '@user' = (New-CerNText $WinUser 128) } 'scalar' 120
        return [int]$state.ORes
    } catch { Set-Msg $statusTb ('Upis u bazu nije uspio: ' + (Get-CerDbError $_.Exception)) 'err'; return -1 }
}
# Brisanje po Id. Vraca broj obrisanih ili -1.
function Remove-CerRows($conn, [string]$table, $ids, $statusTb) {
    try {
        Invoke-OSql $conn ($sqlCerDelete.Replace('__TABELA__', $table)) @{ '@ids' = (New-OXmlParam $ids) } 'scalar' 60
        return [int]$state.ORes
    } catch { Set-Msg $statusTb ('Brisanje nije uspjelo: ' + $_.Exception.Message) 'err'; return -1 }
}

# ---------- greske iz baze u citljivom obliku ----------
function Get-CerDbError($ex) {
    $m = [string]$ex.Message
    if ($m -match 'UX__CerIT_Kontakti_Mobilni') { return 'taj mobilni broj već ima drugi kontakt (u bazi se broj ne može ponoviti)' }
    return $m
}
# Skracivanje na duzinu kolone u bazi ($n = 0: bez ogranicenja)
function Get-CerCut([string]$s, [int]$n) { if ($n -gt 0 -and $s.Length -gt $n) { return $s.Substring(0, $n).TrimEnd() } return $s }
function ConvertTo-CerNl([string]$s) { return ($s -replace "`r`n", "`n").Trim() }      # poredjenje teksta: isti novi redovi

# Uvoz sa kljucem (KntImport / PrbImport): jedan poziv, rezultat @{ Dodato; Izmijenjeno } ili $null (poruka u $statusTb)
function Invoke-CerImport($conn, [string]$sql, $payload, [string[]]$fields, $extra, $statusTb) {
    try {
        $prm = @{ '@x' = @{ Type = [System.Data.SqlDbType]::Xml; Value = (ConvertTo-CerXml $payload $fields) }; '@user' = (New-CerNText $WinUser 128) }
        if ($extra) { foreach ($k in $extra.Keys) { $prm[$k] = $extra[$k] } }
        Invoke-OSql $conn $sql $prm 'table' 120
        $r = $state.ORes.Tables[0].Rows[0]
        return @{ Dodato = [int]$r['Dodato']; Izmijenjeno = [int]$r['Izmijenjeno'] }
    } catch { Set-Msg $statusTb ('Uvoz nije uspio: ' + (Get-CerDbError $_.Exception)) 'err'; return $null }
}

# ---------- e-mail preko podrazumijevane aplikacije (mailto:) ----------
# Adresa mailto: je ogranicena (oko 2000 znakova), pa se tekst po potrebi skrati; cijeli tekst tada ide u medjuspremnik.
function Send-CerMail([string[]]$to, [string]$subject, [string]$body, $statusTb) {
    $max = 1800
    $enc = { param($s) [Uri]::EscapeDataString($s) }
    $head = 'mailto:' + ((@($to) | Where-Object { $_ }) -join ';')
    $q = @()
    if ($subject) { $q += 'subject=' + (& $enc $subject) }
    $cut = $false
    if ($body) {
        $body = ($body -replace "`r?`n", "`r`n")
        $room = $max - $head.Length - (($q -join '&').Length) - 6
        if ((& $enc $body).Length -gt $room) {
            $cut = $true
            $note = "`r`n`r`n... (tekst je skraćen - cijeli tekst je u međuspremniku, zalijepi ga sa Ctrl+V)"
            $lo = 0; $hi = $body.Length
            while ($lo -lt $hi) { $mid = [int][Math]::Ceiling(($lo + $hi) / 2); if ((& $enc ($body.Substring(0, $mid) + $note)).Length -le $room) { $lo = $mid } else { $hi = $mid - 1 } }
            try { [System.Windows.Clipboard]::SetText($body) } catch { }
            $q += 'body=' + (& $enc ($body.Substring(0, $lo).TrimEnd() + $note))
        } else { $q += 'body=' + (& $enc $body) }
    }
    $url = $head + $(if ($q.Count) { '?' + ($q -join '&') } else { '' })
    try { Start-Process $url; return $(if ($cut) { 'cut' } else { 'ok' }) }
    catch { Set-Msg $statusTb ('Aplikacija za e-mail se ne može otvoriti (podrazumijevana aplikacija za e-mail u Windowsu?): ' + $_.Exception.Message) 'err'; return 'err' }
}

# ---------- sablon za uvoz (.xlsx, bez Excela) ----------
# List sa podacima: zaglavlje (narandzasto, zamrznuto), kolone sa formatom ('text' = Excel ne dira 0 i + u broju, 'wrap' =
# prelom teksta), provjere unosa (<dataValidation> elementi); list "Uputstvo": kolone, opis i pravila uvoza.
# $cols: @{ H = zaglavlje; W = sirina; D = opis za uputstvo; F = '' / 'text' / 'wrap' / 'date' (datum) / 'num' (broj, 2 decimale) }
function Write-CerTemplateXlsx([string]$path, [string]$sheet, $cols, [string]$validations, [string]$title, [string]$intro, [string[]]$rules) {
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $nsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $cell = { param($ref, $text, $s) '<c r="{0}" t="inlineStr"{2}><is><t xml:space="preserve">{1}</t></is></c>' -f $ref, (ConvertTo-XmlText $text), $(if ($s) { " s=`"$s`"" } else { '' }) }
    $colXml = New-Object System.Text.StringBuilder; $hdr = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $cols.Count; $i++) {
        $st = $(switch ($cols[$i].F) { 'text' { ' style="2"' } 'wrap' { ' style="3"' } 'date' { ' style="7"' } 'num' { ' style="8"' } default { '' } })
        [void]$colXml.Append(('<col min="{0}" max="{0}" width="{1}"{2} customWidth="1"/>' -f ($i + 1), $cols[$i].W, $st))
        [void]$hdr.Append((& $cell ((Get-XlsxColName $i) + '1') $cols[$i].H 1))
    }
    $last = Get-XlsxColName ($cols.Count - 1)
    $nv = ([regex]::Matches($validations, '<dataValidation ')).Count
    $s1 = $head + '<worksheet xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' +
        '<dimension ref="A1:' + $last + '1"/>' +
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/>' +
        '<cols>' + $colXml.ToString() + '</cols>' +
        '<sheetData><row r="1" ht="24" customHeight="1">' + $hdr.ToString() + '</row></sheetData>' +
        $(if ($nv) { '<dataValidations count="' + $nv + '">' + $validations + '</dataValidations>' } else { '' }) +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    # list 2: Uputstvo (redovi su nizovi celija @(tekst, stil); zarez: red sa jednom celijom se inace razmota)
    $u = New-Object System.Collections.ArrayList
    [void]$u.Add((, @($title, 4)))
    [void]$u.Add((, @($intro, 0)))
    [void]$u.Add(@())
    [void]$u.Add(@(@('Kolona', 5), @('Naziv', 5), @('Šta se upisuje', 5)))
    for ($i = 0; $i -lt $cols.Count; $i++) { [void]$u.Add(@(@((Get-XlsxColName $i), 6), @($cols[$i].H, 0), @($cols[$i].D, 0))) }
    [void]$u.Add(@())
    [void]$u.Add((, @('Pravila uvoza', 6)))
    foreach ($t in $rules) { [void]$u.Add((, @($t, 0))) }
    $sd = New-Object System.Text.StringBuilder
    for ($r = 0; $r -lt $u.Count; $r++) {
        $rn = $r + 1
        [void]$sd.Append($(if ($r -eq 0) { "<row r=`"$rn`" ht=`"24`" customHeight=`"1`">" } else { "<row r=`"$rn`">" }))
        for ($c = 0; $c -lt $u[$r].Count; $c++) { [void]$sd.Append((& $cell ((Get-XlsxColName $c) + $rn) $u[$r][$c][0] $u[$r][$c][1])) }
        [void]$sd.Append('</row>')
    }
    $s2 = $head + '<worksheet xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' +
        '<dimension ref="A1:C' + $u.Count + '"/>' +
        '<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/>' +
        '<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="18" customWidth="1"/><col min="3" max="3" width="96" customWidth="1"/></cols>' +
        '<sheetData>' + $sd.ToString() + '</sheetData>' +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    $parts = [ordered]@{}
    $parts['[Content_Types].xml'] = $head +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        '</Types>'
    $parts['_rels/.rels'] = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + $nsRel + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $parts['xl/workbook.xml'] = $head + '<workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' +
        '<sheets><sheet name="' + (ConvertTo-XmlText $sheet) + '" sheetId="1" r:id="rId1"/><sheet name="Uputstvo" sheetId="2" r:id="rId2"/></sheets></workbook>'
    $parts['xl/_rels/workbook.xml.rels'] = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet2.xml"/>' +
        '<Relationship Id="rId3" Type="' + $nsRel + '/styles" Target="styles.xml"/></Relationships>'
    # stilovi: 0 obicno, 1 zaglavlje (narandzasto), 2 tekst (@), 3 prelom teksta, 4 naslov, 5 zaglavlje tabele (sivo), 6 podebljano,
    #          7 datum (kratki datum Windowsa), 8 broj sa 2 decimale
    $parts['xl/styles.xml'] = $head + '<styleSheet xmlns="' + $nsMain + '">' +
        '<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="15"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font></fonts>' +
        '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF7931D"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEFEFEF"/><bgColor indexed="64"/></patternFill></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="9"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
        '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
        '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
        '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    $parts['xl/worksheets/sheet1.xml'] = $s1
    $parts['xl/worksheets/sheet2.xml'] = $s2
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($p in $parts.GetEnumerator()) {
                $st = $zip.CreateEntry($p.Key, [System.IO.Compression.CompressionLevel]::Optimal).Open()
                try { $bb = $utf8.GetBytes([string]$p.Value); $st.Write($bb, 0, $bb.Length) } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
# Dijalog za cuvanje sablona (predlog: Downloads) i otvaranje sacuvanog fajla
function Save-CerTemplate($owner, $statusTb, [string]$fileName, [string]$title, [scriptblock]$writer, [string]$okText) {
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Title = $title; $sfd.Filter = 'Excel (*.xlsx)|*.xlsx'; $sfd.FileName = $fileName
    $dl = Join-Path ([Environment]::GetFolderPath('UserProfile')) 'Downloads'
    if (Test-Path -LiteralPath $dl) { $sfd.InitialDirectory = $dl }
    if (-not $sfd.ShowDialog($owner)) { return }
    try { & $writer $sfd.FileName }
    catch { Set-Msg $statusTb ('Šablon se ne može sačuvati: ' + $_.Exception.Message) 'err'; return }
    Set-Msg $statusTb "Šablon je sačuvan: $($sfd.FileName). $okText" 'ok'
    try { Start-Process -FilePath $sfd.FileName } catch { }
}

# ---------- bedz statusa u tabeli ----------
# Boja (#RRGGBB) -> ista boja, providna (pozadina bedza)
function Get-CerTint([string]$hex, [string]$alpha = '29') {
    if ($hex -match '^#([0-9A-Fa-f]{6})$') { return "#$alpha$($Matches[1])" }
    return 'Transparent'
}
# Kolona sa obojenim bedzom: tekst iz $path, boja teksta i tacke iz kolone $fg, providna pozadina iz kolone $bg
function New-CerBadgeColumn($win, [string]$path, [string]$head, [string]$fg, [string]$bg, [double]$w) {
    $x = '<DataTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation">' +
         '<Border CornerRadius="10" Padding="8,2,10,3" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{Binding ' + $bg + '}">' +
         '<StackPanel Orientation="Horizontal">' +
         '<Ellipse Width="6" Height="6" VerticalAlignment="Center" Margin="0,1,6,0" Fill="{Binding ' + $fg + '}"/>' +
         '<TextBlock Text="{Binding ' + $path + '}" Foreground="{Binding ' + $fg + '}" FontSize="12" FontWeight="SemiBold" VerticalAlignment="Center"/>' +
         '</StackPanel></Border></DataTemplate>'
    $col = New-Object System.Windows.Controls.DataGridTemplateColumn
    $col.Header = $head
    $col.CellTemplate = [Windows.Markup.XamlReader]::Parse($x)
    $col.Width = New-Object System.Windows.Controls.DataGridLength($w, [System.Windows.Controls.DataGridLengthUnitType]::Star)
    $col.MinWidth = 96
    $col.HeaderStyle = $win.FindResource('HdrLeft')
    $col.SortMemberPath = $path
    return $col
}

# Privremeni fajlovi (3.36.0): pregledi priloga i izvjestaja (Excel, PDF, HTML) u %TEMP%\CerIT\Prilozi i ostaci azuriranja u
# %TEMP%\CerIT. Brisanje iz Podesavanja (Obrisi sve), iz pretrage (Obrisi privremene fajlove) ili pri zatvaranju Cer IT-a.
function Get-CerTempDir { return (Join-Path ([IO.Path]::GetTempPath()) 'CerIT') }
function Get-CerTempInfo {
    $res = @{ Count = 0; Bytes = [long]0; Dir = (Get-CerTempDir) }
    if (-not (Test-Path -LiteralPath $res.Dir)) { return $res }
    foreach ($f in @(Get-ChildItem -LiteralPath $res.Dir -File -Recurse -Force -ErrorAction SilentlyContinue)) { $res.Count++; $res.Bytes += $f.Length }
    return $res
}
# Brise sve privremene fajlove; fajl otvoren u Excelu / pregledacu PDF-a ostaje (zakljucan) i broji se u Locked
function Clear-CerTemp {
    $res = @{ Deleted = 0; Locked = 0; Bytes = [long]0 }
    $dir = Get-CerTempDir
    if (-not (Test-Path -LiteralPath $dir)) { return $res }
    foreach ($f in @(Get-ChildItem -LiteralPath $dir -File -Recurse -Force -ErrorAction SilentlyContinue)) {
        try { $len = $f.Length; [IO.File]::Delete($f.FullName); $res.Deleted++; $res.Bytes += $len } catch { $res.Locked++ }
    }
    foreach ($d in @(Get-ChildItem -LiteralPath $dir -Directory -Recurse -Force -ErrorAction SilentlyContinue | Sort-Object { $_.FullName.Length } -Descending)) {
        try { if (@(Get-ChildItem -LiteralPath $d.FullName -Force -ErrorAction SilentlyContinue).Count -eq 0) { [IO.Directory]::Delete($d.FullName) } } catch { }
    }
    return $res
}
function Format-CerSize([long]$b) {
    if ($b -ge 1MB) { return ('{0:N1} MB' -f ($b / 1MB)) }
    if ($b -ge 1KB) { return ('{0:N0} KB' -f ($b / 1KB)) }
    return "$b B"
}
function Get-CerTempText($info) {
    if ($info.Count -eq 0) { return 'Nema privremenih fajlova.' }
    $n = $info.Count
    $w = $(if ($n % 10 -eq 1 -and $n % 100 -ne 11) { 'fajl' } elseif (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { 'fajla' } else { 'fajlova' })
    return "$n $w, $(Format-CerSize $info.Bytes)  ·  $($info.Dir)"
}
# rezultat brisanja kao poruka (i za obavjestenje)
function Invoke-CerTempClear($statusTb) {
    $r = Clear-CerTemp
    Write-AuditLog "PRIVREMENI fajlovi obrisani: $($r.Deleted) ($(Format-CerSize $r.Bytes)), zakljucano: $($r.Locked)"
    $msg = $(if ($r.Deleted -eq 0 -and $r.Locked -eq 0) { 'Nema privremenih fajlova za brisanje.' }
             else { "Obrisano privremenih fajlova: $($r.Deleted) ($(Format-CerSize $r.Bytes))." + $(if ($r.Locked) { " $($r.Locked) je otvoreno u drugom programu (Excel / PDF) - zatvori ga, pa obriši ponovo." } else { '' }) })
    $kind = $(if ($r.Locked) { 'warn' } else { 'ok' })
    if ($null -ne $statusTb) { Set-Msg $statusTb $msg $kind } else { Show-Toast $msg $kind }
    return $r
}

# Privremeni fajl za prilog: %TEMP%\CerIT\Prilozi\<naziv> (stari prilozi se brisu poslije 2 dana)
function Get-CerAttachPath([string]$fileName) {
    $dir = Join-Path ([IO.Path]::GetTempPath()) 'CerIT\Prilozi'
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-2) } | Remove-Item -Force -ErrorAction SilentlyContinue
    return (Join-Path $dir $fileName)
}

# ---------- prenos iz Cer IT 3.14 / 3.15 (problemi.json, kontakti.json u folderu podataka) ----------
# Nudi se kad je tabela u bazi prazna, a stari fajl postoji. Poslije prenosa fajl dobija nastavak .preneseno.
function ConvertFrom-CerDate($v) {
    if ($v -is [datetime]) { return $v }
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact(([string]$v).Trim(), [string[]]@('dd.MM.yyyy HH:mm', 'dd.MM.yyyy HH:mm:ss', 'dd.MM.yyyy'), [Globalization.CultureInfo]::InvariantCulture,
                                  [Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
    return $null
}
function Read-CerOldJson([string]$name) {
    $p = Join-Path (Get-CerDataDir) ($name + '.json')
    if (-not (Test-Path -LiteralPath $p)) { return $null }
    $o = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $list = New-Object System.Collections.ArrayList
    foreach ($it in @($o.Stavke)) {
        if ($null -eq $it) { continue }
        $h = @{}
        foreach ($pp in $it.PSObject.Properties) { $h[$pp.Name] = $pp.Value }
        $h['Dodato'] = ConvertFrom-CerDate $h['Dodato']; $h['Izmijenjeno'] = ConvertFrom-CerDate $h['Izmijenjeno']
        [void]$list.Add($h)
    }
    if ($list.Count -eq 0) { return $null }
    return @{ Path = $p; Items = $list }
}
function Complete-CerOldJson([string]$path) {
    try { Move-Item -LiteralPath $path -Destination ($path + '.preneseno') -Force -ErrorAction Stop; return $true } catch { return $false }
}
# Prenos starog fajla u praznu tabelu: $true = prenos je ponudjen / uradjen (poruka je u statusu)
function Invoke-CerMigrate($owner, $statusTb, [string]$name, [string]$what, $conn, [string]$bulkSql, [string[]]$fields) {
    try { $old = Read-CerOldJson $name } catch { Set-Msg $statusTb "Stari fajl $name.json se ne može pročitati: $($_.Exception.Message)" 'err'; return $false }
    if ($null -eq $old) { return $false }
    if (-not (Show-Confirm $owner 'Prenos u bazu' ("U bazi još nema zapisa, a pronađen je fajl iz prethodne verzije Cer IT-a:`r`n$($old.Path)`r`n`r`n" +
            "Prenijeti $($old.Items.Count) $what u bazu (sa istim brojevima)?`r`n`r`nFajl poslije prenosa dobija nastavak .preneseno i više se ne koristi.") 'Prenesi' $false)) { return $false }
    $renum = $false
    $n = Invoke-CerBulk $conn $bulkSql $old.Items (@('Id') + $fields) $true $statusTb
    if ($n -lt 0) { $renum = $true; $n = Invoke-CerBulk $conn $bulkSql $old.Items $fields $false $statusTb }     # bez prava na IDENTITY_INSERT: novi brojevi
    if ($n -lt 0) { return $true }
    $arch = Complete-CerOldJson $old.Path
    return @{ N = $n; Renum = $renum; Arch = $arch }
}
function Get-CerNow { return (Get-Date).ToString('dd.MM.yyyy HH:mm') }

# ---------- pretraga: mala slova, bez kvacica (c, s, z, dj), bez visestrukih razmaka ----------
function ConvertTo-CerSearch([string]$s) {
    if (-not $s) { return '' }
    $t = $s.ToLowerInvariant().Replace([string][char]0x0111, 'dj').Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $t.ToCharArray()) { if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($ch) } }
    return (($sb.ToString() -replace '\s+', ' ').Trim())
}
# Vrijednost za LIKE u DataView filteru: [ ] * % u zagrade, ' udvojeno
function ConvertTo-CerLike([string]$v) {
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $v.ToCharArray()) {
        if ('[]*%'.IndexOf($ch) -ge 0) { [void]$sb.Append('[').Append($ch).Append(']') }
        elseif ($ch -eq "'") { [void]$sb.Append("''") }
        else { [void]$sb.Append($ch) }
    }
    return $sb.ToString()
}
# Filter: sve rijeci iz pretrage moraju postojati u koloni _Trazi; + jednakosti iz $eq (@{ Kolona = vrijednost })
# 3.46.0: broj telefona u bilo kom zapisu (067/123-456, +382 67 123 456...) nalazi i ostale zapise istog broja
function Get-CerFilter([string]$query, $eq) {
    $parts = New-Object System.Collections.ArrayList
    $txt = Get-CerWordsFilter '_Trazi' (ConvertTo-CerSearch $query) (ConvertTo-CerSearch (Get-CerPhoneQuery $query))
    if ($txt) { [void]$parts.Add($txt) }
    foreach ($k in $eq.Keys) { if ($null -ne $eq[$k]) { [void]$parts.Add("[$k] = '" + ([string]$eq[$k]).Replace("'", "''") + "'") } }
    return ($parts -join ' AND ')
}
# Sve rijeci iz $q u koloni $col; ako postoji i $alt (pretraga sa brojem telefona bez razmaka i pozivnog broja), dovoljno je
# da red odgovara jednoj od dvije pretrage.
function Get-CerWordsFilter([string]$col, [string]$q, [string]$alt) {
    $one = {
        param($text)
        $p = @(foreach ($w in ($text -split ' ')) { if ($w) { "$col LIKE '*" + (ConvertTo-CerLike $w) + "*'" } })
        return ($p -join ' AND ')
    }
    $a = & $one $q
    if (-not $alt -or $alt -eq $q) { return $a }
    $b = & $one $alt
    if (-not $a) { return $b }
    if (-not $b) { return $a }
    return "(($a) OR ($b))"
}

# ---------- 3.46.0: telefoni u pretrazi ----------
# Jezgro broja = cifre bez pozivnog broja Crne Gore (00382 / +382 / 382) i bez vodece nule:
# 067123456, 067/123-456, +382 67 123 456, 382 67 123456, 38267123456 -> 67123456.
# Brojevi drugih zemalja ostaju sa svojim pozivnim brojem (381641234567), a 064 123 4567 je i dalje njihov dio.
function Get-CerPhoneCore([string]$d) {
    if ($d.StartsWith('00')) { $d = $d.Substring(2) }
    if ($d.StartsWith('382') -and $d.Length -ge 10) { $d = $d.Substring(3) }
    if ($d.StartsWith('0')) { $d = $d.Substring(1) }
    return $d
}
# Dio teksta koji je broj telefona: cifre sa razmacima, /, -, tackama i zagradama, opciono + na pocetku
$CerPhoneRx = New-Object System.Text.RegularExpressions.Regex ('\+?\(?\d[\d \t/.()-]*\d', [System.Text.RegularExpressions.RegexOptions]::CultureInvariant)
# Kljucevi za kolonu pretrage: za svaki broj iz polja nacionalni (067123456) i medjunarodni (38267123456) zapis bez razmaka -
# jezgro broja (67123456) je dio oba, pa pretraga nalazi broj kako god da je upisan.
function Get-CerPhoneKeys([string]$s) {
    if (-not $s) { return '' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($m in $CerPhoneRx.Matches($s)) {
        $runs = @($m.Value)
        $d = $m.Value -replace '\D', ''
        if ($d.Length -gt 13) { $runs = @($m.Value -split '[/]|\s{2,}') }          # dva broja u jednom polju (067 123 456 / 069 123 456)
        foreach ($run in $runs) {
            $d = $run -replace '\D', ''
            if ($d.Length -lt 6 -or $d.Length -gt 15) { continue }
            $c = Get-CerPhoneCore $d
            if ($c.Length -lt 6) { continue }
            if ($c.Length -le 9) { [void]$sb.Append(' 0').Append($c).Append(' 382').Append($c) } else { [void]$sb.Append(' ').Append($c) }
        }
    }
    return $sb.ToString()
}
# Pretraga sa brojem telefona: svaki broj iz upita (bar 6 cifara) zamijeni jezgrom broja; $null = u upitu nema broja telefona
# (ili je vec u obliku jezgra), pa nema ni dodatne pretrage. Ostale rijeci iz upita ostaju.
function Get-CerPhoneQuery([string]$q) {
    if (-not $q -or $q -notmatch '\d{2}') { return $null }
    $out = $CerPhoneRx.Replace($q, [System.Text.RegularExpressions.MatchEvaluator]{
        param($m)
        $d = $m.Value -replace '\D', ''
        if ($d.Length -lt 6) { return $m.Value }
        return (' ' + (Get-CerPhoneCore $d) + ' ')
    })
    $out = ($out -replace '\s+', ' ').Trim()
    if ($out -eq (($q -replace '\s+', ' ').Trim())) { return $null }
    return $out
}

# ---------- Excel (.xlsx) bez Excela: listovi i redovi kao tekst ----------
# Vraca @{ Sheets = nazivi listova; Name = procitani list; Rows = lista string[] (prazne celije = '') }
function Read-XlsxRows([string]$path, [string]$sheet = '') {
    $fs = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)   # i dok je otvoren u Excelu
    $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Read)
    try {
        $readEntry = {
            param($n)
            $e = $zip.GetEntry($n)
            if ($null -eq $e) { return $null }
            $sr = [IO.StreamReader]::new($e.Open(), [Text.Encoding]::UTF8)
            try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
        }
        $wb = [xml](& $readEntry 'xl/workbook.xml')
        $rels = [xml](& $readEntry 'xl/_rels/workbook.xml.rels')
        $target = @{}
        foreach ($r in $rels.SelectNodes("//*[local-name()='Relationship']")) { $target[$r.GetAttribute('Id')] = $r.GetAttribute('Target') }
        $list = New-Object System.Collections.ArrayList
        foreach ($s in $wb.SelectNodes("//*[local-name()='sheet']")) {
            $rid = $s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $t = [string]$target[$rid]
            $t = $(if ($t.StartsWith('/')) { $t.TrimStart('/') } else { 'xl/' + $t })
            [void]$list.Add(@{ Name = $s.GetAttribute('name'); Path = $t })
        }
        if ($list.Count -eq 0) { throw 'U fajlu nema listova.' }
        $pick = $list[0]
        if ($sheet) { $m = @($list | Where-Object { $_.Name -ieq $sheet }); if ($m.Count) { $pick = $m[0] } }
        $shared = New-Object System.Collections.ArrayList
        $sst = & $readEntry 'xl/sharedStrings.xml'
        if ($sst) {
            foreach ($si in ([xml]$sst).SelectNodes("//*[local-name()='si']")) {
                $txt = (@($si.SelectNodes("./*[local-name()='t'] | ./*[local-name()='r']/*[local-name()='t']")) | ForEach-Object { $_.InnerText }) -join ''
                [void]$shared.Add($txt)
            }
        }
        $rows = New-Object System.Collections.ArrayList
        $sx = [xml](& $readEntry $pick.Path)
        $inv = [Globalization.CultureInfo]::InvariantCulture
        foreach ($row in $sx.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
            $ri = [int]$row.GetAttribute('r')
            while ($rows.Count -lt $ri - 1) { [void]$rows.Add([string[]]@()) }      # preskoceni prazni redovi
            $cells = @{}; $maxc = -1
            foreach ($c in $row.SelectNodes("./*[local-name()='c']")) {
                $ref = $c.GetAttribute('r')
                $col = 0
                foreach ($ch in ($ref -replace '\d', '').ToUpperInvariant().ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
                $col--
                $type = $c.GetAttribute('t')
                $vn = $c.SelectSingleNode("./*[local-name()='v']")
                $val = ''
                if ($type -eq 's' -and $vn) { $val = [string]$shared[[int]$vn.InnerText] }
                elseif ($type -eq 'inlineStr') { $val = (@($c.SelectNodes(".//*[local-name()='t']")) | ForEach-Object { $_.InnerText }) -join '' }
                elseif ($vn) {
                    $val = $vn.InnerText
                    if ($type -ne 'str' -and $type -ne 'b' -and $val -match '^-?[\d.]+[Ee][+-]?\d+$') { try { $val = ([decimal]::Parse($val, [Globalization.NumberStyles]::Float, $inv)).ToString($inv) } catch { } }
                }
                $cells[$col] = $val
                if ($col -gt $maxc) { $maxc = $col }
            }
            $arr = New-Object 'string[]' ($maxc + 1)
            for ($i = 0; $i -le $maxc; $i++) { $arr[$i] = $(if ($cells.ContainsKey($i)) { [string]$cells[$i] } else { '' }) }
            [void]$rows.Add($arr)
        }
        return @{ Sheets = @($list | ForEach-Object { $_.Name }); Name = $pick.Name; Rows = $rows }
    } finally { $zip.Dispose(); $fs.Dispose() }
}
function Get-CerCell($row, [int]$i) { if ($i -ge 0 -and $i -lt $row.Count) { return ([string]$row[$i]).Trim() } return '' }

# ---------- izvoz ----------
# $outPath: upis bez dijaloga i bez otvaranja (npr. prilog za e-mail); uspjeh -> $state.LastExport = putanja
function Export-CerXlsx($owner, [string]$fileName, [string]$sheet, [string[]]$headers, $rows, $statusTb, [string]$outPath = '') {
    $state.LastExport = $null
    if ($outPath) {
        try { Write-Xlsx $outPath $sheet $headers $rows; $state.LastExport = $outPath }
        catch { Set-Msg $statusTb ('Excel se ne može napraviti: ' + $_.Exception.Message) 'err' }
        return
    }
    $sfd = New-Object Microsoft.Win32.SaveFileDialog
    $sfd.Filter = 'Excel (*.xlsx)|*.xlsx'
    $sfd.FileName = $fileName
    $sfd.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    if (-not $sfd.ShowDialog($owner)) { return }
    try {
        Write-Xlsx $sfd.FileName $sheet $headers $rows
        Set-Msg $statusTb "Sačuvano u Excel: $($sfd.FileName) ($($rows.Count) redova)." 'ok'
        try { Start-Process -FilePath $sfd.FileName } catch { }
    } catch { Set-Msg $statusTb ('Excel se ne može sačuvati: ' + $_.Exception.Message) 'err' }
}
# Tabela u PDF ("Microsoft Print to PDF"): A4 polozeno, zaglavlje kolona na svakoj strani, prelom teksta u celijama
# $weights = relativne sirine kolona
# $opt (opciono, Show-PdfOptions): Landscape, Font, Pad, Fill (sivo zaglavlje), Zebra, Lines (uokvirene celije), Firm (logo i naziv
# firme), Align (po koloni 'L' / 'R'). Bez $opt: polozeno, 8 pt, osjencani redovi (kao ranije).
function Export-CerPdf($owner, [string]$fileName, [string]$title, [string]$subtitle, [string[]]$headers, $rows, [double[]]$weights, $statusTb, [string]$outPath = '', $opt = $null) {
    $state.LastExport = $null
    $pdfPrinter = 'Microsoft Print to PDF'
    if (-not ([System.Drawing.Printing.PrinterSettings]::InstalledPrinters -contains $pdfPrinter)) { Set-Msg $statusTb "Na računaru nije instaliran '$pdfPrinter' (Windows: Uključi ili isključi Windows funkcije)." 'err'; return }
    if ($outPath) { $path = $outPath }
    else {
        $sfd = New-Object Microsoft.Win32.SaveFileDialog
        $sfd.Filter = 'PDF dokument (*.pdf)|*.pdf'
        $sfd.FileName = $fileName
        $sfd.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
        if (-not $sfd.ShowDialog($owner)) { return }
        $path = $sfd.FileName
    }
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue }
    $o = @{ Landscape = $true; Font = 8.0; Pad = 4; Fill = $true; Zebra = $true; Lines = $false; Firm = $false; Align = $null; NData = 0; Pics = $null }
    if ($opt) { foreach ($k in @($o.Keys)) { if ($opt.ContainsKey($k) -and $null -ne $opt[$k]) { $o[$k] = $opt[$k] } } }
    $logo = $null; $firmName = ''
    if ($o.Firm -and $state.Company) {
        $firmName = [string]$state.Company.Naziv
        if ($state.Company.Logo -and (Test-Path -LiteralPath $state.Company.Logo)) { try { $logo = [System.Drawing.Image]::FromFile($state.Company.Logo) } catch { $logo = $null } }
    }
    $fs = [single]$o.Font
    # redovi: string[] ili (3.32.0) @{ Band = naslov grupe; NewPage } i @{ Cells; Bold } (zbir grupe / UKUPNO)
    # slike artikala (3.37.0): oznaka u celiji -> slika iz kesa, $o.Pics.Px px (1/100 inca = px * 100 / 96), kolona Slika te sirine
    $state.TblPrn = @{ Title = $title; Sub = $subtitle; Headers = $headers; Rows = @($rows); W = $weights; Idx = 0; Page = 0; O = $o; Logo = $logo; Firm = $firmName; Z = 0
                       Look = $(if ($opt -and $opt.ContainsKey('Look')) { $opt.Look } else { $TblLook })       # 3.72.0: izgled tabele
                       PicImg = @{}; PicMark = [string][char]1 + 'IMG:'; PicU = $(if ($null -ne $o.Pics) { [single]([int]$o.Pics.Px * 100.0 / 96.0) } else { [single]0 })
                       AkcMark = [string][char]2 + 'AKC:'                    # cijena sa akcijom (3.42.0): oznaka + stara + [char]2 + nova
                       FO = [System.Drawing.Font]::new('Segoe UI', [single]($fs * 0.88), [System.Drawing.FontStyle]::Strikeout)
                       FN = [System.Drawing.Font]::new('Segoe UI', $fs, [System.Drawing.FontStyle]::Bold)
                       FT = [System.Drawing.Font]::new('Segoe UI', [single]$(if ($fs -lt 8) { 11 } else { 13 }), [System.Drawing.FontStyle]::Bold)
                       FS = [System.Drawing.Font]::new('Segoe UI', [single][Math]::Max(7, $fs)); FF = [System.Drawing.Font]::new('Segoe UI', [single]9, [System.Drawing.FontStyle]::Bold)
                       FH = [System.Drawing.Font]::new('Segoe UI', $fs, [System.Drawing.FontStyle]::Bold); FB = [System.Drawing.Font]::new('Segoe UI', $fs) }
    $pd = New-Object System.Drawing.Printing.PrintDocument
    $pd.DocumentName = $title
    $pd.PrinterSettings.PrinterName = $pdfPrinter
    $pd.DefaultPageSettings.Landscape = [bool]$o.Landscape
    $pd.DefaultPageSettings.Margins = New-Object System.Drawing.Printing.Margins(40, 40, 40, 40)
    $pd.PrinterSettings.PrintToFile = $true
    $pd.PrinterSettings.PrintFileName = $path
    $pd.Add_PrintPage({
        param($sender, $e)
        $t = $state.TblPrn; $o = $t.O
        $g = $e.Graphics
        $b = $e.MarginBounds
        $t.Page++
        $y = [single]$b.Top
        $black = [System.Drawing.Brushes]::Black
        $muted = [System.Drawing.SolidBrush]::new([System.Drawing.Color]::FromArgb(110, 110, 110))
        $saleBr = [System.Drawing.SolidBrush]::new([System.Drawing.Color]::FromArgb(211, 47, 47))           # nova cijena na akciji
        if ($t.Page -eq 1) {
            $top = $y
            # firma desno: logo (najvise 46 x 160) i naziv ispod
            $rightBottom = $y
            if ($t.Logo) {
                $sc = [Math]::Min(46.0 / $t.Logo.Height, 160.0 / $t.Logo.Width)
                $lw = [single]($t.Logo.Width * $sc); $lh = [single]($t.Logo.Height * $sc)
                $g.DrawImage($t.Logo, [single]($b.Right - $lw), $y, $lw, $lh); $rightBottom = $y + $lh + 2
            }
            if ($t.Firm) {
                $fw = $g.MeasureString($t.Firm, $t.FF).Width
                $g.DrawString($t.Firm, $t.FF, $black, [single]($b.Right - $fw), [single]$rightBottom); $rightBottom += 16
            }
            $g.DrawString($t.Title, $t.FT, $black, [single]$b.Left, $y); $y += [single]($t.FT.GetHeight($g) + 6)
            if ($t.Sub) { $g.DrawString($t.Sub, $t.FS, $muted, [single]$b.Left, $y); $y += [single]($t.FS.GetHeight($g) + 4) }
            $y = [single][Math]::Max($y, $rightBottom) + 6
        }
        $pad = [single]$o.Pad
        $pcs = @(); if ($null -ne $o.Pics) { $pcs = @($o.Pics.Cols) }
        $fixW = [single]0
        if ($pcs.Count -gt 0) { $fixW = [single][Math]::Min($t.PicU + 2 * $pad + 2, $b.Width * 0.4 / $pcs.Count) }      # kolona Slika: sirina slike
        $sum = 0.0; for ($i = 0; $i -lt $t.W.Count; $i++) { if ($pcs -notcontains $i) { $sum += $t.W[$i] } }
        $restW = [single]($b.Width - $fixW * $pcs.Count)
        $cw = @(for ($i = 0; $i -lt $t.W.Count; $i++) { if ($pcs -contains $i) { $fixW } elseif ($sum -gt 0) { [single]($restW * $t.W[$i] / $sum) } else { [single]0 } })
        # slika iz kesa (jednom po izvozu), smanjena na 2x velicine u redu - PDF ostaje razumne velicine
        $getPic = {
            param([string]$key)
            if ($t.PicImg.ContainsKey($key)) { return $t.PicImg[$key] }
            $img = $null
            $f = $o.Pics.Files[$key]
            if ($f -and [System.IO.File]::Exists([string]$f)) {
                try {
                    $ms = New-Object System.IO.MemoryStream(, [System.IO.File]::ReadAllBytes([string]$f))
                    $src = [System.Drawing.Image]::FromStream($ms)
                    $mx = [Math]::Min(400, 2 * [int]$o.Pics.Px)
                    $sc = [Math]::Min(1.0, [Math]::Min($mx / [double]$src.Width, $mx / [double]$src.Height))
                    $img = New-Object System.Drawing.Bitmap($src, [Math]::Max(1, [int]($src.Width * $sc)), [Math]::Max(1, [int]($src.Height * $sc)))
                    $src.Dispose(); $ms.Dispose()
                } catch { $img = $null }
            }
            $t.PicImg[$key] = $img
            return $img
        }
        $sfL = [System.Drawing.StringFormat]::new(); $sfL.Trimming = [System.Drawing.StringTrimming]::Word
        $sfR = [System.Drawing.StringFormat]::new(); $sfR.Trimming = [System.Drawing.StringTrimming]::Word; $sfR.Alignment = [System.Drawing.StringAlignment]::Far
        $sfOf = { param($i) if ($o.Align -and $i -lt $o.Align.Count -and $o.Align[$i] -eq 'R') { $sfR } else { $sfL } }
        $linePen = [System.Drawing.Pen]::new([System.Drawing.Color]::FromArgb($(if ($o.Lines) { 150 } else { 215 }), $(if ($o.Lines) { 150 } else { 215 }), $(if ($o.Lines) { 150 } else { 215 })), [single]$(if ($o.Lines) { 0.6 } else { 0.5 }))
        # zaglavlje kolona (na svakoj strani)
        $hh = [single]0
        for ($i = 0; $i -lt $t.Headers.Count; $i++) { $hh = [Math]::Max($hh, $g.MeasureString($t.Headers[$i], $t.FH, [int][Math]::Max(1, $cw[$i] - 2 * $pad), $sfL).Height) }
        $hh += 2 * $pad
        $lk = $t.Look
        $dc = { param([string]$hex) [System.Drawing.ColorTranslator]::FromHtml($hex) }
        $hFg = $black
        if ($null -ne $lk -and $o.Fill) {
            if ($lk.HeadBg) { $g.FillRectangle([System.Drawing.SolidBrush]::new((& $dc $lk.HeadBg)), [single]$b.Left, $y, [single]$b.Width, $hh) }
            $hFg = [System.Drawing.SolidBrush]::new((& $dc $lk.HeadFg))
        }
        elseif ($o.Fill) { $g.FillRectangle([System.Drawing.SolidBrush]::new([System.Drawing.Color]::FromArgb(238, 238, 238)), [single]$b.Left, $y, [single]$b.Width, $hh) }
        $x = [single]$b.Left
        for ($i = 0; $i -lt $t.Headers.Count; $i++) {
            $g.DrawString($t.Headers[$i], $t.FH, $hFg, [System.Drawing.RectangleF]::new($x + $pad, $y + $pad, [Math]::Max(1, $cw[$i] - 2 * $pad), $hh), (& $sfOf $i))
            if ($o.Lines) { $g.DrawRectangle($linePen, $x, $y, $cw[$i], $hh) }
            $x += $cw[$i]
        }
        if (-not $o.Fill -and -not $o.Lines) { $g.DrawLine([System.Drawing.Pen]::new([System.Drawing.Color]::Black, 1), [single]$b.Left, $y + $hh, [single]$b.Right, $y + $hh) }
        elseif ($null -ne $lk -and $o.Fill) { $g.DrawLine([System.Drawing.Pen]::new((& $dc $lk.HeadLine), [single][Math]::Max(1, $lk.HeadLineW * 1.4)), [single]$b.Left, $y + $hh, [single]$b.Right, $y + $hh) }
        $y += $hh
        $bottom = [single]($b.Bottom - 18)
        $onPage = 0
        while ($t.Idx -lt $t.Rows.Count) {
            $r = $t.Rows[$t.Idx]
            if ($r -is [hashtable] -and $r.ContainsKey('Band')) {
                # naslov grupe (3.32.0): traka preko cijele sirine; svaka grupa na novoj strani ili traka ne ostaje sama na dnu strane
                $bh = [single]($g.MeasureString([string]$r.Band, $t.FH).Height + 2 * $pad + 2)
                if ($onPage -gt 0 -and ($r.NewPage -or $y + 3 * $bh -gt $bottom)) { break }
                $rect = [System.Drawing.RectangleF]::new([single]$b.Left, $y, [single]$b.Width, $bh)
                if ($o.Fill -and $null -ne $lk) { $g.FillRectangle([System.Drawing.SolidBrush]::new((& $dc $lk.Light)), $rect); $g.FillRectangle([System.Drawing.SolidBrush]::new((& $dc $lk.Base)), [single]$b.Left, $y, [single]3, $bh) }
                elseif ($o.Fill) { $g.FillRectangle([System.Drawing.SolidBrush]::new([System.Drawing.Color]::FromArgb(253, 235, 211)), $rect) }
                else { $g.DrawRectangle($linePen, [single]$b.Left, $y, [single]$b.Width, $bh) }
                $g.DrawString([string]$r.Band, $t.FH, $black, [System.Drawing.RectangleF]::new([single]$b.Left + $pad, $y + $pad + 1, [single]$b.Width - 2 * $pad, $bh), $sfL)
                $y += $bh; $t.Idx++; $onPage++
                continue
            }
            $cells = $r; $bold = $false
            if ($r -is [hashtable]) { $cells = $r.Cells; $bold = [bool]$r.Bold }
            $fnt = $(if ($bold) { $t.FH } else { $t.FB })
            $rh = [single]0
            for ($i = 0; $i -lt $t.Headers.Count; $i++) {
                $cv = [string]$cells[$i]
                if ($cv.StartsWith($t.PicMark)) { if ($t.PicU -gt 0) { $rh = [Math]::Max($rh, [single][Math]::Min($t.PicU, $cw[$i] - 2 * $pad)) }; continue }
                if ($cv.StartsWith($t.AkcMark)) { $rh = [Math]::Max($rh, $g.MeasureString($cv.Substring($cv.LastIndexOf([char]2) + 1), $t.FN).Height); continue }
                $rh = [Math]::Max($rh, $g.MeasureString($cv, $fnt, [int][Math]::Max(1, $cw[$i] - 2 * $pad), $sfL).Height)
            }
            $rh += 2 * $pad
            if ($y + $rh -gt $bottom -and $y -gt $b.Top + $hh + 40) { break }     # novi red ne staje: sljedeca strana
            if ($bold) { if ($o.Fill) { $g.FillRectangle([System.Drawing.SolidBrush]::new([System.Drawing.Color]::FromArgb(236, 236, 236)), [single]$b.Left, $y, [single]$b.Width, $rh) } }
            elseif ($o.Zebra -and $t.Z % 2 -eq 1) { $g.FillRectangle([System.Drawing.SolidBrush]::new($(if ($null -ne $lk -and $o.Fill) { & $dc $lk.ZebraBg } else { [System.Drawing.Color]::FromArgb(246, 246, 246) })), [single]$b.Left, $y, [single]$b.Width, $rh) }
            $x = [single]$b.Left
            for ($i = 0; $i -lt $t.Headers.Count; $i++) {
                $cv = [string]$cells[$i]
                if ($cv.StartsWith($t.PicMark)) {
                    # slika artikla: u kvadratu (velicina izabrana u obliku ispisa), proporcije, na sredini celije
                    $img = & $getPic $cv.Substring($t.PicMark.Length)
                    if ($null -ne $img) {
                        $box = [single][Math]::Min($t.PicU, $cw[$i] - 2 * $pad)
                        $sc = [Math]::Min($box / $img.Width, $box / $img.Height)
                        $iw = [single]($img.Width * $sc); $ih = [single]($img.Height * $sc)
                        $g.DrawImage($img, [single]($x + ($cw[$i] - $iw) / 2), [single]($y + ($rh - $ih) / 2), $iw, $ih)
                    }
                } elseif ($cv.StartsWith($t.AkcMark)) {
                    # cijena sa akcijom (3.42.0): stara precrtana (siva, sitnije) i nova crvena u istoj celiji; usko - samo nova
                    $sp = $cv.LastIndexOf([char]2)
                    $so = $cv.Substring($t.AkcMark.Length, [Math]::Max(0, $sp - $t.AkcMark.Length)); $sn = $cv.Substring($sp + 1)
                    $fNew = $(if ($bold) { $t.FH } else { $t.FN })
                    $wn = [single]$g.MeasureString($sn, $fNew).Width; $wo = [single]$g.MeasureString($so, $t.FO).Width
                    $cx0 = [single]($x + $pad); $cx1 = [single]($x + $cw[$i] - $pad)
                    $both = ($wo + $wn -le $cx1 - $cx0 + 4)
                    $isR = ($o.Align -and $i -lt $o.Align.Count -and $o.Align[$i] -eq 'R')
                    if ($isR) { $xn = [single]($cx1 - $wn) } else { $xn = $(if ($both) { [single]($cx0 + $wo - 2) } else { $cx0 }) }
                    $g.SetClip([System.Drawing.RectangleF]::new($x, $y, $cw[$i], $rh))
                    if ($both) { $g.DrawString($so, $t.FO, $muted, [single]($xn - $wo + 2), [single]($y + $pad + 1)) }
                    $g.DrawString($sn, $fNew, $saleBr, $xn, [single]($y + $pad))
                    $g.ResetClip()
                } else {
                    $g.DrawString($cv, $fnt, $black, [System.Drawing.RectangleF]::new($x + $pad, $y + $pad, [Math]::Max(1, $cw[$i] - 2 * $pad), $rh), (& $sfOf $i))
                }
                if ($o.Lines) { $g.DrawRectangle($linePen, $x, $y, $cw[$i], $rh) }
                $x += $cw[$i]
            }
            $y += $rh
            if (-not $o.Lines) { $g.DrawLine($linePen, [single]$b.Left, $y, [single]$b.Right, $y) }
            $t.Idx++; $onPage++
            if (-not $bold) { $t.Z++ }
        }
        $foot = "Cer IT  ·  {0}  ·  strana {1}" -f (Get-Date).ToString('dd.MM.yyyy HH:mm'), $t.Page
        if ($t.Firm) { $foot = "$($t.Firm)  ·  $foot" }
        $g.DrawString($foot, $t.FS, $muted, [single]$b.Left, [single]($b.Bottom - 12))
        $e.HasMorePages = ($t.Idx -lt $t.Rows.Count)
    })
    try {
        try { $pd.Print() } finally { if ($state.TblPrn.Logo) { $state.TblPrn.Logo.Dispose() } }
        $sw = [System.Diagnostics.Stopwatch]::StartNew()                 # Windows upisuje fajl u pozadini
        while (-not (Test-Path -LiteralPath $path) -and $sw.Elapsed.TotalSeconds -lt 20) { Flush-UI $owner; Start-Sleep -Milliseconds 150 }
        if (-not (Test-Path -LiteralPath $path)) { Set-Msg $statusTb "PDF još nije upisan: $path (provjeri za koji trenutak)." 'err'; return }
        # fajl postoji cim Windows pocne upis - ceka se da mu se velicina ustali (bitno za prilog)
        $last = -1; $same = 0
        while ($same -lt 3 -and $sw.Elapsed.TotalSeconds -lt 30) {
            $len = (Get-Item -LiteralPath $path).Length
            if ($len -gt 0 -and $len -eq $last) { $same++ } else { $same = 0 }
            $last = $len; Flush-UI $owner; Start-Sleep -Milliseconds 200
        }
        $state.LastExport = $path
        if ($outPath) { return }
        Set-Msg $statusTb "PDF je sačuvan: $path ($($state.TblPrn.Page) str., $(if ($o.NData -gt 0) { $o.NData } else { $state.TblPrn.Rows.Count }) redova)." 'ok'
        try { Start-Process -FilePath $path } catch { }
    } catch { Set-Msg $statusTb ('PDF se ne može napraviti: ' + $_.Exception.Message) 'err' }
    finally {
        foreach ($f in 'FT', 'FS', 'FH', 'FB', 'FO', 'FN') { try { $state.TblPrn[$f].Dispose() } catch { } }
        foreach ($im in @($state.TblPrn.PicImg.Values)) { if ($null -ne $im) { try { $im.Dispose() } catch { } } }
    }
}
# Kolone tabele: tekst sa prelomom (dugacak tekst) ili jedan red
function New-CerColumn($win, [string]$path, [string]$head, [double]$w, [bool]$wrap = $false, [string]$align = 'Left') {
    $col = New-Object System.Windows.Controls.DataGridTextColumn
    $col.Header = $head
    $b = New-Object System.Windows.Data.Binding($path); $b.Mode = [System.Windows.Data.BindingMode]::OneWay
    $col.Binding = $b
    $col.Width = New-Object System.Windows.Controls.DataGridLength($w, [System.Windows.Controls.DataGridLengthUnitType]::Star)
    $col.MinWidth = 50
    $col.ElementStyle = $win.FindResource($(if ($wrap) { 'CellWrap' } elseif ($align -eq 'Center') { 'CellCenter' } else { 'CellLeft' }))
    $col.HeaderStyle = $win.FindResource($(if ($align -eq 'Center') { 'HdrCenter' } else { 'HdrLeft' }))
    return $col
}
# Kolona sa obojenom tackom (zastavica / status): boja iz kolone $path (npr. #E53935 ili Transparent)
function New-CerDotColumn([string]$path, [string]$head) {
    $tpl = [Windows.Markup.XamlReader]::Parse("<DataTemplate xmlns=`"http://schemas.microsoft.com/winfx/2006/xaml/presentation`"><Ellipse Width=`"11`" Height=`"11`" HorizontalAlignment=`"Center`" VerticalAlignment=`"Center`" Fill=`"{Binding $path}`"/></DataTemplate>")
    $col = New-Object System.Windows.Controls.DataGridTemplateColumn
    $col.Header = $head
    $col.CellTemplate = $tpl
    $col.Width = New-Object System.Windows.Controls.DataGridLength(34)
    $col.CanUserResize = $false
    $col.SortMemberPath = $path
    return $col
}
